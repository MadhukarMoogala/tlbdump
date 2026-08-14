//! tlbdump -- dumps COM type library contents (interfaces, dispinterfaces,
//! coclasses, enums, records and their members) to JSON.
//!
//! Motivation: classic oleview.exe fails to open some typelibs when the path
//! is passed on the command line (MK_E_SYNTAX from its moniker parser on
//! paths containing spaces, or TYPE_E_CANTLOADLIBRARY from its legacy
//! loader), and it's a modal GUI tool that can't be scripted or diffed.
//! tlbdump is a small, scriptable CLI alternative built directly on
//! LoadTypeLibEx / ITypeLib / ITypeInfo.
//!
//! Usage:
//!   tlbdump inspect <path-to.tlb-or-.dll> [--out FILE]
//!   tlbdump scan <directory> [--out FILE]
//!
//! `scan` recursively walks a directory, attempts to load every .tlb/.dll/
//! .ocx as a type library (embedded resource typelibs included), and
//! collects a report only for the files that actually contain one.

use anyhow::{Context, Result};
use clap::{Parser, Subcommand};
use serde::Serialize;
use std::collections::HashMap;
use std::fs;
use std::io::Write;
use std::path::{Path, PathBuf};
use windows::core::{PCWSTR, BSTR};
use windows::Win32::System::Com::{
    ITypeInfo, ITypeLib, FUNCDESC, INVOKEKIND, TYPEATTR, TYPEKIND, VARDESC, VARKIND,
};
use windows::Win32::System::Ole::{LoadTypeLibEx, REGKIND_NONE};

#[derive(Parser)]
#[command(name = "tlbdump", version, about = "Dump COM type library contents to JSON")]
struct Cli {
    #[command(subcommand)]
    command: Commands,
}

#[derive(Subcommand)]
enum Commands {
    /// Inspect a single .tlb file or a DLL/OCX with an embedded type library
    Inspect {
        path: PathBuf,
        #[arg(long)]
        out: Option<PathBuf>,
        /// Suppress the "N/total types processed" progress line on stderr
        #[arg(long, default_value_t = false)]
        quiet: bool,
        /// Only emit types callable from AutoLISP/VBA (dispinterfaces and
        /// dual interfaces) -- drops plain vtable-only interfaces that
        /// LISP can never reach.
        #[arg(long, default_value_t = false)]
        lisp_only: bool,
    },
    /// Recursively scan a directory for files containing type libraries
    Scan {
        dir: PathBuf,
        #[arg(long)]
        out: Option<PathBuf>,
        #[arg(long, default_value_t = false)]
        quiet: bool,
        #[arg(long, default_value_t = false)]
        lisp_only: bool,
    },
}

#[derive(Serialize)]
struct LibReport {
    file: String,
    lib_name: String,
    help_string: String,
    types: Vec<TypeReport>,
}

#[derive(Serialize)]
struct TypeReport {
    name: String,
    kind: String,
    guid: String,
    /// True if a LISP/VBA/VBScript caller can reach this type at all, i.e.
    /// it's a dispinterface or a "dual" interface (exposes IDispatch as well
    /// as a vtable). Plain vtable-only ("custom") interfaces are invisible
    /// to vlax-get-property/vlax-put-property/vlax-invoke -- only .NET (or
    /// C++ using the vtable directly) can call them.
    lisp_accessible: bool,
    members: Vec<MemberReport>,
}

#[derive(Serialize)]
struct MemberReport {
    /// "method" | "get" | "put" | "putref" | "const" | "field"
    kind: String,
    name: String,
    /// Full C-style signature -- useful for .NET devs cross-checking a
    /// TlbImp-generated interop assembly.
    signature: String,
    /// Ready-to-paste AutoLISP call using vlax-invoke / vlax-get-property /
    /// vlax-put-property, e.g. (vlax-invoke obj 'Move fromPt toPt). Only
    /// populated for members of a lisp_accessible type.
    lisp_example: Option<String>,
}

fn to_wide(s: &str) -> Vec<u16> {
    s.encode_utf16().chain(std::iter::once(0)).collect()
}

fn bstr_to_string(b: &BSTR) -> String {
    if b.is_empty() { String::new() } else { b.to_string() }
}

/// Loads a type library from a .tlb file, or from an embedded TYPELIB
/// resource inside a DLL/OCX/EXE (LoadTypeLibEx handles both transparently).
fn load_typelib(path: &Path) -> Result<ITypeLib> {
    let wide = to_wide(&path.to_string_lossy());
    unsafe {
        LoadTypeLibEx(PCWSTR(wide.as_ptr()), REGKIND_NONE)
            .with_context(|| format!("LoadTypeLibEx failed for {}", path.display()))
    }
}

fn typekind_name(k: TYPEKIND) -> &'static str {
    match k.0 {
        0 => "enum",
        1 => "record",
        2 => "module",
        3 => "interface",
        4 => "dispinterface",
        5 => "coclass",
        6 => "alias",
        7 => "union",
        _ => "unknown",
    }
}

fn invkind_prefix(inv: INVOKEKIND) -> &'static str {
    match inv.0 {
        1 => "",           // INVOKE_FUNC (plain method)
        2 => "get_",       // INVOKE_PROPERTYGET
        4 => "put_",       // INVOKE_PROPERTYPUT
        8 => "putref_",    // INVOKE_PROPERTYPUTREF
        _ => "",
    }
}

/// Per-ITypeInfo cache: href -> resolved type name. Referenced (imported)
/// type names are re-requested for nearly every parameter/return value in
/// a typelib as large as AeccXLand's, and GetRefTypeInfo/GetDocumentation
/// are real COM calls -- caching them here is what keeps a multi-hundred
/// type library from taking minutes instead of seconds.
type RefCache = HashMap<u32, String>;

/// Best-effort VARTYPE -> readable type name (handles the common cases seen
/// in AECC/Autodesk typelibs: primitives, BSTR, VARIANT, IDispatch/IUnknown,
/// SAFEARRAY, pointers, and user-defined types resolved via the owning
/// ITypeInfo's ref-type table).
unsafe fn type_desc_to_string(
    info: &ITypeInfo,
    tdesc: &windows::Win32::System::Com::TYPEDESC,
    cache: &mut RefCache,
) -> String {
    use windows::Win32::System::Variant::*;
    let vt = tdesc.vt;
    match vt.0 as i32 {
        x if x == VT_VOID.0 as i32 => "void".into(),
        x if x == VT_I2.0 as i32 => "i16".into(),
        x if x == VT_I4.0 as i32 => "i32".into(),
        x if x == VT_I8.0 as i32 => "i64".into(),
        x if x == VT_R4.0 as i32 => "f32".into(),
        x if x == VT_R8.0 as i32 => "f64".into(),
        x if x == VT_CY.0 as i32 => "CURRENCY".into(),
        x if x == VT_DATE.0 as i32 => "DATE".into(),
        x if x == VT_BSTR.0 as i32 => "BSTR".into(),
        x if x == VT_DISPATCH.0 as i32 => "IDispatch*".into(),
        x if x == VT_UNKNOWN.0 as i32 => "IUnknown*".into(),
        x if x == VT_ERROR.0 as i32 => "SCODE".into(),
        x if x == VT_BOOL.0 as i32 => "VARIANT_BOOL".into(),
        x if x == VT_VARIANT.0 as i32 => "VARIANT".into(),
        x if x == VT_UI1.0 as i32 => "u8".into(),
        x if x == VT_I1.0 as i32 => "i8".into(),
        x if x == VT_UI2.0 as i32 => "u16".into(),
        x if x == VT_UI4.0 as i32 => "u32".into(),
        x if x == VT_UI8.0 as i32 => "u64".into(),
        x if x == VT_INT.0 as i32 => "int".into(),
        x if x == VT_UINT.0 as i32 => "uint".into(),
        x if x == VT_HRESULT.0 as i32 => "HRESULT".into(),
        x if x == VT_LPSTR.0 as i32 => "LPSTR".into(),
        x if x == VT_LPWSTR.0 as i32 => "LPWSTR".into(),
        x if x == VT_PTR.0 as i32 => {
            let inner = &*tdesc.Anonymous.lptdesc;
            format!("{}*", type_desc_to_string(info, inner, cache))
        }
        x if x == VT_SAFEARRAY.0 as i32 || x == VT_CARRAY.0 as i32 => {
            let inner = &*tdesc.Anonymous.lptdesc;
            format!("SAFEARRAY({})", type_desc_to_string(info, inner, cache))
        }
        x if x == VT_USERDEFINED.0 as i32 => {
            let href = tdesc.Anonymous.hreftype;
            if let Some(cached) = cache.get(&href) {
                return cached.clone();
            }
            let resolved = match info.GetRefTypeInfo(href) {
                Ok(ref_info) => {
                    let mut sub_cache = RefCache::new();
                    if let Ok((name, _, _, _)) = get_documentation(&ref_info, -1, &mut sub_cache) {
                        name
                    } else {
                        "UserDefined".into()
                    }
                }
                Err(_) => "UserDefined".into(),
            };
            cache.insert(href, resolved.clone());
            resolved
        }
        _ => format!("VT({})", vt.0),
    }
}

fn get_documentation(
    info: &ITypeInfo,
    memid: i32,
    _cache: &mut RefCache,
) -> Result<(String, String, u32, String)> {
    unsafe {
        let mut name = BSTR::default();
        let mut doc = BSTR::default();
        let mut ctx: u32 = 0;
        let mut helpfile = BSTR::default();
        info.GetDocumentation(
            memid,
            Some(&mut name),
            Some(&mut doc),
            &mut ctx,
            Some(&mut helpfile),
        )?;
        Ok((bstr_to_string(&name), bstr_to_string(&doc), ctx, bstr_to_string(&helpfile)))
    }
}

fn get_lib_documentation(lib: &ITypeLib) -> Result<(String, String)> {
    unsafe {
        let mut name = BSTR::default();
        let mut doc = BSTR::default();
        let mut ctx: u32 = 0;
        lib.GetDocumentation(-1, Some(&mut name), Some(&mut doc), &mut ctx, None)?;
        Ok((bstr_to_string(&name), bstr_to_string(&doc)))
    }
}

unsafe fn dump_func(info: &ITypeInfo, fd: &FUNCDESC, cache: &mut RefCache, lisp_accessible: bool) -> MemberReport {
    let (name, _, _, _) = get_documentation(info, fd.memid, cache).unwrap_or_default();
    let kind_str = match fd.invkind.0 {
        2 => "get",
        4 => "put",
        8 => "putref",
        _ => "method",
    };
    let prefix = invkind_prefix(fd.invkind);

    // Parameter names (index 0 is the function itself per GetNames contract)
    let mut names_buf: [BSTR; 32] = Default::default();
    let mut got: u32 = 0;
    let param_names: Vec<String> = if info
        .GetNames(fd.memid, &mut names_buf, &mut got)
        .is_ok()
    {
        names_buf[1..got as usize]
            .iter()
            .map(bstr_to_string)
            .collect()
    } else {
        Vec::new()
    };

    let params: Vec<String> = (0..fd.cParams as usize)
        .map(|i| {
            let elem = &*fd.lprgelemdescParam.add(i);
            let ty = type_desc_to_string(info, &elem.tdesc, cache);
            let pname = param_names.get(i).cloned().unwrap_or_else(|| format!("p{i}"));
            format!("{ty} {pname}")
        })
        .collect();

    let ret_ty = type_desc_to_string(info, &fd.elemdescFunc.tdesc, cache);
    let signature = format!("{ret_ty} {prefix}{name}({})", params.join(", "));

    // QueryInterface/AddRef/Release come from IUnknown; GetTypeInfoCount/
    // GetTypeInfo/GetIDsOfNames/Invoke come from IDispatch. Every COM
    // interface inherits these, but AutoLISP never calls them directly --
    // vlax-invoke/vlax-get-property/vlax-put-property already go through
    // IDispatch::Invoke under the hood. Don't suggest calling them from LISP.
    const COM_BOILERPLATE: [&str; 7] = [
        "QueryInterface",
        "AddRef",
        "Release",
        "GetTypeInfoCount",
        "GetTypeInfo",
        "GetIDsOfNames",
        "Invoke",
    ];
    let is_boilerplate = COM_BOILERPLATE.contains(&name.as_str());

    let lisp_example = if lisp_accessible && !is_boilerplate {
        let lisp_args: String = param_names
            .iter()
            .map(|p| format!(" {}", p.to_lowercase()))
            .collect();
        Some(match kind_str {
            "get" => format!("(vlax-get-property obj '{name})"),
            "put" | "putref" => format!(
                "(vlax-put-property obj '{name} {})",
                param_names.first().map(|p| p.to_lowercase()).unwrap_or_else(|| "value".into())
            ),
            _ => format!("(vlax-invoke obj '{name}{lisp_args})"),
        })
    } else {
        None
    };

    MemberReport { kind: kind_str.to_string(), name, signature, lisp_example }
}

unsafe fn dump_var(info: &ITypeInfo, vd: &VARDESC, cache: &mut RefCache, lisp_accessible: bool) -> MemberReport {
    let (name, _, _, _) = get_documentation(info, vd.memid, cache).unwrap_or_default();
    let ty = type_desc_to_string(info, &vd.elemdescVar.tdesc, cache);
    let is_const = vd.varkind == VARKIND(2);
    let kind_str = if is_const { "const" } else { "field" };
    let signature = if is_const {
        format!("const {ty} {name}")
    } else {
        format!("{ty} {name}")
    };
    let lisp_example = if lisp_accessible && !is_const {
        Some(format!("(vlax-get-property obj '{name})"))
    } else {
        None
    };
    MemberReport { kind: kind_str.to_string(), name, signature, lisp_example }
}

unsafe fn dump_type(lib: &ITypeLib, index: u32) -> Result<TypeReport> {
    let info: ITypeInfo = lib.GetTypeInfo(index)?;
    let mut cache = RefCache::new();
    let (name, _, _, _) = get_documentation(&info, -1, &mut cache)?;
    let attr_ptr: *mut TYPEATTR = info.GetTypeAttr()?;
    let attr = &*attr_ptr;
    let kind = typekind_name(attr.typekind);
    let guid = format!("{:?}", attr.guid);

    // TYPEFLAG_FDUAL = 0x0100. Dispinterfaces (kind == 4) are always callable
    // via IDispatch::Invoke; "dual" interfaces (custom vtable + IDispatch,
    // flag set) are also callable. A plain vtable-only "custom" interface
    // has neither and is invisible to AutoLISP/VBA -- .NET/C++ only.
    const TYPEFLAG_FDUAL: u16 = 0x0100;
    let lisp_accessible = attr.typekind.0 == 4 || (attr.wTypeFlags & TYPEFLAG_FDUAL) != 0;

    let mut members = Vec::new();

    for i in 0..attr.cFuncs {
        if let Ok(fd_ptr) = info.GetFuncDesc(i as u32) {
            members.push(dump_func(&info, &*fd_ptr, &mut cache, lisp_accessible));
            info.ReleaseFuncDesc(fd_ptr);
        }
    }

    for i in 0..attr.cVars {
        if let Ok(vd_ptr) = info.GetVarDesc(i as u32) {
            members.push(dump_var(&info, &*vd_ptr, &mut cache, lisp_accessible));
            info.ReleaseVarDesc(vd_ptr);
        }
    }

    info.ReleaseTypeAttr(attr_ptr);

    Ok(TypeReport {
        name,
        kind: kind.to_string(),
        guid,
        lisp_accessible,
        members,
    })
}

fn dump_lib(path: &Path, quiet: bool) -> Result<LibReport> {
    unsafe {
        let lib = load_typelib(path)?;
        let (lib_name, help_string) = get_lib_documentation(&lib).unwrap_or_default();

        let count = lib.GetTypeInfoCount();
        let mut types = Vec::with_capacity(count as usize);
        for i in 0..count {
            if !quiet && (i % 25 == 0 || i + 1 == count) {
                eprint!("\r  {} : {}/{} types", lib_name, i + 1, count);
                let _ = std::io::stderr().flush();
            }
            if let Ok(t) = dump_type(&lib, i) {
                types.push(t);
            }
        }
        if !quiet && count > 0 {
            eprintln!();
        }

        Ok(LibReport {
            file: path.display().to_string(),
            lib_name,
            help_string,
            types,
        })
    }
}

fn write_output(text: &str, out: &Option<PathBuf>) -> Result<()> {
    match out {
        Some(p) => {
            fs::write(p, text).with_context(|| format!("writing {}", p.display()))?;
            eprintln!("Wrote {}", p.display());
        }
        None => println!("{text}"),
    }
    Ok(())
}

fn main() -> Result<()> {
    let cli = Cli::parse();

    unsafe {
        let _ = windows::Win32::System::Com::CoInitializeEx(
            None,
            windows::Win32::System::Com::COINIT_APARTMENTTHREADED,
        );
    }

    match cli.command {
        Commands::Inspect { path, out, quiet, lisp_only } => {
            let mut report = dump_lib(&path, quiet)?;
            if lisp_only {
                report.types.retain(|t| t.lisp_accessible);
            }
            let text = serde_json::to_string_pretty(&report)?;
            write_output(&text, &out)?;
        }
        Commands::Scan { dir, out, quiet, lisp_only } => {
            let exts = ["tlb", "dll", "ocx", "olb"];
            let mut reports = Vec::new();

            for entry in walkdir::WalkDir::new(&dir)
                .into_iter()
                .filter_map(|e| e.ok())
                .filter(|e| e.file_type().is_file())
            {
                let p = entry.path();
                let ext = p
                    .extension()
                    .and_then(|e| e.to_str())
                    .unwrap_or("")
                    .to_lowercase();
                if !exts.contains(&ext.as_str()) {
                    continue;
                }
                if let Ok(mut r) = dump_lib(p, quiet) {
                    if lisp_only {
                        r.types.retain(|t| t.lisp_accessible);
                    }
                    if !r.types.is_empty() {
                        if !quiet {
                            eprintln!("[ok]   {} ({} types)", p.display(), r.types.len());
                        }
                        reports.push(r);
                    }
                }
            }

            let text = serde_json::to_string_pretty(&reports)?;
            write_output(&text, &out)?;
            if !quiet {
                eprintln!("Found {} type libraries under {}", reports.len(), dir.display());
            }
        }
    }

    Ok(())
}
