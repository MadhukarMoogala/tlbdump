# tlbdump

A tiny Windows CLI that dumps the contents of a COM type library — every
interface, dispinterface, coclass, enum and record, with full method/property
signatures — to JSON.

Built as a scriptable, non-GUI alternative to `oleview.exe`, which has a
couple of long-standing rough edges when you just want to grep an interface's
members:

- `oleview.exe "<path with spaces>.tlb"` on the command line fails with
  `MK_E_SYNTAX` — its CLI arg parser treats the path as an OLE moniker and
  chokes on spaces.
- Retrying (e.g. via drag-and-drop or a different invocation) can instead hit
  `TYPE_E_CANTLOADLIBRARY` from its legacy loader on some otherwise-valid
  modern typelibs.
- Either way, it's a modal GUI you have to click through — you can't grep it,
  diff two versions of a typelib, or hand a customer a text file.

`tlbdump` calls `LoadTypeLibEx` / `ITypeLib` / `ITypeInfo` directly, works on
`.tlb` files and on DLLs/OCXs with an **embedded** typelib resource (COM
servers commonly ship their typelib as a resource inside the DLL itself,
with no standalone `.tlb`), and prints plain text you can search, diff, or
attach to a support ticket.

## Usage

```powershell
# Inspect a single .tlb, or a DLL/OCX with an embedded typelib resource
tlbdump inspect "C:\Program Files\Common Files\Autodesk Shared\Civil Engineering 139\AeccXLand.tlb" --out AeccXLand.json

# Only emit types an AutoLISP/VBA caller can actually reach (dispinterfaces
# and dual interfaces) -- drops plain vtable-only interfaces that LISP can
# never call
tlbdump inspect AeccXLand.tlb --lisp-only --out AeccXLand-lisp.json

# Recursively scan a whole install directory for anything containing a typelib
tlbdump scan "C:\Program Files\Autodesk\AutoCAD 2027\C3D" --out civil3d-typelibs.json
```

Output is always JSON (structured, diffable, greppable with `jq`). Omit
`--out` to print to stdout instead of writing a file. A live progress line
(`libname : n/total types`) is printed to stderr unless `--quiet` is passed
-- useful for large typelibs (Civil 3D's `AeccXLand.tlb` has several hundred
types) so a long-running dump doesn't look hung.

## Reading the output: .NET vs. LISP

A raw member-signature dump is exactly what a .NET developer wants -- it's
what `TlbImp`-generated interop metadata looks like, just as JSON. But it's
not directly useful to an AutoLISP developer, who never sees a vtable or a
C-style signature; they call things through `vlax-get-property` /
`vlax-put-property` / `vlax-invoke`, which only work against **IDispatch**.
So each type and member carries extra fields aimed at that audience:

- `types[].lisp_accessible` -- `true` only for **dispinterfaces** and
  **dual** interfaces (custom vtable *plus* IDispatch). A plain
  vtable-only ("custom") interface has no IDispatch at all and is
  completely invisible to AutoLISP/VBA/VBScript -- only .NET or C++ calling
  the vtable directly can use it. Use `--lisp-only` to drop everything else.
- `members[].kind` -- `method` / `get` / `put` / `putref` / `const` / `field`.
- `members[].signature` -- the full C-style signature, for cross-checking
  against a TlbImp interop assembly.
- `members[].lisp_example` -- a ready-to-paste AutoLISP call, e.g.
  `(vlax-get-property obj 'Flipped)`, `(vlax-put-property obj 'Flipped value)`,
  or `(vlax-invoke obj 'Move frompoint topoint)`. Present only when the
  owning type is `lisp_accessible`.

## Example

Confirming a COM interface's exact member list, in a form both a .NET dev
and a LISP dev can act on directly (e.g. verifying a support case claim that
a property doesn't exist on an interface):

```powershell
tlbdump inspect AeccXLand.tlb --out out.json
(Get-Content out.json | ConvertFrom-Json).types |
    Where-Object { $_.name -eq 'IAeccLabel' } |
    Select-Object -ExpandProperty members |
    Select-Object kind, name, lisp_example
```

## Build

Requires the Rust toolchain (stable) on Windows.

```powershell
cargo build --release
# binary at target\release\tlbdump.exe
```

## How it works

1. `LoadTypeLibEx(path, REGKIND_NONE)` loads the typelib without touching the
   registry (works for unregistered/standalone `.tlb` files and DLLs alike).
2. Walks `ITypeLib::GetTypeInfoCount` / `GetTypeInfo` for every top-level type
   (interface, dispinterface, coclass, enum, record, union, module, alias).
3. For each type, walks `GetFuncDesc`/`GetVarDesc` to list every method,
   property getter/setter, and constant, resolving parameter/return types
   (including user-defined types and enums) via `ITypeInfo::GetRefTypeInfo`.
4. Renders the collected data as JSON.

## License

MIT
