# Native Implements IEnumVARIANT (experimental)

[stdNativeEnum.bas](../src/stdNativeEnum.bas) enables an ordinary class
module to compile `Implements IEnumVARIANT` against the built-in stdole 2.0
reference. VBA supplies the interface implementation and COM identity.
No additional type library, registry entry, add-in, VBOM access or
[stdCOMBridge](https://github.com/sancarn/stdVBA/blob/experimental/vba-com-interfaces/docs/stdCOMBridge.md) dependency is required.

**Use a disposable Office process.** This experiment targets Windows x64
VBE7 **7.01.1164**. It checks the image fingerprint and two interpreter
entries before enabling. A different build raises an error. Every project
sharing the loaded stdole type information in that process can see the
changes. The return helper depends on undocumented frame layout. Debugging,
editing or interrupting it mid-call could crash Office. Save work first.

## Try it

1. Start a new Office instance with a blank macro-enabled workbook or document.
2. Import the module. In the Immediate window run `Call stdNativeEnum.Enable`.
3. Import [stdNativeSquares.cls](../tests/harnesses/stdNativeEnum/stdNativeSquares.cls).
   Importing the file preserves the hidden `VB_UserMemId = -4` on `NewEnum`.
4. Put the following code in a standard module and run `Demo`.

```vb
Public Sub Demo()
  Dim squares As New stdNativeSquares, e As IEnumVARIANT, x As Variant
  Set e = squares
  For Each x In squares
    Debug.Print x           '1, 4, 9, 16
  Next
End Sub
```

The assignment queries the class for the interface. The loop asks
`NewEnum` for a new instance of that same class, so nested loops have
independent positions. The example supplies all four methods, including
multi-item reads and cloning at the current position.

### Startup in Excel

Put this in `ThisWorkbook` to enable the metadata on each open.

```vb
Private Sub Workbook_Open()
  stdNativeEnum.Enable
End Sub
```

Run setup **before** Debug > Compile or anything that needs the implementing
class. Keep the startup procedure free of declarations referring to that
class. With compile on demand, the starter and class can live in the same
project. If your host compiles the whole project before startup, use a
separate startup project to call `Enable` in the same process first.
Keep a copy of the module in the implementing project for the direct
`EndOfSequence` call.

When all affected projects have finished, run `Call stdNativeEnum.Restore`
to reinstate the original count types and output flags. New compilations
will again reject the interface. Existing compiled bindings can remain
cached. Closing the entire test instance discards the process-local edits.
There is no automatic per-workbook teardown because multiple projects may
share the same metadata.

## Why changing the compiler input works

[The trick's VBCDeclFix](https://github.com/thetrik/VBCDeclFix) distinguishes
compiler acceptance from the interpreter's ability to execute the result.
The two stages also needed separate treatment here.

1. **Compiler.** The stock interface uses unsigned 32-bit counts. Excel
   rejected it for an unsupported type. Changing just the counts exposed a
   second diagnostic about output-only parameters. The module obtains
   `ICreateTypeInfo2` from the loaded stdole `ITypeInfo`, copies the
   descriptors, and replaces only `Next`, `Skip` and `Clone`. Counts become
   signed 32-bit Longs. The output-only fetched count and clone pointer
   become in/out parameters. The IID, argument widths, method order and
   HRESULT return types stay intact. The module never calls
   `SaveAllChanges` or patches compiler code. Use nonnegative counts that
   fit a VBA Long.
2. **Runtime.** In a bounded test, a normal `Exit Sub` after the last item
   kept producing Empty values. VBA's loop requested one item with a null
   fetched-count pointer. It used the HRESULT to detect exhaustion.
   [COM requires S_FALSE for a short read](https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-oaut/ba5dded9-503a-4c29-8841-38174de2295d).
   The normal VBA Sub exit returns zero. On this build, the interpreter's
   Long exit performs the same cleanup and reads its result from the first
   local slot. The helper checks the call site and redirects only the
   suspended caller's next P-code instruction to that exit with a value of 1.
   No executable pages or COM vtables are rewritten.

### Implementing the short return

In each of `IEnumVARIANT_Next` and `IEnumVARIANT_Skip`, declare
`Dim status As Long` **first**, before other locals. For a short request
use the following exact two lines on their own, as in the example.

```vb
Call stdNativeEnum.EndOfSequence(status)
Exit Sub
```

Complete all output writes and position updates before this call.
Use a normal Sub exit for a full request. Check `VarPtr(pceltFetched)`
before writing through that argument. Do not swallow errors from the
helper. A failed short return can turn a finite loop into an infinite one.

## Verification

The opt-in suite runs in a new host process and never imports stdCOMBridge.
It checks native assignment, COM identity, the actual IEnumVARIANT IID,
nested loops, status codes, partial batches, independent clones, reset,
skip, repeated setup/restore and rejection of incompatible return sites.

```powershell
python Tools/Testing/run.py --suite stdNativeEnum --host Excel
python Tools/Testing/run.py --suite stdNativeEnum --host Word
```

On the verified Excel build, a disposable workbook saved with the startup
handler also reopened in a fresh process, recompiled after a class edit
and enumerated all four squares with a sum of 30.
