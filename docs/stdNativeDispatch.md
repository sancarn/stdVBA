# Native VBA dispatch methods (experimental)

[stdNativeDispatch.bas](../src/stdNativeDispatch.bas) lets a class compile
`Implements IDispatch` and supply all four dispatch methods. VBA generates
the methods and manages the object lifetime. There is no helper object,
add-in, external type library or registration.

* **Direct assignment** uses `Attach` in the class initializer. Ordinary
  `Set obj = instance` and COM queries for `IID_IDispatch` then use the
  class's four methods. This requires a private copy of the instance's
  VBA method table.
* **Explicit selection** uses `AsDispatch(instance)` to get the same
  methods through a private IID. With no attachment, VBA keeps its normal
  late binding for the primary interface. Both views share one `IUnknown`.

**Use a disposable Office instance.** Setup changes the meaning of the
type name `IDispatch` for every project sharing the loaded stdole library.
The example was tested in Windows x64 Excel and Word with VBE7 7.01.1164.
Both direct attachment and the exact HRESULT helper check that build.
The helper edits the caller's execution frame. A wrong pointer or incompatible
layout can crash Office. Save work first and avoid interrupting or stepping
through the helper.

## Try direct assignment

1. Import [stdNativeDispatch.bas](../src/stdNativeDispatch.bas).
2. Run `Call stdNativeDispatch.Enable` in the Immediate window before
   compiling the class.
3. Import [stdDirectExample.cls](../tests/harnesses/stdNativeDispatch/stdDirectExample.cls).
4. Run this procedure in a standard module in the same project.

```vb
Public Sub DemoDirect()
  Dim instance As New stdDirectExample, obj As Object
  Set obj = instance
  obj.Answer = 42
  Debug.Print obj.Answer                          '42
  Debug.Print CallByName(obj, "ANSWER", VbGet)    '42
  Debug.Print instance.Count                      '1
End Sub
```

The class has no declared `Answer` property. It assigns a stable DISPID to
each new name, including reads, and supports scalar and object properties.
Reading an unset property returns Empty. The typed `instance.Count` still
calls a regular VBA property. Late-bound `obj.Count` goes through your implementation
like any other name. VBA does **not** fall back to its public members.

To opt your own private class into this behavior, keep all four
`IDispatch_` procedures and add these lifecycle hooks. If the class
already has a `TThis`, add the field there.

```vb
Implements IDispatch

Private Type TThis
  Binding As TDispatchBinding
End Type
Private This As TThis

Private Sub Class_Initialize()
  stdNativeDispatch.Attach Me, This.Binding
End Sub

Private Sub Class_Terminate()
  stdNativeDispatch.Detach Me, This.Binding
End Sub
```

Keep one binding per instance. Never copy, reset or resize it or its
containing structure while attached. The instance points into the array
in that field until `Detach` restores the original table. Release all
references before editing, resetting or unloading the project. Avoid
`End` and the VBE Reset button. Skipping cleanup can crash the host.
`Restore` affects type names only and does not detach live objects.

## Try the explicit view

Use the same setup with
[stdDispatchExample.cls](../tests/harnesses/stdNativeDispatch/stdDispatchExample.cls).
It leaves the default interface untouched.

```vb
Public Sub Demo()
  Dim source As New stdDispatchExample, custom As Object
  Set custom = stdNativeDispatch.AsDispatch(source)
  Debug.Print custom.Times7(6)                         '42
  custom.Offset = 4
  Debug.Print custom.Times5(3)                         '19
  Debug.Print CallByName(custom, "Times" & 23, VbMethod, 2)  '50
  Debug.Print source.Calls                             '4
End Sub
```

The class declares no `Times7`, `Times5` or `Times23` methods. Its
`IDispatch_GetIDsOfNames` parses the numeric suffix, and
`IDispatch_Invoke` computes the result. The example accepts up to three
digits, a two-argument `Subtract` method and a numeric `Offset` property.
It demonstrates positional arguments, ByRef inputs and the special
property-put argument. General named arguments, ByRef write-back and
type information are outside this example.

## Which implementation runs?

| VBA expression | Without Attach | With Attach |
| --- | --- | --- |
| `Dim d As IDispatch: Set d = source` | Typed secondary interface | Typed secondary interface |
| `Dim o As Object: Set o = source` | VBA public members | Custom dispatch |
| `Set o = stdNativeDispatch.AsDispatch(source)` | Custom dispatch | Custom dispatch |
| `Set o = d` or a fresh COM query for IID_IDispatch | VBA public members | Custom dispatch |

For a typed call on the secondary interface, use `d.GetTypeInfoCount VarPtr(n)`
with `n As Long`. Early-bound calls on the class itself work in both cases.

## Excel startup

```vb
Private Sub Workbook_Open()
  stdNativeDispatch.Enable
End Sub
```

Keep references to the class out of the startup procedure. With compile on
demand, the starter can run before the class is compiled. If the host
compiles the entire project first, enable the name from another project in
the same process before loading the class. Call `stdNativeDispatch.Restore`
when all affected projects are finished. It restores the original name
and leaves the private interface in memory as `stdVBACustomDispatch` for
reuse. Closing the test process discards it. Previously compiled bindings
can persist until the next compile. Neither operation saves stdole to disk.

## What the experiment established

Clearing the restricted flags on the original interface and adapting the
parameter types allowed compilation. The four methods still went to VBA's
built-in handlers, and an undeclared member raised error 438. The standard
IID is special both when VBA supplies the methods and when it answers
`QueryInterface`.

The module instead reads the four original descriptors, checks their order
and x64 signatures, and uses `ICreateTypeLib2` to add an IUnknown-derived
interface to the loaded stdole library. Its IID is
`{CD3CE53E-6FA7-4824-B135-0AF13435DF38}`. The module changes only the
copies of the method descriptors. Pointers become ByVal LongLong, unsigned
32-bit values become Long, and the flags word becomes Integer. The custom
type temporarily takes the name `IDispatch` while the original is named
`stdVBAOriginalDispatch`. The original IID and method descriptors remain
intact. `AsDispatch` queries the private IID directly into the Object
return slot. This path leaves object memory and method tables alone.

### How direct assignment works

On the tested build, VBA emits two entries for each implementation
procedure. One adjusts the secondary interface pointer back to the object.
The other expects the primary pointer already supplied by `Set obj = instance`.
`Attach` checks the original table and class metadata and locates each
primary entry by matching the procedure descriptor and receiver offsets.
It copies the table, including its prefix, field accessors and typed
methods, then substitutes the four matching entries in slots 3 through 6.
Only that instance's table pointer changes. VBA's own QueryInterface,
AddRef and Release continue to run. There is no generated machine code
or modification to the shared table or VBE executable.

This uses undocumented layouts. An unrecognized build or a failed
layout check raises an error. The checks cannot guarantee safety.

### Returning errors

A successful Sub returns S_OK. VBA can remap errors raised by `Err.Raise`.
For example, requesting an invalid type-info index returned 0x800A0009
instead of DISP_E_BADINDEX. For exact errors the example uses the same
guarded exit technique as [stdNativeEnum](stdNativeEnum.md). Declare
`Dim status As Long` **first** in the implementing Sub, assign the status,
and finish with these adjacent lines.

```vb
Call stdNativeDispatch.ReturnHResult(status)
Exit Sub
```

The helper requires the verified VBE7 build. Do not call it from an active
error handler. Treat pointer arguments as borrowed for the duration of the
call. See the [Invoke contract](https://learn.microsoft.com/en-us/windows/win32/api/oaidl/nf-oaidl-idispatch-invoke)
for argument order and output ownership.

## Verification

```powershell
python Tools/Testing/run.py --suite stdNativeDispatch --host Excel
python Tools/Testing/run.py --suite stdNativeDispatch --host Word
```

The opt-in tests exercise repeated setup and restoration, native assignment,
COM identity, standard IID selection, direct HRESULTs, generated member
names, property reads and writes, lifetime and error recovery. They also
check the standard IID after attachment, object properties, repeated
construction, ownership checks, isolation between instances and restoration
on a live reference.
