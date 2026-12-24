# stdCOMBridge (experimental)

Import [stdCOMBridge.bas](../src/stdCOMBridge.bas) into a disposable Windows
x64 VBA project. There is no startup call, add-in, extra reference or type
library to register. The module builds its COM tables on the first call.
It uses the built-in OLE Automation reference for `IUnknown`.

**Lifetime matters.** Use local variables on the VBA thread. Release every
proxy and cursor before resetting, editing or unloading the project. Never
use `End` with live references, store a proxy in its own handler or pass it
to a consumer that can retain it beyond the macro. A stale callback can
crash Office. Test with saved work and a disposable document first.

## Try both interfaces

Import [stdCOMBridgeExample.cls](../tests/stdCOMBridgeExample.cls) as well.
Run this procedure from a standard module in the same project.

```vb
Public Sub Demo()
  Dim squares As New stdCOMBridgeExample, x As Variant
  For Each x In squares
    Debug.Print x                         '1, 4, 9, 16
  Next

  Dim dynamic As Object
  Set dynamic = stdCOMBridge.CreateDispatch(squares, enumerable:=True)
  Debug.Print dynamic.Power(2, 3)          '8
  dynamic.Count = 3
  For Each x In dynamic
    Debug.Print x                         '1, 4, 9
  Next
End Sub
```

The example class has no public `Power` method or `Count` property. Its
callbacks define those names at run time. Both loops compute one square at a
time. Each loop has its own cursor, including nested loops. `Exit For` stops
production immediately.

## Make a class iterable

For a class called `Squares`, this is enough to use the dispatch route.
Paste it into the class editor.

```vb
Public Function EnumNext(ByVal index As Long, ByRef item As Variant) As Boolean
  If index >= 4 Then Exit Function
  item = (index + 1) ^ 2
  EnumNext = True
End Function
```

```vb
'In a standard module
Public Sub TrySquares()
  Dim s As New Squares, it As Object, x As Variant
  Set it = stdCOMBridge.CreateDispatch(s, enumerable:=True)
  For Each x In it
    Debug.Print x
  Next
End Sub
```

For `For Each x In s` directly, add this property to the **exported** class
file and reimport it. The VBE hides the attribute line and rejects it if
pasted into the code editor. The example class already contains it.

```vb
Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
  Set NewEnum = stdCOMBridge.CreateEnumerator(Me)
End Property
```

The handler gets a zero-based index and a fresh Variant. Return True for a
value (including Empty, Null, an array or an object), False for exhaustion.
Use `Set item = ...` for objects. Implement repeatable access by index.
`Skip` calls the handler and discards values. `Clone` copies the current
index, and `Reset` rewinds it. Cursors share the handler and see live
changes. Neither operation snapshots data or rolls back handler side effects.

## Define late-bound members

`CreateDispatch(handler, enumerable:=False)` returns a separate object with
its own COM identity. Declare the variable `As Object`. Provide public
callbacks for named members as in the example class.

- `DispatchGetID(ByVal name As String) As Long` receives a lower-case name.
  Return a stable member ID or -1 for unknown names. ID 0 is the default
  member. With `enumerable:=True`, the bridge handles ID -4 and
  `_NewEnum` itself. Enumeration alone needs only `EnumNext`.
- `DispatchInvoke(ByVal id As Long, ByVal flags As Long, ByVal args As Variant, ByRef result As Variant) As Long`
  receives a zero-based array of positional arguments in source order.
  With no arguments, `UBound(args)` is -1. For assignments the value is
  last. Test the flag bits with `And` against `VbMethod`, `VbGet`,
  `VbLet` or `VbSet`. A caller can combine method and get. Assign or
  `Set` the result and return 0 on success or a failing HRESULT on error.

The dispatch implementation reports zero type information entries. It
accepts positional arguments and the property-put marker. It does not
implement general named arguments, ByRef write-back, locale-specific
binding or rich exception information. Unexpected handler errors become
`E_FAIL`. A failed enumeration batch clears partial output and keeps its
original index. Counts and indices must fit a signed VBA Long.

## What the compiler rejected

In separate disposable Excel projects, `Implements stdole.IEnumVARIANT`
failed with an unsupported method type and `Implements stdole.IDispatch`
failed with a restricted interface or unsupported Automation type.
The installed stdole 2.0 metadata includes unsigned 32-bit counts for
`IEnumVARIANT` and marks all four `IDispatch` methods restricted.
These observations do not establish a single compiler switch. Startup
code cannot run before its own project compiles.

The module leaves the compiler and the class's existing interfaces alone.
It uses VBA `AddressOf` callbacks in a standard module for the three
`IUnknown` slots and four interface-specific slots. A dispatch object
returns a fresh cursor through DISPID -4. The cursor can return the
distinct HRESULTs `S_OK` and `S_FALSE` for full and partial requests.
See Microsoft's [Implements restrictions](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/bad-interface-for-implements-interface-is-not-derived-from-iunknown),
[enumeration model](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/automat/implementing-the-ienumvariant-interface)
and [Next contract](https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-oaut/ba5dded9-503a-4c29-8841-38174de2295d).

## Regression tests

Run from the repository root with the [Office test runner](../Tools/Testing/README.md).

```powershell
python Tools/Testing/run.py --suite stdCOMBridge --host Excel
python Tools/Testing/run.py --suite stdCOMBridge --host Word
```
