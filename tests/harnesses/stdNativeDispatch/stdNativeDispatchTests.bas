Attribute VB_Name = "stdNativeDispatchTests"
'@module
'@description Check compiler binding and COM identity for direct and explicit dispatch.
'@aidate 2026-12-24
'@aidesc Codex extended the stdNativeEnumTests COM call pattern to cover both dispatch paths and restoration.
Option Explicit
Private Declare PtrSafe Function DispCallFunc Lib "oleaut32" (ByVal instance As LongPtr, ByVal offset As LongPtr, ByVal convention As Long, ByVal returnType As Integer, ByVal count As Long, ByVal types As LongPtr, ByVal pointers As LongPtr, ByRef result As Variant) As Long

'Keep references to the implementing class out of the startup procedure.
Public Sub testAll()
  On Error GoTo Failed
  stdNativeDispatch.Restore
  stdNativeDispatch.Enable
  stdNativeDispatch.Enable
  stdNativeDispatch.Restore
  stdNativeDispatch.Restore
  stdNativeDispatch.Enable
  TestDispatch
  TestInterfaces
  TestFailures
  TestDirect
  TestRestore
  stdNativeDispatch.Restore
  Exit Sub
Failed:
  Dim number As Long, message As String
  number = Err.Number
  message = Err.Description
  stdNativeDispatch.Restore
  Err.Raise number, "stdNativeDispatchTests", message
End Sub

Private Sub TestDispatch()
  Dim source As New stdDispatchExample, custom As Object, normal As Object
  Set normal = source
  Set custom = stdNativeDispatch.AsDispatch(source)
  Test.Assert "dynamic method", custom.Times7(6) = 42
  Test.Assert "regular interface sees call", normal.Calls = 1
  Dim a As Long: a = 10
  Test.Assert "argument order and ByRef", custom.Subtract(a, 7) = 3
  custom.Offset = 4
  Test.Assert "property get and put", custom.Offset = 4
  Test.Assert "stateful method", custom.Times5(3) = 19
  Test.Assert "computed member name", CallByName(custom, "TIMES" & CStr(23), VbMethod, 2) = 50
  Dim other As Object
  Set other = stdNativeDispatch.AsDispatch(New stdDispatchExample)
  Test.Assert "independent instances", other.Offset = 0
  Set source = Nothing
  Set normal = Nothing
  Test.Assert "view retains instance", custom.Times10(2) = 24
End Sub

Private Sub TestInterfaces()
  Dim source As New stdDispatchExample, custom As Object, typed As IDispatch
  Set typed = source
  Set custom = stdNativeDispatch.AsDispatch(source)
  Dim p As LongPtr, count As Long, hr As Long, info As LongPtr
  p = ObjPtr(custom)
  Test.Assert "literal Implements interface", ObjPtr(typed) = p
  Test.Assert "distinct dispatch views", ObjPtr(source) <> p
  count = -1
  typed.GetTypeInfoCount VarPtr(count)
  Test.Assert "typed method", count = 0
  count = -1
  hr = ComCall(p, 3, VarPtr(count))
  Test.Assert "type count", hr = 0 And count = 0
  hr = ComCall(p, 4, 0&, 0&, VarPtr(info))
  Test.Assert "no type info " & Hex$(hr), hr = &H8002000B And info = 0
  Dim emptyIID(0 To 3) As Long, member As String, namePtr As LongPtr, id As Long
  member = "Times11"
  namePtr = StrPtr(member)
  hr = ComCall(p, 5, VarPtr(emptyIID(0)), VarPtr(namePtr), 1&, 0&, VarPtr(id))
  Test.Assert "dynamic DISPID", hr = 0 And id = 1011
  member = "Unknown"
  namePtr = StrPtr(member)
  hr = ComCall(p, 5, VarPtr(emptyIID(0)), VarPtr(namePtr), 1&, 0&, VarPtr(id))
  Test.Assert "DISP_E_UNKNOWNNAME", hr = &H80020006 And id = -1
  Dim params(0 To 2) As LongPtr
  hr = ComCall(p, 6, 1011&, VarPtr(emptyIID(0)), 0&, CInt(VbMethod), VarPtr(params(0)), CLngPtr(0), CLngPtr(0), CLngPtr(0))
  Test.Assert "DISP_E_BADPARAMCOUNT", hr = &H8002000E
  Dim iid(0 To 3) As Long, identity As IUnknown, original As IUnknown, normal As Object
  iid(2) = &HC0: iid(3) = &H46000000
  Set original = source
  hr = ComCall(p, 0, VarPtr(iid(0)), VarPtr(identity))
  Test.Assert "same IUnknown", hr = 0 And ObjPtr(identity) = ObjPtr(original)
  iid(0) = &H20400
  hr = ComCall(p, 0, VarPtr(iid(0)), VarPtr(normal))
  Test.Assert "standard IID returns default", hr = 0 And ObjPtr(normal) = ObjPtr(source)
End Sub

Private Sub TestFailures()
  Dim source As New stdDispatchExample, custom As Object, normal As Object, result As Variant, number As Long
  Set normal = source
  Set custom = stdNativeDispatch.AsDispatch(source)
  On Error Resume Next
  result = normal.Times7(6)
  number = Err.Number
  Err.Clear
  On Error GoTo 0
  Test.Assert "default has no dynamic method", number = 438
  On Error Resume Next
  result = custom.DoesNotExist
  number = Err.Number
  Err.Clear
  On Error GoTo 0
  Test.Assert "unknown member", number = 438
  On Error Resume Next
  result = custom.Subtract(5)
  number = Err.Number
  Err.Clear
  On Error GoTo 0
  Test.Assert "bad argument count " & number, number = 450
  On Error Resume Next
  Set normal = stdNativeDispatch.AsDispatch(New Collection)
  number = Err.Number
  Err.Clear
  On Error GoTo 0
  Test.Assert "reject unrelated object", number <> 0
  Test.Assert "usable after failure", custom.Times9(2) = 18
End Sub

Private Function ComCall(ByVal p As LongPtr, ByVal slot As Long, ParamArray args() As Variant) As Long
  Dim types(0 To 7) As Integer, pointers(0 To 7) As LongPtr, result As Variant, i As Long
  For i = 0 To UBound(args)
    types(i) = VarType(args(i))
    pointers(i) = VarPtr(args(i))
  Next
  If DispCallFunc(p, slot * 8, 4, vbLong, UBound(args) + 1, VarPtr(types(0)), VarPtr(pointers(0)), result) <> 0 Then Err.Raise 5
  ComCall = result
End Function

Private Sub TestDirect()
  Dim instance As stdDirectExample, obj As Object, secondary As Object, queried As Object
  Set instance = New stdDirectExample
  Set obj = instance
  Test.Assert "same primary pointer", ObjPtr(obj) = ObjPtr(instance)
  obj.Answer = 42
  Test.Assert "direct property", obj.Answer = 42
  Test.Assert "case insensitive", CallByName(obj, "ANSWER", VbGet) = 42
  Dim items As New Collection, retrieved As Object
  Set obj.Children = items
  Set retrieved = obj.Children
  Test.Assert "object property", retrieved Is items
  Test.Assert "typed property", instance.Count = 2
  Set secondary = stdNativeDispatch.AsDispatch(instance)
  Test.Assert "secondary shares state", secondary.Answer = 42 And ObjPtr(secondary) <> ObjPtr(obj)
  Dim typed As IDispatch, rebound As Object
  Set typed = instance
  Set rebound = typed
  Test.Assert "typed interface to Object", rebound.Answer = 42
  Set rebound = Nothing
  Set typed = Nothing
  Dim iid(0 To 3) As Long, hr As Long, n As Long
  iid(0) = &H20400: iid(2) = &HC0: iid(3) = &H46000000
  hr = ComCall(ObjPtr(secondary), 0, VarPtr(iid(0)), VarPtr(queried))
  Test.Assert "standard IID returns attached primary", hr = 0 And ObjPtr(queried) = ObjPtr(instance)
  queried.Answer = 43
  Test.Assert "standard IID custom invoke", obj.Answer = 43
  n = -1
  hr = ComCall(ObjPtr(obj), 3, VarPtr(n))
  Test.Assert "primary type count", hr = 0 And n = 0
  Dim info As LongPtr
  hr = ComCall(ObjPtr(obj), 4, 0&, 0&, VarPtr(info))
  Test.Assert "primary exact HRESULT", hr = &H8002000B And info = 0
  Set queried = Nothing
  Set secondary = Nothing
  Set instance = Nothing
  Test.Assert "direct reference keeps instance alive", obj.Answer = 43
  Dim other As Object, i As Long
  For i = 1 To 100
    Set other = New stdDirectExample
    other.Answer = i
  Next
  Test.Assert "independent instances", other.Answer = 100 And obj.Answer = 43
End Sub

Private Sub TestRestore()
  Dim instance As New stdDispatchExample, obj As Object, other As Object, binding As TDispatchBinding
  Set obj = instance
  Set other = New stdDispatchExample
  On Error GoTo Failed
  stdNativeDispatch.Attach instance, binding
  stdNativeDispatch.Attach instance, binding
  Dim wrongOwner As Long, duplicate As Long, secondBinding As TDispatchBinding
  On Error Resume Next
  stdNativeDispatch.Detach other, binding
  wrongOwner = Err.Number
  Err.Clear
  stdNativeDispatch.Attach instance, secondBinding
  duplicate = Err.Number
  Err.Clear
  On Error GoTo Failed
  Test.Assert "wrong owner rejected", wrongOwner <> 0
  Test.Assert "second binding rejected", duplicate <> 0
  Test.Assert "existing reference uses custom methods", obj.Times7(6) = 42
  Test.Assert "other instance unchanged", other.Calls = 0
  stdNativeDispatch.Detach instance, binding
  stdNativeDispatch.Detach instance, binding
  Test.Assert "existing reference restored", obj.Calls = 1
  Exit Sub
Failed:
  Dim number As Long, message As String
  number = Err.Number
  message = Err.Description
  stdNativeDispatch.Detach instance, secondBinding
  stdNativeDispatch.Detach instance, binding
  Err.Raise number, "TestRestore", message
End Sub
