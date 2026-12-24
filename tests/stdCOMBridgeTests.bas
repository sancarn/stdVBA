Attribute VB_Name = "stdCOMBridgeTests"
'@module
'@description Exercise VBA and COM consumers of stdCOMBridge.
'@aidate 2026-12-24
'@aidesc Codex wrote these interface tests.
Option Explicit

#If Win64 And Not Mac Then
Private Declare PtrSafe Function DispCallFunc Lib "oleaut32" (ByVal instance As LongPtr, ByVal offset As LongPtr, ByVal convention As Long, ByVal returnType As Integer, ByVal count As Long, ByVal types As LongPtr, ByVal pointers As LongPtr, ByRef result As Variant) As Long
Public Terminations As Long

Public Sub testAll()
  TestLoops
  TestCursor
  TestDispatch
  TestLifetime
End Sub

Private Sub TestLoops()
  Dim source As New stdCOMBridgeExample, x As Variant, y As Variant, total As Long
  For Each x In source
    Test.Assert "first square", x = 1 And source.Reads = 1
    Exit For
  Next
  Test.Assert "early exit", source.Reads = 1
  For Each x In source
    For Each y In source
      total = total + x * y
    Next
  Next
  Test.Assert "independent cursors", total = 900
  Dim proxy As Object
  Set proxy = stdCOMBridge.CreateDispatch(source, True)
  Test.Assert "dynamic method", proxy.Power(2, 3) = 8
  Dim a As Long: a = 2
  Test.Assert "ByRef input", proxy.Power(a, 4) = 16
  Test.Assert "get", proxy.Count = 4
  proxy.Count = 3
  Test.Assert "put", proxy.Count = 3
  total = 0
  For Each x In proxy
    total = total + x
  Next
  Test.Assert "DISPID_NEWENUM", total = 14
  proxy.Count = 0
  For Each x In proxy
    Test.Assert "empty", False
  Next
  Dim failure As Long
  On Error Resume Next
  x = proxy.UndefinedMember
  failure = Err.Number
  Err.Clear
  On Error GoTo 0
  Test.Assert "unknown member", failure = 438
  On Error Resume Next
  x = proxy.Power(1)
  failure = Err.Number
  Err.Clear
  On Error GoTo 0
  Test.Assert "missing argument", failure = 450
End Sub

'Call vtable slots directly to check HRESULTs, output buffers and identities.
Private Function ComCall(ByVal p As LongPtr, ByVal slot As Long, ParamArray args() As Variant) As Long
  Dim types(0 To 7) As Integer, pointers(0 To 7) As LongPtr, result As Variant, i As Long
  For i = 0 To UBound(args)
    types(i) = VarType(args(i))
    pointers(i) = VarPtr(args(i))
  Next
  If DispCallFunc(p, slot * 8, 4, vbLong, UBound(args) + 1, VarPtr(types(0)), VarPtr(pointers(0)), result) <> 0 Then Err.Raise 5
  ComCall = result
End Function

Private Sub TestCursor()
  Dim source As New stdCOMBridgeExample, cursor As IUnknown, other As IUnknown, copy As IUnknown
  Set cursor = stdCOMBridge.CreateEnumerator(source)
  Dim iid(0 To 3) As Long, p As LongPtr, hr As Long, fetched As Long
  p = ObjPtr(cursor)
  iid(2) = &HC0: iid(3) = &H46000000
  hr = ComCall(p, 0, VarPtr(iid(0)), VarPtr(other))
  Test.Assert "IUnknown identity", hr = 0 And ObjPtr(other) = p
  Set other = Nothing
  iid(0) = &H20404
  hr = ComCall(p, 0, VarPtr(iid(0)), VarPtr(other))
  Test.Assert "IEnumVARIANT", hr = 0 And ObjPtr(other) = p
  Set other = Nothing
  iid(0) = &H20400
  hr = ComCall(p, 0, VarPtr(iid(0)), VarPtr(other))
  Test.Assert "cursor rejects IDispatch", hr = &H80004002 And other Is Nothing
  Dim items(0 To 2) As Variant
  hr = ComCall(p, 3, 2&, VarPtr(items(0)), CLngPtr(0))
  Test.Assert "multi-fetch requires a count", hr = &H80004003
  hr = ComCall(p, 3, 2&, VarPtr(items(0)), VarPtr(fetched))
  Test.Assert "batch", hr = 0 And fetched = 2 And items(0) = 1 And items(1) = 4
  hr = ComCall(p, 6, VarPtr(copy))
  Test.Assert "clone", hr = 0 And ObjPtr(copy) <> p
  If copy Is Nothing Then Exit Sub
  Test.Assert "skip one", ComCall(p, 4, 1&) = 0
  Erase items
  hr = ComCall(p, 3, 2&, VarPtr(items(0)), VarPtr(fetched))
  Test.Assert "partial batch", hr = 1 And fetched = 1 And items(0) = 16
  hr = ComCall(p, 3, 1&, VarPtr(items(1)), VarPtr(fetched))
  Test.Assert "end", hr = 1 And fetched = 0
  hr = ComCall(ObjPtr(copy), 3, 1&, VarPtr(items(1)), CLngPtr(0))
  Test.Assert "independent clone with optional fetched", hr = 0 And items(1) = 9
  Test.Assert "reset", ComCall(p, 5) = 0
  hr = ComCall(p, 3, 1&, VarPtr(items(2)), CLngPtr(0))
  Test.Assert "restart", hr = 0 And items(2) = 1
  Test.Assert "skip past end", ComCall(p, 4, 4&) = 1
End Sub

Private Sub TestDispatch()
  Dim proxy As Object, p As LongPtr, iid(0 To 3) As Long, other As IUnknown, hr As Long
  Set proxy = stdCOMBridge.CreateDispatch(New stdCOMBridgeExample)
  p = ObjPtr(proxy)
  iid(0) = &H20400: iid(2) = &HC0: iid(3) = &H46000000
  hr = ComCall(p, 0, VarPtr(iid(0)), VarPtr(other))
  Test.Assert "IDispatch", hr = 0 And ObjPtr(other) = p
  Set other = Nothing
  iid(0) = &H20404
  hr = ComCall(p, 0, VarPtr(iid(0)), VarPtr(other))
  Test.Assert "dispatch rejects cursor IID", hr = &H80004002 And other Is Nothing
  Dim count As Long: count = -1
  hr = ComCall(p, 3, VarPtr(count))
  Test.Assert "no type information", hr = 0 And count = 0
  hr = ComCall(p, 4, 0&, 0&, VarPtr(other))
  Test.Assert "no type info at index zero", hr = &H8002000B And other Is Nothing
  Test.Assert "case insensitive", CallByName(proxy, "PoWeR", VbMethod, 2, 5) = 32
  Dim params(0 To 2) As LongPtr, value As Variant
  Erase iid
  hr = ComCall(p, 6, -4&, VarPtr(iid(0)), 0&, CInt(VbGet), VarPtr(params(0)), VarPtr(value), CLngPtr(0), CLngPtr(0))
  Test.Assert "default dispatch delegates -4 to the handler", hr = &H80020003 And IsEmpty(value)
End Sub

Private Sub TestLifetime()
  Terminations = 0
  Dim handler As New stdCOMBridgeFixture, proxy As Object, cursor As IUnknown
  Set proxy = stdCOMBridge.CreateDispatch(handler, True)
  Dim payload As New Collection, result As Object, failure As Long
  Set proxy.Payload = payload
  Set result = proxy.Payload
  Test.Assert "property putref and object result", result Is payload
  On Error Resume Next
  proxy.Fail
  failure = Err.Number
  Err.Clear
  On Error GoTo 0
  Test.Assert "failed Invoke", failure <> 0
  Dim value As Variant, n As Long
  For Each value In proxy
    Select Case n
      Case 0: Test.Assert "string", value = "one"
      Case 1: Test.Assert "object", value Is payload
      Case 2: Test.Assert "array", value(1) = 3
      Case 3: Test.Assert "Null", IsNull(value)
      Case 4: Test.Assert "Empty", IsEmpty(value)
    End Select
    n = n + 1
  Next
  Test.Assert "attribute-free enumeration", n = 5
  Set cursor = stdCOMBridge.CreateEnumerator(handler)
  Dim items(0 To 1) As Variant, fetched As Long, hr As Long
  handler.FailSecond = True
  hr = ComCall(ObjPtr(cursor), 3, 2&, VarPtr(items(0)), VarPtr(fetched))
  Test.Assert "rollback on callback error", hr < 0 And fetched = 0 And IsEmpty(items(0))
  handler.FailSecond = False
  Set handler = Nothing
  Set proxy = Nothing
  Test.Assert "cursor retains handler", Terminations = 0
  hr = ComCall(ObjPtr(cursor), 3, 2&, VarPtr(items(0)), VarPtr(fetched))
  Test.Assert "retry batch", hr = 0 And fetched = 2 And items(0) = "one" And items(1) Is payload
  Set cursor = Nothing
  Test.Assert "release handler", Terminations = 1
End Sub
#End If
