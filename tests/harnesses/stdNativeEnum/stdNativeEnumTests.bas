Attribute VB_Name = "stdNativeEnumTests"
'@module
'@description Native VBA Implements IEnumVARIANT and COM return status tests.
'@aidate 2026-12-24
'@aidesc Codex wrote the compile-on-demand and native enumeration checks.
Option Explicit
Private Declare PtrSafe Function DispCallFunc Lib "oleaut32" (ByVal instance As LongPtr, ByVal offset As LongPtr, ByVal convention As Long, ByVal returnType As Integer, ByVal count As Long, ByVal types As LongPtr, ByVal pointers As LongPtr, ByRef result As Variant) As Long
Private Declare PtrSafe Sub Move Lib "kernel32" Alias "RtlMoveMemory" (ByVal dest As LongPtr, ByVal source As LongPtr, ByVal size As LongPtr)

'Keep the entry procedure free of references to the implementing class.
Public Sub testAll()
  On Error GoTo Failed
  stdNativeEnum.Enable
  stdNativeEnum.Enable
  stdNativeEnum.Restore
  stdNativeEnum.Restore
  stdNativeEnum.Enable
  TestLoops
  TestInterface
  TestGuard
  stdNativeEnum.Restore
  Exit Sub
Failed:
  Dim number As Long, message As String
  number = Err.Number
  message = Err.Description
  stdNativeEnum.Restore
  Err.Raise number, "stdNativeEnumTests", message
End Sub

'Never redirect the caller past another statement or use an unrelated slot.
Private Sub TestGuard()
  Dim status As Long
  On Error Resume Next
  Call stdNativeEnum.EndOfSequence(status)
  Test.Assert "must be immediately followed by Exit Sub", Err.Number = vbObjectError + 2104
  Err.Clear
  Call WrongLocal
  Test.Assert "must use first local", Err.Number = vbObjectError + 2104
  Err.Clear
  On Error GoTo 0
End Sub

Private Sub WrongLocal()
  Dim first As Long, status As Long
  first = 42
  Call stdNativeEnum.EndOfSequence(status)
  Exit Sub
End Sub

Private Sub TestLoops()
  Dim source As New stdNativeSquares, x As Variant, y As Variant
  Dim n As Long, total As Long
  For Each x In source
    n = n + 1
    If n > 4 Then Err.Raise 5, , "For Each did not terminate"
    Test.Assert "square", x = n ^ 2
  Next
  Test.Assert "exhaustion", n = 4
  n = 0
  For Each x In source
    For Each y In source
      n = n + 1
      If n > 16 Then Err.Raise 5, , "Nested loop did not terminate"
      total = total + x * y
    Next
  Next
  Test.Assert "independent nested cursors", n = 16 And total = 900
End Sub

Private Sub TestInterface()
  Dim s As New stdNativeSquares, cursor As IEnumVARIANT, other As IEnumVARIANT
  Set cursor = s
  Dim p As LongPtr, q As LongPtr, hr As Long, iid(0 To 3) As Long
  Move VarPtr(p), VarPtr(cursor), 8
  Test.Assert "native assignment", p <> 0
  iid(2) = &HC0: iid(3) = &H46000000
  Dim identity As IUnknown, fromClass As IUnknown
  Set fromClass = s
  hr = ComCall(p, 0, VarPtr(iid(0)), VarPtr(identity))
  Test.Assert "same COM identity", hr = 0 And ObjPtr(identity) = ObjPtr(fromClass)
  iid(0) = &H20404
  hr = ComCall(ObjPtr(fromClass), 0, VarPtr(iid(0)), VarPtr(other))
  Test.Assert "real IID_IEnumVARIANT", hr = 0 And Not other Is Nothing
  Set other = Nothing
  Dim items(0 To 2) As Variant, fetched As Long
  hr = ComCall(p, 3, 2&, VarPtr(items(0)), VarPtr(fetched))
  Test.Assert "full batch S_OK", hr = 0 And fetched = 2 And items(0) = 1 And items(1) = 4
  hr = ComCall(p, 6, VarPtr(other))
  Test.Assert "clone S_OK", hr = 0 And Not other Is Nothing
  If other Is Nothing Then Exit Sub
  Move VarPtr(q), VarPtr(other), 8
  Test.Assert "skip S_OK", ComCall(p, 4, 1&) = 0
  Erase items
  hr = ComCall(p, 3, 2&, VarPtr(items(0)), VarPtr(fetched))
  Test.Assert "partial batch S_FALSE", hr = 1 And fetched = 1 And items(0) = 16
  hr = ComCall(p, 3, 1&, VarPtr(items(1)), VarPtr(fetched))
  Test.Assert "end S_FALSE", hr = 1 And fetched = 0
  hr = ComCall(q, 3, 1&, VarPtr(items(1)), CLngPtr(0))
  Test.Assert "independent clone", hr = 0 And items(1) = 9
  Test.Assert "reset S_OK", ComCall(p, 5) = 0
  hr = ComCall(p, 3, 1&, VarPtr(items(2)), CLngPtr(0))
  Test.Assert "restart", hr = 0 And items(2) = 1
  Test.Assert "short skip S_FALSE", ComCall(p, 4, 4&) = 1
End Sub

'Read the actual HRESULTs hidden by normal VBA calls.
Private Function ComCall(ByVal p As LongPtr, ByVal slot As Long, ParamArray args() As Variant) As Long
  Dim types(0 To 2) As Integer, pointers(0 To 2) As LongPtr, result As Variant, i As Long
  For i = 0 To UBound(args)
    types(i) = VarType(args(i))
    pointers(i) = VarPtr(args(i))
  Next
  If DispCallFunc(p, slot * 8, 4, vbLong, UBound(args) + 1, VarPtr(types(0)), VarPtr(pointers(0)), result) <> 0 Then Err.Raise 5
  ComCall = result
End Function
