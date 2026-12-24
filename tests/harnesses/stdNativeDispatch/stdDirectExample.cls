VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "stdDirectExample"
Attribute VB_PredeclaredId = False
'@module
'@description A dynamic property bag with direct late binding through Set obj = instance.
'@aidate 2026-12-24
'@aidesc Codex wrote the direct dispatch example.
Option Explicit
Implements IDispatch

Private Declare PtrSafe Sub Move Lib "kernel32" Alias "RtlMoveMemory" (ByVal dest As LongPtr, ByVal source As LongPtr, ByVal size As LongPtr)
Private Declare PtrSafe Function lstrlenW Lib "kernel32" (ByVal text As LongPtr) As Long
Private Declare PtrSafe Function VariantCopyInd Lib "oleaut32" (ByRef dest As Variant, ByVal source As LongPtr) As Long
Private Declare PtrSafe Function VariantCopy Lib "oleaut32" (ByVal dest As LongPtr, ByRef value As Variant) As Long
Private Declare PtrSafe Sub VariantInit Lib "oleaut32" (ByVal dest As LongPtr)

Private Const BadPointer As Long = &H80004003
Private Const BadCount As Long = &H8002000E
Private Const MissingMember As Long = &H80020003
Private Const UnknownName As Long = &H80020006
Private Const NoNamedArgs As Long = &H80020007
Private Type TParams
  Values As LongPtr
  Names As LongPtr
  Count As Long
  Named As Long
End Type
Private Type TMember
  Name As String
  Value As Variant
End Type
Private Type TThis
  Binding As TDispatchBinding
  Members() As TMember
  Count As Long
End Type
Private This As TThis

Private Sub Class_Initialize()
  stdNativeDispatch.Attach Me, This.Binding
End Sub

Private Sub Class_Terminate()
  stdNativeDispatch.Detach Me, This.Binding
End Sub

'Return the number of names resolved by this instance, including reads.
'@returns Long - Number of distinct names.
Public Property Get Count() As Long
  Count = This.Count
End Property

Private Sub IDispatch_GetTypeInfoCount(ByVal pctinfo As LongLong)
  Dim status As Long
  If pctinfo = 0 Then
    status = BadPointer
    Call stdNativeDispatch.ReturnHResult(status)
    Exit Sub
  End If
  Dim count As Long
  Move pctinfo, VarPtr(count), 4
End Sub

Private Sub IDispatch_GetTypeInfo(ByVal itinfo As Long, ByVal lcid As Long, ByVal pptinfo As LongLong)
  Dim status As Long, emptyPtr As LongPtr
  If pptinfo = 0 Then
    status = BadPointer
  Else
    Move pptinfo, VarPtr(emptyPtr), 8
    status = &H8002000B 'DISP_E_BADINDEX
  End If
  Call stdNativeDispatch.ReturnHResult(status)
  Exit Sub
End Sub

'Names are pointers to zero-terminated Unicode strings. DISPIDs stay stable for the instance.
Private Sub IDispatch_GetIDsOfNames(ByVal riid As LongLong, ByVal rgszNames As LongLong, ByVal cNames As Long, ByVal lcid As Long, ByVal rgdispid As LongLong)
  Dim status As Long
  status = CheckIID(riid)
  If status <> 0 Then GoTo ReturnError
  If rgszNames = 0 Or rgdispid = 0 Then status = BadPointer: GoTo ReturnError
  If cNames < 1 Then status = BadCount: GoTo ReturnError
  Dim id As Long, i As Long, p As LongPtr, member As String
  id = -1
  For i = 0 To cNames - 1
    Move rgdispid + CLngPtr(i) * 4, VarPtr(id), 4
  Next
  Move VarPtr(p), rgszNames, 8
  If p = 0 Then status = BadPointer: GoTo ReturnError
  member = String$(lstrlenW(p), vbNullChar)
  If LenB(member) Then Move StrPtr(member), p, LenB(member)
  member = LCase$(member)
  If cNames <> 1 Or Len(member) = 0 Then status = UnknownName: GoTo ReturnError
  For id = 1 To This.Count
    If This.Members(id).Name = member Then Exit For
  Next
  If id > This.Count Then
    ReDim Preserve This.Members(1 To id)
    This.Members(id).Name = member
    This.Count = id
  End If
  Move rgdispid, VarPtr(id), 4
  Exit Sub
ReturnError:
  Call stdNativeDispatch.ReturnHResult(status)
  Exit Sub
End Sub

Private Sub IDispatch_Invoke(ByVal dispidMember As Long, ByVal riid As LongLong, ByVal lcid As Long, ByVal wFlags As Integer, ByVal pdispparams As LongLong, ByVal pvarResult As LongLong, ByVal pexcepinfo As LongLong, ByVal puArgErr As LongLong)
  Dim status As Long
  If pvarResult <> 0 Then VariantInit pvarResult
  status = CheckIID(riid)
  If status <> 0 Then GoTo ReturnError
  If pdispparams = 0 Then status = BadPointer: GoTo ReturnError
  Dim args As TParams, named As Long
  Move VarPtr(args), pdispparams, LenB(args)
  If args.Count > 0 And args.Values = 0 Then status = BadPointer: GoTo ReturnError
  If args.Named <> 0 Then
    If args.Named <> 1 Or args.Names = 0 Or (wFlags And (VbLet Or VbSet)) = 0 Then status = NoNamedArgs: GoTo ReturnError
    Move VarPtr(named), args.Names, 4
    If named <> -3 Then status = NoNamedArgs: GoTo ReturnError 'DISPID_PROPERTYPUT
  End If
  If dispidMember < 1 Or dispidMember > This.Count Then status = MissingMember: GoTo ReturnError
  If wFlags And (VbLet Or VbSet) Then
    If args.Count <> 1 Then status = BadCount: GoTo ReturnError
    status = VariantCopyInd(This.Members(dispidMember).Value, args.Values)
  Else
    If (wFlags And VbGet) = 0 Then status = MissingMember: GoTo ReturnError
    If args.Count <> 0 Then status = BadCount: GoTo ReturnError
    If pvarResult <> 0 Then status = VariantCopy(pvarResult, This.Members(dispidMember).Value)
  End If
  If status >= 0 Then Exit Sub
ReturnError:
  Call stdNativeDispatch.ReturnHResult(status)
  Exit Sub
End Sub

Private Function CheckIID(ByVal p As LongPtr) As Long
  If p = 0 Then CheckIID = BadPointer: Exit Function
  Dim parts(0 To 1) As LongLong
  Move VarPtr(parts(0)), p, 16
  If (parts(0) Or parts(1)) <> 0 Then CheckIID = &H80020001
End Function
