Attribute VB_Name = "stdCOMBridge"
'@module
'@description Expose a VBA handler through an independent IEnumVARIANT or IDispatch pointer on Windows x64.
'@aidate 2026-12-24
'@aidesc Codex wrote the COM adapters, callback contracts and lifetime management.
'@remark Experimental. Keep every reference on the VBA thread and release it before project reset or unload.
'@remark AddressOf requires a standard module. No startup code, type library registration or VBOM access is needed.
'@remark Import tests/stdCOMBridgeExample.cls to preserve NewEnum's hidden VB_UserMemId = -4. Put the Test.bas procedures in a standard module.
'@remark To recreate the class below, save everything from VERSION 1.0 CLASS through the end of the example as stdCOMBridgeExample.cls with CRLF line endings, then import it. The VBE hides Attribute lines.
'@remark When copying from this module's comments, remove one leading apostrophe per line inside the code fence.
'@example ```vb
''Test.bas
'Public Sub DemoLazyEnumeration()
'  Dim squares As New stdCOMBridgeExample, item As Variant
'  For Each item In squares
'    Debug.Print item                      '1, 4
'    If item = 4 Then Exit For
'  Next
'  Debug.Print squares.Reads               '2 items requested
'End Sub
'
'Public Sub DemoBridgeDispatch()
'  Dim obj As Object
'  Set obj = stdCOMBridge.CreateDispatch(New stdCOMBridgeExample)
'  Debug.Print obj.Power(2, 3)             '8
'  obj.Count = 3
'  Debug.Print obj.Count                   '3
'End Sub
'
'Public Sub DemoEnumerableDispatch()
'  Dim obj As Object, item As Variant
'  Set obj = stdCOMBridge.CreateDispatch(New stdCOMBridgeExample, enumerable:=True)
'  obj.Count = 3
'  For Each item In obj
'    Debug.Print obj.Power(item, 2)        '1, 16, 81
'  Next
'End Sub
'
''stdCOMBridgeExample.cls
'VERSION 1.0 CLASS
'BEGIN
'  MultiUse = -1
'END
'Attribute VB_Name = "stdCOMBridgeExample"
'Attribute VB_GlobalNameSpace = False
'Attribute VB_Creatable = False
'Attribute VB_PredeclaredId = False
'Attribute VB_Exposed = False
'Option Explicit
'
'Private Type TThis
'  Count As Long
'  Reads As Long
'End Type
'Private This As TThis
'
'Private Sub Class_Initialize()
'  This.Count = 4
'End Sub
'
''Allow For Each directly on an instance of this class.
'Public Property Get NewEnum() As IUnknown
'Attribute NewEnum.VB_UserMemId = -4
'  Set NewEnum = stdCOMBridge.CreateEnumerator(Me)
'End Property
'
''Get the number of requests including end-of-sequence probes.
'Public Property Get Reads() As Long
'  Reads = This.Reads
'End Property
'
''Produce the item at a zero-based index on demand.
'Public Function EnumNext(ByVal index As Long, ByRef item As Variant) As Boolean
'  This.Reads = This.Reads + 1
'  If index >= This.Count Then Exit Function
'  item = (index + 1) ^ 2
'  EnumNext = True
'End Function
'
''Map a lower-case name to a stable DISPID.
'Public Function DispatchGetID(ByVal name As String) As Long
'  Select Case name
'    Case "power": DispatchGetID = 1
'    Case "count": DispatchGetID = 2
'    Case Else: DispatchGetID = -1
'  End Select
'End Function
'
''Handle positional arguments in VBA order and return an HRESULT.
'Public Function DispatchInvoke(ByVal id As Long, ByVal flags As Long, ByVal args As Variant, ByRef result As Variant) As Long
'  Const BadCount As Long = &H8002000E
'  Const MissingMember As Long = &H80020003
'  Select Case id
'    Case 1
'      If (flags And VbMethod) = 0 Then DispatchInvoke = MissingMember: Exit Function
'      If UBound(args) <> 1 Then DispatchInvoke = BadCount: Exit Function
'      result = args(0) ^ args(1)
'    Case 2
'      If flags And VbLet Then
'        If UBound(args) <> 0 Then DispatchInvoke = BadCount: Exit Function
'        This.Count = args(0)
'      ElseIf flags And VbGet Then
'        If UBound(args) <> -1 Then DispatchInvoke = BadCount: Exit Function
'        result = This.Count
'      Else
'        DispatchInvoke = MissingMember
'      End If
'    Case Else
'      DispatchInvoke = MissingMember
'  End Select
'End Function
'```

Option Explicit
Option Private Module

#If Win64 And Not Mac Then
Private Declare PtrSafe Function CoTaskMemAlloc Lib "ole32" (ByVal size As LongPtr) As LongPtr
Private Declare PtrSafe Sub CoTaskMemFree Lib "ole32" (ByVal memory As LongPtr)
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal dest As LongPtr, ByVal source As LongPtr, ByVal size As LongPtr)
Private Declare PtrSafe Sub ZeroMemory Lib "kernel32" Alias "RtlZeroMemory" (ByVal dest As LongPtr, ByVal size As LongPtr)
Private Declare PtrSafe Sub VariantInit Lib "oleaut32" (ByVal dest As LongPtr)
Private Declare PtrSafe Function VariantClear Lib "oleaut32" (ByVal dest As LongPtr) As Long
Private Declare PtrSafe Function VariantCopy Lib "oleaut32" (ByVal dest As LongPtr, ByVal source As LongPtr) As Long
Private Declare PtrSafe Function VariantCopyInd Lib "oleaut32" (ByVal dest As LongPtr, ByVal source As LongPtr) As Long
Private Declare PtrSafe Function lstrlenW Lib "kernel32" (ByVal text As LongPtr) As Long

Private Const PTR_BYTES As Long = 8
Private Const VARIANT_BYTES As Long = 24
Private Const IID_ENUM As Long = &H20404
Private Const IID_DISPATCH As Long = &H20400
Private Const S_FALSE As Long = 1
Private Const E_NOINTERFACE As Long = &H80004002
Private Const E_POINTER As Long = &H80004003
Private Const E_FAIL As Long = &H80004005
Private Const E_INVALIDARG As Long = &H80070057
Private Const DISP_E_UNKNOWNINTERFACE As Long = &H80020001
Private Const DISP_E_MEMBERNOTFOUND As Long = &H80020003
Private Const DISP_E_UNKNOWNNAME As Long = &H80020006
Private Const DISP_E_NONAMEDARGS As Long = &H80020007
Private Const DISP_E_BADINDEX As Long = &H8002000B
Private Const DISP_E_BADPARAMCOUNT As Long = &H8002000E

Private Type TGuid
  Part1 As Long
  Part2 As Long
  Part3 As Long
  Part4 As Long
End Type

Private Type TThis
  Table As LongPtr
  References As Long
  InterfaceId As Long
  Handler As Object
  Position As Long
  Enumerable As Boolean
  Busy As Boolean
End Type

Private Type TParams
  Values As LongPtr
  Names As LongPtr
  Count As Long
  Named As Long
End Type

'Create a fresh zero-based cursor for a NewEnum property with VB_UserMemId = -4.
'@param handler - Provides Public Function EnumNext(ByVal index As Long, ByRef item As Variant) As Boolean.
'@returns IUnknown - A cursor implementing IEnumVARIANT. False from EnumNext ends the sequence.
'@example Set NewEnum = stdCOMBridge.CreateEnumerator(Me)
Public Function CreateEnumerator(ByVal handler As Object) As IUnknown
  Dim p As LongPtr
  p = Allocate(handler, IID_ENUM)
  CopyMemory VarPtr(CreateEnumerator), VarPtr(p), PTR_BYTES
End Function

'Create a late-bound object with member names and behavior supplied by a VBA class.
'@param handler - Provides DispatchGetID(name) and DispatchInvoke(id, flags, args, result). See docs/stdCOMBridge.md.
'@param enumerable - If True, reserve DISPID -4 for a fresh cursor over handler.EnumNext on each For Each.
'@returns Object - An independent IDispatch object holding a strong reference to handler.
'@example Set proxy = stdCOMBridge.CreateDispatch(Me, enumerable:=True)
Public Function CreateDispatch(ByVal handler As Object, Optional ByVal enumerable As Boolean = False) As Object
  Dim p As LongPtr
  p = Allocate(handler, IID_DISPATCH, enumerable)
  CopyMemory VarPtr(CreateDispatch), VarPtr(p), PTR_BYTES
End Function

Private Function CallbackAddress(ByVal p As LongPtr) As LongPtr
  CallbackAddress = p
End Function

Private Function Allocate(ByVal handler As Object, ByVal interfaceId As Long, Optional ByVal enumerable As Boolean, Optional ByVal position As Long) As LongPtr
  If handler Is Nothing Then Err.Raise 5, "stdCOMBridge", "A handler is required."
  Static cursor(0 To 6) As LongPtr, dispatch(0 To 6) As LongPtr
  If cursor(0) = 0 Then
    cursor(0) = CallbackAddress(AddressOf QueryInterface)
    cursor(1) = CallbackAddress(AddressOf AddRef)
    cursor(2) = CallbackAddress(AddressOf Release)
    cursor(3) = CallbackAddress(AddressOf EnumNext)
    cursor(4) = CallbackAddress(AddressOf EnumSkip)
    cursor(5) = CallbackAddress(AddressOf EnumReset)
    cursor(6) = CallbackAddress(AddressOf EnumClone)
    dispatch(0) = cursor(0)
    dispatch(1) = cursor(1)
    dispatch(2) = cursor(2)
    dispatch(3) = CallbackAddress(AddressOf GetTypeInfoCount)
    dispatch(4) = CallbackAddress(AddressOf GetTypeInfo)
    dispatch(5) = CallbackAddress(AddressOf GetIDsOfNames)
    dispatch(6) = CallbackAddress(AddressOf Invoke)
  End If

  Dim state As TThis
  If interfaceId = IID_ENUM Then
    state.Table = VarPtr(cursor(0))
  Else
    state.Table = VarPtr(dispatch(0))
  End If
  state.InterfaceId = interfaceId
  state.References = 1
  state.Position = position
  state.Enumerable = enumerable
  Set state.Handler = handler
  Allocate = CoTaskMemAlloc(LenB(state))
  If Allocate = 0 Then Err.Raise 7, "stdCOMBridge"
  'Transfer the owned reference to the heap. Release will drop it exactly once.
  CopyMemory Allocate, VarPtr(state), LenB(state)
  ZeroMemory VarPtr(state), LenB(state)
End Function

Private Function QueryInterface(ByRef self As TThis, ByRef iid As TGuid, ByVal output As LongPtr) As Long
  If output = 0 Then QueryInterface = E_POINTER: Exit Function
  If VarPtr(iid) = 0 Then ZeroMemory output, PTR_BYTES: QueryInterface = E_POINTER: Exit Function
  Dim p As LongPtr
  If iid.Part2 = 0 And iid.Part3 = &HC0 And iid.Part4 = &H46000000 And (iid.Part1 = 0 Or iid.Part1 = self.InterfaceId) Then
    p = VarPtr(self)
    AddRef self
  Else
    QueryInterface = E_NOINTERFACE
  End If
  CopyMemory output, VarPtr(p), PTR_BYTES
End Function

Private Function AddRef(ByRef self As TThis) As Long
  self.References = self.References + 1
  AddRef = self.References
End Function

Private Function Release(ByRef self As TThis) As Long
  self.References = self.References - 1
  Release = self.References
  If Release = 0 Then
    Set self.Handler = Nothing
    CoTaskMemFree VarPtr(self)
  End If
End Function

Private Function EnumNext(ByRef self As TThis, ByVal count As Long, ByVal values As LongPtr, ByVal fetched As LongPtr) As Long
  If fetched <> 0 Then ZeroMemory fetched, 4
  If count <= 0 Then EnumNext = E_INVALIDARG: Exit Function
  If values = 0 Or (fetched = 0 And count <> 1) Then EnumNext = E_POINTER: Exit Function
  EnumNext = Advance(self, count, values, fetched)
End Function

Private Function EnumSkip(ByRef self As TThis, ByVal count As Long) As Long
  EnumSkip = Advance(self, count, 0, 0)
End Function

Private Function Advance(ByRef self As TThis, ByVal count As Long, ByVal values As LongPtr, ByVal fetched As LongPtr) As Long
  If count < 0 Then Advance = E_INVALIDARG: Exit Function
  If self.Busy Then Advance = E_FAIL: Exit Function
  On Error GoTo Failed
  'A callback may drop its caller's last reference while a batch is in progress.
  AddRef self
  self.Busy = True
  Dim n As Long, hr As Long
  Do While n < count
    hr = ReadItem(self, self.Position + n, values)
    If hr < 0 Then GoTo Failed
    If hr = S_FALSE Then Exit Do
    n = n + 1
    If values <> 0 Then values = values + VARIANT_BYTES
  Loop
  self.Position = self.Position + n
  If fetched <> 0 Then CopyMemory fetched, VarPtr(n), 4
  If n < count Then Advance = S_FALSE
Finished:
  self.Busy = False
  Release self
  Exit Function
Failed:
  If hr >= 0 Then hr = E_FAIL
  'On failure roll back the cursor and release any partial output.
  If values <> 0 Then
    Do While n > 0
      values = values - VARIANT_BYTES
      VariantClear values
      n = n - 1
    Loop
  End If
  Advance = hr
  GoTo Finished
End Function

Private Function ReadItem(ByRef self As TThis, ByVal index As Long, ByVal output As LongPtr) As Long
  Dim item As Variant
  If Not CBool(self.Handler.EnumNext(index, item)) Then
    ReadItem = S_FALSE
  ElseIf output <> 0 Then
    VariantInit output
    ReadItem = VariantCopy(output, VarPtr(item))
  End If
End Function

Private Function EnumReset(ByRef self As TThis) As Long
  If self.Busy Then EnumReset = E_FAIL: Exit Function
  self.Position = 0
End Function

Private Function EnumClone(ByRef self As TThis, ByVal output As LongPtr) As Long
  If output = 0 Then EnumClone = E_POINTER: Exit Function
  ZeroMemory output, PTR_BYTES
  On Error GoTo Failed
  Dim p As LongPtr
  p = Allocate(self.Handler, IID_ENUM, position:=self.Position)
  CopyMemory output, VarPtr(p), PTR_BYTES
  Exit Function
Failed:
  EnumClone = E_FAIL
End Function

Private Function GetTypeInfoCount(ByRef self As TThis, ByVal output As LongPtr) As Long
  If output = 0 Then GetTypeInfoCount = E_POINTER: Exit Function
  ZeroMemory output, 4
End Function

Private Function GetTypeInfo(ByRef self As TThis, ByVal index As Long, ByVal locale As Long, ByVal output As LongPtr) As Long
  If output = 0 Then GetTypeInfo = E_POINTER: Exit Function
  ZeroMemory output, PTR_BYTES
  GetTypeInfo = DISP_E_BADINDEX
End Function

Private Function IsNullIID(ByRef iid As TGuid) As Boolean
  If VarPtr(iid) = 0 Then Exit Function
  IsNullIID = (iid.Part1 Or iid.Part2 Or iid.Part3 Or iid.Part4) = 0
End Function

Private Function GetIDsOfNames(ByRef self As TThis, ByRef iid As TGuid, ByVal names As LongPtr, ByVal count As Long, ByVal locale As Long, ByVal ids As LongPtr) As Long
  On Error GoTo Failed
  If Not IsNullIID(iid) Then GetIDsOfNames = DISP_E_UNKNOWNINTERFACE: Exit Function
  If names = 0 Or ids = 0 Then GetIDsOfNames = E_POINTER: Exit Function
  If count < 1 Then GetIDsOfNames = E_INVALIDARG: Exit Function
  Dim i As Long, id As Long, p As LongPtr, member As String
  id = -1
  For i = 0 To count - 1
    CopyMemory ids + 4 * CLngPtr(i), VarPtr(id), 4
  Next
  CopyMemory VarPtr(p), names, PTR_BYTES
  If p = 0 Then GetIDsOfNames = E_POINTER: Exit Function
  member = String$(lstrlenW(p), vbNullChar)
  If LenB(member) Then CopyMemory StrPtr(member), p, LenB(member)
  member = LCase$(member)
  If self.Enumerable And member = "_newenum" Then
    id = -4
  Else
    Dim handler As Object
    Set handler = self.Handler
    id = handler.DispatchGetID(member)
  End If
  CopyMemory ids, VarPtr(id), 4
  If id = -1 Or count > 1 Then GetIDsOfNames = DISP_E_UNKNOWNNAME
  Exit Function
Failed:
  GetIDsOfNames = E_FAIL
End Function

Private Function Invoke(ByRef self As TThis, ByVal id As Long, ByRef iid As TGuid, ByVal locale As Long, ByVal flags As Integer, ByRef params As TParams, ByVal output As LongPtr, ByVal exception As LongPtr, ByVal argError As LongPtr) As Long
  On Error GoTo Failed
  If output <> 0 Then VariantInit output
  If Not IsNullIID(iid) Then Invoke = DISP_E_UNKNOWNINTERFACE: Exit Function
  If VarPtr(params) = 0 Then Invoke = E_POINTER: Exit Function
  If params.Count < 0 Or params.Named < 0 Or params.Named > params.Count Then Invoke = E_INVALIDARG: Exit Function
  If params.Count > 0 And params.Values = 0 Then Invoke = E_POINTER: Exit Function
  If params.Named > 0 Then
    'Property assignments use the named argument DISPID_PROPERTYPUT (-3).
    Dim namedId As Long
    If params.Names = 0 Then Invoke = E_POINTER: Exit Function
    CopyMemory VarPtr(namedId), params.Names, 4
    If params.Named <> 1 Or namedId <> -3 Or (flags And (VbLet Or VbSet)) = 0 Then Invoke = DISP_E_NONAMEDARGS: Exit Function
  End If

  Dim handler As Object, result As Variant, args As Variant, i As Long, hr As Long, sourceIndex As Long
  Set handler = self.Handler
  If self.Enumerable And id = -4 Then
    If (flags And (VbGet Or VbMethod)) = 0 Then Invoke = DISP_E_MEMBERNOTFOUND: Exit Function
    If params.Count <> 0 Then Invoke = DISP_E_BADPARAMCOUNT: Exit Function
    Set result = CreateEnumerator(handler)
  Else
    args = Array()
    If params.Count > 0 Then ReDim args(0 To params.Count - 1)
    For i = 0 To params.Count - 1
      'COM passes arguments right to left, sometimes as VT_BYREF.
      sourceIndex = params.Count - i - 1
      hr = VariantCopyInd(VarPtr(args(i)), params.Values + CLngPtr(sourceIndex) * VARIANT_BYTES)
      If hr < 0 Then
        If argError <> 0 Then CopyMemory argError, VarPtr(sourceIndex), 4
        Invoke = hr
        Exit Function
      End If
    Next
    hr = handler.DispatchInvoke(id, CLng(flags), args, result)
    If hr < 0 Then Invoke = hr: Exit Function
  End If
  Invoke = hr
  If output <> 0 Then
    hr = VariantCopy(output, VarPtr(result))
    If hr < 0 Then Invoke = hr
  End If
  Exit Function
Failed:
  Invoke = E_FAIL
End Function
#End If
