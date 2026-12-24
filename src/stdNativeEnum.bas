Attribute VB_Name = "stdNativeEnum"
'@module
'@description Enable Implements IEnumVARIANT against the built-in stdole reference in the current Office process.
'@aidate 2026-12-24
'@aidesc Codex implemented process-local type information edits and the VBE7 S_FALSE return helper.
'@remark Experimental Windows x64 VBE7 7.01.1164 only. Use a separate Office process. See docs/stdNativeEnum.md.
'@remark All projects sharing this copy of stdole see the altered parameter metadata until Restore or process exit.
'@remark Run `Call stdNativeEnum.Enable` in the Immediate window before compiling the class.
'@remark Import tests/harnesses/stdNativeEnum/stdNativeSquares.cls to preserve NewEnum's hidden VB_UserMemId = -4. Put the Test.bas procedures in a standard module.
'@remark Call stdNativeEnum.Restore when all projects sharing the library have finished enumerating.
'@remark To recreate the class below, save everything from VERSION 1.0 CLASS through the end of the example as stdNativeSquares.cls with CRLF line endings, then import it. The VBE hides Attribute lines.
'@remark When copying from this module's comments, remove one leading apostrophe per line inside the code fence.
'@example ```vb
''Test.bas
'Public Sub DemoSquares()
'  Dim squares As New stdNativeSquares, item As Variant
'  For Each item In squares
'    Debug.Print item                      '1, 4, 9, 16
'  Next
'End Sub
'
'Public Sub DemoNestedLoops()
'  Dim squares As New stdNativeSquares, x As Variant, y As Variant
'  Dim pairs As Long
'  For Each x In squares
'    For Each y In squares
'      If x < y Then pairs = pairs + 1
'    Next
'  Next
'  Debug.Print pairs                       '6 pairs with x < y
'End Sub
'
'Public Sub DemoCloneCursor()
'  Dim cursor As IEnumVARIANT, snapshot As IEnumVARIANT
'  Dim item As Variant, fetched As Long
'  Set cursor = New stdNativeSquares
'  cursor.Skip 2
'  cursor.Clone snapshot
'  cursor.Reset
'  cursor.Next 1, item, fetched
'  Debug.Print item                        '1 after Reset
'  snapshot.Next 1, item, fetched
'  Debug.Print item                        '9 at the saved position
'End Sub
'
''stdNativeSquares.cls
'VERSION 1.0 CLASS
'BEGIN
'  MultiUse = -1
'END
'Attribute VB_Name = "stdNativeSquares"
'Attribute VB_PredeclaredId = False
'Option Explicit
'Implements IEnumVARIANT
'
'Private Declare PtrSafe Sub VariantInit Lib "oleaut32" (ByVal dest As LongPtr)
'Private Declare PtrSafe Function VariantCopy Lib "oleaut32" (ByVal dest As LongPtr, ByRef source As Variant) As Long
'Private Const ItemCount As Long = 4
'Private Type TThis
'  Position As Long
'End Type
'Private This As TThis
'
''Return a fresh, independent cursor for each For Each.
'Public Property Get NewEnum() As IUnknown
'Attribute NewEnum.VB_UserMemId = -4
'  Set NewEnum = New stdNativeSquares
'End Property
'
''Start a clone at the same position as the original.
'Friend Sub protInit(ByVal position As Long)
'  This.Position = position
'End Sub
'
''The caller owns a buffer of celt consecutive VARIANTs. VBA For Each
''requests one item and passes a null pceltFetched pointer.
'Private Sub IEnumVARIANT_Next(ByVal celt As Long, ByRef rgvar As Variant, ByRef pceltFetched As Long)
'  Dim status As Long
'  Dim n As Long, item As Variant, dest As LongPtr, hr As Long
'  If VarPtr(pceltFetched) <> 0 Then pceltFetched = 0
'  If celt < 1 Then Err.Raise &H80070057
'  If VarPtr(rgvar) = 0 Or (celt > 1 And VarPtr(pceltFetched) = 0) Then Err.Raise &H80004003
'  Do While n < celt And This.Position < ItemCount
'    item = (This.Position + 1) ^ 2
'    dest = VarPtr(rgvar) + 24 * n
'    VariantInit dest
'    hr = VariantCopy(dest, item)
'    If hr < 0 Then Err.Raise hr
'    This.Position = This.Position + 1
'    n = n + 1
'  Loop
'  If VarPtr(pceltFetched) <> 0 Then pceltFetched = n
'  If n < celt Then
'    Call stdNativeEnum.EndOfSequence(status)
'    Exit Sub
'  End If
'End Sub
'
'Private Sub IEnumVARIANT_Skip(ByVal celt As Long)
'  Dim status As Long
'  If celt < 0 Then Err.Raise &H80070057
'  If celt > ItemCount - This.Position Then
'    This.Position = ItemCount
'    Call stdNativeEnum.EndOfSequence(status)
'    Exit Sub
'  End If
'  This.Position = This.Position + celt
'End Sub
'
'Private Sub IEnumVARIANT_Reset()
'  This.Position = 0
'End Sub
'
'Private Sub IEnumVARIANT_Clone(ByRef ppenum As IEnumVARIANT)
'  Dim other As New stdNativeSquares
'  other.protInit This.Position
'  Set ppenum = other
'End Sub
'```

Option Explicit
Option Private Module

#If Win64 And Not Mac Then
Private Declare PtrSafe Function LoadRegTypeLib Lib "oleaut32" (ByRef iid As Any, ByVal major As Integer, ByVal minor As Integer, ByVal locale As Long, ByRef library As IUnknown) As Long
Private Declare PtrSafe Function DispCallFunc Lib "oleaut32" (ByVal instance As LongPtr, ByVal offset As LongPtr, ByVal convention As Long, ByVal returnType As Integer, ByVal count As Long, ByVal types As LongPtr, ByVal pointers As LongPtr, ByRef result As Variant) As Long
Private Declare PtrSafe Function GetModuleHandle Lib "kernel32" Alias "GetModuleHandleW" (ByVal name As LongPtr) As LongPtr
Private Declare PtrSafe Function GetCurrentProcess Lib "kernel32" () As LongPtr
Private Declare PtrSafe Function ReadProcessMemory Lib "kernel32" (ByVal process As LongPtr, ByVal source As LongPtr, ByRef dest As Any, ByVal size As LongPtr, ByRef transferred As LongPtr) As Long
Private Declare PtrSafe Sub Move Lib "kernel32" Alias "RtlMoveMemory" (ByVal dest As LongPtr, ByVal source As LongPtr, ByVal size As LongPtr)

'Offsets below are for the x64 Automation ABI. Keep the original FUNCDESC
'and its nested pointers alive through LayOut, including on rollback.
Private Type TMethod
  Original As LongPtr
  Names(0 To 3) As String
  NameCount As Long
  Descriptor(0 To 87) As Byte
  Params(0 To 95) As Byte
  FetchedType(0 To 15) As Byte
  Deleted As Boolean
  Added As Boolean
End Type

Private Const VT_UI4 As Integer = 19
Private Const VT_PTR As Integer = 26
Private Const VT_HRESULT As Integer = 25
Private Const PARAM_OUT As Integer = 2
Private Const PARAM_INOUT As Integer = 3
Private Const ExitProcI4 As Integer = &H271
Private cachedLibrary As IUnknown

'Adapt the loaded stdole IEnumVARIANT for the compiler. Run before compiling the implementing class.
'@remark No files are saved and no registry entries are created. Calling Enable twice is harmless.
'@example Call stdNativeEnum.Enable
Public Sub Enable()
  CheckEngine
  Configure True
End Sub

'Restore the original unsigned count types and output flags for subsequent compilations.
'@remark Finish all enumeration first. Already compiled code can retain its bindings.
Public Sub Restore()
  CheckEngine
  Configure False
End Sub

'End the calling interface Sub with S_FALSE on a short Next or Skip.
'@param status - The first local variable in the caller, declared Dim status As Long.
'@remark Call directly from the implementing Sub on its own line immediately before Exit Sub.
'@example Call stdNativeEnum.EndOfSequence(status)
Public Sub EndOfSequence(ByRef status As Long)
  CheckEngine
  Dim thread As LongPtr, frame As LongPtr, ip As LongPtr, transferred As LongPtr
  thread = ReadPtr(ObjPtr(VBA.Err) + 48)
  'Read the current frame inline, as a VBA helper would add another frame.
  If ReadProcessMemory(GetCurrentProcess(), thread + 16, frame, 8, transferred) = 0 Or transferred <> 8 Then Fail "Cannot read the current frame."
  frame = ReadPtr(frame)
  If frame = 0 Then Fail "Missing caller."
  If ReadPtr(frame + &H28) - 8 <> VarPtr(status) Then Fail "Declare status As Long as the first local."
  If ReadPtr(frame + &H50) <> 0 Then Fail "Cannot return from an active error handler."
  ip = ReadPtr(frame + &H60)
  'ImpAdCallBasic with one ByRef argument, followed by Bos and ExitProcHresult.
  If ReadShort(ip - 6) <> &H51F Or ReadShort(ip - 2) <> 8 Then GoTo Invalid
  If ReadShort(ip) <> &H267 Or ReadLong(ip + 2) <> 8 Or ReadShort(ip + 6) <> &H1F8 Then GoTo Invalid

  'Like stdRuntime.JumpToLine, redirect only the suspended caller's next
  'P-code instruction. Both exits run the same frame cleanup. ExitProcI4
  'reads the first Long at frameData - 8 instead of returning zero.
  Static returnOp As Integer
  Dim target As LongPtr
  status = 1
  returnOp = ExitProcI4
  target = VarPtr(returnOp)
  Move frame + &H60, VarPtr(target), 8
  Exit Sub
Invalid:
  Fail "Expected a standalone call immediately followed by Exit Sub."
End Sub

Private Sub CheckEngine()
  Dim image As LongPtr, pe As LongPtr
  image = GetModuleHandle(StrPtr("VBE7.DLL"))
  If image = 0 Then GoTo Unsupported
  pe = image + ReadLong(image + &H3C)
  If ReadLong(pe) <> &H4550 Or ReadLong(pe + 8) <> &H6AF606C1 Then GoTo Unsupported
  If ReadLong(pe + &H50) <> &H455000 Or ReadLong(pe + &H58) <> &H45623A Then GoTo Unsupported
  'Verify the two dispatch table entries against the profiled VBE7 image.
  If ReadPtr(image + &H3950D8 + CLng(ExitProcI4) * 8) <> image + &H393C00 Then GoTo Unsupported
  If ReadPtr(image + &H3950D8 + &H1F8 * 8) <> image + &H393BC0 Then GoTo Unsupported
  Exit Sub
Unsupported:
  Fail "Requires Windows x64 VBE7 7.01.1164."
End Sub

Private Sub Configure(ByVal enabled As Boolean)
  Dim library As IUnknown, info As IUnknown, editor As IUnknown
  Dim iid(0 To 3) As Long, hr As Long, i As Long, methods(0 To 3) As TMethod
  Dim message As String, changed As Boolean, current As Boolean
  On Error GoTo Failed
  iid(0) = &H20430: iid(2) = &HC0: iid(3) = &H46000000
  hr = LoadRegTypeLib(iid(0), 2, 0, 0, library)
  If hr <> 0 Then Fail "Cannot load stdole 2.0."
  iid(0) = &H20404 'IEnumVARIANT
  InvokeCOM ObjPtr(library), 6, VarPtr(iid(0)), VarPtr(info)
  iid(0) = &H2040E 'ICreateTypeInfo2
  InvokeCOM ObjPtr(info), 0, VarPtr(iid(0)), VarPtr(editor)

  'Validate the complete input before touching the cached type information.
  For i = 0 To 3
    Capture ObjPtr(info), i, methods(i)
  Next
  current = ReadShort(VarPtr(methods(0).Params(8))) = vbLong
  Validate methods, current
  If current <> enabled Then
    changed = True
    For i = 3 To 0 Step -1
      If i <> 2 Then ReplaceMethod ObjPtr(editor), i, methods(i), enabled
    Next
    InvokeCOM ObjPtr(editor), 25 'LayOut
  End If
  If enabled Then
    Set cachedLibrary = library
  Else
    Set cachedLibrary = Nothing
  End If
Cleanup:
  On Error Resume Next
  For i = 0 To 3
    If methods(i).Original <> 0 Then InvokeCOM ObjPtr(info), 20, methods(i).Original
  Next
  On Error GoTo 0
  If Len(message) Then Fail message
  Exit Sub
Failed:
  message = Err.Description
  If changed Then
    If Not Rollback(ObjPtr(editor), methods, current) Then message = message & " Rollback failed. Close this test instance."
  End If
  Resume Cleanup
End Sub

Private Sub Capture(ByVal info As LongPtr, ByVal index As Long, ByRef m As TMethod)
  InvokeCOM info, 5, index, VarPtr(m.Original) 'GetFuncDesc
  Dim p As LongPtr, count As Long, id As Long
  p = m.Original
  id = ReadLong(p)
  count = ReadShort(p + 36)
  If id <> &H60010000 + index Or count <> Choose(index + 1, 3, 1, 0, 1) Then Fail "Unexpected member signature."
  If ReadShort(p + 40) <> (index + 3) * 8 Or ReadShort(p + 56) <> VT_HRESULT Then Fail "Unexpected interface layout."
  InvokeCOM info, 7, id, VarPtr(m.Names(0)), 4&, VarPtr(m.NameCount) 'GetNames
  If m.NameCount <> count + 1 Or m.Names(0) <> Choose(index + 1, "Next", "Skip", "Reset", "Clone") Then Fail "Unexpected member name."
  Move VarPtr(m.Descriptor(0)), p, 88
  If count > 0 Then
    Move VarPtr(m.Params(0)), ReadPtr(p + 16), 32 * count
    PutPtr VarPtr(m.Descriptor(16)), VarPtr(m.Params(0))
  End If
  'Let LayOut recalculate oVft from the original member order.
  PutShort VarPtr(m.Descriptor(40)), 0
End Sub

Private Sub Validate(ByRef methods() As TMethod, ByVal enabled As Boolean)
  Dim vt As Integer, flags As Integer, p As LongPtr
  vt = IIf(enabled, vbLong, VT_UI4)
  flags = IIf(enabled, PARAM_INOUT, PARAM_OUT)
  p = VarPtr(methods(0).Params(0))
  If ReadShort(p + 8) <> vt Or ReadShort(VarPtr(methods(1).Params(8))) <> vt Then GoTo Invalid
  If ReadShort(p + 40) <> VT_PTR Or ReadShort(p + 72) <> VT_PTR Then GoTo Invalid
  If ReadShort(ReadPtr(p + 32) + 8) <> vbVariant Or ReadShort(ReadPtr(p + 64) + 8) <> vt Then GoTo Invalid
  If ReadShort(p + 88) <> flags Then GoTo Invalid
  Move VarPtr(methods(0).FetchedType(0)), ReadPtr(p + 64), 16
  PutPtr p + 64, VarPtr(methods(0).FetchedType(0))
  p = VarPtr(methods(3).Params(0))
  If ReadShort(p + 8) <> VT_PTR Or ReadShort(p + 24) <> flags Then GoTo Invalid
  If ReadShort(ReadPtr(p) + 8) <> VT_PTR Or ReadShort(ReadPtr(ReadPtr(p)) + 8) <> 29 Then GoTo Invalid
  Exit Sub
Invalid:
  Fail "Unrecognized IEnumVARIANT parameter metadata."
End Sub

Private Sub ReplaceMethod(ByVal editor As LongPtr, ByVal index As Long, ByRef m As TMethod, ByVal enabled As Boolean)
  Dim vt As Integer, flags As Integer
  vt = IIf(enabled, vbLong, VT_UI4)
  flags = IIf(enabled, PARAM_INOUT, PARAM_OUT)
  If index = 3 Then
    PutShort VarPtr(m.Params(24)), flags
  Else
    PutShort VarPtr(m.Params(8)), vt
    If index = 0 Then
      PutShort VarPtr(m.FetchedType(8)), vt
      PutShort VarPtr(m.Params(88)), flags
    End If
  End If
  If Not m.Deleted Then
    InvokeCOM editor, 26, index 'DeleteFuncDesc
    m.Deleted = True
  End If
  InvokeCOM editor, 9, index, VarPtr(m.Descriptor(0)) 'AddFuncDesc
  m.Added = True
  m.Deleted = False
  InvokeCOM editor, 15, index, VarPtr(m.Names(0)), m.NameCount 'SetFuncAndParamNames
End Sub

Private Function Rollback(ByVal editor As LongPtr, ByRef methods() As TMethod, ByVal enabled As Boolean) As Boolean
  Dim i As Long
  On Error GoTo Failed
  For i = 0 To 3
    If methods(i).Deleted Or methods(i).Added Then ReplaceMethod editor, i, methods(i), enabled
  Next
  InvokeCOM editor, 25
  Rollback = True
Failed:
End Function

'Call existing Automation interfaces only. No class vtable is constructed or edited.
Private Sub InvokeCOM(ByVal p As LongPtr, ByVal slot As Long, ParamArray args() As Variant)
  Dim types(0 To 3) As Integer, pointers(0 To 3) As LongPtr, values(0 To 3) As Variant
  Dim i As Long, result As Variant, hr As Long, ret As Integer
  For i = 0 To UBound(args)
    values(i) = args(i)
    types(i) = VarType(values(i))
    pointers(i) = VarPtr(values(i))
  Next
  ret = vbLong
  If slot = 20 Then ret = vbEmpty 'ITypeInfo.ReleaseFuncDesc
  hr = DispCallFunc(p, slot * 8, 4, ret, UBound(args) + 1, VarPtr(types(0)), VarPtr(pointers(0)), result)
  If hr < 0 Then Fail "DispCallFunc failed with " & Hex$(hr)
  If result < 0 Then Fail "Automation slot " & slot & " failed with " & Hex$(result)
End Sub

Private Function ReadPtr(ByVal p As LongPtr) As LongPtr
  Dim transferred As LongPtr
  If ReadProcessMemory(GetCurrentProcess(), p, ReadPtr, 8, transferred) = 0 Or transferred <> 8 Then Fail "Unreadable pointer."
End Function

Private Function ReadLong(ByVal p As LongPtr) As Long
  Dim transferred As LongPtr
  If ReadProcessMemory(GetCurrentProcess(), p, ReadLong, 4, transferred) = 0 Or transferred <> 4 Then Fail "Unreadable Long."
End Function

Private Function ReadShort(ByVal p As LongPtr) As Integer
  Dim transferred As LongPtr
  If ReadProcessMemory(GetCurrentProcess(), p, ReadShort, 2, transferred) = 0 Or transferred <> 2 Then Fail "Unreadable Integer."
End Function

Private Sub PutShort(ByVal p As LongPtr, ByVal value As Integer)
  Move p, VarPtr(value), 2
End Sub

Private Sub PutPtr(ByVal p As LongPtr, ByVal value As LongPtr)
  Move p, VarPtr(value), 8
End Sub

Private Sub Fail(ByVal message As String)
  Err.Raise vbObjectError + 2104, "stdNativeEnum", message
End Sub
#End If
