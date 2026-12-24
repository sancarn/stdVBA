VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "stdRuntime"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'@module
'@ai AI:X
'@aidate 2026-10-25
'@aidesc Codex implemented runtime inspection, aggregate expansion, object capture and string interpolation.
'@description Inspect caller locals and interpolate strings. Automatic capture requires a verified Windows x64 VBE7 build (7.01.1158 or 7.01.1164).

Option Explicit

'Experimental Windows x64 VBA7 runtime inspection. No VBOM access.
'Internal entry points are restricted to a verified VBE7 binary profile.
'Profile: x64 VBE7 7.01.1158; PDB 3EAFF352547D4EC0BEC708CC2C68D8AC, age 1.
'Profile: x64 VBE7 7.01.1164; PDB C25AF616B3884388AB51D3CC40051A1A, age 1.
'No VBOM, source parsing, registration, executable allocations, or symbol downloads.
'Frame-discovery research: https://github.com/Ariche2/VBAStack
'Native signatures and offsets: matching Microsoft VBE7 public symbols and local disassembly.
'Prototype limitations and reproduction instructions: docs/stdRuntime.md.
#If Win64 Then
Private Declare PtrSafe Function GetModuleHandle Lib "kernel32" Alias "GetModuleHandleW" (ByVal moduleName As LongPtr) As LongPtr
Private Declare PtrSafe Function GetCurrentProcess Lib "kernel32" () As LongPtr
Private Declare PtrSafe Function ReadProcessMemory Lib "kernel32" (ByVal process As LongPtr, ByVal source As LongPtr, ByRef target As Any, ByVal size As LongPtr, ByRef bytesRead As LongPtr) As Long
Private Declare PtrSafe Function DispCallFunc Lib "oleaut32" (ByVal instance As LongPtr, ByVal address As LongPtr, ByVal convention As Long, ByVal returnType As Integer, ByVal count As Long, ByRef types As Integer, ByRef values As LongPtr, ByRef result As Variant) As Long

Private Declare PtrSafe Function VariantCopyInd Lib "oleaut32" (ByRef target As Variant, ByVal source As LongPtr) As Long
Private Const MaxRows As Long = 10000
Private Const MaxDepth As Long = 16
'VALUETYPE::Tdesckind and GetTypeInfo flags on the supported profiles.
Private Const TypeArray As Long = 27
Private Const TypeUserDefined As Long = 29
Private Const FlagRecord As Long = 4
Private Const NonExpandableFlags As Long = &H50
Private Const FlagDispatch As Long = 2

Private Enum ERuntimeProc
  ProcMemidOfRtmi
  ProcGetTypeMembers
  ProcFunctionDefinition
  ProcGetExpressionManager
  ProcGetNamedLocals
  ProcVariableDefinition
  ProcNameHandle
  ProcNameString
  ProcValueTypeInit
  ProcValueTypeFromVariable
  ProcVariableAddress
  ProcFormatType
  ProcFormatValue
  ProcValueTypeClear
  ProcFree
  ProcKind
  ProcDeref
  ProcTypeInfo
  ProcArray
  ProcElementType
  RecTypeVTable
  ProcInDescriptor
  ProcCount
End Enum

Private Type TThis
  Module As LongPtr
  Offset(0 To ProcCount - 1) As Long
End Type
Private This As TThis
#End If

'Print and return local names, declared types, and formatted values.
'@param stackIndex - 0 selects the caller; 1 selects its caller.
'@param printValues - Print rows to the Immediate window.
'@param expand - Include VBA UDT fields, array elements and live object references. Default False.
'@returns - Collection keyed by name. Rows are Array(name, typeName, valueText). With expand=True each row also has an object reference or Empty at index 3.
'@example Dim vars As Collection
' Set vars = stdRuntime.GetVars(0, False, True)
' Debug.Print vars("points(1).X")(2)
'@remark Expansion stops with an error above 10000 rows or 16 levels. Objects are retained without enumerating their properties.
Public Function GetVars(Optional ByVal stackIndex As Long = 0, Optional ByVal printValues As Boolean = True, Optional ByVal expand As Boolean = False) As Collection
#If Win64 Then
  If stackIndex < 0 Or stackIndex > 1023 Then Err.Raise 5, "stdRuntime.GetVars", "stackIndex must be between 0 and 1023."
  EnsureRuntime
  Dim threadGlobal As LongPtr, frame As LongPtr, bytesRead As LongPtr
  threadGlobal = ReadPtr(ObjPtr(VBA.Err) + 48)
  'Capture here, without a VBA helper frame on the stack.
  If ReadProcessMemory(GetCurrentProcess(), threadGlobal + 16, frame, 8, bytesRead) = 0 Then Fail "Cannot capture the execution frame."
  Dim i As Long
  For i = 0 To stackIndex
    If frame = 0 Then Err.Raise 9, "stdRuntime.GetVars", "The requested caller is not on the VBA stack."
    frame = ReadPtr(frame)
  Next
  If frame = 0 Then Err.Raise 9, "stdRuntime.GetVars", "The requested caller is not on the VBA stack."
  Set GetVars = ReadLocals(frame, printValues, expand)
#Else
  Err.Raise vbObjectError + 2100, "stdRuntime.GetVars", "This experimental build requires Windows 64-bit VBA7."
#End If
End Function

'Substitute $name and {{name}} using the caller's local variables.
'@param template - Text with placeholders and escapes \$, \{, \\, \r and \n.
'@param vars - Optional keyed GetVars snapshot. By default capture the selected caller once.
'@param stackIndex - When vars is omitted, 0 selects the direct caller and 1 its caller (0 to 1022).
'@returns - Formatted text with the outer debugger quotes removed from strings.
'@example Dim a As Long: a = 10
' Debug.Print stdRuntime.FormatStr("hello $a") 'hello 10
'@remark Names are case insensitive. Values are inserted literally, without evaluating expressions.
'@throws 5, Invalid stack index, unknown local name, empty placeholder or unclosed double brace.
Public Function FormatStr(ByVal template As String, Optional ByVal vars As Collection = Nothing, Optional ByVal stackIndex As Long = 0) As String
  If vars Is Nothing Then
    If stackIndex < 0 Or stackIndex > 1022 Then Err.Raise 5, "stdRuntime.FormatStr", "stackIndex must be between 0 and 1022."
  End If
  Dim pos As Long, literalStart As Long, tokenStart As Long, closing As Long
  Dim key As String, replacement As String
  literalStart = 1
  For pos = 1 To Len(template)
    tokenStart = pos
    Select Case Mid$(template, pos, 1)
      Case "\"
        Select Case Mid$(template, pos + 1, 1)
          Case "\", "$", "{": replacement = Mid$(template, pos + 1, 1)
          Case "r": replacement = vbCr
          Case "n": replacement = vbLf
          Case Else: GoTo NextChar
        End Select
        pos = pos + 1
      Case "$"
        If Not Mid$(template, pos + 1, 1) Like "[A-Za-z]" Then GoTo NextChar
        pos = pos + 1
        Do While Mid$(template, pos + 1, 1) Like "[A-Za-z0-9_]"
          pos = pos + 1
        Loop
        key = Mid$(template, tokenStart + 1, pos - tokenStart)
      Case "{"
        If Mid$(template, pos + 1, 1) <> "{" Then GoTo NextChar
        closing = InStr(pos + 2, template, "}}")
        If closing = 0 Then Err.Raise 5, "stdRuntime.FormatStr", "Unclosed placeholder at position " & pos
        key = Trim$(Mid$(template, pos + 2, closing - pos - 2))
        If Len(key) = 0 Then Err.Raise 5, "stdRuntime.FormatStr", "Empty placeholder at position " & pos
        pos = closing + 1
      Case Else
        GoTo NextChar
    End Select
    If Len(key) > 0 Then
      If vars Is Nothing Then Set vars = GetVars(stackIndex + 1, False)
      replacement = LocalText(vars, key)
      key = vbNullString
    End If
    FormatStr = FormatStr & Mid$(template, literalStart, tokenStart - literalStart) & replacement
    literalStart = pos + 1
NextChar:
  Next
  FormatStr = FormatStr & Mid$(template, literalStart)
End Function

Private Function LocalText(ByVal vars As Collection, ByVal key As String) As String
  Dim row As Variant
  On Error GoTo Missing
  row = vars(key)
  On Error GoTo 0
  LocalText = row(2)
  If Len(LocalText) >= 2 And Left$(LocalText, 1) = """" And Right$(LocalText, 1) = """" Then
    LocalText = Mid$(LocalText, 2, Len(LocalText) - 2)
  End If
  Exit Function
Missing:
  Err.Raise 5, "stdRuntime.FormatStr", "Unknown local variable: " & key
End Function

#If Win64 Then
Private Function ReadLocals(ByVal frame As LongPtr, ByVal printValues As Boolean, ByVal expand As Boolean) As Collection
  Dim root As LongPtr, rtmi As LongPtr, members As LongPtr, typeData As LongPtr, exmgr As LongPtr
  Dim invokeKind As Long, memberId As Long, functionDef As Long, count As Long, handles As LongPtr
  Dim errorNumber As Long, errorText As String
  On Error GoTo CleanupError
  'Use checked reads for the EXFRAME -> BASIC_TYPEROOT chain before native calls.
  rtmi = ReadPtr(frame + 24)
  Dim objectInfo As LongPtr, execProject As LongPtr, execModule As LongPtr, moduleIndex As Long
  objectInfo = ReadPtr(rtmi)
  moduleIndex = (ReadLong(objectInfo) And &H7FFF0000) \ &H10000
  If (ReadLong(objectInfo) And &H80000000) <> 0 Then moduleIndex = moduleIndex + 32768
  execProject = ReadPtr(ReadPtr(objectInfo + 8) + 8)
  execModule = ReadPtr(ReadPtr(execProject + &H1040) + moduleIndex * 8)
  root = ReadPtr(ReadPtr(execModule + &H20) + &H28)
  If root = 0 Then Fail "The selected frame has no BASIC_TYPEROOT."
  memberId = Native(ProcMemidOfRtmi, vbLong, ReadPtr(rtmi), rtmi, VarPtr(invokeKind))
  CheckHR Native(ProcGetTypeMembers, vbLong, root, VarPtr(members)), "GetDtmbrs"
  If members = 0 Then Fail "No local-variable type metadata is available."
  typeData = members + 16
  functionDef = Native(ProcFunctionDefinition, vbLong, typeData, memberId, invokeKind)
  If functionDef = -1 Then Fail "Cannot resolve the procedure definition."
  CheckHR Native(ProcGetExpressionManager, vbLong, root, VarPtr(exmgr)), "GetExMgr"
  If exmgr = 0 Then Fail "No expression manager is available."
  CheckHR Native(ProcGetNamedLocals, vbLong, exmgr, functionDef, CLng(0), VarPtr(count), VarPtr(handles)), "GetNamedLocals"
  If count < 0 Or count > 65535 Then Fail "Invalid local-variable count."
  If count > 0 And handles = 0 Then Fail "Missing local-variable definitions."
  Dim result As New Collection
  Dim i As Long, frameData As LongPtr
  frameData = ReadPtr(frame + &H28)
  'The first entry is the synthetic module/Me local used by the Locals window.
  For i = 1 To count - 1
    AddVariable result, typeData, frameData, ReadLong(handles + i * 4), vbNullString, printValues, expand, 0
  Next
  Call Native(ProcFree, vbEmpty, handles)
  Set ReadLocals = result
  Exit Function
CleanupError:
  errorNumber = Err.Number
  errorText = Err.Description
  If handles <> 0 Then Call Native(ProcFree, vbEmpty, handles)
  Err.Raise errorNumber, "stdRuntime.GetVars", errorText
End Function

Private Sub AddVariable(ByVal rows As Collection, ByVal typeData As LongPtr, ByVal storageBase As LongPtr, ByVal handle As Long, ByVal prefix As String, ByVal show As Boolean, ByVal expand As Boolean, ByVal depth As Long)
  Dim definition As LongPtr, nameId As Long, path As String, data As LongPtr
  Dim vt(0 To 23) As Byte, live As Boolean, errorNumber As Long, errorText As String
  On Error GoTo Failed
  definition = Native(ProcVariableDefinition, 20, typeData, handle, CLng(0))
  nameId = Native(ProcNameHandle, vbLong, definition)
  path = prefix & ReadAnsi(Native(ProcNameString, 20, ReadPtr(typeData + &H88), nameId))
  Call Native(ProcValueTypeInit, 20, VarPtr(vt(0)))
  live = True
  CheckHR Native(ProcValueTypeFromVariable, vbLong, VarPtr(vt(0)), typeData, handle), "InitFromVardefn"
  data = Native(ProcVariableAddress, 20, typeData, storageBase, handle)
  AddValue rows, path, VarPtr(vt(0)), data, show, expand, depth
  Call Native(ProcValueTypeClear, vbEmpty, VarPtr(vt(0)))
  Exit Sub
Failed:
  errorNumber = Err.Number
  errorText = Err.Description
  If live Then Call Native(ProcValueTypeClear, vbEmpty, VarPtr(vt(0)))
  Err.Raise errorNumber, "stdRuntime.GetVars", errorText
End Sub

Private Sub FormatValue(ByVal vt As LongPtr, ByVal data As LongPtr, ByRef typeName As String, ByRef valueText As String)
  Dim typeBuffer(0 To 1023) As Byte, valueBuffer(0 To 4095) As Byte
  CheckHR Native(ProcFormatType, vbLong, vt, CLng(1), data, VarPtr(typeBuffer(0)), CLng(1024)), "GetTypeString"
  CheckHR Native(ProcFormatValue, vbLong, vt, data, VarPtr(valueBuffer(0)), CLng(4096)), "GetValueString"
  typeName = AnsiBuffer(typeBuffer)
  valueText = AnsiBuffer(valueBuffer)
End Sub

Private Sub AddValue(ByVal rows As Collection, ByVal path As String, ByVal vt As LongPtr, ByVal data As LongPtr, ByVal show As Boolean, ByVal expand As Boolean, ByVal depth As Long)
  Dim typeName As String, valueText As String, previous As Variant
  If expand And depth > MaxDepth Then Fail "Expansion limit exceeded."
  FormatValue vt, data, typeName, valueText
  If depth = 0 Then
    'Class functions can expose distinct definition handles for the same return slot.
    For Each previous In rows
      If StrComp(previous(0), path, vbTextCompare) = 0 Then
        If previous(1) <> typeName Or previous(2) <> valueText Then Fail "Ambiguous local name: " & path
        Exit Sub
      End If
    Next
  End If
  If expand And rows.Count >= MaxRows Then Fail "Expansion limit exceeded."
  If show Then Debug.Print path, typeName, valueText
  If Not expand Then
    rows.Add Array(path, typeName, valueText), path
    Exit Sub
  End If

  Dim kind As Long, storage As LongPtr, info As LongPtr, flags As Long, tag As Long
  Dim row As Variant, errorNumber As Long, errorText As String
  On Error GoTo Failed
  row = Array(path, typeName, valueText, Empty)
  kind = Native(ProcKind, vbLong, vt)
  storage = Native(ProcDeref, 20, vt, data)
  If storage <> 0 Then
    Select Case kind
      Case TypeUserDefined
        CheckHR Native(ProcTypeInfo, vbLong, vt, CLngPtr(0), CLng(0), CLng(0), VarPtr(info), VarPtr(flags)), "GetTypeInfo"
        If (flags And NonExpandableFlags) <> 0 Then flags = 0
        If (flags And FlagDispatch) <> 0 Then kind = vbObject
      Case vbVariant
        tag = ReadLong(storage) And &HFFFF&
        'ParamArray can wrap a Variant variable in VT_BYREF | VT_VARIANT.
        Dim wrappers As Long, indirect As Boolean
        indirect = (storage <> data)
        Do While tag = (&H4000 Or vbVariant)
          wrappers = wrappers + 1
          If wrappers > MaxDepth Then Fail "Too many nested Variant references."
          storage = ReadPtr(storage + 8)
          tag = ReadLong(storage) And &HFFFF&
        Loop
        If (tag And vbArray) <> 0 Then
          'Qsa and GetArrayFoundationType expect the original ByRef indirection.
          If wrappers > 0 Then
            If indirect Then
              data = VarPtr(storage)
            Else
              data = storage
            End If
          End If
          kind = TypeArray
        ElseIf (tag And &HFFF&) = vbObject Then
          CheckHR VariantCopyInd(row(3), storage), "Copy object Variant"
        End If
    End Select
    If kind = vbObject Then
      'Borrow the object slot only while VariantCopyInd takes an owned reference.
      Dim source(0 To 2) As LongPtr
      source(0) = &H4000 Or vbObject
      source(1) = storage
      CheckHR VariantCopyInd(row(3), VarPtr(source(0))), "Copy object"
    End If
  End If
  rows.Add row, path
  If storage <> 0 Then
    If (flags And FlagRecord) <> 0 And info <> 0 Then
      AddFields rows, path, info, storage, show, depth + 1
    ElseIf kind = TypeArray Then
      AddElements rows, path, vt, data, storage, show, depth + 1
    End If
  End If
Cleanup:
  On Error GoTo 0
  If info <> 0 Then
    'IUnknown::Release the reference returned by VALUETYPE::GetTypeInfo.
    Dim unusedType As Integer, unusedArg As LongPtr, refs As Variant
    CheckHR DispCallFunc(info, 16, 4, vbLong, 0, unusedType, unusedArg, refs), "Release"
  End If
  If errorNumber <> 0 Then Err.Raise errorNumber, "stdRuntime.GetVars", errorText
  Exit Sub
Failed:
  errorNumber = Err.Number
  errorText = Err.Description
  GoTo Cleanup
End Sub

Private Sub AddFields(ByVal rows As Collection, ByVal path As String, ByVal info As LongPtr, ByVal storage As LongPtr, ByVal show As Boolean, ByVal depth As Long)
  'Only VBA REC_TYPEINFO implements the record layout used by InitFromRecTypeInfo.
  If ReadPtr(info) <> This.Module + This.Offset(RecTypeVTable) Then Exit Sub
  Dim root As LongPtr, members As LongPtr, typeData As LongPtr, definition As LongPtr
  Dim handle As Long, nextHandle As Long
  root = ReadPtr(ReadPtr(ReadPtr(info + &H18) + &H40) + &H28)
  CheckHR Native(ProcGetTypeMembers, vbLong, root, VarPtr(members)), "GetDtmbrs"
  If members = 0 Then Fail "Missing record metadata."
  typeData = members + 16
  definition = Native(ProcVariableDefinition, 20, typeData, ReadLong(info + &H20), CLng(0))
  'RECTYPE_DEFN::HvdefnFirstMember, then DEFN::HdefnNext.
  handle = ReadLong(definition + 8)
  Do Until handle = -1
    definition = Native(ProcVariableDefinition, 20, typeData, handle, CLng(0))
    nextHandle = ReadLong(definition + 4)
    AddVariable rows, typeData, storage, handle, path & ".", show, True, depth
    handle = nextHandle
  Loop
End Sub

Private Sub AddElements(ByVal rows As Collection, ByVal path As String, ByVal vt As LongPtr, ByVal data As LongPtr, ByVal storage As LongPtr, ByVal show As Boolean, ByVal depth As Long)
  Dim sa As LongPtr, first As LongPtr, rank As Long, stride As Long, bound As LongPtr
  Dim lower() As Long, sizes() As Long, n As Long, d As Long, i As Long, pos As Long, key As String
  Dim element(0 To 23) As Byte, live As Boolean, errorNumber As Long, errorText As String
  On Error GoTo Failed
  sa = Native(ProcArray, 20, vt, data)
  If sa = 0 Then Exit Sub
  rank = ReadLong(sa) And &HFFFF&
  stride = ReadLong(sa + 4)
  If rank < 1 Or rank > 60 Or stride < 1 Then Fail "Invalid array descriptor."
  ReDim lower(1 To rank)
  ReDim sizes(1 To rank)
  n = 1
  'SAFEARRAY bounds are reversed. The leftmost VBA index varies fastest.
  For d = 1 To rank
    bound = sa + 24 + (rank - d) * 8
    sizes(d) = ReadLong(bound)
    lower(d) = ReadLong(bound + 4)
    If sizes(d) = 0 Then Exit Sub
    If sizes(d) < 0 Or sizes(d) > (MaxRows - rows.Count) \ n Then Fail "Expansion limit exceeded."
    n = n * sizes(d)
  Next
  'Dynamic and Variant arrays use the live SAFEARRAY. For fixed arrays Qsa
  'returns shape metadata. A local holds a descriptor, a UDT stores inline data.
  If Native(ProcInDescriptor, vbLong, vt) Then
    first = ReadPtr(sa + 16)
  ElseIf depth = 1 Then
    If (ReadLong(storage) And &HFFFF&) <> rank Or ReadLong(storage + 4) <> stride Then Fail "Invalid fixed array storage."
    first = ReadPtr(storage + 16)
  Else
    first = storage
  End If
  If first = 0 Then Fail "Missing array data."
  Call Native(ProcValueTypeInit, 20, VarPtr(element(0)))
  live = True
  CheckHR Native(ProcElementType, vbLong, vt, data, VarPtr(element(0))), "GetArrayFoundationType"
  For i = 0 To n - 1
    pos = i
    key = path & "("
    For d = 1 To rank
      If d > 1 Then key = key & ","
      key = key & CStr(lower(d) + (pos Mod sizes(d)))
      pos = pos \ sizes(d)
    Next
    AddValue rows, key & ")", VarPtr(element(0)), first + CLngPtr(i) * stride, show, True, depth
  Next
  Call Native(ProcValueTypeClear, vbEmpty, VarPtr(element(0)))
  Exit Sub
Failed:
  errorNumber = Err.Number
  errorText = Err.Description
  If live Then Call Native(ProcValueTypeClear, vbEmpty, VarPtr(element(0)))
  Err.Raise errorNumber, "stdRuntime.GetVars", errorText
End Sub

Private Sub EnsureRuntime()
  If This.Module <> 0 Then Exit Sub
  Dim module As LongPtr, pe As LongPtr
  module = GetModuleHandle(StrPtr("VBE7.DLL"))
  If module = 0 Then Fail "VBE7.DLL is not loaded."
  pe = module + ReadLong(module + &H3C)
  If ReadLong(pe) <> &H4550 Then Fail "Invalid VBE7 PE header."
  Dim stamp As Long, imageSize As Long, checksum As Long
  stamp = ReadLong(pe + 8)
  imageSize = ReadLong(pe + &H50)
  checksum = ReadLong(pe + &H58)
  If stamp = &H6A1DEE6A And imageSize = &H454000 And checksum = &H44870C Then
    This.Offset(ProcMemidOfRtmi) = &H2B9B5C
    This.Offset(ProcGetTypeMembers) = &H17A9B0
    This.Offset(ProcFunctionDefinition) = &H28CC24
    This.Offset(ProcGetExpressionManager) = &H17D0E0
    This.Offset(ProcGetNamedLocals) = &H2D4810
    This.Offset(ProcVariableDefinition) = &HFD52C
    This.Offset(ProcNameHandle) = &H11DA48
    This.Offset(ProcNameString) = &H149208
    This.Offset(ProcValueTypeInit) = &H2F47A0
    This.Offset(ProcValueTypeFromVariable) = &H2F4858
    This.Offset(ProcVariableAddress) = &H295EAC
    This.Offset(ProcFormatType) = &H2F5AD4
    This.Offset(ProcFormatValue) = &H2F68A4
    This.Offset(ProcValueTypeClear) = &H2F4D7C
    This.Offset(ProcFree) = &H1427A0
    This.Offset(ProcKind) = &H2F7170
    This.Offset(ProcDeref) = &H2F7520
    This.Offset(ProcTypeInfo) = &H2F4F3C
    This.Offset(ProcArray) = &H2F78FC
    This.Offset(ProcElementType) = &H2F7568
    This.Offset(RecTypeVTable) = &H3BD118
    This.Offset(ProcInDescriptor) = &H2F7B18
  ElseIf stamp = &H6AF606C1 And imageSize = &H455000 And checksum = &H45623A Then
    This.Offset(ProcMemidOfRtmi) = &H2BA4FC
    This.Offset(ProcGetTypeMembers) = &H17B3E0
    This.Offset(ProcFunctionDefinition) = &H28D498
    This.Offset(ProcGetExpressionManager) = &H17DB10
    This.Offset(ProcGetNamedLocals) = &H2D51A0
    This.Offset(ProcVariableDefinition) = &HFD818
    This.Offset(ProcNameHandle) = &H11DBE0
    This.Offset(ProcNameString) = &H149C70
    This.Offset(ProcValueTypeInit) = &H2F50D0
    This.Offset(ProcValueTypeFromVariable) = &H2F5188
    This.Offset(ProcVariableAddress) = &H296754
    This.Offset(ProcFormatType) = &H2F6404
    This.Offset(ProcFormatValue) = &H2F71D4
    This.Offset(ProcValueTypeClear) = &H2F56AC
    This.Offset(ProcFree) = &H143238
    This.Offset(ProcKind) = &H2F7AA0
    This.Offset(ProcDeref) = &H2F7E50
    This.Offset(ProcTypeInfo) = &H2F586C
    This.Offset(ProcArray) = &H2F822C
    This.Offset(ProcElementType) = &H2F7E98
    This.Offset(RecTypeVTable) = &H3BE148
    This.Offset(ProcInDescriptor) = &H2F8448
  Else
    Fail "Unsupported VBE7 binary. This prototype requires a verified x64 build (7.01.1158 or 7.01.1164)."
  End If
  This.Module = module
End Sub

Private Function Native(ByVal proc As ERuntimeProc, ByVal returnType As Integer, ParamArray args() As Variant) As Variant
  Dim types(0 To 15) As Integer, addresses(0 To 15) As LongPtr
  Dim arguments(0 To 15) As Variant
  Dim i As Long, count As Long, hr As Long
  count = UBound(args) + 1
  If count > 16 Then Fail "Too many native arguments."
  For i = 0 To count - 1
    'ParamArray elements can be VT_BYREF wrappers. DispCallFunc needs owned values.
    arguments(i) = args(i)
    types(i) = VarType(arguments(i))
    addresses(i) = VarPtr(arguments(i))
  Next
  hr = DispCallFunc(0, This.Module + This.Offset(proc), 4, returnType, count, types(0), addresses(0), Native)
  CheckHR hr, "DispCallFunc"
End Function

Private Function ReadPtr(ByVal address As LongPtr) As LongPtr
  Dim n As LongPtr
  If ReadProcessMemory(GetCurrentProcess(), address, ReadPtr, 8, n) = 0 Or n <> 8 Then Fail "Unreadable runtime pointer."
End Function

Private Function ReadLong(ByVal address As LongPtr) As Long
  Dim n As LongPtr
  If ReadProcessMemory(GetCurrentProcess(), address, ReadLong, 4, n) = 0 Or n <> 4 Then Fail "Unreadable runtime integer."
End Function

Private Function ReadAnsi(ByVal address As LongPtr) As String
  Dim buffer(0 To 1023) As Byte, i As Long, n As LongPtr
  For i = 0 To UBound(buffer)
    If ReadProcessMemory(GetCurrentProcess(), address + i, buffer(i), 1, n) = 0 Or n <> 1 Then Fail "Unreadable runtime name."
    If buffer(i) = 0 Then
      ReadAnsi = AnsiBuffer(buffer)
      Exit Function
    End If
  Next
  Fail "Unterminated runtime name."
End Function

Private Function AnsiBuffer(ByRef buffer() As Byte) As String
  Dim s As String, terminator As Long
  s = StrConv(buffer, vbUnicode)
  terminator = InStr(s, vbNullChar)
  If terminator = 0 Then Fail "Unterminated runtime text."
  AnsiBuffer = Left$(s, terminator - 1)
End Function

Private Sub CheckHR(ByVal hr As Long, ByVal operation As String)
  If hr < 0 Then Err.Raise hr, "stdRuntime.GetVars", operation & " failed (0x" & Hex$(hr) & ")."
End Sub

Private Sub Fail(ByVal message As String)
  Err.Raise vbObjectError + 2100, "stdRuntime.GetVars", message
End Sub
#End If
