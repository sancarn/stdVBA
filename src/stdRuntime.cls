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
'@aidesc Codex implemented runtime inspection and string interpolation.
'@description Inspect caller locals and interpolate strings. Automatic capture requires the verified Windows x64 VBE7 7.01.1158 build.

Option Explicit

'Experimental Windows x64 VBA7 runtime inspection. No VBOM access.
'Internal entry points are restricted to a verified VBE7 binary profile.
'Profile: x64 VBE7 7.01.1158; PDB 3EAFF352547D4EC0BEC708CC2C68D8AC, age 1.
'No VBOM, source parsing, registration, executable allocations, or symbol downloads.
'Frame-discovery research: https://github.com/Ariche2/VBAStack
'Native signatures and offsets: matching Microsoft VBE7 public symbols and local disassembly.
'Prototype limitations and reproduction instructions: docs/stdRuntime.md.
#If Win64 Then
Private Declare PtrSafe Function GetModuleHandle Lib "kernel32" Alias "GetModuleHandleW" (ByVal moduleName As LongPtr) As LongPtr
Private Declare PtrSafe Function GetCurrentProcess Lib "kernel32" () As LongPtr
Private Declare PtrSafe Function ReadProcessMemory Lib "kernel32" (ByVal process As LongPtr, ByVal source As LongPtr, ByRef target As Any, ByVal size As LongPtr, ByRef bytesRead As LongPtr) As Long
Private Declare PtrSafe Function DispCallFunc Lib "oleaut32" (ByVal instance As LongPtr, ByVal address As LongPtr, ByVal convention As Long, ByVal returnType As Integer, ByVal count As Long, ByRef types As Integer, ByRef values As LongPtr, ByRef result As Variant) As Long

Private Enum ERuntimeProc
  ProcMemidOfRtmi = &H2B9B5C
  ProcGetTypeMembers = &H17A9B0
  ProcFunctionDefinition = &H28CC24
  ProcGetExpressionManager = &H17D0E0
  ProcGetNamedLocals = &H2D4810
  ProcVariableDefinition = &HFD52C
  ProcNameHandle = &H11DA48
  ProcNameString = &H149208
  ProcValueTypeInit = &H2F47A0
  ProcValueTypeFromVariable = &H2F4858
  ProcVariableAddress = &H295EAC
  ProcFormatType = &H2F5AD4
  ProcFormatValue = &H2F68A4
  ProcValueTypeClear = &H2F4D7C
  ProcFree = &H1427A0
End Enum

Private Type TThis
  Module As LongPtr
End Type
Private This As TThis
#End If

'Print and return local names, declared types, and formatted values.
'@param stackIndex - 0 selects the caller; 1 selects its caller.
'@param printValues - Print rows to the Immediate window.
'@returns - Collection of arrays: Array(name, typeName, valueText).
Public Function GetVars(Optional ByVal stackIndex As Long = 0, Optional ByVal printValues As Boolean = True) As Collection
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
  Set GetVars = ReadLocals(frame, printValues)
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
Private Function ReadLocals(ByVal frame As LongPtr, ByVal printValues As Boolean) As Collection
  Dim root As LongPtr, rtmi As LongPtr, members As LongPtr, typeData As LongPtr, exmgr As LongPtr
  Dim invokeKind As Long, memberId As Long, functionDef As Long, count As Long, handles As LongPtr
  Dim valueType(0 To 23) As Byte, valueTypeLive As Boolean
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
  Dim i As Long, handle As Long, definition As LongPtr, nameId As Long, name As String
  Dim data As LongPtr, typeName As String, valueText As String
  Dim typeBuffer(0 To 1023) As Byte, valueBuffer(0 To 4095) As Byte
  'The first entry is the synthetic module/Me local used by the Locals window.
  For i = 1 To count - 1
    handle = ReadLong(handles + i * 4)
    definition = Native(ProcVariableDefinition, 20, typeData, handle, CLng(0))
    nameId = Native(ProcNameHandle, vbLong, definition)
    name = ReadAnsi(Native(ProcNameString, 20, ReadPtr(typeData + &H88), nameId))
    Call Native(ProcValueTypeInit, 20, VarPtr(valueType(0)))
    valueTypeLive = True
    CheckHR Native(ProcValueTypeFromVariable, vbLong, VarPtr(valueType(0)), typeData, handle), "InitFromVardefn"
    data = Native(ProcVariableAddress, 20, typeData, ReadPtr(frame + &H28), handle)
    CheckHR Native(ProcFormatType, vbLong, VarPtr(valueType(0)), CLng(1), data, VarPtr(typeBuffer(0)), CLng(1024)), "GetTypeString"
    CheckHR Native(ProcFormatValue, vbLong, VarPtr(valueType(0)), data, VarPtr(valueBuffer(0)), CLng(4096)), "GetValueString"
    typeName = AnsiBuffer(typeBuffer)
    valueText = AnsiBuffer(valueBuffer)
    Call Native(ProcValueTypeClear, vbEmpty, VarPtr(valueType(0)))
    valueTypeLive = False
    'Class functions can expose distinct definition handles for the same return slot.
    Dim previous As Variant, duplicate As Boolean
    duplicate = False
    For Each previous In result
      If StrComp(previous(0), name, vbTextCompare) = 0 Then
        If previous(1) <> typeName Or previous(2) <> valueText Then Fail "Ambiguous local name: " & name
        duplicate = True
        Exit For
      End If
    Next
    If Not duplicate Then
      result.Add Array(name, typeName, valueText), name
      If printValues Then Debug.Print name, typeName, valueText
    End If
  Next
  Call Native(ProcFree, vbEmpty, handles)
  Set ReadLocals = result
  Exit Function
CleanupError:
  errorNumber = Err.Number
  errorText = Err.Description
  If valueTypeLive Then Call Native(ProcValueTypeClear, vbEmpty, VarPtr(valueType(0)))
  If handles <> 0 Then Call Native(ProcFree, vbEmpty, handles)
  Err.Raise errorNumber, "stdRuntime.GetVars", errorText
End Function

Private Sub EnsureRuntime()
  If This.Module <> 0 Then Exit Sub
  Dim module As LongPtr, pe As LongPtr
  module = GetModuleHandle(StrPtr("VBE7.DLL"))
  If module = 0 Then Fail "VBE7.DLL is not loaded."
  pe = module + ReadLong(module + &H3C)
  If ReadLong(pe) <> &H4550 Then Fail "Invalid VBE7 PE header."
  If ReadLong(pe + 8) <> &H6A1DEE6A Or ReadLong(pe + &H50) <> &H454000 Or ReadLong(pe + &H58) <> &H44870C Then
    Fail "Unsupported VBE7 binary. This prototype supports the inspected x64 build 7.01.1158 only."
  End If
  This.Module = module
End Sub

Private Function Native(ByVal rva As Long, ByVal returnType As Integer, ParamArray args() As Variant) As Variant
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
  hr = DispCallFunc(0, This.Module + rva, 4, returnType, count, types(0), addresses(0), Native)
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
