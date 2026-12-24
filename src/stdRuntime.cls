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
'@aidesc Codex implemented runtime inspection, aggregate expansion, object capture, string interpolation, mode inspection, line execution, diagnostics including native label lookup, callback and inline error handling, forward and conditional backward jumps and project properties.
'@description Inspect caller locals, interpolate strings, inspect errors, edit project properties, handle errors, skip statements, create classes and run VBA lines. Native calls require a verified Windows x64 VBE7 build (7.01.1158 or 7.01.1164).

Option Explicit

'Native EbMode values differ from VBIDE.vbext_VBAMode.
Public Enum EEbMode
  EbDesign = 0
  EbRun = 1
  EbBreak = 2
End Enum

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
Private Declare PtrSafe Sub WriteSlot Lib "kernel32" Alias "RtlMoveMemory" (ByVal address As LongPtr, ByRef value As LongPtr, ByVal size As LongPtr)

Private Type TLines
  Source As LongPtr
  Table As LongPtr
  First As Long
  Count As Long
  CodeBase As LongPtr
  CodeEnd As LongPtr
End Type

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
  ProcEbMode
  ProcEbExecuteLine
  ProcEbGetVersion
  ProcIsVBAInitialized
  ProcEbGetStepMode
  ProcTipEberrOfHresult
  ProcEberrOfScode
  ProcTipIsProjCompiled
  ProcTipIsWizard
  ProcTipGetDocOfProject
  ProcTipGetProjName
  ProcTipGetHelpContextOfProject
  ProcTipGetHelpFileOfProject
  ProcTipIsProjModified
  ProcTipGetLcid
  ProcTipGetProjRefLibCount
  ProcTipGetReferencingProjCount
  ProcTipGetModuleCount
  ProcTipGetModule
  ProcTipGetModuleName
  ProcEbGetModuleFlags
  ProcTipGetDocOfModule
  ProcTipIsModuleModified
  ProcTipReleaseModule
  ProcTipGetModuleOfName
  ProcTipIsValidModuleName
  ProcGetSource
  ProcFirstLine
  ProcBasicTypeVTable
  ProcTipCreateInstance
  ProcTipCompileModule
  ProcTipGetConstantValues
  ProcTipSetConstantValues
  ProcTipSetDocOfProject
  ProcTipSetHelpFileOfProject
  ProcTipSetHelpContextOfProject
  ProcTipSetProjModified
  ProcProjectOfHandle
  ProcProtection
  ProcCount
End Enum

Private Const ModuleFilter As Long = &HF3B& 'GEN_PROJECT::GetModule
#End If

Private Type TThis
  CaughtModule As String
  CaughtProcedure As String
  CaughtLine As Long
  CaughtLabel As String
  ErrorNumber As Long
  ErrorSource As String
  ErrorDescription As String
#If Win64 Then
  CanEditFrame As Boolean
  Owner As stdRuntime
  GuardFrame As LongPtr
  GuardEnd As LongPtr
  PreviousHandler As LongPtr
  Module As LongPtr
  Executing As Boolean
  LineResult As Variant
  Offset(0 To ProcCount - 1) As Long
#End If
End Type
Private This As TThis

'Run a callback with a local VBA error handler or guard an inline With block.
'@param task - Object with a public parameterless Run method, such as a bound stdCallback. Omit only in With stdRuntime.Try.
'@returns - An independent callback outcome with Catch, ErrorNumber, ErrorSource and ErrorDescription, or a temporary guard for inline use. The callback return value is discarded.
'@example With stdRuntime.Try(task)
'   If .Catch Then Debug.Print .ErrorNumber, .ErrorDescription
' End With
'@example With stdRuntime.Try
'   Err.Raise 11
' End With
' If stdRuntime.Catch Then Debug.Print stdRuntime.ErrorDescription
'@remark With a callback, only task.Run is guarded. Statements inside the With block run afterwards.
'@remark Inline mode is experimental on Windows x64 VBE7 7.01.1164. Read Catch, CaughtModule, CaughtProcedure, CaughtLine and CaughtLabel on the receiver immediately after End With. Use only matching inline Try blocks for nested With statements. Do not branch out or replace the handler inside the block.
Public Function Try(Optional ByVal task As Variant) As stdRuntime
  Dim outcome As New stdRuntime
  Set Try = outcome
  If IsMissing(task) Then
#If Win64 Then
    outcome.protBeginTry Me
    Exit Function
#Else
    Err.Raise vbObjectError + 2100, "stdRuntime.Try", "Inline Try requires Windows 64-bit VBA7."
#End If
  End If
  On Error GoTo Failed
  Call task.Run
  Exit Function
Failed:
  outcome.protSetError Err.Number, Err.Source, Err.Description
End Function

'Store the failure on this call's outcome.
'@protected
'@param number - VBA error number.
'@param source - Error origin.
'@param description - Error message.
'@param site - Module line of the failed statement in an inline Try block.
'@param moduleName - Module containing the inline handler.
'@param procedureName - Procedure containing the inline handler.
'@param labelName - Nearest active label at or before the failure in the handling procedure.
Friend Sub protSetError(ByVal number As Long, ByVal source As String, ByVal description As String, Optional ByVal site As Long = 0, Optional ByVal moduleName As String = "", Optional ByVal procedureName As String = "", Optional ByVal labelName As String = "")
  This.CaughtLabel = labelName
  This.CaughtModule = moduleName
  This.CaughtProcedure = procedureName
  This.CaughtLine = site
  This.ErrorNumber = number
  This.ErrorSource = source
  This.ErrorDescription = description
End Sub

'Whether the callback or the last completed inline Try block raised an error.
'@returns - True on failure.
Public Property Get Catch() As Boolean
  Catch = This.ErrorNumber <> 0
End Property

'The module containing the last failed inline Try on this instance.
'@returns - The handling module name, or an empty string on success, for callbacks or when unavailable.
Public Property Get CaughtModule() As String
  CaughtModule = This.CaughtModule
End Property

'The procedure containing the last failed inline Try on this instance.
'@returns - The handling procedure name, or an empty string on success, for callbacks or when unavailable.
Public Property Get CaughtProcedure() As String
  CaughtProcedure = This.CaughtProcedure
End Property

'The saved failure site of the last completed inline Try on this instance.
'@returns - One-based module line in the handling procedure, or zero if unavailable.
Public Property Get CaughtLine() As Long
  CaughtLine = This.CaughtLine
End Property

'The nearest label at or before CaughtLine in the same handling procedure.
'@returns - Label name or line number as text, without a colon. Empty on success, for callbacks or when no label is available.
'@remark Uses source order, including a label on the failing line. Inline Try consumes the error. Use ErrorLabel in an On Error GoTo handler for Resume Next.
'@example With stdRuntime.Try
' InitialErrors:
'   Err.Raise 11
' End With
' If stdRuntime.Catch Then Debug.Print stdRuntime.CaughtLabel
Public Property Get CaughtLabel() As String
  CaughtLabel = This.CaughtLabel
End Property

'The error number captured by Try.
'@returns - Zero on success.
Public Property Get ErrorNumber() As Long
  ErrorNumber = This.ErrorNumber
End Property

'The error source captured by Try.
'@returns - An empty string on success.
Public Property Get ErrorSource() As String
  ErrorSource = This.ErrorSource
End Property

'The error description captured by Try.
'@returns - An empty string on success.
Public Property Get ErrorDescription() As String
  ErrorDescription = This.ErrorDescription
End Property

'Identify the calling module.
'@returns - The module name of the direct VBA caller.
Public Property Get CurrentModule() As String
#If Win64 Then
  EnsureRuntime "CurrentModule"
  CurrentModule = FrameLocation(CallerFrame(), False)(0)
#Else
  Err.Raise vbObjectError + 2100, "stdRuntime.CurrentModule", "This experimental build requires Windows 64-bit VBA7."
#End If
End Property

'Identify the calling procedure.
'@returns - The procedure name of the direct VBA caller.
Public Property Get CurrentProcedure() As String
#If Win64 Then
  EnsureRuntime "CurrentProcedure"
  CurrentProcedure = FrameLocation(CallerFrame(), False)(1)
#Else
  Err.Raise vbObjectError + 2100, "stdRuntime.CurrentProcedure", "This experimental build requires Windows 64-bit VBA7."
#End If
End Property

'Locate the current statement in the calling procedure.
'@returns - One-based module line, or zero if the statement cannot be mapped.
Public Property Get CurrentLine() As Long
#If Win64 Then
  EnsureRuntime "CurrentLine"
  CurrentLine = FrameLocation(CallerFrame(), False)(2)
#Else
  Err.Raise vbObjectError + 2100, "stdRuntime.CurrentLine", "This experimental build requires Windows 64-bit VBA7."
#End If
End Property

'Resume at a different executable line in the same procedure after a direct call.
'@param lineNumber - One-based module line at the start of an executable statement.
'@example stdRuntime.JumpToLine stdRuntime.CurrentLine + 2
' Stop
' Debug.Print "Yay!"
'@example Dim i As Long, loopStart As Long
' loopStart = stdRuntime.CurrentLine + 1
' i = i + 1
' Debug.Print i
' If i < 5 Then stdRuntime.JumpToLine loopStart
'@remark Experimental on Windows x64 VBE7 7.01.1164. Only simple straight-line statements can be skipped or repeated.
'@remark Backward jumps require an immediately preceding If comparing a local Long to a Long or integer literal. Ensure the condition eventually becomes false.
Public Sub JumpToLine(ByVal lineNumber As Long)
#If Win64 Then
  EnsureRuntime "JumpToLine"
  Dim frame As LongPtr, lines As TLines, following As LongPtr, destination As LongPtr, i As Long
  frame = CallerFrame()
  following = AfterCall(frame, lines, "JumpToLine", 4)
  If lineNumber <= lines.First Or lineNumber > lines.First + lines.Count Then GoTo Invalid
  destination = lines.CodeBase
  For i = lines.First To lineNumber - 2
    destination = destination + LineSize(lines, i)
  Next
  If LineSize(lines, lineNumber - 1) = 0 Then GoTo Invalid
  If StatementEnd(destination, lines.CodeEnd) <= destination + 6 Then GoTo Invalid

  Dim cursor As LongPtr, limit As LongPtr, finish As LongPtr, backwards As Boolean
  backwards = (destination < following)
  If backwards Then
    cursor = destination
    limit = ReadPtr(frame + &H88) - 2 'Start of the current call
    If cursor >= limit Then GoTo Invalid
  Else
    cursor = following
    limit = destination
  End If
  Do While cursor < limit
    finish = StatementEnd(cursor, lines.CodeEnd)
    If finish = 0 Or finish > limit Then GoTo Invalid
    If backwards And finish = limit Then
      'Require a nonempty body and a conditional exit past this exact call.
      If cursor = destination Then GoTo Invalid
      If Not IsLoopTest(cursor, finish, following - lines.CodeBase) Then GoTo Invalid
    ElseIf Not CanSkip(cursor + 6, finish) Then
      GoTo Invalid
    End If
    cursor = finish
  Loop
  'VCallBasicHresult advances the saved instruction pointer by four on return.
  WriteSlot frame + &H60, destination - 4, 8
  Exit Sub
Invalid:
  Err.Raise 5, "stdRuntime.JumpToLine", "Expected simple statements in the same procedure and a conditional If before a backward jump."
#Else
  Err.Raise vbObjectError + 2100, "stdRuntime.JumpToLine", "This experimental build requires Windows 64-bit VBA7."
#End If
End Sub

#If Win64 Then
Private Function LineSize(ByRef lines As TLines, ByVal index As Long) As Long
  LineSize = ReadLong(lines.Table + index * 12 + 6) And &HFFFF&
End Function

'Return the next statement boundary only for a complete, ordinary Bos record.
Private Function StatementEnd(ByVal address As LongPtr, ByVal limit As LongPtr) As LongPtr
  If address + 6 > limit Then Exit Function
  If (ReadLong(address) And &HFFFF&) <> &H267 Then Exit Function
  Dim size As Long
  size = ReadLong(address + 2) And &HFFFF&
  If size < 6 Or size Mod 2 <> 0 Or address + size > limit Then Exit Function
  StatementEnd = address + size
End Function

Private Function AfterCall(ByVal frame As LongPtr, ByRef lines As TLines, ByVal member As String, ByVal remaining As Long) As LongPtr
  If Not This.CanEditFrame Then Err.Raise vbObjectError + 2100, "stdRuntime." & member, "Frame editing requires Windows x64 VBE7 7.01.1164."
  If EbMode <> EbRun Or frame = 0 Then GoTo Invalid
  If ReadPtr(frame + &H50) <> 0 Then GoTo Invalid
  Dim info As LongPtr, typeData As LongPtr, definition As LongPtr, bos As LongPtr, ip As LongPtr
  ResolveLines frame, lines, info, typeData, definition
  bos = ReadPtr(frame + &H88) - 2
  ip = ReadPtr(frame + &H60)
  If bos < lines.CodeBase Or ip < bos + 8 Then GoTo Invalid
  AfterCall = StatementEnd(bos, lines.CodeEnd)
  If AfterCall = 0 Or ip + remaining <> AfterCall Then GoTo Invalid
  If (ReadLong(ip - 2) And &HFFFF&) <> &H1F2 Then GoTo Invalid 'VCallBasicHresult
  Exit Function
Invalid:
  Err.Raise 5, "stdRuntime." & member, "Expected a direct standalone call in a running VBA procedure outside an active error handler."
End Function

'VBE7 emits separate Bos records for the condition and the call, even for
'a single-line If. BranchF stores the false destination relative to CodeBase.
Private Function IsLoopTest(ByVal bos As LongPtr, ByVal finish As LongPtr, ByVal exitOffset As LongPtr) As Boolean
  If finish - bos <> 26 Then Exit Function
  If (ReadLong(bos + 6) And &HFFFF&) <> &H292 Then Exit Function 'FLdI4
  Select Case ReadLong(bos + 12) And &HFFFF&
    Case &H292, &H5F0 'FLdI4, LitI4
    Case Else: Exit Function
  End Select
  Select Case ReadLong(bos + 18) And &HFFFF&
    Case &H3F, &H50, &H61, &H72, &H83, &H94 'Long =, <>, <=, >=, <, >
    Case Else: Exit Function
  End Select
  If (ReadLong(bos + 20) And &HFFFF&) <> &H2C7 Then Exit Function 'BranchF
  IsLoopTest = (ReadLong(bos + 22) = exitOffset)
End Function

'Accept only known fixed-size operations. Never jump across branches, loop
'setup, handler changes, With temporaries or unknown instruction layouts.
Private Function CanSkip(ByVal ip As LongPtr, ByVal finish As LongPtr) As Boolean
  If ip >= finish Then Exit Function
  Do While ip < finish
    Select Case ReadLong(ip) And &HFFFF&
      Case &H265, &HC4, &HD0, &H662 'Stop, AddI4, SubI4, Debug2
        ip = ip + 2
      Case &H5F7 'LitStr indexes the string table with a word
        ip = ip + 4
      Case &H291, &H292, &H2B1, &H2B2, &H5F0, &H5F1, &H65E 'Local integers, literals, PrintObject
        ip = ip + 6
      Case Else
        Exit Function
    End Select
  Loop
  CanSkip = (ip = finish)
End Function

'Bind the temporary returned by Try to its caller's matching End With.
'@protected
'@param owner - Receiver on which Catch will be read.
Friend Sub protBeginTry(ByVal owner As stdRuntime)
  EnsureRuntime "Try"
  Dim caller As LongPtr, frame As LongPtr, lines As TLines, address As LongPtr, finish As LongPtr, slot As Long
  caller = CallerFrame()
  If This.GuardFrame <> 0 Or Me Is owner Then GoTo Invalid
  Dim location As Variant
  location = FrameLocation(caller, False)
  If location(0) <> "stdRuntime" Or location(1) <> "Try" Then GoTo Invalid
  frame = ReadPtr(caller)
  address = AfterCall(frame, lines, "Try", 16)
  'Result load followed by FStAdFunc into the hidden With temporary.
  If (ReadLong(address - 12) And &HFFFF&) <> &H365 Then GoTo Invalid
  If (ReadLong(address - 6) And &HFFFF&) <> &H2C2 Then GoTo Invalid
  slot = ReadLong(address - 4)
  If slot >= 0 Then GoTo Invalid
  Dim opening As LongPtr, openingSize As Long, nested As New Collection
  opening = ReadPtr(frame + &H88) - 2
  openingSize = CLng(address - opening)
  Do While address < lines.CodeEnd
    finish = StatementEnd(address, lines.CodeEnd)
    If finish = 0 Then Exit Do
    'Only matching inline guards can unwind their own With temporaries.
    If finish - address = openingSize Then
      If SameTryCall(opening, address, openingSize) Then nested.Add ReadLong(finish - 4)
    ElseIf finish - address = 14 Then
      If ReadLong(address + 6) = &H2B801EC Then 'LitNothing, FStAd
        If nested.Count > 0 Then
          If ReadLong(address + 10) <> nested(nested.Count) Then GoTo UnsupportedWith
          nested.Remove nested.Count
        ElseIf ReadLong(address + 10) = slot Then
          This.PreviousHandler = ReadPtr(frame + &H48)
          This.GuardEnd = address
          Set This.Owner = owner
          owner.protSetError 0, "", ""
          This.GuardFrame = frame
          WriteSlot frame + &H48, address, 8
          Exit Sub
        Else
          GoTo UnsupportedWith
        End If
      End If
    End If
    address = finish
  Loop
  GoTo Invalid
UnsupportedWith:
  Err.Raise 5, "stdRuntime.Try", "Only matching inline Try blocks may be nested inside an inline Try."
Invalid:
  Err.Raise 5, "stdRuntime.Try", "Use With stdRuntime.Try and a matching End With on separate lines."
End Sub

'Compare the compiled opening statement, excluding the Bos header and
'the destination With slot. Require the same receiver and missing argument.
Private Function SameTryCall(ByVal opening As LongPtr, ByVal candidate As LongPtr, ByVal size As Long) As Boolean
  Dim i As Long
  For i = 6 To size - 6 Step 2
    If (ReadLong(opening + i) And &HFFFF&) <> (ReadLong(candidate + i) And &HFFFF&) Then Exit Function
  Next
  SameTryCall = True
End Function

Private Sub Class_Terminate()
  If This.GuardFrame = 0 Then Exit Sub
  Dim number As Long, source As String, description As String, frame As LongPtr
  number = Err.Number
  source = Err.Source
  description = Err.Description
  On Error GoTo Done
  frame = CallerFrame()
  If frame <> This.GuardFrame Then Exit Sub
  If ReadPtr(frame + &H48) <> This.GuardEnd Then Exit Sub
  WriteSlot frame + &H48, This.PreviousHandler, 8
  'As for Resume, clear the saved exception site before another error can fire.
  Dim fault As LongPtr, site As Long
  fault = ReadPtr(frame + &H50)
  If fault <> 0 Then
    WriteSlot frame + &H50, CLngPtr(0), 8
    Dim lines As TLines, info As LongPtr, typeData As LongPtr, definition As LongPtr
    On Error Resume Next 'A missing line mapping must not lose the original error.
    ResolveLines frame, lines, info, typeData, definition
    site = StatementLine(lines, fault)
    Dim title As String, procName As String
    If info <> 0 And typeData <> 0 And definition <> 0 Then FrameNames info, typeData, definition, title, procName
    Dim labelName As String
    labelName = StatementLabel(lines, typeData, site)
    This.Owner.protSetError number, source, description, site, title, procName, labelName
    Err.Clear
  Else
    This.Owner.protSetError 0, "", ""
  End If
Done:
End Sub
#End If

'Locate the statement that transferred control to the caller's active On Error GoTo handler.
'@returns - One-based module line, or zero when the caller has no saved exception site.
'@remark Read before Resume. A propagated error identifies the call site in the handling procedure. This does not assign Erl.
'@example Failed:
' Debug.Print Err.Number, stdRuntime.ErrorLine
Public Property Get ErrorLine() As Long
#If Win64 Then
  EnsureRuntime "ErrorLine"
  Dim frame As LongPtr
  frame = CallerFrame()
  If ReadPtr(frame + &H50) <> 0 Then ErrorLine = FrameLocation(frame, True)(3)
#Else
  Err.Raise vbObjectError + 2100, "stdRuntime.ErrorLine", "This experimental build requires Windows 64-bit VBA7."
#End If
End Property

'The nearest label at or before ErrorLine in the caller's handling procedure.
'@returns - Label name or line number as text, or an empty string without a saved site or available label.
'@remark Experimental on Windows x64 VBE7 7.01.1164. Read in an On Error GoTo handler before Resume.
'@example Failed:
' Debug.Print Err.Number, stdRuntime.ErrorLabel
' Resume Next
Public Property Get ErrorLabel() As String
#If Win64 Then
  EnsureRuntime "ErrorLabel"
  If Not This.CanEditFrame Then Exit Property
  Dim frame As LongPtr, fault As LongPtr
  frame = CallerFrame()
  fault = ReadPtr(frame + &H50)
  If fault = 0 Then Exit Property
  Dim lines As TLines, info As LongPtr, typeData As LongPtr, definition As LongPtr
  ResolveLines frame, lines, info, typeData, definition
  ErrorLabel = StatementLabel(lines, typeData, StatementLine(lines, fault))
#End If
End Property

'Snapshot live VBA frames, starting with the direct caller.
'@returns - Collection of Array(module name, procedure name, current line, error line). Lines are one-based or zero if unavailable.
'@remark Frames already unwound are absent. The debugger mode is unchanged.
'@example Dim row As Variant
' For Each row In stdRuntime.GetCallStack()
'   Debug.Print row(0), row(1), row(2), row(3)
' Next
Public Function GetCallStack() As Collection
#If Win64 Then
  EnsureRuntime "GetCallStack"
  Dim frame As LongPtr, rows As New Collection
  frame = CallerFrame()
  Do While frame <> 0
    If rows.Count >= 1024 Then Fail "Too many VBA frames."
    rows.Add FrameLocation(frame, False)
    frame = ReadPtr(frame)
  Loop
  Set GetCallStack = rows
#Else
  Err.Raise vbObjectError + 2100, "stdRuntime.GetCallStack", "This experimental build requires Windows 64-bit VBA7."
#End If
End Function

'Read the four version components reported by the engine.
'@returns - Major.minor.build.revision, for example 7.1.1164.16.
Public Property Get EbGetVersion() As String
#If Win64 Then
  EnsureRuntime "EbGetVersion"
  Dim major As Long, minor As Long, build As Long, revision As Long
  Call Native(ProcEbGetVersion, vbEmpty, VarPtr(major), VarPtr(minor), VarPtr(build), VarPtr(revision))
  EbGetVersion = major & "." & minor & "." & build & "." & revision
#Else
  Err.Raise vbObjectError + 2100, "stdRuntime.EbGetVersion", "This experimental build requires Windows 64-bit VBA7."
#End If
End Property

'Whether the VBA engine is initialized. A macro normally observes True.
'@returns - Boolean value reported by VBE7.
Public Property Get IsVBAInitialized() As Boolean
#If Win64 Then
  EnsureRuntime "IsVBAInitialized"
  IsVBAInitialized = Native(ProcIsVBAInitialized, vbLong)
#Else
  Err.Raise vbObjectError + 2100, "stdRuntime.IsVBAInitialized", "This experimental build requires Windows 64-bit VBA7."
#End If
End Property

'Native debugger stepping mode. Zero means no stepping.
'@returns - Long value reported by VBE7.
Public Property Get EbGetStepMode() As Long
#If Win64 Then
  EnsureRuntime "EbGetStepMode"
  EbGetStepMode = Native(ProcEbGetStepMode, vbLong)
#Else
  Err.Raise vbObjectError + 2100, "stdRuntime.EbGetStepMode", "This experimental build requires Windows 64-bit VBA7."
#End If
End Property

'Whether the engine considers all modules in this project compiled.
'@returns - Boolean value reported by VBE7.
Public Property Get TipIsProjCompiled() As Boolean
#If Win64 Then
  EnsureRuntime "TipIsProjCompiled"
  TipIsProjCompiled = Native(ProcTipIsProjCompiled, vbLong, ExecutingProject())
#Else
  Err.Raise vbObjectError + 2100, "stdRuntime.TipIsProjCompiled", "This experimental build requires Windows 64-bit VBA7."
#End If
End Property

'Whether the engine marks this project as a wizard.
'@returns - Boolean value reported by VBE7.
Public Property Get TipIsWizard() As Boolean
#If Win64 Then
  EnsureRuntime "TipIsWizard"
  TipIsWizard = Native(ProcTipIsWizard, vbLong, ExecutingProject())
#Else
  Err.Raise vbObjectError + 2100, "stdRuntime.TipIsWizard", "This experimental build requires Windows 64-bit VBA7."
#End If
End Property

'Map a COM SCODE to a VBA error number.
'@param scode - Signed 32-bit COM status.
'@returns - Native error mapping, for example 11 for &H800A000B.
Public Function EberrOfScode(ByVal scode As Long) As Long
#If Win64 Then
  EnsureRuntime "EberrOfScode"
  EberrOfScode = Native(ProcEberrOfScode, vbLong, scode)
#Else
  Err.Raise vbObjectError + 2100, "stdRuntime.EberrOfScode", "This experimental build requires Windows 64-bit VBA7."
#End If
End Function

'Map a COM HRESULT to a VBA error number.
'@param hresult - Signed 32-bit COM status.
'@returns - Native error mapping, for example 11 for &H800A000B.
Public Function TipEberrOfHresult(ByVal hresult As Long) As Long
#If Win64 Then
  EnsureRuntime "TipEberrOfHresult"
  TipEberrOfHresult = Native(ProcTipEberrOfHresult, vbLong, hresult)
#Else
  Err.Raise vbObjectError + 2100, "stdRuntime.TipEberrOfHresult", "This experimental build requires Windows 64-bit VBA7."
#End If
End Function

'Read the project name for the project containing stdRuntime.
'@returns - The project name.
Public Property Get TipGetProjName() As String
#If Win64 Then
  EnsureRuntime "TipGetProjName"
  Dim value As String
  CheckStatus Native(ProcTipGetProjName, vbLong, ExecutingProject(), VarPtr(value)), "TipGetProjName"
  TipGetProjName = value
#Else
  Err.Raise vbObjectError + 2100, "stdRuntime.TipGetProjName", "This experimental build requires Windows 64-bit VBA7."
#End If
End Property

'Read or set the description for the project containing stdRuntime.
'@returns - The project description.
Public Property Get ProjectDescription() As String
  ProjectDescription = TipGetDocOfProject
End Property

'Set the description for the unlocked project containing stdRuntime.
'@param value - New description.
Public Property Let ProjectDescription(ByVal value As String)
#If Win64 Then
  Dim project As LongPtr
  project = EditableProject("ProjectDescription")
  ValidateProjectText value, "ProjectDescription"
  CheckStatus Native(ProcTipSetDocOfProject, vbLong, project, StrPtr(value)), "ProjectDescription"
  CheckStatus Native(ProcTipSetProjModified, vbLong, project, 1&), "ProjectDescription"
#Else
  Err.Raise vbObjectError + 2100, "stdRuntime.ProjectDescription", "This experimental build requires Windows 64-bit VBA7."
#End If
End Property

'Read or set the help file path for the project containing stdRuntime.
'@returns - The project help file path.
Public Property Get ProjectHelpFile() As String
  ProjectHelpFile = TipGetHelpFileOfProject
End Property

'Set the help file path for the unlocked project containing stdRuntime.
'@param value - New help file path.
Public Property Let ProjectHelpFile(ByVal value As String)
#If Win64 Then
  Dim project As LongPtr
  project = EditableProject("ProjectHelpFile")
  ValidateProjectText value, "ProjectHelpFile"
  CheckStatus Native(ProcTipSetHelpFileOfProject, vbLong, project, StrPtr(value)), "ProjectHelpFile"
  CheckStatus Native(ProcTipSetProjModified, vbLong, project, 1&), "ProjectHelpFile"
#Else
  Err.Raise vbObjectError + 2100, "stdRuntime.ProjectHelpFile", "This experimental build requires Windows 64-bit VBA7."
#End If
End Property

'Read or set the help context ID for the project containing stdRuntime.
'@returns - The project help context ID.
Public Property Get ProjectHelpContextID() As Long
  ProjectHelpContextID = TipGetHelpContextOfProject
End Property

'Set the help context ID for the unlocked project containing stdRuntime.
'@param value - New help context ID.
Public Property Let ProjectHelpContextID(ByVal value As Long)
#If Win64 Then
  Dim project As LongPtr
  project = EditableProject("ProjectHelpContextID")
  CheckStatus Native(ProcTipSetHelpContextOfProject, vbLong, project, value), "ProjectHelpContextID"
  CheckStatus Native(ProcTipSetProjModified, vbLong, project, 1&), "ProjectHelpContextID"
#Else
  Err.Raise vbObjectError + 2100, "stdRuntime.ProjectHelpContextID", "This experimental build requires Windows 64-bit VBA7."
#End If
End Property

'Read or set the conditional compilation arguments for the project containing stdRuntime.
'@returns - The project conditional compilation arguments.
'@example stdRuntime.ConditionalCompilationArguments = "TraceMode=1:Revision=17"
'@remark Use an empty string to clear all constants. Recompile before relying on a changed #If branch.
Public Property Get ConditionalCompilationArguments() As String
#If Win64 Then
  Dim value As String
  CheckStatus Native(ProcTipGetConstantValues, vbLong, EditableProject("ConditionalCompilationArguments"), VarPtr(value)), "ConditionalCompilationArguments"
  ConditionalCompilationArguments = value
#Else
  Err.Raise vbObjectError + 2100, "stdRuntime.ConditionalCompilationArguments", "This experimental build requires Windows 64-bit VBA7."
#End If
End Property

'Set the conditional compilation arguments for the unlocked project containing stdRuntime.
'@param value - Project constants separated by colons. Use an empty string to clear them.
'@example stdRuntime.ConditionalCompilationArguments = "TraceMode=1:Revision=17"
'@remark Recompile before relying on a changed #If branch. The setter does not reset the running project.
Public Property Let ConditionalCompilationArguments(ByVal value As String)
#If Win64 Then
  Dim project As LongPtr
  project = EditableProject("ConditionalCompilationArguments")
  ValidateProjectText value, "ConditionalCompilationArguments"
  CheckStatus Native(ProcTipSetConstantValues, vbLong, project, StrPtr(value)), "ConditionalCompilationArguments"
  CheckStatus Native(ProcTipSetProjModified, vbLong, project, 1&), "ConditionalCompilationArguments"
#Else
  Err.Raise vbObjectError + 2100, "stdRuntime.ConditionalCompilationArguments", "This experimental build requires Windows 64-bit VBA7."
#End If
End Property

#If Win64 Then
Private Function EditableProject(ByVal member As String) As LongPtr
  EnsureRuntime member
  Dim project As LongPtr, host As LongPtr
  project = ExecutingProject()
  host = Native(ProcProjectOfHandle, 20, project)
  If host = 0 Then Err.Raise 5, "stdRuntime." & member, "Missing project host."
  If Native(ProcProtection, vbLong, host) <> 0 Then Err.Raise 5, "stdRuntime." & member, "The project is protected."
  EditableProject = project
End Function

Private Sub ValidateProjectText(ByRef value As String, ByVal member As String)
  If InStr(value, vbNullChar) Or InStr(value, vbCr) Or InStr(value, vbLf) Then Err.Raise 5, "stdRuntime." & member, "Expected a single line without embedded nulls."
  If StrPtr(value) = 0 Then value = ""
End Sub
#End If

'Read the project description for the project containing stdRuntime.
'@returns - The project description.
Public Property Get TipGetDocOfProject() As String
#If Win64 Then
  EnsureRuntime "TipGetDocOfProject"
  Dim value As String
  CheckStatus Native(ProcTipGetDocOfProject, vbLong, ExecutingProject(), VarPtr(value)), "TipGetDocOfProject"
  TipGetDocOfProject = value
#Else
  Err.Raise vbObjectError + 2100, "stdRuntime.TipGetDocOfProject", "This experimental build requires Windows 64-bit VBA7."
#End If
End Property

'Read the project help file path for the project containing stdRuntime.
'@returns - The project help file path.
Public Property Get TipGetHelpFileOfProject() As String
#If Win64 Then
  EnsureRuntime "TipGetHelpFileOfProject"
  Dim value As String
  CheckStatus Native(ProcTipGetHelpFileOfProject, vbLong, ExecutingProject(), VarPtr(value)), "TipGetHelpFileOfProject"
  TipGetHelpFileOfProject = value
#Else
  Err.Raise vbObjectError + 2100, "stdRuntime.TipGetHelpFileOfProject", "This experimental build requires Windows 64-bit VBA7."
#End If
End Property

'Read the project help context ID for the project containing stdRuntime.
'@returns - The project help context ID.
Public Property Get TipGetHelpContextOfProject() As Long
#If Win64 Then
  EnsureRuntime "TipGetHelpContextOfProject"
  Dim value As Long
  CheckStatus Native(ProcTipGetHelpContextOfProject, vbLong, ExecutingProject(), VarPtr(value)), "TipGetHelpContextOfProject"
  TipGetHelpContextOfProject = value
#Else
  Err.Raise vbObjectError + 2100, "stdRuntime.TipGetHelpContextOfProject", "This experimental build requires Windows 64-bit VBA7."
#End If
End Property

'Read the engine project LCID (fixed at 1033 on 7.01.1164) for the project containing stdRuntime.
'@returns - The engine project LCID (fixed at 1033 on 7.01.1164).
Public Property Get TipGetLcid() As Long
#If Win64 Then
  EnsureRuntime "TipGetLcid"
  Dim value As Long
  CheckStatus Native(ProcTipGetLcid, vbLong, ExecutingProject(), VarPtr(value)), "TipGetLcid"
  TipGetLcid = value
#Else
  Err.Raise vbObjectError + 2100, "stdRuntime.TipGetLcid", "This experimental build requires Windows 64-bit VBA7."
#End If
End Property

'Read the project modification flag for the project containing stdRuntime.
'@returns - The project modification flag.
Public Property Get TipIsProjModified() As Boolean
#If Win64 Then
  EnsureRuntime "TipIsProjModified"
  Dim value As Long
  CheckStatus Native(ProcTipIsProjModified, vbLong, ExecutingProject(), VarPtr(value)), "TipIsProjModified"
  TipIsProjModified = value
#Else
  Err.Raise vbObjectError + 2100, "stdRuntime.TipIsProjModified", "This experimental build requires Windows 64-bit VBA7."
#End If
End Property

'Read the number of referenced libraries for the project containing stdRuntime.
'@returns - The number of referenced libraries.
Public Property Get TipGetProjRefLibCount() As Long
#If Win64 Then
  EnsureRuntime "TipGetProjRefLibCount"
  Dim value As Long
  CheckStatus Native(ProcTipGetProjRefLibCount, vbLong, ExecutingProject(), 0&, VarPtr(value)), "TipGetProjRefLibCount"
  TipGetProjRefLibCount = value
#Else
  Err.Raise vbObjectError + 2100, "stdRuntime.TipGetProjRefLibCount", "This experimental build requires Windows 64-bit VBA7."
#End If
End Property

'Read the number of projects referencing this project for the project containing stdRuntime.
'@returns - The number of projects referencing this project.
Public Property Get TipGetReferencingProjCount() As Long
#If Win64 Then
  EnsureRuntime "TipGetReferencingProjCount"
  Dim value As Long
  CheckStatus Native(ProcTipGetReferencingProjCount, vbLong, ExecutingProject(), VarPtr(value)), "TipGetReferencingProjCount"
  TipGetReferencingProjCount = value
#Else
  Err.Raise vbObjectError + 2100, "stdRuntime.TipGetReferencingProjCount", "This experimental build requires Windows 64-bit VBA7."
#End If
End Property

'Read the number of modules in the engine module list for the project containing stdRuntime.
'@returns - The number of modules in the engine module list.
Public Property Get TipGetModuleCount() As Long
#If Win64 Then
  EnsureRuntime "TipGetModuleCount"
  Dim value As Long
  CheckStatus Native(ProcTipGetModuleCount, vbLong, ExecutingProject(), ModuleFilter, VarPtr(value)), "TipGetModuleCount"
  TipGetModuleCount = value
#Else
  Err.Raise vbObjectError + 2100, "stdRuntime.TipGetModuleCount", "This experimental build requires Windows 64-bit VBA7."
#End If
End Property

'Check for a project-level name conflict.
'@param moduleName - Proposed simple module name.
'@returns - True when the engine finds no conflict. This is not a complete syntax check.
Public Function TipIsValidModuleName(ByVal moduleName As String) As Boolean
#If Win64 Then
  EnsureRuntime "TipIsValidModuleName"
  ValidateName moduleName
  TipIsValidModuleName = Native(ProcTipIsValidModuleName, vbLong, ExecutingProject(), StrPtr(moduleName))
#Else
  Err.Raise vbObjectError + 2100, "stdRuntime.TipIsValidModuleName", "This experimental build requires Windows 64-bit VBA7."
#End If
End Function

'Read a module in the project containing stdRuntime.
'@param index - Zero-based index below TipGetModuleCount.
'@returns - Array(name, description, native flags, modified). The module reference is released before returning.
Public Function TipGetModule(ByVal index As Long) As Variant
#If Win64 Then
  If index < 0 Or index >= TipGetModuleCount Then Err.Raise 9, "stdRuntime.TipGetModule", "Module index out of range."
  TipGetModule = ModuleRow(index, vbNullString)
#Else
  Err.Raise vbObjectError + 2100, "stdRuntime.TipGetModule", "This experimental build requires Windows 64-bit VBA7."
#End If
End Function

'Read a module in the project containing stdRuntime.
'@param moduleName - Simple module name in this project.
'@returns - Array(name, description, native flags, modified). The module reference is released before returning.
Public Function TipGetModuleOfName(ByVal moduleName As String) As Variant
#If Win64 Then
  EnsureRuntime "TipGetModuleOfName"
  ValidateName moduleName
  TipGetModuleOfName = ModuleRow(-1, moduleName)
#Else
  Err.Raise vbObjectError + 2100, "stdRuntime.TipGetModuleOfName", "This experimental build requires Windows 64-bit VBA7."
#End If
End Function

'Create an ordinary private VBA class in this project by name, without evaluating code.
'@param className - Simple ASCII class module name.
'@returns - A new instance after Class_Initialize runs.
'@example Dim o As Object
' Set o = stdRuntime.TipCreateInstance("Class1")
'@remark The engine compiles the target module. Use only trusted classes. Document modules and forms are unsupported.
Public Function TipCreateInstance(ByVal className As String) As Object
#If Win64 Then
  EnsureRuntime "TipCreateInstance"
  ValidateName className
  Dim info As LongPtr, result As Object, number As Long, message As String
  On Error GoTo Failed
  info = FindModule(-1, className)
  Set result = NewProjectClass(info)
  Call Native(ProcTipReleaseModule, vbEmpty, info)
  info = 0
  Set TipCreateInstance = result
  Exit Function
Failed:
  number = Err.Number
  message = Err.Description
  If info <> 0 Then Call Native(ProcTipReleaseModule, vbEmpty, info)
  Err.Raise number, "stdRuntime.TipCreateInstance", message
#Else
  Err.Raise vbObjectError + 2100, "stdRuntime.TipCreateInstance", "This experimental build requires Windows 64-bit VBA7."
#End If
End Function

'Read the current native VBA execution mode.
'@returns - EbDesign (0), EbRun (1) or EbBreak (2). A running macro normally observes EbRun.
'@example Debug.Print stdRuntime.EbMode
'@remark The values differ from VBIDE.vbext_VBAMode. Requires a verified Windows x64 VBE7 build.
Public Property Get EbMode() As EEbMode
#If Win64 Then
  On Error GoTo Failed
  EnsureRuntime "EbMode"
  EbMode = Native(ProcEbMode, vbLong)
  Exit Property
Failed:
  Err.Raise Err.Number, "stdRuntime.EbMode", Err.Description
#Else
  Err.Raise vbObjectError + 2100, "stdRuntime.EbMode", "This experimental build requires Windows 64-bit VBA7."
#End If
End Property

'Run a trusted statement or evaluate an expression in the project containing stdRuntime.
'@param code - One Immediate window line, expression or New followed by a simple ASCII class name.
'@param checkOnly - Check the line without running it. Defaults to False.
'@returns - The expression value or object, a fresh instance for New ClassName, or Null for a statement or check-only call.
'@example Dim o As Object
' Set o = stdRuntime.EbExecuteLine("New Class1")
' Debug.Print stdRuntime.EbExecuteLine("1 + 1")
'@remark Executes VBA with the host's permissions. Never pass untrusted text. Requires a verified Windows x64 VBE7 build.
'@remark An assignment takes precedence over a comparison. Use parentheses to force a comparison.
'@remark Handle errors inside the called procedure or class initializer. Unhandled errors can display a VBE dialog.
'@remark A nonzero native status raises vbObjectError + 2101 with the status in the description.
'@remark The 1023-byte ANSI limit includes the expression wrapper except for recognized assignments, Call and Debug.Print statements.
'@throws 5, Invalid line, invalid class name or nested execution.
Public Function EbExecuteLine(ByVal code As String, Optional ByVal checkOnly As Boolean = False) As Variant
#If Win64 Then
  'The Immediate window binds the result receiver to the predeclared instance.
  stdRuntime.protRunLine code, checkOnly, EbExecuteLine
#Else
  Err.Raise vbObjectError + 2100, "stdRuntime.EbExecuteLine", "This experimental build requires Windows 64-bit VBA7."
#End If
End Function

#If Win64 Then
'Run on the predeclared instance and assign the caller's Variant exactly once.
'@protected
'@param code - Trusted VBA line.
'@param checkOnly - Compile without execution.
'@param result - Output value or object.
Friend Sub protRunLine(ByVal code As String, ByVal checkOnly As Boolean, ByRef result As Variant)
  If This.Executing Then Err.Raise 5, "stdRuntime.EbExecuteLine", "Nested execution is not supported."
  On Error GoTo Failed
  EnsureRuntime "EbExecuteLine"
  code = Trim$(code)
  If Len(code) > 1023 Or InStr(code, vbNullChar) Or InStr(code, vbCr) Or InStr(code, vbLf) Then
    Err.Raise 5, , "Expected a single VBA line of up to 1023 bytes."
  End If
  Dim isNew As Boolean, className As String, tokens As String
  tokens = Trim$(Replace(code, vbTab, " "))
  If Len(tokens) = 0 Or LCase$(tokens) = "new" Then Err.Raise 5, , "Expected a VBA statement or New ClassName."
  isNew = LCase$(Left$(tokens, 4)) = "new "
  If isNew Then
    className = Trim$(Mid$(tokens, 5))
    ValidateName className
    code = "New " & className
  End If
  'EbExecuteLine converts its wide string to the system ANSI code page.
  Dim encoded As String
  encoded = StrConv(code, vbFromUnicode)
  If LenB(encoded) > 1023 Or StrConv(encoded, vbUnicode) <> code Then Err.Raise 5, , "Expected at most 1023 bytes of lossless ANSI text."

  This.Executing = True
  Dim project As LongPtr, expression As String, status As Long, capture As Boolean
  project = ExecutingProject()
  expression = "Call stdRuntime.protLineResult(" & code & ")"
  'Resolve ambiguity using compile-only calls. Never retry after execution.
  Dim assignment As Boolean
  If HasAssignment(code) Then assignment = (LineStatus(code, project, True) = 0)
  If Not assignment And LenB(StrConv(expression, vbFromUnicode)) > 1023 Then
    'An oversized function call can also compile as a statement and silently lose its result.
    If LCase$(Left$(tokens, 5)) <> "call " And LCase$(Left$(tokens, 12)) <> "debug.print " Then Err.Raise 5, , "The wrapped expression exceeds 1023 ANSI bytes."
  ElseIf Not assignment Then
    status = LineStatus(expression, project, True)
    capture = (status = 0)
    If isNew Then CheckStatus status, "EbExecuteLine"
  End If
  If capture Then code = expression
  If Not checkOnly Then
    CheckStatus LineStatus(code, project, False), "EbExecuteLine"
  ElseIf Not (capture Or assignment) Then
    CheckStatus LineStatus(code, project, True), "EbExecuteLine"
  End If

  If checkOnly Or Not capture Then
    result = Null
  Else
    If IsEmpty(This.LineResult) Then Fail "The expression did not return a value."
    If IsObject(This.LineResult(0)) Then
      Set result = This.LineResult(0)
    Else
      result = This.LineResult(0)
    End If
  End If
  This.LineResult = Empty
  This.Executing = False
  Exit Sub
Failed:
  Dim errorNumber As Long, errorText As String
  errorNumber = Err.Number
  errorText = Err.Description
  This.LineResult = Empty
  This.Executing = False
  Err.Raise errorNumber, "stdRuntime.EbExecuteLine", errorText
End Sub

'A top-level equals may be an assignment. Ignore strings and argument lists.
Private Function HasAssignment(ByVal code As String) As Boolean
  If InStr(code, "=") = 0 Then Exit Function
  Dim i As Long, depth As Long, quoted As Boolean, ch As String
  For i = 1 To Len(code)
    ch = Mid$(code, i, 1)
    If ch = """" Then
      quoted = Not quoted
    ElseIf Not quoted Then
      Select Case ch
        Case "'": Exit Function
        Case "(": depth = depth + 1
        Case ")": depth = depth - 1
        Case "="
          If depth = 0 Then
            HasAssignment = True
            Exit Function
          End If
      End Select
    End If
  Next
End Function

Private Function LineStatus(ByVal code As String, ByVal project As LongPtr, ByVal checkOnly As Boolean) As Long
  LineStatus = Native(ProcEbExecuteLine, vbLong, StrPtr(code), project, 0&, Abs(CLng(checkOnly)))
End Function

'EbExecuteLine returns a status. Box the result to preserve Empty and object identity.
'@protected
'@param value - Value or object from this evaluation.
Friend Sub protLineResult(ByVal value As Variant)
  If Not This.Executing Then Err.Raise 5, "stdRuntime.EbExecuteLine", "No line is executing."
  This.LineResult = Array(value)
End Sub

'Read the project of this frame, independent of the active VBE window.
Private Function ExecutingProject(Optional ByRef execProject As LongPtr = 0) As LongPtr
  Dim threadGlobal As LongPtr, frame As LongPtr, bytesRead As LongPtr
  Dim objectInfo As LongPtr
  threadGlobal = ReadPtr(ObjPtr(VBA.Err) + 48)
  'Capture here so the frame stays live while we follow the project chain.
  If ReadProcessMemory(GetCurrentProcess(), threadGlobal + 16, frame, 8, bytesRead) = 0 Or bytesRead <> 8 Then Fail "Cannot capture the execution frame."
  objectInfo = ReadPtr(ReadPtr(frame + 24))
  execProject = ReadPtr(ReadPtr(objectInfo + 8) + 8)
  ExecutingProject = ReadPtr(execProject + 16) 'ExecProj::Pgenproj / HprojOfPexecproj
  If ExecutingProject = 0 Then Fail "Cannot resolve the executing project."
End Function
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
Private Sub CheckStatus(ByVal status As Long, ByVal operation As String)
  If status <> 0 Then Err.Raise vbObjectError + 2101, "stdRuntime." & operation, operation & " failed with status " & status & "."
End Sub

Private Sub ValidateName(ByVal value As String)
  If Len(value) > 255 Or Not value Like "[A-Za-z]*" Or value Like "*[!A-Za-z0-9_]*" Then Err.Raise 5, "stdRuntime", "Expected a simple ASCII name."
End Sub

'Both TipGetModule entry points return one owned BASIC_TYPEINFO reference.
Private Function FindModule(ByVal index As Long, ByVal moduleName As String) As LongPtr
  Dim project As LongPtr, info As LongPtr
  project = ExecutingProject()
  If index < 0 Then
    CheckStatus Native(ProcTipGetModuleOfName, vbLong, project, StrPtr(moduleName), ModuleFilter, VarPtr(info)), "TipGetModuleOfName"
  Else
    CheckStatus Native(ProcTipGetModule, vbLong, project, index, ModuleFilter, VarPtr(info)), "TipGetModule"
  End If
  If info = 0 Then Fail "No module was returned."
  FindModule = info
End Function

'Validate after the caller owns the reference, so failed reads also release it.
Private Function ModuleFlags(ByVal info As LongPtr) As Long
  If ReadPtr(info) <> This.Module + This.Offset(ProcBasicTypeVTable) Then Fail "Unexpected module type."
  If ReadPtr(info + &H98) <> ExecutingProject() Then Fail "Expected a module in this project."
  CheckStatus Native(ProcEbGetModuleFlags, vbLong, info, VarPtr(ModuleFlags)), "EbGetModuleFlags"
End Function

Private Function ModuleRow(ByVal index As Long, ByVal moduleName As String) As Variant
  Dim info As LongPtr, title As String, doc As String, flags As Long, modified As Long
  Dim number As Long, message As String, origin As String
  On Error GoTo Failed
  info = FindModule(index, moduleName)
  flags = ModuleFlags(info)
  CheckStatus Native(ProcTipGetModuleName, vbLong, info, VarPtr(title)), "TipGetModuleName"
  CheckStatus Native(ProcTipGetDocOfModule, vbLong, info, VarPtr(doc)), "TipGetDocOfModule"
  CheckStatus Native(ProcTipIsModuleModified, vbLong, info, VarPtr(modified)), "TipIsModuleModified"
  ModuleRow = Array(title, doc, flags, CBool(modified))
  Call Native(ProcTipReleaseModule, vbEmpty, info)
  Exit Function
Failed:
  number = Err.Number
  message = Err.Description
  origin = Err.Source
  If info <> 0 Then Call Native(ProcTipReleaseModule, vbEmpty, info)
  Err.Raise number, origin, message
End Function

Private Function NewProjectClass(ByVal info As LongPtr) As Object
  'Restrict activation to the ordinary private class flags observed in the test hosts.
  If ModuleFlags(info) <> &H402 Then Err.Raise 5, , "Expected a private class module."
  Dim execProject As LongPtr, execModule As LongPtr, index As Long, objectInfo As LongPtr
  Call ExecutingProject(execProject)
  CheckStatus Native(ProcTipCompileModule, vbLong, info), "TipCompileModule"
  index = ReadLong(info + &HA0) And &HFFFF&
  execModule = ReadPtr(ReadPtr(execProject + &H1040) + index * 8)
  If ReadPtr(execModule + &H20) <> info Or ReadPtr(execModule + 8) = 0 Then Fail "Missing class instance manager."
  objectInfo = ReadPtr(execModule + &H28)
  If objectInfo = 0 Then Fail "Missing class runtime information."
  If ReadPtr(ReadPtr(objectInfo + 8) + 8) <> execProject Or ReadIndex(objectInfo) <> index Then Fail "Inconsistent class metadata."
  'Match FORMSCOLL::AddFormA. Receive an owned IUnknown and let VBA query IDispatch.
  Dim iid(0 To 3) As Long, instance As IUnknown
  iid(2) = &HC0&
  iid(3) = &H46000000
  CheckStatus Native(ProcTipCreateInstance, vbLong, objectInfo, CLngPtr(0), VarPtr(iid(0)), VarPtr(instance)), "TipCreateInstance"
  If instance Is Nothing Then Fail "No instance was returned."
  Set NewProjectClass = instance
End Function

'Skip this helper and the public accessor. The returned frame remains live.
Private Function CallerFrame() As LongPtr
  Dim threadGlobal As LongPtr, frame As LongPtr, bytesRead As LongPtr
  threadGlobal = ReadPtr(ObjPtr(VBA.Err) + 48)
  If ReadProcessMemory(GetCurrentProcess(), threadGlobal + 16, frame, 8, bytesRead) = 0 Or bytesRead <> 8 Then Fail "Cannot capture the execution frame."
  CallerFrame = ReadPtr(ReadPtr(frame))
  If CallerFrame = 0 Then Fail "No VBA caller."
End Function

Private Function ReadIndex(ByVal objectInfo As LongPtr) As Long
  Dim bits As Long
  bits = ReadLong(objectInfo)
  ReadIndex = (bits And &H7FFF0000) \ &H10000
  If bits < 0 Then ReadIndex = ReadIndex + 32768
End Function

Private Sub ResolveProcedure(ByVal frame As LongPtr, ByRef moduleInfo As LongPtr, ByRef root As LongPtr, ByRef rtmi As LongPtr, ByRef typeData As LongPtr, ByRef functionDef As Long)
  'Use checked reads for the EXFRAME -> BASIC_TYPEROOT chain before native calls.
  rtmi = ReadPtr(frame + 24)
  Dim memberId As Long, invokeKind As Long, members As LongPtr
  Dim objectInfo As LongPtr, execProject As LongPtr, execModule As LongPtr, moduleIndex As Long
  objectInfo = ReadPtr(rtmi)
  moduleIndex = ReadIndex(objectInfo)
  execProject = ReadPtr(ReadPtr(objectInfo + 8) + 8)
  execModule = ReadPtr(ReadPtr(execProject + &H1040) + moduleIndex * 8)
  moduleInfo = ReadPtr(execModule + &H20)
  root = ReadPtr(moduleInfo + &H28)
  If root = 0 Then Fail "The selected frame has no BASIC_TYPEROOT."
  memberId = Native(ProcMemidOfRtmi, vbLong, ReadPtr(rtmi), rtmi, VarPtr(invokeKind))
  CheckHR Native(ProcGetTypeMembers, vbLong, root, VarPtr(members)), "GetDtmbrs"
  If members = 0 Then Fail "No local-variable type metadata is available."
  typeData = members + 16
  functionDef = Native(ProcFunctionDefinition, vbLong, typeData, memberId, invokeKind)
  If functionDef = -1 Then Fail "Cannot resolve the procedure definition."
End Sub

Private Sub ResolveLines(ByVal frame As LongPtr, ByRef lines As TLines, ByRef info As LongPtr, ByRef typeData As LongPtr, ByRef definition As LongPtr)
  Dim root As LongPtr, functionDef As Long, src As LongPtr
  ResolveProcedure frame, info, root, lines.CodeEnd, typeData, functionDef
  CheckHR Native(ProcGetSource, vbLong, root, VarPtr(src)), "GetBTSrc"
  If src = 0 Then Fail "Missing module source metadata."
  definition = Native(ProcVariableDefinition, 20, typeData, functionDef, 0&)
  lines.First = Native(ProcFirstLine, vbLong, src, functionDef)
  lines.Count = ReadLong(definition + &H44) And &HFFFF&
  lines.Source = src
  lines.Table = ReadPtr(src + &H50)
  If lines.Table = 0 Or lines.First < 0 Or lines.Count = 0 Or lines.First + lines.Count > (ReadLong(src + &H80) And &HFFFF&) Then Fail "Invalid procedure line table."
  lines.CodeBase = lines.CodeEnd - ReadLong(lines.CodeEnd + 12)
End Sub

Private Sub FrameNames(ByVal info As LongPtr, ByVal typeData As LongPtr, ByVal definition As LongPtr, ByRef title As String, ByRef procName As String)
  If ReadPtr(info) <> This.Module + This.Offset(ProcBasicTypeVTable) Then Fail "Unexpected frame type."
  CheckStatus Native(ProcTipGetModuleName, vbLong, info, VarPtr(title)), "TipGetModuleName"
  procName = ReadAnsi(Native(ProcNameString, 20, ReadPtr(typeData + &H88), Native(ProcNameHandle, 20, definition)))
End Sub

Private Function FrameLocation(ByVal frame As LongPtr, ByVal errorOnly As Boolean) As Variant
  Dim lines As TLines, info As LongPtr, typeData As LongPtr, definition As LongPtr
  ResolveLines frame, lines, info, typeData, definition
  Dim title As String, procName As String, current As Long, fault As Long
  'BasicExceptionHandler saves PtexIpBos in NtexExcCause until Resume.
  fault = StatementLine(lines, ReadPtr(frame + &H50))
  If Not errorOnly Then
    FrameNames info, typeData, definition, title, procName
    current = StatementLine(lines, ReadPtr(frame + &H88) - 2)
  End If
  FrameLocation = Array(title, procName, current, fault)
End Function

'Bound the OPCODE_MGR::LineOfOtex search to this procedure. Each descriptor
'contains the byte count for one line. Zero-length entries cover non-code lines.
Private Function StatementLine(ByRef lines As TLines, ByVal statement As LongPtr) As Long
  If statement = 0 Or statement < lines.CodeBase Then Exit Function
  Dim i As Long, limit As LongPtr
  limit = lines.CodeBase
  For i = lines.First To lines.First + lines.Count - 1
    limit = limit + LineSize(lines, i)
    If statement < limit Then
      StatementLine = i + 1
      Exit Function
    End If
  Next
End Function

'VBE7 7.01.1164 BASIC_TYPESRC::IsLabelLine and OPCODE_MGR::GetLine.
'The +4 length and +8 offset address the original opcode stream. The +6
'length used by StatementLine counts executable bytes, often zero for labels.
Private Function StatementLabel(ByRef lines As TLines, ByVal typeData As LongPtr, ByVal site As Long) As String
  If site <= lines.First Or site > lines.First + lines.Count Then Exit Function
  If lines.Source = 0 Or typeData = 0 Then Exit Function
  Dim opcodes As LongPtr, row As LongPtr, i As Long, offset As Long, header As Long, nameId As Long
  opcodes = ReadPtr(lines.Source + &H58)
  If opcodes = 0 Then Exit Function
  For i = site - 1 To lines.First Step -1
    row = lines.Table + i * 12
    If (ReadLong(row) And &H8000&) <> 0 Then 'Active conditional compilation branch
      If (ReadLong(row + 4) And &HFFFF&) >= 4 Then
        offset = ReadLong(row + 8)
        If offset < 0 Then Exit Function
        header = ReadLong(opcodes + offset)
        Select Case header And &H3FF&
          Case &HA3, &HA8 'Named label or numeric line label, followed by Hlnam
            nameId = CLng((CLngLng(header) And &HFFFF0000^) \ &H10000)
            If nameId < 2 Or nameId >= &HFFFE& Then Exit Function
            StatementLabel = ReadAnsi(Native(ProcNameString, 20, ReadPtr(typeData + &H88), nameId))
            Exit Function
        End Select
      End If
    End If
  Next
End Function

Private Function ReadLocals(ByVal frame As LongPtr, ByVal printValues As Boolean, ByVal expand As Boolean) As Collection
  Dim root As LongPtr, rtmi As LongPtr, typeData As LongPtr, exmgr As LongPtr
  Dim functionDef As Long, count As Long, handles As LongPtr
  Dim errorNumber As Long, errorText As String
  On Error GoTo CleanupError
  Dim moduleInfo As LongPtr
  ResolveProcedure frame, moduleInfo, root, rtmi, typeData, functionDef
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

Private Sub EnsureRuntime(Optional ByVal member As String = "GetVars")
  If This.Module <> 0 Then Exit Sub
  Dim module As LongPtr, pe As LongPtr
  module = GetModuleHandle(StrPtr("VBE7.DLL"))
  If module = 0 Then Err.Raise vbObjectError + 2100, "stdRuntime." & member, "VBE7.DLL is not loaded."
  pe = module + ReadLong(module + &H3C)
  If ReadLong(pe) <> &H4550 Then Err.Raise vbObjectError + 2100, "stdRuntime." & member, "Invalid VBE7 PE header."
  Dim stamp As Long, imageSize As Long, checksum As Long
  stamp = ReadLong(pe + 8)
  imageSize = ReadLong(pe + &H50)
  checksum = ReadLong(pe + &H58)
  If stamp = &H6A1DEE6A And imageSize = &H454000 And checksum = &H44870C Then
    This.Offset(ProcEbMode) = &HFD264
    This.Offset(ProcEbExecuteLine) = &HF000C
    This.Offset(ProcEbGetVersion) = &HFA1F0
    This.Offset(ProcIsVBAInitialized) = &HFA07C
    This.Offset(ProcEbGetStepMode) = &HFFCB8
    This.Offset(ProcTipEberrOfHresult) = &HE5084
    This.Offset(ProcEberrOfScode) = &H212A64
    This.Offset(ProcTipIsProjCompiled) = &HE40E4
    This.Offset(ProcTipIsWizard) = &HE5F74
    This.Offset(ProcTipGetDocOfProject) = &HE4684
    This.Offset(ProcTipGetProjName) = &HE2BD8
    This.Offset(ProcTipGetHelpContextOfProject) = &HE47D4
    This.Offset(ProcTipGetHelpFileOfProject) = &HE4780
    This.Offset(ProcTipIsProjModified) = &HE2B0C
    This.Offset(ProcTipGetLcid) = &H16691C
    This.Offset(ProcTipGetProjRefLibCount) = &HE2D74
    This.Offset(ProcTipGetReferencingProjCount) = &HE2C98
    This.Offset(ProcTipGetModuleCount) = &HE42F0
    This.Offset(ProcTipGetModule) = &HE4364
    This.Offset(ProcTipGetModuleName) = &HE43D8
    This.Offset(ProcEbGetModuleFlags) = &HEF858
    This.Offset(ProcTipGetDocOfModule) = &HE46E4
    This.Offset(ProcTipIsModuleModified) = &HE2628
    This.Offset(ProcTipReleaseModule) = &HE1C48
    This.Offset(ProcTipGetModuleOfName) = &HE35C0
    This.Offset(ProcTipIsValidModuleName) = &HE45A8
    This.Offset(ProcGetSource) = &H17A650
    This.Offset(ProcFirstLine) = &H215340
    This.Offset(ProcBasicTypeVTable) = &H3B91C8
    This.Offset(ProcTipCreateInstance) = &HE560C
    This.Offset(ProcTipCompileModule) = &HE1F20
    This.Offset(ProcTipGetConstantValues) = &HE2A38
    This.Offset(ProcTipSetConstantValues) = &HE29EC
    This.Offset(ProcTipSetDocOfProject) = &HE4BB8
    This.Offset(ProcTipSetHelpFileOfProject) = &HE4DAC
    This.Offset(ProcTipSetHelpContextOfProject) = &HE4E54
    This.Offset(ProcTipSetProjModified) = &HE2B6C
    This.Offset(ProcProjectOfHandle) = &H3F83C
    This.Offset(ProcProtection) = &H426D0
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
    This.CanEditFrame = True
    This.Offset(ProcEbMode) = &HFD3DC
    This.Offset(ProcEbExecuteLine) = &HF0118
    This.Offset(ProcEbGetVersion) = &HFA368
    This.Offset(ProcIsVBAInitialized) = &HFA1F4
    This.Offset(ProcEbGetStepMode) = &HFFE30
    This.Offset(ProcTipEberrOfHresult) = &HE5150
    This.Offset(ProcEberrOfScode) = &H213414
    This.Offset(ProcTipIsProjCompiled) = &HE41B0
    This.Offset(ProcTipIsWizard) = &HE6040
    This.Offset(ProcTipGetDocOfProject) = &HE4750
    This.Offset(ProcTipGetProjName) = &HE2CA4
    This.Offset(ProcTipGetHelpContextOfProject) = &HE48A0
    This.Offset(ProcTipGetHelpFileOfProject) = &HE484C
    This.Offset(ProcTipIsProjModified) = &HE2BD8
    This.Offset(ProcTipGetLcid) = &H1673A0
    This.Offset(ProcTipGetProjRefLibCount) = &HE2E40
    This.Offset(ProcTipGetReferencingProjCount) = &HE2D64
    This.Offset(ProcTipGetModuleCount) = &HE43BC
    This.Offset(ProcTipGetModule) = &HE4430
    This.Offset(ProcTipGetModuleName) = &HE44A4
    This.Offset(ProcEbGetModuleFlags) = &HEF964
    This.Offset(ProcTipGetDocOfModule) = &HE47B0
    This.Offset(ProcTipIsModuleModified) = &HE26F4
    This.Offset(ProcTipReleaseModule) = &HE1D14
    This.Offset(ProcTipGetModuleOfName) = &HE368C
    This.Offset(ProcTipIsValidModuleName) = &HE4674
    This.Offset(ProcGetSource) = &H17B080
    This.Offset(ProcFirstLine) = &H215CE0
    This.Offset(ProcBasicTypeVTable) = &H3BA258
    This.Offset(ProcTipCreateInstance) = &HE56D8
    This.Offset(ProcTipCompileModule) = &HE1FEC
    This.Offset(ProcTipGetConstantValues) = &HE2B04
    This.Offset(ProcTipSetConstantValues) = &HE2AB8
    This.Offset(ProcTipSetDocOfProject) = &HE4C84
    This.Offset(ProcTipSetHelpFileOfProject) = &HE4E78
    This.Offset(ProcTipSetHelpContextOfProject) = &HE4F20
    This.Offset(ProcTipSetProjModified) = &HE2C38
    This.Offset(ProcProjectOfHandle) = &H3F810
    This.Offset(ProcProtection) = &H426A4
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
    Err.Raise vbObjectError + 2100, "stdRuntime." & member, "Unsupported VBE7 binary. This prototype requires a verified x64 build (7.01.1158 or 7.01.1164)."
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
