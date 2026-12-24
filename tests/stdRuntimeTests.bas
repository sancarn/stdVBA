Attribute VB_Name = "stdRuntimeTests"
'@module
'@aidate 2026-12-24
'@aidesc Codex added tests for aggregate expansion, object lifetimes, execution mode, line execution, error diagnostics including native label lookup, callback and inline handlers, jumps, class activation, project properties and RTTI discovery and fallback.
Option Explicit

Private Type TPoint
  X As Long
  Caption As String
End Type

Private Type TSample
  Point As TPoint
  Fixed(1 To 2) As Long
  Labels() As String
  Items As Collection
End Type

Private Enum ESample
  SampleValue = 1
End Enum

Private emptyCapture As Collection
Public LineMarker As Long

#If Win64 Then
'Run independently of the build guard. No discovered pointer is called.
Public Function RuntimeRttiProbe() As String
  On Error GoTo Failed
  Dim rows As Collection, row As Variant, count As Long, details As String
  Set rows = stdRuntime.protProbeRTTI()
  For Each row In rows
    If row(1) <> 0 Then count = count + 1
    details = details & vbCrLf & row(0) & " " & Hex$(row(1))
  Next
  RuntimeRttiProbe = count & "/" & rows.Count & " candidates" & details
  Exit Function
Failed:
  RuntimeRttiProbe = "FAIL " & Err.Number & ": " & Err.Description
End Function

'Compare every candidate with the known build only after discovery.
Public Function RuntimeRttiTests() As String
  On Error GoTo Failed
  Dim rows As Collection, row As Variant, differences As String, independent As Collection
  Set independent = stdRuntime.protProbeRTTI()
  Set rows = stdRuntime.protProbeRTTI(True)
  AssertEqual rows.Count, 61, "RTTI profile size"
  For Each row In rows
    AssertEqual independent(row(0))(2), 0, "profile disabled " & row(0)
    AssertEqual independent(row(0))(1), row(1), "repeatable discovery " & row(0)
    If row(1) = 0 Or row(1) <> row(2) Then
      differences = differences & vbCrLf & row(0) & " found " & Hex$(row(1)) & " expected " & Hex$(row(2))
    End If
  Next
  If Len(differences) Then
    RuntimeRttiTests = "FAIL RTTI comparison" & differences
  Else
    RuntimeRttiTests = "PASS: " & rows.Count & " RTTI candidates match the verified profile"
  End If
  Exit Function
Failed:
  RuntimeRttiTests = "FAIL " & Err.Number & ": " & Err.Description
End Function

'Exercise a disposable copy with both built-in profile checks disabled.
'@returns - PASS on successful fallback or FAIL with the failed assertion.
Public Function RuntimeFallbackTests() As String
  On Error GoTo Failed
  AssertNoProfile
  Dim result As String
  result = RuntimeTests()
  AssertNoProfile
  RuntimeFallbackTests = result
  Exit Function
Failed:
  RuntimeFallbackTests = "FAIL " & Err.Number & ": " & Err.Description
End Function

Private Sub AssertNoProfile()
  Dim comparison As Collection, status As Long, message As String
  On Error Resume Next
  Set comparison = stdRuntime.protProbeRTTI(True)
  status = Err.Number
  message = Err.Description
  On Error GoTo 0
  AssertEqual status, vbObjectError + 2100, "RTTI cannot be its own reference profile"
  AssertEqual message, "No built-in VBE7 profile for comparison.", "expected a profile miss"
End Sub
#End If

Public Function RuntimeProbe() As String
  Dim a As Long: a = 1
  RuntimeProbe = A2()
End Function

Private Function A2() As String
  On Error GoTo Failed
  Dim b As String: b = "hello"
  Dim vars As Collection, row As Variant
  Set vars = stdRuntime.GetVars(0, False)
  For Each row In vars
    A2 = A2 & Join(row, " | ") & vbCrLf
  Next
  A2 = A2 & "PARENT:" & vbCrLf
  Set vars = stdRuntime.GetVars(1, False)
  For Each row In vars
    A2 = A2 & Join(row, " | ") & vbCrLf
  Next
  Exit Function
Failed:
  A2 = "ERROR " & Err.Number & ": " & Err.Description
End Function

Public Function RuntimeTests() As String
  On Error GoTo Failed
  TestFormatStr
  TestFormatStrCaller "Ada"
  TestExample
  TestScalars
  TestExpansion
  TestExpansionLimit
  TestRecurse 3
  TestParameters 17, "argument"
  TestEmpty
  AssertEqual emptyCapture.Count, 0, "empty procedure"
  Set emptyCapture = Nothing
  TestClass
  TestConstants
  TestEbExecuteLine
  TestLineValues
  TestRuntimeMetadata
  TestRuntimeErrors
  TestRuntimeTry
  TestErrorLabels
  TestInlineTry
  TestNestedWithRejected
  TestJumpToLine
  TestBackwardJump
  RuntimeTests = "PASS: example, scalars (10 captures), recursion, parameters, empty procedure, class caller, constants, interpolation, expansion, mode, line execution, metadata, error lines, callbacks, inline Try, forward and backward jumps"
  Exit Function
Failed:
  RuntimeTests = "FAIL " & Err.Number & ": " & Err.Description
End Function

Private Sub TestRuntimeMetadata()
  Dim i As Long, row As Variant, found As Boolean, a As Object, b As Object, status As Long
  AssertEqual stdRuntime.IsVBAInitialized, True, "initialized"
  AssertEqual stdRuntime.EbGetVersion Like "7.1.*.*", True, "version"
  AssertEqual stdRuntime.EbGetStepMode >= 0, True, "step mode"
  AssertEqual stdRuntime.EberrOfScode(&H800A000B), 11, "SCODE"
  AssertEqual stdRuntime.TipEberrOfHresult(&H800A000B), 11, "HRESULT"
  AssertEqual Len(stdRuntime.TipGetProjName) > 0, True, "project name"
  AssertEqual stdRuntime.TipGetLcid > 0, True, "LCID"
  AssertEqual stdRuntime.TipGetProjRefLibCount > 0, True, "library count"
  AssertEqual stdRuntime.TipGetReferencingProjCount >= 0, True, "referencing projects"
  AssertEqual VarType(stdRuntime.TipIsProjModified), vbBoolean, "modified"
  AssertEqual VarType(stdRuntime.TipIsProjCompiled), vbBoolean, "compiled"
  AssertEqual VarType(stdRuntime.TipIsWizard), vbBoolean, "wizard"
  AssertEqual VarType(stdRuntime.TipGetDocOfProject), vbString, "description"
  AssertEqual VarType(stdRuntime.TipGetHelpFileOfProject), vbString, "help file"
  AssertEqual VarType(stdRuntime.TipGetHelpContextOfProject), vbLong, "help context"
  AssertEqual stdRuntime.TipIsValidModuleName("stdRuntime"), False, "name conflict"
  For i = 0 To stdRuntime.TipGetModuleCount - 1
    row = stdRuntime.TipGetModule(i)
    If row(0) = "stdRuntimeTests" Then found = True
  Next
  AssertEqual found, True, "enumerated standard module"
  row = stdRuntime.TipGetModuleOfName("stdRuntimeTestHelper")
  AssertEqual row(0), "stdRuntimeTestHelper", "name lookup"
  AssertEqual VarType(row(1)), vbString, "module description"
  AssertEqual row(2), &H402, "private class flags"
  AssertEqual VarType(row(3)), vbBoolean, "module modified"
  On Error Resume Next
  Set a = stdRuntime.TipCreateInstance("stdRuntimeTests")
  status = Err.Number
  On Error GoTo 0
  AssertEqual status, 5, "reject standard module"
  On Error Resume Next
  Set a = stdRuntime.TipCreateInstance("NoSuchRuntimeClass")
  status = Err.Number
  On Error GoTo 0
  AssertEqual status, vbObjectError + 2101, "reject missing class"
  Set a = stdRuntime.TipCreateInstance("stdRuntimeTestHelper")
  Set b = stdRuntime.TipCreateInstance("stdRuntimeTestHelper")
  AssertEqual a Is b, False, "separate class instances"
  a.Run
  AssertEqual b.Runs, 0, "separate class state"
End Sub

Private Sub TestRuntimeErrors()
  Dim stack As Collection, helper As New stdRuntimeTestHelper, current As Long, fault As Long
  AssertEqual stdRuntime.CurrentModule, "stdRuntimeTests", "CurrentModule stdRuntimeTests"
  AssertEqual stdRuntime.CurrentProcedure, "TestRuntimeErrors", "CurrentProcedure TestRuntimeErrors"
  Set stack = helper.CaptureStack()
  AssertEqual stack(1)(0), "stdRuntimeTestHelper", "class module in stack"
  AssertEqual stack(1)(1), "CaptureStack", "class procedure in stack"
  AssertEqual stack(2)(1), "TestRuntimeErrors", "parent procedure"
  AssertEqual stdRuntime.ErrorLine, 0, "outside handler"
  On Error GoTo Failed
  Set stack = stdRuntime.GetCallStack()
  Err.Raise 11, "RuntimeTest", "unnumbered"
  Exit Sub
Failed:
  fault = stdRuntime.ErrorLine
  AssertEqual Err.Number, 11, "original error number"
  AssertEqual Err.Description, "unnumbered", "original error text"
  AssertEqual Erl, 0, "no numeric labels"
  current = stack(1)(2)
  AssertEqual current > 0, True, "live statement"
  AssertEqual fault, current + 1, "line after capture"
  Set stack = stdRuntime.GetCallStack()
  AssertEqual stack(1)(3), fault, "fault separate from handler"
  AssertEqual stack(1)(2) > fault, True, "active handler line"
  Resume Recovered
Recovered:
  AssertEqual stdRuntime.ErrorLine, 0, "after resume"
End Sub

Private Sub TestErrorLabels()
  Dim labels As String, number As Long, afterResume As String
  With stdRuntime.Try
    Err.Raise 11
  End With
  AssertEqual stdRuntime.CaughtLabel, "", "do not cross procedure boundary"
  On Error GoTo Failed
InitialErrors:
  Debug.Print 1 / 0
#If False Then
InactiveSection:
#End If
  Debug.Print "A" / 1
ExplicitErrors:
  Err.Raise &H123, , "Explicit failure"
  afterResume = stdRuntime.ErrorLabel
  On Error GoTo 0
  AssertEqual labels, "InitialErrors,InitialErrors,ExplicitErrors,", "native labels across Resume Next"
  AssertEqual afterResume, "", "no label after Resume"
  With stdRuntime.Try
100 Err.Raise 11
  End With
  AssertEqual stdRuntime.CaughtLabel, "100", "numeric label"
  Exit Sub
Failed:
  number = Err.Number
  labels = labels & stdRuntime.ErrorLabel & ","
  AssertEqual Err.Number, number, "label preserves error"
  Resume Next
End Sub

Private Sub TestInlineTry()
  Dim marker As Long, inner As Long, task As New stdRuntimeTestHelper, site As Long
  On Error GoTo PreviousHandler
  With stdRuntime.Try
EarlierSection:
    marker = 1
InitialErrors:
    site = stdRuntime.CurrentLine + 1
    Err.Raise 123, "Inline", "first failure"
    marker = 2
  End With
  AssertEqual Err.Number, 0, "inline cleared Err"
  AssertEqual stdRuntime.Catch, True, "inline caught"
  AssertEqual stdRuntime.ErrorNumber, 123, "inline number"
  AssertEqual stdRuntime.ErrorSource, "Inline", "inline source"
  AssertEqual stdRuntime.ErrorDescription, "first failure", "inline description"
  AssertEqual stdRuntime.CaughtModule, "stdRuntimeTests", "CaughtModule stdRuntimeTests"
  AssertEqual stdRuntime.CaughtProcedure, "TestInlineTry", "CaughtProcedure TestInlineTry"
  AssertEqual stdRuntime.CaughtLabel, "InitialErrors", "nearest inline label"
  AssertEqual stdRuntime.CaughtLine, site, "inline site"
  AssertEqual stdRuntime.ErrorLine, 0, "no active handler"
  AssertEqual marker, 1, "skipped remainder"
  task.ShouldFail = True
  With stdRuntime.Try
    With stdRuntime.Try
PropagatedError:
      task.Run
      marker = 3
    End With
    inner = stdRuntime.ErrorNumber
    AssertEqual stdRuntime.CaughtLabel, "PropagatedError", "inner call site label"
ExplicitErrors: Err.Raise 456
    marker = 4
  End With
  AssertEqual inner, 1234, "propagated call in inner block"
  AssertEqual stdRuntime.CaughtLabel, "ExplicitErrors", "outer same-line label"
  AssertEqual stdRuntime.ErrorNumber, 456, "outer block"
  AssertEqual marker, 1, "nested skips"
  With stdRuntime.Try
    marker = 5
  End With
  AssertEqual marker, 5, "normal completion"
  AssertEqual stdRuntime.Catch, False, "clear previous error"
  AssertEqual stdRuntime.CaughtModule, "", "CaughtModule reset"
  AssertEqual stdRuntime.CaughtProcedure, "", "CaughtProcedure reset"
  AssertEqual stdRuntime.CaughtLabel, "", "clear previous label"
  AssertEqual stdRuntime.CaughtLine, 0, "clear previous site"
  Err.Raise 789
  Err.Raise 5, , "Expected previous handler"
PreviousHandler:
  If Err.Number <> 789 Then Err.Raise Err.Number, Err.Source, Err.Description
  Resume Recovered
Recovered:
  Dim invalid As stdRuntime, status As Long
  On Error Resume Next
  With stdRuntime.Try
    Err.Raise 111
    marker = 6
  End With
  Err.Raise 222
  status = Err.Number
  On Error GoTo 0
  AssertEqual marker, 5, "inline overrides Resume Next"
  AssertEqual stdRuntime.ErrorNumber, 111, "caught with Resume Next"
  AssertEqual status, 222, "restored Resume Next"
  On Error Resume Next
  Set invalid = stdRuntime.Try()
  status = Err.Number
  On Error GoTo 0
  AssertEqual status, 5, "reject Try outside With"
End Sub

Private Sub TestNestedWithRejected()
  Dim entered As Boolean
  On Error GoTo Rejected
  With stdRuntime.Try
    With New Collection
      entered = True
      Err.Raise 123
    End With
  End With
  On Error GoTo 0
  Err.Raise 5, , "Expected nested ordinary With to be rejected"
Rejected:
  AssertEqual Err.Number, 5, "reject ordinary With"
  AssertEqual entered, False, "reject before entering Try"
End Sub

Private Sub TestBackwardJump()
  Dim i As Long, loopStart As Long, total As Long, limit As Long, status As Long
  limit = 5
  loopStart = stdRuntime.CurrentLine + 1
  i = i + 1
  total = total + i
  If i < limit Then stdRuntime.JumpToLine loopStart
  AssertEqual i, 5, "loop exit"
  AssertEqual total, 15, "replayed both statements"
  AssertEqual stdRuntime.CurrentLine, loopStart + 5, "resumed after conditional jump"

  i = i - 1
  If i > 0 Then
    stdRuntime.JumpToLine stdRuntime.CurrentLine - 2
  End If
  AssertEqual i, 0, "countdown with relative target"

  'The false branch must land immediately after the jump.
  On Error Resume Next
  loopStart = stdRuntime.CurrentLine + 1
  i = i + 1
  If i < 3 Then
    stdRuntime.JumpToLine loopStart
    status = Err.Number
  End If
  On Error GoTo 0
  AssertEqual status, 5, "reject extra statements in Then branch"
  AssertEqual i, 1, "rejected jump did not replay body"
End Sub

Private Sub TestJumpToLine()
  Dim marker As Long, site As Long, status As Long
  site = stdRuntime.CurrentLine
  stdRuntime.JumpToLine stdRuntime.CurrentLine + 2
  marker = 10
  AssertEqual stdRuntime.CurrentLine, site + 3, "jump destination"
  AssertEqual marker, 0, "skipped assignment"
  stdRuntime.JumpToLine stdRuntime.CurrentLine + 3
  marker = marker + 1
  Debug.Print "Skipped"
  AssertEqual marker, 0, "skipped two statements"
  On Error Resume Next
  stdRuntime.JumpToLine site
  status = Err.Number
  On Error GoTo 0
  AssertEqual status, 5, "reject unconditional backward jump"
  On Error Resume Next
  stdRuntime.JumpToLine 2147483647
  status = Err.Number
  On Error GoTo 0
  AssertEqual status, 5, "reject other procedures"
  On Error Resume Next
  stdRuntime.JumpToLine stdRuntime.CurrentLine + 2
  If marker = 0 Then
    status = Err.Number
  End If
  On Error GoTo 0
  AssertEqual status, 5, "reject jump across branch"
End Sub

'Opt in only in a disposable project. Restoring property values still marks it modified.
Public Sub TestProjectWrites()
  Dim description As String, helpFile As String, context As Long, args As String, status As Long
  description = stdRuntime.ProjectDescription
  helpFile = stdRuntime.ProjectHelpFile
  context = stdRuntime.ProjectHelpContextID
  args = stdRuntime.ConditionalCompilationArguments
  On Error GoTo Failed
  stdRuntime.ProjectDescription = "Runtime project"
  stdRuntime.ProjectHelpFile = "runtime.chm"
  stdRuntime.ProjectHelpContextID = 123
  stdRuntime.ConditionalCompilationArguments = "RuntimeFlag=17:OtherFlag=-1"
  AssertEqual stdRuntime.ProjectDescription, "Runtime project", "project description"
  AssertEqual stdRuntime.ProjectHelpFile, "runtime.chm", "project help"
  AssertEqual stdRuntime.ProjectHelpContextID, 123, "project context"
  AssertEqual Replace(stdRuntime.ConditionalCompilationArguments, " ", ""), "RuntimeFlag=17:OtherFlag=-1", "compiler arguments"
  On Error Resume Next
  stdRuntime.ConditionalCompilationArguments = "BAD NAME? = 5"
  status = Err.Number
  On Error GoTo Failed
  AssertEqual status, vbObjectError + 2101, "invalid compiler arguments"
  AssertEqual Replace(stdRuntime.ConditionalCompilationArguments, " ", ""), "RuntimeFlag=17:OtherFlag=-1", "unchanged after invalid input"
  stdRuntime.ConditionalCompilationArguments = vbNullString
  AssertEqual stdRuntime.ConditionalCompilationArguments, "", "cleared compiler arguments"
  Dim failure As Long, message As String
Restore:
  On Error Resume Next
  stdRuntime.ProjectDescription = description
  stdRuntime.ProjectHelpFile = helpFile
  stdRuntime.ProjectHelpContextID = context
  stdRuntime.ConditionalCompilationArguments = args
  On Error GoTo 0
  AssertEqual stdRuntime.ProjectDescription, description, "restored description"
  AssertEqual stdRuntime.ProjectHelpFile, helpFile, "restored help"
  AssertEqual stdRuntime.ProjectHelpContextID, context, "restored context"
  AssertEqual stdRuntime.ConditionalCompilationArguments, args, "restored arguments"
  If failure <> 0 Then Err.Raise failure, "TestProjectWrites", message
  Exit Sub
Failed:
  failure = Err.Number
  message = Err.Description
  Resume Restore
End Sub

Private Sub TestRuntimeTry()
  Dim task As New stdRuntimeTestHelper, failed As stdRuntime
  task.ShouldFail = True
  Set failed = stdRuntime.Try(task)
  AssertEqual failed.CaughtLabel, "", "callback has no inline label"
  AssertEqual failed.Catch, True, "caught"
  AssertEqual failed.ErrorNumber, 1234, "captured number"
  AssertEqual failed.ErrorSource, "RuntimeTest", "captured source"
  AssertEqual failed.ErrorDescription, "callback failure", "captured description"
  task.ShouldFail = False
  With stdRuntime.Try(task)
    AssertEqual .Catch, False, "successful callback"
    AssertEqual .ErrorNumber, 0, "clean outcome"
  End With
  AssertEqual failed.ErrorNumber, 1234, "retained outcome"
  AssertEqual task.Runs, 2, "callback executed once per attempt"
End Sub

Public Function CountEvaluation(ByVal text As String) As String
  LineMarker = LineMarker + 1
  CountEvaluation = text
End Function

Private Sub TestLineValues()
  Dim runtime As New stdRuntime, values As Variant, obj As Object
  AssertEqual stdRuntime.EbExecuteLine("1+1"), 2, "arithmetic"
  AssertEqual runtime.EbExecuteLine("UCase$(""abc"")"), "ABC", "string on explicit instance"
  AssertEqual IsEmpty(stdRuntime.EbExecuteLine("Empty")), True, "empty value"
  AssertEqual IsNull(stdRuntime.EbExecuteLine("Null")), True, "null value"
  AssertEqual IsNull(stdRuntime.EbExecuteLine("Debug.Print 1+1")), True, "print statement"
  values = stdRuntime.EbExecuteLine("Array(42, 43)")
  AssertEqual values(0), 42, "array result"
  LineMarker = 0
  Const expr As String = "stdRuntimeTests.CountEvaluation(""a=b"")"
  AssertEqual IsNull(stdRuntime.EbExecuteLine(expr, True)), True, "expression check"
  AssertEqual LineMarker, 0, "check did not execute"
  AssertEqual stdRuntime.EbExecuteLine(expr), "a=b", "equals sign in argument"
  AssertEqual LineMarker, 1, "single evaluation"
  Dim oversized As String
  oversized = "stdRuntimeTests.CountEvaluation(""" & String$(975, "a") & """)"
  ExpectLineError oversized, 5
  AssertEqual LineMarker, 1, "oversized expression did not run as a statement"
  AssertEqual IsNull(stdRuntime.EbExecuteLine("Call " & oversized, True)), True, "long explicit statement"
  AssertEqual stdRuntime.EbExecuteLine("(stdRuntimeTests.LineMarker = 1)"), True, "comparison"
  If Application.Name = "Microsoft Excel" Then
    Set obj = stdRuntime.EbExecuteLine("ThisWorkbook")
    AssertEqual TypeName(obj), "Workbook", "workbook object"
    AssertEqual stdRuntime.EbExecuteLine("ThisWorkbook").Name, obj.Name, "chained member"
    AssertEqual IsNull(stdRuntime.EbExecuteLine("Debug.Print ThisWorkbook.Name")), True, "print workbook name"
    Set obj = stdRuntime.EbExecuteLine("ThisWorkbook.Worksheets(1).Range(""A1"")")
    AssertEqual TypeName(obj), "Range", "object with default property"
  End If
End Sub

Private Sub TestEbExecuteLine()
  AssertEqual stdRuntime.EbMode, EbRun, "running macro"
  Dim first As stdRuntimeTestHelper, second As Object, runtime As New stdRuntime
  Set first = stdRuntime.EbExecuteLine("new stdRuntimeTestHelper")
  AssertEqual TypeName(first), "stdRuntimeTestHelper", "private project class"
  Set second = runtime.EbExecuteLine(vbTab & "NeW  stdRuntimeTestHelper ")
  AssertEqual first Is second, False, "fresh instances"
  AssertEqual TypeName(second), "stdRuntimeTestHelper", "explicit runtime instance"
  LineMarker = 0
  AssertEqual IsNull(stdRuntime.EbExecuteLine("stdRuntimeTests.LineMarker = 42", checkOnly:=True)), True, "check-only result"
  AssertEqual LineMarker, 0, "check-only statement"
  AssertEqual IsNull(stdRuntime.EbExecuteLine("New stdRuntimeTestHelper", True)), True, "check-only New"
  AssertEqual IsNull(stdRuntime.EbExecuteLine("stdRuntimeTests.LineMarker = 37")), True, "statement result"
  AssertEqual LineMarker, 37, "statement side effect"
  ExpectLineError " ", 5
  ExpectLineError "New ", 5
  ExpectLineError String$(1024, "a"), 5
  ExpectLineError "New stdRuntimeTestHelper: stdRuntimeTests.LineMarker = 0", 5
  ExpectLineError "New stdRuntimeTestHelper" & vbNullChar, 5
  ExpectLineError "New stdRuntimeTestHelper" & vbCrLf, 5
  ExpectLineError "New MissingRuntimeTestClass", vbObjectError + 2101
  AssertEqual LineMarker, 37, "rejected code"
  Call stdRuntime.EbExecuteLine("stdRuntimeTests.TryNestedLine")
  AssertEqual LineMarker, 5, "nested execution rejected"
  Set second = stdRuntime.EbExecuteLine("New Collection")
  second.Add "ok"
  AssertEqual second(1), "ok", "usable object after failure"
  AssertEqual stdRuntime.EbMode, 1, "still running"
End Sub

'Handle the error here because the Immediate window runs on a separate call stack.
Public Sub TryNestedLine()
  On Error Resume Next
  Call stdRuntime.EbExecuteLine("New Collection")
  LineMarker = Err.Number
End Sub

Private Sub ExpectLineError(ByVal code As String, ByVal expected As Long)
  Dim errorNumber As Long
  On Error Resume Next
  Call stdRuntime.EbExecuteLine(code)
  errorNumber = Err.Number
  On Error GoTo 0
  AssertEqual errorNumber, expected, "rejected line"
End Sub

'This entry point runs with supplied snapshots even on an unsupported VBE build.
Public Function FormatStrTests() As String
  On Error GoTo Failed
  TestFormatStr
  FormatStrTests = "PASS: interpolation, escaping, invalid placeholders"
  Exit Function
Failed:
  FormatStrTests = "FAIL " & Err.Number & ": " & Err.Description
End Function

Private Sub TestFormatStr()
  Dim vars As New Collection
  vars.Add Array("a", "Long", "10"), "a"
  vars.Add Array("a_2", "Long", "20"), "a_2"
  vars.Add Array("who", "String", """Ada"""), "who"
  vars.Add Array("raw", "Variant/String", """$a {{who}}\n"""), "raw"
  vars.Add Array("blank", "String", """"""), "blank"
  AssertEqual stdRuntime.FormatStr("hello $a", vars), "hello 10", "dollar"
  AssertEqual stdRuntime.FormatStr("\$a \{{a}} \{ \\ \r\n"), "$a {{a}} { \ " & vbCrLf, "escaped without capture"
  AssertEqual stdRuntime.FormatStr("{{ who }}: $A$a_2{{a}}x", vars), "Ada: 102010x", "adjacent names"
  AssertEqual stdRuntime.FormatStr("$blank$raw", vars), "$a {{who}}\n", "literal values"
  AssertEqual stdRuntime.FormatStr("\$a \{{a}} \{ \\ \\$a", vars), "$a {{a}} { \ \10", "escapes"
  AssertEqual stdRuntime.FormatStr("$a\r\n{{a}}\n\r", vars), "10" & vbCrLf & "10" & vbLf & vbCr, "line breaks"
  AssertEqual stdRuntime.FormatStr("\\r\\n"), "\r\n", "literal line escapes"
  AssertEqual stdRuntime.FormatStr("$10 {x} \q $ \"), "$10 {x} \q $ \", "ordinary text"
  AssertEqual stdRuntime.FormatStr(""), "", "empty template"
  AssertInvalidTemplate "$absent", vars
  AssertInvalidTemplate "{{a + 1}}", vars
  AssertInvalidTemplate "{{ }}", vars
  AssertInvalidTemplate "{{a", vars
End Sub

Private Sub AssertInvalidTemplate(ByVal template As String, ByVal vars As Collection)
  Dim errorNumber As Long
  On Error Resume Next
  Call stdRuntime.FormatStr(template, vars)
  errorNumber = Err.Number
  On Error GoTo 0
  AssertEqual errorNumber, 5, template
End Sub

Private Sub TestFormatStrCaller(ByVal who As String)
  Dim a As Long: a = 10
  AssertEqual stdRuntime.FormatStr("hello $a"), "hello 10", "direct caller"
  AssertEqual stdRuntime.FormatStr("{{who}} $a"), "Ada 10", "caller parameter"
  TestFormatStrParent
End Sub

Private Sub TestFormatStrParent()
  Dim a As Long: a = 99
  AssertEqual stdRuntime.FormatStr("$a"), "99", "shadowed local"
  AssertEqual stdRuntime.FormatStr("$a", stackIndex:=1), "10", "parent local"
End Sub

Private Sub TestEmpty()
  Set emptyCapture = stdRuntime.GetVars(0, False)
End Sub

Private Sub TestClass()
  Dim helper As New stdRuntimeTestHelper, vars As Collection, row As Variant
  Set vars = helper.Capture()
  AssertEqual vars("classLocal")(2), """class caller""", "class local"
  For Each row In vars
    AssertEqual row(0) = "memberValue", False, "exclude instance members"
  Next
  Set helper = Nothing
  AssertEqual vars("classLocal")(2), """class caller""", "snapshot survives caller return"
End Sub

Private Sub TestConstants()
  Const localConstant As Long = 81
  Dim vars As Collection
  Set vars = stdRuntime.GetVars(0, False)
  AssertEqual vars("localConstant")(2), "81", "local constant"
End Sub

Private Sub AssertEqual(ByVal actual As Variant, ByVal expected As Variant, ByVal label As String)
  If actual <> expected Then Err.Raise vbObjectError + 2400, "stdRuntimeTests", label & ": expected [" & expected & "], got [" & actual & "]"
End Sub

Private Sub TestExample()
  Dim a As Long: a = 1
  TestChild
End Sub

Private Sub TestChild()
  Dim b As String: b = "hello"
  Dim vars As Collection
  Set vars = stdRuntime.GetVars(0, False)
  AssertEqual vars("b")(0), "b", "local name"
  AssertEqual vars("b")(1), "String", "local type"
  AssertEqual vars("b")(2), """hello""", "local value"
  Set vars = stdRuntime.GetVars(1, False)
  AssertEqual vars("a")(1), "Long", "parent type"
  AssertEqual vars("a")(2), "1", "parent value"
  AssertEqual b, "hello", "caller string unchanged"
End Sub

Private Sub TestScalars()
  Dim small As Byte: small = 255
  Dim flag As Boolean: flag = True
  Dim integerValue As Integer: integerValue = -123
  Dim longValue As Long: longValue = -123456
  Dim singleValue As Single: singleValue = 1.5
  Dim doubleValue As Double: doubleValue = 2.25
  Dim currencyValue As Currency: currencyValue = 12.3456
  Dim dateValue As Date: dateValue = #1/2/2020#
  Dim emptyValue As Variant, nullValue As Variant: nullValue = Null
  Dim textValue As String: textValue = "say ""hi"""
  Dim variantValue As Variant: variantValue = "variant"
  Dim fixedValue As String * 5: fixedValue = "abc"
  Dim objectValue As Collection: Set objectValue = New Collection
  Dim nothingValue As Object
  Dim arrayValue(0 To 1) As Long: arrayValue(0) = 42
  Dim dynamicValue() As String
  Dim errorValue As Variant: errorValue = CVErr(2042)
  Dim decimalValue As Variant: decimalValue = CDec(123456) / CDec(1000)
  Static staticValue As Long
  staticValue = 73
#If Win64 Then
  Dim wide As LongLong: wide = 1234567890123^
#End If
  Dim vars As Collection, i As Long
  For i = 1 To 10
    Set vars = stdRuntime.GetVars(0, False)
    AssertEqual vars("small")(2), "255", "Byte"
    AssertEqual vars("flag")(2), "True", "Boolean"
    AssertEqual vars("integerValue")(2), "-123", "Integer"
    AssertEqual vars("longValue")(2), "-123456", "Long"
    AssertEqual vars("singleValue")(2), CStr(singleValue), "Single"
    AssertEqual vars("doubleValue")(2), CStr(doubleValue), "Double"
    AssertEqual vars("currencyValue")(2), CStr(currencyValue), "Currency"
    AssertEqual vars("emptyValue")(2), "Empty", "Empty"
    AssertEqual vars("nullValue")(2), "Null", "Null"
    AssertEqual vars("variantValue")(2), """variant""", "Variant String"
    AssertEqual vars("nothingValue")(2), "Nothing", "Nothing"
    AssertEqual vars("staticValue")(2), "73", "Static"
#If Win64 Then
    AssertEqual vars("wide")(2), CStr(wide) & "^", "LongLong"
#End If
  Next
  AssertEqual objectValue.Count, 0, "object lifetime"
  AssertEqual textValue, "say ""hi""", "string lifetime"
End Sub

Private Sub TestExpansion()
  Dim sample As TSample, matrix(-1 To 1, 3 To 4) As Long, vars As Collection
  sample.Point.X = 42
  sample.Point.Caption = "hello"
  sample.Fixed(2) = 85
  ReDim sample.Labels(4 To 5)
  sample.Labels(5) = "last"
  Set sample.Items = New Collection
  matrix(0, 4) = 123
  Set vars = CaptureExpanded(sample, matrix, sample.Items)
  sample.Point.X = 99
  Erase matrix
  AssertEqual vars("sample.Point.X")(2), "42", "nested field snapshot"
  AssertEqual vars("sample.Fixed(2)")(2), "85", "inline array"
  AssertEqual vars("sample.Labels(5)")(2), """last""", "dynamic array field"
  AssertEqual vars("matrix(0,4)")(2), "123", "ByRef multidimensional array"
  AssertEqual stdRuntime.FormatStr("{{sample.Point.Caption}} {{points(2).X}}", vars), "hello 17", "expanded keys"
  AssertEqual vars("fixedNumbers(-2)")(2), "9", "fixed local array"
  AssertEqual vars("nested(1)(0)")(2), "7", "nested Variant arrays"
  AssertEqual IsEmpty(vars("matrix")(3)), True, "non-object slot"
  AssertEqual IsEmpty(vars("unallocated")(3)), True, "unallocated array"
  Dim obj As Object, key As Variant
  For Each key In Array("sample.Items", "items", "boxed", "objects(1)", "generic")
    Set obj = vars(key)(3)
    AssertEqual obj Is sample.Items, True, "object identity " & key
  Next
  Set obj = vars("objects(2)")(3)
  AssertEqual obj Is Nothing, True, "Nothing array element"
  Set obj = vars("localObject")(3)
  AssertEqual obj.Count, 1, "object retained after return"
  Dim row As Variant
  For Each row In vars
    AssertEqual UBound(row), 3, "expanded row width"
    AssertEqual row(0) = "choice.SampleValue", False, "enum is a leaf"
  Next
End Sub

Private Function CaptureExpanded(ByRef sample As TSample, ByRef matrix() As Long, ByRef items As Collection) As Collection
  Dim points(1 To 2) As TPoint, fixedNumbers(-2 To -1) As Long, unallocated() As Long
  Dim nested As Variant, boxed As Variant, objects(1 To 2) As Collection, generic As Object
  Dim localObject As New Collection, choice As ESample
  localObject.Add 1
  choice = SampleValue
  points(2).X = 17
  fixedNumbers(-2) = 9
  nested = Array(Array(4), Array(7))
  Set boxed = items
  Set objects(1) = items
  Set generic = items
  TestParamArray nested, boxed
  Set CaptureExpanded = stdRuntime.GetVars(0, False, True)
End Function

Private Sub TestParamArray(ParamArray args() As Variant)
  Dim vars As Collection, captured As Object
  Set vars = stdRuntime.GetVars(0, False, True)
  AssertEqual vars("args(0)(1)(0)")(2), "7", "ParamArray nested array"
  Set captured = vars("args(1)")(3)
  AssertEqual captured Is args(1), True, "ParamArray object identity"
End Sub

Private Sub TestExpansionLimit()
  Dim large() As Long, vars As Collection, errorNumber As Long
  ReDim large(1 To 10001)
  On Error Resume Next
  Set vars = stdRuntime.GetVars(0, False, True)
  errorNumber = Err.Number
  On Error GoTo 0
  AssertEqual errorNumber, vbObjectError + 2100, "bounded expansion"
  Set vars = stdRuntime.GetVars(0, False)
  AssertEqual UBound(vars("large")), 2, "default row width"
  Erase large
  Set vars = stdRuntime.GetVars(0, False, True)
  AssertEqual vars("large")(1), "Long()", "capture after error"
End Sub

Private Sub TestRecurse(ByVal depth As Long)
  Dim localValue As Long: localValue = depth * 10
  If depth > 0 Then
    TestRecurse depth - 1
  Else
    Dim vars As Collection, i As Long
    For i = 0 To 3
      Set vars = stdRuntime.GetVars(i, False)
      AssertEqual vars("depth")(2), CStr(i), "recursive parameter"
      AssertEqual vars("localValue")(2), CStr(i * 10), "recursive local"
    Next
  End If
End Sub

Private Sub TestParameters(ByVal number As Long, ByRef text As String)
  Dim vars As Collection
  Set vars = stdRuntime.GetVars(0, False)
  AssertEqual vars("number")(2), "17", "ByVal parameter"
  AssertEqual vars("text")(2), """argument""", "ByRef parameter"
End Sub

'Run with VBE Tools > Options > General > Break on Unhandled Errors.
Public Sub TestInvalidIndex()
  Dim vars As Collection, errorNumber As Long
  On Error Resume Next
  Set vars = stdRuntime.GetVars(-1, False)
  errorNumber = Err.Number
  On Error GoTo 0
  AssertEqual errorNumber, 5, "negative index"
  On Error Resume Next
  Set vars = stdRuntime.GetVars(1023, False)
  errorNumber = Err.Number
  On Error GoTo 0
  AssertEqual errorNumber, 9, "past end of stack"
End Sub
