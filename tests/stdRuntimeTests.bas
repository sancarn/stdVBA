Attribute VB_Name = "stdRuntimeTests"
'@module
'@aidate 2026-12-24
'@aidesc Codex added tests for aggregate expansion and object lifetimes.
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
  RuntimeTests = "PASS: example, scalars (10 captures), recursion, parameters, empty procedure, class caller, constants, interpolation, expansion"
  Exit Function
Failed:
  RuntimeTests = "FAIL " & Err.Number & ": " & Err.Description
End Function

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
