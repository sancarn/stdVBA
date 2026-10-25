Attribute VB_Name = "stdRuntimeTests"
Option Explicit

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
  TestExample
  TestScalars
  TestRecurse 3
  TestParameters 17, "argument"
  TestEmpty
  AssertEqual emptyCapture.Count, 0, "empty procedure"
  Set emptyCapture = Nothing
  TestClass
  TestConstants
  RuntimeTests = "PASS: example, scalars (10 captures), recursion, parameters, empty procedure, class caller, constants"
  Exit Function
Failed:
  RuntimeTests = "FAIL " & Err.Number & ": " & Err.Description
End Function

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
  Dim decimalValue As Variant: decimalValue = CDec("123.456")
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
