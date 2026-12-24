VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "stdCOMBridgeFixture"
Attribute VB_PredeclaredId = False
'@module
'@description A handler without a NewEnum attribute for error, lifetime and Variant tests.
'@aidate 2026-12-24
'@aidesc Codex wrote this regression fixture.
Option Explicit

Public FailSecond As Boolean
Public Payload As Object

Private Sub Class_Terminate()
  stdCOMBridgeTests.Terminations = stdCOMBridgeTests.Terminations + 1
End Sub

Public Function EnumNext(ByVal index As Long, ByRef item As Variant) As Boolean
  Select Case index
    Case 0: item = "one"
    Case 1
      If FailSecond Then Err.Raise 5
      Set item = Payload
    Case 2: item = Array("three", 3)
    Case 3: item = Null
    Case 4: item = Empty
    Case Else: Exit Function
  End Select
  EnumNext = True
End Function

Public Function DispatchGetID(ByVal name As String) As Long
  Select Case name
    Case "payload": DispatchGetID = 10
    Case "fail": DispatchGetID = 11
    Case Else: DispatchGetID = -1
  End Select
End Function

Public Function DispatchInvoke(ByVal id As Long, ByVal flags As Long, ByVal args As Variant, ByRef result As Variant) As Long
  If id = 11 Then Err.Raise 5
  If flags And VbSet Then
    Set Payload = args(0)
  Else
    Set result = Payload
  End If
End Function
