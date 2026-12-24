VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "stdRuntimeTestHelper"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'@module
'@aidate 2026-12-24
'@aidesc Codex added a callback and stack probe to the runtime test fixture.
Option Explicit

Private memberValue As Long
Public ShouldFail As Boolean
Public Runs As Long

Public Function Capture() As Collection
  memberValue = 99
  Dim classLocal As String: classLocal = "class caller"
  Set Capture = stdRuntime.GetVars(0, False)
End Function

Public Sub Run()
  Runs = Runs + 1
  If ShouldFail Then Err.Raise 1234, "RuntimeTest", "callback failure"
End Sub

Public Function CaptureStack() As Collection
  Set CaptureStack = stdRuntime.GetCallStack()
End Function
