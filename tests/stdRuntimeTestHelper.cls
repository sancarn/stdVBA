VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "stdRuntimeTestHelper"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private memberValue As Long

Public Function Capture() As Collection
  memberValue = 99
  Dim classLocal As String: classLocal = "class caller"
  Set Capture = stdRuntime.GetVars(0, False)
End Function
