VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "stdCOMBridgeExample"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'@module
'@description A lazy sequence of squares with a dynamic Power method and Count property.
'@aidate 2026-12-24
'@aidesc Codex wrote this example handler.
Option Explicit

Private Type TThis
  Count As Long
  Reads As Long
End Type
Private This As TThis

Private Sub Class_Initialize()
  This.Count = 4
End Sub

'Allow For Each directly on an instance of this class.
Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
  Set NewEnum = stdCOMBridge.CreateEnumerator(Me)
End Property

'Get the number of requests including end-of-sequence probes.
Public Property Get Reads() As Long
  Reads = This.Reads
End Property

'Produce the item at a zero-based index on demand.
Public Function EnumNext(ByVal index As Long, ByRef item As Variant) As Boolean
  This.Reads = This.Reads + 1
  If index >= This.Count Then Exit Function
  item = (index + 1) ^ 2
  EnumNext = True
End Function

'Map a lower-case name to a stable DISPID.
Public Function DispatchGetID(ByVal name As String) As Long
  Select Case name
    Case "power": DispatchGetID = 1
    Case "count": DispatchGetID = 2
    Case Else: DispatchGetID = -1
  End Select
End Function

'Handle positional arguments in VBA order and return an HRESULT.
Public Function DispatchInvoke(ByVal id As Long, ByVal flags As Long, ByVal args As Variant, ByRef result As Variant) As Long
  Const BadCount As Long = &H8002000E
  Const MissingMember As Long = &H80020003
  Select Case id
    Case 1
      If (flags And VbMethod) = 0 Then DispatchInvoke = MissingMember: Exit Function
      If UBound(args) <> 1 Then DispatchInvoke = BadCount: Exit Function
      result = args(0) ^ args(1)
    Case 2
      If flags And VbLet Then
        If UBound(args) <> 0 Then DispatchInvoke = BadCount: Exit Function
        This.Count = args(0)
      ElseIf flags And VbGet Then
        If UBound(args) <> -1 Then DispatchInvoke = BadCount: Exit Function
        result = This.Count
      Else
        DispatchInvoke = MissingMember
      End If
    Case Else
      DispatchInvoke = MissingMember
  End Select
End Function
