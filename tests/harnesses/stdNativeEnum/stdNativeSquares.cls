VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "stdNativeSquares"
Attribute VB_PredeclaredId = False
'@module
'@description Example of a native VBA IEnumVARIANT class yielding 1, 4, 9 and 16.
'@aidate 2026-12-24
'@aidesc Codex wrote the native enumerator example.
Option Explicit
Implements IEnumVARIANT

Private Declare PtrSafe Sub VariantInit Lib "oleaut32" (ByVal dest As LongPtr)
Private Declare PtrSafe Function VariantCopy Lib "oleaut32" (ByVal dest As LongPtr, ByRef source As Variant) As Long
Private Const ItemCount As Long = 4
Private Type TThis
  Position As Long
End Type
Private This As TThis

'Return a fresh, independent cursor for each For Each.
Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
  Set NewEnum = New stdNativeSquares
End Property

'Start a clone at the same position as the original.
'@protected
'@param position - Number of items already consumed.
Friend Sub protInit(ByVal position As Long)
  This.Position = position
End Sub

'The caller owns a buffer of celt consecutive VARIANTs. VBA For Each
'requests one item and passes a null pceltFetched pointer.
Private Sub IEnumVARIANT_Next(ByVal celt As Long, ByRef rgvar As Variant, ByRef pceltFetched As Long)
  Dim status As Long
  Dim n As Long, item As Variant, dest As LongPtr, hr As Long
  If VarPtr(pceltFetched) <> 0 Then pceltFetched = 0
  If celt < 1 Then Err.Raise &H80070057
  If VarPtr(rgvar) = 0 Or (celt > 1 And VarPtr(pceltFetched) = 0) Then Err.Raise &H80004003
  Do While n < celt And This.Position < ItemCount
    item = (This.Position + 1) ^ 2
    dest = VarPtr(rgvar) + 24 * n
    VariantInit dest
    hr = VariantCopy(dest, item)
    If hr < 0 Then Err.Raise hr
    This.Position = This.Position + 1
    n = n + 1
  Loop
  If VarPtr(pceltFetched) <> 0 Then pceltFetched = n
  If n < celt Then
    Call stdNativeEnum.EndOfSequence(status)
    Exit Sub
  End If
End Sub

Private Sub IEnumVARIANT_Skip(ByVal celt As Long)
  Dim status As Long
  If celt < 0 Then Err.Raise &H80070057
  If celt > ItemCount - This.Position Then
    This.Position = ItemCount
    Call stdNativeEnum.EndOfSequence(status)
    Exit Sub
  End If
  This.Position = This.Position + celt
End Sub

Private Sub IEnumVARIANT_Reset()
  This.Position = 0
End Sub

Private Sub IEnumVARIANT_Clone(ByRef ppenum As IEnumVARIANT)
  Dim other As New stdNativeSquares
  other.protInit This.Position
  Set ppenum = other
End Sub
