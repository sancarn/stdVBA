Attribute VB_Name = "stdNativeDispatch"
'@module
'@description Compile Implements IDispatch against a private, ABI-compatible interface in the loaded stdole library.
'@aidate 2026-12-24
'@aidesc Codex adapted stdNativeEnum's metadata technique for a native secondary dispatch interface and reversible name binding, then added per-instance dispatch routing.
'@remark Experimental Windows x64 VBA7. Use an isolated Office instance. All projects sharing stdole see the name change.
'@remark Use AsDispatch for an explicit view or Attach and Detach to opt one class instance into direct late binding.
'@remark Run `Call stdNativeDispatch.Enable` in the Immediate window before compiling the classes.
'@remark Each example stands alone. Put the Test.bas procedures in a standard module and the class code in a new class module with the indicated name.
'@remark You can also import the classes from tests/harnesses/stdNativeDispatch. Use stdDirectExample for direct assignment and stdDispatchExample for AsDispatch.
'@remark stdDirectExample attaches in Class_Initialize and detaches in Class_Terminate. Release objects before editing or resetting VBA.
'@remark Call stdNativeDispatch.Restore when all projects sharing the library have finished.
'@remark When copying from this module's comments, remove one leading apostrophe per line inside the code fence.
'@example ```vb
''Test.bas
'Public Sub DemoDirectProperty()
'  Dim obj As Object
'  Set obj = New stdDirectExample
'  obj.Answer = 42
'  Debug.Print obj.Answer                  '42
'End Sub
'
'Public Sub DemoObjectProperty()
'  Dim instance As New stdDirectExample, obj As Object
'  Set obj = instance
'  Set obj.Children = New Collection
'  obj.Children.Add "Ada"
'  Debug.Print obj.Children.Item(1)        'Ada
'  Debug.Print instance.Count             '1 distinct property name
'End Sub
'
''stdDirectExample.cls
'Option Explicit
'Implements IDispatch
'
'Private Declare PtrSafe Sub Move Lib "kernel32" Alias "RtlMoveMemory" (ByVal dest As LongPtr, ByVal source As LongPtr, ByVal size As LongPtr)
'Private Declare PtrSafe Function lstrlenW Lib "kernel32" (ByVal text As LongPtr) As Long
'Private Declare PtrSafe Function VariantCopyInd Lib "oleaut32" (ByRef dest As Variant, ByVal source As LongPtr) As Long
'Private Declare PtrSafe Function VariantCopy Lib "oleaut32" (ByVal dest As LongPtr, ByRef value As Variant) As Long
'Private Declare PtrSafe Sub VariantInit Lib "oleaut32" (ByVal dest As LongPtr)
'
'Private Const BadPointer As Long = &H80004003
'Private Const BadCount As Long = &H8002000E
'Private Const MissingMember As Long = &H80020003
'Private Const UnknownName As Long = &H80020006
'Private Const NoNamedArgs As Long = &H80020007
'Private Type TParams
'  Values As LongPtr
'  Names As LongPtr
'  Count As Long
'  Named As Long
'End Type
'Private Type TMember
'  Name As String
'  Value As Variant
'End Type
'Private Type TThis
'  Binding As TDispatchBinding
'  Members() As TMember
'  Count As Long
'End Type
'Private This As TThis
'
'Private Sub Class_Initialize()
'  stdNativeDispatch.Attach Me, This.Binding
'End Sub
'
'Private Sub Class_Terminate()
'  stdNativeDispatch.Detach Me, This.Binding
'End Sub
'
''Return the number of names resolved by this instance, including reads.
'Public Property Get Count() As Long
'  Count = This.Count
'End Property
'
'Private Sub IDispatch_GetTypeInfoCount(ByVal pctinfo As LongLong)
'  Dim status As Long
'  If pctinfo = 0 Then
'    status = BadPointer
'    Call stdNativeDispatch.ReturnHResult(status)
'    Exit Sub
'  End If
'  Dim count As Long
'  Move pctinfo, VarPtr(count), 4
'End Sub
'
'Private Sub IDispatch_GetTypeInfo(ByVal itinfo As Long, ByVal lcid As Long, ByVal pptinfo As LongLong)
'  Dim status As Long, emptyPtr As LongPtr
'  If pptinfo = 0 Then
'    status = BadPointer
'  Else
'    Move pptinfo, VarPtr(emptyPtr), 8
'    status = &H8002000B 'DISP_E_BADINDEX
'  End If
'  Call stdNativeDispatch.ReturnHResult(status)
'  Exit Sub
'End Sub
'
''Names are pointers to zero-terminated Unicode strings. DISPIDs stay stable for the instance.
'Private Sub IDispatch_GetIDsOfNames(ByVal riid As LongLong, ByVal rgszNames As LongLong, ByVal cNames As Long, ByVal lcid As Long, ByVal rgdispid As LongLong)
'  Dim status As Long
'  status = CheckIID(riid)
'  If status <> 0 Then GoTo ReturnError
'  If rgszNames = 0 Or rgdispid = 0 Then status = BadPointer: GoTo ReturnError
'  If cNames < 1 Then status = BadCount: GoTo ReturnError
'  Dim id As Long, i As Long, p As LongPtr, member As String
'  id = -1
'  For i = 0 To cNames - 1
'    Move rgdispid + CLngPtr(i) * 4, VarPtr(id), 4
'  Next
'  Move VarPtr(p), rgszNames, 8
'  If p = 0 Then status = BadPointer: GoTo ReturnError
'  member = String$(lstrlenW(p), vbNullChar)
'  If LenB(member) Then Move StrPtr(member), p, LenB(member)
'  member = LCase$(member)
'  If cNames <> 1 Or Len(member) = 0 Then status = UnknownName: GoTo ReturnError
'  For id = 1 To This.Count
'    If This.Members(id).Name = member Then Exit For
'  Next
'  If id > This.Count Then
'    ReDim Preserve This.Members(1 To id)
'    This.Members(id).Name = member
'    This.Count = id
'  End If
'  Move rgdispid, VarPtr(id), 4
'  Exit Sub
'ReturnError:
'  Call stdNativeDispatch.ReturnHResult(status)
'  Exit Sub
'End Sub
'
'Private Sub IDispatch_Invoke(ByVal dispidMember As Long, ByVal riid As LongLong, ByVal lcid As Long, ByVal wFlags As Integer, ByVal pdispparams As LongLong, ByVal pvarResult As LongLong, ByVal pexcepinfo As LongLong, ByVal puArgErr As LongLong)
'  Dim status As Long
'  If pvarResult <> 0 Then VariantInit pvarResult
'  status = CheckIID(riid)
'  If status <> 0 Then GoTo ReturnError
'  If pdispparams = 0 Then status = BadPointer: GoTo ReturnError
'  Dim args As TParams, named As Long
'  Move VarPtr(args), pdispparams, LenB(args)
'  If args.Count > 0 And args.Values = 0 Then status = BadPointer: GoTo ReturnError
'  If args.Named <> 0 Then
'    If args.Named <> 1 Or args.Names = 0 Or (wFlags And (VbLet Or VbSet)) = 0 Then status = NoNamedArgs: GoTo ReturnError
'    Move VarPtr(named), args.Names, 4
'    If named <> -3 Then status = NoNamedArgs: GoTo ReturnError 'DISPID_PROPERTYPUT
'  End If
'  If dispidMember < 1 Or dispidMember > This.Count Then status = MissingMember: GoTo ReturnError
'  If wFlags And (VbLet Or VbSet) Then
'    If args.Count <> 1 Then status = BadCount: GoTo ReturnError
'    status = VariantCopyInd(This.Members(dispidMember).Value, args.Values)
'  Else
'    If (wFlags And VbGet) = 0 Then status = MissingMember: GoTo ReturnError
'    If args.Count <> 0 Then status = BadCount: GoTo ReturnError
'    If pvarResult <> 0 Then status = VariantCopy(pvarResult, This.Members(dispidMember).Value)
'  End If
'  If status >= 0 Then Exit Sub
'ReturnError:
'  Call stdNativeDispatch.ReturnHResult(status)
'  Exit Sub
'End Sub
'
'Private Function CheckIID(ByVal p As LongPtr) As Long
'  If p = 0 Then CheckIID = BadPointer: Exit Function
'  Dim parts(0 To 1) As LongLong
'  Move VarPtr(parts(0)), p, 16
'  If (parts(0) Or parts(1)) <> 0 Then CheckIID = &H80020001
'End Function
'```
'@example ```vb
''Test.bas
'Public Sub DemoExplicitDispatch()
'  Dim instance As New stdDispatchExample, obj As Object
'  Set obj = stdNativeDispatch.AsDispatch(instance)
'  Debug.Print obj.Times7(6)               '42
'  obj.Offset = 4
'  Debug.Print obj.Times5(3)               '19
'  Debug.Print instance.Calls              '3 calls including the property write
'End Sub
'
'Public Sub DemoComputedMethod()
'  Dim obj As Object, factor As Long
'  Set obj = stdNativeDispatch.AsDispatch(New stdDispatchExample)
'  factor = 23
'  Debug.Print CallByName(obj, "Times" & factor, VbMethod, 2)  '46
'  Debug.Print obj.Subtract(10, 7)                             '3
'End Sub
'
''stdDispatchExample.cls
'Option Explicit
'Implements IDispatch
'
'Private Declare PtrSafe Sub Move Lib "kernel32" Alias "RtlMoveMemory" (ByVal dest As LongPtr, ByVal source As LongPtr, ByVal size As LongPtr)
'Private Declare PtrSafe Function lstrlenW Lib "kernel32" (ByVal text As LongPtr) As Long
'Private Declare PtrSafe Function VariantCopyInd Lib "oleaut32" (ByRef dest As Variant, ByVal source As LongPtr) As Long
'Private Declare PtrSafe Function VariantCopy Lib "oleaut32" (ByVal dest As LongPtr, ByRef value As Variant) As Long
'Private Declare PtrSafe Sub VariantInit Lib "oleaut32" (ByVal dest As LongPtr)
'
'Private Const BadPointer As Long = &H80004003
'Private Const BadCount As Long = &H8002000E
'Private Const MissingMember As Long = &H80020003
'Private Const UnknownName As Long = &H80020006
'Private Const NoNamedArgs As Long = &H80020007
'Private Const idOffset As Long = 1
'Private Const idSubtract As Long = 2
'Private Const idTimes As Long = 1000
'
'Private Type TParams
'  Values As LongPtr
'  Names As LongPtr
'  Count As Long
'  Named As Long
'End Type
'Private Type TThis
'  Offset As Double
'  Calls As Long
'End Type
'Private This As TThis
'
''Return the number of calls on the custom interface.
'Public Property Get Calls() As Long
'  Calls = This.Calls
'End Property
'
'Private Sub IDispatch_GetTypeInfoCount(ByVal pctinfo As LongLong)
'  Dim status As Long
'  If pctinfo = 0 Then
'    status = BadPointer
'    Call stdNativeDispatch.ReturnHResult(status)
'    Exit Sub
'  End If
'  Dim count As Long
'  Move pctinfo, VarPtr(count), 4
'End Sub
'
'Private Sub IDispatch_GetTypeInfo(ByVal itinfo As Long, ByVal lcid As Long, ByVal pptinfo As LongLong)
'  Dim status As Long, emptyPtr As LongPtr
'  If pptinfo = 0 Then
'    status = BadPointer
'  Else
'    Move pptinfo, VarPtr(emptyPtr), 8
'    status = &H8002000B 'DISP_E_BADINDEX
'  End If
'  Call stdNativeDispatch.ReturnHResult(status)
'  Exit Sub
'End Sub
'
''Names are pointers to zero-terminated Unicode strings. DISPIDs stay stable for the instance.
'Private Sub IDispatch_GetIDsOfNames(ByVal riid As LongLong, ByVal rgszNames As LongLong, ByVal cNames As Long, ByVal lcid As Long, ByVal rgdispid As LongLong)
'  Dim status As Long
'  status = CheckIID(riid)
'  If status <> 0 Then GoTo ReturnError
'  If rgszNames = 0 Or rgdispid = 0 Then status = BadPointer: GoTo ReturnError
'  If cNames < 1 Then status = BadCount: GoTo ReturnError
'  Dim id As Long, i As Long, p As LongPtr, member As String
'  id = -1
'  For i = 0 To cNames - 1
'    Move rgdispid + CLngPtr(i) * 4, VarPtr(id), 4
'  Next
'  Move VarPtr(p), rgszNames, 8
'  If p = 0 Then status = BadPointer: GoTo ReturnError
'  member = String$(lstrlenW(p), vbNullChar)
'  If LenB(member) Then Move StrPtr(member), p, LenB(member)
'  member = LCase$(member)
'  Select Case member
'    Case "offset": id = idOffset
'    Case "subtract": id = idSubtract
'    Case Else
'      If member Like "times#" Or member Like "times##" Or member Like "times###" Then
'        id = idTimes + CLng(Mid$(member, 6))
'      End If
'  End Select
'  Move rgdispid, VarPtr(id), 4
'  If id <> -1 And cNames = 1 Then Exit Sub
'  status = UnknownName
'ReturnError:
'  Call stdNativeDispatch.ReturnHResult(status)
'  Exit Sub
'End Sub
'
'Private Sub IDispatch_Invoke(ByVal dispidMember As Long, ByVal riid As LongLong, ByVal lcid As Long, ByVal wFlags As Integer, ByVal pdispparams As LongLong, ByVal pvarResult As LongLong, ByVal pexcepinfo As LongLong, ByVal puArgErr As LongLong)
'  Dim status As Long
'  If pvarResult <> 0 Then VariantInit pvarResult
'  status = CheckIID(riid)
'  If status <> 0 Then GoTo ReturnError
'  If pdispparams = 0 Then status = BadPointer: GoTo ReturnError
'  Dim args As TParams, value As Variant, named As Long, hr As Long
'  Move VarPtr(args), pdispparams, LenB(args)
'  If args.Count > 0 And args.Values = 0 Then status = BadPointer: GoTo ReturnError
'  If args.Named <> 0 Then
'    If args.Named <> 1 Or args.Names = 0 Or (wFlags And VbLet) = 0 Then status = NoNamedArgs: GoTo ReturnError
'    Move VarPtr(named), args.Names, 4
'    If named <> -3 Then status = NoNamedArgs: GoTo ReturnError 'DISPID_PROPERTYPUT
'  End If
'  This.Calls = This.Calls + 1
'  Select Case dispidMember
'    Case idTimes To idTimes + 999
'      If (wFlags And VbMethod) = 0 Then status = MissingMember: GoTo ReturnError
'      If args.Count <> 1 Then status = BadCount: GoTo ReturnError
'      value = Argument(args, 0) * (dispidMember - idTimes) + This.Offset
'    Case idSubtract
'      If (wFlags And VbMethod) = 0 Then status = MissingMember: GoTo ReturnError
'      If args.Count <> 2 Then status = BadCount: GoTo ReturnError
'      value = Argument(args, 0) - Argument(args, 1)
'    Case idOffset
'      If wFlags And VbLet Then
'        If args.Count <> 1 Then status = BadCount: GoTo ReturnError
'        This.Offset = Argument(args, 0)
'        Exit Sub
'      End If
'      If (wFlags And VbGet) = 0 Then status = MissingMember: GoTo ReturnError
'      If args.Count <> 0 Then status = BadCount: GoTo ReturnError
'      value = This.Offset
'    Case Else
'      status = MissingMember: GoTo ReturnError
'  End Select
'  If pvarResult <> 0 Then
'    hr = VariantCopy(pvarResult, value)
'    If hr < 0 Then status = hr: GoTo ReturnError
'  End If
'  Exit Sub
'ReturnError:
'  Call stdNativeDispatch.ReturnHResult(status)
'  Exit Sub
'End Sub
'
'Private Function CheckIID(ByVal p As LongPtr) As Long
'  If p = 0 Then CheckIID = BadPointer: Exit Function
'  Dim parts(0 To 1) As LongLong
'  Move VarPtr(parts(0)), p, 16
'  If (parts(0) Or parts(1)) <> 0 Then CheckIID = &H80020001
'End Function
'
''Automation passes arguments right to left, sometimes as VT_BYREF.
'Private Function Argument(ByRef args As TParams, ByVal index As Long) As Variant
'  Dim hr As Long
'  hr = VariantCopyInd(Argument, args.Values + 24 * (args.Count - index - 1))
'  If hr < 0 Then Err.Raise hr
'End Function
'```

Option Explicit
Option Private Module

#If Win64 And Not Mac Then
Private Declare PtrSafe Function LoadRegTypeLib Lib "oleaut32" (ByRef iid As Any, ByVal major As Integer, ByVal minor As Integer, ByVal locale As Long, ByRef library As IUnknown) As Long
Private Declare PtrSafe Function DispCallFunc Lib "oleaut32" (ByVal instance As LongPtr, ByVal offset As LongPtr, ByVal convention As Long, ByVal returnType As Integer, ByVal count As Long, ByVal types As LongPtr, ByVal pointers As LongPtr, ByRef result As Variant) As Long
Private Declare PtrSafe Function GetModuleHandle Lib "kernel32" Alias "GetModuleHandleW" (ByVal name As LongPtr) As LongPtr
Private Declare PtrSafe Function GetCurrentProcess Lib "kernel32" () As LongPtr
Private Declare PtrSafe Function ReadProcessMemory Lib "kernel32" (ByVal process As LongPtr, ByVal source As LongPtr, ByRef dest As Any, ByVal size As LongPtr, ByRef transferred As LongPtr) As Long
Private Declare PtrSafe Sub Move Lib "kernel32" Alias "RtlMoveMemory" (ByVal dest As LongPtr, ByVal source As LongPtr, ByVal size As LongPtr)

Private Const OriginalName As String = "stdVBAOriginalDispatch"
Private Const PrivateName As String = "stdVBACustomDispatch"
Private Const PublicName As String = "IDispatch"
Private Const TYPE_E_ELEMENTNOTFOUND As Long = &H8002802B
Private Const VT_PTR As Integer = 26
Private Const VT_UI2 As Integer = 18
Private Const VT_HRESULT As Integer = 25
Private Const ExitProcI4 As Integer = &H271
Private cachedLibrary As IUnknown

'Instance-owned storage. Do not share, resize or copy an active binding.
Public Type TDispatchBinding
  Owner As LongPtr
  Original As LongPtr
  Table() As LongPtr
End Type

'Bind the name IDispatch to the compatible interface before compiling the implementing class.
'@remark The original type remains available by IID. No files or registry entries are written.
'@example Call stdNativeDispatch.Enable
Public Sub Enable()
  Configure True
End Sub

'Give the standard interface its name back. The private type stays in memory under a separate name.
'@remark Restore affects subsequent compilation. Other projects using this copy of stdole share the change.
Public Sub Restore()
  Configure False
End Sub

'Select the interface VBA generated for the four IDispatch_ methods on this instance.
'@param instance - A class compiled with Implements IDispatch after Enable.
'@returns Object - A late-bound view of the same instance with one owned reference.
'@example Set custom = stdNativeDispatch.AsDispatch(instance)
Public Function AsDispatch(ByVal instance As Object) As Object
  If instance Is Nothing Then Err.Raise 5, "stdNativeDispatch", "An instance is required."
  Dim iid(0 To 3) As Long
  CustomIID iid
  'Query directly into the return slot to avoid selecting the primary interface again.
  InvokeCOM ObjPtr(instance), 0, VarPtr(iid(0)), VarPtr(AsDispatch)
End Function

'Route the primary IDispatch of one private VBA class instance to its compiled IDispatch_ methods.
'@param instance - Pass Me from Class_Initialize after compiling with Enable.
'@param binding - A dedicated private TDispatchBinding field on this instance. Keep it alive and unchanged until Detach.
'@remark Experimental Windows x64 VBE7 7.01.1164 only. This also affects existing Object references to the same instance.
'@example Call stdNativeDispatch.Attach(Me, This.Binding)
Public Sub Attach(ByVal instance As Object, ByRef binding As TDispatchBinding)
  CheckEngine
  If instance Is Nothing Then Fail "Missing dispatch instance."
  Dim owner As LongPtr, primary As LongPtr, secondary As LongPtr, info As LongPtr, implementation As Object
  owner = ObjPtr(instance)
  primary = ReadPtr(owner)
  If binding.Owner <> 0 Then
    If binding.Owner <> owner Then Fail "Binding already belongs to another instance."
    If primary <> VarPtr(binding.Table(0)) Then Fail "Binding is no longer active."
    Exit Sub
  End If

  Set implementation = AsDispatch(instance)
  secondary = ReadPtr(ObjPtr(implementation))
  info = ReadPtr(primary - 8)
  If info = 0 Or ReadPtr(secondary - 8) <> info Then Fail "Expected two interfaces on the same VBA class."
  'The class descriptor points back to the original BVFT, including its
  'three-word prefix. This also rejects a second binding on the same object.
  If ReadPtr(info + &HC8) <> primary - 24 Or ReadPtr(primary - 16) <> 0 Then Fail "Expected the original primary interface."
  Dim image As LongPtr, expected As Variant, i As Long
  image = GetModuleHandle(StrPtr("VBE7.DLL"))
  expected = Array(&HEEB48, &HEEB8C, &HEEBC0, &H316CDC, &HED178, &HEEBF4, &HEED5C)
  For i = 0 To 6
    If ReadPtr(primary + 8 * i) <> image + expected(i) Then Fail "Unrecognized VBA class entry."
  Next

  Dim delta As LongPtr, count As Long, methods As Long, first As Long, bytes As Long, transferred As LongPtr
  delta = ObjPtr(implementation) - owner
  If delta <= 0 Or delta > 65535 Or delta Mod 8 <> 0 Then Fail "Unexpected secondary interface offset."
  'The entry count after IDispatch includes field accessors and reserved
  'slots. Only the final method entries have the compiled descriptors.
  count = ReadLong(info + &HB8)
  methods = ReadShort(info + &H42)
  If methods < 4 Or count < methods Or count > 8192 Then Fail "Unexpected VBA method count."
  first = 7 + count - methods
  ReDim binding.Table(-3 To 6 + count)
  bytes = (10 + count) * 8
  If ReadProcessMemory(GetCurrentProcess(), primary - 24, binding.Table(-3), bytes, transferred) = 0 Or transferred <> bytes Then Fail "Cannot copy the primary interface."
  For i = 3 To 6
    binding.Table(i) = PrimaryMethod(binding, first, ReadPtr(secondary + i * 8), delta)
  Next

  'Publish only the completed table. No other instance or code page is edited.
  binding.Original = primary
  binding.Owner = owner
  PutPtr owner, VarPtr(binding.Table(0))
End Sub

'Restore the original primary interface before the instance releases its private table.
'@param instance - Pass Me from Class_Terminate.
'@param binding - The same private field used by Attach. An unattached field is harmless.
'@example Call stdNativeDispatch.Detach(Me, This.Binding)
Public Sub Detach(ByVal instance As Object, ByRef binding As TDispatchBinding)
  If binding.Owner = 0 Then Exit Sub
  If ObjPtr(instance) <> binding.Owner Then Fail "Binding belongs to another instance."
  If ReadPtr(binding.Owner) <> VarPtr(binding.Table(0)) Then Fail "Binding is no longer active."
  PutPtr binding.Owner, binding.Original
  binding.Owner = 0
  binding.Original = 0
  Erase binding.Table
End Sub

'VBE7 emits two entries for the same procedure. The secondary entry
'adjusts Me by delta. Its adjacent primary descriptor uses no adjustment.
'Match the shared procedure identity as well as both receiver offsets.
Private Function PrimaryMethod(ByRef binding As TDispatchBinding, ByVal first As Long, ByVal entry As LongPtr, ByVal delta As LongPtr) As LongPtr
  Dim descriptor As LongPtr, wanted As LongPtr, proc As LongPtr, i As Long
  descriptor = ReadPtr(entry - 8)
  If (ReadLong(descriptor + 16) And &HFFFF&) <> delta Then Fail "Unexpected dispatch receiver."
  proc = ReadPtr(descriptor + 8)
  wanted = descriptor + 24
  If proc = 0 Or ReadPtr(wanted + 8) <> proc Or (ReadLong(wanted + 16) And &HFFFF&) <> 0 Then Fail "No matching primary descriptor."
  For i = first To UBound(binding.Table)
    If binding.Table(i) <> 0 Then
      If ReadPtr(binding.Table(i) - 8) = wanted Then
        PrimaryMethod = binding.Table(i)
        Exit Function
      End If
    End If
  Next
  Fail "No compiled primary method."
End Function

'Return an exact HRESULT from the calling interface Sub on the verified x64 VBE7 7.01.1164 build.
'@param status - The HRESULT, stored in the first local variable declared Dim status As Long.
'@remark Call directly from the implementing Sub on its own line immediately before Exit Sub.
'@example Call stdNativeDispatch.ReturnHResult(status)
Public Sub ReturnHResult(ByRef status As Long)
  CheckEngine
  Dim thread As LongPtr, frame As LongPtr, ip As LongPtr, transferred As LongPtr
  thread = ReadPtr(ObjPtr(VBA.Err) + 48)
  'Read the current frame inline, as a VBA helper would add another frame.
  If ReadProcessMemory(GetCurrentProcess(), thread + 16, frame, 8, transferred) = 0 Or transferred <> 8 Then Fail "Cannot read the current frame."
  frame = ReadPtr(frame)
  If frame = 0 Then Fail "Missing caller."
  If ReadPtr(frame + &H28) - 8 <> VarPtr(status) Then Fail "Declare status As Long as the first local."
  If ReadPtr(frame + &H50) <> 0 Then Fail "Cannot return from an active error handler."
  ip = ReadPtr(frame + &H60)
  'ImpAdCallBasic with one ByRef argument, followed by Bos and ExitProcHresult.
  If ReadShort(ip - 6) <> &H51F Or ReadShort(ip - 2) <> 8 Then GoTo Invalid
  If ReadShort(ip) <> &H267 Or ReadLong(ip + 2) <> 8 Or ReadShort(ip + 6) <> &H1F8 Then GoTo Invalid

  'Like stdRuntime.JumpToLine, redirect only the suspended caller's next
  'P-code instruction. Both exits run the same frame cleanup. ExitProcI4
  'reads the first Long at frameData - 8 instead of returning zero.
  Static returnOp As Integer
  Dim target As LongPtr
  returnOp = ExitProcI4
  target = VarPtr(returnOp)
  Move frame + &H60, VarPtr(target), 8
  Exit Sub
Invalid:
  Fail "Expected a standalone call immediately followed by Exit Sub."
End Sub

Private Sub CheckEngine()
  Dim image As LongPtr, pe As LongPtr
  image = GetModuleHandle(StrPtr("VBE7.DLL"))
  If image = 0 Then GoTo Unsupported
  pe = image + ReadLong(image + &H3C)
  If ReadLong(pe) <> &H4550 Or ReadLong(pe + 8) <> &H6AF606C1 Then GoTo Unsupported
  If ReadLong(pe + &H50) <> &H455000 Or ReadLong(pe + &H58) <> &H45623A Then GoTo Unsupported
  'Verify the two dispatch table entries against the profiled VBE7 image.
  If ReadPtr(image + &H3950D8 + CLng(ExitProcI4) * 8) <> image + &H393C00 Then GoTo Unsupported
  If ReadPtr(image + &H3950D8 + &H1F8 * 8) <> image + &H393BC0 Then GoTo Unsupported
  Exit Sub
Unsupported:
  Fail "Requires Windows x64 VBE7 7.01.1164."
End Sub

'CD3CE53E-6FA7-4824-B135-0AF13435DF38
Private Sub CustomIID(ByRef iid() As Long)
  iid(0) = &HCD3CE53E: iid(1) = &H48246FA7
  iid(2) = &HF10A35B1: iid(3) = &H38DF3534
End Sub

Private Function StandardInterface(ByVal obj As LongPtr, ByVal id As Long, ByVal slot As Long) As IUnknown
  Dim iid(0 To 3) As Long
  iid(0) = id: iid(2) = &HC0: iid(3) = &H46000000
  InvokeCOM obj, slot, VarPtr(iid(0)), VarPtr(StandardInterface)
End Function

Private Function TypeNameOf(ByVal info As LongPtr) As String
  InvokeCOM info, 12, -1&, VarPtr(TypeNameOf), CLngPtr(0), CLngPtr(0), CLngPtr(0)
End Function

Private Sub Configure(ByVal enabled As Boolean)
  Dim library As IUnknown, standard As IUnknown, custom As IUnknown
  Dim iid(0 To 3) As Long, hr As Long, original As String, other As String
  iid(0) = &H20430: iid(2) = &HC0: iid(3) = &H46000000
  hr = LoadRegTypeLib(iid(0), 2, 0, 0, library)
  If hr <> 0 Then Fail "Cannot load stdole 2.0."
  Set standard = StandardInterface(ObjPtr(library), &H20400, 6) 'GetTypeInfoOfGuid
  original = TypeNameOf(ObjPtr(standard))
  CustomIID iid
  hr = InvokeCOM(ObjPtr(library), 6, VarPtr(iid(0)), VarPtr(custom))
  If hr = TYPE_E_ELEMENTNOTFOUND Then
    If original <> PublicName Then Fail "The standard interface has already been renamed."
    If Not enabled Then Exit Sub
    'Finish and lay out the private copy before touching the standard name.
    BuildInterface ObjPtr(library), ObjPtr(standard)
    hr = InvokeCOM(ObjPtr(library), 6, VarPtr(iid(0)), VarPtr(custom))
    If hr <> 0 Then Fail "Cannot find the new interface."
  End If

  other = TypeNameOf(ObjPtr(custom))
  If original = PublicName And other = PrivateName Then
    If enabled Then SwitchNames standard, custom, OriginalName
  ElseIf original = OriginalName And other = PublicName Then
    If Not enabled Then SwitchNames custom, standard, PrivateName
  Else
    Fail "Unexpected stdole names. Close the test instance."
  End If
  If enabled Then
    Set cachedLibrary = library
  Else
    Set cachedLibrary = Nothing
  End If
End Sub

Private Sub SwitchNames(ByVal active As IUnknown, ByVal inactive As IUnknown, ByVal parkedName As String)
  Dim first As IUnknown, second As IUnknown, message As String
  Set first = StandardInterface(ObjPtr(active), &H2040E, 0) 'ICreateTypeInfo2
  Set second = StandardInterface(ObjPtr(inactive), &H2040E, 0)
  InvokeCOM ObjPtr(first), 40, StrPtr(parkedName) 'SetName
  On Error GoTo Rollback
  InvokeCOM ObjPtr(second), 40, StrPtr(PublicName)
  Exit Sub
Rollback:
  message = Err.Description
  On Error Resume Next
  Err.Clear
  InvokeCOM ObjPtr(first), 40, StrPtr(PublicName)
  If Err.Number Then message = message & " Rollback failed. Close the test instance."
  On Error GoTo 0
  Fail message
End Sub

Private Sub BuildInterface(ByVal library As LongPtr, ByVal standard As LongPtr)
  Dim creator As IUnknown, editor As IUnknown, base As IUnknown
  Dim iid(0 To 3) As Long, ref As Long, i As Long
  Set creator = StandardInterface(library, &H2040F, 0) 'ICreateTypeLib2
  Set base = StandardInterface(library, 0, 6) 'IUnknown
  InvokeCOM ObjPtr(creator), 3, StrPtr(PrivateName), 3&, VarPtr(editor) 'TKIND_INTERFACE
  InvokeCOM ObjPtr(editor), 8, ObjPtr(base), VarPtr(ref) 'AddRefTypeInfo
  InvokeCOM ObjPtr(editor), 10, 0&, ref 'AddImplType
  For i = 0 To 3
    CopyMethod standard, ObjPtr(editor), i
  Next
  CustomIID iid
  InvokeCOM ObjPtr(editor), 3, VarPtr(iid(0)) 'SetGuid
  InvokeCOM ObjPtr(editor), 25 'LayOut
End Sub

'Copy only the expected x64 Automation signatures. All pointer arguments
'become ByVal LongLong, including optional output addresses that can be NULL.
Private Sub CopyMethod(ByVal info As LongPtr, ByVal editor As LongPtr, ByVal index As Long)
  Dim p As LongPtr, id As Long, count As Integer, names(0 To 8) As String, nameCount As Long
  Dim descriptor(0 To 87) As Byte, params(0 To 255) As Byte, message As String
  Dim j As Long, vt As Integer, expected As Variant, arg As LongPtr
  InvokeCOM info, 5, index, VarPtr(p) 'GetFuncDesc
  On Error GoTo Failed
  If p = 0 Then Fail "Missing method description."
  id = ReadLong(p)
  count = ReadShort(p + 36)
  Select Case index
    Case 0: expected = Array(VT_PTR)
    Case 1: expected = Array(23, 19, VT_PTR)
    Case 2: expected = Array(VT_PTR, VT_PTR, 23, 19, VT_PTR)
    Case 3: expected = Array(vbLong, VT_PTR, 19, VT_UI2, VT_PTR, VT_PTR, VT_PTR, VT_PTR)
  End Select
  If id <> &H60010000 + index Or count <> UBound(expected) + 1 Then GoTo Invalid
  If ReadShort(p + 40) <> (index + 3) * 8 Or ReadShort(p + 56) <> VT_HRESULT Then GoTo Invalid
  InvokeCOM info, 7, id, VarPtr(names(0)), 9&, VarPtr(nameCount)
  If nameCount <> count + 1 Or names(0) <> Choose(index + 1, "GetTypeInfoCount", "GetTypeInfo", "GetIDsOfNames", "Invoke") Then GoTo Invalid
  Move VarPtr(descriptor(0)), p, 88
  If ReadPtr(p + 16) = 0 Then GoTo Invalid
  Move VarPtr(params(0)), ReadPtr(p + 16), 32 * count
  PutPtr VarPtr(descriptor(16)), VarPtr(params(0))
  PutShort VarPtr(descriptor(40)), 0 'Recompute oVft in LayOut
  PutShort VarPtr(descriptor(80)), 0 'Clear FUNCFLAG_FRESTRICTED on the copy
  For j = 0 To count - 1
    arg = VarPtr(params(32 * j))
    vt = ReadShort(arg + 8)
    If vt <> expected(j) Then GoTo Invalid
    PutPtr arg, 0
    PutShort arg + 24, 1 'PARAMFLAG_FIN
    Select Case vt
      Case VT_PTR: PutShort arg + 8, vbLongLong
      Case VT_UI2: PutShort arg + 8, vbInteger
      Case Else: PutShort arg + 8, vbLong
    End Select
  Next
  InvokeCOM editor, 9, index, VarPtr(descriptor(0))
  InvokeCOM editor, 15, index, VarPtr(names(0)), nameCount
Cleanup:
  On Error GoTo 0
  InvokeCOM info, 20, p 'ReleaseFuncDesc
  If Len(message) Then Fail message & " Close the test instance before retrying."
  Exit Sub
Invalid:
  Fail "Unexpected stdole IDispatch signature."
Failed:
  message = Err.Description
  Resume Cleanup
End Sub

'Invoke existing Automation interfaces for metadata access and QueryInterface.
Private Function InvokeCOM(ByVal p As LongPtr, ByVal slot As Long, ParamArray args() As Variant) As Long
  If p = 0 Then Fail "Missing Automation interface."
  Dim types(0 To 4) As Integer, pointers(0 To 4) As LongPtr, values(0 To 4) As Variant
  Dim i As Long, result As Variant, hr As Long, ret As Integer
  For i = 0 To UBound(args)
    values(i) = args(i)
    types(i) = VarType(values(i))
    pointers(i) = VarPtr(values(i))
  Next
  ret = vbLong
  If slot = 20 Then ret = vbEmpty 'ITypeInfo.ReleaseFuncDesc
  hr = DispCallFunc(p, slot * 8, 4, ret, UBound(args) + 1, VarPtr(types(0)), VarPtr(pointers(0)), result)
  If hr < 0 Then Fail "DispCallFunc failed with " & Hex$(hr)
  InvokeCOM = result
  If slot = 6 And result = TYPE_E_ELEMENTNOTFOUND Then Exit Function
  If result < 0 Then Fail "Automation slot " & slot & " failed with " & Hex$(result)
End Function

Private Function ReadPtr(ByVal p As LongPtr) As LongPtr
  Dim transferred As LongPtr
  If ReadProcessMemory(GetCurrentProcess(), p, ReadPtr, 8, transferred) = 0 Or transferred <> 8 Then Fail "Unreadable pointer."
End Function

Private Function ReadLong(ByVal p As LongPtr) As Long
  Dim transferred As LongPtr
  If ReadProcessMemory(GetCurrentProcess(), p, ReadLong, 4, transferred) = 0 Or transferred <> 4 Then Fail "Unreadable Long."
End Function

Private Function ReadShort(ByVal p As LongPtr) As Integer
  Dim transferred As LongPtr
  If ReadProcessMemory(GetCurrentProcess(), p, ReadShort, 2, transferred) = 0 Or transferred <> 2 Then Fail "Unreadable Integer."
End Function

Private Sub PutShort(ByVal p As LongPtr, ByVal value As Integer)
  Move p, VarPtr(value), 2
End Sub

Private Sub PutPtr(ByVal p As LongPtr, ByVal value As LongPtr)
  Move p, VarPtr(value), 8
End Sub

Private Sub Fail(ByVal message As String)
  Err.Raise vbObjectError + 2104, "stdNativeDispatch", message
End Sub
#End If
