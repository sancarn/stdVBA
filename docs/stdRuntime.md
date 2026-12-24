# stdRuntime (experimental)

`src/stdRuntime.cls` is a single predeclared class that inspects live VBA
execution frames without using VBOM, reading source code, instrumenting callers,
changing debugger mode, or downloading symbols at runtime.

**Experimental Windows x64 VBE7 support.** The class uses a built-in profile
when available. On other builds it automatically tries RTTI discovery.
Even a complete match can leave incompatible frame or object layouts.
Test in a disposable document first. Native calls can crash Office.

## Example

Import the `.cls` file, preserving CRLF line endings, then run:

```vb
Sub A1()
  Dim a As Long: a = 1
  A2
End Sub

Sub A2()
  Dim b As String: b = "hello"
  Call stdRuntime.GetVars()
  'b             String        "hello"
  Call stdRuntime.GetVars(1)
  'a             Long          1
End Sub
```

Frame 0 is the procedure calling `GetVars`; frame 1 is its caller. Recursive
invocations are separate frames. Parameters, local constants, static locals,
and function return variables are included. Module globals and instance members
are excluded. Enumeration order is unspecified. Duplicate compiler definitions
for an identical class-function return value are collapsed into one row.

## Running statements and evaluating expressions

`EbExecuteLine(code, checkOnly:=False)` returns a Variant. In Excel's Immediate
window, try these lines individually.

```vb
?stdRuntime.EbExecuteLine("1+1")
?stdRuntime.EbExecuteLine("ThisWorkbook").Name
Call stdRuntime.EbExecuteLine("Debug.Print ThisWorkbook.Name")
Call stdRuntime.EbExecuteLine("Debug.Print 1+1")
```

The first pair returns a number and a workbook object respectively. Each
`Debug.Print` statement writes its own output and returns `Null`. A check-only
call also returns `Null`. Expression results retain their VBA type, including
objects with default properties, arrays, `Empty`, `Nothing` and `Null`.
A `Null` result alone cannot distinguish a statement from a null expression.

```vb
Dim o As Object, values As Variant
Set o = stdRuntime.EbExecuteLine("New Class1")
values = stdRuntime.EbExecuteLine("Array(1, 2, 3)")
Debug.Print values(1)                    '2
Debug.Print stdRuntime.EbMode = EbRun    'True
Call stdRuntime.EbExecuteLine("Debug.Print 42", checkOnly:=True)
```

The engine resolves names in the project containing `stdRuntime`. Caller locals
are out of scope. A valid assignment takes precedence over an equality test.
Use parentheses for comparisons, for example `"(Module1.counter = 1)"`.
Checks compile the line without evaluating it. A successful check cannot
predict a run-time failure.

**Pass only trusted VBA.** Statements and expressions run with the host's
permissions. Handle errors inside called procedures and class initializers.
Unhandled errors can open a VBE dialog even if the caller uses `On Error`.
The wrapper rejects nested calls, empty or multiline input, embedded NULs
and lossy ANSI conversion with error 5. Use a simple ASCII name after `New`.
The 1,023-byte ANSI limit includes the generated expression wrapper. Recognized
assignments and explicit `Call` and `Debug.Print` statements can use the full
line length. Oversized ambiguous calls raise error 5 before execution.
Nonzero engine status raises `vbObjectError + 2101` with the status in the message.

The read-only `EbMode` property returns `EEbMode` using the engine's numbering.
`EbDesign = 0`, `EbRun = 1` and `EbBreak = 2` differ from the VBIDE constants.
Calling it from a running macro normally reports `EbRun`. It does not switch
modes or monitor another project.

## Creating classes and inspecting a project

For an ordinary private class module in the same project, `TipCreateInstance`
accepts its name directly. It resolves and compiles the module, checks the
runtime metadata, and creates an instance without constructing a VBA statement.
The initializer runs on each call. Use trusted classes with simple ASCII names.
The experimental guard accepts only the observed private class flags
(`&H402`). Document modules, standard modules and forms are unsupported.

```vb
Dim instance As Object, row As Variant, i As Long
Set instance = stdRuntime.TipCreateInstance("Class1")
Debug.Print stdRuntime.EbGetVersion, stdRuntime.TipGetProjName
For i = 0 To stdRuntime.TipGetModuleCount - 1
  row = stdRuntime.TipGetModule(i)
  Debug.Print row(0), row(1), row(2), row(3)
Next
row = stdRuntime.TipGetModuleOfName("Class1")
```

Each row contains the name, description, raw flags and modified flag. The
index is zero-based in the engine's filtered module list. It can include host
modules. `TipIsValidModuleName` checks project-level conflicts. It cannot
guarantee that a proposed name satisfies every editor rule.

The [native function inventory](stdRuntime-native.md) covers version and
debugger queries, project metadata, error conversion and the VBA6 names that
remain unimplemented.

## Editing project properties

These properties refer to the project containing `stdRuntime`, independently of
the selected editor window. Use an unlocked project and save a copy first.

```vb
Debug.Print stdRuntime.ProjectDescription
stdRuntime.ProjectDescription = "Quarterly reports"
stdRuntime.ProjectHelpFile = "Reports.chm"
stdRuntime.ProjectHelpContextID = 123
Debug.Print stdRuntime.ConditionalCompilationArguments
stdRuntime.ConditionalCompilationArguments = "TraceMode=1:Revision=17"
```

Each write marks the project modified. Save the document to persist it.
The last assignment **replaces all project constants**. Use an empty string
to clear them. The engine parses the [project constant syntax](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/project-properties-dialog-box)
and can normalize spacing. Invalid syntax raised an error and left the old
arguments intact in testing. No reset or forced recompile runs in a setter.
In Excel the property changed immediately, while an already compiled `#If`
continued using the original branch. After saving and reopening the test
workbook, all four values persisted and the new branch ran.

## Error sites and call stacks without line labels

```vb
Sub Example()
  On Error GoTo Failed
  Err.Raise 11, "Example", "Test failure"
  Exit Sub
Failed:
  Dim frame As Variant
  Debug.Print Err.Number, Err.Description, stdRuntime.ErrorLine
  For Each frame In stdRuntime.GetCallStack()
    Debug.Print frame(0), frame(1), frame(2), frame(3)
  Next
End Sub
```

`ErrorLine` reads the statement saved by the caller's active `On Error GoTo`
handler. Read it before `Resume` or leaving the procedure. It returns zero
without a saved site, including ordinary `On Error Resume Next` handling.
It does not add labels or change `Erl`. When an error propagates, the handling
frame identifies the call site. Frames already unwound cannot be recovered.

Each stack row holds the module name, procedure name, current line and saved
error line. The first row is the direct caller. Line numbers start at one
in the engine's module line table. They matched the editor in the tested
procedures. Hidden attributes in exported files, continuations and conditional
compilation can make comparisons with text file lines misleading.

## Finding the label for an error

On Windows x64 VBE7, `ErrorLabel` reads the label for the saved
error site in an active handler. Use it before `Resume Next` to report each
error separately.

```vb
Public Sub SimulateAnError()
  On Error GoTo Failed
InitialErrors:
  Debug.Print 1 / 0
  Debug.Print "A" / 1
ExplicitErrors:
  Err.Raise &H123
  Exit Sub
Failed:
  Debug.Print stdRuntime.ErrorLabel
  Resume Next
End Sub
```

This prints `InitialErrors` twice, then `ExplicitErrors`. For an inline
`Try`, read `CaughtLabel` after the block instead. Both properties return
the nearest label in source order at or before the failing statement in
the handling procedure. A jump can skip execution of that label. Inactive
conditional compilation branches are ignored. Numeric labels are returned
as text. The result is empty when no preceding label is available.

## Skipping a statement without a label

```vb
Sub SkipStop()
  stdRuntime.JumpToLine stdRuntime.CurrentLine + 2
  Stop
  Debug.Print "Yay!"
End Sub
```

`CurrentModule` and `CurrentProcedure` return the direct caller's module and procedure names.
`CurrentLine` uses the same one-based module lines as `GetCallStack`.
`JumpToLine` accepts a forward destination in the same procedure. Call it
directly on its own line. The destination must have code at a statement
boundary. Blank lines count toward the line number. The intervening code
must use only recognized simple operations such as `Stop`, local Long
assignments, integer addition or subtraction and simple debug output.
Skipping a branch or an unsupported instruction raises error 5.

## Repeating statements without a label

```vb
Sub CountToFive()
  Dim i As Long, loopStart As Long
  loopStart = stdRuntime.CurrentLine + 1
  i = i + 1
  Debug.Print i
  If i < 5 Then stdRuntime.JumpToLine loopStart
End Sub
```

This prints 1 through 5. The target is the first statement to repeat.
The condition runs after the body, so the body always runs at least once.
A block `If` also works when the jump is its only statement.

Use a local `Long` on the left and a local `Long` or integer literal on
the right of a simple comparison. The compiled false branch must land
immediately after the call. The same straight-line restrictions apply to the
body as for a forward jump. An unconditional backward jump, an empty body
or a jump across another branch raises error 5.

**Make sure the condition becomes false.** The check recognizes the shape
of the loop and cannot prove termination. Use a disposable document.
This technique edits the live
execution frame and unsupported layouts can crash Office.

## Catching an inline error

```vb
Sub ExampleTry()
  With stdRuntime.Try
InitialErrors:
    Err.Raise 123, "Example", "Something failed"
    Debug.Print "Skipped"
  End With
  If stdRuntime.Catch Then
    Debug.Print stdRuntime.ErrorNumber, stdRuntime.ErrorSource
    Debug.Print stdRuntime.ErrorDescription, stdRuntime.CaughtLine
    Debug.Print stdRuntime.CaughtLabel  ' InitialErrors
  End If
End Sub
```

The first error transfers control to the matching `End With`. The temporary
object restores the previous handler and stores the result on the instance
that received `Try`. Read it immediately after the block. The next block on
that instance clears the previous result. Nested inline blocks using the same compiled opening can each handle an
error. Ordinary nested object `With` blocks are rejected before entry because
a jump to the outer cleanup could skip the inner object's release. A successful outer block clears the inner result. `CaughtLine` is the
line in the handling procedure, including the call site for a propagated error.
`CaughtModule` and `CaughtProcedure` identify that same handling frame. Both return empty strings after success, on callback outcomes, or when unavailable.
`CaughtLabel` stores the label for that same site and clears on success.
Callback outcomes have no label. Inline recovery consumes the saved error
site, so `ErrorLine` returns zero, `ErrorLabel` returns an empty string and
`Resume Next` cannot resume the block.

**Inline Try and JumpToLine edit a live VBA execution frame.** Both are
experimental and require run mode. They use the same profile or RTTI lookup
as other native operations. Use a disposable document and Break on Unhandled Errors.
Keep the opening and closing statements on separate lines. Do not replace
the handler inside the block, jump out, retain the temporary, edit the code
while it runs, or enter from an active error handler. Avoid breakpoints,
stepping and reentrant calls. Unsupported frame shapes can crash Office.

## Catching a callback error

`Try(task)` uses ordinary VBA and needs no native profile. Pass an object with a
public zero-argument `Run` method. A bound callback also works. For example,
put this method in a class module called `MyTask`.

```vb
Public Sub Run()
  Err.Raise 1234, "MyTask", "Example failure"
End Sub
```

Then run this code in a procedure.

```vb
Dim task As New MyTask
With stdRuntime.Try(task)
  If .Catch Then Debug.Print .ErrorNumber, .ErrorSource, .ErrorDescription
End With
```

Each attempt returns a separate outcome. The callback's return value is
discarded. Only the call to `task.Run` is inside the handler. The `With` body
runs afterwards. A failure in that body propagates according to the calling
procedure's own [On Error statement](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/on-error-statement).
For portable inline recovery, use a local handler and an existing
[Resume target](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/resume-statement).

## String interpolation

```vb
Sub Greeting()
  Dim a As Long: a = 10
  Dim who As String: who = "Ada"
  Debug.Print stdRuntime.FormatStr("hello $a")                'hello 10
  Debug.Print stdRuntime.FormatStr("{{who}}: $a")  'Ada: 10
  Debug.Print stdRuntime.FormatStr("\$a = $a\r\n\{{who}}")   '$a = 10, then {{who}} on the next line
End Sub
```

`FormatStr` looks up names case insensitively in one snapshot of the calling
procedure. A dollar name starts with an ASCII letter and continues through
letters, digits and underscores. Use `{{ a }}` to delimit a name next to more
text. Unknown names, empty placeholders and unclosed double braces raise error 5.
The formatter never evaluates expressions or rescans inserted values. It strips
the outer quotes from debugger strings and otherwise keeps the display text,
including the formatting limits below.

Use `\$`, `\{` and `\\` for a literal dollar sign, opening brace and backslash.
`\r` inserts a carriage return and `\n` a line feed. Together they produce
`vbCrLf`. Other backslashes stay in place. Write `C:\\new` for the literal
path `C:\new`.

The default `stackIndex:=0` reads the direct caller. Internally, `FormatStr`
calls `GetVars(1, False)` to skip its own frame. Use `stackIndex:=1` to
read the parent of the caller.
The range is 0 to 1022 because the formatter occupies a frame. Automatic
capture requires a profile or successful RTTI discovery. `FormatStr` also accepts a keyed
`GetVars` collection as its second argument. A supplied collection skips
stack inspection and takes precedence over `stackIndex`. For example, this
works even on an unsupported build.

```vb
Dim vars As New Collection
vars.Add Array("a", "Long", "10"), "a"
Debug.Print stdRuntime.FormatStr("hello $a", vars) 'hello 10
```

## Returning results

```vb
Dim locals As Collection
Set locals = stdRuntime.GetVars(0, False)

'Collection keys are variable names; each item is a zero-based Variant array.
Debug.Print locals("b")(0) 'name
Debug.Print locals("b")(1) 'debugger type text
Debug.Print locals("b")(2) 'debugger value text, including quotes for Strings
```

The second argument suppresses Immediate-window printing. Returned strings are
copies and survive the inspected procedure returning. No pointers to live stack
storage escape the class.

The third column contains **formatted text**. Interpolation uses this display
text directly. A lossless typed-value API is still future work.

- Formatting follows the host locale. LongLong values have a `^` suffix.
- Variant type text includes its current subtype, such as `Variant/Empty`.
- The runtime formatter uses ANSI buffers: names/types/values are not a lossless
  Unicode or embedded-NUL representation.
- Type text has a 1,024-byte buffer; value text has a 4,096-byte buffer. Long
  strings can be truncated by the runtime formatter.
- By default, aggregate rows can have empty display text and contain no child
  rows or object references.

## Expanding locals

Pass `expand:=True` to add child rows keyed by field and index paths. The
original local rows remain in the same collection. Each row now has a fourth
entry, a live object reference (including `Nothing`) or `Empty` for non-objects.

```vb
Private Type TPoint
  X As Long
End Type

Sub InspectPoints()
  Dim points(1 To 2) As TPoint, items As New Collection
  Dim vars As Collection, captured As Collection
  points(2).X = 17
  items.Add "first"
  Set vars = stdRuntime.GetVars(printValues:=False, expand:=True)
  Debug.Print vars("points(2).X")(2)                 '17
  Debug.Print stdRuntime.FormatStr("X={{points(2).X}}", vars)
  Set captured = vars("items")(3)
  Debug.Print captured Is items                     'True
End Sub
```

- VBA UDTs expand recursively. Enum constants and external record types are
  excluded from field traversal. Fixed, dynamic and Variant arrays use their
  VBA bounds, with keys like `matrix(-1,3)`. Empty or unallocated arrays have
  no children. Values are debugger text snapshots, including array elements.
- Objects are leaves. Capture does not enumerate properties or call default
  getters. References keep their targets alive and reflect subsequent changes.
  Release old snapshots before recapturing if the caller holds them in locals,
  since a new capture can retain the previous collection.
- `FormatStr` accepts expanded keys inside double braces when supplied with
  this collection. Automatic interpolation continues to use the default mode.
- Expansion raises an error if the capture exceeds 10,000 rows including
  parents or 16 levels below a local. No partial collection is returned.

For example, Excel returns a two-dimensional Variant array for a multi-cell
range. Its first index selects the row and its second selects the column.
Use commas without spaces inside the key, just as for a higher-dimensional
array such as `{{cube(-1,3,8)}}`.

```vb
Dim v As Variant, vars As Collection
v = [A1:C3].Value
Set vars = stdRuntime.GetVars(printValues:=False, expand:=True)
Debug.Print stdRuntime.FormatStr("{{v(1,2)}}", vars)  'B1
```

## Runtime profile and implementation

Validated on 25 October 2026 in Word 16.0 using the installed 64-bit VBA runtime:

- VBE7 file version: `7.01.1158`.
- PE timestamp: `0x6A1DEE6A`.
- Image size: `0x454000`.
- PE checksum: `0x44870C`.
- PDB GUID: `3EAFF352-547D-4EC0-BEC7-08CC2C68D8AC`; age: `1`.

The expanded suite passed on 24 December 2026 in Word and Excel 16.0 x64
with VBE7 `7.01.1164` (PE timestamp `0x6AF606C1`, image size `0x455000`,
checksum `0x45623A`, PDB `C25AF616-B388-4388-AB51-D3CC40051A1A`, age 1).
Expansion offsets for 7.01.1158 were matched to its public symbols. The
new expansion path has only been exercised live on 7.01.1164.

The version string alone is insufficient. The class checks the PE signature,
timestamp, image size, and checksum. These identify the profile; they are not
a security or integrity guarantee. If neither profile matches, the class
resolves entries from the loaded DLL using RTTI. It caches the result on the
instance only after all 61 entries resolve to distinct, nonzero RVAs.
Missing or duplicate entries raise `vbObjectError + 2100` before native
dispatch. No partial table is reused on the next call.

Inline `Try`, `JumpToLine` and `ErrorLabel` have no additional version gate.
They still assume the observed execution frame layout. The checks on run
mode, statement boundaries and jump destinations cannot verify that layout.

### Native line execution

Neither function is exported by name on 7.01.1164. The class resolves each
address relative to the loaded VBE7 base using the selected profile or RTTI.

| Windows x64 VBE7 | `EbExecuteLine` RVA | `EbMode` RVA |
| --- | --- | --- |
| 7.01.1158 | `0xF000C` | `0xFD264` |
| 7.01.1164 | `0xF0118` | `0xFD3DC` |

On 7.01.1164, `CVbeProject::ExecuteLine` passes a wide string pointer, the
project handle and two zero Longs. The wrapper follows its own live frame to
`ExecProj` and reads the borrowed project handle at offset 16. The native call
returns a status. The wrapper uses the fourth argument for compile-only
checks to distinguish expressions from statements. It runs the selected
form once. For an expression it calls `stdRuntime.protLineResult(expression)`
in the Immediate engine and saves the Variant in a one-element array. This
keeps object identity and distinguishes a returned `Empty` from no callback.
The temporary result is cleared on success and failure.

`ErrorLine` and `GetCallStack` use the same procedure metadata as `GetVars`.
The frame carries separate addresses for the current statement and the
exception site. A bounded walk of the procedure's opcode line descriptors
maps these addresses to module line numbers. Reading these properties leaves
the caller unchanged.

On 7.01.1164, label lookup walks the procedure's line descriptors backwards
from the fault. A standalone label can have zero executable bytes. Its
original opcode record still contains a label opcode (`&HA3` for a name,
`&HA8` for a number) and a 16-bit name handle. The same VBA name manager
used for procedure names resolves that handle. Inline recovery copies the
string while the frame is live.

The two frame editing operations also check the caller's compiled statement
and direct call instruction. `JumpToLine` walks whole statements up to the
requested line and adjusts the saved return position for that call. Inline
`Try` finds the compiled cleanup for the same hidden With variable, temporarily
sets the caller's error target to that statement and restores the previous
target on release. It consumes the saved fault site on recovery. Neither
operation patches VBE7 code or installs an application-wide hook.

These calls were tested in Word and Excel 16.0 x64 on 7.01.1164. The 7.01.1158
addresses were matched to public symbols only. Design and break mode were
not exercised live.

### Local variable inspection

1. Read the current thread pointer from `VBA.Err`, then capture the execution
   frame head directly inside `GetVars`. Capturing inside a VBA helper would
   change which frame is at the top.
2. Walk the EXFRAME linked list to the selected caller. Use checked
   `ReadProcessMemory` reads to reach its runtime method, module, execution
   project, and `BASIC_TYPEROOT`.
3. Resolve the method's member ID and function definition, and call
   `EXMGR::GetNamedLocals` for its local-definition handles.
4. Resolve names through `NAMMGR`, type information through `VALUETYPE`, and
   storage through `TYPE_DATA::AddressOfObjectMember`, using that frame's
   `LPFrame` as the storage base.
5. Ask the runtime's value/type formatters for display text. During expansion,
   follow the member definitions of VBA `REC_TYPEINFO` records and use the
   array foundation type, bounds and stride for element rows. Acquire owned
   object references with `VariantCopyInd`.
6. Clear temporary `VALUETYPE` state, release type information and free the
   returned handle array using `ProfMemFree`.

Internal functions are called through `DispCallFunc` with explicit return and
argument types. No executable thunk is needed for this first implementation.
`ParamArray` values must be copied into owned Variants before passing their
addresses to `DispCallFunc`; their original wrappers can be by-reference.

Checked reads and address validation reduce accidental misuse, but undocumented
native calls can still crash a host for an untested frame shape. This remains
experimental. Stack inspection of Immediate window frames, suspended debugger frames,
cross-project calls, protected/compiled projects, Mac, and 32-bit hosts are not
validated. Use a disposable document for further investigation.

## Experimental RTTI discovery

In a disposable Windows x64 Office project, import the class and test modules
listed below. In the Immediate window run `Debug.Print stdRuntimeTests.RuntimeRttiProbe()`
to list candidate RVAs in hex. This works independently of the built-in profiles.
A zero means the path did not resolve. An unsupported PE layout fails the probe.

The project-local `stdRuntime.protProbeRTTI()` returns a collection keyed by
`ERuntimeProc` name. Each row contains the name, candidate RVA and a comparison
RVA (zero by default). Passing `True` loads the verified profile **after**
discovery and requires a built-in profile, even after a successful fallback. `RuntimeRttiTests()` checks both
modes and reports every missing or mismatched entry.

The probe copies four sections of the loaded VBE7 image. It finds an MSVC
type descriptor in `.data`, follows its complete object locator in `.rdata`
and selects a vtable by subobject offset. Two entries are vtables and one
is a virtual method. For the other 58, the probe uses the x64 function
table in `.pdata` to bound each caller in `.text`. It matches bytes around
a direct call or tail jump, decodes the signed relative displacement and
checks the destination prefix. Some paths follow three calls. Multiple
matches must lead to the same destination.

For example, slot 8 of `LOCAL_ITEMDATA` leads to the Locals window code
that calls `GetNamedLocals`. Slot 9 of the primary `CVbeProject` vtable
leads to a wrapper that calls `EbExecuteLine`. The probe reads no PDB,
downloads nothing and never installs or calls its candidates.

On 7.01.1164, all 61 entries matched the existing profile in Word and Excel
16.0 x64. The signatures were derived on that build. Other builds may
change vtable slots, instructions or structure layouts. Even a complete
set of candidates cannot establish ABI compatibility. The diagnostic probe
only reports candidates. Native operations separately resolve and validate
the full table before using it on an unknown build.

## Tests

Import `tests/stdRuntimeTestHelper.cls` and
`tests/stdRuntimeTests.bas` alongside the class. Use **Break on Unhandled Errors**
for the expected-error checks. Run `FormatStrTests` to test interpolation with
supplied snapshots on any build. On a supported build, run `RuntimeTests` to
also check live caller lookup at both stack depths. On 7.01.1164 the result includes

```text
PASS: example, scalars (10 captures), recursion, parameters, empty procedure, class caller, constants, interpolation, expansion, mode, line execution, metadata, error lines, callbacks, inline Try, forward and backward jumps
```

The suite asserts the A1/A2 values, scalar formatting, ByVal/ByRef parameters,
four recursive frame instances, static storage, empty procedures, class locals,
constant values, and snapshots retained after their caller returns. It also
checks nested records, array fields, arrays of records and objects, ByRef
multidimensional arrays, Variant arrays, object identity and lifetime, and
recovery after exceeding the row limit. Scalar coverage includes fixed strings,
Date, Decimal and Error Variants. Line execution tests check the running mode,
distinct private class instances, statement side effects, malformed input,
nested calls and recovery after a missing class. Tests also cover single
evaluation, a check-only assignment, scalar and array results, Excel workbook
and Range references, direct class creation, module enumeration, independent
callback outcomes, and the saved fault line before and after Resume.

To exercise the fallback on a known build, change `stamp = ReadLong(pe + 8)`
to `stamp = 0` in a disposable copy of `EnsureRuntime` before importing.
Run `RuntimeFallbackTests()` in that fresh project. It verifies that profile
comparison fails both before and after the full runtime suite. This simulates
a profile miss on the installed DLL. It cannot test a different DLL layout.

The suite also checks label lookup across `Resume Next`, inactive
branches, numeric and same-line labels, nested inline handlers, restoration of
`On Error GoTo` and `On Error Resume Next`, forward skips, conditional backward loops
and rejected destinations. The separate `TestProjectWrites` check changes project settings
and restores their original values. Run it only in a disposable project
because the project remains marked as modified.

`RuntimeProbe` returns a human-readable two-frame dump. `TestInvalidIndex` is a
separate expected-error test: select **Break on Unhandled Errors** in the VBE
before running it.

## Sources and next work

- [VBAStack](https://github.com/Ariche2/VBAStack) supplied the important discovery
  that `VBA.Err` leads to the EXFRAME list. Its parameter reader is distinct from
  the local-variable metadata path implemented here.
- [Microsoft's symbol server](https://learn.microsoft.com/en-us/windows-hardware/drivers/debugger/microsoft-public-symbols)
  supplied names and signatures matched to the installed DLL. The internal
  offsets and call sequence were checked against local disassembly.
- [Microsoft's Locals window documentation](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/locals-window)
  describes the debugger display semantics used for these rows.
- [REA](https://rea.tools/) was reviewed as an investigation option; it was not
  installed or required for this prototype.

Next work: lossless typed scalar/BSTR snapshots, broader frame
coverage, and testing the fallback against additional VBE7 builds.
Adding support for another build requires repeating native-call and structural
validation; a matching function name alone does not validate the structure layout.
