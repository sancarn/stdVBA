# stdRuntime (experimental)

`src/stdRuntime.cls` is a single predeclared class that inspects live VBA
execution frames without using VBOM, reading source code, instrumenting callers,
changing debugger mode, or downloading symbols at runtime.

**This is a working, build-specific research prototype, not a portable VBA
reflection API.** It currently accepts only the inspected Windows x64 VBE7
binary described below. Other builds raise an error before internal calls.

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
capture requires the supported VBE build. `FormatStr` also accepts a keyed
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
- Arrays, objects, and UDTs are not expanded or copied. Aggregate values can have
  empty display text. UDT support is not claimed.

## Runtime profile and implementation

Validated on 25 October 2026 in Word 16.0 using the installed 64-bit VBA runtime:

- VBE7 file version: `7.01.1158`.
- PE timestamp: `0x6A1DEE6A`.
- Image size: `0x454000`.
- PE checksum: `0x44870C`.
- PDB GUID: `3EAFF352-547D-4EC0-BEC7-08CC2C68D8AC`; age: `1`.

The version string alone is insufficient. The class checks the PE signature,
timestamp, image size, and checksum. These identify the profile; they are not
a security or integrity guarantee. An Office update can make this prototype
reject the new DLL. Do not remove the check or reuse its internal addresses for
a different DLL.

The installed Excel executable is x64 16.0.20610.20000, but Excel execution has
**not** been validated: automated test imports continued to be rejected by its
VBOM trust check, including in fresh processes. Temporary trust-setting changes
were restored to `AccessVBOM=0`. Word supplied the successful live tests against
the same installed runtime. The class itself never accesses VBOM.

The implementation follows this path:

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
5. Ask the runtime's value/type formatters for display text, clear temporary
   `VALUETYPE` state, and free the returned handle array using `ProfMemFree`.

Internal functions are called through `DispCallFunc` with explicit return and
argument types. No executable thunk is needed for this first implementation.
`ParamArray` values must be copied into owned Variants before passing their
addresses to `DispCallFunc`; their original wrappers can be by-reference.

Checked reads and the build guard reduce accidental misuse, but undocumented
native calls can still crash a host for an untested frame shape. This remains
experimental. Immediate-window evaluation frames, suspended debugger frames,
cross-project calls, protected/compiled projects, Mac, and 32-bit hosts are not
validated. Use a disposable document for further investigation.

## Tests

Import `tests/stdRuntimeTestHelper.cls` and
`tests/stdRuntimeTests.bas` alongside the class. Use **Break on Unhandled Errors**
for the expected-error checks. Run `FormatStrTests` to test interpolation with
supplied snapshots on any build. On the supported build, run `RuntimeTests` to
also check live caller lookup at both stack depths. A successful result reports

```text
PASS: example, scalars (10 captures), recursion, parameters, empty procedure, class caller, constants, interpolation
```

The suite asserts the A1/A2 values, scalar formatting, ByVal/ByRef parameters,
four recursive frame instances, static storage, empty procedures, class locals,
constant values, and snapshots retained after their caller returns. It also
exercises live objects, arrays, fixed strings, Date, Decimal, and Error Variants
without claiming deep aggregate inspection.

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

Next work: lossless typed scalar/BSTR snapshots, Excel validation, broader frame
coverage, and a version-independent resolver or additional verified profiles.
Adding support for another build requires repeating native-call and structural
validation; a matching function name alone does not validate the structure layout.
