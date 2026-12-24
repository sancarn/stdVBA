# VBA6 names in the Windows x64 VBE7 runtime

The 220 declarations were compared with public symbol records from the two
[stdRuntime profiles](stdRuntime.md#runtime-profile-and-implementation).
The same names matched on both builds. The new native paths were exercised in
Word and Excel 16.0 x64 on 7.01.1164. The 7.01.1158 check used symbols only.

| Evidence | Names |
| --- | ---: |
| Exact public symbol | 160 |
| Same function name with C++ decoration | 4 |
| No matching public symbol | 56 |

Only `DllUnregisterServer` from this list was exported by name in the installed
7.01.1164 DLL. It changes registration and was never called. An internal
symbol does not imply that a VBA `Declare` can resolve the function. An
unmatched name may have been renamed, inlined, or removed.

Of the 164 matches, 22 have public wrappers and ten are used internally.
The remaining 132 lack a verified wrapper. See [usage and examples](stdRuntime.md).
The class deliberately keeps project and module handles private. It borrows the
executing project's handle and releases each module reference it acquires.

## What the experiments established

- **Error handling.** `EbGetExceptionInfo` returned a zero pending-exception
  flag inside an active VBA handler. `EbExceptionHandled` clears thread state.
  Neither registers a handler. `EbRaiseException` transfers ownership of an
  exception record and can transfer control through `StdThrow`. Native
  `Catch` consumes a context pointer and saves register and stack state.
  Calling it as the proposed parameterless Function would use an invalid
  signature. The Boolean `Catch` property on a `Try` outcome is pure VBA.
- **Control flow.** The VBA [On Error statement](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/on-error-statement)
  normally needs a label in the same procedure. On 7.01.1164, inline
  `Try` uses the caller's compiled `End With` as a temporary handler.
  `JumpToLine` changes where the current call returns. Both use the caller's
  execution frame directly. See [limits and examples](stdRuntime.md#skipping-a-statement-without-a-label).
- **Project properties.** Three setters from the original list update the
  project description and help metadata. `TipSetProjModified` marks edits.
  Two additional symbols outside the list, `TipGetConstantValues` and
  `TipSetConstantValues`, access conditional compilation arguments.
- **Debugging.** `EbGetCallstackCount` returned 1 even inside nested calls.
  Disassembly shows that it enumerates the debugger list in break mode
  and writes 1 in run mode. `GetCallStack` walks live frames instead.
  In an unnumbered division-by-zero test, `Erl` was 0 and the saved statement
  mapped to the actual failing editor line. The site cleared after `Resume`.
- **Status and version.** `EbGetVersion` writes four 32-bit outputs through
  pointers. It reported `7.1.1164.16`. `TipGetLcid` returned a constant 1033
  on this build. It is unsuitable for detecting the user's regional settings.
  Both status conversion functions mapped `&H800A000B` to error 11.
- **Class activation.** `TipCreateInstance` requires compiled module runtime
  information. A class name, module handle and runtime module pointer are
  different inputs. The wrapper checks the project, module flags and runtime
  links, then requests an owned IUnknown. A separate fixture with no early
  reference to the class ran its initializer and terminator 25 times each
  in both hosts.
- **Module details.** `TipGetModule` and `TipGetModuleOfName` return copied
  rows. Their name, description, flags, modified state and release operations
  account for five internal calls. Class activation also uses
  `TipCompileModule`. The engine's count routine can commit pending editor
  changes. Use an isolated test project.

## Inventory by purpose

Each name appears once below. **Public** means the class provides a typed
wrapper. **Internal** means a wrapper uses the function. **Symbol only**
includes exploratory probes that did not become supported APIs.
**C++ symbol** records a decorated match without a wrapper. **Unmatched**
refers only to these two PDBs. The original argument counts and all-Long
declarations are unsuitable as a binding specification on x64.

## Host and thread lifetime

Startup, shutdown and reset belong to the owning host. Terminating or resetting it can invalidate the currently executing VBA frame.

- **Public** `IsVBAInitialized`
- **Symbol only** `EbInitHost`, `EbCloseProject`, `EbDoIdle`, `EbInitThread`, `EbReset`, `EbSetCommandLine`, `EbTerm`, `EbTermThread`, `EbInitHostPart2`, `EbConfigureUi`, `EbWinIniChange`, `EbRegisterVbaHost`, `DllUnregisterServer`, `EbProjectReset`
- **Unmatched** `EbRegisterFunctions`, `EbRegisterHostExtObj`, `EbResetNormal`, `EbInitHostRn`

## Exception and nonlocal control flow

Use the VBA handler in the failing procedure to record the site before unwinding. A raw exception record belongs to the engine.

- **Public** `TipEberrOfHresult`, `EberrOfScode`
- **Symbol only** `EbExceptionHandled`, `EbGetExceptionInfo`, `EbRaiseException`, `EbRaiseExceptionCode`, `EbShowError`, `StdcbufLink`, `StdReleaseCatch`, `StdThrow`, `EbShowException`, `EbCopyExceptionInfo`, `Catch`, `EbGetErrorInfo`

## Execution and debugger

Stepping and watch operations depend on debugger state. The public mode queries leave that state unchanged.

- **Public** `EbGetVersion`, `EbMode`, `EbExecuteLine`, `EbGetStepMode`
- **Symbol only** `EbFExitBreakMode`, `EbInvokeItem`, `EbGetCallstackCount`, `EbGetCallstackFunction`, `EbGetDebWndCallstackIndex`, `EbGetExecutingProj`, `EbGetExecutingInstance`, `EbSetStepMode`, `EbSetStepToCursor`, `EbIsWatchExprOk`, `EbWatchDlgModSelected`
- **Unmatched** `EbGetCurrentFunction`

## Project and module metadata

Module indices are zero-based. The project modified and compiled flags describe engine state, which can differ from the document's saved state.

- **Public** `TipGetModuleCount`, `TipGetModule`, `TipGetProjName`, `TipIsProjModified`, `TipGetModuleOfName`, `TipIsValidModuleName`, `TipGetLcid`, `TipIsProjCompiled`, `TipIsWizard`, `TipGetReferencingProjCount`
- **Internal** `TipReleaseModule`, `TipGetModuleName`, `EbGetModuleFlags`, `TipIsModuleModified`
- **Symbol only** `TipGetProjOfMod`, `TipProjAddRef`, `TipReleaseProject`, `TipAddRefModule`, `TipGetProjectDest`, `TipCanBaseClassChange`, `TipGetTypeLibOfHProject`, `TipCanBaseClassChange2`, `TipGetOption`
- **Unmatched** `TipGetProjectOfLibId`, `TipGetClassFlags`, `TipCanRefLibChange`, `TipGetInstanceCount`

## Functions and parameters

None of the 14 original function metadata names in this group matched. The live procedure lookup uses the runtime method and type data already needed by GetVars.

- **Unmatched** `TipGetFuncInfo`, `TipReleaseFuncInfo`, `TipGetArgType`, `TipGetFunctionId`, `TipGetLpfnOfFunctionId`, `TipGetArgCount`, `TipGetModOfFunctionId`, `TipGetFunctionIdOfMod`, `TipGetFunctionCount`, `TipGetFunctionName`, `TipGetNames`, `TipGetExepartOffsetOfFunctionId`, `TipIsEventProcEmpty`, `TipGetLinkNameOfFunctionId`

## Descriptions and help

Descriptions and help data have different output types. Getters returning strings pass a BSTR output slot. Setters modify the executing project's metadata.

- **Public** `TipGetHelpFileOfProject`, `TipGetHelpContextOfProject`, `TipGetDocOfProject`
- **Internal** `TipGetDocOfModule`, `TipSetHelpFileOfProject`, `TipSetDocOfProject`, `TipSetHelpContextOfProject`
- **Symbol only** `TipGetDocOfFunction`, `TipGetHelpContextOfFunction`, `TipSetDocOfFunction`, `TipSetDocOfModule`, `TipSetHelpContextOfFunction`, `TipSetHelpContextOfModule`
- **Unmatched** `TipGetHelpContextOfModule`

## Project editing, persistence and compilation

Source edits and project recompilation can invalidate live code. The setters mark the project modified and leave recompilation to the host.

- **Internal** `TipSetProjModified`, `TipCompileModule`
- **Symbol only** `EbDeleteFunc`, `TipCreateStdModule`, `TipSetProjName`, `TipSetProjectDest`, `TipDeleteModule`, `TipSetModuleName`, `EbSetModuleFlags`, `EbInsertFile`, `TipLoadFromText`, `TipSaveToText`, `TipCreateClass`, `TipCreateProject2`, `TipCompileProjectFull`, `TipSetOption`, `TipCreateReloadableModule`, `TipSetProjectDestForReferences`, `TipDemandLoadText`, `TipSaveAsOldFormat`, `TipLoadFromText2`
- **Unmatched** `TipCreateProject`, `TipSetLcid`, `TipSetClassFlags`, `TipCompileProject`, `TipMakeWizard`, `TipSetLicenseInfo`

## References, objects and type libraries

Reference counts are available without handing callers borrowed library or project pointers.

- **Public** `TipCreateInstance`, `TipGetProjRefLibCount`
- **Symbol only** `TipAddDefaultTypeLib`, `TipRegAppObject`, `EbAddAvailEbref`, `TipGetRefLib`, `TipAddRefLib`, `EbMoveEbref`, `TipRemoveRefLib`, `TipValidateReferences`, `TipGetProjRefLib`, `VBACreateExtendedTypeLib`, `TipUnloadInstance`, `TipCreateExtension`, `TipZombieInstances`
- **Unmatched** `TipGuidOfLibId`, `TipGetFilenameOfProjectLibid`, `VBACreateTwiddledTypeLib`, `TipReplaceRefLib`, `TipAdviseVBAInstPart`

## Editor, selection, search and recording

Editor commands require the relevant pane, selection, search or recording session. A symbol match alone gives no guarantee about the affected document.

- **Symbol only** `EbShowFunction`, `EbGetRedoText`, `EbGetUndoText`, `EbSearchDone`, `EbSearchCanReplace`, `EbSearchFind`, `EbSearchReplace`, `EbSearchReplaceAll`, `EbNotifyWindow`, `EbGetStatusOfItems`, `EbHideCode`, `EbShowCode`, `EbRecordEraseUserAction`, `EbRecordLine`, `EbRecordSet`, `EbRecordUserAction`, `EbSearchGetCurState`, `EbStartSearch`, `EbJournalCancel`, `EbGetSelection`, `EbExtShowEventProc`, `EbDrawCodeSample`, `EbShowToolTips`, `EbGetFlagsOfEbitem`, `EbRecordEnd`, `EbGetInsertionPoint`, `EbAskUserForStateLoss`
- **C++ symbol** `EbCreateCVbaExtModule`, `EbCreateCVbaExtEditors`, `EbCreateCVbaExtReferences`
- **Unmatched** `EbObjectBrowserSelChg`, `EbContextHelpMode`, `EbOpenNewLine`, `EbYankCurrentLine`, `EbIsWindowSplit`, `EbExtGetSelection`, `EbExtReplaceSelection`, `EbGetNameOfEbitem`

## Printing, options and localization

Printing needs a print session. Global editor options and localization calls need their own state and ownership checks.

- **Symbol only** `EbEndPrint`, `EbGetNumPages`, `EbPrintPage`, `EbGetOptions`, `EbSetOptions`, `EbGetBstrOfLstClr`, `EbGetBstrOfLcid`, `EbCheckOptions`, `EbSetDatabaseLcid`
- **C++ symbol** `EbGetIntlDllFileName`
- **Unmatched** `EbGetKeyword`

## Interpreter and record operations

Interpreter dispatch and record helpers expect engine-managed state. The zero-argument declarations do not describe a callable VBA interface.

- **Symbol only** `ProcCallEngine`, `DllFunctionCall`, `__vbaRecAssign`, `__vbaRecDestruct`, `MethCallEngine`
- **Unmatched** `CopyRecord`

## Build tools and diagnostics

Several of these names concern executable generation or internal test infrastructure. The Office macro host supplies no verified invocation context for them.

- **Symbol only** `TipFinishExe2`, `TipMakeExe2`, `TipAbortExe`
- **Unmatched** `TipGetCompatibleExe`, `TipSetCompatibleExe`, `TestGetFuncomp`, `TestIsModLoaded`, `TestGetModCompState`, `EbGetCurrentAllocInfo`, `EbMemProfPrintf`, `EbSetMemProfLevel`, `TipSetCompatibleExe2`, `TipGetCompatibleExe2`, `TipVBATestCommands`
