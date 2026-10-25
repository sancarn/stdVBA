"""Import stdRuntime into a disposable Office document and run its live tests.

Requires pywin32 and VBOM trust for the selected host. Does not change settings.
The runtime class does not use VBOM; this development harness only uses it to
import code. Close any test error dialog to let the harness clean up normally.
"""
import argparse
import os
from pathlib import Path
import sys

deps = Path(os.environ.get('STDRUNTIME_DEPS', str(Path(os.environ['TEMP']) / 'stdRuntime-research-python')))
for path in (deps, deps / 'win32', deps / 'win32/lib', deps / 'pywin32_system32'):
    sys.path.insert(0, str(path))
dll_directory = os.add_dll_directory(str(deps / 'pywin32_system32'))
import win32com.client

root = Path(__file__).resolve().parents[2]
parser = argparse.ArgumentParser()
parser.add_argument('--host', choices=['word', 'excel'], default='word')
parser.add_argument('--macro', default='RuntimeTests')
args = parser.parse_args()
app = win32com.client.DispatchEx(args.host.title() + '.Application')
app.DisplayAlerts = 0
document = None
try:
    document = app.Documents.Add() if args.host == 'word' else app.Workbooks.Add()
    for relative in ['src/WIP/stdRuntime.cls', 'tests/stdRuntimeTestHelper.cls', 'tests/stdRuntimeTests.bas']:
        path = root / relative
        data = path.read_bytes()
        if b'\n' in data.replace(b'\r\n', b''):
            raise ValueError(f'{relative} must use CRLF before VBA import')
        document.VBProject.VBComponents.Import(str(path))
    print(f'Imported into {args.host} {app.Version}; running {args.macro}.', flush=True)
    result = app.Run(args.macro)
    print(result, flush=True)
    if isinstance(result, str) and result.startswith(('FAIL', 'ERROR')):
        raise RuntimeError(result)
finally:
    try:
        if document is not None:
            document.Close(0)
    finally:
        app.Quit()
