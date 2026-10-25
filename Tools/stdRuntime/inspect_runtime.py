"""Inspect the installed VBE7 binary and its matching public symbols.

Development aid only; not a dependency of stdRuntime.cls.
Requires pefile and capstone. Symbols are cached outside the repository.
"""
import argparse
import ctypes as C
from ctypes import wintypes as W
import json
import os
from pathlib import Path
import re
import sys
import uuid
import urllib.request

deps = Path(os.environ.get('STDRUNTIME_DEPS', str(Path(os.environ['TEMP']) / 'stdRuntime-research-python')))
sys.path.insert(0, str(deps))
import pefile
import capstone

DLL = Path(r'C:\Program Files\Microsoft Office\root\vfs\ProgramFilesCommonX64\Microsoft Shared\VBA\VBA7.1\VBE7.DLL')
CACHE = Path(os.environ.get('STDRUNTIME_CACHE', str(Path(os.environ['TEMP']) / 'stdRuntime-symbols')))


def symbols(pe):
    CACHE.mkdir(exist_ok=True)
    debug = next(d for d in pe.DIRECTORY_ENTRY_DEBUG if d.struct.Type == 2)
    info = debug.entry
    guid = uuid.UUID(bytes_le=pe.get_data(debug.struct.AddressOfRawData + 4, 16))
    name = info.PdbFileName.rstrip(b'\0').decode().split('\\')[-1]
    key = guid.hex.upper() + f'{info.Age:X}'
    pdb = CACHE / (key + '-' + name)
    if not pdb.exists():
        url = f'https://msdl.microsoft.com/download/symbols/{name}/{key}/{name}'
        print('Downloading matching symbols:', url, flush=True)
        urllib.request.urlretrieve(url, pdb)
    output = CACHE / (key + '.json')
    if output.exists():
        return json.loads(output.read_text())
    class SYMBOL_INFO(C.Structure):
        _fields_ = [('SizeOfStruct', W.ULONG), ('TypeIndex', W.ULONG), ('Reserved', C.c_ulonglong * 2), ('Index', W.ULONG), ('Size', W.ULONG), ('ModBase', C.c_ulonglong), ('Flags', W.ULONG), ('Value', C.c_ulonglong), ('Address', C.c_ulonglong), ('Register', W.ULONG), ('Scope', W.ULONG), ('Tag', W.ULONG), ('NameLen', W.ULONG), ('MaxNameLen', W.ULONG), ('Name', C.c_char * 1)]
    dbg = C.WinDLL('dbghelp', use_last_error=True)
    handle = W.HANDLE(12345)
    dbg.SymInitialize.argtypes = [W.HANDLE, C.c_char_p, W.BOOL]
    dbg.SymLoadModuleEx.argtypes = [W.HANDLE, W.HANDLE, C.c_char_p, C.c_char_p, C.c_ulonglong, W.DWORD, C.c_void_p, W.DWORD]
    dbg.SymLoadModuleEx.restype = C.c_ulonglong
    callback_type = C.WINFUNCTYPE(W.BOOL, C.POINTER(SYMBOL_INFO), W.ULONG, C.c_void_p)
    dbg.SymEnumSymbols.argtypes = [W.HANDLE, C.c_ulonglong, C.c_char_p, callback_type, C.c_void_p]
    dbg.SymSetOptions(0x10)  # load lines, keep decorated names
    if not dbg.SymInitialize(handle, None, False):
        raise C.WinError(C.get_last_error())
    base = dbg.SymLoadModuleEx(handle, None, str(pdb).encode(), None, 0x180000000, pe.OPTIONAL_HEADER.SizeOfImage, None, 0)
    if not base:
        raise C.WinError(C.get_last_error())
    found = []
    @callback_type
    def callback(ptr, size, context):
        s = ptr.contents
        name = C.string_at(C.addressof(s) + SYMBOL_INFO.Name.offset, s.NameLen).decode(errors='replace')
        found.append({'name': name, 'rva': s.Address - base, 'size': s.Size})
        return True
    if not dbg.SymEnumSymbols(handle, base, None, callback, None):
        raise C.WinError(C.get_last_error())
    dbg.SymCleanup(handle)
    output.write_text(json.dumps(found))
    return found


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--match', default='(?i)local|exframe|vartbl|varinfo|varname|watch|GetFrame')
    parser.add_argument('--disasm', help='RVA in hexadecimal')
    parser.add_argument('--size', type=lambda s: int(s, 0), default=512)
    args = parser.parse_args()
    pe = pefile.PE(str(DLL))
    syms = symbols(pe)
    if not args.disasm:
        for s in syms:
            if re.search(args.match, s['name']):
                print(f"{s['rva']:08x} {s['size']:5d} {s['name']}")
    else:
        rva = int(args.disasm, 16)
        names = {s['rva']: s['name'] for s in syms}
        cs = capstone.Cs(capstone.CS_ARCH_X86, capstone.CS_MODE_64)
        for i in cs.disasm(pe.get_data(rva, args.size), rva):
            if i.address in names:
                print('\n' + names[i.address])
            comment = ''
            if i.mnemonic in ('call', 'jmp') and i.op_str.startswith('0x'):
                comment = names.get(int(i.op_str, 16), '')
            print(f'{i.address:08x}: {i.mnemonic:8s} {i.op_str:45s} {comment}')


if __name__ == '__main__':
    main()
