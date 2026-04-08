# -*- mode: python ; coding: utf-8 -*-
from pathlib import Path
import sys
from PyInstaller.utils.hooks import collect_all, collect_submodules

datas = []
binaries = []
hiddenimports = [
    'pypdfium2',
    'pypdfium2_raw',
    'tkinter',
    '_tkinter',
    'pythoncom',
    'pywintypes',
    'win32timezone',
    'win32com',
    'win32com.client',
]
tcl_root = Path(sys.base_prefix) / 'tcl'
dll_root = Path(sys.base_prefix) / 'DLLs'


def collect_directory_files(source_dir, target_root):
    source_path = Path(source_dir)
    collected = []
    for file_path in source_path.rglob('*'):
        if file_path.is_file():
            relative_parent = file_path.parent.relative_to(source_path)
            target_dir = Path(target_root) / relative_parent
            collected.append((str(file_path), str(target_dir).replace('\\', '/')))
    return collected


hiddenimports += collect_submodules('pypdfium2')
hiddenimports += collect_submodules('pypdfium2_raw')
hiddenimports += collect_submodules('tkinter')
hiddenimports += collect_submodules('win32com')
tmp_ret = collect_all('pypdfium2')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]
tmp_ret = collect_all('pypdfium2_raw')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]
tmp_ret = collect_all('win32com')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]
tmp_ret = collect_all('PIL')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]
datas += collect_directory_files(tcl_root / 'tcl8.6', '_tcl_data')
datas += collect_directory_files(tcl_root / 'tk8.6', '_tk_data')
binaries += [
    (str(dll_root / '_tkinter.pyd'), '.'),
    (str(dll_root / 'tcl86t.dll'), '.'),
    (str(dll_root / 'tk86t.dll'), '.'),
]


a = Analysis(
    ['pdf_to_jpg.py'],
    pathex=[],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=['pyinstaller_hooks'],
    hooksconfig={},
    runtime_hooks=['pyinstaller_tkinter_hook.py'],
    excludes=[],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='AFC_SME_TOOL',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=True,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    uac_admin=True,
    icon='logo.Ico.ico',
)
