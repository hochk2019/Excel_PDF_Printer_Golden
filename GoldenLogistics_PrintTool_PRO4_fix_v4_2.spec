# -*- mode: python ; coding: utf-8 -*-
import os

_datas = [('app_icon_v41_modern.ico', '.')] if os.path.exists('app_icon_v41_modern.ico') else []

_hiddenimports = [
    'pythoncom',
    'pywintypes',
    'win32api',
    'win32com',
    'win32com.client',
    'win32com.client.gencache',
    'win32con',
    'win32event',
    'win32print',
    'winerror',
    'winreg',
]

_excludes = [
    # Dev / test / packaging
    'unittest',
    'pytest',
    'doctest',
    'pdb',
    'pydoc',
    'pydoc_data',
    'test',
    'lib2to3',
    'distutils',
    'setuptools',
    'pkg_resources',
    'pip',
    'wheel',
    'ensurepip',
    'venv',
    'PyInstaller',
    'pyinstaller',
    'altgraph',
    'pefile',
    'win32ctypes',
    # Scientific / optional libraries
    'numpy',
    'PIL',
    'Pillow',
    'matplotlib',
    'scipy',
    'pandas',
    'cryptography',
    'Crypto',
    'Cryptodome',
    # Unused heavy stdlib
    'sqlite3',
    '_sqlite3',
    'ssl',
    '_ssl',
    'email',
    'http',
    'urllib',
    'xmlrpc',
    'ftplib',
    'poplib',
    'imaplib',
    'smtplib',
    'nntplib',
    'telnetlib',
    'socketserver',
    'asyncio',
    'concurrent',
    'multiprocessing',
    'turtle',
    'turtledemo',
    'idlelib',
    'curses',
    'tkinter.test',
    'tkinter.tix',
    'html',
    # Unused heavy pywin32 GUI/server frameworks only (keep all low-level win32* runtime modules)
    'win32ui',
    'win32uiole',
    'pywin',
    'adodbapi',
    'isapi',
]

a = Analysis(
    ['print_excel_first_page_pro4_fix.py'],
    pathex=[],
    binaries=[],
    datas=_datas,
    hiddenimports=_hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=_excludes,
    noarchive=False,
    optimize=2,
)

_drop_data_prefixes = (
    'tzdata/',
    '_tcl_data/tzdata/',
    '_tk_data/demos/',
    '_tk_data/images/',
    '_tcl_data/msgs/',
    '_tk_data/msgs/',
)
a.datas = [
    entry for entry in a.datas
    if not entry[0].replace('\\', '/').lower().startswith(_drop_data_prefixes)
]

a.binaries = [
    entry for entry in a.binaries
    if not os.path.basename(entry[0]).lower().startswith(('sqlite3', 'libssl'))
]

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='Excel & PDF Print V4.2 - Golden Logistics',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    icon=os.path.abspath('app_icon_v41_modern.ico') if os.path.exists('app_icon_v41_modern.ico') else None,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
