# -*- mode: python ; coding: utf-8 -*-

from pathlib import Path
import sys

ROOT = Path(SPECPATH)
ICON = ROOT / "assets" / "hwp_to_pdf_final.ico"
PYTHON_ROOT = Path(sys.base_prefix)
PYTHON_DLLS = PYTHON_ROOT / "DLLs"


SECURITY_DLL_X86 = ROOT / "vendor" / "x86" / "FilePathCheckerModule.dll"
SECURITY_DLL_X64 = ROOT / "vendor" / "x64" / "FilePathCheckerModule.dll"
SECURITY_DLL_DATAS = []
if SECURITY_DLL_X86.exists():
    SECURITY_DLL_DATAS.append((str(SECURITY_DLL_X86), "vendor/x86"))
if SECURITY_DLL_X64.exists():
    SECURITY_DLL_DATAS.append((str(SECURITY_DLL_X64), "vendor/x64"))

RHWP_BINARY = ROOT / "vendor" / "rhwp" / "rhwp.exe"
RHWP_BINARIES = [(str(RHWP_BINARY), "vendor/rhwp")] if RHWP_BINARY.exists() else []


a_gui = Analysis(
    ["src/hwp2pdf/__main__.py"],
    pathex=[str(ROOT / "src")],
    binaries=[
        (str(PYTHON_DLLS / "_tkinter.pyd"), "."),
        (str(PYTHON_DLLS / "tcl86t.dll"), "."),
        (str(PYTHON_DLLS / "tk86t.dll"), "."),
        *RHWP_BINARIES,
    ],
    datas=[
        (str(PYTHON_ROOT / "Lib" / "tkinter"), "tkinter"),
        (str(PYTHON_ROOT / "tcl" / "tcl8.6"), "_tcl_data"),
        (str(PYTHON_ROOT / "tcl" / "tk8.6"), "_tk_data"),
        *SECURITY_DLL_DATAS,
    ],
    hiddenimports=[
        "certifi",
        "_tkinter", "pythoncom", "pywintypes",
        "win32com", "win32com.client",
        "win32gui", "win32con", "win32process",
        "hwp2pdf.backends.remote_http",
        "hwp2pdf.serve",
        "hwp2pdf.server.http_server",
        "hwp2pdf.server.jobs",
    ],
    hookspath=[str(ROOT)],
    hooksconfig={},
    runtime_hooks=[str(ROOT / "scripts" / "pyi_rth_tkinter_paths.py")],
    excludes=[],
    noarchive=False,
    optimize=0,
)
pyz_gui = PYZ(a_gui.pure)

gui_exe = EXE(
    pyz_gui,
    a_gui.scripts,
    a_gui.binaries,
    a_gui.datas,
    [],
    exclude_binaries=False,
    name="hwp2pdf",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=str(ICON) if ICON.exists() else None,
)

a_cli = Analysis(
    ["src/hwp2pdf/cli.py"],
    pathex=[str(ROOT / "src")],
    binaries=RHWP_BINARIES,
    datas=SECURITY_DLL_DATAS,
    hiddenimports=[
        "certifi",
        "pythoncom", "pywintypes",
        "win32com", "win32com.client",
        "win32gui", "win32con", "win32process",
        "hwp2pdf.backends.remote_http",
        "hwp2pdf.mcp_server",
        "hwp2pdf.serve",
        "hwp2pdf.server.http_server",
        "hwp2pdf.server.jobs",
    ],
    hookspath=[str(ROOT)],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
    optimize=0,
)
pyz_cli = PYZ(a_cli.pure)

cli_exe = EXE(
    pyz_cli,
    a_cli.scripts,
    a_cli.binaries,
    a_cli.datas,
    [],
    exclude_binaries=False,
    name="hwp2pdf-cli",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=True,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)

# The conversion server runs unattended for hours in a logged-in desktop
# session. A console build shows a window on that desktop, and closing it kills
# the server (STATUS_CONTROL_C_EXIT) with no other symptom than the client
# failing to connect later -- so it is built windowless and logs to a file.
a_serve = Analysis(
    ["src/hwp2pdf/serve.py"],
    pathex=[str(ROOT / "src")],
    binaries=[],
    datas=SECURITY_DLL_DATAS,
    hiddenimports=[
        "certifi",
        "pythoncom", "pywintypes",
        "win32com", "win32com.client",
        "win32gui", "win32con", "win32process",
        "hwp2pdf.server.http_server",
        "hwp2pdf.server.jobs",
    ],
    hookspath=[str(ROOT)],
    hooksconfig={},
    runtime_hooks=[],
    excludes=["tkinter", "tkinterdnd2"],
    noarchive=False,
    optimize=0,
)
pyz_serve = PYZ(a_serve.pure)

serve_exe = EXE(
    pyz_serve,
    a_serve.scripts,
    a_serve.binaries,
    a_serve.datas,
    [],
    exclude_binaries=False,
    name="hwp2pdf-serve",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=str(ICON) if ICON.exists() else None,
)
