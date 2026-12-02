# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller spec for Gridsmith Studio - one-file offline Windows build.

Build from the project root with the virtual environment:
    .\build_exe.ps1
Output: D:\Gridsmith-Studio\dist\Gridsmith_Studio.exe
"""
import os
from pathlib import Path

from PyInstaller.utils.hooks import collect_all

PROJECT = Path(SPECPATH)

BUILD = PROJECT / "build"
for folder in ("temp", "cache"):
    (BUILD / folder).mkdir(parents=True, exist_ok=True)
RUNTIME_TMP = PROJECT / ".cache" / "runtime"
RUNTIME_TMP.mkdir(parents=True, exist_ok=True)
os.environ.setdefault("TEMP", str(BUILD / "temp"))
os.environ.setdefault("TMP", str(BUILD / "temp"))
os.environ.setdefault("MPLCONFIGDIR", str(BUILD / "cache"))

hidden = [
    "tkinter", "tkinter.ttk", "tkinter.filedialog", "tkinter.messagebox",
    "PIL._tkinter_finder",
    "matplotlib.backends.backend_tkagg",
    "matplotlib.backends._backend_tk",
    "openai",
]
binaries = []
datas = [
    (str(PROJECT / "Nightmare_Audit_Demo.xlsx"), "."),
    (str(PROJECT / "assets" / "gridsmith.ico"), "assets"),
    (str(PROJECT / "assets" / "gridsmith.png"), "assets"),
]

# CustomTkinter ships JSON themes and TkinterDnD ships native tkdnd binaries.
for package in ("customtkinter", "tkinterdnd2"):
    pkg_datas, pkg_binaries, pkg_hidden = collect_all(package)
    datas += pkg_datas
    binaries += pkg_binaries
    hidden += pkg_hidden

a = Analysis(
    ["main.py"],
    pathex=[str(PROJECT)],
    binaries=binaries,
    datas=datas,
    hiddenimports=hidden,
    hookspath=[],
    runtime_hooks=[],
    excludes=["PyQt5", "PySide2", "PySide6", "IPython", "jupyter", "notebook", "pytest", "sphinx"],
    noarchive=False,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    name="Gridsmith_Studio",
    console=False,
    upx=False,
    icon=str(PROJECT / "assets" / "gridsmith.ico"),
    onefile=True,
    runtime_tmpdir=str(RUNTIME_TMP),
)
