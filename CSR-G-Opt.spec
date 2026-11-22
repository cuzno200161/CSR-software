# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller spec for CSR-G Opt (Windows .exe and macOS .app)."""

import sys
from pathlib import Path

from PyInstaller.utils.hooks import collect_submodules

block_cipher = None
ROOT = Path(SPECPATH)

oacd_tables = ROOT / "OACD_tables"
datas = [(str(oacd_tables), "OACD_tables")]

hiddenimports = [
    "openpyxl",
    "PIL",
    "sklearn.linear_model",
    "sklearn.utils._cython_blas",
    "scipy.optimize",
    "scipy.sparse.csgraph._validation",
    "matplotlib.backends.backend_tkagg",
]
# Collect sklearn.linear_model modules but skip test packages to keep the bundle lean.
hiddenimports += [
    name
    for name in collect_submodules("sklearn.linear_model")
    if ".tests" not in name
]

is_macos = sys.platform == "darwin"
# Windows: single-file .exe. macOS: onedir folder that we wrap into a .app.
onefile = not is_macos

a = Analysis(
    ["CSR_app.py"],
    pathex=[str(ROOT)],
    binaries=[],
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

if onefile:
    exe = EXE(
        pyz,
        a.scripts,
        a.binaries,
        a.zipfiles,
        a.datas,
        [],
        name="CSR-G-Opt",
        debug=False,
        bootloader_ignore_signals=False,
        strip=False,
        upx=True,
        upx_exclude=[],
        runtime_tmpdir=None,
        console=False,
        disable_windowed_traceback=False,
        argv_emulation=False,
        target_arch=None,
        codesign_identity=None,
        entitlements_file=None,
    )
else:
    exe = EXE(
        pyz,
        a.scripts,
        [],
        exclude_binaries=True,
        name="CSR-G-Opt",
        debug=False,
        bootloader_ignore_signals=False,
        strip=False,
        upx=True,
        console=False,
        disable_windowed_traceback=False,
        argv_emulation=True,
        target_arch=None,
        codesign_identity=None,
        entitlements_file=None,
    )
    coll = COLLECT(
        exe,
        a.binaries,
        a.zipfiles,
        a.datas,
        strip=False,
        upx=True,
        upx_exclude=[],
        name="CSR-G-Opt",
    )
    app = BUNDLE(
        coll,
        name="CSR-G-Opt.app",
        icon=None,
        bundle_identifier="edu.ucla.csr.gopt",
        info_plist={
            "CFBundleName": "CSR-G Opt",
            "CFBundleDisplayName": "CSR-G Opt",
            "CFBundleShortVersionString": "1.0.0",
            "NSHighResolutionCapable": True,
        },
    )
