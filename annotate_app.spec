# -*- mode: python ; coding: utf-8 -*-
import os
from pathlib import Path

home = Path.home()
chromium_dir = home / "Library/Caches/ms-playwright"

a = Analysis(
    ['annotate_app.py'],
    pathex=[],
    binaries=[],
    datas=[
        # Bundle chromium browser
        (str(chromium_dir / "chromium-1223"), "ms-playwright/chromium-1223"),
        (str(chromium_dir / "chromium_headless_shell-1223"), "ms-playwright/chromium_headless_shell-1223"),
        (str(chromium_dir / "ffmpeg-1011"), "ms-playwright/ffmpeg-1011"),
    ],
    hiddenimports=['playwright', 'openpyxl', 'requests', 'PIL', 'tkinter'],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['matplotlib', 'numpy', 'pandas', 'scipy', 'PyQt5', 'wx', 'gi'],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=None,
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=None)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.zipfiles,
    a.datas,
    [],
    name='快速标注器',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=None,
)

app = BUNDLE(
    exe,
    name='快速标注器.app',
    icon=None,
    bundle_identifier='com.annotator.quick',
    info_plist={
        'NSHighResolutionCapable': True,
        'LSBackgroundOnly': False,
    },
)
