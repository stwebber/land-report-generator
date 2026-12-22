# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_all, collect_data_files
import os

extra_datas = collect_data_files('rapidocr_onnxruntime')
# customtkinter 需一併打包主題與字型等資料檔（比照出納表單程式）
ctk_datas, ctk_binaries, ctk_hiddenimports = collect_all('customtkinter')

a = Analysis(
    ['app.py'],
    pathex=[],
    binaries=ctk_binaries,
    datas=[
        ('templates', 'templates'),
    ] + ([('cloudflared.exe', '.')] if os.path.exists('cloudflared.exe') else []) + extra_datas + ctk_datas,
    hiddenimports=['rapidocr_onnxruntime', 'flask', 'qrcode', 'PIL'] + ctk_hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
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
    name='地政報表產製系統',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
