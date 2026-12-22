# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_all

# customtkinter 需一併打包主題與字型等資料檔（比照出納表單程式）
ctk_datas, ctk_binaries, ctk_hiddenimports = collect_all('customtkinter')

a = Analysis(
    ['app.py'],
    pathex=[],
    binaries=ctk_binaries,
    datas=[
        ('templates', 'templates'),
    ] + ctk_datas,
    hiddenimports=['PIL'] + ctk_hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        'mobile_ocr_service',
        'rapidocr_onnxruntime',
        'onnxruntime',
        'cv2',
        'numpy',
        'shapely',
        'flask',
        'werkzeug',
        'jinja2',
        'qrcode',
        'matplotlib',
        'scipy',
        'pandas',
        'pytest',
        'unittest',
        'pydoc',
        'doctest',
        'xmlrpc',
        'test',
    ],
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
