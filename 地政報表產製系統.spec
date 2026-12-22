# -*- mode: python ; coding: utf-8 -*-
import os
import re
from PyInstaller.utils.hooks import collect_all

# 自動從 version.py 同步版本號與 build 編號到 version_info.txt（不需更動 workflow）
try:
    import version as _v
    _parts = [int(x) for x in _v.APP_VERSION.split('.')]
    _tuple = f"{_parts[0]}, {_parts[1]}, {_parts[2]}, {int(_v.BUILD_NUMBER)}"
    _ver_str = f"{_v.APP_VERSION}.{int(_v.BUILD_NUMBER)}"
    if os.path.isfile('version_info.txt'):
        with open('version_info.txt', 'r', encoding='utf-8') as _f:
            _vi = _f.read()
        _vi = re.sub(r'filevers=\([^)]+\)', f'filevers=({_tuple})', _vi)
        _vi = re.sub(r'prodvers=\([^)]+\)', f'prodvers=({_tuple})', _vi)
        _vi = re.sub(r"StringStruct\('FileVersion',\s*'[^']+'\)", f"StringStruct('FileVersion', '{_ver_str}')", _vi)
        _vi = re.sub(r"StringStruct\('ProductVersion',\s*'[^']+'\)", f"StringStruct('ProductVersion', '{_ver_str}')", _vi)
        with open('version_info.txt', 'w', encoding='utf-8') as _f:
            _f.write(_vi)
except Exception:
    pass

# customtkinter 需一併打包主題與字型等資料檔（比照出納表單程式）
ctk_datas, ctk_binaries, ctk_hiddenimports = collect_all('customtkinter')

a = Analysis(
    ['app.py'],
    pathex=[],
    binaries=ctk_binaries,
    datas=[
        ('templates', 'templates'),
        ('app_icon.ico', '.'),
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
    icon='app_icon.ico',
    version='version_info.txt',
)
