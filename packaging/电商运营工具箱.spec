# -*- mode: python ; coding: utf-8 -*-
# PyInstaller 打包配置（在项目根目录执行：pyinstaller packaging/电商运营工具箱.spec）

a = Analysis(
    ['..\\src\\电商运营工具箱.py'],
    pathex=[],
    binaries=[],
    datas=[('..\\assets\\网销订单导入模板.xlsx', '.')],
    hiddenimports=['openpyxl', 'requests'],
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
    name='电商运营工具箱',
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
