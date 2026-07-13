# -*- mode: python ; coding: utf-8 -*-

block_cipher = None

a = Analysis(
    ['main.py'],
    pathex=[],
    binaries=[],
    datas=[
        ('email_list.xlsx', '.'),
    ],
    hiddenimports=[
        'pandas',
        'openpyxl',
        'xlwings',
        'PIL',
        'PIL.ImageGrab',
        'numpy',
        'get_odds_and_ends',
        'get_data_etl',
        'get_data_from_excel',
        'get_send_mail_test_test',
        'get_send_mail_test',
        'get_send_mail',
        'screenshot_1',
        'screenshot_2',
        'screenshot_3',
        'screenshot_4',
        'screenshot_5',
        'screenshot_6',
        'screenshot_7',
        'list_etl',
        'sheet_row_utils',
        'screenshot_utils',
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        'PyQt5',
        'PyQt6',
        'PySide2',
        'PySide6',
        'matplotlib',
        'IPython',
        'jupyter',
        'notebook',
        'sphinx',
        'pytest',
    ],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='自动化报表',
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
)

coll = COLLECT(
    exe,
    a.binaries,
    a.zipfiles,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name='自动化报表',
)
