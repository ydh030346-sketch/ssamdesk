# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_all

datas = [('C:/Users/USER/GoogleWidget/schedule.py', '.'), ('C:/Users/USER/GoogleWidget/qrmaker_tool.py', '.'), ('C:/Users/USER/GoogleWidget/notion_client.py', '.'), ('C:/Users/USER/GoogleWidget/smart_organizer.py', '.'), ('C:/Users/USER/GoogleWidget/sticky_memo.py', '.'), ('C:/Users/USER/GoogleWidget/classroom_tools.py', '.'), ('C:/Users/USER/GoogleWidget/auto_updater.py', '.'), ('C:/Users/USER/GoogleWidget/ezedu_sync.py', '.'), ('C:/Users/USER/GoogleWidget/doc_toolkit.py', '.'), ('C:/Users/USER/GoogleWidget/cloud_sync.py', '.'), ('C:/Users/USER/GoogleWidget/class_magic.py', '.'), ('C:/Users/USER/GoogleWidget/kakao_ui.html', '.'), ('C:/Users/USER/GoogleWidget/setup_wizard.html', '.'), ('C:/Users/USER/GoogleWidget/icons', 'icons'), ('C:/Users/USER/GoogleWidget/tools', 'tools')]
binaries = []
hiddenimports = ['schedule', 'qrmaker_tool', 'notion_client', 'smart_organizer', 'sticky_memo', 'classroom_tools', 'auto_updater', 'ezedu_sync', 'doc_toolkit', 'cloud_sync', 'class_magic', 'pymupdf', 'onnxruntime', 'tkinter', 'tkinter.ttk', 'PIL._tkinter_finder', 'winrt.windows.media.ocr', 'winrt.windows.globalization', 'winrt.windows.graphics.imaging', 'winrt.windows.storage.streams', 'winrt.windows.foundation', 'winrt.windows.foundation.collections', 'winrt.system', 'winrt._winrt']
tmp_ret = collect_all('webview')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]
tmp_ret = collect_all('clr_loader')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]
tmp_ret = collect_all('pythonnet')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]
tmp_ret = collect_all('pystray')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]
tmp_ret = collect_all('winrt_runtime')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]
tmp_ret = collect_all('qrcode')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]
tmp_ret = collect_all('pymupdf')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]
tmp_ret = collect_all('onnxruntime')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]


a = Analysis(
    ['../google_widget.py'],
    pathex=[],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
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
    [],
    exclude_binaries=True,
    name='SsaemDesk',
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
    icon=['C:/Users/USER/GoogleWidget/build/icon.ico'],
)
coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name='SsaemDesk',
)
