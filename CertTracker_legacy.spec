# -*- mode: python ; coding: utf-8 -*-
# Редакция для Windows 7 SP1 / 8 / 8.1 и старых Windows 10: Python 3.8 (32 бита) + PySide2 (Qt 5.15).
# Собирается на GitHub Actions (см. .github/workflows/release.yml), один файл CertTracker.exe,
# который в релизе называется CertTracker_Win7.exe. Работает и в 32-, и в 64-разрядной Windows.
a = Analysis(
    ['cert_tracker.py'],
    pathex=[],
    binaries=[],
    datas=[('instruction.html', '.'), ('app.ico', '.')],
    hiddenimports=['openpyxl', 'certifi', 'ct_core', 'ct_reports', 'ct_mail', 'ct_import', 'ct_update', 'ct_telegram', 'ct_wizard', 'ct_theme'],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['tkinter', 'unittest', 'pydoc', 'lib2to3', 'turtle', 'test', 'PySide6', 'shiboken6'],
    noarchive=False,
)
pyz = PYZ(a.pure, a.zipped_data)

exe = EXE(
    pyz, a.scripts, a.binaries, a.zipfiles, a.datas, [],
    name='CertTracker',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,                 # UPX-упаковка чаще всего вызывает ложные срабатывания антивирусов
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    icon='app.ico',
    version='version_info.txt',
)
