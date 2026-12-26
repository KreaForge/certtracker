# -*- mode: python ; coding: utf-8 -*-
# Сборка CertTracker. Запускается из build_app.py (через build.bat).
#   по умолчанию     -> один файл CertTracker.exe
#   build.bat folder -> папка dist\CertTracker\ (реже срабатывают антивирусы)
import os

ONEDIR = os.environ.get("CT_ONEDIR") == "1"

a = Analysis(
    ['cert_tracker.py'],
    pathex=[],
    binaries=[],
    datas=[('instruction.html', '.')],
    hiddenimports=['openpyxl', 'ct_core', 'ct_reports', 'ct_mail', 'ct_import', 'ct_update', 'ct_telegram', 'ct_wizard', 'ct_theme'],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['tkinter', 'unittest', 'pydoc', 'lib2to3', 'turtle', 'test', 'PySide2', 'shiboken2'],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

common = dict(
    name='CertTracker',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,                 # UPX-упаковка чаще всего вызывает ложные срабатывания антивирусов
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon='app.ico',
    version='version_info.txt',  # название компании и описание в свойствах файла
)

if ONEDIR:
    exe = EXE(pyz, a.scripts, [], exclude_binaries=True, **common)
    coll = COLLECT(exe, a.binaries, a.datas, strip=False, upx=False, name='CertTracker')
else:
    exe = EXE(pyz, a.scripts, a.binaries, a.datas, [], runtime_tmpdir=None, **common)
