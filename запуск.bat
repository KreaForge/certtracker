@echo off
cd /d "%~dp0"
if exist ".build_env\Scripts\pythonw.exe" (
    start "" ".build_env\Scripts\pythonw.exe" cert_tracker.py
) else (
    start "" pythonw cert_tracker.py
)
