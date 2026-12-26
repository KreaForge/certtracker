@echo off
setlocal EnableExtensions
cd /d "%~dp0"
title Сборка CertTracker
set "CT_ONEDIR=0"
if /i "%~1"=="folder" set "CT_ONEDIR=1"

echo.
echo ==============================================================
echo    АВТОМАТИЧЕСКАЯ СБОРКА ПРОГРАММЫ CertTracker
echo ==============================================================
echo    Ничего вводить не нужно: просто подождите до сообщения
echo    о результате. Первый раз это занимает 5-15 минут, потому что
echo    докачиваются нужные компоненты. Окно не закрывайте.
echo.

rem ---------- Этап 0. Архив распакован? Компьютер 64-битный?
if not exist "cert_tracker.py" goto :no_files
if not exist "build_app.py" goto :no_files
if /i "%PROCESSOR_ARCHITECTURE%"=="x86" if not defined PROCESSOR_ARCHITEW6432 goto :bad_os

rem Снимаем пометку "скачано из интернета" с файлов проекта (иначе Windows может переспрашивать)
powershell -NoProfile -ExecutionPolicy Bypass -Command "Get-ChildItem -LiteralPath '%~dp0' -File | Unblock-File" >nul 2>nul

set "PRIVPY=%LOCALAPPDATA%\CertTrackerPython\python.exe"
set "INSTALLED_NOW=0"

rem ---------- Этап A. Ищем подходящий Python 3.9-3.13 (64 бита)
:find_python
set "PYOK=0"
set "PYCMD="
if exist "%PRIVPY%" set PYCMD="%PRIVPY%"
if defined PYCMD call :probe
if "%PYOK%"=="0" set PYCMD=py -3.12
if "%PYOK%"=="0" call :probe
if "%PYOK%"=="0" set PYCMD=py -3.13
if "%PYOK%"=="0" call :probe
if "%PYOK%"=="0" set PYCMD=py -3.11
if "%PYOK%"=="0" call :probe
if "%PYOK%"=="0" set PYCMD=py -3.10
if "%PYOK%"=="0" call :probe
if "%PYOK%"=="0" set PYCMD=python
if "%PYOK%"=="0" call :probe
if "%PYOK%"=="1" goto :have_python
if "%INSTALLED_NOW%"=="1" goto :python_failed
goto :install_python

:probe
%PYCMD% -c "import sys,struct; sys.exit(0 if (3,9)<=sys.version_info[:2]<=(3,13) and struct.calcsize('P')==8 else 1)" >nul 2>nul
if errorlevel 1 (set "PYOK=0") else (set "PYOK=1")
exit /b 0

rem ---------- Этап B. Основная сборка (всё остальное делает build_app.py)
:have_python
echo [Python] Подходящий Python найден.
%PYCMD% build_app.py
set "RC=%errorlevel%"
if "%RC%"=="0" goto :success
if "%RC%"=="20" if "%INSTALLED_NOW%"=="0" goto :install_python
goto :build_failed

rem ---------- Python не найден: скачиваем и ставим свой (без прав администратора)
:install_python
echo.
echo [Python] Подходящий Python не найден. Скачиваю и устанавливаю
echo          Python 3.12 только для этой программы. Ваши настройки и
echo          другие программы это не затронет. Права администратора не нужны.
set "PYURL=https://www.python.org/ftp/python/3.12.8/python-3.12.8-amd64.exe"
set "PYEXE=%TEMP%\python-3.12.8-amd64.exe"
set "TRY=0"

:download
set /a TRY+=1
if exist "%PYEXE%" del /q "%PYEXE%" >nul 2>nul
echo          Загрузка (около 25 МБ), попытка %TRY% из 3 ...
curl.exe -L --fail --silent --show-error --retry 5 --retry-delay 3 --connect-timeout 30 -o "%PYEXE%" "%PYURL%"
if errorlevel 1 powershell -NoProfile -ExecutionPolicy Bypass -Command "try{[Net.ServicePointManager]::SecurityProtocol=[Net.SecurityProtocolType]::Tls12;(New-Object Net.WebClient).DownloadFile('%PYURL%','%PYEXE%')}catch{}"
set "SZ=0"
if exist "%PYEXE%" for %%F in ("%PYEXE%") do set "SZ=%%~zF"
if %SZ% GEQ 20000000 goto :do_install
if %TRY% LSS 3 goto :download
goto :try_winget

:do_install
echo          Установка Python, подождите 1-2 минуты ...
start /wait "" "%PYEXE%" /quiet InstallAllUsers=0 PrependPath=0 Include_launcher=0 Include_test=0 Include_doc=0 Include_tcltk=0 Shortcuts=0 AssociateFiles=0 TargetDir="%LOCALAPPDATA%\CertTrackerPython"
del /q "%PYEXE%" >nul 2>nul
set "INSTALLED_NOW=1"
goto :find_python

:try_winget
where winget >nul 2>nul
if errorlevel 1 goto :python_failed
echo          Прямая загрузка не удалась, пробую через winget ...
winget install -e --id Python.Python.3.12 --silent --accept-package-agreements --accept-source-agreements
set "PRIVPY=%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
set "INSTALLED_NOW=1"
goto :find_python

rem ---------- Итоги
:success
echo.
if not defined NOPAUSE pause
exit /b 0

:build_failed
echo.
echo    Сборка не удалась (код %RC%). Что делать:
echo    1. Прочитайте сообщение выше - там указана причина.
echo    2. Устраните её и просто запустите build.bat ещё раз:
echo       уже скачанное повторно не загружается.
echo    3. Если непонятно - отправьте файл build_log.txt разработчику.
echo.
if not defined NOPAUSE pause
exit /b %RC%

:python_failed
echo.
echo    Не удалось автоматически установить Python.
echo    Сделайте вручную: откройте https://www.python.org/downloads/
echo    скачайте Python 3.12 для Windows 64-bit, при установке отметьте
echo    галочку  Add python.exe to PATH,  затем запустите build.bat снова.
echo    Если интернет работает через прокси или VPN - включите его и повторите.
echo.
if not defined NOPAUSE pause
exit /b 20

:no_files
echo.
echo    Не найдены файлы проекта рядом с build.bat.
echo    Вы запустили build.bat прямо из архива. Так нельзя.
echo    Сделайте: правый клик по архиву - Извлечь всё - откройте
echo    распакованную папку и запустите build.bat оттуда.
echo.
if not defined NOPAUSE pause
exit /b 10

:bad_os
echo.
echo    Нужна 64-разрядная Windows 10 или 11. На 32-разрядной системе
echo    программа не собирается.
echo.
if not defined NOPAUSE pause
exit /b 10
