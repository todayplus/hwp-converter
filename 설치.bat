@echo off
setlocal EnableExtensions
cd /d "%~dp0"
title HWP DOC Converter Setup

set "PY="
rem 1) Python launcher (py)
where py >nul 2>nul
if not errorlevel 1 for /f "usebackq delims=" %%i in (`py -3 -c "import sys;print(sys.executable)" 2^>nul`) do set "PY=%%i"
rem 2) python on PATH (the Microsoft Store stub prints nothing)
if not defined PY for /f "usebackq delims=" %%i in (`python -c "import sys;print(sys.executable)" 2^>nul`) do set "PY=%%i"
rem 3) Anaconda / Miniconda default folders
if not defined PY for %%d in ("%USERPROFILE%\anaconda3" "%USERPROFILE%\miniconda3" "%LOCALAPPDATA%\anaconda3" "%LOCALAPPDATA%\miniconda3" "%ProgramData%\anaconda3" "%ProgramData%\miniconda3") do if not defined PY if exist "%%~d\python.exe" set "PY=%%~d\python.exe"
if not defined PY goto nopython

"%PY%" "%~dp0setup_helper.py"
echo.
pause
exit /b 0

:nopython
echo.
echo  [!] Python was not found on this PC.
echo      Install Python 3 from https://www.python.org/downloads/
echo      and check "Add python.exe to PATH", then run this file again.
echo.
pause
exit /b 1
