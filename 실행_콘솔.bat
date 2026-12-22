@echo off
rem Run HWP Converter with a console window - shows error messages.
rem Add --browser to open it in the web browser instead of its own window.
setlocal
cd /d "%~dp0"
set "PY="
if exist "%~dp0python_path.txt" set /p PY=<"%~dp0python_path.txt"
if not defined PY set "PY=python"
"%PY%" "%~dp0start.py" %*
if errorlevel 1 pause
