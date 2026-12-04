@echo off
setlocal
cd /d "%~dp0"
if not defined INVOICE2RKD_USER_DIR set "INVOICE2RKD_USER_DIR=%~dp0.local"
set "PYTHONDONTWRITEBYTECODE=1"
set "INVOICE2RKD_PYTHON=python"
if exist ".venv\Scripts\python.exe" set "INVOICE2RKD_PYTHON=.venv\Scripts\python.exe"
"%INVOICE2RKD_PYTHON%" app.py %*
if errorlevel 1 pause
