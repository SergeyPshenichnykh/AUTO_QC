@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "PY=py -3"
%PY% -c "import sys; sys.exit(sys.version_info < (3,9))" >nul 2>&1 && goto run
set "PY=python"
%PY% -c "import sys; sys.exit(sys.version_info < (3,9))" >nul 2>&1 && goto run
echo Python 3.9+ not found. Install it from https://www.python.org/downloads/
pause
exit /b 1
:run
%PY% auto_qc.py
pause
