@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "PY="
py --version >nul 2>nul && set "PY=py"
if not defined PY python --version >nul 2>nul && set "PY=python"
%PY% status.py
echo.
echo Abrindo a pasta de logs...
if exist logs start "" "logs"
pause
