@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "PY="
py --version >nul 2>nul && set "PY=py"
if not defined PY python --version >nul 2>nul && set "PY=python"
if not defined PY ( echo Python nao encontrado. Instale em https://www.python.org/downloads/ marcando "Add python.exe to PATH". & pause & exit /b 1 )
%PY% -m pip install --quiet --disable-pip-version-check openpyxl matplotlib pywin32
%PY% sincronizar.py demo

echo.

echo Abrindo o dashboard de demonstracao...

start "" "saida_demo\dashboard_atual.html"

pause

