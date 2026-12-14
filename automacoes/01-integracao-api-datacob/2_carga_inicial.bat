@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "PY="
py --version >nul 2>nul && set "PY=py"
if not defined PY python --version >nul 2>nul && set "PY=python"
if not defined PY ( echo Python nao encontrado. Instale em https://www.python.org/downloads/ marcando "Add python.exe to PATH". & pause & exit /b 1 )
%PY% -m pip install --quiet --disable-pip-version-check openpyxl matplotlib pywin32
if not exist config.ini ( echo Crie o config.ini a partir do config_exemplo.ini antes. & pause & exit /b 1 )

set /p DESDE="Data inicial da carteira (AAAA-MM-DD, ENTER = a do config.ini): "

if "%DESDE%"=="" ( %PY% sincronizar.py inicial ) else ( %PY% sincronizar.py inicial --desde %DESDE% )

start "" "saida\dashboard_atual.html"

pause

