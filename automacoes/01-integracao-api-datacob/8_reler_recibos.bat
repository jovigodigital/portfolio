@echo off
chcp 65001 >nul
title Reler recibos de um periodo
cd /d "%~dp0"
set "PY="
py --version >nul 2>nul && set "PY=py"
if not defined PY python --version >nul 2>nul && set "PY=python"
echo Relê os recibos de um período (por exemplo, uma semana que falhou) e refaz os relatórios.
echo.
set /p DE="Primeiro dia (AAAA-MM-DD): "
set /p ATE="Último dia   (AAAA-MM-DD): "
%PY% sincronizar.py recibos --de %DE% --ate %ATE%
pause
