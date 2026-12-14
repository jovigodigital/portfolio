@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "PY="
py --version >nul 2>nul && set "PY=py"
if not defined PY python --version >nul 2>nul && set "PY=python"
echo Exportando o banco carteira.db para Excel (uma aba por tabela)...
%PY% exportar_banco.py
pause
