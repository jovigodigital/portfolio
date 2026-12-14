@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "PYW="
for %%P in (pyw.exe pythonw.exe) do if not defined PYW (where %%P >nul 2>nul && set "PYW=%%P")
if not defined PYW ( echo Python nao encontrado. Instale em https://www.python.org/downloads/ marcando "Add python.exe to PATH". & pause & exit /b 1 )
echo Abrindo a Central de Robos em segundo plano...
start "" %PYW% "%~dp0orquestrador.py" --abrir
echo O painel abre no navegador: http://localhost:8765
timeout /t 4 >nul
