@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "PYW="
for %%P in (pyw.exe pythonw.exe) do if not defined PYW (where %%P >nul 2>nul && set "PYW=%%P")
if not defined PYW ( echo Python nao encontrado. Instale em https://www.python.org/downloads/ marcando "Add python.exe to PATH". & pause & exit /b 1 )
echo Isto faz a Central de Robos abrir sozinha (em segundo plano) sempre que voce entrar no Windows.
echo Tambem remove as tarefas antigas "DataCob Diario" e "DataCob Semanal", porque agora
echo quem controla os horarios e a Central (evita execucoes em dobro).
echo.
set /p OK="Confirma? (S/N): "
if /i not "%OK%"=="S" exit /b
for /f "delims=" %%W in ('where %PYW%') do set "PYWFULL=%%W" & goto :achou
:achou
schtasks /Create /F /TN "Central de Robos" /SC ONLOGON /TR "\"%PYWFULL%\" \"%~dp0orquestrador.py\"" >nul && echo [OK] Central configurada para iniciar com o Windows.
schtasks /Delete /F /TN "DataCob Diario"  >nul 2>nul && echo [OK] Tarefa antiga "DataCob Diario" removida.
schtasks /Delete /F /TN "DataCob Semanal" >nul 2>nul && echo [OK] Tarefa antiga "DataCob Semanal" removida.
echo.
echo Abrindo a Central agora...
start "" %PYW% "%~dp0orquestrador.py" --abrir
echo.
echo Para desfazer: schtasks /Delete /TN "Central de Robos"
pause
