@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Cria duas tarefas no Agendador do Windows para o seu usuario:
echo   - DataCob Diario : segunda a sexta, 07:10
echo   - DataCob Semanal: segunda-feira, 10:00
echo O computador precisa estar ligado nesses horarios.
echo.
echo ATENCAO: se voce usa a Central de Robos (painel), NAO use este arquivo -
echo a Central ja cuida dos horarios e as execucoes ficariam duplicadas.
echo.
set /p OK="Confirma? (S/N): "
if /i not "%OK%"=="S" exit /b
schtasks /Create /F /TN "DataCob Diario"  /SC WEEKLY /D MON,TUE,WED,THU,FRI /ST 07:10 /TR "\"%~dp03_atualizacao_diaria.bat\""
schtasks /Create /F /TN "DataCob Semanal" /SC WEEKLY /D MON /ST 10:00 /TR "\"%~dp04_atualizacao_semanal.bat\""
echo.
echo Pronto. Para remover: schtasks /Delete /TN "DataCob Diario" e schtasks /Delete /TN "DataCob Semanal"
pause
