@echo off
rem Configura a publicacao automatica do Dashboard NPE Vale (planilhas, token e agendamento).
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0publicar-dados.ps1" -Configurar
echo.
pause
