@echo off
rem Senha AD - instalador / atualizador (duplo clique)
cd /d "%~dp0"
start "" "%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "%~dp0AD-SenhaMonitor.ps1" -Modo Instalar
exit /b
