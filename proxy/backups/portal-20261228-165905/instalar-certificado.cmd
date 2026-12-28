@echo off
setlocal
powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -File "%~dp0install-caddy-root.ps1"
if errorlevel 1 (
  echo.
  echo Falha na instalacao. Confira se o .cer e este instalador estao na mesma pasta.
  pause
  exit /b 1
)
echo.
echo Concluido. Feche e reabra o Chrome ou Edge.
pause
