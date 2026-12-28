@echo off
setlocal
net session >nul 2>&1
if errorlevel 1 (
  powershell.exe -NoProfile -Command "Start-Process -FilePath '%~f0' -Verb RunAs"
  exit /b
)
powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -File "%~dp0install-internal-sites.ps1" -AllUsers
if errorlevel 1 (
  echo.
  echo Falha na instalacao. Confira os arquivos e tente novamente como Administrador.
  pause
  exit /b 1
)
echo.
echo Instalacao concluida. Feche e reabra o navegador.
pause

