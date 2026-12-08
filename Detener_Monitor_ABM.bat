@echo off
cd /d "%~dp0"
if not exist monitoreo_abm.pid (
  echo No hay monitor del ABM corriendo.
  timeout /t 3 >nul
  exit /b
)
set /p PID=<monitoreo_abm.pid
taskkill /PID %PID% /F >nul 2>&1
if exist monitoreo_abm.pid del monitoreo_abm.pid
echo Monitor del ABM detenido.
timeout /t 3 >nul
