@echo off
cd /d "%~dp0"
if not exist monitoreo_abm.pid goto iniciar
set /p PID=<monitoreo_abm.pid
tasklist /FI "PID eq %PID%" | findstr /I "%PID%" >nul
if %errorlevel%==0 (
  echo El monitor del ABM ya esta corriendo.
  timeout /t 3 >nul
  exit /b
)
del monitoreo_abm.pid
:iniciar
pythonw monitorear_abm.py
echo.
echo Monitor del ABM iniciado en segundo plano.
echo Estado: monitoreo_abm.log
echo Para detenerlo: Detener_Monitor_ABM.bat
timeout /t 5 >nul
