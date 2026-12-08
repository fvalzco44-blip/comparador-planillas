@echo off
setlocal
cd /d "%~dp0"

echo Actualizando todas las fechas desde ABM_Pedidos.xlsm...
python extraer_todas.py
if errorlevel 1 goto :error

set "FECHA="
if exist "datos\fecha_activa.txt" set /p FECHA=<datos\fecha_activa.txt
if not defined FECHA set "FECHA=2026-11-25"

echo Generando la app con la fecha activa %FECHA%...
python generar_app.py --datos "datos\planillas\%FECHA%.json"
if errorlevel 1 goto :error

echo.
echo Listo. Abri salidas\Planillas_Excel_vs_Odoo.html
echo Para cambiar la fecha que abre por defecto, editá datos\fecha_activa.txt
pause
exit /b 0

:error
echo.
echo Hubo un error. Revisá los mensajes de arriba.
pause
exit /b 1
