@echo off
:: crear_ruta_dashboard.bat
:: Crea C:\DashboardMercados como acceso (junction) a ESTA carpeta
:: (dash_reporte_mercados en el OneDrive de quien lo ejecuta).
:: Power BI lee siempre C:\DashboardMercados\data\final (parametro RutaDatos),
:: asi el mismo archivo funciona en cualquier PC.
::
:: Ejecutar UNA vez por PC (doble clic). No requiere administrador.
:: Si la carpeta de OneDrive cambia de lugar, volver a ejecutarlo.

title Ruta comun del Dashboard de Mercados
set "DESTINO=C:\DashboardMercados"
set "ORIGEN=%~dp0"
if "%ORIGEN:~-1%"=="\" set "ORIGEN=%ORIGEN:~0,-1%"
for %%I in ("%DESTINO%") do set "PADRE=%%~dpI" & set "NOMBRE=%%~nxI"

echo.
echo  Destino : %DESTINO%
echo  Apunta a: %ORIGEN%
echo.

if exist "%DESTINO%" (
    dir /AL /B "%PADRE%" | findstr /I /X /C:"%NOMBRE%" >nul
    if errorlevel 1 (
        echo  [ERROR] %DESTINO% ya existe y es una carpeta normal, no un acceso.
        echo          Renombrala o borrala y vuelve a ejecutar este archivo.
        echo.
        if not defined DASH_NO_PAUSA pause
        exit /b 1
    )
    rem Es un acceso anterior: se reemplaza (rmdir no borra el contenido de OneDrive)
    rmdir "%DESTINO%"
)

mklink /J "%DESTINO%" "%ORIGEN%" >nul
if errorlevel 1 (
    echo  [ERROR] No se pudo crear el acceso.
    if not defined DASH_NO_PAUSA pause
    exit /b 1
)

if exist "%DESTINO%\data\final\cmg\" (
    echo  [OK] Listo. Power BI encontrara los datos en %DESTINO%\data\final
) else (
    echo  [AVISO] Acceso creado, pero aun no existe data\final\cmg.
    echo          Ejecuta primero "actualizar dashboard mercados.bat".
)
echo.
if not defined DASH_NO_PAUSA pause
exit /b 0
