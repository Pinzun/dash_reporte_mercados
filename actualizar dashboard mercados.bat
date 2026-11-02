@echo off
:: actualizar_dashboard.bat
:: Dashboard Mercados Electricos - DME
:: Doble clic para actualizar los datos.

title Dashboard Mercados Electricos - DME
color 1F
cls

echo.
echo  ================================================
echo    DASHBOARD MERCADOS ELECTRICOS - DME
echo  ================================================
echo.
echo  Este script ejecuta el pipeline completo:
echo.
echo  [1] DESCARGA    Datos desde PLABACOM y coordinador.cl
echo  [2] EXTRACCION  Archivos relevantes desde los ZIPs
echo  [3] PROCESO     Calculo de tablas para Power BI
echo  [4] REFRESH     Actualizacion automatica del Dashboard
echo  [5] LIMPIEZA    Eliminacion de archivos temporales
echo.
echo  -----------------------------------------------
echo  Ingresa el MES y ANO a procesar:
echo  -----------------------------------------------
echo.

set /p MES=  Mes (1-12): 
set /p ANO=  Ano (ej: 2026): 

echo.
echo  -----------------------------------------------
echo  Se procesara: %ANO%-%MES%
echo.
echo  Presiona ENTER para iniciar o cierra esta
echo  ventana para cancelar.
echo  -----------------------------------------------
echo.
pause > nul

cls
echo.
echo  ================================================
echo    Iniciando pipeline... (%ANO%-%MES%)
echo  ================================================
echo.

cd /d "%~dp0"
python main.py --anio %ANO% --mes %MES%

echo.
if %ERRORLEVEL% == 0 (
    color 2F
    echo  ================================================
    echo    OK - Pipeline completado exitosamente.
    echo.
    echo    El Dashboard en Power BI Service se esta
    echo    actualizando. Puede tardar unos minutos
    echo    en reflejar los nuevos datos.
    echo  ================================================
) else (
    color 4F
    echo  ================================================
    echo    ERROR en el pipeline.
    echo.
    echo    Revisa los mensajes de arriba y contacta
    echo    a Pablo si el problema persiste.
    echo  ================================================
)

echo.
pause
