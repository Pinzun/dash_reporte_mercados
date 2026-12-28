@echo off
:: actualizar dashboard mercados.bat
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
echo                  hacia data\raw (solo los archivos necesarios)
echo  [2] PROCESO     Tablas para Power BI en data\final
echo  [3] VALIDACION  Controles V01-V16; si hay ERROR se
echo                  restaura data\final como estaba
echo  [4] LIMPIEZA    Eliminacion de archivos temporales
echo.
echo  Insumo manual: reliquidacion anual de suficiencia
echo  (InformeSUFAA_DEF*.xlsx) en data\raw\psuf, si hay una nueva.
echo.
echo  Al terminar, el refresh de Power BI se hace a mano.
echo.

where python >nul 2>&1
if errorlevel 1 (
    color 4F
    echo  [ERROR] No se encontro Python de Windows en el PATH.
    echo          Instala Python 3.12 desde python.org y vuelve a intentar.
    echo.
    pause
    exit /b 1
)

echo  -----------------------------------------------
echo  Ingresa el MES y ANO a procesar:
echo  -----------------------------------------------
echo.

set "MES="
set "ANO="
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
set "RC=%ERRORLEVEL%"

echo.
if "%RC%"=="0" (
    color 2F
    echo  ================================================
    echo    OK - Pipeline completado exitosamente.
    echo.
    echo    Siguiente paso: abrir reporte_mercados.pbip,
    echo    presionar Actualizar y publicar en Power BI
    echo    Service.
    echo  ================================================
) else (
    color 4F
    echo  ================================================
    echo    ERROR en el pipeline.
    echo.
    echo    Revisa los mensajes [ERROR] de arriba y
    echo    contacta a Pablo si el problema persiste.
    echo    data\final quedo como antes de esta corrida.
    echo    No actualices Power BI con esta corrida.
    echo  ================================================
)

echo.
pause
exit /b %RC%
