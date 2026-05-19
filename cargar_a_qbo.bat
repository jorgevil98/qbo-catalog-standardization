@echo off
setlocal
cd /d "%~dp0"

echo.
echo ============================================================
echo   CARGADOR QBO via API
echo ============================================================
echo.
echo  Opciones:
echo    [1] DRY-RUN (simulacion, NO toca QBO)
echo    [2] Solo inactivar (solo etapa 1, real)
echo    [3] Solo nivel especifico (real, podes elegir nivel)
echo    [4] Solo N cuentas de prueba (real, max 5)
echo    [5] CARGA COMPLETA (real, todo)
echo    [Q] Salir
echo.

set /p OPCION="Elegi una opcion: "

if /i "%OPCION%"=="Q" exit /b 0

if "%OPCION%"=="1" (
    python cargar_a_qbo.py --dry-run --pausar
) else if "%OPCION%"=="2" (
    python cargar_a_qbo.py --solo-inactivar --pausar
) else if "%OPCION%"=="3" (
    set /p NIVEL="Nivel a procesar (1,2,3...): "
    python cargar_a_qbo.py --solo-nivel %NIVEL% --pausar
) else if "%OPCION%"=="4" (
    python cargar_a_qbo.py --max 5 --pausar
) else if "%OPCION%"=="5" (
    echo.
    echo  ATENCION: vas a hacer la carga REAL completa.
    echo.
    set /p CONFIRM="Escribi 'CARGAR' para confirmar: "
    if /i "%CONFIRM%"=="CARGAR" (
        python cargar_a_qbo.py --pausar
    ) else (
        echo Cancelado.
    )
) else (
    echo Opcion invalida.
)

echo.
pause
