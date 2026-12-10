@echo off
title REPORTAR ERROR DE DIGITACION (TICKET) - CUENTAME
cd /d "%~dp0"
echo ====================================================================
echo    ROBOT DE TICKET DE ERRORES DE DIGITACION - CUENTAME ICBF
echo ====================================================================
echo Parametros de ejecucion: %*
node automatizaciones/generar-ticket-errores.js %*
if errorlevel 1 (
    echo.
    echo ====================================================================
    echo    [ERROR] El proceso de ticket termino con errores.
    echo ====================================================================
    pause
) else (
    echo.
    echo ====================================================================
    echo    Ticket de error de digitacion completado con exito.
    echo ====================================================================
    timeout /t 2 /nobreak >nul
    exit /b 0
)
