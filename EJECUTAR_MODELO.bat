@echo off
chcp 65001 >nul
setlocal
title Modelo de Reinversion 2027 - corrida completa
cd /d "%~dp0"

rem Entorno propio del modelo, fuera de OneDrive (uno por equipo)
set "VENV=%LOCALAPPDATA%\ModeloReinversion\venv"
set "PY=%VENV%\Scripts\python.exe"
set PYTHONIOENCODING=utf-8
set MPLBACKEND=Agg

if not exist "%PY%" (
    echo [1/2] Primera vez en este equipo: creando entorno en %VENV% ...
    python -m venv "%VENV%" || goto :error
)
"%PY%" -c "import scipy, sklearn, statsmodels, matplotlib, openpyxl, pandas" 2>nul
if errorlevel 1 (
    echo [2/2] Instalando librerias del modelo ^(solo la primera vez, requiere internet^) ...
    "%PY%" -m pip install --upgrade pip
    "%PY%" -m pip install numpy pandas scipy scikit-learn statsmodels matplotlib openpyxl || goto :error
)

echo.
echo Ejecutando el modelo completo. No cierre esta ventana.
echo.
"%PY%" scripts\ejecutar_todo.py %*
if errorlevel 1 goto :error

echo.
echo ===== LISTO. Revise results\comparacion_corridas\ para ver si algo cambio. =====
start "" "%~dp0results\comparacion_corridas"
pause
exit /b 0

:error
echo.
echo ===== LA CORRIDA SE DETUVO. Revise el ultimo log en la carpeta _logs =====
pause
exit /b 1
