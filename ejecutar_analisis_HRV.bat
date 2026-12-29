@echo off
chcp 65001 >nul
title Analizador HRV (.qul / WIMU) - Formato SPRO
set "PYTHONUTF8=1"
set "PYTHONIOENCODING=utf-8"

set "PYTHON_CMD="
if exist "%LOCALAPPDATA%\Python" (
    for /d %%D in ("%LOCALAPPDATA%\Python\pythoncore-*") do (
        if exist "%%D\python.exe" set "PYTHON_CMD=%%D\python.exe"
    )
)
if not defined PYTHON_CMD (
    py --version >nul 2>&1 && set "PYTHON_CMD=py"
)
if not defined PYTHON_CMD (
    python --version >nul 2>&1 && set "PYTHON_CMD=python"
)
if not defined PYTHON_CMD (
    echo [ERROR] No se ha encontrado Python en este ordenador.
    echo Instala Python 3.9+ desde https://www.python.org/downloads/
    echo IMPORTANTE: Marca la casilla "Add Python to PATH" durante la instalacion.
    echo.
    pause
    exit /b 1
)

set "BASE_DIR=%~dp0"
if "%BASE_DIR:~-1%"=="\" set "BASE_DIR=%BASE_DIR:~0,-1%"

set "SCRIPT_PATH="
if exist "%BASE_DIR%\hrv_pipeline.py" (
    set "SCRIPT_PATH=%BASE_DIR%\hrv_pipeline.py"
) else if exist "%BASE_DIR%\scripts_hrv\hrv_pipeline.py" (
    set "SCRIPT_PATH=%BASE_DIR%\scripts_hrv\hrv_pipeline.py"
)
if not defined SCRIPT_PATH (
    echo [ERROR] No se encontro hrv_pipeline.py junto a este lanzador.
    pause
    exit /b 1
)

"%PYTHON_CMD%" -c "import numpy, scipy, openpyxl, matplotlib" >nul 2>&1
if errorlevel 1 (
    echo [AVISO] Faltan librerias de Python necesarias ^(numpy, scipy, openpyxl, matplotlib^).
    if exist "%BASE_DIR%\instalar_dependencias.bat" (
        echo Ejecuta primero instalar_dependencias.bat para instalarlas automaticamente.
    ) else (
        echo Ejecuta: pip install numpy scipy openpyxl matplotlib
    )
    echo.
    pause
    exit /b 1
)

"%PYTHON_CMD%" "%SCRIPT_PATH%" menu
if errorlevel 1 (
    echo.
    echo [ERROR] El script termino con un error.
    pause
)
