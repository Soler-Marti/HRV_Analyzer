@echo off
chcp 65001 >nul
title Instalar dependencias - Analizador HRV (.qul / WIMU)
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
    echo Descargalo desde https://www.python.org/downloads/
    echo IMPORTANTE: Marca "Add Python to PATH" durante la instalacion.
    echo.
    pause
    exit /b 1
)

set "BASE_DIR=%~dp0"
if "%BASE_DIR:~-1%"=="\" set "BASE_DIR=%BASE_DIR:~0,-1%"

echo ========================================================================
echo   Instalando dependencias para Analizador HRV (.qul / WIMU)
echo ========================================================================
echo.
"%PYTHON_CMD%" -m pip install --upgrade pip
"%PYTHON_CMD%" -m pip install -r "%BASE_DIR%\requirements.txt"
if errorlevel 1 (
    echo.
    echo [ERROR] Hubo un problema instalando las dependencias.
    pause
    exit /b 1
)

echo.
echo ========================================================================
echo   Instalacion completada. Ya puedes abrir ejecutar_analisis_HRV.bat
echo ========================================================================
echo.
pause
