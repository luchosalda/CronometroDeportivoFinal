@echo off
title Sistema de Cronometraje Deportivo
echo ============================================
echo   SISTEMA DE CRONOMETRAJE DEPORTIVO
echo ============================================
echo.
echo Iniciando aplicacion...
echo.

REM Cambiar al directorio donde está el script
cd /d "%~dp0"

REM Verificar si Python está instalado
python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo ERROR: Python no esta instalado o no esta en el PATH.
    echo.
    echo Por favor instale Python desde https://www.python.org/downloads/
    echo Asegurese de marcar "Add Python to PATH" durante la instalacion.
    echo.
    pause
    exit /b 1
)

REM Verificar e instalar dependencias si es necesario
echo Verificando dependencias...
pip show pyserial >nul 2>&1
if %errorlevel% neq 0 (
    echo Instalando pyserial...
    pip install pyserial
)

pip show pandas >nul 2>&1
if %errorlevel% neq 0 (
    echo Instalando pandas...
    pip install pandas
)

echo.
echo Dependencias verificadas. Iniciando aplicacion...
echo.

REM Ejecutar el programa Python
python cronometro.py

REM Si hay error, mostrar mensaje
if %errorlevel% neq 0 (
    echo.
    echo Hubo un error al ejecutar la aplicacion.
    pause
)
