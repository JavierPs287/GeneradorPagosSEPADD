@echo off
chcp 65001 > nul
setlocal enabledelayedexpansion

REM Obtener el directorio del script
set SCRIPT_DIR=%~dp0
cd /d "%SCRIPT_DIR%"

REM Configurar manejador de interrupción (Ctrl+C)
set CLEANUP_NEEDED=0

REM ================================================================
REM CONFIGURACIÓN - Modificar estos valores según necesidad
REM ================================================================
set ARCHIVO_EXCEL={Archivo recibos}.xlsx
set MES={Mes pago (nombre de la hoja en el Excel)}
set VENV_DIR=.venv_temp
REM ================================================================

echo ================================================================
echo     GENERADOR DE ARCHIVOS SEPA COBROS
echo ================================================================
echo.

REM Verificar si Python está instalado
echo [1/5] Verificando instalación de Python...
python --version >nul 2>&1
if errorlevel 1 (
    echo  ERROR: Python no está instalado o no está en el PATH
    echo.
    echo Por favor, instala Python desde: https://www.python.org/downloads/
    echo Asegúrate de marcar "Add Python to PATH" durante la instalación
    pause
    exit /b 1
)
python --version
echo ✓ Python encontrado
echo.

REM Crear entorno virtual temporal
echo [2/5] Creando entorno virtual temporal...
if exist "%VENV_DIR%" (
    echo Limpiando entorno virtual anterior...
    rmdir /s /q "%VENV_DIR%"
)
python -m venv "%VENV_DIR%"
if errorlevel 1 (
    echo  ERROR: No se pudo crear el entorno virtual
    pause
    exit /b 1
)
set CLEANUP_NEEDED=1
echo ✓ Entorno virtual creado
echo.

REM Activar entorno virtual
echo [3/5] Instalando dependencias...
echo.
call "%VENV_DIR%\Scripts\activate.bat"

REM Instalar dependencias mostrando progreso
"%VENV_DIR%\Scripts\pip.exe" install -r requirements.txt
if errorlevel 1 (
    echo.
    echo  ERROR: No se pudieron instalar las dependencias
    echo Verifica que el archivo requirements.txt existe
    call :CLEANUP
    pause
    exit /b 1
)
echo.
echo ✓ Dependencias instaladas
echo.

REM Ejecutar el script
echo [4/5] Generando archivo SEPA...
echo   Archivo: %ARCHIVO_EXCEL%
echo   Mes: %MES%
echo.
"%VENV_DIR%\Scripts\python.exe" mandatosSepa.py "%ARCHIVO_EXCEL%" "%MES%"
set RESULTADO=%errorlevel%

REM Capturar Ctrl+C
if %RESULTADO% equ 3221225786 (
    echo.
    echo   Proceso cancelado por el usuario
    call :CLEANUP
    pause
    exit /b 130
)

REM Desactivar entorno virtual
call deactivate

REM Limpiar entorno virtual
call :CLEANUP

if %RESULTADO% equ 0 (
    echo ================================================================
    echo  PROCESO COMPLETADO EXITOSAMENTE
    echo ================================================================
) else (
    echo ================================================================
    echo  PROCESO COMPLETADO CON ERRORES
    echo ================================================================
)

echo.
pause
exit /b %RESULTADO%

REM ================================================================
REM FUNCIÓN DE LIMPIEZA
REM ================================================================
:CLEANUP
if %CLEANUP_NEEDED% equ 1 (
    echo.
    echo [5/5] Limpiando entorno temporal...
    if exist "%VENV_DIR%" (
        rmdir /s /q "%VENV_DIR%" >nul 2>&1
        echo ✓ Entorno temporal eliminado
    )
    set CLEANUP_NEEDED=0
)
exit /b 0
