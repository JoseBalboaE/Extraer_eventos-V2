@echo off
chcp 65001 > nul
echo ===== Extraer eventos =====

REM Comprobar si existe el entorno virtual
if exist ".venv\" (
    echo Entorno virtual detectado.
    call .venv\Scripts\activate.bat
) else (
    echo Creando nuevo entorno virtual...
    python -m venv .venv
    if %ERRORLEVEL% neq 0 (
        echo Error al crear el entorno virtual.
        pause
        exit /b 
    )
    call .venv\Scripts\activate.bat
    echo Instalando dependencias.
    pip install -r requirements.txt
)

REM Ejecutar la aplicación principal
echo.
python -m Extraer_eventos

echo.
pause
deactivate
exit /b 