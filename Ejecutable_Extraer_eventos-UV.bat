@echo off

REM Moverse a la carpeta del batch
cd /d "%~dp0"

REM Verificar si Python está instalado
python --version >nul 2>&1
IF %ERRORLEVEL% NEQ 0 (
    echo Python no está instalado en este sistema.
	echo Favor instalar python :c
	pause
    exit /b 1
) ELSE (
	echo Python instalado :D
)

REM Verificar si la librería 'uv' está instalada
python -c "import uv" >nul 2>&1
IF ERRORLEVEL 1 (
    echo La libreria 'uv' NO esta instalada.
	echo Instalando...
    python -m pip install uv
	echo La libreria 'uv' se instalo correctamente :D
) ELSE (
    echo La libreria 'uv' esta instalada :D
)

REM Comienzo del programa.

echo.
echo preparando entorno...
echo.

python -m uv run "%~dp0Extraer_eventos.py"
pause
