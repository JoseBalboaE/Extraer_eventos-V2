@echo off

REM Moverse a la carpeta del batch
cd /d "%~dp0"

REM Verificar Python
python --version >nul 2>&1
IF %ERRORLEVEL% NEQ 0 (
    echo Python no esta instalado.
    pause
    exit /b 1
) ELSE (
    echo Python instalado :D
)

REM Verificar libreria 'uv'
python -c "import uv" >nul 2>&1
IF ERRORLEVEL 1 (
    echo La libreria 'uv' NO esta instalada. Instalando...
    python -m pip install uv
)

REM Verificar libreria 'msal'
python -c "import msal" >nul 2>&1
IF ERRORLEVEL 1 (
    echo La libreria 'msal' NO esta instalada. Instalando...
    python -m pip install msal
)

REM Configura tus credenciales antes de probar
IF "%GRAPH_CLIENT_ID%"=="" set GRAPH_CLIENT_ID=7b05a193-9893-4bd4-a441-89ae10c72bd1
IF "%GRAPH_TENANT_ID%"=="" set GRAPH_TENANT_ID=f69d7aa7-e3be-4745-acf1-e2106ead9647
IF "%GRAPH_MAILBOX%"=="" set GRAPH_MAILBOX=prog.intradiaria@coordinador.cl

IF /I "%GRAPH_CLIENT_ID%"=="coloca_client_id_aqui" (
    echo Debes configurar GRAPH_CLIENT_ID con el App ID real.
    pause
    exit /b 1
)
IF /I "%GRAPH_TENANT_ID%"=="coloca_tenant_id_aqui" (
    echo Debes configurar GRAPH_TENANT_ID con el Tenant ID real.
    pause
    exit /b 1
)

echo Ejecutando prueba Graph...
python -m uv run "%~dp0graph_probe.py" --year 2025 --month 11 --top 5
pause
