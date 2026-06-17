@echo off
setlocal EnableExtensions EnableDelayedExpansion
cd /d "%~dp0"
title Solo ^& Companhia - BioAS Laudo

echo.
echo ==========================================
echo   Solo ^& Companhia - BioAS Laudo
echo ==========================================
echo.
echo Este iniciador abre a interface desktop do BioAS Laudo.
echo Na primeira execucao, ele cria o ambiente local e instala dependencias.
echo.

set "PYTHON_EXE="
set "PYTHON_FROM_CODEX="
if exist ".venv\Scripts\python.exe" (
    set "PYTHON_EXE=%CD%\.venv\Scripts\python.exe"
    "!PYTHON_EXE!" --version >nul 2>nul
    if errorlevel 1 (
        echo Ambiente .venv existente esta invalido. Recriando...
        rmdir /s /q ".venv"
        set "PYTHON_EXE="
    ) else (
        "!PYTHON_EXE!" -m pip --version >nul 2>nul
        if errorlevel 1 (
            echo Ambiente .venv existente esta sem pip. Recriando...
            rmdir /s /q ".venv"
            set "PYTHON_EXE="
        )
    )
)

if not defined PYTHON_EXE (
    call :FindPython
    if errorlevel 1 goto :NoPython

    if defined PYTHON_FROM_CODEX (
        set "PYTHON_EXE=!PYTHON_CMD!"
        echo Usando Python embutido local do Codex.
    ) else (
        echo Criando ambiente local .venv...
        "!PYTHON_CMD!" -m venv .venv
        if errorlevel 1 goto :VenvError
        set "PYTHON_EXE=%CD%\.venv\Scripts\python.exe"
    )
)

if not defined PYTHON_FROM_CODEX if not exist ".venv\.bioas_deps_ok" (
    echo.
    echo Instalando dependencias do sistema...
    "%PYTHON_EXE%" -m pip install --upgrade pip
    if errorlevel 1 goto :PipError

    "%PYTHON_EXE%" -m pip install -r requirements-desktop.txt
    if errorlevel 1 goto :PipError

    echo ok > ".venv\.bioas_deps_ok"
)

if /I "%BIOAS_DRY_RUN%"=="1" (
    echo.
    echo Modo teste: ambiente pronto.
    exit /b 0
)

echo.
echo Abrindo janela do BioAS Laudo...
echo.
set "PYTHONW_EXE=!PYTHON_EXE:python.exe=pythonw.exe!"
if not exist "!PYTHONW_EXE!" set "PYTHONW_EXE=!PYTHON_EXE!"
start "" "!PYTHONW_EXE!" "%CD%\desktop_app.py"
exit /b 0

:FindPython
where py >nul 2>nul
if not errorlevel 1 (
    set "PYTHON_CMD=py"
    py --version >nul 2>nul
    if not errorlevel 1 exit /b 0
    set "PYTHON_CMD="
)

where python >nul 2>nul
if not errorlevel 1 (
    set "PYTHON_CMD=python"
    python --version >nul 2>nul
    if not errorlevel 1 exit /b 0
    set "PYTHON_CMD="
)

where python3 >nul 2>nul
if not errorlevel 1 (
    set "PYTHON_CMD=python3"
    python3 --version >nul 2>nul
    if not errorlevel 1 exit /b 0
    set "PYTHON_CMD="
)

set "LOCAL_PY=%USERPROFILE%\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe"
if exist "%LOCAL_PY%" (
    set "PYTHON_CMD=%LOCAL_PY%"
    set "PYTHON_FROM_CODEX=1"
    exit /b 0
)

exit /b 1

:NoPython
echo.
echo ERRO: Python nao encontrado.
echo Instale o Python 3.11+ em https://www.python.org/downloads/windows/
echo Marque a opcao "Add python.exe to PATH" durante a instalacao.
pause
exit /b 1

:VenvError
echo.
echo ERRO: nao foi possivel criar o ambiente .venv.
pause
exit /b 1

:PipError
echo.
echo ERRO: nao foi possivel instalar as dependencias.
echo Verifique a internet e tente executar este arquivo novamente.
pause
exit /b 1
