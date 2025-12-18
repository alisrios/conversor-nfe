@echo off
chcp 65001 >nul
setlocal enabledelayedexpansion

:: Obter o diretório onde o script está localizado
cd /d "%~dp0"

echo ============================================================
echo    CONVERSOR NF-e XML PARA EXCEL - INTERFACE WEB
echo    Iniciando servidor web...
echo ============================================================
echo.

:: ============================================================
:: VERIFICAR SE O PYTHON ESTÁ INSTALADO
:: ============================================================
echo [1/3] Verificando instalacao do Python...

set PYEXEC=
set PYTHON_FOUND=0
set USE_PY_LAUNCHER=0

:: Tentar py launcher primeiro (mais confiável no Windows)
where py >nul 2>&1
if %errorlevel% equ 0 (
    py -3 --version >nul 2>&1
    if !errorlevel! equ 0 (
        set USE_PY_LAUNCHER=1
        set PYTHON_FOUND=1
        goto :python_found
    )
)

:: Verificar instalações comuns do Python
if exist "%LOCALAPPDATA%\Programs\Python\Python313\python.exe" (
    set "PYEXEC=%LOCALAPPDATA%\Programs\Python\Python313\python.exe"
    set PYTHON_FOUND=1
    goto :python_found
)
if exist "%LOCALAPPDATA%\Programs\Python\Python312\python.exe" (
    set "PYEXEC=%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
    set PYTHON_FOUND=1
    goto :python_found
)
if exist "%LOCALAPPDATA%\Programs\Python\Python311\python.exe" (
    set "PYEXEC=%LOCALAPPDATA%\Programs\Python\Python311\python.exe"
    set PYTHON_FOUND=1
    goto :python_found
)

:: Python não encontrado
if %PYTHON_FOUND% equ 0 (
    echo.
    echo ============================================================
    echo    PYTHON NAO ENCONTRADO!
    echo ============================================================
    echo.
    echo O Python 3 nao foi encontrado no seu sistema.
    echo.
    echo Para instalar o Python:
    echo   1. Acesse: https://www.python.org/downloads/
    echo   2. Baixe a versao mais recente do Python 3
    echo   3. Durante a instalacao, MARQUE a opcao:
    echo      [x] "Add Python to PATH"
    echo   4. Reinicie o computador apos a instalacao
    echo   5. Execute este script novamente
    echo.
    pause
    exit /b 1
)

:python_found
:: Mostrar versão do Python
if %USE_PY_LAUNCHER% equ 1 (
    for /f "tokens=*" %%i in ('py -3 --version 2^>^&1') do set PYTHON_VERSION=%%i
    echo    Python encontrado: !PYTHON_VERSION!
) else (
    for /f "tokens=*" %%i in ('"!PYEXEC!" --version 2^>^&1') do set PYTHON_VERSION=%%i
    echo    Python encontrado: !PYTHON_VERSION!
)
echo.

:: ============================================================
:: VERIFICAR DEPENDENCIAS
:: ============================================================
echo [2/3] Verificando dependencias...

:: Verificar openpyxl
if %USE_PY_LAUNCHER% equ 1 (
    py -3 -c "import openpyxl" >nul 2>&1
) else (
    "!PYEXEC!" -c "import openpyxl" >nul 2>&1
)

if %errorlevel% neq 0 (
    echo    Instalando openpyxl...
    if %USE_PY_LAUNCHER% equ 1 (
        py -3 -m pip install openpyxl --quiet
    ) else (
        "!PYEXEC!" -m pip install openpyxl --quiet
    )
    if %errorlevel% neq 0 (
        echo    ERRO: Falha ao instalar openpyxl.
        pause
        exit /b 1
    )
    echo    openpyxl instalado com sucesso.
) else (
    echo    openpyxl ja instalado.
)

echo.

:: ============================================================
:: VERIFICAR ARQUIVOS NECESSARIOS
:: ============================================================
echo [3/3] Verificando arquivos necessarios...

set ARQUIVOS_OK=1

if not exist "servidor_web.py" (
    echo    ERRO: servidor_web.py nao encontrado!
    set ARQUIVOS_OK=0
)

if not exist "conversor_nfe_web.html" (
    echo    ERRO: conversor_nfe_web.html nao encontrado!
    set ARQUIVOS_OK=0
)

if not exist "converter_nfe_single_sheet.py" (
    echo    ERRO: converter_nfe_single_sheet.py nao encontrado!
    set ARQUIVOS_OK=0
)

if %ARQUIVOS_OK% equ 0 (
    echo.
    echo    Certifique-se de que todos os arquivos estao no mesmo diretorio.
    pause
    exit /b 1
)

echo    Todos os arquivos necessarios encontrados.
echo.

:: ============================================================
:: INICIAR SERVIDOR WEB
:: ============================================================
echo ============================================================
echo    INICIANDO SERVIDOR WEB...
echo ============================================================
echo.

if %USE_PY_LAUNCHER% equ 1 (
    py -3 servidor_web.py
) else (
    "!PYEXEC!" servidor_web.py
)

echo.
echo ============================================================
echo    Servidor encerrado.
echo ============================================================
pause