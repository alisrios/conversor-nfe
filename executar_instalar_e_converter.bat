@echo off
chcp 65001 >nul
setlocal enabledelayedexpansion

:: Obter o diretório onde o script está localizado
cd /d "%~dp0"

echo ============================================================
echo    Conversor de NF-e XML para Excel
echo    Verificando e instalando dependencias...
echo ============================================================
echo.

:: ============================================================
:: VERIFICAR SE O PYTHON ESTÁ INSTALADO
:: ============================================================
echo [1/4] Verificando instalacao do Python...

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
if exist "%LOCALAPPDATA%\Programs\Python\Python310\python.exe" (
    set "PYEXEC=%LOCALAPPDATA%\Programs\Python\Python310\python.exe"
    set PYTHON_FOUND=1
    goto :python_found
)
if exist "C:\Python313\python.exe" (
    set "PYEXEC=C:\Python313\python.exe"
    set PYTHON_FOUND=1
    goto :python_found
)
if exist "C:\Python312\python.exe" (
    set "PYEXEC=C:\Python312\python.exe"
    set PYTHON_FOUND=1
    goto :python_found
)
if exist "C:\Python311\python.exe" (
    set "PYEXEC=C:\Python311\python.exe"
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
    echo Deseja abrir a pagina de download do Python agora? (S/N)
    set /p DOWNLOAD_PYTHON=
    if /i "!DOWNLOAD_PYTHON!"=="S" (
        start https://www.python.org/downloads/
    )
    echo.
    pause
    exit /b 1
)

:python_found
:: Mostrar versão do Python
if %USE_PY_LAUNCHER% equ 1 (
    for /f "tokens=*" %%i in ('py -3 --version 2^>^&1') do set PYTHON_VERSION=%%i
    echo    Python encontrado: !PYTHON_VERSION!
    echo    Executavel: py -3
) else (
    for /f "tokens=*" %%i in ('"!PYEXEC!" --version 2^>^&1') do set PYTHON_VERSION=%%i
    echo    Python encontrado: !PYTHON_VERSION!
    echo    Executavel: !PYEXEC!
)
echo.

:: ============================================================
:: VERIFICAR E ATUALIZAR PIP
:: ============================================================
echo [2/4] Verificando pip...

if %USE_PY_LAUNCHER% equ 1 (
    py -3 -m pip --version >nul 2>&1
) else (
    "!PYEXEC!" -m pip --version >nul 2>&1
)

if %errorlevel% neq 0 (
    echo    pip nao encontrado. Instalando pip...
    if %USE_PY_LAUNCHER% equ 1 (
        py -3 -m ensurepip --default-pip >nul 2>&1
    ) else (
        "!PYEXEC!" -m ensurepip --default-pip >nul 2>&1
    )
    if %errorlevel% neq 0 (
        echo    ERRO: Falha ao instalar pip.
        pause
        exit /b 1
    )
)
echo    pip OK.
echo.

:: Atualizar pip silenciosamente
echo    Atualizando pip...
if %USE_PY_LAUNCHER% equ 1 (
    py -3 -m pip install --upgrade pip --quiet 2>nul
) else (
    "!PYEXEC!" -m pip install --upgrade pip --quiet 2>nul
)
echo.

:: ============================================================
:: INSTALAR DEPENDENCIAS
:: ============================================================
echo [3/4] Verificando e instalando dependencias...
echo.

:: Verificar openpyxl
echo    Verificando openpyxl...
if %USE_PY_LAUNCHER% equ 1 (
    py -3 -c "import openpyxl" >nul 2>&1
) else (
    "!PYEXEC!" -c "import openpyxl" >nul 2>&1
)

if %errorlevel% neq 0 (
    echo    Instalando openpyxl...
    if %USE_PY_LAUNCHER% equ 1 (
        py -3 -m pip install openpyxl --quiet 2>nul
    ) else (
        "!PYEXEC!" -m pip install openpyxl --quiet 2>nul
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
echo    Todas as dependencias estao instaladas!
echo.

:: ============================================================
:: EXECUTAR O SCRIPT PYTHON
:: ============================================================
echo [4/4] Executando conversao de NF-e...
echo ============================================================
echo.

if not exist "converter_nfe_single_sheet.py" (
    echo ERRO: Arquivo converter_nfe_single_sheet.py nao encontrado!
    echo Certifique-se de que o arquivo esta na mesma pasta deste script.
    pause
    exit /b 1
)

if %USE_PY_LAUNCHER% equ 1 (
    py -3 converter_nfe_single_sheet.py
) else (
    "!PYEXEC!" converter_nfe_single_sheet.py
)
set SCRIPT_RESULT=%errorlevel%

echo.
echo ============================================================
if %SCRIPT_RESULT% equ 0 (
    echo    Conversao concluida com sucesso!
    echo    Verifique o arquivo NFe_Import.xlsx
) else (
    echo    Ocorreu um erro durante a execucao.
    echo    Codigo de erro: %SCRIPT_RESULT%
)
echo ============================================================
echo.
pause
