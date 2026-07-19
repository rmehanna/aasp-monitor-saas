@echo off
setlocal

echo ============================================================
echo  AASP Monitor - Instalacao de dependencias (Windows)
echo ============================================================
echo.

:: Verificar se Python esta instalado
python --version >nul 2>&1
if errorlevel 1 (
    echo ERRO: Python nao encontrado.
    echo Baixe e instale o Python em: https://www.python.org/downloads/
    echo Marque a opcao "Add Python to PATH" durante a instalacao.
    pause
    exit /b 1
)

echo Python encontrado:
python --version
echo.

:: Definir pasta base
set BASE_DIR=%APPDATA%\AASPMonitor
if not exist "%BASE_DIR%" mkdir "%BASE_DIR%"

:: Copiar arquivos para a pasta base (se ainda nao estiverem la)
set SCRIPT_DIR=%~dp0
if not "%SCRIPT_DIR:~0,-1%"=="%BASE_DIR%" (
    echo Copiando arquivos para %BASE_DIR%...
    copy /Y "%SCRIPT_DIR%aasp_monitor.py" "%BASE_DIR%\" >nul
    copy /Y "%SCRIPT_DIR%gui.py" "%BASE_DIR%\" >nul
    copy /Y "%SCRIPT_DIR%install.bat" "%BASE_DIR%\" >nul
)

:: Criar ambiente virtual
echo Criando ambiente virtual...
python -m venv "%BASE_DIR%\venv"
if errorlevel 1 (
    echo ERRO: Falha ao criar ambiente virtual.
    pause
    exit /b 1
)

:: Instalar dependencias
echo.
echo Instalando dependencias Python...
"%BASE_DIR%\venv\Scripts\python.exe" -m pip install --upgrade pip --quiet
"%BASE_DIR%\venv\Scripts\python.exe" -m pip install playwright python-docx holidays winotify --quiet
if errorlevel 1 (
    echo ERRO: Falha ao instalar dependencias.
    pause
    exit /b 1
)

:: Instalar Chromium para Playwright
echo.
echo Instalando navegador Chromium (pode demorar alguns minutos)...
"%BASE_DIR%\venv\Scripts\python.exe" -m playwright install chromium
if errorlevel 1 (
    echo ERRO: Falha ao instalar Chromium.
    pause
    exit /b 1
)

:: Criar atalho na area de trabalho
echo.
echo Criando atalho na area de trabalho...
set SHORTCUT=%USERPROFILE%\Desktop\AASP Monitor.lnk
set TARGET=%BASE_DIR%\venv\Scripts\pythonw.exe
set ARGS=%BASE_DIR%\gui.py
powershell -Command "$ws = New-Object -ComObject WScript.Shell; $s = $ws.CreateShortcut('%SHORTCUT%'); $s.TargetPath = '%TARGET%'; $s.Arguments = '%ARGS%'; $s.WorkingDirectory = '%BASE_DIR%'; $s.IconLocation = '%TARGET%'; $s.Save()"

echo.
echo ============================================================
echo  Instalacao concluida com sucesso!
echo  Use o atalho "AASP Monitor" na area de trabalho.
echo ============================================================
echo.
pause
