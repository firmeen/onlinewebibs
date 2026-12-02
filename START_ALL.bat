@echo off
setlocal EnableExtensions
set "PYTHON_ARGS="
set "RESUME_ARG="

REM START_ALL.bat
REM Place this file in the same folder as oic_collector.py

cd /d "%~dp0" || exit /b 1
title OIC ALL COLLECTION

REM --------------------------------------------------
REM Check application
REM --------------------------------------------------

if not exist "oic_collector.py" (
    echo [ERROR] oic_collector.py not found.
    pause
    exit /b 1
)

REM --------------------------------------------------
REM Launch the main UI in maximized PowerShell (never Windows Terminal)
REM --------------------------------------------------

if /I "%~1"=="--resume" set "RESUME_ARG=--resume"
if /I "%~1"=="--inside" if /I "%~2"=="--resume" set "RESUME_ARG=--resume"

if /I not "%~1"=="--inside" (
    where powershell.exe >nul 2>&1
    if errorlevel 1 (
        echo [ERROR] Windows PowerShell is required.
        pause
        exit /b 1
    )
    set "OIC_LAUNCHER=%~f0"
    set "OIC_WORKDIR=%CD%"
    powershell.exe -NoLogo -NoProfile -NonInteractive -Command "$bat = $env:OIC_LAUNCHER.Replace([string][char]39, ([string][char]39 + [char]39)); $script = '& ' + [char]39 + $bat + [char]39 + ' --inside'; if ($env:RESUME_ARG -eq '--resume') { $script += ' --resume' }; $enc = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($script)); Start-Process -FilePath (Join-Path $PSHOME 'powershell.exe') -ArgumentList ('-NoLogo -NoProfile -EncodedCommand ' + $enc) -WorkingDirectory $env:OIC_WORKDIR -WindowStyle Maximized -ErrorAction Stop"
    if errorlevel 1 exit /b 1
    exit /b 0
)

REM --------------------------------------------------
REM Find Python automatically
REM --------------------------------------------------

if exist ".venv\Scripts\python.exe" (
    set "PYTHON=%CD%\.venv\Scripts\python.exe"
    goto :RUN
)

if exist "venv\Scripts\python.exe" (
    set "PYTHON=%CD%\venv\Scripts\python.exe"
    goto :RUN
)

if exist "python.exe" (
    set "PYTHON=%CD%\python.exe"
    goto :RUN
)

where py.exe >nul 2>&1
if not errorlevel 1 (
    py -3 --version >nul 2>&1
    if not errorlevel 1 (
        set "PYTHON=py"
        set "PYTHON_ARGS=-3"
        goto :RUN
    )
)

where python.exe >nul 2>&1
if not errorlevel 1 (
    python --version >nul 2>&1
    if not errorlevel 1 (
        set "PYTHON=python"
        goto :RUN
    )
)

echo [ERROR] Python 3 not found.
echo Install Python 3 or create a .venv in this folder.
pause
exit /b 1

REM --------------------------------------------------
REM Run OIC Terminal UI
REM --------------------------------------------------

:RUN
"%PYTHON%" %PYTHON_ARGS% "oic_collector.py" --collect-all %RESUME_ARG%

set "RESULT=%ERRORLEVEL%"
if not "%RESULT%"=="0" (
    echo.
    echo [ERROR] OIC XMLA Collector exited with an error.
    pause
)

endlocal & exit /b %RESULT%
