@echo off
setlocal EnableExtensions DisableDelayedExpansion

cd /d "%~dp0" || exit /b 1
title OIC XMLA COLLECTOR - SETUP
color 0B

set "OIC_ROOT=%CD%"
set "OIC_WT_DIR=%OIC_ROOT%\software\terminal"
set "PYTHON="
set "PYTHON_ARGS="

REM Windows x64 / Standard User installation.
REM No administrator privileges or PowerShell script files.
REM No Execution Policy or System PATH modification.
REM Chrome installation requires a supported user-scope installer.
REM Keep software/, .venv/ and .env excluded from Git.
REM Runtime verification on the target Windows machine is required.

cls
echo.
echo ============================================================
echo                    OIC XMLA COLLECTOR
echo                 ENVIRONMENT SETUP UTILITY
echo ============================================================
echo.
echo  Installation Mode : STANDARD USER
echo  Administrator     : NOT REQUIRED
echo  Project Directory : %OIC_ROOT%
echo.

REM ============================================================
REM 01 - CHECK PROJECT
REM ============================================================

set "STEP=Project verification"

echo [01/09] Checking project files...

if not exist "oic_collector.py" goto :FAILED
if not exist "START_ALL.bat" goto :FAILED
if not exist "oic_all_dim.py" goto :FAILED
if not exist "requirements.txt" goto :FAILED

if not exist ".env.example" goto :FAILED

echo         [OK] Project files found.
echo.

REM ============================================================
REM 02 - CHECK PYTHON
REM ============================================================

set "STEP=Python verification"

echo [02/09] Checking Python environment...

if exist ".venv\Scripts\python.exe" (
    set "PYTHON=%OIC_ROOT%\.venv\Scripts\python.exe"
    goto :PYTHON_READY
)

if exist "venv\Scripts\python.exe" (
    set "PYTHON=%OIC_ROOT%\venv\Scripts\python.exe"
    goto :PYTHON_READY
)

if exist "python.exe" (
    set "PYTHON=%OIC_ROOT%\python.exe"
    goto :CREATE_VENV
)

where py.exe >nul 2>&1

if not errorlevel 1 (
    py -3 -c "import sys; sys.exit(sys.version_info < (3,10))" >nul 2>&1
    if not errorlevel 1 (
        set "PYTHON=py.exe"
        set "PYTHON_ARGS=-3"
        goto :CREATE_VENV
    )
)

where python.exe >nul 2>&1

if not errorlevel 1 (
    set "PYTHON=python.exe"
    goto :CREATE_VENV
)

echo         [ERROR] Python 3 was not found.
echo         Install Python 3.10 or newer before running Setup.
goto :FAILED

:CREATE_VENV

"%PYTHON%" %PYTHON_ARGS% -c "import sys; sys.exit(sys.version_info < (3,10))"

if errorlevel 1 (
    echo         [ERROR] Python 3.10 or newer is required.
    goto :FAILED
)

echo         Creating virtual environment...

"%PYTHON%" %PYTHON_ARGS% -m venv ".venv"

if errorlevel 1 goto :FAILED

set "PYTHON=%OIC_ROOT%\.venv\Scripts\python.exe"
set "PYTHON_ARGS="

:PYTHON_READY

"%PYTHON%" %PYTHON_ARGS% -c "import sys; sys.exit(sys.version_info < (3,10))"

if errorlevel 1 goto :FAILED

"%PYTHON%" %PYTHON_ARGS% --version

echo         [OK] Python environment ready.
echo.

REM ============================================================
REM 03 - GOOGLE CHROME
REM ============================================================

set "STEP=Google Chrome installation"

echo [03/09] Checking Google Chrome...

call :CHECK_CHROME

if not errorlevel 1 (
    echo         [OK] Google Chrome already installed.
    goto :CHROME_READY
)

echo         Google Chrome not found.
echo         Installing in current-user scope...

where winget.exe >nul 2>&1

if errorlevel 1 (
    echo         [ERROR] Winget is unavailable.
    echo         Install Google Chrome manually for the current user.
    goto :FAILED
)

winget install ^
    --id Google.Chrome ^
    --exact ^
    --source winget ^
    --scope user ^
    --silent ^
    --accept-package-agreements ^
    --accept-source-agreements ^
    --disable-interactivity

if errorlevel 1 (
    echo         [ERROR] User-level Chrome installation unavailable.
    echo         Install Chrome manually without administrator rights.
    goto :FAILED
)

call :CHECK_CHROME

if errorlevel 1 goto :FAILED

echo         [OK] Google Chrome installed.

:CHROME_READY

echo.

REM ============================================================
REM 04 - WINDOWS TERMINAL PORTABLE
REM Based on firmeen/portable installation logic.
REM ============================================================

set "STEP=Windows Terminal installation"

echo [04/09] Checking Windows Terminal...

if exist "%OIC_WT_DIR%\wt.exe" (
    if exist "%OIC_WT_DIR%\WindowsTerminal.exe" (
        echo         [OK] Existing portable Windows Terminal found.
        goto :CONFIGURE_PATH
    )
)

powershell.exe -NoLogo -NoProfile -NonInteractive -Command ^
    "$wt = Get-Command wt.exe -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1;" ^
    "if (-not $wt) { exit 1 };" ^
    "if ($wt.Source -like '*\Microsoft\WindowsApps\*') {" ^
    "    if (-not (Get-AppxPackage -Name Microsoft.WindowsTerminal -ErrorAction SilentlyContinue) -and -not (Get-AppxPackage -Name Microsoft.WindowsTerminalPreview -ErrorAction SilentlyContinue)) { exit 1 };" ^
    "};" ^
    "exit 0"

if not errorlevel 1 (
    echo         [OK] Windows Terminal already available.
    goto :PATH_READY
)

echo         Downloading Windows Terminal Portable x64...

powershell.exe -NoLogo -NoProfile -NonInteractive -Command ^
    "$ErrorActionPreference = 'Stop';" ^
    "$ProgressPreference = 'SilentlyContinue';" ^
    "[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12;" ^
    "$target = $env:OIC_WT_DIR;" ^
    "$temp = Join-Path ([IO.Path]::GetTempPath()) ('oic-wt-' + [guid]::NewGuid().ToString('N'));" ^
    "try {" ^
    "    if (Test-Path -LiteralPath $target) { throw 'Existing Windows Terminal directory is incomplete. Preserve its settings and repair it manually.' };" ^
    "    New-Item -ItemType Directory -Path $temp -Force | Out-Null;" ^
    "    Write-Host '        Looking up Microsoft Stable Release...';" ^
    "    $release = Invoke-RestMethod -Uri 'https://api.github.com/repos/microsoft/terminal/releases/latest' -UserAgent 'OIC-Setup';" ^
    "    $asset = $release.assets | Where-Object { $_.name -match '^Microsoft\.WindowsTerminal_[\d.]+_x64\.zip$' } | Select-Object -First 1;" ^
    "    if (-not $asset) { throw 'Windows Terminal x64 ZIP was not found.' };" ^
    "    $zip = Join-Path $temp $asset.name;" ^
    "    $extract = Join-Path $temp 'extract';" ^
    "    Write-Host ('        Downloading ' + $asset.name);" ^
    "    Invoke-WebRequest -Uri $asset.browser_download_url -OutFile $zip -UseBasicParsing;" ^
    "    if (-not (Test-Path -LiteralPath $zip)) { throw 'Download failed.' };" ^
    "    if ($asset.size -and (Get-Item -LiteralPath $zip).Length -ne $asset.size) { throw 'Incomplete ZIP download.' };" ^
    "    if ($asset.digest -like 'sha256:*') {" ^
    "        $hash = (Get-FileHash -LiteralPath $zip -Algorithm SHA256).Hash.ToLowerInvariant();" ^
    "        if ($hash -ne $asset.digest.Substring(7).ToLowerInvariant()) { throw 'ZIP checksum mismatch.' };" ^
    "    };" ^
    "    Write-Host '        Extracting Windows Terminal...';" ^
    "    Expand-Archive -LiteralPath $zip -DestinationPath $extract -Force;" ^
    "    $exe = Get-ChildItem -LiteralPath $extract -Filter 'WindowsTerminal.exe' -File -Recurse | Where-Object { Test-Path -LiteralPath (Join-Path $_.Directory.FullName 'wt.exe') } | Select-Object -First 1;" ^
    "    if (-not $exe) { throw 'Required WindowsTerminal.exe or wt.exe is missing.' };" ^
    "    $source = $exe.Directory.FullName;" ^
    "    New-Item -ItemType File -Path (Join-Path $source '.portable') -Force | Out-Null;" ^
    "    New-Item -ItemType Directory -Path (Split-Path -Parent $target) -Force | Out-Null;" ^
    "    Move-Item -LiteralPath $source -Destination $target;" ^
    "    if (-not (Test-Path -LiteralPath (Join-Path $target 'wt.exe'))) { throw 'Windows Terminal installation incomplete.' };" ^
    "    Write-Host '        [OK] Windows Terminal Portable installed.' -ForegroundColor Green;" ^
    "} catch {" ^
    "    Write-Host ('        [ERROR] ' + $_.Exception.Message) -ForegroundColor Red;" ^
    "    exit 1;" ^
    "} finally {" ^
    "    Remove-Item -LiteralPath $temp -Recurse -Force -ErrorAction SilentlyContinue;" ^
    "};" ^
    "exit 0"

if errorlevel 1 goto :FAILED

REM ============================================================
REM 05 - PERMANENT USER PATH
REM ============================================================

:CONFIGURE_PATH

echo.

set "STEP=Permanent User PATH"

echo [05/09] Configuring Windows Terminal PATH...

powershell.exe -NoLogo -NoProfile -NonInteractive -Command ^
    "$ErrorActionPreference = 'Stop';" ^
    "$target = $env:OIC_WT_DIR;" ^
    "if (-not (Test-Path -LiteralPath (Join-Path $target 'wt.exe'))) { throw 'wt.exe not found.' };" ^
    "if (-not (Test-Path -LiteralPath (Join-Path $target '.portable'))) { New-Item -ItemType File -Path (Join-Path $target '.portable') | Out-Null };" ^
    "$key = [Microsoft.Win32.Registry]::CurrentUser.CreateSubKey('Environment');" ^
    "try {" ^
    "    $path = $key.GetValue('Path', '', [Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames);" ^
    "    $entries = @($path -split ';' | Where-Object { $_.Trim() });" ^
    "    $entries = @($entries | Where-Object { [Environment]::ExpandEnvironmentVariables($_.Trim().Trim([char]34)).TrimEnd([char]92) -ine $target.TrimEnd([char]92) });" ^
    "    $newPath = (@($target) + $entries) -join ';';" ^
    "    $kind = [Microsoft.Win32.RegistryValueKind]::ExpandString;" ^
    "    if ($key.GetValueNames() -contains 'Path') { $kind = $key.GetValueKind('Path') };" ^
    "    $key.SetValue('Path', $newPath, $kind);" ^
    "    $saved = $key.GetValue('Path', '', [Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames);" ^
    "    if ($saved -ne $newPath) { throw 'Permanent User PATH verification failed.' };" ^
    "} finally {" ^
    "    $key.Close();" ^
    "};" ^
    "Write-Host '        [OK] Permanent User PATH configured.' -ForegroundColor Green;"

if errorlevel 1 goto :FAILED

set "PATH=%OIC_WT_DIR%;%PATH%"

REM Notify Explorer and other applications about the updated User PATH.

"%PYTHON%" %PYTHON_ARGS% -c "import ctypes; from ctypes import wintypes; f=ctypes.windll.user32.SendMessageTimeoutW; f.argtypes=[wintypes.HWND,wintypes.UINT,wintypes.WPARAM,wintypes.LPCWSTR,wintypes.UINT,wintypes.UINT,ctypes.POINTER(ctypes.c_size_t)]; f.restype=ctypes.c_ssize_t; result=ctypes.c_size_t(); f(0xffff,0x001A,0,'Environment',2,5000,ctypes.byref(result))"

if errorlevel 1 (
    echo         [WARNING] Reopen Windows Terminal after Setup.
)

echo         [OK] Process PATH configured.
goto :VERIFY_PATH

:PATH_READY

echo.
echo [05/09] Checking existing Windows Terminal PATH...
echo         [OK] Existing PATH retained.

:VERIFY_PATH

set "STEP=Windows Terminal PATH verification"

"%PYTHON%" %PYTHON_ARGS% -c "import shutil,sys; p=shutil.which('wt.exe'); print('        WT:',p or 'NOT FOUND'); sys.exit(0 if p else 1)"

if errorlevel 1 goto :FAILED

where powershell.exe >nul 2>&1

if errorlevel 1 goto :FAILED

echo.

REM ============================================================
REM 06 - PYTHON DEPENDENCIES
REM ============================================================

set "STEP=Python dependency installation"

echo [06/09] Installing Python dependencies...

"%PYTHON%" %PYTHON_ARGS% -m pip --version >nul 2>&1

if errorlevel 1 (
    "%PYTHON%" %PYTHON_ARGS% -m ensurepip --upgrade
    if errorlevel 1 goto :FAILED
)

"%PYTHON%" %PYTHON_ARGS% -m pip install ^
    --disable-pip-version-check ^
    -r "%OIC_ROOT%\requirements.txt"

if errorlevel 1 goto :FAILED

"%PYTHON%" %PYTHON_ARGS% -m pip check

if errorlevel 1 goto :FAILED

echo         [OK] All dependencies installed.
echo.

REM ============================================================
REM 07 - ENVIRONMENT FILE
REM ============================================================

set "STEP=Environment configuration"

echo [07/09] Checking environment file...

if exist ".env" (
    echo         [OK] Existing .env preserved.
    goto :ENV_READY
)

copy /Y ".env.example" ".env" >nul

if errorlevel 1 goto :FAILED

echo         [OK] Environment file created.

:ENV_READY

REM Append missing keys from the template only. Preserve existing values and comments.
"%PYTHON%" %PYTHON_ARGS% -c "from pathlib import Path; from dotenv import dotenv_values; p=Path('.env'); d=dotenv_values(p,encoding='utf-8-sig',interpolate=False); defaults=dotenv_values('.env.example',encoding='utf-8-sig',interpolate=False); missing=[k for k in defaults if k not in d]; payload=('\n# Missing configuration defaults added by SETUP\n'+'\n'.join(k+'='+(defaults[k] or '') for k in missing)+'\n').encode('utf-8') if missing else b''; f=p.open('ab'); f.write(payload); f.close(); print('        [OK] Added missing keys: '+', '.join(missing) if missing else '        [OK] All configuration keys present.')"

if errorlevel 1 goto :FAILED

echo.

REM ============================================================
REM 08 - OIC ACCOUNT
REM ============================================================

set "STEP=OIC account configuration"

echo [08/09] Configuring OIC account...
echo.
echo         STEP 1 - REQUIRED: OIC ACCOUNT
echo         Enter your authorized OIC username and password.
echo.
echo         USER=your_username
echo         PASSWORD=your_password
echo.
echo         If already configured, keep existing values.
echo.
echo         STEP 2 - OPTIONAL: OUTPUT AND DAILY SCHEDULE
echo         Keep defaults unless changes are needed.
echo         Schedule uses Thailand time UTC+7.
echo.
echo         OIC_OUTPUT_DIR=output
echo.
echo         OIC_SCHEDULE_ENABLED=true
echo         OIC_AUTH_START_TIME=08:20
echo         OIC_COLLECTION_START_TIME=08:30
echo         OIC_STOP_TIME=17:30
echo.
echo         Use HH:MM. Auth start must not exceed collection start.
echo         Collection start must be before stop time.
echo         Restart all OIC processes after changing schedule.
echo.
echo         STEP 3 - AUTOMATIC AUTHENTICATION
echo         OIC_BEARER_TOKEN=
echo         OIC_COOKIE=
echo.
echo         Leave existing values unchanged. AUTO AUTH manages them.
echo         Empty values are fine for a new installation.
echo.
echo         Never upload or commit your .env file.
echo.
echo         Save the file with Ctrl+S and close Notepad.
echo.

start "" /wait notepad.exe "%OIC_ROOT%\.env"

if errorlevel 1 goto :FAILED

echo         Press any key after saving your account configuration.
pause >nul

"%PYTHON%" %PYTHON_ARGS% -c "from dotenv import dotenv_values; import sys; d=dotenv_values('.env',encoding='utf-8-sig',interpolate=False); missing=[k for k in ('USER','PASSWORD') if not (d.get(k) or '').strip() or (d.get(k) or '').strip().lower() in ('your_username','your_password')]; print('        Missing or placeholder values: '+', '.join(missing) if missing else '        [OK] OIC account configured.'); sys.exit(bool(missing))"

if errorlevel 1 (
    echo.
    echo         [ERROR] USER or PASSWORD is not configured.
    echo         Rerun Setup after updating .env.
    goto :FAILED
)

echo.

REM ============================================================
REM 09 - FINAL VERIFICATION
REM ============================================================

set "STEP=Final verification"

echo [09/09] Performing final verification...

"%PYTHON%" %PYTHON_ARGS% -c "import textual,rich,openpyxl,curl_cffi,psutil,selenium,dotenv,lxml.etree,xlsxwriter; print('        [OK] Python packages verified.')"

if errorlevel 1 goto :FAILED

"%PYTHON%" %PYTHON_ARGS% -c "import shutil,sys; p=shutil.which('wt.exe'); print('        [OK] WT: '+p if p else '        [ERROR] WT not found'); sys.exit(0 if p else 1)"

if errorlevel 1 goto :FAILED

call :CHECK_CHROME

if errorlevel 1 goto :FAILED

echo         [OK] Google Chrome verified.

if not exist ".env" goto :FAILED

echo         [OK] Environment file verified.

"%PYTHON%" %PYTHON_ARGS% -m pip check

if errorlevel 1 goto :FAILED

REM ============================================================
REM WINDOWS STARTUP - AUTO RESUME
REM ============================================================

set "STEP=Windows Startup shortcut"
echo         Configuring automatic resume after Windows sign-in...

powershell.exe -NoLogo -NoProfile -NonInteractive -Command ^
    "$ErrorActionPreference = 'Stop';" ^
    "$startup = [Environment]::GetFolderPath('Startup');" ^
    "if (-not $startup) { throw 'Current-user Startup folder not found.' };" ^
    "$bat = Join-Path $env:OIC_ROOT 'START_ALL.bat';" ^
    "if (-not (Test-Path -LiteralPath $bat -PathType Leaf)) { throw 'START_ALL.bat not found.' };" ^
    "New-Item -ItemType Directory -Path $startup -Force | Out-Null;" ^
    "$path = Join-Path $startup 'OIC Auto Resume.lnk';" ^
    "$shell = New-Object -ComObject WScript.Shell;" ^
    "$link = $shell.CreateShortcut($path);" ^
    "$link.TargetPath = $env:ComSpec;" ^
    "$link.Arguments = '/d /s /c ' + [char]34 + [char]34 + $bat + [char]34 + ' --resume' + [char]34;" ^
    "$link.WorkingDirectory = $env:OIC_ROOT;" ^
    "$link.Description = 'Resume the latest OIC collection after Windows sign-in';" ^
    "$link.Save();" ^
    "if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { throw 'Startup shortcut was not saved.' };" ^
    "$saved = $shell.CreateShortcut($path);" ^
    "if ($saved.TargetPath -ine $link.TargetPath -or $saved.Arguments -ne $link.Arguments -or $saved.WorkingDirectory -ine $link.WorkingDirectory) { throw 'Startup shortcut verification failed.' };" ^
    "Write-Host ('        [OK] Startup: ' + $path) -ForegroundColor Green;"

if errorlevel 1 goto :FAILED

REM ============================================================
REM SETUP COMPLETED
REM ============================================================

color 0A

echo.
echo ============================================================
echo                  SETUP COMPLETED SUCCESSFULLY
echo ============================================================
echo.
echo  Python Environment : READY
echo  Google Chrome      : READY
echo  Windows Terminal   : READY
echo  PowerShell         : READY
echo  Python Packages    : READY
echo  Environment File   : READY
echo  OIC Account        : CONFIGURED
echo  Windows Startup    : AUTO RESUME ENABLED
echo.
echo  Administrator      : NOT REQUIRED
echo  Execution Policy   : UNCHANGED
echo  System PATH        : UNCHANGED
echo  Existing Data      : PRESERVED
echo.
echo ============================================================
echo.
echo  Installation checks passed.
echo  Actual OIC authentication and worker launching are not tested.
echo  OIC resumes after Windows sign-in. Remove OIC Auto Resume.lnk from shell:startup to disable.
echo.
echo  Close existing Terminal windows before starting collection.
echo.
echo  START_OIC.bat       - Main Collector
echo  START_ALL.bat       - All Collection
echo  START_AUTO_AUTH.bat - Independent Auto Auth
echo.
echo ============================================================
echo.
echo Press any key to exit...
pause >nul

endlocal
exit /b 0

REM ============================================================
REM CHROME DETECTION
REM ============================================================

:CHECK_CHROME

powershell.exe -NoLogo -NoProfile -NonInteractive -Command ^
    "$paths = @(" ^
    "    (Join-Path $env:ProgramFiles 'Google\Chrome\Application\chrome.exe')," ^
    "    (Join-Path ${env:ProgramFiles(x86)} 'Google\Chrome\Application\chrome.exe')," ^
    "    (Join-Path $env:LOCALAPPDATA 'Google\Chrome\Application\chrome.exe')" ^
    ");" ^
    "$keys = @('HKCU:\Software\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe','HKLM:\Software\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe');" ^
    "foreach ($key in $keys) {" ^
    "    if (Test-Path -LiteralPath $key) { $paths += (Get-Item -LiteralPath $key).GetValue('') };" ^
    "};" ^
    "$chrome = $paths | Where-Object { $_ -and (Test-Path -LiteralPath $_ -PathType Leaf) } | Select-Object -First 1;" ^
    "if ($chrome) { exit 0 } else { exit 1 }"

exit /b %ERRORLEVEL%

REM ============================================================
REM ERROR HANDLER
REM ============================================================

:FAILED

color 0C

echo.
echo ============================================================
echo                        SETUP FAILED
echo ============================================================
echo.
echo  Failed Step : %STEP%
echo.
echo  Review the error message above.
echo  Resolve the issue and run SETUP.cmd again.
echo.
echo  Do not bypass organizational security restrictions.
echo.
echo  Existing .env and collection data are preserved.
echo.
echo ============================================================
echo.
echo Press any key to exit...
pause >nul

endlocal
exit /b 1