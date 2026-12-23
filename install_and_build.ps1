#Requires -Version 5.1
$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$RootDir = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $RootDir

Write-Host "============================================================" -ForegroundColor Cyan
Write-Host "  QAFrame v3.0 - Автосборка и обновление ПО" -ForegroundColor Cyan
Write-Host "============================================================" -ForegroundColor Cyan
Write-Host ""

function Refresh-Path {
    $machinePath = [System.Environment]::GetEnvironmentVariable("Path", "Machine")
    $userPath = [System.Environment]::GetEnvironmentVariable("Path", "User")
    $env:Path = "$machinePath;$userPath"
}

function Remove-OldVersions {
    Write-Host "Удаление предыдущих версий ПО (с сохранением session.json)..." -ForegroundColor Yellow

    # Stop running old/current instances
    foreach ($procName in @("DecisionTableQA", "QATestDesignStudio", "QAFrame")) {
        Get-Process -Name $procName -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
    }

    # Backup session.json if it exists
    $SessionFile = Join-Path $env:LOCALAPPDATA "QATestDesignStudio\session.json"
    $SessionBackup = $null
    if (Test-Path $SessionFile) {
        $SessionBackup = Join-Path $env:TEMP "qa_studio_session_backup.json"
        Copy-Item -Force $SessionFile $SessionBackup
    }

    # Run silent Inno Setup uninstallers for v1 and previous v2
    $appIds = @(
        "{7E8C9F2A-3D4B-4E91-9A2F-81B64D19E3C1}_is1",
        "{9A3E5F1B-72D4-4C80-B912-6E4F82A1C7D5}_is1"
    )
    foreach ($id in $appIds) {
        foreach ($hive in @("HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\$id", "HKLM:\Software\Microsoft\Windows\CurrentVersion\Uninstall\$id")) {
            if (Test-Path $hive) {
                $uninst = (Get-ItemProperty $hive -ErrorAction SilentlyContinue).UninstallString
                if ($uninst) {
                    $exe = $uninst.Trim('"')
                    if (Test-Path $exe) {
                        Start-Process -FilePath $exe -ArgumentList "/VERYSILENT /NORESTART /SUPPRESSMSGBOXES" -Wait
                    }
                }
            }
        }
    }

    # Remove leftover v1 folder and shortcuts
    $OldV1Dir = Join-Path $env:LOCALAPPDATA "DecisionTableQA"
    if (Test-Path $OldV1Dir) { Remove-Item -Recurse -Force $OldV1Dir -ErrorAction SilentlyContinue }

    $Desktop = [Environment]::GetFolderPath("Desktop")
    $StartPrograms = [Environment]::GetFolderPath("Programs")
    foreach ($lnk in @("QA Decision Table Studio.lnk", "QA Test Design Studio.lnk")) {
        $p = Join-Path $Desktop $lnk
        if (Test-Path $p) { Remove-Item -Force $p -ErrorAction SilentlyContinue }
    }
    $OldMenu = Join-Path $StartPrograms "QA Decision Table Studio"
    if (Test-Path $OldMenu) { Remove-Item -Recurse -Force $OldMenu -ErrorAction SilentlyContinue }

    # Clean old program files in v2 install folder
    $InstallDir = Join-Path $env:LOCALAPPDATA "QAFrame"
    if (Test-Path $InstallDir) {
        Get-ChildItem $InstallDir -Exclude "session.json" | Remove-Item -Recurse -Force -ErrorAction SilentlyContinue
    }

    # Restore session.json backup
    if ($SessionBackup -and (Test-Path $SessionBackup)) {
        New-Item -ItemType Directory -Force -Path $InstallDir | Out-Null
        Copy-Item -Force $SessionBackup $SessionFile
        Remove-Item -Force $SessionBackup -ErrorAction SilentlyContinue
    }
}

function Find-Python {
    $cmd = Get-Command python -ErrorAction SilentlyContinue
    if ($cmd -and $cmd.Source -notlike "*WindowsApps*") { return $cmd.Source }
    $pyCmd = Get-Command py -ErrorAction SilentlyContinue
    if ($pyCmd) {
        try {
            $exe = & py -3 -c "import sys; print(sys.executable)" 2>$null
            if ($exe -and (Test-Path $exe)) { return $exe.Trim() }
        } catch {}
    }
    $candidates = @(
        "$env:LOCALAPPDATA\Programs\Python\Python313\python.exe",
        "$env:LOCALAPPDATA\Programs\Python\Python312\python.exe",
        "$env:LOCALAPPDATA\Programs\Python\Python311\python.exe",
        "$env:LOCALAPPDATA\Programs\Python\Python310\python.exe",
        "C:\Python312\python.exe"
    )
    foreach ($p in $candidates) { if (Test-Path $p) { return $p } }
    return $null
}

function Find-ISCC {
    $candidates = @(
        "${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe",
        "$env:ProgramFiles\Inno Setup 6\ISCC.exe",
        "$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe"
    )
    foreach ($p in $candidates) { if ($p -and (Test-Path $p)) { return $p } }
    return $null
}

Write-Host "[1/6] Проверка Python..." -ForegroundColor Yellow
$PythonExe = Find-Python
if (-not $PythonExe) {
    $winget = Get-Command winget -ErrorAction SilentlyContinue
    if ($winget) {
        Write-Host "Устанавливаем Python 3.12 автоматически через winget..." -ForegroundColor Yellow
        & winget install --id Python.Python.3.12 -e --silent --accept-package-agreements --accept-source-agreements
        Refresh-Path
        $PythonExe = Find-Python
    }
}
if (-not $PythonExe) {
    Write-Host "[ОШИБКА] Python не найден. Установите Python 3.10+ с https://www.python.org/downloads/ и повторите." -ForegroundColor Red
    exit 1
}

Write-Host "[2/6] Подготовка окружения и установка openpyxl + pyinstaller..." -ForegroundColor Yellow
$VenvDir = Join-Path $RootDir ".venv"
$VenvPython = Join-Path $VenvDir "Scripts\python.exe"
$VenvPyInstaller = Join-Path $VenvDir "Scripts\pyinstaller.exe"

# Auto-remove stale/moved .venv (e.g., if folder was renamed from QATestDesignStudio to QAFrame)
$NeedRecreateVenv = -not (Test-Path $VenvPython)
if (-not $NeedRecreateVenv) {
    try {
        $checkCfg = Join-Path $VenvDir "pyvenv.cfg"
        if (Test-Path $checkCfg) {
            $cfgText = Get-Content $checkCfg -Raw -ErrorAction SilentlyContinue
            if ($cfgText -and ($cfgText -match "QATestDesignStudio")) {
                $NeedRecreateVenv = $true
            }
        }
        if (-not $NeedRecreateVenv -and (Test-Path $VenvPyInstaller)) {
            $null = & $VenvPyInstaller --version 2>&1
            if ($LASTEXITCODE -ne 0) { $NeedRecreateVenv = $true }
        }
    } catch {
        $NeedRecreateVenv = $true
    }
}
if ($NeedRecreateVenv) {
    if (Test-Path $VenvDir) {
        Write-Host "Обнаружено старое окружение .venv — пересоздаём автоматически..." -ForegroundColor Yellow
        Remove-Item -Recurse -Force $VenvDir -ErrorAction SilentlyContinue
    }
    & $PythonExe -m venv $VenvDir
}

# Remove stale build artifacts from old folder names
foreach ($stale in @("build", "dist", "dist_installer", "QATestDesignStudio.spec")) {
    $sp = Join-Path $RootDir $stale
    if (Test-Path $sp) { Remove-Item -Recurse -Force $sp -ErrorAction SilentlyContinue }
}

& $VenvPython -m pip install --upgrade pip --quiet
& $VenvPython -m pip install -r (Join-Path $RootDir "requirements.txt") --quiet

Write-Host "[3/6] Сборка автономного QAFrame.exe..." -ForegroundColor Yellow
& $VenvPython -m PyInstaller --noconfirm --clean --onefile --windowed --name "QAFrame" --icon (Join-Path $RootDir "assets\icon.ico") --add-data "assets;assets" (Join-Path $RootDir "main.py")
$BuiltExe = Join-Path $RootDir "dist\QAFrame.exe"
if (-not (Test-Path $BuiltExe)) {
    Write-Host "[ОШИБКА] Не удалось собрать QAFrame.exe." -ForegroundColor Red
    exit 1
}

Write-Host "[4/6] Сборка автоустановщика QAFrame_Setup.exe..." -ForegroundColor Yellow
$ISCC = Find-ISCC
if (-not $ISCC) {
    $winget = Get-Command winget -ErrorAction SilentlyContinue
    if ($winget) {
        & winget install --id JRSoftware.InnoSetup -e --silent --accept-package-agreements --accept-source-agreements
        Refresh-Path
        $ISCC = Find-ISCC
    }
}

Write-Host "[5/6] Удаление старых версий..." -ForegroundColor Yellow
Remove-OldVersions

$SetupExe = Join-Path $RootDir "dist_installer\QAFrame_Setup.exe"
if ($ISCC) {
    & $ISCC (Join-Path $RootDir "installer\QAStudio.iss")
    if ($LASTEXITCODE -eq 0 -and (Test-Path $SetupExe)) {
        Write-Host "[6/6] Тихая установка новой версии и запуск программы..." -ForegroundColor Green
        Start-Process -FilePath $SetupExe -ArgumentList "/VERYSILENT /NORESTART" -Wait
        Write-Host "Готово! Старые версии удалены, новая версия установлена." -ForegroundColor Green
        exit 0
    }
}

Write-Host "[6/6] Прямая установка QAFrame.exe..." -ForegroundColor Yellow
$InstallDir = Join-Path $env:LOCALAPPDATA "QAFrame"
$InstallAssets = Join-Path $InstallDir "assets"
New-Item -ItemType Directory -Force -Path $InstallAssets | Out-Null
Copy-Item -Force $BuiltExe (Join-Path $InstallDir "QAFrame.exe")
Copy-Item -Force (Join-Path $RootDir "assets\icon.ico") (Join-Path $InstallAssets "icon.ico")

$InstalledExe = Join-Path $InstallDir "QAFrame.exe"
$DesktopLink = Join-Path ([Environment]::GetFolderPath("Desktop")) "QAFrame.lnk"
$WshShell = New-Object -ComObject WScript.Shell
$Shortcut = $WshShell.CreateShortcut($DesktopLink)
$Shortcut.TargetPath = $InstalledExe
$Shortcut.WorkingDirectory = $InstallDir
$Shortcut.IconLocation = (Join-Path $InstallAssets "icon.ico")
$Shortcut.Save()

Start-Process -FilePath $InstalledExe
