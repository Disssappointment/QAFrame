#Requires -Version 5.1
$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$RootDir = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $RootDir

Write-Host "Удаление старых версий ПО (с сохранением session.json)..." -ForegroundColor Yellow

foreach ($procName in @("DecisionTableQA", "QATestDesignStudio", "QAFrame")) {
    Get-Process -Name $procName -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
}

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

$Pythonw = (Get-Command pythonw -ErrorAction SilentlyContinue).Source
if (-not $Pythonw -or $Pythonw -like "*WindowsApps*") {
    $candidates = @(
        "$env:LOCALAPPDATA\Programs\Python\Python313\pythonw.exe",
        "$env:LOCALAPPDATA\Programs\Python\Python312\pythonw.exe",
        "$env:LOCALAPPDATA\Programs\Python\Python311\pythonw.exe",
        "$env:LOCALAPPDATA\Programs\Python\Python310\pythonw.exe"
    )
    $Pythonw = $candidates | Where-Object { Test-Path $_ } | Select-Object -First 1
}
if (-not $Pythonw) {
    Write-Host "[ОШИБКА] Python не найден. Запустите INSTALL.bat." -ForegroundColor Red
    exit 1
}
$Python = Join-Path (Split-Path -Parent $Pythonw) "python.exe"

$InstallDir = Join-Path $env:LOCALAPPDATA "QAFrame"
New-Item -ItemType Directory -Force -Path $InstallDir | Out-Null
Get-ChildItem $InstallDir -Exclude "session.json","settings.json" | Remove-Item -Recurse -Force -ErrorAction SilentlyContinue

Copy-Item -Recurse -Force (Join-Path $RootDir "models") $InstallDir
Copy-Item -Recurse -Force (Join-Path $RootDir "ui") $InstallDir
Copy-Item -Recurse -Force (Join-Path $RootDir "assets") $InstallDir
Copy-Item -Force (Join-Path $RootDir "main.py") $InstallDir

& $Python -m pip install --quiet openpyxl

$DesktopLink = Join-Path $Desktop "QAFrame.lnk"
$WshShell = New-Object -ComObject WScript.Shell
$Shortcut = $WshShell.CreateShortcut($DesktopLink)
$Shortcut.TargetPath = $Pythonw
$Shortcut.Arguments = "`"$InstallDir\main.py`""
$Shortcut.WorkingDirectory = $InstallDir
$Shortcut.IconLocation = (Join-Path $InstallDir "assets\icon.ico")
$Shortcut.Save()

Write-Host "Готово! Старые версии удалены, новая версия запущена." -ForegroundColor Green
Start-Process -FilePath $Pythonw -ArgumentList "`"$InstallDir\main.py`""
