$ErrorActionPreference = "Stop"

$projectDir = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $projectDir

Write-Host "=== PDF to Word Converter - Windows Setup ===" -ForegroundColor Cyan

$pythonCmd = $null
if (Get-Command py -ErrorAction SilentlyContinue) {
    $pythonCmd = "py"
} elseif (Get-Command python -ErrorAction SilentlyContinue) {
    $pythonCmd = "python"
} else {
    throw "Python 3.10+ is required. Download it from https://www.python.org/downloads/ and re-run setup."
}

$venvPython = Join-Path $projectDir ".venv\Scripts\python.exe"
$venvPythonw = Join-Path $projectDir ".venv\Scripts\pythonw.exe"
if (-not (Test-Path $venvPython)) {
    Write-Host "[1/5] Creating virtual environment..."
    & $pythonCmd -m venv .venv
}
Write-Host "[2/5] Installing Python dependencies..."
& $venvPython -m pip install --upgrade pip --quiet
& $venvPython -m pip install -r requirements.txt

Write-Host "[3/5] Building native progress UI (ProgressPopup.exe)..."
$csc = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
$wpfDir = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\WPF"
if (-not (Test-Path $csc)) {
    throw ".NET Framework 4.x csc.exe not found at $csc"
}
& $csc /nologo /target:winexe /optimize+ /out:"$(Join-Path $projectDir 'ProgressPopup.exe')" `
    /reference:"$wpfDir\PresentationFramework.dll" `
    /reference:"$wpfDir\PresentationCore.dll" `
    /reference:"$wpfDir\WindowsBase.dll" `
    /reference:"$wpfDir\System.Xaml.dll" `
    "$(Join-Path $projectDir 'ProgressPopup.cs')"

Write-Host "[4/5] Registering Windows right-click menu ('Convert to Word (Exact Format)')..."
$desktopDir = [Environment]::GetFolderPath("Desktop")
$wordDir = Join-Path $desktopDir "word"
if (-not (Test-Path $wordDir)) {
    New-Item -ItemType Directory -Path $wordDir -Force | Out-Null
}
foreach ($legacy in @("ConvertToWordExact", "ConvertToWordFlowing")) {
    $legacyKey = "HKCU:\Software\Classes\SystemFileAssociations\.pdf\shell\$legacy"
    if (Test-Path $legacyKey) {
        Remove-Item -Path $legacyKey -Recurse -Force
    }
}
$wordExe = "C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE"
$baseKey = "HKCU:\Software\Classes\SystemFileAssociations\.pdf\shell\ConvertToWord"
$cmdKey = Join-Path $baseKey "command"
$launcherScript = Join-Path $projectDir "desktop_convert.py"
New-Item -Path $baseKey -Force | Out-Null
New-Item -Path $cmdKey -Force | Out-Null
Set-ItemProperty -Path $baseKey -Name "(Default)" -Value "Convert to Word (Exact Format)"
if (Test-Path $wordExe) {
    Set-ItemProperty -Path $baseKey -Name "Icon" -Value "`"$wordExe`",0"
}
Set-ItemProperty -Path $cmdKey -Name "(Default)" -Value "`"$venvPythonw`" `"$launcherScript`" `"%1`""

Write-Host "[5/5] Enabling persistent background worker (runs until PC shutdown)..."
$runKey = "HKCU:\Software\Microsoft\Windows\CurrentVersion\Run"
$workerScript = Join-Path $projectDir "worker.py"
Set-ItemProperty -Path $runKey -Name "PdfToWordWorker" -Value "`"$venvPythonw`" `"$workerScript`""

$existing = Get-NetTCPConnection -LocalPort 8764 -ErrorAction SilentlyContinue | Select-Object -ExpandProperty OwningProcess -Unique
foreach ($pidVal in $existing) {
    if ($pidVal -and $pidVal -gt 0) {
        Stop-Process -Id $pidVal -Force -ErrorAction SilentlyContinue
    }
}
Start-Process -FilePath $venvPythonw -ArgumentList "`"$workerScript`"" -WorkingDirectory $projectDir -WindowStyle Hidden

Write-Host ""
Write-Host "Setup complete! Right-click any .pdf -> Show more options -> Convert to Word (Exact Format)." -ForegroundColor Green
