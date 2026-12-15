$ErrorActionPreference = "Stop"

foreach ($keyName in @("ConvertToWord", "ConvertToWordFlowing", "ConvertToWordExact")) {
    $baseKey = "HKCU:\Software\Classes\SystemFileAssociations\.pdf\shell\$keyName"
    if (Test-Path $baseKey) {
        Remove-Item -Path $baseKey -Recurse -Force
        Write-Host "Removed context menu entry: $keyName"
    }
}

$runKey = "HKCU:\Software\Microsoft\Windows\CurrentVersion\Run"
if (Get-ItemProperty -Path $runKey -Name "PdfToWordWorker" -ErrorAction SilentlyContinue) {
    Remove-ItemProperty -Path $runKey -Name "PdfToWordWorker" -Force
    Write-Host "Removed PdfToWordWorker startup entry."
}

$existing = Get-NetTCPConnection -LocalPort 8764 -ErrorAction SilentlyContinue | Select-Object -ExpandProperty OwningProcess -Unique
foreach ($pidVal in $existing) {
    if ($pidVal -and $pidVal -gt 0) {
        Stop-Process -Id $pidVal -Force -ErrorAction SilentlyContinue
    }
}
Write-Host "Stopped background worker."
