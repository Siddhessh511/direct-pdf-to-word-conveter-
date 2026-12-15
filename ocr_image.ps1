param(
    [string]$ImagePath,
    [string]$ImageListFile,
    [switch]$ServerMode
)

$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.Runtime.WindowsRuntime
[Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime] | Out-Null
[Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType = WindowsRuntime] | Out-Null
[Windows.Graphics.Imaging.SoftwareBitmap, Windows.Graphics.Imaging, ContentType = WindowsRuntime] | Out-Null
[Windows.Media.Ocr.OcrEngine, Windows.Media.Ocr, ContentType = WindowsRuntime] | Out-Null

$asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'
})[0]

function Await-WinRT($op, $resultType) {
    $method = $asTaskGeneric.MakeGenericMethod($resultType)
    $task = $method.Invoke($null, @($op))
    return $task.GetAwaiter().GetResult()
}

$engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
if ($null -eq $engine) {
    $lang = New-Object Windows.Globalization.Language("en-US")
    $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($lang)
}

function Invoke-OcrOnFile([string]$PathToImage) {
    $resolvedPath = (Resolve-Path -LiteralPath $PathToImage).Path
    $stream = [System.IO.File]::OpenRead($resolvedPath)
    $ras = $null
    $bitmap = $null
    try {
        $ras = [System.IO.WindowsRuntimeStreamExtensions]::AsRandomAccessStream($stream)
        $decoder = Await-WinRT ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($ras)) ([Windows.Graphics.Imaging.BitmapDecoder])
        $bitmap = Await-WinRT (
            $decoder.GetSoftwareBitmapAsync(
                [Windows.Graphics.Imaging.BitmapPixelFormat]::Bgra8,
                [Windows.Graphics.Imaging.BitmapAlphaMode]::Ignore
            )
        ) ([Windows.Graphics.Imaging.SoftwareBitmap])
    } finally {
        if ($null -ne $ras) { $ras.Dispose() }
        $stream.Dispose()
    }

    try {
        $result = Await-WinRT ($engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])
        $linesOut = @()
        foreach ($line in $result.Lines) {
            $wordsOut = @()
            $minX = [double]::MaxValue
            $minY = [double]::MaxValue
            $maxX = 0.0
            $maxY = 0.0
            foreach ($w in $line.Words) {
                $r = $w.BoundingRect
                if ($r.X -lt $minX) { $minX = $r.X }
                if ($r.Y -lt $minY) { $minY = $r.Y }
                if (($r.X + $r.Width) -gt $maxX) { $maxX = $r.X + $r.Width }
                if (($r.Y + $r.Height) -gt $maxY) { $maxY = $r.Y + $r.Height }
                $wordsOut += @{
                    text = $w.Text
                    x = $r.X
                    y = $r.Y
                    w = $r.Width
                    h = $r.Height
                }
            }
            $linesOut += @{
                text = $line.Text
                x0 = $minX
                y0 = $minY
                x1 = $maxX
                y1 = $maxY
                words = $wordsOut
            }
        }
        return @{
            path = $PathToImage
            width = $bitmap.PixelWidth
            height = $bitmap.PixelHeight
            lines = $linesOut
        }
    } finally {
        if ($null -ne $bitmap) { $bitmap.Dispose() }
    }
}

if ($ServerMode) {
    [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
    while ($null -ne ($lineIn = [Console]::In.ReadLine())) {
        $trimmed = $lineIn.Trim()
        if ($trimmed -eq "__EXIT__") { break }
        if ($trimmed -eq "") { continue }
        try {
            $payload = Invoke-OcrOnFile $trimmed
            [Console]::Out.WriteLine(($payload | ConvertTo-Json -Depth 5 -Compress))
        } catch {
            $errObj = @{ path = $trimmed; error = $_.Exception.Message; lines = @() }
            [Console]::Out.WriteLine(($errObj | ConvertTo-Json -Depth 3 -Compress))
        }
        [Console]::Out.Flush()
    }
} elseif ($ImageListFile) {
    $paths = Get-Content -LiteralPath $ImageListFile -Encoding UTF8 | Where-Object { $_.Trim() -ne "" }
    foreach ($p in $paths) {
        $payload = Invoke-OcrOnFile $p
        $payload | ConvertTo-Json -Depth 5 -Compress
    }
} elseif ($ImagePath) {
    $payload = Invoke-OcrOnFile $ImagePath
    $payload | ConvertTo-Json -Depth 5 -Compress
} else {
    throw "Provide -ImagePath, -ImageListFile, or -ServerMode."
}
