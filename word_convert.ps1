param(
    [string]$PdfPath,
    [string]$DocxPath,
    [switch]$ServerMode
)

$ErrorActionPreference = "Stop"

$word = $null

function Ensure-Word {
    if ($null -eq $script:word) {
        $script:word = New-Object -ComObject Word.Application
        $script:word.Visible = $false
        $script:word.DisplayAlerts = 0
    }
    try {
        $null = $script:word.Version
    } catch {
        $script:word = New-Object -ComObject Word.Application
        $script:word.Visible = $false
        $script:word.DisplayAlerts = 0
    }
}

function Convert-OnePdf([string]$InPdf, [string]$OutDocx) {
    Ensure-Word
    $doc = $null
    try {
        $doc = $script:word.Documents.Open($InPdf, $false, $true, $false)
        # 16 = wdFormatXMLDocument (.docx)
        $doc.SaveAs2($OutDocx, 16)
    } finally {
        if ($null -ne $doc) {
            try { $doc.Close($false) } catch {}
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc)
        }
    }
}

function Close-Word {
    if ($null -ne $script:word) {
        try { $script:word.Quit() } catch {}
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($script:word) } catch {}
        $script:word = $null
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

try {
    if ($ServerMode) {
        [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
        Ensure-Word
        while ($null -ne ($line = [Console]::In.ReadLine())) {
            $trimmed = $line.Trim()
            if ($trimmed -eq "__EXIT__") { break }
            if ($trimmed -eq "") { continue }
            $sep = $trimmed.IndexOf("|")
            if ($sep -lt 1) {
                [Console]::Out.WriteLine('{"ok":false,"error":"Invalid request"}')
                [Console]::Out.Flush()
                continue
            }
            $inPdf = $trimmed.Substring(0, $sep)
            $outDocx = $trimmed.Substring($sep + 1)
            try {
                Convert-OnePdf $inPdf $outDocx
                [Console]::Out.WriteLine('{"ok":true}')
            } catch {
                $errMsg = ($_.Exception.Message -replace '[\r\n]+', ' ').Replace('\', '\\').Replace('"', '\"')
                [Console]::Out.WriteLine("{`"ok`":false,`"error`":`"$errMsg`"}")
            }
            [Console]::Out.Flush()
        }
    } elseif ($PdfPath -and $DocxPath) {
        Convert-OnePdf $PdfPath $DocxPath
    } else {
        throw "Provide -PdfPath and -DocxPath, or -ServerMode."
    }
} finally {
    Close-Word
}
