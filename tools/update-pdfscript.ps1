$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$scriptPath = Join-Path $PSScriptRoot "pdf_ocr.ps1"
$outPath = Join-Path $root "vba\modPdfScript.bas"
$lines = Get-Content $scriptPath -Encoding UTF8
$out = @()
$out += 'Attribute VB_Name = "modPdfScript"'
$out += 'Option Explicit'
$out += ''
$out += 'Public Function GetPdfOcrScriptText() As String'
$out += '    Dim s As String'
foreach ($line in $lines) {
    $escaped = $line -replace '"','""'
    $out += '    s = s & "' + $escaped + '" & vbCrLf'
}
$out += '    GetPdfOcrScriptText = s'
$out += 'End Function'
[IO.File]::WriteAllLines($outPath, $out, (New-Object System.Text.UTF8Encoding($false)))
Write-Output "Generated $outPath ($($out.Count) lines)"
