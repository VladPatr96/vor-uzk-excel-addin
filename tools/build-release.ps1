param(
    [string]$OutFile = "",
    [switch]$Visible,
    [switch]$IncludeTests
)
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$vbaDir = Join-Path $root "vba"
$formsDir = Join-Path $root "forms"
$ribbonFile = Join-Path $root "ribbon\customUI14.xml"
if (-not $OutFile) { $OutFile = Join-Path $root "dist\VOR_UZK_Addin.xlam" }
$OutFile = [IO.Path]::GetFullPath($OutFile)

$enc1251 = [Text.Encoding]::GetEncoding(1251)
function Convert-VbaUnicode([string]$text) {
    $enc = [Text.Encoding]::GetEncoding(1251, [Text.EncoderFallback]::ExceptionFallback, [Text.DecoderFallback]::ExceptionFallback)
    $lines = $text -split "`n", -1
    for ($li = 0; $li -lt $lines.Length; $li++) {
        $line = $lines[$li]
        $inStr = $false; $inComment = $false
        $sb = New-Object System.Text.StringBuilder
        for ($i = 0; $i -lt $line.Length; $i++) {
            $ch = $line[$i]
            if ($inComment) { [void]$sb.Append($ch); continue }
            if (-not $inStr -and $ch -eq [char]39) { $inComment = $true; [void]$sb.Append($ch); continue }
            if ($ch -eq [char]34) {
                if ($inStr -and $i + 1 -lt $line.Length -and $line[$i+1] -eq [char]34) { [void]$sb.Append('""'); $i++; continue }
                $inStr = -not $inStr
                [void]$sb.Append($ch)
                continue
            }
            $isAscii = ([int]$ch -lt 128)
            $isCp1251 = $false
            if (-not $isAscii) {
                try { $null = $enc.GetBytes([string]$ch); $isCp1251 = $true } catch { $isCp1251 = $false }
            }
            if ($isAscii -or $isCp1251) { [void]$sb.Append($ch); continue }
            if ($inStr) {
                [void]$sb.Append('" & ChrW(&H' + ([int]$ch).ToString("X4") + ') & "')
            } else {
                [void]$sb.Append('-')
            }
        }
        $lines[$li] = $sb.ToString()
    }
    return ($lines -join "`n")
}

function Inject-CustomUi([string]$xlamPath, [string]$uiFile) {
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $tmpZip = Join-Path $env:TEMP ("voruzk_ui_" + [guid]::NewGuid().ToString("N") + ".xlam")
    Copy-Item $xlamPath $tmpZip -Force
    $zip = [IO.Compression.ZipFile]::Open($tmpZip, [IO.Compression.ZipArchiveMode]::Update)
    try {
        foreach ($entryName in @("customUI/customUI14.xml")) {
            $existing = $zip.GetEntry($entryName)
            if ($existing) { $existing.Delete() }
        }
        $uiEntry = $zip.CreateEntry("customUI/customUI14.xml")
        $uiStream = $uiEntry.Open()
        $enc = New-Object System.Text.UTF8Encoding($false)
        $bytes = $enc.GetBytes([IO.File]::ReadAllText($uiFile, [Text.Encoding]::UTF8))
        $uiStream.Write($bytes, 0, $bytes.Length)
        $uiStream.Close()

        # [Content_Types].xml
        $ctEntry = $zip.GetEntry("[Content_Types].xml")
        $sr = New-Object IO.StreamReader($ctEntry.Open())
        $ct = $sr.ReadToEnd(); $sr.Close()
        if ($ct -notmatch 'PartName="/customUI/customUI14.xml"') {
            $ct = $ct.Replace("</Types>", '<Override PartName="/customUI/customUI14.xml" ContentType="application/xml"/></Types>')
        }
        $ctEntry.Delete()
        $ctNew = $zip.CreateEntry("[Content_Types].xml")
        $sw = New-Object IO.StreamWriter($ctNew.Open(), (New-Object System.Text.UTF8Encoding($false)))
        $sw.Write($ct); $sw.Close()

        # _rels/.rels
        $relsEntry = $zip.GetEntry("_rels/.rels")
        $sr = New-Object IO.StreamReader($relsEntry.Open())
        $rels = $sr.ReadToEnd(); $sr.Close()
        if ($rels -notmatch 'customUI14\.xml') {
            $rel = '<Relationship Id="rIdVorUzkUi" Type="http://schemas.microsoft.com/office/2007/relationships/ui/extensibility" Target="customUI/customUI14.xml"/>'
            $rels = $rels.Replace("</Relationships>", $rel + "</Relationships>")
        }
        $relsEntry.Delete()
        $relsNew = $zip.CreateEntry("_rels/.rels")
        $sw = New-Object IO.StreamWriter($relsNew.Open(), (New-Object System.Text.UTF8Encoding($false)))
        $sw.Write($rels); $sw.Close()
    } finally {
        $zip.Dispose()
    }
    Copy-Item $tmpZip $xlamPath -Force
    Remove-Item $tmpZip -Force -ErrorAction SilentlyContinue
}

$tempDir = Join-Path $env:TEMP ("boq_release_" + [guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory -Force -Path $tempDir | Out-Null

$excel = New-Object -ComObject Excel.Application
$excel.Visible = [bool]$Visible
$excel.DisplayAlerts = $false
$excel.AskToUpdateLinks = $false
$excel.AutomationSecurity = 1
try {
    $wb = $excel.Workbooks.Add()
    $vbp = $wb.VBProject
    $files = Get-ChildItem $vbaDir -File | Where-Object {
        $_.Extension -in ".bas", ".cls" -and ($IncludeTests -or $_.Name -notmatch '^modTests')
    } | Sort-Object Name
    foreach ($f in $files) {
        $text = [IO.File]::ReadAllText($f.FullName, [Text.Encoding]::UTF8)
        $text = $text.Replace("`r`n", "`n").Replace("`r", "`n")
        $text = Convert-VbaUnicode $text
        $text = $text.Replace("`n", "`r`n")
        $tmp = Join-Path $tempDir $f.Name
        [IO.File]::WriteAllText($tmp, $text, $enc1251)
        $comp = $vbp.VBComponents.Import($tmp)
        Write-Output ("Imported {0} -> {1}" -f $f.Name, $comp.Name)
    }
    if (Test-Path $formsDir) {
        $formFiles = Get-ChildItem $formsDir -File | Where-Object { $_.Extension -in ".txt" } | Sort-Object Name
        foreach ($f in $formFiles) {
            $formName = [IO.Path]::GetFileNameWithoutExtension($f.Name)
            $text = [IO.File]::ReadAllText($f.FullName, [Text.Encoding]::UTF8)
            $text = $text.Replace("`r`n", "`n").Replace("`r", "`n")
            $text = Convert-VbaUnicode $text
            $text = $text.Replace("`n", "`r`n")
            $formComp = $vbp.VBComponents.Add(3)
            $formComp.Name = $formName
            $formComp.CodeModule.AddFromString($text)
            Write-Output ("Added form {0}" -f $formComp.Name)
        }
    }

    if (Test-Path $OutFile) { Remove-Item $OutFile -Force }
    $fmt = 55
    if ($OutFile.ToLower().EndsWith(".xlsm")) { $fmt = 52 }
    if ($wb.Worksheets.Count -lt 1) { $null = $wb.Worksheets.Add() }
    $wb.SaveAs($OutFile, $fmt)
    $wb.Close($false)
} finally {
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    Remove-Item $tempDir -Recurse -Force -ErrorAction SilentlyContinue
}

if ($OutFile.ToLower().EndsWith(".xlam") -and (Test-Path $ribbonFile)) {
    Inject-CustomUi $OutFile $ribbonFile
    Write-Output "Injected ribbon UI into $OutFile"
}
Write-Output ("Saved: {0} ({1} bytes)" -f $OutFile, (Get-Item $OutFile).Length)
