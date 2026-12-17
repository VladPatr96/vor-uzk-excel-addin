param(
    [string]$OutFile = "",
    [string]$RunTest = "",
    [switch]$Visible
)
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$vbaDir = Join-Path $root "vba"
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
$tempDir = Join-Path $env:TEMP ("boq_build_" + [guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory -Force -Path $tempDir | Out-Null

$excel = New-Object -ComObject Excel.Application
$excel.Visible = [bool]$Visible
$excel.DisplayAlerts = $false
$excel.AskToUpdateLinks = $false
$excel.AutomationSecurity = 1
try {
    $wb = $excel.Workbooks.Add()
    $vbp = $wb.VBProject
    $files = Get-ChildItem $vbaDir -File | Where-Object { $_.Extension -in ".bas", ".cls" } | Sort-Object Name
    foreach ($f in $files) {
        $text = [IO.File]::ReadAllText($f.FullName, [Text.Encoding]::UTF8)
        $text = $text.Replace("`r`n", "`n").Replace("`r", "`n")
        $text = Convert-VbaUnicode $text
        $text = $text.Replace("`n", "`r`n")
        $tmp = Join-Path $tempDir $f.Name
        [IO.File]::WriteAllText($tmp, $text, $enc1251)
        try {
            $comp = $vbp.VBComponents.Import($tmp)
            Write-Output ("Imported {0} -> {1} ({2} lines)" -f $f.Name, $comp.Name, $comp.CodeModule.CountOfLines)
        } catch {
            Write-Output ("IMPORT ERROR {0}: {1}" -f $f.Name, $_.Exception.Message)
            throw
        }
    }
    $formsDir = Join-Path $root "forms"
    if (Test-Path $formsDir) {
        $formFiles = Get-ChildItem $formsDir -File | Where-Object { $_.Extension -in ".txt" } | Sort-Object Name
        foreach ($f in $formFiles) {
            $formName = [IO.Path]::GetFileNameWithoutExtension($f.Name)
            $text = [IO.File]::ReadAllText($f.FullName, [Text.Encoding]::UTF8)
            $text = $text.Replace("`r`n", "`n").Replace("`r", "`n")
            $text = Convert-VbaUnicode $text
            $text = $text.Replace("`n", "`r`n")
            try {
                $formComp = $vbp.VBComponents.Add(3)
                $formComp.Name = $formName
                $formComp.CodeModule.AddFromString($text)
                Write-Output ("Added form {0} ({1} lines)" -f $formComp.Name, $formComp.CodeModule.CountOfLines)
            } catch {
                Write-Output ("FORM ERROR {0}: {1}" -f $f.Name, $_.Exception.Message)
                throw
            }
        }
    }

    if ($RunTest) {
        $logFile = Join-Path $env:TEMP "boq-addin-test.log"
        if (Test-Path $logFile) { Remove-Item $logFile -Force }
        foreach ($t in ($RunTest -split ",")) {
            $t = $t.Trim()
            if (-not $t) { continue }
            Write-Output "Running $t ..."
            try {
                $excel.Run($t)
            } catch {
                Write-Output ("RUN ERROR {0}: {1}" -f $t, $_.Exception.Message)
            }
            try {
                Write-Output ("RESULT {0}: {1}" -f $t, $wb.Worksheets.Item(1).Range("ZZ100").Text)
            } catch {}
        }
    }

    if (Test-Path $OutFile) { Remove-Item $OutFile -Force }
    $fmt = 55
    if ($OutFile.ToLower().EndsWith(".xlsm")) { $fmt = 52 }
    # Ensure at least one sheet exists
    if ($wb.Worksheets.Count -lt 1) { $null = $wb.Worksheets.Add() }
    $wb.SaveAs($OutFile, $fmt)
    Write-Output ("Saved: {0} ({1} bytes)" -f $OutFile, (Get-Item $OutFile).Length)
    $wb.Close($false)
} finally {
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    Remove-Item $tempDir -Recurse -Force -ErrorAction SilentlyContinue
}
