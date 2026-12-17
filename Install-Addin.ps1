param(
    [string]$AddinPath = (Join-Path $PSScriptRoot "dist\VOR_UZK_Addin.xlam")
)
$ErrorActionPreference = "Stop"
if (-not (Test-Path $AddinPath)) {
    throw "Не найден файл надстройки: $AddinPath"
}
$addinDir = Join-Path $env:APPDATA "Microsoft\AddIns"
New-Item -ItemType Directory -Force -Path $addinDir | Out-Null
$target = Join-Path $addinDir "VOR_UZK_Addin.xlam"
Copy-Item $AddinPath $target -Force
Unblock-File $target -ErrorAction SilentlyContinue | Out-Null

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
try {
    $existing = $null
    foreach ($a in $excel.AddIns) {
        if ($a.Name -eq "VOR_UZK_Addin.xlam" -or $a.FullName -ieq $target) { $existing = $a; break }
    }
    if ($null -eq $existing) {
        $addin = $excel.AddIns.Add($target, $false)
    } else {
        $addin = $existing
    }
    $addin.Installed = $true
    Write-Output "Надстройка установлена и подключена: $target"
    Write-Output "Перезапустите Excel — на ленте появится вкладка «ВОР / УЗК»."
} finally {
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}
