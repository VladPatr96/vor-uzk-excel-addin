$ErrorActionPreference = "SilentlyContinue"
$target = Join-Path $env:APPDATA "Microsoft\AddIns\VOR_UZK_Addin.xlam"
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
try {
    foreach ($a in $excel.AddIns) {
        if ($a.Name -eq "VOR_UZK_Addin.xlam" -or $a.FullName -ieq $target) {
            $a.Installed = $false
        }
    }
} finally {
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}
if (Test-Path $target) { Remove-Item $target -Force }
Write-Output "Надстройка отключена и удалена."
