Attribute VB_Name = "modPdfScript"
Option Explicit

Public Function GetPdfOcrScriptText() As String
    Dim s As String
    s = s & "param(" & vbCrLf
    s = s & "    [Parameter(Mandatory=$true)][string]$PdfPath," & vbCrLf
    s = s & "    [Parameter(Mandatory=$true)][string]$OutPath," & vbCrLf
    s = s & "    [double]$Scale = 2.5" & vbCrLf
    s = s & ")" & vbCrLf
    s = s & "$ErrorActionPreference = ""Stop""" & vbCrLf
    s = s & "Add-Type -AssemblyName System.Runtime.WindowsRuntime" & vbCrLf
    s = s & "" & vbCrLf
    s = s & "$asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {" & vbCrLf
    s = s & "    $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'" & vbCrLf
    s = s & "})[0]" & vbCrLf
    s = s & "$asTaskAction = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {" & vbCrLf
    s = s & "    $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction'" & vbCrLf
    s = s & "})[0]" & vbCrLf
    s = s & "" & vbCrLf
    s = s & "function Await($op, [Type]$type) {" & vbCrLf
    s = s & "    $task = $asTaskGeneric.MakeGenericMethod($type).Invoke($null, @($op))" & vbCrLf
    s = s & "    $task.Wait(-1) | Out-Null" & vbCrLf
    s = s & "    return $task.Result" & vbCrLf
    s = s & "}" & vbCrLf
    s = s & "function AwaitAction($op) {" & vbCrLf
    s = s & "    $task = $asTaskAction.Invoke($null, @($op))" & vbCrLf
    s = s & "    $task.Wait(-1) | Out-Null" & vbCrLf
    s = s & "}" & vbCrLf
    s = s & "" & vbCrLf
    s = s & "$null = [Windows.Storage.StorageFile, Windows.Storage, ContentType=WindowsRuntime]" & vbCrLf
    s = s & "$null = [Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType=WindowsRuntime]" & vbCrLf
    s = s & "$null = [Windows.Data.Pdf.PdfPageRenderOptions, Windows.Data.Pdf, ContentType=WindowsRuntime]" & vbCrLf
    s = s & "$null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType=WindowsRuntime]" & vbCrLf
    s = s & "$null = [Windows.Globalization.Language, Windows.Globalization, ContentType=WindowsRuntime]" & vbCrLf
    s = s & "$null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType=WindowsRuntime]" & vbCrLf
    s = s & "$null = [Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType=WindowsRuntime]" & vbCrLf
    s = s & "" & vbCrLf
    s = s & "$fullPdf = (Resolve-Path $PdfPath).Path" & vbCrLf
    s = s & "$file = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($fullPdf)) ([Windows.Storage.StorageFile])" & vbCrLf
    s = s & "$pdf = Await ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($file)) ([Windows.Data.Pdf.PdfDocument])" & vbCrLf
    s = s & "" & vbCrLf
    s = s & "$engine = $null" & vbCrLf
    s = s & "try {" & vbCrLf
    s = s & "    $lang = New-Object Windows.Globalization.Language(""ru"")" & vbCrLf
    s = s & "    $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($lang)" & vbCrLf
    s = s & "} catch { }" & vbCrLf
    s = s & "if ($null -eq $engine) {" & vbCrLf
    s = s & "    $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()" & vbCrLf
    s = s & "}" & vbCrLf
    s = s & "if ($null -eq $engine) {" & vbCrLf
    s = s & "    $langs = [Windows.Media.Ocr.OcrEngine]::AvailableRecognizerLanguages" & vbCrLf
    s = s & "    if ($langs.Count -gt 0) { $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($langs[0]) }" & vbCrLf
    s = s & "}" & vbCrLf
    s = s & "if ($null -eq $engine) { throw ""Windows OCR engine is not available"" }" & vbCrLf
    s = s & "" & vbCrLf
    s = s & "$lines = New-Object System.Collections.Generic.List[string]" & vbCrLf
    s = s & "for ($i = 0; $i -lt $pdf.PageCount; $i++) {" & vbCrLf
    s = s & "    $page = $pdf.GetPage($i)" & vbCrLf
    s = s & "    $stream = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream" & vbCrLf
    s = s & "    $opts = New-Object Windows.Data.Pdf.PdfPageRenderOptions" & vbCrLf
    s = s & "    $w = $page.Size.Width * $Scale" & vbCrLf
    s = s & "    $h = $page.Size.Height * $Scale" & vbCrLf
    s = s & "    if ($w -gt 3200) { $k = 3200 / $w; $w = $w * $k; $h = $h * $k }" & vbCrLf
    s = s & "    $opts.DestinationWidth = [uint32][Math]::Max(1, $w)" & vbCrLf
    s = s & "    $opts.DestinationHeight = [uint32][Math]::Max(1, $h)" & vbCrLf
    s = s & "    AwaitAction ($page.RenderToStreamAsync($stream, $opts))" & vbCrLf
    s = s & "    $stream.Seek(0)" & vbCrLf
    s = s & "    $decoder = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])" & vbCrLf
    s = s & "    $bitmap = Await ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])" & vbCrLf
    s = s & "    $result = Await ($engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])" & vbCrLf
    s = s & "    foreach ($line in $result.Lines) {" & vbCrLf
    s = s & "        $t = $line.Text" & vbCrLf
    s = s & "        if ($null -ne $t) { $t = $t.Trim() }" & vbCrLf
    s = s & "        if ($t) { $lines.Add($t) }" & vbCrLf
    s = s & "    }" & vbCrLf
    s = s & "    $stream.Dispose()" & vbCrLf
    s = s & "    $page.Dispose()" & vbCrLf
    s = s & "}" & vbCrLf
    s = s & "$enc = New-Object System.Text.UTF8Encoding($false)" & vbCrLf
    s = s & "[System.IO.File]::WriteAllLines($OutPath, $lines, $enc)" & vbCrLf
    GetPdfOcrScriptText = s
End Function
