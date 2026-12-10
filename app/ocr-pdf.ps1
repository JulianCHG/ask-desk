# OCR with Windows built-in APIs (Windows.Data.Pdf renders pages, Windows.Media.Ocr reads them).
# Usage: powershell -File ocr-pdf.ps1 -Pdf <path> -Out <txt path>
#          -> UTF-8 text, pages separated by lines "=== Page N ===".
#        powershell -File ocr-pdf.ps1 -ImageList <txt with one image path per line> -Out <json path>
#          -> UTF-8 JSON {imagePath: text}
param([string]$Pdf, [string]$ImageList, [Parameter(Mandatory)][string]$Out, [double]$Scale = 2.0)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$null = [Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType = WindowsRuntime]
$null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType = WindowsRuntime]
$null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics, ContentType = WindowsRuntime]
$null = [Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime]
$null = [Windows.Globalization.Language, Windows.Globalization, ContentType = WindowsRuntime]
$null = [Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType = WindowsRuntime]

$asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' })[0]
function Await($op, [Type]$t) { $task = $asTaskGeneric.MakeGenericMethod($t).Invoke($null, @($op)); $task.Wait(-1) | Out-Null; $task.Result }
$asTaskAction = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction' })[0]
function AwaitAction($op) { $task = $asTaskAction.Invoke($null, @($op)); $task.Wait(-1) | Out-Null }

# Chinese engine reads both scripts but mangles English (t0, wh0); English engine can't read Chinese.
# So: read each page with zh; if the page is mostly Latin text, re-read it with en.
$zh = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage((New-Object Windows.Globalization.Language 'zh-Hant-TW'))
$en = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage((New-Object Windows.Globalization.Language 'en-US'))
if (-not $zh -and -not $en) { throw 'No OCR language available' }

function ReadBitmap($bmp) {
    if ($zh) {
        $res = Await ($zh.RecognizeAsync($bmp)) ([Windows.Media.Ocr.OcrResult])
        $all = ($res.Lines | ForEach-Object Text) -join ''
        $cjk = ([regex]::Matches($all, '\p{IsCJKUnifiedIdeographs}')).Count
        $lat = ([regex]::Matches($all, '[A-Za-z]')).Count
        if ($en -and $lat -gt 4 * $cjk) { $res = Await ($en.RecognizeAsync($bmp)) ([Windows.Media.Ocr.OcrResult]) }
    } else { $res = Await ($en.RecognizeAsync($bmp)) ([Windows.Media.Ocr.OcrResult]) }
    ($res.Lines | ForEach-Object Text) -join "`n"
}
function DecodeStream($stream) {
    $dec = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
    $max = [Windows.Media.Ocr.OcrEngine]::MaxImageDimension
    $w = $dec.PixelWidth; $h = $dec.PixelHeight
    if ($w -le $max -and $h -le $max) { return Await ($dec.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap]) }
    $k = [Math]::Min($max / $w, $max / $h)
    $tf = New-Object Windows.Graphics.Imaging.BitmapTransform
    $tf.ScaledWidth = [uint32][Math]::Floor($w * $k); $tf.ScaledHeight = [uint32][Math]::Floor($h * $k)
    Await ($dec.GetSoftwareBitmapAsync([Windows.Graphics.Imaging.BitmapPixelFormat]::Bgra8, [Windows.Graphics.Imaging.BitmapAlphaMode]::Premultiplied, $tf,
        [Windows.Graphics.Imaging.ExifOrientationMode]::RespectExifOrientation, [Windows.Graphics.Imaging.ColorManagementMode]::DoNotColorManage)) ([Windows.Graphics.Imaging.SoftwareBitmap])
}
$utf8 = New-Object System.Text.UTF8Encoding $false

if ($Pdf) {
    $file = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync((Resolve-Path -LiteralPath $Pdf).Path)) ([Windows.Storage.StorageFile])
    $doc = Await ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($file)) ([Windows.Data.Pdf.PdfDocument])
    $sb = New-Object System.Text.StringBuilder
    for ($i = 0; $i -lt $doc.PageCount; $i++) {
        $page = $doc.GetPage($i)
        $opts = New-Object Windows.Data.Pdf.PdfPageRenderOptions
        $opts.DestinationWidth = [uint32]($page.Size.Width * $Scale)
        $opts.DestinationHeight = [uint32]($page.Size.Height * $Scale)
        $stream = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
        AwaitAction ($page.RenderToStreamAsync($stream, $opts))
        [void]$sb.AppendLine("=== Page $($i + 1) ===")
        [void]$sb.AppendLine((ReadBitmap (DecodeStream $stream)))
        $page.Dispose(); $stream.Dispose()
    }
    [System.IO.File]::WriteAllText($Out, $sb.ToString(), $utf8)
    "ok pages=$($doc.PageCount)"
} else {
    $result = @{}
    foreach ($img in [System.IO.File]::ReadAllLines($ImageList, $utf8)) {
        if (-not $img) { continue }
        try {
            $file = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($img)) ([Windows.Storage.StorageFile])
            $stream = Await ($file.OpenReadAsync()) ([Windows.Storage.Streams.IRandomAccessStreamWithContentType])
            $result[$img] = ReadBitmap (DecodeStream $stream)
            $stream.Dispose()
        } catch { $result[$img] = '' }
    }
    [System.IO.File]::WriteAllText($Out, ($result | ConvertTo-Json -Compress), $utf8)
    "ok images=$($result.Count)"
}