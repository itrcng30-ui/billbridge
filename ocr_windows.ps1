# SPDX-License-Identifier: MIT
# Uses Windows.Media.Ocr and Windows.Data.Pdf supplied by Windows; no uploads.
param(
    [Parameter(Mandatory = $true)][string]$InputPath,
    [string]$Language = ''
)

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)

function Wait-WinRtOperation($Operation, [Type]$ResultType) {
    $method = [System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
        $_.Name -eq 'AsTask' -and $_.IsGenericMethod -and
        $_.GetGenericArguments().Count -eq 1 -and $_.GetParameters().Count -eq 1 -and
        $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'
    } | Select-Object -First 1
    $task = $method.MakeGenericMethod($ResultType).Invoke($null, @($Operation))
    $task.GetAwaiter().GetResult()
}

function Wait-WinRtAction($Action) {
    $method = [System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
        $_.Name -eq 'AsTask' -and -not $_.IsGenericMethod -and
        $_.GetParameters().Count -eq 1 -and
        $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction'
    } | Select-Object -First 1
    $task = $method.Invoke($null, @($Action))
    $null = $task.GetAwaiter().GetResult()
}

function Read-BitmapText($Frame, $Engine) {
    $transform = New-Object Windows.Graphics.Imaging.BitmapTransform
    $width = [double]$Frame.OrientedPixelWidth
    $height = [double]$Frame.OrientedPixelHeight
    $maxSize = [double][Windows.Media.Ocr.OcrEngine]::MaxImageDimension
    $scale = [Math]::Min(1.0, $maxSize / [Math]::Max($width, $height))
    $transform.ScaledWidth = [uint32][Math]::Max(1, [Math]::Floor($width * $scale))
    $transform.ScaledHeight = [uint32][Math]::Max(1, [Math]::Floor($height * $scale))
    $bitmap = Wait-WinRtOperation ($Frame.GetSoftwareBitmapAsync(
        [Windows.Graphics.Imaging.BitmapPixelFormat]::Bgra8,
        [Windows.Graphics.Imaging.BitmapAlphaMode]::Premultiplied,
        $transform,
        [Windows.Graphics.Imaging.ExifOrientationMode]::RespectExifOrientation,
        [Windows.Graphics.Imaging.ColorManagementMode]::DoNotColorManage
    )) ([Windows.Graphics.Imaging.SoftwareBitmap])
    try {
        $result = Wait-WinRtOperation ($Engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])
        # Explicit line breaks preserve invoice rows better than OcrResult.Text.
        return (($result.Lines | ForEach-Object { $_.Text }) -join "`n")
    }
    finally { if ($null -ne $bitmap) { $bitmap.Dispose() } }
}

try {
    Add-Type -AssemblyName System.Runtime.WindowsRuntime
    $null = [Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime]
    $null = [Windows.Storage.FileAccessMode, Windows.Storage, ContentType = WindowsRuntime]
    $null = [Windows.Storage.Streams.IRandomAccessStream, Windows.Storage.Streams, ContentType = WindowsRuntime]
    $null = [Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType = WindowsRuntime]
    $null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType = WindowsRuntime]
    $null = [Windows.Graphics.Imaging.BitmapFrame, Windows.Graphics.Imaging, ContentType = WindowsRuntime]
    $null = [Windows.Graphics.Imaging.BitmapTransform, Windows.Graphics.Imaging, ContentType = WindowsRuntime]
    $null = [Windows.Graphics.Imaging.SoftwareBitmap, Windows.Graphics.Imaging, ContentType = WindowsRuntime]
    $null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType = WindowsRuntime]
    $null = [Windows.Media.Ocr.OcrResult, Windows.Foundation, ContentType = WindowsRuntime]
    $null = [Windows.Globalization.Language, Windows.Globalization, ContentType = WindowsRuntime]
    $null = [Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType = WindowsRuntime]
    $null = [Windows.Data.Pdf.PdfPageRenderOptions, Windows.Data.Pdf, ContentType = WindowsRuntime]

    $resolvedPath = (Get-Item -LiteralPath $InputPath).FullName
    $extension = [System.IO.Path]::GetExtension($resolvedPath).ToLowerInvariant()
    if ($extension -notin @('.png', '.jpg', '.jpeg', '.tif', '.tiff', '.bmp', '.pdf')) {
        throw 'Choose a JPG, PNG, TIFF, BMP image or a PDF file.'
    }
    $languages = @([Windows.Media.Ocr.OcrEngine]::AvailableRecognizerLanguages | ForEach-Object { $_.LanguageTag })
    if ($languages.Count -eq 0) {
        throw 'Windows OCR has no language pack. Open Windows Settings > Time & language > Language & region, add English (India) or English (United States), install its Basic typing/OCR language features, then try again.'
    }
    if ($Language) {
        $ocrLanguage = New-Object Windows.Globalization.Language($Language)
        $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($ocrLanguage)
        if ($null -eq $engine) {
            throw ("Windows OCR language '$Language' is unavailable. Installed OCR languages: " + ($languages -join ', ') + '. Install the language in Windows Settings > Time & language > Language & region.')
        }
    }
    else {
        $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
        if ($null -eq $engine) {
            $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage((New-Object Windows.Globalization.Language($languages[0])))
        }
    }
    $file = Wait-WinRtOperation ([Windows.Storage.StorageFile]::GetFileFromPathAsync($resolvedPath)) ([Windows.Storage.StorageFile])
    $pageTexts = New-Object 'System.Collections.Generic.List[string]'
    if ($extension -eq '.pdf') {
        $document = Wait-WinRtOperation ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($file)) ([Windows.Data.Pdf.PdfDocument])
        if ($document.PageCount -gt 100) { throw 'This PDF has more than 100 pages. Split it into smaller files before scanning.' }
        for ($pageIndex = 0; $pageIndex -lt $document.PageCount; $pageIndex++) {
            $page = $document.GetPage([uint32]$pageIndex)
            $stream = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
            try {
                $options = New-Object Windows.Data.Pdf.PdfPageRenderOptions
                $maxSize = [double][Windows.Media.Ocr.OcrEngine]::MaxImageDimension
                $scale = [Math]::Min(2.5, $maxSize / [Math]::Max($page.Size.Width, $page.Size.Height))
                $options.DestinationWidth = [uint32][Math]::Max(1, [Math]::Floor($page.Size.Width * $scale))
                $options.DestinationHeight = [uint32][Math]::Max(1, [Math]::Floor($page.Size.Height * $scale))
                Wait-WinRtAction ($page.RenderToStreamAsync($stream, $options))
                $stream.Seek(0)
                $decoder = Wait-WinRtOperation ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
                $pageTexts.Add((Read-BitmapText $decoder $engine))
            }
            finally {
                $stream.Dispose()
                $page.Dispose()
            }
        }
    }
    else {
        $stream = Wait-WinRtOperation ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
        try {
            $decoder = Wait-WinRtOperation ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
            if ($decoder.FrameCount -gt 100) { throw 'This image has more than 100 frames. Split it into smaller files before scanning.' }
            for ($frameIndex = 0; $frameIndex -lt $decoder.FrameCount; $frameIndex++) {
                $frame = Wait-WinRtOperation ($decoder.GetFrameAsync([uint32]$frameIndex)) ([Windows.Graphics.Imaging.BitmapFrame])
                $pageTexts.Add((Read-BitmapText $frame $engine))
            }
        }
        finally { $stream.Dispose() }
    }
    $joined = $pageTexts -join "`n`n--- PAGE ---`n`n"
    if ([string]::IsNullOrWhiteSpace($joined)) {
        throw 'No printed text was found. Try a clear, upright scan with readable text, and check that its language is installed in Windows.'
    }
    @{ ok = $true; text = $joined; pages = $pageTexts.Count; language = $engine.RecognizerLanguage.LanguageTag } | ConvertTo-Json -Compress -Depth 4
    exit 0
}
catch {
    $message = $_.Exception.Message
    if ($_.Exception.InnerException) { $message = $_.Exception.InnerException.Message }
    @{ ok = $false; error = $message } | ConvertTo-Json -Compress -Depth 4
    exit 1
}
