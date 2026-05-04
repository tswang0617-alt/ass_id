[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$PdfPath,
    [Parameter(Mandatory = $true)]
    [int]$PageNumber,
    [int]$Width = 3200,
    [string]$Language = "zh-Hant-TW"
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"
$OutputEncoding = [Text.UTF8Encoding]::new()
[Console]::OutputEncoding = [Text.UTF8Encoding]::new()
$script:WinRtReady = $false

function Normalize-Text {
    param([string]$Text)

    if ([string]::IsNullOrWhiteSpace($Text)) {
        return ""
    }

    $normalized = $Text.Normalize([Text.NormalizationForm]::FormKC)
    $normalized = $normalized -replace [char]0, ""
    $normalized = $normalized -replace "`r", ""
    $normalized = $normalized -replace "[`t ]+", " "
    $normalized = $normalized -replace "(?<=[\u4E00-\u9FFF])\s+(?=[\u4E00-\u9FFF])", ""
    return $normalized.Trim()
}

function Initialize-WinRtSupport {
    if ($script:WinRtReady) {
        return
    }

    Add-Type -AssemblyName System.Runtime.WindowsRuntime

    $script:StorageFileType = [Windows.Storage.StorageFile, Windows.Storage, ContentType=WindowsRuntime]
    $script:PdfDocumentType = [Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType=WindowsRuntime]
    $script:PdfPageRenderOptionsType = [Windows.Data.Pdf.PdfPageRenderOptions, Windows.Data.Pdf, ContentType=WindowsRuntime]
    $script:InMemoryRandomAccessStreamType = [Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType=WindowsRuntime]
    $script:BitmapDecoderType = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType=WindowsRuntime]
    $script:SoftwareBitmapType = [Windows.Graphics.Imaging.SoftwareBitmap, Windows.Graphics.Imaging, ContentType=WindowsRuntime]
    $script:OcrEngineType = [Windows.Media.Ocr.OcrEngine, Windows.Media.Ocr, ContentType=WindowsRuntime]
    $script:OcrResultType = [Windows.Media.Ocr.OcrResult, Windows.Media.Ocr, ContentType=WindowsRuntime]
    $script:LanguageType = [Windows.Globalization.Language, Windows.Globalization, ContentType=WindowsRuntime]

    $script:AsTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
        $_.Name -eq "AsTask" -and $_.IsGenericMethod -and $_.GetParameters().Count -eq 1
    } | Select-Object -First 1)

    $script:AsTaskNonGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
        $_.Name -eq "AsTask" -and -not $_.IsGenericMethod -and $_.GetParameters().Count -eq 1
    } | Select-Object -First 1)

    $script:WinRtReady = $true
}

function Await-WinRtAsync {
    param(
        $Operation,
        [Type]$ResultType
    )

    Initialize-WinRtSupport
    $task = $script:AsTaskGeneric.MakeGenericMethod($ResultType).Invoke($null, @($Operation))
    $task.Wait()
    return $task.Result
}

function Await-WinRtAction {
    param($Operation)

    Initialize-WinRtSupport
    $task = $script:AsTaskNonGeneric.Invoke($null, @($Operation))
    $task.Wait()
}

function Open-WinRtPdfDocument {
    param([string]$Path)

    Initialize-WinRtSupport
    $resolvedPath = (Resolve-Path -LiteralPath $Path).Path
    $file = Await-WinRtAsync ($script:StorageFileType::GetFileFromPathAsync($resolvedPath)) $script:StorageFileType
    return Await-WinRtAsync ($script:PdfDocumentType::LoadFromFileAsync($file)) $script:PdfDocumentType
}

function Get-RenderedSoftwareBitmapFromPdfDocumentPage {
    param(
        $PdfDocument,
        [int]$Number,
        [int]$RenderWidth
    )

    Initialize-WinRtSupport
    $page = $null
    try {
        $page = $PdfDocument.GetPage($Number - 1)
        $stream = [Activator]::CreateInstance($script:InMemoryRandomAccessStreamType)
        $renderOptions = [Activator]::CreateInstance($script:PdfPageRenderOptionsType)
        $renderOptions.DestinationWidth = $RenderWidth

        Await-WinRtAction ($page.RenderToStreamAsync($stream, $renderOptions))
        $null = $stream.Seek(0)

        $decoder = Await-WinRtAsync ($script:BitmapDecoderType::CreateAsync($stream)) $script:BitmapDecoderType
        return Await-WinRtAsync ($decoder.GetSoftwareBitmapAsync()) $script:SoftwareBitmapType
    }
    finally {
        if ($page -and ($page -is [System.IDisposable])) {
            $page.Dispose()
        }
    }
}

function Get-OcrTextFromBitmap {
    param($Bitmap)

    Initialize-WinRtSupport
    $language = [Activator]::CreateInstance($script:LanguageType, $Language)
    $engine = $script:OcrEngineType::TryCreateFromLanguage($language)
    if ($null -eq $engine) {
        $engine = $script:OcrEngineType::TryCreateFromUserProfileLanguages()
    }
    if ($null -eq $engine) {
        return ""
    }

    $ocrResult = Await-WinRtAsync ($engine.RecognizeAsync($Bitmap)) $script:OcrResultType
    return Normalize-Text $ocrResult.Text
}

$pdfDocument = $null
try {
    $pdfDocument = Open-WinRtPdfDocument -Path $PdfPath
    $bitmap = Get-RenderedSoftwareBitmapFromPdfDocumentPage -PdfDocument $pdfDocument -Number $PageNumber -RenderWidth $Width
    Get-OcrTextFromBitmap -Bitmap $bitmap
}
finally {
    if ($pdfDocument -and ($pdfDocument -is [System.IDisposable])) {
        $pdfDocument.Dispose()
    }
}
