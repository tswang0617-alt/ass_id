[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$ImagePath,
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
    $script:FileAccessModeType = [Windows.Storage.FileAccessMode, Windows.Storage, ContentType=WindowsRuntime]
    $script:IRandomAccessStreamType = [Windows.Storage.Streams.IRandomAccessStream, Windows.Storage.Streams, ContentType=WindowsRuntime]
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

function Get-SoftwareBitmapFromImage {
    param([string]$Path)

    Initialize-WinRtSupport
    $resolvedPath = (Resolve-Path -LiteralPath $Path).Path
    $file = Await-WinRtAsync ($script:StorageFileType::GetFileFromPathAsync($resolvedPath)) $script:StorageFileType
    $stream = $null
    try {
        $stream = Await-WinRtAsync ($file.OpenAsync($script:FileAccessModeType::Read)) $script:IRandomAccessStreamType
        $decoder = Await-WinRtAsync ($script:BitmapDecoderType::CreateAsync($stream)) $script:BitmapDecoderType
        return Await-WinRtAsync ($decoder.GetSoftwareBitmapAsync()) $script:SoftwareBitmapType
    }
    finally {
        if ($stream -and ($stream -is [System.IDisposable])) {
            $stream.Dispose()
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

$bitmap = Get-SoftwareBitmapFromImage -Path $ImagePath
Get-OcrTextFromBitmap -Bitmap $bitmap
