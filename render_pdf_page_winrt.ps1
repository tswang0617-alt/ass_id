[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$PdfPath,

    [Parameter(Mandatory = $true)]
    [int]$PageNumber,

    [Parameter(Mandatory = $true)]
    [string]$OutputPath,

    [int]$Width = 6600
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"
$script:WinRtReady = $false

function Ensure-Directory {
    param([string]$Path)

    if ([string]::IsNullOrWhiteSpace($Path)) {
        return
    }

    if (-not (Test-Path -LiteralPath $Path)) {
        New-Item -ItemType Directory -Path $Path -Force | Out-Null
    }
}

function Initialize-WinRtSupport {
    if ($script:WinRtReady) {
        return
    }

    Add-Type -AssemblyName System.Runtime.WindowsRuntime

    $script:StorageFileType = [Windows.Storage.StorageFile, Windows.Storage, ContentType=WindowsRuntime]
    $script:StorageFolderType = [Windows.Storage.StorageFolder, Windows.Storage, ContentType=WindowsRuntime]
    $script:CreationCollisionOptionType = [Windows.Storage.CreationCollisionOption, Windows.Storage, ContentType=WindowsRuntime]
    $script:FileAccessModeType = [Windows.Storage.FileAccessMode, Windows.Storage, ContentType=WindowsRuntime]
    $script:PdfDocumentType = [Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType=WindowsRuntime]
    $script:PdfPageRenderOptionsType = [Windows.Data.Pdf.PdfPageRenderOptions, Windows.Data.Pdf, ContentType=WindowsRuntime]
    $script:InMemoryRandomAccessStreamType = [Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType=WindowsRuntime]
    $script:IRandomAccessStreamType = [Windows.Storage.Streams.IRandomAccessStream, Windows.Storage.Streams, ContentType=WindowsRuntime]
    $script:BitmapDecoderType = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType=WindowsRuntime]
    $script:BitmapEncoderType = [Windows.Graphics.Imaging.BitmapEncoder, Windows.Graphics.Imaging, ContentType=WindowsRuntime]
    $script:SoftwareBitmapType = [Windows.Graphics.Imaging.SoftwareBitmap, Windows.Graphics.Imaging, ContentType=WindowsRuntime]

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
    try {
        $task.Wait()
    }
    catch {
        if ($task.Exception) {
            throw ($task.Exception.Flatten().InnerExceptions | ForEach-Object { $_.Message }) -join " | "
        }
        throw
    }
    return $task.Result
}

function Await-WinRtAction {
    param($Operation)

    Initialize-WinRtSupport
    $task = $script:AsTaskNonGeneric.Invoke($null, @($Operation))
    try {
        $task.Wait()
    }
    catch {
        if ($task.Exception) {
            throw ($task.Exception.Flatten().InnerExceptions | ForEach-Object { $_.Message }) -join " | "
        }
        throw
    }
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
        [int]$Page,
        [int]$DestinationWidth
    )

    Initialize-WinRtSupport
    $pdfPage = $null

    try {
        $pdfPage = $PdfDocument.GetPage($Page - 1)
        $stream = [Activator]::CreateInstance($script:InMemoryRandomAccessStreamType)
        $renderOptions = [Activator]::CreateInstance($script:PdfPageRenderOptionsType)
        $renderOptions.DestinationWidth = $DestinationWidth

        Await-WinRtAction ($pdfPage.RenderToStreamAsync($stream, $renderOptions))
        $null = $stream.Seek(0)

        $decoder = Await-WinRtAsync ($script:BitmapDecoderType::CreateAsync($stream)) $script:BitmapDecoderType
        return Await-WinRtAsync ($decoder.GetSoftwareBitmapAsync()) $script:SoftwareBitmapType
    }
    finally {
        if ($pdfPage -and ($pdfPage -is [System.IDisposable])) {
            $pdfPage.Dispose()
        }
    }
}

function Save-SoftwareBitmapAsPng {
    param(
        $Bitmap,
        [string]$Path
    )

    Initialize-WinRtSupport
    $outputParent = Split-Path -Parent $Path
    Ensure-Directory $outputParent

    $folder = Await-WinRtAsync ($script:StorageFolderType::GetFolderFromPathAsync((Resolve-Path -LiteralPath $outputParent).Path)) $script:StorageFolderType
    $outputFile = Await-WinRtAsync ($folder.CreateFileAsync((Split-Path -Leaf $Path), $script:CreationCollisionOptionType::ReplaceExisting)) $script:StorageFileType
    $outStream = $null

    try {
        $outStream = Await-WinRtAsync ($outputFile.OpenAsync($script:FileAccessModeType::ReadWrite)) $script:IRandomAccessStreamType
        $encoder = Await-WinRtAsync ($script:BitmapEncoderType::CreateAsync($script:BitmapEncoderType::PngEncoderId, $outStream)) $script:BitmapEncoderType
        $encoder.SetSoftwareBitmap($Bitmap)
        Await-WinRtAction ($encoder.FlushAsync())
    }
    finally {
        if ($outStream -and ($outStream -is [System.IDisposable])) {
            $outStream.Dispose()
        }
    }

    return $outputFile.Path
}

$document = Open-WinRtPdfDocument -Path $PdfPath
try {
    if ($PageNumber -lt 1 -or $PageNumber -gt [int]$document.PageCount) {
        throw "Page $PageNumber outside PDF range 1-$($document.PageCount)."
    }

    $bitmap = Get-RenderedSoftwareBitmapFromPdfDocumentPage -PdfDocument $document -Page $PageNumber -DestinationWidth $Width
    Save-SoftwareBitmapAsPng -Bitmap $bitmap -Path $OutputPath
}
finally {
    if ($document -and ($document -is [System.IDisposable])) {
        $document.Dispose()
    }
}
