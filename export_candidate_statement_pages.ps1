[CmdletBinding()]
param(
    [string]$RootPath = ".",
    [string]$Year = "2024",
    [int]$SampleSize = 0,
    [int]$TailPages = 40,
    [string]$OutputRoot = ".\\candidate_statement_pages",
    [string]$ManifestPath = ".\\candidate_statement_pages_manifest.csv",
    [string]$PdfToTextPath = "C:\Program Files\Git\mingw64\bin\pdftotext.exe",
    [string]$ReferenceWorkbookPath = "D:\esggenplus_reports\esggenplus_list_2324_rev.xlsx",
    [string]$OnlyTickersCsvPath = "",
    [switch]$OcrAllTailWhenExpected,
    [int]$ExpansionRounds = 2,
    [int]$ImageWidth = 3200
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"
$script:WinRtReady = $false

if (-not (Test-Path -LiteralPath $PdfToTextPath)) {
    throw "pdftotext not found: $PdfToTextPath"
}

$reAppendix = '(?:\u9644\u9304|\u9644\u4EF6|appendix|appendices)'
$reGriIndex = '(?:GRI\s*(?:\u5167\u5BB9)?\u7D22\u5F15|GRI\s*content\s*index|GRI\s*index|\u4E0A\u5E02\u516C\u53F8\u7DE8\u88FD\u8207\u7533\u5831\u6C38\u7E8C\u5831\u544A\u66F8\u4F5C\u696D\u8FA6\u6CD5|\u4E0A\u5E02\u4E0A\u6ADB\u516C\u53F8\u6C23\u5019\u76F8\u95DC\u8CC7\u8A0A|\u6C38\u7E8C\u7D93\u6FDF\u6D3B\u52D5\u8A8D\u5B9A\u53C3\u8003\u6307\u5F15)'
$reStatement = '(?:\u78BA\u4FE1\u8072\u660E|\u4FDD\u8B49\u8072\u660E|\u8A8D\u8B49\u8072\u660E|\u67E5\u8B49\u8072\u660E|\u9A57\u8B49\u8072\u660E|\u7B2C\u4E09\u65B9(?:\u78BA\u4FE1|\u4FDD\u8B49|\u8A8D\u8B49|\u67E5\u8B49|\u9A57\u8B49)(?:\u8072\u660E|\u5831\u544A)\u66F8?|\u7368\u7ACB\u4FDD\u8B49\u610F\u898B|\u7368\u7ACB(?:\u78BA\u4FE1|\u4FDD\u8B49|\u9A57\u8B49|\u67E5\u8B49)(?:\u8072\u660E|\u5831\u544A)|\u6703\u8A08\u5E2B(?:\u6709\u9650)?\u78BA\u4FE1\u5831\u544A\u66F8?|\u6703\u8A08\u5E2B\u78BA\u4FE1\u5831\u544A|\u6709\u9650\u78BA\u4FE1\u5831\u544A(?:\u66F8)?|assurance statement|verification statement|limited assurance report|independent assurance|AA1000|ISAE\s*3000)'
$reThirdPartyStatement = '(?:\u7B2C\u4E09\u65B9(?:\u78BA\u4FE1|\u4FDD\u8B49|\u8A8D\u8B49|\u67E5\u8B49|\u9A57\u8B49)(?:\u8072\u660E|\u5831\u544A)\u66F8?|\u7368\u7ACB(?:\u78BA\u4FE1|\u4FDD\u8B49|\u9A57\u8B49|\u67E5\u8B49)(?:\u8072\u660E|\u5831\u544A)|assurance statement|verification statement|limited assurance report|independent assurance)'
$reAccountantStatement = '(?:\u6703\u8A08\u5E2B(?:\u6709\u9650)?\u78BA\u4FE1\u5831\u544A\u66F8?|\u6703\u8A08\u5E2B\u78BA\u4FE1\u5831\u544A|\u6703\u8A08\u5E2B(?:\u6709\u9650)?\u78BA\u4FE1|\u6709\u9650\u78BA\u4FE1\u5831\u544A(?:\u66F8)?)'
$reAssurance = '(?:\u78BA\u4FE1|\u4FDD\u8B49|\u8A8D\u8B49|\u67E5\u8B49|\u9A57\u8B49|\u8072\u660E|assurance|verification|certificate|statement)'
$reProvider = '(?:SGS|BSI|DNV|Bureau Veritas|TUV|KPMG|PwC|Deloitte|EY|AFNOR|AFAQ|ARES|GREAT|\u53F0\u7063\u6AA2\u9A57\u79D1\u6280|\u82F1\u570B\u6A19\u6E96\u5354\u6703|\u52E4\u696D\u773E\u4FE1|\u8CC7\u8AA0|\u5B89\u4FAF\u5EFA\u696D|\u5B89\u6C38|\u6CD5\u6A19\u570B\u969B|\u4E9E\u745E\u4ED5|\u827E\u6CD5\u8AFE|\u683C\u745E)'
$reSignature = '(?:Signed:|signed:|For and on behalf of|Business Assurance Director|\u7C3D\u7F72|\u7C3D\u540D|\u4EE3\u8868\u4EBA)'
$reDisclosureCode = '(?:GRI\s*)?\b\d{1,3}\s*[-–—‐‑‒―一]\s*\d{1,2}\b'
$script:ProviderAliasMap = @(
    @{ Pattern = 'BSI|\u82F1\u570B\u6A19\u6E96\u5354\u6703'; Aliases = @('BSI') }
    @{ Pattern = 'SGS|\u53F0\u7063\u6AA2\u9A57\u79D1\u6280'; Aliases = @('SGS') }
    @{ Pattern = 'DNV'; Aliases = @('DNV') }
    @{ Pattern = 'Bureau\s*Veritas|\u6CD5\u6A19\u570B\u969B'; Aliases = @('Bureau Veritas') }
    @{ Pattern = 'TUV|T\u00DCV'; Aliases = @('TUV') }
    @{ Pattern = 'Deloitte|\u52E4\u696D\u773E\u4FE1'; Aliases = @('Deloitte') }
    @{ Pattern = 'PwC|\u8CC7\u8AA0'; Aliases = @('PwC') }
    @{ Pattern = 'KPMG|\u5B89\u4FAF\u5EFA\u696D'; Aliases = @('KPMG') }
    @{ Pattern = 'EY|\u5B89\u6C38'; Aliases = @('EY') }
    @{ Pattern = 'BDO|\u7ACB\u672C\u53F0\u7063'; Aliases = @('BDO') }
    @{ Pattern = 'Reanda|\u5229\u5B89\u9054\u5E73\u548C'; Aliases = @('Reanda') }
    @{ Pattern = 'Grant\s*Thornton|\u6B63\u5927'; Aliases = @('Grant Thornton') }
    @{ Pattern = 'Crowe|\u570B\u5BCC\u6D69\u83EF'; Aliases = @('Crowe') }
    @{ Pattern = 'DQS|\u512A\u9E97'; Aliases = @('DQS') }
    @{ Pattern = 'CTI|\u83EF\u6E2C'; Aliases = @('CTI') }
    @{ Pattern = 'AFNOR|AFAQ|\u6CD5\u6A19|\u827E\u6CD5\u8AFE'; Aliases = @('AFNOR', 'AFAQ') }
    @{ Pattern = 'ARES|\u4E9E\u745E\u4ED5'; Aliases = @('ARES', '\u4E9E\u745E\u4ED5') }
    @{ Pattern = 'GREAT|\u683C\u745E'; Aliases = @('GREAT', '\u683C\u745E') }
    @{ Pattern = '\u79C9\u627F\u806F\u5408\u6703\u8A08\u5E2B\u4E8B\u52D9\u6240'; Aliases = @() }
)

function Ensure-Directory {
    param([string]$Path)

    if ([string]::IsNullOrWhiteSpace($Path)) {
        return
    }

    if (-not (Test-Path -LiteralPath $Path)) {
        New-Item -ItemType Directory -Path $Path | Out-Null
    }
}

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

function Get-SafeFileStem {
    param([string]$Text)

    $safe = $Text -replace '[<>:"/\\|?*]', "_"
    $safe = $safe -replace '\s+', "_"
    $safe = $safe -replace '_+', "_"
    return $safe.Trim('_')
}

function Normalize-CompanyName {
    param([string]$Text)

    $normalized = Normalize-Text $Text
    if ([string]::IsNullOrWhiteSpace($normalized)) {
        return ""
    }

    $normalized = $normalized -replace '\u81FA', ([string][char]0x53F0)
    $normalized = $normalized -replace '\u80A1\u4EFD\u6709\u9650\u516C\u53F8|\u6709\u9650\u516C\u53F8|\u516C\u53F8', ''
    $normalized = $normalized -replace '[\s\-_()\[\],./\uFF08\uFF09\u3010\u3011\uFF0C]+', ''
    return $normalized.Trim()
}

function Normalize-Ticker {
    param([string]$Text)

    if ([string]::IsNullOrWhiteSpace($Text)) {
        return ""
    }

    $digits = ($Text -replace '[^\d]', '').TrimStart('0')
    if ([string]::IsNullOrWhiteSpace($digits)) {
        return ""
    }

    if ($digits.Length -ge 4) {
        return $digits
    }

    return $digits.PadLeft(4, '0')
}

function Get-XlsxCellText {
    param(
        $Cell,
        [string[]]$SharedStrings
    )

    if ($null -eq $Cell) {
        return ""
    }

    $valueProperty = $Cell.PSObject.Properties['v']
    if ($Cell.t -eq 's' -and $null -ne $valueProperty -and $null -ne $valueProperty.Value) {
        return Normalize-Text $SharedStrings[[int]$valueProperty.Value]
    }

    $inlineStringProperty = $Cell.PSObject.Properties['is']
    if ($null -ne $inlineStringProperty -and $null -ne $inlineStringProperty.Value -and $null -ne $inlineStringProperty.Value.t) {
        return Normalize-Text ([string]$inlineStringProperty.Value.t)
    }

    if ($null -ne $valueProperty -and $null -ne $valueProperty.Value) {
        return Normalize-Text ([string]$valueProperty.Value)
    }

    return ""
}

function Add-AssuranceReferenceKey {
    param(
        [hashtable]$Lookup,
        [string]$Key,
        $Reference
    )

    if ([string]::IsNullOrWhiteSpace($Key)) {
        return
    }

    if (-not $Lookup.ContainsKey($Key)) {
        $Lookup[$Key] = $Reference
    }
}

function Import-AssuranceReferenceWorkbook {
    param([string]$WorkbookPath)

    $lookup = @{}
    if ([string]::IsNullOrWhiteSpace($WorkbookPath) -or -not (Test-Path -LiteralPath $WorkbookPath)) {
        return $lookup
    }

    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem

    $fileStream = [System.IO.File]::Open($WorkbookPath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    $zip = $null

    try {
        $zip = New-Object System.IO.Compression.ZipArchive($fileStream, [System.IO.Compression.ZipArchiveMode]::Read, $false)
        $sharedStringsEntry = $zip.Entries | Where-Object { $_.FullName -eq 'xl/sharedStrings.xml' } | Select-Object -First 1
        $sheetEntry = $zip.Entries | Where-Object { $_.FullName -eq 'xl/worksheets/sheet1.xml' } | Select-Object -First 1
        if ($null -eq $sheetEntry) {
            return $lookup
        }

        $sharedStrings = @()
        if ($null -ne $sharedStringsEntry) {
            $sharedReader = New-Object System.IO.StreamReader($sharedStringsEntry.Open())
            try {
                [xml]$sharedXml = $sharedReader.ReadToEnd()
            }
            finally {
                $sharedReader.Dispose()
            }

            $sharedStrings = @($sharedXml.sst.si | ForEach-Object {
                if ($_.t) {
                    Normalize-Text ([string]$_.t)
                }
                else {
                    Normalize-Text ((@($_.r | ForEach-Object { [string]$_.t }) -join ''))
                }
            })
        }

        $sheetReader = New-Object System.IO.StreamReader($sheetEntry.Open())
        try {
            [xml]$sheetXml = $sheetReader.ReadToEnd()
        }
        finally {
            $sheetReader.Dispose()
        }

        $rows = @($sheetXml.worksheet.sheetData.row)
        if ($rows.Count -le 1) {
            return $lookup
        }

        foreach ($row in $rows[1..($rows.Count - 1)]) {
            $rowMap = @{}
            foreach ($cell in @($row.c)) {
                $columnLetter = ([regex]::Match($cell.r, '[A-Z]+')).Value
                $rowMap[$columnLetter] = Get-XlsxCellText -Cell $cell -SharedStrings $sharedStrings
            }

            $reportYear = Normalize-Text $rowMap['A']
            $ticker = Normalize-Ticker $rowMap['C']
            $companyName = Normalize-Text $rowMap['D']
            $companyShort = Normalize-Text $rowMap['E']
            $thirdPartyProvider = Normalize-Text $rowMap['M']
            $accountantProvider = Normalize-Text $rowMap['O']

            if ([string]::IsNullOrWhiteSpace($reportYear) -or ([string]::IsNullOrWhiteSpace($companyName) -and [string]::IsNullOrWhiteSpace($companyShort))) {
                continue
            }

            $reference = [pscustomobject]@{
                ReportYear = $reportYear
                Ticker = $ticker
                CompanyName = $companyName
                CompanyShort = $companyShort
                NormalizedCompanyName = Normalize-CompanyName $companyName
                NormalizedCompanyShort = Normalize-CompanyName $companyShort
                ThirdPartyProvider = $thirdPartyProvider
                AccountantProvider = $accountantProvider
            }

            Add-AssuranceReferenceKey -Lookup $lookup -Key ("{0}|ticker|{1}" -f $reportYear, $ticker) -Reference $reference
            Add-AssuranceReferenceKey -Lookup $lookup -Key ("{0}|company|{1}" -f $reportYear, $reference.NormalizedCompanyName) -Reference $reference
            Add-AssuranceReferenceKey -Lookup $lookup -Key ("{0}|company|{1}" -f $reportYear, $reference.NormalizedCompanyShort) -Reference $reference
        }
    }
    finally {
        if ($zip -ne $null) {
            $zip.Dispose()
        }
        if ($fileStream -ne $null) {
            $fileStream.Dispose()
        }
    }

    return $lookup
}

function Get-ProviderAliases {
    param([string]$ProviderText)

    $aliases = New-Object System.Collections.Generic.List[string]
    $normalized = Normalize-Text $ProviderText
    $addedMappedAlias = $false
    if ([string]::IsNullOrWhiteSpace($normalized)) {
        return @()
    }

    $aliases.Add($normalized) | Out-Null
    foreach ($mapping in $script:ProviderAliasMap) {
        if ($normalized -match $mapping.Pattern) {
            foreach ($alias in $mapping.Aliases) {
                $aliasText = Normalize-Text $alias
                if (-not [string]::IsNullOrWhiteSpace($aliasText) -and -not $aliases.Contains($aliasText)) {
                    $aliases.Add($aliasText) | Out-Null
                    $addedMappedAlias = $true
                }
            }
        }
    }

    if (-not $addedMappedAlias -and $normalized -notmatch '[A-Za-z]') {
        foreach ($match in @([regex]::Matches($normalized, '[\u4E00-\u9FFF]{2,6}'))) {
            $segment = Normalize-Text $match.Value
            if ([string]::IsNullOrWhiteSpace($segment)) {
                continue
            }

            foreach ($length in 2..([Math]::Min(4, $segment.Length))) {
                $prefix = $segment.Substring(0, $length)
                if (-not $aliases.Contains($prefix)) {
                    $aliases.Add($prefix) | Out-Null
                }
            }
        }
    }

    return @($aliases | Sort-Object -Unique)
}

function Test-ContainsAlias {
    param(
        [string]$Text,
        [string[]]$Aliases
    )

    if ([string]::IsNullOrWhiteSpace($Text) -or $null -eq $Aliases) {
        return $false
    }

    foreach ($alias in @($Aliases)) {
        if ([string]::IsNullOrWhiteSpace($alias)) {
            continue
        }
        if ($Text -match [regex]::Escape($alias)) {
            return $true
        }
    }

    return $false
}

function Get-ExpectedAssuranceInfo {
    param(
        [hashtable]$Lookup,
        [string]$ReportYear,
        [string]$Ticker,
        [string]$Company
    )

    $reference = $null
    $normalizedTicker = Normalize-Ticker $Ticker
    $normalizedCompany = Normalize-CompanyName $Company
    $matchKey = ""

    foreach ($key in @(
        ("{0}|ticker|{1}" -f $ReportYear, $normalizedTicker),
        ("{0}|company|{1}" -f $ReportYear, $normalizedCompany)
    )) {
        if ($Lookup.ContainsKey($key)) {
            $reference = $Lookup[$key]
            $matchKey = $key
            break
        }
    }

    if ($null -eq $reference) {
        return [pscustomobject]@{
            HasExpectedAssurance = $false
            HasThirdPartyAssurance = $false
            HasAccountantAssurance = $false
            ThirdPartyProvider = ""
            AccountantProvider = ""
            ThirdPartyAliases = @()
            AccountantAliases = @()
            ProviderAliases = @()
            ReferenceCompanyName = ""
            ReferenceCompanyShort = ""
            MatchKey = ""
        }
    }

    $thirdPartyAliases = @(Get-ProviderAliases -ProviderText $reference.ThirdPartyProvider)
    $accountantAliases = @(Get-ProviderAliases -ProviderText $reference.AccountantProvider)
    $providerAliases = @($thirdPartyAliases + $accountantAliases | Sort-Object -Unique)

    return [pscustomobject]@{
        HasExpectedAssurance = (-not [string]::IsNullOrWhiteSpace($reference.ThirdPartyProvider)) -or (-not [string]::IsNullOrWhiteSpace($reference.AccountantProvider))
        HasThirdPartyAssurance = -not [string]::IsNullOrWhiteSpace($reference.ThirdPartyProvider)
        HasAccountantAssurance = -not [string]::IsNullOrWhiteSpace($reference.AccountantProvider)
        ThirdPartyProvider = $reference.ThirdPartyProvider
        AccountantProvider = $reference.AccountantProvider
        ThirdPartyAliases = $thirdPartyAliases
        AccountantAliases = $accountantAliases
        ProviderAliases = $providerAliases
        ReferenceCompanyName = $reference.CompanyName
        ReferenceCompanyShort = $reference.CompanyShort
        MatchKey = $matchKey
    }
}

function Import-TickerFilter {
    param([string]$CsvPath)

    $lookup = @{}
    if ([string]::IsNullOrWhiteSpace($CsvPath) -or -not (Test-Path -LiteralPath $CsvPath)) {
        return $lookup
    }

    foreach ($row in @(Import-Csv -LiteralPath $CsvPath)) {
        $ticker = ""
        foreach ($columnName in @('ticker', '公司代碼')) {
            if ($row.PSObject.Properties[$columnName]) {
                $ticker = Normalize-Ticker $row.$columnName
                if (-not [string]::IsNullOrWhiteSpace($ticker)) {
                    break
                }
            }
        }

        if (-not [string]::IsNullOrWhiteSpace($ticker)) {
            $lookup[$ticker] = $true
        }
    }

    return $lookup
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
    param([string]$PdfPath)

    Initialize-WinRtSupport
    $resolvedPath = (Resolve-Path -LiteralPath $PdfPath).Path
    $file = Await-WinRtAsync ($script:StorageFileType::GetFileFromPathAsync($resolvedPath)) $script:StorageFileType
    return Await-WinRtAsync ($script:PdfDocumentType::LoadFromFileAsync($file)) $script:PdfDocumentType
}

function Get-RenderedSoftwareBitmapFromPdfDocumentPage {
    param(
        $PdfDocument,
        [int]$PageNumber,
        [int]$Width
    )

    Initialize-WinRtSupport
    $page = $null

    try {
        $page = $PdfDocument.GetPage($PageNumber - 1)
        $stream = [Activator]::CreateInstance($script:InMemoryRandomAccessStreamType)
        $renderOptions = [Activator]::CreateInstance($script:PdfPageRenderOptionsType)
        $renderOptions.DestinationWidth = $Width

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

function Save-SoftwareBitmapAsPng {
    param(
        $Bitmap,
        [string]$OutputPath
    )

    Initialize-WinRtSupport
    $outputParent = Split-Path -Parent $OutputPath
    Ensure-Directory $outputParent

    $folder = Await-WinRtAsync ($script:StorageFolderType::GetFolderFromPathAsync((Resolve-Path -LiteralPath $outputParent).Path)) $script:StorageFolderType
    $outputFile = Await-WinRtAsync ($folder.CreateFileAsync((Split-Path -Leaf $OutputPath), $script:CreationCollisionOptionType::ReplaceExisting)) $script:StorageFileType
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

function Get-OcrTextFromBitmap {
    param($Bitmap)

    Initialize-WinRtSupport
    $language = [Activator]::CreateInstance($script:LanguageType, "zh-Hant-TW")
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

function Get-OcrTextFromPdfDocumentPage {
    param(
        $PdfDocument,
        [int]$PageNumber,
        [int]$Width = 2600
    )

    try {
        $bitmap = Get-RenderedSoftwareBitmapFromPdfDocumentPage -PdfDocument $PdfDocument -PageNumber $PageNumber -Width $Width
        return Get-OcrTextFromBitmap -Bitmap $bitmap
    }
    catch {
        return ""
    }
}

function Get-PdfPages {
    param(
        [string]$PdfPath,
        [string]$PdfToTextPath,
        [int]$ActualPageCount = 0
    )

    $savedErrorActionPreference = $ErrorActionPreference
    $raw = $null
    try {
        $ErrorActionPreference = "Continue"
        $raw = & $PdfToTextPath -layout $PdfPath - 2>$null
        $exitCode = $LASTEXITCODE
    }
    finally {
        $ErrorActionPreference = $savedErrorActionPreference
    }

    if ($exitCode -ne 0 -and (-not $raw)) {
        throw "pdftotext failed for $PdfPath"
    }

    $joined = ($raw -join "`n")
    $pages = @($joined -split [char]12 | ForEach-Object { Normalize-Text $_ })

    if ($ActualPageCount -gt 0) {
        while ($pages.Count -gt $ActualPageCount -and $pages.Count -gt 0 -and [string]::IsNullOrWhiteSpace($pages[$pages.Count - 1])) {
            $pages = if ($pages.Count -gt 1) { @($pages[0..($pages.Count - 2)]) } else { @() }
        }

        if ($pages.Count -gt $ActualPageCount) {
            $pages = @($pages[0..($ActualPageCount - 1)])
        }

        while ($pages.Count -lt $ActualPageCount) {
            $pages += ""
        }
    }

    return $pages
}

function Get-PageSignals {
    param(
        [string]$Text,
        $ExpectedInfo
    )

    $disclosureCodeCount = ([regex]::Matches($Text, $reDisclosureCode)).Count
    $hasAppendix = $Text -match $reAppendix
    $hasGriIndex = $Text -match $reGriIndex
    $hasStatement = $Text -match $reStatement
    $hasThirdPartyTitle = $Text -match $reThirdPartyStatement
    $hasAccountantTitle = $Text -match $reAccountantStatement
    $hasAssurance = $Text -match $reAssurance
    $hasProvider = $Text -match $reProvider
    $hasSignature = $Text -match $reSignature
    $hasExpectedProvider = $false
    $hasExpectedThirdPartyProvider = $false
    $hasExpectedAccountantProvider = $false
    $expectedHasAssurance = $false

    if ($null -ne $ExpectedInfo) {
        $expectedHasAssurance = [bool]$ExpectedInfo.HasExpectedAssurance
        $hasExpectedProvider = Test-ContainsAlias -Text $Text -Aliases $ExpectedInfo.ProviderAliases
        $hasExpectedThirdPartyProvider = Test-ContainsAlias -Text $Text -Aliases $ExpectedInfo.ThirdPartyAliases
        $hasExpectedAccountantProvider = Test-ContainsAlias -Text $Text -Aliases $ExpectedInfo.AccountantAliases
    }

    $isGriTableOnly = $hasGriIndex -and $disclosureCodeCount -ge 4 -and -not $hasStatement -and -not $hasProvider -and -not $hasExpectedProvider -and -not $hasThirdPartyTitle -and -not $hasAccountantTitle

    $score = 0
    if ($hasAppendix) { $score += 1 }
    if ($hasGriIndex) { $score += 1 }
    if ($hasAssurance) { $score += 2 }
    if ($hasStatement) { $score += 5 }
    if ($hasThirdPartyTitle) { $score += 3 }
    if ($hasAccountantTitle) { $score += 3 }
    if ($hasProvider) { $score += 2 }
    if ($hasSignature) { $score += 2 }
    if ($hasExpectedProvider) { $score += 3 }
    if ($hasExpectedThirdPartyProvider) { $score += 1 }
    if ($hasExpectedAccountantProvider) { $score += 1 }
    if ($expectedHasAssurance -and ($hasAssurance -or $hasStatement)) { $score += 1 }
    if ($isGriTableOnly) { $score -= 5 }

    return [pscustomobject]@{
        HasAppendix = $hasAppendix
        HasGriIndex = $hasGriIndex
        HasStatement = $hasStatement
        HasThirdPartyTitle = $hasThirdPartyTitle
        HasAccountantTitle = $hasAccountantTitle
        HasAssurance = $hasAssurance
        HasProvider = $hasProvider
        HasSignature = $hasSignature
        HasExpectedProvider = $hasExpectedProvider
        HasExpectedThirdPartyProvider = $hasExpectedThirdPartyProvider
        HasExpectedAccountantProvider = $hasExpectedAccountantProvider
        DisclosureCodeCount = $disclosureCodeCount
        IsGriTableOnly = $isGriTableOnly
        Score = $score
    }
}

function Add-CandidatePage {
    param(
        [hashtable]$Bucket,
        [int]$PageNumber,
        [int]$TriggerPage,
        [string]$Reason,
        [int]$Score,
        [string]$Excerpt,
        [string]$Keywords
    )

    if (-not $Bucket.ContainsKey($PageNumber)) {
        $Bucket[$PageNumber] = [ordered]@{
            CandidatePage = $PageNumber
            TriggerPages = New-Object System.Collections.Generic.List[string]
            Reasons = New-Object System.Collections.Generic.List[string]
            MaxScore = $Score
            Excerpt = $Excerpt
            Keywords = New-Object System.Collections.Generic.List[string]
        }
    }

    $entry = $Bucket[$PageNumber]
    if (-not $entry.TriggerPages.Contains([string]$TriggerPage)) {
        $entry.TriggerPages.Add([string]$TriggerPage) | Out-Null
    }
    if (-not $entry.Reasons.Contains($Reason)) {
        $entry.Reasons.Add($Reason) | Out-Null
    }
    if ($Score -gt $entry.MaxScore) {
        $entry.MaxScore = $Score
        if (-not [string]::IsNullOrWhiteSpace($Excerpt)) {
            $entry.Excerpt = $Excerpt
        }
    }

    foreach ($keyword in ($Keywords -split '\|')) {
        if ([string]::IsNullOrWhiteSpace($keyword)) {
            continue
        }
        if (-not $entry.Keywords.Contains($keyword)) {
            $entry.Keywords.Add($keyword) | Out-Null
        }
    }
}

function Get-KeywordSummary {
    param($Signals)

    $parts = New-Object System.Collections.Generic.List[string]
    if ($Signals.HasAppendix) { $parts.Add("appendix") | Out-Null }
    if ($Signals.HasGriIndex) { $parts.Add("gri_index") | Out-Null }
    if ($Signals.HasStatement) { $parts.Add("statement") | Out-Null }
    if ($Signals.HasThirdPartyTitle) { $parts.Add("third_party_title") | Out-Null }
    if ($Signals.HasAccountantTitle) { $parts.Add("accountant_title") | Out-Null }
    if ($Signals.HasAssurance) { $parts.Add("assurance") | Out-Null }
    if ($Signals.HasProvider) { $parts.Add("provider") | Out-Null }
    if ($Signals.HasSignature) { $parts.Add("signature") | Out-Null }
    if ($Signals.HasExpectedProvider) { $parts.Add("expected_provider") | Out-Null }
    return ($parts -join "|")
}

function Get-PageAnalysis {
    param(
        [string[]]$Pages,
        [int]$PageNo,
        $PdfDocument,
        $ExpectedInfo,
        [int]$OcrWidth = 2600,
        [bool]$ForceOcr = $false
    )

    $pageText = if ($PageNo -ge 1 -and $PageNo -le $Pages.Count) { $Pages[$PageNo - 1] } else { "" }
    $analysisText = $pageText
    $usedOcr = $false

    if ($ForceOcr -or [string]::IsNullOrWhiteSpace($analysisText) -or $analysisText.Length -lt 120) {
        $ocrText = Get-OcrTextFromPdfDocumentPage -PdfDocument $PdfDocument -PageNumber $PageNo -Width $OcrWidth
        if (-not [string]::IsNullOrWhiteSpace($ocrText) -and ($ForceOcr -or $ocrText.Length -ge $analysisText.Length)) {
            $analysisText = $ocrText
            $usedOcr = $true
        }
    }

    $signals = Get-PageSignals -Text $analysisText -ExpectedInfo $ExpectedInfo
    $keywords = Get-KeywordSummary -Signals $signals
    $excerpt = ($analysisText -replace '\s+', ' ').Trim()
    if ($excerpt.Length -gt 500) {
        $excerpt = $excerpt.Substring(0, 500)
    }

    return [pscustomobject]@{
        Text = $analysisText
        Signals = $signals
        Keywords = $keywords
        Excerpt = $excerpt
        UsedOcr = $usedOcr
    }
}

function Test-ShouldAddNeighborCandidate {
    param(
        $Signals,
        [int]$Round
    )

    $hasBodyCue = $Signals.HasStatement -or $Signals.HasThirdPartyTitle -or $Signals.HasAccountantTitle
    $hasStrongEvidence = $Signals.HasProvider -or $Signals.HasExpectedProvider -or $Signals.HasSignature
    $hasContinuationCue = $Signals.HasAssurance -or $hasBodyCue

    if ($Signals.IsGriTableOnly) {
        return $false
    }

    if ($hasBodyCue -and ($hasStrongEvidence -or $Signals.Score -ge 6)) {
        return $true
    }

    if ($hasStrongEvidence -and $hasContinuationCue) {
        return $true
    }

    if ($Round -ge 2 -and $Signals.Score -ge 6 -and $hasContinuationCue) {
        return $true
    }

    return $false
}

function Expand-CandidatePagesWithOcr {
    param(
        [hashtable]$Bucket,
        [string[]]$Pages,
        $PdfDocument,
        [int]$StartPage,
        [int]$PageCount,
        $ExpectedInfo,
        [int]$Rounds = 2
    )

    if ($Bucket.Count -eq 0 -or $Rounds -le 0) {
        return
    }

    for ($round = 1; $round -le $Rounds; $round++) {
        $addedAny = $false
        $seedPages = @($Bucket.Keys | ForEach-Object { [int]$_ } | Sort-Object -Unique)

        foreach ($seedPage in $seedPages) {
            foreach ($neighborPage in @(($seedPage - 1), ($seedPage + 1))) {
                if ($neighborPage -lt $StartPage -or $neighborPage -gt $PageCount) {
                    continue
                }
                if ($Bucket.ContainsKey($neighborPage)) {
                    continue
                }

                $analysis = Get-PageAnalysis -Pages $Pages -PageNo $neighborPage -PdfDocument $PdfDocument -ExpectedInfo $ExpectedInfo -OcrWidth 2600
                if (-not (Test-ShouldAddNeighborCandidate -Signals $analysis.Signals -Round $round)) {
                    continue
                }

                $reason = if ($analysis.UsedOcr) { "ocr_neighbor_round_$round" } else { "neighbor_round_$round" }
                Add-CandidatePage -Bucket $Bucket -PageNumber $neighborPage -TriggerPage $seedPage -Reason $reason -Score $analysis.Signals.Score -Excerpt $analysis.Excerpt -Keywords $analysis.Keywords
                $addedAny = $true
            }
        }

        if (-not $addedAny) {
            break
        }
    }
}

function Add-BackfillPagesFromStrongSeeds {
    param(
        [hashtable]$Bucket,
        [string[]]$Pages,
        $PdfDocument,
        [int]$StartPage,
        [int]$PageCount,
        $ExpectedInfo,
        [int]$Rounds = 2
    )

    if ($Bucket.Count -eq 0 -or $Rounds -le 0) {
        return
    }

    $seedPages = @($Bucket.Keys | ForEach-Object { [int]$_ } | Sort-Object -Unique)
    foreach ($seedPage in $seedPages) {
        $seedEntry = $Bucket[$seedPage]
        $seedKeywords = @($seedEntry.Keywords)
        $seedReasons = @($seedEntry.Reasons)
        $isStrongSeed = (
            $seedKeywords -contains 'provider' -or
            $seedKeywords -contains 'expected_provider' -or
            $seedKeywords -contains 'signature' -or
            $seedKeywords -contains 'third_party_title' -or
            $seedKeywords -contains 'accountant_title'
        )
        $isOcrSeed = @($seedReasons | Where-Object { $_ -like 'ocr_*' }).Count -gt 0

        if (-not $isStrongSeed -or -not $isOcrSeed) {
            continue
        }

        for ($offset = 1; $offset -le $Rounds; $offset++) {
            $pageNo = $seedPage - $offset
            if ($pageNo -lt $StartPage -or $pageNo -gt $PageCount) {
                break
            }
            if ($Bucket.ContainsKey($pageNo)) {
                continue
            }

            $analysis = Get-PageAnalysis -Pages $Pages -PageNo $pageNo -PdfDocument $PdfDocument -ExpectedInfo $ExpectedInfo -OcrWidth 2600

            if ($analysis.Signals.IsGriTableOnly) {
                break
            }

            $isSparse = [string]::IsNullOrWhiteSpace($analysis.Text) -or $analysis.Text.Length -lt 120
            $hasWeakCue = (
                $analysis.Signals.HasAssurance -or
                $analysis.Signals.HasProvider -or
                $analysis.Signals.HasExpectedProvider -or
                $analysis.Signals.HasStatement -or
                $analysis.Signals.HasThirdPartyTitle -or
                $analysis.Signals.HasAccountantTitle
            )

            if ($isSparse -or $hasWeakCue) {
                $reason = if ($analysis.UsedOcr) { "ocr_backfill_round_$offset" } else { "backfill_round_$offset" }
                Add-CandidatePage -Bucket $Bucket -PageNumber $pageNo -TriggerPage $seedPage -Reason $reason -Score ([Math]::Max(1, $analysis.Signals.Score)) -Excerpt $analysis.Excerpt -Keywords $analysis.Keywords
                continue
            }

            break
        }
    }
}

function Add-ExpectedProviderVerificationCandidates {
    param(
        [hashtable]$Bucket,
        [string[]]$Pages,
        $PdfDocument,
        [int]$StartPage,
        [int]$PageCount,
        $ExpectedInfo
    )

    if (-not $ExpectedInfo.HasExpectedAssurance) {
        return
    }

    $currentExpectedPages = @(
        $Bucket.GetEnumerator() |
            Where-Object { @($_.Value.Keywords) -contains 'expected_provider' } |
            ForEach-Object { [int]$_.Key } |
            Sort-Object -Unique
    )

    $verificationStartPage = $StartPage
    if ($currentExpectedPages.Count -gt 0) {
        $verificationStartPage = ([int]($currentExpectedPages | Measure-Object -Maximum).Maximum) + 1
    }

    if ($verificationStartPage -gt $PageCount) {
        return
    }

    for ($pageNo = $verificationStartPage; $pageNo -le $PageCount; $pageNo++) {
        $analysis = Get-PageAnalysis -Pages $Pages -PageNo $pageNo -PdfDocument $PdfDocument -ExpectedInfo $ExpectedInfo -OcrWidth 3600 -ForceOcr:$true
        $hasExpectedTitleCue = (
            (($ExpectedInfo.HasAccountantAssurance -and $analysis.Signals.HasAccountantTitle) -or
            ($ExpectedInfo.HasThirdPartyAssurance -and $analysis.Signals.HasThirdPartyTitle)) -and
            -not ($analysis.Signals.HasGriIndex -and $analysis.Signals.DisclosureCodeCount -ge 4)
        )
        $hasVerificationCue = (
            $analysis.Signals.HasExpectedProvider -and (
                $analysis.Signals.HasAssurance -or
                $analysis.Signals.HasStatement -or
                $analysis.Signals.HasThirdPartyTitle -or
                $analysis.Signals.HasAccountantTitle -or
                $analysis.Signals.HasSignature
            )
        ) -or (
            $hasExpectedTitleCue -and (
                $analysis.Signals.HasAssurance -or
                $analysis.Signals.HasStatement -or
                $analysis.Signals.Score -ge 5
            )
        )

        if (-not $hasVerificationCue -or $analysis.Signals.IsGriTableOnly) {
            continue
        }

        $verificationReason = if ($analysis.Signals.HasExpectedProvider) { "ocr_expected_provider_verification" } else { "ocr_expected_title_verification" }
        Add-CandidatePage -Bucket $Bucket -PageNumber $pageNo -TriggerPage $pageNo -Reason $verificationReason -Score ($analysis.Signals.Score + 2) -Excerpt $analysis.Excerpt -Keywords $analysis.Keywords
    }
}

function Add-ForwardfillPagesFromVerifiedSeeds {
    param(
        [hashtable]$Bucket,
        [string[]]$Pages,
        $PdfDocument,
        [int]$PageCount,
        $ExpectedInfo
    )

    if ($Bucket.Count -eq 0 -or -not $ExpectedInfo.HasExpectedAssurance) {
        return
    }

    $seedPages = @(
        $Bucket.GetEnumerator() |
            Where-Object {
                $reasons = @($_.Value.Reasons)
                ($reasons -contains 'ocr_expected_provider_verification') -or
                ($reasons -contains 'ocr_expected_title_verification')
            } |
            ForEach-Object { [int]$_.Key } |
            Sort-Object -Unique
    )

    foreach ($seedPage in $seedPages) {
        $pageNo = $seedPage + 1
        if ($pageNo -gt $PageCount) {
            continue
        }
        if ($Bucket.ContainsKey($pageNo)) {
            continue
        }

        $analysis = Get-PageAnalysis -Pages $Pages -PageNo $pageNo -PdfDocument $PdfDocument -ExpectedInfo $ExpectedInfo -OcrWidth 3600 -ForceOcr:$true
        $hasForwardCue = (
            $analysis.Signals.HasSignature -or
            $analysis.Signals.HasAssurance -or
            $analysis.Signals.HasStatement -or
            $analysis.Signals.HasThirdPartyTitle -or
            $analysis.Signals.HasAccountantTitle
        )

        if (-not $hasForwardCue -or $analysis.Signals.IsGriTableOnly) {
            continue
        }

        Add-CandidatePage -Bucket $Bucket -PageNumber $pageNo -TriggerPage $seedPage -Reason "ocr_forwardfill_from_expected_provider" -Score ([Math]::Max(1, $analysis.Signals.Score)) -Excerpt $analysis.Excerpt -Keywords $analysis.Keywords
    }
}

function Prune-ToExpectedProviderClusters {
    param(
        [hashtable]$Bucket,
        $ExpectedInfo,
        [int]$Radius = 2
    )

    if ($Bucket.Count -eq 0) {
        return
    }

    $expectedPages = @(
        $Bucket.GetEnumerator() |
            Where-Object {
                $keywords = @($_.Value.Keywords)
                ($keywords -contains 'expected_provider') -or
                ($ExpectedInfo.HasAccountantAssurance -and ($keywords -contains 'accountant_title')) -or
                ($ExpectedInfo.HasThirdPartyAssurance -and ($keywords -contains 'third_party_title'))
            } |
            ForEach-Object { [int]$_.Key } |
            Sort-Object -Unique
    )

    if ($expectedPages.Count -eq 0) {
        return
    }

    $clusterLimit = 0
    if ($ExpectedInfo.HasThirdPartyAssurance) { $clusterLimit++ }
    if ($ExpectedInfo.HasAccountantAssurance) { $clusterLimit++ }
    if ($clusterLimit -lt 1) { $clusterLimit = 1 }

    $clusters = New-Object System.Collections.Generic.List[object]
    $currentCluster = New-Object System.Collections.Generic.List[int]
    foreach ($pageNo in $expectedPages) {
        if ($currentCluster.Count -eq 0 -or ($pageNo - $currentCluster[$currentCluster.Count - 1]) -le ($Radius + 1)) {
            $currentCluster.Add($pageNo) | Out-Null
            continue
        }

        $clusters.Add([pscustomobject]@{
            Pages = @($currentCluster)
            MaxPage = ($currentCluster | Measure-Object -Maximum).Maximum
            MaxScore = (@($currentCluster | ForEach-Object { [int]$Bucket[$_].MaxScore } | Measure-Object -Maximum).Maximum)
        }) | Out-Null
        $currentCluster = New-Object System.Collections.Generic.List[int]
        $currentCluster.Add($pageNo) | Out-Null
    }

    if ($currentCluster.Count -gt 0) {
        $clusters.Add([pscustomobject]@{
            Pages = @($currentCluster)
            MaxPage = ($currentCluster | Measure-Object -Maximum).Maximum
            MaxScore = (@($currentCluster | ForEach-Object { [int]$Bucket[$_].MaxScore } | Measure-Object -Maximum).Maximum)
        }) | Out-Null
    }

    $selectedClusters = @(
        $clusters |
            Sort-Object @{ Expression = 'MaxPage'; Descending = $true }, @{ Expression = 'MaxScore'; Descending = $true } |
            Select-Object -First $clusterLimit
    )

    $keepPages = @{}
    foreach ($cluster in $selectedClusters) {
        foreach ($expectedPage in @($cluster.Pages)) {
            foreach ($pageNo in (($expectedPage - $Radius)..($expectedPage + $Radius))) {
                if ($pageNo -ge 1) {
                    $keepPages[$pageNo] = $true
                }
            }
        }
    }

    foreach ($key in @($Bucket.Keys)) {
        $pageNo = [int]$key
        if (-not $keepPages.ContainsKey($pageNo)) {
            $Bucket.Remove($key)
        }
    }
}

function Get-CandidatePagesForPdf {
    param(
        [string]$PdfPath,
        [int]$TailPages,
        [string]$PdfToTextPath,
        $ExpectedInfo,
        [bool]$OcrAllTailWhenExpected = $false,
        [int]$ExpansionRounds = 2
    )

    $pdfDocument = Open-WinRtPdfDocument -PdfPath $PdfPath
    $pageCount = [int]$pdfDocument.PageCount
    $pages = Get-PdfPages -PdfPath $PdfPath -PdfToTextPath $PdfToTextPath -ActualPageCount $pageCount
    $startPage = [Math]::Max(1, $pageCount - $TailPages + 1)
    $bucket = @{}
    $sparsePages = New-Object System.Collections.Generic.List[int]
    $hasExpectedAssurance = ($null -ne $ExpectedInfo) -and [bool]$ExpectedInfo.HasExpectedAssurance

    for ($pageNo = $startPage; $pageNo -le $pageCount; $pageNo++) {
        $pageText = $pages[$pageNo - 1]
        if ([string]::IsNullOrWhiteSpace($pageText)) {
            $sparsePages.Add($pageNo) | Out-Null
            continue
        }

        $signals = Get-PageSignals -Text $pageText -ExpectedInfo $ExpectedInfo
        if ($pageText.Length -lt 80) {
            $sparsePages.Add($pageNo) | Out-Null
        }
        $keywords = Get-KeywordSummary -Signals $signals
        $excerpt = ($pageText -replace '\s+', ' ').Trim()
        if ($excerpt.Length -gt 500) {
            $excerpt = $excerpt.Substring(0, 500)
        }

        $hasDirectEvidence = $signals.HasProvider -or $signals.HasExpectedProvider -or $signals.HasSignature
        $isDirectCandidate = (
            (($signals.HasStatement -or $signals.HasThirdPartyTitle -or $signals.HasAccountantTitle) -and $hasDirectEvidence) -or
            ($signals.HasProvider -and $signals.HasAssurance -and $signals.Score -ge 8) -or
            ($signals.HasExpectedProvider -and $signals.HasAssurance) -or
            ($signals.HasSignature -and $signals.HasAssurance)
        )
        $isIndexNeighborTrigger = $signals.HasGriIndex -and ($signals.HasStatement -or ($signals.HasProvider -and $signals.HasAssurance))

        if ($isDirectCandidate -and -not $signals.IsGriTableOnly) {
            $reason = if ($signals.HasExpectedProvider -or $signals.HasThirdPartyTitle -or $signals.HasAccountantTitle) { "expected_statement_signal" } else { "statement_signal" }
            Add-CandidatePage -Bucket $bucket -PageNumber $pageNo -TriggerPage $pageNo -Reason $reason -Score $signals.Score -Excerpt $excerpt -Keywords $keywords

            if ($signals.Score -ge 9 -and $hasDirectEvidence -and $pageNo + 1 -le $pageCount) {
                Add-CandidatePage -Bucket $bucket -PageNumber ($pageNo + 1) -TriggerPage $pageNo -Reason "statement_continuation" -Score ($signals.Score - 1) -Excerpt $excerpt -Keywords $keywords
            }
        }

        if ($isIndexNeighborTrigger) {
            foreach ($offset in 1..2) {
                $candidatePage = $pageNo + $offset
                if ($candidatePage -le $pageCount) {
                    Add-CandidatePage -Bucket $bucket -PageNumber $candidatePage -TriggerPage $pageNo -Reason "index_neighbor" -Score ($signals.Score - $offset) -Excerpt $excerpt -Keywords $keywords
                }
            }
        }
    }

    $ocrPages = @($sparsePages | Sort-Object -Unique)
    if ($bucket.Count -eq 0 -and $hasExpectedAssurance -and $OcrAllTailWhenExpected) {
        $ocrPages = @($startPage..$pageCount)
    }

    if ($bucket.Count -eq 0 -and $ocrPages.Count -gt 0) {
        foreach ($pageNo in $ocrPages) {
            $ocrText = Get-OcrTextFromPdfDocumentPage -PdfDocument $pdfDocument -PageNumber $pageNo -Width 2600
            if ([string]::IsNullOrWhiteSpace($ocrText)) {
                continue
            }

            $signals = Get-PageSignals -Text $ocrText -ExpectedInfo $ExpectedInfo
            $keywords = Get-KeywordSummary -Signals $signals
            $excerpt = ($ocrText -replace '\s+', ' ').Trim()
            if ($excerpt.Length -gt 500) {
                $excerpt = $excerpt.Substring(0, 500)
            }

            $hasDirectEvidence = $signals.HasProvider -or $signals.HasExpectedProvider -or $signals.HasSignature
            $isDirectCandidate = (
                (($signals.HasStatement -or $signals.HasThirdPartyTitle -or $signals.HasAccountantTitle) -and $hasDirectEvidence) -or
                ($signals.HasProvider -and $signals.HasAssurance -and $signals.Score -ge 8) -or
                ($signals.HasExpectedProvider -and $signals.HasAssurance) -or
                ($signals.HasSignature -and $signals.HasAssurance)
            )

            if ($isDirectCandidate -and -not $signals.IsGriTableOnly) {
                $reason = if ($signals.HasExpectedProvider -or $signals.HasThirdPartyTitle -or $signals.HasAccountantTitle) { "ocr_expected_statement_signal" } else { "ocr_statement_signal" }
                Add-CandidatePage -Bucket $bucket -PageNumber $pageNo -TriggerPage $pageNo -Reason $reason -Score ($signals.Score + 1) -Excerpt $excerpt -Keywords $keywords

                if ($signals.Score -ge 9 -and $hasDirectEvidence -and $pageNo + 1 -le $pageCount) {
                    Add-CandidatePage -Bucket $bucket -PageNumber ($pageNo + 1) -TriggerPage $pageNo -Reason "statement_continuation" -Score $signals.Score -Excerpt $excerpt -Keywords $keywords
                }
            }
        }
    }

    Add-ExpectedProviderVerificationCandidates -Bucket $bucket -Pages $pages -PdfDocument $pdfDocument -StartPage $startPage -PageCount $pageCount -ExpectedInfo $ExpectedInfo
    Add-ForwardfillPagesFromVerifiedSeeds -Bucket $bucket -Pages $pages -PdfDocument $pdfDocument -PageCount $pageCount -ExpectedInfo $ExpectedInfo
    Expand-CandidatePagesWithOcr -Bucket $bucket -Pages $pages -PdfDocument $pdfDocument -StartPage $startPage -PageCount $pageCount -ExpectedInfo $ExpectedInfo -Rounds $ExpansionRounds
    Add-BackfillPagesFromStrongSeeds -Bucket $bucket -Pages $pages -PdfDocument $pdfDocument -StartPage $startPage -PageCount $pageCount -ExpectedInfo $ExpectedInfo -Rounds $ExpansionRounds
    if ($ExpectedInfo.HasExpectedAssurance) {
        Prune-ToExpectedProviderClusters -Bucket $bucket -ExpectedInfo $ExpectedInfo -Radius $ExpansionRounds
    }

    return [pscustomobject]@{
        PageCount = $pageCount
        Candidates = $bucket
    }
}

$targetDir = Join-Path $RootPath $Year
if (-not (Test-Path -LiteralPath $targetDir)) {
    throw "Year directory not found: $targetDir"
}

Ensure-Directory $OutputRoot
$assuranceReferenceLookup = Import-AssuranceReferenceWorkbook -WorkbookPath $ReferenceWorkbookPath
$tickerFilterLookup = Import-TickerFilter -CsvPath $OnlyTickersCsvPath

$pdfFiles = Get-ChildItem -LiteralPath $targetDir -File -Filter *.pdf | Sort-Object Name
if ($tickerFilterLookup.Count -gt 0) {
    $pdfFiles = @(
        $pdfFiles | Where-Object {
            $match = [regex]::Match([System.IO.Path]::GetFileNameWithoutExtension($_.Name), '^(?<year>\d{4})_(?<ticker>[^_]+)_(?<company>.+)$')
            $ticker = if ($match.Success) { Normalize-Ticker $match.Groups['ticker'].Value } else { "" }
            $tickerFilterLookup.ContainsKey($ticker)
        }
    )
}
if ($SampleSize -gt 0) {
    $pdfFiles = $pdfFiles | Select-Object -First $SampleSize
}

$manifestRows = foreach ($pdf in $pdfFiles) {
    $fileName = [System.IO.Path]::GetFileNameWithoutExtension($pdf.Name)
    $fileMatch = [regex]::Match($fileName, '^(?<year>\d{4})_(?<ticker>[^_]+)_(?<company>.+)$')
    $reportYear = if ($fileMatch.Success) { $fileMatch.Groups["year"].Value } else { $Year }
    $ticker = if ($fileMatch.Success) { $fileMatch.Groups["ticker"].Value } else { "" }
    $company = if ($fileMatch.Success) { $fileMatch.Groups["company"].Value } else { $fileName }
    $expectedInfo = Get-ExpectedAssuranceInfo -Lookup $assuranceReferenceLookup -ReportYear $reportYear -Ticker $ticker -Company $company
    $safeReportStem = Get-SafeFileStem ("{0}_{1}_{2}" -f $reportYear, $ticker, $company)
    $reportOutputDir = Join-Path $OutputRoot $safeReportStem

    if (-not $expectedInfo.HasExpectedAssurance) {
        [pscustomobject]@{
            report_year = $reportYear
            ticker = $ticker
            company_name = $company
            pdf_path = $pdf.FullName
            page_count = ""
            candidate_page = ""
            trigger_pages = ""
            reasons = ""
            score = ""
            keywords = ""
            excerpt = ""
            image_path = ""
            expected_assurance = $false
            expected_third_party_provider = $expectedInfo.ThirdPartyProvider
            expected_accountant_provider = $expectedInfo.AccountantProvider
            reference_company_name = $expectedInfo.ReferenceCompanyName
            reference_match_key = $expectedInfo.MatchKey
            status = "no_candidate_page"
            error = ""
        }
        continue
    }

    try {
        $candidateInfo = Get-CandidatePagesForPdf -PdfPath $pdf.FullName -TailPages $TailPages -PdfToTextPath $PdfToTextPath -ExpectedInfo $expectedInfo -OcrAllTailWhenExpected:$OcrAllTailWhenExpected -ExpansionRounds $ExpansionRounds
        $pageCount = $candidateInfo.PageCount
        $candidatePages = @($candidateInfo.Candidates.GetEnumerator() | Sort-Object Name)

        if ($candidatePages.Count -eq 0) {
            $status = if ($expectedInfo.HasExpectedAssurance) { "expected_but_missing_candidate" } else { "no_candidate_page" }
            [pscustomobject]@{
                report_year = $reportYear
                ticker = $ticker
                company_name = $company
                pdf_path = $pdf.FullName
                page_count = $pageCount
                candidate_page = ""
                trigger_pages = ""
                reasons = ""
                score = ""
                keywords = ""
                excerpt = ""
                image_path = ""
                expected_assurance = [bool]$expectedInfo.HasExpectedAssurance
                expected_third_party_provider = $expectedInfo.ThirdPartyProvider
                expected_accountant_provider = $expectedInfo.AccountantProvider
                reference_company_name = $expectedInfo.ReferenceCompanyName
                reference_match_key = $expectedInfo.MatchKey
                status = $status
                error = ""
            }
            continue
        }

        $pdfDocument = Open-WinRtPdfDocument -PdfPath $pdf.FullName
        $actualPageCount = [int]$pdfDocument.PageCount
        Ensure-Directory $reportOutputDir

        foreach ($candidatePageEntry in $candidatePages) {
            $entry = $candidatePageEntry.Value
            $candidatePage = [int]$entry.CandidatePage
            if ($candidatePage -lt 1 -or $candidatePage -gt $actualPageCount) {
                continue
            }
            $imagePath = Join-Path $reportOutputDir ("{0}_p{1}.png" -f $safeReportStem, $candidatePage)
            $bitmap = Get-RenderedSoftwareBitmapFromPdfDocumentPage -PdfDocument $pdfDocument -PageNumber $candidatePage -Width $ImageWidth
            $savedImagePath = Save-SoftwareBitmapAsPng -Bitmap $bitmap -OutputPath $imagePath

            [pscustomobject]@{
                report_year = $reportYear
                ticker = $ticker
                company_name = $company
                pdf_path = $pdf.FullName
                page_count = $pageCount
                candidate_page = $candidatePage
                trigger_pages = ($entry.TriggerPages -join ";")
                reasons = ($entry.Reasons -join ";")
                score = $entry.MaxScore
                keywords = ($entry.Keywords -join ";")
                excerpt = $entry.Excerpt
                image_path = $savedImagePath
                expected_assurance = [bool]$expectedInfo.HasExpectedAssurance
                expected_third_party_provider = $expectedInfo.ThirdPartyProvider
                expected_accountant_provider = $expectedInfo.AccountantProvider
                reference_company_name = $expectedInfo.ReferenceCompanyName
                reference_match_key = $expectedInfo.MatchKey
                status = "candidate_saved"
                error = ""
            }
        }
    }
    catch {
        [pscustomobject]@{
            report_year = $reportYear
            ticker = $ticker
            company_name = $company
            pdf_path = $pdf.FullName
            page_count = ""
            candidate_page = ""
            trigger_pages = ""
            reasons = ""
            score = ""
            keywords = ""
            excerpt = ""
            image_path = ""
            expected_assurance = [bool]$expectedInfo.HasExpectedAssurance
            expected_third_party_provider = $expectedInfo.ThirdPartyProvider
            expected_accountant_provider = $expectedInfo.AccountantProvider
            reference_company_name = $expectedInfo.ReferenceCompanyName
            reference_match_key = $expectedInfo.MatchKey
            status = "error"
            error = $_.Exception.Message
        }
    }
}

$manifestDir = Split-Path -Parent $ManifestPath
if ([string]::IsNullOrWhiteSpace($manifestDir)) {
    $manifestDir = "."
}
Ensure-Directory $manifestDir

$manifestRows | Export-Csv -LiteralPath $ManifestPath -NoTypeInformation -Encoding UTF8
$manifestRows |
    Group-Object status |
    Sort-Object Count -Descending |
    Select-Object Count, Name |
    Format-Table -AutoSize

"Manifest CSV: $ManifestPath"
"Output Root: $OutputRoot"
