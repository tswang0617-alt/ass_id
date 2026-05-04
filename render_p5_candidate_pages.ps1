$ErrorActionPreference = 'Stop'

$CsvPath = 'production_2024_full_codex_vision\p5_visual_review\p5_visual_queue.csv'
$PdfRoot = '2024'
$OutputDir = 'production_2024_full_codex_vision\p5_visual_review\renders'
$Width = 6600

function Get-SafeStem {
    param([string]$Text)
    $safe = $Text -replace '[\\/:*?"<>|\s]+', '_'
    if ($safe.Length -gt 40) {
        return $safe.Substring(0, 40).Trim('_')
    }
    if ([string]::IsNullOrWhiteSpace($safe)) {
        return 'row'
    }
    return $safe.Trim('_')
}

function Get-Pages {
    param([string[]]$Values)
    $pages = New-Object System.Collections.Generic.List[int]
    foreach ($value in $Values) {
        foreach ($match in [regex]::Matches([string]$value, '\d+')) {
            $page = [int]$match.Value
            foreach ($candidate in @(($page - 1), $page, ($page + 1))) {
                if ($candidate -ge 1 -and -not $pages.Contains($candidate)) {
                    $pages.Add($candidate)
                }
            }
        }
    }
    return $pages
}

if (-not (Test-Path -LiteralPath $CsvPath)) {
    throw "P5 queue CSV not found: $CsvPath"
}

New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null
$rows = Import-Csv -LiteralPath $CsvPath
$rendered = 0
$skipped = 0
$failed = 0

foreach ($row in $rows) {
    $seq = [int]$row.'視覺工作序號'
    $code = [string]$row.'公司代碼'
    $company = [string]$row.'公司簡稱'
    $type = [string]$row.'有效確信類型'
    if ([string]::IsNullOrWhiteSpace($type)) {
        $type = [string]$row.'確信類型'
    }

    $pdfName = [string]$row.'PDF檔名'
    $pdfPath = Join-Path $PdfRoot $pdfName
    if (-not (Test-Path -LiteralPath $pdfPath)) {
        Write-Output "missing_pdf seq=$seq path=$pdfPath"
        $failed += 1
        continue
    }

    $pages = Get-Pages -Values @(
        [string]$row.'確信頁碼',
        [string]$row.'日期頁碼',
        [string]$row.'視覺複核頁碼',
        [string]$row.'候選頁碼Top3'
    )

    foreach ($page in $pages) {
        $outName = ('{0:D4}_{1}_{2}_{3}_p{4:D4}.png' -f $seq, (Get-SafeStem $code), (Get-SafeStem $company), (Get-SafeStem $type), $page)
        $outPath = Join-Path $OutputDir $outName
        if (Test-Path -LiteralPath $outPath) {
            $skipped += 1
            continue
        }
        try {
            & .\render_pdf_page_winrt.ps1 -PdfPath $pdfPath -PageNumber $page -OutputPath $outPath -Width $Width | Out-Null
            $rendered += 1
        } catch {
            Write-Output "render_failed seq=$seq page=$page message=$($_.Exception.Message)"
            $failed += 1
        }
    }
}

Write-Output "rendered=$rendered"
Write-Output "skipped=$skipped"
Write-Output "failed=$failed"
