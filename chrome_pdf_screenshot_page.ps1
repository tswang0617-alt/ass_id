[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$PdfPath,

    [Parameter(Mandatory = $true)]
    [int]$PageNumber,

    [Parameter(Mandatory = $true)]
    [string]$OutputPath,

    [int]$Width = 1800,

    [int]$Height = 2600
)

$ErrorActionPreference = 'Stop'

$ChromePath = 'C:\Program Files\Google\Chrome\Application\chrome.exe'
if (-not (Test-Path -LiteralPath $ChromePath)) {
    throw "Chrome not found: $ChromePath"
}

$resolvedPdf = (Resolve-Path -LiteralPath $PdfPath).Path
$outputParent = Split-Path -Parent $OutputPath
if (-not (Test-Path -LiteralPath $outputParent)) {
    New-Item -ItemType Directory -Path $outputParent -Force | Out-Null
}

$profileDir = Join-Path (Resolve-Path -LiteralPath 'production_2024_full_codex_vision\p5_visual_review').Path 'chrome_profile'
New-Item -ItemType Directory -Path $profileDir -Force | Out-Null

$url = ([System.Uri]$resolvedPdf).AbsoluteUri + ('#page={0}&zoom=160' -f $PageNumber)
$resolvedOut = (Resolve-Path -LiteralPath $outputParent).Path + '\' + (Split-Path -Leaf $OutputPath)

& $ChromePath `
    --headless=new `
    --disable-gpu `
    --disable-crash-reporter `
    --disable-crashpad `
    --no-first-run `
    --no-default-browser-check `
    --run-all-compositor-stages-before-draw `
    --virtual-time-budget=10000 `
    "--user-data-dir=$profileDir" `
    "--screenshot=$resolvedOut" `
    "--window-size=$Width,$Height" `
    $url | Out-Null

if (-not (Test-Path -LiteralPath $resolvedOut)) {
    throw "Chrome screenshot was not created: $resolvedOut"
}

Write-Output $resolvedOut
