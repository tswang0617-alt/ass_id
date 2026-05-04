$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing

$CsvPath = 'production_2024_full_codex_vision\p5_visual_review\p5_visual_queue.csv'
$FallbackDir = 'p5_visual_review_working_contact_sheets'
$ThumbWidth = 1000
$Gap = 16
$LabelHeight = 34

if (-not (Test-Path -LiteralPath $CsvPath)) {
    throw "P5 queue CSV not found: $CsvPath"
}

$rows = Import-Csv -LiteralPath $CsvPath
$font = New-Object System.Drawing.Font('Microsoft JhengHei', 18)
$smallFont = New-Object System.Drawing.Font('Microsoft JhengHei', 15)

try {
    $done = 0
    foreach ($row in $rows) {
        $outPath = [string]$row.contact_sheet
        if ([string]::IsNullOrWhiteSpace($outPath)) {
            continue
        }
        $outDir = Split-Path -Parent $outPath
        try {
            New-Item -ItemType Directory -Path $outDir -Force | Out-Null
        } catch {
            New-Item -ItemType Directory -Path $FallbackDir -Force | Out-Null
            $outPath = Join-Path $FallbackDir (Split-Path -Leaf $outPath)
            $outDir = Split-Path -Parent $outPath
        }

        $paths = @()
        if (-not [string]::IsNullOrWhiteSpace($row.selected_images_pipe)) {
            $paths = $row.selected_images_pipe -split '\|' | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }
        }
        if ($paths.Count -eq 0) {
            continue
        }

        $thumbs = New-Object System.Collections.Generic.List[object]
        foreach ($path in $paths) {
            if (-not (Test-Path -LiteralPath $path)) {
                continue
            }
            $img = [System.Drawing.Image]::FromFile((Resolve-Path -LiteralPath $path).Path)
            try {
                $scale = $ThumbWidth / [double]$img.Width
                $thumbHeight = [Math]::Max(1, [int]($img.Height * $scale))
                $thumb = New-Object System.Drawing.Bitmap($ThumbWidth, $thumbHeight)
                $g = [System.Drawing.Graphics]::FromImage($thumb)
                try {
                    $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
                    $g.DrawImage($img, 0, 0, $ThumbWidth, $thumbHeight)
                } finally {
                    $g.Dispose()
                }
                $thumbs.Add([PSCustomObject]@{
                    Image = $thumb
                    Label = (Split-Path -Leaf $path)
                }) | Out-Null
            } finally {
                $img.Dispose()
            }
        }

        if ($thumbs.Count -eq 0) {
            continue
        }

        $width = $ThumbWidth + ($Gap * 2)
        $height = $Gap + $LabelHeight
        foreach ($thumb in $thumbs) {
            $height += $LabelHeight + $thumb.Image.Height + $Gap
        }

        $sheet = New-Object System.Drawing.Bitmap($width, $height)
        $graphics = [System.Drawing.Graphics]::FromImage($sheet)
        try {
            $graphics.Clear([System.Drawing.Color]::White)
            $title = ('{0:D4} {1} {2} {3} {4}' -f [int]$row.'視覺工作序號', $row.'公司代碼', $row.'公司簡稱', $row.'有效確信類型', $row.'Excel登錄機構')
            $graphics.DrawString($title, $font, [System.Drawing.Brushes]::Black, $Gap, $Gap)
            $y = $Gap + $LabelHeight
            foreach ($thumb in $thumbs) {
                $graphics.DrawString($thumb.Label, $smallFont, [System.Drawing.Brushes]::Black, $Gap, $y)
                $y += $LabelHeight
                $graphics.DrawImage($thumb.Image, $Gap, $y)
                $y += $thumb.Image.Height + $Gap
            }
            try {
                $sheet.Save((Resolve-Path -LiteralPath $outDir).Path + '\' + (Split-Path -Leaf $outPath), [System.Drawing.Imaging.ImageFormat]::Jpeg)
            } catch {
                New-Item -ItemType Directory -Path $FallbackDir -Force | Out-Null
                $fallbackPath = (Resolve-Path -LiteralPath $FallbackDir).Path + '\' + (Split-Path -Leaf $outPath)
                $sheet.Save($fallbackPath, [System.Drawing.Imaging.ImageFormat]::Jpeg)
                Write-Output "contact_sheet_fallback=$fallbackPath"
            }
        } finally {
            $graphics.Dispose()
            $sheet.Dispose()
            foreach ($thumb in $thumbs) {
                $thumb.Image.Dispose()
            }
        }

        $done += 1
    }
    Write-Output "contact_sheets_done=$done"
} finally {
    $font.Dispose()
    $smallFont.Dispose()
}
