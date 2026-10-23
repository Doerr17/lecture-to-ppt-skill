param(
    [Parameter(Mandatory = $true)][string]$Pptx,
    [Parameter(Mandatory = $true)][string]$OutputDir
)
$ErrorActionPreference = 'Stop'
function Release-Com($Object) {
    if ($null -ne $Object -and [Runtime.InteropServices.Marshal]::IsComObject($Object)) {
        try { [Runtime.InteropServices.Marshal]::ReleaseComObject($Object) | Out-Null } catch {}
    }
}
$renderDirectory = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputDir)
New-Item -ItemType Directory -Path $renderDirectory -Force | Out-Null
$report = [ordered]@{
    status = 'unavailable'; error = $null; tolerance_pt = 1
    summary = [ordered]@{ rendered_slides = 0; text_shapes_checked = 0; overflow_count = 0 }
    images = @(); text_bounds = @(); overflow = @(); title_alignment = @()
}
$application = $null; $presentation = $null; $createdApplication = $false
try {
    $inputPath = (Resolve-Path -LiteralPath $Pptx).Path
    $report.pptx_sha256 = (Get-FileHash -LiteralPath $inputPath -Algorithm SHA256).Hash.ToLowerInvariant()
    $existingPowerPoint = @(Get-Process -Name POWERPNT -ErrorAction SilentlyContinue).Count -gt 0
    try { $application = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application') }
    catch {
        $application = New-Object -ComObject PowerPoint.Application
        $createdApplication = -not $existingPowerPoint
    }
    # ReadOnly = true; Untitled = false; WithWindow = false. Never hide the user's app.
    $presentation = $application.Presentations.Open($inputPath, -1, 0, 0)
    $height = [int][Math]::Round(1600 * $presentation.PageSetup.SlideHeight / $presentation.PageSetup.SlideWidth)
    for ($slideIndex = 1; $slideIndex -le $presentation.Slides.Count; $slideIndex++) {
        $slide = $null
        try {
            $slide = $presentation.Slides.Item($slideIndex)
            $imagePath = Join-Path $renderDirectory ('slide_{0:D2}.png' -f $slideIndex)
            $slide.Export($imagePath, 'PNG', 1600, $height)
            $report.images += [ordered]@{ slide = $slideIndex; path = $imagePath; width = 1600; height = $height }
            $report.summary.rendered_slides++
            if ($slideIndex -gt 1) {
                $titleShape = $null; $barShape = $null; $titleFrame = $null; $titleRange = $null
                try {
                    $titleShape = $slide.Shapes.Item('title')
                    $barShape = $slide.Shapes.Item('title-bar')
                    $titleFrame = $titleShape.TextFrame2
                    $titleRange = $titleFrame.TextRange
                    $textCenter = $titleRange.BoundTop + $titleRange.BoundHeight / 2
                    $barCenter = $barShape.Top + $barShape.Height / 2
                    $delta = [Math]::Abs($textCenter - $barCenter)
                    $alignment = [ordered]@{ slide = $slideIndex; text_center_pt = $textCenter; bar_center_pt = $barCenter; delta_pt = $delta }
                    $report.title_alignment += $alignment
                    if ($delta -gt 1) { $report.overflow += [ordered]@{ slide = $slideIndex; textboundshape = 'title'; measurement = 'title_center_mismatch'; delta_pt = $delta } }
                } finally { Release-Com $titleRange; Release-Com $titleFrame; Release-Com $titleShape; Release-Com $barShape }
            }
            # Native table cells are separate text frames; inspect them as well.
            for ($tableIndex = 1; $tableIndex -le $slide.Shapes.Count; $tableIndex++) {
                $tableShape = $null; $table = $null
                try {
                    $tableShape = $slide.Shapes.Item($tableIndex)
                    if ($tableShape.HasTable -eq 0) { continue }
                    $table = $tableShape.Table
                    for ($row = 1; $row -le $table.Rows.Count; $row++) {
                        for ($col = 1; $col -le $table.Columns.Count; $col++) {
                            $cell = $null; $cellShape = $null; $cellFrame = $null; $cellRange = $null
                            try {
                                $cell = $table.Cell($row, $col)
                                $cellShape = $cell.Shape
                                $cellFrame = $cellShape.TextFrame2
                                $cellRange = $cellFrame.TextRange
                                if ([string]::IsNullOrWhiteSpace($cellRange.Text)) { continue }
                                $bounds = @([double]$cellRange.BoundLeft, [double]$cellRange.BoundTop, [double]$cellRange.BoundWidth, [double]$cellRange.BoundHeight)
                                $container = @([double]$cellShape.Left, [double]$cellShape.Top, [double]$cellShape.Width, [double]$cellShape.Height)
                                # PowerPoint reports table-cell BoundLeft/Top in a local, sometimes negative coordinate system.
                                # Compare extents against the cell interior; inspect placement in the rendered PNG.
                                $usableWidth = $container[2] - $cellFrame.MarginLeft - $cellFrame.MarginRight
                                $usableHeight = $container[3] - $cellFrame.MarginTop - $cellFrame.MarginBottom
                                $item = [ordered]@{ slide = $slideIndex; textboundshape = ('{0}:cell:{1}:{2}' -f $tableShape.Name,$row,$col); text = [string]$cellRange.Text; bounds = $bounds; shape_bounds = $container; measurement = 'cell_extent_only' }
                                $report.text_bounds += $item
                                $report.summary.text_shapes_checked++
                                if ($bounds[2] -gt ($usableWidth + 1) -or $bounds[3] -gt ($usableHeight + 1)) { $report.overflow += $item }
                            } finally { Release-Com $cellRange; Release-Com $cellFrame; Release-Com $cellShape; Release-Com $cell }
                        }
                    }
                } finally { Release-Com $table; Release-Com $tableShape }
            }
            for ($shapeIndex = 1; $shapeIndex -le $slide.Shapes.Count; $shapeIndex++) {
                $shape = $null; $frame = $null; $range = $null
                try {
                    $shape = $slide.Shapes.Item($shapeIndex)
                    # PowerPoint can enlarge table rows on open; source OOXML bounds are not enough.
                    if ($shape.Visible -ne 0) {
                        $actualBounds = @([double]$shape.Left, [double]$shape.Top, [double]$shape.Width, [double]$shape.Height)
                        $outside = $actualBounds[0] -lt -1 -or $actualBounds[1] -lt -1 -or
                            ($actualBounds[0] + $actualBounds[2]) -gt ($presentation.PageSetup.SlideWidth + 1) -or
                            ($actualBounds[1] + $actualBounds[3]) -gt ($presentation.PageSetup.SlideHeight + 1)
                        $footerCollision = $slideIndex -gt 1 -and $shape.Name -notin @('citation','page-number','footer-rule') -and
                            ($actualBounds[1] + $actualBounds[3]) -gt (6.80 * 72 + 1)
                        if ($outside -or $footerCollision) {
                            $report.overflow += [ordered]@{ slide = $slideIndex; textboundshape = [string]$shape.Name; text = ''; shape_bounds = $actualBounds; measurement = 'rendered_shape_geometry'; outside_canvas = $outside; footer_collision = $footerCollision }
                        }
                    }
                    if ($shape.Visible -eq 0 -or $shape.HasTextFrame -eq 0) { continue }
                    $frame = $shape.TextFrame2
                    if ($frame.HasText -eq 0) { continue }
                    $range = $frame.TextRange
                    if ([string]::IsNullOrWhiteSpace($range.Text)) { continue }
                    $shapeBounds = @([double]$shape.Left, [double]$shape.Top, [double]$shape.Width, [double]$shape.Height)
                    $textBounds = @([double]$range.BoundLeft, [double]$range.BoundTop, [double]$range.BoundWidth, [double]$range.BoundHeight)
                    $item = [ordered]@{
                        slide = $slideIndex; slidename = [string]$slide.Name; textboundshape = [string]$shape.Name
                        text = [string]$range.Text; bounds = $textBounds; shape_bounds = $shapeBounds
                    }
                    $report.text_bounds += $item
                    $report.summary.text_shapes_checked++
                    if ($textBounds[0] -lt ($shapeBounds[0] - 1) -or $textBounds[1] -lt ($shapeBounds[1] - 1) -or
                        ($textBounds[0] + $textBounds[2]) -gt ($shapeBounds[0] + $shapeBounds[2] + 1) -or
                        ($textBounds[1] + $textBounds[3]) -gt ($shapeBounds[1] + $shapeBounds[3] + 1)) {
                        $report.overflow += $item
                    }
                } finally { Release-Com $range; Release-Com $frame; Release-Com $shape }
            }
        } finally { Release-Com $slide }
    }
    $report.summary.overflow_count = $report.overflow.Count
    $report.status = if ($report.overflow.Count -eq 0) { 'passed' } else { 'failed' }
} catch {
    $report.status = if ($report.summary.rendered_slides -gt 0) { 'failed' } else { 'unavailable' }
    $report.error = 'PowerPoint render/text-bound check could not complete: ' + $_.Exception.Message
} finally {
    if ($null -ne $presentation) {
        try { $presentation.Close() } catch { $report.status = 'failed'; $report.error = $_.Exception.Message }
        Release-Com $presentation
    }
    if ($createdApplication -and $null -ne $application) {
        try { if ($application.Presentations.Count -eq 0) { $application.Quit() } } catch {}
    }
    Release-Com $application
}
$reportPath = Join-Path $renderDirectory 'render_report.json'
$report | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $reportPath -Encoding UTF8
Write-Output ([ordered]@{ status = $report.status; error = $report.error; summary = $report.summary; report = $reportPath } | ConvertTo-Json -Depth 4 -Compress)
if ($report.status -ne 'passed') { exit 1 }
