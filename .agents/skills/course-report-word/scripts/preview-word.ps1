param(
    [Parameter(Mandatory = $true)][string]$Document,
    [Parameter(Mandatory = $true)][string]$Pdf,
    [string]$UpdatedDocx,
    [string]$LayoutJson
)

$ErrorActionPreference = 'Stop'
$source = (Resolve-Path -LiteralPath $Document).Path
$pdfPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Pdf)
if ([IO.Path]::GetExtension($pdfPath) -ne '.pdf') {
    throw 'The PDF output must use the .pdf extension.'
}
if ($UpdatedDocx) {
    $updatedPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($UpdatedDocx)
    if ([IO.Path]::GetExtension($updatedPath) -ne '.docx' -or $updatedPath -eq $source) {
        throw 'Choose a distinct .docx path for the updated copy.'
    }
}
if ($LayoutJson) {
    $layoutPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($LayoutJson)
    if (-not $UpdatedDocx -or [IO.Path]::GetExtension($layoutPath) -ne '.json') {
        throw 'Use -LayoutJson together with -UpdatedDocx and choose a .json output.'
    }
}

function Get-WordLayout($Doc) {
    # Word WdInformation values: 1 = adjusted page number, 2 = section, 3 = physical page.
    $sections = @(foreach ($section in $Doc.Sections) {
        $first = [int]$section.Range.Start
        $last = [Math]::Max($first, [int]$section.Range.End - 2)
        $startRange = $Doc.Range($first, $first)
        $lastRange = $Doc.Range($last, $last)
        $pageFields = @($section.Footers.Item(1).Range.Fields | Where-Object Type -eq 33)
        [ordered]@{
            section = [int]$section.Index
            physical = [int]$startRange.Information(3)
            logical = [int]$startRange.Information(1)
            last_physical = [int]$lastRange.Information(3)
            page_field = $pageFields.Count -gt 0
        }
    })
    $entries = @(foreach ($toc in $Doc.TablesOfContents) {
        foreach ($paragraph in $toc.Range.Paragraphs) {
            $range = $paragraph.Range
            $line = $range.Text.Trim()
            if (-not $line) { continue }
            $columns = $line.Split("`t")
            $displayed = if ($columns.Count -gt 1) { $columns[-1].Trim() } else { '' }
            $title = if ($columns.Count -gt 1) { $columns[0..($columns.Count - 2)] -join ' ' } else { $line }
            $anchor = $range.Hyperlinks | Where-Object { $_.Range.Start -ge $range.Start -and $_.Range.Start -lt $range.End -and $_.SubAddress } | Select-Object -First 1
            $entry = [ordered]@{ title = $title; displayed = $displayed; physical = $null; logical = $null; section = $null }
            if ($anchor -and $Doc.Bookmarks.Exists($anchor.SubAddress)) {
                $position = $Doc.Bookmarks.Item($anchor.SubAddress).Range.Start
                $destination = $Doc.Range($position, $position)
                $entry.physical = [int]$destination.Information(3)
                $entry.logical = [int]$destination.Information(1)
                $entry.section = [int]$destination.Information(2)
            }
            $entry
        }
    })
    $figureRange = $null
    $tableIndex = 0
    $equations = [Collections.Generic.List[object]]::new()
    $reportTables = @($Doc.Tables | Where-Object { $_.Range.Paragraphs.Item(1).Range.Style.NameLocal -ne 'Report Cover Item' })
    $objects = @(foreach ($paragraph in $Doc.Paragraphs) {
        $range = $paragraph.Range
        $style = $range.Style.NameLocal
        if ($style -eq 'Report Equation' -and $range.OMaths.Count -eq 1) {
            $mathRange = $range.OMaths.Item(1).Range
            $mathStart = $Doc.Range($mathRange.Start, $mathRange.Start)
            $mathEnd = $Doc.Range($mathRange.End, $mathRange.End)
            $labelEnd = $Doc.Range($range.End - 1, $range.End - 1)
            $page = $range.Sections.Item(1).PageSetup
            $equations.Add([ordered]@{
                label = ($range.Text.Trim() -split "`t")[-1]
                page = [int]$mathStart.Information(3)
                label_page = [int]$labelEnd.Information(3)
                math_y_pt = [double]$mathStart.Information(6)
                label_y_pt = [double]$labelEnd.Information(6)
                math_left_pt = [double]$mathStart.Information(5)
                math_right_pt = [double]$mathEnd.Information(5)
                label_right_pt = [double]$labelEnd.Information(5)
                body_left_pt = [double]$page.LeftMargin
                body_right_pt = [double]($page.PageWidth - $page.RightMargin)
            })
        } elseif ($style -eq 'Captioned Figure') {
            $figureRange = $Doc.Range($range.Start, $range.Start)
        } elseif ($style -eq 'Image Caption' -and $figureRange) {
            $captionRange = $Doc.Range($range.Start, $range.Start)
            [ordered]@{ caption = $range.Text.Trim(); caption_page = [int]$captionRange.Information(3); object_page = [int]$figureRange.Information(3) }
            $figureRange = $null
        } elseif ($style -eq 'Table Caption') {
            $tableIndex++
            if ($tableIndex -le $reportTables.Count) {
                $captionRange = $Doc.Range($range.Start, $range.Start)
                $table = $reportTables[$tableIndex - 1]
                $tableStart = $table.Range.Start
                $tableRange = $Doc.Range($tableStart, $tableStart)
                $widths = foreach ($row in ($table.Range.Cells | Group-Object RowIndex)) {
                    ($row.Group | Measure-Object -Property Width -Sum).Sum
                }
                $page = $tableRange.Sections.Item(1).PageSetup
                [ordered]@{
                    caption = $range.Text.Trim()
                    caption_page = [int]$captionRange.Information(3)
                    object_page = [int]$tableRange.Information(3)
                    table_width_pt = [double](($widths | Measure-Object -Maximum).Maximum)
                    body_width_pt = [double]($page.PageWidth - $page.LeftMargin - $page.RightMargin)
                }
            }
        }
    })
    return [ordered]@{
        version = 2
        pages = [int]$Doc.ComputeStatistics(2)
        toc_count = [int]$Doc.TablesOfContents.Count
        sections = $sections
        toc_entries = $entries
        objects = $objects
        equations = $equations.ToArray()
    }
}

$work = Join-Path ([IO.Path]::GetTempPath()) ('course-report-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $work | Out-Null
$workingDoc = Join-Path $work 'report.docx'
$workingPdf = Join-Path $work 'report.pdf'
$word = $null
$doc = $null

try {
    Copy-Item -LiteralPath $source -Destination $workingDoc
    try {
        $word = New-Object -ComObject Word.Application
    } catch {
        throw 'Desktop Microsoft Word is required for this preview command.'
    }
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $word.AutomationSecurity = 3
    $doc = $word.Documents.Open($workingDoc, $false, $false)
    $doc.Repaginate()
    foreach ($toc in $doc.TablesOfContents) {
        $toc.Update()
    }
    $doc.Repaginate()
    foreach ($toc in $doc.TablesOfContents) {
        $toc.UpdatePageNumbers()
    }
    if ($UpdatedDocx) {
        $doc.Save()
    }
    $doc.ExportAsFixedFormat($workingPdf, 17)
    if ($LayoutJson) {
        $layout = Get-WordLayout $doc
    }
    $doc.Close(0)
    $doc = $null

    [IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($pdfPath)) | Out-Null
    Copy-Item -LiteralPath $workingPdf -Destination $pdfPath -Force
    if ($UpdatedDocx) {
        [IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($updatedPath)) | Out-Null
        Copy-Item -LiteralPath $workingDoc -Destination $updatedPath -Force
    }
    if ($LayoutJson) {
        $layout.docx_sha256 = (Get-FileHash -LiteralPath $updatedPath -Algorithm SHA256).Hash
        [IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($layoutPath)) | Out-Null
        [IO.File]::WriteAllText($layoutPath, ($layout | ConvertTo-Json -Depth 5), [Text.UTF8Encoding]::new($false))
    }
} finally {
    if ($doc) { $doc.Close(0) }
    if ($word) { $word.Quit() }
    foreach ($file in @($workingDoc, $workingPdf)) {
        if (Test-Path -LiteralPath $file) { Remove-Item -LiteralPath $file -Force }
    }
    if (-not (Get-ChildItem -LiteralPath $work -Force | Select-Object -First 1)) {
        Remove-Item -LiteralPath $work
    }
}
