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
    $reportTables = @($Doc.Tables | Where-Object { $_.Range.Paragraphs.Item(1).Range.Style.NameLocal -ne 'Report Cover Item' })
    $objects = @(foreach ($paragraph in $Doc.Paragraphs) {
        $range = $paragraph.Range
        $style = $range.Style.NameLocal
        if ($style -eq 'Captioned Figure') {
            $figureRange = $Doc.Range($range.Start, $range.Start)
        } elseif ($style -eq 'Image Caption' -and $figureRange) {
            $captionRange = $Doc.Range($range.Start, $range.Start)
            [ordered]@{ caption = $range.Text.Trim(); caption_page = [int]$captionRange.Information(3); object_page = [int]$figureRange.Information(3) }
            $figureRange = $null
        } elseif ($style -eq 'Table Caption') {
            $tableIndex++
            if ($tableIndex -le $reportTables.Count) {
                $captionRange = $Doc.Range($range.Start, $range.Start)
                $tableStart = $reportTables[$tableIndex - 1].Range.Start
                $tableRange = $Doc.Range($tableStart, $tableStart)
                [ordered]@{ caption = $range.Text.Trim(); caption_page = [int]$captionRange.Information(3); object_page = [int]$tableRange.Information(3) }
            }
        }
    })
    return [ordered]@{
        version = 1
        pages = [int]$Doc.ComputeStatistics(2)
        toc_count = [int]$Doc.TablesOfContents.Count
        sections = $sections
        toc_entries = $entries
        objects = $objects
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
