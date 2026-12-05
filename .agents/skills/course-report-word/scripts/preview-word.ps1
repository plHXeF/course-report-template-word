param(
    [Parameter(Mandatory = $true)][string]$Document,
    [Parameter(Mandatory = $true)][string]$Pdf,
    [string]$UpdatedDocx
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
    $doc.Close(0)
    $doc = $null

    [IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($pdfPath)) | Out-Null
    Copy-Item -LiteralPath $workingPdf -Destination $pdfPath -Force
    if ($UpdatedDocx) {
        [IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($updatedPath)) | Out-Null
        Copy-Item -LiteralPath $workingDoc -Destination $updatedPath -Force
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
