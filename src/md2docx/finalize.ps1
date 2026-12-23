# md2docx finalize — update fields/TOC and export PDF via Microsoft Word.
# Runs on Windows with Word installed. Rewrites the DOCX in place (fields get
# cached results) and writes the PDF.
param(
  [Parameter(Mandatory = $true)][string]$In,
  [Parameter(Mandatory = $true)][string]$Pdf
)
$ErrorActionPreference = 'Stop'

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0

$pages = 0
$tocCount = 0
$tocPages = 0
$hfUpdated = 0
$cached = 0
$lastPages = @()
$tocLines = @()

try {
  $doc = $word.Documents.Open($In, $false, $false, $false)
  $doc.Repaginate()
  $null = $doc.Fields.Update()

  for ($i = 1; $i -le $doc.TablesOfContents.Count; $i++) {
    $null = $doc.TablesOfContents.Item($i).Update()
  }

  foreach ($sec in $doc.Sections) {
    foreach ($hf in $sec.Headers) { if ($hf.Exists) { $null = $hf.Range.Fields.Update(); $hfUpdated++ } }
    foreach ($hf in $sec.Footers) { if ($hf.Exists) { $null = $hf.Range.Fields.Update(); $hfUpdated++ } }
  }

  # Cache each footer PAGE field's displayed result with its section's last
  # page number (text-box page numbers clip two-digit results otherwise).
  foreach ($sec in $doc.Sections) {
    $r = $sec.Range.Duplicate
    $r.Collapse(0)                       # wdCollapseEnd
    $pg = $r.Information(1)              # wdActiveEndPageNumber
    $lastPages += $pg
    foreach ($hf in $sec.Footers) {
      if (-not $hf.Exists) { continue }
      foreach ($f in $hf.Range.Fields) {
        if ($f.Type -eq 33) { $f.Result.Text = [string]$pg; $cached++ }   # 33 = wdFieldPage
      }
    }
  }

  $doc.Repaginate()
  $pages = $doc.ComputeStatistics(2)     # wdStatisticPages
  $tocCount = $doc.TablesOfContents.Count
  $doc.Save()
  $doc.ExportAsFixedFormat($Pdf, 17)     # wdExportFormatPDF

  for ($i = 1; $i -le $tocCount; $i++) {
    $r = $doc.TablesOfContents.Item($i).Range
    $startPg = $r.Information(1)
    $r2 = $r.Duplicate
    $r2.Collapse(0)
    $tocPages = $r2.Information(1) - $startPg + 1
    foreach ($p in $r.Paragraphs) {
      $parts = $p.Range.Text -split "`t" | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' }
      if ($parts.Count -gt 0) { $tocLines += ($parts -join ' | ') }
    }
  }

  $doc.Close($false)
} finally {
  $word.Quit()
}

Write-Output ("pages=$pages tocEntries=$tocCount tocPages=$tocPages headersFootersUpdated=$hfUpdated pageFieldsCached=$cached")
Write-Output ("lastPagePerSection: " + ($lastPages -join ','))
Write-Output '---- TOC text ----'
$tocLines | ForEach-Object { Write-Output $_ }
Write-Output 'finalize finished'
