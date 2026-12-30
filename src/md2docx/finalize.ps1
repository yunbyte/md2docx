# md2docx finalize — update fields/TOC and export PDF via Microsoft Word.
# Runs on Windows with Word installed. Rewrites the DOCX in place (fields get
# cached results) and writes the PDF.
param(
  [Parameter(Mandatory = $true)][string]$In,
  [string]$Pdf = '',
  [string]$Report = ''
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
  if ($Pdf -ne '') {
    $doc.ExportAsFixedFormat($Pdf, 17)     # wdExportFormatPDF
  }

  if ($Report -ne '') {
    $reportItems = @()
    $thanksTitle = "$([char]0x81F4)$([char]0x8C22)"
    $tablePrefix = "$([char]0x8868)"

    $bodyStartPhys = 1
    if ($tocCount -gt 0) {
      $tr = $doc.TablesOfContents.Item($tocCount).Range.Duplicate
      $tr.Collapse(0)
      $bodyStartPhys = [int]$tr.Information(3) + 1
    }
    $bodyEndPhys = $pages
    foreach ($p in $doc.Paragraphs) {
      $tx = ($p.Range.Text -replace '\s+', '')
      if ($p.Range.Information(3) -gt $bodyStartPhys -and $tx -eq $thanksTitle) {
        $bodyEndPhys = [int]$p.Range.Information(3) - 1
        break
      }
    }

    function Get-PrevBodyPara($para) {
      $cur = $para.Previous()
      $guard = 0
      while ($cur -ne $null -and $guard -lt 8) {
        $raw = $cur.Range.Text
        if ($raw.IndexOf([char]12) -ge 0) { return $null }
        $clean = ($raw -replace '[\r\n\x07\s]+', '')
        if ($clean -ne '') { return $cur }
        $cur = $cur.Previous()
        $guard++
      }
      return $null
    }

    function Get-RemainingCm($prevPara) {
      $ps = $prevPara.Range.Sections.Item(1).PageSetup
      $bodyBottom = [double]$ps.PageHeight - [double]$ps.BottomMargin
      $endR = $prevPara.Range.Duplicate
      if ($endR.End -gt $endR.Start) { $null = $endR.MoveEnd(1, -1) }
      $endR.Collapse(0)
      $y = [double]$endR.Information(6)
      $remPt = $bodyBottom - ($y + 18.0)
      return [Math]::Round($remPt / 28.3465, 1)
    }

    foreach ($sh in $doc.InlineShapes) {
      $fp = $sh.Range.Paragraphs.Item(1)
      $phys = [int]$fp.Range.Information(3)
      if ($phys -lt $bodyStartPhys -or $phys -gt $bodyEndPhys) { continue }
      $ps = $fp.Range.Sections.Item(1).PageSetup
      $topM = [double]$ps.TopMargin
      $figTop = [double]$fp.Range.Information(6)
      if ($figTop -gt ($topM + 60.0)) { continue }
      $prev = Get-PrevBodyPara $fp
      if ($prev -eq $null) { continue }
      $prevPhys = [int]$prev.Range.Information(3)
      if ($prevPhys -ne ($phys - 1)) { continue }
      $remCm = Get-RemainingCm $prev
      if ($remCm -ge 3.0) {
        $cap = ''
        $nxt = $fp.Next()
        if ($nxt -ne $null) { $cap = ($nxt.Range.Text -replace '[\r\n\x07]+', '').Trim() }
        $prevPrinted = [int]$prev.Range.Information(1)
        $figPrinted = [int]$fp.Range.Information(1)
        $hCm = [Math]::Round([double]$sh.Height / 28.3465, 1)
        $wCm = [Math]::Round([double]$sh.Width / 28.3465, 1)
        $snip = (($prev.Range.Text -replace '[\r\n\x07]+', '').Trim())
        $reportItems += [PSCustomObject]@{
          sort_page    = $prevPhys
          kind         = 'fig'
          caption      = $cap
          prev_printed = $prevPrinted
          prev_phys    = $prevPhys
          next_printed = $figPrinted
          next_phys    = $phys
          rem_cm       = $remCm
          width_cm     = $wCm
          height_cm    = $hCm
          rows         = 0
          prev_snip    = $snip
        }
      }
    }

    foreach ($tbl in $doc.Tables) {
      $firstP = $tbl.Range.Paragraphs.Item(1)
      $phys = [int]$firstP.Range.Information(3)
      if ($phys -lt $bodyStartPhys -or $phys -gt $bodyEndPhys) { continue }
      $anchor = $firstP
      $cap = ''
      $maybeCap = $firstP.Previous()
      if ($maybeCap -ne $null) {
        $ct = ($maybeCap.Range.Text -replace '[\r\n\x07]+', '').Trim()
        if ($ct.StartsWith($tablePrefix)) {
          $anchor = $maybeCap
          $cap = $ct
          $phys = [int]$anchor.Range.Information(3)
        }
      }
      $ps = $anchor.Range.Sections.Item(1).PageSetup
      $topM = [double]$ps.TopMargin
      $tblTop = [double]$anchor.Range.Information(6)
      if ($tblTop -gt ($topM + 60.0)) { continue }
      $prev = Get-PrevBodyPara $anchor
      if ($prev -eq $null) { continue }
      $prevPhys = [int]$prev.Range.Information(3)
      if ($prevPhys -ne ($phys - 1)) { continue }
      $remCm = Get-RemainingCm $prev
      if ($remCm -ge 3.0) {
        $prevPrinted = [int]$prev.Range.Information(1)
        $tblPrinted = [int]$anchor.Range.Information(1)
        $rowsCnt = $tbl.Rows.Count
        $snip = (($prev.Range.Text -replace '[\r\n\x07]+', '').Trim())
        $reportItems += [PSCustomObject]@{
          sort_page    = $prevPhys
          kind         = 'tbl'
          caption      = $cap
          prev_printed = $prevPrinted
          prev_phys    = $prevPhys
          next_printed = $tblPrinted
          next_phys    = $phys
          rem_cm       = $remCm
          width_cm     = 0
          height_cm    = 0
          rows         = $rowsCnt
          prev_snip    = $snip
        }
      }
    }

    $json = ConvertTo-Json -InputObject @($reportItems) -Depth 4
    [System.IO.File]::WriteAllText($Report, $json, (New-Object System.Text.UTF8Encoding($false)))
  }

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
