param(
  [string]$SourceDir = "e:\HỒ SƠ CÁC NĂM\HỒ SƠ 26 - 27\Kế hoạch và giáo án 26-27\GIÁO ÁN-KH-SGK-TÀI LIỆU THAM CHIẾU\Kế hoạch lớp hoàn thiện",
  [string]$HtmlPath = (Join-Path $PSScriptRoot "index.html"),
  [switch]$DryRun
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression.FileSystem

function Get-CellParagraphs {
  param($tc, $ns)
  $lines = New-Object System.Collections.Generic.List[string]
  if (-not $tc) { return @() }
  foreach ($p in $tc.SelectNodes("./w:p", $ns)) {
    $txt = (($p.SelectNodes(".//w:t", $ns) | ForEach-Object { $_.InnerText }) -join "").Trim()
    $txt = [regex]::Replace($txt, '\s+', ' ').Trim()
    if ($txt) { $lines.Add($txt) }
  }
  return $lines.ToArray()
}

function Get-SubjectClass {
  param([string]$mon)
  $m = $mon.Trim().ToLowerInvariant()
  if ($m -eq "toán") { return "s-toan" }
  if ($m -match "tiếng việt|t\.?\s*việt") { return "s-tv" }
  if ($m -match "khoa học") { return "s-kh" }
  if ($m -match "ls\s*&?\s*đl|lịch sử") { return "s-lsdl" }
  if ($m -match "hđtn") { return "s-hdtn" }
  if ($m -match "tăng cường|tc\s|toán tc") { return "s-tc" }
  return "s-tc"
}

function Get-DayInfo {
  param([string]$rawDay)
  $clean = [regex]::Replace($rawDay, '\s+', ' ').Trim()
  $m = [regex]::Match($clean, '(\d{1,2})/(\d{1,2})/(\d{2,4})')
  if (-not $m.Success) {
    throw "Khong tim thay ngay hop le trong: '$rawDay'"
  }
  $dd = [int]$m.Groups[1].Value
  $mm = [int]$m.Groups[2].Value
  $yy = [int]$m.Groups[3].Value
  if ($yy -lt 100) { $yy += 2000 }
  $dt = [datetime]::new($yy, $mm, $dd)
  $iso = $dt.ToString("yyyy-MM-dd")
  $shortDate = $dt.ToString("dd/MM/yyyy")

  $dayIdx = switch ([int]$dt.DayOfWeek) {
    1 { 0 } # Monday
    2 { 1 } # Tuesday
    3 { 2 } # Wednesday
    4 { 3 } # Thursday
    5 { 4 } # Friday
    6 { 5 } # Saturday
    default { 6 }
  }
  $dayNames = @("Thứ 2", "Thứ 3", "Thứ 4", "Thứ 5", "Thứ 6", "Thứ 7", "Chủ nhật")
  return @{
    iso = $iso
    shortDate = $shortDate
    dayIdx = $dayIdx
    dayLabel = $dayNames[$dayIdx]
  }
}

function ConvertTo-Utf8Json {
  param($obj)
  $raw = $obj | ConvertTo-Json -Depth 8 -Compress
  return [regex]::Replace($raw, '\\u([0-9a-fA-F]{4})', {
    param($m)
    $code = [Convert]::ToInt32($m.Groups[1].Value, 16)
    if ($code -ge 0x80) {
      return [char]$code
    }
    return $m.Value
  })
}

if (-not (Test-Path -LiteralPath $SourceDir)) {
  throw "Khong tim thay thu muc nguon: $SourceDir"
}

$files = Get-ChildItem -LiteralPath $SourceDir -Filter "*.docx" |
  Where-Object { $_.Name -match '^Kế hoạch lớp tuần (\d+)\.docx$' } |
  Sort-Object { [int]([regex]::Match($_.Name, '^Kế hoạch lớp tuần (\d+)\.docx$').Groups[1].Value) }

if ($files.Count -eq 0) {
  throw "Khong tim thay file Ke hoach lop tuan X.docx nao trong $SourceDir"
}

$weeks = New-Object System.Collections.Generic.List[object]
$totalLessons = 0

foreach ($f in $files) {
  $weekNum = [int]([regex]::Match($f.Name, '^Kế hoạch lớp tuần (\d+)\.docx$').Groups[1].Value)
  $zip = [System.IO.Compression.ZipFile]::OpenRead($f.FullName)
  try {
    $entry = $zip.GetEntry("word/document.xml")
    $sr = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
    $xmlStr = $sr.ReadToEnd()
    $sr.Close()
  } finally {
    $zip.Dispose()
  }

  [xml]$doc = $xmlStr
  $ns = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
  $ns.AddNamespace("w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main")

  $weekTitle = "TUẦN $weekNum"
  foreach ($p in $doc.SelectNodes("//w:body/w:p", $ns)) {
    $pt = [regex]::Replace((($p.SelectNodes(".//w:t", $ns) | ForEach-Object { $_.InnerText }) -join ""), '\s+', ' ').Trim()
    if ($pt -match 'TUẦN\s*\d+') {
      $weekTitle = $pt
      break
    }
  }

  $tbl = $doc.SelectNodes("//w:body/w:tbl", $ns)[0]
  if (-not $tbl) { throw "Khong tim thay bang ke hoach trong $($f.Name)" }
  $rows = $tbl.SelectNodes("./w:tr", $ns)

  $curDay = $null
  $lessons = New-Object System.Collections.Generic.List[object]

  for ($r = 1; $r -lt $rows.Count; $r++) {
    $tcs = $rows[$r].SelectNodes("./w:tc", $ns)
    if ($tcs.Count -lt 5) { continue }

    $c0 = @(Get-CellParagraphs $tcs[0] $ns)
    $c1 = @(Get-CellParagraphs $tcs[1] $ns)
    $c2 = @(Get-CellParagraphs $tcs[2] $ns)
    $c3 = @(Get-CellParagraphs $tcs[3] $ns)
    $c4 = @(Get-CellParagraphs $tcs[4] $ns)
    $c5 = if ($tcs.Count -gt 5) { @(Get-CellParagraphs $tcs[5] $ns) } else { @() }
    $c6 = if ($tcs.Count -gt 6) { @(Get-CellParagraphs $tcs[6] $ns) } else { @() }

    if ($c0.Count -gt 0) {
      $curDay = Get-DayInfo ($c0 -join " ")
    }

    $mon = ($c2 -join " ").Trim()
    $bai = ($c4 -join " ").Trim()
    if (-not $mon -and -not $bai) { continue }
    if (-not $curDay) { throw "Thieu ngay cho hang $r trong $($f.Name)" }

    $pNum = [int](($c1 -join "").Trim())
    $pl2a = ($c3 -join " ").Trim()
    $gc = ($c6 -join "; ").Trim()

    $lessonObj = [ordered]@{
      d    = $curDay.dayIdx
      date = $curDay.iso
      p    = $pNum
      mon  = $mon
      cls  = (Get-SubjectClass $mon)
      pl2a = $pl2a
      bai  = $bai
      dc   = @($c5)
      gc   = $gc
    }
    $lessons.Add($lessonObj)
  }

  $dates = @($lessons | ForEach-Object { $_.date } | Sort-Object -Unique)
  $startIso = $dates[0]
  $endIso = $dates[$dates.Count - 1]
  $sd = [datetime]::ParseExact($startIso, "yyyy-MM-dd", $null)
  $ed = [datetime]::ParseExact($endIso, "yyyy-MM-dd", $null)
  $rangeLabel = "{0} – {1}" -f $sd.ToString("dd/MM"), $ed.ToString("dd/MM/yyyy")

  $weeks.Add([ordered]@{
    w          = $weekNum
    title      = $weekTitle
    range      = $rangeLabel
    startDate  = $startIso
    endDate    = $endIso
    lessons    = $lessons.ToArray()
  })
  $totalLessons += $lessons.Count
}

$json = ConvertTo-Utf8Json $weeks.ToArray()
Write-Host ("Parsed {0} weeks, {1} total lessons ({2} bytes JSON)." -f $weeks.Count, $totalLessons, $json.Length)
foreach ($wk in $weeks) {
  $adjCnt = @($wk.lessons | Where-Object { $_.dc.Count -gt 0 }).Count
  Write-Host ("  W{0:00}: {1} ({2} .. {3}) | lessons={4} | adj={5}" -f $wk.w, $wk.range, $wk.startDate, $wk.endDate, $wk.lessons.Count, $adjCnt)
}

if ($DryRun) {
  Write-Host "DryRun enabled: index.html was not modified."
  exit 0
}

if (-not (Test-Path -LiteralPath $HtmlPath)) {
  throw "Khong tim thay index.html tai: $HtmlPath"
}

$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
$htmlContent = [System.IO.File]::ReadAllText($HtmlPath, $utf8NoBom)
$startMarker = "/* __KEHOACH_DATA_START__ */"
$endMarker = "/* __KEHOACH_DATA_END__ */"
$si = $htmlContent.IndexOf($startMarker)
$ei = $htmlContent.IndexOf($endMarker)
if ($si -lt 0 -or $ei -lt 0 -or $ei -le $si) {
  throw "Khong tim thay marker __KEHOACH_DATA_START__ / __KEHOACH_DATA_END__ trong $HtmlPath"
}

$before = $htmlContent.Substring(0, $si + $startMarker.Length)
$after = $htmlContent.Substring($ei)
$replacement = "`nconst KEHOACH_WEEKS = $json;`n"
$newHtml = ($before + $replacement + $after) -replace "`r`n", "`n"
[System.IO.File]::WriteAllText($HtmlPath, $newHtml, $utf8NoBom)
Write-Host "Updated KEHOACH_WEEKS in $HtmlPath successfully."
