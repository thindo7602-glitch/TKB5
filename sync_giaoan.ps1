param(
    [int]$MinWeek = 14,
    [int]$ImageWidth = 1080,
    [long]$JpegQuality = 68,
    [switch]$Force
)

$ErrorActionPreference = 'Stop'

$SourceDir = 'E:\HỒ SƠ CÁC NĂM\HỒ SƠ 26 - 27\Kế hoạch và giáo án 26-27\GIÁO ÁN-KH-SGK-TÀI LIỆU THAM CHIẾU\Giáo án hoàn thiện'
$RepoDir   = 'E:\HỒ SƠ CÁC NĂM\HỒ SƠ 26 - 27\TKB5'
$IndexPath = Join-Path $RepoDir 'index.html'
$OutRoot   = Join-Path $RepoDir 'giaoan'
$ManifestPath = Join-Path $OutRoot 'manifest.json'

if (-not (Test-Path -LiteralPath $OutRoot)) {
    New-Item -ItemType Directory -Path $OutRoot -Force | Out-Null
}

# Load WinRT + Drawing assemblies for PDF -> JPEG rendering
Add-Type -AssemblyName System.Runtime.WindowsRuntime
Add-Type -AssemblyName System.Drawing

$asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() |
    Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' })[0]
$asTaskVoid = ([System.WindowsRuntimeSystemExtensions].GetMethods() |
    Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction' })[0]

function Await-WinRT($op, [Type]$resultType) {
    $t = $asTaskGeneric.MakeGenericMethod($resultType).Invoke($null, @($op))
    $t.Wait()
    return $t.Result
}
function Await-WinRTAction($op) {
    $t = $asTaskVoid.Invoke($null, @($op))
    $t.Wait()
}

[Windows.Storage.StorageFile, Windows.Storage, ContentType=WindowsRuntime] | Out-Null
[Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType=WindowsRuntime] | Out-Null
[Windows.Data.Pdf.PdfPageRenderOptions, Windows.Data.Pdf, ContentType=WindowsRuntime] | Out-Null
[Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType=WindowsRuntime] | Out-Null
[Windows.Storage.Streams.DataReader, Windows.Storage.Streams, ContentType=WindowsRuntime] | Out-Null

# JPEG encoder setup
$jpegCodec = [System.Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object { $_.MimeType -eq 'image/jpeg' }
$encParams = New-Object System.Drawing.Imaging.EncoderParameters(1)
$encParams.Param[0] = New-Object System.Drawing.Imaging.EncoderParameter([System.Drawing.Imaging.Encoder]::Quality, $JpegQuality)

# Parse KEHOACH_WEEKS from index.html to map sections -> (d, p) slots
$idxText = [System.IO.File]::ReadAllText($IndexPath, [System.Text.Encoding]::UTF8)
$mData = [regex]::Match($idxText, '/\*\s*__KEHOACH_DATA_START__\s*\*/\s*const\s+KEHOACH_WEEKS\s*=\s*(\[[\s\S]*?\]);\s*/\*\s*__KEHOACH_DATA_END__\s*\*/')
if (-not $mData.Success) { throw "Could not find KEHOACH_WEEKS block in index.html" }
$kehoachWeeks = $mData.Groups[1].Value | ConvertFrom-Json

# Load existing manifest if available
$manifestObj = @{
    minWeek = $MinWeek
    updatedAt = (Get-Date -Format 'yyyy-MM-ddTHH:mm:ssK')
    weeks = @{}
}
if ((Test-Path -LiteralPath $ManifestPath) -and (-not $Force)) {
    try {
        $old = [System.IO.File]::ReadAllText($ManifestPath, [System.Text.Encoding]::UTF8) | ConvertFrom-Json
        if ($old.weeks) {
            foreach ($prop in $old.weeks.PSObject.Properties) {
                $manifestObj.weeks[$prop.Name] = $prop.Value
            }
        }
    } catch {}
}

# Find all Giáo án Tuần <N>.docx where N >= MinWeek
$weekFiles = @{}
Get-ChildItem -LiteralPath $SourceDir -Filter '*.docx' -File | ForEach-Object {
    if ($_.Name -match '(?i)^Giáo án\s+Tuần\s+(\d+)\.docx$') {
        $wn = [int]$matches[1]
        if ($wn -ge $MinWeek) {
            $weekFiles[$wn] = $_.FullName
        }
    }
}

if ($weekFiles.Count -eq 0) {
    Write-Host "No Giáo án files found for Week >= $MinWeek."
    exit 0
}

function Normalize-SubjectKey([string]$s) {
    $u = $s.Trim().ToUpperInvariant()
    if ($u -match 'TĂNG CƯỜNG') { return 'TC' }
    if ($u -match 'TIẾNG VIỆT') { return 'TV' }
    if ($u -match '^TOÁN' -or $u -eq 'TOÁN') { return 'TOAN' }
    if ($u -match 'KHOA HỌC') { return 'KH' }
    if ($u -match 'LỊCH SỬ') { return 'LSDL' }
    if ($u -match 'HOẠT ĐỘNG TRẢI NGHIỆM|HĐTN|SINH HOẠT') { return 'HDTN' }
    return ''
}

function Match-PlanSubjectKey([string]$mon) {
    $u = $mon.Trim().ToUpperInvariant()
    if ($u -match 'TĂNG CƯỜNG|TC\s*TOÁN|ÔN TOÁN') { return 'TC' }
    if ($u -match 'TIẾNG VIỆT') { return 'TV' }
    if ($u -match 'TOÁN') { return 'TOAN' }
    if ($u -match 'KHOA HỌC') { return 'KH' }
    if ($u -match 'LỊCH SỬ|ĐỊA LÍ|LS') { return 'LSDL' }
    if ($u -match 'HĐTN|HOẠT ĐỘNG TRẢI NGHIỆM') { return 'HDTN' }
    return ''
}

function Render-PdfToJpegs([string]$pdfPath, [string]$outDir, [int]$width) {
    if (-not (Test-Path -LiteralPath $outDir)) {
        New-Item -ItemType Directory -Path $outDir -Force | Out-Null
    }
    $sf = Await-WinRT ([Windows.Storage.StorageFile]::GetFileFromPathAsync($pdfPath)) ([Windows.Storage.StorageFile])
    $pdfDoc = Await-WinRT ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($sf)) ([Windows.Data.Pdf.PdfDocument])
    $count = [int]$pdfDoc.PageCount

    for ($i = 0; $i -lt $count; $i++) {
        $page = $pdfDoc.GetPage([uint32]$i)
        $stream = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
        $opts = New-Object Windows.Data.Pdf.PdfPageRenderOptions
        $opts.DestinationWidth = [uint32]$width
        Await-WinRTAction ($page.RenderToStreamAsync($stream, $opts))

        $size = [uint32]$stream.Size
        $stream.Seek(0)
        $reader = New-Object Windows.Storage.Streams.DataReader($stream.GetInputStreamAt(0))
        $null = Await-WinRT ($reader.LoadAsync($size)) ([uint32])
        $bytes = New-Object byte[] $size
        $reader.ReadBytes($bytes)
        $reader.Dispose()
        $stream.Dispose()
        $page.Dispose()

        $ms = New-Object System.IO.MemoryStream(,$bytes)
        $bmp = [System.Drawing.Image]::FromStream($ms)
        $outFile = Join-Path $outDir ("p{0:D2}.jpg" -f ($i + 1))
        $bmp.Save($outFile, $jpegCodec, $encParams)
        $bmp.Dispose()
        $ms.Dispose()
    }
    return $count
}

$word = $null
try {
    foreach ($wn in ($weekFiles.Keys | Sort-Object)) {
        $docxPath = $weekFiles[$wn]
        $docxInfo = Get-Item -LiteralPath $docxPath
        $wKey = "$wn"
        $wDir = Join-Path $OutRoot ("w{0}" -f $wn)

        # Check if already up to date
        if ((-not $Force) -and $manifestObj.weeks.ContainsKey($wKey)) {
            $existing = $manifestObj.weeks[$wKey]
            if ($existing.sourceMtime -eq $docxInfo.LastWriteTimeUtc.ToString('o') -and (Test-Path -LiteralPath $wDir)) {
                Write-Host "Week ${wn}: already up to date ($($existing.totalPages) pages), skipping."
                continue
            }
        }

        Write-Host "Processing Week $wn ($($docxInfo.Name))..."

        # Use existing KHBD Tuần <N>.pdf when present & up-to-date (avoids Word ExportAsFixedFormat hang)
        $pdfCandidate = Join-Path $SourceDir ("KHBD Tuần {0}.pdf" -f $wn)
        $tempPdf = $null
        $pdfToUse = $null
        if (Test-Path -LiteralPath $pdfCandidate) {
            $pdfInfo = Get-Item -LiteralPath $pdfCandidate
            if ($pdfInfo.LastWriteTimeUtc -ge $docxInfo.LastWriteTimeUtc.AddSeconds(-5)) {
                $pdfToUse = $pdfCandidate
            }
        }

        if (-not $word) {
            $word = New-Object -ComObject Word.Application
            $word.Visible = $false
            $word.DisplayAlerts = 0
        }

        $doc = $word.Documents.Open($docxPath, $false, $true) # ReadOnly = $true
        try {
            if (-not $pdfToUse) {
                $tempPdf = Join-Path $env:TEMP ("tkb5_khbd_w{0}_{1}.pdf" -f $wn, [guid]::NewGuid().ToString('N').Substring(0,8))
                $doc.ExportAsFixedFormat($tempPdf, 17) # 17 = wdExportFormatPDF
                $pdfToUse = $tempPdf
            }

            # Fast extraction: read top-level headings from XML (< 0.1s) and use Word.Find on "I. YÊU CẦU CẦN ĐẠT" (only ~18 COM jumps!)
            Add-Type -AssemblyName System.IO.Compression.FileSystem
            $zip = [System.IO.Compression.ZipFile]::OpenRead($docxPath)
            $sr = New-Object System.IO.StreamReader($zip.GetEntry('word/document.xml').Open(), [System.Text.Encoding]::UTF8)
            [xml]$xml = $sr.ReadToEnd()
            $sr.Close()
            $zip.Dispose()
            $ns = New-Object System.Xml.XmlNamespaceManager($xml.NameTable)
            $ns.AddNamespace('w', 'http://schemas.openxmlformats.org/wordprocessingml/2006/main')
            $bodyParas = $xml.SelectNodes('//w:body/w:p', $ns)

            $xmlLines = New-Object System.Collections.Generic.List[string]
            foreach ($bp in $bodyParas) {
                $t = (($bp.SelectNodes('.//w:t', $ns) | ForEach-Object { $_.InnerText }) -join '').Trim()
                if ($t.Length -gt 0) { $xmlLines.Add($t) }
            }

            # Get exact page number of each "I. YÊU CẦU CẦN ĐẠT" via Word.Find (~18 fast hits)
            $hitPages = New-Object System.Collections.Generic.List[int]
            $rng = $doc.Content.Duplicate
            $rng.Find.ClearFormatting()
            $rng.Find.Text = 'I. YÊU CẦU CẦN ĐẠT'
            $rng.Find.Forward = $true
            $rng.Find.Wrap = 0 # wdFindStop
            $rng.Find.MatchCase = $false
            while ($rng.Find.Execute()) {
                if (-not $rng.Information(12)) {
                    $pg = [int]$rng.Information(3)
                    $hitPages.Add($pg)
                }
                $rng.Collapse(0) # wdCollapseEnd
            }

            $sections = New-Object System.Collections.Generic.List[object]
            $curSubj = ''
            $hitIdx = 0
            for ($k = 0; $k -lt $xmlLines.Count; $k++) {
                $t = $xmlLines[$k]
                $u = $t.ToUpperInvariant()

                if ($u -in @('TIẾNG VIỆT','TOÁN','KHOA HỌC','LỊCH SỬ VÀ ĐỊA LÍ','LỊCH SỬ & ĐỊA LÍ','HOẠT ĐỘNG TRẢI NGHIỆM') -or $u -match '^TOÁN TĂNG CƯỜNG:?$') {
                    $curSubj = Normalize-SubjectKey $u
                }

                if ($u -match '^I\.\s*YÊU CẦU CẦN ĐẠT') {
                    $titleParts = New-Object System.Collections.Generic.List[string]
                    for ($b = $k - 1; $b -ge [Math]::Max(0, $k - 4); $b--) {
                        $bt = $xmlLines[$b]
                        $bu = $bt.ToUpperInvariant()
                        if ($bu -match '^IV\.|^III\.|^II\.|^I\.|KÝ DUYỆT') { break }
                        if ($bu -match '^[.\u2026_\-\s]+$') { continue }
                        if ($bu -in @('TIẾNG VIỆT','TOÁN','KHOA HỌC','LỊCH SỬ VÀ ĐỊA LÍ','LỊCH SỬ & ĐỊA LÍ','HOẠT ĐỘNG TRẢI NGHIỆM')) {
                            $curSubj = Normalize-SubjectKey $bu
                            break
                        }
                        if ($bu -match '^TOÁN TĂNG CƯỜNG:?$') {
                            $curSubj = 'TC'
                            $titleParts.Insert(0, $bt)
                            break
                        }
                        if ($bu -match '^KẾ HOẠCH BÀI DẠY|^TUẦN\s+\d+|^MÔN:|^LỚP:') { break }
                        $titleParts.Insert(0, $bt)
                        if ($titleParts.Count -ge 2) { break }
                    }
                    $fullTitle = ($titleParts -join ' — ').Trim()
                    $isDouble = ($fullTitle -match '(?i)TIẾT\s*1\s*[-–]\s*2')
                    $pgNum = if ($hitIdx -lt $hitPages.Count) { $hitPages[$hitIdx] } else { 1 }
                    $hitIdx++
                    $sections.Add([pscustomobject]@{
                        subj = $curSubj
                        title = $fullTitle
                        isDouble = $isDouble
                        startPage = $pgNum
                        endPage = $pgNum
                        slots = @()
                    })
                }
            }

            $totalPages = [int]$doc.ComputeStatistics(2) # 2 = wdStatisticPages
            for ($si = 0; $si -lt $sections.Count; $si++) {
                if ($si -lt $sections.Count - 1) {
                    $nextStart = $sections[$si + 1].startPage
                    $sections[$si].endPage = [Math]::Max($sections[$si].startPage, $nextStart - 1)
                } else {
                    $sections[$si].endPage = $totalPages
                }
            }
        } finally {
            $doc.Close($false)
        }

        # Render PDF pages to JPEGs
        if (Test-Path -LiteralPath $wDir) {
            Remove-Item -LiteralPath (Join-Path $wDir '*.jpg') -Force -ErrorAction SilentlyContinue
        }
        $renderedPages = Render-PdfToJpegs -pdfPath $pdfToUse -outDir $wDir -width $ImageWidth
        if ($sections.Count -gt 0) {
            $sections[$sections.Count - 1].endPage = $renderedPages
        }
        if ($tempPdf -and (Test-Path -LiteralPath $tempPdf)) {
            Remove-Item -LiteralPath $tempPdf -Force -ErrorAction SilentlyContinue
        }

        # Map sections to KEHOACH_WEEKS slots for this week
        $wkPlan = $kehoachWeeks | Where-Object { $_.w -eq $wn } | Select-Object -First 1
        $slotMap = @{}
        if ($wkPlan) {
            # Group GVCN plan lessons by subject key in chronological (d, p) order
            $planBySubj = @{}
            $orderedLessons = $wkPlan.lessons | Sort-Object d, p
            foreach ($ls in $orderedLessons) {
                # Skip SHDC (Mon P1, GV TPT Đội) because Giáo án GVCN starts from HĐGD theo chủ đề + SHL
                if ($ls.d -eq 0 -and $ls.p -eq 1 -and ($ls.mon -match 'HĐTN')) { continue }
                $sk = Match-PlanSubjectKey $ls.mon
                if (-not $sk) { continue }
                if (-not $planBySubj.ContainsKey($sk)) {
                    $planBySubj[$sk] = New-Object System.Collections.Generic.List[object]
                }
                $planBySubj[$sk].Add($ls)
            }

            $cursorBySubj = @{}
            foreach ($sec in $sections) {
                $sk = $sec.subj
                if (-not $sk -or -not $planBySubj.ContainsKey($sk)) { continue }
                if (-not $cursorBySubj.ContainsKey($sk)) { $cursorBySubj[$sk] = 0 }
                $list = $planBySubj[$sk]
                $take = if ($sec.isDouble) { 2 } else { 1 }
                $matched = @()
                for ($t = 0; $t -lt $take; $t++) {
                    $ci = $cursorBySubj[$sk]
                    if ($ci -lt $list.Count) {
                        $ls = $list[$ci]
                        $slotId = "$($ls.d)|$($ls.p)"
                        $matched += $slotId
                        $slotMap[$slotId] = @{
                            title = $sec.title
                            start = $sec.startPage
                            end   = $sec.endPage
                        }
                        $cursorBySubj[$sk] = $ci + 1
                    }
                }
                $sec.slots = $matched
            }
        }

        $manifestObj.weeks[$wKey] = @{
            week = $wn
            totalPages = $renderedPages
            sourceFile = $docxInfo.Name
            sourceMtime = $docxInfo.LastWriteTimeUtc.ToString('o')
            dir = ("giaoan/w{0}" -f $wn)
            slots = $slotMap
            sections = @($sections | ForEach-Object {
                @{
                    subj = $_.subj
                    title = $_.title
                    start = $_.startPage
                    end = $_.endPage
                    slots = $_.slots
                }
            })
        }

        $totalMB = [Math]::Round(((Get-ChildItem -LiteralPath $wDir -Filter '*.jpg' | Measure-Object Length -Sum).Sum / 1MB), 2)
        Write-Host ("  -> Week {0}: {1} pages rendered ({2} MB), {3} sections, {4} lesson slots mapped." -f $wn, $renderedPages, $totalMB, $sections.Count, $slotMap.Count)
    }
} finally {
    if ($word) {
        try { $word.Quit() } catch {}
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null
    }
}

$manifestObj.updatedAt = (Get-Date -Format 'yyyy-MM-ddTHH:mm:ssK')
$json = $manifestObj | ConvertTo-Json -Depth 8
[System.IO.File]::WriteAllText($ManifestPath, ($json -replace "`r`n", "`n"), (New-Object System.Text.UTF8Encoding($false)))
Write-Host "Manifest saved to $ManifestPath"
