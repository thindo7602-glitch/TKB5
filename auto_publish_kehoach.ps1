param(
  [string]$SourceDir = "e:\HỒ SƠ CÁC NĂM\HỒ SƠ 26 - 27\Kế hoạch và giáo án 26-27\GIÁO ÁN-KH-SGK-TÀI LIỆU THAM CHIẾU\Kế hoạch lớp hoàn thiện",
  [string]$RepoDir = $PSScriptRoot
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$htmlPath = Join-Path $RepoDir "index.html"
$syncScript = Join-Path $RepoDir "sync_kehoach.ps1"

if (-not (Test-Path -LiteralPath $syncScript)) {
  throw "Không tìm thấy sync_kehoach.ps1 tại: $syncScript"
}
if (-not (Test-Path -LiteralPath $htmlPath)) {
  throw "Không tìm thấy index.html tại: $htmlPath"
}

Write-Host "[1/4] Đồng bộ nhánh main từ GitHub..."
git -C $RepoDir pull --ff-only origin main
if ($LASTEXITCODE -ne 0) {
  throw "git pull --ff-only origin main thất bại (mã thoát $LASTEXITCODE)."
}

Write-Host "[2/4] Quét thư mục kế hoạch và giáo án (từ Tuần 14) để cập nhật..."
& $syncScript -SourceDir $SourceDir -HtmlPath $htmlPath
if ($LASTEXITCODE -ne 0) {
  throw "sync_kehoach.ps1 thất bại (mã thoát $LASTEXITCODE)."
}
$gaScript = Join-Path $RepoDir "sync_giaoan.ps1"
if (Test-Path -LiteralPath $gaScript) {
  & $gaScript -MinWeek 14
  if ($LASTEXITCODE -ne 0) {
    throw "sync_giaoan.ps1 thất bại (mã thoát $LASTEXITCODE)."
  }
}

Write-Host "[3/4] Kiểm tra an toàn dữ liệu và cấu trúc 5 tab..."
$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
$html = [System.IO.File]::ReadAllText($htmlPath, $utf8NoBom)

foreach ($paneId in @("tabpane-dashboard", "tabpane-tkb", "tabpane-kehoach", "tabpane-phulai", "tabpane-settings")) {
  if ($html -notmatch [regex]::Escape("id=`"$paneId`"")) {
    throw "Thiếu tab bắt buộc '$paneId' trong index.html."
  }
}

$m = [regex]::Match($html, 'const KEHOACH_WEEKS = (\[.*?\]);', [System.Text.RegularExpressions.RegexOptions]::Singleline)
if (-not $m.Success) {
  throw "Không tìm thấy KEHOACH_WEEKS trong index.html."
}
$weeks = $m.Groups[1].Value | ConvertFrom-Json
if ($null -eq $weeks -or $weeks.Count -lt 14) {
  throw "Số tuần bóc tách bất thường ($($weeks.Count) < 14). Hủy commit để đảm bảo an toàn."
}

$totalLessons = 0
$maxWeek = 0
foreach ($wk in $weeks) {
  $cnt = @($wk.lessons).Count
  if ($cnt -le 0) {
    throw "Tuần $($wk.w) có 0 tiết học. Hủy commit để đảm bảo an toàn."
  }
  $totalLessons += $cnt
  if ([int]$wk.w -gt $maxWeek) { $maxWeek = [int]$wk.w }
}

Write-Host "[4/4] Kiểm tra thay đổi Git và xuất bản lên origin main..."
$changed = git -C $RepoDir status --porcelain index.html giaoan
if ([string]::IsNullOrWhiteSpace(($changed -join ""))) {
  Write-Host ("NO_CHANGES: Đã đồng bộ mới nhất (Tuần 1..{0}, tổng {1} tiết). Không cần push." -f $maxWeek, $totalLessons)
  exit 0
}

git -C $RepoDir add index.html giaoan
if ($LASTEXITCODE -ne 0) { throw "git add index.html giaoan thất bại." }

$commitMsg = "chore(kehoach): auto-sync weekly plans (W1-W$maxWeek, $totalLessons lessons)"
git -C $RepoDir commit -m $commitMsg
if ($LASTEXITCODE -ne 0) { throw "git commit thất bại." }

git -C $RepoDir push origin main
if ($LASTEXITCODE -ne 0) { throw "git push origin main thất bại." }

$shortHash = (git -C $RepoDir rev-parse --short HEAD).Trim()
Write-Host ("PUBLISHED: commit {0} | Tuần 1..{1} ({2} tiết) | https://thindo7602-glitch.github.io/TKB5/" -f $shortHash, $maxWeek, $totalLessons)
