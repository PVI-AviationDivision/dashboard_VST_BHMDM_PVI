# ------------------------------------------------------------------
#  Tạo tin nhắn báo cáo ngắn từ data.js và copy vào clipboard (dán Zalo)
#  File lưu UTF-8 có BOM để Windows PowerShell 5.1 đọc đúng tiếng Việt.
# ------------------------------------------------------------------
param([string]$Root = (Split-Path -Parent $PSScriptRoot), [switch]$Auto)
$ErrorActionPreference = 'Stop'

$Link = 'https://pvi-aviationdivision.github.io/dashboard_VST_BHMDM_PVI/'

$store = Join-Path $Root 'BaoCao\_tonghop.csv'
if (Test-Path $store) {
  # đọc file tổng hợp CSV (nhanh, không giới hạn dung lượng như ConvertFrom-Json của PS 5.1)
  $rows = @(Import-Csv -Path $store -Encoding UTF8)
} else {
  $raw = [IO.File]::ReadAllText((Join-Path $Root 'data.js'), [Text.Encoding]::UTF8)
  $json = $raw.Substring($raw.IndexOf('{'), $raw.LastIndexOf('}') - $raw.IndexOf('{') + 1)
  $rows = @(($json | ConvertFrom-Json).rows)
}

$vi = [Globalization.CultureInfo]::GetCultureInfo('vi-VN')
function N($x) { return ([double]$x).ToString('N0', $vi) }
function P($a, $b) { if ($b -eq 0) { return '0' } ; return ([double]$a * 100 / $b).ToString('0.0', $vi) }
function DMY([string]$s) { $p = $s.Split('-'); return $p[2] + '/' + $p[1] + '/' + $p[0] }

$GList = @($rows | Where-Object { $_.loai -eq 'G' })
# một đơn hủy cho mỗi đơn gốc (lấy SĐBS sớm nhất)
$origBy = @{}; foreach ($og in $GList) { $origBy[$og.goc] = $og }
$cancelBy = @{}
# SĐBS sửa phí không phải đơn hủy: phí SĐBS khác phí đơn gốc, hoặc đơn đã xác nhận trong $FeeFix (số đơn = phí đúng).
# Quy tắc này phải giống FEE_FIX trong index.html.
$FeeFix = @{ '26/02/35/KHAC/P000977' = 700000 }
$adjBy = @{}
foreach ($h in @($rows | Where-Object { $_.loai -eq 'H' } | Sort-Object ngay, don)) {
  $o = $origBy[$h.goc]; $p = [math]::Abs([double]$h.phi)
  if ($o -and $FeeFix.ContainsKey($h.goc) -and -not $adjBy.ContainsKey($h.goc)) { $adjBy[$h.goc] = $FeeFix[$h.goc] - [double]$o.phi; continue }
  if ($o -and -not $FeeFix.ContainsKey($h.goc) -and $p -ne 0 -and $p -ne [double]$o.phi) { Write-Host "[CANH BAO] SĐBS $($h.don) có phí $(N $p) đ khác phí đơn gốc $(N $o.phi) đ: chưa tính là hủy, cần xác nhận là sửa phí hay hủy."; continue }
  if (-not $cancelBy.ContainsKey($h.goc)) { $cancelBy[$h.goc] = $h }
}
$CList = @($cancelBy.Values)

$last = ($rows | ForEach-Object { $_.ngay } | Where-Object { $_ } | Sort-Object | Select-Object -Last 1)
$month = $last.Substring(0, 7)
$first = ($rows | ForEach-Object { $_.ngay } | Where-Object { $_ } | Sort-Object | Select-Object -First 1)

$dG = @($GList | Where-Object { $_.ngay -eq $last }).Count
$dH = @($CList | Where-Object { $_.ngay -eq $last }).Count
$mG = @($GList | Where-Object { $_.ngay.StartsWith($month) }).Count
$mH = @($CList | Where-Object { $_.ngay.StartsWith($month) }).Count
$tG = $GList.Count; $tH = $CList.Count

$phiG = 0; foreach ($og in $GList) { $phiG += [double]$og.phi }
$phiH = 0; foreach ($cx in $CList) { if ($origBy.ContainsKey($cx.goc)) { $phiH += [double]$origBy[$cx.goc].phi } else { $phiH += [double]$cx.phi } }
foreach ($k in $adjBy.Keys) { $phiG += $adjBy[$k]; if ($cancelBy.ContainsKey($k)) { $phiH += $adjBy[$k] } }
$mm = $month.Split('-'); $monthLabel = $mm[1] + '/' + $mm[0]
# iPhone Duo: cùng Mã SP, nhận diện bằng phí Duo + giá máy từ 64 tr (iPhone thường cao nhất 63,49 tr)
$duoG = @($GList | Where-Object { [double]$_.phi -gt 700000 -and ([double]$_.stbh -ge 64000000 -or [double]$_.stbh -eq 0) })
$duoGocs = @{}; foreach ($og in $duoG) { $duoGocs[$og.goc] = 1 }
$duoH = @($CList | Where-Object { $duoGocs.ContainsKey($_.goc) })

$msg = (@(
  "📊 BÁO CÁO BH MỘT ĐỔI MỘT – VIETTEL STORE",
  "Số liệu đến ngày $(DMY $last)",
  "",
  "▪️ Ngày $(DMY $last): +$(N $dG) đơn ghi nhận, $(N $dH) đơn hủy",
  "▪️ Tháng ${monthLabel}: $(N $mG) ghi nhận – $(N $mH) hủy – $(N ($mG - $mH)) đơn thực tế",
  "▪️ Lũy kế từ $(DMY $first): $(N $tG) ghi nhận – $(N $tH) hủy – $(N ($tG - $tH)) đơn thực tế (tỷ lệ hủy $(P $tH $tG)%)",
  "▪️ Phí BH thực tế lũy kế: $(N ($phiG - $phiH)) đ",
  $(if ($duoG.Count -gt 0) { "▪️ Trong đó iPhone Duo: $(N $duoG.Count) ghi nhận – $(N $duoH.Count) hủy – $(N ($duoG.Count - $duoH.Count)) đơn thực tế" } else { $null }),
  "",
  "👉 Xem chi tiết: $Link"
) | Where-Object { $null -ne $_ }) -join "`r`n"

# Ghi tin nhắn ra file để TuDong\tu_dong.py gửi email (không đẩy lên GitHub)
[IO.File]::WriteAllText((Join-Path $Root 'tin_nhan.txt'), $msg, (New-Object Text.UTF8Encoding($false)))
if ($Auto) { Write-Host $msg; Write-Host '  Đã ghi tin_nhan.txt'; return }

Write-Host ""
Write-Host "  ---------------- TIN NHẮN ----------------"
Write-Host $msg
Write-Host "  ------------------------------------------"
try {
  Set-Clipboard -Value $msg
  Write-Host "  Đã copy vào clipboard - mở Zalo và bấm Ctrl+V để dán."
} catch {
  try { Add-Type -AssemblyName System.Windows.Forms; [Windows.Forms.Clipboard]::SetText($msg); Write-Host "  Đã copy vào clipboard - mở Zalo và bấm Ctrl+V để dán." }
  catch { Write-Host "  Không copy được vào clipboard, hãy bôi đen đoạn trên để copy." }
}
