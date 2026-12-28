# 성동구 미용업 인허가 CSV -> 금호동 시범 매장 목록(JSON, CSV)
# 사용: powershell -File tools\build_shops.ps1 -InputCsv data\seongdong.csv -OutDir data
param(
  [Parameter(Mandatory = $true)][string]$InputCsv,
  [Parameter(Mandatory = $true)][string]$OutDir,
  # 사장님 요청으로 빼거나 고친 매장. 자동 갱신이 되돌리지 않게 매번 다시 적용한다.
  [string]$Manual
)
$ErrorActionPreference = 'Stop'

# EPSG:5174(중부원점TM, Bessel) -> WGS84
Add-Type -TypeDefinition @'
using System;
public static class Tm5174 {
  public static double[] ToWgs84(double x, double y) {
    double a = 6377397.155, rf = 299.1528128, f = 1 / rf, e2 = 2 * f - f * f, ep2 = e2 / (1 - e2);
    double lat0 = 38 * Math.PI / 180, lon0 = 127.0028902777778 * Math.PI / 180, x0 = 200000, y0 = 500000;
    double e4 = e2 * e2, e6 = e4 * e2;
    Func<double, double> M = p => a * ((1 - e2 / 4 - 3 * e4 / 64 - 5 * e6 / 256) * p
      - (3 * e2 / 8 + 3 * e4 / 32 + 45 * e6 / 1024) * Math.Sin(2 * p)
      + (15 * e4 / 256 + 45 * e6 / 1024) * Math.Sin(4 * p) - (35 * e6 / 3072) * Math.Sin(6 * p));
    double m = M(lat0) + (y - y0);
    double mu = m / (a * (1 - e2 / 4 - 3 * e4 / 64 - 5 * e6 / 256));
    double e1 = (1 - Math.Sqrt(1 - e2)) / (1 + Math.Sqrt(1 - e2));
    double p1 = mu + (3 * e1 / 2 - 27 * Math.Pow(e1, 3) / 32) * Math.Sin(2 * mu)
      + (21 * e1 * e1 / 16 - 55 * Math.Pow(e1, 4) / 32) * Math.Sin(4 * mu)
      + (151 * Math.Pow(e1, 3) / 96) * Math.Sin(6 * mu);
    double s = Math.Sin(p1), c = Math.Cos(p1), t = Math.Tan(p1);
    double C1 = ep2 * c * c, T1 = t * t, N1 = a / Math.Sqrt(1 - e2 * s * s);
    double R1 = a * (1 - e2) / Math.Pow(1 - e2 * s * s, 1.5), D = (x - x0) / N1;
    double lat = p1 - (N1 * t / R1) * (D * D / 2 - (5 + 3 * T1 + 10 * C1 - 4 * C1 * C1 - 9 * ep2) * Math.Pow(D, 4) / 24
      + (61 + 90 * T1 + 298 * C1 + 45 * T1 * T1 - 252 * ep2 - 3 * C1 * C1) * Math.Pow(D, 6) / 720);
    double lon = lon0 + (D - (1 + 2 * T1 + C1) * Math.Pow(D, 3) / 6
      + (5 - 2 * C1 + 28 * T1 - 3 * C1 * C1 + 8 * ep2 + 24 * T1 * T1) * Math.Pow(D, 5) / 120) / c;
    // Bessel 지심좌표 -> WGS84 (국토지리정보원 7변수, position vector)
    double N = a / Math.Sqrt(1 - e2 * Math.Sin(lat) * Math.Sin(lat));
    double X = N * Math.Cos(lat) * Math.Cos(lon), Y = N * Math.Cos(lat) * Math.Sin(lon), Z = N * (1 - e2) * Math.Sin(lat);
    double sec = Math.PI / 180 / 3600, rx = 1.16 * sec, ry = -2.31 * sec, rz = -1.63 * sec, k = 1 + 6.43e-6;
    double X2 = -115.80 + k * (X - rz * Y + ry * Z);
    double Y2 = 474.99 + k * (rz * X + Y - rx * Z);
    double Z2 = 674.11 + k * (-ry * X + rx * Y + Z);
    double wa = 6378137, wf = 1 / 298.257223563, we2 = 2 * wf - wf * wf;
    double pr = Math.Sqrt(X2 * X2 + Y2 * Y2), la = Math.Atan2(Z2, pr * (1 - we2));
    for (int i = 0; i < 8; i++) {
      double n = wa / Math.Sqrt(1 - we2 * Math.Sin(la) * Math.Sin(la));
      la = Math.Atan2(Z2 + we2 * n * Math.Sin(la), pr);
    }
    return new double[] { la * 180 / Math.PI, Math.Atan2(Y2, X2) * 180 / Math.PI };
  }
}
'@

$text = [IO.File]::ReadAllText((Resolve-Path $InputCsv), [Text.Encoding]::GetEncoding(949))
$rows = $text | ConvertFrom-Csv
$open = @($rows | Where-Object { $_.'지번주소' -match '성동구 금호동' -or $_.'도로명주소' -match '금호동' } |
  # 폐업·휴업·취소는 모두 뺀다. 상태가 영업이어도 폐업일자가 적혀 있으면 뺀다.
  Where-Object { $_.'영업상태명'.Trim() -eq '영업/정상' -and $_.'상세영업상태명'.Trim() -eq '영업' -and -not $_.'폐업일자'.Trim() })

$report = [ordered]@{ '전체 행' = $rows.Count; '금호동 영업중' = $open.Count; '범위 밖 업종 제외' = 0; '좌표 없음' = 0; '중복 의심' = 0 }
$out = @()
foreach ($r in $open) {
  $kind = "$($r.'위생업태명') $($r.'업태구분명')"
  $cats = @()
  if ($kind -match '일반미용업|종합미용업' -or $r.'위생업태명'.Trim() -match '(^|,\s*)미용업($|,)') { $cats += 'hair' }
  if ($kind -match '네일') { $cats += 'nail' }
  if ($kind -match '피부') { $cats += 'skin' }
  if ($cats.Count -eq 0) { $report['범위 밖 업종 제외']++; continue }

  $addr = ($r.'도로명주소').Trim(); if (-not $addr) { $addr = ($r.'지번주소').Trim() }
  $addr = $addr -replace '^서울특별시\s*', ''
  $phone = ($r.'전화번호').Trim() -replace '\s+', ''
  # 자릿수가 모자라거나 0으로 채운 번호, 개인 휴대전화는 공개 목록에 넣지 않는다
  if ($phone -notmatch '^\d{2,4}-?\d{3,4}-?\d{4}$' -or $phone -match '0000' -or $phone -match '^01') { $phone = '' }

  $lat = $null; $lng = $null
  $x = ($r.'좌표정보(X)').Trim(); $y = ($r.'좌표정보(Y)').Trim()
  if ($x -and $y) {
    $g = [Tm5174]::ToWgs84([double]$x, [double]$y)
    $lat = [math]::Round($g[0], 6); $lng = [math]::Round($g[1], 6)
  } else { $report['좌표 없음']++ }

  $out += [pscustomobject][ordered]@{
    id = $r.'관리번호'.Trim(); name = ($r.'사업장명'.Trim() -replace '\?+$', '').Trim(); categories = $cats
    address = $addr; phone = $phone; lat = $lat; lng = $lng
    licensedAt = $r.'인허가일자'.Trim(); sourceKind = $r.'위생업태명'.Trim()
    combined = [bool]($kind -match '종합미용업'); verified = $false
  }
}
if ($Manual -and (Test-Path $Manual)) {
  $m = [IO.File]::ReadAllText((Resolve-Path $Manual), [Text.Encoding]::UTF8) | ConvertFrom-Json
  $out = @($out | Where-Object { @($m.exclude) -notcontains $_.id })
  foreach ($fix in @($m.fix)) {
    $s = $out | Where-Object { $_.id -eq $fix.id } | Select-Object -First 1
    if ($s) { foreach ($k in 'name', 'address', 'phone', 'verified') { if ($null -ne $fix.$k) { $s.$k = $fix.$k } } }
  }
}
$dups = @($out | Group-Object { ($_.name -replace '\s', '') + '|' + ($_.address -replace '[\s,].*?\(', '(') } | Where-Object Count -gt 1)
$report['중복 의심'] = $dups.Count
$report['목록에 넣은 매장'] = $out.Count
$report['헤어'] = @($out | Where-Object { $_.categories -contains 'hair' }).Count
$report['네일'] = @($out | Where-Object { $_.categories -contains 'nail' }).Count
$report['피부'] = @($out | Where-Object { $_.categories -contains 'skin' }).Count
$report['전화번호 있음'] = @($out | Where-Object phone).Count

$doc = [ordered]@{
  source = '서울 열린데이터광장 - 서울시 성동구 미용업 인허가 정보'
  sourceUrl = 'https://data.seoul.go.kr/dataList/OA-17905/S/1/datasetView.do'
  builtAt = [datetime]::UtcNow.AddHours(9).ToString('yyyy-MM-dd'); shops = @($out | Sort-Object name)
}
$utf8 = New-Object Text.UTF8Encoding $false
$dir = (Resolve-Path $OutDir).Path
[IO.File]::WriteAllText((Join-Path $dir 'shops.json'), ($doc | ConvertTo-Json -Depth 5), $utf8)
$csv = $out | Sort-Object name | Select-Object name, @{n = 'categories'; e = { $_.categories -join '/' } }, address, phone, lat, lng, licensedAt, sourceKind, id | ConvertTo-Csv -NoTypeInformation
[IO.File]::WriteAllLines((Join-Path $dir '금호동-매장목록.csv'), $csv, (New-Object Text.UTF8Encoding $true))
[pscustomobject]$report | Format-List
if ($dups) { '중복 의심:'; $dups | ForEach-Object { "  $($_.Name) x$($_.Count)" } }
