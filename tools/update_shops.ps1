# 서울시 공공데이터를 새로 받아 매장 목록을 바꾼다. 폐업한 곳은 빠지고 새로 연 곳은 들어간다.
# 받은 자료가 이상하면 멈추고 기존 목록을 그대로 둔다.
#   powershell -ExecutionPolicy Bypass -File tools\update_shops.ps1 -Root <작업폴더>
param([Parameter(Mandatory = $true)][string]$Root, [string]$InputCsv)
$ErrorActionPreference = 'Stop'
$tmp = Join-Path ([IO.Path]::GetTempPath()) ('shops_' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory $tmp | Out-Null
try {
  $csv = "$tmp\seongdong.csv"
  if ($InputCsv) { Copy-Item $InputCsv $csv } else {
    $form = @('srvType=S', 'infId=OA-17905', 'serviceKind=1', 'pageNo=1', 'strWhere= AND OPNSFTEAMCODE = 3030000', 'strOrderby=')
    $curl = @('-sS', '--fail', '-L', '--max-time', '90', '--retry', '3', '--retry-delay', '10', '-o', $csv, '-e', 'https://data.seoul.go.kr/dataList/OA-17905/S/1/datasetView.do')
    foreach ($f in $form) { $curl += '--data-urlencode'; $curl += $f }
    & curl.exe @curl 'https://datafile.seoul.go.kr/bigfile/iot/sheet/csv/download.do'
    if ($LASTEXITCODE -ne 0) { throw "자료 받기 실패 (curl $LASTEXITCODE)" }
  }

  $rows = @([IO.File]::ReadAllText($csv, [Text.Encoding]::GetEncoding(949)) | ConvertFrom-Csv)
  if ($rows.Count -lt 2000) { throw "행이 너무 적습니다: $($rows.Count)" }
  foreach ($c in '관리번호', '영업상태명', '상세영업상태명', '폐업일자', '지번주소', '도로명주소', '사업장명', '위생업태명', '좌표정보(X)', '데이터갱신일자') {
    if ($rows[0].PSObject.Properties.Name -notcontains $c) { throw "항목이 바뀌었습니다: $c 없음" }
  }
  $newest = [datetime](($rows.'데이터갱신일자' | Sort-Object | Select-Object -Last 1))
  if ($newest -lt (Get-Date).AddDays(-30)) { throw "원본 자료가 30일 넘게 갱신되지 않았습니다: $newest" }

  & "$PSScriptRoot\build_shops.ps1" -InputCsv $csv -OutDir $tmp -Manual "$Root\data\manual.json" | Out-Host

  $utf8 = [Text.Encoding]::UTF8
  $new = @(([IO.File]::ReadAllText("$tmp\shops.json", $utf8) | ConvertFrom-Json).shops)
  # 앱에 든 목록, 공개 사이트의 목록 중 있는 것을 모두 바꾼다.
  $targets = @("$Root\app\assets\shops.json", "$Root\site\assets\assets\shops.json" | Where-Object { Test-Path $_ })
  if (-not $targets) { throw "바꿀 매장 목록이 없습니다: $Root" }
  $old = @(([IO.File]::ReadAllText($targets[0], $utf8) | ConvertFrom-Json).shops)
  if ($new.Count -lt $old.Count * 0.8 -or $new.Count -gt $old.Count * 1.25) { throw "매장 수가 갑자기 바뀌었습니다: $($old.Count) -> $($new.Count)" }
  if (@($new.id | Select-Object -Unique).Count -ne $new.Count) { throw '관리번호가 겹칩니다.' }

  $gone = @($old | Where-Object { $new.id -notcontains $_.id }); $added = @($new | Where-Object { $old.id -notcontains $_.id })
  Copy-Item "$tmp\shops.json" "$Root\data\shops.json" -Force
  Copy-Item "$tmp\금호동-매장목록.csv" "$Root\data\금호동-매장목록.csv" -Force
  foreach ($p in $targets) { Copy-Item "$tmp\shops.json" $p -Force }

  "원본 갱신일 $($newest.ToString('yyyy-MM-dd'))"
  foreach ($s in $gone) { $r = $rows | Where-Object { $_.'관리번호'.Trim() -eq $s.id } | Select-Object -First 1; "빠짐: $($s.name) ($(if ($r) { $r.'영업상태명'.Trim() + ' ' + $r.'폐업일자'.Trim() } else { '자료에서 사라짐' }))" }
  foreach ($s in $added) { "새로 들어옴: $($s.name)" }
  "매장 $($new.Count)곳 (+$($added.Count), -$($gone.Count))"
} finally { Remove-Item $tmp -Recurse -Force }