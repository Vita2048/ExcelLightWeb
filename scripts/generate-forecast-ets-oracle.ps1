$ErrorActionPreference = 'Stop'
$outPath = Join-Path $PSScriptRoot '..\tests\fixtures\formulas\forecast-ets-calendar.json'
$outPath = [System.IO.Path]::GetFullPath($outPath)

$excel = $null
$wb = $null

function To-OracleEntry($ws, $formula) {
  $cell = $ws.Range('Z1')
  $cell.Formula = $formula
  $val = $cell.Value2
  $txt = $cell.Text
  if ($val -is [int] -and $val -lt -2146800000) {
    return [ordered]@{ expression = $formula; kind = 'error'; value = $txt }
  }
  if ($val -is [double] -or $val -is [int] -or $val -is [decimal]) {
    return [ordered]@{ expression = $formula; kind = 'number'; value = [string]([double]$val).ToString('R', [System.Globalization.CultureInfo]::InvariantCulture) }
  }
  if ($val -is [bool]) {
    return [ordered]@{ expression = $formula; kind = 'boolean'; value = ($val.ToString().ToLowerInvariant()) }
  }
  return [ordered]@{ expression = $formula; kind = 'text'; value = [string]$val }
}

function Add-Cell($list, $ws, $r, $c, $val) {
  $ws.Cells.Item($r, $c).Value2 = $val
  $list.Add(@($r, $c, $val)) | Out-Null
}

function Midnight($year, $month, $day) {
  return Get-Date -Year $year -Month $month -Day $day -Hour 0 -Minute 0 -Second 0 -Millisecond 0
}

try {
  $excel = New-Object -ComObject Excel.Application
  $excel.Visible = $false
  $excel.DisplayAlerts = $false
  $wb = $excel.Workbooks.Add()
  $ws = $wb.Worksheets.Item(1)

  $cells = New-Object System.Collections.Generic.List[object]
  $cases = New-Object System.Collections.Generic.List[object]

  # Cols A:B — Monthly 1st-of-month, 36 pts, period 12 + linear trend
  $pat12 = @(10,22,35,50,65,82,70,58,42,30,18,14)
  for ($i = 0; $i -lt 36; $i++) {
    $d = (Midnight 2022 1 1).AddMonths($i)
    Add-Cell $cells $ws ($i+1) 1 ([double]$d.ToOADate())
    Add-Cell $cells $ws ($i+1) 2 ([double](100 + $i * 2 + $pat12[$i % 12]))
  }
  $tNextM = [double](Midnight 2025 1 1).ToOADate()
  $tMidM  = [double](Midnight 2025 1 16).ToOADate()
  foreach ($f in @(
    '=FORECAST.ETS.SEASONALITY(B1:B36,A1:A36)',
    "=FORECAST.ETS($tNextM,B1:B36,A1:A36)",
    "=FORECAST.ETS($tNextM,B1:B36,A1:A36,12)",
    "=FORECAST.ETS($tMidM,B1:B36,A1:A36,12)",
    "=FORECAST.ETS.CONFINT($tNextM,B1:B36,A1:A36,0.95,12)",
    '=FORECAST.ETS.STAT(B1:B36,A1:A36,1,12)',
    '=FORECAST.ETS.STAT(B1:B36,A1:A36,2,12)',
    '=FORECAST.ETS.STAT(B1:B36,A1:A36,3,12)',
    '=FORECAST.ETS.STAT(B1:B36,A1:A36,8,12)'
  )) { $cases.Add((To-OracleEntry $ws $f)) | Out-Null }

  # Col C — Monthly End-of-Month (Jan 31 / Feb 28(29) / Mar 31 / Apr 30), reusing B1:B36
  for ($i = 0; $i -lt 36; $i++) {
    $d = (Midnight 2022 1 1).AddMonths($i + 1).AddDays(-1)
    Add-Cell $cells $ws ($i+1) 3 ([double]$d.ToOADate())
  }
  $tNextEom = [double](Midnight 2025 1 31).ToOADate()
  foreach ($f in @(
    '=FORECAST.ETS.SEASONALITY(B1:B36,C1:C36)',
    "=FORECAST.ETS($tNextEom,B1:B36,C1:C36,12)",
    "=FORECAST.ETS.CONFINT($tNextEom,B1:B36,C1:C36,0.95,12)"
  )) { $cases.Add((To-OracleEntry $ws $f)) | Out-Null }

  # Cols D:E — Quarterly, 16 pts, period 4 + trend
  $yQ = @(50,70,95,60, 58,78,103,68, 66,86,111,76, 74,94,119,84)
  for ($i = 0; $i -lt 16; $i++) {
    $d = (Midnight 2021 1 1).AddMonths($i * 3)
    Add-Cell $cells $ws ($i+1) 4 ([double]$d.ToOADate())
    Add-Cell $cells $ws ($i+1) 5 ([double]$yQ[$i])
  }
  $tNextQ = [double](Midnight 2025 1 1).ToOADate()
  foreach ($f in @(
    '=FORECAST.ETS.SEASONALITY(E1:E16,D1:D16)',
    "=FORECAST.ETS($tNextQ,E1:E16,D1:D16)",
    "=FORECAST.ETS.CONFINT($tNextQ,E1:E16,D1:D16,0.95,4)",
    '=FORECAST.ETS.STAT(E1:E16,D1:D16,1,4)',
    '=FORECAST.ETS.STAT(E1:E16,D1:D16,2,4)',
    '=FORECAST.ETS.STAT(E1:E16,D1:D16,3,4)',
    '=FORECAST.ETS.STAT(E1:E16,D1:D16,8,4)'
  )) { $cases.Add((To-OracleEntry $ws $f)) | Out-Null }

  # Cols F:G — Yearly, 10 pts, linear trend across leap years
  for ($i = 0; $i -lt 10; $i++) {
    $d = Midnight (2015 + $i) 1 1
    Add-Cell $cells $ws ($i+1) 6 ([double]$d.ToOADate())
    Add-Cell $cells $ws ($i+1) 7 ([double](100 + $i * 15))
  }
  $tNextY = [double](Midnight 2025 1 1).ToOADate()
  foreach ($f in @(
    '=FORECAST.ETS.SEASONALITY(G1:G10,F1:F10)',
    "=FORECAST.ETS($tNextY,G1:G10,F1:F10)",
    '=FORECAST.ETS.STAT(G1:G10,F1:F10,8,0)'
  )) { $cases.Add((To-OracleEntry $ws $f)) | Out-Null }

  # Cols H:I — Daily, 28 pts, period 7 + strong linear trend
  $seas7 = @(10,14,18,22,30,5,2)
  for ($i = 0; $i -lt 28; $i++) {
    $d = (Midnight 2024 1 1).AddDays($i)
    Add-Cell $cells $ws ($i+1) 8 ([double]$d.ToOADate())
    Add-Cell $cells $ws ($i+1) 9 ([double](100 + $i * 5 + $seas7[$i % 7]))
  }
  $tNextD = [double](Midnight 2024 1 29).ToOADate()
  foreach ($f in @(
    '=FORECAST.ETS.SEASONALITY(I1:I28,H1:H28)',
    "=FORECAST.ETS($tNextD,I1:I28,H1:H28)",
    '=FORECAST.ETS.STAT(I1:I28,H1:H28,8,7)'
  )) { $cases.Add((To-OracleEntry $ws $f)) | Out-Null }

  # Cols J:K — Hourly, 24 pts, step = 1/24, period 6
  for ($i = 0; $i -lt 24; $i++) {
    Add-Cell $cells $ws ($i+1) 10 ([double](45292 + $i / 24.0))
    Add-Cell $cells $ws ($i+1) 11 ([double](50 + $i * 2 + (($i % 6) * 5)))
  }
  foreach ($f in @(
    '=FORECAST.ETS.SEASONALITY(K1:K24,J1:J24)',
    '=FORECAST.ETS(45293,K1:K24,J1:J24)',
    '=FORECAST.ETS.STAT(K1:K24,J1:J24,8,6)'
  )) { $cases.Add((To-OracleEntry $ws $f)) | Out-Null }

  # Cols L:M — Monthly with 1 gap (data_completion 0 and 1)
  for ($i = 0; $i -lt 12; $i++) {
    $m = if ($i -ge 4) { $i + 1 } else { $i }
    $d = (Midnight 2024 1 1).AddMonths($m)
    Add-Cell $cells $ws ($i+1) 12 ([double]$d.ToOADate())
    Add-Cell $cells $ws ($i+1) 13 ([double](100 + $m * 10))
  }
  $tGapNext = [double](Midnight 2025 2 1).ToOADate()
  foreach ($f in @(
    "=FORECAST.ETS($tGapNext,M1:M12,L1:L12,0,1)",
    "=FORECAST.ETS($tGapNext,M1:M12,L1:L12,0,0)"
  )) { $cases.Add((To-OracleEntry $ws $f)) | Out-Null }

  # Cols N:O — 30% missing (3/10) => #NUM!
  $gap3T = @(1,2,3,5,6,8,10)
  $gap3V = @(10,20,30,50,60,80,100)
  for ($i = 0; $i -lt 7; $i++) {
    Add-Cell $cells $ws ($i+1) 14 ([double]$gap3T[$i])
    Add-Cell $cells $ws ($i+1) 15 ([double]$gap3V[$i])
  }
  $cases.Add((To-OracleEntry $ws '=FORECAST.ETS(11,O1:O7,N1:N7,0,1)')) | Out-Null

  # Cols P:Q — Duplicate timestamps with aggregation 1..7
  $dupDates = @(1,2,3,3,3,4,5,6,7,8)
  $dupVals  = @(10,20,10,20,60,40,50,60,70,80)
  for ($i = 0; $i -lt 10; $i++) {
    Add-Cell $cells $ws ($i+1) 16 ([double]$dupDates[$i])
    Add-Cell $cells $ws ($i+1) 17 ([double]$dupVals[$i])
  }
  for ($agg = 1; $agg -le 7; $agg++) {
    $cases.Add((To-OracleEntry $ws "=FORECAST.ETS(9,Q1:Q10,P1:P10,0,1,$agg)")) | Out-Null
  }

  $payload = [ordered]@{
    id = 'forecast-ets-calendar'
    excelVersion = [string]$excel.Version
    excelBuild = [string]$excel.Build
    cells = $cells
    other = @()
    cases = $cases
  }

  $json = $payload | ConvertTo-Json -Depth 6
  [System.IO.File]::WriteAllText($outPath, $json, [System.Text.UTF8Encoding]::new($false))
  Write-Output "Wrote $($cases.Count) Excel $($excel.Version) build $($excel.Build) cases to $outPath"
} finally {
  if ($wb) { $wb.Close($false) | Out-Null }
  if ($excel) { $excel.Quit() | Out-Null; [Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null }
}
