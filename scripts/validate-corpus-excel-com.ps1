param(
  [ValidateSet('A', 'B')]
  [string]$Tier = 'A',
  [string]$CorpusDir = 'c:\Temp\Excel tests\Grok',
  [string]$ExtraDir = 'c:\Temp\Excel tests\WhatIf',
  [string]$OutFile = 'test-results\corpus-audit\excel-com-oracle.json'
)

$ErrorActionPreference = 'Stop'

$resolvedOut = [System.IO.Path]::GetFullPath($OutFile)
$outDir = Split-Path -Parent $resolvedOut
if (-not (Test-Path $outDir)) {
  New-Item -ItemType Directory -Force -Path $outDir | Out-Null
}

$excludePoi = @(
  'poi_link-external-workbook-a.xlsx',
  'poi_link-external-workbook-b.xlsx'
)
$excludeLo = @(
  'lo_sc_qa_unit_data_xlsx_activex_checkbox.xlsx',
  'lo_sc_qa_unit_data_xlsx_button-form-control.xlsx',
  'lo_sc_qa_unit_data_xlsx_checkbox-form-control.xlsx',
  'lo_sc_qa_unit_data_xlsx_tdf111980_radioButtons.xlsx',
  'lo_sc_qa_unit_data_xlsx_queryTableExport.xlsx',
  'lo_chart2_qa_extras_data_xlsx_regionMap.xlsx',
  'lo_sc_qa_unit_data_xlsx_NamedSheetViews.xlsx',
  'lo_sc_qa_unit_data_xlsx_threadedComment.xlsx'
)

$files = New-Object System.Collections.Generic.List[object]

function Add-CorpusFiles($dirPath, $sourceLabel, $excludeNames, [int64]$maxBytes = 0, [int64]$minBytes = 0) {
  if (-not (Test-Path $dirPath)) { return }
  Get-ChildItem -Path $dirPath -Recurse -Filter '*.xlsx' -File | Sort-Object FullName | ForEach-Object {
    if ($_.Name.StartsWith('~$')) { return }
    if ($excludeNames -contains $_.Name) { return }
    if ($maxBytes -gt 0 -and $_.Length -gt $maxBytes) { return }
    if ($minBytes -gt 0 -and $_.Length -le $minBytes) { return }
    $files.Add([PSCustomObject]@{
      FullName = $_.FullName
      Name = $_.Name
      Source = $sourceLabel
      RelativePath = "$sourceLabel/$($_.Name)"
      SizeBytes = [int64]$_.Length
    }) | Out-Null
  }
}

if ($Tier -eq 'A') {
  Add-CorpusFiles (Join-Path $CorpusDir 'fixtures_apache_poi') 'fixtures_apache_poi' $excludePoi 0 0
  Add-CorpusFiles (Join-Path $CorpusDir 'fixtures_libreoffice') 'fixtures_libreoffice' $excludeLo 0 0
  Add-CorpusFiles (Join-Path $CorpusDir 'real_world') 'real_world' @() (1572864) 0 # <= 1.5 MiB
  if ($ExtraDir) {
    Add-CorpusFiles $ExtraDir 'WhatIf' @() 0 0
  }
} else {
  Add-CorpusFiles (Join-Path $CorpusDir 'real_world') 'real_world' @() 0 (1572864) # > 1.5 MiB
}

Write-Output "Selected $($files.Count) Tier $Tier .xlsx files for Excel COM validation."

$cvErrMap = @{
  -2146826288 = '#NULL!'
  -2146826281 = '#DIV/0!'
  -2146826273 = '#VALUE!'
  -2146826265 = '#REF!'
  -2146826259 = '#NAME?'
  -2146826252 = '#NUM!'
  -2146826246 = '#N/A'
  -2146826245 = '#GETTING_DATA'
}

function Convert-ComValue($val, $text) {
  if ($null -eq $val) { return @{ kind = 'blank'; value = '' } }
  if ($val -is [int] -and $cvErrMap.ContainsKey($val)) {
    return @{ kind = 'error'; value = $cvErrMap[$val] }
  }
  if ($val -is [int] -and $val -lt -2146800000) {
    return @{ kind = 'error'; value = [string]$text }
  }
  if ($val -is [bool]) {
    return @{ kind = 'boolean'; value = ($val.ToString().ToLowerInvariant()) }
  }
  if ($val -is [double] -or $val -is [int] -or $val -is [int64] -or $val -is [decimal] -or $val -is [single]) {
    $d = [double]$val
    if ([double]::IsNaN($d) -or [double]::IsInfinity($d)) {
      return @{ kind = 'error'; value = '#NUM!' }
    }
    return @{ kind = 'number'; value = $d.ToString('R', [System.Globalization.CultureInfo]::InvariantCulture) }
  }
  return @{ kind = 'text'; value = [string]$val }
}

function Visibility-Name([int]$vis) {
  switch ($vis) {
    -1 { 'visible' }
    0 { 'hidden' }
    2 { 'veryHidden' }
    default { "unknown($vis)" }
  }
}

$excel = $null
$results = New-Object System.Collections.Generic.List[object]
$excelVersion = ''
$excelBuild = ''

try {
  $excel = New-Object -ComObject Excel.Application
  $excel.Visible = $false
  $excel.DisplayAlerts = $false
  $excel.AskToUpdateLinks = $false
  $excel.EnableEvents = $false
  $excelVersion = [string]$excel.Version
  $excelBuild = [string]$excel.Build
  Write-Output "Excel COM version: $excelVersion (build $excelBuild)"

  $idx = 0
  foreach ($item in $files) {
    $idx++
    Write-Progress -Activity 'Validating Tier A corpus in Excel COM' -Status "[$idx/$($files.Count)] $($item.RelativePath)" -PercentComplete ([int](100 * $idx / [Math]::Max(1, $files.Count)))
    $wb = $null
    $entry = [ordered]@{
      file = $item.FullName
      name = $item.Name
      source = $item.Source
      relativePath = $item.RelativePath
      sizeBytes = $item.SizeBytes
      dateSystem = '1900'
      openError = $null
      sheets = @()
    }
    try {
      # UpdateLinks=0, ReadOnly=$true
      $wb = $excel.Workbooks.Open($item.FullName, 0, $true)
      try {
        if ($wb.Date1904) { $entry.dateSystem = '1904' }
      } catch {}
      try {
        $excel.CalculateFullRebuild()
      } catch {}

      $sheetList = New-Object System.Collections.Generic.List[object]
      foreach ($sh in $wb.Sheets) {
        $isChartSheet = $false
        try {
          # xlChart = -4169, xlWorksheet = -4167
          if ($sh.Type -eq -4169) { $isChartSheet = $true }
        } catch {}

        $chartCount = 0
        $pivotCount = 0
        $shapeCount = 0
        $scenarioCount = 0
        $formulas = New-Object System.Collections.Generic.List[object]

        if (-not $isChartSheet) {
          try { $chartCount = [int]$sh.ChartObjects().Count } catch {}
          try { $pivotCount = [int]$sh.PivotTables().Count } catch {}
          try { $shapeCount = [int]$sh.Shapes.Count } catch {}
          try { $scenarioCount = [int]$sh.Scenarios().Count } catch {}

          $formulaRange = $null
          try {
            # xlCellTypeFormulas = -4123
            $formulaRange = $sh.Cells.SpecialCells(-4123)
          } catch {}

          if ($null -ne $formulaRange) {
            foreach ($area in $formulaRange.Areas) {
              $rows = [int]$area.Rows.Count
              $cols = [int]$area.Columns.Count
              # Guard against pathological huge formula ranges
              $count = $rows * $cols
              if ($count -gt 5000) {
                $formulas.Add([ordered]@{
                  row = [int]$area.Row
                  col = [int]$area.Column
                  address = $area.Address($false, $false)
                  formula = '<AREA_TOO_LARGE:' + $count + '>'
                  kind = 'skipped'
                  value = ''
                }) | Out-Null
                continue
              }
              $fArr = $area.Formula
              $vArr = $area.Value2
              $startR = [int]$area.Row
              $startC = [int]$area.Column
              if ($rows -eq 1 -and $cols -eq 1) {
                $cell = $area
                $conv = Convert-ComValue $vArr $cell.Text
                $formulas.Add([ordered]@{
                  row = $startR
                  col = $startC
                  address = $cell.Address($false, $false)
                  formula = [string]$fArr
                  kind = $conv.kind
                  value = $conv.value
                }) | Out-Null
              } else {
                for ($r = 1; $r -le $rows; $r++) {
                  for ($c = 1; $c -le $cols; $c++) {
                    $fStr = [string]$fArr[$r, $c]
                    $rawV = $vArr[$r, $c]
                    $txt = ''
                    if ($rawV -is [int] -and $rawV -lt -2146800000 -and -not $cvErrMap.ContainsKey($rawV)) {
                      try { $txt = [string]$area.Cells.Item($r, $c).Text } catch {}
                    }
                    $conv = Convert-ComValue $rawV $txt
                    $absR = $startR + $r - 1
                    $absC = $startC + $c - 1
                    $formulas.Add([ordered]@{
                      row = $absR
                      col = $absC
                      address = "R${absR}C${absC}"
                      formula = $fStr
                      kind = $conv.kind
                      value = $conv.value
                    }) | Out-Null
                  }
                }
              }
            }
          }
        }

        $sheetList.Add([ordered]@{
          name = [string]$sh.Name
          isChartSheet = $isChartSheet
          visible = Visibility-Name ([int]$sh.Visible)
          chartCount = $chartCount
          pivotCount = $pivotCount
          shapeCount = $shapeCount
          scenarioCount = $scenarioCount
          formulaCount = $formulas.Count
          formulas = $formulas
        }) | Out-Null
      }
      $entry.sheets = $sheetList
      $totalF = 0
      foreach ($s in $sheetList) { $totalF += [int]$s.formulaCount }
      Write-Output "[$idx/$($files.Count)] OK    $($item.RelativePath) ($($sheetList.Count) sheets, $totalF formulas)"
    } catch {
      $entry.openError = $_.Exception.Message
      Write-Output "[$idx/$($files.Count)] FAIL  $($item.RelativePath): $($entry.openError)"
    } finally {
      if ($wb) {
        try { $wb.Close($false) | Out-Null } catch {}
        try { [Runtime.InteropServices.Marshal]::ReleaseComObject($wb) | Out-Null } catch {}
      }
    }
    $results.Add($entry) | Out-Null
  }
} finally {
  if ($excel) {
    try { $excel.Quit() | Out-Null } catch {}
    try { [Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null } catch {}
  }
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}

$payload = [ordered]@{
  generatedAt = (Get-Date).ToString('o')
  excelVersion = $excelVersion
  excelBuild = $excelBuild
  corpusDir = $CorpusDir
  extraDir = $ExtraDir
  totalFiles = $results.Count
  files = $results
}

$json = $payload | ConvertTo-Json -Depth 8
[System.IO.File]::WriteAllText($resolvedOut, $json, [System.Text.UTF8Encoding]::new($false))
Write-Output "Saved Excel COM oracle snapshot to $resolvedOut"
