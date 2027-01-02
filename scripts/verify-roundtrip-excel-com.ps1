param(
  [string]$ManifestPath = 'test-results\corpus-audit\roundtrip-manifest.json',
  [string]$OraclePath = 'test-results\corpus-audit\excel-com-oracle.json',
  [string]$ReportPath = 'test-results\corpus-audit\roundtrip-report.md',
  [string]$ResultsPath = 'test-results\corpus-audit\roundtrip-results.json'
)

$ErrorActionPreference = 'Stop'

$manifest = Get-Content -Raw -Encoding UTF8 -Path $ManifestPath | ConvertFrom-Json
$oracle = Get-Content -Raw -Encoding UTF8 -Path $OraclePath | ConvertFrom-Json
$oracleByRel = @{}
foreach ($f in $oracle.files) {
  $oracleByRel[$f.relativePath] = $f
}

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
  if ($val -is [int] -and $cvErrMap.ContainsKey($val)) { return @{ kind = 'error'; value = $cvErrMap[$val] } }
  if ($val -is [int] -and $val -lt -2146800000) { return @{ kind = 'error'; value = [string]$text } }
  if ($val -is [bool]) { return @{ kind = 'boolean'; value = ($val.ToString().ToLowerInvariant()) } }
  if ($val -is [double] -or $val -is [int] -or $val -is [int64] -or $val -is [decimal] -or $val -is [single]) {
    $d = [double]$val
    if ([double]::IsNaN($d) -or [double]::IsInfinity($d)) { return @{ kind = 'error'; value = '#NUM!' } }
    return @{ kind = 'number'; value = $d.ToString('R', [System.Globalization.CultureInfo]::InvariantCulture) }
  }
  return @{ kind = 'text'; value = [string]$val }
}

function Values-Match($expKind, $expVal, $actKind, $actVal) {
  if ($expKind -eq 'skipped') { return $true }
  if ($expKind -ne $actKind) {
    if ($expKind -eq 'blank' -and $actKind -eq 'text' -and $actVal -eq '') { return $true }
    return $false
  }
  if ($expKind -eq 'number') {
    $e = 0.0; $a = 0.0
    if (-not [double]::TryParse($expVal, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$e)) { return $false }
    if (-not [double]::TryParse($actVal, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$a)) { return $false }
    $tol = [Math]::Max(1e-6, 1e-6 * [Math]::Abs($e))
    return ([Math]::Abs($a - $e) -le $tol)
  }
  return ([string]$actVal -eq [string]$expVal)
}

$excel = $null
$results = New-Object System.Collections.Generic.List[object]
$excelVersion = ''
$excelBuild = ''
$openFailed = 0
$withStructDiffs = 0
$withFormulaDiffs = 0
$clean = 0
$totalFormulasChecked = 0
$totalFormulasMatched = 0

try {
  $excel = New-Object -ComObject Excel.Application
  $excel.Visible = $false
  $excel.DisplayAlerts = $false
  $excel.AskToUpdateLinks = $false
  $excel.EnableEvents = $false
  $excelVersion = [string]$excel.Version
  $excelBuild = [string]$excel.Build

  $idx = 0
  foreach ($item in $manifest.items) {
    $idx++
    if ($item.status -ne 'exported') { continue }
    $orig = $oracleByRel[$item.relativePath]
    $wb = $null
    $openErr = $null
    $structDiffs = New-Object System.Collections.Generic.List[string]
    $formulaDiffs = New-Object System.Collections.Generic.List[object]
    $checked = 0
    $matched = 0

    try {
      $wb = $excel.Workbooks.Open($item.exportedPath, 0, $true)
      try { $excel.CalculateFullRebuild() } catch {}

      $rtSheets = @{}
      foreach ($sh in $wb.Sheets) {
        $rtSheets[$sh.Name.ToLowerInvariant()] = $sh
      }

      if ($rtSheets.Count -ne $orig.sheets.Count) {
        $structDiffs.Add("Sheet count: orig=$($orig.sheets.Count), rt=$($rtSheets.Count)") | Out-Null
      }

      foreach ($os in $orig.sheets) {
        $key = ([string]$os.name).ToLowerInvariant()
        if (-not $rtSheets.ContainsKey($key)) {
          $structDiffs.Add("Missing sheet: '$($os.name)'") | Out-Null
          continue
        }
        $rs = $rtSheets[$key]
        $isChartSheet = ($rs.Type -ne -4167)
        if (-not $os.isChartSheet -and -not $isChartSheet) {
          $rc = 0; $rp = 0
          try { $rc = [int]$rs.ChartObjects().Count } catch {}
          try { $rp = [int]$rs.PivotTables().Count } catch {}
          if ($os.chartCount -ne $rc) { $structDiffs.Add("Charts on '$($os.name)': orig=$($os.chartCount), rt=$rc") | Out-Null }
          if ($os.pivotCount -ne $rp) { $structDiffs.Add("Pivots on '$($os.name)': orig=$($os.pivotCount), rt=$rp") | Out-Null }

          if ($null -ne $os.formulas) {
            foreach ($ef in $os.formulas) {
              if ($ef.kind -eq 'skipped') { continue }
              $checked++
              $totalFormulasChecked++
              $cell = $rs.Cells.Item([int]$ef.row, [int]$ef.col)
              $conv = Convert-ComValue $cell.Value2 $cell.Text
              if (Values-Match $ef.kind $ef.value $conv.kind $conv.value) {
                $matched++
                $totalFormulasMatched++
              } else {
                $formulaDiffs.Add([ordered]@{
                  sheet = $os.name
                  cell = $ef.address
                  formula = $ef.formula
                  orig = "$($ef.kind):$($ef.value)"
                  rt = "$($conv.kind):$($conv.value)"
                }) | Out-Null
              }
            }
          }
        }
      }
      Write-Host ("[{0}/{1}] {2} -> {3}/{4} formulas, {5} struct diffs" -f $idx, $manifest.items.Count, $item.relativePath, $matched, $checked, $structDiffs.Count)
    } catch {
      $openErr = $_.Exception.Message
      $openFailed++
      Write-Host ("[{0}/{1}] OPEN FAIL {2}: {3}" -f $idx, $manifest.items.Count, $item.relativePath, $openErr)
    } finally {
      if ($wb) {
        try { $wb.Close($false) } catch {}
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb) | Out-Null
      }
    }

    if ($structDiffs.Count -gt 0) { $withStructDiffs++ }
    if ($formulaDiffs.Count -gt 0) { $withFormulaDiffs++ }
    if ($null -eq $openErr -and $structDiffs.Count -eq 0 -and $formulaDiffs.Count -eq 0) { $clean++ }

    $results.Add([ordered]@{
      relativePath = $item.relativePath
      status = if ($null -ne $openErr) { 'excel-open-failed' } elseif ($structDiffs.Count -gt 0 -or $formulaDiffs.Count -gt 0) { 'mismatch' } else { 'clean' }
      openError = $openErr
      checkedFormulas = $checked
      matchedFormulas = $matched
      structDiffs = @($structDiffs)
      formulaDiffCount = $formulaDiffs.Count
      formulaDiffSample = @($formulaDiffs | Select-Object -First 10)
    }) | Out-Null
  }
} finally {
  if ($excel) {
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
  }
  [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

$summary = [ordered]@{
  generatedAt = (Get-Date).ToUniversalTime().ToString('o')
  excelVersion = $excelVersion
  excelBuild = $excelBuild
  totalExported = $results.Count
  excelOpenFailed = $openFailed
  withStructDiffs = $withStructDiffs
  withFormulaDiffs = $withFormulaDiffs
  clean = $clean
  totalFormulasChecked = $totalFormulasChecked
  totalFormulasMatched = $totalFormulasMatched
}

@{ summary = $summary; files = $results } | ConvertTo-Json -Depth 6 | Set-Content -Path $ResultsPath -Encoding UTF8

$pct = if ($totalFormulasChecked -gt 0) { ('{0:N2}%' -f (100.0 * $totalFormulasMatched / $totalFormulasChecked)) } else { '100.00%' }
$lines = New-Object System.Collections.Generic.List[string]
$lines.Add('# Tier A XLSX Export Round-Trip Report (Excel 16.0 COM)')
$lines.Add('')
$lines.Add("- **Excel COM**: Excel $excelVersion build $excelBuild")
$lines.Add("- **Exported files tested**: $($summary.totalExported)")
$lines.Add("- **Excel failed to open**: $openFailed")
$lines.Add("- **Files with structure/chart/pivot diffs**: $withStructDiffs")
$lines.Add("- **Files with formula diffs (after Excel recalc)**: $withFormulaDiffs")
$lines.Add("- **Completely clean**: $clean")
$lines.Add("- **Formulas matched**: $totalFormulasMatched / $totalFormulasChecked ($pct)")
$lines.Add('')

$lines.Add("## 1. Excel Failed to Open ($openFailed)")
$lines.Add('')
$failedList = @($results | Where-Object { $_.status -eq 'excel-open-failed' })
if ($failedList.Count -eq 0) { $lines.Add('_None._') } else {
  foreach ($r in $failedList) { $lines.Add("- **$($r.relativePath)**: ``$($r.openError)``") }
}
$lines.Add('')

$lines.Add("## 2. Structure / Chart / Pivot Diffs ($withStructDiffs)")
$lines.Add('')
$sList = @($results | Where-Object { $_.structDiffs.Count -gt 0 })
if ($sList.Count -eq 0) { $lines.Add('_None._') } else {
  foreach ($r in $sList) {
    $lines.Add("### $($r.relativePath)")
    foreach ($d in $r.structDiffs) { $lines.Add("- $d") }
    $lines.Add('')
  }
}
$lines.Add('')

$lines.Add("## 3. Formula Diffs After Excel Recalc ($withFormulaDiffs)")
$lines.Add('')
$fList = @($results | Where-Object { $_.formulaDiffCount -gt 0 })
if ($fList.Count -eq 0) { $lines.Add('_None._') } else {
  foreach ($r in $fList) {
    $lines.Add("### $($r.relativePath) — $($r.formulaDiffCount) / $($r.checkedFormulas) differing")
    foreach ($d in $r.formulaDiffSample) {
      $lines.Add("- ``$($d.sheet)!$($d.cell)`` ``$($d.formula)`` -> orig: ``$($d.orig)`` | rt: ``$($d.rt)``")
    }
    $lines.Add('')
  }
}
$lines.Add('')

$lines.Add("## 4. Clean Round-Trip Files ($clean)")
$lines.Add('')
foreach ($r in ($results | Where-Object { $_.status -eq 'clean' })) {
  $lines.Add("- $($r.relativePath) ($($r.checkedFormulas) formulas)")
}

$lines | Set-Content -Path $ReportPath -Encoding UTF8
Write-Host ($summary | ConvertTo-Json)
Write-Host "Report written to $ReportPath"
