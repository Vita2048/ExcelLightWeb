<#
.SYNOPSIS
  Captures Excel ground-truth What-If Data Table and Goal Seek results via Windows Excel COM automation.
.PARAMETER OutPath
  Path to write the captured JSON oracle fixture.
#>
param(
  [string]$OutPath = 'tests/fixtures/formulas/what-if-excel.json'
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem

$excelErrorCodes = @{
  (-2146826288) = '#NULL!'
  (-2146826281) = '#DIV/0!'
  (-2146826273) = '#VALUE!'
  (-2146826265) = '#REF!'
  (-2146826259) = '#NAME?'
  (-2146826252) = '#NUM!'
  (-2146826246) = '#N/A'
  (-2146826243) = '#SPILL!'
  (-2146826239) = '#CALC!'
}

function Read-CellValue($cell) {
  $val = $cell.Value2
  if ($val -is [int] -and $excelErrorCodes.ContainsKey($val)) {
    return @{ kind = 'error'; value = $excelErrorCodes[$val] }
  }
  if ($null -eq $val) {
    return @{ kind = 'blank'; value = $null }
  }
  if ($val -is [bool]) {
    return @{ kind = 'boolean'; value = [bool]$val }
  }
  if ($val -is [string]) {
    return @{ kind = 'text'; value = $val }
  }
  return @{ kind = 'number'; value = [double]$val }
}

function Set-Cell($ws, [string]$addr, $val) {
  $cell = $ws.Range($addr)
  if ($val -is [string] -and $val.StartsWith('=')) {
    $cell.Formula = $val
  } else {
    $cell.Value2 = $val
  }
}

function Extract-DataTableXml([string]$xlsxPath) {
  $zip = [System.IO.Compression.ZipFile]::OpenRead($xlsxPath)
  try {
    $entry = $zip.Entries | Where-Object { $_.FullName -eq 'xl/worksheets/sheet1.xml' } | Select-Object -First 1
    if (-not $entry) { return $null }
    $reader = New-Object System.IO.StreamReader($entry.Open())
    $xml = $reader.ReadToEnd()
    $reader.Close()
    $match = [regex]::Match($xml, '<f\b[^>]*t="dataTable"[^>]*/>')
    if ($match.Success) { return $match.Value }
    return $null
  } finally {
    $zip.Dispose()
  }
}

$excel = $null
try {
  $excel = New-Object -ComObject Excel.Application
  $excel.Visible = $false
  $excel.DisplayAlerts = $false
  $excel.ScreenUpdating = $false

  $excelVersion = [string]$excel.Version
  $excelBuild = [string]$excel.Build

  $dataTableCases = @()

  $dtSpecs = @(
    @{
      id = 'two-var-transitive'
      tableRange = 'A3:D5'
      resultRange = 'B4:D5'
      rowInput = 'D1'
      colInput = 'E1'
      cells = @(
        @('D1', 1), @('E1', 1),
        @('A2', '=D1*10'), @('A3', '=A2+E1'),
        @('B3', 1), @('C3', 2), @('D3', 3),
        @('A4', 4), @('A5', 5)
      )
    },
    @{
      id = 'one-var-row-multi'
      tableRange = 'A3:D5'
      resultRange = 'B4:D5'
      rowInput = 'A1'
      colInput = $null
      cells = @(
        @('A1', 10),
        @('B3', 2), @('C3', 3), @('D3', 4),
        @('A4', '=A1*2'), @('A5', '=A1^2')
      )
    },
    @{
      id = 'one-var-col-multi'
      tableRange = 'A3:C6'
      resultRange = 'B4:C6'
      rowInput = $null
      colInput = 'A1'
      cells = @(
        @('A1', 5),
        @('B3', '=A1+10'), @('C3', '=A1*3'),
        @('A4', 1), @('A5', 2), @('A6', 3)
      )
    },
    @{
      id = 'one-var-col-error-axis'
      tableRange = 'A3:B5'
      resultRange = 'B4:B5'
      rowInput = $null
      colInput = 'A1'
      cells = @(
        @('A1', 1),
        @('B3', '=A1+1'),
        @('A4', '=1/0'), @('A5', 5)
      )
    }
  )

  foreach ($spec in $dtSpecs) {
    $wb = $null
    $tmp = [System.IO.Path]::Combine([System.IO.Path]::GetTempPath(), "whatif-oracle-$($spec.id)-$([guid]::NewGuid().ToString('N')).xlsx")
    try {
      $wb = $excel.Workbooks.Add()
      $ws = $wb.Worksheets.Item(1)
      foreach ($pair in $spec.cells) {
        Set-Cell $ws $pair[0] $pair[1]
      }
      $tbl = $ws.Range($spec.tableRange)
      if ($spec.rowInput -and $spec.colInput) {
        $tbl.Table($ws.Range($spec.rowInput), $ws.Range($spec.colInput)) | Out-Null
      } elseif ($spec.rowInput) {
        $tbl.Table($ws.Range($spec.rowInput)) | Out-Null
      } else {
        $tbl.Table([Type]::Missing, $ws.Range($spec.colInput)) | Out-Null
      }
      $excel.CalculateFull()
      $res = $ws.Range($spec.resultRange)
      $matrix = @()
      for ($r = 1; $r -le $res.Rows.Count; $r++) {
        $rowArr = @()
        for ($c = 1; $c -le $res.Columns.Count; $c++) {
          $rowArr += ,(Read-CellValue $res.Cells.Item($r, $c))
        }
        $matrix += ,$rowArr
      }
      $wb.SaveAs($tmp, 51)
      $wb.Close($false)
      $wb = $null
      $formulaXml = Extract-DataTableXml $tmp
      $dataTableCases += [ordered]@{
        id = $spec.id
        tableRange = $spec.tableRange
        resultRange = $spec.resultRange
        rowInput = $spec.rowInput
        colInput = $spec.colInput
        formulaXml = $formulaXml
        results = $matrix
      }
    } finally {
      if ($wb) { $wb.Close($false) }
      if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Force }
    }
  }

  $goalSeekCases = @()
  $gsSpecs = @(
    @{
      id = 'linear'
      setCell = 'B1'
      goal = 11.0
      changingCell = 'A1'
      cells = @(@('A1', 0), @('B1', '=2*A1+3'))
      table = $null
    },
    @{
      id = 'quadratic'
      setCell = 'B1'
      goal = 25.0
      changingCell = 'A1'
      cells = @(@('A1', 1), @('B1', '=A1^2'))
      table = $null
    },
    @{
      id = 'cubic'
      setCell = 'B1'
      goal = 0.0
      changingCell = 'A1'
      cells = @(@('A1', 1), @('B1', '=A1^3-2*A1-5'))
      table = $null
    },
    @{
      id = 'pmt'
      setCell = 'B1'
      goal = 500.0
      changingCell = 'A1'
      cells = @(@('A1', 10000), @('B1', '=PMT(0.05/12,60,-A1)'))
      table = $null
    },
    @{
      id = 'no-solution'
      setCell = 'B1'
      goal = 0.0
      changingCell = 'A1'
      cells = @(@('A1', 2), @('B1', '=A1^2+10'))
      table = $null
    },
    @{
      id = 'independent'
      setCell = 'B1'
      goal = 20.0
      changingCell = 'A1'
      cells = @(@('A1', 1), @('B1', '=5+5'))
      table = $null
    },
    @{
      id = 'data-table-dependent'
      setCell = 'B5'
      goal = 25.0
      changingCell = 'A2'
      cells = @(@('D1', 1), @('E1', 1), @('A2', 1), @('A3', '=D1*E1*A2'), @('B3', 3), @('A4', 4), @('B5', '=B4+1'))
      table = @{ range = 'A3:B4'; rowInput = 'D1'; colInput = 'E1' }
    }
  )

  foreach ($spec in $gsSpecs) {
    $wb = $null
    try {
      $wb = $excel.Workbooks.Add()
      $ws = $wb.Worksheets.Item(1)
      foreach ($pair in $spec.cells) {
        Set-Cell $ws $pair[0] $pair[1]
      }
      if ($spec.table) {
        $ws.Range($spec.table.range).Table($ws.Range($spec.table.rowInput), $ws.Range($spec.table.colInput)) | Out-Null
      }
      $excel.CalculateFull()
      $found = [bool]$ws.Range($spec.setCell).GoalSeek([double]$spec.goal, $ws.Range($spec.changingCell))
      $excel.CalculateFull()
      $goalSeekCases += [ordered]@{
        id = $spec.id
        setCell = $spec.setCell
        goal = $spec.goal
        changingCell = $spec.changingCell
        found = $found
        solvedX = Read-CellValue $ws.Range($spec.changingCell)
        resultValue = Read-CellValue $ws.Range($spec.setCell)
      }
    } finally {
      if ($wb) { $wb.Close($false) }
    }
  }

  $payload = [ordered]@{
    excelVersion = $excelVersion
    excelBuild = $excelBuild
    capturedAt = (Get-Date).ToUniversalTime().ToString('yyyy-MM-dd')
    dataTables = $dataTableCases
    goalSeek = $goalSeekCases
  }

  $resolvedOut = [System.IO.Path]::GetFullPath($OutPath)
  $parent = Split-Path -Parent $resolvedOut
  if (-not (Test-Path -LiteralPath $parent)) { New-Item -ItemType Directory -Path $parent -Force | Out-Null }
  $json = $payload | ConvertTo-Json -Depth 10
  [System.IO.File]::WriteAllText($resolvedOut, $json, (New-Object System.Text.UTF8Encoding($false)))
  Write-Output "Wrote $resolvedOut (Excel $excelVersion build $excelBuild)"
} finally {
  if ($excel) {
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
  }
}
