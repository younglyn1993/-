param(
  [Parameter(Mandatory = $true)]
  [string]$InputPath
)

$ErrorActionPreference = 'Stop'

$resolvedInput = (Resolve-Path $InputPath).Path
$outputDir = [System.IO.Path]::GetDirectoryName($resolvedInput)
$outputPath = Join-Path $outputDir 'F위험.xlsx'

$excel = $null
$sourceWorkbook = $null
$sourceWorksheet = $null
$riskWorkbook = $null
$riskWorksheet = $null
$headerRange = $null
$targetHeaderRange = $null

try {
  $excel = New-Object -ComObject Excel.Application
  $excel.Visible = $false
  $excel.DisplayAlerts = $false

  $sourceWorkbook = $excel.Workbooks.Open($resolvedInput)
  $sourceWorksheet = $sourceWorkbook.Worksheets.Item(1)
  $usedRange = $sourceWorksheet.UsedRange
  $rowCount = $usedRange.Rows.Count
  $colCount = $usedRange.Columns.Count

  $riskWorkbook = $excel.Workbooks.Add()
  $riskWorksheet = $riskWorkbook.Worksheets.Item(1)

  $headerRange = $sourceWorksheet.Range($sourceWorksheet.Cells.Item(1, 1), $sourceWorksheet.Cells.Item(1, $colCount))
  $targetHeaderRange = $riskWorksheet.Range($riskWorksheet.Cells.Item(1, 1), $riskWorksheet.Cells.Item(1, $colCount))
  $targetHeaderRange.Value2 = $headerRange.Value2

  $targetRow = 2
  for ($row = 2; $row -le $rowCount; $row++) {
    $riskValue = [string]$sourceWorksheet.Cells.Item($row, 7).Text
    if ([string]::IsNullOrWhiteSpace($riskValue)) {
      continue
    }

    $sourceRange = $sourceWorksheet.Range($sourceWorksheet.Cells.Item($row, 1), $sourceWorksheet.Cells.Item($row, $colCount))
    $targetRange = $riskWorksheet.Range($riskWorksheet.Cells.Item($targetRow, 1), $riskWorksheet.Cells.Item($targetRow, $colCount))
    $targetRange.Value2 = $sourceRange.Value2
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($sourceRange)
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($targetRange)
    $targetRow += 1
  }

  $riskUsedRange = $riskWorksheet.UsedRange
  $riskUsedRange.HorizontalAlignment = -4108
  $riskUsedRange.VerticalAlignment = -4108

  $rateRange = $riskWorksheet.Range($riskWorksheet.Cells.Item(2, 6), $riskWorksheet.Cells.Item([Math]::Max($targetRow - 1, 2), 6))
  $rateRange.NumberFormat = '0.00%'
  $riskWorksheet.Columns.AutoFit() | Out-Null

  $xlsxFormat = 51
  $riskWorkbook.SaveAs($outputPath, $xlsxFormat)

  [PSCustomObject]@{
    inputFile = $resolvedInput
    outputFile = $outputPath
    riskRows = $targetRow - 2
    keptColumns = $colCount
  } | ConvertTo-Json -Compress
}
finally {
  if ($sourceWorkbook) { $sourceWorkbook.Close($false) }
  if ($riskWorkbook) { $riskWorkbook.Close($false) }
  if ($excel) { $excel.Quit() }

  foreach ($obj in @($rateRange, $riskUsedRange, $targetHeaderRange, $headerRange, $riskWorksheet, $riskWorkbook, $sourceWorksheet, $sourceWorkbook, $excel)) {
    if ($obj) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($obj) }
  }

  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}
