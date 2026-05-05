param(
  [string]$InputPath
)

$ErrorActionPreference = 'Stop'

if (-not $InputPath) {
  $latest = Get-ChildItem -Path (Join-Path $PSScriptRoot '..\downloads') -Filter '*.csv' |
    Sort-Object LastWriteTime -Descending |
    Select-Object -First 1

  if (-not $latest) {
    throw 'No CSV file found.'
  }

  $InputPath = $latest.FullName
}

$resolvedInput = (Resolve-Path $InputPath).Path
$outputPath = [System.IO.Path]::ChangeExtension($resolvedInput, '.xlsx')

$excel = $null
$workbook = $null
$worksheet = $null
$usedRange = $null

try {
  $excel = New-Object -ComObject Excel.Application
  $excel.Visible = $false
  $excel.DisplayAlerts = $false

  $workbook = $excel.Workbooks.Open($resolvedInput)
  $worksheet = $workbook.Worksheets.Item(1)
  $usedRange = $worksheet.UsedRange

  $usedRange.HorizontalAlignment = -4108
  $usedRange.VerticalAlignment = -4108
  $worksheet.Columns.AutoFit() | Out-Null

  $xlsxFormat = 51
  $workbook.SaveAs($outputPath, $xlsxFormat)

  [PSCustomObject]@{
    inputFile = $resolvedInput
    outputFile = $outputPath
  } | ConvertTo-Json -Compress
}
finally {
  if ($workbook) {
    $workbook.Close($false)
  }
  if ($excel) {
    $excel.Quit()
  }

  if ($usedRange) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($usedRange) }
  if ($worksheet) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($worksheet) }
  if ($workbook) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($workbook) }
  if ($excel) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) }

  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}
