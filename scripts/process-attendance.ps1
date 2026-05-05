param(
  [string]$InputPath,
  [string]$ReportDate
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

if (-not $ReportDate) {
  $ReportDate = if ($env:REPORT_DATE) { $env:REPORT_DATE } else { (Get-Date).ToString('yyyy-MM-dd') }
}

$weekCloseDates = @(
  @{ Week = 1; CloseDate = '2026-03-23' },
  @{ Week = 2; CloseDate = '2026-03-23' },
  @{ Week = 3; CloseDate = '2026-03-30' },
  @{ Week = 4; CloseDate = '2026-04-06' },
  @{ Week = 5; CloseDate = '2026-04-13' },
  @{ Week = 6; CloseDate = '2026-04-20' },
  @{ Week = 7; CloseDate = '2026-04-27' },
  @{ Week = 8; CloseDate = '2026-05-04' },
  @{ Week = 9; CloseDate = '2026-05-11' },
  @{ Week = 10; CloseDate = '2026-05-18' },
  @{ Week = 11; CloseDate = '2026-05-25' },
  @{ Week = 12; CloseDate = '2026-06-01' },
  @{ Week = 13; CloseDate = '2026-06-08' },
  @{ Week = 14; CloseDate = '2026-06-15' },
  @{ Week = 15; CloseDate = '2026-06-22' }
)

$closedWeek = 0
foreach ($item in $weekCloseDates) {
  if ($ReportDate -gt $item.CloseDate) {
    $closedWeek = $item.Week
  }
}

$colType = [string]([char]0xD558) + [char]0xC704 + [char]0xACC4 + [char]0xC815 + '3'
$colTypeRenamed = [string]([char]0xC218) + [char]0xC5C5 + [char]0xBC29 + [char]0xC2DD
$colStudentName = [string]([char]0xD559) + [char]0xC0DD + ' ' + [char]0xC774 + [char]0xB984
$colMajor = [string]([char]0xD559) + [char]0xACFC
$colRate = [string]([char]0xCD9C) + [char]0xC11D + [char]0xB960
$colRisk = 'F' + [string]([char]0xC704) + [char]0xD5D8 + [char]0xB3C4
$colCourseName = [string]([char]0xACFC) + [char]0xBAA9
$colCanvasCourseId = 'Canvas ' + [string]([char]0xACFC) + [char]0xBAA9 + ' ID'
$colFirstAttendance = '1' + [string]([char]0xC8FC) + [char]0xCC28 + '1' + [char]0xCC28 + [char]0xC2DC
$outputSuffix = [string]([char]0xC6D0) + [char]0xACA9 + [char]0xD63C + [char]0xD569 + [char]0xD544 + [char]0xD130

$remoteTypes = @(
  ([string]([char]0xC6D0) + [char]0xACA9 + [char]0xC218 + [char]0xC5C5),
  ([string]([char]0xD63C) + [char]0xD569 + [char]0xC218 + [char]0xC5C5)
)

$removeColumns = @(
  ([string]([char]0xD558) + [char]0xC704 + [char]0xACC4 + [char]0xC815 + '1'),
  ([string]([char]0xD558) + [char]0xC704 + [char]0xACC4 + [char]0xC815 + '2'),
  ([string][char]0xB144 + [char]0xB3C4),
  ([string][char]0xD559 + [char]0xAE30),
  ($colCourseName + ' ' + [char]0xCF54 + [char]0xB4DC),
  ([string][char]0xC139 + [char]0xC158),
  ($colCourseName + ' SIS ID'),
  $colCanvasCourseId,
  ([string][char]0xC2DC + [char]0xC218),
  ([string][char]0xAD50 + [char]0xC218 + [char]0xBA85),
  ([string][char]0xAD50 + [char]0xC218 + 'ID'),
  ([string][char]0xBE44 + [char]0xACE0),
  ([string][char]0xC18C + [char]0xC18D + '1'),
  ([string][char]0xC18C + [char]0xC18D + '2'),
  ([string][char]0xC18C + [char]0xC18D + '3')
)

function Get-WeekNumber([string]$Header) {
  if ($Header -match '^(\d+)\uC8FC\uCC28\d+\uCC28\uC2DC$') {
    return [int]$Matches[1]
  }
  return $null
}

function Convert-AttendanceValue([string]$Value) {
  $trimmed = $Value.Trim()
  switch ($trimmed) {
    '2' { return ([string][char]0x25CB) }
    '1' { return ([string][char]0x25B3) }
    '0' { return ([string][char]0xACB0 + [char]0xC11D) }
    '-' { return $Value }
    default { return $Value }
  }
}

function Calculate-AttendanceRate([hashtable]$RowData, [string[]]$SessionHeaders) {
  $oCount = 0
  $lateCount = 0
  $naCount = 0

  foreach ($header in $SessionHeaders) {
    $value = [string]$RowData[$header]
    switch ($value.Trim()) {
      ([string][char]0x25CB) { $oCount += 1 }
      ([string][char]0x25B3) { $lateCount += 1 }
      'NA' { $naCount += 1 }
    }
  }

  $totalSessions = $SessionHeaders.Count - $naCount
  if ($totalSessions -le 0) {
    return 0
  }

  $lateRemainder = $lateCount % 3
  $score = $oCount + ($lateRemainder / 3)

  return [math]::Round(($score / $totalSessions), 4)
}

function Calculate-FRisk([hashtable]$RowData, [string[]]$SessionHeaders) {
  $attendanceRate = Calculate-AttendanceRate $RowData $SessionHeaders
  if ($attendanceRate -lt 0.6667) {
    return 'F' + [string]([char]0xC704) + [char]0xD5D8
  }

  return ''
}

$resolvedInput = (Resolve-Path $InputPath).Path
$outputDir = [System.IO.Path]::GetDirectoryName($resolvedInput)
$outputPath = Join-Path $outputDir '전체 데이터.xlsx'

$rows = Import-Csv -Path $resolvedInput
if (-not $rows) {
  throw 'The CSV file has no data rows.'
}

$allHeaders = [string[]]$rows[0].PSObject.Properties.Name
$keepHeaders = foreach ($header in $allHeaders) {
  if ($removeColumns -contains $header) {
    continue
  }

  $weekNumber = Get-WeekNumber $header
  if ($null -ne $weekNumber -and $weekNumber -gt $closedWeek) {
    continue
  }

  if ($header -eq $colType) {
    $colTypeRenamed
  }
  else {
    $header
  }
}

$keepHeaders = @($keepHeaders)
$sessionHeaders = @($keepHeaders | Where-Object { (Get-WeekNumber $_) -ne $null })
$majorIndex = [array]::IndexOf($keepHeaders, $colMajor)
if ($majorIndex -ge 0) {
  $keepHeaders = @(
    $keepHeaders[0..$majorIndex]
    $colRate
    $colRisk
    $(if ($majorIndex + 1 -lt $keepHeaders.Count) { $keepHeaders[($majorIndex + 1)..($keepHeaders.Count - 1)] })
  )
}
elseif ($keepHeaders -notcontains $colRate) {
  $keepHeaders += $colRate
  $keepHeaders += $colRisk
}

$filteredRows = foreach ($row in $rows) {
  if ($remoteTypes -notcontains $row.$colType) {
    continue
  }

  if ([string]::IsNullOrWhiteSpace([string]$row.$colMajor)) {
    continue
  }

  if ([string]$row.$colFirstAttendance -eq 'NA') {
    continue
  }

  $ordered = [ordered]@{}
  foreach ($header in $allHeaders) {
    if ($removeColumns -contains $header) {
      continue
    }

    $weekNumber = Get-WeekNumber $header
    if ($null -ne $weekNumber -and $weekNumber -gt $closedWeek) {
      continue
    }

    if ($header -eq $colType) {
      $ordered[$colTypeRenamed] = [string]$row.$header
      continue
    }

    if ($header -eq $colStudentName) {
      $ordered[$header] = ([string]$row.$header) -replace '\s*\(.*\)\s*$', ''
      continue
    }

    if ($null -ne $weekNumber) {
      $ordered[$header] = Convert-AttendanceValue ([string]$row.$header)
      continue
    }

    $ordered[$header] = [string]$row.$header
  }

  $attendanceRate = Calculate-AttendanceRate $ordered $sessionHeaders
  $ordered[$colRate] = $attendanceRate
  $ordered[$colRisk] = if ($attendanceRate -lt 0.6667) { 'F' + [string]([char]0xC704) + [char]0xD5D8 } else { '' }

  [PSCustomObject]$ordered
}

$filteredRows = @($filteredRows)
$rowCount = $filteredRows.Count + 1
$colCount = $keepHeaders.Count
$data = New-Object 'object[,]' $rowCount, $colCount

for ($col = 0; $col -lt $colCount; $col++) {
  $data[0, $col] = $keepHeaders[$col]
}

for ($rowIndex = 0; $rowIndex -lt $filteredRows.Count; $rowIndex++) {
  for ($col = 0; $col -lt $colCount; $col++) {
    $header = $keepHeaders[$col]
    $data[($rowIndex + 1), $col] = $filteredRows[$rowIndex].PSObject.Properties[$header].Value
  }
}

$excel = $null
$workbook = $null
$worksheet = $null
$targetRange = $null
$rateRange = $null
$savedOutput = $false

try {
  $excel = New-Object -ComObject Excel.Application
  $excel.Visible = $false
  $excel.DisplayAlerts = $false

  $workbook = $excel.Workbooks.Add()
  $worksheet = $workbook.Worksheets.Item(1)
  $targetRange = $worksheet.Range($worksheet.Cells.Item(1, 1), $worksheet.Cells.Item($rowCount, $colCount))
  $targetRange.Value2 = $data

  $targetRange.HorizontalAlignment = -4108
  $targetRange.VerticalAlignment = -4108

  $rateColumnIndex = [array]::IndexOf($keepHeaders, $colRate) + 1
  if ($rateColumnIndex -gt 0) {
    $rateRange = $worksheet.Range($worksheet.Cells.Item(2, $rateColumnIndex), $worksheet.Cells.Item($rowCount, $rateColumnIndex))
    $rateRange.NumberFormat = '0.00%'
  }

  $worksheet.Columns.AutoFit() | Out-Null

  $xlsxFormat = 51
  $workbook.SaveAs($outputPath, $xlsxFormat)
  $savedOutput = $true

  [PSCustomObject]@{
    inputFile = $resolvedInput
    outputFile = $outputPath
    reportDate = $ReportDate
    closedWeek = $closedWeek
    filteredRows = $filteredRows.Count
    keptColumns = $keepHeaders.Count
  } | ConvertTo-Json -Compress
}
finally {
  if ($workbook) {
    $workbook.Close($false)
  }
  if ($excel) {
    $excel.Quit()
  }

  if ($targetRange) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($targetRange) }
  if ($rateRange) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($rateRange) }
  if ($worksheet) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($worksheet) }
  if ($workbook) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($workbook) }
  if ($excel) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) }

  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}

if ($savedOutput -and ([System.IO.Path]::GetExtension($resolvedInput) -ieq '.csv')) {
  Remove-Item -LiteralPath $resolvedInput -Force
}


