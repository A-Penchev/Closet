<# :
@echo off
set "SELF=%~f0"
set "ZIPARG=%~1"
powershell -NoProfile -ExecutionPolicy Bypass -Command "iex (Get-Content -LiteralPath $env:SELF -Raw)"
pause
exit /b
#>
$ErrorActionPreference = 'Stop'
$closet = 'D:\Closet'
$book = Join-Path $closet 'closet.xlsx'
$tmp = Join-Path $env:TEMP ('closet_import_' + [guid]::NewGuid().ToString('N'))
$xl = $null; $wb = $null; $nb = $null
try {
  if (-not (Test-Path $book)) { throw "Can't find $book" }
  $zip = $env:ZIPARG
  if (-not $zip) {
    $places = @((Split-Path $env:SELF), $closet, (Join-Path $env:USERPROFILE 'Downloads')) | Where-Object { Test-Path $_ }
    $zip = Get-ChildItem -Path $places -Filter 'new_items*.zip' | Sort-Object LastWriteTime -Descending | Select-Object -First 1 -ExpandProperty FullName
  }
  if (-not $zip) { throw 'No new_items zip found. Drag the zip onto this file.' }
  Write-Host "Importing $zip"
  try { [IO.File]::Open($book, 'Open', 'ReadWrite', 'None').Close() } catch { throw 'closet.xlsx is open. Close Excel and run this again.' }
  Expand-Archive -LiteralPath $zip -DestinationPath $tmp
  $backups = 'D:\Closet-backups'
  New-Item -ItemType Directory -Force $backups | Out-Null
  Copy-Item $book (Join-Path $backups ('closet_' + (Get-Date -Format 'yyyyMMdd_HHmmss') + '.xlsx'))

  foreach ($dir in Get-ChildItem $tmp -Directory) {
    $dest = Join-Path $closet $dir.Name
    New-Item -ItemType Directory -Force $dest | Out-Null
    foreach ($pic in Get-ChildItem $dir.FullName -File) {
      if (Test-Path (Join-Path $dest $pic.Name)) { Write-Host "Kept existing photo $($pic.Name)" }
      else { Copy-Item $pic.FullName $dest }
    }
  }

  $xl = New-Object -ComObject Excel.Application
  $xl.Visible = $false; $xl.DisplayAlerts = $false
  $wb = $xl.Workbooks.Open($book)
  $nb = $xl.Workbooks.Open((Join-Path $tmp 'new_items.xlsx'), 0, $true)
  $ws = $wb.Worksheets.Item('Closet')
  $ns = $nb.Worksheets.Item('Closet')
  if ($ws.AutoFilterMode) { $ws.AutoFilterMode = $false }

  $cols = @{}
  $lastCol = $ws.Cells.Item(1, $ws.Columns.Count).End(-4159).Column
  for ($c = 1; $c -le $lastCol; $c++) { $cols[([string]$ws.Cells.Item(1, $c).Value2).Trim()] = $c }
  $key = $cols['File name']
  if (-not $key) { throw "No 'File name' column in closet.xlsx" }

  $last = $ws.Cells.Item($ws.Rows.Count, $key).End(-4162).Row
  $have = @{}
  for ($r = 2; $r -le $last; $r++) { $have[([string]$ws.Cells.Item($r, $key).Value2).Trim()] = $true }

  $newCols = $ns.Cells.Item(1, $ns.Columns.Count).End(-4159).Column
  $newLast = $ns.Cells.Item($ns.Rows.Count, 1).End(-4162).Row
  $added = 0
  for ($r = 2; $r -le $newLast; $r++) {
    $name = ([string]$ns.Cells.Item($r, 1).Value2).Trim()
    if ($have[$name]) { continue }
    $last++
    if ($last -gt 2) {
      $ws.Rows.Item(2).Copy() | Out-Null
      $ws.Rows.Item($last).PasteSpecial(-4122) | Out-Null
    }
    for ($c = 1; $c -le $newCols; $c++) {
      $head = ([string]$ns.Cells.Item(1, $c).Value2).Trim()
      if (-not $cols[$head]) { $lastCol++; $cols[$head] = $lastCol; $ws.Cells.Item(1, $lastCol).Value2 = $head }
      $ws.Cells.Item($last, $cols[$head]).Value2 = $ns.Cells.Item($r, $c).Value2
    }
    $added++
  }
  if ($ws.ListObjects.Count -eq 0) { $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item($last, $lastCol)).AutoFilter() | Out-Null }
  $wb.Save()
  Write-Host "Done. Added $added items. A backup is in $backups"
} catch {
  Write-Host "Something went wrong: $($_.Exception.Message)" -ForegroundColor Red
} finally {
  if ($nb) { $nb.Close($false) }
  if ($wb) { $wb.Close($false) }
  if ($xl) { $xl.Quit(); [Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null }
  if (Test-Path $tmp) { Remove-Item $tmp -Recurse -Force }
}
