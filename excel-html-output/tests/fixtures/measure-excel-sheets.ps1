# Measures desktop Excel's sheets in a hidden instance (the clipboard is not used), for the page's sheet tabs:
# which sheet names Excel refuses and its messages (written as JSON strings, line breaks included), which two names are
# the same, the names Excel gives new sheets, the zoom of a new sheet and of each sheet, and whether moving a sheet,
# selecting and looking at another sheet leave the book saved.
# Measured 2026-11-27 with Excel 16.0 (Japanese, LanguageID 1041); tests/ui-sheets.test.mjs and tests/core.test.cjs
# hold the results (Excel's messages in assets/app.js).
#   pwsh -File tests/fixtures/measure-excel-sheets.ps1
$ErrorActionPreference = 'Stop'
function Try-It($label, [scriptblock]$body) {
  for ($i = 0; $i -lt 5; $i++) {
    try { $r = & $body; Write-Output ("{0} => {1}" -f $label, $r); return }
    catch {
      if ($_.Exception.Message -match '0x80010001|RPC_E_CALL_REJECTED') { Start-Sleep -Milliseconds 300; continue }
      Write-Output ("{0} => ERROR {1}" -f $label, (ConvertTo-Json $_.Exception.Message)); return
    }
  }
}
function Names($wb) { ($wb.Worksheets | ForEach-Object { $_.Name }) -join ',' }
function Fresh($n) { $wb = $xl.Workbooks.Add(); while ($wb.Worksheets.Count -gt 1) { $wb.Worksheets.Item($wb.Worksheets.Count).Delete() }
  while ($wb.Worksheets.Count -lt $n) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }; $wb }
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
try {
  Try-It 'version' { $xl.Version + ' ' + $xl.LanguageSettings.LanguageID(2) }
  # Names Excel refuses (and those it takes), set on the second of two sheets (the first is Sheet1).
  $wb = Fresh 2; $other = $wb.Worksheets.Item(2)
  foreach ($n in 'a[b', 'a]b', 'a:b', 'a*b', 'a?b', 'a/b', 'a\b', "'abc", "abc'", "ab'c", "'", ('y' * 32), ('x' * 31), '', ' ', '  ', ' lead', 'History', '履歴', 'りれき',
      'Sheet1', 'SHEET1', 'ＳＨＥＥＴ１') {
    Try-It ("rename to [" + $n + "]") { $other.Name = $n; '[' + $other.Name + ']' }
  }
  # Two names that differ only in width, kana, case or compatibility characters.
  $a = $wb.Worksheets.Item(1); $b = $wb.Worksheets.Item(2)
  foreach ($pair in @(@('あいう', 'アイウ'), @('ｱｲｳ', 'アイウ'), @('①', '1'), @('ｶﾞ', 'ガ'), @('㍻', '平成'), @('a　b', 'a b'), @('Ａ', 'a'), @('ß', 'ss'), @('Ω', 'ω'), @('ﬁ', 'fi'))) {
    $a.Name = 'tmp1'; $b.Name = 'tmp2'
    Try-It ('[' + $pair[0] + '] then [' + $pair[1] + ']') { $a.Name = $pair[0]; $b.Name = $pair[1]; 'both kept' }
  }
  $wb.Close($false)
  # New sheets: names in a session, after a deletion, in a file opened again.
  $wb = Fresh 3; $wb.Worksheets.Item(3).Delete(); [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item(2))
  Try-It 'Sheet1..3 less Sheet3, then a new sheet' { Names $wb }
  $wb.Close($false)
  $wb = Fresh 2; $wb.Worksheets.Item(1).Name = '明細'; $wb.Worksheets.Item(2).Name = '予備'
  $file = Join-Path ([IO.Path]::GetTempPath()) ('measure-sheets-' + [guid]::NewGuid() + '.xlsx')
  $wb.SaveAs($file, 51); $wb.Close($false)
  try {
    $wb = $xl.Workbooks.Open($file)
    [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item(2)); [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item(3))
    Try-It 'file with 明細,予備 opened again, then two new sheets' { Names $wb }
    $wb.Close($false)
  } finally { Remove-Item $file -ErrorAction SilentlyContinue }
  # The zoom of each sheet, of a new sheet; Saved after moving a sheet, selecting and activating another sheet.
  $wb = Fresh 1; $p = $wb.Worksheets.Item(1); $p.Activate(); $xl.ActiveWindow.Zoom = 150
  $q = $wb.Worksheets.Add([Type]::Missing, $p); $q.Activate()
  Try-It 'zoom of a new sheet (the other at 150)' { $xl.ActiveWindow.Zoom }
  $p.Activate(); Try-It 'zoom of the first sheet again' { $xl.ActiveWindow.Zoom }
  $wb.Saved = $true; $q.Move($p); Try-It 'Saved after moving a sheet' { $wb.Saved }
  $wb.Saved = $true; $p.Activate(); $p.Range('B3').Select(); $q.Activate(); Try-It 'Saved after selecting and activating sheets' { $wb.Saved }
  $wb.Saved = $true; $xl.ActiveWindow.Zoom = 120; $xl.ActiveWindow.ScrollRow = 30; Try-It 'Saved after zooming and scrolling' { $wb.Saved }
  $wb.Close($false)
} finally {
  $xl.Quit(); [Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
}
