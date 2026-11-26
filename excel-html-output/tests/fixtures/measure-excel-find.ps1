# Measures Excel's Find (検索) inside hidden Excel (no clipboard), with Range.Find and FindNext, which the dialog's
# 「次を検索」 uses. The results are the expected values of the find tests in tests/core.test.cjs (2026-11-26, desktop
# Excel 2021 16.0.20326): which text of a cell is looked in (検索対象 数式 / 値), how texts compare (case, full-width
# and half-width forms, * ? ~, whole cell), and the order 「次を検索」 goes in (by rows, by columns, back, in a selection).
# Run it again after changing assets/core.js findCells or findNext, and compare the JSON with the tests.
#   pwsh tests/fixtures/measure-excel-find.ps1 -Out find.json
param([Parameter(Mandatory)][string]$Out)
$ErrorActionPreference = 'Stop'
$xlFormulas = -4123; $xlValues = -4163; $xlPart = 2; $xlWhole = 1; $xlByRows = 1; $xlByColumns = 2; $xlNext = 1; $xlPrevious = 2
$xl = New-Object -ComObject Excel.Application
$result = [ordered]@{}
try {
  $xl.Visible = $false; $xl.DisplayAlerts = $false
  $wb = $xl.Workbooks.Add()
  # Every cell found, from the cell after A1 (or $after) round to the first again.
  function All($ws, $what, $lookIn, $lookAt, $case, $byte, $after = 'A1', $order = $xlByRows) {
    $found = @(); $first = $ws.Cells.Find($what, $ws.Range($after), $lookIn, $lookAt, $order, $xlNext, $case, $byte)
    if ($first) { $r = $first; do { $found += $r.Address(0, 0); $r = $ws.Cells.FindNext($r) } while ($r -and $r.Address(0, 0) -ne $first.Address(0, 0) -and $found.Count -lt 60) }
    return ,$found
  }

  # 1. Types and number formats: the text looked in.
  $ws = $wb.Worksheets.Item(1)
  $ws.Range('A1').Value2 = '監視カメラ'
  $ws.Range('B1').Value2 = [double]30000; $ws.Range('B1').NumberFormat = '"¥"#,##0'
  $ws.Range('C1').Value2 = [double]0.125; $ws.Range('C1').NumberFormat = '0.00%'
  $ws.Range('D1').Value2 = [double]46023; $ws.Range('D1').NumberFormat = 'yyyy/mm/dd'
  $ws.Range('E1').Formula = '=ROUNDDOWN(B1*0.1,0)'
  $ws.Range('F1').Value2 = $true
  $ws.Range('G1').Value2 = 'ＡＢＣ'; $ws.Range('H1').Value2 = 'abc'; $ws.Range('I1').Value2 = 'ｶﾀｶﾅ'; $ws.Range('J1').Value2 = 'カタカナ'; $ws.Range('K1').Value2 = 'かたかな'
  $ws.Range('L1').Value2 = [double]1.5; $ws.Range('L1').NumberFormat = '0.00'
  $ws.Range('M1').NumberFormat = '@'; $ws.Range('M1').Value2 = '00123'
  $ws.Range('N1').Value2 = [double]1234567.891; $ws.Range('N1').NumberFormat = '#,##0.00'
  $ws.Range('O1').Value2 = "1行目`n2行目"; $ws.Range('P1').Value2 = ' 空白 '
  $ws.Range('A3:C3').Merge(); $ws.Range('A3').Value2 = '結合した見出し'
  foreach ($a in 'B5','D5','A6','C6','B7','E7','A8') { $ws.Range($a).Value2 = 'x' + $a }
  $result.lookIn = @(foreach ($w in '30000','30,000','¥30,000','12.5','12.50','0.125','12.5%','2026/1/1','2026/01/01','46023','rounddown','3000','true','1.5','1.50','123','1,234,567.89','行目','1行目 2行目','空白','結合') {
    [ordered]@{ what = $w; formulas = (All $ws $w $xlFormulas $xlPart $false $false); values = (All $ws $w $xlValues $xlPart $false $false) } })
  $result.compare = @(foreach ($c in @(@('abc', $false, $false, $xlPart), @('ＡＢＣ', $false, $false, $xlPart), @('ｶﾀｶﾅ', $false, $false, $xlPart), @('かたかな', $false, $false, $xlPart),
      @('abc', $true, $false, $xlPart), @('ABC', $true, $false, $xlPart), @('abc', $false, $true, $xlPart), @('カタカナ', $false, $true, $xlPart), @('abc', $false, $false, $xlWhole))) {
    [ordered]@{ what = $c[0]; matchCase = $c[1]; matchByte = $c[2]; whole = ($c[3] -eq $xlWhole); found = (All $ws $c[0] $xlFormulas $c[3] $c[1] $c[2]) } })
  # The order of 「次を検索」 from a cell; FindPrevious for Shift; a selected range looks only in itself.
  function Walk($range, $after, $order, $dir) {
    $found = @(); $first = $range.Find('x', $ws.Range($after), $xlFormulas, $xlPart, $order, $dir, $false, $false)
    if ($first) { $r = $first; do { $found += $r.Address(0, 0); $r = if ($dir -eq $xlNext) { $range.FindNext($r) } else { $range.FindPrevious($r) } } while ($r -and $r.Address(0, 0) -ne $first.Address(0, 0) -and $found.Count -lt 40) }
    return ,$found
  }
  $result.order = [ordered]@{ byRowsFromA1 = (Walk $ws.Cells 'A1' $xlByRows $xlNext); byRowsFromC6 = (Walk $ws.Cells 'C6' $xlByRows $xlNext)
    byColumnsFromA1 = (Walk $ws.Cells 'A1' $xlByColumns $xlNext); previousFromC6 = (Walk $ws.Cells 'C6' $xlByRows $xlPrevious)
    selectionFromB5 = (Walk $ws.Range('B5:D7') 'B5' $xlByRows $xlNext); selectionFromC6 = (Walk $ws.Range('B5:D7') 'C6' $xlByRows $xlNext) }

  # 2. Full-width and half-width forms taken as the same (all text cells).
  $ws2 = $wb.Worksheets.Add(); $i = 0
  $pairs = @('ガイド','ｶﾞｲﾄﾞ','①番','1番',"全角`u{3000}空白",'全角 空白','￥100','¥100','ー','ｰ','－5','-5','パン','ﾊﾟﾝ','・','･','「引用」','｢引用｣','㈱','(株)','Ⅱ','II')
  foreach ($v in $pairs) { $i++; $ws2.Range("A$i").NumberFormat = '@'; $ws2.Range("A$i").Value2 = $v }
  $result.width = @(foreach ($v in $pairs) { [ordered]@{ what = $v; part = (All $ws2 $v $xlFormulas $xlPart $false $false 'A30'); whole = (All $ws2 $v $xlFormulas $xlWhole $false $false 'A30') } })

  # 3. Wildcards.
  $ws3 = $wb.Worksheets.Add(); $i = 0
  foreach ($v in '受付','受注受付','受*付','受?付','a~b','ab','~','x','受付窓口','＊') { $i++; $ws3.Range("A$i").NumberFormat = '@'; $ws3.Range("A$i").Value2 = $v }
  $result.wildcards = @(foreach ($w in '受*付','受?付','受??付','?','~*','~?','~~','a~b','~b','受付*','*受付','＊','~') {
    [ordered]@{ what = $w; part = (All $ws3 $w $xlFormulas $xlPart $false $false 'A30'); whole = (All $ws3 $w $xlFormulas $xlWhole $false $false 'A30') } })
  $wb.Close($false)
} finally {
  $xl.Quit()
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
[IO.File]::WriteAllText($Out, ($result | ConvertTo-Json -Depth 6), [Text.UTF8Encoding]::new($false))
"written $Out"
