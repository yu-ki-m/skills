# Measures Excel's Replace (置換) inside hidden Excel (no clipboard), with Range.Replace, which the dialog's 「置換」 and
# 「すべて置換」 use. The results are the expected values of the replace tests in tests/core.test.cjs (2026-11-26, desktop
# Excel 2021 16.0.20326): what a cell holds after its formula bar text is replaced (type, value, number format), and how
# far * and ? reach. A Replace on a range of one cell works on the whole sheet (as the dialog does with one cell
# selected), so each case is replaced in a range of its own cell and an empty one beside it.
#   pwsh tests/fixtures/measure-excel-replace.ps1 -Out replace.json
param([Parameter(Mandatory)][string]$Out)
$ErrorActionPreference = 'Stop'
$xlPart = 2; $xlWhole = 1; $xlByRows = 1
$xl = New-Object -ComObject Excel.Application
$result = [ordered]@{ cells = @(); wildcards = @() }
try {
  $xl.Visible = $false; $xl.DisplayAlerts = $false
  $wb = $xl.Workbooks.Add(); $ws = $wb.Worksheets.Item(1)
  function Cell($a) { $c = $ws.Range($a); return [ordered]@{ value2 = $c.Value2; type = $(if ($null -eq $c.Value2) { 'empty' } else { $c.Value2.GetType().Name }); text = $c.Text; format = $c.NumberFormat; formula = $c.Formula; hasFormula = $c.HasFormula } }
  # [kind, value, number format (Japanese Excel writes General as G/標準), what, replacement, whole cell]
  $cases = @(
    @('text', '受付窓口', 'G/標準', '受付', '受注', $false), @('text', 'aXbXc', 'G/標準', 'X', 'Y', $false), @('text', 'ＡＢＣ', 'G/標準', 'abc', 'xyz', $false),
    @('text', 'Abc', 'G/標準', 'a', 'x', $false), @('text', '00123', 'G/標準', '1', '9', $false), @('text', '00123', '@', '1', '9', $false),
    @('text', '1a', 'G/標準', 'a', '', $false), @('text', 'x', 'G/標準', 'x', '', $false), @('text', '2026年', 'G/標準', '年', '/1/1', $false),
    @('text', '12', 'G/標準', '12', '12%', $false), @('text', 'abc', 'G/標準', 'ABC', 'xyz', $true), @('text', 'abc', 'G/標準', 'abc', 'TRUE', $false),
    @('text', 'ab', 'G/標準', 'a', '=1+1', $false), @('number', 30000, '"¥"#,##0', '3', '4', $false), @('number', 46023, 'yyyy/mm/dd', '2026', '2027', $false),
    @('number', 46023.5, 'yyyy/mm/dd', '2026', '2027', $false), @('number', 0.125, '0.00%', '12.5', '15', $false), @('number', 0.125, '0.00%', '%', '', $false),
    @('number', 30000, '"¥"#,##0', '0', 'a', $false), @('number', 46023, 'yyyy/mm/dd', '/1/1', '年', $false), @('number', 123, 'G/標準', '123', '0123', $false),
    @('number', 5, 'G/標準', '5', '', $false), @('bool', $true, 'G/標準', 'TRUE', 'FALSE', $false), @('formula', '=ROUNDDOWN(30000*0.1,0)', 'G/標準', '0.1', '0.08', $false),
    @('formula', '=SUM(1,2)', 'G/標準', ')', '', $false), @('formula', '=SUM(1,2)', 'G/標準', 'SUM', 'XYZ', $false)
  )
  $row = 0
  foreach ($k in $cases) {
    $row++; $a = "A$row"; $kind = [string]$k[0]; $fmt = [string]$k[2]
    if ($kind -eq 'text') { $ws.Range($a).NumberFormat = '@'; $ws.Range($a).Value2 = [string]$k[1]; $ws.Range($a).NumberFormat = $fmt }
    elseif ($kind -eq 'formula') { $ws.Range($a).NumberFormat = $fmt; $ws.Range($a).Formula = [string]$k[1] }
    elseif ($kind -eq 'bool') { $ws.Range($a).NumberFormat = $fmt; $ws.Range($a).Value2 = [bool]$k[1] }
    else { $ws.Range($a).NumberFormat = $fmt; $ws.Range($a).Value2 = [double]$k[1] }
    $before = Cell $a
    [void]$ws.Range("A${row}:B${row}").Replace([string]$k[3], [string]$k[4], $(if ($k[5]) { $xlWhole } else { $xlPart }), $xlByRows, $false, $false)
    $result.cells += [ordered]@{ what = $k[3]; replacement = $k[4]; whole = $k[5]; before = $before; after = (Cell $a) }
  }
  # How far * and ? reach: each text replaced with ★.
  foreach ($k in @(@('受付と受付', '受*付', $false), @('受付窓口', '受付*', $false), @('受注受付', '*受付', $false), @('abc', '*', $false), @('abcabc', 'a*c', $false), @('abc', '?', $false),
      @('abcabc', 'b?', $false), @('受付と受付', '受*付', $true), @('xaxbx', 'x*x', $false), @('aaa', 'a*', $false), @('aaa', '*a', $false), @('ab', 'a*b*', $false))) {
    $row++; $a = "A$row"
    $ws.Range($a).NumberFormat = '@'; $ws.Range($a).Value2 = [string]$k[0]; $ws.Range($a).NumberFormat = 'G/標準'
    [void]$ws.Range("A${row}:B${row}").Replace([string]$k[1], '★', $(if ($k[2]) { $xlWhole } else { $xlPart }), $xlByRows, $false, $false)
    $result.wildcards += [ordered]@{ text = $k[0]; what = $k[1]; whole = $k[2]; after = $ws.Range($a).Text }
  }
  $wb.Close($false)
} finally {
  $xl.Quit()
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
[IO.File]::WriteAllText($Out, ($result | ConvertTo-Json -Depth 6), [Text.UTF8Encoding]::new($false))
"written $Out"
