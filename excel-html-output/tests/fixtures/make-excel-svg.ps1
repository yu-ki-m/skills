# Builds tests/fixtures/excel-svg.xlsx inside hidden Excel (no clipboard): an SVG picture inserted as Excel inserts a
# picture from a file (Insert > Pictures), placed 10px right of and 4px below the top-left corner of B2, at its own size
# (480 x 160px, 360 x 120pt). tests/xlsx-import.test.mjs reads the file: Excel saves the picture with a PNG of it and the
# SVG in an extension of the blip, and writes the SVG text anew (its <style> becomes attributes, its <title> is dropped).
param([Parameter(Mandatory)][string]$Out)
$ErrorActionPreference = 'Stop'
$svg = @'
<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 480 160" width="480" height="160"><title>受付から出荷までの流れ</title><defs><marker id="arrow" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto"><path d="M0 0 10 5 0 10z" fill="#404040"/></marker></defs><style>.box{fill:#e2efda;stroke:#217346;stroke-width:2}.label{font-family:'Yu Gothic','Meiryo',sans-serif;font-size:18px;fill:#1f1f1f}</style><rect class="box" x="10" y="50" width="120" height="60" rx="10"/><text class="label" x="70" y="86" text-anchor="middle">受付</text><line x1="130" y1="80" x2="175" y2="80" stroke="#404040" stroke-width="2" marker-end="url(#arrow)"/><rect class="box" x="180" y="50" width="120" height="60" rx="10"/><text class="label" x="240" y="86" text-anchor="middle">検査</text><line x1="300" y1="80" x2="345" y2="80" stroke="#404040" stroke-width="2" marker-end="url(#arrow)"/><rect x="350" y="50" width="120" height="60" rx="10" fill="#fff2cc" stroke="#bf9000" stroke-width="2" stroke-dasharray="6 3"/><text class="label" x="410" y="86" text-anchor="middle">出荷</text></svg>
'@
$file = Join-Path ([IO.Path]::GetTempPath()) ('excel-svg-' + [guid]::NewGuid() + '.svg')
[IO.File]::WriteAllText($file, $svg.Trim(), [Text.UTF8Encoding]::new($false))
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
try {
  $wb = $xl.Workbooks.Add(); $ws = $wb.Worksheets.Item(1); $ws.Name = '流れ'
  $ws.Range('A1').Value2 = '工程'; $ws.Range('A2').Value2 = '受付'; $ws.Range('A3').Value2 = '検査'; $ws.Range('A4').Value2 = '出荷'
  # AddPicture(file, LinkToFile = msoFalse, SaveWithDocument = msoTrue, left, top, width and height -1 = the picture's own size)
  $b2 = $ws.Range('B2')
  [void]$ws.Shapes.AddPicture($file, 0, -1, $b2.Left + 7.5, $b2.Top + 3, -1, -1)
  if (Test-Path $Out) { Remove-Item $Out }
  $wb.SaveAs($Out, 51)
  $wb.Close($false)
} finally {
  $xl.Quit()
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
  Remove-Item $file -ErrorAction SilentlyContinue
}
