# Builds tests/fixtures/excel-shapes.xlsx inside hidden Excel (no clipboard): shapes as Excel inserts them (Insert >
# Shapes), with Excel's own look from the theme (a style, no colours of their own), and some changed as a person changes
# them. tests/xlsx-import.test.mjs reads the file, which holds what Excel writes for shapes: a twoCellAnchor, the preset
# geometry, adjust values, rot and flips, the theme's colours through lnRef / fillRef / fontRef, a text box (txBox),
# a line and a connector (cxnSp) with an arrowhead, and texts linked to cells (textlink, a TxLink field).
#   1 rect        48, 30, 96 x 48pt         text テキスト, Excel's look
#   2 roundRect   200, 30, 120 x 60pt       adjust 0.3, turned 30° and flipped (Excel then keeps 330°)
#   3 rightArrow  48, 120, 150 x 60pt       red fill, dashed 2pt line, two lines of text, bold 14pt, centred
#   4 line        250, 120 to 350, 180      arrowhead at the end
#   5 elbow       380, 120 to 460, 180      bentConnector3
#   6 text box    48, 220, 120 x 40pt       text テキスト ボックス
#   7, 8 rect     200 / 340, 220, 120 x 40  linked to A1 (text) and B1 (1234.5 shown as 1,234.50)
#   9 rect        48, 300, 120 x 40pt       turned 90° (Excel anchors it by its turned box)
#  10 oval        200, 300, 60 x 40pt       no fill, no line
param([Parameter(Mandatory)][string]$Out)
$ErrorActionPreference = 'Stop'
$xl = New-Object -ComObject Excel.Application
try {
  $xl.Visible = $false; $xl.DisplayAlerts = $false
  $wb = $xl.Workbooks.Add(); $ws = $wb.Worksheets.Item(1)
  $ws.Range('A1').Value2 = '連動する文字'
  $ws.Range('B1').Value2 = [double]1234.5; $ws.Range('B1').NumberFormatLocal = '#,##0.00'
  $s1 = $ws.Shapes.AddShape(1, 48, 30, 96, 48); $s1.TextFrame2.TextRange.Text = 'テキスト'
  $s2 = $ws.Shapes.AddShape(5, 200, 30, 120, 60); $s2.Adjustments.Item(1) = 0.3; $s2.Rotation = 30; $s2.Flip(0)
  $s3 = $ws.Shapes.AddShape(33, 48, 120, 150, 60); $s3.Fill.ForeColor.RGB = 255; $s3.Line.DashStyle = 4; $s3.Line.Weight = 2
  $tr = $s3.TextFrame2.TextRange; $tr.Text = "一行目`r二行目"; $tr.Font.Bold = -1; $tr.Font.Size = 14; $tr.ParagraphFormat.Alignment = 2; $s3.TextFrame2.VerticalAnchor = 3
  $s4 = $ws.Shapes.AddLine(250, 120, 350, 180); $s4.Line.EndArrowheadStyle = 2
  [void]$ws.Shapes.AddConnector(2, 380, 120, 460, 180)
  $s6 = $ws.Shapes.AddTextbox(1, 48, 220, 120, 40); $s6.TextFrame2.TextRange.Text = 'テキスト ボックス'
  $s7 = $ws.Shapes.AddShape(1, 200, 220, 120, 40); $s7.DrawingObject.Formula = '=$A$1'
  $s8 = $ws.Shapes.AddShape(1, 340, 220, 120, 40); $s8.DrawingObject.Formula = '=$B$1'
  $s9 = $ws.Shapes.AddShape(1, 48, 300, 120, 40); $s9.Rotation = 90
  $s10 = $ws.Shapes.AddShape(9, 200, 300, 60, 40); $s10.Fill.Visible = 0; $s10.Line.Visible = 0
  if (Test-Path $Out) { Remove-Item $Out }
  $wb.SaveAs($Out, 51)
  $wb.Close($false)
  "written $Out (Excel $($xl.Version) build $($xl.Build))"
} finally {
  $xl.Quit()
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
