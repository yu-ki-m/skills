// 計算結果の表示：狭い列に入らない数値・真偽値・エラーの表示、標準の11文字、負のゼロ、範囲外の日付、打った値に付く
// 表示形式、循環参照の知らせ、F9 の再計算、Excelから貼り付けた（x:num のない）表示形式の数値。期待する文字は、どれも
// デスクトップ版Excel 16.0（日本語、build 20326）に非表示のまま同じ値と列幅（(px-5)/8 文字）を入れて Range.Text を
// 読んだもの（クリップボードは使っていない）。
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {useBrowser} from './lib/app.mjs';
import {blankBook} from './lib/workbook.mjs';

const env = useBrowser();
const cellOf = v => typeof v === 'string' && v.startsWith('=') ? {t: 'f', f: v} : typeof v === 'number' ? {t: 'n', v} : typeof v === 'boolean' ? {t: 'b', v} : {t: 's', v};
const shownTexts = (x, addrs) => x.evaluate(list => Object.fromEntries(list.map(a => [a, document.getElementById('cell-' + a).querySelector('.cell-text').textContent])), addrs);

// [value, format, what Excel shows at 24, 40, 64, 96 and 150px]
const NARROW = [
  [1234567, null, ['##', '####', '1234567', '1234567', '1234567']], [12345678, null, ['##', '####', '1.2E+07', '12345678', '12345678']],
  [12345678901, null, ['##', '####', '1.2E+10', '12345678901', '12345678901']], [123456789012, null, ['##', '####', '1.2E+11', '1.23457E+11', '1.23457E+11']],
  [0.123456789, null, ['0', '0.12', '0.12346', '0.123456789', '0.123456789']], ['=1/3', null, ['0', '0.33', '0.33333', '0.333333333', '0.333333333']],
  [-1234.5678, null, ['##', '####', '-1234.6', '-1234.5678', '-1234.5678']], ['=1E+20', null, ['##', '####', '1E+20', '1E+20', '1E+20']],
  [0.000001234, null, ['0', '0', '1.2E-06', '0.000001234', '0.000001234']], [123.456, null, ['##', '123', '123.456', '123.456', '123.456']],
  [-0.5, null, ['-1', '-0.5', '-0.5', '-0.5', '-0.5']], [0.0001, null, ['0', '0', '0.0001', '0.0001', '0.0001']], [1e-10, null, ['0', '0', '1E-10', '1E-10', '1E-10']],
  [46023, 'yyyy/mm/dd', ['##', '####', '#######', '2026/01/01', '2026/01/01']], [123456789, '#,##0', ['##', '####', '#######', '123,456,789', '123,456,789']],
  [0.1234, '0.00%', ['##', '####', '12.34%', '12.34%', '12.34%']], [true, null, ['##', '####', 'TRUE', 'TRUE', 'TRUE']], ['=1/0', null, ['##', '####', '#DIV/0!', '#DIV/0!', '#DIV/0!']],
  [-123456789, null, ['##', '####', '-1E+08', '-123456789', '-123456789']], [-46023, 'yyyy/mm/dd', ['##', '####', '#######', '###########', '##################']],
  [2958466, 'yyyy/mm/dd', ['##', '####', '#######', '###########', '##################']], [12, '@', ['12', '12', '12', '12', '12']], ['=NA()', null, ['##', '#N/A', '#N/A', '#N/A', '#N/A']],
  [999999999999, null, ['##', '####', '1E+12', '1E+12', '1E+12']], [0.1 + 0.2, null, ['0', '0.3', '0.3', '0.3', '0.3']], [-0.000012345, null, ['-0', '-0', '-1E-05', '-1.2345E-05', '-0.000012345']],
];
const COLS = ['B', 'C', 'D', 'E', 'F'];

test('狭い列に入らない数値・真偽値・エラーは、Excelと同じ文字（桁を減らした数、指数、列の幅だけの #）になり、エラーと真偽値は中央に寄る', async t => {
  const cells = {};
  NARROW.forEach(([v, fmt], i) => { for (const c of COLS) cells[c + (i + 1)] = {...cellOf(v), ...(fmt ? {s: {numFmt: fmt}} : {})}; });
  const x = await env.open(t, blankBook({sheet: {rows: NARROW.length + 2, cols: 8, cells, colWidths: [60, 24, 40, 64, 96, 150]}}));
  const shown = await shownTexts(x, NARROW.flatMap((_, i) => COLS.map(c => c + (i + 1))));
  const differ = [];
  NARROW.forEach(([v, fmt, want], i) => COLS.forEach((c, j) => { if (shown[c + (i + 1)] !== want[j]) differ.push(`${v}${fmt ? ' ' + fmt : ''} ${[24, 40, 64, 96, 150][j]}px: ${shown[c + (i + 1)]}（Excel ${want[j]}）`); }));
  assert.deepEqual(differ, []);
  const row = NARROW.findIndex(([v]) => v === '=1/0') + 1, boolRow = NARROW.findIndex(([v]) => v === true) + 1;
  assert.equal((await x.cell('F' + row)).style.textAlign, 'center', 'エラーは標準の配置で中央');
  assert.equal((await x.cell('F' + boolRow)).style.textAlign, 'center', 'TRUE も中央');
});

test('標準の表示は11文字まで、負のゼロは出さず、パーセントは15桁で丸め、範囲外の日付は # になる', async t => {
  const cases = [['=1/3', null, '0.333333333'], [123456789012, null, '1.23457E+11'], ['=1E-7', null, '0.0000001'], [1e-10, null, '1E-10'], [-0.4, '0', '0'], [-0.001, '0.00', '0.00'],
    [-0.001, '0%', '0%'], [-0.4, '¥#,##0', '¥0'], [0.145, '0%', '15%'], [1.005, '0%', '101%'], [-1, 'yyyy/mm/dd', '##################'], [-1234, '#,##0;[赤]-#,##0', '-1,234']];
  const cells = {};
  cases.forEach(([v, fmt], i) => { cells['B' + (i + 1)] = {...cellOf(v), ...(fmt ? {s: {numFmt: fmt}} : {})}; });
  const x = await env.open(t, blankBook({sheet: {rows: cases.length + 2, cols: 4, cells, colWidths: [60, 150]}}));
  const shown = await shownTexts(x, cases.map((_, i) => 'B' + (i + 1)));
  assert.deepEqual(cases.map((c, i) => shown['B' + (i + 1)]), cases.map(c => c[2]));
  assert.equal((await x.cell('B' + cases.length)).style.color, 'rgb(255, 0, 0)', '[赤] の負の数は赤');
});

test('打った日付・時刻・通貨・分数・指数には、Excelが付けるのと同じ表示形式が付く', async t => {
  const x = await env.open(t, blankBook({sheet: {rows: 20, cols: 4, colWidths: [60, 150, 150]}}));
  const typed = [['2026/1/5', 'yyyy/m/d', '2026/1/5'], ['1/5', 'm"月"d"日"', '1月5日'], ['2026年1月5日', 'yyyy"年"m"月"d"日"', '2026年1月5日'], ['1:30', 'h:mm', '1:30'],
    ['13:45:10', 'h:mm:ss', '13:45:10'], ['2026/1/5 13:30', 'yyyy/m/d h:mm', '2026/1/5 13:30'], ['12:00 PM', 'h:mm AM/PM', '12:00 PM'], ['25:00', '[h]:mm:ss', '25:00:00'],
    ['¥-1,000', '¥#,##0;[赤]¥-#,##0', '¥-1,000'], ['1 1/2', '# ?/?', '1 1/2'], ['1e3', '0.00E+00', '1.00E+03'], ['R8/1/5', '[$-411]ge.m.d', 'R8.1.5'], ['12.5%', '0.00%', '12.50%'],
    ['1:60', 'General', '0.083333333']];
  for (const [i, [text]] of typed.entries()) await x.enter('B' + (i + 1), text);
  const cells = await x.cells(), shown = await shownTexts(x, typed.map((_, i) => 'B' + (i + 1)));
  assert.deepEqual(typed.map((_, i) => [cells['B' + (i + 1)].t, cells['B' + (i + 1)].s?.numFmt ?? 'General', shown['B' + (i + 1)]]), typed.map(([, fmt, text]) => ['n', fmt, text]));
  assert.equal((await x.cell('B9')).style.color, 'rgb(255, 0, 0)', '¥-1,000 は赤');
});

test('循環参照を作ると、ステータスバーがそのセルを知らせ（結果は 0）、直すと消える', async t => {
  const x = await env.open(t, blankBook());
  assert.equal(await x.evaluate(() => document.getElementById('circular').hidden), true, '初めは何も出さない');
  await x.enter('A1', '=B1+1');
  await x.enter('B1', '=A1*2');
  assert.equal(await x.textOf('#circular'), '循環参照があります（セル A1、B1）。計算結果は 0 になります。');
  assert.equal(await x.evaluate(() => document.getElementById('circular').hidden), false);
  assert.deepEqual([await x.text('A1'), await x.text('B1')], ['0', '0'], 'Excelと同じく 0');
  await x.enter('B1', '5');
  assert.equal(await x.evaluate(() => document.getElementById('circular').hidden), true, '循環がなくなれば消える');
  assert.equal(await x.text('A1'), '6');
});

test('F9 で計算し直すと、RAND の値が変わる', async t => {
  const x = await env.open(t, blankBook({sheet: {colWidths: [150]}}));
  await x.enter('A1', '=RAND()');
  await x.enter('A2', '=RANDBETWEEN(2.5,2.6)');
  const before = await x.text('A1');
  assert.match(before, /^0\.\d+$/);
  await x.clickCell('C3');
  assert.equal(await x.text('A1'), before, 'セルを選ぶだけでは計算し直さない');
  await x.press('F9');
  const after = await x.text('A1');
  assert.match(after, /^0\.\d+$/);
  assert.notEqual(after, before, '新しい乱数');
  assert.equal(await x.text('A2'), '3', 'RANDBETWEEN は両端を整数に切り上げる（Excelで測った値）');
  assert.equal(await x.nameBox(), 'C3', 'F9 は選択を変えない');
});

// The HTML Excel writes for cells whose formats the page has not, without x:num (as Excel's "Web page" HTML): the values
// are those Excel held (Value2).
const EXCEL_HTML = `<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel" xmlns="http://www.w3.org/TR/REC-html40">
<head><meta http-equiv=Content-Type content="text/html; charset=utf-8"><meta name=ProgId content=Excel.Sheet>
<style><!--td {padding-top:1px; color:black; font-size:11.0pt; font-family:游ゴシック, monospace; white-space:nowrap;}
.xl65 {mso-number-format:"\\0022¥\\0022\\#\\,\\#\\#0\\.00\\;\\[Red\\]\\0022¥\\0022\\\\-\\#\\,\\#\\#0\\.00";}
.xl66 {mso-number-format:"0\\0022日\\0022";}
.xl67 {mso-number-format:"Long Date";}
.xl68 {mso-number-format:"Short Time";}
.xl69 {mso-number-format:"0\\.0%";}
--></style></head><body>
<table border=0 cellpadding=0 cellspacing=0>
<!--StartFragment-->
<tr><td class=xl65>¥1,200.00</td><td class=xl66>350日</td><td class=xl67>2026年1月15日</td><td class=xl68>9:30</td><td class=xl69>12.5%</td></tr>
<tr><td class=xl65>¥-3,400.00</td><td class=xl66>15日</td><td class=xl67>2026年12月31日</td><td class=xl68>13:45</td><td class=xl69>50.0%</td></tr>
<!--EndFragment-->
</table></body></html>`;

test('Excelから貼り付けた、HTMLにない表示形式のセルも数値になり、SUM で足せる', async t => {
  const x = await env.open(t, blankBook({sheet: {colWidths: [120, 120, 150, 120, 120]}}));
  await x.clickCell('A1');
  await x.paste({html: EXCEL_HTML, text: '¥1,200.00\t350日\t2026年1月15日\t9:30\t12.5%\r\n¥-3,400.00\t15日\t2026年12月31日\t13:45\t50.0%'});
  const cells = await x.cells();
  assert.deepEqual(['A1', 'A2', 'B1', 'B2', 'C1', 'C2', 'D1', 'E1'].map(a => [cells[a].t, cells[a].v]),
    [['n', 1200], ['n', -3400], ['n', 350], ['n', 15], ['n', 46037], ['n', 46387], ['n', 0.3958333333333333], ['n', 0.125]]);
  assert.deepEqual(['A1', 'B1', 'C1', 'D1', 'E1'].map(a => cells[a].s?.numFmt), ['¥#,##0.00;[赤]¥-#,##0.00', '0', 'yyyy"年"m"月"d"日"', 'h:mm', '0.0%'], '形式は同じものか、近いもの');
  await x.enter('A4', '=SUM(A1:A2)');
  await x.enter('B4', '=SUM(B1:B2)');
  assert.deepEqual([await x.text('A4'), await x.text('B4')], ['¥-2,200.00', '365'], 'Excelの SUM と同じ値（-2200、365）。¥ のセルの合計には、Excelと同じく ¥ の表示形式が付く');
});
