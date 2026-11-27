// フィルハンドル（オートフィル）・Ctrl+D・Ctrl+R：Excelの xlFillDefault と同じ連続データ（数値の傾向、日付、数字を含む文字、
// 組み込みのリスト、混ざった並び）、Ctrl を押して離したときの切り替え、結合セルの繰り返し、ダブルクリック、内側へ戻したときの
// クリア。期待値は、デスクトップ版 Excel 16 の Range.AutoFill / FillDown で実測した値（クリップボードは使っていない）。
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {useBrowser} from './lib/app.mjs';
import {blankBook} from './lib/workbook.mjs';

const env = useBrowser();
const date = v => ({t: 'n', v, s: {numFmt: 'yyyy/mm/dd'}});
const book = blankBook({sheet: {rows: 40, cols: 26, cells: {K1: date(46023), L5: date(46023)}}});

/** Drags the fill handle of the selection to the middle of cell to (Ctrl held down throughout when ctrl). */
async function dragFill(x, to, {ctrl = false} = {}) {
  await x.page.drag(await x.point('#fill-handle', {hitCheck: false}), await x.point(await x.cellSelector(to)), {modifiers: ctrl ? 2 : 0});
}
/** Types seeds into col from row 1, selects them and drags the fill handle down to row `to`; returns the values of rows 1..to. */
async function fillDown(x, col, seeds, to) {
  for (const [i, v] of seeds.entries()) await x.enter(col + (i + 1), v);
  await x.select(col + '1:' + col + seeds.length);
  await dragFill(x, col + to);
  const cells = await x.cells();
  return Array.from({length: to}, (_, i) => cells[col + (i + 1)]?.v ?? '');
}

test('数値・数字を含む文字・組み込みのリスト・混ざった並びを、Excelと同じ連続データで埋める（実測）', async t => {
  const x = await env.open(t, book);
  const cases = [
    [['1'], [1, 1, 1, 1, 1]],
    [['1', '3'], [1, 3, 5, 7, 9]],
    [['1', '2', '4'], [1, 2, 4, 5.33333333333333, 6.83333333333333]],
    [['項目1'], ['項目1', '項目2', '項目3', '項目4', '項目5']],
    [['項目01'], ['項目01', '項目02', '項目03', '項目04', '項目05']],
    [['第1期'], ['第1期', '第2期', '第3期', '第4期', '第5期']],
    [['1月'], ['1月', '2月', '3月', '4月', '5月']],
    [['月'], ['月', '火', '水', '木', '金']],
    [['月曜日'], ['月曜日', '火曜日', '水曜日', '木曜日', '金曜日']],
    [['Jan'], ['Jan', 'Feb', 'Mar', 'Apr', 'May']],
    [['第1四半期'], ['第1四半期', '第2四半期', '第3四半期', '第4四半期', '第1四半期']],
    [['項目1', '項目3'], ['項目1', '項目3', '項目5', '項目7', '項目9']],
    [['abc'], ['abc', 'abc', 'abc', 'abc', 'abc']],
    [['1', 'abc'], [1, 'abc', 2, 'abc', 3]],
    [['1st'], ['1st', '2nd', '3rd', '4th', '5th']],
  ];
  for (const [i, [seeds, want]] of cases.entries()) {
    const col = String.fromCharCode(65 + i);
    assert.deepEqual(await fillDown(x, col, seeds, 5), want, seeds.join(','));
  }
});

test('日付は日ごと（左や上へは前の日）、横へも、上へも続き、Ctrl を押して離すと数値1つは連続データ、連続データはコピーになる', async t => {
  const x = await env.open(t, book);
  await x.clickCell('K1');
  await dragFill(x, 'K4');
  assert.deepEqual([await x.text('K2'), await x.text('K4')], ['2026/01/02', '2026/01/04']);
  await x.clickCell('L5');
  await dragFill(x, 'I5');
  const c = await x.cells();
  assert.deepEqual([c.I5.v, c.J5.v, c.K5.v], [46020, 46021, 46022], '左へは前の日（実測）');
  await x.enter('C10', '5');
  await x.clickCell('C10');
  await dragFill(x, 'C13', {ctrl: true});
  await x.enter('D10', '1'); await x.enter('D11', '2');
  await x.select('D10:D11');
  await dragFill(x, 'D14', {ctrl: true});
  await x.enter('E20', '1'); await x.enter('F20', '2');
  await x.select('E20:F20');
  await dragFill(x, 'I20');
  await x.enter('E30', '項目1');
  await x.clickCell('E30');
  await dragFill(x, 'E27');
  await x.enter('G30', '月');
  await x.clickCell('G30');
  await dragFill(x, 'G27');
  const v = a => cells[a]?.v;
  const cells = await x.cells();
  assert.deepEqual(['C11', 'C12', 'C13'].map(v), [6, 7, 8], 'Ctrl: 数値1つは連続データ');
  assert.deepEqual(['D12', 'D13', 'D14'].map(v), [1, 2, 1], 'Ctrl: 連続データになる2つの数値はコピー');
  assert.deepEqual(['G20', 'H20', 'I20'].map(v), [3, 4, 5], '右へ');
  assert.deepEqual(['E27', 'E28', 'E29'].map(v), ['項目2', '項目1', '項目0'], '上へ: 数字は 0 の先で増える（実測）');
  assert.deepEqual(['G27', 'G28', 'G29'].map(v), ['金', '土', '日'], '上へ: リストは前へ回る');
});

test('2列以上は列ごとに続き、結合セルは結合を繰り返して埋める（実測）', async t => {
  const x = await env.open(t, blankBook({sheet: {rows: 40, cols: 12, merges: [{r1: 0, c1: 4, r2: 0, c2: 5}], cells: {E1: {t: 'n', v: 5}}}}));
  await x.enter('A1', '1'); await x.enter('A2', '3'); await x.enter('B1', '項目1'); await x.enter('B2', 'x');
  await x.select('A1:B2');
  await dragFill(x, 'B6');
  let c = await x.cells();
  assert.deepEqual(['A3', 'A4', 'B3', 'B4', 'B5'].map(a => c[a]?.v), [5, 7, '項目2', 'x', '項目3']);
  await x.clickCell('E1');
  await dragFill(x, 'E4');
  const st = await x.state(), s = st.sheet();
  c = s.cells;
  assert.deepEqual(['E2', 'E3', 'E4'].map(a => c[a]?.v), [6, 7, 8], '結合セルの数値1つは1ずつ増える（Excelで実測）');
  assert.deepEqual(s.merges.map(m => [m.r1, m.c1, m.r2, m.c2].join(',')).sort(), ['0,4,0,5', '1,4,1,5', '2,4,2,5', '3,4,3,5'], '結合も繰り返す');
  assert.equal(await x.dialog(), null);
});

test('フィルハンドルのダブルクリックは、隣の列にデータがあるところまで下へ埋める', async t => {
  const x = await env.open(t, blankBook({sheet: {rows: 40, cols: 12}}));
  for (let r = 1; r <= 6; r++) await x.enter('B' + r, String(r * 10));
  await x.enter('A1', '=B1*2');
  await x.clickCell('A1');
  await x.page.dblclick(await x.point('#fill-handle', {hitCheck: false}));
  const c = await x.cells();
  assert.deepEqual([c.A2?.f, c.A6?.f, c.A7], ['=B2*2', '=B6*2', undefined]);
  assert.equal(await x.text('A6'), '120');
  assert.equal(await x.selection(), 'A1:A6');
});

test('フィルハンドルを選択範囲の内側へ戻すと、外れたセルの値を消す（書式は残る）', async t => {
  const x = await env.open(t, blankBook({sheet: {rows: 40, cols: 12}}));
  for (let r = 1; r <= 5; r++) await x.enter('A' + r, 'v' + r);
  await x.clickCell('A5');
  await x.press('Control+b');
  await x.select('A1:A5');
  const from = await x.point('#fill-handle', {hitCheck: false}), to = await x.point('#cell-A3');
  await x.page.mouse.move(from.x, from.y);
  await x.page.mouse.down(from.x, from.y);
  for (let i = 1; i <= 6; i++) await x.page.mouse.move(from.x, from.y + (to.y - from.y) * i / 6, {buttons: 1});
  assert.equal(await x.evaluate(() => !document.getElementById('fill-shade').hidden), true, '消すセルを灰色で示す');
  await x.page.mouse.up(to.x, to.y);
  const c = await x.cells();
  assert.deepEqual([c.A3?.v, c.A4?.v ?? '', c.A5?.v, c.A5?.s?.bold], ['v3', '', '', true]);
  assert.equal(await x.selection(), 'A1:A3');
  assert.equal(await x.evaluate(() => document.getElementById('fill-shade').hidden), true);
});

test('1つのセルを選んだ Ctrl+D は上のセルを、Ctrl+R は左のセルを、値も書式もコピーする（実測）', async t => {
  const x = await env.open(t, blankBook({sheet: {rows: 40, cols: 12}}));
  await x.enter('C1', '7');
  await x.clickCell('C1');
  await x.press('Control+b');
  await x.clickCell('C2');
  await x.press('Control+d');
  await x.enter('E1', '8');
  await x.clickCell('F1');
  await x.press('Control+r');
  const c = await x.cells();
  assert.deepEqual([c.C2?.v, c.C2?.s?.bold, c.F1?.v], [7, true, 8]);
  assert.equal(await x.selection(), 'F1', '選択はそのまま');
  await x.enter('H1', '1'); await x.enter('H2', '2');
  await x.select('H1:H4');
  await x.press('Control+d');
  const d = await x.cells();
  assert.deepEqual(['H2', 'H3', 'H4'].map(a => d[a]?.v), [1, 1, 1], 'Ctrl+D は連続データにせず、上の行をコピーする（実測）');
});
