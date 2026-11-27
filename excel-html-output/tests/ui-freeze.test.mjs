// 枠の固定を、Excel（デスクトップ版 16.0 で測った動き）と同じにする：スクロールした位置からの固定、アクティブセルが表示の上に
// あるとき、何も固定できないとき、結合セルをまたぐ固定、固定の境目の線、行の挿入、xlsx への書き出しと読み込み。
import assert from 'node:assert/strict';
import {createRequire} from 'node:module';
import {join} from 'node:path';
import {test} from 'node:test';
import {useBrowser} from './lib/app.mjs';
import {blankBook, SKILL_ROOT} from './lib/workbook.mjs';
import {kid, readXlsx} from './lib/xlsx.mjs';

const env = useBrowser();
const require = createRequire(import.meta.url);
const {toXlsx} = require(join(SKILL_ROOT, 'scripts', 'xlsx.cjs'));
const {fromXlsx} = require(join(SKILL_ROOT, 'scripts', 'read_xlsx.cjs'));
const pause = ms => new Promise(r => setTimeout(r, ms));
const cells = {};
for (let r = 1; r <= 120; r++) for (const c of 'ABCDEFGHIJ') cells[c + r] = {t: 's', v: c + r};
const big = blankBook({sheet: {rows: 120, cols: 26, cells}});

/** Turns the mouse wheel over the sheet (deltaY > 0 scrolls down), as a person scrolls. */
async function wheel(x, deltaY, deltaX = 0) {
  const at = await x.evaluate(() => { const r = document.getElementById('viewport').getBoundingClientRect(); return {x: r.left + r.width / 2, y: r.top + r.height / 2}; });
  await x.page.send('Input.dispatchMouseEvent', {type: 'mouseMoved', x: at.x, y: at.y});
  await x.page.send('Input.dispatchMouseEvent', {type: 'mouseWheel', x: at.x, y: at.y, deltaX, deltaY});
  await pause(150);
  await x.frames();
}
/** The address of the cell drawn at the top left of the cells in view (under the headers). */
const topLeftSeen = x => x.evaluate(() => {
  const corner = document.querySelector('#grid thead th').getBoundingClientRect();
  return document.elementFromPoint(corner.right + 5, corner.bottom + 5)?.closest('td')?.id.replace(/^(cell|part)-/, '') ?? null;
});
const freezeAt = async (x, addr) => { await x.clickCell(addr); await x.action('freeze'); };
const freeze = async x => (await x.state()).sheet().freeze;

test('スクロールした位置で枠を固定すると、表示の一番上の行から選んだセルの上の行までを固定し、その上の行は固定のあいだ見えない（Excelで実測）', async t => {
  const x = await env.open(t, big);
  await wheel(x, 22 * 40);                                   // row 41 at the top
  assert.equal(await topLeftSeen(x), 'A41', '前提: 41行目が一番上に見えている');
  await freezeAt(x, 'B43');                                  // the third row in view
  assert.deepEqual(await freeze(x), {rows: 42, cols: 1, topRow: 40}, '41〜42行目と A列を固定する（Excel: SplitRow 2、SplitColumn 1）');
  assert.equal(await topLeftSeen(x), 'A41', '固定した部分は41行目から');
  await wheel(x, 22 * 20);
  assert.equal(await topLeftSeen(x), 'A41', 'スクロールしても41行目は上に残る');
  await wheel(x, -22 * 80);
  assert.equal(await topLeftSeen(x), 'A41', '上へスクロールしても、41行目より上は出てこない（Excelの上の枠と同じ）');
  await x.select('A100');
  const seen = await x.evaluate(() => { const r = document.getElementById('cell-A100').getBoundingClientRect(), v = document.getElementById('viewport').getBoundingClientRect(); return r.top >= v.top && r.bottom <= v.bottom; });
  assert.equal(seen, true, '固定していない部分は動くので、100行目も表示できる');
  // Unfreezing shows the sheet from the first row that was frozen, and the rows above come back.
  await x.action('unfreeze');
  assert.equal(await topLeftSeen(x), 'A41');
  await wheel(x, -22 * 80);
  assert.equal(await topLeftSeen(x), 'A1', '解除すると上の行へ戻れる');
});

test('アクティブセルが表示より上にあると1行目から固定し、表示の一番上の行のセルなら列だけを固定する（Excelで実測）', async t => {
  const x = await env.open(t, big);
  await x.clickCell('A3');
  await wheel(x, 22 * 9);                                    // row 10 at the top, A3 out of view above
  await x.action('freeze');
  assert.deepEqual(await freeze(x), {rows: 2, cols: 0}, 'Excel: SplitRow 2、SplitColumn 0（1〜2行目を固定）');
  await x.action('unfreeze');
  await x.clickCell('A1');
  await wheel(x, 22 * 9);
  assert.equal(await topLeftSeen(x), 'A10');
  await freezeAt(x, 'C10');
  assert.deepEqual(await freeze(x), {rows: 0, cols: 2}, 'Excel: SplitRow 0、SplitColumn 2');
});

test('上にも左にも固定する行・列がないセルでは、何も固定せず、選ぶセルをステータスバーで知らせる', async t => {
  const x = await env.open(t, big);
  await freezeAt(x, 'A1');
  assert.equal((await freeze(x)) ?? null, null, '何も固定しない（Excelは画面の中ほどで固定するが、ブラウザーの画面の中ほどは表の区切りではない）');
  assert.match(await x.status(), /固定する行も列もありません/);
  assert.equal(await x.dialog(), null);
});

test('結合セルをまたぐ位置でも枠を固定でき、結合セルは固定した側と流れる側に分かれて描かれる（Excelと同じ）', async t => {
  const book = blankBook({sheet: {rows: 60, cells: {A3: {t: 's', v: '区分', s: {fill: '#ffff00'}}, A30: {t: 's', v: '下'}}, merges: [{r1: 2, c1: 0, r2: 4, c2: 0}, {r1: 0, c1: 0, r2: 0, c2: 5}]}});
  const x = await env.open(t, book);
  await freezeAt(x, 'B4');
  assert.equal(await x.dialog(), null, '理由を知らせて止めない');
  assert.deepEqual(await freeze(x), {rows: 3, cols: 1}, 'Excel: SplitRow 3、SplitColumn 1（A3:A5 の結合をまたぐ）');
  const parts = await x.evaluate(() => [...document.querySelectorAll('#grid td')].filter(td => td.id === 'cell-A3' || td.id === 'part-A4' || td.id === 'cell-A1' || td.id === 'part-B1').map(td => td.id + ' ' + td.rowSpan + 'x' + td.colSpan + ' ' + td.style.position));
  assert.deepEqual(parts, ['cell-A1 1x1 sticky', 'part-B1 1x5 sticky', 'cell-A3 1x1 sticky', 'part-A4 2x1 sticky'], '固定した行・列ごとに分けて描く');
  const before = await x.evaluate(() => ['cell-A3', 'part-A4'].map(id => document.getElementById(id).getBoundingClientRect().top));
  await wheel(x, 22 * 2);
  const after = await x.evaluate(() => ['cell-A3', 'part-A4'].map(id => document.getElementById(id).getBoundingClientRect().top));
  assert.equal(after[0], before[0], '固定した行にある部分は動かない');
  assert.equal(Math.round(after[1]), Math.round(before[1] - 44), '固定していない行にある部分はスクロールとともに動く');
  await wheel(x, -22 * 2);
  await x.click('#part-A4');
  assert.equal(await x.selection(), 'A3:A5', '分かれた部分を押しても結合セル全体が選ばれる');
  assert.equal(await x.activeCell(), 'A3');
  const tinted = await x.evaluate(() => document.getElementById('part-A4').classList.contains('active-cell'));
  assert.equal(tinted, true, '分かれた部分も選んだセルとして描く');
  // The merged title over A1:F1 is split at the column line too, and keeps its text across it.
  assert.equal(await x.text('A1'), '', '結合した題名の値は空でも描ける');
});

test('固定した行と列の境目には、Excelと同じく濃い線を引く（枠線を消しても見える）', async t => {
  const x = await env.open(t, big);
  await freezeAt(x, 'C4');
  const edge = () => x.evaluate(() => { const cs = id => getComputedStyle(document.getElementById(id)); return {under: cs('cell-D3').borderBottomColor, right: cs('cell-B6').borderRightColor, plain: cs('cell-D5').borderBottomColor}; });
  let e = await edge();
  assert.equal(e.under, 'rgb(140, 140, 140)', '固定した3行目の下');
  assert.equal(e.right, 'rgb(140, 140, 140)', '固定したB列の右');
  assert.notEqual(e.plain, e.under, 'ほかの枠線は薄いまま');
  await x.action('gridlines');
  e = await edge();
  assert.deepEqual([e.under, e.right, e.plain], ['rgb(140, 140, 140)', 'rgb(140, 140, 140)', 'rgba(0, 0, 0, 0)'], '枠線を消しても固定の線は残る');
});

test('スクロールして固定した表に行を挿入すると、固定の始まりもずれ、xlsx にはExcelと同じ書き方で書き、読み戻せる', async t => {
  const x = await env.open(t, big);
  await wheel(x, 22 * 40);
  await freezeAt(x, 'C43');
  assert.deepEqual(await freeze(x), {rows: 42, cols: 2, topRow: 40});
  await x.select('5:5');                                    // row 5, out of view above the frozen part
  await x.action('insert-row');
  const book = (await x.state()).book;
  assert.deepEqual(book.sheets[0].freeze, {rows: 43, cols: 2, topRow: 41}, '上に1行入ると、固定した部分も1行下へ');
  const xs = readXlsx(toXlsx(book).bytes).sheets[0];
  assert.deepEqual(xs.view.pane, {xSplit: 2, ySplit: 2, topLeftCell: 'C44', activePane: 'bottomRight', state: 'frozen'}, 'xSplit・ySplit は固定した列と行の数');
  assert.equal(kid(kid(xs.root, 'sheetViews'), 'sheetView').attrs.topLeftCell, 'A42', 'シートの表示の左上は固定した部分の始まり');
  assert.deepEqual(fromXlsx(toXlsx(book).bytes).workbook.sheets[0].freeze, {rows: 43, cols: 2, topRow: 41}, '読み込むと同じ固定になる');
});
