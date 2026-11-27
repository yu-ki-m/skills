// 罫線と結合を、Excel（デスクトップ版 16.0 で測った動き）と同じにする：結合セルの外枠の線、隣のセルと共有する辺の線、
// 「セルを結合して中央揃え」、結合の解除。リボンの一覧は、人と同じく一覧を開いて矢印キーと Enter で選ぶ。
import assert from 'node:assert/strict';
import {createRequire} from 'node:module';
import {join} from 'node:path';
import {test} from 'node:test';
import {rgb, useBrowser} from './lib/app.mjs';
import {blankBook, SKILL_ROOT} from './lib/workbook.mjs';
import {readXlsx} from './lib/xlsx.mjs';
import {choose} from './lib/ribbon.mjs';

const env = useBrowser();
const {toXlsx} = createRequire(import.meta.url)(join(SKILL_ROOT, 'scripts', 'xlsx.cjs'));
const pause = ms => new Promise(r => setTimeout(r, ms));
const RED = '2px solid ' + rgb('#ff0000');

const sides = s => ['borderTop', 'borderRight', 'borderBottom', 'borderLeft'].map(k => s?.[k] ?? 'none');
const drawn = (x, addr) => x.cell(addr).then(c => c.style);
/** The line drawn on each edge of the cell (or merged cell) at addr: a top or left line is drawn by the cell above or left of it. */
const edgesOf = (x, addr) => x.evaluate(a => {
  const C = window.ExcelHTMLCore, [r, c] = C.coord(a);
  const at = (rr, cc) => [...document.querySelectorAll('#grid td')].find(td => rr >= +td.dataset.r && rr < +td.dataset.r + td.rowSpan && cc >= +td.dataset.c && cc < +td.dataset.c + td.colSpan) ?? null;
  const td = at(r, c), line = (el, side) => { const s = getComputedStyle(el); return s['border' + side + 'Width'] + ' ' + s['border' + side + 'Style'] + ' ' + s['border' + side + 'Color']; };
  const up = r > 0 ? at(+td.dataset.r - 1, c) : null, left = c > 0 ? at(r, +td.dataset.c - 1) : null, none = side => parseFloat(getComputedStyle(td)['border' + side + 'Width']) === 0;
  return {top: up && none('Top') ? line(up, 'Bottom') : line(td, 'Top'), right: line(td, 'Right'), bottom: line(td, 'Bottom'), left: left && none('Left') ? line(left, 'Right') : line(td, 'Left')};
}, addr);

test('結合セルに引いた外枠と下罫線は、Excelと同じく外枠の辺のセルに入り、画面・Excelへのコピー・xlsx のどれでも4辺に出る', async t => {
  const x = await env.open(t, blankBook({sheet: {cells: {B2: {t: 's', v: '結合1'}, B6: {t: 's', v: '結合2'}}, merges: [{r1: 1, c1: 1, r2: 2, c2: 2}, {r1: 5, c1: 1, r2: 6, c2: 2}]}}));
  await choose(x, 'border-line', '2px solid');
  await x.palette('#border-color', '赤');
  await x.clickCell('B2');                   // the merged B2:C3
  await choose(x, 'border', 'outer');
  await x.clickCell('B6');                   // the merged B6:C7
  await choose(x, 'border', 'bottom');
  await x.clickCell('F12');
  const cells = (await x.state()).sheet().cells, L = '2px solid #ff0000';
  assert.deepEqual(sides(cells.B2.s), [L, 'none', 'none', L], '左上のセルは上と左（Excelと同じ持ち方）');
  assert.deepEqual(sides(cells.C3.s), ['none', L, L, 'none'], '右下のセルは右と下');
  assert.deepEqual([sides(cells.B7.s)[2], sides(cells.C7.s)[2]], [L, L], '下罫線は結合セルの下の辺のセルに入る');
  const b2 = await edgesOf(x, 'B2'), b6 = await edgesOf(x, 'B6');
  assert.deepEqual([b2.top, b2.right, b2.bottom, b2.left], [RED, RED, RED, RED], '結合セルの右と下の線も描く');
  assert.equal(b6.bottom, RED, '下罫線も描く');
  await x.select('B2:C3');
  const td = /<td[^>]*colspan="2"[^>]*>/.exec((await x.copy()).html)?.[0] ?? '';
  for (const side of ['top', 'right', 'bottom', 'left']) assert.match(td, new RegExp('border-' + side + ':1\\.0pt solid #FF0000'), 'Excelへ貼る結合セルの ' + side);
  const xs = readXlsx(toXlsx((await x.state()).book).bytes).sheets[0];
  const edges = a => Object.fromEntries(Object.entries(xs.cells[a]?.style.borders ?? {}).filter(([, v]) => v !== 'none').map(([k, v]) => [k, v.style]));
  assert.deepEqual([edges('B2'), edges('C2'), edges('B3'), edges('C3')], [{top: 'medium', left: 'medium'}, {top: 'medium', right: 'medium'}, {bottom: 'medium', left: 'medium'}, {right: 'medium', bottom: 'medium'}], 'xlsx の外枠');
  assert.deepEqual([edges('B7'), edges('C7')], [{bottom: 'medium'}, {bottom: 'medium'}], 'xlsx の下罫線');
});

test('結合セルの罫線を左上のセルにまとめて書いたブック（SKILL.md の書き方）も、これまでどおり4辺を描き、コピーする', async t => {
  const L = '2px solid #ff0000';
  const x = await env.open(t, blankBook({sheet: {cells: {B2: {t: 's', v: '見出し', s: {borderTop: L, borderRight: L, borderBottom: L, borderLeft: L}}}, merges: [{r1: 1, c1: 1, r2: 2, c2: 3}]}}));
  const b2 = await edgesOf(x, 'B2');
  assert.deepEqual([b2.top, b2.right, b2.bottom, b2.left], [RED, RED, RED, RED]);
  await x.select('B2:D3');
  assert.match(/<td[^>]*colspan="3"[^>]*>/.exec((await x.copy()).html)?.[0] ?? '', /border-right:1\.0pt solid #FF0000;border-bottom:1\.0pt solid #FF0000/);
  // 下罫線 with another line on that merged cell: the edge cells take it, and it is what is drawn.
  await choose(x, 'border-line', '1px dotted');
  await x.palette('#border-color', '黒、テキスト 1');
  await choose(x, 'border', 'bottom');
  assert.equal((await edgesOf(x, 'B2')).bottom, '1px dotted ' + rgb('#000000'), '新しく引いた下の線になる');
  assert.equal((await edgesOf(x, 'B2')).right, RED, 'ほかの辺はそのまま');
  // 罫線なし takes away every line of the merged cell, those held by the top-left cell too.
  await choose(x, 'border', 'none');
  const after = await edgesOf(x, 'B2');
  assert.deepEqual([after.top, after.right, after.bottom, after.left].map(v => v.split(' ')[0]), ['1px', '1px', '1px', '1px'], '補助の枠線だけになる');
  assert.ok(Object.values(after).every(v => !v.includes(rgb('#ff0000')) && !v.includes('dotted')), JSON.stringify(after));
});

test('罫線は隣のセルと辺を共有する：罫線なしは上のセルの下の線も消し、新しい格子は上のセルの下の線を置き換える（Excelで実測）', async t => {
  const L = '2px solid #ff0000';
  const x = await env.open(t, blankBook({sheet: {cells: {A10: {t: 's', v: '上', s: {borderBottom: L}}, C10: {t: 's', v: '上', s: {borderBottom: L}}, F10: {t: 's', v: '上'}}}}));
  await x.clickCell('A11');
  await choose(x, 'border', 'none');
  await choose(x, 'border-line', '1px dotted');
  await x.palette('#border-color', '黒、テキスト 1');
  await x.select('C11:D12');
  await choose(x, 'border', 'all');
  await x.select('F11:F12');
  await choose(x, 'border', 'all');
  await x.clickCell('H20');
  const cells = (await x.state()).sheet().cells;
  assert.equal(cells.A10.s?.borderBottom ?? 'none', 'none', '罫線なしの A11 の上の辺は、A10 の下の辺でもある');
  assert.equal(cells.C10.s?.borderBottom, '1px dotted #000000', 'C10 の下の線が、C11:D12 の格子の点線になる');
  assert.equal(cells.F10.s, undefined, '線のない上のセルには何も書かない');
  assert.notEqual((await edgesOf(x, 'A10')).bottom, RED, '画面でも A10 の下の赤い線が消える');
  assert.match((await edgesOf(x, 'C10')).bottom, /dotted/, '画面でも C10 の下は点線');
});

test('結合した範囲を含む範囲の「セルを結合して中央揃え」は、全体を1つに結合して中央に揃え、結合したセルでもう一度押すと解除する', async t => {
  const x = await env.open(t, blankBook({sheet: {cells: {D1: {t: 's', v: 'd'}}, merges: [{r1: 0, c1: 3, r2: 0, c2: 4}]}}));
  await x.select('C1:E2');
  await x.action('merge');
  assert.equal(await x.dialog(), null, '値が1つだけなので聞かない');
  let s = (await x.state()).sheet();
  assert.deepEqual(s.merges, [{r1: 0, c1: 2, r2: 1, c2: 4}], 'Excelと同じく C1:E2 全体を結合する');
  assert.equal(s.cells.C1.v, 'd', 'ただ1つの値 d が残る');
  assert.equal(s.cells.C1.s?.align, 'center', '中央揃え');
  assert.equal((await x.cell('C1')).style.textAlign, 'center');
  assert.equal(await x.evaluate(() => document.querySelector('#ribbon-home [data-action="merge"]').getAttribute('aria-pressed')), 'true', '結合したセルではボタンが押された状態');
  await x.action('merge');
  s = (await x.state()).sheet();
  assert.deepEqual(s.merges, [], '結合したセルで押すと解除する');
  assert.equal(await x.evaluate(() => document.querySelector('#ribbon-home [data-action="merge"]').getAttribute('aria-pressed')), 'false');
});

test('左上以外の1つのセルだけに値がある範囲は、聞かずに結合してその値を残し、値が2つ以上なら聞いてから行の順で最初の値を残す（Excelで実測）', async t => {
  const x = await env.open(t, blankBook({sheet: {cells: {B1: {t: 's', v: 'x', s: {bold: true}}, B4: {t: 's', v: 'q'}, A5: {t: 'n', v: 5}}}}));
  await x.select('A1:B2');
  await x.action('merge');
  assert.equal(await x.dialog(), null);
  assert.equal(await x.text('A1'), 'x', 'B1 の値が結合したセルに出る');
  let cells = (await x.cells());
  assert.equal(cells.A1.s?.bold, true, '値を残したセル（B1）の書式になる');
  await x.select('A4:B5');
  await x.action('merge');
  const d = await x.dialog();
  assert.match(d?.body ?? '', /左上の端にある値だけが残り/);
  await x.answer('cancel');
  assert.equal((await x.state()).sheet().merges.length, 1, 'キャンセルなら結合しない');
  await x.action('merge');
  await x.answer('ok');
  cells = await x.cells();
  assert.deepEqual([cells.A4.v, cells.B4?.v ?? '', cells.A5?.v ?? ''], ['q', '', ''], '行の順で最初の値（B4 の q）だけが残る');
});

test('結合すると、外枠の辺は、辺のすべてのセルに同じ線があるときだけ残り、内側の線は消える。解除すると各セルが自分の辺の線と書式を持つ（Excelで実測）', async t => {
  const L = '1px solid #000000';
  const grid = {borderTop: L, borderRight: L, borderBottom: L, borderLeft: L};
  const x = await env.open(t, blankBook({sheet: {cells: {
    B2: {t: 's', v: '格子', s: {...grid, fill: '#ffff00'}}, C2: {t: 's', v: '', s: grid}, B3: {t: 's', v: '', s: grid}, C3: {t: 's', v: '', s: grid},
    F2: {t: 's', v: '左上だけ', s: grid},
  }}}));
  await x.select('B2:C3');
  await x.action('merge');
  let cells = await x.cells();
  assert.deepEqual([sides(cells.B2.s), sides(cells.C3.s)], [[L, 'none', 'none', L], ['none', L, L, 'none']], '格子は外枠だけになる');
  const b2 = await edgesOf(x, 'B2');
  assert.ok(Object.values(b2).every(v => v === '1px solid ' + rgb('#000000')), '外枠を描く ' + JSON.stringify(b2));
  await x.select('F2:G3');
  await x.action('merge');
  cells = await x.cells();
  assert.deepEqual(sides(cells.F2.s), ['none', 'none', 'none', 'none'], '左上のセルだけの線は、辺の一部なので消える');
  // Taking the merge away: each cell keeps its sides of the outline and the merged cell's fill.
  await x.clickCell('B2');
  await x.action('merge');
  cells = await x.cells();
  assert.deepEqual([sides(cells.B2.s), sides(cells.C2.s), sides(cells.B3.s), sides(cells.C3.s)],
    [[L, 'none', 'none', L], [L, L, 'none', 'none'], ['none', 'none', L, L], ['none', L, L, 'none']]);
  assert.deepEqual(['B2', 'C2', 'B3', 'C3'].map(a => cells[a].s.fill), ['#ffff00', '#ffff00', '#ffff00', '#ffff00'], '塗りつぶしは全部のセルに残る');
  assert.equal(cells.B2.s.align, 'center', '中央揃えは残る');
});
