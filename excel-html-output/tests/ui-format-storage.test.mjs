// 書式の持ち方：書式を付けたセルは、シートの既定と違う項目だけを持つ。行・列・シート全体の書式を既定に戻すと、セルは残らない。
// 最終セル（Ctrl+End）は、既定の書式しか持たないセルを数えない。
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {useBrowser} from './lib/app.mjs';
import {blankBook} from './lib/workbook.mjs';

const env = useBrowser();
const cellsOf = async x => (await x.state()).sheet().cells;

test('書式を付けたセルは既定と違う項目だけを持ち、列全体やシート全体の書式を既定に戻すとセルは残らない', async t => {
  const x = await env.open(t, blankBook({sheet: {rows: 200, cols: 30, cells: {A1: {t: 's', v: '値'}, C3: {t: 'n', v: 5}}}}));
  await x.clickCell('A1');
  await x.press('Control+b');
  assert.deepEqual((await cellsOf(x)).A1, {t: 's', v: '値', s: {bold: true}}, '太字だけを持つ');
  await x.press('Control+b');
  assert.deepEqual((await cellsOf(x)).A1, {t: 's', v: '値'}, '既定に戻すと書式を持たない');
  await x.click('#grid thead th[data-col="2"]');                  // column C
  await x.palette('#fill-color-menu', '黄');
  let cells = await cellsOf(x);
  assert.equal(Object.keys(cells).filter(a => /^C\d+$/.test(a)).length, 200, '前提: 列全体を塗るとC列のセルに書く');
  await x.palette('#fill-color-menu', '塗りつぶしなし');
  cells = await cellsOf(x);
  assert.deepEqual(Object.keys(cells).sort(), ['A1', 'C3'], '塗りを外すと、値のないC列のセルは残らない');
  assert.deepEqual(cells.C3, {t: 'n', v: 5});
  await x.click('#grid th.corner');
  await x.click('[data-style="italic"]');
  await x.click('[data-style="italic"]');
  assert.deepEqual(Object.keys(await cellsOf(x)).sort(), ['A1', 'C3'], 'シート全体の斜体を付けて外しても、セルは増えない');
  await x.clickCell('B2');
  await x.press('Control+End');
  assert.equal(await x.activeCell(), 'C3', 'Ctrl+End は値のある最後のセル');
});

test('Ctrl+End は、既定と同じ書式しか持たないセル（前の版の書き出しなど）を数えない', async t => {
  const x = await env.open(t, blankBook({sheet: {rows: 120, cols: 30, cells: {B4: {t: 's', v: '最後の値'}, Z100: {t: 's', v: '', s: {bold: false, fill: 'none'}}, D2: {t: 's', v: '', s: {}}}}}));
  await x.clickCell('A1');
  await x.press('Control+End');
  assert.equal(await x.activeCell(), 'B4');
  await x.clickCell('E9');
  await x.press('Control+b');
  await x.clickCell('A1');
  await x.press('Control+End');
  assert.equal(await x.activeCell(), 'E9', '自分の書式（太字）を持つ空のセルは数える（Excelと同じ）');
});
