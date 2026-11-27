// Σ（オートSUM）：Excelと同じく、上の数値（すぐ上の空いたセルを越えて）、なければ左の数値を、入力中のセルの =SUM() に
// 範囲を指した状態で出し、Enter で入れる。範囲を選んでいれば、列ごとの合計を下（選んだ範囲の空いた最後の行）へ、
// 1行なら右へ、空いた最後の列には行ごとの合計をすぐに入れる。
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {useBrowser} from './lib/app.mjs';
import {blankBook} from './lib/workbook.mjs';

const env = useBrowser();
const n = v => ({t: 'n', v});
const book = blankBook({sheet: {rows: 30, cols: 12, cells: {
  B1: n(1), B2: n(2), B3: n(3),
  A6: n(1), B6: n(2), C6: n(3),
  E1: n(1), E2: n(2),
  G10: {t: 's', v: '金額'}, G11: n(100), G12: n(200),
  I1: n(1), I2: n(2), I3: n(3),
}}});

/** Runs Σ on the selection and returns what the cell editor shows, then enters it with Enter. */
async function autoSum(x, cell) {
  await x.clickCell(cell);
  await x.action('sum');
  const shown = {editing: await x.editing(), text: await x.value('cell-editor'), formulaBar: await x.formula(), pointed: await x.evaluate(() => !document.getElementById('point-frame').hidden)};
  await x.press('Enter');
  return shown;
}

test('1つのセルでは、上（すぐ上の空いたセルを越えて）か左の数値を指した =SUM() を入力中のセルに出し、Enter で入れる', async t => {
  const x = await env.open(t, book);
  assert.deepEqual(await autoSum(x, 'B4'), {editing: true, text: '=SUM(B1:B3)', formulaBar: '=SUM(B1:B3)', pointed: true}, '上の数値');
  assert.equal(await autoSum(x, 'D6').then(r => r.text), '=SUM(A6:C6)', '上になければ左の数値');
  assert.equal(await autoSum(x, 'E4').then(r => r.text), '=SUM(E1:E3)', 'すぐ上の空いたセルを越える');
  assert.equal(await autoSum(x, 'G13').then(r => r.text), '=SUM(G11:G12)', '見出しの文字の手前まで');
  const c = await x.cells();
  assert.deepEqual([c.B4.f, c.D6.f, c.E4.f, c.G13.f], ['=SUM(B1:B3)', '=SUM(A6:C6)', '=SUM(E1:E3)', '=SUM(G11:G12)']);
  assert.deepEqual([await x.text('B4'), await x.text('G13')], ['6', '300']);
});

test('Σ の後の矢印キーは指した範囲を動かし、Esc では何も入れない', async t => {
  const x = await env.open(t, book);
  await x.clickCell('B4');
  await x.action('sum');
  await x.press('Shift+ArrowUp');
  assert.equal(await x.value('cell-editor'), '=SUM(B1:B2)', 'Shift+↑ で範囲が1行縮む（Excelの参照の動き）');
  await x.press('Escape');
  assert.equal((await x.cells()).B4, undefined);
});

test('範囲を選んでいれば、列ごとの合計を下の行へ、1行なら右へ、空いた最後の行と列には合計をすぐに入れる', async t => {
  const x = await env.open(t, blankBook({sheet: {rows: 30, cols: 12, cells: {
    C2: n(10), D2: n(20),
    F1: n(1), F2: n(2), G1: n(3), G2: n(4),
    I1: n(5), I2: n(6), I3: n(7),
    A20: n(1), B20: n(2), A21: n(3), B21: n(4),
  }}}));
  await x.select('F1:G3');
  await x.action('sum');
  await x.select('I1:I3');
  await x.action('sum');
  await x.select('C2:D2');
  await x.action('sum');
  await x.select('A20:C22');
  await x.action('sum');
  const c = await x.cells();
  assert.deepEqual({F3: c.F3?.f, G3: c.G3?.f, I4: c.I4?.f, E2: c.E2?.f}, {F3: '=SUM(F1:F2)', G3: '=SUM(G1:G2)', I4: '=SUM(I1:I3)', E2: '=SUM(C2:D2)'});
  assert.deepEqual({A22: c.A22?.f, B22: c.B22?.f, C20: c.C20?.f, C21: c.C21?.f, C22: c.C22?.f}, {A22: '=SUM(A20:A21)', B22: '=SUM(B20:B21)', C20: '=SUM(A20:B20)', C21: '=SUM(A21:B21)', C22: '=SUM(C20:C21)'});
  assert.deepEqual([await x.text('I4'), await x.text('C22')], ['18', '10']);
  assert.equal(await x.editing(), false, '範囲のときは入力中にしない');
});

test('Alt+= でも Σ と同じになる', async t => {
  const x = await env.open(t, book);
  await x.clickCell('I4');
  await x.press('Alt+=');
  assert.equal(await x.value('cell-editor'), '=SUM(I1:I3)');
  await x.press('Enter');
  assert.equal((await x.cells()).I4.f, '=SUM(I1:I3)');
});
