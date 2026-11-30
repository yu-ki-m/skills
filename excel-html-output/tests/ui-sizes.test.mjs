// 列幅と行の高さ：境界のドラッグ・自動調整・列幅と行高の欄で変えた後も挿入ができる、ドラッグ中の大きさの表示、
// Excel（デスクトップ版 16.0 で測った動き）と同じ自動調整、範囲外の値の知らせ方。
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {useBrowser} from './lib/app.mjs';
import {blankBook} from './lib/workbook.mjs';

const env = useBrowser();
const pause = ms => new Promise(r => setTimeout(r, ms));
/** Point inside the visible part of a column or row resize grip (as tests/ui-format.test.mjs), scrolled into view. */
const grip = (x, selector) => x.evaluate(s => {
  const el = document.querySelector(s);
  el.scrollIntoView({block: 'nearest', inline: 'nearest'});
  const r = el.getBoundingClientRect(), col = el.classList.contains('col-resize');
  const zoom = col ? r.width / el.offsetWidth : r.height / el.offsetHeight;
  return col ? {x: r.left + 2 * zoom, y: r.top + r.height / 2} : {x: r.left + r.width / 2, y: r.top + 2 * zoom};
}, selector);
const sheet = async x => (await x.state()).sheet();

test('境界のドラッグ・自動調整・列幅と行高の欄で大きさを変えた後でも、行と列の挿入ができる', async t => {
  const x = await env.open(t, blankBook({sheet: {rowHeights: [30], cells: {H2: {t: 's', v: '自動調整する列'}}}}));
  const row = await grip(x, '[data-resize-row="5"]');
  await x.page.drag(row, {x: row.x, y: row.y + 20}, {steps: 4});
  await x.clickCell('A6');
  await x.action('insert-row');
  assert.equal(await x.dialog(), null, '6行目の高さを変えた後の行の挿入');
  let s = await sheet(x);
  assert.equal(s.rows, 31);
  assert.deepEqual(s.rowHeights.slice(0, 7), [30, null, null, null, null, null, 42], '間の行は既定の高さ（null）で、挿入した行は上の行（5行目）の高さ');
  const col = await grip(x, '[data-resize-col="2"]');
  await x.page.drag(col, {x: col.x + 30, y: col.y}, {steps: 4});
  await x.clickCell('C2');
  await x.action('insert-col');
  assert.equal(await x.dialog(), null, 'C列の幅を変えた後の列の挿入');
  await x.page.dblclick(await grip(x, '[data-resize-col="8"]'));     // column I (H moved right): fit to its text
  await x.clickCell('J2');
  await x.typeInto('#column-width', '150');
  await x.clickCell('K2');
  await x.action('insert-col');
  await x.clickCell('A20');
  await x.typeInto('#row-height', '40');
  await x.clickCell('A20');
  await x.action('insert-row');
  assert.equal(await x.dialog(), null, '自動調整や欄で大きさを変えた後の挿入');
  s = await sheet(x);
  assert.equal(s.cols, 14);
  assert.ok(s.colWidths.every(w => w === null || Number.isInteger(w)), '列幅の並びに抜けがない: ' + JSON.stringify(s.colWidths));
  assert.ok(s.rowHeights.every(h => h === null || Number.isInteger(h)), '行の高さの並びに抜けがない');
});

test('境界のドラッグ中は、Excelと同じく幅（文字数とピクセル）や高さ（ポイントとピクセル）をポインターの近くに示す', async t => {
  const x = await env.open(t, blankBook());
  const tip = () => x.evaluate(() => { const el = document.getElementById('size-tip'); return el && !el.hidden ? el.textContent : null; });
  const col = await grip(x, '[data-resize-col="1"]');
  await x.page.mouse.move(col.x, col.y);
  await x.page.mouse.down(col.x, col.y);
  assert.equal(await tip(), '幅: 11.38 (96 ピクセル)', '押したときは今の幅');
  await x.page.mouse.move(col.x + 10, col.y, {buttons: 1, button: 'left'});
  await pause(50);
  assert.equal(await tip(), '幅: 12.63 (106 ピクセル)', 'Excelの表示と同じ形');
  await x.page.mouse.up(col.x + 10, col.y);
  assert.equal(await tip(), null, '離すと消える');
  assert.equal((await sheet(x)).colWidths[1], 106);
  const row = await grip(x, '[data-resize-row="2"]');
  await x.page.mouse.move(row.x, row.y);
  await x.page.mouse.down(row.x, row.y);
  await x.page.mouse.move(row.x, row.y + 3, {buttons: 1, button: 'left'});
  await pause(50);
  assert.equal(await tip(), '高さ: 18.75 (25 ピクセル)');
  await x.page.mouse.up(row.x, row.y + 3);
  assert.equal(await tip(), null);
});

test('行の高さの自動調整は、折り返した文字や大きな文字が画面で切れない高さにし、書式だけの空のセルの文字の大きさも数え、2行以上の結合セルは数えない（Excelで実測）', async t => {
  const long = '折り返して何行にもなる長い文字列が、ここに書いてあります。列の幅では一行に収まりません。';
  const x = await env.open(t, blankBook({sheet: {rowHeights: [22, 22, 22, 16, 40, 40, 40, 16], cells: {
    C1: {t: 's', v: long, s: {wrap: true}}, A3: {t: 's', v: 'Big', s: {size: 36}}, B4: {t: 's', v: '', s: {size: 36}},
    A5: {t: 's', v: 'small', s: {size: 8}}, A6: {t: 's', v: '2行の結合', s: {size: 36}}, C8: {t: 's', v: '1行の結合', s: {size: 36}},
  }, merges: [{r1: 5, c1: 0, r2: 6, c2: 0}, {r1: 7, c1: 2, r2: 7, c2: 3}]}}));
  for (const r of [0, 2, 3, 4, 5, 7]) { await x.page.dblclick(await grip(x, `[data-resize-row="${r}"]`)); await pause(80); }
  // The letters of every line, as drawn, lie inside the cell (not cut off at its foot).
  const fits = await x.evaluate(() => ['C1', 'A3', 'C8'].map(a => { const sp = document.querySelector('#cell-' + a + ' .cell-text'), range = document.createRange(); range.selectNodeContents(sp); const g = range.getBoundingClientRect(), box = sp.parentElement.getBoundingClientRect(); return g.top >= box.top - 0.5 && g.bottom <= box.bottom + 0.5; }));
  assert.deepEqual(fits, [true, true, true], '折り返した文字・36pt の文字・1行の結合セルが、切れずに見える');
  const h = (await sheet(x)).rowHeights;
  assert.ok(h[0] > 60, '折り返した文字の行が高くなる: ' + h[0]);
  assert.ok(h[3] > 40, '値のない 36pt のセルの行も、その文字の大きさに合わせる（Excelで実測 58.2pt）: ' + h[3]);
  assert.equal(h[4], 22, '8pt の文字だけの行は、既定の高さより低くしない（Excelで実測: 標準の高さ）');
  assert.equal(h[5], 22, '2行にまたがる結合セルは数えない（Excelで実測）');
  assert.ok(h[7] > 40, '1行の結合セルは数える（Excelで実測）: ' + h[7]);
});

test('列幅の自動調整は、値のない列と、値が結合セルにしかない列の幅を変えない（Excelで実測）', async t => {
  const x = await env.open(t, blankBook({sheet: {colWidths: [96, 96, 96, 150, 150, 150, 200], cells: {D3: {t: 's', v: 'D:F を結合した題名'}, G1: {t: 's', v: '短い'}}, merges: [{r1: 2, c1: 3, r2: 2, c2: 5}]}}));
  for (const c of [1, 3, 6]) { await x.page.dblclick(await grip(x, `[data-resize-col="${c}"]`)); await pause(80); }
  const w = (await sheet(x)).colWidths;
  assert.deepEqual([w[1], w[3]], [96, 150], '空の B 列と、結合セルだけの D 列はそのまま');
  assert.ok(w[6] < 100, '値のある G 列は中身に合わせて狭くなる: ' + w[6]);
});

test('列幅・行高・フォントサイズの欄に範囲外の値を入れると、内部の検査の文言ではなく、受け付ける範囲を知らせる', async t => {
  const x = await env.open(t, blankBook());
  await x.clickCell('B2');
  await x.click('[data-tab="cells"]');
  await x.typeInto('#column-width', '2045');
  let d = await x.dialog();
  assert.equal(d?.body, '列の幅は 24〜2044 ピクセルの数で指定してください。');
  await x.answer('ok');
  await x.typeInto('#row-height', '10');
  d = await x.dialog();
  assert.equal(d?.body, '行の高さは 16〜546 ピクセルの数で指定してください。');
  await x.answer('ok');
  assert.equal(await x.value('row-height'), '22', '欄は元の値に戻る');
  const s = await sheet(x);
  assert.deepEqual([s.colWidths[1] ?? null, s.rowHeights[1] ?? null], [null, null], '大きさは変わらない');
});

// デスクトップ版Excel 16.0 で測った（2026-11-30）：高さを手で決めていない行は、文字の大きさを 24pt にすると
// 18 → 39pt に広がり、11pt に戻すと 18pt に戻る。折り返しを有効にすると広がり、無効にすると戻る。結合セルや
// 空のセルの大きい文字でも広がる。手で高さを決めた行は変わらない。
test('高さを決めていない行は、Excelと同じく文字の大きさと折り返しに合わせて広がり、戻すと元の高さになる', async t => {
  const long = {t: 's', v: '非常に長いテキストを入力して列幅を超える文章です'};
  const x = await env.open(t, blankBook({sheet: {rows: 10, cols: 6, cells: {A2: {t: 's', v: '大'}, A4: long, A6: {t: 's', v: '手で決めた高さ'}},
    rowHeights: [null, null, null, null, null, 40]}}));
  const height = async a => (await x.cell(a)).rect.height;
  await x.clickCell('A2');
  await x.setControl('font-size', '24');
  await x.frames();
  const big = await height('A2');
  assert.ok(big >= 38, `24pt の行は広がる（${big}px）`);
  await x.setControl('font-size', '11');
  await x.frames();
  assert.equal(await height('A2'), 22, '11pt に戻すと元の高さ');
  await x.clickCell('A4');
  await x.click('[data-style="wrap"]');
  await x.frames();
  assert.ok(await height('A4') >= 60, '折り返すと広がる');
  await x.click('[data-style="wrap"]');
  await x.frames();
  assert.equal(await height('A4'), 22, '折り返しをやめると戻る');
  await x.clickCell('A6');
  await x.setControl('font-size', '24');
  await x.frames();
  assert.equal(await height('A6'), 40, '手で決めた高さは変えない');
  for (let i = 0; i < 5; i++) await x.press('Control+z');
  assert.equal(await height('A2'), 22);
  assert.deepEqual((await sheet(x)).rowHeights.filter(h => h != null), [40], '元に戻すと、高さの指定も元どおり');
});

test('折り返すセルに入力したときと、その列の幅を変えたときも、行の高さが文章に合わせて変わる', async t => {
  const x = await env.open(t, blankBook({sheet: {rows: 6, cols: 5, cells: {B2: {t: 's', v: '', s: {wrap: true}}}}}));
  const height = async () => (await x.cell('B2')).rect.height;
  await x.enter('B2', '非常に長いテキストを入力して列幅を超える文章です');
  const typed = await height();
  assert.ok(typed >= 60, `入力すると広がる（${typed}px）`);
  const col = await grip(x, '[data-resize-col="1"]');
  await x.page.drag(col, {x: col.x + 300, y: col.y}, {steps: 4});
  await x.frames();
  assert.equal(await height(), 22, '列を広げて1行に収まると、元の高さ');
  await x.press('Control+z');
  assert.equal(await height(), typed, '元に戻すと、列幅も高さも戻る');
  await x.clickCell('B2');
  await x.press('Delete');
  await x.frames();
  assert.equal(await height(), 22, '値を消すと元の高さ');
});

test('開いたとき、高さを決めていない行の大きい文字と折り返した文章は、欠けない高さで表示する', async t => {
  const x = await env.open(t, blankBook({sheet: {rows: 6, cols: 4, merges: [{r1: 0, c1: 0, r2: 0, c2: 3}], cells: {
    A1: {t: 's', v: '題名', s: {size: 20, bold: true}}, A2: {t: 's', v: '改行の\nある文章\nです', s: {wrap: true}},
    A3: {t: 's', v: 'ふつう'}, A4: {t: 's', v: '手で決めた行', s: {size: 20}}}, rowHeights: [null, null, null, 24]}}));
  const heights = [];
  for (const a of ['A1', 'A2', 'A3', 'A4']) heights.push((await x.cell(a)).rect.height);
  assert.ok(heights[0] >= 34, `題名の行 ${heights}`);
  assert.ok(heights[1] >= 55, `折り返した行 ${heights}`);
  assert.deepEqual(heights.slice(2), [22, 24]);
  assert.equal(await x.textOf('#dirty-state'), '書き出し済み / 元の状態', '開いただけでは編集ありにしない');
});
