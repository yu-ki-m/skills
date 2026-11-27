// 切り取りと移動・コピーモード：Excelと同じく、切り取りは貼り付けるまで何も消さず、貼り付けでセルを移し、移したセルを参照する
// 数式が付いてくること（Excelで実測した値。scratchpad の QA が COM の Range.Cut で測った excel-refs.json の値をここに書いた）、
// コピーした範囲の動く点線、点線の間の Enter での貼り付け、選択範囲の枠のドラッグでの移動とコピー。
// 利用者のクリップボードには触れない（tests/lib/app.mjs の説明を参照）。
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {useBrowser} from './lib/app.mjs';
import {blankBook, fixture} from './lib/workbook.mjs';

const env = useBrowser();
const book = fixture('book');

/** A person's Ctrl+X / Ctrl+C / Ctrl+V: the key (left to the browser), then the event the browser fires for it. */
async function ctrlX(x) { await x.press('Control+x'); return x.cut(); }
async function ctrlC(x) { await x.press('Control+c'); return x.copy(); }
async function ctrlV(x, data) { await x.press('Control+v'); return x.paste({html: data.html, text: data.text}); }
/** The moving dashed border of copy mode: where it is (in px from the cells from..to) or null when not shown. */
const frame = x => x.evaluate(() => { const f = document.getElementById('copy-frame'); return f && !f.hidden ? f.getBoundingClientRect().toJSON() : null; });
async function frameGap(x, from, to) {
  const f = await frame(x);
  if (!f) return Infinity;
  return x.evaluate(([f, from, to]) => {
    const a = document.getElementById('cell-' + from).getBoundingClientRect(), b = document.getElementById('cell-' + to).getBoundingClientRect();
    return Math.max(Math.abs(f.left - a.left), Math.abs(f.top - a.top), Math.abs(f.right - b.right), Math.abs(f.bottom - b.bottom));
  }, [f, from, to]);
}
const f = c => c === undefined ? null : c.t === 'f' ? c.f : c.v;

test('切り取りは貼り付けるまで何も消さず、貼り付けで値と書式が移って元のセルは空になり、1回の Ctrl+Z で戻る', async t => {
  const x = await env.open(t, book);
  await x.select('A3:B4');
  const cut = await ctrlX(x);
  assert.deepEqual([await x.text('A3'), await x.text('B4')], ['品番', '保守作業'], '切り取っただけでは消えない');
  assert.ok((await frameGap(x, 'A3', 'B4')) < 3, '切り取った範囲を動く点線で囲む');
  assert.match(await x.status(), /切り取りました/);
  await x.clickCell('G10');
  assert.ok((await frameGap(x, 'A3', 'B4')) < 3, 'ほかのセルを選んでも点線は切り取った範囲に残る');
  await ctrlV(x, cut);
  const cells = await x.cells();
  assert.deepEqual([cells.G10.v, cells.G10.s.bold, cells.G10.s.fill, cells.G11.v, cells.G11.s.numFmt, cells.H11.v], ['品番', true, '#e2efda', '00123', '@', '保守作業']);
  assert.deepEqual([cells.A3, cells.B3, cells.A4, cells.B4], [undefined, undefined, undefined, undefined], '元のセルは値も書式もなくなる（Excelで実測）');
  assert.equal(await x.selection(), 'G10:H11', '移した範囲を選ぶ');
  assert.equal(await frame(x), null, '貼り付けで点線は消える');
  assert.match(await x.status(), /移動しました/);
  await x.press('Control+z');
  const back = await x.cells();
  assert.deepEqual([back.A3?.v, back.A3?.s?.bold, back.B4?.v, back.G10], ['品番', true, '保守作業', undefined], '移動は1回の Ctrl+Z で戻る');
  await x.clickCell('J20');
  await ctrlV(x, cut);
  assert.equal((await x.cells()).J20, undefined, '貼り付けた切り取りは、もう一度は貼り付けない（Excelのクリップボードは空になる）');
  assert.match(await x.status(), /切り取りは終わっています/);
});

// Measured in desktop Excel 16 with Range.Cut(Destination): see the comment of core.js movedFormula.
const cutBook = blankBook({sheet: {cells: {A1: {t: 'n', v: 5}, A2: {t: 'n', v: 7}, B1: {t: 'f', f: '=A1*2'}, C1: {t: 'f', f: '=SUM(A1:A2)'}, C2: {t: 'f', f: '=$A$1+A$2'}}}});

test('移したセルを参照する数式は移動先を指し、範囲は全体が移ったときだけ付いてくる（Excelで実測）', async t => {
  let x = await env.open(t, cutBook);
  await x.clickCell('A1');
  let cut = await ctrlX(x);
  await x.clickCell('D5');
  await ctrlV(x, cut);
  let c = await x.cells();
  assert.deepEqual([f(c.B1), f(c.C1), f(c.C2), f(c.D5), c.A1], ['=D5*2', '=SUM(A1:A2)', '=$D$5+A$2', 5, undefined], 'A1 を D5 へ: 一部だけ移った範囲 A1:A2 はそのまま、$ 付きも付いてくる');
  assert.equal(await x.text('B1'), '10', '値を移しても計算結果は変わらない');

  x = await env.open(t, cutBook);
  await x.select('A1:A2');
  cut = await ctrlX(x);
  await x.clickCell('D5');
  await ctrlV(x, cut);
  c = await x.cells();
  assert.deepEqual([f(c.B1), f(c.C1)], ['=D5*2', '=SUM(D5:D6)'], 'A1:A2 を D5 へ: 全体が移った範囲は付いてくる');
  assert.equal(await x.text('C1'), '12');
});

test('移した数式は自分の参照を変えず、一緒に移したセルへの参照だけが付いてくる。上書きしたセルへの参照は #REF! になる', async t => {
  const x = await env.open(t, blankBook({sheet: {cells: {A1: {t: 'n', v: 5}, B1: {t: 'f', f: '=A1*2'}, C1: {t: 'f', f: '=$A$1+B1'}, E3: {t: 'n', v: 1}, G1: {t: 'f', f: '=E3+1'}}}}));
  await x.select('B1:C1');
  const cut = await ctrlX(x);
  await x.clickCell('E3');
  await ctrlV(x, cut);
  const c = await x.cells();
  assert.deepEqual([f(c.E3), f(c.F3)], ['=A1*2', '=$A$1+E3'], 'Excelで実測した式');
  assert.deepEqual([await x.text('E3'), await x.text('F3')], ['10', '15']);
  assert.equal(f(c.G1), '=#REF!+1', '移動で上書きされた E3 を参照していた数式は #REF! になる（Excelと同じ）');
});

test('Esc・ほかのコピー・セルへの入力で切り取りをやめ、何も消さない', async t => {
  const x = await env.open(t, book);
  await x.clickCell('B5');
  const cut = await ctrlX(x);
  await x.press('Escape');
  assert.equal(await frame(x), null, 'Esc で点線が消える');
  assert.equal(await x.text('B5'), '監視');
  await x.clickCell('H5');
  await ctrlV(x, cut);
  assert.equal(await x.text('H5'), '', 'やめた切り取りは貼り付けない');
  assert.equal(await x.text('B5'), '監視');

  await x.select('B4:B6');
  await ctrlX(x);
  await x.clickCell('D4');
  const copied = await ctrlC(x);
  assert.deepEqual([await x.text('B4'), await x.text('B5'), await x.text('B6')], ['保守作業', '監視', '設定作業'], 'ほかの範囲をコピーすると、切り取りはやめになる');
  assert.ok((await frameGap(x, 'D4', 'D4')) < 3, '点線は新しくコピーした範囲に移る');
  await x.clickCell('H8');
  await ctrlV(x, copied);
  assert.deepEqual([await x.text('H8'), await x.text('D4')], ['¥12,000', '¥12,000'], 'コピーの貼り付けは元を残す');

  await x.clickCell('B6');
  await ctrlX(x);
  await x.enter('H12', 'abc');
  assert.equal(await frame(x), null, 'セルに入力すると点線が消える');
  assert.equal(await x.text('B6'), '設定作業');
});

test('コピーした範囲の点線は、別のセルを選んでもコピーした範囲に残り、選択の枠は実線のまま。Esc・入力・Delete で消える', async t => {
  const x = await env.open(t, book);
  await x.select('C4:E6');
  await ctrlC(x);
  await x.clickCell('G10');
  assert.ok((await frameGap(x, 'C4', 'E6')) < 3, '点線はコピーした C4:E6 にある');
  assert.equal(await x.evaluate(() => getComputedStyle(document.getElementById('selection')).borderTopStyle), 'solid', '選択の枠（G10）は実線');
  assert.equal(await x.selection(), 'G10');
  await x.type('abc');
  assert.equal(await frame(x), null, '入力を始めると点線は消える（Excel）');
  await x.press('Enter');
  await x.clickCell('C4');
  await ctrlC(x);
  await x.clickCell('H10');
  await x.press('Delete');
  assert.equal(await frame(x), null, 'Delete で点線は消える');
  await x.clickCell('C4');
  await ctrlC(x);
  await x.press('Escape');
  assert.equal(await frame(x), null, 'Esc で点線は消える');
  await x.clickCell('C4');
  await ctrlC(x);
  await x.click('#formula');
  assert.equal(await frame(x), null, '数式バーで編集を始めても点線は消える');
  await x.press('Escape');
  await x.clickCell('C4');
  await ctrlC(x);
  await x.click('#sheet-tabs [data-sheet="sub"]');
  assert.equal(await frame(x), null, 'ほかのシートでは点線を出さない');
  await x.click('#sheet-tabs [data-sheet="main"]');
  assert.ok((await frameGap(x, 'C4', 'C4')) < 3, 'シートを切り替えてもコピーは続いている');
});

test('点線が出ている間の Enter は、選択範囲に1回だけ貼り付けて点線を消し、アクティブセルは動かない', async t => {
  const x = await env.open(t, book);
  await x.clickCell('C4');
  await ctrlC(x);
  await x.clickCell('G10');
  await x.press('Enter');
  assert.deepEqual([await x.text('G10'), await x.activeCell(), await frame(x)], ['3', 'G10', null]);
  await x.press('Enter');
  assert.equal(await x.activeCell(), 'G11', 'その次の Enter はいつもどおり下へ動く');
  assert.equal(await x.text('G11'), '', '2回目は貼り付けない');

  await x.select('C4:D4');
  await ctrlX(x);
  await x.clickCell('G14');
  await x.press('Enter');
  const c = await x.cells();
  assert.deepEqual([f(c.G14), f(c.H14), c.C4, f(c.E4)], [3, 12000, undefined, '=G14*H14'], '切り取りなら Enter で移動する');
  assert.equal(await x.text('E4'), '¥36,000');
});

test('リボンと右クリックメニューの「切り取り」も、貼り付けるまで消さず、貼り付けで移動する', async t => {
  const x = await env.open(t, book);
  await x.clickCell('B4');
  await x.action('cut');
  await x.waitFor(() => window.__testClipboard.writes > 0, {message: 'クリップボードへの書き込み'});
  assert.equal(await x.text('B4'), '保守作業');
  assert.ok((await frameGap(x, 'B4', 'B4')) < 3);
  await x.clickCell('G4');
  await x.action('paste');
  await x.waitFor(() => document.getElementById('cell-G4').textContent === '保守作業', {message: '貼り付けの反映'});
  assert.equal(await x.text('B4'), '');
  await x.contextAction('B5', 'cut');
  await x.waitFor(() => window.__testClipboard.writes > 1, {message: 'クリップボードへの書き込み'});
  assert.equal(await x.text('B5'), '監視');
  await x.contextAction('G5', 'paste');
  await x.waitFor(() => document.getElementById('cell-G5').textContent === '監視', {message: '貼り付けの反映'});
  assert.equal(await x.text('B5'), '');
});

/** A point on the selection's bottom border, dy px below the frame's bottom edge (negative: inside the frame). */
const bottomEdge = (x, dy = -1) => x.evaluate(dy => { const r = document.getElementById('selection').getBoundingClientRect(); return {x: r.left + r.width / 2, y: r.bottom + dy}; }, dy);

test('選択範囲の枠をドラッグするとセルが移動して参照する数式が付いてき、Ctrl を押して離すとコピーになる', async t => {
  const x = await env.open(t, cutBook);
  await x.clickCell('A1');
  const from = await bottomEdge(x);
  await x.page.mouse.move(from.x, from.y);
  assert.deepEqual(await x.evaluate(p => { const el = document.elementFromPoint(p.x, p.y); return [el.closest('td')?.id, getComputedStyle(el).cursor]; }, from), ['cell-A1', 'move'],
    '前提: 枠の上ではポインターが移動の形になる（セルの上に別の要素は置かない）');
  await x.page.drag(from, await x.point('#cell-E6'), {steps: 8});
  let c = await x.cells();
  assert.deepEqual([c.A1, f(c.E6), f(c.B1), f(c.C2), f(c.C1)], [undefined, 5, '=E6*2', '=$E$6+A$2', '=SUM(A1:A2)'], 'Excelの移動と同じ（範囲の一部だけ移った SUM はそのまま）');
  assert.equal(await x.selection(), 'E6');
  assert.equal(await x.text('B1'), '10');
  await x.press('Control+z');
  assert.equal(f((await x.cells()).A1), 5, '移動は1回の Ctrl+Z で戻る');
  await x.press('Control+y');

  await x.page.drag(await bottomEdge(x), await x.point('#cell-G8'), {steps: 8, modifiers: 2});
  c = await x.cells();
  assert.deepEqual([f(c.E6), f(c.G8), f(c.B1)], [5, 5, '=E6*2'], 'Ctrl を押して離すとコピー（元も参照も変わらない）');
  assert.equal(await x.selection(), 'G8');
});

test('枠のドラッグで値のあるセルに重ねると、置き換えるか尋ね、枠を押しただけならその下のセルを選ぶ', async t => {
  const x = await env.open(t, cutBook);
  await x.clickCell('A2');
  await x.page.drag(await bottomEdge(x), await x.point('#cell-C1'), {steps: 8});
  assert.equal((await x.dialog())?.body, 'ここには既にデータがあります。置き換えますか?');
  await x.answer('cancel');
  let c = await x.cells();
  assert.deepEqual([f(c.A2), f(c.C1)], [7, '=SUM(A1:A2)'], 'キャンセルなら何も変えない');
  await x.page.drag(await bottomEdge(x), await x.point('#cell-C1'), {steps: 8});
  await x.answer('ok');
  c = await x.cells();
  assert.deepEqual([c.A2, f(c.C1), f(c.C2)], [undefined, 7, '=$A$1+C$1']);

  await x.clickCell('B5');
  await x.page.click(await bottomEdge(x, 1));
  assert.equal(await x.selection(), 'B6', '動かさずに離せば、押したところのセル（B6）を選ぶ');
});

test('別のシートへ切り取って貼り付けると、値と書式が移り、数式の参照はシートをまたがないことを知らせる', async t => {
  const x = await env.open(t, book);
  await x.select('C4:D4');
  const cut = await ctrlX(x);
  await x.click('#sheet-tabs [data-sheet="sub"]');
  await x.clickCell('C4');
  await ctrlV(x, cut);
  const st = await x.state(), sub = st.sheet('sub').cells, main = st.sheet('main').cells;
  assert.deepEqual([sub.C4.v, sub.D4.v, sub.D4.s.numFmt, main.C4, main.D4], [3, 12000, '¥#,##0', undefined, undefined]);
  assert.equal(main.E4.f, '=C4*D4', 'このページの数式はほかのシートを参照できないので、元のシートの数式は書き換えない');
  assert.match(await x.status(), /移動しました。別のシートへの移動なので/);
});
