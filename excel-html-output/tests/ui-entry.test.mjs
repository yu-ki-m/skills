// セルへの入力を、Excelの入力・編集・参照のモードと同じ操作で確かめる：打った後の矢印、F2、数式を指すクリックと
// 矢印、F4、Ctrl+Enter、Backspace、打った値の読み方、数式バー、名前ボックス、ステータスバー、選択の広げ方。
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {useBrowser} from './lib/app.mjs';
import {blankBook} from './lib/workbook.mjs';

const env = useBrowser();
const n = v => ({t: 'n', v});
const table = blankBook({sheet: {rows: 40, cols: 20, cells: {
  B2: n(10), C2: n(20), D2: n(30), E2: n(40), B3: n(1), C3: n(2), D3: n(3), E3: n(4), B4: n(5), C4: n(6), D4: n(7), E4: n(8),
  B5: n(9), C5: n(10), D5: n(11), E5: n(12), B6: n(13), C6: n(14), D6: n(15), E6: n(16), B9: n(99),
}}});
const today = () => Math.round((Date.UTC(new Date().getFullYear(), new Date().getMonth(), new Date().getDate()) - Date.UTC(1899, 11, 30)) / 86400000);

test('文字を打ち始めた後の矢印キーは、Excelの入力モードと同じく確定して移り、F2 で編集モードにすると文字の中を動く', async t => {
  const x = await env.open(t, table);
  await x.clickCell('H2');
  await x.type('abc');
  assert.equal(await x.status(), '入力', 'ステータスバーは「入力」');
  await x.press('ArrowDown');
  assert.equal(await x.nameBox(), 'H3', '確定して下へ移る');
  await x.type('def');
  await x.press('ArrowRight');
  assert.equal(await x.nameBox(), 'I3');
  await x.clickCell('H4');
  await x.type('xy');
  await x.press('F2');
  assert.equal(await x.status(), '編集', 'F2 で編集モードに切り替わる');
  await x.press('ArrowLeft');
  await x.type('Z');
  await x.press('Enter');
  const cells = await x.cells();
  assert.deepEqual([cells.H2.v, cells.H3.v, cells.H4.v], ['abc', 'def', 'xZy'], '編集モードの ← は文字の中を動く');
});

test('数式を打っている途中でセルをクリック・ドラッグすると番地が入り、矢印と Shift+矢印でも番地を指せる（参照モード）', async t => {
  const x = await env.open(t, table);
  await x.clickCell('G2');
  await x.type('=');
  await x.clickCell('B2');
  assert.equal(await x.status(), '参照');
  await x.type('+');
  await x.clickCell('C2');
  await x.press('Enter');
  await x.clickCell('G3');
  await x.type('=SUM(');
  await x.page.drag(await x.point('#cell-B3'), await x.point('#cell-E3'));
  await x.press('Enter');
  await x.clickCell('G4');
  await x.type('=');
  await x.press('ArrowLeft');
  await x.press('Shift+ArrowLeft');
  assert.equal(await x.formula(), '=E4:F4', '← で左のセル、Shift+← で範囲になる');
  await x.press('Enter');
  const cells = await x.cells();
  assert.deepEqual([cells.G2.f, cells.G3.f, cells.G4.f], ['=B2+C2', '=SUM(B3:E3)', '=E4:F4'], '閉じかっこは Excel と同じく補う');
  assert.deepEqual([await x.text('G2'), await x.text('G3')], ['30', '10']);
});

test('数式の編集中の F4 は、参照を $A$1、A$1、$A1、A1 の順に変える', async t => {
  const x = await env.open(t, table);
  await x.clickCell('G5');
  await x.type('=C4');
  const seen = [];
  for (let i = 0; i < 4; i++) { await x.press('F4'); seen.push(await x.formula()); }
  assert.deepEqual(seen, ['=$C$4', '=C$4', '=$C4', '=C4']);
});

test('Ctrl+Enter は選んだ範囲のすべてのセルに入れ（数式の相対参照はセルごとにずれる）、選択とアクティブセルはそのまま', async t => {
  const x = await env.open(t, table);
  await x.page.drag(await x.point('#cell-G2'), await x.point('#cell-G4'));
  await x.type('=B2*2');
  await x.press('Control+Enter');
  const cells = await x.cells();
  assert.deepEqual([cells.G2.f, cells.G3.f, cells.G4.f], ['=B2*2', '=B3*2', '=B4*2']);
  assert.deepEqual([await x.selection(), await x.nameBox()], ['G2:G4', 'G2']);
});

test('Backspace はアクティブセルだけを空にして入力を始め、Esc で元に戻る。Delete は書式のないセルを残さない', async t => {
  const x = await env.open(t, table);
  await x.page.drag(await x.point('#cell-B3'), await x.point('#cell-B5'));
  await x.press('Backspace');
  assert.equal(await x.editing(), true);
  await x.press('Escape');
  assert.deepEqual([await x.text('B3'), await x.text('B4'), await x.text('B5')], ['1', '5', '9'], 'Esc で何も変わらない');
  await x.press('Backspace');
  await x.type('7');
  await x.press('Enter');
  assert.deepEqual([await x.text('B3'), await x.text('B4')], ['7', '5'], '入るのはアクティブセルだけ');
  await x.clickCell('E6');
  await x.press('Delete');
  assert.equal((await x.cells()).E6, undefined, '書式のないセルは状態から消え、使われている範囲を広げない');
});

test('Ctrl+Shift+矢印は選択範囲の動く端からデータの端まで広げ、Ctrl+A はアクティブセルを囲む表、もう一度でシート全体を選ぶ', async t => {
  const x = await env.open(t, table);
  await x.clickCell('B2');
  await x.press('Control+Shift+ArrowDown');
  assert.equal(await x.selection(), 'B2:B6');
  await x.press('Control+Shift+ArrowRight');
  assert.equal(await x.selection(), 'B2:E6', '縦の広がりを保ったまま右へ');
  await x.press('Control+Shift+ArrowDown');
  assert.equal(await x.selection(), 'B2:E9', '次の値のある行まで');
  await x.clickCell('C4');
  await x.press('Control+a');
  assert.deepEqual([await x.selection(), await x.nameBox()], ['B2:E6', 'C4']);
  await x.press('Control+a');
  assert.equal(await x.selection(), 'A1:T40');
  await x.clickCell('D3');
  await x.press('Control+Space');
  assert.equal(await x.selection(), 'D1:D40', 'Ctrl+Space で列');
  await x.clickCell('D3');
  await x.press('Shift+Space');
  assert.deepEqual([await x.selection(), await x.editing()], ['A3:T3', false], 'Shift+Space で行（空白の入力にしない）');
});

test('Tab で右へ入力していき、Enter で Tab を始めた列の次の行へ戻る', async t => {
  const x = await env.open(t, table);
  await x.clickCell('H10');
  for (const v of ['a', 'b', 'c']) { await x.type(v); await x.press(v === 'c' ? 'Enter' : 'Tab'); }
  assert.equal(await x.nameBox(), 'H11');
});

test('打った 1,000・¥1,000・10%・2026/1/5・(100)・全角の数字・true は、Excelと同じく数値・日付・真偽値になり、表示形式も付く', async t => {
  const x = await env.open(t, blankBook({sheet: {cells: {C1: {t: 's', v: '', s: {numFmt: '0%'}}}}}));
  const inputs = {A1: '1,000', A2: '¥1,000', A3: '10%', A4: '2026/1/5', A5: '(100)', A6: '１２３', A7: 'true', A8: '00123', C1: '50'};
  for (const [a, v] of Object.entries(inputs)) await x.enter(a, v);
  const cells = await x.cells(), got = a => [cells[a].t, cells[a].v, cells[a].s?.numFmt ?? 'General'];
  assert.deepEqual(got('A1'), ['n', 1000, '#,##0']);
  assert.deepEqual(got('A2'), ['n', 1000, '¥#,##0;[赤]¥-#,##0'], 'Excelが付ける通貨の表示形式（負は赤）');
  assert.deepEqual(got('A3'), ['n', 0.1, '0%']);
  assert.deepEqual(got('A4').slice(0, 2), ['n', 46027]);
  assert.deepEqual(got('A5').slice(0, 2), ['n', -100]);
  assert.deepEqual(got('A6').slice(0, 2), ['n', 123]);
  assert.deepEqual(got('A7').slice(0, 2), ['b', true]);
  assert.deepEqual(got('A8').slice(0, 2), ['s', '00123'], '先頭が0の番号は文字のまま（このスキルの決まり）');
  assert.deepEqual(got('C1'), ['n', 0.5, '0%'], 'パーセントのセルの 50 は 50%（Excelのパーセントの自動入力）');
});

test('数式バーと F2 は、日付を 2026/1/5、割合を 12.5% で示し、数値に見える文字には \' を付けるので、編集しても文字のまま', async t => {
  const x = await env.open(t, blankBook({sheet: {cells: {
    A1: {t: 'n', v: 46027, s: {numFmt: 'yyyy/mm/dd'}}, A2: {t: 'n', v: 0.125, s: {numFmt: '0.00%'}}, A3: {t: 's', v: '123'}, A4: n(0.1 + 0.2),
  }}}));
  const bar = [];
  for (const a of ['A1', 'A2', 'A3', 'A4']) { await x.clickCell(a); bar.push(await x.formula()); }
  assert.deepEqual(bar, ['2026/1/5', '12.5%', "'123", '0.3']);
  await x.clickCell('A3');
  await x.press('F2');
  await x.type('4');
  await x.press('Enter');
  assert.deepEqual([(await x.cells()).A3.t, (await x.cells()).A3.v], ['s', '1234']);
});

test('数式バーの Tab は確定して右へ、Shift+Enter は上へ移り、Ctrl+Enter は範囲を埋める', async t => {
  const x = await env.open(t, table);
  await x.clickCell('H5');
  await x.click('#formula');
  await x.type('one');
  await x.press('Tab');
  assert.equal(await x.nameBox(), 'I5');
  await x.type('two');
  await x.press('Shift+Enter');
  assert.equal(await x.nameBox(), 'I4');
  const cells = await x.cells();
  assert.deepEqual([cells.H5.v, cells.I5.v], ['one', 'two']);
});

test('Excelが受け付けない数式は確定せず知らせ、= だけは文字になり、別のシートを指す数式はそのまま入る', async t => {
  const x = await env.open(t, table);
  await x.clickCell('H6');
  await x.type('=B2+');
  await x.press('Enter');
  const dialog = await x.dialog();
  assert.equal(dialog?.title, '数式の入力');
  await x.answer('ok');
  assert.equal(await x.editing(), true, '編集が続く');
  await x.press('Escape');
  await x.enter('H7', '=');
  await x.enter('H8', '=Sheet2!A1');
  const cells = await x.cells();
  assert.deepEqual([cells.H6, cells.H7.t, cells.H7.v, cells.H8.f], [undefined, 's', '=', '=Sheet2!A1']);
});

test('名前ボックスはアクティブセル（結合セルは左上）だけを示し、Esc で戻り、B:B と 3:3 で列と行を選ぶ。ドラッグ中は 3R x 2C', async t => {
  const x = await env.open(t, blankBook({sheet: {merges: [{r1: 0, c1: 0, r2: 0, c2: 4}]}}));
  await x.clickCell('A1');
  assert.deepEqual([await x.nameBox(), await x.selection()], ['A1', 'A1:E1']);
  await x.click('#name-box');
  await x.press('Control+a');
  await x.type('C9');
  await x.press('Escape');
  assert.equal(await x.nameBox(), 'A1', 'Esc で打った文字を捨てる');
  await x.select('B:B');
  assert.equal(await x.selection(), 'B1:B30');
  await x.select('3:3');
  assert.equal(await x.selection(), 'A3:L3');
  const mouse = x.page.mouse, from = await x.point('#cell-B4'), to = await x.point('#cell-C6');
  await mouse.move(from.x, from.y);
  await mouse.down(from.x, from.y);
  for (let i = 1; i <= 4; i++) await mouse.move(from.x + (to.x - from.x) * i / 4, from.y + (to.y - from.y) * i / 4, {buttons: 1});
  assert.equal(await x.nameBox(), '3R x 2C');
  await mouse.up(to.x, to.y);
  assert.equal(await x.nameBox(), 'B4');
});

test('ステータスバーの集計は1つのセルでは出さず、エラーを含むと個数だけ、数値はアクティブセルの表示形式で示す', async t => {
  const x = await env.open(t, blankBook({sheet: {cells: {A1: n(1), A2: n(2), A3: {t: 'f', f: '=1/0'}, B1: {t: 'n', v: 1000, s: {numFmt: '¥#,##0'}}, B2: {t: 'n', v: 2000, s: {numFmt: '¥#,##0'}}}}}));
  await x.clickCell('A1');
  assert.equal(await x.stats(), '');
  await x.page.drag(await x.point('#cell-A1'), await x.point('#cell-A3'));
  assert.equal(await x.stats(), 'データの個数: 3');
  await x.page.drag(await x.point('#cell-B1'), await x.point('#cell-B2'));
  assert.equal(await x.stats(), '平均: ¥1,500　データの個数: 2　合計: ¥3,000');
});

test('PageDown は見えている行の数だけ下へ移り、表示も同じだけ流れるので、アクティブセルの画面上の位置は変わらない', async t => {
  const x = await env.open(t, blankBook({sheet: {rows: 300, cols: 10}}));
  await x.clickCell('B5');
  const at = () => x.evaluate(() => document.querySelector('#grid td.active-cell').getBoundingClientRect().top);
  const before = await at();
  await x.press('PageDown');
  assert.notEqual(await x.nameBox(), 'B5');
  assert.ok(Math.abs(await at() - before) <= 2, '画面上の位置が同じ');
});

test('Ctrl+; で今日の日付が入り、日付として確定する', async t => {
  const x = await env.open(t, table);
  await x.clickCell('H12');
  await x.press('Control+;');
  await x.press('Enter');
  const cell = (await x.cells()).H12;
  assert.deepEqual([cell.t, cell.v], ['n', today()]);
});

test('範囲の端の行を削除すると、Excelと同じく範囲が縮み、範囲をすべて削除すると #REF! になる', async t => {
  const x = await env.open(t, blankBook({sheet: {cells: {A2: n(1), A3: n(2), A4: n(3), A5: n(4), B1: {t: 'f', f: '=SUM(A2:A5)'}, C1: {t: 'f', f: '=SUM(A2:A3)'}}}}));
  await x.click('#grid th[data-row="4"]');
  await x.action('delete-row');
  await x.click('#grid th[data-row="1"]');
  await x.click('#grid th[data-row="2"]', {shift: true});
  await x.action('delete-row');
  const cells = await x.cells();
  assert.deepEqual([cells.B1.f, cells.C1.f], ['=SUM(A2:A2)', '=SUM(#REF!)'], '測った値: =SUM(A2:A5) は5行目の削除で =SUM(A2:A4)、さらに2〜3行目の削除で =SUM(A2:A2)');
  assert.equal(await x.text('B1'), '3');
});

// デスクトップ版Excel 16.0 で、画面のセルに同じ文字を打って測った（2026-11-30）。COM の Formula は文字のまま
// 入れるので、画面の入力とは違う。+C4*2 は =+C4*2、-C4 は =-C4、+1+2 は =1+2、－１ は -1 になる。
// Excelが #NAME? にする「- item」のような文字は、このHTMLでは文字のまま入れる。
test('+ や - で始めた式は、Excelの画面の入力と同じく数式になる。数でも式でもない文字は文字のまま', async t => {
  const x = await env.open(t, table);
  const typed = ['+B2*2', '-C2', '+1+2', '＋Ｂ２', '-sum(b2:c2)', '- item', '-abc', '+81-090-1234', '-5', '--'];
  for (const [i, text] of typed.entries()) await x.enter('H' + (i + 1), text);
  const cells = await x.cells();
  assert.deepEqual(typed.map((_, i) => cells['H' + (i + 1)].f ?? cells['H' + (i + 1)].v),
    ['=+B2*2', '=-C2', '=1+2', '=+B2', '=-SUM(B2:C2)', '- item', '-abc', '+81-090-1234', -5, '--']);
  assert.equal(await x.text('H1'), '20');
});

test('全角の ＝ や + の後も、Excelと同じく矢印とクリックでセルを指せる', async t => {
  const x = await env.open(t, table);
  await x.clickCell('H2');
  await x.type('＝');
  await x.clickCell('B2');
  await x.type('＋');
  await x.clickCell('C2');
  assert.equal(await x.formula(), '＝B2＋C2');
  await x.press('Enter');
  await x.clickCell('H3');
  await x.type('+');
  await x.press('ArrowLeft');
  await x.press('Enter');
  const cells = await x.cells();
  assert.deepEqual([cells.H2.f, cells.H3.f], ['=B2+C2', '=+G3']);
});

test('数式の途中で列見出し・行見出しをクリックやドラッグすると、その列・行の範囲が入る', async t => {
  const x = await env.open(t, table);
  await x.clickCell('H2');
  await x.type('=SUM(');
  await x.click('#grid th[data-col="1"]');
  assert.equal(await x.formula(), '=SUM(B1:B40', '列Bの全体');
  await x.click('#grid th[data-col="2"]');
  assert.equal(await x.formula(), '=SUM(C1:C40', '指し直すと置き換わる');
  await x.press('Enter');
  await x.clickCell('H8');
  await x.type('=SUM(');
  const from = await x.point('#grid th[data-row="2"]'), to = await x.point('#grid th[data-row="3"]');
  await x.page.drag({x: from.x - 5, y: from.y}, {x: to.x - 5, y: to.y});
  assert.equal(await x.formula(), '=SUM(A3:T4', '行3〜4の全体');
  await x.press('Enter');
  const cells = await x.cells();
  assert.deepEqual([cells.H2.f, cells.H8.f], ['=SUM(C1:C40)', '=SUM(A3:T4)']);
  assert.equal(await x.dialog(), null);
});

test('入力モードの Home・PageDown・End は、Excelと同じく確定してから移る', async t => {
  const x = await env.open(t, table);
  await x.clickCell('H12');
  await x.type('abc');
  await x.press('Home');
  assert.equal(await x.editing(), false);
  assert.equal(await x.nameBox(), 'A12');
  await x.clickCell('H13');
  await x.type('de');
  await x.press('PageDown');
  assert.equal(await x.editing(), false);
  assert.notEqual(await x.nameBox(), 'H13');
  await x.clickCell('H14');
  await x.type('fg');
  await x.press('End');
  assert.equal(await x.editing(), false, 'End でも確定する');
  assert.equal(await x.nameBox(), 'H14');
  const cells = await x.cells();
  assert.deepEqual([cells.H12.v, cells.H13.v, cells.H14.v], ['abc', 'de', 'fg']);
});
