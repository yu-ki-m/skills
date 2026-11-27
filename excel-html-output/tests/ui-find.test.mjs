// 検索（Ctrl+F）と置換（Ctrl+H）：Excelの「検索と置換」と同じく、開いたままのダイアログの「次を検索」で一致するセルを順にめぐり、Shiftで戻り、
// 「すべて検索」で一覧にする。探す文字と順番は、デスクトップ版Excel 2021の Range.Find / FindNext で測った動きに合わせてある
// （assets/core.js の findCells・findNext。core.test.cjs でも、測った結果と照らしている）。
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {useBrowser} from './lib/app.mjs';
import {blankBook} from './lib/workbook.mjs';

const env = useBrowser();
const text = v => ({t: 's', v});
// 「x」を含むセル。Excelの検索で、A1から行の順に B5, D5, A6, C6, B7, E7, A8 の順で見つかった配置。
const grid = Object.fromEntries(['B5', 'D5', 'A6', 'C6', 'B7', 'E7', 'A8'].map(a => [a, text('x' + a)]));
const book = blankBook({sheet: {cells: {
  ...grid,
  B1: {t: 'n', v: 30000, s: {numFmt: '¥#,##0'}}, C1: {t: 'n', v: 0.125, s: {numFmt: '0.00%'}}, D1: {t: 'n', v: 46023, s: {numFmt: 'yyyy/mm/dd'}},
  E1: {t: 'f', f: '=ROUNDDOWN(B1*0.1,0)'}, G1: text('ＡＢＣ'), H1: text('abc'), A10: text('受付'), A11: text('受注受付'), A12: text('受付窓口'),
}}});
const dialog = x => x.evaluate(() => {
  const d = document.getElementById('find-dialog');
  return {open: d.open, focused: d.contains(document.activeElement), status: document.getElementById('find-status').textContent,
    rows: [...d.querySelectorAll('#find-results tbody tr')].map(tr => [...tr.cells].map(td => td.textContent)),
    current: [...d.querySelectorAll('#find-results tbody tr')].findIndex(tr => tr.classList.contains('current'))};
});
async function openFind(x, what) {
  await x.press('Control+f');
  await x.waitFor(() => document.getElementById('find-dialog').open && document.activeElement?.id === 'find-text', {message: '検索のダイアログ'});
  if (what !== undefined) await x.type(what);
}
/** Presses Enter (次を検索) n times and returns the name box after each. */
async function nexts(x, n, key = 'Enter') {
  const seen = [];
  for (let i = 0; i < n; i++) { await x.press(key); seen.push(await x.nameBox()); }
  return seen;
}

test('Ctrl+F の検索のダイアログは開いたままで、Enter（次を検索）を押すたびに、一致するセルを行の順にめぐり、最後から最初へ戻る', async t => {
  const x = await env.open(t, book);
  await openFind(x, 'x');
  assert.deepEqual(await nexts(x, 8), ['B5', 'D5', 'A6', 'C6', 'B7', 'E7', 'A8', 'B5'], 'A1 の次から、左から右・上から下へ。A8 の次は B5 に戻る');
  const d = await dialog(x);
  assert.deepEqual([d.open, d.focused], [true, true], 'ダイアログは開いたままで、続けて Enter を押せる');
  assert.equal(await x.status(), '「x」を B5 に見つけました');
  assert.deepEqual(await nexts(x, 2, 'Shift+Enter'), ['A8', 'E7'], 'Shift+Enter は前を検索');
  await x.evaluate(() => document.getElementById('find-next').dispatchEvent(new MouseEvent('click', {bubbles: true, shiftKey: true})));
  assert.equal(await x.nameBox(), 'B7', 'Shift を押しながら「次を検索」を押しても前へ');
  await x.click('#find-next');
  assert.equal(await x.nameBox(), 'E7');
});

test('次を検索はアクティブなセルの次から探す。ダイアログを開いたままシートのセルを選べ、そこから続く', async t => {
  const x = await env.open(t, book);
  await x.clickCell('C6');
  await openFind(x, 'x');
  assert.deepEqual(await nexts(x, 2), ['B7', 'E7'], 'C6 自身は、ひと回りした最後に見つかる');
  await x.clickCell('A1');
  assert.equal((await dialog(x)).open, true, 'セルを選んでもダイアログは閉じない');
  await x.click('#find-next');
  assert.equal(await x.nameBox(), 'B5', '選び直した A1 の次から');
  await x.enter('F2', '追加した x');
  assert.equal(await x.text('F2'), '追加した x', 'ダイアログを開いたまま入力もできる');
  await x.clickCell('A1');
  await x.click('#find-next');
  assert.equal(await x.nameBox(), 'F2', '入力したセルも見つかる');
});

test('検索対象「数式」は数式バーの文字（30000、12.5%、2026/1/1、数式）で、「値」は表示されている文字で探す', async t => {
  const x = await env.open(t, book);
  await openFind(x, '30,000');
  await x.press('Enter');
  assert.equal((await dialog(x)).status, '「30,000」に一致するセルはありません', '¥30,000 と表示した 30000 は、数式（数式バーの 30000）では「30,000」で見つからない');
  assert.equal(await x.nameBox(), 'A1', '見つからないときは選択を変えない');
  await x.click('#find-toggle');
  await x.setControl('find-look', 'values');
  await x.click('#find-next');
  assert.equal(await x.nameBox(), 'B1', '値（表示の ¥30,000）では見つかる');
  await x.setControl('find-look', 'formulas');
  for (const [what, cell] of [['12.5%', 'C1'], ['2026/1/1', 'D1'], ['rounddown', 'E1']]) {
    await x.setControl('find-text', what);
    await x.clickCell('A1');
    await x.click('#find-next');
    assert.equal(await x.nameBox(), cell, what);
  }
});

test('大文字と小文字、半角と全角は区別せずに探し、オプションで区別できる。* と ? はワイルドカード', async t => {
  const x = await env.open(t, book);
  await openFind(x, 'abc');
  assert.deepEqual(await nexts(x, 3), ['G1', 'H1', 'G1'], '全角の ＡＢＣ（G1）と abc（H1）');
  await x.click('#find-toggle');
  await x.click('#find-byte');
  await x.click('#find-next');
  await x.click('#find-next');
  assert.equal(await x.nameBox(), 'H1', '「半角と全角を区別する」では abc だけ');
  await x.click('#find-byte');
  await x.click('#find-case');
  await x.setControl('find-text', 'ABC');
  await x.clickCell('A1');
  await x.click('#find-next');
  await x.click('#find-next');
  assert.equal(await x.nameBox(), 'G1', '「大文字と小文字を区別する」では ＡＢＣ だけ（半角と全角は区別しない）');
  await x.click('#find-case');
  await x.setControl('find-text', '受*付');
  await x.clickCell('A1');
  assert.deepEqual(await (async () => { const seen = []; for (let i = 0; i < 3; i++) { await x.click('#find-next'); seen.push(await x.nameBox()); } return seen; })(),
    ['A10', 'A11', 'A12'], '* は0文字以上の任意の文字');
  await x.click('#find-whole');
  await x.clickCell('A1');
  await x.click('#find-next');
  await x.click('#find-next');
  await x.click('#find-next');
  assert.equal(await x.nameBox(), 'A10', '「セル内容が完全に同一」では、受付窓口（A12）は外れ、受付と受注受付をめぐる');
});

test('複数のセルを選んでいると、その範囲の中だけをめぐり、選んだ範囲はそのままアクティブなセルが動く', async t => {
  const x = await env.open(t, book);
  await x.select('B5:D7');
  await openFind(x, 'x');
  const seen = [];
  for (let i = 0; i < 4; i++) { await x.press('Enter'); seen.push(await x.activeCell()); }
  assert.deepEqual(seen, ['D5', 'C6', 'B7', 'B5'], 'Excel の測定と同じ順。範囲の外の A6・E7・A8 は見つけない');
  assert.equal(await x.selection(), 'B5:D7', '選んだ範囲は外さない');
});

test('「すべて検索」は、次を検索で見つかる順に一致するセルを一覧にして件数を示し、一覧の行を押すとそのセルへ移る', async t => {
  const x = await env.open(t, book);
  await x.clickCell('C6');
  await openFind(x, 'x');
  await x.click('#find-all');
  const d = await dialog(x);
  assert.equal(d.status, '7 件のセルが見つかりました');
  assert.deepEqual(d.rows.map(r => r[1]), ['$B$7', '$E$7', '$A$8', '$B$5', '$D$5', '$A$6', '$C$6'], 'C6 の次から、ひと回り');
  assert.deepEqual(d.rows[0], ['Sheet1', '$B$7', 'xB7', ''], 'シート・セル・値・数式');
  assert.equal(await x.nameBox(), 'B7', '一覧の最初のセルを選ぶ');
  await x.click('#find-results tbody tr:nth-child(4)');
  assert.equal(await x.nameBox(), 'B5');
  assert.equal((await dialog(x)).current, 3, '押した行に印が付く');
  await x.press('ArrowDown');
  assert.equal(await x.nameBox(), 'D5', '一覧では ↓ で次の行へ');
  await x.press('Enter');
  assert.equal(await x.nameBox(), 'A6', '一覧を選んだ後の Enter も、次を検索');
  assert.equal((await dialog(x)).current, 5, '次を検索で移ったセルにも、一覧の印が付く');
  assert.equal((await dialog(x)).status, '7 件のセルが見つかりました', '一覧を出している間は、件数を残す');
  await x.setControl('find-text', 'xD5');
  assert.equal((await dialog(x)).rows.length, 0, '探す文字を変えると、古い一覧は消える');
  await x.click('#find-all');
  assert.deepEqual((await dialog(x)).rows, [['Sheet1', '$D$5', 'xD5', '']]);
});

test('検索場所「ブック」では、ほかのシートも順にめぐり、見つかったシートを開く', async t => {
  const two = blankBook({sheet: {cells: {B2: text('部品A')}}});
  two.sheets.push({id: 'sub', name: '予備', rows: 10, cols: 5, cells: {C3: text('部品B')}, merges: [], rowHeights: [], colWidths: []});
  const x = await env.open(t, two);
  await openFind(x, '部品');
  await x.press('Enter');
  await x.press('Enter');
  assert.equal(await x.nameBox(), 'B2', 'シートの中だけ（既定）では、Sheet1 の B2 をめぐる');
  await x.click('#find-toggle');
  await x.setControl('find-within', 'book');
  await x.click('#find-next');
  assert.equal(await x.nameBox(), 'C3');
  assert.equal(await x.evaluate(() => document.querySelector('#sheet-tabs [data-sheet="sub"]').getAttribute('aria-selected')), 'true', '予備のシートに移る');
  assert.equal(await x.status(), '「部品」を 予備!C3 に見つけました');
  await x.click('#find-next');
  assert.equal(await x.nameBox(), 'B2');
  assert.equal(await x.evaluate(() => document.querySelector('#sheet-tabs [data-sheet="main"]').getAttribute('aria-selected')), 'true', 'Sheet1 に戻る');
  await x.click('#find-all');
  assert.deepEqual((await dialog(x)).rows.map(r => r.slice(0, 2)), [['予備', '$C$3'], ['Sheet1', '$B$2']]);
});

test('Esc でダイアログを閉じてシートに戻り、閉じた後も Shift+F4 で続けて次を検索する', async t => {
  const x = await env.open(t, book);
  await openFind(x, 'x');
  await x.press('Enter');
  await x.press('Escape');
  assert.equal((await dialog(x)).open, false);
  assert.equal(await x.activeElement(), 'cell-editor', 'シートに戻る');
  assert.deepEqual(await nexts(x, 2, 'Shift+F4'), ['D5', 'A6']);
  await openFind(x);
  assert.equal(await x.evaluate(() => document.getElementById('find-text').value), 'x', '開き直すと、前に探した文字が入っている');
  assert.equal(await x.evaluate(() => { const i = document.getElementById('find-text'); return i.selectionStart === 0 && i.selectionEnd === i.value.length; }), true, 'すぐに打ち直せるよう選ばれている');
});

// 置換（Ctrl+H）。置き換えた後のセルは、デスクトップ版Excel 2021の Range.Replace で測った結果に合わせてある
// （core.test.cjs の置換のテストで、測った結果と照らしている）。
const replaceBook = blankBook({sheet: {cells: {
  ...grid,
  B1: {t: 'n', v: 30000, s: {numFmt: '¥#,##0'}}, C1: {t: 'n', v: 0.125, s: {numFmt: '0.00%'}}, D1: {t: 'n', v: 46023, s: {numFmt: 'yyyy/mm/dd'}},
  E1: {t: 'f', f: '=ROUNDDOWN(B1*0.1,0)'}, L1: text('00123'), A10: text('受付'), A11: text('受注受付'), A12: text('受付窓口'),
}}});
async function openReplace(x, what, by) {
  await x.press('Control+h');
  await x.waitFor(() => document.getElementById('find-dialog').open && document.activeElement?.id === 'find-text', {message: '置換のダイアログ'});
  if (what !== undefined) await x.type(what);
  if (by !== undefined) await x.setControl('replace-text', by);
}
const tabs = x => x.evaluate(() => ({find: document.getElementById('find-tab-find').getAttribute('aria-selected'), replace: document.getElementById('find-tab-replace').getAttribute('aria-selected'),
  replaceRow: !document.getElementById('replace-row').hidden, look: document.getElementById('find-look').value, lookDisabled: document.getElementById('find-look').disabled}));

test('Ctrl+H は置換のタブで開き、「置換」は、アクティブなセルが一致すれば置き換えてから次の一致へ移り、一致しなければ次の一致へ移るだけ', async t => {
  const x = await env.open(t, replaceBook);
  await openReplace(x, '受付', '窓口');
  assert.deepEqual(await tabs(x), {find: 'false', replace: 'true', replaceRow: true, look: 'formulas', lookDisabled: true}, '置換の検索対象は「数式」だけ');
  await x.click('#replace-one');
  assert.deepEqual([await x.nameBox(), await x.text('A10')], ['A10', '受付'], 'A1 は一致しないので、置き換えずに次の一致へ');
  await x.click('#replace-one');
  assert.deepEqual([await x.text('A10'), await x.nameBox()], ['窓口', 'A11'], 'A10 を置き換えて、次の一致へ');
  await x.click('#replace-one');
  assert.deepEqual([await x.text('A11'), await x.nameBox()], ['受注窓口', 'A12']);
  await x.press('Escape');
  await x.press('Control+z');
  assert.equal(await x.text('A11'), '受注受付', '1回の置換は、1回の「元に戻す」で戻る');
  assert.equal(await x.text('A10'), '窓口');
});

test('「すべて置換」は、シートの一致するセル（範囲を選んでいればその中）をまとめて置き換えて件数を示し、1回の「元に戻す」で戻る', async t => {
  const x = await env.open(t, replaceBook);
  await openReplace(x, 'x', 'y');
  await x.click('#replace-all');
  assert.equal((await dialog(x)).status, 'すべて完了しました。7 件を置換しました。');
  assert.deepEqual(await Promise.all(['B5', 'A8'].map(a => x.text(a))), ['yB5', 'yA8']);
  await x.press('Escape');
  await x.press('Control+z');
  assert.deepEqual(await Promise.all(['B5', 'A8'].map(a => x.text(a))), ['xB5', 'xA8'], '7 つのセルが、1回で元に戻る');
  await x.select('B5:D7');
  await openReplace(x);
  await x.click('#replace-all');
  assert.equal((await dialog(x)).status, 'すべて完了しました。4 件を置換しました。', '選んだ B5:D7 の中の 4 つだけ');
  assert.deepEqual(await Promise.all(['B5', 'A6'].map(a => x.text(a))), ['yB5', 'xA6']);
});

test('置換は数式バーの文字を置き換え、入力し直したのと同じ型になる（数値・日付・割合・数式は数のまま。先頭が0の文字は文字のまま）', async t => {
  const x = await env.open(t, replaceBook);
  for (const [what, by] of [['30000', '40000'], ['2026', '2027'], ['12.5', '15'], ['0.1', '0.08']]) {
    await openReplace(x);
    await x.setControl('find-text', what);
    await x.setControl('replace-text', by);
    await x.click('#replace-all');
    assert.equal((await dialog(x)).status, 'すべて完了しました。1 件を置換しました。', what);
  }
  assert.deepEqual(await Promise.all(['B1', 'D1', 'C1', 'E1'].map(a => x.text(a))), ['¥40,000', '2027/01/01', '15.00%', '3200'],
    '¥30,000 は ¥40,000（数値）、日付は 2027/01/01、12.50% は 15.00%、数式は 0.08 倍になって計算し直す');
  const cells = await x.cells();
  assert.deepEqual([cells.B1.v, cells.D1.v, cells.C1.v, cells.E1.f], [40000, 46388, 0.15, '=ROUNDDOWN(B1*0.08,0)']);
  await x.select('L1'); // ダイアログが L1 の上にあるので、名前ボックスで選ぶ
  await openReplace(x);
  await x.setControl('find-text', '1');
  await x.setControl('replace-text', '9');
  await x.click('#replace-one');
  assert.deepEqual((await x.cells()).L1, {t: 's', v: '00923'}, '文字の 00123 は、文字の 00923 のまま（Excelは数値 923 にする）');
});

test('数式として読めない式になる置換はせず、そのセルを知らせる', async t => {
  const x = await env.open(t, replaceBook);
  await openReplace(x, ')', '');
  await x.click('#replace-all');
  assert.equal((await dialog(x)).status, 'E1 は、置換すると数式として読めない式になるので、置換しませんでした');
  assert.equal((await x.cells()).E1.f, '=ROUNDDOWN(B1*0.1,0)');
});

test('リボンの「置換」と「検索」、ダイアログのタブで、置換と検索を行き来でき、検索の検索対象は前の選択に戻る', async t => {
  const x = await env.open(t, replaceBook);
  await x.action('find');
  await x.click('#find-toggle');
  await x.setControl('find-look', 'values');
  await x.action('replace');
  assert.deepEqual(await tabs(x), {find: 'false', replace: 'true', replaceRow: true, look: 'formulas', lookDisabled: true});
  await x.click('#find-tab-find');
  assert.deepEqual(await tabs(x), {find: 'true', replace: 'false', replaceRow: false, look: 'values', lookDisabled: false}, '検索に戻ると「値」に戻る');
  await x.press('Control+h');
  assert.equal((await tabs(x)).replace, 'true', 'ダイアログの中でも Ctrl+H で置換のタブへ');
});

// ダイアログを閉じると、その場でシートにフォーカスが戻る。ダイアログの close イベントは後から（測ると約15ミリ秒後に）届くので、
// そこでフォーカスを戻すと、閉じた直後に選んだ名前ボックスからフォーカスを奪い、打った範囲がセルに入ってしまう。
test('ダイアログは閉じたその場でシートにフォーカスを返し、閉じた直後に選んだ名前ボックスからフォーカスを奪わない', async t => {
  const x = await env.open(t, replaceBook);
  await x.click('[data-tab="help"]');
  await x.click('#help-open');
  await x.waitDialog('help-dialog');
  const focused = await x.evaluate(async () => {
    document.getElementById('help-dialog').close();
    await Promise.resolve();
    await Promise.resolve();
    return document.activeElement?.id;
  });
  assert.equal(focused, 'cell-editor', '閉じ終えた時点でシートにフォーカスがある（後から届く close イベントを待たない）');
  await openReplace(x, 'x', 'y');
  await x.press('Escape');
  await x.select('B5:D7');
  await new Promise(resolve => setTimeout(resolve, 200));
  assert.equal(await x.selection(), 'B5:D7', '置換を閉じた直後に名前ボックスに打った範囲が選ばれる');
  assert.equal(await x.text('A1'), '', '範囲の文字がセルに入っていない');
  await openReplace(x);
  await x.click('#replace-all');
  assert.equal((await dialog(x)).status, 'すべて完了しました。4 件を置換しました。', '選んだ範囲の中だけを置き換える');
});
