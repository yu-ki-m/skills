// シート：見出しの右クリックメニュー（挿入・削除・名前の変更・移動またはコピー）、見出しのドラッグでの並べ替え、＋の位置と名前、
// シートごとの選択位置・スクロール位置・倍率、見出しのスクロール（‹ › ☰）、Ctrl+Alt+PageDown、シート名の規則、
// 見ただけでは「編集あり」にならないこと。拡大・縮小で見える位置は ui-zoom に、名前の変更の基本は ui-structure にある。
import assert from 'node:assert/strict';
import {copyFileSync, writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {test} from 'node:test';
import {useBrowser} from './lib/app.mjs';
import {scrollBy} from './lib/view.mjs';
import {Core, embeddedBook, removeDir, runBuild, tempDir} from './lib/workbook.mjs';

const env = useBrowser();

/** n sheets s1..sn (One, Two, Three for three), each with its number in A1 unless empty lists it. */
const sheetsBook = (n = 3, {rows = 60, cols = 20, empty = [], ...rest} = {}) => ({
  schema: 'excel-html-workbook/v1', id: 'sheets-test', revision: 'draft', title: 'シート', activeSheet: 's1', ...rest,
  sheets: Array.from({length: n}, (_, i) => ({id: 's' + (i + 1), name: n <= 3 ? ['One', 'Two', 'Three'][i] : '集計シート' + (i + 1), rows, cols,
    cells: empty.includes('s' + (i + 1)) ? {} : {A1: {t: 's', v: 'sheet ' + (i + 1)}}, merges: [], rowHeights: [], colWidths: []})),
});
/** The tabs as shown, the sheet in view marked with *. */
const tabs = x => x.evaluate(() => [...document.querySelectorAll('#sheet-tabs [data-sheet]')].map(b => b.textContent + (b.getAttribute('aria-selected') === 'true' ? '*' : '')));
const tab = id => `#sheet-tabs [data-sheet="${id}"]`;
/** Right-clicks a sheet's tab and returns the labels of the menu that opens. */
async function tabMenu(x, id) {
  await x.click(tab(id), {button: 'right'});
  await x.waitFor(() => !document.getElementById('popup-menu').hidden, {message: 'シート見出しのメニュー'});
  return x.evaluate(() => [...document.querySelectorAll('#popup-menu button')].map(b => b.querySelector('.label').textContent + (b.disabled ? '（使えない）' : '')));
}
/** Presses OK (or キャンセル) in the 移動またはコピー dialog; the page acts as it closes, before its close event, waited for here. */
async function closeMoveDialog(x, button = 'ok') {
  await x.evaluate(() => { window.__moveClosed = false; document.getElementById('move-dialog').addEventListener('close', () => setTimeout(() => { window.__moveClosed = true; }), {once: true}); });
  await x.click(`#move-dialog button[value="${button}"]`);
  await x.waitFor(() => window.__moveClosed, {message: '移動またはコピーのダイアログの答えの処理'});
}
const zoomShown = x => x.textOf('#zoom-label');
const scrollTop = x => x.evaluate(() => document.getElementById('viewport').scrollTop);
/** The mouse wheel at the middle of the cell, as a person turns it (deltaY < 0 away from the person), with modifiers (2: Ctrl). */
async function wheel(x, addr, deltaY, modifiers = 0) {
  const p = await x.point(await x.cellSelector(addr));
  await x.page.send('Input.dispatchMouseEvent', {type: 'mouseMoved', x: p.x, y: p.y, modifiers});
  await x.page.send('Input.dispatchMouseEvent', {type: 'mouseWheel', x: p.x, y: p.y, deltaX: 0, deltaY, modifiers});
  await x.frames();
}
const beforeUnloadBlocked = x => x.evaluate(() => {
  const event = new Event('beforeunload', {cancelable: true});
  window.dispatchEvent(event);
  return event.defaultPrevented;
});

test('シート見出しの右クリックで、そのシートを開いてメニューを出し、挿入は左に新しいシートを入れ、削除は中身のあるシートだけ確かめる（どれも元に戻せる）', async t => {
  const x = await env.open(t, sheetsBook(3, {empty: ['s3']}));
  assert.deepEqual(await tabMenu(x, 's2'), ['挿入', '削除', '名前の変更', '移動またはコピー...'], 'Excel の見出しのメニューの、シートを変える項目');
  assert.deepEqual(await tabs(x), ['One', 'Two*', 'Three'], '右クリックした見出しのシートが開く（Excel と同じ）');
  await x.clickMenuItem('挿入');
  assert.deepEqual(await tabs(x), ['One', 'Sheet1*', 'Two', 'Three'], 'Excel の「挿入」と同じく、そのシートの左に入れて開く');
  assert.equal(await x.activeCell(), 'A1');
  await x.press('Control+z');
  assert.deepEqual(await tabs(x), ['One', 'Two*', 'Three'], '挿入を元に戻す');

  await tabMenu(x, 's3');
  await x.clickMenuItem('削除');
  assert.equal(await x.dialog(), null, '空のシートは確かめずに削除する（Excel と同じ）');
  assert.deepEqual(await tabs(x), ['One', 'Two*'], '最後のシートを削除すると、左のシートを開く');
  await x.press('Control+z');
  assert.deepEqual(await tabs(x), ['One', 'Two', 'Three*'], '削除を元に戻すと、そのシートが戻って開く');

  await tabMenu(x, 's1');
  await x.clickMenuItem('削除');
  assert.deepEqual(await x.dialog(), {id: 'message-dialog', title: 'シートの削除', body: 'このシートは完全に削除されます。続けますか?', input: null}, '中身のあるシートは確かめる');
  await x.answer('cancel');
  assert.deepEqual(await tabs(x), ['One*', 'Two', 'Three'], 'キャンセルなら削除しない');
  await tabMenu(x, 's1');
  await x.clickMenuItem('削除');
  await x.answer('ok');
  assert.deepEqual(await tabs(x), ['Two*', 'Three'], '削除すると、右のシートを開く');
  assert.deepEqual((await x.state()).book.sheets.map(s => s.name), ['Two', 'Three']);
  await x.press('Control+z');
  assert.deepEqual(await tabs(x), ['One*', 'Two', 'Three']);
  assert.equal(await x.text('A1'), 'sheet 1', '元に戻すと中身も戻る');
});

test('リボンの「シートの挿入」は今のシートの左に入れ、「シートの削除」は今のシートを削除する（Excel のホームの挿入・削除と同じ）', async t => {
  const x = await env.open(t, sheetsBook(2));
  await x.click(tab('s2'));
  await x.action('insert-sheet');
  assert.deepEqual(await tabs(x), ['One', 'Sheet1*', 'Two']);
  assert.equal(await x.evaluate(() => { const r = document.getElementById('ribbon-cells'); return r.scrollWidth <= r.clientWidth; }), true, 'リボンは 1280px の幅に収まる');
  await x.action('delete-sheet');
  assert.equal(await x.dialog(), null, '空のシートは確かめずに削除する');
  assert.deepEqual(await tabs(x), ['One', 'Two*']);
  await x.action('delete-sheet');
  assert.equal((await x.dialog())?.body, 'このシートは完全に削除されます。続けますか?');
  await x.answer('ok');
  assert.deepEqual(await tabs(x), ['One*']);
  assert.equal(await x.evaluate(() => document.querySelector('#ribbon-cells [data-action="delete-sheet"]').disabled), true, '最後の1枚は削除できない');
  await x.press('Control+z');
  assert.deepEqual(await tabs(x), ['One', 'Two*']);
});

test('シートが1枚だけのときは、見出しのメニューの「削除」を使えない', async t => {
  const x = await env.open(t, sheetsBook(1));
  assert.deepEqual(await tabMenu(x, 's1'), ['挿入', '削除（使えない）', '名前の変更', '移動またはコピー...']);
  await x.press('Escape');
});

test('見出しのメニューの「名前の変更」で名前を変え、「移動またはコピー...」のダイアログで末尾へ移したりコピーを作ったりできる', async t => {
  const x = await env.open(t, sheetsBook(3));
  await x.enter('B1', '=Two!A1');
  await tabMenu(x, 's2');
  await x.clickMenuItem('名前の変更');
  assert.equal((await x.dialog())?.input, 'Two');
  await x.answer('ok', '集計');
  assert.deepEqual(await tabs(x), ['One', '集計*', 'Three']);
  assert.equal((await x.cells('s1')).B1.f, '=集計!A1', 'そのシートを指す数式も、新しい名前にする（Excel と同じ）');

  await tabMenu(x, 's1');
  await x.clickMenuItem('移動またはコピー...');
  await x.waitDialog('move-dialog');
  const list = () => x.evaluate(() => { const s = document.getElementById('move-before'); return {options: [...s.options].map(o => o.text), chosen: s.selectedOptions[0]?.text, focus: document.activeElement.id}; });
  assert.deepEqual(await list(), {options: ['One', '集計', 'Three', '(末尾へ移動)'], chosen: 'One', focus: 'move-before'}, 'Excel の「挿入先」の一覧。今のシートを選んでいる');
  await x.press('End');
  await closeMoveDialog(x);
  assert.deepEqual(await tabs(x), ['集計', 'Three', 'One*'], '末尾へ移す');
  assert.equal(await x.text('A1'), 'sheet 1');

  await tabMenu(x, 's1');
  await x.clickMenuItem('移動またはコピー...');
  await x.waitDialog('move-dialog');
  await x.click('#move-before option[value="0"]', {hitCheck: false});
  await x.click('#move-copy');
  await closeMoveDialog(x);
  assert.deepEqual(await tabs(x), ['One (2)*', '集計', 'Three', 'One'], 'コピーは Excel と同じく「名前 (2)」で、選んだシートの前に入れて開く');
  assert.equal(await x.text('A1'), 'sheet 1', 'コピーには同じ内容が入る');
  const state = await x.state();
  assert.deepEqual(state.book.sheets.map(s => s.name), ['One (2)', '集計', 'Three', 'One']);
  assert.notEqual(state.book.sheets[0].id, state.book.sheets[3].id, 'コピーは別のシート');
  await x.press('Control+z');
  await x.press('Control+z');
  assert.deepEqual(await tabs(x), ['One*', '集計', 'Three'], 'コピーと移動を1回ずつ元に戻す');
  await tabMenu(x, 's1');
  await x.clickMenuItem('移動またはコピー...');
  await x.waitDialog('move-dialog');
  await x.press('Escape');
  assert.equal(await x.dialog(), null);
  assert.deepEqual(await tabs(x), ['One*', '集計', 'Three'], 'Esc なら何も変えない');
});

test('シート見出しをドラッグすると、離す位置に▼の印を出してシートを並べ替え、Ctrl を押して離すとコピーする', async t => {
  const x = await env.open(t, sheetsBook(3));
  const box = id => x.evaluate(s => { const r = document.querySelector(s).getBoundingClientRect(); return {left: r.left, right: r.right, top: r.top, y: r.top + r.height / 2, x: r.left + r.width / 2}; }, tab(id));
  const three = await box('s3'), one = await box('s1');
  await x.page.mouse.move(three.x, three.y);
  await x.page.mouse.down(three.x, three.y);
  for (let i = 1; i <= 8; i++) await x.page.mouse.move(three.x + (one.left + 4 - three.x) * i / 8, three.y, {buttons: 1});
  const marker = await x.evaluate(() => { const m = document.getElementById('tab-marker'), r = m.getBoundingClientRect(); return {shown: !m.hidden, middle: r.left + r.width / 2}; });
  assert.equal(marker.shown, true, 'ドラッグ中は印を出す');
  assert.ok(Math.abs(marker.middle - one.left) <= 1, `印は One の見出しの左の端（${one.left}）にある: ${marker.middle}`);
  await x.page.mouse.up(one.left + 4, three.y);
  assert.deepEqual(await tabs(x), ['Three*', 'One', 'Two'], '離した所へ移し、移したシートを開く');
  assert.equal(await x.evaluate(() => document.getElementById('tab-marker').hidden), true, '離すと印は消える');
  assert.equal(await x.text('A1'), 'sheet 3');
  await x.press('Control+z');
  assert.deepEqual((await tabs(x)).map(s => s.replace('*', '')), ['One', 'Two', 'Three'], '並べ替えを元に戻す');

  const two = await box('s2'), last = await box('s3');
  await x.page.drag({x: two.x, y: two.y}, {x: last.right + 30, y: two.y}, {steps: 8, modifiers: 2});
  assert.deepEqual(await tabs(x), ['One', 'Two', 'Three', 'Two (2)*'], 'Ctrl を押して離すとコピーする');
  assert.equal(await x.text('A1'), 'sheet 2');
});

test('＋は今のシートの右に新しいシートを入れ、名前は Excel と同じく Sheet と、まだ使っていない番号で、番号は使い直さない', async t => {
  const x = await env.open(t, sheetsBook(3));
  for (let i = 0; i < 5; i++) await x.click('#zoom-in');
  assert.equal(await zoomShown(x), '150%');
  await x.click('#add-sheet');
  assert.deepEqual(await tabs(x), ['One', 'Sheet1*', 'Two', 'Three'], 'Excel 365 の「新しいシート」と同じく、今のシートの右に入れる');
  assert.equal(await zoomShown(x), '100%', '新しいシートは 100% で開く（Excel と同じ）');
  await x.click('#add-sheet');
  assert.deepEqual(await tabs(x), ['One', 'Sheet1', 'Sheet2*', 'Two', 'Three']);
  await tabMenu(x, (await x.state()).book.sheets[2].id);
  await x.clickMenuItem('削除');
  await x.click('#add-sheet');
  assert.deepEqual(await tabs(x), ['One', 'Sheet1', 'Two', 'Sheet3*', 'Three'], '削除すると右の Two が開き、その右に入る。削除したシートの番号は使い直さない（Excel と同じ）');
});

test('シートごとに選択範囲・アクティブセル・スクロール位置を覚え、切り替えて戻ると、そのとおりに開く', async t => {
  const x = await env.open(t, sheetsBook(3));
  await scrollBy(x, 400);
  const top = await scrollTop(x);
  assert.ok(top > 300, '前提: 下へスクロールした');
  const seen = await x.evaluate(() => { const v = document.getElementById('viewport').getBoundingClientRect(); return document.elementFromPoint(v.left + 300, v.top + 200).closest('td').id.slice(5); });
  await x.clickCell(seen);
  const [r, c] = Core.coord(seen);
  await x.clickCell(Core.addr(r + 2, c + 1), {shift: true});
  const one = {active: await x.activeCell(), range: await x.selection(), top: await scrollTop(x)};
  assert.notEqual(one.range, one.active, '前提: 範囲を選んだ');
  await x.click(tab('s2'));
  assert.deepEqual([await x.activeCell(), await scrollTop(x)], ['A1', 0], '初めて開くシートは A1 から');
  await x.clickCell('C4');
  await x.click(tab('s1'));
  assert.deepEqual({active: await x.activeCell(), range: await x.selection(), top: await scrollTop(x)}, one, 'Excel と同じく、選択範囲とスクロール位置が戻る');
  await x.press('Control+Alt+PageDown');
  assert.deepEqual([await x.activeCell(), await x.selection()], ['C4', 'C4'], 'もう1つのシートも、そのシートの選択で開く');
  const state = await x.state(), views = Object.fromEntries(state.book.sheets.map(s => [s.id, s.view]));
  assert.equal(state.book.view, undefined, 'ブック全体の表示（古い形）は書かない');
  assert.deepEqual(views.s2, {zoom: 100, active: [3, 2], selection: {r1: 3, c1: 2, r2: 3, c2: 2}, scrollTop: 0, scrollLeft: 0});
  assert.deepEqual([views.s1.active, views.s1.selection, views.s1.scrollTop], [[r, c], {r1: r, c1: c, r2: r + 2, c2: c + 1}, one.top], '状態テキストにも、シートごとの表示が入る');
  assert.deepEqual(views.s3, {zoom: 100, active: [0, 0], selection: {r1: 0, c1: 0, r2: 0, c2: 0}, scrollTop: 0, scrollLeft: 0}, '開かなかったシートは、開くときの表示');
});

test('状態テキストを build.py で反映したHTMLは、シートごとの選択位置・スクロール位置・倍率で開く', async t => {
  const dir = tempDir();
  t.after(() => removeDir(dir));
  const html = join(dir, 'シート.html');
  copyFileSync(env.build(sheetsBook(3)), html);
  const x = await env.open(t, html);
  await x.select('D30');
  await x.click(tab('s2'));
  for (let i = 0; i < 3; i++) await x.click('#zoom-out');
  await x.select('B5:C6');
  await x.click(tab('s1'));
  const top = await scrollTop(x);
  writeFileSync(join(dir, 'edits.txt'), (await x.state()).raw, 'utf8');
  const result = runBuild(['--base', html, '--state', join(dir, 'edits.txt')]);
  assert.equal(result.status, 0, result.stderr);
  const rebuilt = embeddedBook(html);
  assert.deepEqual(rebuilt.sheets.map(s => s.view.zoom), [100, 70, 100], 'ブックに、シートごとの表示が入る');
  const again = await env.open(t, html);
  assert.deepEqual([await again.activeCell(), await scrollTop(again), await zoomShown(again)], ['D30', top, '100%'], '開いていたシートの表示で開く');
  await again.click(tab('s2'));
  assert.deepEqual([await again.activeCell(), await again.selection(), await zoomShown(again)], ['B5', 'B5:C6', '70%'], 'もう1つのシートの表示も戻る');
});

test('ブックのシートに書いた表示（選択範囲だけ、倍率だけ）で、そのシートを開く', async t => {
  const book = sheetsBook(2);
  book.sheets[0].view = {selection: {r1: 2, c1: 1, r2: 3, c2: 2}};
  book.sheets[1].view = {zoom: 130};
  const x = await env.open(t, book);
  assert.deepEqual([await x.activeCell(), await x.selection(), await zoomShown(x)], ['B3', 'B3:C4', '100%'], 'アクティブセルを書かない選択範囲は、その左上がアクティブセル');
  await x.click(tab('s2'));
  assert.deepEqual([await x.activeCell(), await zoomShown(x)], ['A1', '130%']);
  assert.deepEqual((await x.state()).book.sheets[0].view, {zoom: 100, active: [2, 1], selection: {r1: 2, c1: 1, r2: 3, c2: 2}, scrollTop: 0, scrollLeft: 0});
});

test('倍率はシートごとで、元に戻す・やり直しでは変わらず、倍率の変更は元に戻す操作にならない', async t => {
  const x = await env.open(t, sheetsBook(3));
  await x.click('#zoom-in');
  assert.equal(await x.evaluate(() => document.querySelector('.ribbon [data-action="undo"]').disabled), true, '倍率を変えただけでは、元に戻すものはない（Excel と同じ）');
  await x.enter('B2', 'x');
  await x.click('#zoom-in');
  assert.equal(await zoomShown(x), '120%');
  await x.press('Control+z');
  assert.deepEqual([await x.text('B2'), await zoomShown(x)], ['', '120%'], '入力だけを元に戻し、倍率はそのまま');
  await x.press('Control+y');
  assert.deepEqual([await x.text('B2'), await zoomShown(x)], ['x', '120%'], 'やり直しでも倍率はそのまま');
  await x.click(tab('s2'));
  assert.equal(await zoomShown(x), '100%', '別のシートは、そのシートの倍率（Excel と同じ）');
  assert.equal(await x.evaluate(() => document.getElementById('sheet-surface').style.zoom), '1');
  await x.enter('C3', 'y');
  await x.click(tab('s1'));
  assert.equal(await zoomShown(x), '120%', '戻ると元の倍率');
  await x.press('Control+z');
  assert.deepEqual([(await tabs(x))[1], await x.text('C3'), await zoomShown(x)], ['Two*', '', '100%'], '別のシートの変更を元に戻すと、そのシートを、そのシートの倍率で開く');
  const state = await x.state();
  assert.deepEqual(state.book.sheets.map(s => s.view.zoom), [120, 100, 100], '状態テキストにはシートごとの倍率');
});

test('Ctrl+ホイールで、ページ全体ではなくシートを拡大・縮小する（1目盛り 15%）', async t => {
  const x = await env.open(t, sheetsBook(3));
  await x.evaluate(() => { window.__wheels = []; window.addEventListener('wheel', e => window.__wheels.push(e.defaultPrevented)); });
  await wheel(x, 'C5', -100, 2);
  assert.equal(await zoomShown(x), '115%', '奥へ回すと拡大');
  await wheel(x, 'C5', 100, 2);
  await wheel(x, 'C5', 100, 2);
  assert.equal(await zoomShown(x), '85%', '手前へ回すと縮小');
  assert.deepEqual(await x.evaluate(() => window.__wheels), [true, true, true], 'ブラウザーのページの拡大にはしない');
  await wheel(x, 'C5', 300);
  assert.equal(await zoomShown(x), '85%', 'Ctrl なしのホイールはスクロールだけ');
  assert.ok(await scrollTop(x) > 0);
});

test('10%刻みでない倍率（75%）でも、スライダーと表示は同じ倍率を示し、＋と－は次の10%へ進む（Excel と同じ）', async t => {
  const x = await env.open(t, sheetsBook(2, {view: {zoom: 75}}));
  assert.deepEqual([await x.value('zoom'), await zoomShown(x)], ['75', '75%']);
  await x.click('#zoom-in');
  assert.deepEqual([await x.value('zoom'), await zoomShown(x)], ['80', '80%']);
  await x.click('#zoom-out');
  await x.click('#zoom-out');
  assert.deepEqual([await x.value('zoom'), await zoomShown(x)], ['60', '60%']);
  await x.click(tab('s2'));
  assert.equal(await zoomShown(x), '75%', '古い形のブックの倍率は、どのシートにも使う（以前と同じに開く）');
});

test('ズームのスライダーを使った後も、矢印キーはセルを動かす（スライダーに残らない）', async t => {
  const x = await env.open(t, sheetsBook(1));
  await x.clickCell('B2');
  const s = await x.evaluate(() => { const r = document.getElementById('zoom').getBoundingClientRect(); return {x: r.left + r.width * 0.7, y: r.top + r.height / 2}; });
  await x.page.click(s);
  await x.frames();
  const z = await zoomShown(x);
  assert.notEqual(z, '100%', '前提: スライダーで倍率が変わった');
  await x.press('ArrowDown');
  assert.deepEqual([await x.activeCell(), await zoomShown(x)], ['B3', z]);
  assert.equal(await x.activeElement(), 'cell-editor', 'キーはセルへ');
});

test('シート見出しが多くても見出しの上にスクロールバーを出さず、‹ › で見出しをスクロールし、☰ の一覧からシートを選べる', async t => {
  const x = await env.open(t, sheetsBook(30, {rows: 20, cols: 8}));
  const strip = () => x.evaluate(() => { const b = document.getElementById('sheet-tabs'), q = b.getBoundingClientRect();
    return {bar: b.offsetHeight - b.clientHeight, left: b.scrollLeft, first: [...b.children].find(t => t.getBoundingClientRect().left >= q.left - 0.5)?.textContent,
      lastSeen: [...b.children].at(-1).getBoundingClientRect().right <= q.right + 0.5, prev: document.getElementById('sheet-prev').disabled, next: document.getElementById('sheet-next').disabled}; });
  let now = await strip();
  assert.equal(now.bar, 0, '見出しの上にスクロールバーがない');
  assert.deepEqual([now.first, now.prev, now.next, now.lastSeen], ['集計シート1', true, false, false], '前提: 見出しが収まらない');
  await x.click('#sheet-next');
  now = await strip();
  assert.deepEqual([now.first, now.prev], ['集計シート2', false], '› で見出しが1つずれる');
  assert.deepEqual(await tabs(x).then(t => t.find(s => s.endsWith('*'))), '集計シート1*', 'シートは切り替えない（Excel と同じ）');
  await x.click('#sheet-prev');
  assert.equal((await strip()).first, '集計シート1');
  await x.click('#sheet-next', {ctrl: true});
  now = await strip();
  assert.deepEqual([now.lastSeen, now.next], [true, true], 'Ctrl+クリックで最後の見出しまで');
  await x.click('#sheet-list');
  const items = await x.evaluate(() => [...document.querySelectorAll('#popup-menu button')].map(b => b.querySelector('.label').textContent + (b.getAttribute('aria-checked') === 'true' ? '*' : '')));
  assert.equal(items.length, 30);
  assert.equal(items[0], '集計シート1*', '一覧は全シートで、開いているシートに印');
  await x.click('#sheet-prev', {ctrl: true});
  await x.click('#sheet-list');
  // The list is taller than the window and scrolls, as a person scrolls it to the sheet.
  await x.evaluate(() => [...document.querySelectorAll('#popup-menu button')].find(b => b.textContent.includes('集計シート25')).scrollIntoView({block: 'nearest'}));
  await x.clickMenuItem('集計シート25');
  assert.equal(await x.text('A1'), 'sheet 25', '一覧で選んだシートを開く');
  const seen = await x.evaluate(() => { const b = document.getElementById('sheet-tabs'), q = b.getBoundingClientRect(), r = b.querySelector('[aria-selected="true"]').getBoundingClientRect(); return r.left >= q.left - 0.5 && r.right <= q.right + 0.5; });
  assert.equal(seen, true, '開いたシートの見出しが見えるまでスクロールする');
});

test('Ctrl+Alt+PageDown・Ctrl+Alt+PageUp で次・前のシートへ移り（Excel for the web）、Alt+PageDown は右へ1画面のまま', async t => {
  const x = await env.open(t, sheetsBook(3));
  await x.clickCell('B5');
  await x.press('Control+Alt+PageDown');
  assert.deepEqual([(await tabs(x))[1], await x.activeCell()], ['Two*', 'A1']);
  await x.press('Control+Alt+PageDown');
  await x.press('Control+Alt+PageDown');
  assert.equal((await tabs(x))[2], 'Three*', '最後のシートの先へは行かない');
  await x.press('Control+Alt+PageUp');
  await x.press('Control+Alt+PageUp');
  assert.deepEqual([(await tabs(x))[0], await x.activeCell()], ['One*', 'B5'], '戻ると元のアクティブセル');
  await x.press('Alt+PageDown');
  const moved = await x.activeCell();
  assert.match(moved, /^[C-Z]5$/, `Alt+PageDown は右へ1画面（${moved}）`);
  assert.equal((await tabs(x))[0], 'One*');
});

test('シートを見る・セルを選ぶ・拡大縮小する・スクロールするだけでは「編集あり」にならず、閉じるときも引き止めない（Excel の Saved と同じ）', async t => {
  const x = await env.open(t, sheetsBook(3));
  await x.clickCell('C5');
  await x.click(tab('s2'));
  await x.click('#zoom-in');
  await scrollBy(x, 200);
  await x.click(tab('s1'));
  await x.press('Control+Alt+PageDown');
  assert.equal(await x.textOf('#dirty-state'), '書き出し済み / 元の状態');
  assert.equal(await beforeUnloadBlocked(x), false);
  const state = await x.state();
  assert.equal(state.book.activeSheet, 's2', '状態テキストには、開いているシートと表示が入る');
  assert.equal(state.book.sheets[1].view.zoom, 110);
  await tabMenu(x, 's1');
  await x.clickMenuItem('移動またはコピー...');
  await x.waitDialog('move-dialog');
  await x.press('End');
  await closeMoveDialog(x);
  assert.equal(await x.textOf('#dirty-state'), '編集あり · AIへ書き出し', 'シートの並べ替えは編集（Excel でも Saved が False になる）');
  assert.equal(await beforeUnloadBlocked(x), true);
});

test('シート名は Excel と同じ規則で、使えない名前は Excel と同じ文で知らせ、名前の欄を開き直す', async t => {
  const x = await env.open(t, sheetsBook(3));
  const INVALID = '入力されたシートまたはグラフの名前が正しくありません。次の点を確認して修正してください。\n\n• 入力文字が 31 文字以内であること\n' +
    '• 次の使用できない文字が含まれていないこと: コロン (:)、円記号 (\\)、スラッシュ (/)、疑問符 (?)、アスタリスク (*)、左角かっこ ([)、右角かっこ (])\n' +
    '• 名前が空白でないこと\n• 名前の先頭と末尾がアポストロフィ (\') でないこと';
  const TAKEN = 'この名前は既に使用されています。別の名前を入力してください。';
  for (const [name, body] of [["'abc", INVALID], ["abc'", INVALID], ['a:b', INVALID], ['a[b]', INVALID], ['y'.repeat(32), INVALID], ['', INVALID],
    ['two', TAKEN], ['ＴＷＯ', TAKEN], ['履歴', '「履歴」 は予約語のため、シート名に使用できません。']]) {
    await x.page.dblclick(await x.point(tab('s1')));
    if (name) await x.answer('ok', name);
    else { await x.waitDialog('message-dialog'); await x.press('Backspace'); await x.answer('ok'); }
    const shown = await x.dialog();
    assert.deepEqual(shown && {title: shown.title, body: shown.body}, {title: 'シート名の変更', body}, `「${name}」は Excel と同じ文で断る（内部の検査の文を出さない）`);
    await x.answer('ok');
    assert.equal((await x.dialog())?.input, name, '名前の欄を、打った名前のまま開き直す');
    await x.answer('cancel');
  }
  assert.deepEqual((await x.state()).book.sheets.map(s => s.name), ['One', 'Two', 'Three'], 'どれも名前を変えない');
  for (const name of ["ab'c", '  ', 'History', 'x'.repeat(31), 'one']) {
    await x.page.dblclick(await x.point(tab('s1')));
    await x.answer('ok', name);
    assert.equal(await x.dialog(), null, `「${name}」は Excel でも使える`);
    assert.equal((await x.state()).book.sheets[0].name, name);
  }
});

test('シートが30枚のときの追加とコピーは、ページの上限を分かる言葉で知らせて行わない', async t => {
  const x = await env.open(t, sheetsBook(30, {rows: 10, cols: 5}));
  await x.click('#add-sheet');
  const shown = await x.dialog();
  assert.equal(shown?.body, 'このページのシートは30枚までです。シートを追加するには、使わないシートを削除してください。');
  assert.doesNotMatch(shown.body + shown.title, /ブック形式エラー|sheets/, '内部の検査の文を出さない');
  await x.answer('ok');
  assert.equal((await tabs(x)).length, 30);
});
