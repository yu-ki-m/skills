// リボンの一覧・フォントサイズ・クリア、Ctrl のショートカット、右クリックメニューを Excel と同じにする。
// 一覧は人と同じく、開いて矢印キーと Enter で選ぶ（値を書き込んでイベントを送ることはしない）。
import assert from 'node:assert/strict';
import {createRequire} from 'node:module';
import {join} from 'node:path';
import {test} from 'node:test';
import {useBrowser} from './lib/app.mjs';
import {blankBook, SKILL_ROOT} from './lib/workbook.mjs';
import {readXlsx} from './lib/xlsx.mjs';
import {choose} from './lib/ribbon.mjs';

const env = useBrowser();
const {toXlsx} = createRequire(import.meta.url)(join(SKILL_ROOT, 'scripts', 'xlsx.cjs'));
const pause = ms => new Promise(r => setTimeout(r, ms));
const cells = async x => (await x.state()).sheet().cells;
/** A key the harness's press does not name (F10, the menu key, + of the number pad), sent as the keyboard sends it. */
async function rawKey(x, {key, code = '', keyCode = 0, modifiers = 0}) {
  const p = x.page, mods = [[2, 'Control', 'ControlLeft', 17], [8, 'Shift', 'ShiftLeft', 16]].filter(([bit]) => modifiers & bit);
  let m = 0;
  for (const [bit, k, c, kc] of mods) { m |= bit; await p.send('Input.dispatchKeyEvent', {type: 'rawKeyDown', key: k, code: c, windowsVirtualKeyCode: kc, modifiers: m}); }
  const base = {key, code, windowsVirtualKeyCode: keyCode, nativeVirtualKeyCode: keyCode, modifiers};
  await p.send('Input.dispatchKeyEvent', {...base, type: 'rawKeyDown'});
  await p.send('Input.dispatchKeyEvent', {...base, type: 'keyUp'});
  for (const [bit, k, c, kc] of mods.reverse()) { m &= ~bit; await p.send('Input.dispatchKeyEvent', {type: 'keyUp', key: k, code: c, windowsVirtualKeyCode: kc, modifiers: m}); }
  await pause(100);
}
const menuItems = x => x.evaluate(() => { const m = document.getElementById('context-menu'); return m.hidden ? null : [...m.querySelectorAll('button:not([hidden])')].map(b => b.textContent.split('　')[0]); });

test('リボンの一覧でアクティブセルと同じ値を選んでも、選んだ範囲のすべてのセルに付く（Excelと同じ）', async t => {
  const x = await env.open(t, blankBook({sheet: {cells: {A1: {t: 's', v: 'a'}, B1: {t: 's', v: 'b', s: {font: 'Meiryo', size: 16, align: 'center', valign: 'top', numFmt: '0.00'}}}}}));
  await x.select('A1:B1');                       // the active cell A1 shows Yu Gothic, 11, 標準配置, 上下中央, 標準
  await choose(x, 'font', 'Yu Gothic');
  await x.typeInto('#font-size', '11', {leave: 'Enter'});
  await choose(x, 'align', 'general');
  await choose(x, 'valign', 'middle');
  await choose(x, 'number-format', 'General');
  const b1 = (await cells(x)).B1;
  assert.equal(b1.s, undefined, 'B1 のフォント・サイズ・配置・表示形式が、選んだ既定の値になる（既定と同じなので何も持たない）');
  assert.equal(await x.value('font'), 'Yu Gothic', '一覧の表示はそのまま');
});

test('一覧にないフォントは、フォントの欄にその名前を示す', async t => {
  const x = await env.open(t, blankBook({sheet: {cells: {A1: {t: 's', v: 'x', s: {font: 'Meiryo UI'}}, A2: {t: 's', v: 'y'}}}}));
  await x.clickCell('A1');
  const shown = () => x.evaluate(() => { const s = document.getElementById('font'); return s.options[s.selectedIndex].text; });
  assert.equal(await shown(), 'Meiryo UI');
  await x.clickCell('A2');
  assert.equal(await shown(), 'Yu Gothic');
  await x.clickCell('A1');
  await choose(x, 'font', 'Meiryo');
  assert.equal((await cells(x)).A1.s.font, 'Meiryo', '一覧から選び直せる');
});

test('フォントサイズは Excel と同じく 1〜409 を 0.5 刻みで受け付け、それ以外は理由を知らせる', async t => {
  const x = await env.open(t, blankBook({sheet: {cells: {A1: {t: 's', v: 'a'}}}}));
  const got = [];
  for (const v of ['1', '5', '100', '409', '10.3']) {
    await x.clickCell('A1');
    await x.typeInto('#font-size', v, {leave: 'Enter'});
    assert.equal(await x.dialog(), null, v + 'pt はそのまま受け付ける');
    got.push((await cells(x)).A1.s.size);
  }
  assert.deepEqual(got, [1, 5, 100, 409, 10.5], '10.3 は 0.5 刻みの 10.5');
  for (const v of ['0', '410']) {
    await x.clickCell('A1');
    await x.typeInto('#font-size', v, {leave: 'Enter'});
    const d = await x.dialog();
    assert.equal(d?.body, 'フォントサイズは 1〜409 の数で指定してください。', v);
    await x.answer('ok');
  }
  assert.equal((await cells(x)).A1.s.size, 10.5, '受け付けなかったときは変えない');
  await x.clickCell('A1');
  await x.typeInto('#font-size', '409', {leave: 'Enter'});
  assert.equal(readXlsx(toXlsx((await x.state()).book).bytes).sheets[0].cells.A1.style.font.size, 409, 'xlsx にも 409pt で書く');
});

test('閉じた罫線の一覧で↓を押しても罫線は引かれず、一覧が開いて、選んで Enter を押したときに引く', async t => {
  const x = await env.open(t, blankBook());
  await x.select('B3:C4');
  await x.click('#border');                     // opens the list
  await pause(150);
  await x.press('Escape');                      // closes it; the focus stays on the list
  await x.press('ArrowDown');                   // opens it again, draws nothing
  await pause(150);
  // (Read from the page without moving the focus, which would close the list.)
  assert.deepEqual(await x.evaluate(() => [document.getElementById('border').matches(':open'), document.getElementById('cell-B3').style.borderTop]), [true, ''], '↓ だけでは格子を引かず、一覧が開く');
  for (const key of ['ArrowDown', 'ArrowDown', 'Enter']) { await x.press(key); await pause(100); }
  const c = await cells(x), L = '1px solid #808080';
  assert.deepEqual([c.B3?.s?.borderTop, c.B3?.s?.borderRight, c.C4?.s?.borderBottom], [L, undefined, L], '一覧の中を↓で進んで Enter で選んだ「外枠」を引く');
});

test('Ctrl+2・3・4・5 で太字・斜体・下線・取り消し線を切り替える（Excelのショートカット）', async t => {
  const x = await env.open(t, blankBook({sheet: {cells: {A1: {t: 's', v: 'a'}}}}));
  await x.clickCell('A1');
  for (const k of ['2', '3', '4', '5']) await x.press('Control+' + k);
  assert.deepEqual((await cells(x)).A1.s, {bold: true, italic: true, underline: true, strike: true});
  await x.press('Control+5');
  assert.equal((await cells(x)).A1.s.strike, undefined, 'もう一度押すと外れる');
  assert.equal(await x.editing(), false);
});

test('Ctrl++ と Ctrl+- は、行全体なら行、列全体なら列を挿入・削除し、セルの範囲ならどちらかを聞く', async t => {
  const x = await env.open(t, blankBook({sheet: {rows: 30, cols: 12, cells: {D4: {t: 's', v: 'd4'}}}}));
  const plus = () => rawKey(x, {key: '+', code: 'NumpadAdd', keyCode: 107, modifiers: 2});
  const minus = () => rawKey(x, {key: '-', code: 'Minus', keyCode: 189, modifiers: 2});
  const size = async () => { const s = (await x.state()).sheet(); return [s.rows, s.cols]; };
  await x.click('#grid th[data-row="2"]');
  await plus();
  assert.deepEqual(await size(), [31, 12], '行全体を選んで Ctrl++ で行を挿入');
  await minus();
  assert.deepEqual(await size(), [30, 12], 'Ctrl+- で行を削除');
  await x.click('#grid thead th[data-col="1"]');
  await plus();
  assert.deepEqual(await size(), [30, 13], '列全体なら列');
  await minus();
  assert.deepEqual(await size(), [30, 12]);
  await x.clickCell('B2');
  await plus();
  const d = await x.dialog();
  assert.equal(d?.title, '挿入', 'セルの範囲では、行全体か列全体かを聞く');
  await x.click('#choice-dialog input[value="col"]');
  await x.click('#choice-dialog button[value="ok"]');
  await pause(100);
  assert.deepEqual(await size(), [30, 13], '列全体を選んだので列を挿入');
  assert.equal(Object.entries((await cells(x))).find(([, c]) => c.v === 'd4')[0], 'E4');
});

test('リボンの「クリア」は、すべてクリア・書式のクリア・数式と値のクリアを選べる（Excelで実測した動き）', async t => {
  const L = '1px solid #000000';
  const x = await env.open(t, blankBook({sheet: {cells: {
    A1: {t: 's', v: 'all', s: {bold: true, fill: '#ffff00'}, link: 'https://example.com/'}, A3: {t: 'n', v: 3, s: {numFmt: '0.00', borderBottom: L}},
    A5: {t: 's', v: 'value', s: {italic: true}}, C1: {t: 's', v: '結合'},
  }, merges: [{r1: 0, c1: 2, r2: 0, c2: 3}]}}));
  const clearWith = async (range, label) => { await x.select(range); await x.click('#ribbon-home [data-action="clear-menu"]'); await x.clickMenuItem(label); };
  await clearWith('A1:D1', 'すべてクリア');
  let c = await cells(x), s = (await x.state()).sheet();
  assert.deepEqual([c.A1, c.C1, s.merges], [undefined, undefined, []], '値・書式・リンクと結合がなくなる');
  await clearWith('A3', '書式のクリア');
  c = await cells(x);
  assert.deepEqual(c.A3, {t: 'n', v: 3}, '値は残り、書式（表示形式・罫線）がなくなる');
  await clearWith('A5', '数式と値のクリア');
  c = await cells(x);
  assert.deepEqual(c.A5, {t: 's', v: '', s: {italic: true}}, '値だけがなくなり、書式は残る');
});

test('右クリックメニューは、セル・行見出し・列見出しで Excel と同じ項目になり、行見出しの「挿入」は行だけを挿入する', async t => {
  const x = await env.open(t, blankBook({sheet: {rows: 30, cols: 12, cells: {D4: {t: 's', v: 'd4'}}}}));
  await x.rightClickCell('C3');
  assert.deepEqual(await menuItems(x), ['切り取り', 'コピー', 'Markdown の表としてコピー', '貼り付け', '挿入...', '削除...', '数式と値のクリア', 'リンク']);
  await x.press('Escape');
  await x.click('#grid th[data-row="3"]', {button: 'right'});
  assert.deepEqual(await menuItems(x), ['切り取り', 'コピー', 'Markdown の表としてコピー', '貼り付け', '挿入', '削除', '数式と値のクリア', '行の高さ...']);
  await x.click('#context-menu [data-action="insert-row"]');
  let s = (await x.state()).sheet();
  assert.deepEqual([s.rows, s.cols, Object.entries(s.cells).find(([, c]) => c.v === 'd4')[0]], [31, 12, 'D5'], '行だけが入る（列は増えない）');
  await x.click('#grid thead th[data-col="2"]', {button: 'right'});
  assert.deepEqual(await menuItems(x), ['切り取り', 'コピー', 'Markdown の表としてコピー', '貼り付け', '挿入', '削除', '数式と値のクリア', '列の幅...']);
  await x.click('#context-menu [data-action="col-width"]');
  await x.answer('ok', '150');
  await x.click('#grid th[data-row="1"]', {button: 'right'});
  await x.click('#context-menu [data-action="row-height"]');
  await x.answer('ok', '40');
  s = (await x.state()).sheet();
  assert.deepEqual([s.colWidths[2], s.rowHeights[1]], [150, 40], '列の幅... と 行の高さ... で大きさを変える');
});

test('Shift+F10 とアプリケーションキーで、選んだセルの右クリックメニューを開き、↓ と Enter で選び、Esc で閉じる', async t => {
  const x = await env.open(t, blankBook({sheet: {cells: {B2: {t: 's', v: 'b2', s: {bold: true}}}}}));
  await x.clickCell('B2');
  await rawKey(x, {key: 'F10', code: 'F10', keyCode: 121, modifiers: 8});
  assert.equal((await menuItems(x))?.[0], '切り取り', 'Shift+F10 で開く');
  assert.equal(await x.evaluate(() => document.activeElement.textContent.split('　')[0]), '切り取り', '最初の項目が選ばれている');
  await x.press('Escape');
  assert.equal(await menuItems(x), null, 'Esc で閉じる');
  await rawKey(x, {key: 'ContextMenu', code: 'ContextMenu', keyCode: 93});
  assert.notEqual(await menuItems(x), null, 'アプリケーションキーでも開く');
  for (let i = 0; i < 6; i++) await x.press('ArrowDown');     // 切り取り → … → 数式と値のクリア
  assert.equal(await x.evaluate(() => document.activeElement.textContent), '数式と値のクリア');
  await x.press('Enter');
  assert.deepEqual((await cells(x)).B2, {t: 's', v: '', s: {bold: true}}, 'Enter で選んだ項目（数式と値のクリア）を行う');
  assert.equal(await menuItems(x), null);
});

// 狭いウィンドウのリボン：グループは縮めない（縮めると「貼り付け」が1文字ずつ縦に折り返された）。1024px ではどのタブも収まり、
// それより狭いと、文字を崩さずにリボンを横にスクロールする。
test('1024px の幅のウィンドウでも、リボンのどのタブも収まり、ボタンの文字は崩れない', async t => {
  const x = await env.open(t, blankBook({}));
  const labels = () => x.evaluate(() => {
    const ribbon = [...document.querySelectorAll('.ribbon')].find(r => !r.hidden);
    const lines = el => { const range = document.createRange(); range.selectNodeContents(el); return new Set([...range.getClientRects()].map(r => Math.round(r.top))).size; };
    return {fits: ribbon.scrollWidth <= ribbon.clientWidth, broken: [...ribbon.querySelectorAll('button')].filter(b => b.offsetParent && b.textContent.trim().length > 1)
      .filter(b => lines(b) > (b.textContent.trim().length > 6 ? 2 : 1)).map(b => b.textContent.trim())};
  });
  await x.page.send('Emulation.setDeviceMetricsOverride', {width: 1024, height: 768, deviceScaleFactor: 1, mobile: false});
  for (const tab of ['home', 'insert', 'cells']) {
    await x.click(`[data-tab="${tab}"]`);
    assert.deepEqual(await labels(x), {fits: true, broken: []}, tab + ' のタブ（1024px）');
  }
  await x.page.send('Emulation.setDeviceMetricsOverride', {width: 900, height: 768, deviceScaleFactor: 1, mobile: false});
  await x.click('[data-tab="home"]');
  const narrow = await labels(x);
  assert.deepEqual(narrow.broken, [], '900px でも文字は崩れない（足りない分は横にスクロールする）');
  assert.equal(narrow.fits, false, '900px ではホームのタブは収まらず、横にスクロールできる');
  await x.page.send('Emulation.clearDeviceMetricsOverride');
});
