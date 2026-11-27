// 図形の2回目の点検で直したこと：文字の入力中のリボン、ページを離れるときの確認、Esc の後の入力、上下反転した図形の
// 文字、Alt+矢印の回転、グループの中のグループ化、アンカーの行の削除、Ctrl+D のずれ、入力直後の Ctrl+Z、図形のキー。
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {useBrowser} from './lib/app.mjs';
import {blankBook} from './lib/workbook.mjs';

const env = useBrowser();
const rect = (id, extra = {}) => ({id, shape: 'rect', r: 2, c: 1, x: 0, y: 0, w: 160, h: 60, text: 'ABC', ...extra});
const shapes = async x => (await x.state()).sheet().shapes;
const find = (list, id) => { for (const p of list) { if (p.id === id) return p; if (p.group) { const q = find(p.group, id); if (q) return q; } } return null; };
const choose = (x, id) => x.click(`[data-shape="${id}"] .shape-hit path`, {hitCheck: false});
const typing = x => x.evaluate(() => document.getElementById('shape-editor').classList.contains('typing'));

test('図形の文字の入力中にリボンの太字を押しても入力は続き、次の Backspace は文字を消す（図形は消えない）', async t => {
  const x = await env.open(t, blankBook({sheet: {shapes: [rect('a')]}}));
  await choose(x, 'a');
  await x.press('F2');
  await x.type('xyz');
  await x.click('[data-tab="home"]');
  assert.equal(await typing(x), true, 'タブを替えても入力は続く');
  await x.click('[data-style="bold"]');
  assert.equal(await typing(x), true, '太字を付けても入力は続く');
  await x.press('Backspace');
  await x.press('Escape');
  const a = find(await shapes(x), 'a');
  assert.deepEqual([a?.text, a?.s?.bold], ['ABCxy', true]);
});

test('図形やセルに入力している途中は、ページを離れる前に確かめる', async t => {
  const x = await env.open(t, blankBook({sheet: {shapes: [rect('a')]}}));
  const leaving = () => x.evaluate(() => { const e = new Event('beforeunload', {cancelable: true}); window.dispatchEvent(e); return e.defaultPrevented; });
  assert.equal(await leaving(), false, '何も変えていなければ確かめない');
  await choose(x, 'a');
  await x.press('F2');
  await x.type('途中');
  assert.equal(await leaving(), true, '図形の入力の途中');
  await x.press('Escape');
  await x.clickCell('E8');
  await x.type('セルの途中');
  assert.equal(await leaving(), true, 'セルの入力の途中');
});

test('Esc で入力を終えた図形にもう一度打つと、文字の末尾に続く', async t => {
  const x = await env.open(t, blankBook({sheet: {shapes: [rect('a', {text: 'ABCDEF'})]}}));
  await choose(x, 'a');
  await x.press('F2');
  await x.press('Home');
  await x.type('Q');
  await x.press('Escape');
  await x.type('X');
  await x.press('Escape');
  assert.equal(find(await shapes(x), 'a').text, 'QABCDEFX');
});

test('上下反転した図形の文字はExcelと同じく逆さまに描き、左右反転だけなら正立のまま', async t => {
  const x = await env.open(t, blankBook({sheet: {shapes: [rect('v', {flipV: true}), rect('h', {c: 5, flipH: true})]}}));
  const turned = id => x.evaluate(id => getComputedStyle(document.querySelector(`[data-shape="${id}"] .shape-text`)).transform, id);
  assert.equal(await turned('v'), 'matrix(-1, 0, 0, -1, 0, 0)');
  assert.equal(await turned('h'), 'none');
});

test('図形を選んで Alt+→ は右へ15°、Alt+← は左へ15°回し、ページは前に戻らない', async t => {
  const x = await env.open(t, blankBook({sheet: {shapes: [rect('a')]}}));
  const url = await x.evaluate(() => location.href);
  await choose(x, 'a');
  await x.press('Alt+ArrowRight');
  assert.equal(find(await shapes(x), 'a').rot, 15);
  await x.press('Alt+ArrowLeft');
  await x.press('Alt+ArrowLeft');
  assert.equal(find(await shapes(x), 'a').rot, 345);
  assert.equal(await x.evaluate(() => location.href), url);
});

test('グループの中の図形どうしは、Excelと同じくグループ化できない', async t => {
  const x = await env.open(t, blankBook({sheet: {shapes: [{id: 'g', group: [rect('a', {r: undefined, c: undefined}), rect('b', {r: undefined, c: undefined, x: 200})], r: 2, c: 1, x: 0, y: 0}]}}));
  await choose(x, 'a');
  await choose(x, 'a');
  await x.click('[data-shape="b"] .shape-hit path', {hitCheck: false, shift: true});
  await x.click('[data-tab="shape"]');
  await x.click('#shape-group');
  const item = await x.evaluate(() => [...document.querySelectorAll('#popup-menu button')].find(b => b.textContent.trim().startsWith('グループ化'))?.disabled);
  assert.equal(item, true);
});

test('図形のアンカーの行を削除すると、Excelと同じく削除した行の境目に上端をそろえる（ずれは0）。Ctrl+D は16pxずらす', async t => {
  const x = await env.open(t, blankBook({sheet: {shapes: [rect('a', {r: 4, c: 2, x: 10, y: 8})]}}));
  await x.click('#grid th[data-row="4"]');
  await x.action('delete-row');
  const a = find(await shapes(x), 'a');
  assert.deepEqual([a.r, a.c, a.x, a.y], [4, 2, 10, 0]);
  await choose(x, 'a');
  await x.press('Control+d');
  const list = await shapes(x), copy = list[list.length - 1];
  assert.deepEqual([copy.x, copy.y], [26, 16]);
});

test('入力を始めた直後の Ctrl+Z は、前に入力した文字を取り消さない', async t => {
  const x = await env.open(t, blankBook({sheet: {shapes: [rect('a')]}}));
  await choose(x, 'a');
  await x.press('F2');
  await x.type('Hello');
  await x.press('Escape');
  await x.press('F2');
  await x.press('Control+z');
  await x.press('Escape');
  assert.equal(find(await shapes(x), 'a').text, 'ABCHello');
});

test('図形を選んで Ctrl+Shift+Space でシートのすべての図形を選ぶ', async t => {
  const x = await env.open(t, blankBook({sheet: {shapes: [rect('a'), rect('b', {c: 5}), rect('c', {c: 9})]}}));
  await choose(x, 'a');
  await x.press('Control+Shift+Space');
  assert.equal(await x.evaluate(() => document.querySelectorAll('#pictures .handle-frame').length), 3);
});
