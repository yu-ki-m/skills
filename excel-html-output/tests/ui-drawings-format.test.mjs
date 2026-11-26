// 図形と画像の書式・リボン・書式設定・名前・コピーで、人の操作の順番で起きていた不具合が直っていることを確かめる。
// （図形を探索的に試したときに見つかったもの。Excel の動作を期待値にする）
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {useBrowser} from './lib/app.mjs';
import {blankBook} from './lib/workbook.mjs';

const env = useBrowser();
const PNG_1PX = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
const SVG = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 120 60" width="120" height="60"><rect width="120" height="60" fill="#e2efda"/><text x="10" y="35" font-size="16">{{n}}</text></svg>';
const BOX = {id: 'a', shape: 'rect', r: 6, c: 1, x: 0, y: 0, w: 120, h: 60, text: '受付'};
const saved = async (x, sheet = 'main') => (await x.state()).sheet(sheet);
const find = (list, id) => { for (const p of list || []) { if (p.id === id) return p; if (p.group) { const q = find(p.group, id); if (q) return q; } } return null; };
const item = async (x, id, sheet) => { const s = await saved(x, sheet); return find(s.shapes, id) || find(s.images, id); };
const choose = async (x, id, options) => x.page.click(await x.point(`[data-shape="${id}"] .shape-hit path`, {hitCheck: false}), options);
const pick = async (x, id) => x.click(`[data-picture="${id}"] img`, {hitCheck: false});
const shapeTab = async x => { if (await x.evaluate(() => document.getElementById('ribbon-shape').hidden)) await x.click('[data-tab="shape"]'); };
/** Ctrl+C of what is chosen, waiting until the clipboard holds its PNG. */
const copyChosen = async x => { const n = await x.evaluate(() => window.__testClipboard.writes); await x.copy(); await x.waitFor(n => window.__testClipboard.writes > n, {message: 'コピー'}, n); await x.frames(); };
/** Ctrl+V of the PNG on the clipboard, as the browser hands it to the page. */
const pasteClipboard = async x => { await x.evaluate(async () => { const [it] = await navigator.clipboard.read(), blob = await it.getType('image/png'), data = new DataTransfer(), target = document.activeElement || document.body;
  data.items.add(new File([blob], 'picture.png', {type: 'image/png'})); target.dispatchEvent(new ClipboardEvent('paste', {clipboardData: data, bubbles: true, cancelable: true, composed: true})); }); await x.frames(); await x.frames(); };
const disabled = (x, selectors) => x.evaluate(list => list.map(q => document.querySelector(q).disabled), selectors);

test('「AIに渡す」には、図形より手前の画像とグループの中の画像の中身も入る', async t => {
  const b = blankBook({sheet: {shapes: [BOX, {id: 'p', asset: 'img', r: 2, c: 1, x: 0, y: 0, w: 40, h: 20},
    {id: 'g', group: [{id: 'q', asset: 'svg', x: 0, y: 0, w: 120, h: 60}, {id: 'k', shape: 'ellipse', x: 140, y: 0, w: 60, h: 60}], r: 12, c: 1, x: 0, y: 0}]}});
  b.assets = {img: PNG_1PX, svg: SVG};
  const x = await env.open(t, b);
  const {state} = await x.state();
  assert.deepEqual(Object.keys(state.workbook.assets ?? {}).sort(), ['img', 'svg'], '手前の画像とグループの中の画像');
});

test('図形や画像を選んでいる間は、セルの操作（クリア・結合・Σ・行や列・列幅・罫線など）は押せず、隠れたセルは変わらない', async t => {
  const b = blankBook({sheet: {cells: {H3: {t: 'n', v: 1}, H4: {t: 'n', v: 2}}, shapes: [BOX], images: [{id: 'p', asset: 'img', r: 14, c: 3, x: 0, y: 0, w: 40, h: 20}]}});
  b.assets = {img: PNG_1PX};
  const x = await env.open(t, b);
  await x.select('H3:H4');
  await choose(x, 'a');
  const cellOnly = ['[data-action="clear"]', '[data-action="merge"]', '[data-action="sum"]', '[data-style="wrap"]', '#number-format', '#border'];
  assert.deepEqual(await disabled(x, cellOnly), cellOnly.map(() => true), 'ホームのセルの操作');
  await x.click('[data-tab="cells"]');
  const cells = ['[data-action="insert-row"]', '[data-action="delete-col"]', '#column-width', '#row-height'];
  assert.deepEqual(await disabled(x, cells), cells.map(() => true), 'セル・表示の行と列');
  await x.evaluate(() => document.querySelector('[data-action="delete-row"]').click());
  assert.deepEqual([(await saved(x)).cells.H3?.v, (await saved(x)).rows], [1, 30], 'ほかの方法で押されても、行は消えない');
  await x.click('[data-tab="home"]');
  assert.deepEqual(await disabled(x, ['#font', '#font-size', '[data-style="bold"]', '#fill-color', '#fill-color-menu']), [false, false, false, false, false], '図形の文字と塗りは変えられる');
  await pick(x, 'p');
  assert.deepEqual(await disabled(x, ['#font', '#font-size', '[data-style="bold"]', '#align', '#font-color', '#fill-color']), [true, true, true, true, true, true], '画像には文字の書式はない');
  await x.clickCell('B2');
  assert.deepEqual(await disabled(x, [...cellOnly, '#font', '#fill-color']), [...cellOnly.map(() => false), false, false], 'セルではまた使える');
});

test('リボンの高さ・幅の欄: Tab で次の欄へ移って打てる。↑↓は欄に残る。打った 3 は 3.00 cm と出る。Esc は打った値を捨てる', async t => {
  const x = await env.open(t, blankBook({sheet: {shapes: [BOX]}}));
  await choose(x, 'a');
  await shapeTab(x);
  await x.click('#shape-height');
  await x.press('Control+A');
  await x.type('3');
  await x.press('Tab');
  assert.equal(await x.activeElement(), 'shape-width', 'Tab で幅の欄へ');
  await x.press('Control+A');
  await x.type('5');
  await x.press('Enter');
  await x.frames();
  const a = await item(x, 'a');
  assert.deepEqual([a.text, Math.round(a.h / (96 / 2.54) * 100) / 100, Math.round(a.w / (96 / 2.54) * 100) / 100], ['受付', 3, 5], '文字は変わらず、高さ 3 cm・幅 5 cm');
  assert.equal(await x.value('shape-height'), '3.00', '欄は 3.00');
  await x.click('#shape-height');
  await x.press('ArrowUp');
  await x.press('ArrowUp');
  await x.frames();
  assert.equal(await x.activeElement(), 'shape-height', '↑ の後も欄に残る');
  assert.equal(Math.round((await item(x, 'a')).h / (96 / 2.54) * 100) / 100, 3.02, '0.01 cm ずつ 2回');
  await x.press('Control+A');
  await x.type('9');
  await x.press('Escape');
  await x.clickCell('H20');
  await x.frames();
  assert.equal(Math.round((await item(x, 'a')).h / (96 / 2.54) * 100) / 100, 3.02, 'Esc の後にクリックしても、打った 9 は入らない');
});

test('書式設定の欄: ↑ は値を進めて図形を動かさない。範囲を超える値は上限になる。いくつも選ぶと、変えた値だけがそれぞれに入る', async t => {
  const x = await env.open(t, blankBook({sheet: {shapes: [
    {...BOX, s: {shadow: 'innerTop'}},
    {id: 'b', shape: 'ellipse', r: 6, c: 5, x: 0, y: 0, w: 100, h: 60, s: {shadow: {preset: 'outerBottomRight', color: '#ff0000', blur: 10}}}]}}));
  await choose(x, 'a', {button: 'right'});
  await x.clickMenuItem('図形の書式設定...');
  const before = await item(x, 'a'), d0 = +(await x.value('pane-shadow-distance'));
  await x.click('#pane-shadow-distance');
  for (let i = 0; i < 3; i++) await x.press('ArrowUp');
  await x.frames();
  const after = await item(x, 'a');
  assert.deepEqual([after.r, after.c, after.x, after.y], [before.r, before.c, before.x, before.y], '図形は動かない');
  assert.equal(after.s.shadow.distance, d0 + 1.5, '距離が 0.5pt ずつ 3 段進む');
  await x.typeInto('#pane-shadow-size', '500');
  assert.equal((await item(x, 'a')).s.shadow.size, 200, 'サイズの上限 200%（ダイアログは出ない）');
  assert.equal(await x.value('pane-shadow-size'), '200');
  await choose(x, 'b', {shift: true});
  await x.typeInto('#pane-shadow-distance', '10');
  const [a, b] = [(await item(x, 'a')).s.shadow, (await item(x, 'b')).s.shadow];
  assert.equal(a.preset, 'innerTop');
  assert.deepEqual([b.preset, b.color, b.blur, b.distance], ['outerBottomRight', '#ff0000', 10, 10], '2つ目は種類・色・ぼかしがそのまま、距離だけ 10');
  await x.setControl('pane-reflection', '2');
  assert.ok((await item(x, 'b')).s.reflection);
  await x.setControl('pane-reflection', '');
  assert.equal((await item(x, 'b')).s.reflection, undefined, '反射の「なし」で反射が消える');
});

test('Ctrl+Z の後も図形は選ばれたままで、Delete は図形を消す（セルの値は消えない）。元に戻した削除は、戻った図形が選ばれる', async t => {
  const x = await env.open(t, blankBook({sheet: {cells: {A1: {t: 's', v: '残す'}}, shapes: [BOX]}}));
  await choose(x, 'a');
  await x.palette('#fill-color-menu', '赤');
  await x.press('Control+Z');
  assert.deepEqual(await x.evaluate(() => [...document.querySelectorAll('#pictures .picked')].map(e => e.dataset.shape)), ['a']);
  await x.press('Delete');
  const s = await saved(x);
  assert.deepEqual([s.shapes, s.cells.A1.v], [undefined, '残す']);
  await x.press('Control+Z');
  assert.deepEqual(await x.evaluate(() => [...document.querySelectorAll('#pictures .picked')].map(e => e.dataset.shape)), ['a'], '戻った図形が選ばれる');
});

test('右クリックの「テキストの編集」の後に打った文字は図形に入り、入力中の Ctrl+B で太字になる', async t => {
  const x = await env.open(t, blankBook({sheet: {shapes: [BOX]}}));
  await choose(x, 'a', {button: 'right'});
  await x.clickMenuItem('テキストの編集');
  await x.type('q');
  await x.press('Control+B');
  await x.type('r');
  await x.press('Escape');
  const a = await item(x, 'a');
  assert.deepEqual([a.text, a.s?.bold], ['受付qr', true]);
});

test('「図形の変更」は形だけを変え、テキスト ボックスの白地・灰色の枠・黒い文字はそのまま', async t => {
  const x = await env.open(t, blankBook({sheet: {shapes: [{id: 't', shape: 'rect', textbox: true, r: 4, c: 1, x: 0, y: 0, w: 160, h: 40, text: 'メモ'}]}}));
  const look = () => x.evaluate(() => { const p = document.querySelector('[data-shape="t"] .shape-art path'), t = document.querySelector('[data-shape="t"] .shape-text'); return [p.getAttribute('fill'), p.getAttribute('stroke'), getComputedStyle(t).color]; });
  const before = await look();
  await choose(x, 't');
  await shapeTab(x);
  await x.click('#shape-change');
  await x.click('#shape-gallery [title="楕円"]');
  const t1 = await item(x, 't');
  assert.equal(t1.shape, 'ellipse');
  assert.deepEqual(await look(), before, '塗り・枠線・文字の色は変わらない');
});

test('画像の高さ・幅を変えると縦横比を保つ。大きさを変えた画像やSVGのコピーを貼ると、同じ大きさ・同じSVG（bind も）で貼られる', async t => {
  const b = blankBook({sheet: {cells: {A1: {t: 's', v: '東京'}}, images: [{id: 'p', asset: 'img', r: 4, c: 1, x: 0, y: 0, w: 80, h: 40}, {id: 'v', asset: 'svg', r: 10, c: 1, x: 0, y: 0, w: 120, h: 60, bind: {n: 'A1'}}]}});
  b.assets = {img: PNG_1PX, svg: SVG};
  const x = await env.open(t, b);
  await pick(x, 'p');
  await shapeTab(x);
  await x.typeInto('#shape-height', '2.12');
  const p = await item(x, 'p');
  assert.ok(Math.abs(p.w / p.h - 2) < 0.01, `縦横比 2:1 のまま（${p.w}×${p.h}）`);
  await copyChosen(x);
  await x.clickCell('F4');
  await pasteClipboard(x);
  const s = await saved(x), copy = s.images.find(q => q.id !== 'p' && q.id !== 'v') || s.shapes?.find(q => q.asset === 'img' && q.id !== 'p');
  assert.ok(copy, '貼った画像');
  assert.deepEqual([Math.round(copy.w), Math.round(copy.h)], [Math.round(p.w), Math.round(p.h)], 'コピーした大きさで貼られる');
  await pick(x, 'v');
  await copyChosen(x);
  await x.clickCell('F12');
  await pasteClipboard(x);
  const s2 = await saved(x), v2 = [...(s2.shapes || []), ...(s2.images || [])].find(q => q.asset === 'svg' && q.id !== 'v');
  assert.deepEqual(v2?.bind, {n: 'A1'}, 'SVG と bind のまま');
});

test('セルに結んだ図形を別のシートに貼ると、今の文字（東京）のまま結び付きが外れる（貼った先の A1 にはならない）', async t => {
  const b = blankBook({sheet: {cells: {A1: {t: 's', v: '東京'}}, shapes: [{...BOX, textLink: 'A1'}]}});
  b.sheets.push({id: 'two', name: 'Sheet2', rows: 30, cols: 12, cells: {A1: {t: 's', v: '大阪'}}, merges: [], rowHeights: [], colWidths: []});
  const x = await env.open(t, b);
  await choose(x, 'a');
  await copyChosen(x);
  await x.click('#sheet-tabs [data-sheet="two"]');
  await x.clickCell('C3');
  await pasteClipboard(x);
  const pasted = (await saved(x, 'two')).shapes[0];
  assert.deepEqual([pasted.textLink, pasted.text], [undefined, '東京']);
  assert.match(await x.status(), /結び付きを外しました/);
});

test('名前: 前後の順を変えても名前は変わらない。名前ボックスで名前を変え、名前で選べる', async t => {
  const b = blankBook({sheet: {shapes: [BOX, {id: 'b', shape: 'ellipse', r: 6, c: 5, x: 0, y: 0, w: 100, h: 60}]}});
  const x = await env.open(t, b);
  await choose(x, 'a');
  assert.equal(await x.nameBox(), '正方形/長方形 1');
  await shapeTab(x);
  await x.palette('#shape-front-menu', '最前面へ移動');
  assert.equal(await x.nameBox(), '正方形/長方形 1', '最前面へ移しても 1 のまま');
  await choose(x, 'b');
  assert.equal(await x.nameBox(), '楕円 2');
  await x.click('#name-box');
  await x.press('Control+A');
  await x.type('確認の丸');
  await x.press('Enter');
  assert.equal((await item(x, 'b')).name, '確認の丸');
  await x.clickCell('H20');
  await x.click('#name-box');
  await x.press('Control+A');
  await x.type('正方形/長方形 1');
  await x.press('Enter');
  assert.equal(await x.evaluate(() => document.querySelector('#pictures .picked')?.dataset.shape), 'a', '名前で選ぶ');
  await x.click('#name-box');
  await x.press('Control+A');
  await x.type('C5');
  await x.press('Enter');
  assert.equal(await x.activeCell(), 'C5', '番地はセルへ');
  await choose(x, 'a');
  await choose(x, 'b', {shift: true});
  await shapeTab(x);
  await x.palette('#shape-group', 'グループ化');
  await x.clickCell('H20');
  await choose(x, 'a');
  await choose(x, 'a');
  assert.equal(await x.nameBox(), '正方形/長方形 1', 'グループにしても、中の図形の名前は変わらない');
  await choose(x, 'b');
  assert.equal(await x.nameBox(), '確認の丸');
});

test('画像を選んで数式バーに =A1 と入れると、結び付けられないことを知らせる', async t => {
  const b = blankBook({sheet: {images: [{id: 'p', asset: 'img', r: 4, c: 1, x: 0, y: 0, w: 80, h: 40}]}});
  b.assets = {img: PNG_1PX};
  const x = await env.open(t, b);
  await pick(x, 'p');
  await x.click('#formula');
  await x.type('=A1');
  await x.press('Enter');
  assert.match((await x.dialog())?.body ?? '', /図形1つの文字だけ/);
  await x.answer('ok');
});

test('枠線なしの図形で太さを選ぶと枠線が付く。右クリックの「最前面へ移動」そのものを押すと最前面へ移る', async t => {
  const x = await env.open(t, blankBook({sheet: {shapes: [{...BOX, s: {line: 'none'}}, {id: 'b', shape: 'ellipse', r: 6, c: 2, x: 0, y: 0, w: 100, h: 60}]}}));
  await choose(x, 'a');
  await shapeTab(x);
  await x.setControl('shape-line-width', '3');
  const a = await item(x, 'a');
  assert.equal(a.s.lineWidth, 3);
  assert.notEqual(a.s.line, 'none', '枠線が付く');
  await choose(x, 'a', {button: 'right'});
  await x.clickMenuItem('最前面へ移動');
  assert.deepEqual((await saved(x)).shapes.map(p => p.id), ['b', 'a']);
});

test('塗りも線もないテキスト ボックスの影と光彩は、文字に出る', async t => {
  const x = await env.open(t, blankBook({sheet: {shapes: [{id: 't', shape: 'rect', textbox: true, r: 4, c: 1, x: 0, y: 0, w: 160, h: 40, text: '影', s: {fill: 'none', line: 'none', shadow: 'outerBottomRight', glow: {color: '#ffc000', size: 5, transparency: 0.6}}}]}}));
  const ts = await x.evaluate(() => document.querySelector('[data-shape="t"] .shape-text').style.textShadow);
  assert.match(ts, /rgba\(0, 0, 0/, '影');
  assert.match(ts, /rgba\(255, 192, 0/, '光彩');
});

test('つないだコネクタそのものを回すと、つながりが外れる。グループの中の図形を選んで「グループ解除」すると、そのグループが解ける', async t => {
  const x = await env.open(t, blankBook({sheet: {shapes: [BOX, {id: 'b', shape: 'rect', r: 6, c: 6, x: 0, y: 0, w: 120, h: 60},
    {id: 'k', shape: 'straightConnector1', r: 0, c: 0, x: 0, y: 0, w: 0, h: 0, from: {id: 'a', site: 3}, to: {id: 'b', site: 1}},
    {id: 'g', group: [{id: 'g1', shape: 'rect', x: 0, y: 0, w: 60, h: 40}, {id: 'g2', shape: 'ellipse', x: 80, y: 0, w: 60, h: 40}], r: 14, c: 1, x: 0, y: 0}]}}));
  await choose(x, 'k');
  await shapeTab(x);
  await x.palette('#shape-rotate', '右へ 90 度回転');
  const k = await item(x, 'k');
  assert.deepEqual([k.from, k.to], [undefined, undefined]);
  await choose(x, 'g1');
  await choose(x, 'g1');
  assert.equal(await x.evaluate(() => document.querySelector('#pictures .picked')?.dataset.shape), 'g1', 'グループの中の図形');
  await x.palette('#shape-group', 'グループ解除');
  assert.deepEqual((await saved(x)).shapes.map(p => p.id).slice(-2), ['g1', 'g2']);
});
