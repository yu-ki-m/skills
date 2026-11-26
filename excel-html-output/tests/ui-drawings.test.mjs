// 図形の複数選択・グループ化・配置・コネクタの接続・図形の効果・右クリックのメニュー・画像と図形の重なり順・オブジェクトの選択。
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {useBrowser} from './lib/app.mjs';
import {blankBook} from './lib/workbook.mjs';

const env = useBrowser();
const PNG_1PX = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
const book = blankBook({sheet: {shapes: [
  {id: 'a', shape: 'rect', r: 2, c: 1, x: 0, y: 0, w: 120, h: 60, text: '受付'},
  {id: 'b', shape: 'ellipse', r: 2, c: 4, x: 20, y: 30, w: 100, h: 60, text: '確認'},
  {id: 'c', shape: 'roundRect', r: 10, c: 2, x: 0, y: 0, w: 120, h: 50, text: '出荷'},
]}});

const saved = async x => (await x.state()).sheet('main');
const find = (list, id) => { for (const p of list || []) { if (p.id === id) return p; if (p.group) { const q = find(p.group, id); if (q) return q; } } return null; };
const at = (x, selector) => x.point(selector, {hitCheck: false});
const chosenIds = x => x.evaluate(() => [...document.querySelectorAll('#pictures .picked')].map(el => el.dataset.shape || el.dataset.picture || el.dataset.group));
const clickShape = (x, id, options = {}) => x.click(`[data-shape="${id}"] .shape-text span`, {hitCheck: false, ...options});
/** Opens a menu of the 図形の書式 tab and chooses an item by its text. */
async function menu(x, button, label) {
  if (await x.evaluate(() => document.getElementById('ribbon-shape').hidden)) await x.click('[data-tab="shape"]');
  await x.click(button);
  await chooseItem(x, label);
}
async function chooseItem(x, label) {
  const ok = await x.evaluate(label => { const b = [...document.querySelectorAll('#popup-menu button')].find(b => b.querySelector('.label')?.textContent === label || b.title === label);
    if (!b || b.disabled) return false; b.click(); return true; }, label);
  assert.ok(ok, 'メニューの「' + label + '」');
}

test('Shift か Ctrl を押しながらのクリックで図形を選ぶ数を増やし、まとめて動かし、Ctrl+A で全部を選ぶ', async t => {
  const x = await env.open(t, book);
  await clickShape(x, 'a');
  await clickShape(x, 'b', {shift: true});
  assert.deepEqual(await chosenIds(x), ['a', 'b']);
  assert.match(await x.status(), /2 個の図形を選択しました/);
  const before = await saved(x), p = await at(x, '[data-shape="b"] .shape-text span');
  await x.page.drag(p, {x: p.x + 30, y: p.y + 20});
  const after = await saved(x);
  for (const id of ['a', 'b']) {
    const [p0, p1] = [find(before.shapes, id), find(after.shapes, id)];
    assert.ok(Math.abs((p1.x - p0.x) + 96 * (p1.c - p0.c) - 30) < 1.5 && Math.abs((p1.y - p0.y) + 22 * (p1.r - p0.r) - 20) < 1.5, id + ' も一緒に動く');
  }
  assert.deepEqual(find(after.shapes, 'c'), find(before.shapes, 'c'), '選んでいない図形は動かない');
  await clickShape(x, 'a', {ctrl: true});
  assert.deepEqual(await chosenIds(x), ['b'], 'Ctrl のクリックで選んだ図形を外す');
  await x.press('Control+A');
  assert.deepEqual(await chosenIds(x), ['a', 'b', 'c']);
  await x.press('Delete');
  assert.equal((await saved(x)).shapes, undefined, 'まとめて削除');
  await x.press('Control+Z');
  assert.equal((await saved(x)).shapes.length, 3);
});

test('グループ化すると1つのグループとして選び、もう一度のクリックで中の図形を選ぶ。グループ解除・再グループ化も Excel と同じ', async t => {
  const x = await env.open(t, book);
  await clickShape(x, 'a');
  await clickShape(x, 'b', {shift: true});
  await menu(x, '#shape-group', 'グループ化');
  const grouped = await saved(x), g = grouped.shapes.find(p => p.group);
  assert.deepEqual(g.group.map(p => p.id), ['a', 'b']);
  assert.deepEqual([g.group[0].r, g.group[0].c], [undefined, undefined], 'グループの中の図形はグループの左上からの位置');
  assert.deepEqual(await chosenIds(x), [g.id]);
  assert.match(await x.nameBox(), /^グループ化 \d+$/);
  await x.press('Escape');
  await clickShape(x, 'a');
  assert.deepEqual(await chosenIds(x), [g.id], '1回目のクリックはグループ');
  await new Promise(r => setTimeout(r, 600));
  await clickShape(x, 'a');
  assert.deepEqual(await chosenIds(x), ['a'], '2回目のクリックは中の図形');
  assert.equal(await x.evaluate(() => document.querySelector('.group-frame.outer') !== null), true, 'グループの枠は点線で見える');
  await x.type('A');
  await x.press('Escape');
  assert.equal(find((await saved(x)).shapes, 'a').text, '受付A', 'グループの中の図形に文字を打てる');
  await x.press('Escape');
  await clickShape(x, 'b');
  // Right-click: the group's menu
  const p = await at(x, '[data-shape="b"] .shape-text span');
  await x.page.click(p, {button: 'right'});
  assert.equal(await x.evaluate(() => !document.getElementById('popup-menu').hidden), true, '右クリックでメニューが出る');
  await chooseItem(x, 'グループ解除');
  const apart = await saved(x);
  assert.deepEqual(apart.shapes.map(q => q.id), ['a', 'b', 'c'], 'グループの位置（いちばん前面だった b の位置）に、中の図形が戻る');
  assert.deepEqual(await chosenIds(x), ['a', 'b']);
  await menu(x, '#shape-group', '再グループ化');
  assert.equal((await saved(x)).shapes.find(q => q.group)?.id, g.id, '再グループ化で、元のグループに戻る');
  await x.press('Control+Z');
  await x.press('Control+Z');
  assert.ok((await saved(x)).shapes.find(q => q.group), '元に戻す');
});

test('配置で左揃え・上下に整列し、前面へ・背面へは選んだ図形をまとめて動かす', async t => {
  const x = await env.open(t, book);
  await clickShape(x, 'a');
  await clickShape(x, 'c', {shift: true});
  await menu(x, '#shape-align', '左揃え');
  const s = await saved(x), [a, c] = [find(s.shapes, 'a'), find(s.shapes, 'c')];
  assert.equal(96 * a.c + a.x, 96 * c.c + c.x, '左の端が揃う');
  assert.equal(96 * a.c + a.x, 96, 'いちばん左の図形に揃える');
  await x.click('[data-tab="shape"]');
  await x.click('#shape-align');
  assert.equal(await x.evaluate(() => [...document.querySelectorAll('#popup-menu button')].find(b => b.textContent.includes('上下に整列')).disabled), true, '整列は3つ以上を選んだとき');
  await x.press('Escape');
  await x.press('Control+A');
  await menu(x, '#shape-align', '上下に整列');
  await clickShape(x, 'a');
  await x.palette('#shape-front-menu', '最前面へ移動');
  assert.deepEqual((await saved(x)).shapes.map(q => q.id), ['b', 'c', 'a'], '最前面へ');
});

test('コネクタは図形の接続点から引くとつながり、つないだ図形を動かすとついていく。端を離すとつながりが外れる', async t => {
  const x = await env.open(t, book);
  await x.click('[data-tab="insert"]');
  await x.click('#insert-shape');
  await x.click('#shape-gallery [title="コネクタ: カギ線矢印"]');
  const from = await x.evaluate(() => { const r = document.querySelector('[data-shape="a"]').getBoundingClientRect(); return {x: r.right - 1, y: r.top + r.height / 2}; });
  const to = await x.evaluate(() => { const r = document.querySelector('[data-shape="c"]').getBoundingClientRect(); return {x: r.left + r.width / 2, y: r.top + 1}; });
  await x.page.mouse.move(from.x, from.y);
  assert.equal(await x.evaluate(() => document.querySelectorAll('#site-marks .site').length), 4, '四角形の接続点（上下左右）が見える');
  await x.page.drag(from, to);
  let s = await saved(x), k = s.shapes.at(-1);
  assert.deepEqual([k.shape, k.from, k.to], ['bentConnector2', {id: 'a', site: 3}, {id: 'c', site: 0}], 'A の右から C の上へ、1回曲がって');
  assert.match(await x.status(), /コネクタでつなぎました/);
  assert.equal(await x.evaluate(id => document.querySelectorAll(`[data-shape="${id}"] .shape-handle.end.connected`).length, k.id), 2, 'つながった端は緑');
  await x.press('Escape');
  const p = await at(x, '[data-shape="c"] .shape-text span');
  await clickShape(x, 'c');
  await x.page.drag(p, {x: p.x + 150, y: p.y});
  s = await saved(x);
  const moved = s.shapes.find(q => q.id === k.id), c = find(s.shapes, 'c');
  assert.notDeepEqual([moved.w, moved.h], [k.w, k.h], 'つないだ図形を動かすと、コネクタも引き直す');
  assert.deepEqual([moved.from, moved.to], [k.from, k.to]);
  assert.equal(96 * moved.c + moved.x + moved.w, 96 * c.c + c.x + 60, 'C の上の真ん中で終わる');
  await x.press('Escape');
  // A point on the connector's line (the middle of its length), where a click chooses it.
  const mid = await x.evaluate(id => { const path = document.querySelector(`[data-shape="${id}"] .shape-hit path`), q = path.getPointAtLength(path.getTotalLength() / 2), m = path.getScreenCTM();
    return {x: m.a * q.x + m.c * q.y + m.e, y: m.b * q.x + m.d * q.y + m.f}; }, k.id);
  await x.page.click(mid);
  const end = await at(x, `[data-shape="${k.id}"] .shape-handle[data-handle="end"]`);
  await x.page.drag(end, {x: end.x + 200, y: end.y + 120});
  assert.equal((await saved(x)).shapes.find(q => q.id === k.id).to, undefined, '端を図形から離すと外れる');
});

test('図形の効果で影・光彩・ぼかし・反射を付け、図形の書式設定で値を変える', async t => {
  const x = await env.open(t, book);
  await clickShape(x, 'a');
  await x.click('[data-tab="shape"]');
  await x.click('#shape-effects');
  await chooseItem(x, '影');
  await chooseItem(x, 'オフセット: 右下');
  assert.equal(find((await saved(x)).shapes, 'a').s.shadow, 'outerBottomRight');
  assert.ok(await x.evaluate(() => document.querySelector('[data-shape="a"] filter[id$="-sh"]') !== null), '影を描く');
  await x.click('#shape-effects');
  await chooseItem(x, '光彩');
  await chooseItem(x, '光彩: 8 pt; オレンジ、アクセント カラー 2');
  await x.click('#shape-effects');
  await chooseItem(x, 'ぼかし');
  await chooseItem(x, '5 pt');
  await x.click('#shape-effects');
  await chooseItem(x, '反射');
  await chooseItem(x, '反射 (中): 接触');
  assert.deepEqual(find((await saved(x)).shapes, 'a').s, {shadow: 'outerBottomRight', glow: {color: '#ed7d31', size: 8, transparency: 0.6}, softEdge: 5,
    reflection: {transparency: 0.5, size: 55, distance: 0, blur: 0.5}});
  await x.click('#shape-pane-open');
  assert.equal(await x.value('pane-shadow-distance'), '3', '書式設定には今の値');
  await x.setControl('pane-shadow-distance', '10');
  await x.setControl('pane-shadow-angle', '90');
  assert.deepEqual(find((await saved(x)).shapes, 'a').s.shadow, {preset: 'outerBottomRight', angle: 90, distance: 10}, 'プリセットの名前と変えた値');
  await x.setControl('pane-soft', '0');
  assert.equal(find((await saved(x)).shapes, 'a').s.softEdge, undefined, '0 でぼかしをなくす');
});

test('画像も図形と同じ重なり順に入り、図形の前にも後ろにも動かせる。画像は回せる', async t => {
  const b = blankBook({sheet: {shapes: [{id: 'a', shape: 'rect', r: 2, c: 1, x: 0, y: 0, w: 120, h: 60}], images: [{id: 'p', asset: 'img', r: 2, c: 1, x: 100, y: 10, w: 80, h: 40}]}});
  b.assets = {img: PNG_1PX};
  const x = await env.open(t, b);
  assert.deepEqual(await x.evaluate(() => [...document.querySelectorAll('#pictures > [data-shape], #pictures > [data-picture]')].map(el => el.dataset.shape || el.dataset.picture)), ['p', 'a'], '画像は図形の後ろ');
  await x.click('#pictures .picture img', {hitCheck: false});
  assert.equal(await x.nameBox(), '図 1');
  assert.equal(await x.evaluate(() => document.querySelector('[data-tab="shape"]').textContent), '図の形式', '画像だけを選んだときは「図の形式」');
  await x.click('[data-tab="shape"]');
  await x.palette('#shape-front-menu', '最前面へ移動');
  const s = await saved(x);
  assert.deepEqual([s.images, s.shapes.map(q => q.id)], [undefined, ['a', 'p']], '最前面へ：画像が図形の前に');
  await x.palette('#shape-rotate', '右へ 90 度回転');
  assert.equal(find((await saved(x)).shapes, 'p').rot, 90, '画像も回せる');
  assert.equal(await x.evaluate(() => document.querySelectorAll('[data-picture="p"] .shape-handle').length), 8, '大きさの白い丸は8つ');
});

test('オブジェクトの選択で、ドラッグで囲んだ図形を選ぶ', async t => {
  const x = await env.open(t, book);
  await x.click('#object-select');
  const from = await x.evaluate(() => { const r = document.getElementById('cell-A2').getBoundingClientRect(); return {x: r.left + 2, y: r.top + 2}; });
  const to = await x.evaluate(() => { const r = document.getElementById('cell-G8').getBoundingClientRect(); return {x: r.right - 2, y: r.bottom - 2}; });
  await x.page.drag(from, to);
  assert.deepEqual(await chosenIds(x), ['a', 'b'], '囲みの中にすっかり入った図形だけ');
});

test('複数の図形を Ctrl+C でコピーすると、Excel には1枚の図として貼れ、このページに貼ると並びのまま図形として入る', async t => {
  const x = await env.open(t, book);
  await clickShape(x, 'a');
  await clickShape(x, 'b', {shift: true});
  await x.copy();
  await x.waitFor(() => /図形をコピーしました/.test(document.getElementById('status').textContent), {message: 'コピーの完了'});
  const clip = await x.clipboard();
  assert.deepEqual(clip.map(c => c.type), ['image/png']);
  const size = await x.evaluate(async () => { const [item] = await navigator.clipboard.read(), bitmap = await createImageBitmap(await item.getType('image/png')); return {w: bitmap.width, h: bitmap.height}; });
  assert.ok(size.w > 300 && size.h > 80, '2つの図形を囲む1枚の図');
  await x.clickCell('B20');
  await x.pastePicture({width: size.w, height: size.h});
  await x.waitFor(() => document.querySelectorAll('#pictures .shape').length === 5, {message: '図形の貼り付け'});
  const s = await saved(x), [p, q] = s.shapes.slice(-2), [a, b] = [find(s.shapes, 'a'), find(s.shapes, 'b')];
  assert.deepEqual([p.shape, q.shape, p.text, q.text], ['rect', 'ellipse', '受付', '確認']);
  const leftOf = r => 96 * r.c + r.x, topOf = r => 22 * r.r + r.y;
  assert.deepEqual([leftOf(q) - leftOf(p), topOf(q) - topOf(p)], [leftOf(b) - leftOf(a), topOf(b) - topOf(a)], '並びのまま');
  assert.deepEqual([p.r, p.c], [19, 1], '選んだセルに');
  assert.deepEqual(await chosenIds(x), [p.id, q.id], '貼った図形が選ばれる');
});
