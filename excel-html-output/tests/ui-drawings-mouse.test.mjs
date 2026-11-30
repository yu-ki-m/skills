// 図形と画像のマウス・キーボードの操作（位置・大きさ・回転・枠の固定・倍率）で、人の操作の順番で起きていた不具合が
// 直っていることを確かめる。（図形を探索的に試したときに見つかったもの。Excel の動作を期待値にする）
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {useBrowser} from './lib/app.mjs';
import {blankBook} from './lib/workbook.mjs';

const env = useBrowser();
const PNG_1PX = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
const BOX = {id: 'a', shape: 'rect', r: 6, c: 1, x: 0, y: 0, w: 120, h: 60, text: 'A'};
const CTRL = 2, ALT = 1;
const saved = async x => (await x.state()).sheet('main');
const find = (list, id) => { for (const p of list || []) { if (p.id === id) return p; if (p.group) { const q = find(p.group, id); if (q) return q; } } return null; };
const item = async (x, id) => { const s = await saved(x); return find(s.shapes, id) || find(s.images, id); };
const choose = async (x, id, options) => x.page.click(await x.point(`[data-shape="${id}"] .shape-hit path`, {hitCheck: false}), options);
const at = (x, selector) => x.point(selector, {hitCheck: false});
const rect = (x, selector) => x.evaluate(q => { const r = document.querySelector(q).getBoundingClientRect(); return {l: r.left, t: r.top, r: r.right, b: r.bottom, w: r.width, h: r.height}; }, selector);
const near = (a, b, d = 1.5) => Math.abs(a - b) <= d;
const shapeTab = async x => { if (await x.evaluate(() => document.getElementById('ribbon-shape').hidden)) await x.click('[data-tab="shape"]'); };
/** The ends of a connector on the screen. */
const sites = (x, id) => x.evaluate(id => { const el = document.querySelector(`[data-shape="${id}"] .shape-art path`), m = el.getScreenCTM(), d = el.getAttribute('d').match(/-?\d+(\.\d+)?/g).map(Number), p = (i) => ({x: m.a * d[i] + m.c * d[i + 1] + m.e, y: m.b * d[i] + m.d * d[i + 1] + m.f});
  return [p(0), p(d.length - 2)]; }, id);
async function draw(x, title, from, to, modifiers = 0) {
  await x.click('[data-tab="insert"]');
  await x.click('#insert-shape');
  await x.click(`#shape-gallery [title="${title}"]`);
  await x.page.drag(from, to, {modifiers});
  return (await saved(x)).shapes.at(-1);
}

test('シートの上端の近くで、2つの図形の上の接続点をつないだカギ線は、接続点から出る（下へずれない）', async t => {
  const x = await env.open(t, blankBook({sheet: {shapes: [BOX, {id: 'b', shape: 'rect', r: 6, c: 6, x: 0, y: 0, w: 120, h: 60}]}}));
  const a = await rect(x, '[data-shape="a"]'), b = await rect(x, '[data-shape="b"]');
  const k = await draw(x, 'コネクタ: カギ線', {x: a.l + a.w / 2, y: a.t + 1}, {x: b.l + b.w / 2, y: b.t + 1});
  assert.deepEqual([k.from, k.to], [{id: 'a', site: 0}, {id: 'b', site: 0}]);
  const [s, e] = await sites(x, k.id);
  assert.ok(near(s.x, a.l + a.w / 2, 2) && near(s.y, a.t, 2), `始点は A の上 ${JSON.stringify(s)}`);
  assert.ok(near(e.x, b.l + b.w / 2, 2) && near(e.y, b.t, 2.5), `終点は B の上（Excel の規則で 1pt の差まで） ${JSON.stringify(e)}`);
});

test('90°回した図形は、見えている上端・左端がシートの端に着くまで動かせる。左の白い丸をシートの左の先まで引いても、右の辺は動かない', async t => {
  const x = await env.open(t, blankBook({sheet: {shapes: [{id: 'r', shape: 'rect', r: 10, c: 3, x: 0, y: 0, w: 40, h: 200, rot: 90}, {...BOX, r: 3}]}}));
  await choose(x, 'r');
  const sheetTop = (await rect(x, '#cell-A1')).t, sheetLeft = (await rect(x, '#cell-A1')).l, p = await at(x, '[data-shape="r"] .shape-hit path');
  await x.page.drag(p, {x: p.x - 600, y: p.y - 600}, {steps: 10});
  const seen = await rect(x, '[data-shape="r"] .shape-art');
  assert.ok(near(seen.t, sheetTop) && near(seen.l, sheetLeft), `見えている形が A1 の左上に着く ${JSON.stringify(seen)} ${sheetLeft},${sheetTop}`);
  await choose(x, 'a');
  const before = await rect(x, '[data-shape="a"]'), w = await at(x, '[data-shape="a"] .shape-handle.w');
  await x.page.drag(w, {x: w.x - 300, y: w.y}, {steps: 8});
  const after = await rect(x, '[data-shape="a"]');
  assert.ok(near(after.r, before.r) && near(after.l, sheetLeft), `右の辺は動かず、左の辺はシートの端 ${JSON.stringify(after)}`);
});

test('選んだ図形の白い丸は、つないだコネクタの端や手前の図形の下にあっても掴める（ハンドルはいちばん手前）', async t => {
  const x = await env.open(t, blankBook({sheet: {shapes: [BOX, {id: 'b', shape: 'rect', r: 12, c: 5, x: 0, y: 0, w: 120, h: 60},
    {id: 'k', shape: 'bentConnector3', r: 0, c: 0, x: 0, y: 0, w: 0, h: 0, from: {id: 'a', site: 3}, to: {id: 'b', site: 1}},
    {id: 'f', shape: 'ellipse', r: 5, c: 1, x: 100, y: 0, w: 80, h: 80}]}}));
  await choose(x, 'a');
  const e = await at(x, '[data-shape="a"] .shape-handle.e');
  await x.page.drag(e, {x: e.x + 40, y: e.y}, {steps: 6});
  const a = await item(x, 'a');
  assert.ok(near(a.w, 160), `A の幅が広がる ${a.w}`);
  assert.deepEqual((await item(x, 'k')).from, {id: 'a', site: 3}, 'コネクタは動かず、つながったまま');
});

test('ハンドルを押して少し動かし、元の所で離しても、大きさは変わらない（グループでも）。倍率 50% でもハンドルの大きさは同じ', async t => {
  const x = await env.open(t, blankBook({sheet: {shapes: [{id: 'g', group: [{id: 'g1', shape: 'rect', x: 0, y: 0, w: 120, h: 60}, {id: 'g2', shape: 'ellipse', x: 140, y: 0, w: 60, h: 60}], r: 4, c: 1, x: 0, y: 0}]}}));
  await choose(x, 'g1');
  for (let i = 0; i < 3; i++) {
    const se = await at(x, '[data-group="g"] .shape-handle.se');
    await x.page.mouse.move(se.x + 2, se.y + 2);
    await x.page.mouse.down(se.x + 2, se.y + 2);
    await x.page.mouse.move(se.x + 10, se.y + 10, {buttons: 1});
    await x.page.mouse.move(se.x + 2, se.y + 2, {buttons: 1});
    await x.page.mouse.up(se.x + 2, se.y + 2);
  }
  const g1 = await item(x, 'g1');
  assert.deepEqual([g1.w, g1.h], [120, 60]);
  const size100 = (await rect(x, '[data-group="g"] .shape-handle.se')).w;
  await x.evaluate(() => { const z = document.getElementById('zoom'); z.value = '50'; z.dispatchEvent(new Event('input', {bubbles: true})); z.dispatchEvent(new Event('change', {bubbles: true})); });
  await x.frames();
  assert.ok(near((await rect(x, '[data-group="g"] .shape-handle.se')).w, size100, 0.6), '50% でも同じ大きさ');
});

test('左右反転したグループの中の図形: 右の白い丸を右へ引くと右へ広がり、「右へ 90 度回転」は見た目で右回り', async t => {
  const x = await env.open(t, blankBook({sheet: {shapes: [{id: 'g', group: [{id: 'g1', shape: 'rect', x: 0, y: 0, w: 120, h: 60}, {id: 'g2', shape: 'ellipse', x: 160, y: 0, w: 60, h: 60}], r: 4, c: 1, x: 0, y: 0, flipH: true}]}}));
  await choose(x, 'g1');
  await choose(x, 'g1');
  const before = await rect(x, '[data-shape="g1"]'), e = await at(x, '[data-shape="g1"] .shape-handle.e');
  await x.page.drag(e, {x: e.x + 20, y: e.y}, {steps: 5});
  const after = await rect(x, '[data-shape="g1"]');
  assert.ok(near(after.l, before.l) && near(after.w, before.w + 20), `左の辺は動かず 20px 広がる ${JSON.stringify([before, after])}`);
  await shapeTab(x);
  await x.palette('#shape-rotate', '右へ 90 度回転');
  const turned = await x.evaluate(() => document.querySelector('[data-shape="g1"]').style.rotate);
  assert.equal(turned, '90deg', '見た目で 90°（右回り）');
});

test('Alt を押しながら描く・大きさを変えると、セルの枠線に合う。Ctrl を押しながら描くと、描き始めた点が中心になる', async t => {
  const x = await env.open(t, blankBook({sheet: {}}));
  const c3 = await rect(x, '#cell-C3'), e8 = await rect(x, '#cell-E8');
  const p = await draw(x, '正方形/長方形', {x: c3.l + 7, y: c3.t + 5}, {x: e8.l + 9, y: e8.t + 4}, ALT);
  const r1 = await rect(x, `[data-shape="${p.id}"]`);
  assert.ok(near(r1.l, c3.l) && near(r1.t, c3.t) && near(r1.r, e8.l) && near(r1.b, e8.t), `角が枠線に合う ${JSON.stringify(r1)}`);
  const se = await at(x, `[data-shape="${p.id}"] .shape-handle.se`), f12 = await rect(x, '#cell-F12');
  await x.page.drag(se, {x: f12.l + 6, y: f12.t + 5}, {modifiers: ALT});
  const r2 = await rect(x, `[data-shape="${p.id}"]`);
  assert.ok(near(r2.r, f12.l) && near(r2.b, f12.t), `引いた角が枠線に合う ${JSON.stringify(r2)}`);
  await x.clickCell('J2');
  const h10 = await rect(x, '#cell-H10'), q = await draw(x, '楕円', {x: h10.l + 40, y: h10.t + 10}, {x: h10.l + 100, y: h10.t + 40}, CTRL);
  const r3 = await rect(x, `[data-shape="${q.id}"]`);
  assert.ok(near(r3.w, 120) && near(r3.h, 60) && near(r3.l + r3.w / 2, h10.l + 40) && near(r3.t + r3.h / 2, h10.t + 10), `中心から 120×60 ${JSON.stringify(r3)}`);
});

test('ドラッグの途中で Esc を押すと移動が取り消され、描いている途中の Esc は図形を入れない。途中で Ctrl を押して離すとコピーになる', async t => {
  const x = await env.open(t, blankBook({sheet: {shapes: [BOX]}}));
  await choose(x, 'a');
  const before = await item(x, 'a'), p = await at(x, '[data-shape="a"] .shape-hit path');
  await x.page.mouse.down(p.x, p.y);
  await x.page.mouse.move(p.x + 80, p.y + 40, {buttons: 1});
  await x.press('Escape');
  await x.page.mouse.move(p.x + 120, p.y + 60, {buttons: 1});
  await x.page.mouse.up(p.x + 120, p.y + 60);
  assert.deepEqual(await item(x, 'a'), before, '元の所のまま');
  await x.click('[data-tab="insert"]');
  await x.click('#insert-shape');
  await x.click('#shape-gallery [title="楕円"]');
  const c12 = await rect(x, '#cell-C12');
  await x.page.mouse.move(c12.l + 5, c12.t + 5);
  await x.page.mouse.down(c12.l + 5, c12.t + 5);
  await x.page.mouse.move(c12.l + 90, c12.t + 50, {buttons: 1});
  await x.press('Escape');
  await x.page.mouse.up(c12.l + 90, c12.t + 50);
  assert.equal((await saved(x)).shapes.length, 1, '図形は入らない');
  await choose(x, 'a');
  const q = await at(x, '[data-shape="a"] .shape-hit path');
  await x.page.mouse.down(q.x, q.y);
  await x.page.mouse.move(q.x + 50, q.y + 80, {buttons: 1});
  await x.page.mouse.move(q.x + 100, q.y + 120, {buttons: 1, modifiers: CTRL});
  await x.page.mouse.up(q.x + 100, q.y + 120, {modifiers: CTRL});
  const s = await saved(x);
  assert.equal(s.shapes.length, 2, 'コピーが入る');
  assert.deepEqual(find(s.shapes, 'a'), before, '元の図形は元の所');
});

test('図形を表示の下の端の先まで引くと、シートが自動でスクロールする', async t => {
  const x = await env.open(t, blankBook({sheet: {rows: 200, shapes: [BOX]}}));
  await choose(x, 'a');
  const p = await at(x, '[data-shape="a"] .shape-hit path'), vp = await rect(x, '#viewport');
  await x.page.mouse.down(p.x, p.y);
  await x.page.mouse.move(p.x, vp.b + 30, {buttons: 1});
  await new Promise(r => setTimeout(r, 700));
  await x.page.mouse.move(p.x, vp.b + 31, {buttons: 1});
  await x.page.mouse.up(p.x, vp.b + 31);
  assert.ok(await x.evaluate(() => document.getElementById('viewport').scrollTop) > 100, 'スクロールした');
  assert.ok((await item(x, 'a')).r > 20, '図形も下へ');
});

test('枠を固定してスクロールした後、固定した行の上に描いた図形と囲んで選ぶ図形は、ポインターの下の行のもの', async t => {
  const x = await env.open(t, blankBook({sheet: {rows: 200, freeze: {rows: 3, cols: 0}, shapes: [{...BOX, r: 1, c: 4, h: 30}]}}));
  await x.evaluate(() => { document.getElementById('viewport').scrollTop = 220; });
  await x.frames();
  const b2 = await rect(x, '#cell-B2');
  const p = await draw(x, '正方形/長方形', {x: b2.l + 2, y: b2.t + 2}, {x: b2.l + 60, y: b2.t + 30});
  assert.equal(p.r, 1, '固定した 2 行目に入る');
  const seen = await rect(x, `[data-shape="${p.id}"]`);
  assert.ok(near(seen.t, b2.t + 2, 2), '描いた所に見える');
  await x.clickCell('H20');
  await x.click('#object-select');
  const a = await rect(x, '[data-shape="a"]');
  await x.page.drag({x: a.l - 10, y: a.t - 3}, {x: a.r + 10, y: a.b + 3});
  assert.equal(await x.evaluate(() => document.querySelector('#pictures .picked')?.dataset.shape), 'a', '固定した行の図形が選ばれる');
});

test('固定した行の画像を、スクロールした状態で固定していない所へドラッグすると、離した所に見える', async t => {
  const b = blankBook({sheet: {rows: 200, freeze: {rows: 3, cols: 0}, images: [{id: 'p', asset: 'img', r: 0, c: 2, x: 0, y: 0, w: 80, h: 40}]}});
  b.assets = {img: PNG_1PX};
  const x = await env.open(t, b);
  await x.evaluate(() => { document.getElementById('viewport').scrollTop = 300; });
  await x.frames();
  await x.click('[data-picture="p"] img', {hitCheck: false});
  const before = await rect(x, '[data-picture="p"]'), c = {x: before.l + 40, y: before.t + 20};
  await x.page.drag(c, {x: c.x, y: c.y + 250}, {steps: 8});
  const after = await rect(x, '[data-picture="p"]');
  assert.ok(near(after.t, before.t + 250, 2), `離した所 ${before.t} → ${after.t}`);
  assert.ok((await item(x, 'p')).r >= 3, '固定していない行に移る');
});

test('倍率 50% でも、下の行に置いた画像と図形はアンカーのセルの左上に描かれる', async t => {
  const b = blankBook({sheet: {rows: 150, images: [{id: 'p', asset: 'img', r: 99, c: 1, x: 0, y: 0, w: 40, h: 20}], shapes: [{...BOX, r: 99, c: 3}]}});
  b.assets = {img: PNG_1PX};
  const x = await env.open(t, b);
  await x.evaluate(() => { const z = document.getElementById('zoom'); z.value = '50'; z.dispatchEvent(new Event('input', {bubbles: true})); z.dispatchEvent(new Event('change', {bubbles: true})); });
  await x.evaluate(() => document.getElementById('cell-B100').scrollIntoView());
  await x.frames();
  const [pic, cellB, shape, cellD] = [await rect(x, '[data-picture="p"]'), await rect(x, '#cell-B100'), await rect(x, '[data-shape="a"]'), await rect(x, '#cell-D100')];
  assert.ok(near(pic.t, cellB.t, 1) && near(pic.l, cellB.l, 1), `画像 ${JSON.stringify([pic, cellB])}`);
  assert.ok(near(shape.t, cellD.t, 1) && near(shape.l, cellD.l, 1), `図形 ${JSON.stringify([shape, cellD])}`);
});

test('選んだ1つの図形を Ctrl のクリックで外すと、名前ボックスと数式バーはセルに戻る。タブを押した後も矢印キーと Delete は図形に効く', async t => {
  const x = await env.open(t, blankBook({sheet: {cells: {C3: {t: 's', v: 'セル'}}, shapes: [BOX]}}));
  await x.clickCell('C3');
  await choose(x, 'a');
  await choose(x, 'a', {modifiers: CTRL});
  assert.deepEqual([await x.nameBox(), await x.formula()], ['C3', 'セル']);
  await choose(x, 'a');
  await x.click('[data-tab="shape"]');
  const before = await item(x, 'a');
  await x.press('ArrowRight');
  assert.notDeepEqual(await item(x, 'a'), before, '→ で動く');
  await x.click('[data-tab="home"]');
  await x.press('Delete');
  assert.equal((await saved(x)).shapes, undefined, 'Delete で消える');
  assert.equal((await saved(x)).cells.C3.v, 'セル');
});

test('「オブジェクトの選択」は Esc で終わる。図形を描いて「図形の書式」タブに替わっても、シートは上下に動かない', async t => {
  const x = await env.open(t, blankBook({sheet: {}}));
  await x.click('#object-select');
  assert.equal(await x.evaluate(() => document.getElementById('object-select').getAttribute('aria-pressed')), 'true');
  await x.press('Escape');
  assert.equal(await x.evaluate(() => document.getElementById('object-select').getAttribute('aria-pressed')), 'false');
  const top0 = (await rect(x, '#viewport')).t;
  const c3 = await rect(x, '#cell-C3');
  await draw(x, '正方形/長方形', {x: c3.l + 5, y: c3.t + 5}, {x: c3.l + 80, y: c3.t + 40});
  assert.equal(await x.evaluate(() => document.getElementById('ribbon-shape').hidden), false, '図形の書式タブ');
  assert.equal((await rect(x, '#viewport')).t, top0, 'シートの位置は同じ');
});

test('90°回した図形をコピーしてセルに貼ると、見えている左上がそのセルの左上に来る', async t => {
  const x = await env.open(t, blankBook({sheet: {shapes: [{id: 'r', shape: 'rect', r: 4, c: 1, x: 0, y: 0, w: 120, h: 40, rot: 90}]}}));
  await choose(x, 'r');
  const n = await x.evaluate(() => window.__testClipboard.writes);
  await x.copy();
  await x.waitFor(n => window.__testClipboard.writes > n, {message: 'コピー'}, n);
  await x.clickCell('F10');
  await x.evaluate(async () => { const [it] = await navigator.clipboard.read(), blob = await it.getType('image/png'), data = new DataTransfer(), target = document.activeElement || document.body;
    data.items.add(new File([blob], 'picture.png', {type: 'image/png'})); target.dispatchEvent(new ClipboardEvent('paste', {clipboardData: data, bubbles: true, cancelable: true, composed: true})); });
  await x.frames();
  const s = await saved(x), copy = s.shapes.at(-1), seen = await rect(x, `[data-shape="${copy.id}"] .shape-art`), f10 = await rect(x, '#cell-F10');
  assert.notEqual(copy.id, 'r');
  assert.ok(near(seen.l, f10.l, 1.5) && near(seen.t, f10.t, 1.5), `見えている左上が F10 ${JSON.stringify([seen, f10])}`);
});

// 図形の多いシート：描き直すときは、見た目が前と同じ図形の要素を使い回し、位置だけを直す（193個の図形を置いたシートで、
// ドラッグの1回ごとにすべての要素を作り直していて、1回に 0.3〜0.4 秒かかっていた）。
test('図形をドラッグしても、ほかの図形の要素は作り直さない。回した図形だけが描き直され、元に戻すと元の向きと位置に戻る', async t => {
  const x = await env.open(t, blankBook({sheet: {shapes: [BOX, {id: 'b', shape: 'ellipse', r: 6, c: 4, x: 0, y: 0, w: 80, h: 60},
    {id: 'c', shape: 'rightArrow', r: 12, c: 1, x: 0, y: 0, w: 100, h: 40}]}}));
  const mark = () => x.evaluate(() => { for (const el of document.querySelectorAll('#pictures > .shape')) el.dataset.mark = 'kept'; });
  const kept = () => x.evaluate(() => Object.fromEntries([...document.querySelectorAll('#pictures > .shape')].map(el => [el.dataset.shape, el.dataset.mark === 'kept'])));
  const turned = id => x.evaluate(id => document.querySelector(`[data-shape="${id}"].shape`).style.rotate, id);
  await choose(x, 'a');
  await mark();
  const a0 = await rect(x, '[data-shape="a"].shape');
  await x.page.drag({x: a0.l + 20, y: a0.t + 40}, {x: a0.l + 80, y: a0.t + 70}, {steps: 6});
  const a1 = await rect(x, '[data-shape="a"].shape');
  assert.ok(a1.l > a0.l + 40 && a1.t > a0.t + 15, `A が動く ${JSON.stringify([a0, a1])}`);
  assert.deepEqual(await kept(), {a: true, b: true, c: true}, '動かした図形も、ほかの図形も、同じ要素のまま');
  await choose(x, 'b');
  await mark();
  await x.press('Alt+ArrowRight');
  assert.equal(await turned('b'), '15deg', 'B が 15° 回る');
  assert.deepEqual(await kept(), {a: true, b: false, c: true}, '回した図形だけを描き直す');
  await x.press('Control+z');
  assert.equal(await turned('b'), '0deg', '元に戻すと、B は回す前の向き');
  await x.press('Control+z');
  const a2 = await rect(x, '[data-shape="a"].shape');
  assert.ok(near(a2.l, a0.l) && near(a2.t, a0.t), `もう一度元に戻すと、A は元の位置 ${JSON.stringify([a0, a2])}`);
  const a = await item(x, 'a'), b = await item(x, 'b');
  assert.deepEqual([a.r, a.c, a.x, a.y, b.rot], [6, 1, 0, 0, undefined], '保存される表も元どおり');
});

test('図形の一覧で選んだ後は、選んでいるセルのフィルハンドルの上から引いても、オートフィルせずに図形を描く', async t => {
  const x = await env.open(t, blankBook({sheet: {cells: {B2: {t: 'n', v: 1}}}}));
  await x.clickCell('B2');
  const h = await at(x, '#fill-handle');
  await x.click('[data-tab="insert"]');
  await x.click('#insert-shape');
  await x.click('#shape-gallery [title="正方形/長方形"]');
  await x.page.drag({x: h.x, y: h.y}, {x: h.x + 150, y: h.y + 80});
  const k = (await saved(x)).shapes?.[0];
  assert.ok(k && near(k.w, 150, 3) && near(k.h, 80, 3), `図形が描かれる ${JSON.stringify(k)}`);
  assert.deepEqual(Object.keys((await saved(x)).cells), ['B2'], 'セルは増えない');
});

// デスクトップ版Excel 16.0 の画面を取り込んで確かめた（2026-12-01）：画像は選択の緑の枠とフィルハンドルより手前に
// 描かれる。編集中のセルの入力欄は画像より手前に出る。
test('画像と図形は、選んだセルの緑の枠とフィルハンドルより手前に描き、押すと画像が選ばれる。入力欄は画像より手前', async t => {
  for (const freeze of [undefined, {rows: 2, cols: 1}]) {
    const x = await env.open(t, blankBook({assets: {p: PNG_1PX}, sheet: {freeze, images: [{id: 'p1', asset: 'p', r: 3, c: 1, x: 0, y: 0, w: 200, h: 110}]}}));
    await x.select('C5');
    const under = await x.evaluate(() => {
      const z = el => Number(getComputedStyle(el).zIndex), handle = document.getElementById('fill-handle').getBoundingClientRect();
      const hit = document.elementFromPoint(handle.left + handle.width / 2, handle.top + handle.height / 2);
      return {selection: z(document.getElementById('selection')), picture: z(document.querySelector('[data-picture="p1"]')), hit: !!hit.closest('[data-picture]')};
    });
    // 同じ重なりの順位なら、ページで後に置いた画像が手前になる。
    assert.ok(under.selection <= under.picture && under.hit, JSON.stringify({freeze, under}));
    await x.type('a');
    const editor = await x.evaluate(() => { const r = document.getElementById('cell-editor').getBoundingClientRect(); return document.elementFromPoint(r.left + 5, r.top + 5)?.id; });
    assert.equal(editor, 'cell-editor');
    await x.press('Escape');
  }
});

test('図形が無い所の選択の枠は、固定した行と列のセルより手前に見える', async t => {
  const x = await env.open(t, blankBook({sheet: {freeze: {rows: 3, cols: 2}}}));
  for (const a of ['A1', 'D2', 'A6', 'E8']) {
    await x.clickCell(a);
    const z = await x.evaluate(a => ({selection: Number(getComputedStyle(document.getElementById('selection')).zIndex), cell: Number(getComputedStyle(document.getElementById('cell-' + a)).zIndex) || 0}), a);
    assert.ok(z.selection >= z.cell, `${a} ${JSON.stringify(z)}`);
  }
});

test('画像の右下を引いて大きさを変えても、左上は元のセルのまま（左の列の幅を変えても画像はついて動く）', async t => {
  const x = await env.open(t, blankBook({assets: {p: PNG_1PX}, sheet: {images: [{id: 'p1', asset: 'p', r: 1, c: 1, x: 0, y: 0, w: 300, h: 180}]}}));
  await x.page.click(await at(x, '[data-picture="p1"]'));
  for (const [dx, dy] of [[-33, -7], [-41, -13], [17, 5]]) {
    const se = await at(x, '.handle-frame .shape-handle.se');
    await x.page.drag(se, {x: se.x + dx, y: se.y + dy}, {steps: 5});
    const p = await item(x, 'p1');
    assert.deepEqual([p.r, p.c, p.x, p.y], [1, 1, 0, 0], JSON.stringify(p));
  }
});

test('画像の右クリックには「テキストの編集」を出さず、画像のダブルクリックで「図の形式」タブを開く', async t => {
  const x = await env.open(t, blankBook({assets: {p: PNG_1PX}, sheet: {images: [{id: 'p1', asset: 'p', r: 3, c: 1, x: 0, y: 0, w: 120, h: 60}], shapes: [BOX]}}));
  const menu = () => x.evaluate(() => [...document.querySelectorAll('#popup-menu button')].filter(b => b.getClientRects().length).map(b => b.querySelector('.label')?.textContent));
  await x.page.click(await at(x, '[data-picture="p1"]'), {button: 'right'});
  assert.ok(!(await menu()).includes('テキストの編集'), JSON.stringify(await menu()));
  await x.press('Escape');
  await choose(x, 'a', {button: 'right'});
  assert.ok((await menu()).includes('テキストの編集'), '図形には出す');
  await x.press('Escape');
  await x.clickCell('H2');
  await x.page.dblclick(await at(x, '[data-picture="p1"]'));
  assert.equal(await x.evaluate(() => document.getElementById('ribbon-shape').hidden), false);
});

// デスクトップ版Excel 16.0 で、テキスト ボックスをクリックで置いて測った（2026-12-01）：塗りも枠線もなく、
// 折り返さず、文字に合わせて幅と高さが広がる。ドラッグで描いたものは白地に灰色の枠で、大きさは変わらない。
test('クリックで置いたテキスト ボックスは、塗りと枠線がなく、打った文字に合わせて広がる。ドラッグで描いたものは大きさが変わらない', async t => {
  const x = await env.open(t, blankBook({sheet: {}}));
  const textbox = async (from, to) => {
    await x.click('[data-tab="insert"]');
    await x.click('[data-action="textbox"]');
    if (to) await x.page.drag(from, to); else await x.page.click(from);
  };
  const last = async () => (await saved(x)).shapes.at(-1);
  await textbox(await at(x, '#cell-B3'));
  const empty = await rect(x, '#pictures > .shape');
  assert.ok(empty.w < 40 && empty.h < 45, `空のうちは小さい ${JSON.stringify(empty)}`);
  await x.type('短い');
  const short = await rect(x, '#pictures > .shape');
  await x.type('文章を打ち続けると、折り返さずに右へ広がる');
  const long = await rect(x, '#pictures > .shape');
  assert.ok(long.w > short.w + 150 && near(long.h, short.h, 2) && near(long.l, short.l) && near(long.t, short.t), JSON.stringify({short, long}));
  await x.press('Enter');
  await x.type('二行目');
  const two = await rect(x, '#pictures > .shape');
  assert.ok(two.h > long.h + 15 && near(two.w, long.w, 2), JSON.stringify({long, two}));
  await x.press('Escape');
  await x.press('Escape');
  let k = await last();
  assert.deepEqual([k.s.fill, k.s.line, k.r, k.c], ['none', 'none', 2, 1]);
  assert.ok(near(k.w, two.w) && near(k.h, two.h), `閉じた後も同じ大きさ ${JSON.stringify([k, two])}`);
  const lines = await x.evaluate(() => { const span = document.querySelector('#pictures .shape-text span'); const range = document.createRange(); range.selectNodeContents(span); return new Set([...range.getClientRects()].map(r => Math.round(r.top))).size; });
  assert.equal(lines, 2, '改行した所だけで行が変わる');
  await x.page.click(await at(x, '#pictures > .shape .shape-hit path'));
  await x.press('F2');
  await x.type('長く'.repeat(20));
  await x.press('Escape');
  assert.ok((await last()).w > k.w + 100, '打ち直しても広がる');
  await x.press('Control+z');
  assert.deepEqual([(await last()).w, (await last()).text], [k.w, k.text], '元に戻すと文字も大きさも戻る');
  await x.press('Escape');
  await textbox(await at(x, '#cell-B10'), await at(x, '#cell-D12'));
  const drawn = await rect(x, '#pictures > .shape:nth-of-type(2)');
  await x.type('ドラッグで描いた箱の中の長い文章は、箱の幅で折り返して、箱の大きさは変わらない');
  await x.press('Escape');
  k = await last();
  assert.ok(near(k.w, drawn.w) && near(k.h, drawn.h), JSON.stringify([k, drawn]));
  assert.equal(k.s?.fill, undefined);
});

test('図形を選んだままシートを切り替えると、ステータスバーは「準備完了」に戻る', async t => {
  const book = blankBook({sheet: {shapes: [BOX]}});
  book.sheets.push({id: 's2', name: 'Sheet2', rows: 30, cols: 12, cells: {}, merges: [], rowHeights: [], colWidths: []});
  const x = await env.open(t, book);
  await choose(x, 'a');
  assert.match(await x.status(), /選択しました/);
  await x.click('#sheet-tabs [data-sheet="s2"]');
  assert.equal(await x.status(), '準備完了');
});
