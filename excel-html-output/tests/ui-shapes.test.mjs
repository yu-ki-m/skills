// 図形：一覧からの挿入、文字の入力（IME も）、選択・移動・コピー、大きさ・回転・形の調整、線の端、数式バーでのセルへの
// 結び付け、行の挿入と削除、ホームと図形の書式タブの書式、削除と元に戻す、コピーと貼り付け、倍率。
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {useBrowser} from './lib/app.mjs';
import {blankBook} from './lib/workbook.mjs';

const env = useBrowser();
const book = blankBook({sheet: {
  cells: {B2: {t: 'n', v: 1234.5, s: {numFmt: '#,##0.00', bold: true, color: '#c00000'}}, B3: {t: 's', v: '受付'}},
  shapes: [{id: 'a', shape: 'roundRect', r: 3, c: 2, x: 0, y: 0, w: 120, h: 60, text: '受付'},
    {id: 'l', shape: 'straightConnector1', r: 9, c: 2, x: 0, y: 0, w: 120, h: 40, s: {tailEnd: 'triangle'}}],
}});
const turned = blankBook({sheet: {shapes: [{id: 'a', shape: 'rect', r: 6, c: 3, x: 0, y: 0, w: 120, h: 60, rot: 90}]}});

/** The shapes on the screen, in their order (back to front). */
const shapes = x => x.evaluate(() => [...document.querySelectorAll('#pictures .shape')].map(el => {
  const r = el.getBoundingClientRect();
  return {id: el.dataset.shape, picked: el.classList.contains('picked'), text: el.querySelector('.shape-text')?.textContent ?? '', rotate: el.style.rotate,
    left: r.left, top: r.top, width: r.width, height: r.height,
    // The handles of a chosen shape are in a frame of their own above every object (Excel draws them on top).
    handles: document.querySelectorAll(`.handle-frame[data-shape="${CSS.escape(el.dataset.shape)}"] .shape-handle`).length};
}));
/** The shapes of the book, as handed to the AI. */
const saved = async x => (await x.state()).sheet('main').shapes ?? [];
const at = (x, selector) => x.point(selector, {hitCheck: false});
const near = (a, b, tolerance = 1.5) => Math.abs(a - b) <= tolerance;
const chosen = x => x.evaluate(() => ({id: document.querySelector('.shape.picked')?.dataset.shape ?? null, focus: document.activeElement?.id,
  typing: document.getElementById('shape-editor').classList.contains('typing'), tab: document.querySelector('.tabs .selected')?.dataset.tab,
  shapeTab: !document.querySelector('[data-tab="shape"]').hidden, nameBox: document.getElementById('name-box').value, formula: document.getElementById('formula').value}));
async function choose(x, id) {
  await x.page.click(await at(x, `[data-shape="${id}"] .shape-hit path`));
  assert.equal((await chosen(x)).id, id, '図形を選ぶ');
}

test('「挿入」→「図形」で一覧から選び、シートの上をドラッグすると、その大きさの図形が選ばれた状態で入る', async t => {
  const x = await env.open(t, book);
  await x.click('[data-tab="insert"]');
  await x.click('#insert-shape');
  assert.equal(await x.evaluate(() => document.querySelectorAll('#shape-gallery [data-gallery]').length), 193, 'Excel の分類で全部の図形');
  await x.click('#shape-gallery [title="楕円"]');
  assert.ok(await x.evaluate(() => document.getElementById('viewport').classList.contains('drawing')), '描く状態（十字のポインター）');
  // F6 as it is now: the ribbon of 図形の書式, which comes after, is not as tall as that of 挿入.
  const from = await at(x, '#cell-F6'), to = {x: from.x + 150, y: from.y + 90}, f6 = await x.cell('F6');
  await x.page.drag(from, to);
  const added = (await saved(x)).at(-1);
  assert.equal(added.shape, 'ellipse');
  assert.deepEqual({r: added.r, c: added.c, w: added.w, h: added.h}, {r: 5, c: 5, w: 150, h: 90}, 'ドラッグした範囲の大きさで、始めたセルに置く');
  assert.ok(near(added.x, from.x - f6.rect.left) && near(added.y, from.y - f6.rect.top), 'ドラッグを始めた点が左上');
  const state = await chosen(x);
  assert.deepEqual({id: state.id, focus: state.focus, tab: state.tab, shapeTab: state.shapeTab}, {id: added.id, focus: 'shape-editor', tab: 'shape', shapeTab: true},
    '入れた図形が選ばれ、「図形の書式」タブに替わる');
  assert.equal(state.nameBox, '楕円 3', '名前ボックスには図形の名前');
  assert.equal(await x.evaluate(() => document.getElementById('viewport').classList.contains('drawing')), false, '一度描くと描く状態は終わる');
});

test('クリックだけでは 2.54cm 四方の図形、Shift のドラッグでは正円、線は 45° ずつ。Esc で挿入を取り消す', async t => {
  const x = await env.open(t, book);
  const gallery = async title => { await x.click('[data-tab="insert"]'); await x.click('#insert-shape'); await x.click(`#shape-gallery [title="${title}"]`); };
  await gallery('正方形/長方形');
  await x.page.click(await at(x, '#cell-F4'));
  assert.deepEqual((({w, h}) => ({w, h}))((await saved(x)).at(-1)), {w: 96, h: 96}, 'クリックだけでは 96px（2.54cm）四方');
  await gallery('楕円');
  const from = await at(x, '#cell-F12');
  await x.page.drag(from, {x: from.x + 120, y: from.y + 40}, {modifiers: 8});
  assert.deepEqual((({w, h}) => ({w, h}))((await saved(x)).at(-1)), {w: 120, h: 120}, 'Shift で縦横が同じ');
  await gallery('線');
  const start = await at(x, '#cell-B20');
  await x.page.drag(start, {x: start.x + 100, y: start.y + 90}, {modifiers: 8});
  const line = (await saved(x)).at(-1);
  assert.equal(line.shape, 'line');
  assert.ok(near(line.w, line.h, 1), 'Shift の線は 45°');
  const count = (await saved(x)).length;
  await gallery('楕円');
  await x.press('Escape');
  await x.page.click(await at(x, '#cell-H20'));
  assert.equal((await saved(x)).length, count, 'Esc の後のクリックでは図形は入らない');
  assert.equal(await x.activeCell(), 'H20');
});

test('選んだ図形に文字を打つと図形に入り（IMEの入力も）、Esc で入力を終え、もう一度の Esc で選択を外す', async t => {
  const x = await env.open(t, book);
  await choose(x, 'a');
  assert.equal((await chosen(x)).focus, 'shape-editor');
  await x.page.compose('かくにん');
  assert.equal((await chosen(x)).typing, true, '入力の途中から図形の文字を編集する');
  await x.type('確認');
  await x.press('Enter');
  await x.type('済み');
  await x.press('Escape');
  assert.deepEqual([(await chosen(x)).id, (await chosen(x)).typing], ['a', false], 'Esc で入力を終えても図形は選んだまま');
  assert.equal((await saved(x))[0].text, '受付確認\n済み', '前の文字の後に入り、Enter は改行');
  assert.equal((await shapes(x))[0].text, '受付確認\n済み');
  await x.press('Escape');
  const after = await chosen(x);
  assert.deepEqual([after.id, after.focus, after.shapeTab], [null, 'cell-editor', false], 'もう一度の Esc で選択を外し、セルに戻る');
  assert.equal((await x.cell('B3')).text, '受付', 'セルには入らない');
});

test('選んだ図形をもう一度クリックすると（ダブルクリック）文字の入力を始め、F2 でも始める。線には文字を入れられない', async t => {
  const x = await env.open(t, book);
  const p = await at(x, '[data-shape="a"] .shape-text span');
  await x.page.click(p);
  await x.page.click(p);
  assert.equal((await chosen(x)).typing, true);
  await x.type('A');
  await x.press('Escape');
  assert.equal((await saved(x))[0].text, '受付A');
  await x.press('F2');
  assert.equal((await chosen(x)).typing, true);
  await x.press('Escape');
  await x.press('Escape');
  await choose(x, 'l');
  await x.type('x');
  assert.equal((await chosen(x)).typing, false);
  assert.match(await x.status(), /線には文字を入力できません/);
  assert.equal((await saved(x))[1].text, undefined);
});

test('ドラッグで移動し（Shift で縦か横だけ）、Ctrl のドラッグでコピー、矢印キーで 1px ずつ、Tab で次の図形を選ぶ', async t => {
  const x = await env.open(t, book);
  await choose(x, 'a');
  const before = (await shapes(x))[0], p = await at(x, '[data-shape="a"] .shape-text span');
  await x.page.drag(p, {x: p.x + 100, y: p.y + 30});
  let now = (await shapes(x))[0];
  assert.ok(near(now.left - before.left, 100) && near(now.top - before.top, 30), '動かした分だけ動く');
  const q = await at(x, '[data-shape="a"] .shape-text span');
  await x.page.drag(q, {x: q.x + 60, y: q.y + 20}, {modifiers: 8});
  const locked = (await shapes(x))[0];
  assert.ok(near(locked.left - now.left, 60) && near(locked.top, now.top), 'Shift では横だけ');
  const r = await at(x, '[data-shape="a"] .shape-text span');
  await x.page.drag(r, {x: r.x, y: r.y + 80}, {modifiers: 2});
  const list = await shapes(x);
  assert.equal(list.length, 3, 'Ctrl のドラッグでは、コピーがドラッグした先に入る');
  assert.ok(near(list[0].top, locked.top) && near(list[2].top - locked.top, 80), '元の図形は動かない');
  assert.equal((await chosen(x)).id, list[2].id, 'コピーが選ばれる');
  const copy = list[2];
  await x.press('ArrowRight');
  await x.press('ArrowRight');
  await x.press('ArrowUp');
  now = (await shapes(x))[2];
  assert.ok(near(now.left - copy.left, 2, 0.5) && near(now.top - copy.top, -1, 0.5), '矢印キーで 1px ずつ');
  await x.press('Tab');
  assert.equal((await chosen(x)).id, 'a', 'Tab で次（最後の次は最初）の図形');
  const items = await saved(x);
  assert.equal(items[2].text, '受付', 'コピーには文字も入る');
  assert.notEqual(items[2].id, 'a');
});

test('白い丸で大きさを変え、Shift で縦横比を保ち、反対の辺を越えると裏返る。回した図形でも反対の辺は動かない', async t => {
  const x = await env.open(t, book);
  await choose(x, 'a');
  const se = await at(x, '[data-shape="a"] .shape-handle.se');
  await x.page.drag(se, {x: se.x + 40, y: se.y + 20});
  assert.deepEqual((({w, h}) => ({w, h}))((await saved(x))[0]), {w: 160, h: 80});
  const se2 = await at(x, '[data-shape="a"] .shape-handle.se');
  await x.page.drag(se2, {x: se2.x + 80, y: se2.y + 10}, {modifiers: 8});
  assert.deepEqual((({w, h}) => ({w, h}))((await saved(x))[0]), {w: 240, h: 120}, 'Shift では縦横比 2:1 のまま');
  const left = (await shapes(x))[0].left, e = await at(x, '[data-shape="a"] .shape-handle.e');
  await x.page.drag(e, {x: e.x - 300, y: e.y});
  const flipped = (await saved(x))[0];
  assert.deepEqual([flipped.w, flipped.flipH], [60, true], '左の辺を越えると左右が裏返る');
  assert.ok(near((await shapes(x))[0].left, left - 60), '越えた分だけ左へ広がる');

  const y = await env.open(t, turned);
  await choose(y, 'a');
  // Turned by 90°, the shape's right edge (handle e) is at the bottom on the screen, and its left edge (w) at the top.
  const w0 = await at(y, '[data-shape="a"] .shape-handle.w'), e0 = await at(y, '[data-shape="a"] .shape-handle.e');
  assert.ok(e0.y > w0.y + 100);
  await y.page.drag(e0, {x: e0.x, y: e0.y + 30});
  const w1 = await at(y, '[data-shape="a"] .shape-handle.w'), item = (await saved(y))[0];
  assert.deepEqual([item.w, item.h, item.rot], [150, 60, 90]);
  assert.ok(near(w1.x, w0.x) && near(w1.y, w0.y), '反対の辺（画面では上）は動かない');
});

test('回転ハンドルで回し（Shift で 15° ずつ）、黄色い丸で形を調整する', async t => {
  const x = await env.open(t, book);
  await choose(x, 'a');
  // roundRect 120 × 60: its yellow handle is at x = 60 · adj / 100000 on the top edge (10px for Excel's 16667).
  const adj = await at(x, '[data-shape="a"] .shape-adjust');
  await x.page.drag(adj, {x: adj.x + 14, y: adj.y + 5});
  assert.equal((await saved(x))[0].adj.adj, 40000, '黄色い丸を 24px の所へ動かすと、角の丸みは 24 / 60');
  const handle = await x.evaluate(() => parseFloat(document.querySelector('[data-shape="a"] .shape-adjust').style.left));
  assert.ok(near(handle, 24, 0.5), '黄色い丸はドラッグした位置へ（縦には動かない）');
  const box = (await shapes(x))[0], centre = {x: box.left + box.width / 2, y: box.top + box.height / 2};
  const knob = await at(x, '[data-shape="a"] .shape-rotate');
  await x.page.drag(knob, {x: centre.x + 100, y: centre.y - 90});
  assert.equal((await saved(x))[0].rot, 48, '中心から見た角度（上が 0°、右回り）');
  const knob2 = await at(x, '[data-shape="a"] .shape-rotate');
  await x.page.drag(knob2, {x: centre.x + 100, y: centre.y - 80}, {modifiers: 8});
  assert.equal((await saved(x))[0].rot, 45, 'Shift では 15° ずつ');
  await x.click('[data-tab="shape"]');
  await x.palette('#shape-rotate', '左へ 90 度回転');
  await x.palette('#shape-rotate', '左へ 90 度回転');
  assert.equal((await saved(x))[0].rot, 225);
  await x.palette('#shape-rotate', '右へ 90 度回転');
  assert.equal((await saved(x))[0].rot, 315);
  await x.palette('#shape-rotate', '左右反転');
  const flipped = (await saved(x))[0];
  assert.deepEqual([flipped.rot, flipped.flipH], [45, true], '左右反転は見えている形を裏返すので、回転は逆向きになる（Excel と同じ）');
  await x.palette('#shape-rotate', '左右反転');
  await x.palette('#shape-rotate', '左へ 90 度回転');
  assert.equal((await saved(x))[0].rot, 225);
  for (let i = 0; i < 3; i++) await x.palette('#shape-rotate', '左へ 90 度回転');
  assert.equal((await saved(x))[0].rot, 315);
  await x.palette('#shape-rotate', '右へ 90 度回転');
  await x.palette('#shape-rotate', '右へ 90 度回転');
  await x.palette('#shape-rotate', '左へ 90 度回転');
  await x.palette('#shape-rotate', '左へ 90 度回転');
  await x.palette('#shape-rotate', '左右反転');
  await x.palette('#shape-rotate', '左右反転');
  assert.equal((await saved(x))[0].flipH, undefined);
});

test('線の端をドラッグすると、その端だけが動き、向きは裏返りで持つ', async t => {
  const x = await env.open(t, book);
  await choose(x, 'l');
  assert.equal((await shapes(x))[1].handles, 2, '線のハンドルは両端の 2 つ');
  const start = await at(x, '[data-shape="l"] [data-handle="start"]'), end = await at(x, '[data-shape="l"] [data-handle="end"]');
  await x.page.drag(start, {x: end.x + 60, y: start.y});
  const line = (await saved(x))[1];
  assert.deepEqual({w: line.w, h: line.h, flipH: line.flipH, flipV: line.flipV}, {w: 60, h: 40, flipH: true, flipV: undefined}, '始点が終点の右上へ（左右だけ裏返る）');
  const end2 = await at(x, '[data-shape="l"] [data-handle="end"]');
  assert.ok(near(end2.x, end.x) && near(end2.y, end.y), '終点は動かない');
});

test('数式バーに =B2 と入れると、図形の文字がセル B2 の表示になり、セルの書式を受け継ぎ、セルを変えると文字も変わる', async t => {
  const x = await env.open(t, book);
  await choose(x, 'a');
  assert.equal((await chosen(x)).formula, '', '結び付けていない図形の数式バーは空');
  await x.click('#formula');
  await x.type('=b2');
  await x.press('Enter');
  assert.equal((await shapes(x))[0].text, '1,234.50');
  const item = (await saved(x))[0];
  assert.equal(item.textLink, 'B2');
  assert.deepEqual([item.s.bold, item.s.color], [true, '#c00000'], 'セルのフォントを受け継ぐ（Excel と同じ）');
  const state = await chosen(x);
  assert.deepEqual([state.id, state.focus, state.formula], ['a', 'shape-editor', '=$B$2'], 'Enter の後も図形を選んだまま。数式バーは絶対参照で示す');
  await x.type('x');
  assert.equal((await chosen(x)).typing, false, '結び付けた文字は打って変えられない');
  await x.press('Escape');
  await x.enter('B2', '42');
  assert.equal((await shapes(x))[0].text, '42.00', 'セルを変えると図形の文字も変わる');
  await choose(x, 'a');
  await x.click('#formula');
  await x.evaluate(() => { document.getElementById('formula').value = ''; });
  await x.type('=Sheet2!A1');
  await x.press('Enter');
  const dialog = await x.dialog();
  assert.match(dialog.body, /同じシートのセルにだけ/);
  await x.answer('ok');
  await choose(x, 'a');
  await x.click('#formula');
  await x.evaluate(() => { document.getElementById('formula').value = ''; });
  await x.press('Enter');
  assert.equal((await saved(x))[0].textLink, undefined, '空にして Enter で結び付きが外れる');
  assert.equal((await shapes(x))[0].text, '受付', '図形の元の文字に戻る');
});

test('Excel の手順で図形の文字をセルに結ぶ: 数式バーに = を打ってからセルをクリックすると番地が入り、図形を選んだまま Enter で結ぶ', async t => {
  const x = await env.open(t, book);
  await choose(x, 'a');
  await x.click('#formula');
  await x.type('=');
  await x.clickCell('B3');
  assert.equal(await x.value('formula'), '=$B$3', 'クリックしたセルの番地（絶対参照）が入る');
  assert.equal((await chosen(x)).id, 'a', '図形は選んだまま');
  assert.equal(await x.activeElement(), 'formula', '数式バーで打ち続けられる');
  await x.clickCell('B2');
  assert.equal(await x.value('formula'), '=$B$2', 'もう一度クリックすると番地を入れ替える');
  await x.press('Enter');
  assert.equal((await saved(x))[0].textLink, 'B2');
  assert.equal((await shapes(x))[0].text, '1,234.50');
});

test('図形の数式バーに =B3 と打って、Enter ではなく別のセルや図形をクリックして離れても、その図形に結ぶ', async t => {
  const x = await env.open(t, book);
  await choose(x, 'a');
  await x.click('#formula');
  await x.type('=B3 ');
  await x.clickCell('F12');
  assert.equal((await saved(x))[0].textLink, 'B3', '離れたクリックで確定する（打った内容が消えない）');
  assert.equal(await x.activeCell(), 'F12');
  assert.equal(await x.status(), '準備完了', '図形の選択が外れたことがステータスバーにも出る');
  await choose(x, 'a');
  await x.click('#formula');
  await x.evaluate(() => { document.getElementById('formula').value = ''; });
  await x.type('=B2');
  await choose(x, 'l');
  assert.equal((await saved(x))[0].textLink, 'B2', '別の図形をクリックしても、打っていた図形に結ぶ');
  assert.equal((await saved(x))[1].textLink, undefined);
});

test('行を挿入すると図形と結び付けたセルが動き、結び付けたセルの行を削除すると #REF! になる', async t => {
  const x = await env.open(t, blankBook({sheet: {cells: {B5: {t: 's', v: '値'}}, shapes: [{id: 'a', shape: 'rect', r: 6, c: 2, x: 0, y: 0, w: 120, h: 40, textLink: 'B5'}]}}));
  await x.select('A2');
  await x.action('insert-row');
  const moved = (await saved(x))[0];
  assert.deepEqual([moved.r, moved.textLink], [7, 'B6'], '図形も結び付けたセルも 1 行下へ');
  assert.equal((await shapes(x))[0].text, '値');
  await x.select('A6');
  await x.action('delete-row');
  await x.answer('ok');
  assert.equal((await saved(x))[0].textLink, '#REF!');
  assert.equal((await shapes(x))[0].text, '#REF!');
});

test('ホームのフォント・太字・文字色・配置・塗りつぶしの色は、選んだ図形の文字と塗りに効く', async t => {
  const x = await env.open(t, book);
  await choose(x, 'a');
  await x.click('[data-style="bold"]');
  await x.typeInto('#font-size', '16');
  await x.palette('#font-color-menu', '赤');
  await x.setControl('align', 'center');
  await x.setControl('valign', 'middle');
  await x.palette('#fill-color-menu', '黄');
  assert.deepEqual((await saved(x))[0].s, {bold: true, size: 16, color: '#ff0000', align: 'center', valign: 'middle', fill: '#ffff00'});
  const look = await x.evaluate(() => { const t = document.querySelector('[data-shape="a"] .shape-text'), p = document.querySelector('[data-shape="a"] .shape-art path');
    return {weight: t.style.fontWeight, size: t.style.fontSize, align: t.style.textAlign, justify: t.style.justifyContent, fill: p.getAttribute('fill')}; });
  assert.deepEqual(look, {weight: '700', size: '16pt', align: 'center', justify: 'center', fill: '#ffff00'});
  assert.equal((await x.cell('A1')).style.fontWeight, '400', 'セルには効かない');
  await x.press('Control+B');
  assert.equal((await saved(x))[0].s.bold, false, 'Ctrl+B でも図形の文字の太字を切り替える');
});

test('「図形の書式」タブで、塗りと枠線、線の太さと種類、矢印、前後の順序、反転、サイズ、図形の変更ができる', async t => {
  const x = await env.open(t, book);
  await choose(x, 'a');
  await x.click('[data-tab="shape"]');
  await x.palette('#shape-fill-menu', '塗りつぶしなし');
  await x.palette('#shape-line-menu', '緑');
  await x.setControl('shape-line-width', '3');
  await x.setControl('shape-line-dash', 'dash');
  assert.deepEqual((await saved(x))[0].s, {fill: 'none', line: '#00b050', lineWidth: 3, lineDash: 'dash'});
  assert.equal(await x.evaluate(() => document.getElementById('shape-head').disabled), true, '矢印は線だけ');
  await x.click('[data-action="shape-forward"]');
  assert.deepEqual((await saved(x)).map(p => p.id), ['l', 'a'], '前面へ');
  await x.palette('#shape-back-menu', '最背面へ移動');
  assert.deepEqual((await saved(x)).map(p => p.id), ['a', 'l'], '最背面へ');
  await x.palette('#shape-rotate', '上下反転');
  assert.equal((await saved(x))[0].flipV, true);
  await x.typeInto('#shape-width', '5.08');
  assert.equal((await saved(x))[0].w, 192, '5.08cm は 192px');
  await x.click('#shape-change');
  await x.click('#shape-gallery [title="矢印: 右"]');
  const changed = (await saved(x))[0];
  assert.deepEqual([changed.shape, changed.text, changed.s.lineDash], ['rightArrow', '受付', 'dash'], '形だけが変わる');
  await choose(x, 'l');
  await x.setControl('shape-head', 'oval');
  assert.deepEqual((await saved(x))[1].s, {tailEnd: 'triangle', headEnd: 'oval'});
});

test('Delete で図形を削除し、Ctrl+Z で戻し、Ctrl+Y でやり直す。セルを選ぶとタブはホームに戻る', async t => {
  const x = await env.open(t, book);
  await choose(x, 'a');
  await x.press('Delete');
  assert.deepEqual((await saved(x)).map(p => p.id), ['l']);
  await x.press('Control+Z');
  assert.deepEqual((await saved(x)).map(p => p.id), ['a', 'l']);
  await x.press('Control+Y');
  assert.deepEqual((await saved(x)).map(p => p.id), ['l']);
  await x.press('Control+Z');
  await choose(x, 'a');
  await x.click('[data-tab="shape"]');
  await x.clickCell('B3');
  const state = await chosen(x);
  assert.deepEqual([state.id, state.tab, state.shapeTab, state.nameBox, state.focus], [null, 'home', false, 'B3', 'cell-editor']);
});

test('Ctrl+C で図形を図（PNG）としてコピーし、このページに貼ると図形として入る。Ctrl+D で複製する', async t => {
  const x = await env.open(t, book);
  await choose(x, 'a');
  const copied = await x.copy();
  assert.equal(copied.prevented, true);
  await x.waitFor(() => /図形をコピーしました/.test(document.getElementById('status').textContent), {message: 'コピーの完了'});
  const clip = await x.clipboard();
  assert.deepEqual(clip.map(c => c.type), ['image/png'], 'Excel には図として貼れるよう PNG だけ');
  const size = await x.evaluate(async () => { const [item] = await navigator.clipboard.read(), blob = await item.getType('image/png'), bitmap = await createImageBitmap(blob); return {w: bitmap.width, h: bitmap.height}; });
  assert.deepEqual(size, {w: 136, h: 76}, '図形の大きさに、線と矢印の余白');
  await x.clickCell('H12');
  await x.pastePicture({width: size.w, height: size.h});
  await x.waitFor(() => document.querySelectorAll('#pictures .shape').length === 3, {message: '図形の貼り付け'});
  const pasted = (await saved(x)).at(-1);
  assert.deepEqual({shape: pasted.shape, r: pasted.r, c: pasted.c, text: pasted.text}, {shape: 'roundRect', r: 11, c: 7, text: '受付'}, '選んだセルに、図形として');
  assert.equal((await x.state()).sheet('main').images, undefined, '画像にはならない');
  await x.press('Control+D');
  const items = await saved(x);
  assert.equal(items.length, 4);
  assert.deepEqual([items[3].r, items[3].c, items[3].x, items[3].y], [11, 7, 10, 10], 'Ctrl+D の複製は少しずらして置く');
  // Another picture of another size is a picture.
  await x.clickCell('B20');
  await x.pastePicture({width: 50, height: 30});
  await x.waitFor(() => document.querySelector('#pictures .picture'), {message: '画像の貼り付け'});
});

test('倍率 150% でも、ドラッグした距離どおりに動き、描ける', async t => {
  const x = await env.open(t, {...book, view: {zoom: 150}});
  await choose(x, 'a');
  const before = await saved(x), p = await at(x, '[data-shape="a"] .shape-text span');
  await x.page.drag(p, {x: p.x + 150, y: p.y + 60});
  const moved = (await saved(x))[0];
  const dx = (moved.c - before[0].c) * 96 + moved.x - before[0].x, dy = (moved.r - before[0].r) * 22 + moved.y - before[0].y;
  assert.deepEqual([dx, dy], [100, 40], '画面の 150px は表の 100px');
  await x.click('[data-tab="insert"]');
  await x.click('#insert-shape');
  await x.click('#shape-gallery [title="正方形/長方形"]');
  const from = await at(x, '#cell-B12');
  await x.page.drag(from, {x: from.x + 150, y: from.y + 75});
  assert.deepEqual((({w, h}) => ({w, h}))((await saved(x)).at(-1)), {w: 100, h: 50});
});
