// assets/shapes.js（Excel の図形の形）と、core.js の図形の項目：形の計算、黄色いハンドル、文字の位置、既定の見た目、
// ギャラリー、図の絵（コピー用）、ブックの検査、図形の文字（セルへのリンクと差し込み）、注意、状態テキスト。
const assert = require('node:assert/strict');
const {test} = require('node:test');
const S = require('../assets/shapes.js');
const C = require('../assets/core.js');

const make = shapes => ({schema: C.SCHEMA, id: 'test', revision: 'draft', title: 'test', activeSheet: 's',
  sheets: [{id: 's', name: 'Sheet1', rows: 20, cols: 10, cells: {}, merges: [], rowHeights: [], colWidths: [], shapes}]});
const numbers = d => [...d.matchAll(/-?\d+(?:\.\d+)?/g)].map(m => +m[0]);

test('ECMA-376 の定義の図形は、どれも、どの大きさでも形を計算できる', () => {
  assert.equal(Object.keys(S.DEFS).length, 187);
  for (const type of Object.keys(S.DEFS)) for (const [w, h] of [[120, 60], [60, 120], [10, 10], [0, 40], [300, 0]]) {
    const g = S.geometry(type, w, h, {});
    assert.ok(g.paths.length, type);
    for (const p of g.paths) assert.ok(p.d && numbers(p.d).every(Number.isFinite), `${type} ${w}×${h}`);
    assert.ok([g.text.l, g.text.t, g.text.r, g.text.b, ...g.handles.flatMap(q => [q.x, q.y])].every(Number.isFinite), type);
  }
});

test('角丸四角形・楕円・右矢印の形は、定義の式のとおり', () => {
  assert.equal(S.geometry('roundRect', 120, 60).paths[0].d, 'M0 10A10 10 0 0 1 10 0L110 0A10 10 0 0 1 120 10L120 50A10 10 0 0 1 110 60L10 60A10 10 0 0 1 0 50Z');
  // adj 50000 is the largest: the corners are half the shorter side.
  assert.ok(S.geometry('roundRect', 120, 60, {adj: 50000}).paths[0].d.startsWith('M0 30A30 30 0 0 1 30 0L'));
  // An ellipse is four quarter arcs from its left end.
  assert.equal(S.geometry('ellipse', 100, 50).paths[0].d, 'M0 25A50 25 0 0 1 50 0A50 25 0 0 1 100 25A50 25 0 0 1 50 50A50 25 0 0 1 0 25Z');
  assert.equal(S.geometry('rightArrow', 120, 60).paths[0].d, 'M0 15L90 15L90 0L120 30L90 60L90 45L0 45Z');
});

test('独自の座標の大きさを持つパス（雲）の円弧は、その座標で計算してから縮める', () => {
  // The cloud's first inner arc (path w = h = 43200): from (4693, 26177), wR 4345, hR 5945, from 86.7° through 26.4°.
  // Worked out in the path's own coordinates, its end is (2159.9, 25380.0) there: at 300 × 200, (15, 117.5). Scaled
  // first, the angle would be another one, and the arc would end elsewhere.
  const d = S.geometry('cloud', 300, 200).paths[1].d, arc = /M([\d.]+) ([\d.]+)A([\d.]+) ([\d.]+) 0 0 1 ([\d.]+) ([\d.]+)/.exec(d);
  assert.deepEqual(arc.slice(1).map(Number), [32.59, 121.19, 30.17, 27.52, 15, 117.5]);
});

test('黄色いハンドルは、動かした位置に合う調整の値になる', () => {
  // roundRect: the handle is at x = ss · adj / 100000 on the top edge.
  const adj = S.adjustTo('roundRect', 120, 60, {}, 0, 15, 0);
  assert.equal(adj.adj, 25000);
  assert.equal(S.geometry('roundRect', 120, 60, adj).handles[0].x, 15);
  // Beyond its limit (50000), the value stops at the limit.
  assert.equal(S.adjustTo('roundRect', 120, 60, {}, 0, 200, 0).adj, 50000);
  // A handle of two values (rightArrow's head) moves both; a polar handle (pie) changes its angle.
  const arrow = S.adjustTo('rightArrow', 120, 60, {}, 1, 60, 10);
  assert.ok(Math.abs(S.geometry('rightArrow', 120, 60, arrow).handles[1].x - 60) < 0.5);
  const pie = S.adjustTo('pie', 100, 100, {}, 1, 50, 100);
  assert.ok(Math.hypot(S.geometry('pie', 100, 100, pie).handles[1].x - 50, S.geometry('pie', 100, 100, pie).handles[1].y - 100) < 2);
});

test('図形の文字の範囲は定義どおりで、反転するとその範囲も反転する（文字は鏡にしない）', () => {
  assert.deepEqual(S.textRect({shape: 'rightArrow'}, 120, 60), {l: 0, t: 15, r: 105, b: 45});
  assert.deepEqual(S.textRect({shape: 'rightArrow', flipH: true}, 120, 60), {l: 15, t: 15, r: 120, b: 45});
  assert.deepEqual(S.textRect({shape: 'triangle', flipV: true}, 100, 100), {l: 25, t: 0, r: 75, b: 50});
  // 7.2pt and 3.6pt inside it, as Excel's insets.
  assert.deepEqual(S.textBox({shape: 'rect'}, 120, 60), {left: 9.6, top: 4.8, width: 100.8, height: 50.4});
});

test('新しい図形の見た目は、Excel の既定（実測）と同じ', () => {
  const look = item => { const st = S.look(item); return [st.fill, st.line, st.lineWidth, st.color, st.align, st.valign]; };
  assert.deepEqual(look({shape: 'rect'}), ['#4472c4', '#172c51', 1, '#ffffff', 'left', 'top']);
  assert.deepEqual(look({shape: 'line'}), ['none', '#4472c4', 0.5, '#000000', 'left', 'top']);
  for (const shape of ['arc', 'bracketPair', 'leftBrace', 'bentConnector3']) assert.equal(S.look({shape}).fill, 'none', shape);
  assert.deepEqual(look({shape: 'rect', textbox: true}), ['#ffffff', '#bcbcbc', 0.75, '#000000', 'left', 'top']);
  assert.equal(S.look({shape: 'rect', s: {fill: 'none'}}).fill, 'none');
  // Excel's single line spacing for Japanese text, measured.
  assert.deepEqual(['Yu Gothic', 'Meiryo', 'Yu Gothic UI', 'MS PGothic', 'Calibri'].map(S.lineSpacing), [1.674, 1.95, 1.729, 1.3, 1.674]);
});

test('ギャラリーは Excel の分類と順で並び、定義のどの図形も置ける', () => {
  assert.deepEqual(S.GALLERY.map(([group]) => group), ['線', '四角形', '基本図形', 'ブロック矢印', '数式図形', 'フローチャート', '星とリボン', '吹き出し', '動作設定ボタン', 'その他']);
  const items = S.GALLERY.flatMap(([, list]) => list);
  assert.ok(items.every(i => S.has(i.shape)));
  assert.deepEqual(new Set(items.map(i => i.shape)), new Set(Object.keys(S.DEFS)));
  assert.deepEqual(S.fromGallery(S.GALLERY[0][1][2]), {shape: 'straightConnector1', s: {headEnd: 'triangle', tailEnd: 'triangle'}});
  assert.deepEqual(S.fromGallery(S.GALLERY[2][1][0]), {shape: 'rect', textbox: true});
  assert.equal(S.nameOf('roundRect'), '四角形: 角を丸くする');
});

test('コピーする図の絵は、回した箱の大きさで、文字を折り返して入れる', () => {
  const p = S.shapePicture({shape: 'rect', w: 100, h: 40, rot: 90, s: {align: 'center', valign: 'middle'}}, 'あいうえおかきくけこさしすせそ');
  // The turned box (40 × 100) with room for the line and arrowheads around it (8px: 4, and three times the line).
  assert.equal(p.w, 56);
  assert.equal(p.h, 116);
  assert.match(p.svg, /rotate\(90\)/);
  assert.equal((p.svg.match(/<tspan/g) || []).length, 3, '幅 80.8px に 11pt の全角で 5 文字ずつの 3 行');
  assert.doesNotMatch(S.shapePicture({shape: 'line', w: 100, h: 0}, '文字').svg, /<text/);
});

test('ブックの図形は、名前・位置・大きさ・回転・調整・見た目・文字を検査する', () => {
  const ok = {id: 'a', shape: 'roundRect', r: 1, c: 1, x: 4, y: 5, w: 120, h: 60, rot: 30, flipH: true, adj: {adj: 30000}, text: '合計', s: {fill: '#ff0000', lineDash: 'dash', size: 14}};
  C.validate(make([ok]));
  const bad = [[{shape: 'square'}, /shape "square"/], [{r: 20}, /r・c/], [{w: -1}, /w・h/], [{rot: 360}, /rot/], [{adj: {adj9: 1}}, /adj\.adj9（この図形の調整は adj/],
    [{s: {lineDash: 'dots'}}, /lineDash "dots"/], [{s: {fill: 'red'}}, /fill "red"/], [{s: {shadow: true}}, /s\.shadow true（影のプリセットの名前/],
    [{s: {bevel: 'circle'}}, /未対応の項目 sheets\[0\]\.shapes\[0\]\.s\.bevel/],
    [{textLink: 'K1'}, /textLink "K1"/], [{shape: 'line', adj: undefined, text: 'x'}, /線 "line" には文字を書けない/], [{bind: {'1x': 'A1'}}, /bind の名前/], [{flipV: 'yes'}, /flipV/]];
  for (const [patch, message] of bad) assert.throws(() => C.validate(make([{...ok, ...patch}])), message, JSON.stringify(patch));
  assert.throws(() => C.validate({...make([ok]), sheets: [{...make([ok]).sheets[0], images: [{id: 'a', asset: 'x', r: 0, c: 0, x: 0, y: 0, w: 10, h: 10}]}], assets: {x: 'data:image/png;base64,iVBORw0KGgo='}}),
    /id（空でない文字。同じシートの画像・図形・グループと重ならない）/, '画像と図形の id は重ならない');
});

test('図形の文字は、セルへのリンクならそのセルの表示、差し込みなら {{名前}} にセルの表示を入れる', () => {
  const w = make([{id: 'l', shape: 'rect', r: 0, c: 0, x: 0, y: 0, w: 10, h: 10, textLink: 'A1', text: '使われない'},
    {id: 'b', shape: 'rect', r: 0, c: 0, x: 0, y: 0, w: 10, h: 10, text: '合計 {{t}} 円（{{x}}）', bind: {t: 'A1'}}, {id: 'r', shape: 'rect', r: 0, c: 0, x: 0, y: 0, w: 10, h: 10, textLink: '#REF!'}]);
  const s = w.sheets[0];
  s.cells.A1 = {t: 'n', v: 1234.5, s: {numFmt: '#,##0'}};
  assert.deepEqual(s.shapes.map(p => C.shapeText(w, s, p)), ['1,235', '合計 1,235 円（{{x}}）', '#REF!']);
  assert.deepEqual(C.cautions(w).shapeBinds, ['Sheet1!b の {{x}}（bind にないので、{{x}} のまま表示される）', 'Sheet1!r の textLink（結んだセルが削除されたので #REF! と表示される）']);
});

test('図形は、AIに渡す状態テキスト（TOON と JSON）で欠けずに往復する', () => {
  const w = make([{id: 'a', shape: 'wedgeRoundRectCallout', r: 2, c: 3, x: 1.5, y: 0, w: 160, h: 60, rot: 12, flipV: true, adj: {adj1: -20000, adj2: 70000}, text: '一行目\n「二行目」, "引用"',
    s: {fill: 'none', line: '#c00000', lineWidth: 2.25, color: '#c00000', bold: true, align: 'center', valign: 'middle'}}, {id: 'b', shape: 'line', r: 0, c: 0, x: 0, y: 0, w: 100, h: 0, s: {tailEnd: 'triangle'}}]);
  for (const format of ['toon', 'json']) {
    const back = C.readStateText(C.stateText({schema: 'excel-html-state/v1', workbookId: 'test', baseRevision: 'draft', exportedAt: 'x', workbook: w}, format));
    assert.deepEqual(back.workbook.sheets[0].shapes, w.sheets[0].shapes, format);
  }
});
