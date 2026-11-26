// 図形・画像・グループ（core.js の drawingLayout ほか）とコネクタの経路（shapes.js route）と図形の効果を、デスクトップ版 Excel 2021
// （16.0 ビルド 20326）で測った値と比べる。測った値は pt（Excel の COM の Left・Top・Width・Height）で、ページは px（pt × 4/3）で持つ。
const assert = require('node:assert/strict');
const {test} = require('node:test');
const C = require('../assets/core.js');
const S = C.SHAPES;

const PX = 4 / 3;
const sheetOf = shapes => ({id: 's', name: 'S', rows: 60, cols: 30, cells: {}, merges: [], colWidths: [], rowHeights: [], shapes});
const bookOf = shapes => ({schema: 'excel-html-workbook/v1', id: 't', revision: 'draft', title: 't', activeSheet: 's', sheets: [sheetOf(shapes)]});
// A shape placed at (left, top) pt of the sheet, w × h pt: anchored to A1 with the offset in px.
const at = (id, shape, left, top, w, h, more = {}) => ({id, shape, r: 0, c: 0, x: left * PX, y: top * PX, w: w * PX, h: h * PX, ...more});
// Where Excel reports an object (COM): the box before turning, in pt, with the turn as seen.
const seen = (s, id) => { const f = C.drawingLayout(s).get(id); return {left: (f.cx - f.w / 2) / PX, top: (f.cy - f.h / 2) / PX, w: f.w / PX, h: f.h / PX, rot: f.rot}; };
const near = (actual, expected, message, tolerance = 0.02) => {
  for (const [k, v] of Object.entries(expected)) assert.ok(Math.abs(actual[k] - v) <= tolerance, `${message}: ${k} は ${v}（実際 ${actual[k]}）`);
};

test('グループの箱は、子の箱を合わせたもの（90°ほど回した子は、回した後の箱）', () => {
  const s = sheetOf([at('a', 'rect', 50, 50, 100, 50), at('b', 'rect', 200, 80, 60, 30, {rot: 30})]);
  C.groupDrawings(s, ['a', 'b'], 'g');
  near(seen(s, 'g'), {left: 50, top: 50, w: 210, h: 60}, '30°回した子は回す前の箱で数える');
  const q = sheetOf([at('a', 'rect', 50, 50, 100, 50), at('b', 'rect', 200, 80, 100, 30, {rot: 90})]);
  C.groupDrawings(q, ['a', 'b'], 'g');
  near(seen(q, 'g'), {left: 50, top: 45, w: 215, h: 100}, '90°回した子は回した後の箱で数える');
});

test('新しいグループは、選んだ中でいちばん前面の図形の位置に入る', () => {
  const s = sheetOf(['P', 'Q', 'R', 'S'].map((id, i) => at(id, 'rect', 50 + 30 * i, 50, 60, 40)));
  C.groupDrawings(s, ['R', 'P'], 'g');
  assert.deepEqual(s.shapes.map(p => p.id), ['Q', 'g', 'S']);
  assert.deepEqual(s.shapes[1].group.map(p => p.id), ['P', 'R'], 'グループの中も前後の順のまま');
});

test('回したグループの子は、グループと一緒に回って見え、グループを解除するとその位置と向きになる', () => {
  const s = sheetOf([at('a', 'rect', 50, 50, 100, 50), at('b', 'rect', 200, 80, 60, 30, {rot: 30})]);
  C.groupDrawings(s, ['a', 'b'], 'g');
  s.shapes[0].rot = 30;
  near(seen(s, 'a'), {left: 59.87, top: 23.17, rot: 30}, 'グループの中で見える位置（Excel の GroupItems）');
  near(seen(s, 'b'), {left: 182.45, top: 115.49, rot: 60}, 'グループの中で見える位置（Excel の GroupItems）');
  C.ungroupDrawing(s, 'g');
  near(seen(s, 'a'), {left: 59.87, top: 23.17, w: 100, h: 50, rot: 30}, '解除した後');
  near(seen(s, 'b'), {left: 182.45, top: 115.49, w: 60, h: 30, rot: 60}, '解除した後');
});

test('左右反転したグループを解除すると、子は鏡に映した位置で、左右反転し、回転は逆向きになる', () => {
  const s = sheetOf([at('arrow', 'rightArrow', 50, 50, 100, 50, {rot: 20}), at('r', 'rect', 200, 80, 60, 30)]);
  C.groupDrawings(s, ['arrow', 'r'], 'g');
  s.shapes[0].flipH = true;
  C.ungroupDrawing(s, 'g');
  const [arrow, r] = s.shapes;
  near(seen(s, 'arrow'), {left: 160, top: 50, rot: 340}, '矢印');
  near(seen(s, 'r'), {left: 50, top: 80}, '四角形');
  assert.deepEqual([arrow.flipH, r.flipH], [true, true]);
});

test('グループの大きさを変えると、子の位置と大きさが同じ割合で変わり、90°回した子は縦と横が入れ替わる', () => {
  const s = sheetOf([at('i', 'rect', 50, 50, 100, 50), at('j', 'rect', 200, 80, 60, 30, {rot: 30}), at('k', 'rect', 120, 80, 100, 30, {rot: 90})]);
  C.groupDrawings(s, ['i', 'j'], 'g');
  const L = C.drawingLayout(s), g = L.get('g');
  C.placeDrawings(s, L, [{id: 'g', left: g.left, top: g.top, w: g.w * 1.5, h: g.h}]);
  near(seen(s, 'i'), {left: 50, w: 150, h: 50}, '1.5倍の幅');
  near(seen(s, 'j'), {left: 275, top: 80, w: 90, h: 30}, '30°回した子は自分の幅が1.5倍');
  const q = sheetOf([at('a', 'rect', 50, 50, 100, 50), at('b', 'rect', 200, 80, 100, 30, {rot: 90})]);
  C.groupDrawings(q, ['a', 'b'], 'g');
  const Lq = C.drawingLayout(q), gq = Lq.get('g');
  C.placeDrawings(q, Lq, [{id: 'g', left: gq.left, top: gq.top, w: gq.w * 1.5, h: gq.h}]);
  near(seen(q, 'b'), {left: 300, top: 72.5, w: 100, h: 45}, '90°回した子は高さが1.5倍（Excel の測定）');
});

test('グループの中の図形を動かすと、グループの箱が合わせて変わり、ほかの子は動かない', () => {
  const s = sheetOf([at('k', 'rect', 50, 50, 100, 50), at('l', 'rect', 200, 80, 60, 30, {rot: 30})]);
  C.groupDrawings(s, ['k', 'l'], 'g');
  s.shapes[0].rot = 20;
  const before = seen(s, 'l'), L = C.drawingLayout(s), k = L.get('k');
  C.placeDrawings(s, L, [{id: 'k', left: k.left - 40 * PX, top: k.top}]);
  near(seen(s, 'l'), before, '動かさなかった子');
  assert.deepEqual([s.shapes[0].group[0].x, s.shapes[0].group[0].y], [0, 0], 'グループの左上が子の箱の左上になるよう、子の位置を持ち直す');
});

test('配置（左揃えなど）は、回した図形も見えている箱で揃える。左右・上下に整列は、外側の2つを動かさず間を等しくする', () => {
  const make = () => sheetOf([at('X', 'rect', 50, 50, 100, 40), at('Y', 'rect', 120, 150, 60, 30, {rot: 45}), at('Z', 'rect', 300, 250, 80, 30)]);
  const measured = {left: [50, 51.82, 50], center: [165, 185, 175], right: [280, 318.18, 300]};
  for (const [kind, lefts] of Object.entries(measured)) {
    const s = make();
    C.alignDrawings(s, ['X', 'Y', 'Z'], kind);
    ['X', 'Y', 'Z'].forEach((id, i) => near(seen(s, id), {left: lefts[i]}, kind + ' ' + id));
  }
  for (const [kind, tops] of Object.entries({top: [50, 66.82, 50], middle: [145, 150, 150], bottom: [240, 233.18, 250]})) {
    const s = make();
    C.alignDrawings(s, ['X', 'Y', 'Z'], kind);
    ['X', 'Y', 'Z'].forEach((id, i) => near(seen(s, id), {top: tops[i]}, kind + ' ' + id));
  }
  const d = () => sheetOf([at('X', 'rect', 50, 50, 100, 40), at('Y', 'rect', 120, 150, 60, 30, {rot: 45}), at('Z', 'rect', 400, 250, 80, 30)]);
  const h = d();
  C.alignDrawings(h, ['X', 'Y', 'Z'], 'horizontal');
  near(seen(h, 'Y'), {left: 245, top: 150}, '左右に整列');
  near(seen(h, 'Z'), {left: 400}, '右端は動かない');
  const v = d();
  C.alignDrawings(v, ['X', 'Y', 'Z'], 'vertical');
  near(seen(v, 'Y'), {left: 120, top: 155}, '上下に整列');
  assert.equal(C.alignDrawings(sheetOf([at('a', 'rect', 0, 0, 10, 10), at('b', 'rect', 50, 0, 10, 10)]), ['a', 'b'], 'horizontal'), false, '整列は3つ以上');
});

test('前面へ・背面へは、選んだ図形をまとめて、選んでいない図形を1つずつ越えて動かす', () => {
  const s = sheetOf(['a', 'b', 'c', 'd', 'e'].map((id, i) => at(id, 'rect', i * 10, 0, 10, 10)));
  const order = () => s.shapes.map(p => p.id).join('');
  C.reorderDrawings(s, ['b', 'd'], 'forward');
  assert.equal(order(), 'acbed');
  C.reorderDrawings(s, ['b', 'd'], 'front');
  assert.equal(order(), 'acebd');
  C.reorderDrawings(s, ['b'], 'backward');
  assert.equal(order(), 'acbed');
  C.reorderDrawings(s, ['e', 'd'], 'back');
  assert.equal(order(), 'edacb');
  assert.equal(C.reorderDrawings(s, ['e'], 'back'), false, 'いちばん背面のものは動かない');
});

test('画像も図形と同じ並びに入り、図形より背面にある画像だけが images に残る', () => {
  const s = sheetOf([at('a', 'rect', 0, 0, 10, 10)]);
  s.images = [{id: 'p', asset: 'x', r: 0, c: 0, x: 0, y: 0, w: 10, h: 10}];
  C.reorderDrawings(s, ['p'], 'front');
  assert.equal(s.images, undefined);
  assert.deepEqual(s.shapes.map(p => p.id), ['a', 'p']);
  C.reorderDrawings(s, ['p'], 'back');
  assert.deepEqual([s.images.map(p => p.id), s.shapes.map(p => p.id)], [['p'], ['a']]);
});

test('グループの中の図形を消して1つだけ残ると、グループは解除される。消した図形へのコネクタのつながりは外れる', () => {
  const s = sheetOf([at('a', 'rect', 50, 50, 100, 50), at('b', 'rect', 200, 80, 60, 30), at('k', 'straightConnector1', 0, 0, 10, 10, {from: {id: 'a', site: 3}, to: {id: 'b', site: 1}})]);
  C.groupDrawings(s, ['a', 'b'], 'g');
  s.shapes[0].rot = 10;
  const before = seen(s, 'a');
  C.removeDrawings(s, ['b']);
  assert.deepEqual(s.shapes.map(p => p.id), ['a', 'k'], 'グループの代わりに残った図形');
  near(seen(s, 'a'), before, '残った図形は見えていた所のまま');
  assert.deepEqual([s.shapes[1].from, s.shapes[1].to], [{id: 'a', site: 3}, undefined]);
});

// shapes.js route: two rectangles A (300, 200) 100 × 50 and B, connected by their sites (Excel's COM sites are 1-based:
// 1 top, 2 left, 3 bottom, 4 right; the page's are 0-based). The points of each route are those Excel drew.
const ROUTES = [
  ['facing', [610, 330], 3, 1, 'bentConnector3', [[400, 225], [505, 225], [505, 355], [610, 355]]],
  ['perp', [550, 300], 3, 0, 'bentConnector2', [[400, 225], [600, 225], [600, 300]]],
  ['same', [550, 300], 3, 3, 'bentConnector3', [[400, 225], [668, 225], [668, 325], [650, 325]]],
  ['down', [450, 400], 2, 0, 'bentConnector3', [[350, 250], [350, 325], [500, 325], [500, 400]]],
  ['behind', [50, 300], 3, 1, 'bentConnector5', [[400, 225], [418, 225], [418, 275], [32, 275], [32, 325], [50, 325]]],
  ['behind-level', [50, 200], 3, 1, 'bentConnector5', [[400, 225], [418, 225], [418, 268], [32, 268], [32, 226], [50, 226]]],
  ['perp-above', [550, 50], 3, 0, 'bentConnector4', [[400, 225], [475, 225], [475, 32], [600, 32], [600, 50]]],
  ['perp-behind', [50, 350], 3, 0, 'bentConnector4', [[400, 225], [418, 225], [418, 300], [100, 300], [100, 350]]],
  ['bottom-left', [550, 300], 2, 1, 'bentConnector2', [[350, 250], [350, 325], [550, 325]]],
  ['top-left', [550, 300], 0, 1, 'bentConnector4', [[350, 200], [350, 182], [475, 182], [475, 325], [550, 325]]],
  ['right-bottom', [550, 300], 3, 2, 'bentConnector4', [[400, 225], [475, 225], [475, 368], [600, 368], [600, 350]]],
  ['same-behind', [50, 300], 3, 3, 'bentConnector3', [[400, 225], [418, 225], [418, 325], [150, 325]]],
];
const sitePoint = (left, top, i) => {
  const box = {l: left * PX, t: top * PX, r: (left + 100) * PX, b: (top + 50) * PX}, q = S.sites('rect', 100 * PX, 50 * PX)[i];
  return {x: box.l + q.x, y: box.t + q.y, ang: q.ang, box};
};
const routePoints = r => {
  const g = S.geometry(r.shape, r.w, r.h, r.adj || {}), m = S.mat.box(r.left, r.top, r.w, r.h, r.rot, r.flipH, r.flipV);
  return [...g.paths[0].d.matchAll(/[ML]([-\d.]+) ([-\d.]+)/g)].map(q => S.mat.apply(m, +q[1], +q[2]).map(v => Math.round(v / PX * 10) / 10));
};
test('カギ線コネクタは、Excel と同じ経路（形・曲がる所）でつなぐ', () => {
  for (const [name, b, from, to, shape, points] of ROUTES) {
    const r = S.route('bentConnector3', sitePoint(300, 200, from), sitePoint(b[0], b[1], to));
    assert.equal(r.shape, shape, name);
    assert.deepEqual(routePoints(r), points, name);
  }
  const curved = S.route('curvedConnector3', sitePoint(300, 200, 3), sitePoint(50, 300, 1));
  assert.deepEqual([curved.shape, curved.adj], ['curvedConnector5', {adj1: -5143, adj2: 50000, adj3: 105143}], '曲線コネクタも同じ曲がり方（Excel の adj）');
  const straight = S.route('straightConnector1', sitePoint(300, 200, 3), sitePoint(550, 300, 1));
  near({...straight, left: straight.left / PX, top: straight.top / PX, w: straight.w / PX, h: straight.h / PX}, {left: 400, top: 225, w: 150, h: 100}, '直線');
});

test('つないだ図形を動かすとコネクタは経路を引き直し（手で変えた調整は消える）、ほかのコネクタは変えない', () => {
  const w = bookOf([at('a', 'rect', 300, 200, 100, 50), at('b', 'rect', 550, 300, 100, 50), at('c', 'rect', 300, 400, 100, 50),
    at('k', 'bentConnector3', 0, 0, 0, 0, {from: {id: 'a', site: 3}, to: {id: 'b', site: 1}}), at('m', 'bentConnector3', 0, 0, 0, 0, {from: {id: 'c', site: 3}, to: {id: 'b', site: 2}})]);
  C.fitConnectors(w);
  const s = w.sheets[0], k = s.shapes[3], m = s.shapes[4];
  assert.deepEqual([k.shape, k.adj], ['bentConnector3', {adj1: 50000}], '書いただけのコネクタも、読み込むと経路を引く');
  k.adj = {adj1: 25000};
  m.adj = {adj1: 30000, adj2: 120000};
  const before = C.clone(s);
  s.shapes[0].x += 20;
  C.rerouteConnectors(s, before);
  assert.deepEqual(k.adj, {adj1: 50000}, '動いた図形につながるコネクタは引き直す');
  assert.deepEqual(m.adj, {adj1: 30000, adj2: 120000}, 'ほかのコネクタはそのまま');
  const gone = C.clone(s);
  C.removeDrawings(s, ['b']);
  C.rerouteConnectors(s, gone);
  assert.deepEqual([s.shapes.find(p => p.id === 'k').to, s.shapes.find(p => p.id === 'm').to], [undefined, undefined], '消した図形へのつながりは外れる');
});

test('グループ・コネクタの検査：グループは2つ以上、中の図形に r・c は書かない、つなぐ先は図形か画像の接続点', () => {
  const bad = [
    [[{id: 'g', group: [at('a', 'rect', 0, 0, 10, 10)], r: 0, c: 0, x: 0, y: 0}], /グループには図形や画像を2つ以上入れる/],
    [[{id: 'g', group: [at('a', 'rect', 0, 0, 10, 10), at('b', 'rect', 20, 0, 10, 10)], r: 0, c: 0, x: 0, y: 0}], /グループの中の図形には書かない/],
    [[{id: 'g', group: [{id: 'a', shape: 'rect', x: 0, y: 0, w: 5, h: 5}, {id: 'b', shape: 'rect', x: 9, y: 0, w: 5, h: 5}], r: 0, c: 0, x: 0, y: 0, w: 10}], /未対応の項目 sheets\[0\]\.shapes\[0\]\.w/],
    [[at('a', 'rect', 0, 0, 10, 10, {from: {id: 'b', site: 0}}), at('b', 'rect', 20, 0, 10, 10)], /つなぐのはコネクタ（線）だけ/],
    [[at('k', 'line', 0, 0, 10, 10, {to: {id: 'nothing', site: 0}})], /to\.id "nothing"/],
    [[at('k', 'line', 0, 0, 10, 10, {to: {id: 'b', site: 4}}), at('b', 'rect', 20, 0, 10, 10)], /to\.site 4（0〜3 の接続点の番号）/],
    [[at('k', 'line', 0, 0, 10, 10, {to: {id: 'k', site: 0}})], /グループとコネクタ自身は除く/],
    [[at('a', 'rect', 0, 0, 10, 10, {s: {glow: {color: 'red', size: 5}}})], /s\.glow/],
    [[at('a', 'rect', 0, 0, 10, 10, {s: {shadow: {preset: 'outerTop', blur: -1}}})], /影の blur は 0〜100/],
  ];
  for (const [shapes, message] of bad) assert.throws(() => C.validate(bookOf(shapes)), message, JSON.stringify(shapes));
  assert.doesNotThrow(() => C.validate(bookOf([at('k', 'bentConnector3', 0, 0, 10, 10, {from: {id: 'b', site: 3}}),
    {id: 'g', group: [at('b', 'ellipse', 20, 0, 10, 10, {r: undefined, c: undefined}), {id: 'p', asset: 'x', x: 30, y: 0, w: 10, h: 10, rot: 15}], r: 0, c: 0, x: 0, y: 0, flipV: true}]), {assetsDetached: true}),
    'グループの中の図形と画像につなぐ');
});

test('影は Excel の影のギャラリーの名前で書き、値を変えた影はその名前と変えた値で書く', () => {
  assert.equal(Object.keys(S.SHADOWS).length, 23, '外側 9、内側 9、透視投影 5');
  assert.deepEqual(S.shadowOf('outerBottomRight'), {...S.SHADOWS.outerBottomRight, preset: 'outerBottomRight', color: '#000000', size: 100, sx: 100, sy: 100, kx: 0, align: 'tl'});
  assert.equal(S.shadowOf({preset: 'perspectiveBelow', size: 45}).sy, -9.5, '大きさを変えると（90% を 45% に）、透視投影の縦の縮みも同じ割合で変わる');
  const fx = S.effectsSvg({shape: 'rect', w: 100, h: 50, s: {shadow: 'innerTopLeft', glow: {color: '#ffc000', size: 8}, softEdge: 5, reflection: {transparency: 0.5, size: 55}}}, 100, 50, 'x');
  for (const part of ['x-gl', 'x-in', 'x-rm', 'feMorphology', 'feComponentTransfer']) assert.ok(fx.defs.includes(part), part);
  assert.match(fx.art, /filter="url\(#x-in\)"/, '内側の影とぼかしは図形そのものにかける');
  assert.ok(fx.pad > 0, '外へはみ出す分');
  assert.equal(S.effectsSvg({shape: 'rect', w: 10, h: 10}, 10, 10, 'y').defs, '', '効果がなければ何も描かない');
});
