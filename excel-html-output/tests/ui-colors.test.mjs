// 色の一覧（ホームのフォントの色・塗りつぶしの色、図形の書式の図形の塗りつぶし・図形の枠線、右クリック、書式設定）と、
// ブラウザーの色の小窓（その他の色）・数値の欄を、人が操作する順番どおりに使う。
// Chrome は、色の小窓の change を小窓を閉じたクリックの後に、数値の欄の change を欄から離れたクリックの後に送るので、
// そのクリックで選択が変わっても、開いたとき（欄に入ったとき）に選んでいたものに入ることを確かめる。
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {useBrowser} from './lib/app.mjs';
import {blankBook} from './lib/workbook.mjs';

const env = useBrowser();
const PNG_1PX = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
const book = blankBook({sheet: {cells: {B2: {t: 's', v: '見出し'}, C3: {t: 'n', v: 1}},
  shapes: [
    {id: 'a', shape: 'rect', r: 6, c: 1, x: 0, y: 0, w: 120, h: 60, text: '受付'},
    {id: 'b', shape: 'ellipse', r: 6, c: 4, x: 0, y: 0, w: 100, h: 60, text: '確認'},
    {id: 'l', shape: 'straightConnector1', r: 12, c: 1, x: 0, y: 0, w: 140, h: 0},
    {id: 'g', group: [{id: 'g1', shape: 'rect', x: 0, y: 0, w: 60, h: 40}, {id: 'g2', shape: 'ellipse', x: 80, y: 0, w: 60, h: 40, s: {fill: '#70ad47'}}], r: 15, c: 1, x: 0, y: 0},
  ],
  images: [{id: 'p', asset: 'img', r: 15, c: 5, x: 0, y: 0, w: 60, h: 40}]}});
book.assets = {img: PNG_1PX};

const saved = async x => (await x.state()).sheet('main');
const find = (list, id) => { for (const p of list || []) { if (p.id === id) return p; if (p.group) { const q = find(p.group, id); if (q) return q; } } return null; };
const shapeOf = async (x, id) => find((await saved(x)).shapes, id);
const styleOf = async (x, id) => (await shapeOf(x, id))?.s ?? {};
const cellStyle = async (x, addr) => (await saved(x)).cells[addr]?.s ?? {};
const choose = async (x, id, options) => x.page.click(await x.point(`[data-shape="${id}"] .shape-hit path`, {hitCheck: false}), options);
const showShapeTab = async x => { if (await x.evaluate(() => document.getElementById('ribbon-shape').hidden)) await x.click('[data-tab="shape"]'); };
const menuOpen = x => x.evaluate(() => !document.getElementById('popup-menu').hidden);
const undoSteps = async (x, n) => { for (let i = 0; i < n; i++) await x.press('Control+Z'); };

test('ホームの「塗りつぶしの色」の一覧で、セルにExcelと同じテーマの色・標準の色・塗りつぶしなしを付け、左の部分で同じ色を続けて付ける', async t => {
  const x = await env.open(t, book);
  await x.select('B2:C3');
  await x.palette('#fill-color-menu', '青、アクセント 1、白 + 基本色 80%');
  for (const a of ['B2', 'C2', 'B3', 'C3']) assert.equal((await cellStyle(x, a)).fill, '#d9e1f2', a + ' にセルの値（Excel のセルの色と同じ）');
  assert.equal((await x.cell('B2')).style.backgroundColor, 'rgb(217, 225, 242)');
  assert.equal(await menuOpen(x), false, '色を選ぶと一覧が閉じる');
  assert.equal(await x.evaluate(() => document.querySelector('#fill-color .bar').style.background), 'rgb(217, 225, 242)', 'ボタンの色が選んだ色になる');
  await x.clickCell('E5');
  await x.click('#fill-color');
  assert.equal((await cellStyle(x, 'E5')).fill, '#d9e1f2', '左の部分は、最後に選んだ色を付ける');
  await x.palette('#fill-color-menu', '濃い赤');
  assert.equal((await cellStyle(x, 'E5')).fill, '#c00000', '標準の色');
  await x.palette('#fill-color-menu', '塗りつぶしなし');
  assert.equal((await cellStyle(x, 'E5')).fill ?? 'none', 'none', '塗りつぶしなし（既定と同じなので、セルには書かない）');
  assert.equal(await x.evaluate(() => document.querySelector('#fill-color .bar').style.background), 'rgb(192, 0, 0)', '塗りつぶしなしは、ボタンの色を変えない');
  await undoSteps(x, 3);
  assert.equal((await cellStyle(x, 'E5')).fill, undefined, '1回の色の変更は、元に戻す1回');
  assert.equal((await cellStyle(x, 'B2')).fill, '#d9e1f2');
});

test('「フォントの色」の一覧で文字色を付け、「自動」で外す。一覧は10色ずつ6行のテーマの色と10色の標準の色', async t => {
  const x = await env.open(t, book);
  await x.clickCell('B2');
  await x.click('#font-color-menu');
  const rows = await x.evaluate(() => { const tops = [...document.querySelectorAll('#popup-menu .swatches button')].map(b => Math.round(b.getBoundingClientRect().top)); const count = {}; for (const y of tops) count[y] = (count[y] || 0) + 1; return Object.values(count); });
  assert.deepEqual(rows, [10, 10, 10, 10, 10, 10, 10], 'テーマの色 1行 + 明るさ違い 5行 + 標準の色 1行、どれも10色');
  await x.clickMenuItem('ゴールド、アクセント 4、黒 + 基本色 25%');
  assert.equal((await cellStyle(x, 'B2')).color, '#bf8f00');
  assert.equal((await x.cell('B2')).style.color, 'rgb(191, 143, 0)');
  await x.palette('#font-color-menu', '自動');
  assert.equal((await cellStyle(x, 'B2')).color, undefined, '自動は、文字色を持たない（既定の黒）');
  assert.equal((await x.cell('B2')).style.color, 'rgb(0, 0, 0)');
});

test('図形を選んでいると、ホームの色も「図形の塗りつぶし」も、Excel が図形に付ける値（同じ色の図形用の値）を付ける', async t => {
  const x = await env.open(t, book);
  await choose(x, 'a');
  await x.palette('#fill-color-menu', '青、アクセント 1、白 + 基本色 80%');
  assert.equal((await styleOf(x, 'a')).fill, '#dae3f3', 'セルの #d9e1f2 ではなく、図形の #dae3f3（Excel の lumMod/lumOff）');
  assert.equal(await x.evaluate(() => document.querySelector('[data-shape="a"] .shape-art path').getAttribute('fill')), '#dae3f3', '描いた図形の色');
  await x.palette('#font-color-menu', '赤');
  assert.equal((await styleOf(x, 'a')).color, '#ff0000');
  await showShapeTab(x);
  await x.palette('#shape-fill-menu', 'オレンジ、アクセント 2、黒 + 基本色 25%');
  assert.equal((await styleOf(x, 'a')).fill, '#c55a11');
  await x.palette('#shape-line-menu', '緑、アクセント 6');
  assert.equal((await styleOf(x, 'a')).line, '#70ad47');
  await x.palette('#shape-line-menu', '枠線なし');
  assert.equal((await styleOf(x, 'a')).line, 'none');
  await choose(x, 'b');
  await x.click('#shape-fill');
  assert.equal((await styleOf(x, 'b')).fill, '#c55a11', '「図形の塗りつぶし」の左の部分は、最後に選んだ色');
  assert.equal((await saved(x)).cells.B2?.s?.fill, undefined, 'セルには付かない');
});

test('一覧を開いたまま別のセルや図形をクリックすると、何も変えずに一覧が閉じ、クリックしたものが選ばれる', async t => {
  const x = await env.open(t, book);
  await choose(x, 'a');
  await x.click('#fill-color-menu');
  assert.equal(await menuOpen(x), true);
  await x.clickCell('B25');
  assert.equal(await menuOpen(x), false);
  assert.equal(await x.activeCell(), 'B25');
  assert.deepEqual([(await styleOf(x, 'a')).fill, (await cellStyle(x, 'B25')).fill], [undefined, undefined]);
  await x.click('#fill-color-menu');
  await choose(x, 'b');
  assert.equal(await menuOpen(x), false);
  assert.equal((await styleOf(x, 'b')).fill, undefined);
});

test('その他の色: ブラウザーの色の小窓で動かした色は、その場で選んでいた図形に入る。小窓をセルのクリックで閉じても、クリックしたセルには入らず、元に戻すは1回', async t => {
  const x = await env.open(t, book);
  await choose(x, 'a');
  const color = await x.pickOtherColor('#fill-color-menu', {close: 'H3'});
  assert.match(color, /^#[0-9a-f]{6}$/);
  assert.notEqual(color, '#4472c4', '小窓の色が動いた');
  assert.equal((await styleOf(x, 'a')).fill, color, '小窓を開いたときに選んでいた図形に入る');
  assert.equal((await cellStyle(x, 'H3')).fill, undefined, '小窓を閉じたクリックのセルには入らない');
  assert.equal(await x.activeCell(), 'H3', 'クリックしたセルが選ばれる');
  await x.press('Control+Z');
  assert.equal((await styleOf(x, 'a')).fill, undefined, '小窓で何度動かしても、元に戻す1回で戻る');
  await x.press('Control+Y');
  assert.equal((await styleOf(x, 'a')).fill, color);
});

test('その他の色: 図形の書式の一覧から開いた小窓を、別の図形のクリックで閉じても、最初の図形にだけ入る。Enterで閉じても入る', async t => {
  const x = await env.open(t, book);
  await choose(x, 'a');
  await showShapeTab(x);
  const color = await x.pickOtherColor('#shape-line-menu', {close: '[data-shape="b"] .shape-hit path'});
  assert.equal((await styleOf(x, 'a')).line, color);
  assert.equal((await styleOf(x, 'b')).line, undefined, 'クリックで選んだ図形には入らない');
  await choose(x, 'b');
  await showShapeTab(x);
  const fill = await x.pickOtherColor('#shape-fill-menu', {close: 'Enter'});
  assert.equal((await styleOf(x, 'b')).fill, fill);
});

test('その他の色: セルの範囲に塗りつぶしの小窓の色を付け、小窓を閉じたクリックのセルには付けない', async t => {
  const x = await env.open(t, book);
  await x.select('B2:C3');
  const color = await x.pickOtherColor('#fill-color-menu', {close: 'J10'});
  for (const a of ['B2', 'C2', 'B3', 'C3']) assert.equal((await cellStyle(x, a)).fill, color, a);
  assert.equal((await cellStyle(x, 'J10')).fill, undefined);
});

test('数値の欄は、打ってから別のセルや図形をクリックして離れても、欄に入ったときに選んでいたものに入る（フォントサイズ・列幅・行の高さ・図形の幅と高さ）', async t => {
  const x = await env.open(t, book);
  await x.clickCell('B2');
  await x.typeInto('#font-size', '20', {leave: 'D9'});
  assert.equal((await cellStyle(x, 'B2')).size, 20, 'B2 の文字が 20pt');
  assert.equal((await cellStyle(x, 'D9')).size, undefined, '離れたクリックのセルは変わらない');
  assert.equal(await x.value('font-size'), '11', 'リボンは、いま選んでいる D9 の大きさ');
  await x.click('[data-tab="cells"]');
  await x.clickCell('C2');
  await x.typeInto('#column-width', '150', {leave: 'F9'});
  await x.typeInto('#row-height', '40', {leave: 'F12'});
  const s = await saved(x);
  assert.equal(s.colWidths[2], 150, 'C 列の幅');
  assert.equal(s.colWidths[5] ?? null, null, 'F 列は変わらない');
  assert.equal(s.rowHeights[8], 40, '9 行目（列幅の欄から離れたクリックで選んだ行）の高さ');
  await choose(x, 'a');
  await showShapeTab(x);
  await x.typeInto('#shape-width', '5.08', {leave: '[data-shape="b"] .shape-hit path'});
  assert.equal((await shapeOf(x, 'a')).w, 192, '図形 a の幅 5.08cm');
  assert.equal((await shapeOf(x, 'b')).w, 100, 'クリックで選んだ図形 b は変わらない');
  await x.typeInto('#shape-height', '2.54', {leave: 'Tab'});
  assert.equal((await shapeOf(x, 'b')).h, 96, 'Tab で離れると、いま選んでいる b の高さ');
});

test('図形の書式設定の「塗りつぶし」「線」で、なしと単色を切り替え、色・幅・実線/点線を変える。欄から別のセルのクリックで離れても入る', async t => {
  const x = await env.open(t, book);
  await choose(x, 'a', {button: 'right'});
  await x.clickMenuItem('図形の書式設定...');
  assert.equal(await x.evaluate(() => document.getElementById('shape-pane').hidden), false);
  assert.equal(await x.value('pane-fill-kind'), 'solid');
  await x.setControl('pane-fill-kind', 'none');
  assert.equal((await styleOf(x, 'a')).fill, 'none');
  await x.setControl('pane-fill-kind', 'solid');
  assert.equal((await styleOf(x, 'a')).fill, '#4472c4', '単色に戻すと、最後に使った塗りつぶしの色');
  await x.palette('#pane-fill-color', '黄');
  assert.equal((await styleOf(x, 'a')).fill, '#ffff00');
  await x.palette('#pane-line-color', '紫');
  assert.equal((await styleOf(x, 'a')).line, '#7030a0');
  await x.typeInto('#pane-line-width', '3', {leave: 'H20'});
  assert.equal((await styleOf(x, 'a')).lineWidth, 3, '幅の欄から離れたクリックで図形の選択が外れても、図形に入る');
  await choose(x, 'a', {button: 'right'});
  await x.clickMenuItem('図形の書式設定...');
  await x.setControl('pane-line-dash', 'dash');
  assert.equal((await styleOf(x, 'a')).lineDash, 'dash');
  await x.setControl('pane-line-kind', 'none');
  assert.equal((await styleOf(x, 'a')).line, 'none');
  assert.equal(await x.evaluate(() => document.getElementById('pane-head').disabled), true, '矢印は線だけ');
});

test('書式設定の影と光彩の色は一覧から選ぶ。光彩がないときに色を選ぶと、いちばん小さい光彩が付く', async t => {
  const x = await env.open(t, book);
  await choose(x, 'a', {button: 'right'});
  await x.clickMenuItem('図形の書式設定...');
  await x.setControl('pane-shadow', 'outerBottomRight');
  await x.palette('#pane-shadow-color', '濃い青');
  const shadow = (await styleOf(x, 'a')).shadow;
  assert.equal(shadow.color, '#002060');
  assert.equal(shadow.preset, 'outerBottomRight');
  await x.palette('#pane-glow-color', 'ゴールド、アクセント 4');
  assert.deepEqual((await styleOf(x, 'a')).glow, {color: '#ffc000', size: 5, transparency: 0.6});
});

test('右クリックの「塗りつぶし」「枠線」から色を選ぶ。枠線では太さと実線/点線も選べる', async t => {
  const x = await env.open(t, book);
  await choose(x, 'b', {button: 'right'});
  await x.clickMenuItem('塗りつぶし');
  await x.clickMenuItem('薄い緑');
  assert.equal((await styleOf(x, 'b')).fill, '#92d050');
  await choose(x, 'b', {button: 'right'});
  await x.clickMenuItem('枠線');
  await x.clickMenuItem('太さ');
  await x.clickMenuItem('3pt');
  assert.equal((await styleOf(x, 'b')).lineWidth, 3);
  await choose(x, 'b', {button: 'right'});
  await x.clickMenuItem('枠線');
  await x.clickMenuItem('実線/点線');
  await x.clickMenuItem('破線');
  assert.equal((await styleOf(x, 'b')).lineDash, 'dash');
});

test('グループを選んで塗りつぶすと中の図形がすべて変わり、線だけ・画像だけを選ぶと塗りつぶしは使えない', async t => {
  const x = await env.open(t, book);
  await choose(x, 'g1');
  assert.deepEqual(await x.evaluate(() => [...document.querySelectorAll('#pictures .picked')].map(el => el.dataset.group || el.dataset.shape)), ['g'], '1回目のクリックはグループ');
  await showShapeTab(x);
  await x.palette('#shape-fill-menu', '赤');
  assert.deepEqual([(await styleOf(x, 'g1')).fill, (await styleOf(x, 'g2')).fill], ['#ff0000', '#ff0000']);
  await x.press('Control+Z');
  assert.deepEqual([(await styleOf(x, 'g1')).fill, (await styleOf(x, 'g2')).fill], [undefined, '#70ad47'], '元に戻す1回');
  await choose(x, 'l');
  await showShapeTab(x);
  const disabled = ids => x.evaluate(ids => ids.map(id => document.getElementById(id).disabled), ids);
  assert.deepEqual(await disabled(['shape-fill', 'shape-fill-menu', 'fill-color', 'fill-color-menu', 'shape-line', 'shape-line-menu']), [true, true, true, true, false, false], '線は枠線だけ');
  await x.click('[data-picture="p"] img', {hitCheck: false});
  assert.deepEqual(await disabled(['shape-fill', 'shape-line', 'fill-color', 'font-color']), [true, true, true, true], '画像には図形の色を付けられない');
  await x.clickCell('B2');
  assert.deepEqual(await disabled(['fill-color', 'font-color']), [false, false], 'セルではまた使える');
});
