// リンク（ハイパーリンク）を、Excel（デスクトップ版 16.0 で測った動き）と同じにする：入力し直しても残る、ハイパーリンクの見た目、
// 文字のクリックで開く・押したままで選ぶ、Ctrl+K、空のセルにはアドレスを入れる、選んだ範囲のすべてのセル、example.com と mailto:。
import assert from 'node:assert/strict';
import {createRequire} from 'node:module';
import {join} from 'node:path';
import {test} from 'node:test';
import {useBrowser} from './lib/app.mjs';
import {blankBook, SKILL_ROOT} from './lib/workbook.mjs';
import {readXlsx} from './lib/xlsx.mjs';

const env = useBrowser();
const {toXlsx} = createRequire(import.meta.url)(join(SKILL_ROOT, 'scripts', 'xlsx.cjs'));
const pause = ms => new Promise(r => setTimeout(r, ms));
const book = blankBook({sheet: {cells: {A1: {t: 's', v: 'サイト', link: 'https://example.com/'}, A2: {t: 's', v: '文字'}}}});
const opened = x => x.evaluate(() => window.__opened.map(a => a[0]));
/** The middle of the letters of a cell's text (or a point in the empty part of the cell, right of the text). */
const textPoint = (x, addr, {blank = false} = {}) => x.evaluate((a, blank) => {
  const td = document.getElementById('cell-' + a), range = document.createRange();
  range.selectNodeContents(td.querySelector('.cell-text'));
  const g = range.getBoundingClientRect(), box = td.getBoundingClientRect();
  return blank ? {x: (g.right + box.right) / 2, y: box.top + box.height / 2} : {x: g.left + g.width / 2, y: g.top + g.height / 2};
}, addr, blank);

test('リンクのセルに入力し直しても、Excelと同じくリンクは残り、文字だけが変わる', async t => {
  const x = await env.open(t, book);
  await x.clickCell('A2');
  await x.press('ArrowUp');
  await x.type('Example');
  await x.press('Enter');
  const a1 = (await x.cells()).A1;
  assert.deepEqual([a1.v, a1.link], ['Example', 'https://example.com/']);
});

test('リンクのセルは、保存した書式を変えずに、Excelのハイパーリンクの見た目（青い下線・手の形・アドレスの説明）で描く', async t => {
  const x = await env.open(t, book);
  const c = await x.cell('A1');
  assert.deepEqual([c.style.color, c.style.textDecorationLine], ['rgb(5, 99, 193)', 'underline'], 'Excelのハイパーリンクのスタイル（#0563C1、下線）');
  assert.match(c.title, /^https:\/\/example\.com\/ - クリックするとリンク先に移動します。/);
  const p = await textPoint(x, 'A1');
  await x.page.mouse.move(p.x, p.y);
  await pause(50);
  assert.equal(await x.evaluate(() => getComputedStyle(document.getElementById('cell-A1')).cursor), 'pointer', '文字の上では手の形');
  const blank = await textPoint(x, 'A1', {blank: true});
  await x.page.mouse.move(blank.x, blank.y);
  await pause(50);
  assert.equal(await x.evaluate(() => getComputedStyle(document.getElementById('cell-A1')).cursor), 'cell', '文字のない所ではセルの形');
  assert.equal((await x.cells()).A1.s, undefined, '書式は保存しない（Excelに貼ると、Excelがハイパーリンクのスタイルにする）');
});

test('リンクの文字をクリックすると開き、文字のない所のクリックや、押したままにするとセルを選ぶ（Excelと同じ）', async t => {
  const x = await env.open(t, book);
  await x.clickCell('A2');
  const p = await textPoint(x, 'A1');
  await x.page.click(p);
  assert.deepEqual(await opened(x), ['https://example.com/'], '文字のクリックでリンク先を開く');
  assert.equal(await x.activeCell(), 'A2', '開いたときはセルを選ばない');
  await x.page.click(await textPoint(x, 'A1', {blank: true}));
  assert.equal(await x.activeCell(), 'A1', '文字のない所のクリックは選ぶだけ');
  assert.equal((await opened(x)).length, 1);
  await x.clickCell('A2');
  await x.page.mouse.move(p.x, p.y);
  await x.page.mouse.down(p.x, p.y);
  await pause(1200);
  await x.page.mouse.up(p.x, p.y);
  assert.equal(await x.activeCell(), 'A1', '押したままにするとセルを選ぶ');
  assert.equal((await opened(x)).length, 1, '押したままのときは開かない');
});

test('Ctrl+K でリンクの挿入を開き、選んだ範囲のすべてのセルにリンクを付け、空のアクティブセルにはアドレスを入れる（Excelで実測）', async t => {
  const x = await env.open(t, book);
  await x.select('C1:C3');
  await x.press('Control+k');
  const d = await x.dialog();
  assert.equal(d?.title, 'リンクの挿入');
  await x.answer('ok', 'https://example.net/');
  const cells = await x.cells();
  assert.deepEqual(['C1', 'C2', 'C3'].map(a => cells[a]?.link ?? null), ['https://example.net/', 'https://example.net/', 'https://example.net/'], 'すべてのセルにリンク');
  assert.deepEqual(['C1', 'C2', 'C3'].map(a => cells[a]?.v ?? ''), ['https://example.net/', '', ''], 'アクティブセル（空）にだけアドレスを入れる');
  assert.equal(await x.text('C1'), 'https://example.net/');
  const xs = readXlsx(toXlsx((await x.state()).book).bytes).sheets[0];
  assert.deepEqual(['C1', 'C2', 'C3'].map(a => xs.links[a]), ['https://example.net/', 'https://example.net/', 'https://example.net/'], 'xlsx にもすべて書く');
});

test('リンク先は example.com（http:// を補う）や mailto: も受け付け、使えないアドレスは内部の検査の文言でなく理由を知らせる', async t => {
  const x = await env.open(t, book);
  await x.clickCell('A2');
  await x.press('Control+k');
  await x.answer('ok', 'example.com');
  assert.equal((await x.cells()).A2.link, 'http://example.com/', 'Excelの「ハイパーリンクの挿入」と同じく http:// を補う');
  await x.clickCell('B2');
  await x.press('Control+k');
  await x.answer('ok', 'mailto:someone@example.com');
  assert.deepEqual([(await x.cells()).B2.link, await x.text('B2')], ['mailto:someone@example.com', 'mailto:someone@example.com']);
  await x.clickCell('B3');
  await x.press('Control+k');
  await x.answer('ok', 'javascript:alert(1)');
  const d = await x.dialog();
  assert.match(d?.body ?? '', /リンク先のアドレスとして使えません/);
  assert.doesNotMatch(d.body, /ブック形式エラー|sheets\[/);
  await x.answer('ok');
  assert.equal((await x.cells()).B3, undefined, '受け付けなかったときは何も変えない');
  await x.select('B2');                                     // a click on its text would open the link
  assert.match((await x.copy()).html, /<a href="mailto:someone@example\.com">/, 'Excelへのコピーにもリンクが入る');
});
