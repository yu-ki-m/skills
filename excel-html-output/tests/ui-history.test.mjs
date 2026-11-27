// 元に戻す・やり直しの細部：何も変えなかった操作（一致のない「すべて置換」）は履歴に残さず、やり直しは、やり直した変更の
// セルを選ぶ（Excelと同じ）。
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {useBrowser} from './lib/app.mjs';
import {fixture} from './lib/workbook.mjs';

const env = useBrowser();
const book = fixture('book');
const undoable = x => x.evaluate(() => !document.querySelector('[data-action="undo"]').disabled);

test('一致するセルのない「すべて置換」は、元に戻す履歴に何も残さない（選択を動かした後でも）', async t => {
  const x = await env.open(t, book);
  await x.clickCell('H20');
  await x.press('Control+h');
  await x.waitFor(() => document.activeElement?.id === 'find-text', {message: '検索のダイアログ'});
  await x.type('zzz');
  await x.click('#replace-text');
  await x.type('y');
  await x.click('#replace-all');
  assert.equal(await x.textOf('#find-status'), '「zzz」に一致するセルはありません');
  await x.click('#find-close');
  assert.equal(await undoable(x), false);
  await x.clickCell('B4');
  await x.click('#ribbon-home [data-action="clear-menu"]');
  await x.clickMenuItem('数式と値のクリア');
  assert.equal(await undoable(x), true, '前提: 値を消す操作は履歴に残る');
});

test('やり直し（Ctrl+Y）は、やり直した変更のセルを選ぶ：入力はそのセル、移動は移した先', async t => {
  const x = await env.open(t, book);
  await x.enter('G5', 'abc');
  await x.clickCell('I20');
  await x.press('Control+z');
  assert.equal(await x.selection(), 'G5', '元に戻すと入力したセルを選ぶ');
  await x.clickCell('B25');
  await x.press('Control+y');
  assert.equal(await x.selection(), 'G5', 'やり直しても入力したセルを選ぶ');
  assert.equal(await x.text('G5'), 'abc');

  await x.select('A3:B4');
  await x.press('Control+x');
  const cut = await x.cut();
  await x.clickCell('G10');
  await x.press('Control+v');
  await x.paste({html: cut.html, text: cut.text});
  await x.clickCell('J20');
  await x.press('Control+z');
  assert.deepEqual([await x.text('A3'), await x.text('G10')], ['品番', ''], '移動を元に戻す');
  await x.clickCell('J25');
  await x.press('Control+y');
  assert.equal(await x.selection(), 'G10:H11', 'やり直すと、移した先を選ぶ');
  assert.deepEqual([await x.text('A3'), await x.text('G10')], ['', '品番']);
  await x.clickCell('J26');
  await x.press('Control+z');
  await x.clickCell('J27');
  await x.press('Control+y');
  assert.equal(await x.selection(), 'G10:H11', '2回目のやり直しも、移した先を選ぶ');
});
