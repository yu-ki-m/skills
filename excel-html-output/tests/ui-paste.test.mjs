// 貼り付けの規則：選択範囲が貼る範囲の整数倍なら敷き詰める（結合も）、1つのセルは選択範囲全体へ、結合セルへは左上へ入れて
// 結合を残す、シートの最後の行・列を越える貼り付けはシートを広げる（Excelで Range.Copy(Destination) を実測した値は
// scratchpad の QA の excel-fill.json）。外から貼った文字・Webの表の値の読み方、閉じない引用符、<th> の太字、Markdown のエスケープ。
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {useBrowser} from './lib/app.mjs';
import {Core, blankBook, fixture} from './lib/workbook.mjs';

const env = useBrowser();
const book = fixture('book');
const v = c => c === undefined ? null : c.t === 'f' ? c.f : c.v;

test('選択範囲が貼る範囲の整数倍なら、その数だけ敷き詰めて全体を選ぶ。整数倍でない向きには1回だけ貼る（実測）', async t => {
  const x = await env.open(t, book);
  await x.select('C4:D4');
  const copied = await x.copy();
  await x.select('G4:J5');
  await x.paste(copied);
  let c = await x.cells();
  assert.deepEqual(['G4', 'H4', 'I4', 'J4', 'G5', 'H5', 'I5', 'J5'].map(a => v(c[a])), [3, 12000, 3, 12000, 3, 12000, 3, 12000]);
  assert.equal(await x.selection(), 'G4:J5', '敷き詰めた範囲を選ぶ');
  await x.select('G8:I8');
  await x.paste(copied);
  c = await x.cells();
  assert.deepEqual(['G8', 'H8', 'I8'].map(a => v(c[a])), [3, 12000, null], '3列は2列の整数倍でないので1回');
  await x.select('G11:G12');
  await x.paste(copied);
  c = await x.cells();
  assert.deepEqual(['G11', 'H11', 'G12', 'H12'].map(a => v(c[a])), [3, 12000, 3, 12000], '行は整数倍なので2回、列は1回（実測: 1x2 を 2x1 へ）');
  await x.clickCell('E4');
  const formula = await x.copy();
  await x.select('G15:H16');
  await x.paste(formula);
  c = await x.cells();
  assert.deepEqual(['G15', 'H15', 'G16', 'H16'].map(a => v(c[a])), ['=E15*F15', '=F15*G15', '=E16*F16', '=F16*G16'], '1つの数式は、どのセルにも位置に合わせて入る');
});

test('結合セルを整数倍の範囲に貼ると結合も繰り返し、1つのセルを結合セルに貼ると左上に入って結合が残る（実測）', async t => {
  const x = await env.open(t, book);
  await x.clickCell('A11');
  const merged = await x.copy();
  await x.select('E20:G23');
  await x.paste(merged);
  let s = (await x.state()).sheet();
  assert.deepEqual(s.merges.map(m => [m.r1, m.c1, m.r2, m.c2].join(',')).sort(), ['10,0,11,2', '19,4,20,6', '21,4,22,6']);
  await x.clickCell('C4');
  const one = await x.copy();
  await x.clickCell('A11');
  await x.paste(one);
  assert.equal(await x.dialog(), null);
  s = (await x.state()).sheet();
  assert.deepEqual([s.cells.A11.v, s.merges.some(m => m.r1 === 10 && m.c1 === 0 && m.r2 === 11 && m.c2 === 2)], [3, true]);
  assert.equal(await x.text('A11'), '3');
});

test('シートの最後の行・列を越える貼り付けはシートを広げ、上限（500行 × 100列）を越えるときだけ知らせる', async t => {
  const x = await env.open(t, book);
  await x.select('C4:E6');
  const copied = await x.copy();
  await x.clickCell('B29');
  await x.paste(copied);
  assert.equal(await x.dialog(), null);
  let s = (await x.state()).sheet();
  assert.deepEqual([s.rows, s.cells.B31?.v, s.cells.D31?.f], [31, 1, '=B31*C31']);
  await x.clickCell('J10');
  await x.paste(copied);
  s = (await x.state()).sheet();
  assert.deepEqual([s.cols, s.cells.L12?.f], [12, '=J12*K12']);

  const big = await env.open(t, blankBook({sheet: {rows: 500, cols: 100, cells: {A1: {t: 'n', v: 1}, B2: {t: 'n', v: 4}}}}));
  await big.select('A1:B2');
  const block = await big.copy();
  await big.select('A500');
  await big.paste(block);
  assert.equal((await big.dialog())?.body, '貼り付け先がシートの上限（500行 × 100列）を超えます');
  await big.answer('ok');
});

test('外からの文字は入力と同じ読み方で値になり、閉じない引用符で始まる文字はそのまま入る', async t => {
  const x = await env.open(t, blankBook({sheet: {rows: 30, cols: 14}}));
  const fields = ['1,234', '¥1,000', '50%', '00777', '2026/1/15', '-5', ' 7 ', 'abc'];
  await x.clickCell('A1');
  await x.paste({text: fields.join('\t')});
  const c = await x.cells();
  fields.forEach((text, i) => {
    const want = Core.infer(text), a = String.fromCharCode(65 + i) + '1';
    assert.deepEqual([c[a].t, c[a].v, c[a].s?.numFmt ?? 'General'], [want.t, want.v, want.s?.numFmt ?? 'General'], `${JSON.stringify(text)} は入力したときと同じ値と表示形式`);
  });
  assert.deepEqual([c.A1.v, c.C1.v], [1234, 0.5], '前提: 1,234 と 50% は数値');
  await x.clickCell('A5');
  await x.paste({text: '"Hello world'});
  assert.equal(await x.dialog(), null, '知らせずに貼る');
  assert.equal((await x.cells()).A5.v, '"Hello world');
  await x.clickCell('A6');
  await x.paste({text: '"a\tb"\tc\r\n"open\tx'});
  const d = await x.cells();
  assert.deepEqual([d.A6.v, d.B6.v, d.A7.v, d.B7.v], ['a\tb', 'c', '"open', 'x'], '閉じた引用符はそのまま使い、閉じない引用符だけを文字にする');
});

test('Webの表の数値・割合・日付は値になって表示形式も付き、<th> は太字になる', async t => {
  const x = await env.open(t, blankBook({sheet: {rows: 30, cols: 12}}));
  await x.clickCell('A1');
  const html = '<meta charset="utf-8"><table><thead><tr><th>品名</th><th>金額</th><th>割合</th><th>日付</th></tr></thead><tbody>' +
    '<tr><td><a href="https://example.com/apple">りんご</a></td><td style="text-align:right">1,200</td><td>12%</td><td>2026/1/15</td></tr>' +
    '<tr><td style="font-weight:normal">みかん</td><td>¥3,400</td><td>5.5%</td><td>2026/2/1</td></tr></tbody></table>';
  await x.paste({html, text: '品名\t金額\t割合\t日付\nりんご\t1,200\t12%\t2026/1/15\nみかん\t¥3,400\t5.5%\t2026/2/1'});
  const c = await x.cells();
  assert.deepEqual([c.B2.v, c.B3.v, c.C2.v, c.D2.v], [1200, 3400, 0.12, 46037]);
  assert.deepEqual([await x.text('B2'), await x.text('C2'), await x.text('D2')], ['1,200', '12%', '2026/1/15'], '入力したときと同じ表示形式（Excelは 2026/01/15 に yyyy/m/d を付ける）');
  assert.deepEqual([c.A1.s?.bold, c.D1.s?.bold, c.A2.s?.bold ?? false, c.A3.s?.bold ?? false], [true, true, false, false], '<th> だけが太字');
  assert.equal(c.A2.link, 'https://example.com/apple');
});

test('Markdown の表は、Markdown として別の意味になる文字をエスケープし、表示どおりの文字にする', async t => {
  const x = await env.open(t, blankBook({sheet: {rows: 10, cols: 4, cells: {
    A1: {t: 's', v: '名前|記号'}, B1: {t: 's', v: '備考'},
    A2: {t: 's', v: 'a|b\\|c'}, B2: {t: 's', v: '*強調* _x_ `code` <b>tag</b> ~~消~~ [l](u) &amp;'},
    A3: {t: 's', v: '1行目\n2行目', s: {wrap: true}}, B3: {t: 's', v: 'サイト', link: 'https://example.com/a b'},
  }}}));
  await x.select('A1:B3');
  await x.action('copy-markdown');
  await x.waitFor(() => window.__testClipboard.writes > 0, {message: 'クリップボードへの書き込み'});
  const md = (await x.clipboard()).find(e => e.type === 'text/plain').text, lines = md.split('\n');
  assert.match(lines[0], /^\| 名前\\\|記号 +\| 備考 +\|$/);
  assert.match(lines[2], /^\| a\\\|b\\\\\\\|c +\| \\\*強調\\\* \\_x\\_ \\`code\\` \\<b\\>tag\\<\/b\\> \\~\\~消\\~\\~ \\\[l\\\]\(u\) \\&amp; \|$/);
  assert.match(lines[3], /^\| 1行目<br>2行目 +\| \[サイト\]\(https:\/\/example\.com\/a%20b\) +\|$/, '改行は <br>、リンクはそのまま');
});

test('表も文字も画像もないクリップボード（ファイルのコピーなど）を貼り付けても、選んだセルは消えない', async t => {
  const x = await env.open(t, blankBook({sheet: {cells: {A1: {t: 's', v: '残る'}}}}));
  await x.clickCell('A1');
  await x.paste({});
  await x.pasteFile({name: 'a.pdf', type: 'application/pdf', content: 'x'});
  assert.equal(await x.text('A1'), '残る');
  assert.match(await x.status(), /貼り付けられる内容がありません/);
});
