// assets/core.js のコピー・移動・オートフィルの規則を、デスクトップ版 Excel 16 で実測した値と比べる。
// 移動（切り取りと貼り付け）は Range.Cut(Destination) の実測（QA の excel-refs.json）、オートフィルは Range.AutoFill(xlFillDefault /
// xlFillSeries / xlFillCopy) と FillDown の実測（QA の excel-fill2.json と、このテストのために COM で測った値。どちらもクリップボードを使わない）。
const assert = require('node:assert/strict');
const {test} = require('node:test');
const C = require('../assets/core.js');

const book = cells => ({schema: C.SCHEMA, id: 't', revision: 'd', title: 't', activeSheet: 's', sheets: [{id: 's', name: 'Sheet1', rows: 60, cols: 30, cells, merges: [], rowHeights: [], colWidths: []}]});
const date = v => ({t: 'n', v, s: {numFmt: 'yyyy/mm/dd'}}), time = v => ({t: 'n', v, s: {numFmt: 'h:mm'}});
/** Fills src out to dst as the fill handle does and returns the values of read (dst when not given), row by row. */
function fill(seeds, src, dst, {merges = [], read = dst, ...opts} = {}) {
  const cells = Object.fromEntries(Object.entries(seeds).map(([a, v]) => [a, typeof v === 'object' ? v : C.infer(v)]));
  const w = book(cells), s = w.sheets[0];
  s.merges = merges.map(C.range);
  const res = C.autoFill(w, s, C.range(src), C.range(dst), opts);
  for (const [r, c, cell] of res.cells) { const a = C.addr(r, c); if (cell) s.cells[a] = cell; else delete s.cells[a]; }
  const out = [];
  C.each(C.range(read), (r, c) => { const cell = s.cells[C.addr(r, c)]; out.push(cell ? (cell.t === 'f' ? cell.f : cell.v) : ''); });
  return {values: out, merges: res.merges.map(m => C.addr(m.r1, m.c1) + ':' + C.addr(m.r2, m.c2))};
}
const values = (...args) => fill(...args).values;

test('移動したセルを参照する式は付いてきて、一部だけ移った範囲は変わらず、移した式は自分の参照を変えない（Range.Cut の実測）', () => {
  const mv = (f, q, dr, dc, moving = false, own = 'Sheet1') => C.movedFormula(f, own, {from: 'Sheet1', to: 'Sheet1', q: C.range(q), dr, dc}, moving);
  assert.deepEqual([mv('=A1*2', 'A1', 4, 3), mv('=SUM(A1:A2)', 'A1', 4, 3), mv('=$A$1+A$2', 'A1', 4, 3)], ['=D5*2', '=SUM(A1:A2)', '=$D$5+A$2'], 'cut A1 -> D5');
  assert.deepEqual([mv('=A1*2', 'A1:A2', 4, 3), mv('=SUM(A1:A2)', 'A1:A2', 4, 3)], ['=D5*2', '=SUM(D5:D6)'], 'cut A1:A2 -> D5');
  assert.deepEqual([mv('=A1*2', 'B1:C1', 2, 3, true), mv('=$A$1+B1', 'B1:C1', 2, 3, true)], ['=A1*2', '=$A$1+E3'], 'cut B1:C1 -> E3');
  assert.equal(mv('=D5+SUM(D5:D6)+"A1"', 'A1', 4, 3), '=#REF!+SUM(D5:D6)+"A1"', '上書きしたセルへの参照は #REF!、一部だけ重なる範囲と文字列はそのまま');
  assert.equal(mv('=Sheet1!A1+sheet1!A1:A2', 'A1:A2', 4, 3), '=Sheet1!D5+sheet1!D5:D6', 'シート名を書いた参照も（大文字・小文字を区別しない）');
  assert.equal(mv('=A1+B1', 'A1', 4, 3, false, 'Other'), '=A1+B1', 'ほかのシートの、シート名のない参照は変えない');
  const across = {from: 'Sheet1', to: 'Sheet2', q: C.range('A1:B1'), dr: 2, dc: 0};
  assert.deepEqual([C.movedFormula('=A1*2', 'Sheet1', across), C.movedFormula('=A1+B1+C1', 'Sheet1', across, true)], ['=A1*2', '=A3+B3+C1'], '別のシートへの移動: 元のシートの式は変えず、移した式は一緒に移したセルへの参照だけ付いてくる');
});

test('mapRanges は、範囲を1つの参照として、シート名・文字列・関数名を除いて渡す', () => {
  const seen = [];
  const out = C.mapRanges('=SUM(A1:B2)+Sheet2!C3:D4+$E$5+LOG10(F6)&"G7"', r => { seen.push([r.sheet ?? null, C.addr(r.r1, r.c1), C.addr(r.r2, r.c2)]); return r.parts.length === 2 ? 'X:Y' : undefined; });
  assert.deepEqual(seen, [[null, 'A1', 'B2'], ['Sheet2', 'C3', 'D4'], [null, 'E5', 'E5'], [null, 'F6', 'F6']]);
  assert.equal(out, '=SUM(X:Y)+Sheet2!X:Y+$E$5+LOG10(F6)&"G7"');
});

test('オートフィル: 数値は1つならコピー、2つ以上は最小二乗の直線（実測）', () => {
  assert.deepEqual(values({A1: '1'}, 'A1', 'A1:A5'), [1, 1, 1, 1, 1]);
  assert.deepEqual(values({A1: '1', A2: '2'}, 'A1:A2', 'A1:A6'), [1, 2, 3, 4, 5, 6]);
  assert.deepEqual(values({A1: '1', A2: '3'}, 'A1:A2', 'A1:A6'), [1, 3, 5, 7, 9, 11]);
  assert.deepEqual(values({A1: '1', A2: '2', A3: '4'}, 'A1:A3', 'A1:A7'), [1, 2, 4, 5.33333333333333, 6.83333333333333, 8.33333333333333, 9.83333333333333]);
  assert.deepEqual(values({A1: '0.1', A2: '0.2'}, 'A1:A2', 'A1:A6'), [0.1, 0.2, 0.3, 0.4, 0.5, 0.6], '15桁に丸める（Excelと同じ 0.3）');
  assert.deepEqual(values({A1: '2', A2: '2'}, 'A1:A2', 'A1:A4'), [2, 2, 2, 2]);
  assert.deepEqual(values({A1: '-1'}, 'A1', 'A1:A5'), [-1, -1, -1, -1, -1]);
  assert.deepEqual(values({A10: '1', A11: '2'}, 'A10:A11', 'A7:A11'), [-2, -1, 0, 1, 2], '上へ');
  assert.deepEqual(values({A1: '1', B1: '2'}, 'A1:B1', 'A1:E1'), [1, 2, 3, 4, 5], '右へ');
  assert.deepEqual(values({A3: '1', A4: '2'}, 'A3:A4', 'A3:C4'), [1, 1, 1, 2, 2, 2], '縦の2つを右へ: 行ごとに1つずつなのでコピー');
});

test('オートフィル: 数値1つは、元のセルがすべて数値ならコピー、空白や文字が混ざれば1ずつ増える（実測）', () => {
  assert.deepEqual(values({A1: '5', B1: '7'}, 'A1:B1', 'A1:B4'), [5, 7, 5, 7, 5, 7, 5, 7]);
  assert.deepEqual(values({A1: '5'}, 'A1:B1', 'A1:B4'), [5, '', 6, '', 7, '', 8, '']);
  assert.deepEqual(values({A1: '5', B1: 'abc'}, 'A1:B1', 'A1:B4'), [5, 'abc', 6, 'abc', 7, 'abc', 8, 'abc']);
  assert.deepEqual(values({A1: '項目1', B1: '5'}, 'A1:B1', 'A1:B4'), ['項目1', 5, '項目2', 6, '項目3', 7, '項目4', 8]);
  assert.deepEqual(values({A1: '1'}, 'A1:A2', 'A1:A6'), [1, '', 2, '', 3, '']);
  assert.deepEqual(values({A1: '5'}, 'A1:A2', 'A1:C2'), [5, 6, 7, '', '', '']);
  assert.deepEqual(values({A1: '1'}, 'A1', 'A1:D1'), [1, 1, 1, 1]);
});

test('オートフィル: 混ざった並びは、続く値ごとに自分の歩みで進み、ほかはコピー（実測）', () => {
  assert.deepEqual(values({A1: '1', A2: 'abc'}, 'A1:A2', 'A1:A6'), [1, 'abc', 2, 'abc', 3, 'abc']);
  assert.deepEqual(values({A1: '1', A2: '2', A3: 'abc'}, 'A1:A3', 'A1:A9'), [1, 2, 'abc', 3, 4, 'abc', 5, 6, 'abc']);
  assert.deepEqual(values({A1: '1', A2: 'abc', A3: '3'}, 'A1:A3', 'A1:A9'), [1, 'abc', 3, 2, 'abc', 4, 3, 'abc', 5]);
  assert.deepEqual(values({A1: 'abc', A2: '1'}, 'A1:A2', 'A1:A6'), ['abc', 1, 'abc', 2, 'abc', 3]);
  assert.deepEqual(values({A1: '1', A2: 'abc', A3: '2', A4: 'def'}, 'A1:A4', 'A1:A10'), [1, 'abc', 2, 'def', 2, 'abc', 3, 'def', 3, 'abc']);
  assert.deepEqual(values({A1: '月', A2: '1'}, 'A1:A2', 'A1:A6'), ['月', 1, '火', 2, '水', 3]);
  assert.deepEqual(values({A9: '1', A10: 'abc'}, 'A9:A10', 'A5:A10'), [-1, 'abc', 0, 'abc', 1, 'abc'], '上へ');
  assert.deepEqual(values({A20: '1', A21: '3', B20: '項目1', B21: 'x'}, 'A20:B21', 'A20:B25'), [1, '項目1', 3, 'x', 5, '項目2', 7, 'x', 9, '項目3', 11, 'x'], '列ごと');
  assert.deepEqual(values({A1: 'abc'}, 'A1', 'A1:A5'), ['abc', 'abc', 'abc', 'abc', 'abc']);
  assert.deepEqual(values({A1: 'TRUE'}, 'A1', 'A1:A5'), [true, true, true, true, true]);
});

test('オートフィル: 数字を含む文字は最後の数字が進み、桁の0を保ち、0より下へは行かない。等差でなければコピー（実測）', () => {
  for (const [seed, want] of [['項目1', ['項目1', '項目2', '項目3']], ['項目01', ['項目01', '項目02', '項目03']], ['項目09', ['項目09', '項目10', '項目11']], ['項目99', ['項目99', '項目100', '項目101']],
    ['第1期', ['第1期', '第2期', '第3期']], ['1a', ['1a', '2a', '3a']], ['a1b', ['a1b', 'a2b', 'a3b']], ['a1b2', ['a1b2', 'a1b3', 'a1b4']], ['Item 9', ['Item 9', 'Item 10', 'Item 11']],
    ["'001", ['001', '002', '003']], ["'5", ['5', '6', '7']], ['1st', ['1st', '2nd', '3rd']], ['11th', ['11th', '12th', '13th']], ['第一', ['第一', '第一', '第一']]])
    assert.deepEqual(values({A1: seed}, 'A1', 'A1:A3'), want, seed);
  assert.deepEqual(values({D10: '項目1'}, 'D10', 'D7:D10'), ['項目2', '項目1', '項目0', '項目1'], '上へ');
  assert.deepEqual(values({A1: '項目1', A2: '項目3'}, 'A1:A2', 'A1:A6'), ['項目1', '項目3', '項目5', '項目7', '項目9', '項目11']);
  assert.deepEqual(values({A1: '項目1', A2: '項目2', A3: '項目4'}, 'A1:A3', 'A1:A6'), ['項目1', '項目2', '項目4', '項目1', '項目2', '項目4']);
  assert.deepEqual(values({A1: 'a1', A2: 'b1'}, 'A1:A2', 'A1:A6'), ['a1', 'b1', 'a2', 'b2', 'a3', 'b3']);
});

test('オートフィル: 組み込みのリストは回り、リストの綴りで続く（実測）', () => {
  for (const [seed, want] of [['1月', ['1月', '2月', '3月']], ['12月', ['12月', '1月', '2月']], ['月', ['月', '火', '水']], ['日', ['日', '月', '火']], ['月曜日', ['月曜日', '火曜日', '水曜日']],
    ['第1四半期', ['第1四半期', '第2四半期', '第3四半期']], ['子', ['子', '丑', '寅']], ['甲', ['甲', '乙', '丙']], ['睦月', ['睦月', '如月', '弥生']], ['Jan', ['Jan', 'Feb', 'Mar']],
    ['January', ['January', 'February', 'March']], ['Mon', ['Mon', 'Tue', 'Wed']], ['Sunday', ['Sunday', 'Monday', 'Tuesday']], ['SUN', ['SUN', 'Mon', 'Tue']], ['Q4', ['Q4', 'Q1', 'Q2']], ['Quarter1', ['Quarter1', 'Quarter2', 'Quarter3']]])
    assert.deepEqual(values({A1: seed}, 'A1', 'A1:A3'), want, seed);
  assert.deepEqual(values({A1: '第1四半期'}, 'A1', 'A1:A5'), ['第1四半期', '第2四半期', '第3四半期', '第4四半期', '第1四半期']);
  assert.deepEqual(values({F10: '月'}, 'F10', 'F7:F10'), ['金', '土', '日', '月'], '上へ');
  assert.deepEqual(values({A1: '1月', A2: '3月'}, 'A1:A2', 'A1:A5'), ['1月', '3月', '5月', '7月', '9月']);
  assert.deepEqual(values({A1: '月', A2: '水'}, 'A1:A2', 'A1:A5'), ['月', '水', '金', '日', '火']);
  assert.deepEqual(values({A1: 'Jan', A2: 'Mar'}, 'A1:A2', 'A1:A5'), ['Jan', 'Mar', 'May', 'Jul', 'Sep']);
});

test('オートフィル: 日付は1日ずつ、同じ日付の月なら月ごと、時刻は1時間ずつ（実測）', () => {
  assert.deepEqual(values({A1: date(46023)}, 'A1', 'A1:A5'), [46023, 46024, 46025, 46026, 46027]);
  assert.deepEqual(values({H10: date(46023)}, 'H10', 'E10:H10'), [46020, 46021, 46022, 46023], '左へ');
  assert.deepEqual(values({A1: date(46023), A2: date(46030)}, 'A1:A2', 'A1:A6'), [46023, 46030, 46037, 46044, 46051, 46058]);
  assert.deepEqual(values({A1: date(46037), A2: date(46068)}, 'A1:A2', 'A1:A5'), [46037, 46068, 46096, 46127, 46157], '1/15, 2/15 → 3/15, 4/15, 5/15');
  assert.deepEqual(values({A1: time(9 / 24)}, 'A1', 'A1:A5'), [0.375, 0.416666666666667, 0.458333333333333, 0.5, 0.541666666666667]);
  assert.deepEqual(values({A1: time(9 / 24), A2: time(9.5 / 24)}, 'A1:A2', 'A1:A5'), [0.375, 9.5 / 24, 0.416666666666667, 0.4375, 0.458333333333333]);
  assert.deepEqual(values({A1: date(46023), B1: 'abc'}, 'A1:B1', 'A1:B3'), [46023, 'abc', 46024, 'abc', 46025, 'abc']);
});

test('オートフィル: Ctrl を押して離すと、数値1つは連続データ、それ以外はコピー（xlFillSeries / xlFillCopy の実測）', () => {
  assert.deepEqual(values({A1: '1'}, 'A1', 'A1:A4', {flip: true}), [1, 2, 3, 4]);
  assert.deepEqual(values({A1: '-1'}, 'A1', 'A1:A4', {flip: true}), [-1, 0, 1, 2]);
  assert.deepEqual(values({A1: '50%'}, 'A1', 'A1:A4', {flip: true}), [0.5, 1.5, 2.5, 3.5]);
  assert.deepEqual(values({A1: '1', A2: '2'}, 'A1:A2', 'A1:A5', {flip: true}), [1, 2, 1, 2, 1]);
  assert.deepEqual(values({A1: '項目1'}, 'A1', 'A1:A4', {flip: true}), ['項目1', '項目1', '項目1', '項目1']);
});

test('オートフィル: 結合セルは結合ごと繰り返し、値は空白が混ざった並びとして進む（実測）', () => {
  assert.deepEqual(fill({A30: '5'}, 'A30:B30', 'A30:B33', {merges: ['A30:B30']}), {values: [5, '', 6, '', 7, '', 8, ''], merges: ['A31:B31', 'A32:B32', 'A33:B33']});
  assert.deepEqual(fill({A1: '5'}, 'A1:A2', 'A1:A8', {merges: ['A1:A2']}), {values: [5, '', 6, '', 7, '', 8, ''], merges: ['A3:A4', 'A5:A6', 'A7:A8']});
  assert.deepEqual(fill({A1: '項目1'}, 'A1:B1', 'A1:B3', {merges: ['A1:B1']}).values, ['項目1', '', '項目2', '', '項目3', '']);
  assert.deepEqual(fill({A1: 'abc'}, 'A1:B1', 'A1:B3', {merges: ['A1:B1']}).values, ['abc', '', 'abc', '', 'abc', '']);
});

test('Ctrl+D / Ctrl+R は連続データにせず、そのままコピーする（FillDown の実測）。数式の参照は位置に合わせてずれる', () => {
  assert.deepEqual(values({A1: '3', B1: '4'}, 'A1:B1', 'A1:B2', {copy: true}), [3, 4, 3, 4]);
  assert.deepEqual(values({M8: '1', M9: '2'}, 'M8', 'M8:M12', {copy: true}), [1, 1, 1, 1, 1]);
  assert.deepEqual(values({J1: '10', K1: {t: 'f', f: '=J1*$J$1'}}, 'K1', 'K1:K3'), ['=J1*$J$1', '=J2*$J$1', '=J3*$J$1']);
});

test('貼り付けた文字: 閉じない引用符で始まる欄は、その文字のまま', () => {
  assert.deepEqual(C.parseTSV('"Hello world'), [['"Hello world']]);
  assert.deepEqual(C.parseTSV('"a\tb"\tc\r\n"open\tx'), [['a\tb', 'c'], ['"open', 'x']]);
  assert.deepEqual(C.parseTSV('12" pipe\t5\'6"'), [['12" pipe', '5\'6"']]);
});

test('Excel が文字のまま読む「- item」「-abc」「+abc」「@abc」は、文字列に変わる印（\\@・quotePrefix）を付けない（FormulaLocal の実測）', () => {
  for (const v of ['- item', '-abc', '+abc', '@abc', '-1a', '-', '--', '-項目', '・項目']) assert.equal(C.excelWouldConvert(v), false, v);
  for (const v of ['- 5', '+1', '-3', '+81', '=A1']) assert.equal(C.excelWouldConvert(v), true, v);
});

test('Markdown の表は、Markdown の記号・HTML のタグ・文字参照をエスケープする', () => {
  const w = book({A1: {t: 's', v: '見出し'}, A2: {t: 's', v: '*a* _b_ `c` <d> ~e~ [f](g) \\ | &amp; A&B'}}), s = w.sheets[0];
  const md = C.markdown(w, s, C.range('A1:A2')).text.split('\n');
  assert.equal(md[2], '| \\*a\\* \\_b\\_ \\`c\\` \\<d\\> \\~e\\~ \\[f\\](g) \\\\ \\| \\&amp; A&B |');
});
