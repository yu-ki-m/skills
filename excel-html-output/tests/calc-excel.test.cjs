// 計算の細部を、デスクトップ版Excel 16.0（日本語、build 20326）で測った値と比べる。どの値も、非表示のExcelに
// COM で同じ数式やセルの値を入れて計算させ、Value2（全桁）を読んだものである（クリップボードは使っていない）。
// 和の0への補正（F-05）、分散（F-06）、文字の #N/A（F-22）、条件の ~（F-25）、非正規化数と MOD（F-26）、共通部分の
// 演算子と名前（F-27）、自分のシート名付きの参照（F-28）、深い参照の連鎖（F-29）、循環参照（F-16）、打った数式の書き直し
// （F-09・F-10、normalizeFormula）、数式のセルに付く表示形式（F-17、formulaFormat）、加えた関数、Excelの表示からの値（DF-02）。
const assert = require('node:assert/strict');
const {test} = require('node:test');
const C = require('../assets/core.js');
const F = require('../assets/formulas.js');

const make = (cells, extra = {}) => ({schema: C.SCHEMA, id: 'calc', revision: 'draft', title: 'calc', activeSheet: 's',
  sheets: [{id: 's', name: 'Sheet1', rows: 1100, cols: 20, cells, merges: [], rowHeights: [], colWidths: [], ...extra}]});
const num = v => typeof v === 'number' ? {t: 'n', v} : typeof v === 'string' && v.startsWith('=') ? {t: 'f', f: v} : typeof v === 'string' ? {t: 's', v} : {t: 'b', v};
/** The value of formula f in cell H40 of a sheet holding cells (plain values or formulas). */
function value(f, cells = {}, at = 'H40') {
  const w = make(Object.fromEntries(Object.entries({...cells, [at]: f}).map(([a, v]) => [a, num(v)]))), s = w.sheets[0], [r, c] = C.coord(at);
  return C.calculate(w, s, r, c);
}
const exact = x => x; // the doubles below are written so that they read back to the very same double

test('F-05: + or - as the last operation of a formula comes out 0 when it is 50 binary orders below its first operand, as Excel corrects it', () => {
  const k = {K1: 0.1, K2: 0.2, K3: -0.3, K4: 1e-30, K5: 0.3};
  for (const [f, want] of [
    ['=0.5-0.4-0.1', 0], ['=0.1+0.2-0.3', 0], ['=K1+K2+K3', 0], ['=0+K1+K2+K3', 0], ['=-K1-K2-K3', 0], ['=K1+K2-0.3', 0], ['=1+1E-15-1', 0], ['=1E+15+0.3-1E+15', 0],
    ['=0.3-0.1-0.1-0.1', 0], ['=0.1+0.2-"0.3"', 0], ['=(K1+K2)-K5', 0], ['=SUM(K1:K2)-K5', 0],
    // Not the last operation, or inside parentheses or an argument, as measured: these keep the tiny difference.
    ['=(0.5-0.4-0.1)', -2.7755575615628914e-17], ['=1*(0.5-0.4-0.1)', -2.7755575615628914e-17], ['=0.5-0.4-0.1+0', -2.7755575615628914e-17],
    ['=ABS(0.5-0.4-0.1)', 2.7755575615628914e-17], ['=-(0.5-0.4-0.1)', 2.7755575615628914e-17], ['=IF(TRUE,0.5-0.4-0.1)', -2.7755575615628914e-17],
    ['=0.1+0.2-0.3+1E-30', 5.551115123125883e-17], ['=1+1E-14-1', 9.992007221626409e-15], ['=2.3-2.2-0.1', -3.608224830031759e-16],
    ['=(K1+K2+K3)', 5.551115123125783e-17], ['=0.5-0.4-0.1&""', '-2.77555756156289E-17'], ['=IF(0.5-0.4-0.1=0,"zero","nonzero")', 'nonzero']])
    assert.equal(value(f, k), want, f);
  // The first operand counts: 1+7*2^-52 minus 1 is 0 and 1+8*2^-52 minus 1 is 2^-49; 1 minus 1-15*2^-53 is 0, but
  // (1-8*2^-53) minus 1 keeps -2^-50, its first operand being below 1.
  for (let j = 1; j <= 20; j++) {
    assert.equal(value('=A1-1', {A1: exact(1 + j * 2 ** -52)}), j < 8 ? 0 : j * 2 ** -52, '1+' + j + '*2^-52 minus 1');
    assert.equal(value('=1-A1', {A1: exact(1 - j * 2 ** -53)}), j < 16 ? 0 : j * 2 ** -53, '1 minus 1-' + j + '*2^-53');
    assert.equal(value('=A1-1', {A1: exact(1 - j * 2 ** -53)}), j < 8 ? 0 : -j * 2 ** -53, '1-' + j + '*2^-53 minus 1');
    assert.equal(value('=A1-1000', {A1: exact(1000 + j * 2 ** -43)}), j < 8 ? 0 : j * 2 ** -43, '1000+' + j + '*2^-43 minus 1000');
  }
});

test('F-05: SUM, AVERAGE and SUBTOTAL 1 and 9 correct their last addition the same way, wherever they are; SUMIF, AVERAGEIF and SUMPRODUCT do not', () => {
  const k = {K1: 0.1, K2: 0.2, K3: -0.3, K4: 1e-30};
  for (const [f, want] of [
    ['=SUM(K1:K3)', 0], ['=SUM(K1,K2,K3)', 0], ['=SUM(1E-30,0.1,0.2,-0.3)', 0], ['=SUM(0.1,0.2,1E-30,-0.3)', 0], ['=AVERAGE(K1:K3)', 0], ['=AVERAGE(0.1,0.2,-0.3)', 0],
    ['=AVERAGE(K1:K3)*3', 0], ['=SUBTOTAL(9,K1:K3)', 0], ['=SUBTOTAL(109,K1:K3)', 0], ['=SUBTOTAL(1,K1:K3)', 0], ['=ABS(SUM(K1:K3))', 0], ['=SUM(K1:K3)=0', true],
    ['=IF(SUM(K1:K3)=0,"OK","NG")', 'OK'], ['=SUBTOTAL(9,K1:K3)=0', true], ['=AVERAGE(K1:K3)=0', true],
    ['=SUM(0.1,0.2,-0.3,1E-30)', 5.551115123125883e-17], ['=SUM(K1:K4)', 5.551115123125883e-17], ['=SUMIF(K1:K3,"<>x")', 5.551115123125783e-17],
    ['=SUMIFS(K1:K3,K1:K3,"<>x")', 5.551115123125783e-17], ['=AVERAGEIF(K1:K3,"<>x")', 1.850371707708594e-17], ['=AVERAGEIFS(K1:K3,K1:K3,"<>x")', 1.850371707708594e-17],
    ['=SUMPRODUCT(K1:K3)', 5.551115123125783e-17], ['=SUMIF(K1:K3,"<>x")=0', false], ['=SUMPRODUCT(K1:K3)=0', false]])
    assert.equal(value(f, k), want, f);
});

test('F-06: VAR, STDEV and their .S, .P forms (and SUBTOTAL 7, 8, 10, 11) take the mean first where the sum of squares would lose the digits', () => {
  for (const [f, want] of [
    ['=VAR(1E+15+1,1E+15+2,1E+15+3)', 1], ['=VAR(1000000000.1,1000000000.2,1000000000.3)', 0.009999992847482986], ['=STDEV(46023.1,46023.2,46023.3)', 0.10000000000218279],
    ['=STDEV(100000.1,100000.2,100000.3)', 0.09999999999854481], ['=VAR.P(1,2,2,3,4,5,5,5,10,-1)', 8.04], ['=VAR(1,2,2,3,4,5,5,5,10,-1)', 8.933333333333334],
    ['=STDEV.P(46023.25,46023.5,46023.75)', 0.2041241452319315], ['=VAR(123456789.1,123456789.4,123456789.7)', 0.0900000026822092],
    ['=STDEV(123456789.1,123456789.4,123456789.7)', 0.30000000447034864], ['=STDEV.P(100000.1,100000.2,100000.3)', 0.08164965809158445],
    // The sum and the sum of squares where they keep the digits, to the last binary digit as Excel.
    ['=VAR(3,3,4)', 0.33333333333333215], ['=VAR.P(3,3,4)', 0.2222222222222222], ['=VAR(5,5,6)', 0.33333333333333337], ['=VAR.P(5,5,6)', 0.22222222222222224],
    ['=VAR(1,2,1)', 0.3333333333333335], ['=VAR.P(1,2,1)', 0.2222222222222222], ['=VAR(0.1,0.2,0.3)', 0.009999999999999988], ['=VAR.P(0.1,0.2,0.3)', 0.00666666666666666],
    ['=VAR(1.1,1.2,1.3)', 0.009999999999999995], ['=VAR(0.001,0.002,0.003)', 0.000001], ['=VAR(0.03,0.03,0.04)', 0.00003333333333333335],
    ['=VAR(7,7,7,7.000001)', 2.50000000069889e-13], ['=STDEV(1,2,1)', 0.5773502691896258], ['=SUBTOTAL(10,A1:A3)', 1], ['=SUBTOTAL(7,A1:A3)', 1],
    ['=SUBTOTAL(11,A1:A3)', 0.6666666666666666], ['=SUBTOTAL(8,A1:A3)', 0.816496580927726]])
    assert.equal(value(f, {A1: 1e15 + 1, A2: 1e15 + 2, A3: 1e15 + 3}), want, f);
});

test('F-22: a text that reads like an error ("#N/A" typed with \', or given by a formula) is a text for formulas; only error values are errors', () => {
  const cells = {A1: '#N/A', A2: '#DIV/0!', B1: 5, B2: 7, C1: '="#N/A"', D1: '=NA()', D2: '#N/A', D3: 'x'};
  for (const [f, want] of [
    ['=ISTEXT(A1)', true], ['=ISERROR(A1)', false], ['=ISNA(A1)', false], ['=ISERR(A2)', false], ['=A1&"x"', '#N/Ax'], ['=LEN(A1)', 4], ['=COUNTIF(A1:A3,"#N/A")', 0],
    ['=COUNTIF(A1:A3,A1)', 0], ['=A1="#N/A"', true], ['=IFERROR(A1,"e")', '#N/A'], ['=MATCH("#N/A",A1:A2,0)', 1], ['=VLOOKUP("#N/A",A1:A2,1,0)', '#N/A'],
    ['=N(A1)', 0], ['=VALUE(A1)', '#VALUE!'], ['=A1+1', '#VALUE!'], ['=COUNTA(A1:A2)', 2], ['=COUNT(A1:A2)', 0], ['=SUM(A1:A2)', 0], ['=EXACT(A1,"#N/A")', true],
    ['=COUNTIF(A1:A3,"*")', 2], ['=FIND("/",A1)', 3], ['=IF(A1="#N/A",1,2)', 1], ['=SUMIF(A1:A2,"#N/A",B1:B2)', 0], ['=ISTEXT(C1)', true], ['=ISERROR(C1)', false],
    ['=C1&"x"', '#N/Ax'], ['=ISTEXT("#N/A")', true], ['=ISERROR("#N/A")', false], ['=ISERROR(CONCAT("#N","/A"))', false], ['=XLOOKUP("#N/A",A1:A2,B1:B2)', 5],
    ['=A1<"#O"', true], ['=AND(A1)', '#VALUE!'], ['=SUMPRODUCT(--ISTEXT(A1:A2))', 2], ['=TEXT(A1,"@")', '#N/A'],
    // A criterion that names an error (also from a cell) finds that error, not the texts.
    ['=COUNTIF(D1:D3,"#N/A")', 1], ['=COUNTIF(D1:D3,"<>#N/A")', 2], ['=COUNTIF(D1:D3,"=#N/A")', 1], ['=COUNTIF(D1:D3,D1)', 1], ['=COUNTIF(D1:D3,D2)', 1],
    ['=MATCH(D2,D1:D3,0)', 2], ['=MATCH("#N/A",D1:D3,0)', 2]])
    assert.equal(value(f, cells), want, f);
  assert.equal(value('=IFERROR(A1,"e")', cells), '#N/A', 'the result is the text #N/A');
});

test('F-25: a criterion of COUNTIF and the like without * or ? is compared as it is (~ too); with them ~ takes the next character as it is', () => {
  const cells = {A1: '~x', A2: '~~x', A3: 'x', A4: 'x~', A5: '~', A6: '*', B1: 1, B2: 2, B3: 4, B4: 8, B5: 16, B6: 32};
  for (const [f, want] of [
    ['=COUNTIF(A1:A6,"~x")', 1], ['=COUNTIF(A1:A6,"~~x")', 1], ['=COUNTIF(A1:A6,"<>~x")', 5], ['=COUNTIF(A1:A6,"x~")', 1], ['=COUNTIF(A1:A6,"~")', 1],
    ['=COUNTIF(A1:A6,"~*")', 1], ['=COUNTIF(A1:A6,"~?")', 0], ['=COUNTIF(A1:A6,"*~x")', 3], ['=COUNTIF(A1:A6,"~x*")', 2], ['=COUNTIF(A1:A6,"=~x")', 1],
    ['=SUMIF(A1:A6,"~x",B1:B6)', 1], ['=COUNTIFS(A1:A6,"~x")', 1], ['=COUNTIF(A1:A6,"x~*")', 0], ['=COUNTIF(A1:A6,"<>~~x")', 5], ['=COUNTIF(A1:A6,"~~")', 0],
    ['=COUNTIF(A1:A6,"~~*")', 3], ['=SUMPRODUCT(--(COUNTIF(A1,"~x")=1))', 1],
    // MATCH, VLOOKUP and SEARCH take ~ as before, also without * or ? (measured).
    ['=MATCH("~x",A1:A6,0)', 3], ['=MATCH("~~x",A1:A6,0)', 1], ['=VLOOKUP("~x",A1:B6,2,0)', 4], ['=XLOOKUP("~x",A1:A6,B1:B6)', 1], ['=XLOOKUP("~x",A1:A6,B1:B6,,2)', 4],
    ['=SEARCH("~x","a~x")', 3], ['=SEARCH("~~","a~~b")', 2], ['=MATCH("x~",A1:A6,0)', 3]])
    assert.equal(value(f, cells), want, f);
});

test('F-26: a product, quotient or power below the smallest normal double is 0, a number written so is 0, and MOD gives 0 where its remainder rounds to the divisor', () => {
  const z1 = 2.2250738585072014e-308;
  for (const [f, want] of [
    ['=1E-307/1E+10', 0], ['=1E-307/10', 0], ['=J1/2', 0], ['=J1*0.5', 0], ['=1E-300/1E+10', 0], ['=1E-308', 0], ['=1E-308*1', 0], ['=POWER(1E-160,2)', 0], ['=2^-1023', 0],
    ['=2^-1022', z1], ['=J1', z1], ['=1E-307/1E+10>0', false], ['=1E-307/1E+10=0', true], ['=J4/2*2', 0],
    ['=MOD(-1E-20,1)', 0], ['=MOD(-1E-17,1)', 0], ['=MOD(-1E-16,1)', 0.9999999999999999], ['=MOD(-2E-16,1)', 0.9999999999999998], ['=MOD(1E-20,-1)', 0],
    ['=MOD(-1E-20,3)', 0], ['=MOD(-1E-300,1)', 0], ['=MOD(-1E-16,2)', 0], ['=MOD(-2E-16,2)', 1.9999999999999998], ['=MOD(1E-16,-1)', -0.9999999999999999],
    ['=MOD(-1E-20,1E-10)', 9.999999999e-11], ['=MOD(-0.1,1)', 0.9], ['=MOD(5,-1E-300)', '#NUM!']])
    assert.equal(value(f, {J1: z1, J4: 4e-308}), want, f);
});

test('F-27: a space between references is their intersection (#NULL! without a cell in common), and letters with digits that are no cell are a name: #NAME?', () => {
  const cells = {A1: 1, A2: 2, A3: 3, B1: 10, B2: 20, B3: 30, C1: 100, C2: 200, C3: 300, D4: 1000};
  for (const [f, want, at] of [
    ['=A1 A3', '#NULL!'], ['=A1:B2 B1:C3', 20, 'H2'], ['=SUM(A1:B2 B1:C3)', 30], ['=SUM(A1:C3 B2:D4 C1:C5)', 500], ['=A1:A3 A2:C2', 2], ['=SUM(A1:A3 C1:C3)', '#NULL!'],
    ['=ROWS(A1:C3 B2:D4)', 2], ['=COLUMNS(A1:C3 B2:D4)', 2], ['=(A1:B2) (B1:C3)', '#VALUE!', 'H15'], ['=SUM((A1:B2 B1:C3))', 30], ['=A1 A1', 1], ['=B2:B3 A3:C3', 30],
    ['=SUM(A1:A3 A2)', 2], ['=A1:B2 C3:D4', '#NULL!'], ['=ISERROR(A1 A3)', true], ['=IFERROR(A1 A3,"null")', 'null'], ['=SUM(B1:B3 A2:C2)+1', 21], ['=A1+B1 B1', 11],
    ['=A0', '#NAME?'], ['=XFE1', '#NAME?'], ['=A1048577', '#NAME?'], ['=IFERROR(A0,"n")', 'n'], ['=ISERROR(A0)', true], ['=nam', '#NAME?'], ['=_x', '#NAME?'],
    ['=A1*税率', '#NAME?'], ['=IF(TRUE,A0,1)', '#NAME?'], ['= A1 + 1', 2]])
    assert.equal(value(f, cells, at), want, f);
  // A space that is no intersection stays a space: around an operator, after a comma, before a closing parenthesis.
  for (const f of ['=SUM( A1 , B1 )', '=A1 &"x"', '=IF(A1 ,1,2)']) assert.doesNotThrow(() => F.evalFormula(f, null, true), f);
  assert.throws(() => F.evalFormula('=1 2', null, true), /#NAME\?/, 'two numbers are no references');
});

test('F-28: a reference that names its own sheet computes like any other; one to another sheet is #NAME?, and the page tells it cannot read it', () => {
  const w = make({A2: {t: 'n', v: 5}, A3: {t: 'n', v: 7}, A4: {t: 'n', v: 9}, H1: {t: 'f', f: '=Sheet1!A2'}, H2: {t: 'f', f: "='Sheet1'!A2"}, H3: {t: 'f', f: '=SUM(Sheet1!A2:A4)'},
    H4: {t: 'f', f: '=sheet1!a2*2'}, H5: {t: 'f', f: '=SUM(Sheet1!A2:Sheet1!A4)'}, H6: {t: 'f', f: '=Sheet2!A2'}, H7: {t: 'f', f: '=Sheet1!A2+Sheet2!A2'}});
  const s = w.sheets[0], at = a => { const [r, c] = C.coord(a); return C.calculate(w, s, r, c); };
  assert.deepEqual(['H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'H7'].map(at), [5, 5, 21, 10, 21, '#NAME?', '#NAME?']);
  const cautions = C.cautions(w);
  assert.deepEqual(cautions.unreadable, ['Sheet1!H6 =Sheet2!A2', 'Sheet1!H7 =Sheet1!A2+Sheet2!A2'], 'only the references to another sheet');
  assert.doesNotThrow(() => F.evalFormula("='Sheet1'!A2", null, true, {sheet: 'Sheet1'}));
  assert.throws(() => F.evalFormula('=Sheet2!A2', null, true, {sheet: 'Sheet1'}), /#NAME\?/);
});

test('F-29: a chain of formulas a thousand cells deep computes, from its far end, as Excel does', () => {
  const cells = {};
  for (let r = 1; r <= 500; r++) cells['A' + r] = {t: 'f', f: r < 500 ? `=A${r + 1}+1` : '=B1+1'};
  for (let r = 1; r <= 499; r++) cells['B' + r] = {t: 'f', f: `=B${r + 1}+1`};
  cells.B500 = {t: 'n', v: 0};
  const w = make(cells), s = w.sheets[0];
  assert.equal(C.calculate(w, s, 0, 0), 999, 'A1, measured 999 in Excel');
  assert.equal(C.calculate(w, s, 249, 0), 750, 'A250: 500 + (500 - 250)');
  const ledger = {};
  for (let r = 1; r <= 1000; r++) { ledger['B' + r] = {t: 'n', v: 1}; ledger['C' + r] = {t: 'f', f: r < 1000 ? `=C${r + 1}+B${r}` : `=B${r}`}; }
  const l = make(ledger), ls = l.sheets[0], cache = new Map();
  assert.equal(C.calculate(l, ls, 0, 2, new Set(), cache), 1000, 'a reverse ledger, newest row on top');
  assert.equal(C.calculate(l, ls, 1, 2, new Set(), cache), 999);
});

test('F-24: texts are ordered and found equal as Excel orders them (Windows\' Japanese sort, case aside), on 509 measured texts', () => {
  const {orders} = require('./fixtures/excel-text-order.json');
  for (const groups of orders) {
    const all = groups.flatMap((g, i) => g.map(s => [s, i])), wrong = [];
    for (let i = 0; i < all.length; i++) for (let j = i + 1; j < all.length; j++) {
      const [a, ra] = all[i], [b, rb] = all[j], want = Math.sign(ra - rb), got = Math.sign(F.compareText(a, b));
      if (got !== want) wrong.push(`${JSON.stringify(a)} ${JSON.stringify(b)}: ${got} (Excel ${want})`);
    }
    assert.deepEqual(wrong.slice(0, 20), [], wrong.length + ' pairs in another order than Excel');
  }
  // The comparisons of the QA report, as Excel answers them.
  for (const [f, want] of [['="ー"<"あ"', false], ['="Ⅱ"<"a"', true], ['="$"<"_"', true], ['="a b"<"a1"', true], ['="-"<" "', true], ['="ß"="ss"', true], ['="aー"="aa"', true],
    ['="ガ"="カ゛"', true], ['="Ａ"="A"', false], ['="ア"="ｱ"', false], ['="a"="A"', true], ['="ab"<"a-b"', true], ['="カア"<"カー"', true], ['="人人"<"人々"', true]])
    assert.equal(value(f), want, f);
  // COUNTIF compares a text without * or ? as = does; MATCH and VLOOKUP only without regard to case (measured).
  const cells = {J1: 'ß', J2: 'ss', J4: 'ガ'};
  for (const [f, want] of [['=COUNTIF(J1:J1,"ss")', 1], ['=COUNTIF(J4:J4,"カ゛")', 1], ['=MATCH("ss",J1:J1,0)', '#N/A'], ['=VLOOKUP("ss",J1:J1,1,0)', '#N/A'], ['=MATCH("SS",J2:J2,0)', 1],
    ['=EXACT(J1,"ss")', false], ['=J1=J2', true], ['=SEARCH("ss",J1)', '#VALUE!']])
    assert.equal(value(f, cells), want, f);
});

test('F-16: a circular reference is 0, as Excel shows it without iteration; the cells are told, and a cell that only reads one computes from its 0', () => {
  const w = make({A1: {t: 'n', v: 1}, B1: {t: 'n', v: 2}, C1: {t: 'f', f: '=C1+1'}, D1: {t: 'f', f: '=E1'}, E1: {t: 'f', f: '=D1*2'}, F1: {t: 'f', f: '=D1+5'},
    G1: {t: 'f', f: '=IF(FALSE,G1,5)'}, H1: {t: 'f', f: '=ROW(H1)+COLUMN(H1)'}, H2: {t: 'f', f: '=ROWS(H1:H5)'}});
  const s = w.sheets[0], at = a => { const [r, c] = C.coord(a); return C.calculate(w, s, r, c); };
  assert.deepEqual(['C1', 'D1', 'E1', 'F1', 'G1', 'H1', 'H2'].map(at), [0, 0, 0, 5, 5, 9, 5]);
  assert.deepEqual(C.circularCells(w, s), ['C1', 'D1', 'E1']);
  // A circle longer than the part computed at once is found too.
  const ring = {};
  for (let r = 1; r <= 450; r++) ring['A' + r] = {t: 'f', f: `=A${r % 450 + 1}+1`};
  const rw = make(ring);
  assert.equal(typeof C.calculate(rw, rw.sheets[0], 0, 0), 'number');
  assert.ok(C.circularCells(rw, rw.sheets[0]).length > 0);
});

test('F-27: a name and a parenthesis apart are the intersection of a name, which is #NAME?; a reference and a parenthesis apart are an intersection', () => {
  const cells = {A1: 1, A2: 2, A3: 3};
  for (const [f, want] of [['=sum (A1)', '#NAME?'], ['=SUM (A1:A3)', '#NAME?'], ['=A1 (A1)', 1], ['=A1:A3 (A2)', 2], ['=SUM(A1)', 1]]) assert.equal(value(f, cells), want, f);
});

// What Excel 16.0 writes back for a typed formula (Range.FormulaLocal set, then read): rounds 2 and 6 of the probes and
// the QA's entry measurements. null: Excel did not take it as a formula.
test('F-09, F-10: normalizeFormula writes a typed formula as Excel writes it back, and refuses what Excel refuses', () => {
  const sheets = ['norm', 'my data', '2026', 'A1', 'シート', 'x.y', 'Data_1', 'R2C3', 'rc', 'TRUE'];
  for (const [typed, want] of [
    ['=sum(a1:a3)', '=SUM(A1:A3)'], ['=Sum(A1:A3)', '=SUM(A1:A3)'], ['=countif(a1:a3,">1")', '=COUNTIF(A1:A3,">1")'], ['=foo(1)', '=foo(1)'], ['=a1*2', '=A1*2'],
    ['=$a$1+b$1', '=$A$1+B$1'], ['= A1 + 1', '= A1 + 1'], ['=ABS( A1 )', '=ABS( A1 )'], ['=if(a1>0,"yes","no")', '=IF(A1>0,"yes","no")'], ['=true', '=TRUE'],
    ['=tRuE', '=TRUE'], ['=true()', '=TRUE()'], ['=#n/a', '=#N/A'], ['=#div/0!', '=#DIV/0!'], ['=jis("a")', '=JIS("a")'], ['=log10(100)', '=LOG10(100)'],
    ['=ceiling.math(1)', '=CEILING.MATH(1)'], ['=percentile.inc(A1:A3,0.5)', '=PERCENTILE.INC(A1:A3,0.5)'], ['=textbefore("a","b")', '=textbefore("a","b")'],
    ['=1e3', '=1000'], ['=1E3', '=1000'], ['=.5', '=0.5'], ['=5.', '=5'], ['=1.50', '=1.5'], ['=00.5', '=0.5'], ['=1.0', '=1'], ['=.5e1', '=5'],
    ['=1E20', '=100000000000000000000'], ['=1E21', '=1E+21'], ['=1.5E20', '=150000000000000000000'], ['=1E-19', '=0.0000000000000000001'], ['=1E-20', '=1E-20'],
    ['=1.5E-19', '=1.5E-19'], ['=1.5E-18', '=0.0000000000000000015'], ['=1.23456789012345E-5', '=0.0000123456789012345'], ['=1.23456789012345E-6', '=1.23456789012345E-06'],
    ['=123456789012345678', '=123456789012345000'], ['=1.23456789012345678', '=1.23456789012345'], ['=0.30000000000000004', '=0.3'], ['=12345678901234567890123', '=1.23456789012345E+22'],
    ['=9.99999999999999E+307', '=9.99999999999999E+307'], ['=1E-307', '=1E-307'], ['=1E308', null],
    ['=1++1', '=1+1'], ['=1+ +1', '=1+ 1'], ['=+1', '=1'], ['=++1', '=+1'], ['=+-1', '=+-1'], ['=-+1', '=-1'], ['=(+1)', '=(1)'], ['=SUM(+A1)', '=SUM(+A1)'], ['=+a1', '=+A1'],
    ['=+ 1', '=+ 1'], ['=-0', '=0'], ['=- 0', '=- 0'], ['=1--0', '=1-0'], ['=--0', '=-0'], ['=-0%', '=0%'], ['=+(-0)', '=+(0)'], ['=--1', '=--1'], ['=1^+2', '=1^2'],
    ['=sum(a1:a3', '=SUM(A1:A3)'], ['=IF(A1>0,"yes"', '=IF(A1>0,"yes")'], ['=SUM(A1,', '=SUM(A1,)'], ['=ABS(-1', '=ABS(-1)'], ['=1+(2', null], ['=(1', null],
    ['=SUM(', null], ['=SUM((A1', null], ['=SUM(A1, ROUND(A1,0', null], ['=ROUND(1.5', null], ['=SUM(A1:A3))', null],
    ['=A1+', null], ['=', null], ['==1', null], ['="abc', null], ['=1,000', null], ['=A1:', null], ['=:A1', null], ['=A1=', null],
    ['=sum (a1)', '=sum (A1)'], ['=A1 (A1)', '=A1 (A1)'], ['=abs (-1)', null], ['=pi ()', null], ['=TRUE ()', null], ['=A0', '=A0'], ['=XFE1', '=XFE1'], ['=xfd1', '=XFD1'],
    ['＝ＳＵＭ（Ａ１：Ａ３）', '=SUM(A1:A3)'], ['＝Ａ１＊２', '=A1*2'], ['=Ａ１+1', '=A1+1'], ['=SUM(A1:A3)　', '=SUM(A1:A3)'], ['=A1　+1', '=A1 +1'], ['=ＴＲＵＥ', '=TRUE'],
    ['="ＡＢＣ"', '="ＡＢＣ"'], ['=＂abc＂', '="abc"'], ['=Ａ１＆＂ｘ＂', '=A1&"ｘ"'], ['=Ａ１：Ａ３　Ａ２', '=A1:A3 A2'], ['=＃Ｎ／Ａ', null], ['="a＂b"&1', null],
    ['=sum(A1:A3)  ', '=SUM(A1:A3)'], ['=a1+1\n', '=A1+1'], ['=A1 \n ', '=A1'], ['=SUM(\nA1)', '=SUM(\nA1)'], ['=A1+\n1', '=A1+\n1'], ['=  A1', '=  A1'], ['=\tA1', null],
    ['=A1+\t1', null], ['="a\tb"', '="a\tb"'],
    ["='my data'!a1", "='my data'!A1"], ["='MY DATA'!a1", "='my data'!A1"], ["='2026'!a1", "='2026'!A1"], ["='a1'!a1", "='A1'!A1"], ['=シート!a1', '=シート!A1'],
    ["='シート'!a1", '=シート!A1'], ["='x.y'!a1", '=x.y!A1'], ['=data_1!a1', '=Data_1!A1'], ['=r2c3!a1', "='R2C3'!A1"], ["='rc'!a1", "='rc'!A1"], ["='TRUE'!a1", "='TRUE'!A1"],
    ['=norm!a1', '=norm!A1'], ["='norm'!a1", '=norm!A1'], ['=NORM!A1', '=norm!A1']])
    assert.equal(C.normalizeFormula(typed, sheets), want, JSON.stringify(typed));
  assert.equal(C.normalizeFormula('=norm!a1'), '=norm!A1', 'without the sheets, a sheet stays as typed');
  assert.equal(C.normalizeFormula("='x'!a1", {sheets: [{name: 'X'}]}), '=X!A1', 'the book itself may be given');
});

// The format Excel 16.0 gave a cell of format 標準 when the formula was entered (NumberFormatLocal read back).
test('F-17: formulaFormat gives the format Excel puts on a 標準 cell when a formula is entered, or null', () => {
  const fmt = numFmt => v => ({t: 'n', v, s: {numFmt}});
  const cells = {E1: fmt('yyyy/mm/dd')(46023), E2: fmt('¥#,##0')(1000), E3: fmt('¥#,##0')(2000), E4: fmt('0%')(0.25), E5: fmt('#,##0.00')(1234.5), E6: fmt('h:mm')(0.5),
    E7: fmt('yyyy/m/d h:mm')(46023.5), E9: fmt('m"月"d"日"')(46023), E10: fmt('@')(5), E11: {t: 'n', v: 7}, E12: fmt('0.0%')(0.125), E14: fmt('yyyy/m/d')(46023),
    E16: fmt('h:mm:ss')(0.5), E17: fmt('0.00E+00')(1500), E18: fmt('# ?/?')(1.5)};
  const w = make(cells), s = w.sheets[0];
  for (const [f, want] of [
    ['=E1+1', 'yyyy/mm/dd'], ['=1+E1', 'yyyy/mm/dd'], ['=E1', 'yyyy/mm/dd'], ['=-E1', 'yyyy/mm/dd'], ['=(E1)', 'yyyy/mm/dd'], ['=E2+E1', '¥#,##0'], ['=E1+E2', 'yyyy/mm/dd'],
    ['=E1-E1', null], ['=E1+E14', null], ['=E1-E7', null], ['=MAX(E1,E1)', null], ['=SUM(E1,E1)', null], ['=E1-E1+E2', null], ['=TODAY()-E1', null], ['=DATE(2026,1,1)-E1', null],
    ['=E1+E6', 'yyyy/mm/dd'], ['=E6+E1', 'h:mm'], ['=E6-E6', 'h:mm'], ['=E2-E2', '¥#,##0'], ['=E2-E1', '¥#,##0'], ['=MAX(E1,E2)', 'yyyy/mm/dd'], ['=MIN(E2,E1)', '¥#,##0'],
    ['=E1*1', null], ['=E2/2', null], ['=E2^2', null], ['=E2%', null], ['=E2&""', null], ['=E2+E2*0', null], ['=SUM(E5)*2', null], ['=ROUND(E5*2,0)', null], ['=1=1', null],
    ['=SUM(E2:E3)', '¥#,##0'], ['=SUM(E1:E2)', 'yyyy/mm/dd'], ['=SUM(E11:E12)', null], ['=SUM(E11,E2)', '¥#,##0'], ['=SUM(1,E2)', '¥#,##0'], ['=AVERAGE(E5,E2)', '#,##0.00'],
    ['=MEDIAN(E2:E3)', '¥#,##0'], ['=ROUND(E5,0)', '#,##0.00'], ['=INT(E2)', '¥#,##0'], ['=TRUNC(E2)', '¥#,##0'], ['=MOD(E2,7)', '¥#,##0'], ['=ROUNDUP(E2,0)', '¥#,##0'],
    ['=ABS(E2)', null], ['=ABS(E2)+E3', '¥#,##0'], ['=IF(TRUE,E2,0)', null], ['=IF(1,E2)+E3', '¥#,##0'], ['=VALUE("1")+E2', '¥#,##0'], ['=SUMIF(E2:E3,">0")', null],
    ['=EDATE(E1,1)', null], ['=DATE(2026,1,2)', 'yyyy/m/d'], ['=TODAY()', 'yyyy/m/d'], ['=NOW()', 'yyyy/m/d h:mm'], ['=TIME(12,0,0)', 'h:mm AM/PM'], ['=TIME(12,0,0)+E1', 'h:mm AM/PM'],
    ['=SUM(E16)', '[h]:mm:ss'], ['=SUM(E16,E16)', '[h]:mm:ss'], ['=AVERAGE(E16)', 'h:mm:ss'], ['=E16+E16', 'h:mm:ss'], ['=SUM(E6)', 'h:mm'], ['=E10+1', '@'], ['=E2+E10', '¥#,##0'],
    ['=E12', '0.0%'], ['=E17+1', '0.00E+00'], ['=E18', '# ?/?'], ['=E9+1', 'm"月"d"日"'], ['=1000', null], ['=E11+1', null], ['=Other!E2', null], ['=Sheet1!E2', '¥#,##0'], ['=1+', null]])
    assert.equal(C.formulaFormat(w, s, f), want, f);
});

// The functions added, with values Excel 16.0 computed (round 2 of the probes; the random ones only where the value is sure).
test('LENB, SUMSQ, RAND, RANDBETWEEN, PERCENTILE, QUARTILE, DAYS360 and YEARFRAC compute as Excel', () => {
  const cells = {A1: 1, A2: 'あa', A3: 46023, A4: true, A5: 'x', A6: '=NA()', B1: 15, B2: 20, B3: 35, B4: 40, B5: 50, B6: 0.1, B7: -3.5, B8: 7, B9: 10000000000, B10: 2.25,
    C1: 0.1, C2: 0.2, C3: 0.3, C4: 0.7, E1: 1, E2: '=1/0', E3: 3, E4: 4};
  for (const [f, want] of [
    ['=LENB("a")', 1], ['=LENB("あ")', 2], ['=LENB("ｱ")', 1], ['=LENB("𩸽")', 2], ['=LENB("€")', 1], ['=LENB("①")', 2], ['=LENB("〜")', 1], ['=LENB("～")', 2], ['=LENB("−")', 1],
    ['=LENB("－")', 2], ['=LENB("ﾊﾟ")', 2], ['=LENB(123)', 3], ['=LENB(TRUE)', 4], ['=LENB(A2)', 3], ['=LENB(1/3)', 17], ['=LENB("😀")', 2], ['=LENB("髙")', 2], ['=LENB("¥")', 1],
    ['=SUMSQ(1,2,3)', 14], ['=SUMSQ(A1:A5)', 2118116530], ['=SUMSQ("2",TRUE)', 5], ['=SUMSQ(1,,2)', 5], ['=SUMSQ(A4)', 0], ['=SUMSQ("a")', '#VALUE!'], ['=SUMSQ(A6)', '#N/A'],
    ['=SUMSQ(1E+155)', '#NUM!'], ['=SUMSQ(0.1,0.2)', 0.05000000000000001],
    ['=RAND()<1', true], ['=RAND()>=0', true], ['=INT(RAND())', 0], ['=RAND()=RAND()', false], ['=RANDBETWEEN(2.5,2.6)', 3], ['=RANDBETWEEN(1.2,1.8)', 2], ['=RANDBETWEEN(3,2)', '#NUM!'],
    ['=RANDBETWEEN(-1.5,-1.2)', -1], ['=RANDBETWEEN(TRUE,1)', '#VALUE!'], ['=RANDBETWEEN("2","2")', 2], ['=RANDBETWEEN("a",1)', '#VALUE!'], ['=RANDBETWEEN(0.1,0.9)', 1],
    ['=PERCENTILE(A1:A3,0.1)', 4603.200000000004], ['=PERCENTILE.INC(A1:A3,0.9)', 41420.799999999996], ['=PERCENTILE(A1:A3,1/3)', 15341.666666666662], ['=PERCENTILE(A1:A3,TRUE)', 46023],
    ['=PERCENTILE.EXC(A1:A3,0.5)', 23012], ['=PERCENTILE.EXC(A1:A3,0.25)', '#NUM!'], ['=PERCENTILE(B1:B10,0.1)', -0.26000000000000023], ['=PERCENTILE.EXC(B1:B10,0.1)', -3.1399999999999997],
    ['=PERCENTILE.EXC(B1:B10,0.9)', 9000000005.000004], ['=PERCENTILE.EXC(B1:B10,1/11)', -3.5], ['=PERCENTILE.EXC(B1:B10,0.0909090909)', '#NUM!'], ['=PERCENTILE(C1:C4,0.75)', 0.39999999999999997],
    ['=PERCENTILE(A1:A3,1.1)', '#NUM!'], ['=PERCENTILE(A6,0.5)', '#N/A'], ['=PERCENTILE(1,0.5)', 1], ['=PERCENTILE(E1:E4,0.5)', '#DIV/0!'],
    ['=QUARTILE(B1:B10,1)', 3.4375], ['=QUARTILE.INC(B1:B10,3)', 38.75], ['=QUARTILE.EXC(B1:B10,1)', 1.7125], ['=QUARTILE.EXC(B1:B10,3)', 42.5], ['=QUARTILE(B1:B10,1.9)', 3.4375],
    ['=QUARTILE.EXC(A1:A3,1)', '#NUM!'], ['=QUARTILE.EXC(B1:B10,0)', '#NUM!'], ['=QUARTILE(A1:A3,5)', '#NUM!'], ['=QUARTILE(A1:A3,"2")', 23012], ['=QUARTILE(C1:C4,1)', 0.17500000000000002],
    ['=DAYS360(DATE(2026,1,31),DATE(2026,3,31))', 60], ['=DAYS360(DATE(2024,1,1),DATE(2024,12,31))', 360], ['=DAYS360(DATE(2024,1,1),DATE(2024,12,31),TRUE)', 359],
    ['=DAYS360(DATE(2026,2,28),DATE(2026,2,28))', -2], ['=DAYS360(DATE(2026,2,28),DATE(2026,2,28),TRUE)', 0], ['=DAYS360(DATE(2026,3,31),DATE(2026,2,28))', -32],
    ['=DAYS360(DATE(2024,2,29),DATE(2025,2,28))', 358], ['=DAYS360(DATE(2024,2,29),DATE(2025,2,28),TRUE)', 359], ['=DAYS360(DATE(1900,2,28),DATE(1900,3,1))', 3],
    ['=DAYS360(46023.5,46100.25)', 78], ['=DAYS360(TRUE,2)', 1], ['=DAYS360(-1,2)', '#NUM!'], ['=DAYS360(1,2,"x")', '#VALUE!'], ['=DAYS360(1,2,"TRUE")', 1], ['=DAYS360(A3,2)', -45359],
    ['=YEARFRAC(DATE(2026,1,1),DATE(2026,7,1))', 0.5], ['=YEARFRAC(DATE(2026,1,1),DATE(2026,7,1),1)', 0.4958904109589041], ['=YEARFRAC(DATE(2026,1,1),DATE(2026,7,1),2)', 0.5027777777777778],
    ['=YEARFRAC(DATE(2024,2,29),DATE(2025,2,28),1)', 0.9972677595628415], ['=YEARFRAC(DATE(2023,2,28),DATE(2024,2,29),1)', 1.0013679890560876],
    ['=YEARFRAC(DATE(2020,1,15),DATE(2026,6,30),1)', 6.45522096206492], ['=YEARFRAC(DATE(2000,1,1),DATE(2026,1,1),1)', 26.000709795173396],
    ['=YEARFRAC(DATE(2026,2,28),DATE(2026,3,31))', 0.08611111111111111], ['=YEARFRAC(DATE(2026,2,28),DATE(2026,3,31),4)', 0.08888888888888889],
    ['=YEARFRAC(DATE(1900,2,28),DATE(1900,3,1))', 0.002777777777777778], ['=YEARFRAC(DATE(1900,2,28),DATE(1900,3,1),1)', 0.005479452054794521],
    ['=YEARFRAC(DATE(2026,7,1),DATE(2026,1,1),3)', 0.4958904109589041], ['=YEARFRAC(46023.5,46100.25)', 0.21666666666666667], ['=YEARFRAC(1,2,5)', '#NUM!'], ['=YEARFRAC(1,2,1.9)', 0.0027397260273972603],
    ['=YEARFRAC(TRUE,2)', '#VALUE!'], ['=YEARFRAC(-1,2)', '#NUM!'], ['=YEARFRAC("2026/1/1","2026/7/1")', 0.5], ['=YEARFRAC(A3,2)', 125.99722222222222]])
    assert.equal(value(f, cells), want, f);
});

// DF-02: what Excel wrote in its clipboard HTML without x:num, read back to the values Excel held (Value2, measured).
test('DF-02: valueFromDisplay reads a number shown in a format the page does not have', () => {
  const at = (text, mso) => C.valueFromDisplay(text, C.formatFromMso(mso));
  for (const [text, mso, want] of [['¥1,200.00', '"\\0022¥\\0022\\#\\,\\#\\#0\\.00"', 1200], ['¥-3,400.00', '"\\0022¥\\0022\\#\\,\\#\\#0\\.00"', -3400],
    ['12.5%', '"0\\.0%"', 0.125], ['2026年1月15日', 'Long Date', 46037], ['350日', '"0\\0022日\\0022"', 350], ['9:30', 'Short Time', 0.3958333333333333], ['1,235', '"\\#\\,\\#\\#0"', 1235],
    ['-0.50', '"\\#\\,\\#\\#0\\.00"', -0.5], ['1.50E+20', 'Scientific', 150000000000000000000], ['########', 'General Date', null], ['第3期', '"\\0022第\\00220\\0022期\\0022"', 3],
    ['△1,000', '"\\#\\,\\#\\#0"', null], ['1/2', '"\\#\\ ?\\/?"', 0.5], ['1 1/2', '"\\#\\ ?\\/?"', 1.5], ['abc', '"0\\.00"', null], ['00123', '"\\@"', null]])
    assert.equal(at(text, mso), want, text + ' ' + mso);
});

// Every number format of the page, as desktop Excel 16.0 showed it: the page wrote the cells to an .xlsx file
// (scripts/xlsx.cjs) and to its clipboard HTML (core.js clipboard, opened as a file, so the clipboard was not used),
// and a hidden Excel opened both and showed the same texts (Range.Text), and red for the negative numbers of [赤].
test('every number format shows a number as Excel shows it in the file the page wrote and in the HTML it copies', () => {
  for (const [fmt, list] of [
    ["0", [[1234.5678,"1235"],[-1234.5678,"-1235"],[0.125,"0"]]],
    ["General", [[1234.5678,"1234.5678"],[-1234.5678,"-1234.5678"],[0.125,"0.125"]]],
    ["@", [[1234.5678,"1234.5678"],[-1234.5678,"-1234.5678"],[0.125,"0.125"]]],
    ["0.00", [[1234.5678,"1234.57"],[-1234.5678,"-1234.57"],[0.125,"0.13"]]],
    ["#,##0", [[1234.5678,"1,235"],[-1234.5678,"-1,235"],[0.125,"0"]]],
    ["#,##0.00", [[1234.5678,"1,234.57"],[-1234.5678,"-1,234.57"],[0.125,"0.13"]]],
    ["0%", [[1234.5678,"123457%"],[-1234.5678,"-123457%"],[0.125,"13%"]]],
    ["0.00%", [[1234.5678,"123456.78%"],[-1234.5678,"-123456.78%"],[0.125,"12.50%"]]],
    ["¥#,##0", [[1234.5678,"¥1,235"],[-1234.5678,"-¥1,235"],[0.125,"¥0"]]],
    ["yyyy/mm/dd", [[46027.5625,"2026/01/05"],[0.75,"1900/01/00"],[1.0416666666666667,"1900/01/01"]]],
    ["0.0%", [[1234.5678,"123456.8%"],[-1234.5678,"-123456.8%"],[0.125,"12.5%"]]],
    ["¥#,##0.00", [[1234.5678,"¥1,234.57"],[-1234.5678,"-¥1,234.57"],[0.125,"¥0.13"]]],
    ["#,##0;[赤]-#,##0", [[1234.5678,"1,235"],[-1234.5678,"-1,235"],[0.125,"0"]]],
    ["#,##0.00;[赤]-#,##0.00", [[1234.5678,"1,234.57"],[-1234.5678,"-1,234.57"],[0.125,"0.13"]]],
    ["¥#,##0;[赤]¥-#,##0", [[1234.5678,"¥1,235"],[-1234.5678,"¥-1,235"],[0.125,"¥0"]]],
    ["¥#,##0.00;[赤]¥-#,##0.00", [[1234.5678,"¥1,234.57"],[-1234.5678,"¥-1,234.57"],[0.125,"¥0.13"]]],
    ["0.00E+00", [[1234.5678,"1.23E+03"],[-1234.5678,"-1.23E+03"],[0.125,"1.25E-01"]]],
    ["# ?/?", [[1234.5678,"1234 4/7"],[-1234.5678,"-1234 4/7"],[0.125," 1/8"]]],
    ["yyyy/m/d", [[46027.5625,"2026/1/5"],[0.75,"1900/1/0"],[1.0416666666666667,"1900/1/1"]]],
    ["yyyy\"年\"m\"月\"d\"日\"", [[46027.5625,"2026年1月5日"],[0.75,"1900年1月0日"],[1.0416666666666667,"1900年1月1日"]]],
    ["m\"月\"d\"日\"", [[46027.5625,"1月5日"],[0.75,"1月0日"],[1.0416666666666667,"1月1日"]]],
    ["[$-411]ggge\"年\"m\"月\"d\"日\"", [[46027.5625,"令和8年1月5日"],[0.75,"明治33年1月0日"],[1.0416666666666667,"明治33年1月1日"]]],
    ["[$-411]ge.m.d", [[46027.5625,"R8.1.5"],[0.75,"M33.1.0"],[1.0416666666666667,"M33.1.1"]]],
    ["yyyy/m/d h:mm", [[46027.5625,"2026/1/5 13:30"],[0.75,"1900/1/0 18:00"],[1.0416666666666667,"1900/1/1 1:00"]]],
    ["h:mm", [[46027.5625,"13:30"],[0.75,"18:00"],[1.0416666666666667,"1:00"]]],
    ["h:mm:ss", [[46027.5625,"13:30:00"],[0.75,"18:00:00"],[1.0416666666666667,"1:00:00"]]],
    ["h:mm AM/PM", [[46027.5625,"1:30 PM"],[0.75,"6:00 PM"],[1.0416666666666667,"1:00 AM"]]],
    ["h:mm:ss AM/PM", [[46027.5625,"1:30:00 PM"],[0.75,"6:00:00 PM"],[1.0416666666666667,"1:00:00 AM"]]],
    ["[h]:mm:ss", [[46027.5625,"1104661:30:00"],[0.75,"18:00:00"],[1.0416666666666667,"25:00:00"]]],
  ]) for (const [v, text] of list) assert.equal(C.display(v, fmt), text, fmt + ' ' + v);
  for (const fmt of C.FORMATS) assert.equal(C.formatFromMso(C.MSO_FORMAT[fmt]), fmt, 'the clipboard spelling of ' + fmt + ' reads back');
});
