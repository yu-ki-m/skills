// scripts/read_xlsx.cjs の notes（verify_xlsx.py --source が「仕様どおりの差」とする項目）：結合セルの左上以外のセルの書式と、
// 表示形式「文字列」のセルの先頭の ' の印は、Excelの表示を変えないので、ファイルとの違いを想定外の差にしない。
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {createRequire} from 'node:module';
import {join} from 'node:path';
import {test} from 'node:test';
import {SKILL_ROOT} from './lib/workbook.mjs';

const require = createRequire(import.meta.url);
const {fromXlsx} = require(join(SKILL_ROOT, 'scripts', 'read_xlsx.cjs'));

test('結合セルの左上以外のセルの書式と、文字列の表示形式のセルの先頭の \' の印は、読み込まないことを notes に書く', () => {
  const {notes} = fromXlsx(readFileSync(join(SKILL_ROOT, 'tests', 'fixtures', 'excel-made.xlsx')), {name: 'excel-made.xlsx'});
  const cells = notes['見積'].cells, fields = a => (cells[a] || []).flatMap(n => n.fields);
  for (const a of ['B1', 'C1', 'F1']) assert.ok(['size', 'bold', 'fill', 'halign'].every(f => fields(a).includes(f)), a + ' は結合 A1:F1 の中: ' + JSON.stringify(cells[a]));
  assert.ok(!fields('B1').some(f => /^b(Top|Bottom|Left|Right)$/.test(f)), '罫線は結合セルの外枠になるので、比べる対象のまま');
  assert.equal(cells.A1?.some(n => /結合セルの左上以外/.test(n.reason)) ?? false, false, '左上のセルは対象外');
  assert.ok(fields('A4').includes('prefix'), 'A4（00123、表示形式「文字列」）の先頭の \' の印');
  assert.ok(!fields('B4').includes('prefix'), '文字列の表示形式でないセルは対象外');
});
