// 表は最初に1回作り、その後は変わった行だけを作り直す（500行×100列の表で、入力のたびに数秒かかっていたため）。
// 作り直した行の罫線の受け渡し・結合・はみ出す文字が、表全体を作り直したときと同じになることを、無作為な操作で確かめる。
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {test} from 'node:test';
import {useBrowser} from './lib/app.mjs';

const env = useBrowser();
const example = JSON.parse(readFileSync(new URL('../assets/example.json', import.meta.url), 'utf8'));

// The grid's rows as a canonical text: each element with its attributes sorted (class names and style declarations
// sorted too), so that only what is drawn counts, not the order in which attributes were set.
const gridText = x => x.evaluate(() => {
  const out = [];
  const walk = n => {
    if (n.nodeType === 3) { out.push(JSON.stringify(n.data)); return; }
    if (n.nodeType !== 1) return;
    const attrs = [...n.attributes].filter(a => !(a.name === 'class' && !a.value.trim())).map(a => a.name === 'class' ? 'class=' + a.value.trim().split(/\s+/).sort().join(' ')
      : a.name === 'style' ? 'style=' + a.value.split(';').map(v => v.trim()).filter(Boolean).sort().join(';') : a.name + '=' + a.value).sort();
    out.push('<' + n.tagName + ' ' + attrs.join(' ') + '>');
    for (const c of n.childNodes) walk(c);
    out.push('</' + n.tagName + '>');
  };
  walk(document.getElementById('grid').tBodies[0]);
  return out.join('');
});

test('値・罫線・結合・太字・塗り・削除・元に戻す・やり直しを無作為に行っても、行ごとに作り直した表は、表全体を作り直した表と同じ', {timeout: 240000}, async t => {
  const x = await env.open(t, example);
  let seed = 7;
  const rand = k => { seed = (seed * 1103515245 + 12345) % 2147483648; return seed % k; };
  const borders = await x.evaluate(() => [...document.querySelectorAll('#border option')].map(o => o.value).filter(Boolean));
  const lines = await x.evaluate(() => [...document.querySelectorAll('#border-line option')].map(o => o.value));
  for (let round = 0; round < 12; round++) {
    const done = [];
    for (let k = 0; k < 3; k++) {
      const r = rand(14), c = rand(8), op = rand(8);
      await x.click('[data-tab="home"]');
      await x.press('Control+Home');
      for (let i = 0; i < r; i++) await x.press('ArrowDown');
      for (let i = 0; i < c; i++) await x.press('ArrowRight');
      if (rand(2)) { for (let i = rand(3); i > 0; i--) await x.press('Shift+ArrowDown'); for (let i = rand(3); i > 0; i--) await x.press('Shift+ArrowRight'); }
      if (op === 0) { await x.type(String(rand(1000))); await x.press('Enter'); done.push('入力'); }
      else if (op === 1) { await x.setControl('border', borders[rand(borders.length)]); done.push('罫線'); }
      else if (op === 2) { await x.setControl('border-line', lines[rand(lines.length)]); await x.setControl('border', borders[rand(borders.length)]); done.push('線の種類と罫線'); }
      else if (op === 3) { await x.click('[data-action="merge"]'); done.push('結合'); }
      else if (op === 4) { await x.press('Control+b'); done.push('太字'); }
      else if (op === 5) { await x.click('#fill-color'); done.push('塗り'); }
      else if (op === 6) { await x.press('Delete'); done.push('削除'); }
      else { await x.press(rand(2) ? 'Control+z' : 'Control+y'); done.push('元に戻す・やり直し'); }
      // (The lists are set directly: what is tested here is how the grid is drawn, not the lists.) A merge of several values
      // asks first: answer it, as a person would.
      if ((await x.dialog())?.id === 'message-dialog') await x.answer('ok');
    }
    await x.frames();
    const patched = await gridText(x);
    await x.click('#zoom-in');
    await x.click('#zoom-out');
    assert.equal(patched, await gridText(x), `${round + 1}回目（${done.join('・')}）の後、行ごとに作り直した表が、表全体を作り直した表と違う`);
  }
});
