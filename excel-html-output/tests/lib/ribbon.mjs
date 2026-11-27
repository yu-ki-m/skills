// Choosing in the lists of the ribbon the way a person does, for the UI tests.
const pause = ms => new Promise(r => setTimeout(r, ms));

/**
 * Chooses the option of a ribbon list (a <select>) as a person does: a click opens the list, the arrow keys move in it
 * (from the option shown, or from where the page's hidden option of the shown value stands) and Enter chooses.
 * x is the page of tests/lib/app.mjs, id the list's id, value the option's value.
 */
export async function choose(x, id, value) {
  const at = await x.evaluate((id, value) => {
    const el = document.getElementById(id), shown = [...el.options].map((o, i) => [i, o]).filter(([, o]) => !o.hidden);
    const target = shown.find(([, o]) => o.value === value)?.[0], from = el.selectedIndex;
    if (target === undefined) return null;
    return target > from ? shown.filter(([i]) => i > from && i <= target).length : -shown.filter(([i]) => i >= target && i < from).length;
  }, id, value);
  if (at === null) throw new Error(`#${id} に ${value} がありません`);
  await x.click('#' + id);
  await pause(150);
  for (let i = 0; i < Math.abs(at); i++) { await x.press(at > 0 ? 'ArrowDown' : 'ArrowUp'); await pause(30); }
  await x.press('Enter');
  await pause(100);
  await x.frames();
}
