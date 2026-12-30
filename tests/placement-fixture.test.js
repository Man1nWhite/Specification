// T2: сохранённый вывод макроса (реальный finished job, 11 книг) как фикстура placement.
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');

const ROOT = path.resolve(__dirname, '..');
const read = (rel) => JSON.parse(fs.readFileSync(path.join(ROOT, rel), 'utf8'));
// Провенансные фикстуры acceptance/data/ удалены после приёмки: без них
// тесты пропускаются (данные появятся позже).
const hasData = fs.existsSync(path.join(ROOT, 'acceptance/data/macro_dump.json'));
const dump = hasData ? read('acceptance/data/macro_dump.json') : null;
const project = read('project/anonymised-project.json');
const groups = dump ? dump.controller_pairs : null;

test('11 книг: сохранённое D21 совпадает с used_cabinets и диалогом', { skip: !hasData }, () => {
  assert.equal(Object.keys(groups).length, 11);
  for (const [name, g] of Object.entries(groups)) {
    assert.equal(g.saved_D21, g.used_cabinets, `${name} D21`);
    assert.equal(g.dialog, `Готово!\r\nШкафов задействовано: ${g.used_cabinets}`, `${name} dialog`);
    assert.equal(g.items.length, g.total_items, `${name} total_items`);
    const counts = {};
    for (const it of g.items) counts[it.cabinet] = (counts[it.cabinet] || 0) + 1;
    assert.deepEqual(counts, g.items_per_cabinet, `${name} items_per_cabinet`);
  }
});

test('итог finished job: 25 шкафов / 200 реек / 1539 позиций', { skip: !hasData }, () => {
  const sum = (key) => Object.values(groups).reduce((a, g) => a + g[key], 0);
  assert.equal(sum('used_cabinets'), 25);
  assert.equal(sum('rail_count'), 200);
  assert.equal(sum('total_items'), 1539);
  assert.equal(project.placement.total_items, 1539);
  assert.deepEqual(project.placement.controller_pairs, groups);
});

test('KP-1: первая позиция и распределение 92/98/37', { skip: !hasData }, () => {
  const g = groups['KP-1'];
  assert.deepEqual(g.items_per_cabinet, { 1: 92, 2: 98, 3: 37 });
  assert.deepEqual(g.items[0], {
    idx: 1,
    item: 'PS.4/24',
    source_row: 27,
    cabinet: 1,
    rail: 1,
    side: 'F',
    side_index: 1,
    position_mm: 1125.0,
    width_mm: 45.0,
    channels: 0,
  });
});
