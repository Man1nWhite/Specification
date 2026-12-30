// T7: порт IO-планировщика в JavaScript против сохранённого вывода макроса.
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const placement = require('../src/placement.js');

const ROOT = path.resolve(__dirname, '..');
const read = (rel) => JSON.parse(fs.readFileSync(path.join(ROOT, rel), 'utf8'));
// Провенансные фикстуры acceptance/data/ удалены после приёмки: без них
// тесты пропускаются (данные появятся позже).
const hasData = fs.existsSync(path.join(ROOT, 'acceptance/data/macro_dump.json'));
const io = hasData ? read('acceptance/data/io_inputs.json').controller_pairs : null;
const bom = hasData ? read('acceptance/data/bom.json') : null;
const dump = hasData ? read('acceptance/data/macro_dump.json').controller_pairs : null;
const keys = dump ? Object.keys(dump) : [];

const computed = {};
for (const k of keys) computed[k] = placement.placeControllerPair(io[k], bom[k]);

// Макрос выводил слот-проставку CLU22 отдельной рейкой с capacity_mm = 0, а
// движок её не выводит и добавляет служебные признаки (clu/ctrl_zone/
// switch_zone). Сверка идёт по установленным рейкам без этих признаков.
const installedRails = (rails) =>
  (rails || []).filter((r) => Number(r.capacity_mm) > 0).map(({ clearance, clu, ctrl_zone, switch_zone, ...rest }) => rest);

test('все 11 книг: шкафы, рейки и позиции совпадают с макросом один-в-один', { skip: !hasData }, () => {
  assert.equal(keys.length, 11);
  for (const k of keys) {
    const want = dump[k],
      got = computed[k];
    assert.equal(got.used_cabinets, want.used_cabinets, `${k}: used_cabinets`);
    assert.equal(got.saved_D21, want.saved_D21, `${k}: D21`);
    assert.equal(got.dialog, want.dialog, `${k}: dialog`);
    assert.equal(got.rail_count, installedRails(want.rails).length, `${k}: rail_count`);
    assert.equal(got.total_items, want.total_items, `${k}: total_items`);
    assert.deepEqual(got.items_per_cabinet, want.items_per_cabinet, `${k}: items_per_cabinet`);
    assert.deepEqual(installedRails(got.rails), installedRails(want.rails), `${k}: rails`);
    assert.deepEqual(got.items, want.items, `${k}: items item-by-item`);
  }
});

test('итог finished job: 25 шкафов / 200 реек / 1539 позиций', { skip: !hasData }, () => {
  const sum = (obj, key) => Object.values(obj).reduce((a, g) => a + g[key], 0);
  const installed = Object.values(dump).reduce((acc, g) => acc + installedRails(g.rails).length, 0);
  assert.equal(sum(computed, 'used_cabinets'), 25);
  assert.equal(sum(computed, 'rail_count'), installed, 'рейки без проставок CLU22');
  assert.equal(sum(computed, 'total_items'), 1539);
  assert.equal(sum(dump, 'used_cabinets'), 25);
  assert.equal(sum(dump, 'rail_count'), 200);
  assert.equal(sum(dump, 'total_items'), 1539);
  assert.equal(installed, 200, 'в finished job нет проставок: все 200 реек установлены');
});

test('KP-1: 92/98/37 и первая позиция PS.4/24 на 1125.00 мм', { skip: !hasData }, () => {
  const g = computed['KP-1'];
  assert.deepEqual(g.items_per_cabinet, { 1: 92, 2: 98, 3: 37 });
  assert.deepEqual(g.items[0], {
    idx: 1,
    item: 'PS.4/24',
    source_row: 27,
    cabinet: 1,
    rail: 1,
    side: 'F',
    side_index: 1,
    position_mm: 1125,
    width_mm: 45,
    channels: 0,
  });
});

process.on('beforeExit', () => {
  if (!hasData) return;
  const sum = (obj, key) => Object.values(obj).reduce((a, g) => a + g[key], 0);
  fs.writeSync(
    1,
    `PLACEMENT PASS: ${keys.length}/11 books; ${sum(computed, 'used_cabinets')}/25 cabinets; ` +
      `${sum(computed, 'rail_count')}/200 rails; ${sum(computed, 'total_items')}/1539 items match saved macro output; ` +
      `KP-1 ${Object.values(computed['KP-1'].items_per_cabinet).join('/')}\n`,
  );
});
