// Итоги сохранённой раскладки project/placement.json (вывод макроса). Сам движок
// проверяет scripts/place-project.js --check, но матрица листа «1» в репозиторий не
// входит, поэтому здесь фиксируем внутреннюю согласованность данных и итоги.
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const { ROOT } = require('./helpers');

const placement = JSON.parse(fs.readFileSync(path.join(ROOT, 'project', 'placement.json'), 'utf8'));
const pairs = Object.entries(placement.controller_pairs);

test('итоги раскладки: 1 539 позиций / 25 шкафов / 200 реек', () => {
  const sum = (key) => pairs.reduce((acc, [, g]) => acc + g[key], 0);
  assert.equal(placement.total_items, 1539);
  assert.equal(sum('total_items'), 1539);
  assert.equal(sum('used_cabinets'), 25);
  assert.equal(sum('rail_count'), 200);
});

test('в каждой паре позиции, рейки и шкафы сходятся между собой', () => {
  for (const [kp, g] of pairs) {
    assert.equal(g.items.length, g.total_items, `${kp}: позиций в списке столько же, сколько в итоге`);
    assert.equal(g.rails.length, g.rail_count, `${kp}: реек в списке столько же, сколько в итоге`);
    const perCabinet = Object.values(g.items_per_cabinet).reduce((acc, n) => acc + n, 0);
    assert.equal(perCabinet, g.total_items, `${kp}: сумма по шкафам равна итогу`);
    assert.equal(g.saved_D21, g.used_cabinets, `${kp}: D21 равен числу задействованных шкафов`);
    for (const it of g.items) {
      assert.ok(it.cabinet >= 1 && it.cabinet <= g.used_cabinets, `${kp}: позиция ${it.idx} в существующем шкафу`);
    }
  }
});
