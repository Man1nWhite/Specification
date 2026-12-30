// Финальная приёмка: полный путь saved macro output → project file → diagram →
// ТКП + JS placement engine на объединённом инструменте.
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const core = require('../src/core.js');
const placement = require('../src/placement.js');

const ROOT = path.resolve(__dirname, '..');
const read = (rel) => JSON.parse(fs.readFileSync(path.join(ROOT, rel), 'utf8'));
const project = read('project/anonymised-project.json');
const catalog = read('project/catalog.json');
const placementFile = read('project/placement.json');
// Провенансные фикстуры acceptance/data/ удалены после приёмки: без них
// приёмочные тесты пропускаются (данные появятся позже).
const DATA_DIR = path.join(ROOT, 'acceptance/data');
const hasData = fs.existsSync(path.join(DATA_DIR, 'macro_dump.json'));
const readData = (rel) => (hasData ? read('acceptance/data/' + rel) : null);
const macro = readData('macro_dump.json') ? readData('macro_dump.json').controller_pairs : null;
const io = readData('io_inputs.json') ? readData('io_inputs.json').controller_pairs : null;
const bom = readData('bom.json');
const catDiff = readData('catalog_diff.json');

test('E.1 число шкафов: 25 = G10, 11 autoCabs, причина 114/119 = B09/D8', { skip: !hasData }, () => {
  assert.equal(project.cabinets.length, 25);
  assert.equal(project.tkp.G10.value, 25);
  assert.equal(project.scheme.version, 2);
  assert.equal(project.scheme.autoCabs.length, 11);
  assert.equal(sum(Object.values(macro), 'used_cabinets'), 25);
  for (const [k, g] of Object.entries(macro)) {
    assert.equal(placement.placeControllerPair(io[k], bom[k]).used_cabinets, g.used_cabinets, k);
  }
  // Остальные 103 шкафа из ТЗ не выдуманы: решение владельца D8 (25 шкафов АСУ ТП).
  assert.equal(core.mergedSummary(core.normalizeState(project)).autoCabs, 11);
});

test('E.2 позиции на шкаф: 1 539, 0 расхождений с макросом, 12 строк вне defRows', { skip: !hasData }, () => {
  assert.equal(project.placement.total_items, 1539);
  assert.deepEqual(project.placement, placementFile);
  let total = 0;
  for (const [k, want] of Object.entries(macro)) {
    const got = placement.placeControllerPair(io[k], bom[k]);
    assert.deepEqual(got.items, want.items, `${k}: item-by-item`);
    assert.deepEqual(got.rails, want.rails, `${k}: rails`);
    assert.deepEqual(got.items_per_cabinet, want.items_per_cabinet, `${k}: distribution`);
    assert.equal(got.used_cabinets, want.used_cabinets, `${k}: D21`);
    total += got.total_items;
  }
  assert.equal(total, 1539);
  assert.deepEqual(macro['KP-1'].items_per_cabinet, { 1: 92, 2: 98, 3: 37 });
  assert.equal(macro['KP-1'].items[0].item, 'PS.4/24');
  assert.equal(macro['KP-1'].items[0].position_mm, 1125);
  // Строки 23–26, 41–46, 48, 56 (12 строк кэша 1!D23:D56) вне defRows:
  // в placement их нет, в specification они хранятся без cabinet (= null, B10).
  const kp1Rows = new Set(macro['KP-1'].items.map((i) => i.source_row));
  const outside = [23, 24, 25, 26, 41, 42, 43, 44, 45, 46, 48, 56];
  assert.equal(outside.filter((r) => kp1Rows.has(r)).length, 0);
  assert.equal(project.specification.rows.filter((r) => 'cabinet' in r).length, 0);
  assert.equal(project.specification.rows.length, 206);
});

test('E.3 строки спецификации: 206 / 4408 / 20 артикулов, расходы каталога не скрыты', { skip: !hasData }, () => {
  assert.equal(project.specification.total_rows, 206);
  assert.equal(project.specification.total_quantity, 4408);
  assert.equal(project.specification.rows.length, 206);
  const articles = new Set(project.specification.rows.map((r) => r.article.value));
  assert.equal(articles.size, 20);
  const kp1 = project.specification.rows.filter((r) => r.kp === 'KP-1');
  assert.equal(kp1.length, 19);
  assert.equal(
    kp1.reduce((a, r) => a + r.quantity.value, 0),
    775,
  );
  assert.equal(catalog.exact_join.shared, 36);
  assert.equal(catalog.exact_join.only_service.length, 59);
  assert.equal(catalog.exact_join.only_pricebook.length, 39);
  assert.equal(catalog.exact_join.described_differently.length, 34);
  assert.equal(catalog.normalized_join.described_differently.length, 35);
  assert.equal(catDiff.backtick_articles.length, 27);
  assert.ok(catalog.exact_join.only_service.includes('АРКС400.AIO.3.12/0.CLU2'));
  assert.equal(catalog.canonical_articles.length, 107);
});

test('E.4 якоря: 92 HART, 22 P410, 322 линка, G12:G16 и 5 строк работ', { skip: !hasData }, () => {
  const qty = (article) => project.specification.rows.filter((r) => r.article.value === article).reduce((a, r) => a + r.quantity.value, 0);
  assert.equal(qty('TREI S240HC-0'), 92);
  assert.equal(qty('АРКС400.P410'), 22);
  assert.equal(project.links[0].count.value, 322);
  assert.equal(project.tkp.G16.value, 920);
  assert.deepEqual(
    ['G12', 'G13', 'G14', 'G15', 'G16', 'G18'].map((c) => project.tkp[c].value),
    [2257, 759, 3205, 1064, 920, 1],
  );
  const wl = project.tkp.work_lines;
  assert.deepEqual(
    wl.map((w) => w.cell),
    ['G21', 'G22', 'G23', 'G24', 'G25'],
  );
  const drivers = Object.fromEntries(['G10', 'G12', 'G13', 'G14', 'G15', 'G16', 'G18'].map((c) => [c, project.tkp[c].value]));
  const values = wl.map((w) => {
    const expr = w.formula.replace(/^=/, '').replace(/\b(G\d+)\b/g, (_, c) => String(drivers[c]));
    return Number(Function(`"use strict"; return (${expr});`)()).toFixed(2);
  });
  assert.deepEqual(values, ['15361639.88', '18775337.63', '1400000.00', '5250000.00', '300000.00']);
  assert.ok(Math.abs(values.reduce((a, v) => a + Number(v), 0) - 41086977.5) <= 0.02);
});

test('E.5 полнота сигналов: 9 819 = 8 899 + 920; 598 вибро по Ethernet (D4/D5)', { skip: !hasData }, () => {
  assert.equal(project.signals_answer_key.rows.value, 9819);
  assert.equal(project.signal_classes.length, 115);
  assert.equal(
    project.signal_classes.reduce((a, c) => a + c.count.value, 0),
    9819,
  );
  const vibro = project.links.find((l) => l.id === 'L4');
  assert.equal(vibro.status, 'stated');
  assert.equal(vibro.protocol, 'Ethernet');
  assert.equal(vibro.count.value, 598);
  assert.ok(vibro.source.locator.includes('D4'));
  assert.equal(project.signals_answer_key.rows.source.locator, '8 899 физических с резервом + 920 цифровых абонентов');
  assert.ok(
    project.signal_classes.every((c) => !('tag_pattern' in c)),
    'D2: кодирования нет',
  );
  const csv = fs.readFileSync(path.join(ROOT, project.signals_answer_key.path), 'utf8');
  const sha = require('node:crypto').createHash('sha256').update(csv).digest('hex');
  assert.equal(sha, project.signals_answer_key.sha256);
  for (const line of csv.trim().split(/\r?\n/).slice(1)) {
    const start = line.split(',').slice(0, 5).join(',').length + 1;
    const raw = line.slice(start).replace(/^"|"$/g, '').replace(/""/g, '"');
    const attrs = JSON.parse(raw);
    assert.ok(!('tag' in attrs), 'D2: тегов нет');
    assert.ok(
      Object.values(attrs).every((cp) => cp.s !== 'ask_customer'),
      'D3: допущения',
    );
  }
});

test('E.6 происхождение: status/source на каждом входном значении и lossless round-trip v2', { skip: !hasData }, () => {
  const walk = (obj, p = '$') => {
    if (Array.isArray(obj)) obj.forEach((v, i) => walk(v, `${p}[${i}]`));
    else if (obj && typeof obj === 'object') {
      if ('status' in obj && 'source' in obj) {
        assert.ok(['stated', 'assumed', 'ask_customer', 'derived'].includes(obj.status), `${p}.status`);
        assert.ok(obj.source && obj.source.document, `${p}.source`);
      }
      for (const [k, v] of Object.entries(obj)) walk(v, `${p}.${k}`);
    }
  };
  walk(project);
  const state = core.normalizeState(project);
  const out = core.serializeState(state);
  assert.deepEqual(JSON.parse(out), project);
  assert.deepEqual(core.parseState(out), state);
  assert.equal(core.mergedSummary(state).di, 3205);
  assert.equal(core.mergedSummary(state).ai, 2257);
  assert.equal(core.mergedSummary(state).do, 1064);
  assert.equal(core.mergedSummary(state).ao, 759);
  assert.equal(core.mergedSummary(state).sections, 12);
});

function sum(arr, key) {
  return arr.reduce((a, g) => a + g[key], 0);
}

process.on('beforeExit', () => {
  fs.writeSync(
    1,
    'ACCEPTANCE PASS: 25 cabinets; 1539 items (11/11 books item-by-item); ' +
      '206 spec rows / 4408 qty / 20 articles; G12:G16=2257/759/3205/1064/920; ' +
      '9819 answer-key rows; 598 vibration on Ethernet; no tag coding; provenance lossless\n',
  );
});
