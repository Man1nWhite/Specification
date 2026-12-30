// Встроенные ширины/каналы против Service!H публичной книги-примера и
// каталога finished job. Сверка с https://github.com/Man1nWhite/IO-Distribution
// (a5c0553): в макросе ширину модуля задаёт лист Service, а встроенный
// DEF_LENS_FALLBACK — только запасной вариант, когда ширины нет.
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const placement = require('../src/placement.js');

const ROOT = path.resolve(__dirname, '..');
const read = (rel) => JSON.parse(fs.readFileSync(path.join(ROOT, rel), 'utf8'));
const example = read('tests/fixtures/reference-example.json');
const project = read('project/anonymised-project.json');

const own = (obj, key) => (Object.prototype.hasOwnProperty.call(obj, key) ? obj[key] : undefined);
const short = (name) => {
  const text = String(name || '');
  const at = text.indexOf('АРКС400.');
  return (at >= 0 ? text.slice(at + 'АРКС400.'.length) : text).trim();
};

// Каталог из книги-примера — только ширины, как на листе Service.
const exampleCatalog = {
  articles: Object.entries(example.service_widths).map(([article, width]) => ({
    article,
    service: [{ width }],
  })),
};

function scenario(catalog) {
  const params = { ...example.params };
  const bom = Object.create(null);
  for (const [row, [article, qty]] of Object.entries(example.rows)) {
    params[`C${row}`] = article;
    if (!qty) continue;
    params[`D${row}`] = qty;
    bom[article] = (bom[article] || 0) + qty;
  }
  return placement.placeControllerPair({ params }, bom, catalog);
}

test('ширины Service!H книги-примера совпадают со встроенными', () => {
  const known = Object.keys(example.service_widths);
  assert.ok(known.length >= 19, `ширин в фикстуре: ${known.length}`);
  for (const [article, width] of Object.entries(example.service_widths)) {
    assert.equal(own(placement.SERVICE_WIDTH, article), width, `${article}: ширина`);
  }
});

test('встроенные ширины и каналы не расходятся с каталогом finished job', () => {
  let checked = 0;
  for (const a of project.catalog.articles) {
    const key = short(a && a.article);
    if (!key) continue;
    const knowsWidth = own(placement.SERVICE_WIDTH, key) !== undefined;
    const knowsChannels = own(placement.SERVICE_CHANNELS, key) !== undefined;
    if (!knowsWidth && !knowsChannels) continue;
    const service = Array.isArray(a.service) ? a.service : [];
    const width = service.find((s) => s && typeof s.width === 'number' && s.width > 0);
    const channels = service.find((s) => s && typeof s.channels === 'number' && s.channels > 0);
    if (width && knowsWidth) {
      assert.equal(placement.SERVICE_WIDTH[key], width.width, `${key}: ширина`);
    }
    if (channels && knowsChannels) {
      assert.equal(placement.SERVICE_CHANNELS[key], channels.channels, `${key}: каналы`);
    }
    if (width || channels) checked++;
  }
  assert.ok(checked >= 40, `сверено артикулов: ${checked}`);
});

test('демо-пример: 3 шкафа / 11 реек + проставка CLU22 / 205 позиций (D21 = 3)', () => {
  // Книга-пример считает рейку-зазор CLU22 отдельной рейкой (12 реек). Движок
  // больше не выводит проставку как рейку: слот остаётся на монтажной панели,
  // а реек в шкафу на одну меньше — поэтому здесь 11 = 12 − 1 (одна CLU22-рейка).
  for (const [label, catalog] of [
    ['встроенные ширины', new Map()],
    ['каталог книги', placement.catalogMap(exampleCatalog)],
  ]) {
    const got = scenario(catalog);
    const cluRails = got.rails.filter((r) => r.clu).length;
    assert.equal(got.used_cabinets, example.saved_D21, `${label}: D21`);
    assert.equal(got.saved_D21, example.expect.used_cabinets, `${label}: saved_D21`);
    assert.equal(cluRails, 1, `${label}: одна CLU22-рейка`);
    assert.equal(got.rail_count, example.expect.rail_count - cluRails, `${label}: реек без проставки`);
    assert.equal(got.rails.length, got.rail_count, `${label}: в списке ровно столько реек, сколько в итоге`);
    assert.equal(got.total_items, example.expect.total_items, `${label}: позиций`);
    assert.deepEqual(got.items_per_cabinet, example.expect.items_per_cabinet, `${label}: по шкафам`);
  }
});

test('демо-пример: встроенные ширины дают ту же раскладку, что Service книги', () => {
  const builtin = scenario(new Map());
  const book = scenario(placement.catalogMap(exampleCatalog));
  assert.deepEqual(builtin.items_per_cabinet, book.items_per_cabinet, 'позиции по шкафам');
  assert.deepEqual(builtin.rails, book.rails, 'рейки: занято/ёмкость');
  assert.deepEqual(builtin.items, book.items, 'позиции по рейкам');
});
