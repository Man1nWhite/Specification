// Модульные тесты src/placement.js вне золотого фикстура на 11 книгах:
// входная валидация, дегенеративные входы и fail-loud вместо
// cabinet: undefined для неразмещённых модулей.
const assert = require('node:assert/strict');
const test = require('node:test');
const placement = require('../src/placement.js');

test('пустой вход даёт пустой отчёт, а не падение', () => {
  const r = placement.placeControllerPair({ params: {} }, {});
  assert.equal(r.used_cabinets, 0);
  assert.equal(r.total_items, 0);
  assert.deepEqual(r.items, []);
  assert.deepEqual(r.rails, []);
});

test('null и не-объекты отклоняются понятной ошибкой', () => {
  assert.throws(() => placement.placeControllerPair(null, {}), /ioEntry должен быть объектом/);
  assert.throws(() => placement.placeControllerPair({}, null), /bomEntry должен быть объектом/);
  assert.throws(() => placement.buildModules(null, {}), /ioEntry должен быть объектом/);
  assert.throws(() => placement.buildModules({}, null), /bomEntry должен быть объектом/);
});

test('неизвестные артикулы, пропуски BOM и не-строковые params не выдумывают модули', () => {
  assert.equal(placement.placeControllerPair({ params: { C27: 'АРКС400.UNKNOWN' } }, {}).total_items, 0);
  assert.equal(placement.placeControllerPair({ params: { C27: 42 } }, { 42: 5 }).total_items, 0);
  assert.equal(placement.buildModules({ params: { C27: 'АРКС400.PS.4/24' } }, { 'АРКС400.PS.4/24': 0 }).length, 0);
});

test('один PS-модуль размещается на первом шкафу', () => {
  const r = placement.placeControllerPair(
    { params: { C27: 'АРКС400.PS.4/24' } },
    { 'АРКС400.PS.4/24': 2 },
  );
  assert.equal(r.used_cabinets, 1);
  assert.equal(r.total_items, 2);
  assert.deepEqual(r.items[0], {
    idx: 1, item: 'PS.4/24', source_row: 27, cabinet: 1, rail: 1,
    side: 'F', side_index: 1, position_mm: 0, width_mm: 45, channels: 0,
  });
  assert.equal(r.items[1].position_mm, 45);
});

test('реле без шкафов P410 не дают cabinet: undefined — ошибка', () => {
  assert.throws(
    () => placement.placeControllerPair({ params: { C34: 'АРКС400.KDI.8DC24' } }, { 'АРКС400.KDI.8DC24': 3 }),
    /Не размещено модулей/,
  );
});

test('мультиплексор без AIO-модулей падает явно', () => {
  assert.throws(
    () => placement.placeControllerPair({ params: { C47: 'АРКС400.TREI S240HC-0' } }, { 'АРКС400.TREI S240HC-0': 1 }),
    /Нет модулей AIO\.1\/AIO\.3/,
  );
});

test('buildModules: ширина из Service, запасная ширина и каналы реле', () => {
  const mods = placement.buildModules(
    { params: { C27: 'АРКС400.PS.4/24', C34: 'АРКС400.KDI.8DC24', C33: 'АРКС400.DIO.64.CLD' } },
    { 'АРКС400.PS.4/24': 1, 'АРКС400.KDI.8DC24': 1, 'АРКС400.DIO.64.CLD': 1 },
  );
  assert.deepEqual(mods.map(m => [m.row, m.len, m.ch]), [[27, 45, 0], [33, 165, 0], [34, 120, 8]]);
  assert.equal(placement.SERVICE_WIDTH['PS.4/24'], 45);
  assert.equal(placement.SERVICE_CHANNELS['KDI.8DC24'], 8);
});
