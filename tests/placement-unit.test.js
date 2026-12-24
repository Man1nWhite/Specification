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

test('каталог файла проекта перекрывает встроенные ширины и каналы', () => {
  const io = { params: { C27: 'PS.4/24', C34: 'KDI.8DC24' } };
  const bom = { 'PS.4/24': 1, 'KDI.8DC24': 1 };
  const cat = { 'PS.4/24': { width: 50, channels: null }, 'KDI.8DC24': { width: 130, channels: 16 } };
  const withCat = placement.buildModules(io, bom, cat);
  assert.deepEqual(withCat.map(m => [m.len, m.ch]), [[50, 0], [130, 16]]);
  const without = placement.buildModules(io, bom);
  assert.deepEqual(without.map(m => [m.len, m.ch]), [[45, 0], [120, 8]]);
  // Нет каталога — строится из раздела catalog общего файла проекта.
  const built = placement.catalogMap({ articles: [
    { article: 'АРКС400.PS.4/24', service: [{ width: null, channels: null }, { width: 47, channels: 3 }] },
    { article: 'АРКС400.KDO.8SR', service: [] },
  ] });
  assert.deepEqual(built['PS.4/24'], { width: 47, channels: 3 }, 'первая годная строка Service');
  assert.deepEqual(built['KDO.8SR'], { width: null, channels: null }, 'без строк — пусто, не падает');
  // Карта с пустым прототипом: сравниваем содержимое, а не прототип.
  assert.deepEqual({ ...placement.catalogMap(null) }, {}, 'нет раздела — пусто');
});

test('ошибки движка несут код из таблицы IO_ERRORS', () => {
  const codeOf = (fn) => {
    try { fn(); } catch (e) { return e.code; }
    throw new Error('ожидалось исключение');
  };
  assert.equal(codeOf(() => placement.placeControllerPair(
    { params: { C47: 'TREI S240HC-0' } }, { 'TREI S240HC-0': 1 },
  )), 85);
  assert.equal(codeOf(() => placement.placeControllerPair(
    { params: { C35: 'KDI.8DC24' } }, { 'KDI.8DC24': 3 },
  )), 28);
  for (const n of [85, 28, 15, 47, 46, 10, 12]) {
    assert.ok(placement.IO_ERRORS[n], `у кода ${n} есть пояснение для интерфейса`);
  }
});

test('имена артикулов не находят свойства Object.prototype', () => {
  // Карта справочника строится по именам из файла проекта и из поля ввода:
  // «__proto__»/«constructor» не должны подменять ширину модуля.
  const cat = placement.catalogMap({
    articles: [
      { article: 'АРКС400.__proto__', service: [{ width: 99, channels: 8 }] },
      { article: 'АРКС400.constructor', service: [{ width: 77 }] },
      { article: 'АРКС400.PS.4/24', service: [{ width: 45, channels: 4 }] },
    ],
  });
  assert.equal(Object.getPrototypeOf(cat), null, 'карта без прототипа');
  assert.deepEqual(cat['PS.4/24'], { width: 45, channels: 4 });
  assert.deepEqual(cat.__proto__, { width: 99, channels: 8 }, '«__proto__» — обычный ключ');
  assert.deepEqual(cat.constructor, { width: 77, channels: null });
  assert.equal(cat.toString, undefined, 'унаследованных свойств нет');
  // Строка с таким именем считается обычным модулем: ширина берётся из каталога
  // или из встроенного запаса, а не из Object.prototype (иначе len — функция).
  const bom = Object.create(null);
  bom['__proto__'] = 1;
  bom['toString'] = 1;
  const mods = placement.buildModules({ params: { C27: '__proto__', C28: 'toString' } }, bom, cat);
  assert.deepEqual(mods.map(m => [m.name, m.len, typeof m.len]),
    [['__proto__', 99, 'number'], ['toString', 164, 'number']]);
  assert.equal(placement.SERVICE_WIDTH.toString, undefined, 'встроенная таблица без прототипа');
  // Строка 27 без каталога: неизвестное имя получает запасную ширину, а не функцию.
  const io = { params: { B18: 1800, D18: 8, D19: 0.2, D12: 'No', C27: 'toString' } };
  const out = placement.placeControllerPair(io, bom, {});
  assert.equal(out.items[0].width_mm, 35, 'запасная ширина строки 27');
  assert.equal(Number.isFinite(out.rails[0].used_mm), true);
});
