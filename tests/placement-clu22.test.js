// Тесты CLU22-логики src/placement.js: зазорные рейки, цепочка 2.2а,
// распределение аналоговых каналов, связки DIO-барьеров и ПроверитьКонфигурацию.
const assert = require('node:assert/strict');
const test = require('node:test');
const placement = require('../src/placement.js');

// Каталог с ширинами и аналоговыми кол-вами каналов для типовых модулей.
const cluCat = {
  'AIO.2.32/2.CLU22': { width: 170 },
  'AIO.1.16/2.CLU2': { width: 165, capAI: 16, capAO: 0 },
  'AIO.1.00/2.CLU2': { width: 165, capAI: 8, capAO: 0 },
  'TREI S240HC-0': { width: 112 },
  'ЛПА-350-110': { width: 13, channels: 1 },
  'ЛПА-151-111': { width: 23, channels: 1 },
  'KDI.8DC24': { width: 120, channels: 8 },
  'KDI.8AC220': { width: 120, channels: 8 },
};

function assertCompactClu22Layout(result) {
  assert.ok(
    result.rails.some((rail) => rail.clu),
    'CLU22-рейка сохранена',
  );
  assert.equal(
    result.rails.some((rail) => rail.clearance),
    false,
    'отдельные рейки-зазоры не выводятся',
  );
  assert.equal(result.rail_count, result.rails.length);
  const groups = new Map();
  for (const rail of result.rails) {
    const key = `${rail.cabinet}/${rail.side}`;
    if (!groups.has(key)) groups.set(key, []);
    groups.get(key).push(rail);
  }
  for (const rails of groups.values()) {
    const cluIndexes = rails.flatMap((rail, index) => (rail.clu ? [index] : []));
    const standardCount = rails.length - cluIndexes.length;
    if (standardCount < cluIndexes.length + 1) continue;
    for (const index of cluIndexes) {
      assert.ok(index > 0 && index < rails.length - 1, 'CLU22 не на краю стороны');
      assert.equal(rails[index - 1].clu, false, 'слева обычная рейка');
      assert.equal(rails[index + 1].clu, false, 'справа обычная рейка');
    }
  }
}

test('компактизация оставляет необходимый зазор в небольшом шкафу и не теряет позиции', () => {
  const rails = [
    { rail: 1, cabinet: 1, side: 'F', side_index: 1, physical_mm: 1000, capacity_mm: 1000, used_mm: 0, clearance: false, clu: false },
    { rail: 2, cabinet: 1, side: 'F', side_index: 2, physical_mm: 1000, capacity_mm: 0, used_mm: 0, clearance: false, clu: true },
    { rail: 3, cabinet: 1, side: 'F', side_index: 3, physical_mm: 1000, capacity_mm: 0, used_mm: 0, clearance: true, clu: false },
  ];
  const items = [{ idx: 1, item: 'AIO.2.32/2.CLU22', cabinet: 1, rail: 2, side: 'F', side_index: 2, position_mm: 20, width_mm: 170 }];
  const result = placement.compactClu22Layout(items, rails, 0.1);
  assert.equal(result.rails.length, 3, 'последний зазор не удалён при нехватке обычных реек');
  assert.equal(result.items.length, 1);
  assert.deepEqual(result.items[0], items[0]);
  assert.equal(result.rails[2].clearance, false, 'флаг отдельной зазорной рейки убран');
  assert.equal(result.rails[2].capacity_mm, 900, 'сохранённая рейка получает фактическую ёмкость');
});

test('requiresClearance: только имя с CLU22 (без учёта регистра)', () => {
  // ТребуетЗазора = имя содержит «CLU22» (vbTextCompare). CLU2 — не CLU22.
  assert.equal(placement.CLEARANCE_TAG, 'CLU22');
  // Прямой вызов через placeControllerPair: CLU22-модуль idx=1.
  const r = placement.placeControllerPair({ params: { C29: 'AIO.2.32/2.CLU22' } }, { 'AIO.2.32/2.CLU22': 1 }, cluCat);
  assert.equal(r.total_items, 1);
  // Сырой макро-контракт сохраняет отдельную рейку-зазор.
  const cluRail = r.rails.find((x) => x.clu);
  const clearRail = r.rails.find((x) => x.clearance);
  assert.ok(cluRail, 'CLU22-рейка помечена clu');
  assert.ok(clearRail, 'рейка-зазор помечена clearance');
  assert.notEqual(cluRail.rail, clearRail.rail, 'зазор — отдельная рейка');
  assert.equal(clearRail.capacity_mm, 0, 'рейка-зазор имеет ёмкость 0');
  const cab1 = r.rails.filter((x) => x.cabinet === 1);
  assert.equal(cab1.filter((x) => x.clu).length, cab1.filter((x) => x.clearance).length);
  const report = placement.placeControllerPairReport({ params: { C29: 'AIO.2.32/2.CLU22' } }, { 'AIO.2.32/2.CLU22': 1 }, cluCat);
  assertCompactClu22Layout(report);
  const withClu = placement.placeControllerPairReport({ params: { D18: 4, C29: 'AIO.2.32/2.CLU22' } }, { 'AIO.2.32/2.CLU22': 1 }, cluCat);
  const withoutClu = placement.placeControllerPairReport({ params: { D18: 4, C31: 'AIO.1.16/2.CLU2' } }, { 'AIO.1.16/2.CLU2': 1 }, cluCat);
  assert.equal(withClu.rail_count, withoutClu.rail_count - 1, 'лишняя рейка-зазор уменьшена');
});

test('buildModules: capAI/capAO/anDir/barType/ch для аналоговых и DIO-барьеров', () => {
  const mods = placement.buildModules(
    {
      params: {
        C31: 'AIO.1.16/2.CLU2', // AI-модуль: capAI/capAO
        C49: 'ЛПА-350-110', // TC-барьер: anDir = DIR_AI
        C52: 'ЛПА-151-111', // AI-барьер строки 52: anDir = DIR_AI_AO
        C53: 'KDI.8AC220', // DIO-барьер: barType = DI по имени
      },
    },
    { 'AIO.1.16/2.CLU2': 1, 'ЛПА-350-110': 1, 'ЛПА-151-111': 1, 'KDI.8AC220': 1 },
    cluCat,
  );
  const byRow = Object.fromEntries(mods.map((m) => [m.row, m]));
  // AI-модуль: аналоговые кол-ва каналов из каталога.
  assert.equal(byRow[31].capAI, 16);
  assert.equal(byRow[31].capAO, 0);
  assert.equal(byRow[31].anDir, 0);
  // TC-барьер (49): DIR_AI, каналы из Service.
  assert.equal(byRow[49].anDir, 1);
  assert.equal(byRow[49].ch, 1);
  // AI-барьер строки 52: DIR_AI_AO.
  assert.equal(byRow[52].anDir, 3);
  // DIO-барьер строки 53: тип DI по имени (KDI).
  assert.equal(byRow[53].barType, placement.IO_ERRORS && 1, 'DIO-барьер строки 53 → DI');
  assert.equal(byRow[53].fam, 3);
  // DIO-барьеры 54/55 — всегда DI, независимо от имени.
  const m54 = placement.buildModules(
    { params: { C54: 'ЛПА-340-100' } },
    { 'ЛПА-340-100': 1 },
    { 'ЛПА-340-100': { width: 13, channels: 1 } },
  )[0];
  assert.equal(m54.barType, 1, 'DIO-барьер строки 54 → DI');
});

test('distributeAnalogChannels: аналоговые барьеры назначаются владельцу', () => {
  // AI-модуль + AI-барьер строки 51 (DIR_AI) → владелец = AI-модуль.
  const r = placement.placeControllerPair(
    { params: { C31: 'AIO.1.16/2.CLU2', C51: 'ЛПА-151-111' } },
    { 'AIO.1.16/2.CLU2': 1, 'ЛПА-151-111': 2 },
    cluCat,
  );
  assert.equal(r.total_items, 3, 'модуль + 2 барьера');
  // Барьеры размещаются в том же шкафу, что и владелец (инвариант 62).
  const owner = r.items.find((x) => x.source_row === 31);
  const bars = r.items.filter((x) => x.source_row === 51);
  assert.ok(bars.length === 2);
  for (const b of bars) assert.equal(b.cabinet, owner.cabinet, 'барьер в шкафу владельца');
});

test('DIO-барьеры назначаются в связки реле (BuildBundles)', () => {
  // DI-реле + DIO-барьер строки 53 (KDI) → барьер в связке с реле.
  // P410 нужен, чтобы реле было размещаемым (реле без P410/DIO не размещаются).
  const r = placement.placeControllerPair(
    { params: { C34: 'KDI.8DC24', C53: 'KDI.8AC220' } },
    { 'АРКС400.P410': 1, 'KDI.8DC24': 1, 'KDI.8AC220': 1 },
    cluCat,
  );
  assert.equal(r.total_items, 2);
  // DIO-барьер размещён на рейке того же шкафа, что и реле (связка).
  const relay = r.items.find((x) => x.source_row === 34);
  const bar = r.items.find((x) => x.source_row === 53);
  assert.equal(bar.cabinet, relay.cabinet, 'барьер в связке с реле');
});

test('цепочка CLU22 (2.2а): CLU22 + мультиплексор размещаются вместе', () => {
  // CLU22-модуль (AIO.2.32/2.CLU22) + мультиплексор (строка 47). Мультиплексор
  // привязывается к AIO.1/AIO.3; здесь AIO.1.16/2.CLU2 — владелец, а CLU22
  // — отдельный модуль с зазором. Размещение не падает, зазор создан.
  const r = placement.placeControllerPair(
    { params: { C29: 'AIO.2.32/2.CLU22', C31: 'AIO.1.16/2.CLU2', C47: 'TREI S240HC-0' } },
    { 'AIO.2.32/2.CLU22': 1, 'AIO.1.16/2.CLU2': 1, 'TREI S240HC-0': 1 },
    cluCat,
  );
  assert.equal(r.total_items, 3);
  assert.ok(
    r.rails.some((x) => x.clu),
    'CLU22-рейка создана',
  );
  assert.ok(
    r.rails.some((x) => x.clearance),
    'рейка-зазор создана',
  );
  for (let c = 1; c <= r.used_cabinets; c++) {
    const rails = r.rails.filter((x) => x.cabinet === c);
    assert.equal(rails.filter((x) => x.clu).length, rails.filter((x) => x.clearance).length);
  }
});

test('checkInvariants: корректная раскладка не падает; ошибка 60 при неразмещённом', () => {
  // Прямой вызов checkInvariants через экспорт.
  assert.equal(typeof placement.checkInvariants, 'function');
  assert.equal(typeof placement.distributeAnalogChannels, 'function');
  assert.equal(typeof placement.placeClearanceChain, 'function');
  // Успешная раскладка: checkInvariants внутри placeControllerPair уже прошла.
  const r = placement.placeControllerPair({ params: { C29: 'AIO.2.32/2.CLU22' } }, { 'AIO.2.32/2.CLU22': 1 }, cluCat);
  assert.equal(r.used_cabinets, 1);
});

test('ошибки движка: коды 60-79 из IO_ERRORS', () => {
  for (const code of [60, 61, 62, 63, 64, 65, 66, 67, 68, 69, 70, 71, 72, 73, 75, 76, 77, 78, 79]) {
    assert.ok(placement.IO_ERRORS[code], `код ${code} есть в IO_ERRORS`);
  }
  assert.ok(placement.IO_ERRORS[30], 'код 30 (барьер) есть в IO_ERRORS');
});

// --- checkInvariants: прямые проверки кодов 60-79 на синтетических энджах. ---

function engWith(mods, extra = {}) {
  return {
    mods,
    railCount: extra.railCount ?? 1,
    cabCount: extra.cabCount ?? 1,
    rCab: extra.rCab ?? [0, 1],
    rCap: extra.rCap ?? [0, 1800],
    rUsed: extra.rUsed ?? [0, 0],
    rClu: extra.rClu ?? [0, false],
    rClear: extra.rClear ?? [0, false],
    bundles: extra.bundles ?? [],
    bundleCount: extra.bundleCount ?? 0,
    cabCtrl: extra.cabCtrl ?? [0, 0],
    warnings: [],
  };
}

test('checkInvariants 60: неразмещённый модуль', () => {
  const eng = engWith([{ name: 'X', idx: 1, mPlaced: false, mRail: 0, mAnalogOwner: 0, mBundle: 0, len: 10 }]);
  let code;
  try {
    placement.checkInvariants(eng);
  } catch (e) {
    code = e.code;
  }
  assert.equal(code, 60);
});

test('checkInvariants 61: модуль на несуществующей рейке', () => {
  const eng = engWith([{ name: 'X', idx: 1, mPlaced: true, mRail: 5, mAnalogOwner: 0, mBundle: 0, len: 10 }], { railCount: 1 });
  let code;
  try {
    placement.checkInvariants(eng);
  } catch (e) {
    code = e.code;
  }
  assert.equal(code, 61);
});

test('checkInvariants 62: аналоговый модуль и владелец в разных шкафах', () => {
  const mods = [
    { name: 'Owner', idx: 1, mPlaced: true, mRail: 1, mAnalogOwner: 0, mBundle: 0, len: 10 },
    { name: 'Bar', idx: 2, mPlaced: true, mRail: 2, mAnalogOwner: 1, mBundle: 0, len: 10 },
  ];
  const eng = engWith(mods, { railCount: 2, rCab: [0, 1, 2], rCap: [0, 1800, 1800], rUsed: [0, 0, 0] });
  let code;
  try {
    placement.checkInvariants(eng);
  } catch (e) {
    code = e.code;
  }
  assert.equal(code, 62);
});

test('checkInvariants 63: неразмещённая связка', () => {
  const mods = [{ name: 'X', idx: 1, mPlaced: true, mRail: 1, mAnalogOwner: 0, mBundle: 1, len: 10 }];
  const eng = engWith(mods, { bundles: [null, { head: 1, placed: false, cab: 0, kind: 'M', dioOwner: 0, ctrlCab: 0 }], bundleCount: 1 });
  let code;
  try {
    placement.checkInvariants(eng);
  } catch (e) {
    code = e.code;
  }
  assert.equal(code, 63);
});

test('checkInvariants 64: модуль связки в другом шкафу', () => {
  const mods = [{ name: 'X', idx: 1, mPlaced: true, mRail: 1, mAnalogOwner: 0, mBundle: 1, len: 10 }];
  const eng = engWith(mods, {
    bundles: [null, { head: 1, placed: true, cab: 2, kind: 'M', dioOwner: 0, ctrlCab: 0 }],
    bundleCount: 1,
    rCab: [0, 1],
  });
  let code;
  try {
    placement.checkInvariants(eng);
  } catch (e) {
    code = e.code;
  }
  assert.equal(code, 64);
});

test('checkInvariants 65: DIO и реле в разных шкафах', () => {
  const mods = [{ name: 'DIO', idx: 1, mPlaced: true, mRail: 1, mAnalogOwner: 0, mBundle: 0, len: 10 }];
  const eng = engWith(mods, {
    bundles: [null, { head: 1, placed: true, cab: 2, kind: 'M', dioOwner: 1, ctrlCab: 0 }],
    bundleCount: 1,
    rCab: [0, 1],
  });
  let code;
  try {
    placement.checkInvariants(eng);
  } catch (e) {
    code = e.code;
  }
  assert.equal(code, 65);
});

test('checkInvariants 66: реле и DIO одновременно в P410', () => {
  const mods = [{ name: 'DIO', idx: 1, mPlaced: true, mRail: 1, mAnalogOwner: 0, mBundle: 0, len: 10 }];
  const eng = engWith(mods, {
    bundles: [null, { head: 1, placed: true, cab: 1, kind: 'M', dioOwner: 1, ctrlCab: 1 }],
    bundleCount: 1,
    rCab: [0, 1],
  });
  let code;
  try {
    placement.checkInvariants(eng);
  } catch (e) {
    code = e.code;
  }
  assert.equal(code, 66);
});

test('checkInvariants 67: реле не в том шкафу P410', () => {
  const mods = [{ name: 'X', idx: 1, mPlaced: true, mRail: 1, mAnalogOwner: 0, mBundle: 1, len: 100 }];
  const eng = engWith(mods, {
    bundles: [null, { head: 1, placed: true, cab: 2, kind: 'M', dioOwner: 0, ctrlCab: 1 }],
    bundleCount: 1,
    rCab: [0, 2],
    rCap: [0, 1800],
    rUsed: [0, 100],
    cabCtrl: [0, 1, 1],
  });
  let code;
  try {
    placement.checkInvariants(eng);
  } catch (e) {
    code = e.code;
  }
  assert.equal(code, 67);
});

test('checkInvariants 68: в шкафу нет P410', () => {
  const mods = [{ name: 'X', idx: 1, mPlaced: true, mRail: 1, mAnalogOwner: 0, mBundle: 1, len: 10 }];
  const eng = engWith(mods, {
    bundles: [null, { head: 1, placed: true, cab: 1, kind: 'M', dioOwner: 0, ctrlCab: 1 }],
    bundleCount: 1,
    rCab: [0, 1],
    cabCtrl: [0, 0],
  });
  let code;
  try {
    placement.checkInvariants(eng);
  } catch (e) {
    code = e.code;
  }
  assert.equal(code, 68);
});

test('checkInvariants 76: реле не в шкафу с P410 и без DIO', () => {
  // В шкафу есть DIO-модуль, но реле не привязано к нему (ctrlCab=0, dioOwner=0).
  const mods = [
    { name: 'Relay', idx: 1, mPlaced: true, mRail: 1, mAnalogOwner: 0, mBundle: 1, len: 100, grpType: 0 },
    { name: 'DIO', idx: 2, mPlaced: true, mRail: 2, mAnalogOwner: 0, mBundle: 0, len: 100, grpType: 32 },
  ];
  const eng = engWith(mods, {
    bundles: [null, { head: 1, placed: true, cab: 1, kind: 'M', dioOwner: 0, ctrlCab: 0 }],
    bundleCount: 1,
    railCount: 2,
    rCab: [0, 1, 1],
    rCap: [0, 1800, 1800],
    rUsed: [0, 100, 100],
    cabCtrl: [0, 0],
  });
  let code;
  try {
    placement.checkInvariants(eng);
  } catch (e) {
    code = e.code;
  }
  assert.equal(code, 76);
});

test('checkInvariants 77: рейка переполнена', () => {
  const mods = [{ name: 'X', idx: 1, mPlaced: true, mRail: 1, mAnalogOwner: 0, mBundle: 0, len: 2000 }];
  const eng = engWith(mods, { rCap: [0, 1800], rUsed: [0, 2000] });
  let code;
  try {
    placement.checkInvariants(eng);
  } catch (e) {
    code = e.code;
  }
  assert.equal(code, 77);
});

test('checkInvariants 78: расхождение rUsed и суммы ширин', () => {
  const mods = [{ name: 'X', idx: 1, mPlaced: true, mRail: 1, mAnalogOwner: 0, mBundle: 0, len: 100 }];
  const eng = engWith(mods, { rUsed: [0, 50] });
  let code;
  try {
    placement.checkInvariants(eng);
  } catch (e) {
    code = e.code;
  }
  assert.equal(code, 78);
});

test('checkInvariants 79: несовпадение CLU22-рейк и рейк-зазоров', () => {
  const mods = [{ name: 'X', idx: 1, mPlaced: true, mRail: 1, mAnalogOwner: 0, mBundle: 0, len: 100 }];
  const eng = engWith(mods, { rClu: [0, true], rClear: [0, false], rUsed: [0, 100], rCap: [0, 1800] });
  let code;
  try {
    placement.checkInvariants(eng);
  } catch (e) {
    code = e.code;
  }
  assert.equal(code, 79);
});

test('checkInvariants: корректный эндж не падает', () => {
  const mods = [{ name: 'X', idx: 1, mPlaced: true, mRail: 1, mAnalogOwner: 0, mBundle: 0, len: 100, grpType: 0 }];
  const eng = engWith(mods, { rUsed: [0, 100], rClu: [0, false], rClear: [0, false] });
  assert.doesNotThrow(() => placement.checkInvariants(eng));
});

// --- distributeAnalogChannels: ранние выходы, предупреждения, перелив. ---

test('distributeAnalogChannels: без барьеров — ранний выход', () => {
  // Только AI-модуль без барьеров: bars пусто, функция возвращается.
  const r = placement.placeControllerPair({ params: { C31: 'AIO.1.16/2.CLU2' } }, { 'AIO.1.16/2.CLU2': 1 }, cluCat);
  assert.equal(r.total_items, 1);
  assert.equal(r.warnings.length, 0);
});

test('distributeAnalogChannels: предупреждение о отсутствии модулей для барьеров', () => {
  // TC-барьер (строка 49) без TC/AI модуля → bars есть, modIdx пусто → предупреждение.
  const r = placement.placeControllerPair({ params: { C49: 'ЛПА-350-110' } }, { 'ЛПА-350-110': 1 }, cluCat);
  // Барьер без владельца размещается как одиночный элемент.
  assert.equal(r.total_items, 1);
  assert.ok(
    r.warnings.some((w) => w.includes('нет модулей'), 'предупреждение о отсутствии модулей'),
    `warnings: ${JSON.stringify(r.warnings)}`,
  );
});

test('distributeAnalogChannels: перелив каналов → предупреждение', () => {
  // TC-модуль (строка 28) с capAI=16, но 2 TC-барьера (строки 49, 50) по 10
  // каналов = 20 > 16 → перелив 4.
  const bigCat = {
    'TC.8.CLU2': { width: 165, capAI: 16, capAO: 0 },
    'ЛПА-350-110': { width: 13, channels: 10 },
    'ЛПА-151-111': { width: 23, channels: 10 },
  };
  const r = placement.placeControllerPair(
    { params: { C28: 'TC.8.CLU2', C49: 'ЛПА-350-110', C50: 'ЛПА-151-111' } },
    { 'TC.8.CLU2': 1, 'ЛПА-350-110': 1, 'ЛПА-151-111': 1 },
    bigCat,
  );
  assert.ok(
    r.warnings.some((w) => w.includes('Перелив'), 'предупреждение о переливе'),
    `warnings: ${JSON.stringify(r.warnings)}`,
  );
});

test('distributeAnalogChannels: DIR_AI_AO (строка 52) — барьер привязан к AI-модулю', () => {
  // AI-барьер строки 52 (DIR_AI_AO) + AI-модуль.
  const r = placement.placeControllerPair(
    { params: { C31: 'AIO.1.16/2.CLU2', C52: 'ЛПА-151-111' } },
    { 'AIO.1.16/2.CLU2': 1, 'ЛПА-151-111': 1 },
    cluCat,
  );
  assert.equal(r.total_items, 2);
  const owner = r.items.find((x) => x.source_row === 31);
  const bar = r.items.find((x) => x.source_row === 52);
  assert.equal(bar.cabinet, owner.cabinet, 'DIR_AI_AO-барьер в шкафу владельца');
});

test('distributeAnalogChannels: countOld DIR_AI_AO учитывает уже назначенные AI-барьеры', () => {
  // AI-барьер строки 51 (DIR_AI) + AI-барьер строки 52 (DIR_AI_AO) + AI-модуль.
  // DIR_AI_AO-прогон считает старые AI-барьеры (DIR_AI) как countOld.
  const cat3 = {
    'AIO.1.16/2.CLU2': { width: 165, capAI: 16, capAO: 0 },
    'БАР.51': { width: 23, channels: 1 },
    'БАР.52': { width: 23, channels: 1 },
  };
  const r = placement.placeControllerPair(
    { params: { C31: 'AIO.1.16/2.CLU2', C51: 'БАР.51', C52: 'БАР.52' } },
    { 'AIO.1.16/2.CLU2': 1, 'БАР.51': 1, 'БАР.52': 1 },
    cat3,
  );
  assert.equal(r.total_items, 3);
  const owner = r.items.find((x) => x.source_row === 31);
  for (const row of [51, 52]) {
    const bar = r.items.find((x) => x.source_row === row);
    assert.equal(bar.cabinet, owner.cabinet, `барьер строки ${row} в шкафу владельца`);
  }
});

test('distributeAnalogChannels: сортировка барьеров по возрастанию ch', () => {
  // Два TC-барьера: строка 49 с ch=1, строка 50 с ch=3. Insertion sort
  // должен переставить (50 до 49), чтобы ch шли по возрастанию.
  const cat2 = {
    'TC.8.CLU2': { width: 165, capAI: 16, capAO: 0 },
    'БАР.1': { width: 13, channels: 1 },
    'БАР.3': { width: 13, channels: 3 },
  };
  const r = placement.placeControllerPair(
    { params: { C28: 'TC.8.CLU2', C49: 'БАР.1', C50: 'БАР.3' } },
    { 'TC.8.CLU2': 1, 'БАР.1': 1, 'БАР.3': 1 },
    cat2,
  );
  assert.equal(r.total_items, 3);
  // Оба барьера размещаются в шкафу владельца.
  const owner = r.items.find((x) => x.source_row === 28);
  for (const row of [49, 50]) {
    const bar = r.items.find((x) => x.source_row === row);
    assert.equal(bar.cabinet, owner.cabinet, `барьер строки ${row} в шкафу владельца`);
  }
});

test('placeClearanceChain: цепочка CLU22 размещается в существующем шкафу', () => {
  // PS-модуль создаёт шкаф, затем CLU22-модуль размещается в него цепочкой
  // (приоритет 1: одна рейка, минимальный остаток).
  const r = placement.placeControllerPair(
    { params: { C27: 'АРКС400.PS.4/24', C29: 'AIO.2.32/2.CLU22' } },
    { 'АРКС400.PS.4/24': 1, 'AIO.2.32/2.CLU22': 1 },
    cluCat,
  );
  assert.equal(r.total_items, 2);
  assert.equal(r.used_cabinets, 1, 'оба модуля в одном шкафу');
  const ps = r.items.find((x) => x.source_row === 27);
  const clu = r.items.find((x) => x.source_row === 29);
  assert.equal(clu.cabinet, ps.cabinet, 'CLU22 в том же шкафу, что PS');
  assert.ok(
    r.rails.some((x) => x.clu),
    'CLU22-рейка создана',
  );
  assert.ok(
    r.rails.some((x) => x.clearance),
    'рейка-зазор создана',
  );
});

// --- Дополнительное покрытие порта CLU22/зазоров: три недоступные ранее
// ветки ported-логики src/placement.js. ---

test('placeBundleInCab: связка реле размещается планировщиком в шкафу, когда ни одна рейка не вместит связку целиком', () => {
  // Реле KDO (строка 37 — не из ROWS_RELAY_220, чтобы барьеры совпали по
  // типу 220 мм) + 2 DIO-барьера строки 53 (по имени — DO). Связка
  // 120 + 150 + 150 = 420 мм не помещается целиком на рейку B18 = 200,
  // поэтому placeBundleOnFreeRail падает, и связку размещает
  // placeBundleInCab через планировщик (разбиение на отдельные рейки).
  const cat = {
    'KDO.8DC24': { width: 120, channels: 8 },
    'БАР.DO.1': { width: 150, channels: 4 },
  };
  const r = placement.placeControllerPair(
    { params: { C37: 'KDO.8DC24', C53: 'БАР.DO.1', B18: 200 } },
    { 'АРКС400.P410': 1, 'KDO.8DC24': 1, 'БАР.DO.1': 2 },
    cat,
  );
  assert.equal(r.total_items, 3, 'реле + 2 барьера');
  const relay = r.items.find((x) => x.source_row === 37);
  const bars = r.items.filter((x) => x.source_row === 53);
  assert.equal(bars.length, 2);
  for (const it of [relay, ...bars]) {
    assert.equal(it.cabinet, 1, `${it.item} в шкафу P410`);
  }
  // Ни одна рейка не вместила связку целиком — элементы на разных рейках
  // (планировщик разбил группу, как TryPlaceGroupInCab при nBlk < n).
  assert.equal(new Set([relay, ...bars].map((x) => x.rail)).size, 3, 'связка разбита на отдельные рейки');
});

test('placeBundleInCab: связка, не помещающаяся даже в шкаф P410 — исход 28', () => {
  // Связка 120 + 400 + 400 = 920 мм не вмещается ни целиком на рейку
  // (B18 = 200), ни разбитой по рейкам шкафа (4 свободные рейки × 200):
  // placeBundleOnFreeRail и placeBundleInCab возвращают false → реле
  // остаётся неразмещённым → явная ошибка исходных данных 28.
  const cat = {
    'KDO.8DC24': { width: 120, channels: 8 },
    'БАР.DO.1': { width: 400, channels: 4 },
  };
  assert.throws(
    () =>
      placement.placeControllerPair(
        { params: { C37: 'KDO.8DC24', C53: 'БАР.DO.1', B18: 200 } },
        { 'АРКС400.P410': 1, 'KDO.8DC24': 1, 'БАР.DO.1': 2 },
        cat,
      ),
    (e) => e.code === 28,
    'неразмещённая связка реле — код 28',
  );
});

test('distributeAnalogChannels: countOld по DIR_AI учитывает уже назначенные модули (не DIR_AI_AO)', () => {
  // Прогон DIR_AI (TC/AI-барьеры) по модулю, у которого уже есть
  // mAnalogOwner-связанный модуль того же fam и anDir === DIR_AI:
  // ветка countOld держится не на барьерах (DIR_AI_AO), а на привязке.
  // AI-модуль capAI=2; старый барьер уже оновлен на 1 канал → остаётся 1,
  // а новый барьер гонит 2 → переполнение (если countOld не учтён —
  // пойдёт без перелива).
  const mods = [
    {
      name: 'AIO.1.00/2.CLU2',
      idx: 1,
      mPlaced: false,
      mRail: 0,
      mAnalogOwner: 0,
      mBundle: 0,
      len: 165,
      isBar: false,
      isMux: false,
      mSep: false,
      fam: 2,
      anDir: 0,
      capAI: 2,
      capAO: 0,
      ch: 0,
    },
    {
      name: 'БАР.старый',
      idx: 2,
      mPlaced: false,
      mRail: 0,
      mAnalogOwner: 1,
      mBundle: 0,
      len: 23,
      isBar: true,
      isMux: false,
      mSep: false,
      fam: 2,
      anDir: 1,
      capAI: 0,
      capAO: 0,
      ch: 1,
    },
    {
      name: 'БАР.новый',
      idx: 3,
      mPlaced: false,
      mRail: 0,
      mAnalogOwner: 0,
      mBundle: 0,
      len: 23,
      isBar: true,
      isMux: false,
      mSep: false,
      fam: 2,
      anDir: 1,
      capAI: 0,
      capAO: 0,
      ch: 2,
    },
  ];
  const eng = engWith(mods);
  placement.distributeAnalogChannels(eng, 2, 1); // FAM_AI, DIR_AI
  assert.equal(mods[2].mAnalogOwner, 1, 'барьер назначен AI-модулю');
  assert.ok(
    eng.warnings.some((w) => w.includes('Перелив')),
    `старые каналы учтены — перелив: ${JSON.stringify(eng.warnings)}`,
  );
});

test('placeClearanceChain: приоритет 1 — цепочка целиком на одной рейке с зазором (commitPlan)', () => {
  // Шкаф P410 уже существует до этапа 2.2а (этап 1), поэтому цепочка
  // CLU22 размещается приоритетом 1: вся на одной рейке + рейка-зазор
  // (commitPlan), а не приоритетом 2 через tryPlaceGroupInCab.
  const r = placement.placeControllerPair({ params: { C29: 'AIO.2.32/2.CLU22' } }, { 'АРКС400.P410': 1, 'AIO.2.32/2.CLU22': 1 }, cluCat);
  assert.equal(r.total_items, 1);
  assert.equal(r.used_cabinets, 1, 'CLU22 в шкафу P410');
  const clu = r.items.find((x) => x.source_row === 29);
  assert.equal(clu.cabinet, 1);
  const cluRails = r.rails.filter((x) => x.clu);
  const clearRails = r.rails.filter((x) => x.clearance);
  assert.equal(cluRails.length, 1, 'одна CLU22-рейка');
  assert.equal(clearRails.length, 1, 'одна рейка-зазор');
  assert.equal(cluRails[0].cabinet, 1);
  assert.equal(clearRails[0].cabinet, 1, 'зазор в том же шкафу');
  assert.equal(clearRails[0].capacity_mm, 0, 'рейка-зазор имеет ёмкость 0');
});

// --- Покрытие оставшихся путей планировщика и пределов шкафов. ---

test('планировщик: планSearch находит укладку, когда жадная Best-fit не справляется', () => {
  // Группа 400 + 350×3 + 300×4 + 150×2 = 2950 мм на 3 рейки по 1000.
  // Жадная Best-fit Decreasing: 400→р1(600), 350→р1(250), 350→р2(650),
  // 350→р2(300), 300→р2(0), 300→р3(700), 300→р3(400), 300→р3(100),
  // 150→р1(100), 150→не ставится — планSearch перебором находит укладку,
  // включая дедупликацию равных блоков (350, 300, 150 по три/четыре).
  const cat = {
    'AIO.1.16/2.CLU2': { width: 400, capAI: 16, capAO: 0 },
    'TREI S240HC-0': { width: 350 },
    'БАР.300': { width: 300, channels: 1 },
    'БАР.150': { width: 150, channels: 1 },
  };
  const r = placement.placeControllerPair(
    { params: { C31: 'AIO.1.16/2.CLU2', C47: 'TREI S240HC-0', C51: 'БАР.300', C52: 'БАР.150', D18: 3, B18: 1000 } },
    { 'AIO.1.16/2.CLU2': 1, 'TREI S240HC-0': 3, 'БАР.300': 4, 'БАР.150': 2 },
    cat,
  );
  assert.equal(r.total_items, 10, 'модуль + 3 мультиплексора + 6 барьеров');
  assert.equal(r.used_cabinets, 1, 'всё в одном новом шкафу');
  for (const it of r.items) assert.equal(it.cabinet, 1, `${it.item} в шкафу 1`);
});

test('placeGroupInExistingOrNewCab: группа не помещается даже в пустой шкаф — исход 47', () => {
  // Группа 165 + 5 × 112 = 725 мм, шкаф даёт 3 рейки × 200 = 600:
  // ни целиком, ни разбитой не помещается → throw ioError(47).
  assert.throws(
    () =>
      placement.placeControllerPair(
        { params: { C31: 'AIO.1.16/2.CLU2', C47: 'TREI S240HC-0', D18: 3, B18: 200 } },
        { 'AIO.1.16/2.CLU2': 1, 'TREI S240HC-0': 5 },
        cluCat,
      ),
    (e) => e.code === 47,
    'группа не помещается даже в пустой шкаф — код 47',
  );
});

test('addCabinet: превышение предела шкафов (PLAN_CABINET_LIMIT) — явная ошибка', () => {
  // По 3 PS-модуля (150 мм) на шкаф: 3 рейки × 200. 3000 модулей заполнят
  // 1000 шкафов, 3001-й требует новый шкаф при cabCount = 1000 → throw.
  // Каталог по имени модуля «PS.4/24» (из статьи АРКС400.PS.4/24).
  const cat = { 'PS.4/24': { width: 150 } };
  assert.throws(
    () => placement.placeControllerPair({ params: { C27: 'АРКС400.PS.4/24', D18: 3, B18: 200 } }, { 'АРКС400.PS.4/24': 3001 }, cat),
    (e) => e.message.includes('превышен предел') && e.message.includes('1000'),
    'превышение предела шкафов',
  );
});
