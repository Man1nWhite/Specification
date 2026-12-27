// Экспортные функции `src/core.js`: сводки CSV, таблица сигналов, нормализация
// ввода раскладки и опросного листа. Ошибки здесь не видит ни один экран —
// проверяем поведение на пустых, частичных и «мусорных» данных.
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');

const core = require('../src/core.js');

const ROOT = path.resolve(__dirname, '..');

test('core.js работает как браузерный скрипт без CommonJS', () => {
  const code = fs.readFileSync(path.join(ROOT, 'src/core.js'), 'utf8');
  const sandbox = { self: {} };
  vm.runInNewContext(code, sandbox);
  assert.equal(typeof sandbox.self.SchemeCore, 'object');
  assert.equal(typeof sandbox.self.SchemeCore.buildScheme, 'function');
  assert.equal(sandbox.self.SchemeCore.FORMAT_VERSION, core.FORMAT_VERSION);
});

test('planColumnsFromSignals: цифровые интерфейсы и правила резерва', () => {
  // Profibus DP и Foundation Fieldbus идут в строки 39–40 и только при сигналах.
  const none = core.planColumnsFromSignals({ di_24: 4 });
  assert.equal(none.rows[39], 0);
  assert.equal(none.rows[40], 0);
  const bus = core.planColumnsFromSignals({ profibus: 5, foundation_fieldbus: 3 });
  assert.ok(bus.rows[39] > 0, 'Profibus DP → строка 39');
  assert.ok(bus.rows[40] > 0, 'Foundation Fieldbus → строка 40');

  // Округление «none» — резерв нулевой, значит в строках только базовые каналы.
  const plain = core.planColumnsFromSignals({ di_24: 8 }, { reserveRounding: 'none' });
  const withReserve = core.planColumnsFromSignals({ di_24: 8 }, { reservePercent: 10 });
  assert.ok(plain.rows[35] < withReserve.rows[35], 'без резерва модулей меньше');

  // Резервирование контроллеров: 'No' — один P410 вместо двух.
  const pair = core.planColumnsFromSignals({ di_24: 8 }, { ctrlPair: 'Yes' });
  const single = core.planColumnsFromSignals({ di_24: 8 }, { ctrlPair: 'No' });
  assert.equal(pair.rows[26], 2 * single.rows[26], 'D12 Yes — два P410 на пару');

  // NAMUR: 1 датчик = 2 DI + 1 барьер, правило 1di_0bar барьер не ставит.
  const namur = core.planColumnsFromSignals({ di_namur: 6 }, { namurRule: '1bar_2di' });
  assert.ok(namur.rows[54] > 0, 'NAMUR с барьером');
  const noBarrier = core.planColumnsFromSignals({ di_namur: 6 }, { namurRule: '1di_0bar' });
  assert.equal(noBarrier.rows[54], 0, '1di_0bar — барьера нет');
  const half = core.planColumnsFromSignals({ di_namur: 6 }, { namurRule: '1bar_1di' });
  assert.ok(half.rows[35] <= namur.rows[35], '1bar_1di — один вход на датчик');

  // Мусор вместо сигналов — нули, а не исключение.
  for (const bad of [null, undefined, 42, 'di_24']) {
    const plan = core.planColumnsFromSignals(bad);
    assert.equal(plan.rows[26], 0, `сигналы ${String(bad)}`);
  }
  // Псевдонимы интерфейса и отрицательные значения нормализуются.
  const aliased = core.planColumnsFromSignals({ di24: 4 });
  assert.equal(aliased.rows[35], core.planColumnsFromSignals({ di_24: 4 }).rows[35]);
  const negative = core.planColumnsFromSignals({ di_24: -5 });
  assert.equal(negative.rows[35], 0);
});

test('normalizeIo: зажимы, отброс мусора и неподвижная точка', () => {
  const empty = core.normalizeIo();
  assert.equal(empty.railLen, core.IO_DEFAULTS.railLen);
  assert.equal(empty.railsPerCab, core.IO_DEFAULTS.railsPerCab);
  assert.equal(empty.reserve, core.IO_DEFAULTS.reserve);
  assert.deepEqual(empty.rows, []);

  const io = core.normalizeIo({
    railLen: '1600',
    railsPerCab: 5, // не 3/4/6/8 — значение по умолчанию
    reserve: 5, // выше 0.9 зажимается
    ctrlPair: 'Yes',
    p410: 'abc',
    rows: [
      { row: 27, name: '  PS.4/24  ', qty: '3' },
      { row: 27, qty: 9 }, // дубль строки отброшен
      { row: 999, qty: 1 }, // строки нет в IO_ROWS
      { row: 35, name: '', qty: 2 }, // пустое имя → подпись из справочника
      null, // не объект
    ],
  });
  assert.equal(io.railLen, 1600);
  assert.equal(io.railsPerCab, core.IO_DEFAULTS.railsPerCab);
  assert.equal(io.reserve, 0.9);
  assert.equal(io.ctrlPair, 'Yes');
  assert.equal(io.p410, core.IO_DEFAULTS.p410);
  assert.deepEqual(
    io.rows.map((r) => [r.row, r.name, r.qty]),
    [
      [27, 'PS.4/24', 3],
      [35, core.IO_ROWS.find((r) => r.row === 35).name, 2],
    ],
  );
  assert.deepEqual(core.normalizeIo(io), io, 'повторная нормализация ничего не меняет');

  const negative = core.normalizeIo({ reserve: -1, p410: -3, rows: 'нет' });
  assert.equal(negative.reserve, 0);
  assert.equal(negative.p410, 0);
  assert.deepEqual(negative.rows, []);
});

test('deriveCabinetCounts: только шкафы с кодом КП и сигналами', () => {
  assert.deepEqual(Object.keys(core.deriveCabinetCounts({})), []);

  const totals = core.deriveCabinetCounts({
    cabinets: [
      { kp: 'У1', signal_totals: { di: { value: 24 }, do: 18, ai: { value: 10 }, ao: { value: 4 } } },
      { kp: 'У1', signal_totals: { di: 99 } }, // второй шкаф того же КП не пересчитывает
      { kp: '', signal_totals: { di: 5 } }, // без кода КП
      { kp: 'У2', signal_totals: 5 }, // signal_totals не объект
      { signal_totals: { di: 1 } },
    ],
  });
  assert.deepEqual(Object.keys(totals), ['У1']);
  assert.deepEqual(totals['У1'], { diN: 24, doN: 18, aiN: 10, aoN: 4 });
});

test('matchCabinetKp: код КП в id/name, спецсимволы и запасное сравнение', () => {
  assert.equal(core.matchCabinetKp({ id: 'c1', name: 'Шкаф' }, {}), null);
  // Точка в коде КП экранируется, иначе RegExp поймал бы любой символ.
  assert.equal(core.matchCabinetKp({ id: 'cab-У.1-1', name: '' }, { 'У.1': {} }), 'У.1');
  assert.equal(core.matchCabinetKp({ id: 'KP-2', name: '' }, { 'KP-2': {} }), 'KP-2');
  // Ключ не совпал как токен, но совпал по «сырому» токену без дефиса.
  assert.equal(core.matchCabinetKp({ id: 'СВП', name: '' }, { СВП: {} }), 'СВП');
  assert.equal(core.matchCabinetKp({ id: 'нет', name: 'совпадений' }, { У1: {} }), null);
});

test('buildConsolidatedSpec: агрегация строк и пустые входы', () => {
  assert.deepEqual(core.buildConsolidatedSpec(undefined), []);
  assert.deepEqual(core.buildConsolidatedSpec({ specification: { rows: 'нет' } }), []);
  assert.deepEqual(core.buildConsolidatedSpec({ specification: { rows: [null, { article: '' }] } }), []);

  const spec = core.buildConsolidatedSpec({
    specification: {
      rows: [
        { article: 'АРКС400.P410', description: 'Контроллер', unit: 'шт.', quantity: 2 },
        { article: { value: 'АРКС400.P410' }, description: { value: 'Контроллер' }, quantity: { value: '3' } },
        { article: 'ЛПА-340-100', description: 'Барьер', unit: 'шт.', quantity: 'мусор' },
        { article: 'ЛПА-340-100', description: 'Другой барьер', quantity: 4 },
      ],
    },
  });
  assert.equal(spec.length, 3);
  assert.deepEqual(spec[0], { article: 'АРКС400.P410', description: 'Контроллер', unit: 'шт.', qty: 5, price: '' });
  assert.equal(spec[1].qty, 0, 'нечисловое количество — ноль');
  assert.equal(spec[1].unit, 'шт.', 'единица по умолчанию');
  assert.equal(spec[2].description, 'Другой барьер', 'иное описание — отдельная строка');
});

test('buildProjectSummaryCsv: пустой проект и экранирование', () => {
  const bare = core.buildProjectSummaryCsv({});
  assert.ok(bare.startsWith('\uFEFF'), 'BOM для Excel');
  assert.ok(bare.includes('Номер КП (заполнить вручную);'), 'номер КП пустой');
  assert.ok(bare.includes('Цена без НДС, руб. (вручную)'));
  assert.ok(!bare.includes('\n\n'), 'нет двойных пустых строк');

  const csv = core.buildProjectSummaryCsv({
    sections: {
      meta: { customer: { value: 'ООО "Ромашка";\nвторая строка' } },
      specification: { rows: [{ article: 'X', description: 'Y', quantity: 1 }] },
    },
  });
  assert.ok(csv.includes('"ООО ""Ромашка"";'), 'кавычки и точка с запятой экранированы');
  assert.ok(csv.includes('\r\nX;Y;шт.;1;\r\n'), 'цена остаётся пустой');
});

test('buildSignalsCsv: шкафы, цифровые интерфейсы и их слияние', () => {
  const empty = core.buildSignalsCsv({});
  assert.equal(empty.trim().split('\r\n').length, 1, 'без разделов — только шапка');

  const onlyDig = core.buildSignalsCsv({
    sections: {
      digital_interfaces: {
        rows: [
          { kp: 'У2', name: 'Участок 2', ethernet: { value: 2 }, profibus: { value: 1 }, note: 'Ethernet 2' },
          { kp: 'У2', name: 'Участок 2', ethernet: { value: 9 } }, // дубль КП отброшен
        ],
      },
    },
  });
  const onlyDigRows = onlyDig.trim().split('\r\n').slice(1);
  assert.equal(onlyDigRows.length, 2, 'без шкафов каждая строка интерфейсов остаётся своей');
  assert.ok(onlyDigRows[0].startsWith('У2;Участок 2;'), 'код и имя из интерфейсов');
  assert.ok(onlyDigRows[0].includes(';2;') && onlyDigRows[0].includes('Ethernet 2'));
  // Со шкафами рядки того же КП сливаются в один — второй не дублируется.
  const merged = core.buildSignalsCsv({
    sections: {
      cabinets: [{ kp: 'У2', cabinet_no: 1, signal_totals: { di: { value: 4 } } }],
      digital_interfaces: {
        rows: [
          { kp: 'У2', name: 'Участок 2', ethernet: { value: 2 } },
          { kp: 'У2', ethernet: { value: 9 } },
        ],
      },
    },
  });
  const mergedRows = merged.trim().split('\r\n').slice(1);
  assert.equal(mergedRows.length, 1, 'шкаф и его интерфейсы — одна строка');
  assert.ok(mergedRows[0].startsWith('У2;Участок 2;'));
  assert.ok(mergedRows[0].includes(';2;'), 'взято первое значение Ethernet');

  const csv = core.buildSignalsCsv({
    sections: {
      cabinets: [
        {
          kp: { value: 'У1' },
          kp_name: '',
          cabinet_no: 1,
          signal_totals: { di: { value: 8 }, ethernet: { value: 3 } },
        },
        { id: 'без-кп', rail_count: 0 }, // без кода КП и без signal_totals
      ],
      // В строке интерфейсов Ethernet не указан — берётся счётчик шкафа.
      digital_interfaces: { rows: [{ kp: 'У1', name: 'Участок 1' }] },
    },
  });
  const rows = csv.trim().split('\r\n').slice(1);
  assert.equal(rows.length, 2);
  assert.ok(rows[0].startsWith('У1;Участок 1;'), 'имя берётся из интерфейсов, если у шкафа пусто');
  assert.ok(rows[0].endsWith(';0;'), 'нет fi/namur/примечания — нули и пустая ячейка');
  assert.ok(rows[0].includes(';3;'), 'ethernet из шкафа, если в интерфейсах ноль');
  assert.ok(rows[1].startsWith(';'), 'шкаф без КП остаётся строкой без кода');
});

test('normalizeQuestionnaire: подписи участков и дубли идентификаторов', () => {
  const q = core.normalizeQuestionnaire({
    groups: [null, { id: '', code: '', name: '' }, { id: 'q1', code: 'У1', name: 'Первый' }, { id: 'q1' }],
  });
  assert.equal(q.groups.length, 4);
  assert.deepEqual(
    q.groups.map((g) => [g.id, g.code, g.name]),
    [
      ['q1', 'U1', 'Участок 1'],
      ['q2', 'U2', 'Участок 2'],
      ['q1-3', 'У1', 'Первый'],
      ['q1-4', 'U4', 'Участок 4'],
    ],
  );
  // Новый участок добавляется к уже введённым и не несёт чужих полей.
  const next = core.newQuestionnaireGroup({ questionnaire: q });
  assert.ok(next.id.length > 0 && next.id !== q.groups[2].id, 'идентификатор новый');
  assert.equal(next.code, 'U5');
  assert.equal(next.name, 'Участок 5');
  assert.equal(next.groups, undefined);
  core.QUESTIONNAIRE_SIGNALS.forEach((k) => assert.equal(next[k], 0, `${k} = 0`));
  assert.equal(core.newQuestionnaireGroup(null).code, 'U1');
});

test('makeResolvers без шкафов и стоек возвращает null вместо ссылок', () => {
  const state = core.createDefaultState();
  state.netCabs = [];
  state.racks = [];
  state.autoCabs = state.autoCabs.slice(0, 1);
  const { effTarget, effNet, effAutoTarget } = core.makeResolvers(state);
  assert.equal(effTarget('нет-такого'), null);
  assert.equal(effNet('нет-такого'), null);
  assert.equal(effAutoTarget('нет-такого', state.autoCabs[0].id), null);
  assert.equal(effAutoTarget(state.autoCabs[0].id, state.autoCabs[0].id), null, 'сам себе не связь');
});
