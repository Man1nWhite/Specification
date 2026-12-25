const assert = require('node:assert/strict');
const test = require('node:test');
const { core, sampleState } = require('./helpers');

test('проект сохраняется и загружается без потерь', () => {
  const state = sampleState();
  const text = core.serializeState(state);
  const data = JSON.parse(text);
  assert.equal(data.format, core.FORMAT);
  assert.equal(data.version, core.FORMAT_VERSION);
  assert.deepEqual(core.parseState(text), state);
});

test('демо-проект проходит сохранение и загрузку', () => {
  const state = core.createDefaultState();
  assert.deepEqual(core.parseState(core.serializeState(state)), state);
});

test('раскладка IO переживает сохранение, загрузку и чистку мусором', () => {
  const state = core.createDefaultState();
  state.io.railLen = 1500;
  state.io.rows = [...state.io.rows, { row: 34, name: 'KDI.8AC220', qty: 5 }];
  state.io = core.normalizeIo(state.io); // строки сортируются при сохранении
  const back = core.parseState(core.serializeState(state));
  assert.deepEqual(back.io, state.io, 'ввод IO переживает round-trip');
  // Файл без io (сохранение до появления вкладки) не получает ключа вовсе:
  // байт-в-байт round-trip полного файла (приёмка E.6), пустую форму
  // показывает интерфейс.
  const old = core.normalizeState({ format: core.FORMAT, version: 2, project: {} });
  assert.equal(old.io, undefined);
  const out = JSON.parse(core.serializeState(old));
  assert.ok(!('io' in out), 'ключи io в файле без ввода нет');
  // Грязный ввод зажимается в нормализованную форму (неподвижная точка):
  // нечисловая длина → значение по умолчанию, реек нет в наборе → default,
  // резерв ≥0.9 → 0.9, отрицательное p410 → 0, неизвестная строка отбрасывается.
  const dirty = core.normalizeIo({ railLen: 'abc', railsPerCab: 5, reserve: 5, ctrlPair: 'x', p410: -1, rows: [{ row: 999 }] });
  assert.deepEqual(dirty, { railLen: 1800, railsPerCab: 8, reserve: 0.9, ctrlPair: 'No', p410: 0, rows: [] });
  assert.deepEqual(core.normalizeIo(dirty), dirty, 'normalizeIo идемпотентен');
});

test('provenance раскладки IO сохраняется вместе со значениями', () => {
  const source = (locator) => ({ document: 'IO', locator });
  const wrapped = (value, locator) => ({ value, status: 'stated', source: source(locator) });
  const state = core.normalizeState({
    format: core.FORMAT,
    version: core.FORMAT_VERSION,
    project: {},
    io: {
      railLen: wrapped(1500, 'D18'),
      railsPerCab: wrapped(4, 'D18'),
      reserve: wrapped(0.1, 'D19'),
      ctrlPair: wrapped('Yes', 'D12'),
      p410: wrapped(2, 'D26'),
      rows: [
        {
          row: wrapped(27, 'C27'),
          name: wrapped('PS.4/24', 'C27'),
          qty: wrapped(2, 'D27'),
        },
      ],
    },
  });
  assert.equal(state.io.railLen, 1500);
  assert.equal(state.io.railsPerCab, 4);
  assert.equal(state.io.ctrlPair, 'Yes');
  assert.equal(state.io.rows[0].qty, 2);
  assert.equal(state.provenance['io.rows.0.qty'].source.locator, 'D27');

  const saved = JSON.parse(core.serializeState(state));
  assert.equal(saved.io.railLen.value, 1500);
  assert.equal(saved.io.rows[0].qty.value, 2);
  assert.equal(saved.io.rows[0].qty.source.locator, 'D27');
  const restored = core.parseState(JSON.stringify(saved));
  assert.deepEqual(restored.io, state.io);
  assert.equal(restored.provenance['io.railLen'].status, 'stated');
  assert.equal(restored.provenance['io.rows.0.qty'].source.locator, 'D27');
});

test('недостающие поля заполняются значениями по умолчанию, лишние отбрасываются', () => {
  const state = core.normalizeState({
    project: { title: 'Моя схема', unknown: 1, showNotes: 'yes' },
    racks: [{ id: 'r1', name: 'Стойка', hacked: true }],
    autoCabs: [{ name: 'ША' }],
  });
  assert.equal(state.project.title, 'Моя схема');
  assert.equal(state.project.showNotes, core.PROJECT_DEFAULTS.showNotes, 'значение неверного типа заменено');
  assert.ok(!('unknown' in state.project));
  assert.deepEqual(state.racks[0], { ...core.ITEM_DEFAULTS.racks, id: 'r1', name: 'Стойка' });
  assert.deepEqual(state.opItems, []);
  assert.deepEqual(state.netCabs, []);
  assert.ok(state.autoCabs[0].id, 'элемент без id получает новый id');
  assert.equal(state.autoCabs[0].diN, core.ITEM_DEFAULTS.autoCabs.diN);
});

test('повторяющиеся и зарезервированные id заменяются', () => {
  const state = core.normalizeState({
    racks: [{ id: 'x' }, { id: 'x' }],
    netCabs: [{ id: core.KVM_PANEL_ID }],
  });
  assert.equal(state.racks[0].id, 'x');
  assert.notEqual(state.racks[1].id, 'x');
  assert.notEqual(state.netCabs[0].id, core.KVM_PANEL_ID);
});

test('числа можно хранить строкой (значение поля ввода)', () => {
  const state = core.normalizeState({ project: { blocksPerRow: '3' }, racks: [{ servers: Infinity }] });
  assert.equal(state.project.blocksPerRow, '3', 'строка из поля ввода остаётся строкой');
  assert.equal(state.racks[0].servers, core.ITEM_DEFAULTS.racks.servers);
});

test('число блоков в ряду приводится к допустимому диапазону при загрузке', () => {
  assert.equal(core.normalizeState({ project: { blocksPerRow: 99 } }).project.blocksPerRow, core.PER_ROW_MAX);
  assert.equal(core.normalizeState({ project: { blocksPerRow: 0 } }).project.blocksPerRow, 1);
  assert.equal(core.normalizeState({ project: { blocksPerRow: 'много' } }).project.blocksPerRow, 1);
});

test('чужие и повреждённые файлы отклоняются понятной ошибкой', () => {
  assert.throws(() => core.parseState('{не json'), /повреждён/);
  assert.throws(() => core.parseState('[]'), /не содержит проект/);
  assert.throws(() => core.parseState('{"format":"other"}'), /не является проектом/);
  assert.throws(() => core.parseState(JSON.stringify({ format: core.FORMAT, version: core.FORMAT_VERSION + 1 })), /более новом формате/);
});

test('загруженный проект сразу строится', () => {
  const state = core.parseState(JSON.stringify({ format: core.FORMAT, version: 1, opItems: [{ name: 'АРМ', target: 'нет' }] }));
  const m = core.buildScheme(state);
  assert.equal(m.blocks.length, 1);
  assert.equal(m.conns.length, 0, 'без серверной связь некуда вести');
});

test('перечислимые поля принимают только известные значения, остальное — по умолчанию', () => {
  const bad = ['Wi-Fi', '', 'toString', 'constructor', '__proto__', 'DI', 'Витая пара '];
  for (const v of bad) {
    const s = core.normalizeState({
      opItems: [{ id: 'o1', type: v, link: v }],
      autoCabs: [{ id: 'a1', uplink: v }],
    });
    assert.equal(s.opItems[0].type, core.ITEM_DEFAULTS.opItems.type, `type «${v}» заменено`);
    assert.equal(s.opItems[0].link, core.ITEM_DEFAULTS.opItems.link, `link «${v}» заменено`);
    assert.equal(s.autoCabs[0].uplink, core.ITEM_DEFAULTS.autoCabs.uplink, `uplink «${v}» заменено`);
    assert.deepEqual(core.parseState(core.serializeState(s)), s, `round-trip устойчив для «${v}»`);
  }
  // Известные значения сохраняются, включая «Без связи».
  const ok = core.normalizeState({
    opItems: [
      { type: 'Принтер', link: 'Оптика' },
      { type: 'Панель управления', link: 'KVM' },
    ],
    autoCabs: [{ uplink: core.UPLINK_NONE }, { uplink: 'Оптика' }],
  });
  assert.equal(ok.opItems[0].type, 'Принтер');
  assert.equal(ok.opItems[0].link, 'Оптика');
  assert.equal(ok.opItems[1].type, 'Панель управления');
  assert.equal(ok.opItems[1].link, 'KVM');
  assert.equal(ok.autoCabs[0].uplink, core.UPLINK_NONE);
  assert.equal(ok.autoCabs[1].uplink, 'Оптика');
});

test('ключи __proto__ из файла не меняют прототипы внутреннего состояния', () => {
  const state = core.normalizeState(JSON.parse('{"project":{"__proto__":{"title":"polluted"}}}'));
  assert.equal(state.project.title, core.PROJECT_DEFAULTS.title);
  const merged = core.normalizeState(
    JSON.parse(
      '{"format":"merged-asutp-project","__proto__":{"meta":{"fileName":"evil"}},"scheme":{"format":"structural-scheme","version":2,"project":{}}}',
    ),
  );
  assert.equal(Object.getPrototypeOf(merged.sections), null);
  assert.equal(merged.sections.meta, undefined);
});

test('provenance из файла не наследует прототип и сохраняет собственные поля', () => {
  const state = core.normalizeState(
    JSON.parse(
      '{"format":"merged-asutp-project","version":1,"scheme":{"format":"structural-scheme","version":2,"project":{"title":{"value":"x","status":"stated","source":{"document":"d","locator":"l"}}},"__proto__":{"value":1,"status":"stated","source":{"document":"d","locator":"l"}}}}',
    ),
  );
  assert.equal(Object.getPrototypeOf(state.provenance), null);
  assert.equal(state.project.title, 'x');
  assert.equal(state.provenance['project.title'].status, 'stated');
  assert.equal(Object.prototype.hasOwnProperty.call(state.provenance, 'project.title'), true);
});

test('количества из чужого файла — целые неотрицательные числа', () => {
  const s = core.normalizeState({
    racks: [{ servers: -3 }, { servers: 'abc' }, { servers: '' }],
    netCabs: [{ switches: '2.7', fw: 'много' }],
    autoCabs: [{ diN: 1e9, aiN: '', ctrls: -1 }],
  });
  assert.equal(s.racks[0].servers, 0);
  assert.equal(s.racks[1].servers, core.ITEM_DEFAULTS.racks.servers);
  assert.equal(s.racks[2].servers, '', 'пустое количество оборудования остаётся пустым');
  assert.equal(s.netCabs[0].switches, 2);
  assert.equal(s.netCabs[0].fw, core.ITEM_DEFAULTS.netCabs.fw);
  assert.equal(s.autoCabs[0].diN, core.COUNT_MAX);
  assert.equal(s.autoCabs[0].aiN, '', 'пустое количество сигнала остаётся скрытым');
  assert.equal(s.autoCabs[0].ctrls, 0);
  assert.deepEqual(core.parseState(core.serializeState(s)), s, 'нормализованные значения переживают сохранение');
});

test('serializeState зажимает blocksPerRow «грязного» состояния', () => {
  // Файл и автосохранение не должны получать недопустимое значение, даже если
  // поле ввода было отредактировано в мусор (зажим на onBlur — в интерфейсе).
  const state = core.createDefaultState();
  for (const [raw, expected] of [
    ['999', '12'],
    ['0', '1'],
    ['', 1],
    ['abc', 1],
    [-3, 1],
    [4, 4],
    ['7', '7'],
  ]) {
    state.project.blocksPerRow = raw;
    const out = JSON.parse(core.serializeState(state));
    assert.equal(out.project.blocksPerRow, expected, `blocksPerRow ${JSON.stringify(raw)}`);
  }
  // Сохранение-загрузка — неподвижная точка: повторная нормализация ничего не меняет.
  state.project.blocksPerRow = '99';
  const once = core.parseState(core.serializeState(state));
  assert.deepEqual(core.parseState(core.serializeState(once)), once);
});

test('сводка суммирует количества числами, не склеивая пустые значения', () => {
  const state = core.normalizeState({
    autoCabs: [
      { id: 'a', diN: '', doN: 2, aiN: '3', aoN: '' },
      { id: 'b', diN: 4, doN: '', aiN: 5, aoN: 6 },
    ],
  });
  assert.equal(state.autoCabs[0].diN, '', 'пустое значение остаётся пустым после загрузки');
  const summary = core.mergedSummary(state);
  assert.deepEqual(
    [summary.di, summary.do, summary.ai, summary.ao],
    [4, 2, 8, 6],
    'пустое значение не даёт вклад, а числовая строка суммируется как число',
  );
});
