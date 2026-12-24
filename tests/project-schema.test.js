// Контракт общего файла проекта: любое сохранение из интерфейса обязано
// соответствовать schema/project.schema.json. Проверка идёт тем же чекером, что
// и roadmap/tools/verify_roadmap.py (`check_schema`), — второго валидатора нет,
// поэтому схемные ключи не могут разойтись между Node- и Python-проверками.
//
// Раньше это не проверялось нигде: файл после ввода в «Раскладке IO» содержал
// лишний scheme.io, а строка, добавленная в интерфейсе, — «голые» значения без
// source/status. Оба случая ловит этот тест.
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const test = require('node:test');
const { execFileSync } = require('node:child_process');
const { ROOT, core, read } = require('./helpers');

const FIXTURE = 'project/anonymised-project.json';

// Проба: читает манифест [{file, expect}] и сверяет каждый файл со схемой.
// Пишет результат построчно, чтобы Node-тест мог назвать виновный случай.
const PROBE = `
import importlib.util, json, sys
spec = importlib.util.spec_from_file_location('vr', 'roadmap/tools/verify_roadmap.py')
m = importlib.util.module_from_spec(spec); spec.loader.exec_module(m)
schema = json.load(open('schema/project.schema.json', encoding='utf-8'))
for case in json.load(open(sys.argv[1], encoding='utf-8')):
    try:
        m.check_schema(json.load(open(case['file'], encoding='utf-8')), schema, schema)
        got, detail = 'valid', ''
    except AssertionError as exc:
        got, detail = 'invalid', str(exc)
    print(json.dumps({'name': case['name'], 'expect': case['expect'], 'got': got, 'detail': detail}))
`;

function validate(cases) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'scheme-schema-'));
  try {
    const manifest = cases.map(c => ({ ...c, file: path.join(dir, c.name + '.json') }));
    manifest.forEach(c => fs.writeFileSync(c.file, c.text));
    const manifestPath = path.join(dir, 'cases.json');
    fs.writeFileSync(manifestPath, JSON.stringify(manifest.map(c => ({
      name: c.name, file: c.file, expect: c.expect,
    }))));
    const out = execFileSync('python3', ['-c', PROBE, manifestPath], { cwd: ROOT, encoding: 'utf8' });
    return out.trim().split('\n').map(line => JSON.parse(line));
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
}

// Состояния, в которых пользователь сохраняет файл: без правок, после ввода в
// «Раскладке IO», после добавления строк в каждой вкладке, после правки полей.
const scenarios = () => {
  const base = () => core.parseState(read(FIXTURE));
  const list = { name: 'fixture', expect: 'valid', text: read(FIXTURE) };

  const io = base();
  io.io = { ...core.createEmptyIo(), railLen: 2000, p410: 2, rows: [{ row: 27, name: 'PS.4/24', qty: 3 }] };
  const withIo = { name: 'io', expect: 'valid', text: core.serializeState(io) };

  const op = base();
  op.opItems = [...op.opItems, core.newOpItem(op)];
  const addedOp = { name: 'added-op', expect: 'valid', text: core.serializeState(op) };

  const cab = base();
  cab.autoCabs = [...cab.autoCabs, core.newAutoCab(cab)];
  const addedCab = { name: 'added-cab', expect: 'valid', text: core.serializeState(cab) };

  const edited = base();
  edited.project = { ...edited.project, title: 'Схема котельной' };
  edited.autoCabs = edited.autoCabs.map((c, i) => (i === 0 ? { ...c, diN: 999 } : c));
  const fieldEdit = { name: 'field-edit', expect: 'valid', text: core.serializeState(edited) };

  const deleted = base();
  deleted.racks = deleted.racks.slice(1);
  const removed = { name: 'removed-row', expect: 'valid', text: core.serializeState(deleted) };

  // Отрицательные случаи: без них «valid» ничего не доказывает — чекер обязан
  // отвергать и лишний ключ, и недопустимое значение в самом io.
  const badIo = JSON.parse(withIo.text);
  badIo.scheme.io.railsPerCab = 5;
  const invalidIo = { name: 'bad-io', expect: 'invalid', text: JSON.stringify(badIo) };

  const bareItem = JSON.parse(addedOp.text);
  bareItem.scheme.autoCabs.push({ id: 'x', name: 'b' });
  const invalidItem = { name: 'bare-item', expect: 'invalid', text: JSON.stringify(bareItem) };

  const extraSection = JSON.parse(list.text);
  extraSection.scheme.unexpected = { value: 1 };
  const invalidExtra = { name: 'extra-key', expect: 'invalid', text: JSON.stringify(extraSection) };

  return [list, withIo, addedOp, addedCab, fieldEdit, removed, invalidIo, invalidItem, invalidExtra];
};

test('сохранение из интерфейса соответствует schema/project.schema.json', () => {
  const results = validate(scenarios());
  assert.equal(results.length, 9);
  const bad = results.filter(r => r.got !== r.expect);
  assert.deepEqual(bad, [], 'все случаи должны совпасть с ожиданием');
  // Явные имена: падение не должно зависеть от порядка строк в отчёте пробы.
  const byName = Object.fromEntries(results.map(r => [r.name, r.got]));
  assert.equal(byName.fixture, 'valid');
  assert.equal(byName.io, 'valid');
  assert.equal(byName['added-op'], 'valid');
  assert.equal(byName['added-cab'], 'valid');
  assert.equal(byName['field-edit'], 'valid');
  assert.equal(byName['removed-row'], 'valid');
  assert.equal(byName['bad-io'], 'invalid');
  assert.equal(byName['bare-item'], 'invalid');
  assert.equal(byName['extra-key'], 'invalid');
});

test('в схеме общего файла есть раздел io вкладки «Раскладка IO»', () => {
  const schema = JSON.parse(read('schema/project.schema.json'));
  const scheme = schema.properties.scheme;
  assert.ok(scheme.properties.io, 'scheme.io описан');
  assert.deepEqual(scheme.properties.io.required,
    ['railLen', 'railsPerCab', 'reserve', 'ctrlPair', 'p410', 'rows']);
  assert.equal(scheme.properties.io.additionalProperties, false);
  assert.deepEqual(scheme.properties.io.properties.railsPerCab.enum, [3, 4, 6, 8]);
  // io необязателен: файл без ввода вкладки остаётся валидным.
  assert.ok(!scheme.required.includes('io'), 'io не входит в required');
});
