// Регрессия: сохранённый файл обязан оставаться валидным по schema/project.schema.json,
// а изменённое (мутированное) состояние — переживать round-trip без потерь.
// Раньше round-trip проверялся только на нетронутом фикстуре, поэтому откат
// правок количеств сигналов в merged-проекте не ловил никто.
const assert = require('node:assert/strict');
const { execFileSync } = require('node:child_process');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const test = require('node:test');
const core = require('../src/core.js');
const { ROOT } = require('./helpers');

const SCHEMA = path.join(ROOT, 'schema', 'project.schema.json');
const raw = JSON.parse(fs.readFileSync(path.join(ROOT, 'project', 'anonymised-project.json'), 'utf8'));

// Проверка тем же минимальным draft-2020-12 чекером, что ходит в CI
// (acceptance/tools/verify_acceptance.py). Вывод пишем во временный файл, чтобы не
// передавать 1,6 МБ через аргументы командной строки.
// Без Python (Windows без python3 в PATH) тест пропускается, а не падает:
// в CI python3 есть, и там проверка обязательна.
function findPython() {
  for (const bin of ['python3', 'python']) {
    try {
      execFileSync(bin, ['--version'], { stdio: 'ignore' });
      return bin;
    } catch (_) {
      /* следующий кандидат */
    }
  }
  return null;
}
const PYTHON = findPython();
const SCHEMA_SKIP = PYTHON ? false : 'python не найден — проверка по schema пропущена';

function assertSchemaValid(instance) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'scheme-schema-'));
  const file = path.join(dir, 'project.json');
  fs.writeFileSync(file, JSON.stringify(instance));
  try {
    execFileSync(
      PYTHON,
      [
        '-c',
        `
import importlib.util, json
spec = importlib.util.spec_from_file_location('vr', ${JSON.stringify(path.join(ROOT, 'acceptance', 'tools', 'verify_acceptance.py'))})
m = importlib.util.module_from_spec(spec); spec.loader.exec_module(m)
schema = json.load(open(${JSON.stringify(SCHEMA)}))
m.check_schema(json.load(open(${JSON.stringify(file)})), schema, schema)
print('SCHEMA OK')
`,
      ],
      { cwd: ROOT, encoding: 'utf8' },
    );
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
}

test('сериализованный проект валиден по schema/project.schema.json', { skip: SCHEMA_SKIP }, () => {
  const state = core.normalizeState(raw);
  assertSchemaValid(JSON.parse(core.serializeState(state)));
});

test('изменённое состояние merged-проекта переживает round-trip без потерь', { skip: SCHEMA_SKIP }, () => {
  const state = core.normalizeState(raw);
  const kp1 = state.autoCabs.find((c) => c.id === 'AUTO-KP-1');
  kp1.diN = 111;
  kp1.doN = 222;
  kp1.aiN = 333;
  kp1.aoN = 444;
  kp1.name = 'ШК KP-1 (группа 3 шкафов, правка)';
  state.project.title = 'Правленая схема';
  const out = core.serializeState(state);
  const back = core.parseState(out);
  assert.deepEqual(back, state, 'правки количеств и имени откатываются при перезагрузке');
  assertSchemaValid(JSON.parse(out));
});

test('ввод «Раскладка IO» и раздел io_inputs проходят схему', { skip: SCHEMA_SKIP }, () => {
  // Интерфейс пишет scheme.io (параметры листа «1»), tools/new_job.py — раздел
  // io_inputs. Раньше и то и другое схема отвергала: `$.scheme: unexpected
  // property 'io'`, и сохранённый проект становился невалидным.
  const state = core.normalizeState(raw);
  state.io = { ...(state.io || {}), railLen: 1800, railsPerCab: 8, reserve: 0.25, p410: 3 };
  const parsed = JSON.parse(core.serializeState(state));
  assert.ok(parsed.scheme.io, 'scheme.io сохраняется');
  assert.equal(parsed.scheme.io.railLen, 1800);
  assertSchemaValid(parsed);

  // Файл с provenance пишет те же поля парами {value,status,source} и строки IO
  // отдельными пакетами — схема должна принимать обе формы.
  const wrapped = JSON.parse(JSON.stringify(parsed));
  const src = { document: 'Gen_TKP.xlsm', page: null, locator: 'лист «1»', section: null };
  wrapped.scheme.io = {
    railLen: { value: 1800, status: 'stated', source: src },
    railsPerCab: { value: 8, status: 'stated', source: src },
    reserve: { value: 0.2, status: 'stated', source: src },
    ctrlPair: { value: 'Yes', status: 'stated', source: src },
    p410: { value: 2, status: 'stated', source: src },
    rows: [
      {
        row: { value: 27, status: 'stated', source: src },
        name: { value: 'PS.4/24', status: 'stated', source: src },
        qty: { value: 2, status: 'stated', source: src },
      },
    ],
  };
  assertSchemaValid(wrapped);

  // Минимальный io_inputs: params/cols свободной формы, provenance обязателен.
  const minimal = JSON.parse(JSON.stringify(parsed));
  minimal.io_inputs = {
    source: { document: 'tools/new_job.py', page: null, locator: 'ioPair', section: null },
    status: 'derived',
    controller_pairs: {
      'КП-1': { params: { C23: 'АРКС400.P410', D21: 2 }, cols: { DI: { signals: 10 } } },
    },
  };
  assertSchemaValid(minimal);

  // Лишнее поле в паре — ошибка, а не тихий проход.
  minimal.io_inputs.controller_pairs['КП-1'].extra = 1;
  assert.throws(() => assertSchemaValid(minimal));
  // Без cols пара неполна.
  delete minimal.io_inputs.controller_pairs['КП-1'].cols;
  assert.throws(() => assertSchemaValid(minimal));
});
