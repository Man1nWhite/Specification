// T29: scripts/place-project.js — мост «проект → раскладка». Здесь проверяется
// то, что нельзя увидеть в --check finished job: реакция на проект без входов,
// запись G10/io_inputs и идемпотентность на повторном прогоне.
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const { buildPlacement, applyCabinets, applyWorkInputs, bomFor, pairsOf, comparePlacement } = require('../scripts/place-project.js');
const { ROOT } = require('./helpers');

const read = (file) => JSON.parse(fs.readFileSync(path.join(ROOT, file), 'utf8'));
const pv = (v) => (v && typeof v === 'object' && 'value' in v ? v.value : v);
const canon = (v) =>
  Array.isArray(v)
    ? v.map(canon)
    : v && typeof v === 'object'
      ? Object.fromEntries(
          Object.keys(v)
            .sort()
            .map((k) => [k, canon(v[k])]),
        )
      : v;

test('без io_inputs и без файла матрицы — понятная ошибка, а не падение движка', () => {
  const project = read('project/anonymised-project.json');
  delete project.io_inputs;
  assert.throws(() => buildPlacement(project, null), /io_inputs/);
});

test('finished job: раскладка совпадает с сохранённым выводом макроса', (t) => {
  if (!fs.existsSync(path.join(ROOT, 'acceptance/data/io_inputs.json'))) {
    t.skip('нет acceptance/data/io_inputs.json (провенансные фикстуры удалены)');
    return;
  }
  const project = read('project/anonymised-project.json');
  const { section, items, rails, cabinets } = buildPlacement(project, path.join(ROOT, 'acceptance/data/io_inputs.json'));
  const saved = read('project/placement.json');
  assert.equal(items, 1539);
  assert.equal(rails, 200);
  assert.equal(cabinets, 25);
  for (const [kp, pair] of Object.entries(section.controller_pairs)) {
    assert.deepEqual(canon(pair.items), canon(saved.controller_pairs[kp].items), kp);
  }
});

test('applyWorkInputs: G10 = сумма D21, D21 уходит в io_inputs', () => {
  const project = read('project/anonymised-project.json');
  project.tkp.G10 = { ...project.tkp.G10, value: 0 };
  project.io_inputs = {
    source: { document: 'тест', page: null, locator: 'io', section: null },
    status: 'derived',
    controller_pairs: { 'KP-1': { params: { D21: 0 }, cols: {} } },
  };
  const section = {
    controller_pairs: {
      'KP-1': { saved_D21: 2, rails: [{}, {}], cabinet_count: 2, items: [] },
    },
  };
  applyWorkInputs(project, section);
  assert.equal(pv(project.tkp.G10), 2);
  assert.equal(project.io_inputs.controller_pairs['KP-1'].saved_D21, 2);
  assert.equal(project.io_inputs.controller_pairs['KP-1'].params.D21, 2);
  // Матрица столбцов не переписывается: её считает new_job из Табл. А.2.
  assert.deepEqual(project.io_inputs.controller_pairs['KP-1'].cols, {});
});

test('applyWorkInputs идемпотентен: совпавшее значение не меняет provenance', () => {
  const project = read('project/anonymised-project.json');
  const before = JSON.stringify(project.tkp.G10);
  const section = {
    controller_pairs: Object.fromEntries(
      Object.entries(project.placement.controller_pairs).map(([kp, pair]) => [kp, { saved_D21: pair.saved_D21 }]),
    ),
  };
  applyWorkInputs(project, section);
  assert.equal(JSON.stringify(project.tkp.G10), before);
});

test('applyCabinets раскладывает шкафы пары по факту и не трогает чужие пары', () => {
  const project = read('project/anonymised-project.json');
  const section = {
    controller_pairs: {
      // Две рейки в первом шкафу, одна — во втором: три шкафа в паре.
      'KP-1': {
        saved_D21: 3,
        cabinet_count: 3,
        rails: [{ cabinet: 1 }, { cabinet: 1 }, { cabinet: 2 }],
        items: [],
      },
    },
  };
  applyCabinets(project, section);
  const kp1 = project.cabinets.filter((c) => String(pv(c.kp)) === 'KP-1');
  assert.equal(kp1.length, 3, 'число шкафов пары — из раскладки');
  assert.deepEqual(
    kp1.map((c) => Number(pv(c.rail_count))),
    [2, 1, 0],
  );
  // Новые шкафы не наследуют каналы первого: Табл. А.2 даёт каналы паре, а не шкафу.
  assert.equal(pv(kp1[1].signal_totals.di), 0);
  assert.ok(pv(kp1[0].signal_totals.di) > 0, 'итоги остаются на первом шкафу');
  const kp2 = project.cabinets.filter((c) => String(pv(c.kp)) === 'KP-2');
  assert.ok(kp2.length > 0, 'пары вне раскладки сохраняются как были');
});

test('applyCabinets молчит на проекте без шкафов', () => {
  const project = { cabinets: [] };
  applyCabinets(project, { controller_pairs: {} });
  assert.deepEqual(project.cabinets, []);
});

test('buildPlacement: раскладка из встроенных io_inputs без файла матрицы', () => {
  // Провенансные фикстуры acceptance/data удалены, но buildPlacement должен
  // работать из io_inputs в самом проекте — это основной путь --project.
  const project = {
    catalog: { articles: [] },
    specification: {
      rows: [
        { kp: 'KP-1', article: 'АРКС400.PS.4/24', quantity: 3 },
        { kp: 'KP-2', article: 'АРКС400.P410', quantity: 2 },
      ],
    },
    io_inputs: {
      source: { document: 'inline', page: null, locator: 'test', section: null },
      status: 'derived',
      controller_pairs: {
        'KP-1': { params: { C27: 'АРКС400.PS.4/24' }, cols: {} },
        'KP-2': { params: { C23: 'АРКС400.P410' }, cols: {} },
      },
    },
  };
  const { section, items, cabinets } = buildPlacement(project, null);
  assert.equal(items, section.total_items);
  assert.ok(items > 0, 'позиции посчитаны');
  assert.equal(cabinets, section.controller_pairs['KP-1'].used_cabinets + section.controller_pairs['KP-2'].used_cabinets);
  assert.equal(section.source.document, 'scripts/place-project.js');
  assert.equal(section.status, 'derived');
  // Две пары — два раздела в section.
  assert.deepEqual(Object.keys(section.controller_pairs).sort(), ['KP-1', 'KP-2']);
});

test('buildPlacement: КП без позиций спецификации — понятная ошибка', () => {
  const project = {
    specification: { rows: [] },
    io_inputs: { controller_pairs: { 'KP-1': { params: { C27: 'АРКС400.PS.4/24' }, cols: {} } } },
  };
  assert.throws(() => buildPlacement(project, null), /specification/, 'нет позиций спецификации → понятная ошибка');
});

test('pairsOf: io_inputs в проекте перекрывает файл матрицы', () => {
  const project = {
    io_inputs: {
      controller_pairs: { 'KP-1': { params: {} } },
    },
  };
  const pairs = pairsOf(project, '/nonexistent/io.json');
  assert.deepEqual(Object.keys(pairs), ['KP-1'], 'io_inputs проекта используются вместо файла');
});

test('bomFor: суммирует количества по статьям для КП', () => {
  const project = {
    specification: {
      rows: [
        { kp: 'KP-1', article: 'A', quantity: 2 },
        { kp: 'KP-1', article: 'A', quantity: 3 },
        { kp: 'KP-2', article: 'B', quantity: 1 },
      ],
    },
  };
  assert.deepEqual(bomFor(project, 'KP-1'), { A: 5 });
  assert.deepEqual(bomFor(project, 'KP-2'), { B: 1 });
  assert.deepEqual(bomFor(project, 'KP-3'), {}, 'нет позиций — пустой BOM');
});

test('applyWorkInputs: G16 = сумма цифровых интерфейсов', () => {
  const project = {
    tkp: { G10: { value: 0 }, G16: { value: 0 } },
    digital_interfaces: {
      rows: [
        { ethernet: 2, profibus: 0, foundation_fieldbus: 1, modbus_rs232: 0, modbus_rs485: 0 },
        { ethernet: 0, profibus: 3, foundation_fieldbus: 0, modbus_rs232: 1, modbus_rs485: 2 },
      ],
    },
    io_inputs: { controller_pairs: { 'KP-1': { params: {} } } },
  };
  const section = {
    controller_pairs: {
      'KP-1': { saved_D21: 5, params: {} },
    },
  };
  applyWorkInputs(project, section);
  assert.equal(pv(project.tkp.G16), 2 + 1 + 3 + 1 + 2, 'G16 = сумма всех цифровых интерфейсов');
  assert.equal(pv(project.tkp.G10), 5, 'G10 = сумма сохранённых D21');
  assert.equal(project.io_inputs.controller_pairs['KP-1'].saved_D21, 5);
  assert.equal(project.io_inputs.controller_pairs['KP-1'].params.D21, 5);
});

test('applyWorkInputs: без io_inputs — G10/G16 всё равно обновляются', () => {
  const project = {
    tkp: { G10: { value: 1 }, G16: { value: 0 } },
    digital_interfaces: { rows: [{ ethernet: 4 }] },
  };
  const section = { controller_pairs: { 'KP-1': { saved_D21: 7 } } };
  applyWorkInputs(project, section);
  assert.equal(pv(project.tkp.G10), 7, 'G10 обновлён');
  assert.equal(pv(project.tkp.G16), 4, 'G16 обновлён');
});

test('main: --project пишет placement в файл, совпадающий с предыдущим', () => {
  const { execFileSync } = require('node:child_process');
  const os = require('node:os');
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'place-proj-'));
  const projectFile = path.join(tmp, 'proj.json');
  const project = {
    catalog: { articles: [] },
    specification: { rows: [{ kp: 'KP-1', article: 'АРКС400.PS.4/24', quantity: 3 }] },
    tkp: { G10: { value: 0 } },
    cabinets: [],
    io_inputs: {
      controller_pairs: { 'KP-1': { params: { C27: 'АРКС400.PS.4/24' }, cols: {} } },
    },
  };
  fs.writeFileSync(projectFile, JSON.stringify(project, null, 1));
  // Первый прогон: раскладка записывает placement.
  execFileSync(process.execPath, [path.join(ROOT, 'scripts/place-project.js'), '--project', projectFile], {
    cwd: ROOT,
  });
  const after1 = JSON.parse(fs.readFileSync(projectFile, 'utf8'));
  assert.ok(after1.placement, 'раздел placement записан');
  assert.ok(after1.placement.total_items > 0, 'позиции посчитаны');
  // Второй прогон: numbers совпадают — source не переписывается.
  const srcAfter1 = after1.placement.source.document;
  execFileSync(process.execPath, [path.join(ROOT, 'scripts/place-project.js'), '--project', projectFile], {
    cwd: ROOT,
  });
  const after2 = JSON.parse(fs.readFileSync(projectFile, 'utf8'));
  assert.equal(after2.placement.source.document, srcAfter1, 'совпадающая раскладка не меняет source');
  // --out: запись в отдельный файл.
  const outFile = path.join(tmp, 'out.json');
  execFileSync(process.execPath, [path.join(ROOT, 'scripts/place-project.js'), '--project', projectFile, '--out', outFile], { cwd: ROOT });
  const out = JSON.parse(fs.readFileSync(outFile, 'utf8'));
  assert.ok(out.placement, '--out записывает в указанный файл');
  fs.rmSync(tmp, { recursive: true, force: true });
});

test('main: неизвестный аргумент — понятная ошибка', () => {
  const { execFileSync } = require('node:child_process');
  let code = 0;
  try {
    execFileSync(process.execPath, [path.join(ROOT, 'scripts/place-project.js'), '--bad'], { cwd: ROOT, stdio: 'pipe' });
  } catch (e) {
    code = e.status;
  }
  assert.notEqual(code, 0, 'неизвестный аргумент → non-zero exit');
});

test('main: --check с временной матрицей прогоняет check() и проваливает счёт', () => {
  const { execFileSync } = require('node:child_process');
  const os = require('node:os');
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'place-check-'));
  // Временная матрица с одной парой — buildPlacement сработает, но счёт
  // 1539/200/25 не совпадёт → check() бросает понятную ошибку.
  const ioFile = path.join(tmp, 'io_inputs.json');
  fs.writeFileSync(
    ioFile,
    JSON.stringify({
      controller_pairs: {
        'KP-1': { params: { C27: 'АРКС400.PS.4/24' }, cols: {} },
      },
    }),
  );
  let err;
  try {
    execFileSync(process.execPath, [path.join(ROOT, 'scripts/place-project.js'), '--check', '--io', ioFile], { cwd: ROOT, stdio: 'pipe' });
  } catch (e) {
    err = e.stderr ? e.stderr.toString() : e.message;
  }
  assert.ok(err, 'check() прогоняет и проваливается при несовпадении');
  assert.match(err, /G10|раскладка|позиций|шкафов|разошлась/, 'ошибка от check()');
  fs.rmSync(tmp, { recursive: true, force: true });
});

test('main: --check без --io — понятная ошибка', () => {
  const { execFileSync } = require('node:child_process');
  let code = 0;
  try {
    execFileSync(process.execPath, [path.join(ROOT, 'scripts/place-project.js'), '--check'], {
      cwd: ROOT,
      stdio: 'pipe',
    });
  } catch (e) {
    code = e.status;
  }
  assert.notEqual(code, 0, '--check без --io → non-zero exit');
});

test('main: --check --io с отсутствующим файлом — SKIP, exit 0', () => {
  const { execFileSync } = require('node:child_process');
  const out = execFileSync(process.execPath, [path.join(ROOT, 'scripts/place-project.js'), '--check', '--io', '/nonexistent/io.json'], {
    cwd: ROOT,
    encoding: 'utf8',
  });
  assert.match(out, /SKIP place-project --check/, 'SKIP при отсутствующем файле матрицы');
});

// Рейки сохранённого вывода макроса: capacity_mm = 0 — слот-проставка CLU22.
const railsOf = (n, cap = 1800) => Array.from({ length: n }, (_, i) => ({ rail: i + 1, capacity_mm: cap }));

test('comparePlacement: ошибка при неверном счёте', () => {
  const section = { controller_pairs: {}, total_items: 100 };
  const expected = { controller_pairs: {}, total_items: 100 };
  assert.throws(
    () => comparePlacement(section, expected, 100, 10, 5, '[]', '[]'),
    /раскладка 100 позиций/,
    'неверный счёт → понятная ошибка',
  );
});

test('comparePlacement: раскладка разошлась с сохранённой', () => {
  const section = { controller_pairs: { 'KP-1': { total_items: 5, saved_D21: 1, rails: railsOf(200) } }, total_items: 100 };
  const expected = { controller_pairs: { 'KP-1': { total_items: 7, saved_D21: 2, rails: railsOf(200) } }, total_items: 100 };
  assert.throws(
    () => comparePlacement(section, expected, 1539, 200, 25, '[]', '[]'),
    /разошлась/,
    'различие в контроллерных парах → ошибка',
  );
});

test('comparePlacement: несовпадение total_items', () => {
  const section = { controller_pairs: {}, total_items: 999 };
  const expected = { controller_pairs: {}, total_items: 1000 };
  assert.throws(
    () => comparePlacement(section, expected, 1539, 0, 25, '[]', '[]'),
    /позиций 999 != 1000/,
    'несовпадение total_items → ошибка',
  );
});

test('comparePlacement: шкафы изменились при повторной раскладке', () => {
  const section = { controller_pairs: {}, total_items: 100 };
  const expected = { controller_pairs: {}, total_items: 100 };
  assert.throws(
    () => comparePlacement(section, expected, 1539, 0, 25, '[1]', '[2]'),
    /шкафы finished job изменились/,
    'изменение шкафов → ошибка',
  );
});

test('comparePlacement: совпадающая раскладка не падает', () => {
  const section = {
    controller_pairs: { 'KP-1': { total_items: 5, saved_D21: 1 } },
    total_items: 100,
  };
  const expected = {
    controller_pairs: { 'KP-1': { total_items: 5, saved_D21: 1 } },
    total_items: 100,
  };
  assert.doesNotThrow(() => comparePlacement(section, expected, 1539, 0, 25, '[]', '[]'));
});

test('comparePlacement: проставка CLU22 не считается рейкой, служебные признаки не мешают сверке', () => {
  // Макрос выводил слот-проставку рейкой с capacity_mm = 0; движок её не
  // выводит и добавляет признаки clu / ctrl_zone / switch_zone.
  const savedRails = [
    { rail: 1, cabinet: 1, kind: 'M', side: 'F', side_index: 1, used_mm: 900, capacity_mm: 1216, physical_mm: 1800 },
    { rail: 2, cabinet: 1, kind: 'M', side: 'F', side_index: 2, used_mm: 0, capacity_mm: 0, physical_mm: 1800 },
    { rail: 3, cabinet: 1, kind: 'M', side: 'F', side_index: 3, used_mm: 700, capacity_mm: 1440, physical_mm: 1800 },
  ];
  const engineRails = [
    { ...savedRails[0], clu: false, ctrl_zone: true, switch_zone: false },
    { ...savedRails[2], clu: true, ctrl_zone: false, switch_zone: true },
  ];
  const section = { controller_pairs: { 'KP-1': { total_items: 5, saved_D21: 1, rails: engineRails } }, total_items: 100 };
  const expected = { controller_pairs: { 'KP-1': { total_items: 5, saved_D21: 1, rails: savedRails } }, total_items: 100 };
  assert.doesNotThrow(() => comparePlacement(section, expected, 1539, 2, 25, '[]', '[]'));
  // Счёт реек сверяется с сохранённым выводом без проставки: 2, а не 3.
  assert.throws(() => comparePlacement(section, expected, 1539, 3, 25, '[]', '[]'), /в сохранённой 2 реек/);
});

test('buildPlacement: ошибка движка обрамляется с кодом и КП', () => {
  // Relay без P410 → placement.placeControllerPair бросает код 28.
  const project = {
    catalog: { articles: [] },
    specification: { rows: [{ kp: 'KP-1', article: 'АРКС400.KDI.8DC24', quantity: 2 }] },
    io_inputs: {
      controller_pairs: { 'KP-1': { params: { C34: 'АРКС400.KDI.8DC24' }, cols: {} } },
    },
  };
  assert.throws(
    () => buildPlacement(project, null),
    (err) => /KP-1.*Не размещено модулей/.test(err.message) && err.cause && err.cause.code === 28,
    'ошибка движка обрамлена названием КП и кодом',
  );
});

test('applyCabinets: существующий шкаф не дублируется и сохраняет id', () => {
  const project = {
    cabinets: [
      { kp: 'KP-1', cabinet_no: 1, id: 'old-1', signal_totals: { di: { value: 5 } } },
      { kp: 'KP-2', cabinet_no: 1, id: 'other', signal_totals: {} },
    ],
  };
  const section = {
    controller_pairs: {
      'KP-1': {
        saved_D21: 2,
        cabinet_count: 2,
        rails: [{ cabinet: 1 }, { cabinet: 2 }],
        items: [],
      },
    },
  };
  applyCabinets(project, section);
  const kp1 = project.cabinets.filter((c) => String(pv(c.kp)) === 'KP-1');
  assert.equal(kp1.length, 2, 'шкафы KP-1 приведены к факту');
  assert.equal(kp1[0].id, 'old-1', 'существующий шкаф сохраняет id');
  assert.equal(Number(pv(kp1[0].rail_count)), 1, 'рейки первого шкафа');
  assert.equal(Number(pv(kp1[1].rail_count)), 1, 'рейки второго шкафа');
  // KP-2 не трогается.
  assert.equal(project.cabinets.filter((c) => String(pv(c.kp)) === 'KP-2').length, 1);
});

test('pairsOf: файл матрицы используется, когда нет io_inputs', () => {
  const ioFile = path.join(ROOT, 'project', 'anonymised-project.json');
  // anonymised-project не имеет io_inputs, но есть ключи — pairsOf вернёт {}.
  const pairs = pairsOf({}, ioFile);
  assert.deepEqual(pairs, {}, 'без io_inputs и без controller_pairs в файле — пусто');
});
