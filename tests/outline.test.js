// Проверки карты репозитория (scripts/outline.js): вывод обязан укладываться в
// лимиты окружения (stdout 20 000 символов, read_file 256 КБ / 10 000 строк),
// а номера строк — совпадать с настоящими объявлениями в файлах.
const assert = require('node:assert/strict');
const { execFileSync } = require('node:child_process');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const test = require('node:test');
const outline = require('../scripts/outline.js');

const ROOT = outline.ROOT;
const bytes = (text) => Buffer.byteLength(text, 'utf8');
const STDOUT_CAP = 20000;

test('scanFiles пропускает node_modules и .git и ставит src/ первым', (t) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'outline-scan-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  for (const rel of ['tests/b.test.js', 'src/a.js', 'node_modules/dep/index.js', '.git/config', 'scripts/c.js', 'README.md']) {
    fs.mkdirSync(path.join(dir, path.dirname(rel)), { recursive: true });
    fs.writeFileSync(path.join(dir, rel), '// файл\n');
  }
  assert.deepEqual(outline.scanFiles(dir), ['src/a.js', 'scripts/c.js', 'tests/b.test.js', 'README.md']);
});

test('symbolsOf берёт объявления верхнего уровня UMD-обёртки, а не вложенные', () => {
  const text = [
    '(function (root, factory) {',
    '  // ---------- Утилиты ----------',
    '  const LIMIT = 10;',
    '  function outer(a) {',
    '    function inner() {}',
    '    return a;',
    '  }',
    '  // ============================================================',
    '  class Box {}',
    '})(this, function () {});',
  ].join('\n');
  assert.deepEqual(outline.symbolsOf(text), [
    { line: 2, kind: '§', name: 'Утилиты' },
    { line: 3, kind: 'c', name: 'LIMIT' },
    { line: 4, kind: 'f', name: 'outer' },
    { line: 9, kind: 'K', name: 'Box' },
  ]);
});

test('symbolsOf находит заголовки тестов в двух формах, вложенные — через testsOf', () => {
  const text = [
    "test('плоский заголовок', () => {});",
    'test(',
    "  'заголовок ниже строки',",
    '  () => {},',
    ');',
    'for (const n of [1, 2]) {',
    '  test(`вложенный ${n}`, () => {});',
    '}',
  ].join('\n');
  const flat = outline.symbolsOf(text).filter((s) => s.kind === 't');
  assert.deepEqual(
    flat.map((s) => [s.line, s.name]),
    [
      [1, 'плоский заголовок'],
      [2, 'заголовок ниже строки'],
    ],
  );
  assert.equal(outline.testsOf(text).length, 3, 'вложенный в цикл тест тоже считается');
});

test('длинные заголовки тестов обрезаются, чтобы не раздувать вывод', () => {
  const long = 'очень длинный заголовок проверки, который не помещается в строку карты целиком и обрезается';
  const [entry] = outline.symbolsOf(`test('${long}', () => {});`).filter((s) => s.kind === 't');
  assert.ok(entry.name.length <= 90, `длина ${entry.name.length}`);
  assert.ok(entry.name.endsWith('…'));
});

test('classify отмечает сгенерированное, копии, данные и фикстуры как «не читать»', () => {
  const unreadable = [
    'index.html',
    'src/styles.css',
    'vendor/react.production.min.js',
    'package-lock.json',
    'project/signal_map.json',
    'tests/fixtures/backup-routes.json',
  ];
  for (const rel of unreadable) assert.equal(outline.classify(rel).read, false, rel);
  assert.ok(outline.classify('index.html').note.includes('npm run build'));
  for (const rel of ['src/core.js', 'src/app.js', 'tests/routing.test.js', 'scripts/serve.js', 'README.md', 'schema/project.schema.json'])
    assert.equal(outline.classify(rel).read, true, rel);
});

test('chunkStep держится под лимитами read_file и по строкам, и по байтам', () => {
  assert.equal(outline.chunkStep(120 * 1024, 2933), 2000, 'обычный исходник режется по строкам');
  const step = outline.chunkStep(5 * 1024 * 1024, 100000);
  assert.ok((step * (5 * 1024 * 1024)) / 100000 <= 160 * 1024, 'часть не больше 160 КБ');
  assert.ok(step <= outline.CHUNK_LINES, 'часть не больше 2 000 строк');
  assert.equal(outline.chunkStep(10, 0), outline.CHUNK_LINES, 'пустой файл — одна часть');
});

test('costHint различает «одним read_file» и части', () => {
  assert.equal(outline.costHint({ bytes: 1024, lines: 10 }), 'одним read_file');
  assert.match(outline.costHint({ bytes: 300 * 1024, lines: 500 }), /частями: 256 КБ/);
  assert.match(outline.costHint({ bytes: 1024, lines: 20000 }), /частями: 10 000 строк/);
});

test('русские числительные и разряды в выводе', () => {
  assert.equal(outline.plural(1, 'файл', 'файла', 'файлов'), 'файл');
  assert.equal(outline.plural(4, 'файл', 'файла', 'файлов'), 'файла');
  assert.equal(outline.plural(52, 'файл', 'файла', 'файлов'), 'файла');
  assert.equal(outline.plural(11, 'файл', 'файла', 'файлов'), 'файлов');
  assert.equal(outline.plural(111, 'файл', 'файла', 'файлов'), 'файлов');
  assert.equal(outline.spaced(2364521), '2 364 521');
  assert.equal(outline.tokenText(1518000), '1,5M');
});

test('индекс по умолчанию укладывается в бюджет stdout и ведёт к исходникам', () => {
  const { code, text } = outline.main([]);
  assert.equal(code, 0);
  assert.ok(bytes(text) <= outline.DEFAULT_BUDGET, `${bytes(text)} байт`);
  assert.ok(bytes(text) < STDOUT_CAP, 'вывод короче лимита bash');
  assert.match(text, /src\/core\.js · [\d ]+ стр · [\d,]+ КБ · ≈[\d,]+\w? ток/);
  assert.match(text, /src\/core\.js[\s\S]*\b2401 f buildScheme\b/);
  const routing = outline.testsOf(fs.readFileSync(path.join(ROOT, 'tests', 'routing.test.js'), 'utf8')).length;
  assert.ok(text.includes(`tests/routing.test.js · 537 стр · 23,1 КБ · ≈6,6k ток · тестов: ${routing}`), 'файлы tests/ — одной строкой');
  assert.doesNotMatch(text, /index\.html/, 'сгенерированная сборка в карту не входит');
  assert.doesNotMatch(text, /vendor\/|project\//, 'копии и данные в карту не входят');
});

test('--stats показывает цену чтения каждого файла и долю репозитория', () => {
  const { code, text } = outline.main(['--stats']);
  assert.equal(code, 0);
  assert.ok(bytes(text) <= outline.DEFAULT_BUDGET);
  assert.match(text, /src\/core\.js\s+122,5\s+2 933\s+34,8k\s+одним read_file/);
  assert.match(text, /index\.html\s+391,4[\s\S]*?не читать: сборка/);
  assert.match(text, /project\/signal_map\.json[\s\S]*?не читать: данные проекта/);
  const { totals } = JSON.parse(outline.main(['--json']).text);
  assert.ok(text.includes(`всего: ${totals.files} ${outline.plural(totals.files, 'файл', 'файла', 'файлов')} · `), 'итог по числу файлов');
  assert.ok(text.includes(`≈${outline.spaced(totals.tokens)} токенов`), 'итог по токенам');
  assert.match(text, /читаемое целиком \(код, тесты, документация\): \d+ файл[аов]* · [\d,]+ КБ · ≈[\d ]+ токенов — [\d,]+ % репозитория/);
});

test('--stats честно сообщает об усечении на малом бюджете', () => {
  const { text } = outline.main(['--stats', '--budget', '2600']);
  assert.ok(bytes(text) <= 2600, `${bytes(text)} байт`);
  assert.match(text, /не показано \d+: node scripts\/outline\.js --json/);
});

test('--find называет настоящую строку объявления', () => {
  const lines = fs.readFileSync(path.join(ROOT, 'src', 'core.js'), 'utf8').split('\n');
  const line = lines.findIndex((text) => /^ {2}function buildScheme\(/.test(text)) + 1;
  assert.ok(line > 1, 'объявление buildScheme найдено в src/core.js');
  const found = outline.main(['--find', 'buildScheme']);
  assert.equal(found.code, 0);
  assert.match(found.text, new RegExp(`^src/core\\.js:${line} · f · buildScheme$`, 'm'));
  assert.match(found.text, /read_file offset=/);
});

test('--find ищет заголовки тестов, разделы и не падает на промахе', () => {
  const found = outline.main(['--find', 'ортогональными']);
  assert.match(found.text, /^tests\/routing\.test\.js:\d+ · t · .*ортогональными/m);
  const section = outline.main(['--find', 'Раскладка IO']);
  assert.match(section.text, /^src\/app\.js:718 · § · Вкладка «Раскладка IO»$/m);
  const miss = outline.main(['--find', 'такого-символа-нет']);
  assert.equal(miss.code, 0);
  assert.match(miss.text, /не найдено/);
});

test('--find ограничивает вывод первыми совпадениями', () => {
  const { text } = outline.main(['--find', 'e']);
  assert.equal(text.split('\n').filter((line) => / · [fctK§] · /.test(line)).length, outline.FIND_LIMIT);
  assert.match(text, /первые 40 совпадений/);
});

test('--file показывает объявления файла и заголовки его тестов', () => {
  const routing = outline.main(['--file', 'tests/routing.test.js']);
  assert.equal(routing.code, 0);
  assert.match(routing.text, /^tests\/routing\.test\.js · 537 стр/);
  assert.match(routing.text, /цена: одним read_file/);
  const titles = routing.text.split('\n').filter((line) => / t /.test(line));
  assert.ok(titles.length >= 14, `заголовков ${titles.length}`);
  // Тесты, вложенные в цикл, в список верхнего уровня не попадают — их отдаёт отдельный блок.
  const app = outline.main(['--file', 'tests/app.test.js']);
  assert.match(app.text, /тесты, вложенные в циклы и блоки \(\d+\):/);
  const core = outline.main(['--file', 'src/core.js']);
  assert.match(core.text, /§ Сохранение \/ загрузка/, 'разделы исходника видны');
  assert.doesNotMatch(core.text, / read_file offset=/, 'целый исходник читается одним вызовом');
});

test('--file для тяжёлого файла даёт план чтения частями', () => {
  const { code, text } = outline.main(['--file', 'project/signal_map.json']);
  assert.equal(code, 0);
  assert.match(text, /≈1,5M ток/);
  assert.match(text, /не читать — данные проекта/);
  assert.match(text, /части read_file: по 2 000 строк \(не больше 160 КБ каждая\), всего 109: offset=1, 2001, 4001, 6001, 8001, …/);
});

test('--file уважает бюджет и путь не из репозитория отклоняет', () => {
  const narrow = outline.main(['--file', 'src/core.js', '--budget', '900']);
  assert.ok(bytes(narrow.text) <= 900, `${bytes(narrow.text)} байт`);
  assert.match(narrow.text, /вывод ужат до 900 байт/);
  const missing = outline.main(['--file', 'src/нет-такого.js']);
  assert.equal(missing.code, 2);
  assert.match(missing.text, /файл не найден в репозитории/);
});

test('--json отдаёт разбираемый JSON с итогами и символами', () => {
  const { code, text } = outline.main(['--json']);
  assert.equal(code, 0);
  const data = JSON.parse(text);
  assert.equal(data.totals.files, data.files.length);
  assert.equal(
    data.totals.bytes,
    data.files.reduce((acc, file) => acc + file.bytes, 0),
  );
  assert.equal(data.totals.tokens, outline.estimateTokens(data.totals.bytes));
  const html = data.files.find((file) => file.path === 'index.html');
  assert.equal(html.read, false);
  const core = data.files.find((file) => file.path === 'src/core.js');
  assert.equal(core.read, true);
  assert.deepEqual(core.tests, []);
  assert.ok(core.symbols.some((symbol) => symbol.name === 'buildScheme'));
});

test('ошибки вызова: неизвестный флаг, пустое значение, малый бюджет', () => {
  const unknown = outline.main(['--что-то']);
  assert.equal(unknown.code, 2);
  assert.match(unknown.text, /неизвестный аргумент: --что-то/);
  assert.match(unknown.text, /Usage: node scripts\/outline\.js/);
  assert.equal(outline.main(['--file']).code, 2);
  assert.match(outline.main(['--find']).text, /--find требует значение/);
  assert.match(outline.main(['--budget', '10']).text, /--budget требует число не меньше 200/);
  assert.match(outline.main(['--budget', 'много']).text, /--budget требует число/);
  assert.equal(outline.main(['--help']).code, 0);
});

test('карта src/: у каждого исходника есть объявления, а оценки размера сходятся с файлом', () => {
  const infos = outline.collect();
  for (const rel of ['src/core.js', 'src/app.js', 'src/placement.js']) {
    const info = infos.find((file) => file.path === rel);
    assert.ok(info.symbols.length > 20, `${rel}: объявлений ${info.symbols.length}`);
    assert.equal(info.tokens, outline.estimateTokens(info.bytes));
    assert.ok(info.lines > 800, `${rel}: строк ${info.lines}`);
  }
  const core = infos.find((file) => file.path === 'src/core.js');
  assert.ok(!core.symbols.some((symbol) => symbol.name === '='), 'пустые баннеры «// ====» разделом не считаются');
});

test('запуск из командной строки: код возврата и вывод в stdout', () => {
  const script = path.join(ROOT, 'scripts', 'outline.js');
  const ok = execFileSync(process.execPath, [script, '--find', 'buildScheme'], { encoding: 'utf8' });
  assert.match(ok, /^src\/core\.js:\d+ · f · buildScheme$/m);
  assert.throws(
    () => execFileSync(process.execPath, [script, '--нет-такого'], { encoding: 'utf8', stdio: 'pipe' }),
    (error) => error.status === 2 && /неизвестный аргумент/.test(error.stderr),
    'неизвестный флаг — код 2 и подсказка в stderr',
  );
});
