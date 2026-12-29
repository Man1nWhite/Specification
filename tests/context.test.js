// Карта бюджета контекста и безопасный срез больших файлов: вердикты,
// оценка токенов, окна с потолком по символам и гейт.
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const test = require('node:test');
const { ROOT, read } = require('./helpers');
const ctx = require('../scripts/context.js');

// Собирает вывод main() без дочернего процесса: покрытие не проникает в
// child_process, поэтому CLI проверяется через инъектированный io.
const collect = () => {
  const out = [];
  const err = [];
  return { out, err, log: (s) => out.push(s), error: (s) => err.push(s) };
};

test('ставка байт на токен зависит от типа файла', () => {
  assert.equal(ctx.charsPerToken('vendor/react.production.min.js'), 3.8);
  assert.equal(ctx.charsPerToken('yarn.lock'), 3.5);
  assert.equal(ctx.charsPerToken('package-lock.json'), 3.4, 'лок-файл npm — это JSON');
  assert.equal(ctx.charsPerToken('project/catalog.json'), 3.4);
  assert.equal(ctx.charsPerToken('index.html'), 3.2);
  assert.equal(ctx.charsPerToken('src/core.js'), 3.2);
  assert.equal(ctx.charsPerToken('src/styles.css'), 3.0);
  assert.equal(ctx.charsPerToken('README.md'), 2.9);
  assert.equal(ctx.charsPerToken('.github/workflows/merged-ci.yml'), 3.0);
  assert.equal(ctx.charsPerToken('LICENSE'), 3.3, 'неизвестный тип — запасная ставка');
});

test('оценка токенов считает от байтов и типа', () => {
  assert.equal(ctx.estimateTokens('src/core.js', 3200), 1000);
  assert.equal(ctx.estimateTokens('vendor/react.min.js', 3800), 1000);
  assert.equal(ctx.estimateTokens('README.md', 0), 0);
});

test('число строк не считает пустую строку после финального перевода', () => {
  assert.equal(ctx.countLines(''), 0);
  assert.equal(ctx.countLines('a'), 1);
  assert.equal(ctx.countLines('a\n'), 1);
  assert.equal(ctx.countLines('a\nb'), 2);
  assert.equal(ctx.countLines('a\nb\n'), 2);
});

test('список файлов отсортирован и содержит артефакты сборки', () => {
  const files = ctx.listFiles(ROOT);
  assert.ok(files.includes('index.html'));
  assert.ok(files.includes('src/core.js'));
  assert.deepEqual(files, [...files].sort(), 'порядок стабилен');
});

test('список файлов вне рабочей копии git обходит дерево вручную', (t) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'ctx-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  fs.mkdirSync(path.join(dir, 'sub'));
  fs.writeFileSync(path.join(dir, 'a.txt'), 'a');
  fs.writeFileSync(path.join(dir, 'sub', 'b.txt'), 'b');
  fs.mkdirSync(path.join(dir, '.git'));
  fs.writeFileSync(path.join(dir, '.git', 'HEAD'), 'ref');
  assert.deepEqual(ctx.listFiles(dir), ['a.txt', 'sub/b.txt'], '.git не попадает в карту');
});

test('причина пропуска: артефакт сборки, сгенерированный CSS, лок-файл, vendor', () => {
  assert.match(ctx.skipReason('index.html'), /артефакт сборки/);
  assert.match(ctx.skipReason('src/styles.css'), /сгенерирован Tailwind/);
  assert.match(ctx.skipReason('package-lock.json'), /npm ls/);
  assert.match(ctx.skipReason('vendor/react.production.min.js'), /минифицированные/);
  assert.equal(ctx.skipReason('src/core.js'), null, 'исходники читаются');
});

test('вердикт: READ для исходника, SLICE по байтам и по строкам, SKIP сильнее размера', () => {
  assert.deepEqual(ctx.classify('src/core.js', 1000, 10), { verdict: 'READ', reason: '' });
  assert.equal(ctx.classify('project/x.json', 300 * 1024, 10).verdict, 'SLICE');
  assert.match(ctx.classify('project/x.json', 300 * 1024, 10).reason, /256 КБ/);
  assert.equal(ctx.classify('project/x.json', 1000, 20000).verdict, 'SLICE');
  assert.match(ctx.classify('project/x.json', 1000, 20000).reason, /10 000/);
  // index.html больше 256 КБ, но это артефакт: пропуск сильнее размера.
  assert.equal(ctx.classify('index.html', 400 * 1024, 4000).verdict, 'SKIP');
});

test('карта реального репозитория: исходники READ, фикстуры SLICE, сборка SKIP', () => {
  const m = ctx.buildManifest(ROOT);
  const by = Object.fromEntries(m.map((e) => [e.file, e]));
  assert.equal(by['src/core.js'].verdict, 'READ');
  assert.equal(by['src/app.js'].verdict, 'READ');
  assert.equal(by['index.html'].verdict, 'SKIP');
  assert.equal(by['project/signal_map.json'].verdict, 'SLICE');
  assert.ok(by['project/signal_map.json'].lines > 10000, 'фикстура длиннее лимита строк');
  // git ls-files видит только отслеживаемые файлы: новый тест в карту не попадёт.
  assert.equal(by['tests/repo.test.js'].verdict, 'READ');
});

test('сводка складывает размеры и токены по вердиктам', () => {
  const s = ctx.summarize(ctx.buildManifest(ROOT));
  assert.equal(s.READ.files + s.SLICE.files + s.SKIP.files, s.files);
  assert.equal(s.READ.bytes + s.SLICE.bytes + s.SKIP.bytes, s.bytes);
  assert.ok(s.READ.tokens > 0 && s.SLICE.tokens > 0 && s.SKIP.tokens > 0);
});

test('форматирование размеров и токенов', () => {
  assert.equal(ctx.fmtBytes(500), '500 B');
  assert.equal(ctx.fmtBytes(2048), '2.0 KB');
  assert.equal(ctx.fmtBytes(5 * 1024 * 1024), '5.0 MB');
  assert.equal(ctx.fmtTokens(500), '500');
  assert.equal(ctx.fmtTokens(150000), '150k');
  assert.equal(ctx.fmtTokens(2570000), '2.57M');
});

test('карта печатается таблицей и разбирается как JSON', () => {
  const m = ctx.buildManifest(ROOT);
  const text = ctx.renderMap(m);
  assert.match(text, /READ/);
  assert.match(text, /SLICE/);
  assert.match(text, /SKIP/);
  assert.match(text, /Бюджет 700k токенов/);
  const parsed = JSON.parse(ctx.renderMap(m, { json: true }));
  assert.equal(parsed.summary.files, m.length);
  assert.equal(parsed.files.length, m.length);
});

test('карта честно сообщает, что набор READ не помещается в малый бюджет', () => {
  const text = ctx.renderMap(ctx.buildManifest(ROOT), { budget: 1000 });
  assert.match(text, /НЕ ПОМЕЩАЕТСЯ/);
});

test('срез по строкам отдаёт ровно запрошенное окно', () => {
  const r = ctx.sliceFile(ROOT, 'src/shell.html', { lines: '1-3' });
  assert.match(r.note, /строки 1-3 из/);
  assert.equal(r.body.split('\n').length, 3);
  assert.equal(r.truncated, false);
  assert.equal(ctx.renderSlice(r).includes(r.body), true);
});

test('срез --head и --tail берутся от краёв файла', () => {
  const head = ctx.sliceFile(ROOT, 'src/shell.html', { head: 2 });
  const tail = ctx.sliceFile(ROOT, 'src/shell.html', { tail: 2 });
  const all = read('src/shell.html').replace(/\n$/, '').split('\n');
  assert.equal(head.body, all.slice(0, 2).join('\n'));
  assert.equal(tail.body, all.slice(-2).join('\n'));
});

test('срез --key достаёт верхний ключ JSON без чтения файла целиком', () => {
  const r = ctx.sliceFile(ROOT, 'project/catalog.json', { key: 'status' });
  assert.equal(r.body, JSON.stringify(JSON.parse(read('project/catalog.json')).status, null, 2));
  assert.match(r.note, /ключ «status»/);
});

test('срез --grep печатает совпадения с номерами строк', () => {
  const r = ctx.sliceFile(ROOT, 'src/core.js', { grep: 'FORMAT_VERSION' });
  assert.match(r.note, /совпадений/);
  assert.match(r.body, /^\d+: /m);
});

test('срез режется по потолку символов и сообщает об этом', () => {
  const r = ctx.sliceFile(ROOT, 'project/signal_map.json', { key: 'rows_data', chars: 500 });
  assert.equal(r.truncated, true);
  assert.equal(r.body.length, 500);
  assert.ok(r.windowChars > 500);
  assert.match(ctx.renderSlice(r), /показано 500 из/);
});

test('срез не превышает обрезку bash по умолчанию', () => {
  const r = ctx.sliceFile(ROOT, 'project/signal_map.json', { key: 'rows_data' });
  assert.ok(r.body.length <= ctx.DEFAULT_SLICE_CHARS);
  assert.ok(ctx.DEFAULT_SLICE_CHARS < ctx.CAP_BASH_CHARS);
});

test('срез отклоняет плохие запросы понятными сообщениями', () => {
  assert.throws(() => ctx.sliceFile(ROOT, 'нет-такого.js', {}), /нет файла/);
  assert.throws(() => ctx.sliceFile(ROOT, 'src/shell.html', { lines: '1-2-3' }), /вид A-B/);
  assert.throws(() => ctx.sliceFile(ROOT, 'src/shell.html', { lines: '999-1000' }), /пустое окно/);
  assert.throws(() => ctx.sliceFile(ROOT, 'src/shell.html', { key: 'x' }), /корректный JSON/);
  assert.throws(() => ctx.sliceFile(ROOT, 'project/catalog.json', { key: 'нет-ключа' }), /доступны:/);
  assert.throws(() => ctx.sliceFile(ROOT, 'src/core.js', { grep: '(' }), /некорректное выражение/);
});

test('гейт зелёный на реальном репозитории', () => {
  assert.deepEqual(ctx.check(ctx.buildManifest(ROOT)), []);
});

test('гейт ловит нечитаемый исходник, превышение бюджета и устаревшую SKIP-запись', () => {
  const skip = (f) => ({ file: f, bytes: 1, lines: 1, tokens: 1, verdict: 'SKIP', reason: '' });
  const base = ['index.html', 'src/styles.css', 'package-lock.json'].map(skip);

  const bigSrc = [...base, { file: 'src/core.js', bytes: 300 * 1024, lines: 100, tokens: 90000, verdict: 'SLICE', reason: '' }];
  assert.deepEqual(ctx.check(bigSrc), ['src/core.js не читается целиком (SLICE, 300.0 KB) — разбейте файл']);

  const overBudget = [...base, { file: 'src/core.js', bytes: 100, lines: 10, tokens: 999999, verdict: 'READ', reason: '' }];
  assert.match(ctx.check(overBudget)[0], /больше бюджета/);

  const stale = base.filter((e) => e.file !== 'package-lock.json');
  assert.match(ctx.check(stale)[0], /больше не существует/);
});

test('разбор аргументов: флаги, значения, ошибки', () => {
  assert.deepEqual(ctx.parseArgs(['map']).cmd, 'map');
  const opts = ctx.parseArgs(['slice', 'project/catalog.json', '--lines', '1-5', '--chars', '100', '--budget', '500']).opts;
  assert.equal(opts.file, 'project/catalog.json');
  assert.equal(opts.lines, '1-5');
  assert.equal(opts.chars, 100);
  assert.equal(opts.budget, 500);
  assert.equal(ctx.parseArgs(['map', '--json']).opts.json, true);
  assert.equal(ctx.parseArgs(['slice', 'a', '--head', '2']).opts.head, 2);
  assert.equal(ctx.parseArgs(['slice', 'a', '--tail', '2']).opts.tail, 2);
  assert.equal(ctx.parseArgs(['slice', 'a', '--key', 'k']).opts.key, 'k');
  assert.equal(ctx.parseArgs(['slice', 'a', '--grep', 'g']).opts.grep, 'g');
  assert.throws(() => ctx.parseArgs(['map', '--budget']), /не задано значение/);
  assert.throws(() => ctx.parseArgs(['map', '--нет']), /неизвестный параметр/);
  assert.throws(() => ctx.parseArgs(['map', 'a', 'b']), /лишний аргумент/);
});

test('main: map печатает карту и возвращает 0', () => {
  const io = collect();
  assert.equal(ctx.main(['map'], io), 0);
  assert.match(io.out.join('\n'), /Бюджет контекста/);
  assert.equal(io.err.length, 0);
});

test('main: map --json отдаёт разбираемый JSON', () => {
  const io = collect();
  assert.equal(ctx.main(['map', '--json'], io), 0);
  assert.ok(JSON.parse(io.out.join('\n')).summary.files > 0);
});

test('main: slice отдаёт окно, а без файла — ошибку с кодом 2', () => {
  const ok = collect();
  assert.equal(ctx.main(['slice', 'src/shell.html', '--head', '1'], ok), 0);
  assert.match(ok.out.join('\n'), /src\/shell\.html/);

  const bad = collect();
  assert.equal(ctx.main(['slice'], bad), 2);
  assert.match(bad.err.join('\n'), /укажите файл/);
});

test('main: check зелёный, а на непроходимом бюджете — красный', () => {
  const ok = collect();
  assert.equal(ctx.main(['check'], ok), 0);
  assert.match(ok.out.join('\n'), /исходники читаемы/);

  const bad = collect();
  assert.equal(ctx.main(['check', '--budget', '1'], bad), 1);
  assert.match(bad.err.join('\n'), /больше бюджета/);
});

test('main: неизвестная команда и пустой вызов печатают справку с кодом 2', () => {
  for (const argv of [[], ['нет-такой'], ['map', '--нет']]) {
    const io = collect();
    assert.equal(ctx.main(argv, io), 2);
    assert.match([...io.out, ...io.err].join('\n'), /Использование|неизвестный параметр/);
  }
});

test('main: сбой среза возвращает 1 и сообщение, а не исключение', () => {
  const io = collect();
  assert.equal(ctx.main(['slice', 'нет-такого.js'], io), 1);
  assert.match(io.err.join('\n'), /нет файла/);
});
