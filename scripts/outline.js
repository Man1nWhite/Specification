#!/usr/bin/env node
// Карта репозитория для агента: что читать, чем и в каком порядке.
//
// Вывод подогнан под лимиты окружения: 20 000 символов stdout у bash, 256 КБ и
// 10 000 строк у read_file, конечное окно контекста. Поэтому по умолчанию это
// индекс объявлений с номерами строк (дальше читают нужный диапазон через
// read_file offset/limit), а не содержимое файлов.
//
// Запуск:
//   npm run outline                         # индекс объявлений src/ и scripts/
//   node scripts/outline.js --stats         # размер и цена чтения каждого файла
//   node scripts/outline.js --file tests/routing.test.js   # один файл целиком
//   node scripts/outline.js --find buildScheme             # где объявлено
//   node scripts/outline.js --json          # то же машинно, для скриптов
//   node scripts/outline.js --budget 4000   # ужать вывод
const fs = require('node:fs');
const path = require('node:path');

const ROOT = path.join(__dirname, '..');

// Лимиты, под которые подогнан вывод (см. AGENTS.md, «Бюджет контекста агента»).
// Бюджет считается в байтах UTF-8: кириллица занимает два байта, и предел
// stdout в 20 000 символов при таком счёте не превышается никогда.
const DEFAULT_BUDGET = 18000;
const BYTES_PER_TOKEN = 3.6; // оценка для русского текста и JS с комментариями
const READ_BYTES_CAP = 256 * 1024; // read_file: не больше 256 КБ за вызов
const READ_LINES_CAP = 10000; // read_file: не больше 10 000 строк за вызов
const CHUNK_BYTES = 160 * 1024; // части режем с запасом до лимита
const CHUNK_LINES = 2000;
const FIND_LIMIT = 40;
const TITLE_MAX = 90;

const SKIP_DIRS = new Set([
  '.git',
  'node_modules',
  '.venv',
  '__pycache__',
  'coverage',
  'dist',
  'build',
  '.next',
  '.cache',
  '.ruff_cache',
  '.pytest_cache',
]);

// Порядок разделов: сначала то, что правят руками, потом данные и копии.
const AREA_ORDER = ['src', 'scripts', 'tests', 'schema', 'vendor', 'project', ''];
// Сгенерированное, скопированное и данные в карту объявлений не входят.
const INDEX_SKIP_AREAS = /^(vendor|project|node_modules)\//;

// Файлы, которые не читают целиком: они сгенерированы или скопированы.
const NOTES = [
  [/^index\.html$/, 'сборка `npm run build` — правьте src/'],
  [/^src\/styles\.css$/, 'сборка Tailwind (`npm run build:css`)'],
  [/^vendor\//, 'копия node_modules (`npm run vendor`)'],
  [/^package-lock\.json$/, 'сгенерирован npm'],
  [/^project\//, 'данные проекта, только выборки'],
  [/^tests\/fixtures\//, 'фикстура — точечно, по ключам'],
];

const DECL_RE =
  /^([ \t]*)(?:(?:async\s+)?function\s+([A-Za-z_$][\w$]*)|(?:const|let|var)\s+([A-Za-z_$][\w$]*)\s*=|class\s+([A-Za-z_$][\w$]*))/;
const TEST_RE = /^([ \t]*)test\s*\(\s*(['"`])((?:[^'"`\\]|\\.)*)/;
const SECTION_RE = /^[ \t]*\/\/\s*[-=]{3,}\s*(.+?)\s*[-=]{3,}\s*$/;

// ---------- Мелочи вывода ----------

const lengthOf = (text) => Buffer.byteLength(text, 'utf8');

function spaced(number) {
  return String(number).replace(/\B(?=(\d{3})+(?!\d))/g, ' ');
}

function plural(count, one, few, many) {
  const mod10 = count % 10;
  const mod100 = count % 100;
  if (mod10 === 1 && mod100 !== 11) return one;
  if (mod10 >= 2 && mod10 <= 4 && (mod100 < 12 || mod100 > 14)) return few;
  return many;
}

function kbText(bytes) {
  return (bytes / 1024).toFixed(1).replace('.', ',');
}

function tokenText(tokens) {
  if (tokens >= 1e6) return `${(tokens / 1e6).toFixed(1).replace('.', ',')}M`;
  return tokens >= 1000 ? `${(tokens / 1000).toFixed(1).replace('.', ',')}k` : String(tokens);
}

function estimateTokens(bytes) {
  return Math.round(bytes / BYTES_PER_TOKEN);
}

// Обрезка вывода по байтам UTF-8: кириллица занимает два байта, поэтому
// режем строку посимвольно с подсчётом длины, а не по индексу символов.
function fitBudget(text, budget) {
  if (lengthOf(text) <= budget) return text;
  const note = `\n… вывод ужат до ${budget} байт: сузьте --budget или смотрите --find`;
  const room = Math.max(0, budget - lengthOf(note));
  let cut = '';
  for (const char of text) {
    if (lengthOf(cut + char) > room) break;
    cut += char;
  }
  const lastBreak = cut.lastIndexOf('\n');
  return `${lastBreak > 0 ? cut.slice(0, lastBreak) : cut}${note}`;
}

// ---------- Обход файлов ----------

function walk(dir, rel, out) {
  const entries = fs.readdirSync(dir, { withFileTypes: true }).sort((a, b) => (a.name < b.name ? -1 : a.name > b.name ? 1 : 0));
  for (const entry of entries) {
    if (SKIP_DIRS.has(entry.name)) continue;
    const next = rel ? `${rel}/${entry.name}` : entry.name;
    if (entry.isDirectory()) walk(path.join(dir, entry.name), next, out);
    else if (entry.isFile()) out.push(next);
  }
  return out;
}

function areaOrder(rel) {
  const area = rel.includes('/') ? rel.split('/')[0] : '';
  const index = AREA_ORDER.indexOf(area);
  return index === -1 ? AREA_ORDER.length : index;
}

// Относительные пути всех файлов репозитория в порядке AREA_ORDER.
function scanFiles(root = ROOT) {
  return walk(root, '', []).sort((a, b) => areaOrder(a) - areaOrder(b) || (a < b ? -1 : a > b ? 1 : 0));
}

// ---------- Размер и цена чтения ----------

function classify(rel) {
  for (const [re, note] of NOTES) if (re.test(rel)) return { read: false, note };
  return { read: true, note: '' };
}

// Части чтения: одновременно держимся под 160 КБ и под 2 000 строк.
function chunkStep(bytes, lines) {
  if (lines <= 0) return CHUNK_LINES;
  const perLine = bytes / lines;
  const byBytes = perLine > 0 ? Math.floor(CHUNK_BYTES / perLine) : CHUNK_LINES;
  return Math.max(1, Math.min(CHUNK_LINES, byBytes || CHUNK_LINES));
}

function infoOf(rel, root = ROOT) {
  const bytes = fs.statSync(path.join(root, rel)).size;
  const text = fs.readFileSync(path.join(root, rel), 'utf8');
  const lines = text === '' ? 0 : text.split('\n').length - (text.endsWith('\n') ? 1 : 0);
  const { read, note } = classify(rel);
  return { path: rel, bytes, lines, tokens: estimateTokens(bytes), read, note };
}

// Файл дороже лимитов read_file — значит его читают частями, а не одним вызовом.
function costHint(info) {
  const over = [];
  if (info.bytes > READ_BYTES_CAP) over.push('256 КБ');
  if (info.lines > READ_LINES_CAP) over.push('10 000 строк');
  if (over.length === 0) return 'одним read_file';
  const step = chunkStep(info.bytes, info.lines);
  const parts = Math.ceil(info.lines / step);
  return `частями: ${over.join(', ')}; по ${spaced(step)} строк, всего ${parts}`;
}

function chunkPlan(info) {
  const step = chunkStep(info.bytes, info.lines);
  const total = Math.ceil(info.lines / step);
  const offsets = [];
  for (let offset = 1; offset <= info.lines && offsets.length < 5; offset += step) offsets.push(offset);
  const tail = total > offsets.length ? ', …' : '';
  return `части read_file: по ${spaced(step)} строк (не больше ${CHUNK_BYTES / 1024} КБ каждая), всего ${total}: offset=${offsets.join(', ')}${tail}`;
}

// ---------- Объявления ----------

function truncateTitle(title) {
  return title.length > TITLE_MAX ? `${title.slice(0, TITLE_MAX - 1)}…` : title;
}

// Баннер «// ---------- X ----------» без слов (линия из одних «=») разделом не считается.
function sectionName(line) {
  const match = SECTION_RE.exec(line);
  if (!match) return '';
  const name = match[1].trim();
  return /[\p{L}\p{N}]/u.test(name) ? name : '';
}

// Заголовок теста: в одной строке («test('…'») или отдельной строкой ниже
// («test(\n  '…'»). Вложенный в цикл тест тоже считается: файлы tests/ — это
// перечни заголовков, по ним ищут нужную проверку.
function testEntry(lines, index) {
  const match = TEST_RE.exec(lines[index]);
  if (match) return { line: index + 1, kind: 't', name: truncateTitle(match[3]), indent: match[1].length };
  const inline = /^([ \t]*)test\s*\(\s*$/.exec(lines[index]);
  if (!inline) return null;
  const next = /^[ \t]*(['"`])((?:[^'"`\\]|\\.)*)/.exec(lines[index + 1] || '');
  if (!next) return null;
  return { line: index + 1, kind: 't', name: truncateTitle(next[2]), indent: inline[1].length };
}

function scanEntries(text) {
  const lines = text.split('\n');
  const sections = [];
  const decls = [];
  lines.forEach((line, index) => {
    const section = sectionName(line);
    if (section) sections.push({ line: index + 1, kind: '§', name: section });
    const decl = DECL_RE.exec(line);
    if (decl) {
      const indent = (decl[1] || '').length;
      const name = decl[2] || decl[3] || decl[4];
      const kind = decl[2] ? 'f' : decl[4] ? 'K' : 'c';
      decls.push({ line: index + 1, kind, name, indent });
      return;
    }
    const found = testEntry(lines, index);
    if (found) decls.push(found);
  });
  return { sections, decls };
}

// Объявления верхнего уровня. Файлы src/ — это UMD-IIFE, поэтому «верх» — это
// минимальный отступ среди объявлений, а не нулевой. Вложенные функции,
// колбэки и поля объектов в карту не попадают; баннеры-разделы остаются
// всегда: по ним ищут участок.
function symbolsOf(text) {
  const { sections, decls } = scanEntries(text);
  if (decls.length === 0) return sections;
  const base = Math.min(...decls.map((d) => d.indent));
  const top = decls.filter((d) => d.indent === base).map(({ line, kind, name }) => ({ line, kind, name }));
  return [...top, ...sections].sort((a, b) => a.line - b.line);
}

// Все заголовки тестов файла, включая вложенные в циклы.
function testsOf(text) {
  return scanEntries(text).decls.filter((d) => d.kind === 't');
}

function isJs(rel) {
  return rel.endsWith('.js');
}

function isIndexOf(rel) {
  return isJs(rel) && !INDEX_SKIP_AREAS.test(rel);
}

function headerOf(info) {
  return `${info.path} · ${spaced(info.lines)} стр · ${kbText(info.bytes)} КБ · ≈${tokenText(info.tokens)} ток`;
}

function entryLines(symbols) {
  const width = Math.max(...symbols.map((s) => String(s.line).length));
  return symbols.map((s) => `${String(s.line).padStart(width)} ${s.kind} ${s.name}`);
}

// ---------- Режимы ----------

function renderStats(infos, budget) {
  const head = ['Размер и цена чтения. Пусто в «цена» — файл читать не нужно.', ''];
  const width = Math.min(38, Math.max(...infos.map((f) => f.path.length)));
  const rows = [`${'файл'.padEnd(width)} ${'КБ'.padStart(8)} ${'строк'.padStart(7)} ${'≈токены'.padStart(8)}  цена`];

  const readable = infos.filter((f) => f.read);
  const fits = readable.filter((f) => f.bytes <= READ_BYTES_CAP && f.lines <= READ_LINES_CAP);
  const sum = (list, key) => list.reduce((acc, f) => acc + f[key], 0);
  const share = ((sum(fits, 'bytes') / Math.max(1, sum(infos, 'bytes'))) * 100).toFixed(1).replace('.', ',');
  const tail = [
    '',
    `всего: ${infos.length} ${plural(infos.length, 'файл', 'файла', 'файлов')} · ${kbText(sum(infos, 'bytes'))} КБ · ≈${spaced(
      estimateTokens(sum(infos, 'bytes')),
    )} токенов`,
    `читаемое целиком (код, тесты, документация): ${fits.length} ${plural(fits.length, 'файл', 'файла', 'файлов')} · ${kbText(sum(fits, 'bytes'))} КБ · ≈${spaced(
      estimateTokens(sum(fits, 'bytes')),
    )} токенов — ${share} % репозитория, но почти всё окно контекста`,
    'дальше — по одной единице: node scripts/outline.js --file <путь>, затем read_file offset/limit',
  ];

  // Итоги и заголовок важнее строк: под них бюджет резервируется заранее.
  const reserved = lengthOf([...head, ...rows, ...tail].join('\n')) + 120;
  let used = lengthOf([...head, rows[0]].join('\n'));
  let shown = 0;
  for (const info of infos) {
    const row = `${info.path.padEnd(width)} ${kbText(info.bytes).padStart(8)} ${spaced(info.lines).padStart(7)} ${tokenText(
      info.tokens,
    ).padStart(8)}  ${info.read ? costHint(info) : `не читать: ${info.note}`}`;
    if (used + lengthOf(row) + 1 > budget - reserved) break;
    rows.push(row);
    used += lengthOf(row) + 1;
    shown += 1;
  }
  if (shown < infos.length) rows.push(`… не показано ${infos.length - shown}: node scripts/outline.js --json`);
  return fitBudget([...head, ...rows, ...tail].join('\n'), budget);
}

function renderIndex(infos, budget) {
  const out = [
    'Индекс объявлений: f функция · c константа · K класс · § раздел. Файлы tests/ — одной строкой;',
    'заголовки тестов и вспомогательные функции файла: node scripts/outline.js --file <путь>.',
  ];
  const reserve = 120;
  let used = lengthOf(out.join('\n'));
  let shown = 0;
  for (const info of infos) {
    const isTestFile = info.path.startsWith('tests/');
    const block = isTestFile
      ? `${headerOf(info)} · тестов: ${info.tests.length}`
      : [headerOf(info), ...entryLines(info.symbols)].join('\n');
    if (used + lengthOf(block) + 2 > budget - reserve) break;
    out.push('', block);
    used += lengthOf(block) + 2;
    shown += 1;
  }
  const rest = infos.length - shown;
  if (rest > 0) out.push('', `… не показано ${rest}: node scripts/outline.js --file <путь> или --budget больше`);
  return fitBudget(out.join('\n'), budget);
}

function renderFile(info, budget) {
  const out = [headerOf(info), `цена: ${info.read ? costHint(info) : `не читать — ${info.note}`}`];
  if (info.lines > CHUNK_LINES || info.bytes > READ_BYTES_CAP) out.push(chunkPlan(info));
  if (info.symbols.length > 0) out.push('', ...entryLines(info.symbols));
  const listed = new Set(info.symbols.filter((s) => s.kind === 't').map((s) => s.line));
  const nested = info.tests.filter((t) => !listed.has(t.line));
  if (nested.length > 0) out.push('', `тесты, вложенные в циклы и блоки (${nested.length}):`, ...entryLines(nested));
  return fitBudget(out.join('\n'), budget);
}

function findSymbols(infos, needle) {
  const query = needle.toLowerCase();
  const hits = [];
  const pool = (info) => {
    const byLine = new Map();
    [...info.symbols, ...info.tests].forEach((s) => byLine.set(`${s.line}:${s.name}`, s));
    return [...byLine.values()].sort((a, b) => a.line - b.line);
  };
  for (const info of infos) {
    for (const symbol of pool(info)) {
      if (symbol.name.toLowerCase().includes(query)) hits.push(`${info.path}:${symbol.line} · ${symbol.kind} · ${symbol.name}`);
      if (hits.length >= FIND_LIMIT) break;
    }
    if (hits.length >= FIND_LIMIT) break;
  }
  if (hits.length === 0) return `«${needle}» не найдено среди объявлений верхнего уровня и заголовков тестов`;
  const tail = hits.length >= FIND_LIMIT ? `\n… первые ${FIND_LIMIT} совпадений` : '';
  return `${hits.join('\n')}${tail}\nдальше: read_file offset=<строка> limit=<сколько нужно>`;
}

const USAGE = [
  'Usage: node scripts/outline.js [режим] [--budget N]',
  '  (без флагов)        индекс объявлений src/ и scripts/',
  '  --stats             размер, строки, ≈токены и цена чтения каждого файла',
  '  --file <путь>       один файл: объявления, заголовки тестов, части чтения',
  '  --find <имя>        где объявлен символ или тест (файл:строка)',
  '  --json              машинный вывод по всем файлам (длиннее лимита stdout — в файл или в jq)',
  '  --budget <N>        предел длины вывода в байтах (по умолчанию 18000)',
].join('\n');

function parseArgs(argv) {
  const opts = { mode: 'index', budget: DEFAULT_BUDGET, target: '' };
  for (let i = 0; i < argv.length; i += 1) {
    const arg = argv[i];
    if (arg === '--stats') opts.mode = 'stats';
    else if (arg === '--json') opts.mode = 'json';
    else if (arg === '--help' || arg === '-h') opts.mode = 'help';
    else if (arg === '--file' || arg === '--find') {
      opts.mode = arg === '--file' ? 'file' : 'find';
      opts.target = argv[i + 1] || '';
      i += 1;
      if (!opts.target) return { error: `${arg} требует значение` };
    } else if (arg === '--budget') {
      const value = Number(argv[i + 1]);
      i += 1;
      if (!Number.isFinite(value) || value < 200) return { error: '--budget требует число не меньше 200' };
      opts.budget = Math.floor(value);
    } else return { error: `неизвестный аргумент: ${arg}` };
  }
  return opts;
}

// Собирает сведения по всем файлам один раз: режимы отличаются только выводом.
function collect(root = ROOT) {
  return scanFiles(root).map((rel) => {
    const info = infoOf(rel, root);
    const text = isJs(rel) ? fs.readFileSync(path.join(root, rel), 'utf8') : '';
    info.symbols = text ? symbolsOf(text) : [];
    info.tests = text ? testsOf(text) : [];
    return info;
  });
}

function main(argv, root = ROOT) {
  const opts = parseArgs(argv);
  if (opts.error) return { code: 2, text: `${opts.error}\n${USAGE}` };
  if (opts.mode === 'help') return { code: 0, text: USAGE };

  const infos = collect(root);
  if (opts.mode === 'stats') return { code: 0, text: renderStats(infos, opts.budget) };
  if (opts.mode === 'json') {
    const bytes = infos.reduce((acc, f) => acc + f.bytes, 0);
    const totals = { files: infos.length, bytes, tokens: estimateTokens(bytes) };
    return { code: 0, text: JSON.stringify({ totals, files: infos }, null, 2) };
  }
  if (opts.mode === 'file') {
    const info = infos.find((f) => f.path === path.normalize(opts.target));
    if (!info) return { code: 2, text: `файл не найден в репозитории: ${opts.target}` };
    return { code: 0, text: renderFile(info, opts.budget) };
  }
  if (opts.mode === 'find') return { code: 0, text: findSymbols(infos, opts.target) };
  return {
    code: 0,
    text: renderIndex(
      infos.filter((f) => isIndexOf(f.path) && f.symbols.length > 0),
      opts.budget,
    ),
  };
}

if (require.main === module) {
  const { code, text } = main(process.argv.slice(2));
  // Ошибки — в stderr: вызывающий скрипт получает и код возврата, и причину.
  (code === 0 ? process.stdout : process.stderr).write(`${text}\n`);
  process.exitCode = code;
}

module.exports = {
  ROOT,
  DEFAULT_BUDGET,
  READ_BYTES_CAP,
  READ_LINES_CAP,
  CHUNK_LINES,
  FIND_LIMIT,
  scanFiles,
  symbolsOf,
  testsOf,
  classify,
  chunkStep,
  chunkPlan,
  costHint,
  estimateTokens,
  spaced,
  plural,
  fitBudget,
  kbText,
  tokenText,
  headerOf,
  infoOf,
  isJs,
  isIndexOf,
  scanEntries,
  renderStats,
  renderIndex,
  renderFile,
  findSymbols,
  collect,
  parseArgs,
  main,
  USAGE,
};
