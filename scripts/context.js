// Бюджет контекста: карта репозитория и безопасный срез больших файлов.
//
// Зачем. Чтение ограничено тремя рамками окружения, а не репозитория:
//   * read_file отдаёт только начало и конец файла больше 256 КБ;
//   * read_file не показывает больше 10 000 строк за вызов;
//   * stdout/stderr bash обрезается до 20 000 символов на поток.
// Поэтому «прочитать репозиторий целиком» невозможно: ~33 % его байт —
// данные и фикстуры (acceptance/ + project/), которые читаются только
// срезами. Этот скрипт делает ограничения явными и навигируемыми: карта
// говорит, что читать целиком, что только срезами, а что не читать вовсе;
// срез отдаёт окно с потолком по символам, чтобы вывод никогда не упёрся
// в обрезку bash.
//
// Запуск:
//   node scripts/context.js map                  — карта репозитория
//   node scripts/context.js map --budget 700000  — что помещается в бюджет
//   node scripts/context.js map --json           — машинный разбор
//   node scripts/context.js slice <файл> --lines 1-200
//   node scripts/context.js slice <файл> --key rows_data
//   node scripts/context.js slice <файл> --grep 'S00001'
//   node scripts/context.js slice <файл> --head 50 | --tail 50
//   node scripts/context.js check                — гейт: исходники читаемы, бюджет соблюдён

const fs = require('node:fs');
const path = require('node:path');
const { execFileSync } = require('node:child_process');

const ROOT = path.resolve(__dirname, '..');

// Рамки окружения.
const CAP_READ_BYTES = 256 * 1024; // read_file: больше — только начало и конец
const CAP_READ_LINES = 10000; // read_file: больше строк за вызов не отдаёт
const CAP_BASH_CHARS = 20000; // bash: stdout/stderr обрезается по этому пределу
const DEFAULT_SLICE_CHARS = 16000; // с запасом под заголовок и служебные строки
const DEFAULT_BUDGET = 700000; // токенов на набор «читается целиком»

// Сколько байт приходится на токен. Русские комментарии и строки токенизируются
// хуже английского кода, поэтому у текста ставка ниже, у минифицированного — выше.
const CHARS_PER_TOKEN = [
  [/^vendor\//, 3.8],
  [/\.min\./, 3.8],
  [/\.lock$/, 3.5],
  [/\.json$/, 3.4],
  [/\.html$/, 3.2],
  [/\.js$/, 3.2],
  [/\.css$/, 3.0],
  [/\.md$/, 2.9],
  [/\.yml$/, 3.0],
];
const FALLBACK_CPT = 3.3;

// Файлы, которые не читать вовсе: они собраны из исходников, выводятся из
// package.json или минифицированы. Чтение тратит контекст и ничего не даёт —
// источник всегда доступен напрямую.
const SKIP_FILES = {
  'index.html': 'артефакт сборки: источник — src/shell.html + src/*.js',
  'src/styles.css': 'сгенерирован Tailwind: классы — в src/shell.html и src/app.js',
  'package-lock.json': 'выводится из package.json: npm ls --depth=0',
};
const SKIP_PREFIXES = {
  'vendor/': 'минифицированные сторонние библиотеки; версии — в package.json',
  'node_modules/': 'зависимости npm: версии — в package.json',
  '.venv/': 'локальная Python-среда: зависимости — в requirements*.txt',
  'build/': 'сгенерированные артефакты конвейера',
};

const USAGE = [
  'Использование: node scripts/context.js <команда> [параметры]',
  '  map    [--budget N] [--json]   карта репозитория и бюджет',
  '  slice  <файл> [--lines A-B | --key K | --grep R | --head N | --tail N] [--chars N]',
  '  check  [--budget N]            гейт: исходники читаемы, бюджет соблюдён',
].join('\n');

function charsPerToken(file) {
  for (const [re, cpt] of CHARS_PER_TOKEN) if (re.test(file)) return cpt;
  return FALLBACK_CPT;
}

function estimateTokens(file, bytes) {
  return Math.round(bytes / charsPerToken(file));
}

function countLines(text) {
  if (text === '') return 0;
  let n = 0;
  for (let i = 0; i < text.length; i++) if (text.charCodeAt(i) === 10) n++;
  return text.endsWith('\n') ? n : n + 1;
}

// Список отслеживаемых файлов. Вне рабочей копии git — обход дерева вручную.
function listFiles(root) {
  try {
    const out = execFileSync('git', ['ls-files'], { cwd: root, encoding: 'utf8', maxBuffer: 1 << 24 });
    return out.split('\n').filter(Boolean).sort();
  } catch {
    const found = [];
    const walk = (dir, rel) => {
      for (const name of fs.readdirSync(dir)) {
        if (name === '.git' || name === 'node_modules') continue;
        const r = rel ? `${rel}/${name}` : name;
        if (fs.statSync(path.join(dir, name)).isDirectory()) walk(path.join(dir, name), r);
        else found.push(r);
      }
    };
    walk(root, '');
    return found.sort();
  }
}

function skipReason(file) {
  if (SKIP_FILES[file]) return SKIP_FILES[file];
  for (const [prefix, reason] of Object.entries(SKIP_PREFIXES)) {
    if (file.startsWith(prefix)) return reason;
  }
  return null;
}

function classify(file, bytes, lines) {
  const skip = skipReason(file);
  if (skip) return { verdict: 'SKIP', reason: skip };
  if (bytes > CAP_READ_BYTES) {
    return { verdict: 'SLICE', reason: `${Math.round(bytes / 1024)} КБ больше 256 КБ — только срезами` };
  }
  if (lines > CAP_READ_LINES) {
    return { verdict: 'SLICE', reason: `${lines} строк больше 10 000 — только срезами` };
  }
  return { verdict: 'READ', reason: '' };
}

function buildManifest(root = ROOT) {
  return listFiles(root).map((file) => {
    let text;
    try {
      text = fs.readFileSync(path.join(root, file), 'utf8');
    } catch {
      return { file, bytes: 0, lines: 0, tokens: 0, verdict: 'SKIP', reason: 'не читается' };
    }
    const bytes = Buffer.byteLength(text);
    const lines = countLines(text);
    const { verdict, reason } = classify(file, bytes, lines);
    return { file, bytes, lines, tokens: estimateTokens(file, bytes), verdict, reason };
  });
}

function summarize(manifest) {
  const total = (arr, key) => arr.reduce((a, e) => a + e[key], 0);
  const groups = { READ: [], SLICE: [], SKIP: [] };
  for (const e of manifest) groups[e.verdict].push(e);
  return {
    files: manifest.length,
    bytes: total(manifest, 'bytes'),
    tokens: total(manifest, 'tokens'),
    READ: { files: groups.READ.length, bytes: total(groups.READ, 'bytes'), tokens: total(groups.READ, 'tokens') },
    SLICE: { files: groups.SLICE.length, bytes: total(groups.SLICE, 'bytes'), tokens: total(groups.SLICE, 'tokens') },
    SKIP: { files: groups.SKIP.length, bytes: total(groups.SKIP, 'bytes'), tokens: total(groups.SKIP, 'tokens') },
  };
}

function fmtBytes(b) {
  if (b >= 1024 * 1024) return `${(b / 1024 / 1024).toFixed(1)} MB`;
  if (b >= 1024) return `${(b / 1024).toFixed(1)} KB`;
  return `${b} B`;
}

function fmtTokens(t) {
  if (t >= 1000000) return `${(t / 1000000).toFixed(2)}M`;
  if (t >= 1000) return `${Math.round(t / 1000)}k`;
  return String(t);
}

function renderMap(manifest, opts = {}) {
  const budget = opts.budget ?? DEFAULT_BUDGET;
  const s = summarize(manifest);
  if (opts.json) return JSON.stringify({ summary: s, files: manifest }, null, 2);

  const out = [`Бюджет контекста · файлов ${s.files} · ${fmtBytes(s.bytes)} · ~${fmtTokens(s.tokens)} токенов`, ''];
  out.push('  ВЕРДИКТ  размер     строк   ~токенов  файл');
  for (const e of [...manifest].sort((a, b) => b.tokens - a.tokens)) {
    const lines = e.lines ? String(e.lines) : '—';
    out.push(
      `  ${e.verdict.padEnd(7)}  ${fmtBytes(e.bytes).padStart(8)}  ${lines.padStart(6)}  ${fmtTokens(e.tokens).padStart(9)}  ${e.file}${e.reason ? ` — ${e.reason}` : ''}`,
    );
  }
  out.push('');
  for (const v of ['READ', 'SLICE', 'SKIP']) {
    const g = s[v];
    const pct = s.bytes ? ((100 * g.bytes) / s.bytes).toFixed(1) : '0.0';
    out.push(
      `  ${v.padEnd(6)} файлов ${String(g.files).padStart(3)}  ${fmtBytes(g.bytes).padStart(8)}  ~${fmtTokens(g.tokens).padStart(6)} токенов  ${pct.padStart(5)} % байт`,
    );
  }
  out.push('');
  out.push(`Бюджет ${fmtTokens(budget)} токенов:`);
  out.push(`  READ  ~${fmtTokens(s.READ.tokens)} — читается целиком${s.READ.tokens <= budget ? '' : ' (НЕ ПОМЕЩАЕТСЯ)'}`);
  out.push('  SLICE — только срезами: node scripts/context.js slice <файл>');
  out.push('  SKIP  — не читать: источник доступен напрямую');
  return out.join('\n');
}

// Окно файла с потолком по символам: вывод гарантированно короче обрезки bash.
function sliceFile(root, file, opts = {}) {
  const abs = path.join(root, file);
  if (!fs.existsSync(abs)) throw new Error(`нет файла: ${file}`);
  const text = fs.readFileSync(abs, 'utf8');
  const bytes = Buffer.byteLength(text);
  const allLines = text.split('\n');
  const totalLines = allLines.length - (text.endsWith('\n') ? 1 : 0);
  const cap = opts.chars ?? DEFAULT_SLICE_CHARS;

  let body;
  let note;

  if (opts.key !== undefined) {
    let data;
    try {
      data = JSON.parse(text);
    } catch (e) {
      throw new Error(`--key требует корректный JSON: ${e.message}`, { cause: e });
    }
    if (data === null || typeof data !== 'object' || !Object.prototype.hasOwnProperty.call(data, opts.key)) {
      const keys = data && typeof data === 'object' ? Object.keys(data).join(', ') : '—';
      throw new Error(`ключа «${opts.key}» нет; доступны: ${keys}`);
    }
    body = JSON.stringify(data[opts.key], null, 2);
    note = `ключ «${opts.key}», ${fmtBytes(Buffer.byteLength(body))}`;
  } else if (opts.grep !== undefined) {
    let re;
    try {
      re = new RegExp(opts.grep);
    } catch (e) {
      throw new Error(`--grep: некорректное выражение: ${e.message}`, { cause: e });
    }
    const hits = [];
    for (let i = 0; i < totalLines; i++) if (re.test(allLines[i])) hits.push(`${i + 1}: ${allLines[i]}`);
    body = hits.join('\n');
    note = `совпадений по /${opts.grep}/: ${hits.length}`;
  } else {
    let from = 1;
    let to = totalLines;
    if (opts.lines !== undefined) {
      const m = /^(\d+)-(\d+)$/.exec(String(opts.lines));
      if (!m) throw new Error('--lines ожидает вид A-B, например 1-200');
      from = Math.max(1, Number(m[1]));
      to = Number(m[2]);
    } else if (opts.head !== undefined) {
      to = Number(opts.head);
    } else if (opts.tail !== undefined) {
      from = Math.max(1, totalLines - Number(opts.tail) + 1);
    }
    if (to > totalLines) to = totalLines;
    if (from > to) throw new Error(`пустое окно: строки ${from}-${to} вне файла из ${totalLines} строк`);
    body = allLines.slice(from - 1, to).join('\n');
    note = `строки ${from}-${to} из ${totalLines}`;
  }

  const windowChars = body.length;
  const truncated = windowChars > cap;
  if (truncated) body = body.slice(0, cap);
  return {
    file,
    bytes,
    lines: totalLines,
    tokens: estimateTokens(file, bytes),
    note,
    body,
    truncated,
    cap,
    windowChars,
  };
}

function renderSlice(r) {
  const out = [
    `${r.file} · ${fmtBytes(r.bytes)} · ${r.lines} строк · ~${fmtTokens(r.tokens)} токенов`,
    `окно: ${r.note}${r.truncated ? ` · обрезано по потолку ${r.cap} символов` : ''}`,
    '---',
    r.body,
  ];
  if (r.truncated) out.push(`--- [показано ${r.cap} из ${r.windowChars} символов окна]`);
  return out.join('\n');
}

// Гейт: исходники должны читаться целиком, а набор READ — помещаться в бюджет.
function check(manifest, opts = {}) {
  const budget = opts.budget ?? DEFAULT_BUDGET;
  const problems = [];
  for (const e of manifest) {
    // Сгенерированные файлы в src/ (styles.css) освобождены: правило о
    // нечитаемом исходнике касается только рукописного кода.
    if (e.file.startsWith('src/') && !skipReason(e.file) && e.verdict !== 'READ') {
      problems.push(`${e.file} не читается целиком (${e.verdict}, ${fmtBytes(e.bytes)}) — разбейте файл`);
    }
  }
  const s = summarize(manifest);
  if (s.READ.tokens > budget) {
    problems.push(`набор READ ~${fmtTokens(s.READ.tokens)} токенов больше бюджета ${fmtTokens(budget)}`);
  }
  for (const f of Object.keys(SKIP_FILES)) {
    if (!manifest.some((e) => e.file === f)) problems.push(`SKIP-запись «${f}» больше не существует`);
  }
  return problems;
}

function parseArgs(argv) {
  const [cmd, ...rest] = argv;
  const opts = {
    budget: undefined,
    json: false,
    lines: undefined,
    key: undefined,
    grep: undefined,
    head: undefined,
    tail: undefined,
    chars: undefined,
    file: undefined,
  };
  for (let i = 0; i < rest.length; i++) {
    const a = rest[i];
    const next = () => {
      const v = rest[++i];
      if (v === undefined) throw new Error(`при ${a} не задано значение`);
      return v;
    };
    if (a === '--budget') opts.budget = Number(next());
    else if (a === '--json') opts.json = true;
    else if (a === '--lines') opts.lines = next();
    else if (a === '--key') opts.key = next();
    else if (a === '--grep') opts.grep = next();
    else if (a === '--head') opts.head = Number(next());
    else if (a === '--tail') opts.tail = Number(next());
    else if (a === '--chars') opts.chars = Number(next());
    else if (a.startsWith('--')) throw new Error(`неизвестный параметр ${a}`);
    else if (opts.file === undefined) opts.file = a;
    else throw new Error(`лишний аргумент ${a}`);
  }
  return { cmd, opts };
}

// io.log/io.error инъектируются, чтобы main был проверяем без дочернего процесса:
// покрытие не проникает в child_process, и CLI пришлось бы тестировать вслепую.
function main(argv, io) {
  let parsed;
  try {
    parsed = parseArgs(argv);
  } catch (e) {
    io.error(e.message);
    return 2;
  }
  const { cmd, opts } = parsed;
  if (cmd !== 'map' && cmd !== 'slice' && cmd !== 'check') {
    io.log(USAGE);
    return 2;
  }
  try {
    if (cmd === 'map') {
      io.log(renderMap(buildManifest(ROOT), opts));
      return 0;
    }
    if (cmd === 'slice') {
      if (!opts.file) {
        io.error('slice: укажите файл');
        return 2;
      }
      io.log(renderSlice(sliceFile(ROOT, opts.file, opts)));
      return 0;
    }
    const problems = check(buildManifest(ROOT), opts);
    if (problems.length) {
      for (const p of problems) io.error(p);
      return 1;
    }
    io.log('контекст: исходники читаемы, бюджет соблюдён');
    return 0;
  } catch (e) {
    io.error(e.message);
    return 1;
  }
}

module.exports = {
  ROOT,
  CAP_READ_BYTES,
  CAP_READ_LINES,
  CAP_BASH_CHARS,
  DEFAULT_SLICE_CHARS,
  DEFAULT_BUDGET,
  SKIP_FILES,
  charsPerToken,
  estimateTokens,
  countLines,
  listFiles,
  skipReason,
  classify,
  buildManifest,
  summarize,
  fmtBytes,
  fmtTokens,
  renderMap,
  sliceFile,
  renderSlice,
  check,
  parseArgs,
  main,
};

if (require.main === module) {
  process.exitCode = main(process.argv.slice(2), {
    log: (s) => process.stdout.write(`${s}\n`),
    error: (s) => process.stderr.write(`${s}\n`),
  });
}
