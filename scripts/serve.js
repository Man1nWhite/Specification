#!/usr/bin/env node
// Простой статический сервер для предпросмотра: npm start → http://localhost:8000/
// (страница работает и без сервера — достаточно открыть index.html в браузере).
const http = require('node:http');
const fs = require('node:fs');
const path = require('node:path');
const { createHash } = require('node:crypto');

const ROOT = path.join(__dirname, '..');
const TYPES = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.svg': 'image/svg+xml',
};
const NO_HASHES = { script: [], style: [] };

// Страница автономна (тесты запрещают внешние ресурсы), поэтому политика разрешает
// только своё. Скрипты и стили встроены в index.html, и разрешены они по SHA-256 их
// содержимого, а не через 'unsafe-inline': любой чужой инлайн-скрипт не запустится.
// Хеши считаются заново при каждом ответе, поэтому пересборка index.html не требует
// перезапуска сервера. connect-src 'none' — запросов нет; frame-ancestors/X-Frame-Options
// закрывают встраивание, base-uri/form-action — подмену базы и отправку форм.
const sha256 = (text) => `'sha256-${createHash('sha256').update(text, 'utf8').digest('base64')}'`;

// Хеши инлайн-блоков собранной страницы. Скрипты с src не попадают в регулярку:
// сборка выводит инлайн-блоки только как голое <script> и <style>.
function inlineHashes(html) {
  const collect = (re) => [...html.matchAll(re)].map((m) => sha256(m[1]));
  return { script: collect(/<script>([\s\S]*?)<\/script>/g), style: collect(/<style>([\s\S]*?)<\/style>/g) };
}

function policyFor(hashes) {
  const list = (items) => items.map((h) => ` ${h}`).join('');
  return [
    "default-src 'self'",
    `script-src 'self'${list(hashes.script)}`,
    `style-src 'self'${list(hashes.style)}`,
    "img-src 'self' data: blob:",
    "font-src 'self'",
    "connect-src 'none'",
    "object-src 'none'",
    "base-uri 'none'",
    "form-action 'none'",
    "frame-ancestors 'none'",
  ].join('; ');
}

// Предпросмотр в хостингах/IDE открывает страницу во встроенном фрейме, а
// X-Frame-Options: DENY и frame-ancestors 'none' его блокируют и оставляют
// пустое окно. ALLOW_EMBED=1 осознанно снимает только эти две директивы;
// остальная политика и список отдаваемых файлов не меняются.
function headersFor(embed, hashes = NO_HASHES) {
  const csp = policyFor(hashes)
    .split('; ')
    .map((d) => (embed && d.startsWith('frame-ancestors') ? 'frame-ancestors *' : d))
    .join('; ');
  const headers = {
    'X-Content-Type-Options': 'nosniff',
    'Referrer-Policy': 'no-referrer',
    'Content-Security-Policy': csp,
  };
  if (!embed) headers['X-Frame-Options'] = 'DENY';
  return headers;
}

// Политика для конкретного корня: хеши берутся из текущего index.html корня.
function headersForRoot(root, embed) {
  let hashes = NO_HASHES;
  try {
    hashes = inlineHashes(fs.readFileSync(path.join(root, 'index.html'), 'utf8'));
  } catch (_) {
    // Без index.html хешей нет: политика остаётся строгой ('self' без инлайна).
  }
  return headersFor(embed, hashes);
}

// По умолчанию отдаём только файлы, которые нужны самой странице: индекс,
// src/ и vendor/. Остальное (project/, tests/, схема и остальной репозиторий) —
// не публичное: dev-сервер не должен выставлять его в сеть. Список намеренно
// узкий.
const isRuntimePath = (rel) => {
  const head = rel.split(path.sep)[0];
  return rel === 'index.html' || head === 'src' || head === 'vendor';
};

// Кривые адреса — 400, а не падение процесса. Выход за корень, скрытые каталоги
// (.git, .github) и node_modules запрещены, в том числе после декодирования пути.
function resolveFile(reqUrl, root = ROOT) {
  root = path.resolve(root);
  let urlPath;
  try {
    urlPath = decodeURIComponent(new URL(reqUrl, 'http://x').pathname);
  } catch (_) {
    return { status: 400 };
  }
  if (urlPath.includes('\0')) return { status: 400 };
  const file = path.normalize(path.join(root, urlPath === '/' ? 'index.html' : urlPath));
  // Проверка через path.relative, а не startsWith(root + path.sep): при корне '/'
  // тот всегда дал бы 403. Так же, как и проверка настоящего пути ниже.
  const rel = path.relative(root, file);
  if (!rel || rel === '..' || rel.startsWith('..' + path.sep) || path.isAbsolute(rel)) return { status: 403 };
  if (rel.split(path.sep).some((p) => p.startsWith('.') || p === 'node_modules')) return { status: 403 };
  if (!isRuntimePath(rel)) return { status: 403 };
  return { status: 200, file };
}

function createServer(root = ROOT, options = {}) {
  const embed = options.embed === undefined ? process.env.ALLOW_EMBED === '1' : options.embed;
  return http.createServer((req, res) => {
    const headers = headersForRoot(root, embed);
    // Сервер только читает файлы: остальным методам — явный 405 со списком
    // разрешённых. HEAD получает заголовки без тела, как требует HTTP.
    if (req.method !== 'GET' && req.method !== 'HEAD') {
      res.writeHead(405, { Allow: 'GET, HEAD', ...headers });
      res.end('Method not allowed');
      return;
    }
    const head = req.method === 'HEAD';
    const respond = (status, extra, body) => {
      res.writeHead(status, { ...headers, ...extra });
      res.end(head ? undefined : body);
    };
    const { status, file } = resolveFile(req.url, root);
    if (status !== 200) {
      respond(status, undefined, status === 400 ? 'Bad request' : 'Forbidden');
      return;
    }
    // Символическая ссылка внутри корня не должна вести наружу или в скрытый
    // каталог: проверяем и настоящий путь, а не только текст адреса.
    fs.realpath(root, (rootError, realRoot) => {
      if (rootError) {
        respond(404, undefined, 'Not found');
        return;
      }
      fs.realpath(file, (pathError, realFile) => {
        if (pathError) {
          respond(404, undefined, 'Not found');
          return;
        }
        const relative = path.relative(realRoot, realFile);
        if (
          !relative ||
          relative === '..' ||
          relative.startsWith('..' + path.sep) ||
          path.isAbsolute(relative) ||
          relative.split(path.sep).some((p) => p.startsWith('.') || p === 'node_modules') ||
          !isRuntimePath(relative)
        ) {
          respond(403, undefined, 'Forbidden');
          return;
        }
        fs.readFile(realFile, (err, data) => {
          if (err) {
            respond(404, undefined, 'Not found');
            return;
          }
          respond(
            200,
            {
              'Content-Type': TYPES[path.extname(realFile)] || 'application/octet-stream',
              'Content-Length': data.length,
              'Cache-Control': 'no-cache',
            },
            data,
          );
        });
      });
    });
  });
}

function main() {
  const port = Number(process.env.PORT) || 8000;
  // По умолчанию — только loopback: HOST=0.0.0.0 включает доступ из сети
  // осознанно, и тогда сервер отдаёт лишь index.html, src/ и vendor/.
  const host = process.env.HOST || '127.0.0.1';
  const server = createServer().listen(port, host, () => console.log(`Structural Scheme: http://localhost:${port}/`));
  return server;
}

if (require.main === module) {
  main();
}

module.exports = { createServer, resolveFile, headersFor, headersForRoot, inlineHashes, main };
