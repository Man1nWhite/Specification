// Локальный сервер: не падает на кривых адресах и не отдаёт служебные файлы.
const assert = require('node:assert/strict');
const test = require('node:test');
const { createServer, resolveFile, headersFor } = require('../scripts/serve.js');

test('сервер переживает некорректные запросы и не отдаёт .git и node_modules', async (t) => {
  const server = createServer();
  await new Promise((resolve, reject) => {
    server.once('error', reject);
    server.listen(0, '127.0.0.1', resolve);
  });
  t.after(
    () =>
      new Promise((resolve) => {
        server.closeAllConnections();
        server.close(resolve);
      }),
  );
  const request = (p) => fetch(`http://127.0.0.1:${server.address().port}${p}`);
  const status = async (p) => (await request(p)).status;
  assert.equal(await status('/%E0%A4%A'), 400, 'битая percent-последовательность');
  assert.equal(await status('/%00'), 400, 'нулевой байт');
  assert.equal(await status('/%ZZ'), 400, 'некорректное percent-кодирование');
  assert.equal(await status('/.git/config'), 403);
  assert.equal(await status('/.github/workflows/ci.yml'), 403);
  assert.equal(await status('/src/%2e%2e/.git/config'), 403, 'скрытый каталог после нормализации');
  assert.equal(await status('/node_modules/react/package.json'), 403);
  assert.equal(await status('/src/%2e%2e/node_modules/react/package.json'), 403);
  assert.equal(await status('/..%2fpackage.json'), 403, 'выход за корень');
  assert.equal(await status('/io-vba/Projects/2026-11-23/%D0%90%D0%A1%D0%A3_%D0%A2%D0%9F.pdf'), 403, 'данные заказчика не отдаются');
  assert.equal(await status('/project/anonymised-project.json'), 403, 'файл проекта вне рантайм-путей');
  assert.equal(await status('/missing-file'), 403, 'несуществующий путь вне рантайм-списка');
  const page = await request('/');
  assert.equal(page.status, 200, 'сервер жив после всех запросов');
  assert.equal(page.headers.get('x-content-type-options'), 'nosniff');
  assert.match(page.headers.get('content-type'), /^text\/html/);
  assert.match(await page.text(), /Генератор структурных схем/);
  // Заголовки безопасности: страница автономна, политика запрещает всё чужое
  // и встраивание; ошибочные ответы несут те же заголовки, что и 200.
  assert.equal(page.headers.get('x-frame-options'), 'DENY');
  assert.equal(page.headers.get('referrer-policy'), 'no-referrer');
  const csp = page.headers.get('content-security-policy') || '';
  assert.match(csp, /default-src 'self'/, 'CSP: только свои источники');
  assert.match(csp, /connect-src 'none'/, 'CSP: сетевых запросов страница не делает');
  assert.match(csp, /frame-ancestors 'none'/, 'CSP: встраивание запрещено');
  const denied = await request('/.git/config');
  assert.equal(denied.headers.get('x-content-type-options'), 'nosniff', 'nosniff и на 403');
  assert.equal(denied.headers.get('x-frame-options'), 'DENY', 'X-Frame-Options и на 403');
  assert.match(denied.headers.get('content-security-policy') || '', /default-src 'self'/, 'CSP и на 403');
});

test('сервер отвечает только GET и HEAD: остальным методам — 405 со списком Allow', async (t) => {
  const server = createServer();
  await new Promise((resolve, reject) => {
    server.once('error', reject);
    server.listen(0, '127.0.0.1', resolve);
  });
  t.after(
    () =>
      new Promise((resolve) => {
        server.closeAllConnections();
        server.close(resolve);
      }),
  );
  const url = (p) => `http://127.0.0.1:${server.address().port}${p}`;
  for (const method of ['POST', 'PUT', 'DELETE', 'PATCH', 'OPTIONS']) {
    const res = await fetch(url('/'), { method });
    assert.equal(res.status, 405, method);
    assert.equal(res.headers.get('allow'), 'GET, HEAD', `Allow у ${method}`);
    assert.equal(await res.text(), 'Method not allowed', `тело у ${method}`);
  }
  const head = await fetch(url('/'), { method: 'HEAD' });
  assert.equal(head.status, 200);
  assert.match(head.headers.get('content-type'), /^text\/html/);
  assert.equal(head.headers.get('x-frame-options'), 'DENY', 'заголовки безопасности есть и у HEAD');
  assert.equal(await head.text(), '', 'HEAD без тела');
  const get = await fetch(url('/'));
  const body = await get.text();
  assert.equal(get.status, 200);
  assert.equal(Number(head.headers.get('content-length')), Buffer.byteLength(body), 'HEAD сообщает размер ресурса');
  assert.equal(Number(get.headers.get('content-length')), Buffer.byteLength(body), 'GET сообщает размер тела');
  const headMissing = await fetch(url('/missing-file'), { method: 'HEAD' });
  assert.equal(headMissing.status, 403);
  assert.equal(await headMissing.text(), '', 'HEAD на 404 без тела');
  const headHidden = await fetch(url('/.git/config'), { method: 'HEAD' });
  assert.equal(headHidden.status, 403);
  assert.equal(await headHidden.text(), '', 'HEAD на 403 без тела');
});

test('resolveFile работает при корне «/»: скрытые каталоги закрыты, выход за корень запрещён', () => {
  const fs = require('node:fs');
  const os = require('node:os');
  const path = require('node:path');
  // Раньше проверка startsWith(root + path.sep) при корне '/' давала 403 везде.
  assert.equal(resolveFile('/index.html', '/').status, 200);
  assert.equal(resolveFile('/src/core.js', '/').status, 200, 'src/ — рантайм страницы');
  assert.equal(resolveFile('/vendor/react.production.min.js', '/').status, 200);
  // Всё остальное — не публичное: сервер не отдаёт ни репозиторий, ни данные
  // заказчика из io-vba/Projects/.
  assert.equal(resolveFile('/package.json', '/').status, 403);
  assert.equal(resolveFile('/README.md', '/').status, 403);
  assert.equal(resolveFile('/project/anonymised-project.json', '/').status, 403);
  assert.equal(resolveFile('/io-vba/Projects/2026-11-23/%D0%9A%D0%9F-1.xlsm', '/').status, 403);
  assert.equal(resolveFile('/.git/config', '/').status, 403);
  assert.equal(resolveFile('/node_modules/react/package.json', '/').status, 403);
  assert.equal(resolveFile('/%00', '/').status, 400);
  // Обычный корень: выход за него по-прежнему запрещён (слэш закодирован,
  // иначе URL-парсер нормализовал бы путь раньше resolveFile).
  const root = fs.mkdtempSync(path.join(os.tmpdir(), 'scheme-root-'));
  assert.equal(resolveFile('/..%2fpackage.json', root).status, 403);
  assert.equal(resolveFile('/index.html', root).status, 200);
  fs.rmSync(root, { recursive: true, force: true });
});

test('символические ссылки не открывают файлы вне корня и служебные каталоги', async (t) => {
  const fs = require('node:fs');
  const os = require('node:os');
  const path = require('node:path');
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'scheme-server-'));
  const root = path.join(tmp, 'root');
  fs.mkdirSync(root);
  fs.mkdirSync(path.join(root, 'src'));
  fs.mkdirSync(path.join(root, '.hidden'));
  fs.mkdirSync(path.join(root, 'node_modules'));
  fs.writeFileSync(path.join(tmp, 'secret'), 'outside');
  fs.writeFileSync(path.join(root, '.hidden', 'secret'), 'hidden');
  fs.writeFileSync(path.join(root, 'node_modules', 'secret'), 'modules');
  fs.writeFileSync(path.join(root, 'src', 'public.txt'), 'public');
  fs.writeFileSync(path.join(root, 'secret.txt'), 'repo');
  try {
    fs.symlinkSync(path.join(tmp, 'secret'), path.join(root, 'src', 'outside-link'));
    fs.symlinkSync('../.hidden', path.join(root, 'src', 'hidden-link'));
    fs.symlinkSync('../node_modules', path.join(root, 'src', 'modules-link'));
    fs.symlinkSync('public.txt', path.join(root, 'src', 'public-link'));
  } catch (e) {
    // На Windows символические ссылки требуют developer mode или прав администратора:
    // пропускаем только эту проверку, на Linux/macOS она обязательна.
    if (process.platform === 'win32' && ['EPERM', 'ENOTSUP', 'ENOSYS'].includes(e.code)) {
      fs.rmSync(tmp, { recursive: true, force: true });
      t.skip('символические ссылки недоступны в этой учётной записи Windows (нужны developer mode / права администратора)');
      return;
    }
    throw e;
  }
  const server = createServer(root);
  await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve));
  t.after(
    () =>
      new Promise((resolve) =>
        server.close(() => {
          fs.rmSync(tmp, { recursive: true, force: true });
          resolve();
        }),
      ),
  );
  const request = (p) => fetch(`http://127.0.0.1:${server.address().port}${p}`);
  for (const p of ['/src/outside-link', '/src/hidden-link/secret', '/src/modules-link/secret']) {
    assert.equal((await request(p)).status, 403, p);
  }
  assert.equal(await (await request('/src/public-link')).text(), 'public');
  assert.equal((await request('/secret.txt')).status, 403, 'файл вне рантайм-путей');
});

test('ALLOW_EMBED=1 снимает запрет встраивания и только его', () => {
  const strict = headersFor(false);
  const embed = headersFor(true);
  assert.equal(strict['X-Frame-Options'], 'DENY');
  assert.match(strict['Content-Security-Policy'], /frame-ancestors 'none'/);
  assert.equal(embed['X-Frame-Options'], undefined, 'DENY мешал бы предпросмотру');
  assert.match(embed['Content-Security-Policy'], /frame-ancestors \*/);
  // Остальная политика не ослаблена: скрипты только свои, сеть запрещена.
  assert.match(embed['Content-Security-Policy'], /connect-src 'none'/);
  assert.match(embed['Content-Security-Policy'], /script-src 'self'/);
  assert.doesNotMatch(embed['Content-Security-Policy'], /unsafe-inline/, 'инлайн разрешён только по хешам');
  assert.equal(embed['X-Content-Type-Options'], 'nosniff');
});

test('сервер с embed отдаёт страницу без X-Frame-Options', async (t) => {
  const server = createServer(undefined, { embed: true });
  await new Promise((resolve, reject) => {
    server.once('error', reject);
    server.listen(0, '127.0.0.1', resolve);
  });
  t.after(
    () =>
      new Promise((resolve) => {
        server.closeAllConnections();
        server.close(resolve);
      }),
  );
  const res = await fetch(`http://127.0.0.1:${server.address().port}/`);
  assert.equal(res.status, 200);
  assert.equal(res.headers.get('x-frame-options'), null);
  assert.match(res.headers.get('content-security-policy'), /frame-ancestors \*/);
  // Скрытые файлы по-прежнему не отдаются.
  const secret = await fetch(`http://127.0.0.1:${server.address().port}/.git/config`);
  assert.equal(secret.status, 403);
});

test('CSP разрешает инлайн-скрипты и стили только по хешам их содержимого', async (t) => {
  const fs = require('node:fs');
  const os = require('node:os');
  const path = require('node:path');
  const { createHash } = require('node:crypto');
  const { createServer: make } = require('../scripts/serve.js');
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'scheme-csp-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const hash = (text) => `'sha256-${createHash('sha256').update(text, 'utf8').digest('base64')}'`;
  const page = (script, css) => `<!doctype html><style>\n${css}\n</style><script>\n${script}\n</script><script src="src/app.js"></script>`;
  fs.writeFileSync(path.join(dir, 'index.html'), page('window.a=1', '.a{}'));

  const server = make(dir, { embed: false });
  await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve));
  t.after(() => new Promise((resolve) => server.close(resolve)));
  const url = `http://127.0.0.1:${server.address().port}/`;
  const csp = () => (async () => (await fetch(url)).headers.get('content-security-policy'))();

  let policy = await csp();
  assert.ok(policy.includes(`script-src 'self' ${hash('\nwindow.a=1\n')}`), 'хеш инлайн-скрипта в политике');
  assert.ok(policy.includes(`style-src 'self' ${hash('\n.a{}\n')}`), 'хеш инлайн-стиля в политике');
  assert.doesNotMatch(policy, /unsafe-inline/);

  // Пересборка страницы меняет хеши без перезапуска сервера.
  fs.writeFileSync(path.join(dir, 'index.html'), page('window.a=2', '.a{}'));
  policy = await csp();
  assert.ok(policy.includes(hash('\nwindow.a=2\n')), 'после пересборки политика обновлена');
  assert.ok(!policy.includes(hash('\nwindow.a=1\n')), 'старый хеш больше не разрешён');
});

test('сервер с несуществующим корнем отвечает 404, а не падает', async (t) => {
  const fs = require('node:fs');
  const os = require('node:os');
  const path = require('node:path');
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'scheme-noroot-'));
  const missing = path.join(tmp, 'does-not-exist');
  const server = createServer(missing);
  await new Promise((resolve, reject) => {
    server.once('error', reject);
    server.listen(0, '127.0.0.1', resolve);
  });
  t.after(
    () =>
      new Promise((resolve) => {
        server.closeAllConnections();
        server.close(resolve);
        fs.rmSync(tmp, { recursive: true, force: true });
      }),
  );
  const res = await fetch(`http://127.0.0.1:${server.address().port}/`);
  assert.equal(res.status, 404, 'несуществующий корень → 404');
});

test('сервер на runtime-пути с удалённым файлом отвечает 404', async (t) => {
  const fs = require('node:fs');
  const os = require('node:os');
  const path = require('node:path');
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'scheme-404-'));
  const root = path.join(tmp, 'root');
  fs.mkdirSync(root, { recursive: true });
  fs.mkdirSync(path.join(root, 'src'));
  const server = createServer(root);
  await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve));
  t.after(
    () =>
      new Promise((resolve) => {
        server.closeAllConnections();
        server.close(resolve);
        fs.rmSync(tmp, { recursive: true, force: true });
      }),
  );
  // src/ существует, но файла в нём нет — readFile падает → 404.
  const res = await fetch(`http://127.0.0.1:${server.address().port}/src/missing.js`);
  assert.equal(res.status, 404, 'отсутствующий файл в runtime-пути → 404');
});

test('main() запускает сервер и возвращает его для остановки', async (t) => {
  const { main } = require('../scripts/serve.js');
  process.env.PORT = '0';
  process.env.HOST = '127.0.0.1';
  const server = main();
  t.after(
    () =>
      new Promise((resolve) => {
        server.closeAllConnections();
        server.close(resolve);
      }),
  );
  // Сервер уже слушает — проверяем через fetch.
  await new Promise((resolve) => setTimeout(resolve, 100));
  const res = await fetch(`http://127.0.0.1:${server.address().port}/`);
  assert.equal(res.status, 200, 'сервер от serve.main() отвечает');
});
