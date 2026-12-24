// Локальный сервер: не падает на кривых адресах и не отдаёт служебные файлы.
const assert = require('node:assert/strict');
const test = require('node:test');
const { createServer, resolveFile, serverAddress } = require('../scripts/serve.js');

test('по умолчанию сервер слушает только этот компьютер', () => {
  // Репозиторий содержит файлы проекта с данными заказчика: бинд на все
  // интерфейсы должен быть осознанным выбором (HOST=0.0.0.0), а не умолчанием.
  assert.deepEqual(serverAddress({}), { port: 8000, host: '127.0.0.1' });
  assert.deepEqual(serverAddress({ HOST: '0.0.0.0' }).host, '0.0.0.0');
  assert.deepEqual(serverAddress({ PORT: '9000' }), { port: 9000, host: '127.0.0.1' });
  assert.equal(serverAddress({ PORT: 'abc' }).port, 8000, 'мусор в PORT даёт порт по умолчанию');
});

test('сервер переживает некорректные запросы и не отдаёт .git и node_modules', async (t) => {
  const server = createServer();
  await new Promise((resolve, reject) => {
    server.once('error', reject);
    server.listen(0, '127.0.0.1', resolve);
  });
  t.after(() => new Promise(resolve => {
    server.closeAllConnections();
    server.close(resolve);
  }));
  const request = p => fetch(`http://127.0.0.1:${server.address().port}${p}`);
  const status = async p => (await request(p)).status;
  assert.equal(await status('/%E0%A4%A'), 400, 'битая percent-последовательность');
  assert.equal(await status('/%00'), 400, 'нулевой байт');
  assert.equal(await status('/%ZZ'), 400, 'некорректное percent-кодирование');
  assert.equal(await status('/.git/config'), 403);
  assert.equal(await status('/.github/workflows/ci.yml'), 403);
  assert.equal(await status('/src/%2e%2e/.git/config'), 403, 'скрытый каталог после нормализации');
  assert.equal(await status('/node_modules/react/package.json'), 403);
  assert.equal(await status('/src/%2e%2e/node_modules/react/package.json'), 403);
  assert.equal(await status('/..%2fpackage.json'), 403, 'выход за корень');
  assert.equal(await status('/missing-file'), 404);
  const page = await request('/');
  assert.equal(page.status, 200, 'сервер жив после всех запросов');
  assert.equal(page.headers.get('x-content-type-options'), 'nosniff');
  assert.match(page.headers.get('content-type'), /^text\/html/);
  assert.match(await page.text(), /Генератор структурных схем/);
});


test('сервер отвечает только GET и HEAD: остальным методам — 405 со списком Allow', async (t) => {
  const server = createServer();
  await new Promise((resolve, reject) => {
    server.once('error', reject);
    server.listen(0, '127.0.0.1', resolve);
  });
  t.after(() => new Promise(resolve => {
    server.closeAllConnections();
    server.close(resolve);
  }));
  const url = p => `http://127.0.0.1:${server.address().port}${p}`;
  for (const method of ['POST', 'PUT', 'DELETE', 'PATCH', 'OPTIONS']) {
    const res = await fetch(url('/'), { method });
    assert.equal(res.status, 405, method);
    assert.equal(res.headers.get('allow'), 'GET, HEAD', `Allow у ${method}`);
    assert.equal(await res.text(), 'Method not allowed', `тело у ${method}`);
  }
  const head = await fetch(url('/'), { method: 'HEAD' });
  assert.equal(head.status, 200);
  assert.match(head.headers.get('content-type'), /^text\/html/);
  assert.equal(await head.text(), '', 'HEAD без тела');
  const get = await fetch(url('/'));
  const body = await get.text();
  assert.equal(get.status, 200);
  assert.equal(Number(head.headers.get('content-length')), Buffer.byteLength(body), 'HEAD сообщает размер ресурса');
  assert.equal(Number(get.headers.get('content-length')), Buffer.byteLength(body), 'GET сообщает размер тела');
  const headMissing = await fetch(url('/missing-file'), { method: 'HEAD' });
  assert.equal(headMissing.status, 404);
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
  assert.equal(resolveFile('/package.json', '/').status, 200, 'файл внутри корня «/»');
  assert.equal(resolveFile('/index.html', '/').status, 200);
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
  fs.mkdirSync(path.join(root, '.hidden'));
  fs.mkdirSync(path.join(root, 'node_modules'));
  fs.writeFileSync(path.join(tmp, 'secret'), 'outside');
  fs.writeFileSync(path.join(root, '.hidden', 'secret'), 'hidden');
  fs.writeFileSync(path.join(root, 'node_modules', 'secret'), 'modules');
  fs.writeFileSync(path.join(root, 'public.txt'), 'public');
  try {
    fs.symlinkSync(path.join(tmp, 'secret'), path.join(root, 'outside.txt'));
    fs.symlinkSync('.hidden', path.join(root, 'hidden-link'));
    fs.symlinkSync('node_modules', path.join(root, 'modules-link'));
    fs.symlinkSync('public.txt', path.join(root, 'public-link'));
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
  await new Promise(resolve => server.listen(0, '127.0.0.1', resolve));
  t.after(() => new Promise(resolve => server.close(() => { fs.rmSync(tmp, { recursive: true, force: true }); resolve(); })));
  const request = p => fetch(`http://127.0.0.1:${server.address().port}${p}`);
  for (const p of ['/outside.txt', '/hidden-link/secret', '/modules-link/secret']) {
    assert.equal((await request(p)).status, 403, p);
  }
  assert.equal(await (await request('/public-link')).text(), 'public');
});
