// Проверки целостности репозитория: страница работает офлайн, сборка и сгенерированные
// файлы не разошлись с исходниками.
const assert = require('node:assert/strict');
const { execFileSync } = require('node:child_process');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const test = require('node:test');
const { ROOT, read } = require('./helpers');
const { FILES } = require('../scripts/vendor.js');
const { build, OUT, SHELL, inlineCode, inlineCss } = require('../scripts/build.js');

test('каркас страницы ссылается на существующие файлы и не ходит в интернет', () => {
  const html = read(SHELL);
  assert.doesNotMatch(html, /(src|href)="(https?:)?\/\//, 'страница должна работать без интернета');
  const refs = [...html.matchAll(/(?:src|href)="([^"]+)"/g)].map((m) => m[1]);
  assert.ok(refs.length >= 5, 'стили и скрипты подключаются из файлов репозитория');
  refs.forEach((ref) => assert.ok(fs.existsSync(path.join(ROOT, ref)), `${ref} существует`));
});

test('index.html собран из исходников и ничего не требует извне', () => {
  const html = read(OUT);
  assert.equal(html, build(), 'index.html устарел — выполните npm run build');
  assert.doesNotMatch(html, /(src|href)="(https?:)?\/\//, 'в сборке нет внешних ресурсов');
  assert.doesNotMatch(html, /(src|href)="(?!data:)[^"]+"/, 'в сборке нет ссылок на файлы репозитория');
  assert.match(html, /<style>/, 'стили встроены в файл');
  assert.match(html, /ReactDOM/, 'скрипты встроены в файл');
  assert.ok(html.length > 100000, 'в сборку попали библиотеки');
});

test('сборка разбирается как HTML: каркас, стили и семь встроенных скриптов', () => {
  const { JSDOM } = require('jsdom');
  const doc = new JSDOM(read(OUT)).window.document;
  assert.equal(doc.querySelectorAll('link').length, 0, 'внешних <link> нет');
  assert.equal(doc.querySelectorAll('script[src]').length, 0, 'внешних <script src> нет');
  assert.equal(doc.querySelectorAll('style').length, 1, 'стили в одном блоке');
  assert.equal(doc.querySelectorAll('script').length, 8, 'react, react-dom, htm, core, placement, cabinet-view, bu-placement-view, app');
  assert.ok(doc.querySelector('#root'), 'есть точка монтирования приложения');
});

test('vendor/ совпадает с версиями из package.json', () => {
  const pkg = JSON.parse(read('package.json'));
  for (const [dest, src] of Object.entries(FILES)) {
    const name = src.split('/')[0];
    const installed = JSON.parse(read(`node_modules/${name}/package.json`)).version;
    assert.equal(installed, pkg.devDependencies[name], `установлена версия ${name} из package.json (npm ci)`);
    assert.ok(
      fs.readFileSync(path.join(ROOT, 'vendor', dest)).equals(fs.readFileSync(path.join(ROOT, 'node_modules', src))),
      `vendor/${dest} устарел — выполните npm run vendor`,
    );
  }
});

test('src/styles.css собран из актуальных классов (npm run build:css)', (t) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'scheme-css-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const out = path.join(dir, 'styles.css');
  execFileSync(
    process.execPath,
    [
      path.join(ROOT, 'node_modules', 'tailwindcss', 'lib', 'cli.js'),
      '-c',
      'tailwind.config.js',
      '-i',
      'src/tailwind.css',
      '-o',
      out,
      '--minify',
    ],
    { cwd: ROOT, stdio: 'pipe' },
  );
  assert.equal(read('src/styles.css'), fs.readFileSync(out, 'utf8'), 'src/styles.css устарел — выполните npm run build:css');
});

test('все встроенные скрипты index.html — валидный JavaScript', () => {
  // Экранирование «</script» и «<!--» в inlineCode не должно ломать синтаксис:
  // каждый <script> собранной страницы компилируется как есть.
  const vm = require('node:vm');
  const { JSDOM } = require('jsdom');
  const doc = new JSDOM(read(OUT)).window.document;
  const scripts = [...doc.querySelectorAll('script')];
  assert.equal(scripts.length, 8, 'react, react-dom, htm, core, placement, cabinet-view, bu-placement-view, app');
  scripts.forEach((s, i) => {
    assert.ok(s.textContent.trim(), `скрипт ${i + 1} непустой`);
    assert.doesNotThrow(() => new vm.Script(s.textContent), `скрипт ${i + 1} компилируется без ошибок`);
  });
});

test('встроенный код не закрывает <script> раньше времени', () => {
  const { JSDOM } = require('jsdom');
  const code = 'window.s = "a</script><b>" + "<!--<script>" + "</SCRIPT\\t>" + "</script\\n>";';
  const dom = new JSDOM(`<script>${inlineCode(code)}</script><p id="after"></p>`, { runScripts: 'dangerously' });
  assert.equal(dom.window.s, 'a</script><b><!--<script></SCRIPT\t></script\n>');
  assert.ok(dom.window.document.getElementById('after'), 'разметка после скрипта не потерялась');
  assert.equal(dom.window.document.scripts.length, 1);
  dom.window.close();
});

test('экранирование комментария сохраняет значение строки и регулярного выражения', () => {
  const { JSDOM } = require('jsdom');
  const code = 'window.s = "<!--"; window.re = /<!--/u.test(window.s);';
  const dom = new JSDOM(`<script>${inlineCode(code)}</script>`, { runScripts: 'dangerously' });
  assert.equal(dom.window.s, '<!--');
  assert.equal(dom.window.re, true);
  dom.window.close();
});

test('встроенные стили не закрывают <style> раньше времени', () => {
  const { JSDOM } = require('jsdom');
  const css = '.example::before { content: "a</style><b></STYLE >"; }';
  const dom = new JSDOM(`<style>${inlineCss(css)}</style><p id="after" class="example"></p>`);
  const doc = dom.window.document;
  assert.equal(doc.querySelectorAll('style').length, 1);
  assert.ok(doc.getElementById('after'), 'разметка после стилей не потерялась');
  assert.equal(doc.querySelector('#after').tagName, 'P');
  assert.equal(doc.styleSheets[0].cssRules.length, 1, 'CSS разобран как одно правило');
  dom.window.close();
});

test('CLI: node scripts/build.js пересобирает index.html', () => {
  const out = execFileSync(process.execPath, [path.join(ROOT, 'scripts', 'build.js')], { cwd: ROOT, encoding: 'utf8' });
  assert.match(out, /index\.html.*КБ/, 'CLI выводит размер собранной страницы');
  // Сборка соответствует исходникам.
  const html = read(OUT);
  assert.equal(html, build(), 'index.html соответствует исходникам после CLI-сборки');
});

test('CLI: node scripts/build.js --dev использует development-React', () => {
  const out = execFileSync(process.execPath, [path.join(ROOT, 'scripts', 'build.js'), '--dev'], { cwd: ROOT, encoding: 'utf8' });
  assert.match(out, /development-сборка React/, '--dev включает development-сборку');
  // Восстанавливаем production-сборку.
  execFileSync(process.execPath, [path.join(ROOT, 'scripts', 'build.js')], { cwd: ROOT });
});

test('CLI: node scripts/vendor.js копирует библиотеки в vendor/', () => {
  const out = execFileSync(process.execPath, [path.join(ROOT, 'scripts', 'vendor.js')], { cwd: ROOT, encoding: 'utf8' });
  for (const dest of Object.keys(FILES)) {
    assert.match(out, new RegExp(dest.replace('.', '\\.')), `vendor/${dest} скопирован`);
    assert.ok(fs.existsSync(path.join(ROOT, 'vendor', dest)), `vendor/${dest} существует`);
  }
});
