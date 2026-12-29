// Сквозные тесты интерфейса: собираем настоящую страницу (scripts/build.js) и
// запускаем её в jsdom. React подменяется development-сборкой, чтобы ловить
// предупреждения, — для этого у сборки есть режим dev.
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const { JSDOM, VirtualConsole } = require('jsdom');
const { ROOT, core } = require('./helpers');
const { build } = require('../scripts/build');

const ORIGIN = 'http://scheme.test/';
const PAGE = build({ dev: true });

function mergedState(title) {
  return core.normalizeState({
    format: 'merged-asutp-project',
    meta: { fileName: 'merged', customer: 'Customer' },
    scheme: {
      format: core.FORMAT,
      version: core.FORMAT_VERSION,
      project: { ...core.PROJECT_DEFAULTS, title },
      opItems: [],
      racks: [],
      netCabs: [],
      autoCabs: [],
    },
  });
}

// Ожидание условия с опросом раз в 20 мс (темпом UI-тестов) до таймаута.
// Возвращает true, если условие наступило; false — по истечении таймаута.
const waitFor = async (predicate, timeoutMs = 10000) => {
  const deadline = Date.now() + timeoutMs;
  for (;;) {
    if (predicate()) return true;
    if (Date.now() >= deadline) return false;
    await new Promise((r) => setTimeout(r, 20));
  }
};

async function openApp({ storage, prepare } = {}) {
  const errors = [];
  const virtualConsole = new VirtualConsole();
  virtualConsole.on('error', (...a) => errors.push(a.join(' ')));
  virtualConsole.on('warn', (...a) => errors.push(a.join(' ')));
  virtualConsole.on('jsdomError', (e) => errors.push(String(e.stack || e)));

  const downloads = [];
  const dialogs = { confirm: true, alerts: [] };
  const dom = new JSDOM(PAGE, {
    url: ORIGIN,
    runScripts: 'dangerously',
    virtualConsole,
    pretendToBeVisual: true,
    beforeParse(w) {
      if (storage) Object.entries(storage).forEach(([k, v]) => w.localStorage.setItem(k, v));
      w.URL.createObjectURL = (blob) => {
        downloads.push({ blob });
        return 'blob:' + downloads.length;
      };
      w.URL.revokeObjectURL = () => {};
      w.HTMLAnchorElement.prototype.click = function () {
        downloads[downloads.length - 1].name = this.download;
      };
      w.confirm = () => dialogs.confirm;
      w.alert = (msg) => dialogs.alerts.push(msg);
      if (prepare) prepare(w);
    },
  });
  const w = dom.window;
  // Автосохранение отложенное (SAVE_DELAY_MS в src/app.js): перед чтением
  // хранилища сбрасываем хвост записи, не дожидаясь таймера.
  const flushSave = () => {
    if (typeof w.__flushSchemeSave === 'function') w.__flushSchemeSave();
  };
  const app = {
    w,
    dom,
    errors,
    downloads,
    dialogs,
    flushSave,
    $: (sel) => w.document.querySelector(sel),
    $$: (sel) => [...w.document.querySelectorAll(sel)],
    svg: () => w.document.querySelector('[data-testid="preview"] svg'),
    svgTexts: () => [...w.document.querySelectorAll('[data-testid="preview"] svg text')].map((t) => t.textContent),
    button: (text) => {
      const b = [...w.document.querySelectorAll('button')].find((x) => x.textContent.trim() === text);
      assert.ok(b, `кнопка «${text}» существует`);
      return b;
    },
    field: (label) => {
      const l = [...w.document.querySelectorAll('label')].find((x) => x.textContent.trim() === label);
      assert.ok(l, `поле «${label}» существует`);
      return l.querySelector('input, textarea') || l.parentElement.querySelector('input, textarea');
    },
    async click(el) {
      el.click();
      await settle();
    },
    async type(el, value) {
      const proto = el.tagName === 'TEXTAREA' ? w.HTMLTextAreaElement.prototype : w.HTMLInputElement.prototype;
      Object.getOwnPropertyDescriptor(proto, 'value').set.call(el, value);
      el.dispatchEvent(new w.Event('input', { bubbles: true }));
      await settle();
    },
    async select(el, value) {
      el.value = value;
      el.dispatchEvent(new w.Event('change', { bubbles: true }));
      await settle();
    },
    async tab(name) {
      await app.click(app.button(name));
    },
    readBlob: (blob) =>
      new Promise((res) => {
        const r = new w.FileReader();
        r.onload = () => res(r.result);
        r.readAsText(blob);
      }),
    stored: () => {
      flushSave();
      return JSON.parse(w.localStorage.getItem(core.STORAGE_KEY));
    },
  };
  const settle = () => new Promise((r) => setTimeout(r, 20));
  assert.ok(await waitFor(() => app.svg()), 'приложение отрисовало схему');
  return app;
}

test('страница загружается и рисует демо-схему без ошибок', async () => {
  const app = await openApp();
  const texts = app.svgTexts();
  assert.ok(texts.includes('Структурная схема комплекса'));
  assert.ok(texts.includes('Шкаф ША-03'));
  assert.equal(app.$$('[data-testid="preview"] svg path').length, core.buildScheme(core.createDefaultState()).conns.length);
  assert.deepEqual(app.errors, []);
  app.w.close();
});

test('изменения в форме сразу видны на схеме и сохраняются в браузере', async () => {
  const app = await openApp();
  await app.type(app.field('Название схемы'), 'Схема котельной');
  assert.ok(app.svgTexts().includes('Схема котельной'));
  assert.equal(app.stored().project.title, 'Схема котельной');

  await app.tab('Шкафы автоматики');
  await app.click(app.button('＋ Добавить шкаф'));
  assert.ok(app.svgTexts().includes('Шкаф ША-04'));
  assert.equal(app.stored().autoCabs.length, 4);
  assert.deepEqual(app.errors, []);
  app.w.close();
});

test('после перезагрузки восстанавливается сохранённый проект', async () => {
  const state = core.createDefaultState();
  state.project.title = 'Сохранённая схема';
  state.racks = [];
  const app = await openApp({ storage: { [core.STORAGE_KEY]: core.serializeState(state) } });
  assert.ok(app.svgTexts().includes('Сохранённая схема'));
  assert.ok(!app.svgTexts().includes('Серверная стойка №1'));
  app.w.close();
});

test('разделённое автосохранение merged-проекта восстанавливается целиком', async () => {
  const app = await openApp({ storage: { [core.STORAGE_KEY]: core.serializeState(mergedState('Merged')) } });
  // Первая правка после загрузки — полный файл одной записью: смена разделов
  // атомарна, частичный отказ не склеит чужие разделы со старой схемой.
  await app.type(app.field('Название схемы'), 'Edited merged');
  app.flushSave();
  const full = app.w.localStorage.getItem(core.STORAGE_KEY);
  assert.ok(JSON.parse(full).meta, 'первая запись — полный файл (атомарно, включая разделы)');
  // Вторая правка: разделы не менялись — пишется только схема (~60 КБ).
  await app.type(app.field('Название схемы'), 'Edited merged again');
  app.flushSave();
  const scheme = app.w.localStorage.getItem(core.STORAGE_KEY);
  const sections = app.w.localStorage.getItem(core.STORAGE_SECTIONS_KEY);
  assert.equal(JSON.parse(scheme).meta, undefined, 'дальнейшие правки пишут только схему');
  assert.equal(JSON.parse(scheme).project.title, 'Edited merged again');
  assert.equal(JSON.parse(sections).meta.customer, 'Customer');
  app.w.close();

  const reloaded = await openApp({
    storage: {
      [core.STORAGE_KEY]: scheme,
      [core.STORAGE_SECTIONS_KEY]: sections,
    },
  });
  assert.ok(reloaded.svgTexts().includes('Edited merged again'));
  await reloaded.tab('Сводка проекта');
  assert.ok(
    reloaded.$('[data-testid="merged-summary"]').textContent.includes('Customer'),
    'разделы проекта восстановлены из отдельного ключа',
  );
  reloaded.w.close();
});

test('старый полный файл не смешивается с устаревшими разделёнными данными', async () => {
  const app = await openApp({
    storage: {
      [core.STORAGE_KEY]: core.serializeState(mergedState('Full saved')),
      [core.STORAGE_SECTIONS_KEY]: JSON.stringify(mergedState('Stale').sections),
    },
  });
  assert.ok(app.svgTexts().includes('Full saved'));
  assert.ok(!app.svgTexts().includes('Stale'));
  app.w.close();
});

test('повреждённые разделённые данные не принимаются за пустой проект', async () => {
  const state = mergedState('Saved');
  const scheme = core.serializeScheme(state);
  const app = await openApp({
    storage: {
      [core.STORAGE_KEY]: scheme,
      [core.STORAGE_SECTIONS_KEY]: '{bad',
    },
  });
  assert.ok(app.$('[data-testid="storage-notice"]'), 'показывается предупреждение');
  const backup = JSON.parse(app.w.localStorage.getItem(core.STORAGE_BACKUP_KEY));
  assert.equal(backup.saved, scheme, 'исходная схема сохранена в копии');
  assert.equal(backup.sections, '{bad', 'исходные разделы сохранены в копии');
  app.w.close();
});

test('отказ автосохранения виден пользователю, а не только в консоли', async () => {
  const app = await openApp({
    prepare(w) {
      const setItem = w.Storage.prototype.setItem;
      w.Storage.prototype.setItem = function (key, value) {
        if (key === core.STORAGE_KEY) throw new DOMException('quota', 'QuotaExceededError');
        return setItem.call(this, key, value);
      };
    },
  });
  assert.equal(app.$('[data-testid="storage-save-error"]'), null);
  await app.type(app.field('Название схемы'), 'Не сохранится');
  app.flushSave();
  // flush синхронный, а React рендерит баннер асинхронно — ждём кадр.
  await new Promise((r) => setTimeout(r, 20));
  const banner = app.$('[data-testid="storage-save-error"]');
  assert.ok(banner, 'баннер об отказе автосохранения показан');
  assert.match(banner.textContent, /Сохранить проект/);
  app.w.close();
});

test('правки за окно автосохранения коалесцируются в одну запись', async () => {
  let writes = 0;
  const app = await openApp({
    prepare(w) {
      const setItem = w.Storage.prototype.setItem;
      w.Storage.prototype.setItem = function (key, value) {
        if (key === core.STORAGE_KEY) writes += 1;
        return setItem.call(this, key, value);
      };
    },
  });
  const title = app.field('Название схемы');
  await app.type(title, 'Раз');
  await app.type(title, 'Раз два');
  await app.type(title, 'Раз два три');
  assert.equal(writes, 0, 'запись отложена: внутри окна синхронных записей нет');
  await new Promise((r) => setTimeout(r, 350));
  assert.equal(writes, 1, 'три правки — одна хвостовая запись, а не три');
  assert.equal(app.stored().project.title, 'Раз два три', 'сохранено последнее состояние');
  app.w.close();
});

test('закрытие вкладки записывает хвост автосохранения (pagehide)', async () => {
  const app = await openApp();
  await app.type(app.field('Название схемы'), 'До закрытия');
  // Правка ещё в отложенном таймере — до pagehide в хранилище ничего не попало.
  assert.equal(app.w.localStorage.getItem(core.STORAGE_KEY), null, 'запись отложена до таймера');
  app.w.dispatchEvent(new app.w.Event('pagehide'));
  assert.equal(
    JSON.parse(app.w.localStorage.getItem(core.STORAGE_KEY)).project.title,
    'До закрытия',
    'pagehide сбрасывает хвост записи синхронно',
  );
  app.w.close();
});

test('повреждённое сохранение не мешает запуску', async () => {
  const app = await openApp({ storage: { [core.STORAGE_KEY]: '{oops' } });
  assert.ok(app.svgTexts().includes('Структурная схема комплекса'));
  app.w.close();
});

test('«Без связи» выключает верхнюю линию шкафа автоматики', async () => {
  const app = await openApp();
  await app.tab('Шкафы автоматики');
  const row = () => app.$$('.overflow-x-auto > .flex.items-start')[0];
  const selects = () => row().querySelectorAll('select');
  const paths = () => app.$$('[data-testid="preview"] svg path').length;
  const before = paths();
  assert.equal(selects().length, 2, 'связь сверху и куда');
  assert.ok(
    [...selects()[0].options].some((o) => o.textContent === 'Без связи'),
    'опция есть в списке',
  );

  await app.select(selects()[0], core.UPLINK_NONE);
  assert.equal(app.stored().autoCabs[0].uplink, core.UPLINK_NONE);
  assert.equal(paths(), before - 1, 'линия к сетевому шкафу пропала');
  assert.equal(selects().length, 1, 'поле «Куда» скрыто: связи сверху нет');

  await app.select(selects()[0], 'Витая пара');
  assert.equal(app.stored().autoCabs[0].uplink, 'Витая пара');
  assert.equal(paths(), before, 'линия вернулась');
  assert.deepEqual(app.errors, []);
  app.w.close();
});

test('RS-485 между шкафами включается из интерфейса', async () => {
  const app = await openApp();
  await app.tab('Шкафы автоматики');
  const rows = () => app.$$('.overflow-x-auto > .flex.items-start');
  const countRs = () => app.$$('[data-testid="preview"] svg path').filter((p) => p.getAttribute('stroke') === core.COLORS['RS-485']).length;
  assert.equal(countRs(), 0);
  const rs485Cab = (row) => row.querySelectorAll('input[type="checkbox"]')[5];
  await app.click(rs485Cab(rows()[0]));
  assert.equal(countRs(), 1);
  const select = rows()[0].querySelectorAll('select')[2];
  assert.ok(select, 'появился выбор второго шкафа');
  const third = app.stored().autoCabs[2].id;
  await app.select(select, third);
  assert.equal(app.stored().autoCabs[0].rs485Target, third);
  assert.equal(countRs(), 1);
  assert.deepEqual(app.errors, []);
  app.w.close();
});

test('экспорт SVG и Draw.io выдаёт корректные файлы', async () => {
  const app = await openApp();
  // Хранилище пишется только после первого изменения пользователя: вносим
  // изменение, чтобы сверить экспорт с тем, что реально сохранено в браузере.
  await app.type(app.field('Название схемы'), 'Экспортная схема');
  await app.click(app.button('⬇ SVG'));
  await app.click(app.button('⬇ Draw.io'));
  assert.deepEqual(
    app.downloads.map((d) => d.name),
    ['structural_scheme.svg', 'structural_scheme.drawio'],
  );
  const svg = await app.readBlob(app.downloads[0].blob);
  assert.equal((svg.match(/xmlns=/g) || []).length, 1, 'одно объявление xmlns');
  assert.equal(svg, core.toSvg(core.buildScheme(core.parseState(JSON.stringify(app.stored())))));
  const drawio = await app.readBlob(app.downloads[1].blob);
  assert.match(drawio, /^<mxfile /);
  app.w.close();
});

test('проект сохраняется в файл и открывается из файла', async () => {
  const app = await openApp();
  await app.click(app.button('Сохранить проект'));
  const saved = app.downloads[0];
  assert.equal(saved.name, 'structural_scheme.json');
  const parsed = core.parseState(await app.readBlob(saved.blob));
  assert.equal(parsed.autoCabs.length, 3);

  parsed.project.title = 'Из файла';
  parsed.autoCabs = parsed.autoCabs.slice(0, 1);
  const input = app.$('[data-testid="project-file"]');
  const file = new app.w.File([core.serializeState(parsed)], 'p.json', { type: 'application/json' });
  Object.defineProperty(input, 'files', { value: [file], configurable: true });
  input.dispatchEvent(new app.w.Event('change', { bubbles: true }));
  // Опрос с запасом: под параллельной нагрузкой чтение файла может занять дольше.
  assert.ok(await waitFor(() => app.svgTexts().includes('Из файла')), 'проект открыт из файла');
  assert.ok(!app.svgTexts().includes('Шкаф ША-02'));
  assert.ok(
    await waitFor(() => {
      try {
        return app.stored().project.title === 'Из файла';
      } catch (_) {
        return false;
      }
    }),
    'автосохранение записало открытый проект',
  );

  const bad = new app.w.File(['{"format":"other"}'], 'bad.json');
  Object.defineProperty(input, 'files', { value: [bad], configurable: true });
  input.dispatchEvent(new app.w.Event('change', { bubbles: true }));
  assert.ok(await waitFor(() => app.dialogs.alerts.length), 'сообщение об ошибке показано');
  assert.match(app.dialogs.alerts[0], /не является проектом/);
  assert.ok(app.svgTexts().includes('Из файла'), 'текущий проект не потерян');
  app.w.close();
});

test('«Начать заново» возвращает демо-проект только после подтверждения', async () => {
  const app = await openApp();
  await app.type(app.field('Название схемы'), 'Черновик');
  app.dialogs.confirm = false;
  await app.click(app.button('Начать заново'));
  assert.ok(app.svgTexts().includes('Черновик'));
  app.dialogs.confirm = true;
  await app.click(app.button('Начать заново'));
  assert.ok(app.svgTexts().includes('Структурная схема комплекса'));
  app.w.close();
});

test('все вкладки открываются без ошибок', async () => {
  const app = await openApp();
  for (const name of ['Операторная', 'Серверная', 'Шкафы автоматики', 'Проект']) await app.tab(name);
  await app.tab('Операторная');
  const kvm = app.$$('input[type="checkbox"]')[0];
  await app.click(kvm);
  assert.ok(app.svgTexts().includes('Щит КВМ-удлинителей'));
  await app.tab('Серверная');
  await app.click(app.button('＋ Добавить сетевой шкаф'));
  assert.ok(app.svgTexts().includes('Шкаф сетевой ШС-02'));
  assert.deepEqual(app.errors, []);
  app.w.close();
});

test('нечитаемое сохранение не затирается: копия отложена, есть предупреждение', async () => {
  const app = await openApp({ storage: { [core.STORAGE_KEY]: '{oops' } });
  assert.equal(app.w.localStorage.getItem(core.STORAGE_BACKUP_KEY), '{oops');
  assert.ok(app.$('[data-testid="storage-notice"]'));
  await app.click(app.button('Скачать копию'));
  assert.equal(await app.readBlob(app.downloads[0].blob), '{oops');
  await app.click(app.button('Скрыть'));
  assert.equal(app.$('[data-testid="storage-notice"]'), null);
  assert.equal(app.w.localStorage.getItem(core.STORAGE_BACKUP_KEY), '{oops');
  app.w.close();
});

test('проект более новой версии сохраняет исходный текст, а не только разобранные поля', async () => {
  const saved = JSON.stringify({ format: core.FORMAT, version: core.FORMAT_VERSION + 1, futureData: [1, 2, 3] });
  const app = await openApp({ storage: { [core.STORAGE_KEY]: saved } });
  assert.equal(app.w.localStorage.getItem(core.STORAGE_BACKUP_KEY), saved);
  assert.match(app.$('[data-testid="storage-notice"]').textContent, /более новом формате/);
  await app.click(app.button('Скачать копию'));
  assert.equal(await app.readBlob(app.downloads[0].blob), saved);
  app.w.close();
});

test('при нехватке места копию нечитаемого проекта всё ещё можно скачать', async () => {
  const app = await openApp({
    storage: { [core.STORAGE_KEY]: '{oops' },
    prepare(w) {
      const setItem = w.Storage.prototype.setItem;
      w.Storage.prototype.setItem = function (key, value) {
        if (key === core.STORAGE_BACKUP_KEY) throw new Error('Квота исчерпана');
        return setItem.call(this, key, value);
      };
    },
  });
  assert.match(app.$('[data-testid="storage-notice"]').textContent, /скачайте/);
  await app.click(app.button('Скачать копию'));
  assert.equal(await app.readBlob(app.downloads[0].blob), '{oops');
  app.w.close();
});

test('начальное состояние не затирает нечитаемое сохранение до изменения пользователем', async () => {
  const app = await openApp({ storage: { [core.STORAGE_KEY]: '{oops' } });
  // Первый рендер с демо-проектом не пишет в хранилище: исходный текст на месте,
  // резервная копия на месте, предупреждение показано.
  await new Promise((r) => setTimeout(r, 60));
  assert.equal(app.w.localStorage.getItem(core.STORAGE_KEY), '{oops');
  assert.equal(app.w.localStorage.getItem(core.STORAGE_BACKUP_KEY), '{oops');
  assert.ok(app.$('[data-testid="storage-notice"]'));
  // Явное изменение поля — первая запись в хранилище.
  await app.type(app.field('Название схемы'), 'Новая схема');
  assert.equal(app.stored().project.title, 'Новая схема');
  app.w.close();
});

test('без резервной копии исходный текст защищён до явного действия', async () => {
  const future = JSON.stringify({ format: core.FORMAT, version: core.FORMAT_VERSION + 1, data: [1, 2] });
  const app = await openApp({
    storage: { [core.STORAGE_KEY]: future },
    prepare(w) {
      const setItem = w.Storage.prototype.setItem;
      w.Storage.prototype.setItem = function (key, value) {
        if (key === core.STORAGE_BACKUP_KEY) throw new Error('Квота исчерпана');
        return setItem.call(this, key, value);
      };
    },
  });
  assert.equal(app.w.localStorage.getItem(core.STORAGE_KEY), future, 'демо-проект не затёр хранилище');
  app.dialogs.confirm = true;
  await app.click(app.button('Начать заново'));
  app.flushSave();
  assert.notEqual(app.w.localStorage.getItem(core.STORAGE_KEY), future, 'явный сброс перезаписывает хранилище');
  assert.equal(app.stored().project.title, core.PROJECT_DEFAULTS.title);
  assert.equal(app.$('[data-testid="storage-notice"]'), null, 'после явного действия баннер скрыт');
  app.w.close();
});

test('открытие проекта из файла убирает баннер нечитаемого сохранения', async () => {
  const state = core.createDefaultState();
  state.project.title = 'Из файла';
  const app = await openApp({ storage: { [core.STORAGE_KEY]: '{oops' } });
  assert.ok(app.$('[data-testid="storage-notice"]'));
  const input = app.$('[data-testid="project-file"]');
  const file = new app.w.File([core.serializeState(state)], 'p.json', { type: 'application/json' });
  Object.defineProperty(input, 'files', { value: [file], configurable: true });
  input.dispatchEvent(new app.w.Event('change', { bubbles: true }));
  // Опрос с запасом: под параллельной нагрузкой чтение файла может занять дольше.
  assert.ok(await waitFor(() => app.svgTexts().includes('Из файла')), 'проект открыт из файла');
  assert.equal(app.$('[data-testid="storage-notice"]'), null, 'баннер скрыт после открытия проекта');
  assert.equal(app.w.localStorage.getItem(core.STORAGE_BACKUP_KEY), '{oops', 'копия старых данных не удалена');
  assert.ok(
    await waitFor(() => {
      try {
        return app.stored().project.title === 'Из файла';
      } catch (_) {
        return false;
      }
    }),
    'автосохранение записало новый проект',
  );
  app.w.close();
});

test('сбой чтения файла проекта показывает сообщение и не меняет схему', async () => {
  const app = await openApp({
    prepare(w) {
      w.FileReader.prototype.readAsText = function () {
        setTimeout(() => {
          Object.defineProperty(this, 'error', { value: new Error('носитель недоступен'), configurable: true });
          this.dispatchEvent(new w.Event('error'));
        }, 0);
      };
    },
  });
  const input = app.$('[data-testid="project-file"]');
  Object.defineProperty(input, 'files', { value: [new app.w.File(['{}'], 'p.json')], configurable: true });
  input.dispatchEvent(new app.w.Event('change', { bubbles: true }));
  await new Promise((r) => setTimeout(r, 20));
  assert.match(app.dialogs.alerts[0], /носитель недоступен/);
  assert.ok(app.svgTexts().includes('Структурная схема комплекса'));
  app.w.close();
});

for (const [label, type, ext] of [
  ['⬇ PNG', 'image/png', '.png'],
  ['⬇ JPG', 'image/jpeg', '.jpg'],
]) {
  test(`экспорт ${ext.slice(1).toUpperCase()} выдаёт файл с корректными размерами`, async () => {
    const app = await openApp({
      prepare(w) {
        w.Image = class {
          set src(_) {
            setTimeout(() => this.onload(), 0);
          }
        };
        w.HTMLCanvasElement.prototype.getContext = () => ({ fillRect() {}, drawImage() {} });
        w.__cap = null;
        w.HTMLCanvasElement.prototype.toBlob = function (done, t, q) {
          w.__cap = { width: this.width, height: this.height, type: t, quality: q };
          setTimeout(() => done(new w.Blob(['данные картинки'], { type: t })), 0);
        };
      },
    });
    await app.click(app.button(label));
    assert.ok(await waitFor(() => app.downloads.length === 1 || app.dialogs.alerts.length), 'экспорт завершился');
    assert.deepEqual(app.dialogs.alerts, [], 'ошибок при экспорте нет');
    assert.equal(app.downloads.length, 1);
    // Размеры холста — модель, умноженная на масштаб rasterScale (предел стороны
    // и площади считается в core; здесь проверяем, что экспорт им следует).
    const [, , vw, vh] = app.svg().getAttribute('viewBox').split(/\s+/).map(Number);
    const s = core.rasterScale(vw, vh);
    assert.deepEqual(app.w.__cap, { width: Math.round(vw * s), height: Math.round(vh * s), type, quality: 0.95 });
    assert.ok(
      Math.round(vh * s) <= core.RASTER_MAX_DIM && Math.round(vw * s) <= core.RASTER_MAX_DIM,
      'стороны холста не превышают предел canvas',
    );
    assert.equal(app.downloads[0].blob.type, type, 'MIME сохранённого файла');
    assert.equal(app.downloads[0].name, 'structural_scheme' + ext, 'имя файла с правильным расширением');
    assert.equal(app.$$('a[download]').length, 0, 'ссылка скачивания удалена из DOM');
    assert.deepEqual(app.errors, []);
    app.w.close();
  });
}

for (const kind of ['нет контекста', 'исключение до toBlob', 'пустой toBlob', 'исключение в toBlob', 'ошибка изображения']) {
  test('экспорт PNG сообщает об ошибке: ' + kind, async () => {
    const app = await openApp({
      prepare(w) {
        w.Image = class {
          set src(_) {
            setTimeout(() => (kind === 'ошибка изображения' ? this.onerror() : this.onload()), 0);
          }
        };
        w.HTMLCanvasElement.prototype.getContext = () => {
          if (kind === 'нет контекста') return null;
          if (kind === 'исключение до toBlob') throw new Error('нет памяти');
          return { fillRect() {}, drawImage() {} };
        };
        w.HTMLCanvasElement.prototype.toBlob = function (done) {
          if (kind === 'исключение в toBlob') throw new Error('предел canvas');
          setTimeout(() => done(null), 0);
        };
      },
    });
    await app.click(app.button('⬇ PNG'));
    assert.ok(await waitFor(() => app.dialogs.alerts.length === 1), 'сообщение об ошибке показано');
    assert.equal(app.dialogs.alerts.length, 1);
    assert.match(app.dialogs.alerts[0], /Не удалось сохранить PNG/);
    assert.equal(app.downloads.length, 0);
    assert.deepEqual(app.errors, []);
    app.w.close();
  });
}

test('поля количеств не сохраняют отрицательные и дробные значения', async () => {
  const app = await openApp();
  await app.tab('Серверная');
  let input = app.$$('input[type="number"]')[0];
  await app.type(input, '-3');
  assert.equal(app.stored().racks[0].servers, 0);
  await app.type(input, '2.7');
  assert.equal(app.stored().racks[0].servers, 2);
  await app.tab('Шкафы автоматики');
  input = app.$$('input[type="number"]')[0];
  await app.type(input, '-1');
  assert.equal(app.stored().autoCabs[0].ctrls, 0);
  assert.deepEqual(app.errors, []);
  app.w.close();
});

test('«Блоков в одном ряду» зажимается при потере фокуса, во время правки пустая строка допустима', async () => {
  const app = await openApp();
  const input = app.field('Блоков в одном ряду');
  const blur = async (expect) => {
    input.dispatchEvent(new app.w.Event('focusout', { bubbles: true }));
    assert.ok(await waitFor(() => input.value === expect), `значение после потери фокуса: ${expect}`);
  };
  await app.type(input, '99');
  assert.equal(input.value, '99', 'во время правки значение не зажимается');
  await blur('12');
  assert.equal(input.value, '12', 'свыше предела зажимается до PER_ROW_MAX');
  await app.type(input, '0');
  await blur('1');
  assert.equal(input.value, '1', 'ниже предела зажимается до 1');
  await app.type(input, '');
  assert.equal(input.value, '', 'пустая строка во время правки допустима');
  await blur('1');
  assert.equal(input.value, '1', 'пустое значение после фокуса становится 1');
  assert.equal(app.stored().project.blocksPerRow, '1', 'в браузере сохраняется зажатое значение');
  assert.deepEqual(app.errors, []);
  app.w.close();
});

test('цель-щит КВМ отключает «Связь» и показывает KVM', async () => {
  const app = await openApp();
  await app.tab('Операторная');
  const kvmChk = app.$$('input[type="checkbox"]')[0];
  assert.ok(!kvmChk.checked, 'в демо-проекте щит КВМ выключен');
  await app.click(kvmChk);
  const byAria = (suffix) => [...app.$$('select')].find((s) => (s.getAttribute('aria-label') || '').endsWith(suffix));
  const targetSel = () => byAria(': Куда');
  const linkSel = () => byAria(': Связь');
  const before = app.stored().opItems[0].link;
  const netValue = [...targetSel().options].find((o) => o.value !== core.KVM_PANEL_ID).value;
  await app.select(targetSel(), core.KVM_PANEL_ID);
  assert.ok(linkSel().disabled, '«Связь» отключено при цели-щите');
  assert.equal(linkSel().value, 'KVM');
  assert.ok(linkSel().textContent.includes('KVM'), 'в отключённом поле показан KVM');
  assert.equal(app.stored().opItems[0].link, before, 'значение связи в проекте не изменено');
  await app.select(targetSel(), netValue);
  assert.ok(!linkSel().disabled, '«Связь» снова активно');
  assert.equal(linkSel().value, before, 'прежнее значение связи восстановлено');
  assert.deepEqual(app.errors, []);
  app.w.close();
});

test('пустые списки целей показывают поясняющие заглушки', async () => {
  // «— нет целей —»: нет ни сетевых шкафов, ни стоек, ни щита КВМ.
  const noTargets = core.createDefaultState();
  noTargets.project.kvmPanel = false;
  noTargets.opItems = [noTargets.opItems[0]];
  noTargets.racks = [];
  noTargets.netCabs = [];
  const app = await openApp({ storage: { [core.STORAGE_KEY]: JSON.stringify(noTargets) } });
  await app.tab('Операторная');
  const targetSel = [...app.$$('select')].find((s) => (s.getAttribute('aria-label') || '').endsWith(': Куда'));
  assert.ok(targetSel, 'селект «Куда» нарисован');
  const ph = [...targetSel.options].find((o) => o.disabled);
  assert.ok(ph && ph.textContent === '— нет целей —', 'заглушка «— нет целей —»');
  assert.equal(targetSel.value, '', 'заглушка выбрана, пока цель не задана');
  app.w.close();

  // «— нет сетевых шкафов —»: в «Подключение к» у стоек и в «Куда» у ША.
  const noNets = core.createDefaultState();
  noNets.netCabs = [];
  noNets.racks = [noNets.racks[0]];
  noNets.autoCabs = [noNets.autoCabs[0]];
  const app2 = await openApp({ storage: { [core.STORAGE_KEY]: JSON.stringify(noNets) } });
  await app2.tab('Серверная');
  const rackSel = [...app2.$$('select')].find((s) => (s.getAttribute('aria-label') || '').endsWith(': Подключение к'));
  assert.ok(rackSel, 'селект «Подключение к» нарисован');
  assert.ok(
    [...rackSel.options].some((o) => o.disabled && o.textContent === '— нет сетевых шкафов —'),
    'заглушка «— нет сетевых шкафов —» в стойках',
  );
  await app2.tab('Шкафы автоматики');
  const autoSel = [...app2.$$('select')].find((s) => (s.getAttribute('aria-label') || '').endsWith(': Куда'));
  assert.ok(autoSel, 'селект «Куда» у ША нарисован');
  assert.ok(
    [...autoSel.options].some((o) => o.disabled && o.textContent === '— нет сетевых шкафов —'),
    'заглушка «— нет сетевых шкафов —» в шкафах автоматики',
  );
  assert.deepEqual(app2.errors, []);
  app2.w.close();
});

test('удаление строки убирает элемент из таблицы, проекта и схемы', async () => {
  const app = await openApp();
  const dels = () => app.$$('button[aria-label$=": Удалить"]');

  // Операторная: в демо-проекте четыре АРМ/устройства.
  await app.tab('Операторная');
  assert.equal(dels().length, 4);
  assert.ok(app.svgTexts().includes('АРМ оператора №1'));
  await app.click(dels()[0]);
  assert.equal(dels().length, 3, 'строка убрана из таблицы');
  assert.equal(app.stored().opItems.length, 3, 'строка убрана из проекта');
  assert.ok(!app.svgTexts().includes('АРМ оператора №1'), 'блок ушёл со схемы');

  // Серверная: сначала стойка, затем сетевой шкаф.
  await app.tab('Серверная');
  assert.equal(dels().length, 2);
  await app.click(dels()[0]);
  assert.equal(app.stored().racks.length, 0);
  assert.equal(dels().length, 1);
  await app.click(dels()[0]);
  assert.equal(app.stored().netCabs.length, 0);
  assert.equal(dels().length, 0, 'все строки удалены');

  // Шкафы автоматики.
  await app.tab('Шкафы автоматики');
  assert.equal(dels().length, 3);
  await app.click(dels()[1]);
  assert.equal(app.stored().autoCabs.length, 2);
  assert.ok(!app.svgTexts().includes('Шкаф ША-02'), 'шкаф ушёл со схемы');
  assert.deepEqual(app.errors, []);
  app.w.close();
});

test('«Показывать примечания» управляет полем текста и примечаниями на схеме', async () => {
  const app = await openApp();
  // Подпись Lbl — это span внутри label: значение textarea попадает в
  // textContent всего label, поэтому ярлык ищем по span, а не по тексту label.
  const notesField = () => {
    const l = [...app.w.document.querySelectorAll('label')].find(
      (x) => x.querySelector('span') && x.querySelector('span').textContent.trim() === 'Текст примечаний',
    );
    return l ? l.querySelector('textarea') : null;
  };
  // В демо-проекте примечания включены, но текст пуст: поле есть, примечаний на схеме нет.
  assert.ok(notesField(), 'поле текста видно при включённом показе');
  assert.ok(!app.svgTexts().includes('Примечания:'), 'без текста примечаний на схеме нет');
  await app.type(notesField(), 'Кабели проложить в лотках.');
  assert.ok(app.svgTexts().includes('Кабели проложить в лотках.'), 'примечание на схеме');
  await app.click(app.field('Показывать примечания'));
  assert.equal(notesField(), null, 'поле скрыто при выключенном показе');
  assert.ok(!app.svgTexts().some((t) => t.includes('Кабели проложить')), 'примечание убрано со схемы');
  assert.equal(app.stored().project.showNotes, false);
  await app.click(app.field('Показывать примечания'));
  assert.ok(notesField(), 'поле вернулось');
  assert.equal(app.stored().project.notesText, 'Кабели проложить в лотках.', 'текст примечания сохранён');
  assert.ok(app.svgTexts().includes('Кабели проложить в лотках.'), 'примечание снова на схеме');
  assert.deepEqual(app.errors, []);
  app.w.close();
});

test('подсказка про KVM-стойку видна, пока щит КВМ выключен', async () => {
  const app = await openApp();
  const hint = () => [...app.w.document.querySelectorAll('p')].find((p) => p.textContent.includes('Линия KVM от стойки'));
  // Демо-проект: у стойки включён KVM, щит КВМ выключен.
  await app.tab('Серверная');
  assert.ok(hint(), 'KVM-стойка при выключенном щите: подсказка на месте');
  const rackKvm = () => app.$('input[aria-label$=": KVM"]');
  await app.click(rackKvm());
  assert.ok(!hint(), 'KVM со стойки снят: подсказки нет');
  await app.click(rackKvm());
  assert.ok(hint(), 'KVM снова включён: подсказка вернулась');
  // Щит КВМ на вкладке «Операторная» делает подсказку не нужной.
  await app.tab('Операторная');
  await app.click(app.$$('input[type="checkbox"]')[0]);
  await app.tab('Серверная');
  assert.ok(!hint(), 'щит КВМ включён: подсказка не нужна');
  assert.deepEqual(app.errors, []);
  app.w.close();
});

const pressKey = (app, init) =>
  app.w.dispatchEvent(
    new app.w.KeyboardEvent('keydown', Object.assign({ key: 'z', ctrlKey: true, bubbles: true, cancelable: true }, init)),
  );
// Короткая пауза, чтобы React доработал диспетчеризированное событие (не условие).
const flush = () => new Promise((r) => setTimeout(r, 40));
const storedTitle = (app) => {
  const s = app.stored();
  return s && s.project && s.project.title;
};

test('Ctrl+Z отменяет правку проекта, Ctrl+Shift+Z возвращает', async () => {
  const app = await openApp();
  const title = app.field('Название схемы');
  const before = title.value;
  await app.type(title, 'Другое название');
  assert.ok(await waitFor(() => app.svgTexts().includes('Другое название')), 'правка видна на схеме');
  assert.ok(await waitFor(() => storedTitle(app) === 'Другое название'), 'правка попала в автосохранение');
  pressKey(app);
  assert.ok(await waitFor(() => app.field('Название схемы').value === before), 'Ctrl+Z вернул значение');
  assert.ok(await waitFor(() => storedTitle(app) === before), 'отмена попал в автосохранение');
  pressKey(app, { shiftKey: true });
  assert.ok(await waitFor(() => app.field('Название схемы').value === 'Другое название'), 'Ctrl+Shift+Z вернул правку');
  assert.ok(await waitFor(() => storedTitle(app) === 'Другое название'));
  assert.deepEqual(app.errors, []);
  app.w.close();
});

test('набор текста в одном поле — один шаг отмены', async () => {
  const app = await openApp();
  const title = app.field('Название схемы');
  const before = title.value;
  await app.type(title, before + ' А');
  await app.type(title, before + ' АБ');
  await app.type(title, before + ' АБВ');
  assert.ok(await waitFor(() => storedTitle(app) === before + ' АБВ'), 'три ввода сохранены');
  pressKey(app);
  assert.ok(await waitFor(() => app.field('Название схемы').value === before), 'один откат снял все три ввода');
  assert.ok(await waitFor(() => storedTitle(app) === before), 'откат попал в автосохранение');
  // После отмены новая правка того же поля начинает новый шаг истории.
  await app.type(title, before + ' Г');
  pressKey(app);
  assert.ok(await waitFor(() => app.field('Название схемы').value === before), 'новая правка отменяется отдельно');
  app.w.close();
});

test('правка после отмены очищает историю возврата', async () => {
  const app = await openApp();
  const sub = app.field('Подзаголовок');
  const subBefore = sub.value;
  await app.type(app.field('Название схемы'), 'Правка A');
  await app.type(sub, 'Правка B');
  pressKey(app); // отмена правки подзаголовка
  assert.ok(await waitFor(() => app.field('Подзаголовок').value === subBefore), 'отмена сняла правку подзаголовка');
  assert.equal(app.field('Название схемы').value, 'Правка A', 'заголовок не тронут');
  await app.type(app.field('Название схемы'), 'Правка C'); // новая правка вместо возврата
  pressKey(app, { shiftKey: true });
  await flush();
  assert.equal(app.field('Название схемы').value, 'Правка C', 'возврат после новой правки — пустая операция');
  assert.equal(app.field('Подзаголовок').value, subBefore, 'подзаголовок остался прежним');
  app.w.close();
});

test('в текстовом поле Ctrl+Z не перехватывается приложением', async () => {
  const app = await openApp();
  const title = app.field('Название схемы');
  await app.type(title, 'Правка в поле');
  title.focus();
  const ev = new app.w.KeyboardEvent('keydown', { key: 'z', ctrlKey: true, bubbles: true, cancelable: true });
  title.dispatchEvent(ev);
  await flush();
  assert.equal(ev.defaultPrevented, false, 'браузеру дан ход для собственной отмены поля');
  assert.equal(app.field('Название схемы').value, 'Правка в поле', 'значение проекта не тронуто');
  assert.equal(storedTitle(app), 'Правка в поле', 'автосохранение не тронуто');
  app.w.close();
});

test('таблицы вкладок прокручиваются на узком экране', async () => {
  const app = await openApp();
  const scrollRegion = (el) => {
    let n = el;
    while (n && !String(n.className || '').includes('overflow-x-auto')) n = n.parentElement;
    return n;
  };
  const check = (selector) => {
    const input = app.$(selector);
    assert.ok(input, `поле ${selector} существует`);
    const region = scrollRegion(input);
    assert.ok(region, `${selector} в контейнере прокрутки`);
    assert.ok(
      [...region.querySelectorAll('div')].some((d) => String(d.className).includes('min-w-[760px]')),
      `${selector}: у сетки задана минимальная ширина`,
    );
  };
  await app.tab('Операторная');
  check('input[aria-label*="(1): Название"]');
  await app.tab('Серверная');
  check('input[aria-label*="(1): Серверов"]');
  check('input[aria-label*="(1): Коммутаторов"]');
  assert.deepEqual(app.errors, []);
  app.w.close();
});

test('поля проекта связаны с подписями, а поля строк имеют доступные имена', async () => {
  const app = await openApp();
  for (const label of [
    'Название схемы',
    'Подзаголовок',
    'Имя выходных файлов',
    'Блоков в одном ряду',
    'Название операторной',
    'Название серверной',
    'Название помещения шкафов автоматики',
    'Текст примечаний',
  ]) {
    const field = app.field(label);
    assert.ok(
      [...field.labels].some((l) => l.textContent.trim() === label),
      `подпись связана с «${label}»`,
    );
  }
  for (const name of ['Операторная', 'Серверная', 'Шкафы автоматики', 'Проект']) {
    await app.tab(name);
    app.$$('input:not([type="checkbox"]), select, textarea').forEach((field) => {
      const label = field.getAttribute('aria-label') || [...(field.labels || [])].map((l) => l.textContent.trim()).join(' ');
      assert.ok(label, `доступное имя у ${field.tagName} ${field.getAttribute('type') || ''}`);
    });
    app.$$('input[type="checkbox"]').forEach((field) => {
      assert.ok(field.getAttribute('aria-label') || field.labels.length, 'доступное имя у переключателя');
    });
  }
  await app.tab('Проект');
  await app.click(app.field('Показывать количества сигналов'));
  await app.tab('Шкафы автоматики');
  app.$$('input[type="number"]').forEach((field) => assert.match(field.getAttribute('aria-label'), /количество|Контроллеров/));
  assert.deepEqual(app.errors, []);
  app.w.close();
});

test('пустое количество сигнала остаётся пустым при вводе и после восстановления', async () => {
  const app = await openApp();
  await app.click(app.field('Показывать количества сигналов'));
  await app.tab('Шкафы автоматики');
  const input = app.$$('input[type="number"]').find((el) => (el.getAttribute('aria-label') || '').includes('DI: количество'));
  assert.ok(input);
  await app.type(input, '');
  assert.equal(app.stored().autoCabs[0].diN, '');
  assert.equal(core.parseState(JSON.stringify(app.stored())).autoCabs[0].diN, '');
  assert.ok(app.svgTexts().includes('DI'));
  assert.deepEqual(app.errors, []);
  app.w.close();
});

test('правленое количество сигналов merged-проекта не откатывается склейкой автосохранения', async () => {
  // Регрессия тихой потери данных: раздел cabinets[].signal_totals (Табл. А.2)
  // заполняет только отсутствующие в scheme количества. Правка пользователя
  // должна пережить разделённое автосохранение (scheme + sections) и перезагрузку —
  // именно по этому пути жил исходный баг с откатом количеств.
  const base = mergedState('Merged');
  base.sections.cabinets = [
    {
      id: 'KP-1-C1',
      kp: 'KP-1',
      cabinet_no: 1,
      controller_count: 1,
      rail_count: 1,
      signal_totals: { di: 5, do: 5, ai: 5, ao: 5 },
      source: { document: 'TZ-ANON-001', page: 47, locator: 'Табл. А.2' },
      status: 'stated',
    },
  ];
  base.autoCabs = [
    {
      ...core.ITEM_DEFAULTS.autoCabs,
      id: 'AUTO-KP-1',
      name: 'ШК KP-1',
      diN: 5,
      doN: 5,
      aiN: 5,
      aoN: 5,
    },
  ];
  const app = await openApp({ storage: { [core.STORAGE_KEY]: core.serializeState(base) } });
  await app.click(app.field('Показывать количества сигналов'));
  await app.tab('Шкафы автоматики');
  const input = app.$$('input[type="number"]').find((el) => (el.getAttribute('aria-label') || '').includes('DI: количество'));
  assert.ok(input, 'поле количества DI видно при включённых количествах');
  // React не реагирует на ввод того же значения (value tracking), поэтому
  // вторая правка — реально другое число: 778 → 777.
  await app.type(input, '778');
  app.flushSave();
  await app.type(input, '777');
  app.flushSave();
  const scheme = app.w.localStorage.getItem(core.STORAGE_KEY);
  const sections = app.w.localStorage.getItem(core.STORAGE_SECTIONS_KEY);
  assert.equal(JSON.parse(scheme).meta, undefined, 'захвачена только схема — reload идёт через склейку');
  assert.equal(JSON.parse(scheme).autoCabs[0].diN, 777, 'правленое количество записано в ключ схемы');
  assert.ok(sections, 'разделы записаны отдельным ключом');
  app.w.close();

  const reloaded = await openApp({ storage: { [core.STORAGE_KEY]: scheme, [core.STORAGE_SECTIONS_KEY]: sections } });
  assert.equal(reloaded.stored().autoCabs[0].diN, 777, 'правка не откатилась при склейке с cabinets');
  await reloaded.tab('Сводка проекта');
  assert.ok(
    reloaded.$('[data-testid="merged-summary"]').textContent.includes('777'),
    'сводка показывает правленое, а не табличное количество',
  );
  assert.deepEqual(reloaded.errors, []);
  reloaded.w.close();
});

test('сводка общего файла проекта показывает ТЗ, сигналы, шкафы и работы', async () => {
  const app = await openApp();
  const input = app.$('[data-testid="project-file"]');
  const merged = fs.readFileSync(path.join(ROOT, 'project/anonymised-project.json'), 'utf8');
  const file = new app.w.File([merged], 'merged.json', { type: 'application/json' });
  Object.defineProperty(input, 'files', { value: [file], configurable: true });
  input.dispatchEvent(new app.w.Event('change', { bubbles: true }));
  await app.tab('Сводка проекта');
  const text = () => app.$('[data-testid="merged-summary"]')?.textContent || '';
  assert.ok(await waitFor(() => text().includes('TZ-ANON-001')), 'номер ТЗ из meta');
  for (const token of ['25', '1539', '9819', '115', '920', '2257/759/3205/1064/920', '11 / 5 / 1 / 6']) {
    assert.ok(text().includes(token), `в сводке нет «${token}»`);
  }
  const cabs = app.$('[data-testid="merged-cabinets"]');
  assert.ok(cabs, 'таблица структуры шкафов');
  assert.equal(cabs.tBodies[0].rows.length, 25);
  assert.ok(cabs.textContent.includes('KP-1-C1') && cabs.textContent.includes('752'));
  assert.deepEqual(app.errors, []);
  app.w.close();
});

test('вкладка «Шкаф БУ» открывает файл раскладки и показывает чертёж', async () => {
  const app = await openApp();
  await app.click(app.button('Шкаф БУ'));
  assert.ok(app.$('[data-testid="bu-tab"]'), 'вкладка открыта');
  const input = app.$('[data-testid="bu-placement-file"]');
  const text = fs.readFileSync(path.join(ROOT, 'tests', 'fixtures', 'bu-placement-example.json'), 'utf8');
  const file = new app.w.File([text], 'placement.json', { type: 'application/json' });
  Object.defineProperty(input, 'files', { value: [file], configurable: true });
  input.dispatchEvent(new app.w.Event('change', { bubbles: true }));
  assert.ok(await waitFor(() => app.$('[data-testid="bu-placement-svg"] svg')), 'чертёж появился');
  const svg = app.$('[data-testid="bu-placement-svg"] svg').textContent;
  assert.ok(svg.includes('Пояснения'));
  assert.equal(app.$('[data-testid="bu-placement-error"]'), null);
  assert.deepEqual(app.errors, []);
  app.w.close();
});

test('вкладка «Шкаф БУ» показывает ошибку для чужого файла', async () => {
  const app = await openApp();
  await app.click(app.button('Шкаф БУ'));
  const input = app.$('[data-testid="bu-placement-file"]');
  const file = new app.w.File(['{"format":"other"}'], 'other.json', { type: 'application/json' });
  Object.defineProperty(input, 'files', { value: [file], configurable: true });
  input.dispatchEvent(new app.w.Event('change', { bubbles: true }));
  assert.ok(await waitFor(() => app.$('[data-testid="bu-placement-error"]')), 'ошибка показана');
  assert.ok(app.$('[data-testid="bu-placement-error"]').textContent.includes('bu-placement'));
  assert.equal(app.$('[data-testid="bu-placement-svg"]'), null);
  app.w.close();
});
