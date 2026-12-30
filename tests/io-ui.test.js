// Вкладка «Раскладка IO»: явный расчёт движком src/placement.js (замена
// конфигуратора VBA), коды ошибок из IO_ERRORS, чертёж реек и сохранение
// ввода в браузере. Страница собирается и гоняется в jsdom как в app.test.js.
const assert = require('node:assert/strict');
const test = require('node:test');
const { JSDOM, VirtualConsole } = require('jsdom');
const { core } = require('./helpers');
const placement = require('../src/placement.js');
const { build } = require('../scripts/build');

const ORIGIN = 'http://scheme.test/';
const PAGE = build({ dev: true });

const waitFor = async (predicate, timeoutMs = 10000) => {
  const deadline = Date.now() + timeoutMs;
  for (;;) {
    if (predicate()) return true;
    if (Date.now() >= deadline) return false;
    await new Promise((r) => setTimeout(r, 20));
  }
};

async function openApp({ storage } = {}) {
  const errors = [];
  const virtualConsole = new VirtualConsole();
  virtualConsole.on('error', (...a) => errors.push(a.join(' ')));
  virtualConsole.on('warn', (...a) => errors.push(a.join(' ')));
  virtualConsole.on('jsdomError', (e) => errors.push(String(e.stack || e)));
  const dom = new JSDOM(PAGE, {
    url: ORIGIN,
    runScripts: 'dangerously',
    virtualConsole,
    pretendToBeVisual: true,
    beforeParse(w) {
      if (storage) Object.entries(storage).forEach(([k, v]) => w.localStorage.setItem(k, v));
      w.URL.createObjectURL = () => 'blob:1';
      w.URL.revokeObjectURL = () => {};
    },
  });
  const w = dom.window;
  const app = {
    w,
    errors,
    $: (sel) => w.document.querySelector(sel),
    $$: (sel) => [...w.document.querySelectorAll(sel)],
    button: (text) => {
      const b = [...w.document.querySelectorAll('button')].find((x) => x.textContent.trim() === text);
      assert.ok(b, `кнопка «${text}» существует`);
      return b;
    },
    async click(el) {
      el.click();
      await new Promise((r) => setTimeout(r, 20));
    },
    async type(el, value) {
      Object.getOwnPropertyDescriptor(w.HTMLInputElement.prototype, 'value').set.call(el, value);
      el.dispatchEvent(new w.Event('input', { bubbles: true }));
      await new Promise((r) => setTimeout(r, 20));
    },
    async tab(name) {
      await app.click(app.button(name));
    },
    field: (aria) => {
      const el = w.document.querySelector(`[aria-label="${aria}"]`);
      assert.ok(el, `поле «${aria}» существует`);
      return el;
    },
    // Автосохранение отложенное: перед чтением хранилища сбрасываем хвост записи.
    stored: () => {
      if (typeof w.__flushSchemeSave === 'function') w.__flushSchemeSave();
      return JSON.parse(w.localStorage.getItem(core.STORAGE_KEY));
    },
  };
  assert.ok(await waitFor(() => app.$('[data-testid="preview"] svg')), 'приложение отрисовало схему');
  return app;
}

test('строки ввода ядра совпадают с DEF_ROWS движка', () => {
  assert.deepEqual(
    core.IO_ROWS.map((r) => r.row),
    placement.DEF_ROWS,
    'набор строк листа «1» в core.js и src/placement.js не должен разъезжаться',
  );
  for (const { row, name } of core.IO_ROWS) assert.ok(name, `у строки ${row} есть имя по умолчанию`);
});

test('демонстрационный расчёт: Готово, чертёж реек, без ошибок консоли', async () => {
  const app = await openApp();
  await app.tab('Раскладка IO');
  await app.click(app.$('[data-testid="io-calc"]'));
  assert.ok(await waitFor(() => app.$('[data-testid="io-result"]')), 'результат расчёта появился');
  const dialog = app.$('[data-testid="io-dialog"]').textContent;
  assert.ok(dialog.includes('Готово!'), `диалог: ${dialog}`);
  assert.ok(dialog.includes('Шкафов задействовано: 1'), `диалог: ${dialog}`);
  const layout = app.$('[data-testid="io-layout"]');
  assert.ok(layout, 'чертёж «1 расположение»');
  assert.ok(layout.querySelectorAll('svg rect').length >= 8, 'шкаф и рейки на чертеже');
  assert.ok(layout.textContent.includes('мм'), 'ёмкость реек в мм');
  assert.deepEqual(app.errors, []);
  app.w.close();
});

test('реле без P410 — ошибка кода 28 с пояснением', async () => {
  const app = await openApp();
  await app.tab('Раскладка IO');
  await app.type(app.field('P410, шт'), '0');
  await app.click(app.$('[data-testid="io-calc"]'));
  assert.ok(await waitFor(() => app.$('[data-testid="io-error"]')), 'ошибка показана');
  const err = app.$('[data-testid="io-error"]');
  assert.ok(err.textContent.includes('(код 28)'), err.textContent);
  assert.ok(err.textContent.includes('реле не назначены ни P410, ни DIO'), 'пояснение из IO_ERRORS');
  assert.ok(!app.$('[data-testid="io-result"]'), 'успех не показан при ошибке');
  app.w.close();
});

test('длина рейки 0 — ошибка кода 10 до расчёта', async () => {
  const app = await openApp();
  await app.tab('Раскладка IO');
  await app.type(app.field('Длина рейки, мм'), '0');
  await app.click(app.$('[data-testid="io-calc"]'));
  assert.ok(await waitFor(() => app.$('[data-testid="io-error"]')), 'ошибка показана');
  assert.ok(app.$('[data-testid="io-error"]').textContent.includes('(код 10)'));
  app.w.close();
});

test('одинаковое наименование в двух строках — явный отказ без кода', async () => {
  const app = await openApp();
  await app.tab('Раскладка IO');
  await app.type(app.field('Строка 28: количество'), '1');
  await app.type(app.field('Строка 28: наименование'), 'PS.4/24');
  await app.click(app.$('[data-testid="io-calc"]'));
  assert.ok(await waitFor(() => app.$('[data-testid="io-error"]')), 'ошибка показана');
  const text = app.$('[data-testid="io-error"]').textContent;
  assert.ok(text.includes('больше одной строки'), text);
  assert.ok(!text.includes('(код'), 'это не ошибка конфигуратора, а проверка ввода');
  app.w.close();
});

test('ввод вкладки переживает перезагрузку и правку полей', async () => {
  const app = await openApp();
  await app.tab('Раскладка IO');
  await app.type(app.field('Длина рейки, мм'), '1500');
  await app.type(app.field('Строка 33: количество'), '2');
  assert.equal(app.stored().io.railLen, 1500, 'параметр в автосохранении');
  assert.ok(
    app.stored().io.rows.some((r) => r.row === 33 && r.qty === 2),
    'количество строки в автосохранении',
  );
  // Результат гаснет при правке: старые цифры не висят рядом с новым вводом.
  await app.click(app.$('[data-testid="io-calc"]'));
  assert.ok(await waitFor(() => app.$('[data-testid="io-result"]')), 'расчёт после правок');
  await app.type(app.field('Строка 33: количество'), '3');
  assert.ok(!app.$('[data-testid="io-result"]'), 'правка гасит результат');
  const saved = JSON.stringify(app.stored());
  app.w.close();
  // Перезагрузка из сохранённого состояния.
  const app3 = await openApp({ storage: { [core.STORAGE_KEY]: saved } });
  await app3.tab('Раскладка IO');
  assert.equal(app3.field('Длина рейки, мм').value, '1500', 'длина рейки восстановлена');
  assert.equal(app3.field('Строка 33: количество').value, '3', 'количество строки восстановлено');
  assert.deepEqual(app3.errors, []);
  app3.w.close();
});

test('чертёж IO экранирует разметку в полях отчёта', async () => {
  const app = await openApp();
  await app.tab('Раскладка IO');
  const payload = '<img src=x onerror="window.__ioXss=1">';
  // Движок возвращает числовые шкафы, но чертёж — публичный вывод: проверяем
  // и чужой/повреждённый отчёт, не полагаясь на текущие значения движка.
  app.w.placement.placeControllerPairReport = () => ({
    used_cabinets: 1,
    rail_count: 1,
    total_items: 1,
    controller_count: 0,
    dialog: 'Готово!',
    items_per_cabinet: { [payload]: payload },
    rails: [
      {
        rail: 1,
        cabinet: payload,
        side: payload,
        side_index: payload,
        used_mm: 10,
        capacity_mm: 100,
      },
    ],
  });
  await app.click(app.$('[data-testid="io-calc"]'));
  assert.ok(await waitFor(() => app.$('[data-testid="io-layout"]')), 'чертёж появился');
  const layout = app.$('[data-testid="io-layout"]');
  assert.equal(layout.querySelector('img'), null, 'в SVG не появился элемент из текста');
  assert.ok(layout.textContent.includes(payload), 'текст сохранился как текст');
  assert.ok(!layout.innerHTML.includes('<img'), 'в разметке нет непэкранированного img');
  assert.equal(app.w.__ioXss, undefined);
  assert.deepEqual(app.errors, []);
  app.w.close();
});
