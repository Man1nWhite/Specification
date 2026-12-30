// Регрессионные тесты поддержки опросных листов (JSON / CSV / текстовый PDF),
// правила NAMUR (1 датчик = 2 DI + 1 барьер), резерва +10% ceil, раскладки DIN
// с авто-разбиением шкафов (D21), листов «Сводная спецификация» и «Сигналы и шкафы»
// (с явным Ethernet), Word ТКП и вкладок браузерного интерфейса («Раскладка IO» и «Сводка проекта»).
const assert = require('node:assert/strict');
const { execFileSync } = require('node:child_process');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const test = require('node:test');
const { JSDOM, VirtualConsole } = require('jsdom');
const { ROOT, core } = require('./helpers');
const { build } = require('../scripts/build.js');

const PYTHON = process.env.PYTHON || 'python3';
const FIXTURES = path.join(ROOT, 'tests/fixtures');
const SAMPLE_JSON = path.join(FIXTURES, 'questionnaire-sample.json');
const SAMPLE_CSV = path.join(FIXTURES, 'questionnaire-sample.csv');
const SAMPLE_PDF = path.join(FIXTURES, 'questionnaire-sample.pdf');

const PAGE = build({ dev: true });
const ORIGIN = 'http://scheme.test/';

const waitFor = async (predicate, timeoutMs = 10000) => {
  const deadline = Date.now() + timeoutMs;
  for (;;) {
    if (predicate()) return true;
    if (Date.now() >= deadline) return false;
    await new Promise((r) => setTimeout(r, 20));
  }
};

// Кнопки добавления строк подписаны «＋ …» — ищем по вхождению текста.
const findAddGroup = (app) => {
  const btn = [...app.w.document.querySelectorAll('button')].find((b) => b.textContent.includes('Добавить участок'));
  assert.ok(btn, 'кнопка «Добавить участок» существует');
  return btn;
};

const hasPythonDeps = (() => {
  try {
    execFileSync(PYTHON, ['-c', 'import pypdf, openpyxl, docx'], { stdio: 'pipe' });
    return true;
  } catch {
    return false;
  }
})();

const hasPyPdf = (() => {
  try {
    execFileSync(PYTHON, ['-c', 'import pypdf'], { stdio: 'pipe' });
    return true;
  } catch {
    return false;
  }
})();

function runPy(script, args) {
  return execFileSync(PYTHON, [path.join(ROOT, script), ...args], {
    cwd: ROOT,
    encoding: 'utf8',
    stdio: ['ignore', 'pipe', 'pipe'],
  });
}

function validateProjectSchema(projectPath) {
  const code = `
import json, sys
sys.path.insert(0, 'acceptance/tools')
import verify_acceptance
schema = json.loads(open('schema/project.schema.json', encoding='utf-8').read())
proj = json.loads(open(${JSON.stringify(projectPath)}, encoding='utf-8').read())
verify_acceptance.check_schema(proj, schema, schema)
`;
  execFileSync(PYTHON, ['-c', code], { cwd: ROOT, stdio: 'pipe' });
}

async function openApp({ storage } = {}) {
  const errors = [];
  const virtualConsole = new VirtualConsole();
  virtualConsole.on('error', (...a) => errors.push(a.join(' ')));
  virtualConsole.on('warn', (...a) => errors.push(a.join(' ')));
  virtualConsole.on('jsdomError', (e) => errors.push(String(e.stack || e)));
  const downloads = [];
  const blobs = [];
  const dom = new JSDOM(PAGE, {
    url: ORIGIN,
    runScripts: 'dangerously',
    virtualConsole,
    pretendToBeVisual: true,
    beforeParse(w) {
      if (storage) Object.entries(storage).forEach(([k, v]) => w.localStorage.setItem(k, v));
      // jsdom-Blob не умеет text(): подменяем на Blob из Node, чтобы тест мог
      // прочитать выгруженный файл (URL.createObjectURL всё равно заглушён).
      w.Blob = Blob;
      w.URL.createObjectURL = (blob) => {
        blobs.push(blob);
        return 'blob:test';
      };
      w.URL.revokeObjectURL = () => {};
      const origClick = w.HTMLAnchorElement.prototype.click;
      w.HTMLAnchorElement.prototype.click = function () {
        // jsdom не умеет навигацию по blob:-ссылке и пишет jsdomError;
        // фиксируем факт скачивания и не отдаём клик настоящей реализации.
        if (this.download) {
          downloads.push({ name: this.download, href: this.href });
          return;
        }
        return origClick.apply(this, arguments);
      };
    },
  });
  const w = dom.window;
  const app = {
    w,
    errors,
    downloads,
    blobs,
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
  };
  assert.ok(await waitFor(() => app.$('[data-testid="preview"] svg')), 'приложение отрисовало схему');
  return app;
}

// ---------- 1. Юнит-тесты новых функций src/core.js ----------

test('core.applyReserve: ceil с минимумом +1 при N > 0, round и none', () => {
  assert.equal(core.applyReserve(0, 10, 'ceil'), 0);
  assert.equal(core.applyReserve(-5, 10, 'ceil'), 0);
  assert.equal(core.applyReserve(1, 10, 'ceil'), 2, 'при N=1 и +10% ceil минимум +1');
  assert.equal(core.applyReserve(10, 10, 'ceil'), 11);
  assert.equal(core.applyReserve(11, 10, 'ceil'), 13, '11 * 0.1 = 1.1 -> ceil = 2');
  assert.equal(core.applyReserve(10, 0, 'ceil'), 10);
  assert.equal(core.applyReserve(10, 10, 'none'), 10);
  assert.equal(core.applyReserve(14, 10, 'round'), 15);
});

test('core.planColumnsFromSignals: строки листа «1» 23–56 и правила NAMUR/резерва', () => {
  const plan = core.planColumnsFromSignals(
    { ai420: 16, ao: 8, di24: 6, diNamur: 20, do24: 16, do220: 4, fi: 1 },
    { reservePercent: 10, reserveRounding: 'ceil', namurRule: '1bar_2di', namurBarrier: 'ЛПА-142-101', ctrlPair: 'Yes' },
  );
  assert.equal(plan.ctrlPair, 'Yes');
  assert.equal(plan.p410, 2, 'D12 = Yes → 2 × P410 на пару');
  assert.equal(plan.totals.namurBarriers, 22, '20 NAMUR + 10 % ceil = 22 барьера');
  assert.equal(plan.totals.namurChannels, 40, '20 датчиков × 2 DI = 40 каналов');
  assert.equal(plan.totals.fi, 2, '1 FI + 10 % ceil = 2');
  const byRow = new Map(plan.columns.map((c) => [c.row, c]));
  // NAMUR-барьер живёт в строке 54 (C54 у tools/new_job.py), артикул — из настроек.
  assert.equal(byRow.get(54).name, 'ЛПА-142-101');
  assert.equal(byRow.get(54).qty, 22);
  assert.equal(byRow.get(54).article, 'ЛПА-142-101');
  assert.equal(byRow.get(35).name, 'KDI.8DC24', 'DI 24В и каналы NAMUR идут в KDI.8DC24');
  assert.ok(plan.rows[35] > 0);
  assert.ok(plan.rows[36] > 0, 'DO 220В → KDO.8R (строка 36)');
  assert.ok(plan.rows[37] > 0, 'DO 24В → KDO.8SR (строка 37)');
  assert.ok(plan.rows[32] > 0, 'AO → AIO.1.00/2.CLU2 (строка 32)');
  assert.equal(plan.rows[47], 0, 'FI не превращается в TREI: строка 47 считается по HART');
  assert.equal(plan.rows[23], 1, 'ФПО — константа шаблона');
  assert.equal(plan.rows[56], 1, '6PK-214 — константа шаблона');

  // HART-входы включают строку 47 и её источник питания (48).
  const hart = core.planColumnsFromSignals({ ai_hart: 32 }, { ctrlPair: 'Yes' });
  assert.equal(hart.rows[47], 3, '32 HART + резерв = 36 каналов → ROUNDUP(36 / 16) = 3');
  assert.ok(hart.rows[48] >= 1);

  // Правило 1di_0bar: барьеров нет, каждый датчик — один DI.
  const noBar = core.planColumnsFromSignals({ diNamur: 10 }, { namurRule: '1di_0bar', ctrlPair: 'No' });
  assert.equal(noBar.p410, 1);
  assert.equal(
    noBar.columns.find((c) => c.row === 54),
    undefined,
  );
  assert.equal(noBar.totals.namurBarriers, 0);
  assert.equal(noBar.totals.namurChannels, 10);
  assert.equal(core.planColumnsFromSignals({}, {}).rows[26], 0, 'без сигналов контроллеров нет');
});

test('калькулятор браузера и tools/build_bom.py дают одинаковые строки 23–56', { skip: !hasPythonDeps }, () => {
  const cases = {
    U1: { ai_tc: 12, ai_rtd: 3, ai_4_20: 10, ao: 8, di_24: 22, di_namur: 24, di_220: 5, do_24: 30, do_220: 9, fi: 1, ethernet: 2 },
    U2: { ai_tc: 7, ao: 3, di_24: 40, di_namur: 6, do_24: 17, do_220: 4 },
    big: {
      ai_tc: 120,
      ai_rtd: 30,
      ai_4_20: 80,
      ao: 60,
      di_24: 300,
      di_namur: 270,
      di_220: 20,
      do_24: 480,
      do_220: 180,
      fi: 6,
      ethernet: 6,
    },
    exi: { ai_tc_exi: 5, ai_rtd_exi: 2, ai_4_20_exi: 4, ao_exi: 3, di_24_exi: 10, do_24_exi: 7, fi_exi: 2, di_namur: 9 },
    noBarrier: { di_namur: 10, di_24: 4 },
    empty: {},
  };
  const code = `
import json, sys
sys.path.insert(0, 'tools')
import build_bom as b
payload = json.load(sys.stdin)
project = json.loads(open('project/anonymised-project.json', encoding='utf-8').read())
table = b.service_table(project)
params = {**b.DEFAULT_PARAMS, **{f'C{r}': a for r, a in b.ROW_ARTICLES.items()}}
params['D21'] = 0
out = {}
for name, sig in payload.items():
    rule = '1di_0bar' if name == 'noBarrier' else '1bar_2di'
    cols, summary = b.plan_columns_from_signals(sig, reserve_percent=10, reserve_rounding='ceil', namur_rule=rule)
    params['namur_di_per_sensor'] = summary['namur_di_per_sensor']
    params['namur_barriers_enabled'] = summary['namur_barriers_enabled']
    out[name] = {str(r): int(q) for r, q in b.compute_rows(params, cols, table).items()}
print(json.dumps(out))
`;
  const pyRows = JSON.parse(execFileSync(PYTHON, ['-c', code], { cwd: ROOT, encoding: 'utf8', input: JSON.stringify(cases) }));
  for (const [name, sig] of Object.entries(cases)) {
    const plan = core.planColumnsFromSignals(sig, {
      reservePercent: 10,
      reserveRounding: 'ceil',
      namurRule: name === 'noBarrier' ? '1di_0bar' : '1bar_2di',
      namurBarrier: 'ЛПА-340-100',
      ctrlPair: 'Yes',
    });
    const jsRows = {};
    Object.keys(pyRows[name]).forEach((r) => {
      jsRows[r] = plan.rows[r] || 0;
    });
    assert.deepEqual(jsRows, pyRows[name], `строки 23–56 расходятся с build_bom.py: ${name}`);
  }
});

test('core: кириллические коды КП (У1, СВП) подхватывают signal_totals без потерь', () => {
  const merged = {
    format: 'merged-asutp-project',
    version: 2,
    cabinets: [
      { id: 'У1-C1', kp: 'У1', cabinet_no: 1, controller_count: 2, rail_count: 4, signal_totals: { di: 40, do: 30, ai: 12, ao: 4 } },
      { id: 'СВП-C1', kp: 'СВП', cabinet_no: 1, controller_count: 1, rail_count: 3, signal_totals: { di: 16, do: 20, ai: 8, ao: 2 } },
    ],
    scheme: {
      format: 'structural-scheme',
      version: 2,
      project: core.PROJECT_DEFAULTS,
      autoCabs: [
        { id: 'c1', name: 'Шкаф У1', ctrls: 2 },
        { id: 'c2', name: 'Шкаф СВП-1', ctrls: 1 },
      ],
      opItems: [],
      racks: [],
      netCabs: [],
    },
  };
  const st = core.normalizeState(merged);
  assert.equal(st.autoCabs[0].diN, 40);
  assert.equal(st.autoCabs[0].doN, 30);
  assert.equal(st.autoCabs[0].aiN, 12);
  assert.equal(st.autoCabs[1].diN, 16);
  assert.equal(st.autoCabs[1].aoN, 2);
  assert.equal(core.matchCabinetKp({ id: 'x', name: 'Без совпадения' }, { У1: {} }), null);
  assert.equal(core.matchCabinetKp({ id: 'c-LSU-NOV', name: '' }, { 'LSU-NOV': { diN: 4 } }), 'LSU-NOV');
});

test('core: buildConsolidatedSpec, buildProjectSummaryCsv и buildSignalsCsv', () => {
  const state = core.createDefaultState();
  state.sections = {
    meta: {
      project_code: { value: 'TZ-1' },
      proposal_number: { value: '' },
      date: { value: '' },
      customer: { value: 'ООО «Тест;1»' },
      object: { value: 'Объект' },
    },
    tkp: { G10: { value: 2 }, G12: { value: 10 }, G13: { value: 4 }, G14: { value: 20 }, G15: { value: 16 }, G16: { value: 3 } },
    specification: {
      rows: [
        { article: { value: 'АРКС400.P410' }, description: { value: 'Контроллер' }, unit: { value: 'шт.' }, quantity: { value: 2 } },
        { article: { value: 'АРКС400.P410' }, description: { value: 'Контроллер' }, unit: { value: 'шт.' }, quantity: { value: 2 } },
      ],
    },
    cabinets: [
      {
        id: { value: 'U1-C1' },
        kp: { value: 'U1' },
        kp_name: 'Участок 1',
        cabinet_no: 1,
        controller_count: { value: 2 },
        rail_count: 4,
        signal_totals: {
          di: { value: 24 },
          do: { value: 18 },
          ai: { value: 10 },
          ao: { value: 4 },
          fi: { value: 1 },
          namur: { value: 12 },
          ethernet: { value: 2 },
        },
      },
    ],
    digital_interfaces: {
      rows: [
        {
          kp: 'U1',
          name: 'Участок 1',
          ethernet: { value: 2 },
          profibus: { value: 0 },
          foundation_fieldbus: { value: 0 },
          modbus_rs232: { value: 0 },
          modbus_rs485: { value: 0 },
          note: 'Ethernet 2 шт',
        },
      ],
    },
  };
  const spec = core.buildConsolidatedSpec(state.sections);
  assert.equal(spec.length, 1);
  assert.equal(spec[0].qty, 4);
  assert.equal(spec[0].price, '');
  const sumCsv = core.buildProjectSummaryCsv(state);
  assert.ok(sumCsv.includes('\uFEFF'));
  assert.ok(sumCsv.includes('"ООО «Тест;1»"'), 'поле с точкой с запятой экранировано');
  assert.ok(sumCsv.includes('Номер КП (заполнить вручную);'));
  const sigCsv = core.buildSignalsCsv(state);
  assert.ok(sigCsv.includes('Ethernet'));
  assert.ok(sigCsv.includes('Ethernet 2 шт'));
  assert.ok(sigCsv.includes('NAMUR (датчиков)'));
});

test('core: normalizeQuestionnaire/plan/JSON/CSV — зажимы, обрезка и форматы конвейера', () => {
  // Пустой вход — значения по умолчанию, участков нет.
  const empty = core.normalizeQuestionnaire(undefined);
  assert.deepEqual(empty.groups, []);
  assert.equal(empty.reservePct, 10);
  assert.equal(empty.reserveRounding, 'ceil');
  assert.equal(empty.ctrlPair, 'Yes');
  assert.equal(empty.namurRule, '1bar_2di');
  assert.equal(empty.namurBarrier, 'ЛПА-340-100');

  // Мусор в параметрах не проходит в расчёт.
  const weird = core.normalizeQuestionnaire({
    reservePct: 500,
    reserveRounding: 'floor',
    ctrlPair: 'maybe',
    namurRule: 'x',
    namurBarrier: 'ЛПА-нет-такого',
    groups: 'не список',
  });
  assert.equal(weird.reservePct, 90, 'резерв больше 90 % зажимается');
  assert.equal(weird.reserveRounding, 'ceil');
  assert.equal(weird.ctrlPair, 'Yes');
  assert.equal(weird.namurRule, '1bar_2di');
  assert.equal(weird.namurBarrier, 'ЛПА-340-100');
  assert.deepEqual(weird.groups, []);

  // Больше 40 участков не берём; дубли id делаются уникальными; строки обрезаются.
  const many = core.normalizeQuestionnaire({
    groups: Array.from({ length: 45 }, () => ({ id: 'same', code: 'U', name: 'x'.repeat(200), di24: -5 })),
  });
  assert.equal(many.groups.length, 40);
  assert.equal(new Set(many.groups.map((g) => g.id)).size, 40, 'id уникальны');
  assert.ok(many.groups[0].name.length <= 80);
  assert.equal(many.groups[0].di24, 0, 'отрицательные количества → 0');

  // План: итоги по участкам, резерв и барьеры складываются.
  const state = {
    questionnaire: {
      reservePct: 10,
      ctrlPair: 'Yes',
      namurRule: '1bar_2di',
      namurBarrier: 'ЛПА-142-101',
      groups: [
        { id: 'a', code: 'U1', name: 'A', aiTc: 10, diNamur: 10, ethernet: 2 },
        { id: 'b', code: 'U2', name: 'B', aiTc: 5, do24: 8 },
      ],
    },
  };
  const plan = core.questionnairePlan(state);
  assert.equal(plan.groups.length, 2);
  assert.equal(plan.totals.ai, 11 + 6, '10 → 11 и 5 → 6 (ceil)');
  assert.equal(plan.totals.namurSensors, 10);
  assert.equal(plan.totals.namurBarriers, 11);
  assert.equal(plan.totals.di, 22, '10 NAMUR = 20 каналов + резерв 2');
  assert.equal(plan.totals.ethernet, 2);
  assert.equal(plan.totals.p410, 4, 'по паре на участок (D12 = Yes)');
  const u1Barrier = plan.groups[0].plan.columns.find((c) => c.row === 54);
  assert.equal(u1Barrier.name, 'ЛПА-142-101', 'выбранный барьер попадает в строку 54');

  // JSON для --from-json: только ненулевые сигналы, заметка — если Ethernet не задан.
  const json = JSON.parse(
    core.buildQuestionnaireJson({
      ...state,
      sections: { meta: { project_code: { value: 'TZ-1' }, customer: { value: 'ЗАКАЗЧИК' } } },
    }),
  );
  assert.equal(json.meta.project_code, 'TZ-1');
  assert.equal(json.meta.customer, 'ЗАКАЗЧИК');
  assert.equal(json.meta.proposal_number, '');
  assert.equal(json.defaults.namur_barrier, 'ЛПА-142-101');
  assert.deepEqual(json.digital_protocols_checked, ['Ethernet']);
  assert.deepEqual(json.groups[0].signals, { ai_tc: 10, di_namur: 10, ethernet: 2 });
  assert.equal(json.groups[1].signals.do_24, 8);
  const withNote = JSON.parse(
    core.buildQuestionnaireJson({
      questionnaire: { groups: [{ id: 'n', code: 'U1', name: 'A', di24: 3, note: 'Ethernet уточняется' }] },
    }),
  );
  assert.equal(withNote.groups[0].ethernet_note, 'Ethernet уточняется');

  // CSV для --from-csv: шапка как у фикстуры, опасные символы в кавычках.
  const csv = core.buildQuestionnaireCsv({
    questionnaire: { groups: [{ id: 'c', code: 'U1', name: 'Участок, «А»', di24: 3, note: 'a"b' }] },
  });
  const [header, row] = csv.trim().split(/\r?\n/);
  assert.equal(header, 'code,name,ai_tc,ai_rtd,ai_4_20,ao,di_24,di_namur,di_220,do_24,do_220,fi,ethernet,note');
  assert.match(row, /^U1,"Участок, «А»",0,0,0,0,3,/);
  assert.match(row, /"a""b"$/);
});

test('core: опросный лист переживает сохранение и загрузку файла проекта', () => {
  const state = core.normalizeState({
    questionnaire: {
      reservePct: 15,
      ctrlPair: 'No',
      namurRule: '1bar_1di',
      namurBarrier: 'ЛПА-142-101',
      groups: [{ id: 'g1', code: 'U1', name: 'Участок 1', ai420: 4, diNamur: 6 }],
    },
  });
  const text = core.serializeState(state);
  const raw = JSON.parse(text);
  assert.equal(raw.questionnaire.reservePct, 15);
  assert.equal(raw.questionnaire.groups[0].diNamur, 6);
  const again = core.parseState(text);
  assert.deepEqual(again.questionnaire, state.questionnaire);

  // Файл без опросного листа не обрастает пустым разделом (байт-в-байт).
  const plain = core.normalizeState({ project: { ...core.PROJECT_DEFAULTS } });
  assert.equal(plain.questionnaire, undefined);
  assert.equal(JSON.parse(core.serializeState(plain)).questionnaire, undefined);
});

// ---------- 2. UI-тесты (jsdom): калькулятор опросного листа и сводка ----------

test('UI «Раскладка IO»: калькулятор по сигналам и два барьера ЛПА-340-100 на строках 53 и 54', async () => {
  const app = await openApp();
  await app.tab('Раскладка IO');
  await app.type(app.field('Опросный лист: AI 4-20'), '16');
  await app.type(app.field('Опросный лист: AO'), '4');
  await app.type(app.field('Опросный лист: DI 24В'), '4');
  await app.type(app.field('Опросный лист: NAMUR'), '16');
  await app.type(app.field('Опросный лист: DO 24В'), '8');
  await app.type(app.field('Опросный лист: FI'), '1');
  await app.click(app.$('[data-testid="io-fill-from-signals"]'));
  assert.ok(await waitFor(() => app.$('[data-testid="io-result"]')), 'раскладка по сигналам выполнена');
  assert.ok(app.$('[data-testid="io-dialog"]').textContent.includes('Готово!'), app.$('[data-testid="io-dialog"]').textContent);

  // Проверка: строки 53 и 54 с одинаковым артикулом барьера допустимы одновременно.
  await app.type(app.field('Строка 53: наименование'), 'ЛПА-340-100');
  await app.type(app.field('Строка 53: количество'), '4');
  await app.type(app.field('Строка 54: наименование'), 'ЛПА-340-100');
  await app.type(app.field('Строка 54: количество'), '6');
  await app.click(app.$('[data-testid="io-calc"]'));
  assert.ok(await waitFor(() => app.$('[data-testid="io-result"]')), 'два барьера ЛПА-340-100 на 53 и 54 работают');
  assert.deepEqual(app.errors, []);
  app.w.close();
});

test('UI «Сводка проекта»: пустой номер КП, Ethernet, сводная спецификация и экспорт CSV', async () => {
  const sampleSections = {
    format: 'merged-asutp-project',
    version: 2,
    meta: {
      project_code: { value: 'TZ-UI-1' },
      proposal_number: { value: '' },
      date: { value: '' },
      customer: { value: '' },
      object: { value: 'Тест' },
    },
    tkp: { G10: { value: 1 }, G12: { value: 12 }, G13: { value: 4 }, G14: { value: 24 }, G15: { value: 16 }, G16: { value: 2 } },
    cabinets: [
      {
        id: { value: 'U1-C1' },
        kp: { value: 'U1' },
        kp_name: 'Участок 1',
        cabinet_no: 1,
        controller_count: { value: 2 },
        rail_count: 4,
        signal_totals: {
          di: { value: 24 },
          do: { value: 16 },
          ai: { value: 12 },
          ao: { value: 4 },
          fi: { value: 1 },
          namur: { value: 8 },
          ethernet: { value: 2 },
        },
      },
    ],
    digital_interfaces: {
      protocols: ['Ethernet'],
      notes: 'Ethernet уточняется',
      rows: [
        {
          kp: 'U1',
          name: 'Участок 1',
          ethernet: { value: 2 },
          profibus: { value: 0 },
          foundation_fieldbus: { value: 0 },
          modbus_rs232: { value: 0 },
          modbus_rs485: { value: 0 },
          note: 'Ethernet 2 шт',
        },
      ],
    },
    specification: {
      rows: [
        {
          kp: 'U1',
          article: { value: 'АРКС400.P410' },
          description: { value: 'Контроллер' },
          unit: { value: 'шт.' },
          quantity: { value: 2 },
        },
      ],
    },
    scheme: {
      format: 'structural-scheme',
      version: 2,
      project: { ...core.PROJECT_DEFAULTS },
      autoCabs: [{ id: 'c1', name: 'Шкаф У1', ctrls: 2 }],
      opItems: [],
      racks: [],
      netCabs: [],
    },
  };
  const serialized = core.serializeState(core.normalizeState(sampleSections));
  const app2 = await openApp({ storage: { [core.STORAGE_KEY]: serialized } });
  await app2.tab('Сводка проекта');
  assert.equal(app2.field('Номер КП').value, '', 'номер КП пустой по умолчанию');
  assert.ok(app2.$('[data-testid="merged-digital"]'), 'таблица Ethernet / цифровых интерфейсов показана');
  assert.ok(app2.$('[data-testid="merged-digital"]').textContent.includes('Ethernet 2 шт'));
  assert.ok(app2.$('[data-testid="merged-spec"]'), 'сводная спецификация показана');
  assert.ok(app2.$('[data-testid="merged-cabinets"]').textContent.includes('NAMUR'));
  assert.ok(app2.$('[data-testid="merged-cabinets"]').textContent.includes('FI'));

  await app2.type(app2.field('Номер КП'), 'КП-42/26');
  await app2.click(app2.$('[data-testid="export-summary-csv"]'));
  await app2.click(app2.$('[data-testid="export-signals-csv"]'));
  assert.equal(app2.downloads.length, 2, 'оба CSV экспорта запущены');
  assert.ok(app2.downloads[0].name.endsWith('_summary.csv'));
  assert.ok(app2.downloads[1].name.endsWith('_signals.csv'));
  assert.deepEqual(app2.errors, []);
  app2.w.close();
});

test('UI «Опросный лист»: участки, итоги/шкафы и выгрузка JSON/CSV для конвейера', { skip: !hasPythonDeps }, async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'quest-ui-'));
  try {
    const app = await openApp();
    await app.tab('Опросный лист');
    assert.ok(app.$('[data-testid="quest-tab"]'), 'вкладка «Опросный лист» открыта');
    await app.click(findAddGroup(app));

    // Количества как в бумажном опросном листе: 28 AI ТП, 24 NAMUR, 96 DO 24В, 2 Ethernet.
    await app.type(app.field('U1: AI ТП'), '28');
    await app.type(app.field('U1: NAMUR'), '24');
    await app.type(app.field('U1: DO 24В'), '96');
    await app.type(app.field('U1: Ethernet'), '2');

    const totals = app.$('[data-testid="quest-totals"]').textContent;
    assert.match(totals, /AI 31/, '28 AI ТП + 10 % ceil = 31');
    assert.match(totals, /DI 54/, '24 NAMUR × 2 DI + 10 % ceil = 54');
    assert.match(totals, /DO 106/, '96 DO 24В + 10 % ceil = 106');
    assert.match(totals, /NAMUR: 24 датчиков \/ 27 барьеров/);
    assert.match(totals, /Ethernet 2/);

    // Сводная BOM-таблица вкладки: строка 54 — барьер, 35 — KDI.8DC24, 37 — KDO.8SR.
    const bom = app.$('[data-testid="quest-bom"]').textContent;
    assert.ok(bom.includes('ЛПА-340-100'), 'барьер NAMUR в спецификации вкладки');
    assert.ok(bom.includes('KDI.8DC24'));
    assert.ok(bom.includes('KDO.8SR'));

    await app.click(app.$('[data-testid="quest-calc"]'));
    assert.ok(await waitFor(() => app.$('[data-testid="quest-cabinets"]')), 'шкафы рассчитаны');
    const cabText = app.$('[data-testid="quest-cabinets"]').textContent;
    assert.match(cabText, /Шкафов \(G10\): \d+/);
    assert.match(cabText, /U1 — Участок 1/);

    // Выгрузка входа конвейера: JSON для --from-json и CSV для --from-csv.
    await app.click(app.$('[data-testid="quest-export-json"]'));
    await app.click(app.$('[data-testid="quest-export-csv"]'));
    assert.equal(app.downloads.length, 2);
    assert.ok(app.downloads[0].name.endsWith('_questionnaire.json'));
    assert.ok(app.downloads[1].name.endsWith('_questionnaire.csv'));
    const jsonText = await app.blobs[0].text();
    const csvText = await app.blobs[1].text();
    const doc = JSON.parse(jsonText);
    assert.equal(doc.groups.length, 1);
    assert.equal(doc.groups[0].signals.ai_tc, 28);
    assert.equal(doc.groups[0].signals.di_namur, 24);
    assert.equal(doc.groups[0].signals.do_24, 96);
    assert.equal(doc.groups[0].signals.ethernet, 2);
    assert.equal(doc.defaults.reserve_percent, 10);
    assert.equal(doc.defaults.namur_rule, '1bar_2di');
    assert.deepEqual(doc.digital_protocols_checked, ['Ethernet']);
    assert.match(csvText, /code,name,ai_tc/);

    // Вход вкладки — ровно то, что читает CLI: тот же участок даёт те же числа.
    const questPath = path.join(dir, 'quest.json');
    fs.writeFileSync(questPath, jsonText, 'utf8');
    const csvPath = path.join(dir, 'quest.csv');
    fs.writeFileSync(csvPath, csvText, 'utf8');
    const projPath = path.join(dir, 'proj.json');
    runPy('tools/new_job.py', ['--from-json', questPath, '--code', 'TZ-UI-QUEST', '--out', projPath, '--build-all']);
    const project = JSON.parse(fs.readFileSync(projPath, 'utf8'));
    validateProjectSchema(projPath);
    assert.ok(project.tkp.G10.value >= 1, `шкафы посчитаны: ${project.tkp.G10.value}`);
    assert.equal(project.tkp.G12.value, 31, 'AI с резервом');
    assert.equal(project.tkp.G14.value, 54, 'DI: 24 NAMUR = 48 каналов + резерв');
    assert.equal(project.tkp.G15.value, 106, 'DO 24В с резервом');
    const barriers = project.specification.rows.filter((r) => r.article.value === 'ЛПА-340-100').reduce((a, r) => a + r.quantity.value, 0);
    assert.equal(barriers, 27, '24 NAMUR + 10 % ceil = 27 барьеров');

    // CSV из вкладки читается --from-csv теми же количествами.
    const csvProj = path.join(dir, 'proj-csv.json');
    runPy('tools/new_job.py', ['--from-csv', csvPath, '--code', 'TZ-UI-QUEST', '--out', csvProj]);
    const csvProject = JSON.parse(fs.readFileSync(csvProj, 'utf8'));
    assert.equal(csvProject.tkp.G14.value, 54);

    assert.deepEqual(app.errors, []);
    app.w.close();
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

// Автосохранение вкладки: ввод опросного листа переживает перезагрузку страницы.
test('UI «Опросный лист»: ввод сохраняется в браузере', async () => {
  const app = await openApp();
  await app.tab('Опросный лист');
  await app.click(findAddGroup(app));
  await app.type(app.field('U1: AI 4–20'), '7');
  await app.w.__flushSchemeSave();
  const saved = app.w.localStorage.getItem(core.STORAGE_KEY);
  assert.ok(saved, 'проект записан в localStorage');
  const restored = core.normalizeState(JSON.parse(saved));
  assert.equal(restored.questionnaire.groups.length, 1);
  assert.equal(restored.questionnaire.groups[0].ai420, 7);
  assert.deepEqual(app.errors, []);
  app.w.close();
});

// ---------- 3. Интеграционные тесты CLI / Python-конвейера (опросный лист → BOM → DIN → Excel → Word) ----------

test(
  'CLI-конвейер: --from-json → BOM → DIN (авторазбиение) → Excel (сводная + сигналы с Ethernet) → Word',
  { skip: !hasPythonDeps },
  () => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'quest-json-'));
    try {
      const projPath = path.join(dir, 'proj.json');
      const docxPath = path.join(dir, 'tkp.docx');

      // 1. --check на JSON-фикстуре
      const chk = runPy('tools/new_job.py', ['--from-json', SAMPLE_JSON, '--check']);
      assert.match(chk, /NEW-JOB PASS/);

      // 2. Полный цикл (--build-all)
      const built = runPy('tools/new_job.py', ['--from-json', SAMPLE_JSON, '--code', 'TZ-QUEST-001', '--out', projPath, '--build-all']);
      assert.match(built, /Excel: proj\.xlsx; Word: ТКП_полный\.docx/);

      const project = JSON.parse(fs.readFileSync(projPath, 'utf8'));
      validateProjectSchema(projPath);

      // 8 участков (в т.ч. участок только с Ethernet) должны разложиться минимум на
      // 5 шкафов: базовый шкаф на участок + авто-разбиение D21 по рейкам 1800 мм.
      assert.ok(project.tkp.G10.value >= 5, `ожидалось >= 5 шкафов, получено ${project.tkp.G10.value}`);
      assert.equal(project.meta.proposal_number.value, '', 'номер КП пустой');
      assert.equal(project.meta.date.value, '', 'дата пустая');

      // NAMUR 1+1: U1 имеет 24 NAMUR датчика → 27 барьеров ЛПА-340-100
      // (24 + ceil(24 × 10 %), резерв только вверх).
      const u1Barriers = project.specification.rows
        .filter((r) => r.kp === 'U1' && r.article.value === 'ЛПА-340-100')
        .reduce((a, r) => a + r.quantity.value, 0);
      assert.equal(u1Barriers, 27);

      // Цифровые интерфейсы Ethernet явно записаны в проекте.
      const ethRows = project.digital_interfaces.rows;
      assert.equal(ethRows.find((r) => r.kp === 'U1').ethernet.value, 2);
      assert.equal(ethRows.find((r) => r.kp === 'U4').ethernet.value, 2);

      // Проверка Excel (сводная спецификация + сигналы с Ethernet + пустые цены H/J).
      const xlsxOut = path.join(dir, 'check_spec.xlsx');
      runPy('tools/export_spec_excel.py', ['--project', projPath, '--out', xlsxOut]);
      const xlCheck = `
import warnings
warnings.simplefilter('ignore')
from openpyxl import load_workbook
wb = load_workbook(${JSON.stringify(xlsxOut)}, data_only=False)
assert wb.sheetnames[:2] == ['Сводная спецификация', 'Сигналы и шкафы'], wb.sheetnames
ws_sig = wb['Сигналы и шкафы']
rows = list(ws_sig.iter_rows(min_row=3, values_only=True))
eth_col = [r for r in rows if r[0] and 'U1' in str(r[0])][0][11]
assert eth_col == 2, eth_col
ws_sum = wb['Сводная спецификация']
assert ws_sum['C3'].value == '(заполнить вручную)', ws_sum['C3'].value
assert ws_sum['H8'].value is None or ws_sum['H7'].value is None
print('XL_OK')
`;
      const xlRes = execFileSync(PYTHON, ['-c', xlCheck], { cwd: ROOT, encoding: 'utf8' });
      assert.match(xlRes, /XL_OK/);

      // Проверка Word ТКП: плейсхолдер номера КП сохранён, есть таблица Ethernet и параметры.
      // Сначала валидация в режиме --check (собирает документ во временный каталог),
      // затем реальная сборка в файл, который разбираем python-docx.
      const chkTkp = runPy('tools/build_tkp_full.py', ['--project', projPath, '--check']);
      assert.match(chkTkp, /TKP-FULL PASS/);
      runPy('tools/build_tkp_full.py', ['--project', projPath, '--out', docxPath]);
      const wCheck = `
import zipfile
from docx import Document
doc = Document(${JSON.stringify(docxPath)})
text = '\\n'.join(p.text for p in doc.paragraphs)
for t in doc.tables:
    for r in t.rows:
        text += '\\n' + ' | '.join(c.text.strip() for c in r.cells)
assert 'Цифровые интерфейсы (Ethernet и полевые шины)' in text
assert 'Ethernet 2 шт (протокол уточняется)' in text
assert 'Параметры проектирования и опросного листа' in text
assert '0 классов' not in text
with zipfile.ZipFile(${JSON.stringify(docxPath)}) as z:
    xml = '\\n'.join(z.read(n).decode('utf-8') for n in z.namelist() if n.startswith('word/') and n.endswith('.xml'))
assert '№ __/1 от __.__.2026' in xml
print('DOCX_OK')
`;
      const wRes = execFileSync(PYTHON, ['-c', wCheck], { cwd: ROOT, encoding: 'utf8' });
      assert.match(wRes, /DOCX_OK/);
    } finally {
      fs.rmSync(dir, { recursive: true, force: true });
    }
  },
);

test('CLI-конвейер: --from-csv, --pdf (текстовый слой) и --namur-barrier ЛПА-142-101', { skip: !hasPyPdf }, () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'quest-csv-pdf-'));
  try {
    // CSV → проект → схема валидна, барьер ЛПА-142-101
    const csvProj = path.join(dir, 'csv.json');
    runPy('tools/new_job.py', ['--from-csv', SAMPLE_CSV, '--namur-barrier', 'ЛПА-142-101', '--out', csvProj]);
    validateProjectSchema(csvProj);
    runPy('tools/build_bom.py', ['--project', csvProj]);
    const csvData = JSON.parse(fs.readFileSync(csvProj, 'utf8'));
    const altBar = csvData.specification.rows.find((r) => r.article.value === 'ЛПА-142-101');
    assert.ok(altBar && altBar.quantity.value > 0, 'выбранный барьер ЛПА-142-101 попал в спецификацию');

    // PDF с текстовым слоем → --check и полный проект
    const pdfChk = runPy('tools/new_job.py', ['--pdf', SAMPLE_PDF, '--check']);
    assert.match(pdfChk, /NEW-JOB PASS/);
    const pdfProj = path.join(dir, 'pdf.json');
    runPy('tools/new_job.py', ['--pdf', SAMPLE_PDF, '--out', pdfProj]);
    validateProjectSchema(pdfProj);
    const pdfData = JSON.parse(fs.readFileSync(pdfProj, 'utf8'));
    assert.equal(pdfData.cabinets.length, 2);
    assert.equal(pdfData.digital_interfaces.rows[0].ethernet.value, 2);
    assert.equal(pdfData.project_config.cabinet_lighting, true);
    assert.equal(pdfData.project_config.scada, false);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('CLI: шаблон опросного листа (--template-out) заполняется и проходит конвейер', { skip: !hasPythonDeps }, () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'quest-tpl-'));
  try {
    const tplJson = path.join(dir, 'tpl.json');
    const out = runPy('tools/new_job.py', ['--template-out', tplJson, '--template-groups', '3', '--code', 'TZ-TPL-1']);
    assert.match(out, /шаблон JSON \(--from-json\)/);
    const doc = JSON.parse(fs.readFileSync(tplJson, 'utf8'));
    assert.equal(doc.groups.length, 3);
    assert.equal(doc.meta.project_code, 'TZ-TPL-1');
    assert.equal(doc.defaults.reserve_percent, 10);
    assert.equal(doc.defaults.namur_rule, '1bar_2di');
    // Шаблон — валидный вход: пустой проходит --check без ошибок.
    assert.match(runPy('tools/new_job.py', ['--from-json', tplJson, '--check']), /NEW-JOB PASS/);

    // Заполнили один участок — поехал полный конвейер.
    doc.groups[0].signals.di_namur = 24;
    doc.groups[0].signals.ai_tc = 12;
    fs.writeFileSync(tplJson, JSON.stringify(doc), 'utf8');
    const projPath = path.join(dir, 'proj.json');
    runPy('tools/new_job.py', ['--from-json', tplJson, '--out', projPath, '--build-all']);
    const project = JSON.parse(fs.readFileSync(projPath, 'utf8'));
    validateProjectSchema(projPath);
    assert.ok(project.tkp.G10.value >= 1);
    assert.equal(project.tkp.G12.value, 14, '12 AI ТП + 10 % ceil = 14');
    assert.equal(project.tkp.G14.value, 54, '24 NAMUR × 2 DI + резерв');

    // CSV-шаблон: те же колонки, что читает --from-csv.
    const tplCsv = path.join(dir, 'tpl.csv');
    assert.match(runPy('tools/new_job.py', ['--template-out', tplCsv, '--template-groups', '2']), /шаблон CSV \(--from-csv\)/);
    const csvText = fs.readFileSync(tplCsv, 'utf8');
    assert.match(csvText, /^code,name,ai_tc,ai_rtd,ai_4_20,ao,di_24,di_namur,di_220,do_24,do_220,fi,ethernet,note/);
    assert.equal(csvText.trim().split('\n').length, 3, 'шапка + 2 участка');
    const csvProj = path.join(dir, 'proj-csv.json');
    runPy('tools/new_job.py', ['--from-csv', tplCsv, '--out', csvProj]);
    assert.equal(JSON.parse(fs.readFileSync(csvProj, 'utf8')).cabinets.length, 2);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('CLI: опечатка в ключе сигналов — ошибка в --check и предупреждение в обычном прогоне', { skip: !hasPythonDeps }, () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'quest-typo-'));
  try {
    const typoPath = path.join(dir, 'typo.json');
    fs.writeFileSync(
      typoPath,
      JSON.stringify({
        meta: { project_code: 'TZ-TYPO' },
        groups: [{ code: 'U1', name: 'Участок с опечаткой', signals: { di_namyr: 24, ai_4_20: 5 } }],
      }),
      'utf8',
    );
    let failed = null;
    try {
      runPy('tools/new_job.py', ['--from-json', typoPath, '--check']);
    } catch (e) {
      failed = String(e.stderr || e.message);
    }
    assert.ok(failed, '--check падает на опечатке');
    assert.match(failed, /di_namyr/);
    assert.match(failed, /допустимые ключи/);

    // Обычный прогон не падает: предупреждение в stderr, проект собирается.
    const projPath = path.join(dir, 'proj.json');
    const res = require('node:child_process').spawnSync(
      PYTHON,
      [path.join(ROOT, 'tools/new_job.py'), '--from-json', typoPath, '--out', projPath],
      { cwd: ROOT, encoding: 'utf8' },
    );
    assert.equal(res.status, 0, res.stderr);
    assert.match(res.stderr, /ВНИМАНИЕ: участок «Участок с опечаткой»: неизвестные ключи сигналов di_namyr/);
    const project = JSON.parse(fs.readFileSync(projPath, 'utf8'));
    // Опечатка не превращается в сигналы, но корректный ключ ai_4_20 учтён.
    assert.equal(project.tkp.G12.value, 6, '5 AI 4–20 мА + 10 % ceil = 6');
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});
