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
sys.path.insert(0, 'roadmap/tools')
import verify_roadmap
schema = json.loads(open('schema/project.schema.json', encoding='utf-8').read())
proj = json.loads(open(${JSON.stringify(projectPath)}, encoding='utf-8').read())
verify_roadmap.check_schema(proj, schema, schema)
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
  const dom = new JSDOM(PAGE, {
    url: ORIGIN,
    runScripts: 'dangerously',
    virtualConsole,
    pretendToBeVisual: true,
    beforeParse(w) {
      if (storage) Object.entries(storage).forEach(([k, v]) => w.localStorage.setItem(k, v));
      w.URL.createObjectURL = () => 'blob:test';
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

test('core.planColumnsFromSignals: NAMUR 1+1, FI, DO 220В, D12=Yes/No и выбор барьера', () => {
  const plan = core.planColumnsFromSignals(
    { ai420: 16, ao: 8, di24: 6, diNamur: 20, do24: 16, do220: 4, fi: 1 },
    { reservePercent: 10, reserveRounding: 'ceil', namurRule: '1bar_2di', namurBarrier: 'ЛПА-142-101', ctrlPair: 'Yes' },
  );
  assert.equal(plan.ctrlPair, 'Yes');
  assert.equal(plan.p410, 2);
  assert.equal(plan.totals.namurBarriers, 22, '20 NAMUR + 10% ceil = 22 барьера');
  assert.equal(plan.totals.fi, 2, '1 FI + 10% ceil = 2');
  const byRow = new Map(plan.columns.map((c) => [c.row, c]));
  assert.equal(byRow.get(53).name, 'ЛПА-142-101');
  assert.equal(byRow.get(53).qty, 22);
  assert.equal(byRow.get(47).name, 'TREI S240HC-0');
  assert.equal(byRow.get(36).name, 'KDO.8R');

  const noBar = core.planColumnsFromSignals({ diNamur: 10 }, { namurRule: '1di_0bar', ctrlPair: 'No' });
  assert.equal(noBar.p410, 1);
  assert.equal(
    noBar.columns.find((c) => c.row === 53),
    undefined,
  );
  assert.equal(noBar.totals.namurBarriers, 0);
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
