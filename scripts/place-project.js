#!/usr/bin/env node
// Раскладка шкафов по DIN-рейкам из файла проекта (мост «проект → placement»).
//
// Считает `placement` тем же движком, что вкладка «Раскладка IO»
// (`src/placement.js`), и записывает раздел в общий файл проекта.
//
// Вход: раздел `io_inputs` проекта (параметры листа «1» и матрица столбцов,
// заполняет браузерная вкладка «Опросный лист») + раздел `specification`
// (количества строк 23–56). Если в проекте нет `io_inputs`, матрица берётся
// из файла, переданного явно через `--io`.
//
// Команда:
//   node scripts/place-project.js --check --io <матрица.json> [--project …]
//   node scripts/place-project.js --project project/new-project.json [--out …]
//
// --check сверяет результат с `project/placement.json` (1 539 позиций,
// 25 шкафов, 200 реек) — то есть с сохранённым выводом макроса, item-by-item.
const fs = require('node:fs');
const path = require('node:path');
const placement = require('../src/placement.js');

const ROOT = path.join(__dirname, '..');
const DEFAULT_PROJECT = path.join(ROOT, 'project', 'anonymised-project.json');
const CHANNELS = ['di', 'do', 'ai', 'ao'];

const readJson = (file) => JSON.parse(fs.readFileSync(file, 'utf8'));
const pv = (value) => (value && typeof value === 'object' && 'value' in value ? value.value : value);
// Сравнение «по значению»: порядок ключей в файле проекта не значим.
const canon = (value) =>
  Array.isArray(value)
    ? value.map(canon)
    : value && typeof value === 'object'
      ? Object.fromEntries(
          Object.keys(value)
            .sort()
            .map((key) => [key, canon(value[key])]),
        )
      : value;
const same = (a, b) => JSON.stringify(canon(a)) === JSON.stringify(canon(b));

function bomFor(project, kp) {
  const rows = (project.specification && project.specification.rows) || [];
  const out = {};
  for (const row of rows) {
    if (pv(row.kp) !== kp) continue;
    const article = String(pv(row.article));
    out[article] = (out[article] || 0) + Number(pv(row.quantity));
  }
  return out;
}

function pairsOf(project, ioFile) {
  const own = project.io_inputs && project.io_inputs.controller_pairs;
  if (own && Object.keys(own).length) return own;
  if (ioFile && fs.existsSync(ioFile)) return readJson(ioFile).controller_pairs || {};
  return {};
}

function buildPlacement(project, ioFile) {
  const pairs = pairsOf(project, ioFile);
  const keys = Object.keys(pairs);
  if (!keys.length) {
    throw new Error(
      'в проекте нет раздела io_inputs и не найден файл матрицы листа «1» — ' + 'передайте матрицу явно через --io <file.json>',
    );
  }
  const catalog = project.catalog || { articles: [] };
  const controllerPairs = {};
  let items = 0;
  let rails = 0;
  let cabinets = 0;
  for (const kp of keys) {
    const bom = bomFor(project, kp);
    if (!Object.keys(bom).length) {
      throw new Error(`${kp}: в разделе specification нет позиций для этой пары — заполните спецификацию`);
    }
    let result;
    try {
      result = placement.placeControllerPair(pairs[kp], bom, catalog);
    } catch (err) {
      throw new Error(`${kp}: ${err.message}${err.code ? ` (код ${err.code})` : ''}`, { cause: err });
    }
    controllerPairs[kp] = result;
    items += result.total_items;
    rails += result.rail_count;
    cabinets += result.used_cabinets;
  }
  return {
    section: {
      source: {
        document: 'scripts/place-project.js',
        page: null,
        locator: 'раскладка src/placement.js по разделам io_inputs + specification',
        section: null,
      },
      status: 'derived',
      total_items: items,
      controller_pairs: controllerPairs,
    },
    items,
    rails,
    cabinets,
  };
}

// Шкафы проекта приводятся к фактической раскладке: число шкафов и реек в них
// берутся из результата, итоги каналов остаются на первом шкафу пары (Табл. А.2
// даёт каналы только по контроллерной паре, а не по шкафу — архитектурное решение A3).
function applyCabinets(project, section) {
  if (!Array.isArray(project.cabinets) || !project.cabinets.length) return;
  const byKp = new Map();
  for (const cab of project.cabinets) {
    const kp = String(pv(cab.kp));
    if (!byKp.has(kp)) byKp.set(kp, []);
    byKp.get(kp).push(cab);
  }
  const out = [];
  for (const [kp, list] of byKp) {
    const pair = section.controller_pairs[kp];
    if (!pair) {
      out.push(...list);
      continue;
    }
    const railsPer = {};
    for (const rail of pair.rails) {
      const n = String(rail.cabinet);
      railsPer[n] = (railsPer[n] || 0) + 1;
    }
    const template = list[0];
    for (let n = 1; n <= pair.cabinet_count; n++) {
      const existing = list.find((cab) => Number(pv(cab.cabinet_no)) === n);
      const cab = existing ? { ...existing } : JSON.parse(JSON.stringify(template));
      cab.id = existing ? cab.id : `${kp}-C${n}`;
      cab.cabinet_no = n;
      cab.rail_count = railsPer[String(n)] || 0;
      if (!existing) {
        const totals = {};
        const tplTotals = template.signal_totals || {};
        for (const key of Object.keys(tplTotals)) {
          const wrap = tplTotals[key];
          totals[key] =
            wrap && typeof wrap === 'object' && 'value' in wrap
              ? { ...wrap, value: 0 }
              : { value: 0, status: 'derived', source: cab.source };
        }
        for (const key of CHANNELS) {
          if (!totals[key]) {
            const wrap = tplTotals[key];
            totals[key] = wrap && typeof wrap === 'object' ? { ...wrap, value: 0 } : { value: 0 };
          }
        }
        cab.signal_totals = totals;
      }
      out.push(cab);
    }
  }
  project.cabinets = out;
}

// Инварианты, которые держит остальной инструмент:
//   * G10 «Сводной спецификации» = сумма сохранённых D21;
//   * D21 каждой пары = число шкафов после раскладки (строки 45–46 — блоки
//     питания, они не размещаются на рейках, поэтому второй прогон
//     внешний расчёт спецификации уточняет их количества).
function applyWorkInputs(project, section) {
  let used = 0;
  for (const pair of Object.values(section.controller_pairs)) used += pair.saved_D21;
  if (project.tkp && project.tkp.G10) {
    // Совпало с уже записанным значением — происхождение не переписываем:
    // повторный прогон на finished job должен быть no-op.
    if (Number(pv(project.tkp.G10)) !== used) {
      project.tkp.G10 = {
        ...project.tkp.G10,
        value: used,
        status: 'derived',
        source: {
          document: 'scripts/place-project.js',
          page: null,
          locator: 'сумма сохранённых D21 по всем парам',
          section: null,
        },
      };
    }
  }
  if (
    project.tkp &&
    project.tkp.G16 &&
    Number(pv(project.tkp.G16)) === 0 &&
    project.digital_interfaces &&
    Array.isArray(project.digital_interfaces.rows)
  ) {
    let digitalTotal = 0;
    for (const r of project.digital_interfaces.rows) {
      for (const key of ['ethernet', 'profibus', 'foundation_fieldbus', 'modbus_rs232', 'modbus_rs485']) {
        digitalTotal += Number(pv(r[key])) || 0;
      }
    }
    if (digitalTotal > 0) {
      project.tkp.G16 = {
        ...project.tkp.G16,
        value: digitalTotal,
        status: 'derived',
        source: {
          document: 'scripts/place-project.js',
          page: null,
          locator: 'сумма цифровых интерфейсов (AF:AJ)',
          section: null,
        },
      };
    }
  }
  const own = project.io_inputs && project.io_inputs.controller_pairs;
  if (!own) return;
  for (const [kp, pair] of Object.entries(section.controller_pairs)) {
    const entry = own[kp];
    if (!entry) continue;
    entry.saved_D21 = pair.saved_D21;
    entry.params = { ...(entry.params || {}), D21: pair.saved_D21 };
  }
}

function check(projectFile, ioFile) {
  const project = readJson(projectFile);
  const expected = readJson(path.join(ROOT, 'project', 'placement.json'));
  const { section, items, rails, cabinets } = buildPlacement(project, ioFile);
  const before = JSON.stringify(project.cabinets);
  const g10 = JSON.stringify(project.tkp && project.tkp.G10);
  applyCabinets(project, section);
  applyWorkInputs(project, section);
  if (JSON.stringify(project.tkp && project.tkp.G10) !== g10) {
    throw new Error('G10 finished job изменился бы при повторной раскладке');
  }
  comparePlacement(section, expected, items, rails, cabinets, before, JSON.stringify(project.cabinets));
  console.log(
    `PLACE PASS: ${items} позиций / ${cabinets} шкафов / ${rails} реек — ` +
      'совпало с project/placement.json (вывод макроса, item-by-item)',
  );
}

// Рейки для сверки — только установленные: слот-проставка CLU22 занимает место
// на монтажной панели, но DIN-рейки в нём нет. Макрос выводил её отдельной
// рейкой с capacity_mm = 0, движок в список не включает вовсе — поэтому обе
// стороны сравниваются без проставок. Служебные признаки движка (clu,
// ctrl_zone, switch_zone) в выводе макроса отсутствуют: это новые данные для
// отрисовки компоновки, на раскладку они не влияют.
const RAIL_FLAGS = ['clearance', 'clu', 'ctrl_zone', 'switch_zone'];
function installedRails(pair) {
  return ((pair && pair.rails) || [])
    .filter((r) => Number(r.capacity_mm) > 0)
    .map((r) => {
      const out = { ...r };
      for (const key of RAIL_FLAGS) delete out[key];
      return out;
    });
}
function comparablePairs(pairs) {
  const out = {};
  for (const [kp, pair] of Object.entries(pairs || {})) {
    const rails = installedRails(pair);
    out[kp] = { ...pair, rails, rail_count: rails.length };
  }
  return out;
}

// Сравнение результата раскладки с сохранённым выводом макроса. Вынесено из
// check(), чтобы проверить логику сверки без провенансных фикстур.
// `before`/`after` — JSON-строки шкафов проекта до и после applyCabinets.
function comparePlacement(section, expected, items, rails, cabinets, before, after) {
  const expectedRails = Object.values(comparablePairs(expected.controller_pairs)).reduce((a, g) => a + g.rails.length, 0);
  if (items !== 1539 || rails !== expectedRails || cabinets !== 25) {
    throw new Error(`раскладка ${items} позиций / ${rails} реек / ${cabinets} шкафов (в сохранённой ${expectedRails} реек)`);
  }
  // Источник отличается намеренно (макрос против движка); сверяются данные.
  if (!same(comparablePairs(section.controller_pairs), comparablePairs(expected.controller_pairs))) {
    throw new Error('раскладка разошлась с project/placement.json');
  }
  if (section.total_items !== expected.total_items) {
    throw new Error(`позиций ${section.total_items} != ${expected.total_items}`);
  }
  if (after !== before) {
    throw new Error('шкафы finished job изменились бы при повторной раскладке');
  }
}

function main(argv) {
  const args = { check: false, project: DEFAULT_PROJECT, io: null, out: null };
  for (let i = 0; i < argv.length; i++) {
    if (argv[i] === '--check') args.check = true;
    else if (argv[i] === '--project') args.project = path.resolve(argv[++i]);
    else if (argv[i] === '--io') args.io = path.resolve(argv[++i]);
    else if (argv[i] === '--out') args.out = path.resolve(argv[++i]);
    else throw new Error(`неизвестный аргумент: ${argv[i]}`);
  }
  if (args.check) {
    if (!args.io) throw new Error('--check требует файл матрицы листа «1»: --io <file.json>');
    if (!fs.existsSync(args.io)) {
      // Провенансные фикстуры acceptance/data/ удалены по требованию:
      // сверку раскладки пропускать, как в build_bom._check / extract_tz.
      console.log('SKIP place-project --check: нет файла матрицы io_inputs.json (фикстуры удалены)');
      return 0;
    }
    check(args.project, args.io);
    return 0;
  }
  const project = readJson(args.project);
  const { section, items, rails, cabinets } = buildPlacement(project, args.io);
  // Повторный прогон на том же проекте не должен переписывать происхождение:
  // если числа совпали с уже сохранённой раскладкой, её source остаётся.
  const previous = project.placement;
  if (previous && same(previous.controller_pairs, section.controller_pairs)) {
    section.source = previous.source;
    section.status = previous.status;
  }
  project.placement = section;
  applyCabinets(project, section);
  applyWorkInputs(project, section);
  const out = args.out || args.project;
  fs.writeFileSync(out, JSON.stringify(project, null, 1) + '\n');
  const shown = path.relative(ROOT, out).startsWith('..') ? out : path.relative(ROOT, out);
  console.log(
    `written ${shown}: раскладка ${items} позиций / ${cabinets} шкафов / ${rails} реек; ` + 'раздел placement записан в файл проекта',
  );
  return 0;
}

if (require.main === module) {
  try {
    process.exitCode = main(process.argv.slice(2));
  } catch (err) {
    console.error(`ошибка: ${err.message}`);
    process.exitCode = 1;
  }
}

module.exports = { buildPlacement, applyCabinets, applyWorkInputs, bomFor, pairsOf, comparePlacement };
