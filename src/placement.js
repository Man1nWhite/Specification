/* Порт планировщика DIN-реек IO-Distribution (Module1.bas) на чистый JavaScript.
 *
 * Вход: строка controller_pairs из раздела io_inputs общего файла проекта
 *       (параметры листа «1») + спецификация строк 23–56 + справочник ширин
 *       Service!H (встроенный или раздел catalog общего файла проекта —
 *       третий необязательный аргумент placeControllerPair/buildModules).
 *       Выход: раздел placement для одного контроллера (шкафы, рейки,
 *       позиции mPos) — тот же формат, что сохраняет ВыгрузитьРаскладку.
 *       Ошибки несут .code — номер из таблицы «Ошибки» бывшего конфигуратора
 *       (см. IO_ERRORS); тексты для интерфейса берутся оттуда.
 *
 * Порядок этапов совпадает с СоздатьКонфигуратор:
 *   1. ДобавитьШкаф "M" на каждую пару P410 ( резерв зоны 224 мм );
 *   1.1 ЗакрепитьРелеЗаКонтроллером (DI 4 / DO 4 на шкаф);
 *   2. ReserveDioBundles + РазместитьГруппуDIO;
 *   2.2 РаспределитьМультиплексоры + РазместитьАналоговуюГруппу;
 *   3. РазместитьОдиночный для остатка.
 */
(function (root) {
  'use strict';

  const EPS = 0.0001;
  const CTRL_ZONE_MM = 224;
  // Зазор CLU22 (КОР400.AIO.2.32/*.CLU22): первый рейка, на которой стоит
  // такой модуль,occupies один rail-slot как пустая рейка-зазор (rCap = 0).
  // Следовательно, 1 CLU22-рейка → 3 рабочие из 4, 2 → 2 из 4.
  const CLEARANCE_TAG = 'CLU22';
  const SWITCH_RESERVE_ALL_RAILS = true;
  const SWITCH_RESERVE_BACK_RAILS = false;
  const SWITCH_RAILS = 1;
  const RELAY_CH_DEFAULT = 8;
  const BAR_CH_DEFAULT = 1;
  const ANALOG_CH_DEFAULT = 8;
  const DIR_AI = 1;
  const DIR_AI_AO = 3;
  const RELAYS_PER_DIO64 = 8;
  const RELAYS_PER_DIO32 = 4;
  // Строки 220 мм: реле на этих строках имеют длину 220 мм (D34/D36).
  const ROWS_RELAY_220 = '34,36';
  // Строка AI/AO-барьера (DIR_AI_AO); остальные аналоговые барьеры — DIR_AI.
  const ROWS_BAR_AI_AO = '52';
  // Категории Service (колонка D) для аналоговых модулей.
  const SVC_CAT_AI = 'module AI';
  const SVC_CAT_AO = 'module AO';
  const DI_PER_CTRL = 4;
  const DO_PER_CTRL = 4;
  const PLAN_NODE_LIMIT = 300000;
  const PLAN_SEARCH_BLOCK_LIMIT = 120;
  // Защита от повреждённого BOM: результат раскладки также является выводом
  // для пользователя, поэтому бесконечно большой вход нельзя развернуть в
  // циклы. Запас значительно выше реального job (1 539 позиций / 25 шкафов).
  const PLAN_ITEM_LIMIT = 10000;
  const PLAN_CABINET_LIMIT = 1000;

  const TYP_NONE = 0,
    TYP_DI = 1,
    TYP_DO = 2,
    TYP_DIO32 = 32,
    TYP_DIO64 = 64;
  const FAM_TC = 1,
    FAM_AI = 2,
    FAM_DIO = 3;

  const DEF_ROWS = [27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 37, 47, 49, 50, 51, 52, 53, 54, 55];
  const DEF_LENS_FALLBACK = [35, 164, 164, 157, 157, 157, 157, 110, 110, 100, 100, 23, 13, 23, 23, 13, 13, 13, 23];
  const FAM_TC_MOD = [28, 29],
    FAM_TC_BAR = [49, 50];
  const FAM_AI_MOD = [30, 31, 32],
    FAM_AI_BAR = [51, 52];
  const FAM_DIO_REL = [34, 35, 36, 37],
    FAM_DIO_BAR = [53, 54, 55];
  const ROWS_KDI = [34, 35],
    ROWS_KDO = [36, 37],
    ROWS_DIO = [33],
    ROWS_MUX = [47];

  // Ширины из Service!H и каналы из Service!F реального finished job
  // (анонимизированный артикульный справочник; ключ — short name из 1!C).
  // Встроенный запас — для расчёта без загруженного файла проекта; при
  // наличии раздела catalog (раздел общего файла проекта) берётся оттуда.
  // Значения сверены с листом «Service» Macro-книг (Example.xlsm и КП-1…10
  // IO-Distribution): AIO.2.32 — 170 мм, AIO.2.16/2.08 — 165, DIO.32 — 165,
  // KDO.8R — 120. DEF_LENS_FALLBACK ниже — это «запас» макроса на случай,
  // когда ширины в Service нет (164/110/100), а не реальные ширины.
  const SERVICE_WIDTH = {
    'PS.4/24': 45,
    'AIO.2.32/0.CLU22': 170,
    'AIO.2.32/2.CLU22': 170,
    'AIO.2.16/0.CLU2': 165,
    'AIO.2.16/2.CLU2': 165,
    'AIO.2.08/0.CLU2': 165,
    'AIO.2.08/2.CLU2': 165,
    'AIO.3.12/0.CLU2': 174,
    'AIO.3.12/6.CLU2': 174,
    'AIO.3.00/6.CLU2': 174,
    'AIO.1.16/0.CLU2': 165,
    'AIO.1.16/2.CLU2': 165,
    'AIO.1.08/0.CLU2': 165,
    'AIO.1.08/2.CLU2': 165,
    'AIO.1.00/2.CLU2': 165,
    'DIO.64.CLD': 165,
    'DIO.32.CLD': 165,
    'KDI.8AC220': 120,
    'KDI.8DC220': 120,
    'KDI.8AC24': 120,
    'KDI.8DC24': 120,
    'KDO.8R': 120,
    'KDO.8SR': 110,
    'TREI S240HC-0': 112,
    'KR-HART-MUX8.M3': 23,
    'MOXA NPORT 5232I': 67,
    'КА5003Ex-02': 18,
    'КА5013Ех-10': 13,
    'КА5241Ex-01': 13,
    'ЛПА-350-110': 13,
    'ЛПА-350-220': 13,
    'БИ-004-Б': 23,
    'ЛПА-151-111': 23,
    'ЛПА-151-211': 23,
    'ЛПА-310-100': 13,
    'ЛПА-310-200': 13,
    'ЛПА-340-100': 13,
    'ЛПА-340-200': 13,
    'ЛПА-142-101': 23,
    'ЛПА-142-201': 23,
    'ЛПА-140-101': 23,
    'ЛПА-140-201': 23,
    'ЛПА-141-201': 13,
    'ЛПА-141-301': 23,
    'ЛПА-141-401': 23,
  };
  const SERVICE_CHANNELS = {
    'KDI.8AC220': 8,
    'KDI.8DC220': 8,
    'KDI.8AC24': 8,
    'KDI.8DC24': 8,
    'KDO.8R': 8,
    'KDO.8SR': 8,
  };

  // Коды ошибок конфигуратора (таблица «Ошибки» бывшего Excel-конфигуратора):
  // номер в окне — «код N». Тексты — короткие пояснения для интерфейса.
  const IO_ERRORS = {
    10: 'B18 — ошибка ячейки или значение ≤0 (длина рейки)',
    12: 'D18 должно быть 3, 4, 6 или 8 (реек в шкафу)',
    15: 'модуль шире полезной длины рейки',
    28: 'реле не назначены ни P410, ни DIO',
    30: 'барьер не подключается к реле в шкафу',
    31: 'реле, закреплённое за DIO, нельзя разместить отдельно',
    42: 'связка не влезает целиком даже в пустой шкаф',
    46: 'достигнут предел поиска укладки',
    47: 'группа не влезает целиком даже в пустой шкаф',
    60: 'остались неразмещённые модули',
    61: 'модуль размещён на несуществующей рейке',
    62: 'аналоговый модуль и владелец в разных шкафах',
    63: 'не размещённая связка',
    64: 'модуль связки размещён в другом шкафу',
    65: 'DIO и его реле в разных шкафах',
    66: 'реле и DIO одновременно в P410',
    67: 'реле не в том шкафу P410',
    68: 'в шкафу нет P410',
    69: 'не удалось разместить модуль на рейке',
    70: 'некорректный индекс модуля',
    71: 'модуль уже размещён',
    72: 'некорректная рейка для модуля',
    73: 'недостаточно места на рейке',
    75: 'некорректный DIO-барьер в строке',
    76: 'реле не в шкафу с P410 и без DIO',
    77: 'внутренняя проверка: переполнение рейки',
    78: 'внутренняя проверка: расхождение суммы ширин',
    79: 'внутренняя проверка: число CLU22-рейк и рейк-зазоров не совпадает',
    85: 'Hart-мультиплексору не с чем группироваться: нет модулей AIO.1/AIO.3',
  };

  function ioError(code, message) {
    const e = new Error(message);
    e.code = code;
    return e;
  }

  // Раздел catalog общего файла проекта → карта коротких имён:
  // { width, channels, capAI, capAO } по первой годной строке Service
  // (как VBA: первый ненулевой width и channels независимо друг от друга;
  // capAI/capAO — из строк категории «module AI»/«module AO» Service).
  function catalogMap(catalogSection) {
    // Прототип -null: артикул из чужого файла может называться «__proto__»,
    // «constructor» или «toString» и не должен попадать в разметку или менять
    // прототип словаря.
    const out = Object.create(null);
    if (!catalogSection || !Array.isArray(catalogSection.articles)) return out;
    for (const a of catalogSection.articles) {
      if (!a || typeof a.article !== 'string') continue;
      const short = cleanName(a.article, 0);
      if (!short) continue;
      const prev = out[short];
      const svc = Array.isArray(a.service) ? a.service : [];
      let width = prev ? prev.width : null;
      let channels = prev ? prev.channels : null;
      let capAI = prev ? prev.capAI : null;
      let capAO = prev ? prev.capAO : null;
      for (const s of svc) {
        if (!s || typeof s !== 'object') continue;
        if (width == null && typeof s.width === 'number' && Number.isFinite(s.width) && s.width > 0) width = s.width;
        if (channels == null && typeof s.channels === 'number' && Number.isFinite(s.channels) && s.channels > 0) channels = s.channels;
        const cat = String(s.category || '').trim();
        if (capAI == null && cat === SVC_CAT_AI && typeof s.channels === 'number' && Number.isFinite(s.channels) && s.channels > 0)
          capAI = s.channels;
        if (capAO == null && cat === SVC_CAT_AO && typeof s.channels === 'number' && Number.isFinite(s.channels) && s.channels > 0)
          capAO = s.channels;
        if (width != null && channels != null && capAI != null && capAO != null) break;
      }
      const entry = { width, channels };
      if (capAI != null) entry.capAI = capAI;
      if (capAO != null) entry.capAO = capAO;
      out[short] = entry;
    }
    return out;
  }

  const inList = (r, list) => list.includes(r);
  // Все словари, ключи которых могут прийти из файла проекта, читаются только
  // как собственные свойства: «constructor»/«toString» не должны стать функциями.
  const own = (obj, key) => (Object.prototype.hasOwnProperty.call(obj, key) ? obj[key] : undefined);
  function readQuantity(value, label) {
    if (value == null || value === '') return 0;
    const n = Number(value);
    if (!Number.isFinite(n) || n < 0 || !Number.isInteger(n)) {
      throw new Error(`placement: ${label} должно быть целым неотрицательным числом`);
    }
    return n;
  }
  const paramNumber = (value, fallback) => (value == null || value === '' ? fallback : Number(value));
  const cleanName = (s, row) => {
    const p = String(s || '').indexOf('АРКС400.');
    const res = (p >= 0 ? String(s).slice(p + 'АРКС400.'.length) : String(s || '')).trim();
    return res || `Mod${row}`;
  };
  const familyOf = (r) =>
    inList(r, FAM_TC_MOD) || inList(r, FAM_TC_BAR)
      ? FAM_TC
      : inList(r, FAM_AI_MOD) || inList(r, FAM_AI_BAR)
        ? FAM_AI
        : inList(r, FAM_DIO_REL) || inList(r, FAM_DIO_BAR)
          ? FAM_DIO
          : 0;
  const isBarrier = (r) => inList(r, FAM_TC_BAR) || inList(r, FAM_AI_BAR) || inList(r, FAM_DIO_BAR);

  // ЧетырехполюснаяBarrierDir: направление барьера. Строка 52 (AI/AO) —
  // DIR_AI_AO, остальные аналоговые барьеры (49-51) — DIR_AI.
  const barrierDir = (r) => (inList(r, ROWS_BAR_AI_AO) ? DIR_AI_AO : DIR_AI);

  // Нормализация имени для распознавания типа DIO-барьера (как VBA
  // NormalizeName): uppercase, делители заменяются на пробел, окаймлён пробелами.
  const normalizeName = (s) => {
    let out = String(s || '').toUpperCase();
    for (const d of ['-', '.', '_', '/', '\\', '(', ')', ',', ':', ';', '+']) {
      out = out.split(d).join(' ');
    }
    while (out.includes('  ')) out = out.split('  ').join(' ');
    return ` ${out.trim()} `;
  };

  // typeOfBarrierDIO: тип DIO-барьера (строки 53-55). Строки 54/55 — всегда DI.
  // Строка 53 — по имени: KDI/DI/NAMUR/EXI/FREQ → DI; KDO/DO/AA10 → DO; иначе
  // TYP_NONE (общий барьер ЛПА-340-100).
  const typeOfBarrierDIO = (r, nm) => {
    if (r !== 53) return TYP_DI;
    const s = normalizeName(nm);
    const hasDI = s.includes(' KDI ') || s.includes(' DI ') || s.includes(' NAMUR') || s.includes(' EXI') || s.includes(' FREQ');
    const hasDO = s.includes(' KDO ') || s.includes(' DO ') || s.includes(' AA10');
    if (hasDI && !hasDO) return TYP_DI;
    if (hasDO && !hasDI) return TYP_DO;
    return TYP_NONE;
  };

  // Является220мм: барьер — имя содержит «220»; реле — строка в ROWS_RELAY_220.
  const isBarrier220 = (m) => (m.isBar ? String(m.name).toUpperCase().includes('220') : inList(m.row, ROWS_RELAY_220));

  const typeOf = (r, nm) => {
    if (inList(r, ROWS_KDI)) return TYP_DI;
    if (inList(r, ROWS_KDO)) return TYP_DO;
    if (inList(r, ROWS_DIO)) return String(nm).includes('32') ? TYP_DIO32 : TYP_DIO64;
    return TYP_NONE;
  };
  const bundleType = (eng, b) => {
    const m = eng.mods[b.head - 1];
    return typeOf(m.row, m.name);
  };

  function buildModules(io, bom, cat) {
    if (!io || typeof io !== 'object') throw new Error('placement: ioEntry должен быть объектом');
    if (!bom || typeof bom !== 'object') throw new Error('placement: bomEntry должен быть объектом');
    const params = io.params || {};
    const mods = []; // 0-based; mIdx = i + 1
    const usedBarrierByArticle = Object.create(null);
    DEF_ROWS.forEach((row, t) => {
      const full = params[`C${row}`];
      if (typeof full !== 'string') return;
      let qty = readQuantity(own(bom, full), `количество строки ${row}`);
      if (!qty) return;
      // Две барьерные строки (например, 53 DI/DO 24 Exi и 54 NAMUR) могут
      // использовать один артикул (ЛПА-340-100): суммарный BOM не должен
      // задваиваться; при наличии явного params[`D${row}`] берётся доля строки.
      if (isBarrier(row)) {
        const already = usedBarrierByArticle[full] || 0;
        const remaining = Math.max(0, qty - already);
        if (own(params, `D${row}`) !== undefined && own(params, `D${row}`) !== null && own(params, `D${row}`) !== '') {
          const explicit = readQuantity(own(params, `D${row}`), `количество D${row}`);
          qty = Math.min(explicit, remaining);
        } else {
          qty = remaining;
        }
        usedBarrierByArticle[full] = already + qty;
        if (!qty) return;
      }
      if (qty > PLAN_ITEM_LIMIT - mods.length) {
        throw new Error(`placement: превышен предел ${PLAN_ITEM_LIMIT} позиций раскладки`);
      }
      const name = cleanName(full, row);
      const via = cat && own(cat, name);
      const len = (via && via.width) || own(SERVICE_WIDTH, name) || DEF_LENS_FALLBACK[t];
      const typ = typeOf(row, name);
      const isBarRow = isBarrier(row);
      // Каналы: для DI/DO — из Service (fallback RELAY_CH_DEFAULT); для
      // барьеров (аналоговые 49-52 и DIO 53-55) — из Service (fallback
      // BAR_CH_DEFAULT); для TC/AI-модулей — 0 (как в VBA).
      let ch = 0;
      if (typ === TYP_DI || typ === TYP_DO) {
        ch = (via && via.channels) || own(SERVICE_CHANNELS, name) || RELAY_CH_DEFAULT;
      } else if (isBarRow) {
        ch = (via && via.channels) || own(SERVICE_CHANNELS, name) || BAR_CH_DEFAULT;
      }
      // Аналоговые кол-ва каналов (capAI/capAO) и направление барьера
      // (anDir) / тип DIO-барьера (barType) — как в VBA (ReadServiceCaps,
      // ЧетырехполюснаяBarrierDir, typeOfBarrierDIO).
      const fam = familyOf(row);
      let capAI = 0;
      let capAO = 0;
      let anDir = 0;
      let barType = TYP_NONE;
      if (fam === FAM_TC || fam === FAM_AI) {
        if (isBarRow) {
          anDir = barrierDir(row);
        } else {
          capAI = via && via.capAI != null ? via.capAI : ANALOG_CH_DEFAULT;
          capAO = via && via.capAO != null ? via.capAO : 0;
        }
      } else if (isBarRow) {
        // DIO-барьеры (строки 53-55): тип определяется из имени.
        barType = typeOfBarrierDIO(row, name);
      }
      if (!Number.isFinite(len) || len <= 0) {
        throw new Error(`placement: некорректная ширина модуля ${name}`);
      }
      if (!Number.isFinite(ch) || ch < 0) {
        throw new Error(`placement: некорректное число каналов модуля ${name}`);
      }
      for (let k = 0; k < qty; k++) {
        mods.push({
          idx: mods.length + 1,
          name,
          row,
          len,
          ch,
          grpType: typ,
          fam,
          isBar: isBarRow,
          isMux: inList(row, ROWS_MUX),
          capAI,
          capAO,
          anDir,
          barType,
          mSep: false,
          mBundle: 0,
          mAnalogOwner: 0,
          mPlaced: false,
          mRail: 0,
          mPos: 0,
        });
      }
    });
    return mods;
  }

  // ТребуетЗазора: модуль требует зазора CLU22, если его имя содержит
  // CLEARANCE_TAG (case-insensitive, как vbTextCompare в VBA).
  const requiresClearance = (eng, idx) => {
    if (idx < 1 || idx > eng.mods.length) return false;
    return (
      String(eng.mods[idx - 1].name)
        .toLowerCase()
        .indexOf(CLEARANCE_TAG.toLowerCase()) > 0
    );
  };

  // НайтиРейкуЗазора: рейка-зазор для рейки ri в её шкафу. Кандидат должен
  // быть пустым, не занятым планом, не зональным (rCtrl/rSwitch), не CLU22-рейкой
  // (rClu) и ещё не назначенным (taken). Предпочтение: сосед сверху (pref 1),
  // сосед снизу (pref 2), остальные рейки той же стороны (pref 3), затем
  // противоположной (pref 4); при равном предпочтении — меньший индекс. 0 — нет.
  function findClearanceRail(eng, ri, inPlan, taken) {
    const cab = eng.rCab[ri];
    const side = eng.rSide[ri];
    const sidx = eng.rSideIdx[ri];
    let best = 0;
    let bestPref = 5;
    for (let t = 1; t <= eng.railCount; t++) {
      if (eng.rCab[t] !== cab || t === ri) continue;
      if (eng.rUsed[t] > EPS || eng.rClear[t] || eng.rClu[t] || eng.rCtrl[t] || eng.rSwitch[t] || inPlan[t] || taken[t]) continue;
      let pref;
      if (eng.rSide[t] !== side) {
        pref = 4;
      } else if (eng.rSideIdx[t] === sidx - 1) {
        pref = 1;
      } else if (eng.rSideIdx[t] === sidx + 1) {
        pref = 2;
      } else {
        pref = 3;
      }
      if (pref < bestPref) {
        best = t;
        bestPref = pref;
      }
    }
    return best;
  }

  // ПланДопустимСЗазором: на каждую «свежую» CLU22-рейку плана — своя рейка-зазор.
  // Обход блоков по возрастанию, как в commit_plan, — план проверяется тем же
  // порядком, что и фиксируется.
  function planOkWithClearance(eng, blkHasClr, plan, nBlk) {
    if (!blkHasClr || !blkHasClr.some(Boolean)) return true;
    const n = eng.railCount;
    const inPlan = new Array(n + 1).fill(false);
    const taken = new Array(n + 1).fill(false);
    const willClr = new Array(n + 1).fill(false);
    for (let blk = 1; blk <= nBlk; blk++) {
      const ri = plan[blk];
      if (ri >= 1 && ri <= n) inPlan[ri] = true;
    }
    for (let blk = 1; blk <= nBlk; blk++) {
      if (!blkHasClr[blk]) continue;
      const ri = plan[blk];
      if (!(ri >= 1 && ri <= n)) continue;
      if (!eng.rClu[ri] && !willClr[ri]) {
        const t = findClearanceRail(eng, ri, inPlan, taken);
        if (t === 0) return false;
        taken[t] = true;
        willClr[ri] = true;
      }
    }
    return true;
  }

  function planSearch(level, nBlk, order, blkLen, railIds, freeCap, plan, state, hit, hasClr, blkHasClr, eng) {
    if (hit.value) return false;
    if (++state.nodes > PLAN_NODE_LIMIT) {
      hit.value = true;
      return false;
    }
    if (level > nBlk) {
      if (hasClr) return planOkWithClearance(eng, blkHasClr, plan, nBlk);
      return true;
    }
    const blk = order[level - 1];
    let start = 0;
    // При наличии CLU22-зазора отсечение одинаковых блоков и дедупликация
    // рейк с равным остатком выключены: равные остатки не означают равной
    // пригодности под зазор.
    if (level > 1 && !hasClr) {
      const prev = order[level - 2];
      if (Math.abs(blkLen[blk] - blkLen[prev]) <= EPS) {
        const at = railIds.indexOf(plan[prev]);
        if (at >= 0) start = at;
      }
    }
    const seenFree = [];
    for (let i = start; i < railIds.length; i++) {
      if (freeCap[i] + EPS < blkLen[blk]) continue;
      if (!hasClr && seenFree.some((f) => Math.abs(freeCap[i] - f) <= EPS)) continue;
      if (!hasClr) seenFree.push(freeCap[i]);
      freeCap[i] -= blkLen[blk];
      plan[blk] = railIds[i];
      if (planSearch(level + 1, nBlk, order, blkLen, railIds, freeCap, plan, state, hit, hasClr, blkHasClr, eng)) return true;
      plan[blk] = 0;
      freeCap[i] += blkLen[blk];
      if (hit.value) return false;
    }
    return false;
  }

  function tryPlanBlocks(eng, cabId, kind, items, blocks, n, nBlk, state) {
    const hit = { value: false };
    const plan = new Array(nBlk + 1).fill(0);
    if (n <= 0 || nBlk <= 0 || eng.railCount <= 0) return { ok: false, plan, hit: false };
    const blkLen = new Array(nBlk + 1).fill(0);
    const blkHasClr = new Array(nBlk + 1).fill(false);
    let hasClr = false;
    let totalLen = 0;
    for (let j = 1; j <= n; j++) {
      blkLen[blocks[j]] += eng.mods[items[j] - 1].len;
      totalLen += eng.mods[items[j] - 1].len;
      if (requiresClearance(eng, items[j])) {
        blkHasClr[blocks[j]] = true;
        hasClr = true;
      }
    }
    const railIds = [],
      freeCap = [];
    let totalFree = 0,
      maxFree = 0;
    for (let i = 1; i <= eng.railCount; i++) {
      if (eng.rCab[i] === cabId && eng.rKind[i] === kind) {
        let fc = eng.rCap[i] - eng.rUsed[i];
        if (fc < 0) fc = 0;
        railIds.push(i);
        freeCap.push(fc);
        totalFree += fc;
        if (fc > maxFree) maxFree = fc;
      }
    }
    if (railIds.length === 0 || totalLen > totalFree + EPS) return { ok: false, plan, hit: false };

    // Приоритет: вся группа на одной рейке, наименьший остаток.
    let best = -1,
      bestWaste = 1e30;
    for (let i = 0; i < railIds.length; i++) {
      const waste = freeCap[i] - totalLen;
      if (waste >= -EPS && waste < bestWaste) {
        best = i;
        bestWaste = waste;
      }
    }
    if (best >= 0) {
      for (let blk = 1; blk <= nBlk; blk++) plan[blk] = railIds[best];
      // План без находящейся рейки-зазора не годится — продолжаем.
      if (planOkWithClearance(eng, blkHasClr, plan, nBlk)) return { ok: true, plan, hit: false };
    }
    if (blkLen.slice(1).some((bl) => bl > maxFree + EPS)) return { ok: false, plan, hit: false };

    // Best-fit decreasing (устойчивая сортировка по убыванию длины блока).
    const order = Array.from({ length: nBlk }, (_, i) => i + 1).sort((a, b) => blkLen[b] - blkLen[a]);
    const greedyFree = freeCap.slice();
    let greedyOK = true;
    for (const blk of order) {
      let gBest = -1,
        gWaste = 1e30;
      for (let i = 0; i < railIds.length; i++) {
        const waste = greedyFree[i] - blkLen[blk];
        if (waste >= -EPS && waste < gWaste) {
          gBest = i;
          gWaste = waste;
        }
      }
      if (gBest < 0) {
        greedyOK = false;
        break;
      }
      plan[blk] = railIds[gBest];
      greedyFree[gBest] -= blkLen[blk];
    }
    // Как и вся группа на одной рейке: без зазора план не годится.
    if (greedyOK && planOkWithClearance(eng, blkHasClr, plan, nBlk)) return { ok: true, plan, hit: false };

    if (nBlk > PLAN_SEARCH_BLOCK_LIMIT) return { ok: false, plan, hit: true };
    // Рекурсивный перебор как SearchBlocks.
    const ok = planSearch(1, nBlk, order, blkLen, railIds, freeCap.slice(), plan, state, hit, hasClr, blkHasClr, eng);
    return { ok, plan, hit: hit.value };
  }

  function placeModule(eng, idx, ri) {
    const m = eng.mods[idx - 1];
    if (m.mPlaced) throw ioError(78, `Повторное размещение элемента ${m.name}`);
    if (ri < 1 || ri > eng.railCount) throw ioError(77, `Нет рейки для ${m.name}`);
    if (eng.rUsed[ri] + m.len > eng.rCap[ri] + EPS) {
      throw ioError(77, `Переполнение рейки шкафа ${eng.rCab[ri]} элементом ${m.name}`);
    }
    m.mRail = ri;
    m.mPos = eng.rUsed[ri];
    eng.rUsed[ri] += m.len;
    m.mPlaced = true;
  }

  function commitPlan(eng, items, blocks, n, plan) {
    for (let j = 1; j <= n; j++) {
      const ri = plan[blocks[j]];
      if (!(ri >= 1 && ri <= eng.railCount)) throw ioError(78, 'Планировщик вернул неверный номер рейки');
      placeModule(eng, items[j], ri);
    }
    // Разметка CLU22: для каждой CLU22-рейки плана — собственная рейка-зазор
    // (rClear, cap обнуляется), как в CommitPlan Module1.bas.
    let nBlk = 0;
    for (let j = 1; j <= n; j++) if (blocks[j] > nBlk) nBlk = blocks[j];
    if (nBlk === 0) return;
    const blkHasClr = new Array(nBlk + 1).fill(false);
    const inPlan = new Array(eng.railCount + 1).fill(false);
    const taken = new Array(eng.railCount + 1).fill(false);
    for (let j = 1; j <= n; j++) if (requiresClearance(eng, items[j])) blkHasClr[blocks[j]] = true;
    for (let blk = 1; blk <= nBlk; blk++) {
      const ri = plan[blk];
      if (ri >= 1 && ri <= eng.railCount) inPlan[ri] = true;
    }
    for (let blk = 1; blk <= nBlk; blk++) {
      if (!blkHasClr[blk]) continue;
      const ri = plan[blk];
      if (!(ri >= 1 && ri <= eng.railCount)) continue;
      if (eng.rClu[ri]) continue; // зазор уже оплачен — рейку можно использовать повторно.
      eng.rClu[ri] = true;
      const t = findClearanceRail(eng, ri, inPlan, taken);
      // В VBA t = 0 молча пропускается, расхождение ловит инвариант 79.
      if (t > 0) {
        taken[t] = true;
        eng.rClear[t] = true;
        eng.rCap[t] = 0;
      }
    }
  }

  // tryPlacePartialSplit: разбиение многоблочной группы на частичные планы
  // (VBA TryPlaceGroupPartialSplit). В JS-порте все группы всегда одноблочные
  // (nBlk = 1, см. placeGroupInExistingOrNewCab / placeBundleInCab /
  // placeClearanceChain), поэтому этот путь не выполнится — guard возвращает
  // { ok: false, hit: false }. Значение сохранено для полноты порта.
  function tryPlacePartialSplit(eng, cabId, kind, items, blocks, n, nBlk, state) {
    if (nBlk < 2) return { ok: false, hit: false };
    return { ok: false, hit: false };
  }

  function tryPlaceGroupInCab(eng, cabId, kind, items0, blocks0, n, nBlk, state) {
    // Внутренний планировщик использует 1-базовые массивы, как Module1.bas.
    const items = [null, ...items0];
    const blocks = [null, ...blocks0];
    const r = tryPlanBlocks(eng, cabId, kind, items, blocks, n, nBlk, state);
    if (r.ok) {
      commitPlan(eng, items, blocks, n, r.plan);
      return { ok: true, hit: r.hit };
    }
    let hit = r.hit;
    if (nBlk < n) {
      const split = tryPlacePartialSplit(eng, cabId, kind, items, blocks, n, nBlk, state);
      if (split.ok) return { ok: true, hit: split.hit };
      if (split.hit) hit = true;
      const single = [null, ...Array.from({ length: n }, (_, i) => i + 1)];
      const r2 = tryPlanBlocks(eng, cabId, kind, items, single, n, n, state);
      if (r2.ok) {
        commitPlan(eng, items, single, n, r2.plan);
        return { ok: true, hit: r2.hit };
      }
      if (r2.hit) hit = true;
    }
    return { ok: false, hit };
  }

  function collectBundle(eng, bid) {
    const items = [eng.bundles[bid].head];
    for (let i = 1; i <= eng.mods.length; i++) if (i !== items[0] && eng.mods[i - 1].mBundle === bid) items.push(i);
    if (items.length > 2) {
      // СортироватьЧастьПоДлине: убывание ширины, начиная со 2-го элемента.
      const head = items[0];
      const tail = items.slice(1).sort((a, b) => eng.mods[b - 1].len - eng.mods[a - 1].len);
      return [head, ...tail];
    }
    return items;
  }

  function placeBundleOnFreeRail(eng, bid, cabId) {
    const b = eng.bundles[bid];
    if (b.placed || b.dioOwner !== 0) return false;
    const items = collectBundle(eng, bid);
    const totalLen = items.reduce((a, i) => a + eng.mods[i - 1].len, 0);
    let bestRail = 0,
      bestFree = -1;
    for (let i = 1; i <= eng.railCount; i++) {
      if (eng.rCab[i] !== cabId || eng.rKind[i] !== b.kind) continue;
      const curFree = Math.max(0, eng.rCap[i] - eng.rUsed[i]);
      if (curFree + EPS >= totalLen && curFree > bestFree) {
        bestRail = i;
        bestFree = curFree;
      }
    }
    if (!bestRail) return false;
    for (const item of items) placeModule(eng, item, bestRail);
    b.placed = true;
    b.cab = cabId;
    return true;
  }

  function placeBundleInCab(eng, bid, cabId, state) {
    const b = eng.bundles[bid];
    if (b.placed) return b.cab === cabId;
    if (b.dioOwner !== 0) throw ioError(31, 'Реле, закреплённое за DIO, нельзя разместить отдельно');
    const items = collectBundle(eng, bid);
    const blocks = items.map(() => 1);
    const res = tryPlaceGroupInCab(eng, cabId, b.kind, items, blocks, items.length, 1, state);
    if (res.ok) {
      b.placed = true;
      b.cab = cabId;
      return true;
    }
    return false;
  }

  function addCabinet(eng, kind) {
    if (eng.cabCount >= PLAN_CABINET_LIMIT) {
      throw new Error(`placement: превышен предел ${PLAN_CABINET_LIMIT} шкафов`);
    }
    eng.cabCount++;
    const firstRail = eng.railCount + 1;
    const frontN = eng.gTwoSided ? Math.floor(eng.gRailsTotal / 2) : eng.gRailsTotal;
    const backN = eng.gTwoSided ? Math.floor(eng.gRailsTotal / 2) : 0;
    const push = (side, kk) => {
      eng.railCount++;
      eng.rCab[eng.railCount] = eng.cabCount;
      eng.rKind[eng.railCount] = kind;
      eng.rSide[eng.railCount] = side;
      eng.rSideIdx[eng.railCount] = kk;
      eng.rPhys[eng.railCount] = eng.gRailLen;
      eng.rCap[eng.railCount] = eng.gRailLen * (1 - eng.gFreeFrac);
      eng.rUsed[eng.railCount] = 0;
      eng.rCtrl[eng.railCount] = false;
      eng.rSwitch[eng.railCount] = false;
      eng.rClear[eng.railCount] = false;
      eng.rClu[eng.railCount] = false;
    };
    for (let kk = 1; kk <= frontN; kk++) push('F', kk);
    for (let kk = 1; kk <= backN; kk++) push('B', kk);
    if (kind === 'M' && eng.gCtrlRemain > 0) {
      const nThis = Math.min(eng.gCtrlPerBlock, eng.gCtrlRemain);
      let placedC = 0;
      let doneSw = 0;
      for (let i = firstRail; i <= eng.railCount; i++) {
        if (eng.rSide[i] === 'F') {
          if (placedC < nThis) {
            eng.rCtrl[i] = true;
            eng.rCap[i] = Math.max(0, eng.rCap[i] - CTRL_ZONE_MM);
            placedC++;
          } else if (SWITCH_RESERVE_ALL_RAILS || doneSw < SWITCH_RAILS) {
            eng.rSwitch[i] = true;
            eng.rCap[i] = Math.max(0, eng.rCap[i] - CTRL_ZONE_MM);
            doneSw++;
          }
        } else if (eng.rSide[i] === 'B' && SWITCH_RESERVE_BACK_RAILS) {
          eng.rSwitch[i] = true;
          eng.rCap[i] = Math.max(0, eng.rCap[i] - CTRL_ZONE_MM);
        }
      }
      eng.cabCtrl[eng.cabCount] = nThis;
      eng.gCtrlRemain -= nThis;
    } else {
      eng.cabCtrl[eng.cabCount] = 0;
    }
  }

  function findRail(eng, kind, length, idx) {
    // НайтиРейку: при CLU22-модуле рейка уже с зазором (rClu) используется без
    // нового зазора; иначе требуется наличие свободной рейки-зазора.
    for (let i = 1; i <= eng.railCount; i++) {
      if (eng.rKind[i] !== kind || eng.rUsed[i] + length > eng.rCap[i] + EPS) continue;
      if (!requiresClearance(eng, idx) || eng.rClu[i]) return i;
      const inPlan = new Array(eng.railCount + 1).fill(false);
      const taken = new Array(eng.railCount + 1).fill(false);
      if (findClearanceRail(eng, i, inPlan, taken) !== 0) return i;
    }
    return 0;
  }

  // DistributeAnalogChannels (этап 2.2): распределение аналоговых барьеров
  // (строки 49-52) по модулям TC/AI по количеству каналов. Назначает
  // mAnalogOwner у барьеров — они размещаются вместе с модулем-владельцем.
  // Только предупреждения (gWarn) при переполнении; размещение не влияет.
  function distributeAnalogChannels(eng, fam, dirType) {
    const mods = eng.mods;
    const n = mods.length;
    if (n <= 0) return;

    const isBar220Dir = (m) => m.isBar && !m.mPlaced && !m.mSep && m.fam === fam && m.anDir === dirType && m.mAnalogOwner === 0;

    // 1. Барьеры: собираем по fam + dirType, суммируем need.
    const bars = [];
    let totalNeed = 0;
    for (let i = 0; i < n; i++) {
      if (isBar220Dir(mods[i])) {
        bars.push(i);
        totalNeed += mods[i].ch;
      }
    }
    if (bars.length === 0) return;

    // 2. Модули: неразмещённые, не барьеры, не мультиплексоры с curCap > 0.
    const modIdx = [];
    const capA = [];
    let totalCap = 0;
    for (let i = 0; i < n; i++) {
      const m = mods[i];
      if (m.mPlaced || m.mSep || m.isBar || m.isMux) continue;
      let curCap = 0;
      if (dirType === DIR_AI_AO) {
        if (m.fam === FAM_AI) curCap = m.capAI + m.capAO;
        else if (m.fam === FAM_TC) curCap = m.capAO;
      } else if (m.fam === fam) {
        curCap = m.capAI;
      }
      if (curCap > 0) {
        modIdx.push(i);
        capA.push(curCap);
        totalCap += curCap;
      }
    }
    if (modIdx.length === 0) {
      eng.warnings.push(`Аналоговые каналы: нет модулей для ${bars.length} барьер(а/ов). Барьеры не назначены.`);
      return;
    }

    // 3. Подсчёт старых каналов (Pass 2: row 51, RTD>AI) у каждого модуля.
    const usedA = new Array(modIdx.length).fill(0);
    const cntA = new Array(modIdx.length).fill(0);
    for (let k = 0; k < modIdx.length; k++) {
      let oldAI = 0;
      let oldCnt = 0;
      for (let i = 0; i < n; i++) {
        if (mods[i].mAnalogOwner !== modIdx[k] + 1) continue;
        let countOld;
        if (dirType === DIR_AI_AO) {
          countOld = m_isBar(mods[i]) && mods[i].fam === FAM_AI && mods[i].anDir === DIR_AI;
        } else {
          countOld = mods[i].fam === fam && mods[i].anDir === dirType;
        }
        if (countOld) {
          oldAI += mods[i].ch;
          oldCnt++;
        }
      }
      if (dirType === DIR_AI_AO && oldAI > mods[modIdx[k]].capAI) oldAI = mods[modIdx[k]].capAI;
      usedA[k] = oldAI;
      cntA[k] = oldCnt;
      totalNeed += oldAI;
    }

    // 4. Сортировка барьеров по возрастанию ch (insertion sort, как VBA).
    for (let i = 1; i < bars.length; i++) {
      const tmp = bars[i];
      let j = i - 1;
      while (j >= 0 && mods[bars[j]].ch < mods[tmp].ch) {
        bars[j + 1] = bars[j];
        j--;
      }
      bars[j + 1] = tmp;
    }

    // 5. Назначение: минимизировать (usedA + ch) / capA; ничья — меньший cntA,
    //    затем больший capA. Если ни один не вмещает — минимум score (overflow).
    for (const bar0 of bars) {
      const ch = mods[bar0].ch;
      let best = -1;
      let bestScore = Infinity;
      for (let k = 0; k < modIdx.length; k++) {
        if (capA[k] - usedA[k] >= ch) {
          const score = (usedA[k] + ch) / capA[k];
          let better = false;
          if (best < 0) better = true;
          else if (score < bestScore - EPS) better = true;
          else if (Math.abs(score - bestScore) <= EPS) {
            if (cntA[k] < cntA[best]) better = true;
            else if (cntA[k] === cntA[best] && capA[k] > capA[best]) better = true;
          }
          if (better) {
            best = k;
            bestScore = score;
          }
        }
      }
      if (best < 0) {
        // Ничья не вмещается — минимум score (переполнение, как в VBA).
        bestScore = Infinity;
        for (let k = 0; k < modIdx.length; k++) {
          const score = (usedA[k] + ch) / capA[k];
          if (score < bestScore) {
            best = k;
            bestScore = score;
          }
        }
      }
      mods[bar0].mAnalogOwner = modIdx[best] + 1;
      usedA[best] += ch;
      cntA[best]++;
    }

    // 6. Перелив: предупреждение.
    let overflow = 0;
    for (let k = 0; k < modIdx.length; k++) {
      if (usedA[k] > capA[k]) overflow += usedA[k] - capA[k];
    }
    if (overflow > 0) {
      eng.warnings.push(`Аналоговые каналы: требуется ${totalNeed} канал(ов); доступно ${totalCap}. Перелив: ${overflow} канал(ов).`);
    }
  }

  // Вспомогательное: isBar (дублирует модульное поле для краткости).
  const m_isBar = (m) => m.isBar;

  // РазместитьЦепочку: сортировка цепочки по убыванию длины (вставками, как
  // в VBA). Сортирует items[firstIdx..lastIdx]; items[firstIdx] — граница,
  // может сдвигаться, если найдётся длиннее.
  function sortChain(mods, items, firstIdx, lastIdx) {
    if (firstIdx >= lastIdx) return;
    for (let i = firstIdx + 1; i <= lastIdx; i++) {
      const tmp = items[i];
      let j = i - 1;
      while (j >= firstIdx && mods[items[j] - 1].len < mods[tmp - 1].len) {
        items[j + 1] = items[j];
        j--;
      }
      items[j + 1] = tmp;
    }
  }

  // РазместитьЦепочкуЗазора (этап 2.2а): CLU22-модули (неразмещённые, не
  // разделённые, не барьерные) собираются с их аналоговыми владельцами
  // (мультиплексоры/барьеры), сортируются по убыванию и размещаются
  // цепочкой в один шкаф. При неудаче — обычная укладка (этап 2.2/3).
  function placeClearanceChain(eng, state) {
    const items1 = [null]; // 1-based для TryPlanBlocks/CommitPlan
    let nMod = 0;
    for (let idx = 1; idx <= eng.mods.length; idx++) {
      const m = eng.mods[idx - 1];
      if (!m.mPlaced && !m.mSep && !m.isBar && requiresClearance(eng, idx)) {
        items1.push(idx);
        nMod++;
      }
    }
    if (nMod === 0) return;
    // Аналоговые владельцы CLU22-модулей (мультиплексоры/барьеры).
    for (let idx = 1; idx <= eng.mods.length; idx++) {
      const m = eng.mods[idx - 1];
      if (!m.mPlaced && !m.mSep && !m.isBar && requiresClearance(eng, idx)) {
        for (let k = 1; k <= eng.mods.length; k++) {
          if (eng.mods[k - 1].mAnalogOwner === idx && !eng.mods[k - 1].mPlaced) {
            items1.push(k);
          }
        }
      }
    }
    const n = items1.length - 1;
    if (n > nMod) {
      // Сортировка хвоста (аналоговых владельцев) по убыванию длины.
      sortChain(eng.mods, items1, nMod + 1, n);
    }
    const blocks = new Array(n + 1).fill(1);
    const cabKind = (c) => eng.rKind[(c - 1) * eng.gRailsTotal + 1];
    // Приоритет 1: вся цепочка на одной рейке, минимальный остаток.
    for (let c = 1; c <= eng.cabCount; c++) {
      if (cabKind(c) !== 'M') continue;
      const r = tryPlanBlocks(eng, c, 'M', items1, blocks, n, 1, state);
      if (r.ok) {
        commitPlan(eng, items1, blocks, n, r.plan);
        return;
      }
    }
    // Приоритет 2: обычная укладка в существующих шкафах.
    for (let c = 1; c <= eng.cabCount; c++) {
      if (cabKind(c) !== 'M') continue;
      const r = tryPlaceGroupInCab(eng, c, 'M', items1.slice(1), blocks.slice(1), n, 1, state);
      if (r.ok) return;
    }
    // Не разместилось цепочкой — остаток обработает этап 2.2/3.
  }

  function placeSingle(eng, idx) {
    const m = eng.mods[idx - 1];
    if (m.mPlaced) return;
    const kind = m.mSep ? 'S' : 'M';
    let ri = findRail(eng, kind, m.len, idx);
    if (!ri) {
      addCabinet(eng, kind);
      ri = findRail(eng, kind, m.len, idx);
    }
    if (!ri) throw ioError(15, `Не найдено место для ${m.name} даже в новом шкафу`);
    placeModule(eng, idx, ri);
    // Разметка CLU22 для одиночного размещения, как в РазместитьОдиночный.
    if (requiresClearance(eng, idx) && !eng.rClu[ri]) {
      eng.rClu[ri] = true;
      const inPlan = new Array(eng.railCount + 1).fill(false);
      const taken = new Array(eng.railCount + 1).fill(false);
      const t = findClearanceRail(eng, ri, inPlan, taken);
      if (t > 0) {
        taken[t] = true;
        eng.rClear[t] = true;
        eng.rCap[t] = 0;
      }
    }
  }

  function placeGroupInExistingOrNewCab(eng, kind, items, state) {
    const n = items.length;
    const blocks = items.map(() => 1);
    for (let c = 1; c <= eng.cabCount; c++) {
      if (eng.rKind[c * eng.gRailsTotal - eng.gRailsTotal + 1] !== kind) continue;
      if (tryPlaceGroupInCab(eng, c, kind, items, blocks, n, 1, state).ok) return;
    }
    addCabinet(eng, kind);
    const res = tryPlaceGroupInCab(eng, eng.cabCount, kind, items, blocks, n, 1, state);
    if (!res.ok) {
      // Упёрся в бюджет перебора — исход не доказан (46); не упёрся —
      // укладки точно нет (47). Выбор по hit последней попытки, как в VBA.
      throw ioError(res.hit ? 46 : 47, `Группа из ${n} элементов не помещается даже в пустой шкаф`);
    }
  }

  // ПроверитьКонфигурацию: полная проверка непротиворечивости результата
  // размещения (коды 60-79 в VBA). Вызывается после этапа 3.
  function checkInvariants(eng) {
    const mods = eng.mods;
    const n = mods.length;

    // 60/61: все модули размещёны, mRail в пределах рейк.
    for (let i = 0; i < n; i++) {
      const m = mods[i];
      if (!m.mPlaced) {
        throw ioError(60, `Не размещены все модули: ${m.name} (позиция ${m.idx})`);
      }
      if (m.mRail < 1 || m.mRail > eng.railCount) {
        throw ioError(61, `Модуль ${m.name} размещён на несуществующей рейке`);
      }
    }

    // 62: аналоговый модуль и его владелец в одном шкафу.
    for (let i = 0; i < n; i++) {
      const owner = mods[i].mAnalogOwner;
      if (owner > 0) {
        const ownerMod = mods[owner - 1];
        if (eng.rCab[mods[i].mRail] !== eng.rCab[ownerMod.mRail]) {
          throw ioError(62, `Аналоговый модуль и владелец в разных шкафах`);
        }
      }
    }

    // 63/76/64/65/66/67/68: связки.
    for (let b = 1; b <= eng.bundleCount; b++) {
      const bd = eng.bundles[b];
      if (!bd.placed || bd.cab < 1) {
        throw ioError(63, `Не размещённая связка (модуль ${mods[bd.head - 1].name})`);
      }
      const cabId = bd.cab;
      if (bd.ctrlCab === 0 && bd.dioOwner === 0 && bd.kind === 'M') {
        if (isCabinetHasDio(eng, cabId)) {
          throw ioError(76, `Реле не в шкафу с P410 и без DIO`);
        }
      }
      for (let i = 0; i < n; i++) {
        if (mods[i].mBundle === b) {
          if (eng.rCab[mods[i].mRail] !== cabId) {
            throw ioError(64, `Модуль связки размещён в другом шкафу`);
          }
        }
      }
      if (bd.dioOwner > 0) {
        if (eng.rCab[mods[bd.dioOwner - 1].mRail] !== cabId) {
          throw ioError(65, `DIO и его реле в разных шкафах`);
        }
        if (bd.ctrlCab > 0) {
          throw ioError(66, `Реле и DIO одновременно в P410`);
        }
      }
      if (bd.ctrlCab > 0) {
        if (bd.ctrlCab !== cabId) {
          throw ioError(67, `Реле не в том шкафу P410`);
        }
        if (eng.cabCtrl[cabId] <= 0) {
          throw ioError(68, `В шкафу нет P410`);
        }
      }
    }

    // 77/78: сумма ширин на рейке ≤ capacity и совпадает с rUsed.
    if (eng.railCount >= 1) {
      const sumLen = new Array(eng.railCount + 1).fill(0);
      const cntRail = new Array(eng.railCount + 1).fill(0);
      for (let i = 0; i < n; i++) {
        sumLen[mods[i].mRail] += mods[i].len;
        cntRail[mods[i].mRail]++;
      }
      for (let i = 1; i <= eng.railCount; i++) {
        const tol = EPS * (cntRail[i] + 1);
        if (sumLen[i] > eng.rCap[i] + tol) {
          throw ioError(77, `Рейка ${i} (шкаф ${eng.rCab[i]}) переполнена: ${sumLen[i]} > ${eng.rCap[i]}`);
        }
        if (Math.abs(sumLen[i] - eng.rUsed[i]) > tol) {
          throw ioError(78, `Расхождение суммы ширин рейки ${i}: rUsed ${eng.rUsed[i]} vs сумма ${sumLen[i]}`);
        }
      }
    }

    // 79: CLU22-рейки = рейк-зазоры в каждом шкафу.
    for (let c = 1; c <= eng.cabCount; c++) {
      let nClu = 0,
        nClr = 0;
      for (let i = 1; i <= eng.railCount; i++) {
        if (eng.rCab[i] === c) {
          if (eng.rClu[i]) nClu++;
          if (eng.rClear[i]) nClr++;
        }
      }
      if (nClu !== nClr) {
        throw ioError(79, `Несовпадение CLU22: в шкафу ${c} CLU22-рейк ${nClu}, рейк-зазоров ${nClr}`);
      }
    }
  }

  // Есть ли в шкафу DIO (по модулю DIO32/DIO64) — для проверки 76.
  function isCabinetHasDio(eng, cabId) {
    if (eng.cabCtrl[cabId] > 0) return true;
    for (let i = 0; i < eng.mods.length; i++) {
      const m = eng.mods[i];
      if (!m.mPlaced) continue;
      if (m.grpType === TYP_DIO32 || m.grpType === TYP_DIO64) {
        if (eng.rCab[m.mRail] === cabId) return true;
      }
    }
    return false;
  }

  // Внутренний планировщик ещё использует отдельные пустые рейки-зазоры, чтобы
  // сохранить совместимость с старым расчётом. В внешнем отчёте они
  // компактизируются: CLU22-рейка остаётся между обычными рейками, а номера
  // реек и side_index пересчитываются заново.
  function orderClu22Side(rails) {
    const clu = rails.filter((r) => r.clu);
    if (!clu.length) return rails.slice();
    const standard = rails.filter((r) => !r.clu);
    if (standard.length < 2) return rails.slice();

    if (standard.length >= clu.length + 1) {
      // Базовая последовательность S, CLU, S, CLU, …, S даёт каждой
      // CLU22-рейке обычную рейку слева и справа. Лишние обычные рейки
      // делим поровну по краям группы, чтобы она оставалась по центру.
      const extraCount = standard.length - clu.length - 1;
      const leftCount = Math.ceil(extraCount / 2);
      const left = standard.slice(0, leftCount);
      const remaining = standard.slice(leftCount);
      const base = [remaining[0]];
      let at = 1;
      for (const rail of clu) base.push(rail, remaining[at++]);
      return [...left, ...base, ...remaining.slice(at)];
    }

    // Если обычных реек недостаточно для раздельной последовательности,
    // сохраняем хотя бы одну обычную рейку с каждой стороны группы.
    return [standard[0], ...clu, ...standard.slice(1)];
  }

  function compactClu22Layout(items, rails, freeFraction = 0) {
    if (!rails.some((r) => r.clu)) return { items, rails };
    const occupied = new Set(items.map((it) => Number(it.rail)));
    const groups = new Map();
    for (const rail of rails) {
      const key = JSON.stringify([Number(rail.cabinet), String(rail.side || 'F')]);
      if (!groups.has(key)) groups.set(key, []);
      groups.get(key).push(rail);
    }

    // Не выкидываем последнюю обычную рейку: если после удаления зазора
    // CLU22 не будет иметь двух обычных соседей, оставляем зазор как обычную
    // пустую рейку. Так небольшие шкафы не получают физически невозможную
    // последовательность «CLU22 у края».
    const keepClearance = new Set();
    for (const group of groups.values()) {
      const cluCount = group.filter((r) => r.clu).length;
      if (!cluCount) continue;
      const regularCount = group.filter((r) => !r.clu && !r.clearance).length;
      const needed = Math.max(0, cluCount + 1 - regularCount);
      const candidates = group.filter((r) => r.clearance && !occupied.has(Number(r.rail)));
      for (const rail of candidates.slice(0, needed)) keepClearance.add(Number(rail.rail));
    }
    // Не теряем позиции даже в повреждённом входном отчёте.
    for (const rail of rails) if (rail.clearance && occupied.has(Number(rail.rail))) keepClearance.add(Number(rail.rail));

    const kept = rails.filter((r) => !r.clearance || keepClearance.has(Number(r.rail)));
    if (!kept.length) return { items, rails };

    const cabinetIds = Array.from(new Set(kept.map((r) => Number(r.cabinet)))).sort((a, b) => a - b);
    const ordered = [];
    for (const cabinet of cabinetIds) {
      const sides = Array.from(new Set(kept.filter((r) => Number(r.cabinet) === cabinet).map((r) => String(r.side || 'F')))).sort((a, b) =>
        a === 'F' ? -1 : b === 'F' ? 1 : a === 'B' ? -1 : b === 'B' ? 1 : a.localeCompare(b),
      );
      for (const side of sides) {
        const key = JSON.stringify([cabinet, side]);
        ordered.push(...orderClu22Side(groups.get(key)?.filter((r) => keepClearance.has(Number(r.rail)) || !r.clearance) || []));
      }
    }

    const reserve = Math.min(0.999999, Math.max(0, Number(freeFraction) || 0));
    const railMap = new Map();
    const sideCounters = new Map();
    const outRails = ordered.map((rail, index) => {
      const sideKey = JSON.stringify([Number(rail.cabinet), String(rail.side || 'F')]);
      const sideIndex = (sideCounters.get(sideKey) || 0) + 1;
      sideCounters.set(sideKey, sideIndex);
      const wasClearance = rail.clearance === true;
      const nominalCapacity = Math.max(0, (Number(rail.physical_mm) || 0) * (1 - reserve));
      const out = {
        ...rail,
        rail: index + 1,
        side_index: sideIndex,
        clearance: false,
        ...(wasClearance ? { capacity_mm: Math.max(nominalCapacity, Number(rail.used_mm) || 0) } : {}),
      };
      railMap.set(Number(rail.rail), out);
      return out;
    });
    const outItems = items.map((it) => {
      const rail = railMap.get(Number(it.rail));
      return rail ? { ...it, rail: rail.rail, side: rail.side, side_index: rail.side_index } : it;
    });
    return { items: outItems, rails: outRails };
  }

  function placeControllerPairEngine(ioEntry, bomEntry, catalog) {
    if (!ioEntry || typeof ioEntry !== 'object') throw new Error('placement: ioEntry должен быть объектом');
    if (!bomEntry || typeof bomEntry !== 'object') throw new Error('placement: bomEntry должен быть объектом');
    const params = ioEntry.params || {};
    const gRailsTotal = paramNumber(params.D18, 8);
    const gRailLen = paramNumber(params.B18, 1800);
    const gFreeFrac = paramNumber(params.D19, 0);
    if (![3, 4, 6, 8].includes(gRailsTotal)) {
      throw ioError(12, 'D18 должно быть 3, 4, 6 или 8 (реек в шкафу)');
    }
    if (!Number.isFinite(gRailLen) || gRailLen <= 0) {
      throw ioError(10, 'B18 — ошибка ячейки или значение ≤0 (длина рейки)');
    }
    if (!Number.isFinite(gFreeFrac) || gFreeFrac < 0 || gFreeFrac >= 1) {
      throw new Error('placement: D19 должен быть конечным числом от 0 до 1 (не включая 1)');
    }
    const gTwoSided = gRailsTotal === 6 || gRailsTotal === 8;
    const gCtrlPerBlock = String(params.D12 || '').toLowerCase() === 'yes' ? 2 : 1;
    const ctrlCount = readQuantity(own(bomEntry, 'АРКС400.P410'), 'количество P410');
    if (ctrlCount > PLAN_CABINET_LIMIT * gCtrlPerBlock) {
      throw new Error(`placement: превышен предел ${PLAN_CABINET_LIMIT} шкафов для P410`);
    }
    const eng = {
      gRailsTotal,
      gRailLen,
      gFreeFrac,
      gTwoSided,
      gCtrlPerBlock,
      gCtrlRemain: ctrlCount,
      mods: buildModules(ioEntry, bomEntry, catalog),
      bundles: [],
      bundleCount: 0,
      railCount: 0,
      cabCount: 0,
      cabCtrl: [],
      rCab: [],
      rKind: [],
      rSide: [],
      rSideIdx: [],
      rCap: [],
      rUsed: [],
      rPhys: [],
      rCtrl: [],
      rSwitch: [],
      rClear: [],
      rClu: [],
      warnings: [],
      state: { nodes: 0 },
    };
    const mods = eng.mods;

    // Связки: по одной на реле DI (строки 34,35), затем DO (36,37).
    for (const typ of [TYP_DI, TYP_DO]) {
      for (let i = 0; i < mods.length; i++) {
        if (mods[i].grpType === typ) {
          eng.bundleCount++;
          eng.bundles[eng.bundleCount] = { head: i + 1, kind: 'M', placed: false, cab: 0, dioOwner: 0, ctrlCab: 0 };
          mods[i].mBundle = eng.bundleCount;
        }
      }
    }
    const bundles = eng.bundles;

    // DIO-барьеры (строки 53-55) назначаются в связки реле (BuildBundles):
    // барьер идёт к реле того же типа (DI/DO), с тем же mSep и типом 220 мм,
    // у которого осталось больше всего каналов (leftCh). Сортировка барьеров
    // по возрастанию ch (как в VBA).
    for (const relType of [TYP_DI, TYP_DO]) {
      const bars = [];
      for (let i = 0; i < mods.length; i++) {
        if (mods[i].isBar && mods[i].fam === FAM_DIO && mods[i].barType === relType) bars.push(i);
      }
      // Сортировка по возрастанию ch (insertion sort, как VBA).
      for (let i = 1; i < bars.length; i++) {
        const tmp = bars[i];
        let j = i - 1;
        while (j >= 0 && mods[bars[j]].ch < mods[tmp].ch) {
          bars[j + 1] = bars[j];
          j--;
        }
        bars[j + 1] = tmp;
      }
      const leftCh = new Array(eng.bundleCount + 1);
      for (let b = 1; b <= eng.bundleCount; b++) leftCh[b] = mods[bundles[b].head - 1].ch;
      for (const bar0 of bars) {
        const bar220 = isBarrier220(mods[bar0]);
        let best = 0;
        let bestAfter = Infinity;
        for (let b = 1; b <= eng.bundleCount; b++) {
          if (mods[bundles[b].head - 1].grpType !== relType) continue;
          const head = mods[bundles[b].head - 1];
          if (mods[bar0].mSep !== head.mSep) continue;
          if (isBarrier220(head) !== bar220) continue;
          if (leftCh[b] >= mods[bar0].ch) {
            const afterCh = leftCh[b] - mods[bar0].ch;
            if (afterCh < bestAfter) {
              bestAfter = afterCh;
              best = b;
            }
          }
        }
        if (best === 0) {
          throw ioError(
            30,
            `Барьер «${mods[bar0].name}» (${mods[bar0].ch} канала) не подключается к реле ${relType === TYP_DI ? 'KDI' : 'KDO'} в шкафу`,
          );
        }
        mods[bar0].mBundle = best;
        leftCh[best] -= mods[bar0].ch;
      }
    }

    // ЭТАП 1: шкафы P410.
    while (eng.gCtrlRemain > 0) addCabinet(eng, 'M');

    // ЭТАП 1.1: реле, подключаемые к P410 (4 KDI + 4 KDO на шкаф).
    for (let c = 1; c <= eng.cabCount; c++) {
      if (eng.cabCtrl[c] <= 0) continue;
      for (const [typ, want] of [
        [TYP_DI, DI_PER_CTRL],
        [TYP_DO, DO_PER_CTRL],
      ]) {
        let got = 0;
        for (let b = 1; b <= eng.bundleCount && got < want; b++) {
          const bd = bundles[b];
          if (bd.placed || bd.dioOwner !== 0 || bd.ctrlCab !== 0 || bd.kind !== 'M') continue;
          if (bundleType(eng, bd) !== typ) continue;
          if (placeBundleOnFreeRail(eng, b, c) || placeBundleInCab(eng, b, c, eng.state)) {
            bd.ctrlCab = c;
            got++;
          }
        }
      }
    }

    // ЭТАП 2: свободные реле назначаются модулям DIO.
    const freeForDio = (typ) =>
      bundles.slice(1).filter((b) => !b.placed && b.dioOwner === 0 && b.ctrlCab === 0 && b.kind === 'M' && bundleType(eng, b) === typ)
        .length;
    const dioIdxList = mods.map((m, i) => (m.grpType === TYP_DIO32 || m.grpType === TYP_DIO64 ? i + 1 : 0)).filter(Boolean);
    for (const modIdx of dioIdxList) {
      const limit = mods[modIdx - 1].grpType === TYP_DIO64 ? RELAYS_PER_DIO64 : RELAYS_PER_DIO32;
      let takeDI = Math.min(freeForDio(TYP_DI), limit);
      let takeDO = Math.min(freeForDio(TYP_DO), limit - takeDI);
      for (const [typ, qty] of [
        [TYP_DI, takeDI],
        [TYP_DO, takeDO],
      ]) {
        let assigned = 0;
        for (let b = 1; b <= eng.bundleCount && assigned < qty; b++) {
          const bd = bundles[b];
          if (!bd.placed && bd.dioOwner === 0 && bd.ctrlCab === 0 && bd.kind === 'M' && bundleType(eng, bd) === typ) {
            bd.dioOwner = modIdx;
            assigned++;
          }
        }
      }
    }

    // Размещение групп DIO (модуль + до 8 его реле).
    for (const modIdx of dioIdxList) {
      const items = [modIdx];
      for (let b = 1; b <= eng.bundleCount; b++)
        if (bundles[b].dioOwner === modIdx) {
          items.push(...collectBundle(eng, b));
        }
      placeGroupInExistingOrNewCab(eng, 'M', items, eng.state);
      for (let b = 1; b <= eng.bundleCount; b++)
        if (bundles[b].dioOwner === modIdx) {
          bundles[b].placed = true;
          bundles[b].cab = eng.rCab[mods[modIdx - 1].mRail];
        }
    }

    // ЭТАП 2.2: распределение аналоговых барьеров по модулям (DistributeAnalogChannels).
    // Сначала TC/RTD-барьеры (DIR_AI) и AI-барьеры (DIR_AI) → модули AI.
    distributeAnalogChannels(eng, FAM_TC, DIR_AI);
    distributeAnalogChannels(eng, FAM_AI, DIR_AI);

    // ЭТАП 2.2: привязка мультиплексоров (строка 47) к модулям AIO.1/AIO.3.
    const allowedOwner = (nm) => /AIO\.[13]\./.test(nm);
    const ownerMods = [];
    for (let i = 0; i < mods.length; i++) {
      const m = mods[i];
      if (!m.mPlaced && !m.mSep && !m.isBar && !m.isMux && (m.fam === FAM_TC || m.fam === FAM_AI) && allowedOwner(m.name)) {
        ownerMods.push({ idx: i + 1, cnt: 0, len: 0 });
      }
    }
    const muxItems = mods.map((m, i) => (m.isMux && !m.mPlaced && !m.mSep && !m.mAnalogOwner ? i + 1 : 0)).filter(Boolean);
    for (const mi of muxItems) {
      let best = 0;
      for (let k = 1; k < ownerMods.length; k++) {
        const a = ownerMods[k],
          b = ownerMods[best];
        if (a.cnt < b.cnt || (a.cnt === b.cnt && (a.len < b.len - EPS || (Math.abs(a.len - b.len) <= EPS && a.idx < b.idx)))) best = k;
      }
      if (ownerMods.length === 0) throw ioError(85, 'Нет модулей AIO.1/AIO.3 для мультиплексора');
      mods[mi - 1].mAnalogOwner = ownerMods[best].idx;
      ownerMods[best].cnt++;
      ownerMods[best].len += mods[mi - 1].len;
    }

    // AI-барьеры строки 52 (DIR_AI_AO) → модули AI/AO (после привязки мультиплексоров).
    distributeAnalogChannels(eng, FAM_AI, DIR_AI_AO);

    // ЭТАП 2.2а: цепочка CLU22 (РазместитьЦепочкуЗазора). CLU22-модули
    // собираются с аналоговыми владельцами и размещаются цепочкой до обычной
    // аналоговой укладки. При неудаче — обычная укладка на этапах 2.2/3.
    placeClearanceChain(eng, eng.state);

    // Аналоговые группы (модуль → мультиплексор).
    for (let i = 0; i < mods.length; i++) {
      const m = mods[i];
      if (m.mPlaced || m.mSep || m.isBar || (m.fam !== FAM_TC && m.fam !== FAM_AI)) continue;
      const items = [i + 1];
      for (let k = 0; k < mods.length; k++) if (mods[k].mAnalogOwner === i + 1 && !mods[k].mPlaced) items.push(k + 1);
      if (items.length > 1) {
        const head = items[0];
        const muxes = items.slice(1).filter((x) => mods[x - 1].isMux);
        const bars = items.slice(1).filter((x) => mods[x - 1].isBar);
        placeGroupInExistingOrNewCab(eng, 'M', [head, ...muxes, ...bars], eng.state);
      }
    }

    // ЭТАП 3: одиночные элементы.
    for (let i = 0; i < mods.length; i++) {
      if (!mods[i].mPlaced && mods[i].mBundle === 0 && !mods[i].isBar) placeSingle(eng, i + 1);
    }
    for (let i = 0; i < mods.length; i++) {
      if (!mods[i].mPlaced && mods[i].mBundle === 0) placeSingle(eng, i + 1);
    }

    // Неразмещённые модули (например, связки реле без шкафов P410) раньше
    // молча превращались в cabinet: undefined в отчёте. Падаем явно:
    // остаток неразмещённых реле — ошибка исходных данных 28.
    const unplaced = mods.filter((m) => !m.mPlaced);
    if (unplaced.length) {
      const hasRelay = unplaced.some((m) => m.grpType === TYP_DI || m.grpType === TYP_DO);
      throw ioError(
        hasRelay ? 28 : 47,
        `Не размещено модулей: ${unplaced
          .slice(0, 5)
          .map((m) => `#${m.idx} ${m.name}`)
          .join(', ')}`,
      );
    }

    // ПроверитьКонфигурацию: полная проверка непротиворечивости (60-79).
    checkInvariants(eng);

    // Сборка сырого результата в формате ВыгрузитьРаскладку. Он используется
    // scripts/place-project.js --check и должен оставаться item-by-item
    // идентичным сохранённому выводу макроса, включая отдельные зазоры CLU22.
    const rawItems = mods.map((m) => ({
      idx: m.idx,
      item: m.name,
      source_row: m.row,
      cabinet: eng.rCab[m.mRail],
      rail: m.mRail,
      side: eng.rSide[m.mRail],
      side_index: eng.rSideIdx[m.mRail],
      position_mm: m.mPos,
      width_mm: m.len,
      channels: m.ch,
    }));
    const rawRails = [];
    for (let i = 1; i <= eng.railCount; i++) {
      rawRails.push({
        rail: i,
        cabinet: eng.rCab[i],
        kind: eng.rKind[i],
        side: eng.rSide[i],
        side_index: eng.rSideIdx[i],
        used_mm: eng.rUsed[i],
        capacity_mm: eng.rCap[i],
        physical_mm: eng.rPhys[i],
        clearance: eng.rClear[i] === true,
        clu: eng.rClu[i] === true,
      });
    }
    const perCab = {};
    for (let c = 1; c <= eng.cabCount; c++) perCab[String(c)] = 0;
    for (const it of rawItems) perCab[String(it.cabinet)]++;
    const controllerCabinets = eng.cabCtrl
      .slice(1)
      .map((count, index) => ({ cabinet: index + 1, count }))
      .filter((entry) => entry.count > 0);
    const result = {
      used_cabinets: eng.cabCount,
      cabinet_count: eng.cabCount,
      rail_count: eng.railCount,
      controller_count: eng.cabCtrl.slice(1).reduce((a, b) => a + b, 0),
      total_items: rawItems.length,
      items_per_cabinet: perCab,
      rail_length_mm: gRailLen,
      free_fraction: gFreeFrac,
      saved_D21: eng.cabCount,
      dialog: `Готово!\r\nШкафов задействовано: ${eng.cabCount}`,
      items: rawItems,
      rails: rawRails,
      warnings: eng.warnings,
    };
    return { result, controllerCabinets };
  }

  // Сырой планировщик сохраняет контракт сохранённого вывода макроса.
  function placeControllerPair(ioEntry, bomEntry, catalog) {
    return placeControllerPairEngine(ioEntry, bomEntry, catalog).result;
  }

  // Вкладке нужен компактный внешний список: монтажные зазоры CLU22 не
  // показываются отдельными рейками, а контроллеры распределены по шкафам.
  // Проектный конвейер продолжает вызывать placeControllerPair выше.
  function placeControllerPairReport(ioEntry, bomEntry, catalog) {
    const { result, controllerCabinets } = placeControllerPairEngine(ioEntry, bomEntry, catalog);
    const { items, rails } = compactClu22Layout(result.items, result.rails, result.free_fraction);
    return {
      ...result,
      rail_count: rails.length,
      controller_cabinets: controllerCabinets,
      items,
      rails,
    };
  }

  const api = {
    placeControllerPair,
    placeControllerPairReport,
    buildModules,
    catalogMap,
    ioError,
    checkInvariants,
    distributeAnalogChannels,
    placeClearanceChain,
    compactClu22Layout,
    SERVICE_WIDTH,
    SERVICE_CHANNELS,
    DEF_ROWS,
    IO_ERRORS,
    PLAN_ITEM_LIMIT,
    PLAN_CABINET_LIMIT,
    CLEARANCE_TAG,
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.placement = api;
})(typeof globalThis !== 'undefined' ? globalThis : this);
