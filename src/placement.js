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
  const RELAY_CH_DEFAULT = 8;
  const RELAYS_PER_DIO64 = 8;
  const RELAYS_PER_DIO32 = 4;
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
    31: 'реле, закреплённое за DIO, нельзя разместить отдельно',
    42: 'связка не влезает целиком даже в пустой шкаф',
    46: 'достигнут предел поиска укладки',
    47: 'группа не влезает целиком даже в пустой шкаф',
    77: 'внутренняя проверка: переполнение рейки',
    78: 'внутренняя проверка: расхождение суммы ширин',
    85: 'Hart-мультиплексору не с чем группироваться: нет модулей AIO.1/AIO.3',
  };

  function ioError(code, message) {
    const e = new Error(message);
    e.code = code;
    return e;
  }

  // Раздел catalog общего файла проекта → карта коротких имён:
  // { width, channels } по первой годной строке Service (как VBA: первый
  // ненулевой width и channels независимо друг от друга).
  function catalogMap(catalogSection) {
    // Прототип -null: артикул из чужого файла может называться «__proto__»,
    // «constructor» или «toString» и не должен попадать в разметку или менять
    // прототип словаря.
    const out = Object.create(null);
    if (!catalogSection || !Array.isArray(catalogSection.articles)) return out;
    for (const a of catalogSection.articles) {
      if (!a || typeof a.article !== 'string') continue;
      const short = cleanName(a.article, 0);
      if (!short || (out[short] && out[short].width != null && out[short].channels != null)) continue;
      const svc = Array.isArray(a.service) ? a.service : [];
      let width = out[short] ? out[short].width : null;
      let channels = out[short] ? out[short].channels : null;
      for (const s of svc) {
        if (!s || typeof s !== 'object') continue;
        if (width == null && typeof s.width === 'number' && Number.isFinite(s.width) && s.width > 0) width = s.width;
        if (channels == null && typeof s.channels === 'number' && Number.isFinite(s.channels) && s.channels > 0) channels = s.channels;
        if (width != null && channels != null) break;
      }
      out[short] = { width, channels };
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
      const ch = typ === TYP_DI || typ === TYP_DO ? (via && via.channels) || own(SERVICE_CHANNELS, name) || RELAY_CH_DEFAULT : 0;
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
          fam: familyOf(row),
          isBar: isBarrier(row),
          isMux: inList(row, ROWS_MUX),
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

  function planSearch(level, nBlk, order, blkLen, railIds, freeCap, plan, state, hit) {
    if (hit.value) return false;
    if (++state.nodes > PLAN_NODE_LIMIT) {
      hit.value = true;
      return false;
    }
    if (level > nBlk) return true;
    const blk = order[level - 1];
    let start = 0;
    if (level > 1) {
      const prev = order[level - 2];
      if (Math.abs(blkLen[blk] - blkLen[prev]) <= EPS) {
        const at = railIds.indexOf(plan[prev]);
        if (at >= 0) start = at;
      }
    }
    const seenFree = [];
    for (let i = start; i < railIds.length; i++) {
      if (freeCap[i] + EPS < blkLen[blk]) continue;
      if (seenFree.some((f) => Math.abs(freeCap[i] - f) <= EPS)) continue;
      seenFree.push(freeCap[i]);
      freeCap[i] -= blkLen[blk];
      plan[blk] = railIds[i];
      if (planSearch(level + 1, nBlk, order, blkLen, railIds, freeCap, plan, state, hit)) return true;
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
    let totalLen = 0;
    for (let j = 1; j <= n; j++) {
      blkLen[blocks[j]] += eng.mods[items[j] - 1].len;
      totalLen += eng.mods[items[j] - 1].len;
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
      return { ok: true, plan, hit: false };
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
    if (greedyOK) return { ok: true, plan, hit: false };

    if (nBlk > PLAN_SEARCH_BLOCK_LIMIT) return { ok: false, plan, hit: true };
    // Рекурсивный перебор как SearchBlocks.
    const ok = planSearch(1, nBlk, order, blkLen, railIds, freeCap.slice(), plan, state, hit);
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
  }

  function tryPlacePartialSplit(eng, cabId, kind, items, blocks, n, nBlk, state) {
    if (nBlk < 2) return { ok: false, hit: false };
    const blkCnt = new Array(nBlk + 1).fill(0);
    const blkLen = new Array(nBlk + 1).fill(0);
    const done = new Array(nBlk + 1).fill(false);
    const tried = new Array(nBlk + 1).fill(false);
    const blkMap = new Array(nBlk + 1).fill(0);
    for (let j = 1; j <= n; j++) {
      const blk = blocks[j];
      blkCnt[blk]++;
      blkLen[blk] += eng.mods[items[j] - 1].len;
    }
    for (let phase = 1; phase <= 2; phase++) {
      done.fill(false);
      tried.fill(false);
      for (let nTry = 1; nTry <= nBlk; nTry++) {
        let best = 0;
        for (let blk = 1; blk <= nBlk; blk++) {
          if (blkCnt[blk] > 1 && !tried[blk]) {
            if (best === 0 || blkLen[blk] > blkLen[best] + EPS) best = blk;
          }
        }
        if (best === 0) break;
        tried[best] = true;
        if (phase === 1) done.fill(false);
        done[best] = true;
        if (phase === 1 || nTry > 1) {
          let nextId = 0;
          for (let blk = 1; blk <= nBlk; blk++) {
            blkMap[blk] = 0;
            if (blkCnt[blk] > 0 && !done[blk]) blkMap[blk] = ++nextId;
          }
          const part = new Array(n + 1).fill(0);
          let partN = nextId;
          for (let j = 1; j <= n; j++) {
            part[j] = done[blocks[j]] ? ++partN : blkMap[blocks[j]];
          }
          if (partN >= n) break;
          const r = tryPlanBlocks(eng, cabId, kind, items, part, n, partN, state);
          if (r.ok) {
            commitPlan(eng, items, part, n, r.plan);
            return { ok: true, hit: r.hit };
          }
          if (r.hit) return { ok: false, hit: true };
        }
      }
    }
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
    };
    for (let kk = 1; kk <= frontN; kk++) push('F', kk);
    for (let kk = 1; kk <= backN; kk++) push('B', kk);
    if (kind === 'M' && eng.gCtrlRemain > 0) {
      const nThis = Math.min(eng.gCtrlPerBlock, eng.gCtrlRemain);
      let placedC = 0;
      for (let i = firstRail; i <= eng.railCount; i++) {
        if (eng.rSide[i] === 'F') {
          if (placedC < nThis) placedC++;
          eng.rCap[i] = Math.max(0, eng.rCap[i] - CTRL_ZONE_MM);
        }
      }
      eng.cabCtrl[eng.cabCount] = nThis;
      eng.gCtrlRemain -= nThis;
    } else {
      eng.cabCtrl[eng.cabCount] = 0;
    }
  }

  function findRail(eng, kind, length) {
    for (let i = 1; i <= eng.railCount; i++) {
      if (eng.rKind[i] === kind && eng.rUsed[i] + length <= eng.rCap[i] + EPS) return i;
    }
    return 0;
  }

  function placeSingle(eng, idx) {
    const m = eng.mods[idx - 1];
    if (m.mPlaced) return;
    const kind = m.mSep ? 'S' : 'M';
    let ri = findRail(eng, kind, m.len);
    if (!ri) {
      addCabinet(eng, kind);
      ri = findRail(eng, kind, m.len);
    }
    if (!ri) throw ioError(15, `Не найдено место для ${m.name} даже в новом шкафу`);
    placeModule(eng, idx, ri);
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

  function placeControllerPair(ioEntry, bomEntry, catalog) {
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

    // Сборка отчёта в формате ВыгрузитьРаскладку.
    const itemsOut = mods.map((m) => ({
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
    const railsOut = [];
    for (let i = 1; i <= eng.railCount; i++) {
      railsOut.push({
        rail: i,
        cabinet: eng.rCab[i],
        kind: eng.rKind[i],
        side: eng.rSide[i],
        side_index: eng.rSideIdx[i],
        used_mm: eng.rUsed[i],
        capacity_mm: eng.rCap[i],
        physical_mm: eng.rPhys[i],
      });
    }
    const perCab = {};
    for (let c = 1; c <= eng.cabCount; c++) perCab[String(c)] = 0;
    for (const it of itemsOut) perCab[String(it.cabinet)]++;
    return {
      used_cabinets: eng.cabCount,
      cabinet_count: eng.cabCount,
      rail_count: eng.railCount,
      controller_count: eng.cabCtrl.slice(1).reduce((a, b) => a + b, 0),
      total_items: itemsOut.length,
      items_per_cabinet: perCab,
      rail_length_mm: gRailLen,
      free_fraction: gFreeFrac,
      saved_D21: eng.cabCount,
      dialog: `Готово!\r\nШкафов задействовано: ${eng.cabCount}`,
      items: itemsOut,
      rails: railsOut,
    };
  }

  const api = {
    placeControllerPair,
    buildModules,
    catalogMap,
    ioError,
    SERVICE_WIDTH,
    SERVICE_CHANNELS,
    DEF_ROWS,
    IO_ERRORS,
    PLAN_ITEM_LIMIT,
    PLAN_CABINET_LIMIT,
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.placement = api;
})(typeof globalThis !== 'undefined' ? globalThis : this);
