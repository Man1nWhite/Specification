/*
 * Ядро генератора структурных схем: модель проекта, раскладка, трассировка,
 * рендер в SVG и Draw.io, сохранение/загрузка проекта.
 *
 * Чистый JavaScript без зависимостей и без DOM. Подключается в браузере
 * обычным <script> (глобальный объект window.SchemeCore) и через require()
 * в Node.js-тестах.
 */
(function (root, factory) {
  const api = factory();
  if (typeof module === 'object' && module.exports) module.exports = api;
  else root.SchemeCore = api;
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  // Словари цветов — с пустым прототипом: строка «toString» или «constructor» из
  // чужого файла не должна находиться как свойство Object.prototype и попадать
  // в разметку вместо цвета. Неизвестное имя цвета даёт undefined, и вызывающий
  // код подставляет запасное значение.
  const COLORS = Object.assign(Object.create(null), {
    'Витая пара': '#2563eb',
    Оптика: '#f97316',
    KVM: '#6b7280',
    'RS-485': '#16a34a',
    DI: '#0891b2',
    DO: '#7c3aed',
    AI: '#db2777',
    AO: '#a16207',
  });
  const NAME_BY_COLOR = Object.assign(Object.create(null), {});
  Object.keys(COLORS).forEach((k) => {
    NAME_BY_COLOR[COLORS[k]] = k;
  });

  const OP_TYPES = ['АРМ', 'Принтер', 'Панель управления'];
  const OP_LINKS = ['Витая пара', 'Оптика', 'KVM'];
  const AUTO_UPLINKS = ['Витая пара', 'Оптика'];
  // Шкаф автоматики может не иметь связи сверху: он подключается только
  // к другому шкафу по RS-485 (или вообще стоит отдельно).
  const UPLINK_NONE = 'Без связи';
  const AUTO_UPLINK_OPTIONS = [...AUTO_UPLINKS, UPLINK_NONE];
  const KVM_PANEL_ID = 'kvmpanel';

  // ---------- Утилиты ----------
  const uid = () => Math.random().toString(36).slice(2, 9);
  const chunk = (a, n) => {
    const r = [];
    for (let i = 0; i < a.length; i += n) r.push(a.slice(i, i + n));
    return r;
  };
  const groupBy = (arr, keyFn) => {
    const m = new Map();
    arr.forEach((x) => {
      const k = keyFn(x);
      if (!m.has(k)) m.set(k, []);
      m.get(k).push(x);
    });
    return [...m.values()];
  };
  const fit = (s, n) => {
    s = String(s == null ? '' : s);
    return s.length > n ? s.slice(0, n - 1) + '…' : s;
  };
  // Перенос по словам с разбивкой слишком длинного слова. Оценка ширины символа
  // та же, что у fit; модель заранее готовит одинаковые строки для SVG и Draw.io.
  const wrapText = (value, width) => {
    const limit = Math.max(1, Math.floor(width));
    return String(value == null ? '' : value)
      .split(/\r?\n/)
      .flatMap((line) => {
        const words = line.trim().split(/\s+/).filter(Boolean),
          lines = [];
        let current = '';
        words.forEach((word) => {
          while (word.length > limit) {
            if (current) {
              lines.push(current);
              current = '';
            }
            lines.push(word.slice(0, limit));
            word = word.slice(limit);
          }
          if (!word) return;
          if (current && current.length + 1 + word.length > limit) {
            lines.push(current);
            current = word;
          } else current += (current ? ' ' : '') + word;
        });
        if (current) lines.push(current);
        return lines;
      });
  };
  const pad2 = (n) => String(n).padStart(2, '0');
  const signalLabel = (signal, showCounts) => (showCounts && signal.n != null && signal.n !== '' ? `${signal.k} (${signal.n})` : signal.k);
  // Блоков в ряду: значение из поля ввода может быть строкой, пустым или мусором.
  // Верхний предел нужен, чтобы лист не растянулся на десятки тысяч пикселей
  // (экспорт в PNG ограничен размерами canvas).
  const PER_ROW_MAX = 12;
  const clampPerRow = (value) => {
    const n = Math.floor(Number(value));
    return Number.isFinite(n) ? Math.min(PER_ROW_MAX, Math.max(1, n)) : 1;
  };
  // Зажатое «блоков в ряду» в формате поля ввода: числовая строка остаётся
  // строкой, остальное — число. Общий для serializeState и normalizeState,
  // чтобы формат не разъезжался между сохранением и загрузкой.
  const normalizePerRow = (value) => {
    const wasNumber = typeof value === 'string' && value.trim() !== '' && Number.isFinite(Number(value));
    return wasNumber ? String(clampPerRow(value)) : clampPerRow(value);
  };
  // Количества оборудования и сигналов — целые неотрицательные числа.
  // Пустое количество сигнала обрабатывается отдельно в normalizeState.
  const COUNT_MAX = 99999;
  const toCount = (value, fallback = 0) => {
    const n = Math.floor(Number(value));
    return Number.isFinite(n) ? Math.min(COUNT_MAX, Math.max(0, n)) : fallback;
  };
  const signalsOf = (c) => {
    const s = [];
    if (c.di) s.push({ k: 'DI', n: c.diN });
    if (c.dO) s.push({ k: 'DO', n: c.doN });
    if (c.ai) s.push({ k: 'AI', n: c.aiN });
    if (c.ao) s.push({ k: 'AO', n: c.aoN });
    if (c.rs485) s.push({ k: 'RS-485' });
    return s;
  };
  const fileNameOf = (project) => {
    let name = 'scheme';
    try {
      const raw = project && project.fileName;
      if (raw) name = String(raw);
    } catch (_) {
      /* Необычный объект из импорта не должен ломать экспорт. */
    }
    // Пустой массив и объект с пустым toString не должны дать пустое имя
    // файла после очистки разделителей.
    return name.replace(/[^\wа-яА-ЯёЁ-]+/g, '_') || 'scheme';
  };

  // ---------- Концы связей шкаф-шкаф на нижней грани ----------
  // По нижней грани шкафа равномерно стоят стрелки DI/DO/AI/AO/RS-485. Связь
  // RS-485 между шкафами выходит из грани справа после всех стрелок, а входит
  // слева до них: иначе вертикаль совпадает со стрелкой и читается как ещё
  // один сигнал. Сами стрелки при этом не сдвигаются.
  const CAB_EDGE_PAD = 10; // минимальный отступ конца связи от боковой грани блока
  const cabEdge = (b) => {
    const n = signalsOf(b.item).length;
    return {
      first: b.x + b.w / (n + 1), // первая стрелка
      last: b.x + (b.w * n) / (n + 1), // последняя стрелка
      hasSignals: n > 0,
    };
  };
  // index — номер связи на своей стороне (0 — ближняя к стрелкам), count — сколько их.
  function cabLinkX(b, side, index, count) {
    const e = cabEdge(b);
    const x0 = b.x,
      x1 = b.x + b.w;
    if (!e.hasSignals) {
      // стрелок нет: делим всю грань
      return x0 + ((x1 - x0) * (index + 1)) / (count + 1);
    }
    if (side === 'out') {
      const free = x1 - CAB_EDGE_PAD - e.last; // поле справа от стрелок
      return e.last + (free * (index + 1)) / (count + 1);
    }
    const free = e.first - (x0 + CAB_EDGE_PAD); // поле слева от стрелок
    return e.first - (free * (index + 1)) / (count + 1);
  }

  // ---------- Экспорт растровой картинки ----------
  // Браузеры отказываются растрировать слишком большой лист: canvas ограничен по
  // площади, и вместо картинки приходит пустой результат. Считаем масштаб заранее.
  const RASTER_SCALE = 2; // обычный масштаб вывода — для чёткости линий
  const RASTER_MAX_PIXELS = 16e6; // предел площади canvas (учитывает лимиты браузеров)
  const RASTER_MAX_DIM = 16384; // предел стороны canvas: у части браузеров 16384 px
  const rasterScale = (width, height) => {
    const w = Math.max(1, width),
      h = Math.max(1, height);
    const fitArea = Math.sqrt(RASTER_MAX_PIXELS / (w * h));
    const s = Math.min(RASTER_SCALE, fitArea, RASTER_MAX_DIM / Math.max(w, h));
    // Для вырожденных размеров (Infinity/NaN) результат остаётся положительным
    // и конечным: canvas всё равно получится (хоть и крошечным), а не 0×0.
    return s > 0 && Number.isFinite(s) ? s : 1e-6;
  };

  // ---------- Геометрия ----------
  const BW = 190; // ширина блока
  const ARM_W = BW * 0.75; // блоки операторной (АРМ, принтер, панель) на четверть уже
  const GAP_MIN = 30; // минимальный зазор между колонками
  const SLOT = 7; // шаг вертикалей, идущих по межколоночному зазору
  const SLOT_M = 8; // отступ первой такой вертикали от блока
  const LSTEP = 8; // шаг горизонтальных каналов в полосе
  const EXIT_STEP = 20; // разнос точек выхода на одной грани блока
  // Высота блока зависит от числа строк описания: пустого низа под текстом нет.
  const BLOCK_TEXT_TOP = 40; // первая строка текста от верхней грани блока
  const BLOCK_LINE_STEP = 16; // шаг строк описания
  const BLOCK_BOTTOM_PAD = 14; // поле под последней строкой
  const blockHeight = (lines) => BLOCK_TEXT_TOP + (Math.max(1, lines) - 1) * BLOCK_LINE_STEP + BLOCK_BOTTOM_PAD;
  const SIG_H = 64; // зона стрелок сигналов под шкафами автоматики
  const SIG_LEN = 44; // длина стрелки сигнала
  const HEAD = 32; // заголовок уровня (помещения)
  const MARGIN = 18; // поле листа
  const LEVEL_FILL = { op: '#eff6ff', srv: '#f0fdf4', auto: '#fefce8' };
  const LEGEND_ITEM_W = 170;

  // ============================================================
  // МОДЕЛЬ ПРОЕКТА
  // ============================================================
  // Значения по умолчанию одновременно задают схему данных: при загрузке
  // проекта принимаются только эти поля и только совместимых типов.
  const PROJECT_DEFAULTS = {
    title: 'Структурная схема комплекса',
    subtitle: 'АСУ ТП установки',
    fileName: 'structural_scheme',
    operatorName: 'Операторная',
    serverName: 'Серверная',
    autoName: 'Помещение шкафов автоматики',
    blocksPerRow: 4,
    showNotes: true,
    showSignalCounts: false,
    kvmPanel: false,
    kvmPanelName: 'Щит КВМ-удлинителей',
    notesText: '',
  };
  const ITEM_DEFAULTS = {
    opItems: { id: '', name: 'АРМ оператора', type: 'АРМ', link: 'Витая пара', target: null, kvmToPanel: false },
    racks: { id: '', name: 'Серверная стойка', servers: 2, kvm: false, ntp: false, ups: true, netTarget: null },
    netCabs: { id: '', name: 'Шкаф сетевой', switches: 2, fw: 0, cross: 1, external: false, ups: true },
    autoCabs: {
      id: '',
      name: 'Шкаф ША',
      ctrls: 1,
      uplink: 'Витая пара',
      netTarget: null,
      di: true,
      dO: true,
      ai: true,
      ao: false,
      rs485: false,
      rs485Cab: false,
      rs485Target: null,
      diN: 16,
      doN: 8,
      aiN: 8,
      aoN: 0,
    },
  };
  const LIST_KEYS = Object.keys(ITEM_DEFAULTS);

  // ---------- Раскладка IO (вкладка «Раскладка IO») ----------
  // Состояние ввода листа «1»: параметры шкафа (B18/D18/D19/D12/D26) и
  // количество по строкам defRows. Наименования строк — канонический
  // finished job (столбец C); номера строк сверяет tests/io-ui.test.js с
  // src/placement.js (DEF_ROWS движка). Резерв — доля 0..0.9 (90 % по
  // предупреждению D19), D13 (отдельный шкаф реле) движком не поддерживается.
  const IO_ROWS = [
    { row: 27, name: 'PS.4/24' },
    { row: 28, name: 'AIO.2.32/0.CLU22' },
    { row: 29, name: 'AIO.2.32/2.CLU22' },
    { row: 30, name: 'AIO.1.16/0.CLU2' },
    { row: 31, name: 'AIO.1.16/2.CLU2' },
    { row: 32, name: 'AIO.1.00/2.CLU2' },
    { row: 33, name: 'DIO.64.CLD' },
    { row: 34, name: 'KDI.8AC220' },
    { row: 35, name: 'KDI.8DC24' },
    { row: 36, name: 'KDO.8R' },
    { row: 37, name: 'KDO.8SR' },
    { row: 47, name: 'TREI S240HC-0' },
    { row: 49, name: 'ЛПА-350-110' },
    { row: 50, name: 'БИ-004-Б' },
    { row: 51, name: 'ЛПА-151-111' },
    { row: 52, name: 'ЛПА-310-100' },
    { row: 53, name: 'ЛПА-340-100' },
    { row: 54, name: 'ЛПА-340-100' },
    { row: 55, name: 'ЛПА-142-101' },
  ];
  const IO_ROW_MAP = new Map(IO_ROWS.map((r) => [r.row, r.name]));
  const IO_ROW_LABELS = Object.assign(Object.create(null), {
    27: 'Блок питания 24В 4А',
    28: 'AI термопары (32 кан.)',
    29: 'AI 4–20 мА / RTD (32 кан.)',
    30: 'AI 4–20 мА (16 кан.)',
    31: 'AI термопары (16 кан.)',
    32: 'AO 4–20 мА (16 кан.)',
    33: 'DI / DO 24В (64 кан.)',
    34: 'DI 220В AC (8 кан.)',
    35: 'DI 24В DC / NAMUR (8 кан.; 2 DI на датчик)',
    36: 'DO релейные (8 кан.)',
    37: 'DO оптоэлектронные (8 кан.)',
    47: 'FI — частотные входы (TREI S240HC-0)',
    49: 'Барьер Exi / AI Exi',
    50: 'Блок искрозащиты БИ-004-Б',
    51: 'Барьер Exi AI/DI',
    52: 'Барьер Exi DI',
    53: 'Барьер Exi DI (NAMUR / 24В)',
    54: 'Барьер Exi DI (NAMUR / 24В)',
    55: 'Барьер Exi (альт.)',
  });
  const IO_BARRIER_ROWS = [49, 50, 51, 52, 53, 54, 55];
  const IO_BARRIER_SET = new Set(IO_BARRIER_ROWS);
  const IO_BARRIER_OPTIONS = ['ЛПА-340-100', 'ЛПА-142-101', 'ЛПА-350-110', 'БИ-004-Б', 'ЛПА-151-111', 'ЛПА-310-100'];
  const IO_RAILS = [3, 4, 6, 8]; // D18: 3/4 — односторонний, 6/8 — двухсторонний
  const IO_DEFAULTS = { railLen: 1800, railsPerCab: 8, reserve: 0.2, ctrlPair: 'No', p410: 1, rows: [] };

  // Резерв сигналов опросного листа сверху: ceil (мин. +1 при N > 0), round или none.
  function applyReserve(count, reservePct = 10, mode = 'ceil') {
    const n = Math.max(0, Math.floor(Number(count) || 0));
    if (n <= 0) return 0;
    const pct = Math.max(0, Number(reservePct) || 0);
    if (pct <= 0 || mode === 'none') return n;
    if (mode === 'round') return Math.round((n * (100 + pct)) / 100);
    const extra = Math.ceil((n * pct) / 100);
    return n + Math.max(1, extra);
  }

  // A → 1, Z → 26, AA → 27 (как tools/build_bom.py:_column_index/_column_name).
  const colIndex = (name) => {
    let n = 0;
    for (const ch of String(name || '').toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
    return n;
  };
  const colName = (n) => {
    let out = '';
    let k = n;
    while (k > 0) {
      const r = (k - 1) % 26;
      out = String.fromCharCode(65 + r) + out;
      k = Math.floor((k - 1) / 26);
    }
    return out;
  };

  // ---------- Матрица листа «1» и строки 23–56 из сигналов опросного листа ----------
  // Зеркало tools/build_bom.py: `plan_columns_from_signals` (столбцы G..AJ) и
  // `compute_rows` (количества строк 23–56). Формулы повторяют лист «1» один в один:
  // при изменении tools/build_bom.py правьте и здесь — расхождение ловит
  // tests/questionnaire.test.js (сверка с Python по одним и тем же сигналам).
  const SIGNAL_CANON = [
    'ai_tc',
    'ai_tc_exi',
    'ai_rtd',
    'ai_rtd_exi',
    'ai_4_20',
    'ai_4_20_exi',
    'ai_0_10',
    'ai_0_10_exi',
    'ai_hart',
    'ai_hart_exi',
    'ao',
    'ao_exi',
    'ao_hart',
    'ao_hart_exi',
    'di_24',
    'di_24_exi',
    'di_namur',
    'di_220',
    'do_24',
    'do_24_exi',
    'do_220',
    'fi',
    'fi_exi',
    'ethernet',
    'profibus',
    'foundation_fieldbus',
    'modbus_rs232',
    'modbus_rs485',
  ];
  // Поля интерфейса (вкладки) — короткие имена тех же сигналов.
  const SIGNAL_ALIAS = {
    aiTc: 'ai_tc',
    aiRtd: 'ai_rtd',
    ai420: 'ai_4_20',
    ai010: 'ai_0_10',
    di24: 'di_24',
    diNamur: 'di_namur',
    di220: 'di_220',
    do24: 'do_24',
    do220: 'do_220',
  };
  const BOM_ROW_ARTICLES = {
    23: 'АРКС.конфигуратор.1.640',
    24: 'АРКС.СРВ.1.w/l.640',
    25: 'АРКС.СРВ.1.lc/wc.640',
    26: 'АРКС400.P410',
    27: 'АРКС400.PS.4/24',
    28: 'АРКС400.AIO.2.32/0.CLU22',
    29: 'АРКС400.AIO.2.32/2.CLU22',
    30: 'АРКС400.AIO.1.16/0.CLU2',
    31: 'АРКС400.AIO.1.16/2.CLU2',
    32: 'АРКС400.AIO.1.00/2.CLU2',
    33: 'АРКС400.DIO.64.CLD',
    34: 'АРКС400.KDI.8AC220',
    35: 'АРКС400.KDI.8DC24',
    36: 'АРКС400.KDO.8R',
    37: 'АРКС400.KDO.8SR',
    39: 'MGate 5111',
    40: 'G0313',
    45: 'NDR-120-24',
    46: 'DRDN20-24',
    47: 'TREI S240HC-0',
    48: 'tDS-718 CR',
    49: 'ЛПА-350-110',
    50: 'БИ-004-Б',
    51: 'ЛПА-151-111',
    52: 'ЛПА-310-100',
    53: 'ЛПА-340-100',
    54: 'ЛПА-340-100',
    55: 'ЛПА-142-101',
    56: '6PK-214',
  };
  // Каналы (Service!F) по строкам листа «1»: значения каталога АРКС400
  // (project/anonymised-project.json). Альтернативные диапазоны — как в
  // tools/build_bom.py:ALT_SERVICE_RANGES (AO/RTD у AIO).
  const BOM_ROW_CHANNELS = {
    26: 2500, // тегов на контроллер
    28: 32,
    29: 32,
    30: 16,
    31: 16,
    32: 2,
    33: 8,
    34: 8,
    35: 8,
    36: 8,
    37: 8,
    39: 1,
    40: 1,
    47: 16,
    48: 1,
    49: 1,
    50: 1,
    51: 1,
    52: 1,
    53: 1,
    54: 1,
    55: 1,
  };
  const BOM_ROW_CHANNELS_ALT = { '29:ao': 2, '30:rtd': 8, '31:ao': 2, '31:rtd': 8 };

  // Сигналы опросного листа → канонические целые (camelCase интерфейса тоже).
  function normalizeSignals(sig) {
    const out = Object.create(null);
    SIGNAL_CANON.forEach((k) => {
      out[k] = 0;
    });
    if (!isPlainObject(sig)) return out;
    Object.keys(sig).forEach((key) => {
      const canon = SIGNAL_CANON.includes(key) ? key : SIGNAL_ALIAS[key];
      if (!canon) return;
      const v = unwrapValue(sig[key]);
      const n = Math.max(0, Math.floor(Number(v) || 0));
      if (n > 0) out[canon] += n;
    });
    return out;
  }

  // Столбцы G..AJ листа «1» (зеркало plan_columns_from_signals).
  function signalColumns(sig, opts = {}) {
    const s = normalizeSignals(sig);
    const pct = Math.max(0, Number(opts.reservePercent !== undefined ? opts.reservePercent : 10) || 0);
    const mode = ['ceil', 'round', 'none'].includes(opts.reserveRounding) ? opts.reserveRounding : 'ceil';
    const rule = ['1bar_2di', '1bar_1di', '1di_0bar'].includes(opts.namurRule) ? opts.namurRule : '1bar_2di';
    const cols = Object.create(null);
    const put = (col, base, res) => {
      if (base > 0 || res > 0) cols[col] = { signals: base, reserve: res };
    };
    const namurSensors = s.di_namur;
    const mult = rule === '1bar_2di' ? 2 : 1;
    const namurBaseDi = namurSensors * mult;
    const namurResDi =
      rule === '1bar_2di'
        ? (applyReserve(namurSensors, pct, mode) - namurSensors) * mult
        : applyReserve(namurBaseDi, pct, mode) - namurBaseDi;
    const namurBarriers = rule === '1di_0bar' ? 0 : applyReserve(namurSensors, pct, mode);
    const plain = [
      ['G', s.ai_tc_exi],
      ['H', s.ai_tc],
      ['I', s.ai_rtd_exi],
      ['J', s.ai_rtd],
      ['L', s.ai_0_10_exi],
      ['M', s.ai_0_10],
      ['N', s.ai_4_20_exi],
      ['O', s.ai_4_20],
      ['P', s.ai_hart_exi],
      ['Q', s.ai_hart],
      ['R', s.ao_hart_exi],
      ['S', s.ao_hart],
      ['T', s.ao_exi],
      ['U', s.ao],
      ['V', s.di_24_exi],
      ['W', s.di_24],
      ['Y', s.di_220],
      ['Z', s.do_220],
      ['AA', s.do_24_exi],
      ['AB', s.do_24],
      ['AC', s.fi_exi],
      ['AD', s.fi],
    ];
    plain.forEach(([col, base]) => {
      put(col, base, applyReserve(base, pct, mode) - base);
    });
    put('X', namurBaseDi, namurResDi);
    const digital = {
      ethernet: s.ethernet,
      profibus: s.profibus,
      foundation_fieldbus: s.foundation_fieldbus,
      modbus_rs232: s.modbus_rs232,
      modbus_rs485: s.modbus_rs485,
    };
    [
      ['AF', 'ethernet'],
      ['AG', 'profibus'],
      ['AH', 'foundation_fieldbus'],
      ['AI', 'modbus_rs232'],
      ['AJ', 'modbus_rs485'],
    ].forEach(([col, key]) => {
      if (digital[key] > 0) put(col, digital[key], 0);
    });
    const colTot = (col) => {
      const c = cols[col];
      return c ? c.signals + c.reserve : 0;
    };
    const sumCols = (letters) => letters.reduce((a, c) => a + colTot(c), 0);
    const aiTotal = sumCols(['G', 'H', 'I', 'J', 'L', 'M', 'N', 'O', 'P', 'Q']);
    const aoTotal = sumCols(['R', 'S', 'T', 'U']);
    const diTotal = sumCols(['V', 'W', 'X', 'Y']);
    const doTotal = sumCols(['Z', 'AA', 'AB']);
    const fiTotal = sumCols(['AC', 'AD']);
    const summary = {
      ai: aiTotal,
      ai_base:
        s.ai_tc + s.ai_tc_exi + s.ai_rtd + s.ai_rtd_exi + s.ai_0_10 + s.ai_0_10_exi + s.ai_4_20 + s.ai_4_20_exi + s.ai_hart + s.ai_hart_exi,
      ao: aoTotal,
      ao_base: s.ao + s.ao_exi + s.ao_hart + s.ao_hart_exi,
      di: diTotal,
      di_base: s.di_24 + s.di_24_exi + namurBaseDi + s.di_220,
      do: doTotal,
      do_base: s.do_24 + s.do_24_exi + s.do_220,
      fi: fiTotal,
      fi_base: s.fi + s.fi_exi,
      namurSensors,
      namurChannels: namurBaseDi,
      namurChannelsTotal: colTot('X'),
      namurBarriers,
      namurRule: rule,
      digital,
      digitalTotal: Object.values(digital).reduce((a, b) => a + b, 0),
      tagsTotal: aiTotal + aoTotal + diTotal + doTotal + fiTotal,
    };
    return { cols, summary, signals: s, namurRule: rule, reservePercent: pct, reserveRounding: mode };
  }

  // Excel ROUNDUP(x, 0): до целого от нуля. Excel сначала округляет до 15 значащих
  // цифр (0,28*100/4 = 7,000000000000001 → 7). Зеркало roundup() в tools/build_bom.py.
  const roundUp = (v) => {
    if (!Number.isFinite(v)) return 0;
    const n = Math.ceil(Number(Math.abs(v).toPrecision(15)));
    return (v < 0 ? -n : n) + 0;
  };

  // Количества строк 23–56 листа «1» (зеркало compute_rows).
  function bomRows(cols, opts = {}) {
    const totals = Object.create(null);
    Object.keys(cols || {}).forEach((c) => {
      totals[c] = (Number(cols[c].signals) || 0) + (Number(cols[c].reserve) || 0);
    });
    const colSum = (...ranges) => {
      let total = 0;
      ranges.forEach((spec) => {
        const [lo, hiRaw] = String(spec).split(':');
        const hi = hiRaw || lo;
        const loIdx = colIndex(lo);
        const hiIdx = colIndex(hi);
        for (let i = loIdx; i <= hiIdx; i++) total += totals[colName(i)] || 0;
      });
      return total;
    };
    const article = (row) => BOM_ROW_ARTICLES[row];
    const ch = (row, alt) => {
      const key = alt ? `${row}:${alt}` : '';
      const v = alt ? BOM_ROW_CHANNELS_ALT[key] : BOM_ROW_CHANNELS[row];
      return v === undefined ? 1 : v;
    };
    const factor = opts.ctrlPair === 'No' ? 1 : 2;
    // Параметры листа «1» D14–D17 (резерв по группам) и D20 (доля сигналов в PS).
    // По умолчанию — значения книги (1, 1, 1, 1, 0,25), как у build_bom.py.
    const num = (v, dflt) => (v === undefined || v === null || v === '' || !Number.isFinite(Number(v)) ? dflt : Number(v));
    const d14 = num(opts.d14, 1);
    const d15 = num(opts.d15, 1);
    const d16 = num(opts.d16, 1);
    const d17 = num(opts.d17, 1);
    const d20 = num(opts.d20, 0.25);
    const d21 = Math.max(0, Number(opts.cabinets) || 0);
    const namurPerSensor = opts.namurRule === '1bar_2di' ? 2 : 1;
    const out = Object.create(null);
    const physical = colSum('G:AD');
    out[23] = 1;
    out[24] = 1;
    out[26] = factor * roundUp(physical / ch(26));
    out[25] = out[26];
    out[27] = roundUp((d20 * colSum('L:U')) / 4);
    const d31 =
      d14 > 0 && d15 > 0
        ? Math.min(
            Math.max(d14 * roundUp(colSum('L:M') / ch(31, 'rtd')), d14 * roundUp(colSum('K:Q') / ch(31)), 0),
            d15 * roundUp(colSum('R:U') / ch(31, 'ao')),
          )
        : 0;
    const d29 =
      d14 > 0 && d15 > 0
        ? Math.max(
            Math.min(
              roundUp((colSum('G:H') + colSum('I:J') * 2) / ch(29)) * d14,
              roundUp(((colSum('R:U') - (d31 * ch(31, 'ao')) / d14) / ch(29, 'ao')) * d15),
            ),
            0,
          )
        : 0;
    out[28] = d14 > 0 ? Math.max(0, roundUp((colSum('G:H') + colSum('I:J') * 2 - (d29 * ch(29)) / d14) / ch(28)) * d14) : 0;
    out[29] = d29;
    out[30] =
      d14 > 0
        ? Math.max(
            roundUp((colSum('L:M') - (d31 * ch(31, 'rtd')) / d14) / ch(30, 'rtd')),
            roundUp((colSum('K:Q') - (d31 * ch(31)) / d14) / ch(30)),
            0,
          ) * d14
        : 0;
    out[31] = d31;
    out[32] = d15 > 0 ? Math.max(0, roundUp((colSum('R:U') * d15 - (d29 * ch(29, 'ao') + d31 * ch(31, 'ao')) / (d14 || 1)) / ch(32))) : 0;
    out[34] = d16 * roundUp(colSum('Y') / ch(34));
    const diDcSum = namurPerSensor === 2 ? colSum('V:X', 'AC:AD') : colSum('V:X', 'X', 'AC:AD');
    out[35] = d16 * roundUp(diDcSum / ch(35));
    out[36] = d17 * roundUp(colSum('Z') / ch(36));
    out[37] = d17 * roundUp(colSum('AA:AB') / ch(37));
    out[33] = roundUp(
      Math.max(0, out[34] + out[35] - (4 * out[26]) / factor) / ch(33) + Math.max(0, out[36] + out[37] - (4 * out[26]) / factor) / ch(33),
    );
    out[38] = 0;
    out[39] = colSum('AG') ? roundUp(colSum('AG') / ch(39)) : 0;
    out[40] = colSum('AH') ? roundUp(colSum('AH') / ch(40)) : 0;
    out[41] = out[26];
    out[42] = out[26] * 2 + out[33] * (article(33) === 'АРКС400.DIO.32.CLD' ? 2 : 4);
    out[43] = out[26] * 3 + out[35] + out[37] + out[36] + out[34];
    out[44] = roundUp(((out[34] + out[35] + out[36] + out[37]) * 2) / 30) * 30;
    out[45] = out[26] === 0 && d21 === 0 ? 0 : 2 * (out[26] + (d21 - out[26] / factor));
    out[46] = out[45] / 2;
    out[47] = ['P', 'Q', 'R', 'S'].reduce((a, c) => a + roundUp((totals[c] || 0) / ch(47)), 0);
    out[48] = out[47] ? roundUp(out[47] / ch(48)) : 0;
    // Барьеры искробезопасности 49–55.
    const EXI_COLS = {
      49: ['G'],
      50: ['I'],
      51: ['K'],
      52: ['L', 'N', 'P', 'R', 'T'],
      53: ['V', 'AA'],
      54: ['X'],
      55: ['AC'],
    };
    Object.keys(EXI_COLS).forEach((row) => {
      const r = Number(row);
      const sigSum = colSum(...EXI_COLS[r].map((c) => c));
      // Правило 1di_0bar: датчик идёт прямо в DI, искрозащитный барьер не ставится.
      if (!sigSum || (r === 54 && opts.namurRule === '1di_0bar')) {
        out[r] = 0;
        return;
      }
      const channels = ch(r);
      const denom = r === 54 ? Math.max(1, namurPerSensor * channels) : Math.max(1, channels);
      out[r] = roundUp(sigSum / denom);
    });
    out[56] = 1;
    return out;
  }

  // Барьер NAMUR пишется в строку 54 (как C54 у tools/new_job.py), поэтому
  // выбранный артикул подставляется именно в неё.
  function bomRowArticle(row, opts = {}) {
    if (row === 54 && opts.namurBarrier) return String(opts.namurBarrier);
    return BOM_ROW_ARTICLES[row];
  }

  // Расчёт строк листа «1» (23–56) и ЦП по сигналам опросного листа.
  function planColumnsFromSignals(sig, opts = {}) {
    const { cols, summary } = signalColumns(sig, opts);
    const rows = bomRows(cols, opts);
    const shortName = (a) => String(a || '').replace(/^АРКС400\./, '');
    const all = Object.keys(rows)
      .map((r) => {
        const row = Number(r);
        const art = bomRowArticle(row, opts);
        return { row, article: art, name: shortName(art), qty: rows[r] };
      })
      .filter((c) => c.qty > 0)
      .sort((a, b) => a.row - b.row);
    return {
      ctrlPair: opts.ctrlPair === 'No' ? 'No' : 'Yes',
      p410: rows[26] || 0,
      rows,
      cols,
      allColumns: all,
      columns: all.filter((c) => IO_ROW_MAP.has(c.row)),
      totals: {
        ai: summary.ai,
        ao: summary.ao,
        di: summary.di,
        do: summary.do,
        fi: summary.fi,
        namurSensors: summary.namurSensors,
        namurChannels: summary.namurChannels,
        namurBarriers: summary.namurBarriers,
        digital: summary.digital,
        digitalTotal: summary.digitalTotal,
        tagsTotal: summary.tagsTotal,
      },
    };
  }
  // Пустой ввод (нет io в состоянии): значения по умолчанию без строк —
  // форму показывает интерфейс, состояние заполняется первой правкой.
  const createEmptyIo = () => normalizeIo();

  // ---------- Опросный лист (вкладка «Опросный лист») ----------
  // Строки участков как в бумажной форме: количества по типам сигналов. Это вход
  // tools/new_job.py --from-json/--from-csv; проект, спецификацию и ТКП считает
  // Python-конвейер, а вкладка показывает те же количества и выгружает вход.
  const QUESTIONNAIRE_SIGNALS = ['aiTc', 'aiRtd', 'ai420', 'ao', 'di24', 'diNamur', 'di220', 'do24', 'do220', 'fi', 'ethernet'];
  const QUESTIONNAIRE_GROUP_MAX = 40;
  const QUESTIONNAIRE_DEFAULTS = {
    reservePct: 10,
    reserveRounding: 'ceil',
    ctrlPair: 'Yes',
    namurRule: '1bar_2di',
    namurBarrier: 'ЛПА-340-100',
    groups: [],
  };
  // Поля вкладки → канонические ключи tools/new_job.py.
  const QUESTIONNAIRE_KEYS = {
    aiTc: 'ai_tc',
    aiRtd: 'ai_rtd',
    ai420: 'ai_4_20',
    ao: 'ao',
    di24: 'di_24',
    diNamur: 'di_namur',
    di220: 'di_220',
    do24: 'do_24',
    do220: 'do_220',
    fi: 'fi',
    ethernet: 'ethernet',
  };

  const clipped = (value, max) =>
    String(value == null ? '' : value)
      .trim()
      .slice(0, max);

  function normalizeQuestionnaireGroup(src, idx) {
    const s = isPlainObject(src) ? src : {};
    const group = {
      id: clipped(unwrapValue(s.id), 64) || `q${idx + 1}`,
      code: clipped(unwrapValue(s.code), 24) || `U${idx + 1}`,
      name: clipped(unwrapValue(s.name), 80) || `Участок ${idx + 1}`,
      note: clipped(unwrapValue(s.note), 200),
    };
    QUESTIONNAIRE_SIGNALS.forEach((k) => {
      group[k] = toCount(unwrapValue(s[k]), 0);
    });
    return group;
  }

  // Ввод опросного листа из файла/состояния: числа зажаты, строки обрезаны,
  // лишние участки отброшены — вкладка не должна зависнуть на чужом файле.
  function normalizeQuestionnaire(src) {
    const s = isPlainObject(src) ? src : {};
    const reservePct = Number(unwrapValue(s.reservePct));
    const ctrlPair = unwrapValue(s.ctrlPair) === 'No' ? 'No' : 'Yes';
    const rounding = unwrapValue(s.reserveRounding);
    const rule = unwrapValue(s.namurRule);
    const barrier = unwrapValue(s.namurBarrier);
    const seen = new Set();
    const groups = (Array.isArray(s.groups) ? s.groups : [])
      .slice(0, QUESTIONNAIRE_GROUP_MAX)
      .map((g, i) => normalizeQuestionnaireGroup(g, i))
      .map((g) => {
        if (seen.has(g.id)) g.id = `${g.id}-${seen.size + 1}`;
        seen.add(g.id);
        return g;
      });
    return {
      reservePct: Number.isFinite(reservePct) ? Math.min(90, Math.max(0, Math.floor(reservePct))) : QUESTIONNAIRE_DEFAULTS.reservePct,
      reserveRounding: ['ceil', 'round', 'none'].includes(rounding) ? rounding : QUESTIONNAIRE_DEFAULTS.reserveRounding,
      ctrlPair,
      namurRule: ['1bar_2di', '1bar_1di', '1di_0bar'].includes(rule) ? rule : QUESTIONNAIRE_DEFAULTS.namurRule,
      namurBarrier: IO_BARRIER_OPTIONS.includes(barrier) ? barrier : QUESTIONNAIRE_DEFAULTS.namurBarrier,
      groups,
    };
  }

  const newQuestionnaireGroup = (state) => {
    const list = state && state.questionnaire && Array.isArray(state.questionnaire.groups) ? state.questionnaire.groups : [];
    const n = list.length + 1;
    const group = { ...QUESTIONNAIRE_DEFAULTS, id: uid(), code: `U${n}`, name: `Участок ${n}`, note: '' };
    delete group.groups;
    QUESTIONNAIRE_SIGNALS.forEach((k) => {
      group[k] = 0;
    });
    return group;
  };

  // План по участкам: строки 23–56 листа «1» и итоги с резервом (без раскладки).
  function questionnairePlan(state) {
    const q = normalizeQuestionnaire(state && state.questionnaire);
    const opts = {
      reservePercent: q.reservePct,
      reserveRounding: q.reserveRounding,
      namurRule: q.namurRule,
      namurBarrier: q.namurBarrier,
      ctrlPair: q.ctrlPair,
    };
    const groups = q.groups.map((g) => ({
      id: g.id,
      code: g.code,
      name: g.name,
      note: g.note,
      signals: g,
      plan: planColumnsFromSignals(g, opts),
    }));
    const totals = {
      ai: 0,
      ao: 0,
      di: 0,
      do: 0,
      fi: 0,
      namurSensors: 0,
      namurBarriers: 0,
      ethernet: 0,
      p410: 0,
      tags: 0,
    };
    groups.forEach(({ plan, signals }) => {
      totals.ai += plan.totals.ai;
      totals.ao += plan.totals.ao;
      totals.di += plan.totals.di;
      totals.do += plan.totals.do;
      totals.fi += plan.totals.fi;
      totals.namurSensors += plan.totals.namurSensors;
      totals.namurBarriers += plan.totals.namurBarriers;
      totals.ethernet += signals.ethernet;
      totals.p410 += plan.p410;
      totals.tags += plan.totals.tagsTotal;
    });
    return { questionnaire: q, groups, totals };
  }

  // Ячейка CSV опросного листа: разделитель — запятая (формат new_job.py --from-csv).
  const csvCommaCell = (value) => {
    const text = String(value == null ? '' : value);
    return /[",;\n\r]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text;
  };

  // Вход для tools/new_job.py --from-json: тот же формат, что и фикстуры.
  function buildQuestionnaireJson(state) {
    const plan = questionnairePlan(state);
    const meta = (state && state.sections && state.sections.meta) || {};
    const text = (key) => {
      const raw = meta[key] === undefined ? null : unwrapAny(meta[key]);
      return raw === null || raw === undefined ? '' : String(raw);
    };
    const protocols = [];
    if (plan.totals.ethernet > 0) protocols.push('Ethernet');
    const doc = {
      meta: {
        project_code: text('project_code'),
        proposal_number: text('proposal_number'),
        customer: text('customer'),
        object: text('object'),
        date: text('date'),
      },
      defaults: {
        reserve_percent: plan.questionnaire.reservePct,
        reserve_rounding: plan.questionnaire.reserveRounding,
        controller_redundancy: plan.questionnaire.ctrlPair,
        namur_rule: plan.questionnaire.namurRule,
        namur_barrier: plan.questionnaire.namurBarrier,
      },
      digital_protocols_checked: protocols,
      groups: plan.questionnaire.groups.map((g) => {
        const signals = Object.create(null);
        QUESTIONNAIRE_SIGNALS.forEach((k) => {
          if (k === 'ethernet') return;
          if (g[k] > 0) signals[QUESTIONNAIRE_KEYS[k]] = g[k];
        });
        if (g.ethernet > 0) signals.ethernet = g.ethernet;
        const out = { code: g.code, name: g.name, signals };
        if (g.ethernet === 0 && g.note) out.ethernet_note = g.note;
        return out;
      }),
    };
    return JSON.stringify(doc, null, 2);
  }

  // Вход для tools/new_job.py --from-csv (тот же набор колонок, что в шапке).
  function buildQuestionnaireCsv(state) {
    const plan = questionnairePlan(state);
    const header = [
      'code',
      'name',
      'ai_tc',
      'ai_rtd',
      'ai_4_20',
      'ao',
      'di_24',
      'di_namur',
      'di_220',
      'do_24',
      'do_220',
      'fi',
      'ethernet',
      'note',
    ];
    const lines = [header.join(',')];
    plan.questionnaire.groups.forEach((g) => {
      lines.push(
        [g.code, g.name, g.aiTc, g.aiRtd, g.ai420, g.ao, g.di24, g.diNamur, g.di220, g.do24, g.do220, g.fi, g.ethernet, g.note]
          .map(csvCommaCell)
          .join(','),
      );
    });
    return lines.join('\r\n') + '\r\n';
  }

  // Демонстрационный расчёт первого запуска: один шкаф на две пары P410,
  // relays уходят контроллерам и DIO, барьеры — одиночками.
  function createDefaultIo() {
    return {
      railLen: 1800,
      railsPerCab: 8,
      reserve: 0.2,
      ctrlPair: 'Yes',
      p410: 2,
      rows: [
        { row: 27, name: 'PS.4/24', qty: 2 },
        { row: 31, name: 'AIO.1.16/2.CLU2', qty: 1 },
        { row: 33, name: 'DIO.64.CLD', qty: 1 },
        { row: 35, name: 'KDI.8DC24', qty: 8 },
        { row: 37, name: 'KDO.8SR', qty: 6 },
        { row: 52, name: 'ЛПА-310-100', qty: 2 },
      ],
    };
  }

  // Нормализация — неподвижная точка: parse(serialize(x)) == x для
  // нормализованного x. Числа из полей ввода приходят строками.
  function normalizeIo(src) {
    const s = isPlainObject(src) ? src : {};
    const num = (v) => {
      const n = typeof v === 'string' && v.trim() !== '' ? Number(v) : v;
      return typeof n === 'number' && Number.isFinite(n) ? n : null;
    };
    const railLen = num(unwrapValue(s.railLen));
    const reserve = num(unwrapValue(s.reserve));
    const railsPerCab = Number(unwrapValue(s.railsPerCab));
    const ctrlPair = unwrapValue(s.ctrlPair);
    const seen = new Set();
    const rows = [];
    for (const r of Array.isArray(s.rows) ? s.rows : []) {
      if (!isPlainObject(r)) continue;
      const row = Math.floor(Number(unwrapValue(r.row)));
      if (!IO_ROW_MAP.has(row) || seen.has(row)) continue;
      seen.add(row);
      const rawName = unwrapValue(r.name);
      const name = typeof rawName === 'string' && rawName.trim() ? rawName.trim() : IO_ROW_MAP.get(row);
      rows.push({ row, name, qty: toCount(unwrapValue(r.qty), 0) });
    }
    rows.sort((a, b) => a.row - b.row);
    return {
      railLen: railLen !== null && railLen > 0 ? railLen : IO_DEFAULTS.railLen,
      railsPerCab: IO_RAILS.includes(railsPerCab) ? railsPerCab : IO_DEFAULTS.railsPerCab,
      reserve: reserve !== null ? Math.min(0.9, Math.max(0, reserve)) : IO_DEFAULTS.reserve,
      ctrlPair: ctrlPair === 'Yes' ? 'Yes' : 'No',
      p410: toCount(unwrapValue(s.p410), IO_DEFAULTS.p410),
      rows,
    };
  }

  // Новые элементы, которые добавляются кнопками «Добавить …».
  const firstNetId = (state) => (state.netCabs[0] ? state.netCabs[0].id : null);
  const newOpItem = (state) => ({
    ...ITEM_DEFAULTS.opItems,
    id: uid(),
    name: 'АРМ оператора №' + (state.opItems.length + 1),
    target: firstNetId(state),
  });
  const newRack = (state) => ({
    ...ITEM_DEFAULTS.racks,
    id: uid(),
    name: 'Серверная стойка №' + (state.racks.length + 1),
    netTarget: firstNetId(state),
  });
  const newNetCab = (state) => ({
    ...ITEM_DEFAULTS.netCabs,
    id: uid(),
    name: 'Шкаф сетевой ШС-' + pad2(state.netCabs.length + 1),
  });
  const newAutoCab = (state) => ({
    ...ITEM_DEFAULTS.autoCabs,
    id: uid(),
    name: 'Шкаф ША-' + pad2(state.autoCabs.length + 1),
    netTarget: firstNetId(state),
    rs485Target: state.autoCabs[0] ? state.autoCabs[0].id : null,
  });

  // Демонстрационный проект, который открывается при первом запуске.
  function createDefaultState() {
    const net1 = uid();
    const auto = (name, ctrls) => ({
      ...ITEM_DEFAULTS.autoCabs,
      id: uid(),
      name,
      ctrls,
      netTarget: net1,
      di: true,
      dO: true,
      ai: true,
      ao: true,
      rs485: true,
      diN: 32,
      doN: 32,
      aiN: 16,
      aoN: 2,
    });
    const op = (name, type, kvmToPanel) => ({ id: uid(), name, type, link: 'Витая пара', target: net1, kvmToPanel });
    return {
      project: { ...PROJECT_DEFAULTS },
      io: createDefaultIo(),
      opItems: [
        op('АРМ оператора №1', 'АРМ', true),
        op('АРМ оператора №2', 'АРМ', true),
        op('Принтер сетевой', 'Принтер', false),
        op('Панель управления', 'Панель управления', false),
      ],
      racks: [{ id: uid(), name: 'Серверная стойка №1', servers: 3, kvm: true, ntp: true, ups: true, netTarget: net1 }],
      netCabs: [{ id: net1, name: 'Шкаф сетевой ШС-01', switches: 2, fw: 1, cross: 2, external: true, ups: true }],
      autoCabs: [auto('Шкаф ША-01', 2), auto('Шкаф ША-02', 1), auto('Шкаф ША-03', 1)],
    };
  }

  // ---------- Сохранение / загрузка ----------
  const FORMAT = 'structural-scheme';
  // v2: общий файл проекта (сигналы, шкафы, раскладка, спецификация, ТКП),
  // provenance source/status на каждом входном значении, миграция v1 → v2 без потерь.
  const FORMAT_VERSION = 2;
  const STORAGE_KEY = 'structural-scheme:project';
  const STORAGE_BACKUP_KEY = STORAGE_KEY + ':unreadable';
  // Разделы общего файла (meta, signals, cabinets, placement, tkp, …) — только
  // для чтения в интерфейсе и занимают основную часть файла. Автосохранение
  // пишет их отдельно и только когда они сменились, а в STORAGE_KEY держит
  // лишь редактируемую схему: иначе каждый символ перезаписывал бы 1,6 МБ.
  const STORAGE_SECTIONS_KEY = STORAGE_KEY + ':sections';

  const isPlainObject = (v) => v != null && typeof v === 'object' && !Array.isArray(v);
  // Обёртка происхождения: { value, status, source }. Во внутреннем состоянии
  // хранятся «голые» значения, а provenance — отдельной картой по путям,
  // чтобы buildScheme/app.js не менялись и v1-проекты работали как раньше.
  function unwrapValue(v) {
    return isPlainObject(v) && 'value' in v && 'status' in v && 'source' in v ? v.value : v;
  }
  const isProvenance = (v) => isPlainObject(v) && 'status' in v && 'source' in v && 'value' in v;

  function collectProvenance(src, prefix, out) {
    if (Array.isArray(src)) {
      src.forEach((v, i) => collectProvenance(v, `${prefix}.${i}`, out));
    } else if (isPlainObject(src)) {
      if (isProvenance(src)) {
        out[prefix] = { status: src.status, source: src.source };
        return;
      }
      Object.keys(src).forEach((k) => collectProvenance(src[k], prefix ? `${prefix}.${k}` : k, out));
    }
  }

  function wrapFields(obj, prefix, prov) {
    const out = {};
    Object.keys(obj).forEach((k) => {
      const path = `${prefix}.${k}`;
      const pv = prov && Object.prototype.hasOwnProperty.call(prov, path) ? prov[path] : null;
      out[k] = pv ? { value: obj[k], status: pv.status, source: pv.source } : obj[k];
    });
    return out;
  }

  // Объект схемы — редактируемая часть файла: проект, io и списки. Входит и в
  // полный файл ({ ...sections, scheme }), и в автосохранение.
  function schemeObject(state) {
    // blocksPerRow записывается зажатым: даже если поле ввода отредактировано
    // в мусор, файл не получит недопустимое значение (лист не растянется,
    // PNG не выйдет за пределы canvas). Формат задаёт normalizePerRow —
    // тот же, что при загрузке.
    const projectSrc = state.project || PROJECT_DEFAULTS;
    const perRow = projectSrc.blocksPerRow;
    const prov = state.provenance || null;
    const project = wrapFields({ ...projectSrc, blocksPerRow: normalizePerRow(perRow) }, 'project', prov);
    // Отсутствующие списки трактуем как пустые, а не падаем: состояние
    // всегда собирается normalizeState/createDefaultState, но serializeState
    // — публичный API, и частичное состояние не должно ронять сохранение.
    const list = (k) => (Array.isArray(state[k]) ? state[k] : []);
    // Раскладка IO записывается зажатой (нормализованной): автосохранение
    // не должно получить нерабочие параметры из незавершённого ввода.
    // Ключ появляется в файле только если io уже есть в состоянии: полный
    // файл проекта без io восстанавливается байт-в-байт (приёмка E.6),
    // значения подставляет интерфейс при отсутствии.
    const io = state.io === undefined || state.io === null ? null : normalizeIo(state.io);
    const out = { format: FORMAT, version: FORMAT_VERSION, project };
    if (io) {
      if (prov) {
        out.io = wrapFields(io, 'io', prov);
        out.io.rows = io.rows.map((row, i) => wrapFields(row, `io.rows.${i}`, prov));
      } else {
        out.io = io;
      }
    }
    // Опросный лист пишется зажатым (normalizeQuestionnaire) и только если он
    // есть в состоянии: файл чужого проекта без вкладки восстанавливается байт-в-байт.
    if (state.questionnaire !== undefined && state.questionnaire !== null) {
      out.questionnaire = normalizeQuestionnaire(state.questionnaire);
    }
    LIST_KEYS.forEach((k) => {
      out[k] = prov ? list(k).map((it, i) => wrapFields(it, `${k}.${i}`, prov)) : list(k);
    });
    return out;
  }

  function serializeState(state) {
    const scheme = schemeObject(state);
    if (state.sections) {
      // Полный общий файл проекта: разделы (meta, signals, cabinets, placement,
      // specification, tkp, …) сохраняются дословно вместе с source/status.
      return JSON.stringify({ ...state.sections, scheme }, null, 2);
    }
    return JSON.stringify(scheme, null, 2);
  }

  // Только схема, без разделов: её пишет автосохранение на каждый символ.
  function serializeScheme(state) {
    return JSON.stringify(schemeObject(state), null, 2);
  }

  // Для v2 числа autoCabs берутся из cabinets[].signal_totals (Табл. А.2 ТЗ / опросный лист),
  // а не из демонстрационных значений поля.
  function deriveCabinetCounts(raw) {
    const totals = Object.create(null);
    if (!Array.isArray(raw.cabinets)) return totals;
    raw.cabinets.forEach((cab) => {
      const kp = unwrapValue(cab && cab.kp);
      const st = cab && cab.signal_totals;
      if (!kp || !isPlainObject(st)) return;
      // Частичная обёртка {value: N} без status/source — тоже значение, а не
      // мусор: unwrapValue распознаёт только полный provenance и вернул бы
      // объект, из которого toCount сделал бы ноль.
      const get = (k) => unwrapAny(st[k] && st[k].value !== undefined ? st[k] : st[k] || 0);
      if (!totals[kp]) {
        totals[kp] = { diN: toCount(get('di'), 0), doN: toCount(get('do'), 0), aiN: toCount(get('ai'), 0), aoN: toCount(get('ao'), 0) };
      }
    });
    return totals;
  }

  // Поиск кода КП (латиница и кириллица: KP-1, LSU-NOV, У1, СВП-1, Сушка) в id/name шкафа.
  function matchCabinetKp(it, cabCounts) {
    const keys = Object.keys(cabCounts);
    if (!keys.length) return null;
    const hay = `${it.id || ''} ${it.name || ''}`;
    // 1. Точное вхождение ключа КП как отдельного токена или подстроки.
    for (let i = 0; i < keys.length; i++) {
      const kp = keys[i];
      const esc = kp.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      const re = new RegExp(`(?:^|[^A-Za-zА-Яа-яЁё0-9])${esc}(?=$|[^A-Za-zА-Яа-яЁё0-9])`, 'i');
      if (re.test(hay)) return kp;
    }
    // 2. Совместимость с шаблоном «КП-N / KP-N / У-N».
    const tokens = hay.match(/[A-ZА-ЯЁ]+(?:-(?:\d+|NOV))?/gi) || [];
    for (let i = 0; i < tokens.length; i++) {
      const tok = tokens[i];
      if (Object.prototype.hasOwnProperty.call(cabCounts, tok)) return tok;
    }
    return null;
  }

  const unwrapAny = (v) => (isPlainObject(v) && 'value' in v ? v.value : v);

  // Сводная спецификация по всем секциям КП (пустая цена — ручной ввод).
  function buildConsolidatedSpec(sections) {
    const rows = sections && sections.specification && Array.isArray(sections.specification.rows) ? sections.specification.rows : [];
    const map = new Map();
    const order = [];
    rows.forEach((r) => {
      const art = String(unwrapAny(r && r.article) || '').trim();
      if (!art) return;
      const desc = String(unwrapAny(r && r.description) || '').trim();
      const unit = String(unwrapAny(r && r.unit) || 'шт.').trim();
      const qty = Number(unwrapAny(r && r.quantity) || 0);
      const key = `${art}\0${desc}\0${unit}`;
      if (!map.has(key)) {
        map.set(key, { article: art, description: desc, unit, qty: 0, price: '' });
        order.push(key);
      }
      map.get(key).qty += Number.isFinite(qty) ? qty : 0;
    });
    return order.map((k) => map.get(k));
  }

  const csvCell = (v) => {
    const s = v === null || v === undefined ? '' : String(v);
    return /[;"\r\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
  };
  const csvLine = (arr) => arr.map(csvCell).join(';');

  // Экспорт сводки проекта в CSV (UTF-8 BOM, разделитель «;», пустой номер КП и цены).
  function buildProjectSummaryCsv(state) {
    const sec = state.sections || {};
    const v = (obj, key) => (obj && obj[key] !== undefined ? unwrapAny(obj[key]) : '');
    const meta = sec.meta || {};
    const tkp = sec.tkp || {};
    const out = [];
    out.push(csvLine(['Параметр', 'Значение']));
    out.push(csvLine(['Код проекта', v(meta, 'project_code')]));
    out.push(csvLine(['Номер КП (заполнить вручную)', v(meta, 'proposal_number')]));
    out.push(csvLine(['Дата КП (заполнить вручную)', v(meta, 'date')]));
    out.push(csvLine(['Заказчик', v(meta, 'customer')]));
    out.push(csvLine(['Объект', v(meta, 'object')]));
    out.push(csvLine(['Шкафов (G10)', v(tkp, 'G10')]));
    out.push(csvLine(['AI (G12)', v(tkp, 'G12')]));
    out.push(csvLine(['AO (G13)', v(tkp, 'G13')]));
    out.push(csvLine(['DI (G14)', v(tkp, 'G14')]));
    out.push(csvLine(['DO (G15)', v(tkp, 'G15')]));
    out.push(csvLine(['Цифровые (G16)', v(tkp, 'G16')]));
    out.push('');
    out.push(csvLine(['Артикул', 'Наименование оборудования', 'Ед. изм.', 'Количество', 'Цена без НДС, руб. (вручную)']));
    buildConsolidatedSpec(sec).forEach((it) => {
      out.push(csvLine([it.article, it.description, it.unit, it.qty, '']));
    });
    return '\uFEFF' + out.join('\r\n') + '\r\n';
  }

  // Экспорт таблицы сигналов, шкафов и цифровых интерфейсов (включая Ethernet) в CSV.
  function buildSignalsCsv(state) {
    const sec = state.sections || {};
    const cab = Array.isArray(sec.cabinets) ? sec.cabinets : [];
    const dig = sec.digital_interfaces && Array.isArray(sec.digital_interfaces.rows) ? sec.digital_interfaces.rows : [];
    // Первая строка интерфейсов на код КП — как в каталоге: повтор не должен
    // перетирать имя участка и Ethernet, уже показанные в таблице.
    const digByKp = new Map();
    dig.forEach((d) => {
      const kp = String(unwrapAny(d.kp) || '');
      if (!digByKp.has(kp)) digByKp.set(kp, d);
    });
    const v = (obj, key) => (obj && obj[key] !== undefined ? unwrapAny(obj[key]) : '');
    const out = [];
    out.push(
      csvLine([
        'КП',
        'Участок',
        'Шкаф',
        '№',
        'ЦП',
        'Рейки',
        'DI',
        'DO',
        'AI',
        'AO',
        'FI',
        'NAMUR (датчиков)',
        'Ethernet',
        'Profibus DP',
        'Foundation Fieldbus',
        'Modbus RS-232',
        'Modbus RS-485',
        'Примечание / интерфейсы',
      ]),
    );
    const seen = new Set();
    cab.forEach((c) => {
      const kp = String(v(c, 'kp') || '');
      const st = c.signal_totals || {};
      const drow = digByKp.get(kp) || {};
      seen.add(kp);
      out.push(
        csvLine([
          kp,
          c.kp_name || drow.name || kp,
          v(c, 'id'),
          v(c, 'cabinet_no'),
          v(c, 'controller_count'),
          c.rail_count || 0,
          v(st, 'di'),
          v(st, 'do'),
          v(st, 'ai'),
          v(st, 'ao'),
          v(st, 'fi') || 0,
          v(st, 'namur') || 0,
          v(drow, 'ethernet') !== '' ? v(drow, 'ethernet') : v(st, 'ethernet') || 0,
          v(drow, 'profibus') || 0,
          v(drow, 'foundation_fieldbus') || 0,
          v(drow, 'modbus_rs232') || 0,
          v(drow, 'modbus_rs485') || 0,
          drow.note || '',
        ]),
      );
    });
    dig.forEach((d) => {
      const kp = String(v(d, 'kp') || '');
      if (seen.has(kp)) return;
      out.push(
        csvLine([
          kp,
          d.name || kp,
          '',
          '',
          0,
          0,
          0,
          0,
          0,
          0,
          0,
          0,
          v(d, 'ethernet') || 0,
          v(d, 'profibus') || 0,
          v(d, 'foundation_fieldbus') || 0,
          v(d, 'modbus_rs232') || 0,
          v(d, 'modbus_rs485') || 0,
          d.note || '',
        ]),
      );
    });
    return '\uFEFF' + out.join('\r\n') + '\r\n';
  }
  // Перечислимые поля принимают только известные значения: чужой файл может
  // принести «Wi-Fi», пустую строку или «toString» вместо типа связи.
  const ENUM_FIELDS = {
    opItems: { type: OP_TYPES, link: OP_LINKS },
    autoCabs: { uplink: AUTO_UPLINK_OPTIONS },
  };
  // Берёт из src только известные поля с подходящим типом, остальное — из defaults.
  function pickKnown(src, defaults) {
    const out = { ...defaults };
    if (!isPlainObject(src)) return out;
    Object.keys(defaults).forEach((key) => {
      const v = src[key],
        d = defaults[key];
      if (v === undefined) return;
      const ok =
        d === null
          ? v === null || typeof v === 'string'
          : typeof d === 'number'
            ? (typeof v === 'number' && Number.isFinite(v)) || typeof v === 'string'
            : typeof v === typeof d;
      if (ok) out[key] = v;
    });
    return out;
  }

  const readVersion = (value, fallback = 1) => {
    const v = value == null || value === '' ? fallback : value;
    if (typeof v !== 'number' || !Number.isFinite(v)) {
      throw new Error('Файл содержит недопустимую версию проекта.');
    }
    return v;
  };

  function normalizeState(raw) {
    if (!isPlainObject(raw)) throw new Error('Файл не содержит проект структурной схемы.');
    const isMergedFile = raw.format === 'merged-asutp-project' && isPlainObject(raw.scheme);
    if (raw.format !== undefined && raw.format !== FORMAT && !isMergedFile) {
      throw new Error('Файл не является проектом структурной схемы.');
    }
    if (isMergedFile && raw.scheme.format != null && raw.scheme.format !== FORMAT) {
      throw new Error('Вложенная схема имеет неверный формат.');
    }
    // В merged-файле версия обёртки и версия вложенной схемы могут отличаться.
    // Проверяем обе, но данные всегда читаем из scheme: иначе старый merged-v1
    // или файл без version превращается в пустой проект с значениями по умолчанию.
    const outerVersion = isMergedFile ? readVersion(raw.version) : null;
    const nestedVersion = isMergedFile ? readVersion(raw.scheme.version, outerVersion) : null;
    const version = isMergedFile ? Math.max(outerVersion, nestedVersion) : readVersion(raw.version);
    if (version > FORMAT_VERSION) {
      throw new Error('Проект сохранён в более новом формате, обновите приложение.');
    }
    const merged = isMergedFile || version >= 2;
    const src = isMergedFile ? raw.scheme : raw;
    const plain = (obj) => {
      if (!isPlainObject(obj)) return obj;
      const out = Object.create(null);
      Object.keys(obj).forEach((k) => {
        out[k] = unwrapValue(obj[k]);
      });
      return out;
    };
    const state = { project: pickKnown(plain(src.project), PROJECT_DEFAULTS) };
    // Из поля ввода число приходит строкой: сохраняем строку, если в ней было число.
    state.project.blocksPerRow = normalizePerRow(state.project.blocksPerRow);
    // Раскладка IO: отсутствие ключа — не значения по умолчанию, а «ввода
    // не было» (пустую форму показывает интерфейс); файлы с io нормализуются.
    if (src.io !== undefined) state.io = normalizeIo(src.io);
    // Опросный лист: отсутствие ключа — не пустая форма, а «ввода не было».
    if (src.questionnaire !== undefined) state.questionnaire = normalizeQuestionnaire(src.questionnaire);
    const seen = new Set([KVM_PANEL_ID]);
    const cabCounts = merged ? deriveCabinetCounts(raw) : {};
    LIST_KEYS.forEach((k) => {
      const list = Array.isArray(src[k]) ? src[k] : [];
      state[k] = list.filter(isPlainObject).map((item, idx) => {
        const rawItem = plain(item);
        const it = pickKnown(rawItem, ITEM_DEFAULTS[k]);
        // Табл. А.2 — источник только для отсутствующих количеств. Значение,
        // уже записанное в scheme (в том числе правка пользователя), не
        // перетираем: иначе оно молча откатывалось бы при каждом открытии.
        if (merged && k === 'autoCabs' && Object.keys(cabCounts).length) {
          const kp = matchCabinetKp(it, cabCounts);
          if (kp) {
            const cab = cabCounts[kp];
            ['diN', 'doN', 'aiN', 'aoN'].forEach((f) => {
              if (rawItem[f] === undefined) it[f] = cab[f];
            });
          }
        }
        // Пустая строка — законное значение числового поля (пользователь может
        // очистить его в интерфейсе); схему оно не ломает, а в файле остаётся
        // пустым. Остальные числа приводятся к целому в допустимых пределах.
        Object.keys(ITEM_DEFAULTS[k]).forEach((f) => {
          const d = ITEM_DEFAULTS[k][f];
          if (typeof d === 'number' && it[f] !== '') {
            it[f] = toCount(it[f], d);
          }
        });
        // Неизвестное значение перечислимого поля заменяется значением по умолчанию.
        Object.keys(ENUM_FIELDS[k] || {}).forEach((f) => {
          if (!ENUM_FIELDS[k][f].includes(it[f])) it[f] = ITEM_DEFAULTS[k][f];
        });
        if (!it.id || seen.has(it.id)) it.id = uid();
        seen.add(it.id);
        return it;
      });
    });
    if (merged) {
      const prov = Object.create(null);
      collectProvenance(src, '', prov);
      if (Object.keys(prov).length) state.provenance = prov;
      if (isPlainObject(raw.scheme)) {
        const sections = Object.create(null);
        Object.keys(raw).forEach((k) => {
          if (k !== 'scheme') sections[k] = raw[k];
        });
        if (Object.keys(sections).length) state.sections = sections;
      }
    }
    return state;
  }

  function mergedSummary(state) {
    // Пустое количество — не строка для конкатенации: оно не даёт вклад в
    // сводку, а числовые значения из поля ввода суммируются как числа.
    const sum = (key) => state.autoCabs.reduce((a, c) => a + toCount(c && c[key], 0), 0);
    return {
      autoCabs: state.autoCabs.length,
      racks: state.racks.length,
      netCabs: state.netCabs.length,
      opItems: state.opItems.length,
      di: sum('diN'),
      do: sum('doN'),
      ai: sum('aiN'),
      ao: sum('aoN'),
      sections: state.sections ? Object.keys(state.sections).length : 0,
      provenance: state.provenance ? Object.keys(state.provenance).length : 0,
    };
  }

  // Имя общего файла проекта берётся из meta.fileName, если файл полный.
  // Имя файла — как у остальных экспортов (fileNameOf): разделители путей
  // и прочие небезопасные символы заменяются, иначе значение из чужого
  // файла (например, «../../evil») попало бы в download как есть.
  function projectFileName(state) {
    const v = state.sections && state.sections.meta && state.sections.meta.fileName;
    const name = unwrapValue(v) || (state.project && state.project.fileName);
    return fileNameOf({ fileName: name == null || name === '' ? 'structural_scheme' : name });
  }

  function parseState(text) {
    let raw;
    try {
      raw = JSON.parse(text);
    } catch (e) {
      throw new Error('Файл повреждён или не является JSON.', { cause: e });
    }
    return normalizeState(raw);
  }

  // ---------- Цели соединений ----------
  // Ссылки на удалённые элементы не ломают схему: они заменяются первым подходящим.
  function makeResolvers(state) {
    const { project, racks, netCabs, autoCabs } = state;
    const srvTargetIds = new Set([...netCabs.map((c) => c.id), ...racks.map((r) => r.id)]);
    const effTarget = (id, allowPanel) => {
      if (allowPanel && id === KVM_PANEL_ID && project.kvmPanel) return KVM_PANEL_ID;
      if (srvTargetIds.has(id)) return id;
      return netCabs[0] ? netCabs[0].id : racks[0] ? racks[0].id : null;
    };
    const effNet = (id) => (netCabs.some((c) => c.id === id) ? id : netCabs[0] ? netCabs[0].id : null);
    const effAutoTarget = (id, sourceId) => {
      if (id !== sourceId && autoCabs.some((c) => c.id === id)) return id;
      const target = autoCabs.find((c) => c.id !== sourceId);
      return target ? target.id : null;
    };
    return { effTarget, effNet, effAutoTarget };
  }

  // ============================================================
  // ТРАССИРОВКА
  // ============================================================
  // Раздача каналов внутри одной горизонтальной полосы.
  // h: { x1, x2, top:[x...], bot:[x...] } — пролёт и абсциссы вертикалей, подходящих к нему сверху/снизу.
  // Строится граф «кто обязан быть выше кого», затем каналы раздаются без пересечений (где это возможно).
  // Порядок 1 (короткие пролёты раньше) сохраняет геометрию backup. Порядок 2
  // (длинные раньше) берётся, только если уменьшает число каналов. При равенстве
  // всегда выигрывает первый порядок. hard — последняя ступень починки маршрутов.
  function routeBand(hs, { hard = false } = {}) {
    const n = hs.length;
    hs.forEach((h) => {
      h.track = -1;
    });
    if (!n) return 0;
    // Прямые и обратные смежности: soft[i] — кто должен пойти выше при
    // установке i; softRev[j] — для кого j является причиной подняться.
    // Обратные списки позволяют поддерживать счётчики «сколько ещё ждут»
    // за O(1) на установку вместо обхода множеств на каждом шаге. Обратные
    // списки — множества: одно и то же ребро может появиться и по правилу
    // верхних, и по правилу нижних точек, а счётчик не должен уменьшиться дважды.
    const soft = hs.map(() => new Set()),
      must = hs.map(() => new Set());
    const softRev = hs.map(() => new Set()),
      mustRev = hs.map(() => new Set());
    for (let i = 0; i < n; i++)
      for (let j = 0; j < n; j++) {
        if (i === j) continue;
        const A = hs[i],
          B = hs[j],
          inside = (x) => x > A.x1 && x < A.x2;
        if (B.top.some(inside)) {
          soft[i].add(j);
          softRev[j].add(i);
        }
        if (B.bot.some(inside)) {
          soft[j].add(i);
          softRev[i].add(j);
        }
        // Встречные вертикали на конце пролёта: уходящая вверх линия должна
        // быть выше приходящей снизу, иначе их участки у грани совпадут.
        if (hard && A.bot.some((x) => B.top.some((y) => Math.abs(x - y) < 0.5))) {
          must[i].add(j);
          mustRev[j].add(i);
        }
      }
    const spans = hs.map((h) => h.x2 - h.x1);
    const run = (sign) => {
      const track = new Array(n).fill(-1),
        placed = new Array(n).fill(false);
      // Сколько ещё не установлено членов каждого множества: при установке
      // линии уменьшаем счётчики всех, кто её ждёт (обратные списки).
      const mustWait = must.map((s) => s.size),
        softWait = soft.map((s) => s.size);
      // По трекy — отрезки [x1, x2+4] установленных линий: занятость трека
      // проверяется без обхода всех n линий.
      const byTrack = [];
      for (let s = 0; s < n; s++) {
        // Следующая линия: лексикографический порядок [mustWait, softWait,
        // sign*span, индекс]. Сравнение поэлементное, без массива ключа, —
        // порядок идентичен старому (при равенстве побеждает меньший индекс).
        let best = -1,
          bw1 = 0,
          bw2 = 0,
          bsp = 0;
        for (let i = 0; i < n; i++) {
          if (placed[i]) continue;
          const w1 = mustWait[i],
            w2 = softWait[i],
            sp = sign * spans[i];
          if (best < 0 || w1 < bw1 || (w1 === bw1 && (w2 < bw2 || (w2 === bw2 && sp < bsp)))) {
            best = i;
            bw1 = w1;
            bw2 = w2;
            bsp = sp;
          }
        }
        placed[best] = true;
        mustRev[best].forEach((i) => {
          mustWait[i]--;
        });
        softRev[best].forEach((i) => {
          softWait[i]--;
        });
        let t = 0;
        const raise = (j) => {
          if (track[j] >= 0) t = Math.max(t, track[j] + 1);
        };
        soft[best].forEach(raise);
        must[best].forEach(raise);
        const h = hs[best];
        const lo = h.x1,
          hi = h.x2 + 4;
        for (;;) {
          const list = byTrack[t];
          let free = true;
          if (list)
            for (let k = 0; k < list.length; k++) {
              if (!(list[k][1] < lo || list[k][0] > hi)) {
                free = false;
                break;
              }
            }
          if (free) break;
          t++;
        }
        track[best] = t;
        (byTrack[t] = byTrack[t] || []).push([lo, hi]);
      }
      return { track, tracks: Math.max(...track) + 1 };
    };
    const a = run(1);
    // Если первое направление уместилось в одну дорожку, второе не может быть
    // лучше (у любого раскладки не меньше одной дорожки) — второй проход не нужен.
    const b = a.tracks > 1 ? run(-1) : a;
    const best = b.tracks < a.tracks ? b : a;
    hs.forEach((h, i) => {
      h.track = best.track[i];
    });
    return best.tracks;
  }

  // ============================================================
  // РАСКЛАДКА
  // ============================================================
  function layout(state, GAPX, opts = {}) {
    const { project, opItems, racks, netCabs, autoCabs } = state;
    const { effTarget, effNet, effAutoTarget } = makeResolvers(state);
    const perRow = clampPerRow(project.blocksPerRow);
    const hasExternal = netCabs.some((c) => c.external);

    const colStep = BW + GAPX;
    const sidePad = Math.max(GAPX, hasExternal ? 84 : 0);

    // Полоса — горизонтальная область для горизонтальных участков линий:
    // межрядные зазоры внутри уровня ('inner') и коридоры между уровнями ('corridor').
    const mkBand = (id, kind, reserved, last) => ({
      id,
      kind,
      reserved,
      last,
      hs: [],
      tracks: 0,
      y: 0,
      height: 0,
      pad: kind === 'corridor' ? 22 : 12,
    });

    // Уровень: ряды блоков на ОБЩЕЙ сетке колонок. Ширина и высота блока
    // зависят от содержимого: у блока АРМ колонка уже, высота — по числу строк.
    const mkLevel = (key, items, hOf, reserved) => {
      const raw = chunk(items, perRow);
      const cols = Math.max(1, ...raw.map((r) => r.length));
      const blocks = [];
      const rows = raw.map((row, r) => {
        const off = Math.floor((cols - row.length) / 2);
        return row.map((item, c) => {
          const b = {
            id: item.id,
            item,
            kind: item.kind,
            level: key,
            row: r,
            col: off + c,
            w: item.kind === 'item' ? ARM_W : BW,
            h: hOf(item),
            x: 0,
            y: 0,
          };
          blocks.push(b);
          return b;
        });
      });
      return {
        key,
        rows,
        cols,
        blocks,
        nRows: rows.length,
        rowH: rows.map((row) => Math.max(...row.map((b) => b.h))),
        bands: rows.map((_, r) => mkBand(key + ':' + r, 'inner', reserved, r === rows.length - 1)),
        gapRuns: {},
        startX: 0,
        y: 0,
        height: 0,
      };
    };

    const opAll = [
      ...opItems.map((i) => ({ ...i, kind: 'item' })),
      ...(project.kvmPanel ? [{ id: KVM_PANEL_ID, kind: 'panel', name: project.kvmPanelName }] : []),
    ];
    const srvAll = [...racks.map((r) => ({ ...r, kind: 'rack' })), ...netCabs.map((c) => ({ ...c, kind: 'net' }))];
    const autoAll = autoCabs.map((c) => ({ ...c, kind: 'auto' }));

    const linesOf = (item) => blockLines({ kind: item.kind, item }, state);
    const LV = {
      op: mkLevel('op', opAll, (it) => blockHeight(linesOf(it).length), 0),
      srv: mkLevel('srv', srvAll, (it) => blockHeight(linesOf(it).length), 0),
      auto: mkLevel('auto', autoAll, (it) => blockHeight(linesOf(it).length), SIG_H),
    };
    const levels = [LV.op, LV.srv, LV.auto];
    const C1 = mkBand('C1', 'corridor', 0, false); // операторная ↔ серверная
    const C2 = mkBand('C2', 'corridor', 0, false); // серверная ↔ автоматика

    const maxCols = Math.max(...levels.map((L) => L.cols));
    const width = Math.max(880, 2 * (MARGIN + sidePad) + maxCols * colStep - GAPX);
    levels.forEach((L) => {
      L.startX = (width - (L.cols * colStep - GAPX)) / 2;
      // Узкий блок стоит по центру своей колонки: зазоры справа и слева равны.
      L.blocks.forEach((b) => {
        b.x = L.startX + b.col * colStep + (BW - b.w) / 2;
      });
    });
    const titleLines = wrapText(project.title, (width - 2 * MARGIN) / 10.8);
    const subtitleLines = wrapText(project.subtitle, (width - 2 * MARGIN) / 7.2);
    // Позиции и высота шапки считаются один раз, в модели: SVG и Draw.io берут
    // уже готовые значения и рисуют одно и то же. Без заголовка подзаголовок
    // поднимается к верхней кромке; если нет и того и другого, шапка схлопывается
    // до поля листа. При наличии заголовка координаты не меняются (backup).
    const titleY = 30; // базовая линия первой строки заголовка (SVG)
    const subtitleY = titleLines.length ? 52 + (titleLines.length - 1) * 22 : 28;
    const titleH =
      !titleLines.length && !subtitleLines.length
        ? MARGIN
        : titleLines.length
          ? 58 + Math.max(0, titleLines.length - 1) * 22 + (subtitleLines.length ? 24 + (subtitleLines.length - 1) * 16 : 0)
          : 40 + Math.max(0, subtitleLines.length - 1) * 16;
    const blk = Object.create(null);
    levels.forEach((L) =>
      L.blocks.forEach((b) => {
        blk[b.id] = b;
      }),
    );
    const cx = (b) => b.x + b.w / 2;
    const firstNet = LV.srv.blocks.find((b) => b.kind === 'net') || LV.srv.blocks[0] || null;
    const panel = blk[KVM_PANEL_ID] || null;

    // ---- логические связи ----
    const conns = [];
    LV.op.blocks.forEach((b) => {
      if (b.kind !== 'item') return;
      const it = b.item;
      const tId = effTarget(it.target, true);
      const toPanel = tId === KVM_PANEL_ID && !!panel;
      const tgt = toPanel ? panel : blk[tId] || firstNet;
      if (tgt) conns.push({ src: b, tgt, color: COLORS[toPanel ? 'KVM' : it.link] || COLORS['Витая пара'] });
      if (panel && it.kvmToPanel && !toPanel) conns.push({ src: b, tgt: panel, color: COLORS['KVM'] });
    });
    LV.srv.blocks.forEach((b) => {
      if (b.kind !== 'rack') return;
      if (panel && b.item.kvm) conns.push({ src: b, tgt: panel, color: COLORS['KVM'] });
      const t = blk[effNet(b.item.netTarget)];
      if (t) conns.push({ src: b, tgt: t, color: COLORS['Витая пара'] });
    });
    const rs485CabLinks = new Set();
    LV.auto.blocks.forEach((b) => {
      // «Без связи» — шкаф не подключается к сети, только к другому шкафу.
      if (b.item.uplink !== UPLINK_NONE) {
        const t = blk[effNet(b.item.netTarget)];
        if (t) conns.push({ src: b, tgt: t, color: COLORS[b.item.uplink] || COLORS['Витая пара'] });
      }

      if (b.item.rs485Cab) {
        const targetId = effAutoTarget(b.item.rs485Target, b.id);
        const target = blk[targetId];
        const linkKey = target ? JSON.stringify([b.id, target.id].sort()) : null;
        if (target && !rs485CabLinks.has(linkKey)) {
          rs485CabLinks.add(linkKey);
          conns.push({ src: b, tgt: target, color: COLORS['RS-485'], cabLink: true });
        }
      }
    });

    // ---- грани выхода/входа и основная полоса ----
    const ORD = { op: 0, srv: 1, auto: 2 };
    conns.forEach((c) => {
      const S = c.src,
        T = c.tgt;
      c.u = false;
      if (S.level === T.level) {
        const L = LV[S.level];
        if (S.row < T.row) {
          c.sEdge = 'bottom';
          c.tEdge = 'top';
          c.band = L.bands[T.row - 1];
        } else if (S.row > T.row) {
          c.sEdge = 'top';
          c.tEdge = 'bottom';
          c.band = L.bands[T.row];
        } else {
          c.u = true;
          c.sEdge = 'bottom';
          c.tEdge = 'bottom';
          c.band = L.bands[S.row];
        } // U-образная в зазоре под рядом
      } else {
        const down = ORD[S.level] < ORD[T.level];
        c.sEdge = down ? 'bottom' : 'top';
        c.tEdge = down ? 'top' : 'bottom';
        c.band = S.level === 'op' || T.level === 'op' ? C1 : C2;
      }
    });

    // ---- точки выхода: разнос по грани в порядке положения целей ----
    groupBy(conns, (c) => c.src.id + '|' + c.sEdge).forEach((g) => {
      g.sort((a, b) => cx(a.tgt) - cx(b.tgt));
      g.forEach((c, i) => {
        c.sx = cx(c.src) + (i - (g.length - 1) / 2) * EXIT_STEP;
      });
    });
    // RS-485 между шкафами выходит из нижней грани справа после всех стрелок
    // сигналов (см. cabLinkX), а не по центру блока.
    LV.auto.blocks.forEach((b) => {
      const outs = conns.filter((c) => c.cabLink && c.src === b && c.sEdge === 'bottom').sort((a, b2) => cx(a.tgt) - cx(b2.tgt));
      outs.forEach((c, i) => {
        c.sx = cabLinkX(b, 'out', i, outs.length);
      });
    });

    // При починке сдвигается только конец обычной связи, на половину шага
    // выходов и к её собственному горизонтальному участку. Концы RS-485 неприкосновенны.
    const nudged = (c, side, x, b) => {
      const dx = !c.cabLink && opts.nudges && opts.nudges.get(connKey(c) + '|' + side);
      return dx ? Math.min(b.x + b.w - 6, Math.max(b.x + 6, x + dx)) : x;
    };
    conns.forEach((c) => {
      c.sx = nudged(c, 'out', c.sx, c.src);
    });

    // ---- подход от грани блока к полосе: прямой либо через межколоночный зазор ----
    const approach = (c, isSrc, otherX) => {
      const B = isSrc ? c.src : c.tgt,
        O = isSrc ? c.tgt : c.src;
      const edge = isSrc ? c.sEdge : c.tEdge;
      const side = isSrc ? 'out' : 'in';
      // У неприкосновенного конца RS-485 может появиться короткий ортогональный
      // отвод вдоль грани. Сама точка на блоке при этом не меняется.
      const edgeDx = c.cabLink && opts.edgeNudges && opts.edgeNudges.get(connKey(c) + '|' + side);
      const px = (isSrc ? c.sx : c.tx) + (edgeDx || 0);
      const L = LV[B.level];
      let r0, r1; // ряды, которые пересекает вертикаль
      if (B.level === O.level) {
        if (isSrc) {
          r0 = Math.min(B.row, O.row) + 1;
          r1 = Math.max(B.row, O.row) - 1;
        } else {
          r0 = 1;
          r1 = 0;
        }
      } else if (edge === 'bottom') {
        r0 = B.row + 1;
        r1 = L.nRows - 1;
      } else {
        r0 = 0;
        r1 = B.row - 1;
      }
      let len = 0,
        blocked = false;
      for (let r = r0; r <= r1; r++) {
        len++;
        if (L.rows[r].some((o) => o.col === B.col)) blocked = true;
      }
      if (!blocked) return { x: px, run: null, jog: null, edge: !!edgeDx };
      const dir = otherX >= cx(B) ? 'R' : 'L'; // в какую сторону от блока уходим
      const g = dir === 'R' ? B.col + 1 : B.col; // зазор g — между колонками g-1 и g
      const run = { g, side: dir === 'R' ? 'L' : 'R', len, px, ax: cx(B), key: connKey(c) + '|' + side };
      (L.gapRuns[g] = L.gapRuns[g] || []).push(run);
      return { x: px, run, edge: !!edgeDx, jog: edge === 'bottom' ? L.bands[B.row] : L.bands[B.row - 1] };
    };
    const proxyOf = (a) => (a.run ? a.run.ax : a.x);
    const assignSlots = () =>
      levels.forEach((L) =>
        Object.keys(L.gapRuns).forEach((k) => {
          const g = Number(k),
            runs = L.gapRuns[k];
          const gl = L.startX + g * colStep - GAPX;
          const Ls = runs.filter((r) => r.side === 'L').sort((a, b) => a.len - b.len || a.px - b.px);
          const Rs = runs.filter((r) => r.side === 'R').sort((a, b) => a.len - b.len || b.px - a.px);
          Ls.forEach((r, i) => {
            r.ax = gl + SLOT_M + i * SLOT;
          });
          Rs.forEach((r, i) => {
            r.ax = gl + GAPX - SLOT_M - i * SLOT;
          });
          // Последний шанс для вертикалей обхода: сдвигаем только внутреннюю линию,
          // не концы связи. Зазор расширяется, чтобы сохранить поле до блока.
          if (opts.gapNudges)
            runs.forEach((r) => {
              r.ax += opts.gapNudges.get(r.key) || 0;
            });
        }),
      );

    conns.forEach((c) => {
      c.sApp = approach(c, true, cx(c.tgt));
    });
    assignSlots();

    // ---- точки входа: U-образные слева, сквозные по x источника, U-образные справа ----
    groupBy(conns, (c) => c.tgt.id + '|' + c.tEdge).forEach((g) => {
      const T = g[0].tgt,
        tc = cx(T);
      const key = (c) => (c.u ? (cx(c.src) < tc ? 0 : 2) : 1);
      g.sort((a, b) => {
        const ka = key(a),
          kb = key(b);
        if (ka !== kb) return ka - kb;
        return ka === 1 ? proxyOf(a.sApp) - proxyOf(b.sApp) : b.sx - a.sx;
      });
      g.forEach((c, j) => {
        c.tx = T.x + (T.w * (j + 1)) / (g.length + 1);
      });
    });
    // Вход RS-485 между шкафами в нижнюю грань — слева от стрелок, по порядку
    // источников, чтобы линии не пересекались у грани.
    LV.auto.blocks.forEach((b) => {
      const ins = conns.filter((c) => c.cabLink && c.tgt === b && c.tEdge === 'bottom').sort((a, b2) => proxyOf(a.sApp) - proxyOf(b2.sApp));
      ins.forEach((c, i) => {
        c.tx = cabLinkX(b, 'in', i, ins.length);
      });
    });
    conns.forEach((c) => {
      c.tx = nudged(c, 'in', c.tx, c.tgt);
    });
    conns.forEach((c) => {
      c.tApp = approach(c, false, proxyOf(c.sApp));
    });
    assignSlots();

    let needGap = 0;
    levels.forEach((L) =>
      Object.values(L.gapRuns).forEach((runs) => {
        // Ширина зазора считается по фактическим позициям вертикалей: сдвиги
        // обходов уже учтены. L-вертикали нумеруются от левой стенки зазора,
        // R-вертикали — от правой (порядок как в assignSlots); maxL/maxR —
        // самые дальние отступы сторон. Если есть обе стороны, дальняя L-линия
        // и дальняя R-линия обязаны разойтись на SLOT; без сдвигов формула
        // совпадает с прежней 2*SLOT_M + (runs.length-1)*SLOT.
        const off = (r) => (opts.gapNudges && opts.gapNudges.get(r.key)) || 0;
        const Ls = runs.filter((r) => r.side === 'L').sort((a, b) => a.len - b.len || a.px - b.px);
        const Rs = runs.filter((r) => r.side === 'R').sort((a, b) => a.len - b.len || b.px - a.px);
        const maxOf = (list, sgn) => Math.max(0, ...list.map((r, i) => SLOT_M + i * SLOT + sgn * off(r)));
        const maxL = maxOf(Ls, 1),
          maxR = maxOf(Rs, -1);
        needGap = Math.max(needGap, Ls.length && Rs.length ? maxL + maxR + SLOT : Math.max(maxL, maxR) + SLOT_M);
      }),
    );

    // ---- горизонтальные участки → полосы ----
    const mk = (a, b) => ({ x1: Math.min(a, b), x2: Math.max(a, b), top: [], bot: [], track: 0 });
    conns.forEach((c) => {
      const sX = proxyOf(c.sApp),
        tX = proxyOf(c.tApp);
      c.main = mk(sX, tX);
      (c.sEdge === 'bottom' ? c.main.top : c.main.bot).push(sX);
      (c.tEdge === 'top' ? c.main.bot : c.main.top).push(tX);
      c.band.hs.push(c.main);
      if (c.sApp.run) {
        c.sJog = mk(c.sx, sX);
        if (c.sEdge === 'bottom') {
          c.sJog.top.push(c.sx);
          c.sJog.bot.push(sX);
        } else {
          c.sJog.bot.push(c.sx);
          c.sJog.top.push(sX);
        }
        c.sApp.jog.hs.push(c.sJog);
      }
      if (c.tApp.run) {
        c.tJog = mk(tX, c.tx);
        if (c.tEdge === 'top') {
          c.tJog.top.push(tX);
          c.tJog.bot.push(c.tx);
        } else {
          c.tJog.bot.push(tX);
          c.tJog.top.push(c.tx);
        }
        c.tApp.jog.hs.push(c.tJog);
      }
    });
    const allBands = [C1, C2, ...levels.flatMap((L) => L.bands)];
    allBands.forEach((b) => {
      b.tracks = routeBand(b.hs, { hard: !!opts.hard });
    });

    // ---- вертикальная раскладка ----
    const bandH = (b) => {
      const lines = b.tracks ? 2 * b.pad + (b.tracks - 1) * LSTEP : 0;
      if (b.kind === 'corridor') return Math.max(44, lines);
      return b.reserved + Math.max(b.last ? 8 : 18, lines);
    };
    const trackY = (b, t) => b.y + b.reserved + b.pad + t * LSTEP;
    let y = titleH;
    const layoutLevel = (L) => {
      L.y = y;
      let cy = y + HEAD;
      L.rows.forEach((row, r) => {
        row.forEach((b) => {
          b.y = cy;
        });
        cy += L.rowH[r];
        const b = L.bands[r];
        b.y = cy;
        b.height = bandH(b);
        cy += b.height;
      });
      if (!L.nRows) cy += 12;
      L.height = cy + 6 - y;
      y += L.height;
    };
    layoutLevel(LV.op);
    C1.y = y;
    C1.height = bandH(C1);
    y += C1.height;
    layoutLevel(LV.srv);
    C2.y = y;
    C2.height = bandH(C2);
    y += C2.height;
    layoutLevel(LV.auto);

    // ---- точки маршрутов ----
    conns.forEach((c) => {
      const S = c.src,
        T = c.tgt;
      c.sy = c.sEdge === 'bottom' ? S.y + S.h : S.y;
      c.ty = c.tEdge === 'top' ? T.y : T.y + T.h;
      const sX = proxyOf(c.sApp),
        tX = proxyOf(c.tApp);
      const pts = [[c.sx, c.sy]];
      if (c.sApp.edge) pts.push([sX, c.sy]);
      if (c.sApp.run) {
        const jy = trackY(c.sApp.jog, c.sJog.track);
        pts.push([c.sx, jy], [sX, jy]);
      }
      const my = trackY(c.band, c.main.track);
      pts.push([sX, my], [tX, my]);
      if (c.tApp.run) {
        const jy = trackY(c.tApp.jog, c.tJog.track);
        pts.push([tX, jy], [c.tx, jy]);
      }
      if (c.tApp.edge) pts.push([tX, c.ty]);
      pts.push([c.tx, c.ty]);
      c.pts = pts.filter((p, i) => i === 0 || Math.abs(p[0] - pts[i - 1][0]) > 0.01 || Math.abs(p[1] - pts[i - 1][1]) > 0.01);
    });

    // ---- внешняя связь ----
    const ext = LV.srv.blocks
      .filter((b) => b.kind === 'net' && b.item.external)
      .map((b) => {
        const row = LV.srv.rows[b.row];
        const rightmost = row[row.length - 1] === b;
        return {
          b,
          y: b.y + b.h - 12,
          x1: b.x + b.w,
          x2: rightmost ? width - MARGIN + 14 : b.x + b.w + GAPX - 6,
          label: rightmost,
        };
      });

    return {
      width,
      titleH,
      titleY,
      subtitleY,
      titleLines,
      subtitleLines,
      LV,
      levels,
      conns,
      C1,
      C2,
      blk,
      ext,
      needGap,
      gapx: GAPX,
      bottom: y,
    };
  }

  const connKey = (c) => JSON.stringify([c.src.id, c.tgt.id]);

  // Совпавшие отрезки ищем независимо от раздачи каналов. Оракул геометрии тестов
  // живёт отдельно: исправление не должно подменять проверку собственных результатов.
  function lineClashes(conns) {
    const segs = [];
    conns.forEach((c) =>
      c.pts.forEach((p, k) => {
        const q = c.pts[k + 1];
        if (!q || Math.hypot(p[0] - q[0], p[1] - q[1]) <= 0.01) return;
        const horizontal = Math.abs(p[1] - q[1]) < 0.01;
        segs.push({
          c,
          k,
          horizontal,
          fixed: horizontal ? p[1] : p[0],
          lo: horizontal ? Math.min(p[0], q[0]) : Math.min(p[1], q[1]),
          hi: horizontal ? Math.max(p[0], q[0]) : Math.max(p[1], q[1]),
        });
      }),
    );
    const out = [];
    for (let i = 0; i < segs.length; i++)
      for (let j = i + 1; j < segs.length; j++) {
        const A = segs[i],
          B = segs[j];
        if (
          A.c !== B.c &&
          A.horizontal === B.horizontal &&
          Math.abs(A.fixed - B.fixed) < 0.05 &&
          Math.min(A.hi, B.hi) - Math.max(A.lo, B.lo) > 1.5
        )
          out.push([A, B]);
      }
    return out;
  }
  // Оракул чертежа внутри core: близкие параллельные линии, не совпадающие
  // отрезки (ремонт трассировки видит их наравне с точными наложениями).
  // Порог совпадает с оракулом (tests/helpers.js): параллельные линии ближе
  // 1.5 px сливаются визуально при обводке 1.7 px.
  const NEAR = 1.5;
  function nearClashes(conns) {
    const segs = [];
    conns.forEach((c) =>
      c.pts.forEach((p, k) => {
        const q = c.pts[k + 1];
        if (!q || Math.hypot(p[0] - q[0], p[1] - q[1]) <= 0.01) return;
        const horizontal = Math.abs(p[1] - q[1]) < 0.01;
        segs.push({
          c,
          k,
          horizontal,
          fixed: horizontal ? p[1] : p[0],
          lo: horizontal ? Math.min(p[0], q[0]) : Math.min(p[1], q[1]),
          hi: horizontal ? Math.max(p[0], q[0]) : Math.max(p[1], q[1]),
        });
      }),
    );
    const out = [];
    for (let i = 0; i < segs.length; i++)
      for (let j = i + 1; j < segs.length; j++) {
        const A = segs[i],
          B = segs[j];
        if (A.c === B.c || A.horizontal !== B.horizontal) continue;
        const d = Math.abs(A.fixed - B.fixed);
        if (d >= NEAR || d < 0.05) continue;
        if (Math.min(A.hi, B.hi) - Math.max(A.lo, B.lo) > 1.5) out.push([A, B]);
      }
    return out;
  }
  const NUDGE = EXIT_STEP / 2;
  function pickNudge(pair, nudges) {
    if (pair[0].horizontal) return null;
    const end = (s) => {
      const last = s.k === s.c.pts.length - 2,
        first = s.k === 0;
      if (s.c.cabLink || (!last && !first)) return null;
      const key = connKey(s.c) + (last ? '|in' : '|out');
      if (nudges.has(key)) return null; // повторный сдвиг мог бы вернуть старое наложение
      const near = s.c.pts[last ? s.k - 1 : s.k + 2];
      return { key, dx: (near && near[0] < s.fixed ? -1 : 1) * NUDGE, last };
    };
    const ends = pair.map(end).filter(Boolean);
    return ends.find((e) => e.last) || ends[0] || null;
  }
  // Обходы разных уровней могут попасть в одну линию даже после разноса концов.
  // Сдвиг ищем перебором свободных клеток того же зазора: сначала вглубь, клетка
  // за клеткой до самой дальней стенки, затем к своей стенке, но не ближе SLOT/2
  // к ней. Приземление годится, если оно не ближе SLOT/2 к любому соседу;
  // соседи, сдвинутые в этом же проходе, учитываются по новой позиции: model
  // ещё её не содержит. Одиночный сдвиг на клетку вёл себя как «стулья»: каждый
  // ход наносил наложение на соседа, и за 10 проходов каскад не разряжался.
  function pickGapNudge(pair, nudges, model, roundKeys) {
    if (pair[0].horizontal) return null;
    for (const s of pair) {
      for (const [app, _side] of [
        [s.c.sApp, 'out'],
        [s.c.tApp, 'in'],
      ]) {
        if (!app.run || Math.abs(app.run.ax - s.fixed) >= 0.05) continue;
        const key = app.run.key;
        if (nudges.has(key)) continue;
        // Уровень и соседи этого зазора: обходы разных уровней делят одни и
        // те же x, но не видят друг друга — каждый уровень разбирает свой зазор.
        let lvl = null,
          siblings = null;
        for (const L of model.levels) {
          const list = L.gapRuns[app.run.g];
          if (list && list.some((r) => r.key === key)) {
            lvl = L;
            siblings = list;
            break;
          }
        }
        if (!siblings) continue;
        // Позиция соседа: сдвиги этого же прохода — по новой позиции.
        const posOf = (o) => o.ax + (roundKeys && roundKeys.has(o.key) ? nudges.get(o.key) : 0);
        const free = (x) => siblings.every((o) => o === app.run || Math.abs(x - posOf(o)) >= SLOT / 2);
        const dir = app.run.side === 'L' ? 1 : -1;
        // Стенки зазора: левая = правый край блока колонки g-1, правая = левый
        // край блока колонки g. Обход обязан остаться между ними (SLOT/2 запаса).
        const gl = lvl.startX + app.run.g * (BW + model.gapx) - model.gapx;
        const wallLo = gl + SLOT / 2,
          wallHi = gl + model.gapx - SLOT / 2;
        // Номер клетки обхода в своей лестнице — порядок как в assignSlots.
        const list = siblings
          .filter((r) => r.side === app.run.side)
          .sort((a, b) => a.len - b.len || (dir === 1 ? a.px - b.px : b.px - a.px));
        const i = Math.max(
          0,
          list.findIndex((r) => r.key === key),
        );
        for (let k = 1; ; k++) {
          const dx = dir * k * SLOT;
          const x = app.run.ax + dx;
          if (dir === 1 ? x > wallHi : x < wallLo) break;
          if (free(x)) return { key, dx };
        }
        // К своей стенке: клетка i стоит на SLOT_M + i*SLOT от неё, сдвиг к
        // стенке уменьшает этот отступ на |dx|; ближе SLOT/2 — нельзя.
        for (const k of [1, 2]) {
          if (SLOT_M + i * SLOT - k * SLOT < SLOT / 2) continue;
          const x = app.run.ax - dir * k * SLOT;
          if (free(x)) return { key, dx: -dir * k * SLOT };
        }
      }
    }
    return null;
  }
  function pickEdgeNudge(pair, nudges) {
    if (pair[0].horizontal) return null;
    for (const s of pair) {
      if (!s.c.cabLink) continue;
      for (const [app, side, edgeX] of [
        [s.c.sApp, 'out', s.c.sx],
        [s.c.tApp, 'in', s.c.tx],
      ]) {
        if (app.run || Math.abs(app.x - s.fixed) >= 0.05) continue;
        const key = connKey(s.c) + '|' + side;
        if (nudges.has(key)) continue;
        const otherX = side === 'out' ? s.c.tx : s.c.sx;
        const b = side === 'out' ? s.c.src : s.c.tgt;
        const wanted = otherX < edgeX ? -1 : 1;
        // Рядом со стрелками сигнала отвод обязан оставаться в свободном поле
        // грани: 'out' — правее последней стрелки, 'in' — левее первой. Если
        // ±NUDGE не влезает, пробуем противоположную сторону и меньший отход.
        const edge = side === 'out' ? s.c.sEdge : s.c.tEdge;
        const e = cabEdge(b);
        const atSignals = e.hasSignals && edge === 'bottom';
        if (!atSignals) {
          const dx = wanted * NUDGE;
          if (edgeX + dx > b.x + 6 && edgeX + dx < b.x + b.w - 6) return { key, dx };
          continue;
        }
        const lo = side === 'out' ? e.last + 5 : b.x + 4;
        const hi = side === 'out' ? b.x + b.w - 4 : e.first - 5;
        for (const dx of [wanted * NUDGE, -wanted * NUDGE, wanted * 6, -wanted * 6, wanted * 4, -wanted * 4]) {
          const x = edgeX + dx;
          if (x > lo && x < hi) return { key, dx };
        }
      }
    }
    return null;
  }
  function fitGap(state, opts) {
    // Принудительное расширение (застрявшие обходы): зазор должен быть шире
    // не только стартовой клетки, но и рассчитанной needGap — иначе ремонт
    // не может разрядить полный зазор.
    const bump = (opts.gapBump || 0) * SLOT;
    let model,
      gapx = GAP_MIN + bump;
    for (let i = 0; i < 4; i++) {
      model = layout(state, gapx, opts);
      if (model.needGap + bump <= gapx) break;
      gapx = model.needGap + bump;
    }
    return model;
  }
  // Первый проход начинает с геометрии backup. Далее сдвигаем концы совпавших
  // вертикалей; затем строгие ограничения каналов, внутренние линии обходов и,
  // только для RS-485, ортогональный отвод без сдвига конца на блоке.
  // Проходы выбираются лексикографически: сначала меньше точных наложений,
  // затем меньше близких; при равенстве побеждает самый ранний.
  function layoutWithRepair(state) {
    const opts = { nudges: new Map(), gapNudges: new Map(), edgeNudges: new Map(), hard: false };
    let best = null;
    for (let round = 0; round < 10; round++) {
      const model = fitGap(state, opts),
        clashes = lineClashes(model.conns);
      // Ближайшие параллельные линии ремонтируются только когда точных
      // наложений нет: обычный сдвиг конца разводит и близко идущие линии, а
      // трогать чертёж без нужды не хочется.
      const near = !clashes.length ? nearClashes(model.conns) : [];
      const work = clashes.length ? clashes : near;
      // Простая сумма выбрала бы хуже: проход с одним точным наложением (1+0)
      // выиграл бы у прохода без наложений, но с двумя близкими линиями (0+2).
      // Точное наложение нечитально всегда, близкие линии — только при плотной
      // трассировке, поэтому точные наложения весят больше любого числа близких.
      const better = !best || clashes.length < best.c || (clashes.length === best.c && near.length < best.n);
      if (better) best = { model, c: clashes.length, n: near.length };
      if (!work.length) break;
      let changed = false;
      if (round < 4)
        work.forEach((pair) => {
          const nudge = pickNudge(pair, opts.nudges);
          if (nudge) {
            opts.nudges.set(nudge.key, nudge.dx);
            changed = true;
          }
        });
      if (!changed && !opts.hard) {
        opts.hard = true;
        changed = true;
      }
      if (!changed) {
        const roundKeys = new Set();
        work.forEach((pair) => {
          const nudge = pickGapNudge(pair, opts.gapNudges, model, roundKeys);
          if (nudge) {
            opts.gapNudges.set(nudge.key, nudge.dx);
            roundKeys.add(nudge.key);
            changed = true;
          }
        });
        // Если обходы застряли (все концы уже сдвинуты или сдвинуть нечего),
        // расширяем зазор на клетку: следующая итерация fitGap даст вертикалям
        // больше места. Иначе ремонт зацикливается. Считаем только те концы,
        // что участвуют в наложении (их x совпал с линией коллизии): другой
        // конец той же связи может вести обход в соседнем зазоре. Пары без
        // обходов в наложении (прямые входы/выходы на гранях) сюда не
        // считаем: их сдвигает pickEdgeNudge после этого блока.
        const stuckRun = (pair) =>
          pair.some((s) => {
            for (const app of [s.c.sApp, s.c.tApp]) {
              const ax = app.run ? app.run.ax : app.x;
              if (app.run && Math.abs(ax - s.fixed) < 0.05) return true;
            }
            return false;
          });
        if (!changed && (opts.gapBump || 0) < 3 && work.some(stuckRun)) {
          opts.gapBump = (opts.gapBump || 0) + 1;
          changed = true;
        }
      }

      if (!changed)
        work.forEach((pair) => {
          const nudge = pickEdgeNudge(pair, opts.edgeNudges);
          if (nudge) {
            opts.edgeNudges.set(nudge.key, nudge.dx);
            changed = true;
          }
        });
      // Отвод у грани не помог и обходов в зазоре нет — чертёж больше не
      // меняется, дальше крутиться нечему.
      if (!changed) break;
    }
    return best.model;
  }

  // ---------- Описания блоков ----------
  function blockLines(b, state) {
    const it = b.item;
    if (b.kind === 'item') return [it.type];
    if (b.kind === 'panel') return ['KVM-удлинители', `Стоек подключено: ${state.racks.filter((r) => r.kvm).length}`];
    if (b.kind === 'rack') {
      const l = [`Серверов: ${toCount(it.servers, 0)}`];
      if (it.ntp) l.push('Сервер NTP');
      if (it.kvm) l.push('KVM');
      if (it.ups) l.push('ИБП RACK');
      return l;
    }
    if (b.kind === 'net') {
      const l = [`Коммутаторов: ${toCount(it.switches, 0)}`];
      if (it.fw > 0) l.push(`Межсетевых экранов: ${it.fw}`);
      if (it.cross > 0) l.push(`Опт. кроссов: ${it.cross}`);
      if (it.external) l.push('Внешняя связь');
      if (it.ups) l.push('ИБП RACK');
      return l;
    }
    return [`Контроллеров: ${toCount(it.ctrls, 0)}`];
  }

  // ============================================================
  // ПОЛНАЯ МОДЕЛЬ СХЕМЫ
  // ============================================================
  // Единственный источник геометрии и текстов для всех форматов вывода:
  // toSvg() (предпросмотр, SVG, PNG, JPG) и toDrawio() рисуют одну и ту же модель.
  function buildScheme(state) {
    const { project, autoCabs, netCabs } = state;

    // Подбор зазора и починка совпавших вертикалей используют одну модель.
    const M = layoutWithRepair(state);
    const { width, LV, levels, conns, ext } = M;
    const levelX = MARGIN,
      levelW = width - 2 * MARGIN;

    const blocks = levels.flatMap((L) => L.blocks);
    blocks.forEach((b) => {
      b.name = b.item.name;
      b.lines = blockLines(b, state);
      // Заголовок обрезается по ширине блока: у узкого АРМ символов меньше.
      b.nameText = fit(b.name, Math.max(8, Math.floor((b.w - 14) / 6.25)));
      b.fill = b.kind === 'panel' ? '#f1f5f9' : '#ffffff';
    });

    const rooms = [
      { id: 'lvl_op', L: LV.op, name: project.operatorName, fill: LEVEL_FILL.op },
      { id: 'lvl_srv', L: LV.srv, name: project.serverName, fill: LEVEL_FILL.srv },
      { id: 'lvl_auto', L: LV.auto, name: project.autoName, fill: LEVEL_FILL.auto },
    ].map((r) => ({
      id: r.id,
      name: r.name,
      fill: r.fill,
      x: levelX,
      y: r.L.y,
      w: levelW,
      h: r.L.height,
      // Подпись помещения обрезается по ширине помещения: бейдж не должен
      // вылезать за границу, а при пустом имени рисуется без бейджа.
      nameText: fit(r.name, Math.max(8, Math.floor((levelW - 28) / 7.2))),
    }));

    // ---- стрелки сигналов под шкафами автоматики ----
    const signals = [];
    LV.auto.blocks.forEach((b) => {
      const sigs = signalsOf(b.item);
      sigs.forEach((s, i) => {
        signals.push({
          block: b,
          kind: s.k,
          color: COLORS[s.k],
          label: signalLabel(s, project.showSignalCounts),
          exitX: (i + 1) / (sigs.length + 1),
          x: b.x + (b.w * (i + 1)) / (sigs.length + 1),
          y1: b.y + b.h,
          y2: b.y + b.h + SIG_LEN,
        });
      });
    });

    // ---- легенда ----
    const used = new Set();
    conns.forEach((c) => {
      if (NAME_BY_COLOR[c.color]) used.add(NAME_BY_COLOR[c.color]);
    });
    autoCabs.forEach((c) => {
      if (c.rs485) used.add('RS-485');
      if (c.di) used.add('DI');
      if (c.dO) used.add('DO');
      if (c.ai) used.add('AI');
      if (c.ao) used.add('AO');
    });
    if (netCabs.some((c) => c.external)) used.add('Оптика');
    const legendNames = Object.keys(COLORS).filter((k) => used.has(k));
    const legCols = Math.max(1, Math.floor((width - 2 * MARGIN) / LEGEND_ITEM_W));
    const legRows = Math.ceil(legendNames.length / legCols) || 1;
    const legendY = M.bottom + 24;
    const legend = {
      x: levelX,
      y: legendY,
      w: levelW,
      h: 34 + legRows * 24,
      itemW: LEGEND_ITEM_W,
      items: legendNames.map((name, i) => ({
        name,
        color: COLORS[name],
        x: levelX + 14 + (i % legCols) * LEGEND_ITEM_W,
        y: legendY + 36 + Math.floor(i / legCols) * 24,
      })),
    };

    // ---- примечания ----
    const noteLines = project.showNotes ? wrapText(project.notesText, levelW / 6) : [];
    const notesY = legend.y + legend.h + 18;
    const notes = noteLines.length ? { x: levelX, y: notesY, w: levelW, lines: noteLines } : null;
    const height = notesY + (noteLines.length ? 20 + noteLines.length * 16 : 0) + 24;

    return {
      width,
      height,
      title: project.title,
      subtitle: project.subtitle,
      fileName: fileNameOf(project),
      titleLines: M.titleLines,
      subtitleLines: M.subtitleLines,
      titleY: M.titleY,
      subtitleY: M.subtitleY,
      titleH: M.titleH,
      rooms,
      blocks,
      conns,
      ext,
      signals,
      legend,
      notes,
    };
  }

  // ============================================================
  // ВЫВОД В SVG
  // ============================================================
  const esc = (s) =>
    String(s == null ? '' : s)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  const svgAttrs = (attrs) =>
    Object.keys(attrs)
      .filter((k) => attrs[k] !== undefined && attrs[k] !== null && attrs[k] !== false)
      .map((k) => ` ${k}="${esc(attrs[k])}"`)
      .join('');
  const el = (tag, attrs, content) =>
    content === undefined ? `<${tag}${svgAttrs(attrs)}/>` : `<${tag}${svgAttrs(attrs)}>${content}</${tag}>`;
  const txt = (attrs, s) => el('text', attrs, esc(s));

  function toSvg(m) {
    const out = [];
    out.push(el('rect', { x: 0, y: 0, width: m.width, height: m.height, fill: '#ffffff' }));
    m.titleLines.forEach((line, i) =>
      out.push(
        txt(
          { x: m.width / 2, y: m.titleY + i * 22, 'text-anchor': 'middle', 'font-size': 18, 'font-weight': 'bold', fill: '#111827' },
          line,
        ),
      ),
    );
    m.subtitleLines.forEach((line, i) =>
      out.push(txt({ x: m.width / 2, y: m.subtitleY + i * 16, 'text-anchor': 'middle', 'font-size': 12, fill: '#6b7280' }, line)),
    );

    // помещения
    m.rooms.forEach((r) =>
      out.push(
        el('rect', {
          x: r.x,
          y: r.y,
          width: r.w,
          height: r.h,
          rx: 8,
          fill: r.fill,
          stroke: '#94a3b8',
          'stroke-width': 1,
          'stroke-dasharray': '6 4',
        }),
      ),
    );

    // связи
    m.conns.forEach((c) =>
      out.push(
        el('path', {
          d: c.pts.map((p, i) => `${i ? 'L' : 'M'} ${p[0].toFixed(1)} ${p[1].toFixed(1)}`).join(' '),
          stroke: c.color,
          'stroke-width': 1.7,
          fill: 'none',
          'stroke-linejoin': 'round',
        }),
      ),
    );

    // внешняя связь
    const optic = COLORS['Оптика'];
    m.ext.forEach((e) =>
      out.push(
        el(
          'g',
          {},
          [
            el('line', { x1: e.x1, y1: e.y, x2: e.x2, y2: e.y, stroke: optic, 'stroke-width': 1.7, 'stroke-dasharray': '7 4' }),
            el('polygon', { points: `${e.x2},${e.y} ${e.x2 - 8},${e.y - 4} ${e.x2 - 8},${e.y + 4}`, fill: optic }),
            e.label ? txt({ x: e.x2 - 4, y: e.y - 7, 'text-anchor': 'end', 'font-size': 9, fill: optic }, 'Внешняя связь') : '',
          ].join(''),
        ),
      ),
    );

    // блоки
    m.blocks.forEach((b) =>
      out.push(
        el(
          'g',
          {},
          [
            el('rect', { x: b.x, y: b.y, width: b.w, height: b.h, rx: 6, fill: b.fill, stroke: '#334155', 'stroke-width': 1.3 }),
            txt(
              { x: b.x + b.w / 2, y: b.y + 16, 'text-anchor': 'middle', 'font-size': 11, 'font-weight': 'bold', fill: '#111827' },
              b.nameText,
            ),
            el('line', { x1: b.x + 8, y1: b.y + 24, x2: b.x + b.w - 8, y2: b.y + 24, stroke: '#cbd5e1' }),
            ...b.lines.map((t, i) =>
              txt(
                { x: b.x + 12, y: b.y + BLOCK_TEXT_TOP + i * BLOCK_LINE_STEP, 'font-size': 10, fill: '#374151' },
                '• ' + fit(t, Math.max(8, Math.floor((b.w - 25) / 6))),
              ),
            ),
          ].join(''),
        ),
      ),
    );

    // подписи помещений (поверх линий): бейдж не шире помещения, пустое имя — без бейджа
    m.rooms.forEach((r) =>
      out.push(
        el(
          'g',
          {},
          [
            r.nameText
              ? el('rect', {
                  x: r.x + 8,
                  y: r.y + 7,
                  width: Math.min(r.w - 16, r.nameText.length * 7.2 + 12),
                  height: 19,
                  rx: 4,
                  fill: r.fill,
                })
              : '',
            txt({ x: r.x + 14, y: r.y + 21, 'font-size': 12, 'font-weight': 'bold', fill: '#475569' }, r.nameText),
          ].join(''),
        ),
      ),
    );

    // стрелки сигналов
    m.signals.forEach((s) =>
      out.push(
        el(
          'g',
          {},
          [
            el('line', { x1: s.x, y1: s.y1, x2: s.x, y2: s.y2 - 6, stroke: s.color, 'stroke-width': 1.7 }),
            el('polygon', { points: `${s.x},${s.y2} ${s.x - 4},${s.y2 - 7} ${s.x + 4},${s.y2 - 7}`, fill: s.color }),
            txt(
              {
                x: s.x,
                y: s.y2 + 13,
                'text-anchor': 'middle',
                'font-size': 9,
                'font-weight': 'bold',
                fill: s.color,
                stroke: '#ffffff',
                'stroke-width': 3,
                'paint-order': 'stroke',
              },
              s.label,
            ),
          ].join(''),
        ),
      ),
    );

    // легенда
    const lg = m.legend;
    out.push(
      el(
        'g',
        {},
        [
          el('rect', { x: lg.x, y: lg.y, width: lg.w, height: lg.h, rx: 6, fill: '#ffffff', stroke: '#94a3b8' }),
          txt({ x: lg.x + 14, y: lg.y + 18, 'font-size': 11, 'font-weight': 'bold', fill: '#374151' }, 'Условные обозначения:'),
          ...lg.items.map((it) =>
            el(
              'g',
              {},
              [
                el('line', { x1: it.x, y1: it.y, x2: it.x + 30, y2: it.y, stroke: it.color, 'stroke-width': 3 }),
                txt({ x: it.x + 38, y: it.y + 4, 'font-size': 10, fill: '#374151' }, it.name),
              ].join(''),
            ),
          ),
        ].join(''),
      ),
    );

    // примечания
    if (m.notes) {
      const n = m.notes;
      out.push(
        el(
          'g',
          {},
          [
            txt({ x: n.x, y: n.y + 12, 'font-size': 11, 'font-weight': 'bold', fill: '#374151' }, 'Примечания:'),
            ...n.lines.map((t, i) => txt({ x: n.x, y: n.y + 30 + i * 16, 'font-size': 10, fill: '#4b5563' }, t)),
          ].join(''),
        ),
      );
    }

    return el(
      'svg',
      {
        xmlns: 'http://www.w3.org/2000/svg',
        width: m.width,
        height: m.height,
        viewBox: `0 0 ${m.width} ${m.height}`,
        'font-family': 'Arial, Helvetica, sans-serif',
        style: 'background: #fff',
      },
      out.join(''),
    );
  }

  // ============================================================
  // ВЫВОД В DRAW.IO
  // ============================================================
  function toDrawio(m) {
    const xesc = esc;
    const hesc = (s) =>
      String(s == null ? '' : s)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;');
    const R = (n) => Math.round(n);
    const cells = [];
    let eid = 0;

    const vtx = (id, value, x, y, w, h, style) =>
      cells.push(
        `<mxCell id="${xesc(id)}" value="${xesc(value)}" style="${style}" vertex="1" parent="1"><mxGeometry x="${R(x)}" y="${R(y)}" width="${R(w)}" height="${R(h)}" as="geometry"/></mxCell>`,
      );
    const edge = (value, style, attrs, geometry) =>
      cells.push(
        `<mxCell id="e${eid++}" value="${xesc(value)}" style="${style}" edge="1" parent="1"${attrs}><mxGeometry relative="1" as="geometry">${geometry}</mxGeometry></mxCell>`,
      );

    // Пустой заголовок не рисуем: Draw.io показал бы пустую рамку поверх схемы.
    // Без заголовка подзаголовок встаёт на верхнюю кромку (y=8), как в SVG.
    if (m.titleLines.length)
      vtx(
        't1',
        `<b>${m.titleLines.map(hesc).join('<br>')}</b>`,
        MARGIN,
        8,
        m.width - 2 * MARGIN,
        26 + Math.max(0, m.titleLines.length - 1) * 22,
        'text;html=1;whiteSpace=wrap;align=center;verticalAlign=middle;fontSize=18;fontColor=#111827;',
      );
    if (m.subtitleLines.length)
      vtx(
        't2',
        m.subtitleLines.map(hesc).join('<br>'),
        MARGIN,
        m.titleLines.length ? 38 + Math.max(0, m.titleLines.length - 1) * 22 : 8,
        m.width - 2 * MARGIN,
        18 + (m.subtitleLines.length - 1) * 16,
        'text;html=1;whiteSpace=wrap;align=center;verticalAlign=middle;fontSize=12;fontColor=#6b7280;',
      );

    const roomStyle = (f) =>
      `rounded=1;dashed=1;dashPattern=6 4;fillColor=${f};strokeColor=#94a3b8;verticalAlign=top;align=left;spacingLeft=10;spacingTop=2;fontSize=12;fontStyle=1;fontColor=#475569;html=1;`;
    // Подпись помещения — та же обрезанная строка, что и в SVG: одна модель,
    // оба формата. Полное имя с переносом сохраняется только у блоков.
    m.rooms.forEach((r) => vtx(r.id, hesc(r.nameText), r.x, r.y, r.w, r.h, roomStyle(r.fill)));

    const blockVal = (title, lines) =>
      `<b>${hesc(title)}</b><hr size="1"/>` + lines.map((l) => `<div style="text-align:left;">• ${hesc(l)}</div>`).join('');
    const blockStyle = (f) =>
      `rounded=1;whiteSpace=wrap;html=1;fillColor=${f};strokeColor=#334155;verticalAlign=top;align=center;fontSize=10;fontColor=#111827;spacing=4;`;
    // Решение по открытому вопросу роадмапа #1: узкие блоки в Draw.io показывают
    // ПОЛНОЕ имя с переносом (whiteSpace=wrap), а не обрезок SVG — пользователь
    // выбрал «ничего не теряем»; при длинных именах текст может выходить за ячейку.
    m.blocks.forEach((b) => vtx('b_' + b.id, blockVal(b.name, b.lines), b.x, b.y, b.w, b.h, blockStyle(b.fill)));

    m.conns.forEach((c) => {
      const S = c.src,
        T = c.tgt;
      const exitX = ((c.sx - S.x) / S.w).toFixed(3),
        exitY = c.sEdge === 'top' ? 0 : 1;
      const entryX = ((c.tx - T.x) / T.w).toFixed(3),
        entryY = c.tEdge === 'top' ? 0 : 1;
      const inner = c.pts
        .slice(1, -1)
        .map((p) => `<mxPoint x="${R(p[0])}" y="${R(p[1])}"/>`)
        .join('');
      edge(
        '',
        `edgeStyle=orthogonalEdgeStyle;rounded=0;html=1;endArrow=none;strokeWidth=2;strokeColor=${c.color};exitX=${exitX};exitY=${exitY};exitDx=0;exitDy=0;entryX=${entryX};entryY=${entryY};entryDx=0;entryDy=0;`,
        ` source="b_${xesc(S.id)}" target="b_${xesc(T.id)}"`,
        `<Array as="points">${inner}</Array>`,
      );
    });

    const optic = COLORS['Оптика'];
    m.ext.forEach((e) => {
      const exitY = ((e.y - e.b.y) / e.b.h).toFixed(3);
      edge(
        e.label ? 'Внешняя связь' : '',
        `endArrow=block;endFill=1;dashed=1;dashPattern=7 4;html=1;strokeWidth=2;strokeColor=${optic};fontColor=${optic};fontSize=9;verticalAlign=bottom;exitX=1;exitY=${exitY};exitDx=0;exitDy=0;`,
        ` source="b_${xesc(e.b.id)}"`,
        `<mxPoint x="${R(e.x2)}" y="${R(e.y)}" as="targetPoint"/>`,
      );
    });

    m.signals.forEach((s) => {
      edge(
        s.label,
        `endArrow=block;endFill=1;html=1;strokeWidth=2;strokeColor=${s.color};fontColor=${s.color};fontSize=9;fontStyle=1;labelBackgroundColor=#ffffff;verticalAlign=bottom;exitX=${s.exitX.toFixed(3)};exitY=1;exitDx=0;exitDy=0;`,
        ` source="b_${xesc(s.block.id)}"`,
        `<mxPoint x="${R(s.x)}" y="${R(s.y2)}" as="targetPoint"/>`,
      );
    });

    const lg = m.legend;
    vtx(
      'leg',
      '<b>Условные обозначения:</b>',
      lg.x,
      lg.y,
      lg.w,
      lg.h,
      'rounded=1;html=1;fillColor=#ffffff;strokeColor=#94a3b8;verticalAlign=top;align=left;spacingLeft=10;spacingTop=2;fontSize=11;fontColor=#374151;',
    );
    lg.items.forEach((it, i) => {
      vtx(
        'leg_' + i,
        `<font color="${it.color}">▬▬▬</font> ${hesc(it.name)}`,
        it.x,
        it.y - 10,
        lg.itemW - 12,
        20,
        'text;html=1;align=left;verticalAlign=middle;fontSize=10;fontColor=#374151;',
      );
    });

    if (m.notes) {
      const val = '<b>Примечания:</b>' + m.notes.lines.map((t) => `<div>${hesc(t)}</div>`).join('');
      vtx(
        'notes',
        val,
        m.notes.x,
        m.notes.y,
        m.notes.w,
        20 + m.notes.lines.length * 16,
        'text;html=1;whiteSpace=wrap;align=left;verticalAlign=top;fontSize=10;fontColor=#4b5563;',
      );
    }

    return `<mxfile host="app.diagrams.net" agent="scheme-generator" version="1.1"><diagram id="d1" name="Схема"><mxGraphModel dx="800" dy="600" grid="0" gridSize="10" guides="1" tooltips="1" connect="1" arrows="1" fold="1" page="1" pageScale="1" pageWidth="${R(m.width)}" pageHeight="${R(m.height)}" math="0" shadow="0"><root><mxCell id="0"/><mxCell id="1" parent="0"/>${cells.join('')}</root></mxGraphModel></diagram></mxfile>`;
  }

  return {
    COLORS,
    NAME_BY_COLOR,
    OP_TYPES,
    OP_LINKS,
    AUTO_UPLINKS,
    AUTO_UPLINK_OPTIONS,
    UPLINK_NONE,
    KVM_PANEL_ID,
    PROJECT_DEFAULTS,
    ITEM_DEFAULTS,
    FORMAT,
    FORMAT_VERSION,
    STORAGE_KEY,
    STORAGE_BACKUP_KEY,
    STORAGE_SECTIONS_KEY,
    IO_ROWS,
    IO_ROW_LABELS,
    IO_BARRIER_ROWS,
    IO_BARRIER_SET,
    IO_BARRIER_OPTIONS,
    IO_RAILS,
    IO_DEFAULTS,
    applyReserve,
    planColumnsFromSignals,
    bomRows,
    createDefaultIo,
    createEmptyIo,
    normalizeIo,
    deriveCabinetCounts,
    matchCabinetKp,
    buildConsolidatedSpec,
    buildProjectSummaryCsv,
    buildSignalsCsv,
    normalizeQuestionnaire,
    newQuestionnaireGroup,
    questionnairePlan,
    buildQuestionnaireJson,
    buildQuestionnaireCsv,
    QUESTIONNAIRE_DEFAULTS,
    QUESTIONNAIRE_SIGNALS,
    unwrapValue,
    unwrapAny,
    isProvenance,
    projectFileName,
    mergedSummary,
    COUNT_MAX,
    PER_ROW_MAX,
    RASTER_SCALE,
    RASTER_MAX_PIXELS,
    RASTER_MAX_DIM,
    uid,
    fit,
    wrapText,
    pad2,
    toCount,
    clampPerRow,
    rasterScale,
    signalLabel,
    signalsOf,
    fileNameOf,
    routeBand,
    createDefaultState,
    newOpItem,
    newRack,
    newNetCab,
    newAutoCab,
    serializeState,
    serializeScheme,
    normalizeState,
    parseState,
    makeResolvers,
    cabLinkX,
    buildScheme,
    toSvg,
    toDrawio,
  };
});
