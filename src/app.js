/*
 * Интерфейс генератора структурных схем.
 *
 * React 18 без сборки: разметка пишется на htm (tagged templates), а не на JSX,
 * поэтому Babel в браузере не нужен. Вся геометрия и рендер схемы — в src/core.js.
 */
(function () {
  'use strict';
  const { useState, useEffect, useMemo, useReducer, useRef } = React;
  const html = htm.bind(React.createElement);
  const C = window.SchemeCore;
  const P = window.placement; // движок раскладки IO (src/placement.js)
  const CV = window.cabinetView; // рендер внутреннего вида шкафа (src/cabinet-view.js)
  const BPV = window.buPlacementView; // раскладка модулей БУ в шкафу (src/bu-placement-view.js)

  // ---------- Состояние проекта ----------
  // Нечитаемое сохранение не теряется при автосохранении демо-проекта:
  // отдельно откладываем исходный текст и предлагаем скачать его копию.
  function loadInitialState() {
    let saved, sectionsText;
    try {
      saved = window.localStorage.getItem(C.STORAGE_KEY);
      sectionsText = window.localStorage.getItem(C.STORAGE_SECTIONS_KEY);
    } catch (_) {
      return { state: C.createDefaultState(), unreadable: null };
    }
    if (!saved && sectionsText === null) return { state: C.createDefaultState(), unreadable: null };
    // Новый формат: схема лежит в STORAGE_KEY, чтение-только разделы — в
    // STORAGE_SECTIONS_KEY. Старые полные файлы (разделы внутри STORAGE_KEY)
    // остаются рабочими: тогда ключа разделов нет.
    let text = saved,
      storageError = null;
    if (sectionsText !== null) {
      try {
        const savedObject = JSON.parse(saved);
        const isObject = (v) => v !== null && typeof v === 'object' && !Array.isArray(v);
        // Старый полный merged-файл уже содержит разделы. Не складываем его
        // поверх устаревшего ключа sections: иначе проект теряет свои данные.
        const completeMerged =
          isObject(savedObject) &&
          isObject(savedObject.scheme) &&
          (savedObject.format === 'merged-asutp-project' || savedObject.project === undefined);
        if (completeMerged) {
          text = saved;
        } else {
          const sectionsObject = JSON.parse(sectionsText);
          if (!isObject(savedObject) || !isObject(sectionsObject)) throw new Error('Повреждён разделённый проект');
          // format принудительно merged: разделы не должны переопределить его
          // и превратить вложенную схему в невалидный v1-проект.
          text = JSON.stringify({ ...sectionsObject, format: 'merged-asutp-project', scheme: savedObject });
        }
      } catch (e) {
        // Конверт с нераспознаваемым format гарантированно не будет принят как
        // v1-проект. В нём сохраняются оба исходных куска для резервной копии.
        storageError = e;
        text = JSON.stringify({ format: 'structural-scheme:split-storage-backup', saved, sections: sectionsText });
      }
    }
    try {
      return { state: C.parseState(text), unreadable: null };
    } catch (e) {
      console.warn('Не удалось восстановить сохранённый проект:', storageError || e);
      let backedUp = false;
      try {
        window.localStorage.setItem(C.STORAGE_BACKUP_KEY, text);
        backedUp = true;
      } catch (_) {
        /* Копию ещё можно скачать, даже если хранилище заполнено. */
      }
      return { state: C.createDefaultState(), unreadable: { text, reason: (storageError || e).message, backedUp } };
    }
  }

  // Возвращает false при отказе хранилища (квота, приватный режим): вызывающий
  // код показывает это пользователю, а не молчит за пределами консоли.
  // Разделы общего файла не перезаписываются на каждый символ: они чтение-только
  // и меняются только при открытии другого файла, поэтому пишутся один раз.
  // Смена разделов пишет ПОЛНЫЙ файл одной записью: частичный отказ между
  // двумя записями склеил бы разделы нового проекта со старой схемой (или
  // наоборот) — при перезагрузке пользователь бы этого не заметил. Пока
  // разделы не менялись, каждая правка пишет только схему (~60 КБ), а не 1,6 МБ.
  let savedSections = null;
  // Отложенная запись автосохранения: каждая правка планирует одну запись через
  // SAVE_DELAY_MS и отменяет предыдущую — печать не делает синхронный
  // JSON.stringify + localStorage.setItem на каждый символ. Последнее состояние
  // пишется обязательно: flushPendingSave вызывается на pagehide и из тестов
  // (window.__flushSchemeSave), поэтому закрытие вкладки хвост правки не теряет.
  const SAVE_DELAY_MS = 300;
  let saveTimer = null;
  let pendingState = null;
  function saveToStorage(state) {
    try {
      if (state.sections) {
        if (state.sections !== savedSections) {
          window.localStorage.setItem(C.STORAGE_KEY, C.serializeState(state));
          window.localStorage.setItem(C.STORAGE_SECTIONS_KEY, JSON.stringify(state.sections));
          savedSections = state.sections;
        } else {
          window.localStorage.setItem(C.STORAGE_KEY, C.serializeScheme(state));
        }
      } else {
        window.localStorage.removeItem(C.STORAGE_SECTIONS_KEY);
        savedSections = null;
        window.localStorage.setItem(C.STORAGE_KEY, C.serializeState(state));
      }
      return true;
    } catch (e) {
      console.warn('Не удалось сохранить проект в браузере:', e);
      return false;
    }
  }

  function download(blob, name) {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = name;
    // часть браузеров (Firefox) не кликает ссылку вне DOM
    document.body.appendChild(a);
    a.click();
    a.remove();
    // URL освобождаем с запасом: скачивание могло ещё идти
    setTimeout(() => URL.revokeObjectURL(a.href), 10000);
  }

  // ---------- История отмены/возврата ----------
  // История живёт внутри reducer и чистая: React 18 вправе вызывать его дважды.
  // Последовательные правки одного поля (key) сливаются в один шаг отмены —
  // набор текста, зажим значения при потере фокуса; другие правки, добавление
  // и удаление строк — всегда отдельные шаги. Снимки — неизменяемые объекты
  // состояния (все мутации создают новые), копирование не нужно.
  const HISTORY_MAX = 100;
  function historyReducer(h, action) {
    if (action.type === 'change') {
      const next = typeof action.next === 'function' ? action.next(h.state) : action.next;
      if (next === h.state) return h;
      const merge = action.key !== undefined && action.key === h.lastKey && h.past.length > 0;
      return {
        state: next,
        touched: true,
        past: merge ? h.past : [...h.past, h.state].slice(-HISTORY_MAX),
        future: [],
        lastKey: action.key === undefined ? null : action.key,
      };
    }
    if (action.type === 'undo') {
      if (!h.past.length) return h;
      return {
        state: h.past[h.past.length - 1],
        touched: h.touched,
        past: h.past.slice(0, -1),
        future: [h.state, ...h.future].slice(0, HISTORY_MAX),
        lastKey: null,
      };
    }
    if (action.type === 'redo') {
      if (!h.future.length) return h;
      const [next, ...rest] = h.future;
      return {
        state: next,
        touched: h.touched,
        past: [...h.past, h.state].slice(-HISTORY_MAX),
        future: rest,
        lastKey: null,
      };
    }
    return h;
  }

  // ---------- UI-атомы ----------
  const Inp = (p) => html`<input ...${p} className=${'border border-gray-300 rounded px-2 py-1 text-sm w-full ' + (p.className || '')} />`;
  const Num = (p) =>
    html`<input type="number" min="0" max=${C.COUNT_MAX} step="1" ...${p} className="border border-gray-300 rounded px-2 py-1 text-sm w-16" />`;
  const Sel = ({ className, children, ...p }) =>
    html`<select ...${p} className=${'border border-gray-300 rounded px-2 py-1 text-sm ' + (className || 'w-full')}>${children}</select>`;
  const Chk = ({ checked, onChange, ...p }) =>
    html`<input ...${p} type="checkbox" checked=${!!checked} onChange=${onChange} className="w-4 h-4 accent-blue-600" />`;
  const Lbl = ({ label, children }) =>
    html`<label className="block text-xs font-medium text-gray-600"><span className="block mb-1">${label}</span>${children}</label>`;
  const AddBtn = ({ onClick, children }) =>
    html`<button onClick=${onClick} className="flex items-center gap-1 text-sm text-blue-600 hover:text-blue-800 mt-2">＋ ${children}</button>`;
  const DelBtn = ({ onClick, label }) =>
    html`<button onClick=${onClick} aria-label=${label} title="Удалить" className="text-red-500 hover:text-red-700 px-2 font-bold">✕</button>`;
  const Dash = () => html`<span className="text-gray-300 text-xs">—</span>`;
  const options = (list) => list.map((v) => html`<option key=${v}>${v}</option>`);

  const BTN = 'px-3 py-1.5 text-sm text-white rounded ';
  const BTN_EXPORT = BTN + 'bg-emerald-600 hover:bg-emerald-700';
  const BTN_DRAWIO = BTN + 'bg-indigo-600 hover:bg-indigo-700';
  const BTN_FILE = 'px-3 py-1.5 text-sm rounded border border-gray-300 bg-white text-gray-700 hover:bg-gray-50';

  const rowLabel = (item, index, field) => `${item.name || 'Без названия'} (${index + 1}): ${field}`;

  const TABS = [
    ['project', 'Проект'],
    ['op', 'Операторная'],
    ['srv', 'Серверная'],
    ['auto', 'Шкафы автоматики'],
    ['quest', 'Опросный лист'],
    ['io', 'Раскладка IO'],
    ['bu', 'Шкаф БУ'],
    ['summary', 'Сводка проекта'],
  ];

  // Чертёж «1 расположение»: шкафы колонками, рейки — полосы used/capacity
  // (зона P410/коммутаторов уже вычтена из ёмкости движком). Результат — строка
  // SVG, поэтому значения из отчёта экранируем перед
  // dangerouslySetInnerHTML: имя шкафа/стороны может прийти из чужого файла.
  const escapeSvgText = (value) =>
    String(value == null ? '' : value)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&apos;');
  function ioLayoutSvg(out) {
    const rails = out.rails || [];
    if (!rails.length) {
      return (
        '<svg xmlns="http://www.w3.org/2000/svg" width="360" height="40" viewBox="0 0 360 40">' +
        '<text x="8" y="24" font-size="13" fill="#6b7280">Нет реек — расчёт не создал ни одного шкафа.</text></svg>'
      );
    }
    const cabs = new Map();
    for (const r of rails) {
      if (!cabs.has(r.cabinet)) cabs.set(r.cabinet, []);
      cabs.get(r.cabinet).push(r);
    }
    for (const list of cabs.values()) {
      list.sort((a, b) => (a.side === b.side ? a.side_index - b.side_index : a.side === 'F' ? -1 : 1));
    }
    const BAR_W = 280,
      RAIL_H = 14,
      RAIL_GAP = 4,
      CAB_TITLE = 20,
      PAD = 10,
      CAB_GAP = 14;
    const maxCap = Math.max(...rails.map((r) => r.capacity_mm), 1);
    const labelX = 8,
      barX = 44;
    const cabW = labelX + BAR_W + 96 + PAD;
    const parts = [];
    let y = CAB_GAP;
    for (const [cab, list] of cabs) {
      const cabH = CAB_TITLE + list.length * (RAIL_H + RAIL_GAP) + 6;
      parts.push(`<rect x="4" y="${y}" width="${cabW - 8}" height="${cabH}" rx="6" fill="#f9fafb" stroke="#d1d5db"/>`);
      const pos = out.items_per_cabinet && out.items_per_cabinet[String(cab)];
      parts.push(
        `<text x="${labelX}" y="${y + 14}" font-size="12" font-weight="bold" fill="#111827">Шкаф ${escapeSvgText(cab)}` +
          (pos !== undefined ? ` · ${escapeSvgText(pos)} поз.` : '') +
          '</text>',
      );
      let ry = y + CAB_TITLE;
      for (const r of list) {
        const w = Math.max(2, Math.round((BAR_W * r.capacity_mm) / maxCap));
        const fill = Math.max(0, Math.round(w * (r.capacity_mm ? r.used_mm / r.capacity_mm : 0)));
        parts.push(
          `<text x="${labelX}" y="${ry + 11}" font-size="11" fill="#374151">${escapeSvgText(r.side)}${escapeSvgText(r.side_index)}</text>`,
        );
        parts.push(`<rect x="${barX}" y="${ry}" width="${w}" height="${RAIL_H}" rx="2" fill="#e5e7eb" stroke="#9ca3af"/>`);
        if (fill > 0) parts.push(`<rect x="${barX}" y="${ry}" width="${fill}" height="${RAIL_H}" rx="2" fill="#2563eb"/>`);
        parts.push(
          `<text x="${barX + w + 6}" y="${ry + 11}" font-size="11" fill="#374151">` +
            `${Math.round(r.used_mm)}/${Math.round(r.capacity_mm)} мм</text>`,
        );
        ry += RAIL_H + RAIL_GAP;
      }
      y += cabH + CAB_GAP;
    }
    const legend = 'F — фронтальная сторона, B — задняя; синяя заливка — занято от ёмкости рейки.';
    const W = cabW + 8,
      H = y + 26;
    parts.push(`<text x="8" y="${y + 4}" font-size="11" fill="#6b7280">${legend}</text>`);
    return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}">${parts.join('')}</svg>`;
  }

  function SchemeGenerator() {
    const [tab, setTab] = useState('project');
    // Раскладка БУ из файла placement.json; в браузер не сохраняется.
    const [buPlacement, setBuPlacement] = useState(null);
    const [boot] = useState(loadInitialState);
    const [hist, dispatchHistory] = useReducer(historyReducer, boot.state, (initial) => ({
      state: initial,
      past: [],
      future: [],
      lastKey: null,
      touched: false,
    }));
    const state = hist.state;
    // Единственная точка входа изменений: история, слияние шагов и автосохранение
    // привязаны к ней. key сливает последовательные правки одного поля в один шаг.
    const setState = (next, key) => dispatchHistory({ type: 'change', next, key });
    const [unreadable, setUnreadable] = useState(boot.unreadable);
    // Результат последнего расчёта вкладки «Раскладка IO»: {ok, out|message}.
    // Живёт здесь, а не в ioTab — тот вызывается как обычная функция, хуки
    // в нём нарушали бы порядок. Снимок входа ловит устаревший результат.
    const [ioRes, setIoRes] = useState(null);
    const [ioCab, setIoCab] = useState(1);
    // Результат расчёта шкафов по опросному листу (вкладка «Опросный лист»).
    const [questRes, setQuestRes] = useState(null);
    const [ioSig, setIoSig] = useState({
      aiTc: 0,
      aiRtd: 0,
      ai420: 0,
      ao: 0,
      di24: 0,
      diNamur: 0,
      di220: 0,
      do24: 0,
      do220: 0,
      fi: 0,
      reservePct: 10,
      ctrlPair: 'Yes',
      namurBarrier: 'ЛПА-340-100',
    });
    const fileInput = useRef(null);
    const { project, opItems, racks, netCabs, autoCabs } = state;

    // Автосохранение не пишет в хранилище начальное состояние: нечитаемое
    // сохранение не должно затираться демо-проектом, даже если резервная копия
    // не удалась (квота). Первая запись — после явного изменения состояния
    // пользователем (правка формы, «Открыть проект», «Начать заново»).
    // touched остаётся true и после отмены: возврат отмены к демо-проекту —
    // это явное действие пользователя, хранилище должно обновиться.
    const [saveFailed, setSaveFailed] = useState(false);
    const flushPendingSave = () => {
      if (saveTimer !== null) {
        clearTimeout(saveTimer);
        saveTimer = null;
      }
      const next = pendingState;
      pendingState = null;
      if (next) setSaveFailed(!saveToStorage(next));
    };
    useEffect(() => {
      if (!hist.touched && state === boot.state) return;
      pendingState = state;
      if (saveTimer !== null) clearTimeout(saveTimer);
      saveTimer = setTimeout(() => flushPendingSave(), SAVE_DELAY_MS);
    }, [hist.touched, state, boot.state]);
    // Внешний сброс отложенной записи: pagehide (вкладка закрывается) и
    // window.__flushSchemeSave — тесты читают хранилище синхронно и не ждут
    // таймер. Зависимости пустые: setSaveFailed стабилен, мутабельное состояние
    // записи живёт на уровне модуля.
    useEffect(() => {
      window.__flushSchemeSave = flushPendingSave;
      window.addEventListener('pagehide', flushPendingSave);
      return () => {
        window.removeEventListener('pagehide', flushPendingSave);
        if (window.__flushSchemeSave === flushPendingSave) delete window.__flushSchemeSave;
        flushPendingSave();
      };
    }, []);

    // Ctrl+Z / Ctrl+Shift+Z (Cmd на Mac), плюс Ctrl+Y — отмена и возврат.
    // В текстовых полях работает собственная отмена браузера, туда не вмешаемся.
    // Слушатель не зависит от состояния: dispatch стабилен, устаревших замыканий нет.
    useEffect(() => {
      const onKey = (e) => {
        if (!(e.ctrlKey || e.metaKey) || e.altKey) return;
        const k = String(e.key || '').toLowerCase();
        if (k !== 'z' && k !== 'y') return;
        const t = e.target;
        const tag = t && t.tagName;
        if (tag === 'INPUT' || tag === 'TEXTAREA' || (t && t.isContentEditable)) return;
        e.preventDefault();
        dispatchHistory({ type: e.shiftKey || k === 'y' ? 'redo' : 'undo' });
      };
      window.addEventListener('keydown', onKey);
      return () => window.removeEventListener('keydown', onKey);
    }, []);

    // Модель зависит только от проекта и списков: правка io/сводки не должна
    // перестраивать чертёж. Ссылки на срезы стабильны между правками (reducer
    // создаёт новый state через спред, сохраняя неизменные списки).
    const model = useMemo(() => C.buildScheme(state), [project, opItems, racks, netCabs, autoCabs]);
    const svg = useMemo(() => C.toSvg(model), [model]);
    const { effTarget, effNet, effAutoTarget } = C.makeResolvers(state);

    // ---------- Изменение состояния ----------
    const setProject = (patch) =>
      setState((s) => ({ ...s, project: { ...s.project, ...patch } }), 'project:' + Object.keys(patch).sort().join('+'));
    const bindText = (field) => ({ value: project[field], onChange: (e) => setProject({ [field]: e.target.value }) });
    const bindCheck = (field) => ({ checked: project[field], onChange: (e) => setProject({ [field]: e.target.checked }) });
    // Блоков в ряду: во время правки разрешена и пустая строка (пользователь
    // ещё печатает), по потере фокуса значение зажимается в допустимые пределы.
    const blocksPerRowBind = {
      value: project.blocksPerRow,
      onChange: (e) => setProject({ blocksPerRow: e.target.value }),
      onBlur: (e) => setProject({ blocksPerRow: String(C.clampPerRow(e.target.value)) }),
    };
    const upd = (key) => (id, field, value) =>
      setState((s) => ({ ...s, [key]: s[key].map((x) => (x.id === id ? { ...x, [field]: value } : x)) }), key + ':' + id + ':' + field);
    const del = (key) => (id) => setState((s) => ({ ...s, [key]: s[key].filter((x) => x.id !== id) }));
    const add = (key, factory) => () => setState((s) => ({ ...s, [key]: [...s[key], factory(s)] }));
    const updOp = upd('opItems'),
      updRack = upd('racks'),
      updNet = upd('netCabs'),
      updAuto = upd('autoCabs');

    // ---------- Экспорт ----------
    const fname = model.fileName;
    const exportSvg = () => download(new Blob([svg], { type: 'image/svg+xml;charset=utf-8' }), fname + '.svg');
    const exportRaster = (type) => {
      const ext = type === 'image/jpeg' ? '.jpg' : '.png';
      const fail = (why) => alert('Не удалось сохранить ' + ext.slice(1).toUpperCase() + ': ' + why + ' Попробуйте экспорт в SVG.');
      const img = new Image();
      img.onload = () => {
        try {
          const scale = C.rasterScale(model.width, model.height);
          const c = document.createElement('canvas');
          c.width = Math.round(model.width * scale);
          c.height = Math.round(model.height * scale);
          const ctx = c.getContext('2d');
          if (!ctx) {
            fail('браузер не выделил память под картинку.');
            return;
          }
          ctx.fillStyle = '#ffffff';
          ctx.fillRect(0, 0, c.width, c.height);
          ctx.drawImage(img, 0, 0, c.width, c.height);
          const done = (blob) => {
            try {
              if (blob) download(blob, fname + ext);
              else fail('браузер не справился с размером листа.');
            } catch (err) {
              fail(err.message + '.');
            }
          };
          c.toBlob(done, type, 0.95);
        } catch (err) {
          fail(err.message + '.');
        }
      };
      img.onerror = () => fail('браузер не смог разобрать схему.');
      img.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg);
    };
    const exportDrawio = () => download(new Blob([C.toDrawio(model)], { type: 'application/xml' }), fname + '.drawio');

    // ---------- Файл проекта ----------
    // Общий файл проекта сохраняется под именем из meta.fileName вместе со
    // всеми разделами и provenance source/status (FORMAT_VERSION = 2).
    const saveProject = () =>
      download(new Blob([C.serializeState(state)], { type: 'application/json' }), C.projectFileName(state) + '.json');
    const openProject = (e) => {
      const file = e.target.files && e.target.files[0];
      e.target.value = '';
      if (!file) return;
      const reader = new FileReader();
      reader.onload = () => {
        try {
          setState(C.parseState(String(reader.result)));
          // Проект открыт из файла — предупреждение о нечитаемом сохранении
          // больше не актуально (копия под STORAGE_BACKUP_KEY остаётся).
          setUnreadable(null);
          setIoRes(null); // результат расчёта относился к прежним данным
        } catch (err) {
          alert('Не удалось открыть проект: ' + err.message);
        }
      };
      reader.onerror = () => alert('Не удалось прочитать файл: ' + (reader.error ? reader.error.message : 'ошибка чтения'));
      reader.readAsText(file);
    };
    const resetProject = () => {
      if (confirm('Заменить текущий проект демонстрационным примером? Несохранённые в файл изменения будут потеряны.')) {
        setState(C.createDefaultState());
        setUnreadable(null); // явное действие пользователя: баннер больше не актуален
        setIoRes(null);
      }
    };

    // ---------- Выбор целей ----------
    // Пустой список целей виден пользователю: вместо пустого выпадающего списка
    // — поясняющая заглушка (не выбирается, только показывает отсутствие целей).
    const targetSelect = (value, onChange, allowPanel, label) => html`
      <${Sel} value=${value || ''} onChange=${onChange} aria-label=${label}>
        ${!netCabs.length && !racks.length && !(allowPanel && project.kvmPanel) && html`<option value="" disabled>— нет целей —</option>`}
        ${netCabs.map((c, row) => html`<option key=${c.id} value=${c.id}>${c.name}</option>`)}
        ${racks.map((r, row) => html`<option key=${r.id} value=${r.id}>${r.name}</option>`)}
        ${allowPanel && project.kvmPanel && html`<option value=${C.KVM_PANEL_ID}>${project.kvmPanelName}</option>`}
      <//>`;
    const netSelect = (value, onChange, label) => html`
      <${Sel} value=${value || ''} onChange=${onChange} aria-label=${label}>
        ${!netCabs.length && html`<option value="" disabled>— нет сетевых шкафов —</option>`}
        ${netCabs.map((c, row) => html`<option key=${c.id} value=${c.id}>${c.name}</option>`)}
      <//>`;
    const autoTargetSelect = (sourceId, value, onChange, label) => {
      const others = autoCabs.filter((c) => c.id !== sourceId);
      return html`
      <${Sel} value=${effAutoTarget(value, sourceId) || ''} onChange=${onChange} aria-label=${label}>
        ${!others.length && html`<option value="" disabled>— нет шкафов автоматики —</option>`}
        ${others.map((c) => html`<option key=${c.id} value=${c.id}>${c.name}</option>`)}
      <//>`;
    };

    const storageNotice = () =>
      unreadable &&
      html`
      <div role="alert" data-testid="storage-notice"
        className="flex flex-wrap items-center gap-2 mb-4 p-3 rounded border border-gray-300 bg-gray-50 text-sm text-amber-700">
        <span>Сохранённый в браузере проект не открылся: ${unreadable.reason} Показан пример.
          ${unreadable.backedUp ? 'Копия старых данных отложена в браузере.' : 'Копию в браузере сохранить не удалось — скачайте её.'}</span>
        <button onClick=${() => download(new Blob([unreadable.text], { type: 'application/json' }), 'unreadable_project.json')}
          className=${BTN_FILE}>Скачать копию</button>
        <button onClick=${() => setUnreadable(null)} className=${BTN_FILE}>Скрыть</button>
      </div>`;

    // ---------- Вкладки ----------
    const projectTab = () => html`
      <div className="space-y-4">
        <div className="flex flex-wrap items-center gap-2 p-3 bg-gray-50 rounded border border-gray-200">
          <span className="text-sm font-medium mr-2">Файл проекта:</span>
          <button onClick=${saveProject} className=${BTN_FILE}>Сохранить проект</button>
          <button onClick=${() => fileInput.current && fileInput.current.click()} className=${BTN_FILE}>Открыть проект</button>
          <button onClick=${resetProject} className=${BTN_FILE}>Начать заново</button>
          <input ref=${fileInput} type="file" aria-label="Файл проекта" accept=".json,application/json" className="hidden" onChange=${openProject} data-testid="project-file" />
          <span className="text-xs text-gray-500">Изменения автоматически сохраняются в этом браузере.</span>
        </div>
        <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
          <div><${Lbl} label="Название схемы"><${Inp} ...${bindText('title')} /><//></div>
          <div><${Lbl} label="Подзаголовок"><${Inp} ...${bindText('subtitle')} /><//></div>
          <div><${Lbl} label="Имя выходных файлов"><${Inp} ...${bindText('fileName')} /><//></div>
          <div><${Lbl} label="Блоков в одном ряду"><${Num} ...${blocksPerRowBind} min="1" max=${C.PER_ROW_MAX} /><//></div>
          <div><${Lbl} label="Название операторной"><${Inp} ...${bindText('operatorName')} /><//></div>
          <div><${Lbl} label="Название серверной"><${Inp} ...${bindText('serverName')} /><//></div>
          <div><${Lbl} label="Название помещения шкафов автоматики"><${Inp} ...${bindText('autoName')} /><//></div>
          <div className="flex items-center gap-6 pt-4">
            <label className="flex items-center gap-2 text-sm"><${Chk} ...${bindCheck('showNotes')} />Показывать примечания</label>
            <label className="flex items-center gap-2 text-sm"><${Chk} ...${bindCheck('showSignalCounts')} />Показывать количества сигналов</label>
          </div>
          ${
            project.showNotes &&
            html`
            <div className="md:col-span-2"><${Lbl} label="Текст примечаний">
              <textarea ...${bindText('notesText')} className="border border-gray-300 rounded px-2 py-1 text-sm w-full h-20" />
            <//></div>`
          }
        </div>
      </div>`;

    const opTab = () => html`
      <div>
        <div className="flex flex-wrap items-center gap-4 mb-4 p-3 bg-gray-50 rounded border border-gray-200">
          <label className="flex items-center gap-2 text-sm font-medium">
            <${Chk} ...${bindCheck('kvmPanel')} />
            Щит КВМ-удлинителей в операторной
          </label>
          ${
            project.kvmPanel &&
            html`
            <div className="flex items-center gap-2">
              <span className="text-xs text-gray-500">Название:</span>
              <${Inp} className="w-64" aria-label="Название щита КВМ-удлинителей" ...${bindText('kvmPanelName')} />
            </div>`
          }
        </div>
        <div className="overflow-x-auto">
          <div className="min-w-[760px]">
            <div className="grid grid-cols-12 gap-2 text-xs font-semibold text-gray-500 mb-1 px-1">
              <div className="col-span-3">Название</div><div className="col-span-2">Тип</div>
              <div className="col-span-2">Связь</div><div className="col-span-3">Куда</div>
              <div>KVM→щит</div><div></div>
            </div>
            ${opItems.map((it, row) => {
              // Цель — щит КВМ: тип связи не влияет на линию (KVM-удлинитель),
              // поэтому поле «Связь» отключено и показывает KVM; само значение
              // it.link сохраняется и возвращается при смене цели.
              const onPanel = effTarget(it.target, true) === C.KVM_PANEL_ID;
              return html`
              <div key=${it.id} className="grid grid-cols-12 gap-2 items-center mb-1">
                <div className="col-span-3"><${Inp} aria-label=${rowLabel(it, row, 'Название')} value=${it.name} onChange=${(e) => updOp(it.id, 'name', e.target.value)} /></div>
                <div className="col-span-2">
                  <${Sel} aria-label=${rowLabel(it, row, 'Тип')} value=${it.type} onChange=${(e) => updOp(it.id, 'type', e.target.value)}>${options(C.OP_TYPES)}<//>
                </div>
                <div className="col-span-2">
                  ${
                    onPanel
                      ? html`<${Sel} aria-label=${rowLabel(it, row, 'Связь')} value="KVM" disabled><option value="KVM">KVM</option><//>`
                      : html`<${Sel} aria-label=${rowLabel(it, row, 'Связь')} value=${it.link} onChange=${(e) => updOp(it.id, 'link', e.target.value)}>${options(C.OP_LINKS)}<//>`
                  }
                </div>
                <div className="col-span-3">
                  ${targetSelect(effTarget(it.target, true), (e) => updOp(it.id, 'target', e.target.value), true, rowLabel(it, row, 'Куда'))}
                </div>
                <div>
                  ${
                    project.kvmPanel && !onPanel
                      ? html`<${Chk} aria-label=${rowLabel(it, row, 'KVM к щиту')} checked=${it.kvmToPanel} onChange=${(e) => updOp(it.id, 'kvmToPanel', e.target.checked)} />`
                      : html`<${Dash} />`
                  }
                </div>
                <${DelBtn} label=${rowLabel(it, row, 'Удалить')} onClick=${() => del('opItems')(it.id)} />
              </div>`;
            })}
          </div>
        </div>
        <${AddBtn} onClick=${add('opItems', C.newOpItem)}>Добавить<//>
      </div>`;

    const srvTab = () => html`
      <div className="space-y-6">
        <div>
          <h3 className="font-semibold text-sm mb-2">Серверные стойки</h3>
          <div className="overflow-x-auto">
            <div className="min-w-[760px]">
              <div className="grid grid-cols-12 gap-2 text-xs font-semibold text-gray-500 mb-1 px-1">
                <div className="col-span-4">Название</div><div>Серверов</div><div className="col-span-3">Подключение к</div>
                <div>KVM</div><div>NTP</div><div>ИБП</div><div></div>
              </div>
              ${racks.map(
                (r, row) => html`
                <div key=${r.id} className="grid grid-cols-12 gap-2 items-center mb-1">
                  <div className="col-span-4"><${Inp} aria-label=${rowLabel(r, row, 'Название')} value=${r.name} onChange=${(e) => updRack(r.id, 'name', e.target.value)} /></div>
                  <div><${Num} aria-label=${rowLabel(r, row, 'Серверов')} value=${r.servers} onChange=${(e) => updRack(r.id, 'servers', e.target.value === '' ? '' : C.toCount(e.target.value))} /></div>
                  <div className="col-span-3">${netSelect(effNet(r.netTarget), (e) => updRack(r.id, 'netTarget', e.target.value), rowLabel(r, row, 'Подключение к'))}</div>
                  <div><${Chk} aria-label=${rowLabel(r, row, 'KVM')} checked=${r.kvm} title="Стойка подключается к щиту КВМ-удлинителей (вкладка «Операторная»)"
                    onChange=${(e) => updRack(r.id, 'kvm', e.target.checked)} /></div>
                  <div><${Chk} aria-label=${rowLabel(r, row, 'NTP')} checked=${r.ntp} onChange=${(e) => updRack(r.id, 'ntp', e.target.checked)} /></div>
                  <div><${Chk} aria-label=${rowLabel(r, row, 'ИБП')} checked=${r.ups} onChange=${(e) => updRack(r.id, 'ups', e.target.checked)} /></div>
                  <${DelBtn} label=${rowLabel(r, row, 'Удалить')} onClick=${() => del('racks')(r.id)} />
                </div>`,
              )}
            </div>
          </div>
          ${
            !project.kvmPanel &&
            racks.some((r) => r.kvm) &&
            html`
            <p className="text-xs text-amber-700 mt-1">Линия KVM от стойки строится только при включённом «Щите КВМ-удлинителей» — включите его на вкладке «Операторная».</p>`
          }
          <${AddBtn} onClick=${add('racks', C.newRack)}>Добавить стойку<//>
        </div>
        <div>
          <h3 className="font-semibold text-sm mb-2">Сетевые шкафы</h3>
          <div className="overflow-x-auto">
            <div className="min-w-[760px]">
              <div className="grid grid-cols-12 gap-2 text-xs font-semibold text-gray-500 mb-1 px-1">
                <div className="col-span-4">Название</div><div>Комм.</div><div>МЭ</div><div className="col-span-2">Опт. кроссы</div>
                <div className="col-span-2">Внешняя связь</div><div>ИБП</div><div></div>
              </div>
              ${netCabs.map(
                (c, row) => html`
                <div key=${c.id} className="grid grid-cols-12 gap-2 items-center mb-1">
                  <div className="col-span-4"><${Inp} aria-label=${rowLabel(c, row, 'Название')} value=${c.name} onChange=${(e) => updNet(c.id, 'name', e.target.value)} /></div>
                  <div><${Num} aria-label=${rowLabel(c, row, 'Коммутаторов')} value=${c.switches} onChange=${(e) => updNet(c.id, 'switches', e.target.value === '' ? '' : C.toCount(e.target.value))} /></div>
                  <div><${Num} aria-label=${rowLabel(c, row, 'Межсетевых экранов')} value=${c.fw} onChange=${(e) => updNet(c.id, 'fw', e.target.value === '' ? '' : C.toCount(e.target.value))} /></div>
                  <div className="col-span-2"><${Num} aria-label=${rowLabel(c, row, 'Оптических кроссов')} value=${c.cross} onChange=${(e) => updNet(c.id, 'cross', e.target.value === '' ? '' : C.toCount(e.target.value))} /></div>
                  <div className="col-span-2"><${Chk} aria-label=${rowLabel(c, row, 'Внешняя связь')} checked=${c.external} onChange=${(e) => updNet(c.id, 'external', e.target.checked)} /></div>
                  <div><${Chk} aria-label=${rowLabel(c, row, 'ИБП')} checked=${c.ups} onChange=${(e) => updNet(c.id, 'ups', e.target.checked)} /></div>
                  <${DelBtn} label=${rowLabel(c, row, 'Удалить')} onClick=${() => del('netCabs')(c.id)} />
                </div>`,
              )}
            </div>
          </div>
          <${AddBtn} onClick=${add('netCabs', C.newNetCab)}>Добавить сетевой шкаф<//>
        </div>
      </div>`;

    const SIGNAL_FIELDS = [
      ['di', 'diN', 'DI'],
      ['dO', 'doN', 'DO'],
      ['ai', 'aiN', 'AI'],
      ['ao', 'aoN', 'AO'],
    ];
    const autoTab = () => html`
      <div className="overflow-x-auto">
        <div className="flex items-center gap-2 text-xs font-semibold text-gray-500 mb-1 px-1">
          <div className="w-40 shrink-0">Название</div><div className="w-16 shrink-0">Контр.</div>
          <div className="w-28 shrink-0">Связь сверху</div><div className="w-44 shrink-0">Куда</div>
          <div className="w-8 shrink-0">DI</div><div className="w-8 shrink-0">DO</div>
          <div className="w-8 shrink-0">AI</div><div className="w-8 shrink-0">AO</div>
          <div className="w-16 shrink-0">RS-485 вниз</div>
          <div className="w-24 shrink-0">RS-485 между</div><div className="w-44 shrink-0">Связать со шкафом</div><div></div>
        </div>
        ${autoCabs.map(
          (c, row) => html`
          <div key=${c.id} className="flex items-start gap-2 mb-1">
            <div className="w-40 shrink-0"><${Inp} aria-label=${rowLabel(c, row, 'Название')} value=${c.name} onChange=${(e) => updAuto(c.id, 'name', e.target.value)} /></div>
            <div className="w-16 shrink-0"><${Num} aria-label=${rowLabel(c, row, 'Контроллеров')} value=${c.ctrls} onChange=${(e) => updAuto(c.id, 'ctrls', e.target.value === '' ? '' : C.toCount(e.target.value))} /></div>
            <div className="w-28 shrink-0">
              <${Sel} aria-label=${rowLabel(c, row, 'Связь сверху')} value=${c.uplink} onChange=${(e) => updAuto(c.id, 'uplink', e.target.value)}>${options(C.AUTO_UPLINK_OPTIONS)}<//>
            </div>
            <div className="w-44 shrink-0">
              ${
                c.uplink === C.UPLINK_NONE
                  ? html`<${Dash} />`
                  : netSelect(effNet(c.netTarget), (e) => updAuto(c.id, 'netTarget', e.target.value), rowLabel(c, row, 'Куда'))
              }
            </div>
            ${SIGNAL_FIELDS.map(
              ([f, nf, name]) => html`
              <div key=${f} className="w-8 shrink-0 flex flex-col items-start gap-1 pt-1">
                <${Chk} aria-label=${rowLabel(c, row, name)} checked=${c[f]} onChange=${(e) => updAuto(c.id, f, e.target.checked)} />
                ${
                  project.showSignalCounts &&
                  c[f] &&
                  html`
                  <input type="number" aria-label=${rowLabel(c, row, name + ': количество')} min="0" max=${C.COUNT_MAX} step="1" value=${c[nf]} onChange=${(e) => updAuto(c.id, nf, e.target.value === '' ? '' : C.toCount(e.target.value))}
                    className="border border-gray-300 rounded px-1 py-0.5 text-xs w-12" />`
                }
              </div>`,
            )}
            <div className="w-16 shrink-0 pt-1"><${Chk} aria-label=${rowLabel(c, row, 'RS-485 вниз')} checked=${c.rs485} onChange=${(e) => updAuto(c.id, 'rs485', e.target.checked)} /></div>
            <div className="w-24 shrink-0 pt-1">
              <${Chk} aria-label=${rowLabel(c, row, 'RS-485 между шкафами')} checked=${c.rs485Cab} disabled=${autoCabs.length < 2} onChange=${(e) => updAuto(c.id, 'rs485Cab', e.target.checked)} />
            </div>
            <div className="w-44 shrink-0">
              ${
                c.rs485Cab && autoCabs.length > 1
                  ? autoTargetSelect(
                      c.id,
                      c.rs485Target,
                      (e) => updAuto(c.id, 'rs485Target', e.target.value),
                      rowLabel(c, row, 'Связать со шкафом'),
                    )
                  : html`<${Dash} />`
              }
            </div>
            <${DelBtn} label=${rowLabel(c, row, 'Удалить')} onClick=${() => del('autoCabs')(c.id)} />
          </div>`,
        )}
        <${AddBtn} onClick=${add('autoCabs', C.newAutoCab)}>Добавить шкаф<//>
      </div>`;

    // ---------- Вкладка «Раскладка IO» ----------
    // Ввод листа «1», калькулятор по сигналам опросного листа (резерв +10% ceil,
    // NAMUR 1+1) и расчёт DIN-раскладки движком src/placement.js.
    const ioTab = () => {
      const io = state.io || C.createEmptyIo();
      const rowsByRow = new Map(io.rows.map((r) => [r.row, r]));
      const catArticles =
        state.sections && state.sections.catalog && Array.isArray(state.sections.catalog.articles)
          ? state.sections.catalog.articles.length
          : 0;
      const setIo = (patch, key) => {
        setIoRes(null);
        setState((s) => ({ ...s, io: { ...(s.io || C.createEmptyIo()), ...patch } }), key);
      };
      const setIoRow = (row, field, value) => {
        setIoRes(null);
        setState(
          (s) => {
            const cur = s.io || C.createEmptyIo();
            const rows = cur.rows.some((r) => r.row === row)
              ? cur.rows.map((r) => (r.row === row ? { ...r, [field]: value } : r))
              : [...cur.rows, { row, name: (C.IO_ROWS.find((x) => x.row === row) || {}).name || '', qty: 0, [field]: value }];
            return { ...s, io: { ...cur, rows } };
          },
          'io:row:' + row + ':' + field,
        );
      };
      const calcIoWith = (targetIo) => {
        const fail = (code, message) => setIoRes({ ok: false, code, message });
        try {
          if (!(Number(targetIo.railLen) > 0)) return fail(10, 'длина рейки B18 должна быть больше 0');
          const params = { B18: targetIo.railLen, D18: targetIo.railsPerCab, D19: targetIo.reserve, D12: targetIo.ctrlPair };
          const bom = Object.create(null);
          bom['АРКС400.P410'] = targetIo.p410;
          const seenNonBarrier = new Set();
          for (const r of targetIo.rows) {
            if (!(Number(r.qty) > 0)) continue;
            const isBarrierRow = C.IO_BARRIER_SET.has(r.row);
            if (!isBarrierRow && seenNonBarrier.has(r.name)) {
              return fail(null, `наименование «${r.name}» занимает больше одной строки — оставьте его в одной строке`);
            }
            if (!isBarrierRow) seenNonBarrier.add(r.name);
            params['C' + r.row] = r.name;
            if (isBarrierRow) params['D' + r.row] = Number(r.qty);
            bom[r.name] = (bom[r.name] || 0) + Number(r.qty);
          }
          const cat = P.catalogMap(state.sections && state.sections.catalog);
          const out = P.placeControllerPairReport({ params }, bom, cat);
          setIoRes({ ok: true, out, catArticles, snapshot: JSON.stringify(targetIo) });
        } catch (e) {
          fail(typeof e.code === 'number' ? e.code : null, e.message);
        }
      };
      const calcIo = () => calcIoWith(io);
      const fillFromSignals = () => {
        const plan = C.planColumnsFromSignals(ioSig, {
          reservePercent: Number(ioSig.reservePct),
          reserveRounding: 'ceil',
          namurRule: '1bar_2di',
          namurBarrier: ioSig.namurBarrier,
          ctrlPair: ioSig.ctrlPair,
        });
        const nextIo = {
          ...io,
          ctrlPair: plan.ctrlPair,
          p410: plan.p410,
          rows: plan.columns.map((c) => ({ row: c.row, name: c.name, qty: c.qty })),
        };
        setState((s) => ({ ...s, io: nextIo }));
        calcIoWith(nextIo);
      };
      const setSigField = (k) => (e) => setIoSig((prev) => ({ ...prev, [k]: e.target.value === '' ? 0 : Number(e.target.value) }));
      const sigPreview = C.planColumnsFromSignals(ioSig, {
        reservePercent: Number(ioSig.reservePct),
        reserveRounding: 'ceil',
        namurRule: '1bar_2di',
        namurBarrier: ioSig.namurBarrier,
        ctrlPair: ioSig.ctrlPair,
      });
      const stale = ioRes && ioRes.ok && ioRes.snapshot !== JSON.stringify(io);
      const param = (label, control) => html`<${Lbl} label=${label}>${control}<//>`;
      return html`<div data-testid="io-tab">
        <div data-testid="io-signal-calc" className="mb-4 p-3 bg-blue-50 rounded border border-blue-200 space-y-2">
          <div className="text-sm font-semibold text-blue-900">
            Калькулятор по сигналам опросного листа (резерв +${ioSig.reservePct}% ceil, NAMUR: 2 DI + 1 барьер)
          </div>
          <div className="grid grid-cols-3 md:grid-cols-6 gap-2 text-xs">
            ${param('AI ТП', html`<${Num} aria-label="Опросный лист: AI ТП" value=${ioSig.aiTc} onChange=${setSigField('aiTc')} />`)}
            ${param('AI 4–20 мА', html`<${Num} aria-label="Опросный лист: AI 4-20" value=${ioSig.ai420} onChange=${setSigField('ai420')} />`)}
            ${param('AO', html`<${Num} aria-label="Опросный лист: AO" value=${ioSig.ao} onChange=${setSigField('ao')} />`)}
            ${param('DI 24В сух.', html`<${Num} aria-label="Опросный лист: DI 24В" value=${ioSig.di24} onChange=${setSigField('di24')} />`)}
            ${param('NAMUR (Exi)', html`<${Num} aria-label="Опросный лист: NAMUR" value=${ioSig.diNamur} onChange=${setSigField('diNamur')} />`)}
            ${param('DO 24В', html`<${Num} aria-label="Опросный лист: DO 24В" value=${ioSig.do24} onChange=${setSigField('do24')} />`)}
            ${param('DO 220В', html`<${Num} aria-label="Опросный лист: DO 220В" value=${ioSig.do220} onChange=${setSigField('do220')} />`)}
            ${param('FI (част.)', html`<${Num} aria-label="Опросный лист: FI" value=${ioSig.fi} onChange=${setSigField('fi')} />`)}
            ${param(
              'Резерв, %',
              html`<input type="number" min="0" max="90" step="1" aria-label="Резерв сигналов, %" value=${ioSig.reservePct}
                onChange=${setSigField('reservePct')} className="border border-gray-300 rounded px-2 py-1 text-sm w-16" />`,
            )}
            ${param(
              'Резерв ЦП (D12)',
              html`<${Sel} aria-label="Калькулятор: Резерв D12" value=${ioSig.ctrlPair}
                onChange=${(e) => setIoSig((p) => ({ ...p, ctrlPair: e.target.value }))}>
                <option value="Yes">Yes (2× P410)</option><option value="No">No (1× P410)</option><//>`,
            )}
            ${param(
              'Барьер NAMUR',
              html`<${Sel} aria-label="Барьер NAMUR" value=${ioSig.namurBarrier}
                onChange=${(e) => setIoSig((p) => ({ ...p, namurBarrier: e.target.value }))}>
                <option value="ЛПА-340-100">ЛПА-340-100</option><option value="ЛПА-142-101">ЛПА-142-101</option><//>`,
            )}
          </div>
          <div className="flex flex-wrap items-center gap-3 pt-1">
            <button data-testid="io-fill-from-signals" onClick=${fillFromSignals}
              className="px-3 py-1.5 text-xs text-white rounded bg-indigo-600 hover:bg-indigo-700">
              Заполнить BOM по сигналам и рассчитать
            </button>
            <span className="text-xs text-blue-900">
              С резервом: AI ${sigPreview.totals.ai} · AO ${sigPreview.totals.ao} · DI ${sigPreview.totals.di} · DO ${sigPreview.totals.do} · FI ${sigPreview.totals.fi} · Барьеров NAMUR: ${sigPreview.totals.namurBarriers} · P410: ${sigPreview.p410}
            </span>
          </div>
        </div>
        <div className="grid grid-cols-2 md:grid-cols-5 gap-3 p-3 bg-gray-50 rounded border border-gray-200">
          ${param(
            'Длина рейки, мм',
            html`<${Num} aria-label="Длина рейки, мм" value=${io.railLen}
            onChange=${(e) => setIo({ railLen: e.target.value }, 'io:railLen')} />`,
          )}
          ${param(
            'Реек в шкафу',
            html`<${Sel} aria-label="Реек в шкафу" value=${String(io.railsPerCab)}
            onChange=${(e) => setIo({ railsPerCab: e.target.value }, 'io:railsPerCab')}>${options(C.IO_RAILS)}<//>`,
          )}
          ${param(
            'Резерв рейки, доля',
            html`<input type="number" min="0" max="0.9" step="0.01"
            aria-label="Резерв рейки, доля" value=${io.reserve}
            onChange=${(e) => setIo({ reserve: e.target.value }, 'io:reserve')}
            className="border border-gray-300 rounded px-2 py-1 text-sm w-16" />`,
          )}
          ${param(
            'P410, шт',
            html`<${Num} aria-label="P410, шт" value=${io.p410}
            onChange=${(e) => setIo({ p410: e.target.value === '' ? '' : C.toCount(e.target.value) }, 'io:p410')} />`,
          )}
          ${param(
            'Резерв P410 (D12)',
            html`<${Sel} aria-label="Резерв P410" value=${io.ctrlPair}
            onChange=${(e) => setIo({ ctrlPair: e.target.value }, 'io:ctrlPair')}>
            <option value="No">No</option><option value="Yes">Yes</option><//>`,
          )}
        </div>
        <datalist id="io-barrier-options">
          ${C.IO_BARRIER_OPTIONS.map((opt) => html`<option key=${opt} value=${opt} />`)}
        </datalist>
        <div className="overflow-x-auto mt-4">
          <div className="min-w-[680px]">
            <div className="grid grid-cols-12 gap-2 text-xs font-semibold text-gray-500 mb-1 px-1">
              <div className="col-span-2">Строка</div><div className="col-span-6">Наименование (столбец C)</div>
              <div className="col-span-2">Количество</div><div className="col-span-2">Назначение</div>
            </div>
            ${C.IO_ROWS.map(({ row, name: dflt }) => {
              const r = rowsByRow.get(row);
              const qty = r ? r.qty : 0;
              const active = !!r && Number(qty) > 0;
              const isBarrier = C.IO_BARRIER_SET.has(row);
              return html`
              <div key=${row} className=${'grid grid-cols-12 gap-2 items-center mb-1' + (active ? '' : ' opacity-60')}>
                <div className="col-span-2 text-sm font-mono">${row}</div>
                <div className="col-span-6">
                  <${Inp} list=${isBarrier ? 'io-barrier-options' : undefined} aria-label=${'Строка ' + row + ': наименование'}
                  value=${r ? r.name : dflt} onChange=${(e) => setIoRow(row, 'name', e.target.value)} />
                </div>
                <div className="col-span-2"><input type="number" min="0" max=${C.COUNT_MAX} step="1"
                  aria-label=${'Строка ' + row + ': количество'} value=${qty}
                  onChange=${(e) => setIoRow(row, 'qty', e.target.value === '' ? '' : C.toCount(e.target.value))}
                  className="border border-gray-300 rounded px-2 py-1 text-sm w-full" /></div>
                <div className="col-span-2 text-xs text-gray-500">${C.IO_ROW_LABELS[row] || (active ? 'учитывается' : '')}</div>
              </div>`;
            })}
          </div>
        </div>
        <div className="flex flex-wrap items-center gap-3 mt-4">
          <button data-testid="io-calc" onClick=${calcIo}
            className="px-3 py-1.5 text-sm text-white rounded bg-blue-600 hover:bg-blue-700">Рассчитать раскладку</button>
          <span className="text-xs text-gray-500">
            ${
              catArticles
                ? 'Справочник ширин: файл проекта (' + catArticles + ' артикулов)'
                : 'Справочник ширин: встроенный запас; откройте файл проекта для Service'
            }
          </span>
        </div>
        ${stale && html`<div className="mt-3 text-xs text-amber-700">Входные данные изменены — показан результат предыдущего расчёта.</div>`}
        ${
          ioRes &&
          ioRes.ok &&
          html`
          <div data-testid="io-result"
            className="mt-4 p-3 rounded border border-emerald-300 bg-emerald-50 text-sm text-emerald-900 space-y-2">
            <div className="font-medium" data-testid="io-dialog">
              ${ioRes.out.dialog.split(/\r?\n/).map((ln, i) => html`<div key=${i}>${ln}</div>`)}
            </div>
            <div className="text-emerald-800">
              Шкафов: ${ioRes.out.used_cabinets} · Реек: ${ioRes.out.rail_count} ·
              Позиций: ${ioRes.out.total_items} · Контроллеров: ${ioRes.out.controller_count}
            </div>
            <div className="overflow-x-auto bg-white border border-gray-200 rounded p-2"
              data-testid="io-layout" dangerouslySetInnerHTML=${{ __html: ioLayoutSvg(ioRes.out) }} />
            ${
              CV &&
              ioRes.out.used_cabinets > 0 &&
              (() => {
                const cabList = CV.renderCabinetList(ioRes.out);
                const activeCab = cabList.some((c) => c.cabinet === ioCab) ? ioCab : cabList[0].cabinet;
                const cabSvg = CV.renderCabinetSvg(ioRes.out, { cabinet: activeCab });
                const downloadCabSvg = () => {
                  const blob = new Blob([cabSvg], { type: 'image/svg+xml;charset=utf-8' });
                  const url = URL.createObjectURL(blob);
                  const a = document.createElement('a');
                  a.href = url;
                  a.download = `cabinet-${activeCab}.svg`;
                  a.click();
                  setTimeout(() => URL.revokeObjectURL(url), 1000);
                };
                return html`
                  <div className="mt-3 space-y-2" data-testid="io-cabinet-view">
                    <div className="flex flex-wrap items-center gap-2">
                      <span className="text-xs font-medium text-emerald-900">Компоновка шкафа:</span>
                      ${cabList.map(
                        (c) => html`
                        <button key=${c.cabinet} type="button" onClick=${() => setIoCab(c.cabinet)}
                          className=${
                            'px-2.5 py-1 text-xs rounded border ' +
                            (c.cabinet === activeCab
                              ? 'bg-emerald-700 text-white border-emerald-700'
                              : 'bg-white text-emerald-900 border-emerald-300 hover:bg-emerald-100')
                          }>
                          ШК ${c.cabinet} (${c.itemCount})
                        </button>`,
                      )}
                      <button type="button" onClick=${downloadCabSvg}
                        className="ml-auto px-2.5 py-1 text-xs rounded border border-emerald-400 bg-white text-emerald-900 hover:bg-emerald-100">
                        ⬇ SVG шкафа
                      </button>
                    </div>
                    <div className="overflow-x-auto bg-white border border-gray-200 rounded p-2"
                      dangerouslySetInnerHTML=${{ __html: cabSvg }} />
                  </div>`;
              })()
            }
          </div>`
        }
        ${
          ioRes &&
          !ioRes.ok &&
          html`
          <div data-testid="io-error" role="alert"
            className="mt-4 p-3 rounded border border-red-300 bg-red-50 text-sm text-red-700">
            <div className="font-medium">Ошибка конфигуратора${ioRes.code !== null ? ' (код ' + ioRes.code + ')' : ''}: ${ioRes.message}</div>
            ${ioRes.code !== null && P.IO_ERRORS[ioRes.code] && html`<div className="text-red-600 mt-1">${P.IO_ERRORS[ioRes.code]}</div>`}
          </div>`
        }
      </div>`;
    };

    // ---------- Вкладка «Опросный лист» ----------
    // Строки участков как в бумажном опросном листе. Количества сигналов дают
    // строки листа «1» (23–56) и DIN-раскладку по каждому участку; выгрузка —
    // вход в JSON/CSV для дальнейшего конвейера проект → спецификация → Excel/Word.
    const questionnaireTab = () => {
      const q = state.questionnaire ? C.normalizeQuestionnaire(state.questionnaire) : null;
      const plan = C.questionnairePlan({ ...state, questionnaire: q || { groups: [] } });
      const setQuest = (patch, key) => {
        setQuestRes(null);
        setState(
          (s) => ({
            ...s,
            questionnaire: { ...C.normalizeQuestionnaire(s.questionnaire), ...patch },
          }),
          key,
        );
      };
      const setGroup = (id, field, value) =>
        setState(
          (s) => {
            const cur = C.normalizeQuestionnaire(s.questionnaire);
            return {
              ...s,
              questionnaire: {
                ...cur,
                groups: cur.groups.map((g) => (g.id === id ? { ...g, [field]: value } : g)),
              },
            };
          },
          'quest:' + id + ':' + field,
        );
      const addGroup = () =>
        setState((s) => {
          const cur = C.normalizeQuestionnaire(s.questionnaire);
          return { ...s, questionnaire: { ...cur, groups: [...cur.groups, C.newQuestionnaireGroup({ questionnaire: cur })] } };
        });
      const delGroup = (id) =>
        setState((s) => {
          const cur = C.normalizeQuestionnaire(s.questionnaire);
          return { ...s, questionnaire: { ...cur, groups: cur.groups.filter((g) => g.id !== id) } };
        });
      // Раскладка по участкам: строки листа «1» каждого участка → движок
      // src/placement.js. Шкафы складываются в G10 так же, как их считает
      // scripts/place-project.js.
      const calcCabinets = () => {
        const cur = C.normalizeQuestionnaire(state.questionnaire);
        if (!cur.groups.length) return setQuestRes({ ok: false, message: 'добавьте хотя бы один участок' });
        const cat = P.catalogMap(state.sections && state.sections.catalog);
        const results = [];
        let cabinets = 0;
        let rails = 0;
        let items = 0;
        let failed = null;
        for (const g of cur.groups) {
          const planOne = C.planColumnsFromSignals(g, {
            reservePercent: cur.reservePct,
            reserveRounding: cur.reserveRounding,
            namurRule: cur.namurRule,
            namurBarrier: cur.namurBarrier,
            ctrlPair: cur.ctrlPair,
          });
          const params = {
            B18: (state.io && state.io.railLen) || C.IO_DEFAULTS.railLen,
            D18: (state.io && state.io.railsPerCab) || C.IO_DEFAULTS.railsPerCab,
            D19: (state.io && state.io.reserve) !== undefined ? state.io.reserve : C.IO_DEFAULTS.reserve,
            D12: cur.ctrlPair,
          };
          const bom = Object.create(null);
          if (planOne.p410 > 0) bom['АРКС400.P410'] = planOne.p410;
          planOne.allColumns.forEach((c) => {
            if (c.qty > 0) bom[c.article] = (bom[c.article] || 0) + c.qty;
            if (C.IO_BARRIER_SET.has(c.row)) params['D' + c.row] = c.qty;
            params['C' + c.row] = c.article;
          });
          try {
            const out = P.placeControllerPairReport({ params }, bom, cat);
            cabinets += out.used_cabinets;
            rails += out.rail_count;
            items += out.total_items;
            results.push({ code: g.code, name: g.name, cabinets: out.used_cabinets, rails: out.rail_count, items: out.total_items });
          } catch (e) {
            failed = { code: g.code, message: e.message };
            results.push({ code: g.code, name: g.name, cabinets: '—', rails: '—', items: '—', error: true });
          }
        }
        setQuestRes({ ok: true, results, cabinets, rails, items, failed });
      };
      const exportJson = () =>
        download(
          new Blob([C.buildQuestionnaireJson(state)], { type: 'application/json;charset=utf-8' }),
          C.projectFileName(state) + '_questionnaire.json',
        );
      const exportCsv = () =>
        download(
          new Blob(['\uFEFF' + C.buildQuestionnaireCsv(state)], { type: 'text/csv;charset=utf-8' }),
          C.projectFileName(state) + '_questionnaire.csv',
        );
      const numField = (g, key, label) =>
        html`<${Num} aria-label=${`${g.code || 'участок'}: ${label}`} value=${g[key]}
          onChange=${(e) => setGroup(g.id, key, e.target.value === '' ? 0 : C.toCount(e.target.value))} />`;
      const cols = [
        ['aiTc', 'AI ТП'],
        ['aiRtd', 'AI ТСП'],
        ['ai420', 'AI 4–20'],
        ['ao', 'AO'],
        ['di24', 'DI 24В'],
        ['diNamur', 'NAMUR'],
        ['di220', 'DI 220В'],
        ['do24', 'DO 24В'],
        ['do220', 'DO 220В'],
        ['fi', 'FI'],
        ['ethernet', 'Ethernet'],
      ];
      return html`<div data-testid="quest-tab" className="space-y-4">
        <div className="text-sm text-gray-600">
          Количества сигналов по участкам — как в бумажном опросном листе. Итоги и шкафы считаются здесь же
          (резерв +${plan.questionnaire.reservePct}% ${plan.questionnaire.reserveRounding}, NAMUR:
          ${plan.questionnaire.namurRule === '1bar_2di' ? '2 DI + 1 барьер' : plan.questionnaire.namurRule === '1bar_1di' ? '1 DI + 1 барьер' : '1 DI без барьера'}),
          а дальше — проект, спецификация, Excel и Word по выгруженному файлу.
        </div>
        <div className="grid grid-cols-2 md:grid-cols-4 gap-3 p-3 bg-gray-50 rounded border border-gray-200">
          <${Lbl} label="Резерв сигналов, %">
            <input type="number" min="0" max="90" step="1" aria-label="Опросный лист: резерв, %"
              value=${plan.questionnaire.reservePct}
              onChange=${(e) => setQuest({ reservePct: e.target.value === '' ? 0 : Number(e.target.value) }, 'quest:reserve')}
              className="border border-gray-300 rounded px-2 py-1 text-sm w-20" />
          <//>
          <${Lbl} label="Резерв ЦП (D12)">
            <${Sel} aria-label="Опросный лист: D12" value=${plan.questionnaire.ctrlPair}
              onChange=${(e) => setQuest({ ctrlPair: e.target.value }, 'quest:d12')}>
              <option value="Yes">Yes (2× P410)</option><option value="No">No (1× P410)</option><//>
          <//>
          <${Lbl} label="Правило NAMUR">
            <${Sel} aria-label="Опросный лист: правило NAMUR" value=${plan.questionnaire.namurRule}
              onChange=${(e) => setQuest({ namurRule: e.target.value }, 'quest:namur')}>
              <option value="1bar_2di">1bar_2di (2 DI + барьер)</option>
              <option value="1bar_1di">1bar_1di (1 DI + барьер)</option>
              <option value="1di_0bar">1di_0bar (без барьера)</option><//>
          <//>
          <${Lbl} label="Барьер NAMUR">
            <${Sel} aria-label="Опросный лист: барьер NAMUR" value=${plan.questionnaire.namurBarrier}
              onChange=${(e) => setQuest({ namurBarrier: e.target.value }, 'quest:barrier')}>
              <option value="ЛПА-340-100">ЛПА-340-100</option>
              <option value="ЛПА-142-101">ЛПА-142-101</option>
              <option value="ЛПА-350-110">ЛПА-350-110</option><//>
          <//>
        </div>
        <div className="overflow-x-auto">
          <div className="min-w-[1080px]">
            <div className="grid grid-cols-[repeat(15,minmax(0,1fr))] gap-1 text-xs font-semibold text-gray-500 mb-1 px-1">
              <div>Код</div><div className="col-span-2">Участок</div>
              ${cols.map(([k, l]) => html`<div key=${k}>${l}</div>`)}
              <div />
            </div>
            ${plan.questionnaire.groups.map(
              (g) => html`
              <div key=${g.id} className="grid grid-cols-[repeat(15,minmax(0,1fr))] gap-1 items-center mb-1">
                <div><${Inp} aria-label=${`${g.code}: код`} value=${g.code} onChange=${(e) => setGroup(g.id, 'code', e.target.value)} /></div>
                <div className="col-span-2"><${Inp} aria-label=${`${g.code}: название`} value=${g.name} onChange=${(e) => setGroup(g.id, 'name', e.target.value)} /></div>
                ${cols.map(([key, label]) => html`<div key=${key}>${numField(g, key, label)}</div>`)}
                <${DelBtn} label=${`${g.code}: удалить участок`} onClick=${() => delGroup(g.id)} />
              </div>`,
            )}
            <${AddBtn} onClick=${addGroup}>Добавить участок<//>
          </div>
        </div>
        <div className="p-3 bg-gray-50 rounded border border-gray-200 text-sm" data-testid="quest-totals">
          С резервом: AI ${plan.totals.ai} · AO ${plan.totals.ao} · DI ${plan.totals.di} · DO ${plan.totals.do} ·
          FI ${plan.totals.fi} · NAMUR: ${plan.totals.namurSensors} датчиков / ${plan.totals.namurBarriers} барьеров ·
          Ethernet ${plan.totals.ethernet} · P410 ${plan.totals.p410} · тегов ${plan.totals.tags}
        </div>
        <div className="overflow-x-auto">
          <table className="text-sm w-full text-left" data-testid="quest-bom">
            <thead className="text-xs text-gray-500">
              <tr><th className="py-1 pr-3">Строка</th><th className="py-1 pr-3">Артикул</th><th className="py-1 pr-3">Кол-во</th></tr>
            </thead>
            <tbody>
              ${(() => {
                const sum = new Map();
                plan.groups.forEach(({ plan: p }) =>
                  p.allColumns.forEach((c) => {
                    if (!(c.qty > 0)) return;
                    const cur = sum.get(c.row) || { row: c.row, article: c.article, name: c.name, qty: 0 };
                    cur.qty += c.qty;
                    sum.set(c.row, cur);
                  }),
                );
                return [...sum.values()]
                  .sort((a, b) => a.row - b.row)
                  .map(
                    (c) => html`<tr key=${c.row} className="border-b border-gray-100">
                      <td className="py-1 pr-3 font-mono">${c.row}</td>
                      <td className="py-1 pr-3">${c.article}</td>
                      <td className="py-1 pr-3 font-mono">${c.qty}</td>
                    </tr>`,
                  );
              })()}
            </tbody>
          </table>
        </div>
        <div className="flex flex-wrap items-center gap-2">
          <button data-testid="quest-calc" onClick=${calcCabinets}
            className="px-3 py-1.5 text-sm text-white rounded bg-blue-600 hover:bg-blue-700">Рассчитать шкафы</button>
          <button data-testid="quest-export-json" onClick=${exportJson} className=${BTN_FILE}>⬇ JSON (для --from-json)</button>
          <button data-testid="quest-export-csv" onClick=${exportCsv} className=${BTN_FILE}>⬇ CSV (для --from-csv)</button>
        </div>
        ${
          questRes &&
          (questRes.ok
            ? html`<div data-testid="quest-cabinets" className="p-3 rounded border border-emerald-300 bg-emerald-50 text-sm text-emerald-900 space-y-2">
                <div className="font-medium">
                  Шкафов (G10): ${questRes.cabinets} · Реек: ${questRes.rails} · Позиций: ${questRes.items}
                </div>
                <div className="overflow-x-auto">
                  <table className="text-xs w-full text-left">
                    <thead className="text-emerald-800">
                      <tr><th className="py-1 pr-3">Участок</th><th className="py-1 pr-3">Шкафов</th><th className="py-1 pr-3">Реек</th><th className="py-1 pr-3">Позиций</th></tr>
                    </thead>
                    <tbody>
                      ${questRes.results.map(
                        (r) => html`<tr key=${r.code} className="border-t border-emerald-200">
                          <td className="py-1 pr-3">${r.code} — ${r.name}</td>
                          <td className="py-1 pr-3 font-mono">${r.cabinets}</td>
                          <td className="py-1 pr-3 font-mono">${r.rails}</td>
                          <td className="py-1 pr-3 font-mono">${r.items}</td>
                        </tr>`,
                      )}
                    </tbody>
                  </table>
                </div>
                ${questRes.failed && html`<div className="text-amber-800">Участок ${questRes.failed.code}: ${questRes.failed.message}</div>`}
              </div>`
            : html`<div data-testid="quest-error" role="alert" className="p-3 rounded border border-red-300 bg-red-50 text-sm text-red-700">
                ${questRes.message}
              </div>`)
        }
      </div>`;
    };

    const summaryTab = () => {
      const sec = state.sections;
      if (!sec)
        return html`<div data-testid="merged-summary"
        className="text-sm text-gray-600">Загрузите общий файл проекта (v2), чтобы увидеть сводку ТЗ,
        сигналов, шкафов, раскладки и работ ТКП.</div>`;
      const v = (obj, key) => (obj && obj[key] !== undefined ? C.unwrapAny(obj[key]) : null);
      // Отсутствующее значение показываем тире, а не литерал «null».
      const show = (x) => (x === null || x === undefined || x === '' ? '—' : String(x));
      const meta = sec.meta || {};
      const sum = C.mergedSummary(state);
      const tkp = sec.tkp || {};
      const sig = sec.signals_answer_key || {};
      const cab = sec.cabinets || [];
      const plc = sec.placement || {};
      const dig = sec.digital_interfaces && Array.isArray(sec.digital_interfaces.rows) ? sec.digital_interfaces.rows : [];
      const specRows = C.buildConsolidatedSpec(sec);
      const hasExtraSignals =
        dig.length > 0 ||
        cab.some((c) => {
          const st = c && c.signal_totals;
          return st && (st.fi !== undefined || st.namur !== undefined || st.ethernet !== undefined);
        });
      const setMetaField = (field, val) =>
        setState((s) => {
          const prevSec = s.sections || {};
          const prevMeta = prevSec.meta || {};
          const prevVal = prevMeta[field];
          const nextField =
            prevVal && typeof prevVal === 'object' && 'status' in prevVal && 'source' in prevVal ? { ...prevVal, value: val } : val;
          return { ...s, sections: { ...prevSec, meta: { ...prevMeta, [field]: nextField } } };
        }, 'meta:' + field);
      const setEthDefault = (val) =>
        setState((s) => {
          const prevSec = s.sections || {};
          const prevDig = prevSec.digital_interfaces || {
            protocols: ['Ethernet'],
            notes: '',
            rows: cab.map((c) => ({
              kp: v(c, 'kp'),
              name: c.kp_name || v(c, 'kp'),
              ethernet: {
                value: 0,
                status: 'ask_customer',
                source: { document: String(v(meta, 'project_code') || 'UI'), page: null, locator: 'UI: Ethernet', section: null },
              },
            })),
          };
          return { ...s, sections: { ...prevSec, digital_interfaces: { ...prevDig, notes: val } } };
        }, 'digital:notes');
      const exportSummaryCsv = () =>
        download(
          new Blob([C.buildProjectSummaryCsv(state)], { type: 'text/csv;charset=utf-8' }),
          C.projectFileName(state) + '_summary.csv',
        );
      const exportSignalsCsv = () =>
        download(new Blob([C.buildSignalsCsv(state)], { type: 'text/csv;charset=utf-8' }), C.projectFileName(state) + '_signals.csv');
      const rows = [
        ['Номер ТЗ', v(meta, 'project_code')],
        ['Номер КП (заполнить вручную)', v(meta, 'proposal_number') || '№ __/1 от __.__.2026'],
        ['Заказчик / объект', `${show(v(meta, 'customer'))} / ${show(v(meta, 'object'))}`],
        ['Разделов в файле', sum.sections],
        ['Полей с происхождением', sum.provenance],
        ['Шкафов АСУ ТП (D8)', cab.length],
        ['Позиций размещения', plc.total_items !== undefined ? C.unwrapValue(plc.total_items) : '—'],
        ['Строк реестра сигналов', sig.rows !== undefined ? C.unwrapValue(sig.rows) : '—'],
        ['Классов сигналов', Array.isArray(sec.signal_classes) ? sec.signal_classes.length : '—'],
        ['G10 / G12:G16', `${show(v(tkp, 'G10'))} / ${['G12', 'G13', 'G14', 'G15', 'G16'].map((k) => show(v(tkp, k))).join('/')}`],
        ['Схема: autoCabs / racks / netCabs / opItems', `${sum.autoCabs} / ${sum.racks} / ${sum.netCabs} / ${sum.opItems}`],
        ['Схема: DI / DO / AI / AO', `${sum.di} / ${sum.do} / ${sum.ai} / ${sum.ao}`],
      ];
      const cabRows = cab.map((c) => {
        const st = c.signal_totals || {};
        return [
          v(c, 'id'),
          v(c, 'kp'),
          v(c, 'cabinet_no'),
          v(c, 'controller_count'),
          c.rail_count,
          v(st, 'di'),
          v(st, 'do'),
          v(st, 'ai'),
          v(st, 'ao'),
          ...(hasExtraSignals ? [v(st, 'fi') || 0, v(st, 'namur') || 0, v(st, 'ethernet') || 0] : []),
        ];
      });
      return html`<div data-testid="merged-summary" className="space-y-4">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="text-sm font-medium text-gray-700">Сводка общего файла проекта</div>
          <div className="flex flex-wrap gap-2">
            <button data-testid="export-summary-csv" onClick=${exportSummaryCsv} className=${BTN_FILE}>⬇ CSV (сводная спецификация)</button>
            <button data-testid="export-signals-csv" onClick=${exportSignalsCsv} className=${BTN_FILE}>⬇ CSV (сигналы и Ethernet)</button>
          </div>
        </div>
        <div className="grid grid-cols-1 md:grid-cols-4 gap-2 p-3 bg-gray-50 rounded border border-gray-200 text-xs">
          <${Lbl} label="Номер КП (пусто = № __/1 от __.__.2026)">
            <${Inp} aria-label="Номер КП" placeholder="№ __/1 от __.__.2026" value=${v(meta, 'proposal_number') || ''} onChange=${(e) => setMetaField('proposal_number', e.target.value)} />
          <//>
          <${Lbl} label="Дата КП">
            <${Inp} aria-label="Дата КП" placeholder="__.__.2026" value=${v(meta, 'date') || ''} onChange=${(e) => setMetaField('date', e.target.value)} />
          <//>
          <${Lbl} label="Заказчик">
            <${Inp} aria-label="Заказчик" value=${v(meta, 'customer') || ''} onChange=${(e) => setMetaField('customer', e.target.value)} />
          <//>
          <${Lbl} label="Объект">
            <${Inp} aria-label="Объект" value=${v(meta, 'object') || ''} onChange=${(e) => setMetaField('object', e.target.value)} />
          <//>
        </div>
        <table className="text-sm w-full text-left">
          <tbody>
            ${rows.map(
              ([k, val]) => html`<tr key=${k} className="border-b border-gray-100">
              <td className="py-1 pr-3 text-gray-600">${k}</td>
              <td className="py-1 font-mono">${show(val)}</td>
            </tr>`,
            )}
          </tbody>
        </table>
        <div>
          <div className="text-sm font-medium text-gray-700 pt-2">
            Структура шкафов (${cabRows.length})
          </div>
          <div className="overflow-x-auto">
            <table data-testid="merged-cabinets" className="text-xs w-full text-left">
              <thead className="border-b border-gray-200">
                <tr>
                  ${(hasExtraSignals ? ['Шкаф', 'КП', '№', 'ЦП', 'Рейки', 'DI', 'DO', 'AI', 'AO', 'FI', 'NAMUR', 'Ethernet'] : ['Шкаф', 'КП', '№', 'ЦП', 'Рейки', 'DI', 'DO', 'AI', 'AO']).map((h) => html`<th key=${h} className="py-1 pr-2">${h}</th>`)}
                </tr>
              </thead>
              <tbody>
                ${cabRows.map(
                  (r) => html`<tr key=${String(r[0])} className="border-b border-gray-100">
                  ${r.map((cell, i) => html`<td key=${i} className="py-1 pr-2 font-mono">${show(cell)}</td>`)}
                </tr>`,
                )}
              </tbody>
            </table>
          </div>
        </div>
        ${
          dig.length > 0 &&
          html`<div data-testid="merged-digital">
            <div className="text-sm font-medium text-gray-700 pt-2">Цифровые интерфейсы (Ethernet и полевые шины)</div>
            <div className="overflow-x-auto">
              <table className="text-xs w-full text-left">
                <thead className="border-b border-gray-200">
                  <tr>
                    ${['КП', 'Участок', 'Ethernet', 'Profibus DP', 'FF', 'Modbus 232', 'Modbus 485', 'Примечание'].map((h) => html`<th key=${h} className="py-1 pr-2">${h}</th>`)}
                  </tr>
                </thead>
                <tbody>
                  ${dig.map(
                    (d, i) => html`<tr key=${i} className="border-b border-gray-100">
                      <td className="py-1 pr-2 font-mono">${show(v(d, 'kp'))}</td>
                      <td className="py-1 pr-2">${show(d.name)}</td>
                      <td className="py-1 pr-2 font-mono">${show(v(d, 'ethernet'))}</td>
                      <td className="py-1 pr-2 font-mono">${show(v(d, 'profibus'))}</td>
                      <td className="py-1 pr-2 font-mono">${show(v(d, 'foundation_fieldbus'))}</td>
                      <td className="py-1 pr-2 font-mono">${show(v(d, 'modbus_rs232'))}</td>
                      <td className="py-1 pr-2 font-mono">${show(v(d, 'modbus_rs485'))}</td>
                      <td className="py-1 pr-2">${show(d.note)}</td>
                    </tr>`,
                  )}
                </tbody>
              </table>
            </div>
            <div className="mt-2">
              <${Lbl} label="Примечание по Ethernet и цифровым интерфейсам">
                <${Inp} aria-label="Примечание по Ethernet" value=${(sec.digital_interfaces && sec.digital_interfaces.notes) || ''} onChange=${(e) => setEthDefault(e.target.value)} />
              <//>
            </div>
          </div>`
        }
        ${
          specRows.length > 0 &&
          html`<div data-testid="merged-spec">
            <div className="text-sm font-medium text-gray-700 pt-2">Сводная спецификация оборудования (${specRows.length} поз.; цены — ручной ввод)</div>
            <div className="overflow-x-auto max-h-64 overflow-y-auto border border-gray-200 rounded">
              <table className="text-xs w-full text-left">
                <thead className="border-b border-gray-200 bg-gray-50">
                  <tr>
                    ${['№', 'Артикул', 'Наименование', 'Ед.', 'Кол-во', 'Цена без НДС, руб.'].map((h) => html`<th key=${h} className="py-1 px-2">${h}</th>`)}
                  </tr>
                </thead>
                <tbody>
                  ${specRows.map(
                    (it, i) => html`<tr key=${it.article + ':' + i} className="border-b border-gray-100">
                      <td className="py-1 px-2 font-mono">${i + 1}</td>
                      <td className="py-1 px-2 font-mono">${it.article}</td>
                      <td className="py-1 px-2">${it.description}</td>
                      <td className="py-1 px-2">${it.unit}</td>
                      <td className="py-1 px-2 font-mono">${it.qty}</td>
                      <td className="py-1 px-2 text-gray-400">вручную</td>
                    </tr>`,
                  )}
                </tbody>
              </table>
            </div>
          </div>`
        }
      </div>`;
    };

    const buTab = () => {
      const onFile = (e) => {
        const file = e.target.files && e.target.files[0];
        if (!file) return;
        const reader = new FileReader();
        reader.onload = () => {
          try {
            const data = JSON.parse(String(reader.result));
            const errors = BPV.validatePlacement(data);
            if (errors.length) {
              setBuPlacement({ name: file.name, error: errors.join('; ') });
              return;
            }
            setBuPlacement({ name: file.name, data, svg: BPV.renderPlacementSvg(data) });
          } catch (err) {
            setBuPlacement({ name: file.name, error: String((err && err.message) || err) });
          }
        };
        reader.readAsText(file);
      };
      const downloadBuSvg = () => {
        const blob = new Blob([buPlacement.svg], { type: 'image/svg+xml;charset=utf-8' });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = 'bu-placement.svg';
        a.click();
        setTimeout(() => URL.revokeObjectURL(url), 1000);
      };
      return html`<div data-testid="bu-tab" className="space-y-3">
        <p className="text-sm text-gray-700">
          Раскладка модулей в шкафу из файла placement.json (его пишет tools/tz_build.py).
          Файл читается в браузере и нигде не сохраняется.
        </p>
        <input type="file" accept=".json,application/json" aria-label="Файл раскладки" data-testid="bu-placement-file" onChange=${onFile} />
        ${
          buPlacement &&
          buPlacement.error &&
          html`<div role="alert" data-testid="bu-placement-error"
            className="p-3 rounded border border-red-300 bg-red-50 text-sm text-red-700">
            Не удалось открыть раскладку ${buPlacement.name}: ${buPlacement.error}
          </div>`
        }
        ${
          buPlacement &&
          buPlacement.svg &&
          html`<div className="space-y-2">
            <div className="flex flex-wrap items-center gap-2">
              <span className="text-xs text-gray-600">Файл: ${buPlacement.name}</span>
              <button type="button" onClick=${downloadBuSvg} data-testid="bu-placement-download"
                className="ml-auto px-2.5 py-1 text-xs rounded border border-gray-400 bg-white hover:bg-gray-100">
                ⬇ SVG раскладки
              </button>
            </div>
            <div className="overflow-x-auto bg-white border border-gray-200 rounded p-2" data-testid="bu-placement-svg"
              dangerouslySetInnerHTML=${{ __html: buPlacement.svg }} />
          </div>`
        }
      </div>`;
    };

    const TAB_VIEWS = {
      project: projectTab,
      op: opTab,
      srv: srvTab,
      auto: autoTab,
      quest: questionnaireTab,
      io: ioTab,
      bu: buTab,
      summary: summaryTab,
    };

    return html`
      <div className="p-4 bg-gray-100 min-h-screen font-sans">
        <div className="max-w-6xl mx-auto space-y-4">
          <div className="bg-white rounded-lg shadow p-4">
            ${
              saveFailed &&
              html`
              <div role="alert" data-testid="storage-save-error"
                className="mb-4 p-3 rounded border border-red-300 bg-red-50 text-sm text-red-700">
                Автосохранение в браузер не удалось (нехватка места или настройки браузера).
                Изменения в файле проекта сохраняются только кнопкой «Сохранить проект».
              </div>`
            }
            ${storageNotice()}
            <div className="flex flex-wrap gap-2 border-b border-gray-200 pb-2 mb-4">
              ${TABS.map(
                ([k, l]) => html`
                <button key=${k} onClick=${() => setTab(k)}
                  className=${'px-3 py-1.5 rounded-t text-sm font-medium ' + (tab === k ? 'bg-blue-600 text-white' : 'bg-gray-100 text-gray-700 hover:bg-gray-200')}>
                  ${l}
                </button>`,
              )}
              <div className="flex-1" />
              <button onClick=${exportSvg} className=${BTN_EXPORT}>⬇ SVG</button>
              <button onClick=${() => exportRaster('image/png')} className=${BTN_EXPORT}>⬇ PNG</button>
              <button onClick=${() => exportRaster('image/jpeg')} className=${BTN_EXPORT}>⬇ JPG</button>
              <button onClick=${exportDrawio} className=${BTN_DRAWIO}>⬇ Draw.io</button>
            </div>
            ${TAB_VIEWS[tab]()}
          </div>

          <div className="bg-white rounded-lg shadow p-4 overflow-auto" data-testid="preview"
            dangerouslySetInnerHTML=${{ __html: svg }} />
        </div>
      </div>`;
  }

  ReactDOM.createRoot(document.getElementById('root')).render(html`<${SchemeGenerator} />`);
})();
