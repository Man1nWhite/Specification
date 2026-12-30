// Рендер внутреннего вида шкафа (DIN-рейки, кабельные короба, модули, зона резерва,
// служебная полоса с контроллерами, маршрутизаторами и блоками питания) в
// самодостаточный SVG. Без foreignObject и внешних ресурсов — работает и в DOM,
// и как <img src="data:image/svg+xml;...">, и при печати/сохранении в файл.
(function (root, factory) {
  'use strict';
  const api = factory();
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.cabinetView = api;
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  // AIO.1/AIO.2/AIO.3 визуально одного семейства: classifyItem относит AIO.3
  // к aio2, поэтому отдельной записи для AIO.3 здесь нет.
  const FAMILIES = {
    aio1: { label: 'AIO.1', fill: '#f5d4e1', stroke: '#d495b0', ink: '#3d1729' },
    aio2: { label: 'AIO.2/AIO.3', fill: '#eaa6c5', stroke: '#bf7095', ink: '#3d1729' },
    kdi: { label: 'KDI', fill: '#b9d9b5', stroke: '#7aa575', ink: '#173614' },
    kdo: { label: 'KDO', fill: '#cdbce8', stroke: '#937bbf', ink: '#241442' },
    dio: { label: 'DIO / IKD', fill: '#a8c8eb', stroke: '#6895c4', ink: '#0e2a47' },
    ps: { label: 'PS.4/24', fill: '#f2d78e', stroke: '#c4a143', ink: '#3b2d06' },
    bar: { label: 'Барьер', fill: '#fad7b8', stroke: '#ce955e', ink: '#422308' },
    mux: { label: 'MUX', fill: '#b8e3e6', stroke: '#67a4a8', ink: '#0e3638' },
    other: { label: 'Прочее', fill: '#dde4e9', stroke: '#8ea0ad', ink: '#1e2f3d' },
  };

  // Служебная полоса: контроллеры, маршрутизаторы (коммутаторы) и блоки
  // питания. Цвета взяты у семейств, чтобы полоса читалась вместе с рейками.
  const SERVICE_STYLE = {
    ctrl: { label: 'Контроллер P410', fill: '#a8c8eb', stroke: '#6895c4', ink: '#0e2a47' },
    router: { label: 'Маршрутизатор', fill: '#b8e3e6', stroke: '#67a4a8', ink: '#0e3638' },
    psu: { label: 'PS.4/24', fill: '#f2d78e', stroke: '#c4a143', ink: '#3b2d06' },
  };

  function esc(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function attrs(obj) {
    let out = '';
    for (const k of Object.keys(obj)) {
      const v = obj[k];
      if (v === undefined || v === null || v === false) continue;
      out += ` ${k}="${esc(v)}"`;
    }
    return out;
  }

  function el(tag, a, content) {
    return content === undefined ? `<${tag}${attrs(a)}/>` : `<${tag}${attrs(a)}>${content}</${tag}>`;
  }

  function txt(a, s) {
    return el('text', a, esc(s));
  }

  function classifyItem(it) {
    const name = String(it.item || it.name || '').trim();
    const row = Number(it.source_row) || 0;
    if (row >= 49 && row <= 55) return 'bar';
    if (row === 47 || /MUX|HART/i.test(name)) return 'mux';
    if (/^PS\b|PS\.4\/24/i.test(name)) return 'ps';
    if (/AIO\.3\./i.test(name) || /CLU22/i.test(name)) return 'aio2';
    if (/AIO\.2\./i.test(name)) return 'aio2';
    if (/AIO\.1\./i.test(name) || /^AIO\b/i.test(name)) return 'aio1';
    if (/^KDI\b/i.test(name)) return 'kdi';
    if (/^KDO\b/i.test(name)) return 'kdo';
    if (/^DIO\b|^IKD\b|^P410\b/i.test(name)) return 'dio';
    return 'other';
  }

  function shortName(raw) {
    return String(raw || '')
      .replace(/^АРКС400\./i, '')
      .replace(/\.CLU\w*|\.CLD|\*/gi, '')
      .trim();
  }

  function wrapLines(text, maxChars) {
    const limit = Math.max(4, Math.floor(maxChars));
    if (text.length <= limit) return [text];
    const parts = text.split(/(?<=[.\-/\s])/);
    const lines = [];
    let cur = '';
    for (const p of parts) {
      if ((cur + p).length <= limit) {
        cur += p;
      } else {
        if (cur) lines.push(cur.trim());
        cur = p.length > limit ? p.slice(0, limit - 1) + '…' : p;
      }
    }
    if (cur) lines.push(cur.trim());
    return lines.slice(0, 3);
  }

  // Русская форма числительного: plural(3, ['рейка', 'рейки', 'реек']) → 'рейки'.
  function plural(n, forms) {
    const abs = Math.abs(Number(n) || 0) % 100;
    const last = abs % 10;
    if (abs > 10 && abs < 20) return forms[2];
    if (last > 1 && last < 5) return forms[1];
    if (last === 1) return forms[0];
    return forms[2];
  }

  // Рейки шкафа для отрисовки. Слот-проставка CLU22 — не рейка: старые
  // сохранённые раскладки макроса несут её как `clearance` с ёмкостью 0, новые
  // движок в вывод не включает вовсе. В обоих случаях она пропускается, а
  // CLU22-рейка получает признак `clu` (флаг движка либо модуль в позициях).
  function buildRailsForCabinet(placement, cabinetNum, sideFilter) {
    const items = (placement && Array.isArray(placement.items) ? placement.items : []).filter(
      (it) => Number(it.cabinet) === cabinetNum && (!sideFilter || sideFilter === 'both' || it.side === sideFilter),
    );
    const railLenDefault = Number(placement && placement.rail_length_mm) || 1800;
    const freeFrac = placement && typeof placement.free_fraction === 'number' ? placement.free_fraction : 0;
    const usableDefault = Math.round(railLenDefault * (1 - freeFrac));

    const map = new Map();
    if (placement && Array.isArray(placement.rails)) {
      for (const r of placement.rails) {
        if (Number(r.cabinet) !== cabinetNum) continue;
        if (sideFilter && sideFilter !== 'both' && r.side !== sideFilter) continue;
        if (r.clearance === true) continue;
        map.set(Number(r.rail), {
          rail: Number(r.rail),
          side: r.side || 'F',
          side_index: Number(r.side_index) || Number(r.rail),
          physical_mm: Number(r.physical_mm) || railLenDefault,
          capacity_mm: Number(r.capacity_mm) || usableDefault,
          used_mm: Number(r.used_mm) || 0,
          clu: r.clu === true,
          ctrl_zone: r.ctrl_zone === true,
          switch_zone: r.switch_zone === true,
          items: [],
        });
      }
    }
    for (const it of items) {
      const rIdx = Number(it.rail);
      if (!map.has(rIdx)) {
        map.set(rIdx, {
          rail: rIdx,
          side: it.side || 'F',
          side_index: Number(it.side_index) || rIdx,
          physical_mm: railLenDefault,
          capacity_mm: usableDefault,
          used_mm: 0,
          clu: false,
          ctrl_zone: false,
          switch_zone: false,
          items: [],
        });
      }
      const entry = map.get(rIdx);
      entry.items.push(it);
      if (/CLU22/i.test(String(it.item || it.name || ''))) entry.clu = true;
      const end = (Number(it.position_mm) || 0) + (Number(it.width_mm) || 0);
      if (end > entry.used_mm) entry.used_mm = end;
    }

    const rails = Array.from(map.values()).sort((a, b) => {
      if (a.side !== b.side) return a.side === 'F' ? -1 : 1;
      return a.side_index - b.side_index || a.rail - b.rail;
    });
    for (const r of rails) {
      r.items.sort((a, b) => (Number(a.position_mm) || 0) - (Number(b.position_mm) || 0));
    }
    return rails;
  }

  function renderCabinetList(placement) {
    const items = placement && Array.isArray(placement.items) ? placement.items : [];
    const perCab = new Map();
    const count = Math.max(Number(placement && (placement.used_cabinets || placement.cabinet_count)) || 0, 0);
    for (let c = 1; c <= count; c++) perCab.set(c, { cabinet: c, itemCount: 0, rails: new Set(), sides: new Set() });
    for (const it of items) {
      const c = Number(it.cabinet);
      if (!perCab.has(c)) perCab.set(c, { cabinet: c, itemCount: 0, rails: new Set(), sides: new Set() });
      const entry = perCab.get(c);
      entry.itemCount++;
      entry.rails.add(Number(it.rail));
      if (it.side) entry.sides.add(it.side);
    }
    return Array.from(perCab.values())
      .sort((a, b) => a.cabinet - b.cabinet)
      .map((e) => ({
        cabinet: e.cabinet,
        itemCount: e.itemCount,
        railCount: e.rails.size,
        sides: Array.from(e.sides).sort(),
      }));
  }

  // Состав служебной полосы шкафа: контроллеры и маршрутизаторы движок помечает
  // зонами на рейках (ctrl_zone/switch_zone), блоки питания PS.4/24 — позициями.
  function serviceComposition(rails) {
    let controllers = 0;
    let routers = 0;
    let powerSupplies = 0;
    for (const r of rails) {
      if (r.ctrl_zone) controllers++;
      if (r.switch_zone) routers++;
      for (const it of r.items) if (classifyItem(it) === 'ps') powerSupplies++;
    }
    return { controllers, routers, powerSupplies };
  }

  function serviceBlocks(service) {
    const blocks = [];
    if (service.controllers > 0) {
      blocks.push({ key: 'ctrl', text: `${SERVICE_STYLE.ctrl.label} ×${service.controllers}` });
    }
    if (service.routers > 0) {
      blocks.push({ key: 'router', text: `${SERVICE_STYLE.router.label} ×${service.routers}` });
    }
    if (service.powerSupplies > 0) {
      blocks.push({ key: 'psu', text: `${SERVICE_STYLE.psu.label} ×${service.powerSupplies}` });
    }
    return blocks;
  }

  function renderDinRailProfile(x, y, w, h) {
    // 4-слойный металлический профиль DIN-рейки (из визуальной концепции конфигуратора)
    const parts = [];
    parts.push(el('rect', { x, y, width: w, height: h, rx: 1.5, fill: '#e5ecf1', stroke: '#73869a', 'stroke-width': 0.8 }));
    parts.push(el('rect', { x: x + 2, y: y + 2.5, width: w - 4, height: Math.max(1, h - 5), fill: '#c8d3dc' }));
    parts.push(el('rect', { x: x + 2, y: y + Math.round(h * 0.35), width: w - 4, height: Math.max(1.5, h * 0.3), fill: '#eef3f7' }));
    parts.push(el('line', { x1: x + 2, y1: y + h - 3, x2: x + w - 2, y2: y + h - 3, stroke: '#8fa1b3', 'stroke-width': 0.7 }));
    return parts.join('');
  }

  // Раскладка реек одной стороны: слоты идут по порядку side_index, пропущенный
  // номер — монтажная проставка вместо рейки. CLU22-рейка встаёт посередине
  // между соседними рейками (на чертеже ШК МИРТС она на проставках, шаг
  // удвоенный), поэтому её колонка сдвигается на половину освободившегося слота.
  function layoutSideRails(rails, geom) {
    const railColW = geom.railColW;
    const ductW = geom.ductW;
    const slotW = railColW + ductW;
    const bySlot = new Map();
    for (const r of rails) {
      // Две рейки с одинаковым side_index (повреждённые данные) не должны
      // перекрываться: вторая уходит в следующий свободный слот.
      let slot = r.side_index || 1;
      while (bySlot.has(slot)) slot++;
      bySlot.set(slot, r);
    }
    const maxSlot = Math.max(1, ...bySlot.keys());
    const cells = [];
    let x = 0;
    for (let slot = 1; slot <= maxSlot; slot++) {
      const rail = bySlot.get(slot) || null;
      cells.push({ slot, rail, x });
      x += slotW;
    }
    // Центрирование CLU22-рейки по уже размещённым рейкам слева и по сетке справа.
    let prevCenter = null;
    for (let i = 0; i < cells.length; i++) {
      const cell = cells[i];
      if (!cell.rail) continue;
      const center = cell.x + railColW / 2;
      cell.center = center;
      if (cell.rail.clu) {
        let nextCenter = null;
        for (let j = i + 1; j < cells.length; j++) {
          if (cells[j].rail) {
            nextCenter = cells[j].x + railColW / 2;
            break;
          }
        }
        if (prevCenter !== null && nextCenter !== null) {
          // Центр между соседями, но колонка не заезжает на их рейки: минимальный
          // зазор — кабельный короб.
          const target = (prevCenter + nextCenter) / 2;
          const minCenter = prevCenter + railColW + ductW;
          const maxCenter = nextCenter - railColW - ductW;
          cell.center = minCenter <= maxCenter ? Math.min(Math.max(target, minCenter), maxCenter) : center;
        }
      }
      prevCenter = cell.center;
    }
    return { cells, width: x };
  }

  function renderCabinetSvg(placement, opts) {
    const o = opts || {};
    const cabNum = Math.max(1, Number(o.cabinet) || 1);
    const totalCabs = Number(placement && (placement.used_cabinets || placement.cabinet_count)) || cabNum;
    const cabinetRails = buildRailsForCabinet(placement, cabNum, o.side || 'both');
    const railLen = cabinetRails.reduce((m, r) => Math.max(m, r.physical_mm), Number(placement && placement.rail_length_mm) || 1800);
    const usableMm =
      typeof o.usableLimitMm === 'number'
        ? o.usableLimitMm
        : cabinetRails.length
          ? cabinetRails[0].capacity_mm
          : Math.round(railLen * (1 - ((placement && placement.free_fraction) || 0)));
    const reservePct = railLen > 0 ? Math.max(0, Math.round((1 - usableMm / railLen) * 100)) : 0;
    const spacerCount = countSpacerSlots(placement, cabNum, o.side || 'both', cabinetRails);

    // Размеры холста подстраиваются под число реек
    const railColW = 112;
    const ductW = 24;
    const spacerW = 18;
    const sideGap = 36;
    const sidesPresent = Array.from(new Set(cabinetRails.map((r) => r.side)));
    const isDouble = sidesPresent.length > 1;
    const padX = 28;
    const shellX = 20;
    const headerH = 82;
    const railHeaderH = 34;
    const bodyH = 660;
    const footerBarH = 44;
    const legendRows = o.showLegend === false ? 0 : 1;
    const legendH = legendRows ? 48 : 0;
    const footNoteH = 26;

    const frontRails = cabinetRails.filter((r) => r.side === 'F');
    const backRails = cabinetRails.filter((r) => r.side === 'B');
    const groups = isDouble ? [frontRails, backRails] : [cabinetRails];
    const layouts = groups.map((g) => layoutSideRails(g, { railColW, ductW }));

    let innerW = 0;
    layouts.forEach((L, gi) => {
      if (gi > 0) innerW += sideGap;
      innerW += ductW + L.width;
    });
    if (innerW < 360) innerW = 360;

    // Служебная полоса: вместо надписи «Служебная шина / ПЦ» — фактические
    // устройства шкафа (контроллеры, маршрутизаторы, блоки питания).
    const service = serviceComposition(cabinetRails);
    const blocks = serviceBlocks(service);
    const bandRowH = 26;
    const bandGap = 8;
    const bandRows = [];
    const blockW = (text) => Math.round(text.length * 6.2 + 20);
    let row = [];
    let rowW = 0;
    const bandInner = innerW - 4;
    for (const block of blocks) {
      const w = blockW(block.text);
      if (row.length && rowW + bandGap + w > bandInner) {
        bandRows.push(row);
        row = [];
        rowW = 0;
      }
      row.push({ ...block, w });
      rowW += (rowW ? bandGap : 0) + w;
    }
    if (row.length) bandRows.push(row);
    const bandH = bandRows.length * bandRowH + (bandRows.length ? 6 : 0);
    const topRailH = bandH + 46;

    const shellW = innerW + padX * 2;
    const svgW = shellW + shellX * 2;
    const shellY = headerH - 8;
    const shellH = topRailH + railHeaderH + 14 + bodyH + footerBarH + 18;
    const svgH = shellY + shellH + legendH + footNoteH + 12;
    const scale = bodyH / railLen;
    const bodyY = headerH + topRailH + railHeaderH + 14;

    const out = [];
    // Defs: штриховка зоны резерва и монтажных проставок, лёгкая тень шкафа
    out.push(
      el(
        'defs',
        {},
        [
          el(
            'pattern',
            { id: 'cab-excluded', width: 8, height: 8, patternUnits: 'userSpaceOnUse', patternTransform: 'rotate(45)' },
            [
              el('rect', { width: 8, height: 8, fill: '#edf1f4' }),
              el('line', { x1: 0, y1: 0, x2: 0, y2: 8, stroke: '#b2bec7', 'stroke-width': 2 }),
            ].join(''),
          ),
          el(
            'pattern',
            { id: 'cab-spacer', width: 6, height: 6, patternUnits: 'userSpaceOnUse', patternTransform: 'rotate(45)' },
            [
              el('rect', { width: 6, height: 6, fill: '#f1f5f9' }),
              el('line', { x1: 0, y1: 0, x2: 0, y2: 6, stroke: '#94a3b8', 'stroke-width': 1.4 }),
            ].join(''),
          ),
          el(
            'linearGradient',
            { id: 'cab-shell-grad', x1: 0, y1: 0, x2: 0, y2: 1 },
            [el('stop', { offset: '0%', 'stop-color': '#f5f8fa' }), el('stop', { offset: '100%', 'stop-color': '#e9eef2' })].join(''),
          ),
        ].join(''),
      ),
    );

    // Фон
    out.push(el('rect', { x: 0, y: 0, width: svgW, height: svgH, fill: '#f8fafc' }));

    // Заголовок
    const title = o.title || `Шкаф ${cabNum} из ${totalCabs} · компоновка`;
    const itemCount = cabinetRails.reduce((s, r) => s + r.items.length, 0);
    const railWord = plural(cabinetRails.length, ['рейка', 'рейки', 'реек']);
    const spacerNote = spacerCount ? ` · проставок ${spacerCount}` : '';
    const subtitle =
      o.subtitle ||
      `${cabinetRails.length} ${railWord} · ${railLen} мм · резерв ${reservePct}% · ${itemCount} ${plural(itemCount, [
        'модуль',
        'модуля',
        'модулей',
      ])}${spacerNote}`;
    out.push(
      txt({ x: shellX + 2, y: 30, 'font-family': 'Arial, sans-serif', 'font-size': 18, 'font-weight': 'bold', fill: '#003466' }, title),
    );
    out.push(txt({ x: shellX + 2, y: 50, 'font-family': 'Arial, sans-serif', 'font-size': 12, fill: '#526577' }, subtitle));

    // Корпус шкафа
    out.push(
      el('rect', {
        x: shellX,
        y: shellY,
        width: shellW,
        height: shellH,
        rx: 8,
        fill: 'url(#cab-shell-grad)',
        stroke: '#94a3b8',
        'stroke-width': 2.5,
      }),
    );
    out.push(
      el('rect', {
        x: shellX + 7,
        y: shellY + 7,
        width: shellW - 14,
        height: shellH - 14,
        rx: 4,
        fill: 'none',
        stroke: '#cbd5e1',
        'stroke-width': 1,
      }),
    );

    // Верхняя служебная полоса: устройства на монтажной рейке.
    const bandTop = shellY + 12;
    bandRows.forEach((bandRow, ri) => {
      let bx = shellX + padX;
      for (const block of bandRow) {
        const style = SERVICE_STYLE[block.key];
        const by = bandTop + ri * bandRowH;
        out.push(
          el(
            'g',
            {},
            [
              el('title', {}, esc(serviceTooltip(block.key, service))),
              el('rect', {
                x: bx,
                y: by,
                width: block.w,
                height: bandRowH - 8,
                rx: 3,
                fill: style.fill,
                stroke: style.stroke,
                'stroke-width': 1,
              }),
              txt(
                {
                  x: bx + block.w / 2,
                  y: by + (bandRowH - 8) / 2 + 3.4,
                  'text-anchor': 'middle',
                  'font-family': 'Arial, sans-serif',
                  'font-size': 9.5,
                  'font-weight': '600',
                  fill: style.ink,
                },
                block.text,
              ),
            ].join(''),
          ),
        );
        bx += block.w + bandGap;
      }
    });
    const topRailY = bandTop + bandH + 4;
    out.push(
      el(
        'g',
        {},
        [
          el('title', {}, esc('Служебная полоса шкафа: контроллеры P410, маршрутизаторы и блоки питания PS.4/24')),
          renderDinRailProfile(shellX + padX, topRailY, innerW, 12),
        ].join(''),
      ),
    );

    const familyCounts = new Map();
    let curX = shellX + padX;
    const drawDuct = (x, label) => {
      out.push(el('rect', { x, y: bodyY, width: ductW, height: bodyH, rx: 2, fill: '#dde4e7', stroke: '#c3ced3', 'stroke-width': 0.8 }));
      if (label) {
        const cx = x + ductW / 2;
        const cy = bodyY + bodyH / 2;
        out.push(
          el(
            'text',
            {
              x: cx,
              y: cy,
              transform: `rotate(-90 ${cx} ${cy})`,
              'text-anchor': 'middle',
              'font-family': 'Arial, sans-serif',
              'font-size': 8.5,
              fill: '#7a8c9b',
            },
            esc(label),
          ),
        );
      }
    };
    // Монтажная проставка на месте вынутой рейки: узкая штрихованная планка без
    // профиля DIN — видно, что слот занят, а рейки в нём нет.
    const drawSpacer = (x) => {
      const sx = x + (railColW - spacerW) / 2;
      out.push(
        el(
          'g',
          {},
          [
            el('title', {}, esc('Монтажная проставка: DIN-рейка в этом слоте не устанавливается (зазор CLU22)')),
            el('rect', {
              x: sx,
              y: bodyY + 2,
              width: spacerW,
              height: bodyH - 4,
              rx: 2,
              fill: 'url(#cab-spacer)',
              stroke: '#94a3b8',
              'stroke-width': 0.8,
            }),
          ].join(''),
        ),
      );
    };

    groups.forEach((group, gi) => {
      if (gi > 0) {
        // Разделитель лицевой и задней стороны
        const divX = curX + sideGap / 2;
        out.push(
          el('line', {
            x1: divX,
            y1: bodyY - 26,
            x2: divX,
            y2: bodyY + bodyH + footerBarH,
            stroke: '#94a3b8',
            'stroke-width': 1,
            'stroke-dasharray': '4 3',
          }),
        );
        curX += sideGap;
      }

      const layout = layouts[gi];
      if (isDouble) {
        const gWidth = ductW + layout.width;
        out.push(
          txt(
            {
              x: curX + gWidth / 2,
              y: topRailY + 34,
              'text-anchor': 'middle',
              'font-family': 'Arial, sans-serif',
              'font-size': 11,
              'font-weight': 'bold',
              fill: '#334155',
            },
            group[0] && group[0].side === 'B' ? 'Задняя сторона' : 'Лицевая сторона',
          ),
        );
      }

      drawDuct(curX, 'Кабельный короб');
      curX += ductW;

      const groupStart = curX;
      for (const cell of layout.cells) {
        if (!cell.rail) {
          drawSpacer(groupStart + cell.x);
          continue;
        }
        const rail = cell.rail;
        const rx = groupStart + (cell.center - railColW / 2);
        // Заголовок рейки
        out.push(
          txt(
            {
              x: rx + railColW / 2,
              y: rail.clu ? bodyY - 18 : bodyY - 12,
              'text-anchor': 'middle',
              'font-family': 'Arial, sans-serif',
              'font-size': 11,
              'font-weight': 'bold',
              fill: '#1e293b',
            },
            `DIN ${cell.slot}`,
          ),
        );
        if (rail.clu) {
          out.push(
            txt(
              {
                x: rx + railColW / 2,
                y: bodyY - 6,
                'text-anchor': 'middle',
                'font-family': 'Arial, sans-serif',
                'font-size': 8,
                fill: '#bf7095',
              },
              'CLU22',
            ),
          );
        }

        // Фон зоны рейки
        out.push(
          el('rect', {
            x: rx + 4,
            y: bodyY,
            width: railColW - 8,
            height: bodyH,
            rx: 3,
            fill: '#f8fafc',
            stroke: '#d6e0e7',
            'stroke-width': 0.8,
          }),
        );

        // Вертикальный профиль DIN-рейки по центру
        const barW = 14;
        const barX = rx + (railColW - barW) / 2;
        out.push(
          el('rect', { x: barX, y: bodyY + 2, width: barW, height: bodyH - 4, fill: '#c8d3dc', stroke: '#899ca7', 'stroke-width': 0.8 }),
        );
        out.push(el('rect', { x: barX + 4, y: bodyY + 2, width: barW - 8, height: bodyH - 4, fill: '#e5ecf1' }));

        // Зона резерва (исключённая область ниже usableMm)
        if (usableMm < rail.physical_mm) {
          const exclY = bodyY + usableMm * scale;
          const exclH = Math.max(0, bodyY + bodyH - exclY);
          out.push(el('rect', { x: rx + 4, y: exclY, width: railColW - 8, height: exclH, fill: 'url(#cab-excluded)' }));
          out.push(
            el('line', {
              x1: rx + 2,
              y1: exclY,
              x2: rx + railColW - 2,
              y2: exclY,
              stroke: '#c2410c',
              'stroke-width': 1.2,
              'stroke-dasharray': '4 2',
            }),
          );
          if (exclH >= 16) {
            out.push(
              txt(
                {
                  x: rx + railColW / 2,
                  y: exclY + Math.min(14, exclH / 2 + 3),
                  'text-anchor': 'middle',
                  'font-family': 'Arial, sans-serif',
                  'font-size': 8,
                  fill: '#9a3412',
                },
                `Резерв`,
              ),
            );
          }
        }

        // Модули на рейке
        const modX = rx + 10;
        const modW = railColW - 20;
        rail.items.forEach((it) => {
          const famKey = classifyItem(it);
          const fam = FAMILIES[famKey];
          familyCounts.set(famKey, (familyCounts.get(famKey) || 0) + 1);
          const pos = Number(it.position_mm) || 0;
          const wMm = Number(it.width_mm) || 0;
          const my = bodyY + pos * scale;
          const mh = Math.max(3, wMm * scale);
          const label = shortName(it.item || it.name);
          const tip = `${it.item || it.name} · ${wMm} мм · поз. ${pos} мм${it.channels ? ` · ${it.channels} кан.` : ''}`;

          const inner = [
            el('title', {}, esc(tip)),
            el('rect', { x: modX, y: my, width: modW, height: mh, rx: 3, fill: fam.fill, stroke: fam.stroke, 'stroke-width': 1 }),
          ];
          if (mh >= 13) {
            const lines = wrapLines(label, (modW - 8) / 5.4);
            const fontSize = mh >= 26 ? 9.5 : 8;
            const lineH = fontSize + 2;
            const startY = my + mh / 2 - ((lines.length - 1) * lineH) / 2 + fontSize * 0.35;
            inner.push(
              el(
                'text',
                {
                  x: modX + modW / 2,
                  y: startY,
                  'text-anchor': 'middle',
                  'font-family': 'Arial, sans-serif',
                  'font-size': fontSize,
                  'font-weight': '600',
                  fill: fam.ink,
                },
                lines.map((ln, li) => el('tspan', { x: modX + modW / 2, dy: li === 0 ? 0 : lineH }, esc(ln))).join(''),
              ),
            );
          }
          out.push(el('g', {}, inner.join('')));
        });

        // Подвал рейки: полоса заполнения и цифры
        const used = Math.round(rail.used_mm);
        const cap = Math.round(rail.capacity_mm || usableMm);
        const pct = cap > 0 ? Math.min(1, used / cap) : 0;
        const barColor = pct > 0.92 ? '#dc2626' : pct > 0.75 ? '#d97706' : '#2563eb';
        const footY = bodyY + bodyH + 10;
        out.push(el('rect', { x: rx + 10, y: footY, width: railColW - 20, height: 6, rx: 3, fill: '#d6e0e7' }));
        if (pct > 0) {
          out.push(el('rect', { x: rx + 10, y: footY, width: Math.max(4, (railColW - 20) * pct), height: 6, rx: 3, fill: barColor }));
        }
        out.push(
          txt(
            {
              x: rx + railColW / 2,
              y: footY + 20,
              'text-anchor': 'middle',
              'font-family': 'Arial, sans-serif',
              'font-size': 9.5,
              'font-weight': '600',
              fill: '#334155',
            },
            `${used} / ${cap} мм`,
          ),
        );
      }
      curX = groupStart + layout.width;
      drawDuct(curX, '');
      curX += ductW;
    });

    // Динамическая легенда (только присутствующие семейства)
    const legendY = shellY + shellH + 22;
    if (o.showLegend !== false && familyCounts.size > 0) {
      let lx = shellX + 4;
      for (const [k, cnt] of familyCounts.entries()) {
        const fam = FAMILIES[k];
        const text = `${fam.label} (${cnt})`;
        const w = text.length * 6.4 + 26;
        if (lx + w > svgW - 12) break;
        out.push(
          el('rect', { x: lx, y: legendY - 10, width: 12, height: 12, rx: 2, fill: fam.fill, stroke: fam.stroke, 'stroke-width': 0.9 }),
        );
        out.push(txt({ x: lx + 17, y: legendY, 'font-family': 'Arial, sans-serif', 'font-size': 10.5, fill: '#334155' }, text));
        lx += w;
      }
    }

    // Примечание
    const spacerText = spacerCount
      ? ` Проставок CLU22: ${spacerCount} (DIN-рейка в этих слотах не ставится, рейка CLU22 — посередине между соседними).`
      : '';
    out.push(
      txt(
        {
          x: shellX + 2,
          y: svgH - 10,
          'font-family': 'Arial, sans-serif',
          'font-size': 9.5,
          fill: '#64748b',
        },
        `Пропорциональная схема размещения (не монтажный чертёж). Граница размещения: ${usableMm} мм из ${railLen} мм.${spacerText}`,
      ),
    );

    return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${svgW} ${svgH}" width="${svgW}" height="${svgH}" role="img" aria-label="${esc(title)}">${out.join('')}</svg>`;
  }

  function serviceTooltip(key, service) {
    if (key === 'ctrl') return `Контроллеры P410 в шкафу: ${service.controllers} (служебная зона на рейках)`;
    if (key === 'router') return `Маршрутизаторы/коммутаторы в шкафу: ${service.routers} (служебная зона на рейках)`;
    return `Блоки питания PS.4/24 в шкафу: ${service.powerSupplies}`;
  }

  // Число монтажных проставок (слотов CLU22 без DIN-рейки) в шкафу. Новые
  // раскладки их не перечисляют — пропуск в нумерации слотов; старые несут их
  // как `clearance: true`.
  function countSpacerSlots(placement, cabinetNum, sideFilter, rails) {
    const cab = Number(cabinetNum);
    const sideOk = (s) => !sideFilter || sideFilter === 'both' || s === sideFilter;
    let fixed = 0;
    if (placement && Array.isArray(placement.rails)) {
      for (const r of placement.rails) {
        if (Number(r.cabinet) !== cab || !sideOk(r.side)) continue;
        if (r.clearance === true) fixed++;
      }
    }
    if (fixed) return fixed;
    const bySide = new Map();
    for (const r of rails) {
      const key = r.side || 'F';
      if (!bySide.has(key)) bySide.set(key, []);
      bySide.get(key).push(Number(r.side_index) || 0);
    }
    let gaps = 0;
    for (const slots of bySide.values()) {
      if (!slots.length) continue;
      const max = Math.max(...slots);
      gaps += Math.max(0, max - slots.length);
    }
    return gaps;
  }

  return {
    FAMILIES,
    SERVICE_STYLE,
    classifyItem,
    shortName,
    plural,
    serviceComposition,
    renderCabinetList,
    buildRailsForCabinet,
    renderCabinetSvg,
  };
});
