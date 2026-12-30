// Рендер внутреннего вида шкафа (DIN-рейки, кабельные короба, модули, зона резерва)
// в самодостаточный SVG. Без foreignObject и внешних ресурсов — работает и в DOM,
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
        map.set(Number(r.rail), {
          rail: Number(r.rail),
          side: r.side || 'F',
          side_index: Number(r.side_index) || Number(r.rail),
          physical_mm: Number(r.physical_mm) || railLenDefault,
          capacity_mm: Number(r.capacity_mm) || usableDefault,
          used_mm: Number(r.used_mm) || 0,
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
          items: [],
        });
      }
      const entry = map.get(rIdx);
      entry.items.push(it);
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

  function renderDinRailProfile(x, y, w, h) {
    // 4-слойный металлический профиль DIN-рейки (из визуальной концепции конфигуратора)
    const parts = [];
    parts.push(el('rect', { x, y, width: w, height: h, rx: 1.5, fill: '#e5ecf1', stroke: '#73869a', 'stroke-width': 0.8 }));
    parts.push(el('rect', { x: x + 2, y: y + 2.5, width: w - 4, height: Math.max(1, h - 5), fill: '#c8d3dc' }));
    parts.push(el('rect', { x: x + 2, y: y + Math.round(h * 0.35), width: w - 4, height: Math.max(1.5, h * 0.3), fill: '#eef3f7' }));
    parts.push(el('line', { x1: x + 2, y1: y + h - 3, x2: x + w - 2, y2: y + h - 3, stroke: '#8fa1b3', 'stroke-width': 0.7 }));
    return parts.join('');
  }

  function renderCabinetSvg(placement, opts) {
    const o = opts || {};
    const cabNum = Math.max(1, Number(o.cabinet) || 1);
    const totalCabs = Number(placement && (placement.used_cabinets || placement.cabinet_count)) || cabNum;
    const rails = buildRailsForCabinet(placement, cabNum, o.side || 'both');
    const railLen = rails.reduce((m, r) => Math.max(m, r.physical_mm), Number(placement && placement.rail_length_mm) || 1800);
    const usableMm =
      typeof o.usableLimitMm === 'number'
        ? o.usableLimitMm
        : rails.length
          ? rails[0].capacity_mm
          : Math.round(railLen * (1 - ((placement && placement.free_fraction) || 0)));
    const reservePct = railLen > 0 ? Math.max(0, Math.round((1 - usableMm / railLen) * 100)) : 0;

    // Размеры холста подстраиваются под число реек
    const railColW = 112;
    const ductW = 24;
    const sideGap = 36;
    const sidesPresent = Array.from(new Set(rails.map((r) => r.side)));
    const isDouble = sidesPresent.length > 1;
    const padX = 28;
    const shellX = 20;
    const headerH = 82;
    const topRailH = 38;
    const railHeaderH = 34;
    const bodyY = headerH + topRailH + railHeaderH + 14;
    const bodyH = 660;
    const footerBarH = 44;
    const legendRows = o.showLegend === false ? 0 : 1;
    const legendH = legendRows ? 48 : 0;
    const footNoteH = 26;

    const frontRails = rails.filter((r) => r.side === 'F');
    const backRails = rails.filter((r) => r.side === 'B');
    const groups = isDouble ? [frontRails, backRails] : [rails];

    let innerW = 0;
    groups.forEach((g, gi) => {
      if (gi > 0) innerW += sideGap;
      innerW += ductW + g.length * (railColW + ductW);
    });
    if (innerW < 360) innerW = 360;

    const shellW = innerW + padX * 2;
    const svgW = shellW + shellX * 2;
    const shellY = headerH - 8;
    const shellH = topRailH + railHeaderH + 14 + bodyH + footerBarH + 18;
    const svgH = shellY + shellH + legendH + footNoteH + 12;
    const scale = bodyH / railLen;

    const out = [];
    // Defs: штриховка зоны резерва и лёгкая тень шкафа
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
    const itemCount = rails.reduce((s, r) => s + r.items.length, 0);
    const subtitle =
      o.subtitle ||
      `${rails.length} ${rails.length === 1 ? 'рейка' : rails.length < 5 ? 'рейки' : 'реек'} · ${railLen} мм · резерв ${reservePct}% · ${itemCount} модулей`;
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

    // Верхняя служебная DIN-рейка
    const topRailY = shellY + 18;
    out.push(renderDinRailProfile(shellX + padX, topRailY, innerW, 14));
    out.push(
      txt(
        {
          x: shellX + shellW / 2,
          y: topRailY - 4,
          'text-anchor': 'middle',
          'font-family': 'Arial, sans-serif',
          'font-size': 9.5,
          fill: '#64748b',
        },
        'Служебная шина / ПЦ',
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

      if (isDouble) {
        const gWidth = ductW + group.length * (railColW + ductW);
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

      group.forEach((rail) => {
        const rx = curX;
        // Заголовок рейки
        out.push(
          txt(
            {
              x: rx + railColW / 2,
              y: bodyY - 12,
              'text-anchor': 'middle',
              'font-family': 'Arial, sans-serif',
              'font-size': 11,
              'font-weight': 'bold',
              fill: '#1e293b',
            },
            `DIN ${rail.rail}`,
          ),
        );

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

        curX += railColW;
        drawDuct(curX, '');
        curX += ductW;
      });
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
    out.push(
      txt(
        { x: shellX + 2, y: svgH - 10, 'font-family': 'Arial, sans-serif', 'font-size': 9.5, fill: '#64748b' },
        `Пропорциональная схема размещения (не монтажный чертёж). Граница размещения: ${usableMm} мм из ${railLen} мм.`,
      ),
    );

    return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${svgW} ${svgH}" width="${svgW}" height="${svgH}" role="img" aria-label="${esc(title)}">${out.join('')}</svg>`;
  }

  return {
    FAMILIES,
    classifyItem,
    shortName,
    renderCabinetList,
    renderCabinetSvg,
  };
});
