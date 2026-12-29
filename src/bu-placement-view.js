// Раскладка модулей в шкафу блока управления: рейки, монтажная плата, дверца, легенда.
// Вход — placement.json из tools/tz_build.py (формат «bu-placement», версия 1).
// Выход — самодостаточный SVG (без внешних ресурсов), масштаб 1 мм = 1 px.
(function (root, factory) {
  'use strict';
  const api = factory();
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.buPlacementView = api;
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  const FORMAT = 'bu-placement';
  const VERSION = 1;
  const RAIL_H = 35;
  const PALETTE = ['#ffe9b3', '#cfe6ff', '#e4f5e0', '#f3e3ff'];
  const PAD = 60;
  const PANEL_GAP = 80;
  const LEGEND_W = 600;

  function esc(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  const num = (v) => (Number.isFinite(Number(v)) ? Number(v) : NaN);

  // Проверка структуры до рисования: битый файл даёт понятную ошибку, а не пустой чертёж.
  function validatePlacement(data) {
    const errors = [];
    if (!data || typeof data !== 'object') return ['файл не является объектом JSON'];
    if (data.format !== FORMAT) errors.push(`формат должен быть «${FORMAT}»`);
    if (data.version !== VERSION) errors.push(`поддерживается версия ${VERSION}`);
    const c = data.cabinet || {};
    ['w', 'h', 'margin'].forEach((k) => {
      if (!(num(c[k]) > 0)) errors.push(`cabinet.${k} должен быть положительным числом`);
    });
    if (!Array.isArray(data.rails)) errors.push('rails должен быть списком');
    if (!Array.isArray(data.items)) errors.push('items должен быть списком');
    (data.items || []).forEach((it, i) => {
      if (!['рейка', 'плата', 'дверца'].includes(it.zone)) errors.push(`items[${i}].zone неизвестна`);
      if (!Number.isFinite(num(it.x_from)) || !Number.isFinite(num(it.x_to))) {
        errors.push(`items[${i}]: нет координат x`);
      }
    });
    if (errors.length) return errors;
    return checkBounds(data);
  }

  // Всё, что рисуется, должно лежать внутри корпуса любой высоты: иначе чертёж врёт.
  function checkBounds(data) {
    const errors = [];
    const W = num(data.cabinet.w);
    const H = num(data.cabinet.h);
    const m = num(data.cabinet.margin);
    (data.rails || []).forEach((r, i) => {
      const y = num(r.y);
      if (!Number.isFinite(y) || y < m || y + RAIL_H > H - m) {
        errors.push(`rails[${i}] «${r.name}» не помещается по высоте корпуса ${H} мм`);
      }
    });
    let plateChecked = false;
    (data.items || []).forEach((it, i) => {
      if (it.zone === 'рейка') {
        const r = Number(it.rail_idx);
        if (!Number.isInteger(r) || r < 0 || r >= (data.rails || []).length) {
          errors.push(`items[${i}]: нет рейки rail_idx=${it.rail_idx}`);
        }
        if (num(it.x_to) > W - m) errors.push(`items[${i}] (поз. ${it.pos}) выходит за длину рейки`);
      } else if (it.zone === 'плата') {
        if (!plateChecked && (!Number.isFinite(num(data.plate_y)) || num(data.plate_y) + 40 > H - m)) {
          errors.push(`плата не помещается по высоте корпуса ${H} мм`);
        }
        plateChecked = true;
        if (num(it.x_to) > W - m) errors.push(`items[${i}] (поз. ${it.pos}) выходит за ширину платы`);
      } else if (it.zone === 'дверца') {
        if (num(it.x_to) > W - m || num(it.y_to) > H - m) {
          errors.push(`items[${i}] (поз. ${it.pos}) выходит за дверцу ${W} × ${H} мм`);
        }
      }
    });
    return errors;
  }

  function renderPlacementSvg(data) {
    const errors = validatePlacement(data);
    if (errors.length) throw new Error('раскладка: ' + errors.join('; '));
    const c = data.cabinet;
    const W = num(c.w);
    const H = num(c.h);
    const m = num(c.margin);
    const railLen = W - 2 * m;
    const rails = data.rails;
    const items = data.items;
    const dx = PAD + W + PANEL_GAP;
    const legendX = dx + W + PANEL_GAP;
    const svgW = legendX + LEGEND_W;
    // Высота холста — не меньше корпуса и не меньше легенды (на низких корпусах легенда длиннее).
    const outsideCount = Object.keys(data.outside || {}).length;
    const legendBottom = PAD + 16 * items.length + 26 * outsideCount + 20;
    const svgH = Math.max(H + 2 * PAD + 40, legendBottom + 20);
    const out = [];
    const rect = (x, y, w, h, fill, stroke, sw) =>
      `<rect x="${x}" y="${y}" width="${w}" height="${h}" fill="${fill}" stroke="${stroke}" stroke-width="${sw}"/>`;
    const text = (x, y, s, size, weight) =>
      `<text x="${x}" y="${y}" font-family="Arial, Helvetica, sans-serif" font-size="${size}"` +
      (weight ? ` font-weight="${weight}"` : '') +
      ` fill="#111">${esc(s)}</text>`;

    out.push(`<rect x="0" y="0" width="${svgW}" height="${svgH}" fill="#fff"/>`);
    // Вид 1: корпус, рейки, плата
    out.push(text(PAD, 24, `Вид с открытой дверцы, 1:1, ${W} × ${H} мм`, 15, 'bold'));
    out.push(rect(PAD, PAD, W, H, 'none', '#000', 3));
    out.push(rect(PAD + m, PAD + m, W - 2 * m, H - 2 * m, 'none', '#888', 1));
    const railYs = rails.map((r) => num(r.y));
    rails.forEach((rail, i) => {
      const y = railYs[i];
      out.push(rect(PAD + m, PAD + y, railLen, RAIL_H, '#ddd', '#555', 1));
      out.push(text(PAD + m, PAD + y - 8, `${rail.name}, ${railLen} мм`, 12));
    });
    items.forEach((it) => {
      if (it.zone === 'рейка') {
        const i = Number(it.rail_idx);
        const y = railYs[i];
        if (!Number.isFinite(y)) return;
        const w = Math.max(num(it.x_to) - num(it.x_from), 4);
        const x = PAD + num(it.x_from);
        out.push(rect(x, PAD + y + 3, w, RAIL_H - 6, PALETTE[i % PALETTE.length], '#000', 1));
        out.push(text(x + 2, PAD + y + 22, String(it.pos), 12));
      } else if (it.zone === 'плата' && num(it.width_mm) > 0) {
        const w = num(it.x_to) - num(it.x_from);
        const x = PAD + num(it.x_from);
        const y = PAD + num(data.plate_y);
        out.push(rect(x, y, w, 40, '#e4f5e0', '#000', 1));
        out.push(text(x + 2, y + 24, `${it.pos}×${it.count}`, 12));
      }
    });
    // Вид 2: дверца
    out.push(text(dx, 24, `Дверца (изнутри), ${W} × ${H} мм`, 15, 'bold'));
    out.push(rect(dx, PAD, W, H, 'none', '#000', 3));
    items.forEach((it) => {
      if (it.zone !== 'дверца') return;
      const x0 = dx + num(it.x_from);
      const y0 = PAD + num(it.y_from);
      out.push(rect(x0, y0, num(it.x_to) - num(it.x_from), num(it.y_to) - num(it.y_from), '#f3e3ff', '#000', 1));
      out.push(text(x0 + 2, y0 + 14, String(it.pos), 12));
    });
    // Легенда
    out.push(text(legendX, 24, 'Пояснения', 15, 'bold'));
    let y = PAD;
    items.forEach((it) => {
      out.push(text(legendX, y, `${it.pos}  ${it.zone}  ${it.count} шт.  ${it.width_mm} мм`, 12));
      y += 16;
    });
    Object.keys(data.outside || {}).forEach((pos) => {
      y += 10;
      out.push(text(legendX, y, `${pos} — ${data.outside[pos]}`, 12));
      y += 16;
    });
    return (
      `<svg xmlns="http://www.w3.org/2000/svg" width="${svgW}" height="${svgH}" ` +
      `viewBox="0 0 ${svgW} ${svgH}" role="img" aria-label="${esc(data.title || 'Раскладка в шкафу')}">` +
      out.join('') +
      '</svg>'
    );
  }

  return { FORMAT, VERSION, validatePlacement, renderPlacementSvg };
});
