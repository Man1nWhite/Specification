'use strict';

const { describe, it } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const BPV = require('../src/bu-placement-view.js');

const FIXTURE = path.join(__dirname, 'fixtures', 'bu-placement-example.json');
const load = () => JSON.parse(fs.readFileSync(FIXTURE, 'utf8'));

describe('bu-placement-view', () => {
  it('принимает раскладку из tools/tz_build.py без ошибок', () => {
    assert.deepEqual(BPV.validatePlacement(load()), []);
  });

  it('рисует рейки, модули, плату и дверцу в одном SVG', () => {
    const data = load();
    const svg = BPV.renderPlacementSvg(data);
    assert.ok(svg.startsWith('<svg '), 'начинается с <svg>');
    assert.ok(svg.endsWith('</svg>'));
    for (const rail of data.rails) assert.ok(svg.includes(rail.name), `есть подпись «${rail.name}»`);
    const rects = (svg.match(/<rect /g) || []).length;
    // корпус (2 рамки), внутренняя линия, по одной рамке на рейку и модуль, плата, дверца, фон
    assert.ok(rects >= data.items.length + data.rails.length + 4, `прямоугольников ${rects}`);
    assert.ok(svg.includes('Дверца (изнутри)'));
    assert.ok(svg.includes('Пояснения'));
  });

  it('экранирует текст из файла (подписи не превращаются в разметку)', () => {
    const data = load();
    data.title = '<script>alert(1)</script>';
    const svg = BPV.renderPlacementSvg(data);
    assert.ok(!svg.includes('<script>'));
    assert.ok(svg.includes('aria-label="&lt;script&gt;'));
  });

  it('отказывает в чужом формате и битых координатах с понятной ошибкой', () => {
    assert.ok(BPV.validatePlacement({ format: 'other' }).some((e) => e.includes('bu-placement')));
    const data = load();
    data.items[0].x_from = 'abc';
    assert.ok(BPV.validatePlacement(data).some((e) => e.includes('нет координат')));
    assert.throws(() => BPV.renderPlacementSvg({ format: 'other' }), /раскладка:/);
  });
});

describe('bu-placement-view: высота корпуса', () => {
  const tall = (h) => {
    const d = load();
    d.cabinet.h = h;
    return d;
  };

  it('рисует корпус высотой 1800 мм: холст не ниже корпуса, раскладка валидна', () => {
    const d = tall(1800);
    assert.deepEqual(BPV.validatePlacement(d), []);
    const svg = BPV.renderPlacementSvg(d);
    const height = Number(svg.match(/ height="(\d+)"/)[1]);
    assert.ok(height >= 1800 + 2 * 60, `высота холста ${height}`);
  });

  it('отказывает, если рейка не помещается по высоте', () => {
    const d = load();
    d.cabinet.h = 250;
    d.rails = [
      { name: 'Рейка 1', y: 120 },
      { name: 'Рейка 2', y: 260 },
    ];
    const errors = BPV.validatePlacement(d);
    assert.ok(
      errors.some((e) => e.includes('не помещается по высоте')),
      errors.join('; '),
    );
    assert.throws(() => BPV.renderPlacementSvg(d), /раскладка:/);
  });

  it('холст не обрезает легенду на низком корпусе', () => {
    const items = [];
    for (let i = 0; i < 30; i++) {
      items.push({
        zone: 'рейка',
        rail_idx: 0,
        pos: i + 1,
        article: 'A',
        name: 'N',
        count: 1,
        x_from: 50 + i * 10,
        x_to: 50 + i * 10 + 8,
        width_mm: 8,
        source: 'тест',
      });
    }
    const data = {
      format: 'bu-placement',
      version: 1,
      title: 'Низкий корпус',
      cabinet: { w: 600, h: 400, d: 250, margin: 50 },
      rails: [{ name: 'Рейка 1', y: 120 }],
      plate_y: 395,
      items,
      outside: { 12: 'козырёк' },
    };
    assert.deepEqual(BPV.validatePlacement(data), []);
    const svg = BPV.renderPlacementSvg(data);
    const height = Number(svg.match(/ height="(\d+)"/)[1]);
    const legendLast = 60 + 16 * 29 + 26; // последняя строка легенды (поз. 30 и козырёк)
    assert.ok(height > legendLast + 10, `высота ${height}, легенда до ${legendLast}`);
  });

  it('ловит модуль, выходящий за длину рейки или за дверцу', () => {
    const d = load();
    d.items[0].x_to = 900;
    assert.ok(BPV.validatePlacement(d).some((e) => e.includes('выходит за длину рейки')));
    const e = load();
    const door = e.items.find((it) => it.zone === 'дверца');
    door.y_to = 700;
    assert.ok(BPV.validatePlacement(e).some((m) => m.includes('выходит за дверцу')));
  });
});
