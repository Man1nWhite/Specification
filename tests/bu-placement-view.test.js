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
