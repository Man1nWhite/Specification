'use strict';

const { describe, it } = require('node:test');
const assert = require('node:assert/strict');
const CV = require('../src/cabinet-view.js');
const placementFixture = require('../project/placement.json');

describe('cabinet-view', () => {
  it('classifies module families semantically', () => {
    assert.equal(CV.classifyItem({ item: 'AIO.1.TC', source_row: 28 }), 'aio1');
    assert.equal(CV.classifyItem({ item: 'AIO.2.AI.CLU22', source_row: 30 }), 'aio2');
    assert.equal(CV.classifyItem({ item: 'AIO.3.AI', source_row: 30 }), 'aio2');
    assert.equal(CV.classifyItem({ item: 'KDI.8R', source_row: 35 }), 'kdi');
    assert.equal(CV.classifyItem({ item: 'KDO.8SR', source_row: 37 }), 'kdo');
    assert.equal(CV.classifyItem({ item: 'DIO.64', source_row: 33 }), 'dio');
    assert.equal(CV.classifyItem({ item: 'PS.4/24', source_row: 27 }), 'ps');
    assert.equal(CV.classifyItem({ item: 'BAR.DI', source_row: 54 }), 'bar');
    assert.equal(CV.classifyItem({ item: 'HART MUX', source_row: 47 }), 'mux');
    assert.equal(CV.classifyItem({ item: 'UNKNOWN', source_row: 27 }), 'other');
  });

  it('shortens model names for display', () => {
    assert.equal(CV.shortName('АРКС400.AIO.2.CLU22*'), 'AIO.2');
    assert.equal(CV.shortName('DIO.64.CLD'), 'DIO.64');
  });

  it('lists cabinets from placement fixture', () => {
    const kp1 = placementFixture.controller_pairs['KP-1'];
    const list = CV.renderCabinetList(kp1);
    assert.equal(list.length, 3);
    assert.equal(list[0].cabinet, 1);
    assert.equal(list[0].itemCount, 92);
    assert.deepEqual(list[0].sides, ['B', 'F']);
  });

  it('renders valid self-contained SVG without foreignObject', () => {
    const kp1 = placementFixture.controller_pairs['KP-1'];
    const svg = CV.renderCabinetSvg(kp1, { cabinet: 1, title: 'Test Cabinet' });
    assert.ok(svg.startsWith('<svg xmlns="http://www.w3.org/2000/svg"'));
    assert.ok(svg.endsWith('</svg>'));
    assert.ok(!svg.includes('<foreignObject'));
    assert.ok(svg.includes('cab-excluded'));
    assert.ok(svg.includes('Test Cabinet'));
    assert.ok(svg.includes('<title>'));
    assert.ok(svg.includes('Лицевая сторона'));
    assert.ok(svg.includes('Задняя сторона'));
  });

  it('handles empty placement safely', () => {
    const svg = CV.renderCabinetSvg({ items: [], used_cabinets: 1, rail_length_mm: 1580, free_fraction: 0.05 });
    assert.ok(svg.startsWith('<svg '));
    assert.ok(svg.endsWith('</svg>'));
  });
});
