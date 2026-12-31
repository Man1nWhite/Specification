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

  it('uses drawing references instead of the service-bus placeholder without inventing inventory', () => {
    const data = {
      used_cabinets: 1,
      controller_count: 2,
      controller_cabinets: [{ cabinet: 1, count: 2 }],
      rail_length_mm: 1800,
      free_fraction: 0,
      items: [{ idx: 1, item: 'PS.4/24', source_row: 27, cabinet: 1, rail: 1, side: 'F', side_index: 1, position_mm: 0, width_mm: 45 }],
      rails: [{ rail: 1, cabinet: 1, side: 'F', side_index: 1, physical_mm: 1800, capacity_mm: 1800, used_mm: 45 }],
      equipment: [{ item: 'MDR-100-24', kind: 'power', quantity: 8, cabinet: 1 }],
    };
    const svg = CV.renderCabinetSvg(data);
    assert.ok(!svg.includes('Служебная шина / ПЦ'));
    assert.ok(svg.includes('Контроллеры'));
    assert.ok(svg.includes('Сетевое оборудование'));
    assert.ok(svg.includes('Блоки питания'));
    assert.ok(svg.includes('P410'));
    assert.ok(svg.includes('Ethernet-коммутаторы'));
    assert.ok(svg.includes('PS.4/24'));
    assert.ok(svg.includes('MDR-100-24'), 'явно назначенное оборудование показано');
    assert.ok(!svg.includes('A0.1'), 'старых обозначений контроллеров нет');
    assert.ok(!svg.includes('ASW1'), 'старых обозначений сетевого оборудования нет');
    assert.ok(!svg.includes('DRDN'), 'старых обозначений блоков питания нет');
    assert.ok(!svg.includes('PS.4/24 ×1'), 'DIN-модуль не дублируется в верхней зоне');
  });

  it('does not invent per-cabinet inventory for legacy placement', () => {
    const data = {
      used_cabinets: 2,
      controller_count: 2,
      rail_length_mm: 1800,
      free_fraction: 0,
      items: [{ idx: 1, item: 'PS.4/24', source_row: 27, cabinet: 1, rail: 1, side: 'F', side_index: 1, position_mm: 0, width_mm: 45 }],
      rails: [{ rail: 1, cabinet: 1, side: 'F', side_index: 1, physical_mm: 1800, capacity_mm: 1800, used_mm: 45 }],
      equipment: [{ item: 'NDR-120-24', kind: 'power', quantity: 8 }],
    };
    const svg = CV.renderCabinetSvg(data);
    assert.ok(!svg.includes('P410 ×2'), 'общее количество не приписывается шкафу 1');
    assert.ok(!svg.includes('NDR-120-24'), 'оборудование без cabinet не назначается шкафу');
    assert.ok(!svg.includes('PS.4/24 ×1'), 'обычный DIN-модуль не попадает в сводку');
  });

  it('handles empty placement safely', () => {
    const svg = CV.renderCabinetSvg({ items: [], used_cabinets: 1, rail_length_mm: 1580, free_fraction: 0.05 });
    assert.ok(svg.startsWith('<svg '));
    assert.ok(svg.endsWith('</svg>'));
    assert.ok(CV.renderCabinetSvg(null).startsWith('<svg '), 'null placement тоже безопасен');
    const narrow = CV.renderCabinetSvg({ items: [], used_cabinets: 1, rail_length_mm: 1800, free_fraction: 0.2 });
    const narrowText = narrow.replace(/<[^>]*>/g, ' ').replace(/\s+/g, ' ');
    assert.ok(!narrowText.includes('Пропорциональная схема размещения'), 'служебное примечание убрано');
    assert.ok(!narrowText.includes('Граница размещения'), 'подпись границы резерва убрана');
    assert.ok(!narrowText.includes('Оборудование шкафа'), 'подпись верхней зоны убрана');
    assert.ok(!narrowText.includes('Кабельный короб'), 'подпись кабельного короба убрана');
    assert.ok(!narrowText.includes('резерв 20%'), 'сводная строка рейки убрана');
    const labels = [...narrow.matchAll(/<text[^>]*>([\s\S]*?)<\/text>/g)].map((m) => m[1].replace(/<[^>]*>/g, '')).join(' ');
    assert.ok(!/\d+\s*\/\s*\d+\s*мм/.test(labels), 'счётчики заполнения рейки убраны');
  });

  it('uses the equipment nomenclature from the manuals in /info at the top of the cabinet', () => {
    const kp1 = placementFixture.controller_pairs['KP-1'];
    const svg = CV.renderCabinetSvg(kp1, { cabinet: 1 });
    const labels = [...svg.matchAll(/<text[^>]*>([\s\S]*?)<\/text>/g)].map((m) => m[1].replace(/<[^>]*>/g, '')).join(' | ');
    assert.ok(labels.includes('Контроллеры'));
    assert.ok(labels.includes('Сетевое оборудование'));
    assert.ok(labels.includes('Блоки питания'));
    assert.ok(labels.includes('P410'), 'процессорный модуль P410 по ПФВТ.421240.001РЭ, табл. 1');
    assert.ok(labels.includes('Ethernet-коммутаторы'), 'сетевое оборудование по АГСН.420002.001РЭ');
    assert.ok(labels.includes('MDR-100-24'), 'блок питания 220/=24В по АГСН.420002.001РЭ, п. 2.3');
    assert.ok(!labels.includes('A0.1') && !labels.includes('A0.2'));
    assert.ok(!labels.includes('ASW1') && !labels.includes('ASW2'));
    assert.ok(!labels.includes('DRDN'));
    assert.ok(!labels.includes('P300'), 'P300 больше не применяется');
    assert.ok(!labels.includes('DR4524'), 'DR4524 больше не применяется');
    assert.ok(!labels.includes('PS.4/24 /'), 'PS.4/24 не в верхней зоне — он на DIN-рейке');
  });

  it('keeps the reserve zone label while dropping the decorative labels', () => {
    const kp1 = placementFixture.controller_pairs['KP-1'];
    const svg = CV.renderCabinetSvg(kp1, { cabinet: 1 });
    const labels = [...svg.matchAll(/<text[^>]*>([\s\S]*?)<\/text>/g)].map((m) => m[1].replace(/<[^>]*>/g, '')).join(' | ');
    assert.ok(labels.includes('Резерв'), 'зона резерва остаётся подписанной');
    assert.ok(labels.includes('DIN 1'), 'названия реек на месте');
    assert.ok(!labels.includes('Оборудование шкафа'));
    assert.ok(!labels.includes('Кабельный короб'));
    assert.ok(!/\d+\s*\/\s*\d+\s*мм/.test(labels), 'счётчики заполнения рейки убраны');
  });
});
