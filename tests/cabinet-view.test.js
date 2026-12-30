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

// Синтетическая раскладка: 4 монтажных слота на лицевой стороне, слот 3 занят
// проставкой CLU22 (старая раскладка макроса несёт её как clearance),
// CLU22-рейка — слот 2. Служебная полоса: контроллер, маршрутизатор, 2 блока
// питания.
function cabinetWithClu() {
  const rails = [
    { rail: 1, cabinet: 1, kind: 'M', side: 'F', side_index: 1, used_mm: 765, capacity_mm: 1216, physical_mm: 1800, ctrl_zone: true },
    { rail: 2, cabinet: 1, kind: 'M', side: 'F', side_index: 2, used_mm: 680, capacity_mm: 1440, physical_mm: 1800, clu: true },
    { rail: 3, cabinet: 1, kind: 'M', side: 'F', side_index: 3, used_mm: 0, capacity_mm: 0, physical_mm: 1800, clearance: true },
    { rail: 4, cabinet: 1, kind: 'M', side: 'F', side_index: 4, used_mm: 480, capacity_mm: 1216, physical_mm: 1800, switch_zone: true },
  ];
  const items = [
    { idx: 1, item: 'PS.4/24', source_row: 27, cabinet: 1, rail: 1, side: 'F', side_index: 1, position_mm: 0, width_mm: 45, channels: 0 },
    { idx: 2, item: 'PS.4/24', source_row: 27, cabinet: 1, rail: 1, side: 'F', side_index: 1, position_mm: 45, width_mm: 45, channels: 0 },
    {
      idx: 3,
      item: 'AIO.1.16/2.CLU2',
      source_row: 31,
      cabinet: 1,
      rail: 1,
      side: 'F',
      side_index: 1,
      position_mm: 90,
      width_mm: 165,
      channels: 16,
    },
    {
      idx: 4,
      item: 'AIO.2.32/2.CLU22',
      source_row: 29,
      cabinet: 1,
      rail: 2,
      side: 'F',
      side_index: 2,
      position_mm: 0,
      width_mm: 170,
      channels: 32,
    },
    {
      idx: 5,
      item: 'KDI.8DC24',
      source_row: 35,
      cabinet: 1,
      rail: 4,
      side: 'F',
      side_index: 4,
      position_mm: 0,
      width_mm: 120,
      channels: 8,
    },
  ];
  return {
    used_cabinets: 1,
    cabinet_count: 1,
    rail_count: 3,
    controller_count: 1,
    total_items: items.length,
    items_per_cabinet: { 1: items.length },
    rail_length_mm: 1800,
    free_fraction: 0.2,
    rails,
    items,
  };
}

// Колонки реек в SVG: фон зоны рейки шириной railColW − 8.
const railColumns = (svg) =>
  [...svg.matchAll(/<rect x="([\d.]+)" y="[\d.]+" width="104" height="660" rx="3" fill="#f8fafc"/g)].map((m) => Number(m[1]));

describe('cabinet-view: CLU22 и служебная полоса', () => {
  it('не рисует рейку-зазор: слот-проставка остаётся без профиля DIN', () => {
    const svg = CV.renderCabinetSvg(cabinetWithClu(), { cabinet: 1, showLegend: false });
    assert.equal(railColumns(svg).length, 3, 'три установленные рейки');
    assert.equal(svg.includes('DIN 3'), false, 'слот проставки не подписан как рейка');
    assert.ok(svg.includes('url(#cab-spacer)'), 'проставка нарисована штрихованной планкой');
    assert.ok(svg.includes('Монтажная проставка'), 'у проставки есть подсказка');
    assert.ok(svg.includes('проставок 1'), 'в подзаголовке число проставок');
    assert.ok(svg.includes('CLU22'), 'CLU22-рейка помечена');
  });

  it('ставит CLU22-рейку посередине между соседними рейками', () => {
    const svg = CV.renderCabinetSvg(cabinetWithClu(), { cabinet: 1, showLegend: false });
    const [first, clu, last] = railColumns(svg);
    assert.ok(first < clu && clu < last, 'порядок колонок сохранён');
    assert.equal(clu - first, last - clu, 'зазоры слева и справа равны — рейка по центру');
  });

  it('подписывает служебную полосу устройствами, а не «Служебная шина / ПЦ»', () => {
    const svg = CV.renderCabinetSvg(cabinetWithClu(), { cabinet: 1, showLegend: false });
    assert.equal(svg.includes('Служебная шина'), false, 'надписи-заглушки больше нет');
    assert.ok(svg.includes('Контроллер P410 ×1'), 'контроллер из зоны рейки');
    assert.ok(svg.includes('Маршрутизатор ×1'), 'маршрутизатор из зоны рейки');
    assert.ok(svg.includes('PS.4/24 ×2'), 'блоки питания из позиций шкафа');
  });

  it('serviceComposition считает устройства по зонам и позициям', () => {
    const rails = CV.buildRailsForCabinet(cabinetWithClu(), 1, 'both');
    assert.equal(rails.length, 3, 'рейка-зазор отброшена');
    assert.deepEqual(CV.serviceComposition(rails), { controllers: 1, routers: 1, powerSupplies: 2 });
  });

  it('узкий шкаф переносит блоки служебной полосы в две строки', () => {
    const psItems = Array.from({ length: 120 }, (_, k) => ({
      idx: k + 1,
      item: 'PS.4/24',
      source_row: 27,
      cabinet: 1,
      rail: 1,
      side: 'F',
      side_index: 1,
      position_mm: k * 45,
      width_mm: 45,
      channels: 0,
    }));
    const narrow = {
      used_cabinets: 1,
      cabinet_count: 1,
      rail_count: 2,
      rail_length_mm: 1800,
      free_fraction: 0.2,
      rails: [
        { rail: 1, cabinet: 1, kind: 'M', side: 'F', side_index: 1, used_mm: 1216, capacity_mm: 1216, physical_mm: 1800, ctrl_zone: true },
        { rail: 2, cabinet: 1, kind: 'M', side: 'F', side_index: 2, used_mm: 300, capacity_mm: 1216, physical_mm: 1800, switch_zone: true },
      ],
      items: psItems,
    };
    const svg = CV.renderCabinetSvg(narrow, { cabinet: 1, showLegend: false });
    const rows = new Set([...svg.matchAll(/<rect x="[\d.]+" y="([\d.]+)" width="[\d.]+" height="18" rx="3"/g)].map((m) => m[1]));
    assert.equal(rows.size, 2, 'блоки разложены в две строки');
    assert.ok(svg.includes('PS.4/24 ×120'), 'счётчик блоков питания');
  });

  it('позиция на рейке вне списка реек не теряется', () => {
    // Повреждённая раскладка: рейка 5 в items есть, в rails — нет.
    const broken = {
      used_cabinets: 1,
      cabinet_count: 1,
      rail_count: 1,
      rail_length_mm: 1800,
      free_fraction: 0.2,
      rails: [{ rail: 1, cabinet: 1, kind: 'M', side: 'F', side_index: 1, used_mm: 100, capacity_mm: 1440, physical_mm: 1800 }],
      items: [
        {
          idx: 1,
          item: 'KDI.8DC24',
          source_row: 35,
          cabinet: 1,
          rail: 5,
          side: 'F',
          side_index: 5,
          position_mm: 0,
          width_mm: 120,
          channels: 8,
        },
      ],
    };
    const rails = CV.buildRailsForCabinet(broken, 1, 'both');
    assert.equal(rails.length, 2, 'рейка из позиций появилась');
    assert.equal(rails[1].items.length, 1);
    assert.ok(CV.renderCabinetSvg(broken, { cabinet: 1, showLegend: false }).includes('KDI.8DC24'));
  });

  it('одна рейка на два слота (повреждённые данные) не перекрываются', () => {
    const broken = {
      used_cabinets: 1,
      cabinet_count: 1,
      rail_count: 2,
      rail_length_mm: 1800,
      free_fraction: 0.2,
      rails: [
        { rail: 1, cabinet: 1, kind: 'M', side: 'F', side_index: 1, used_mm: 100, capacity_mm: 1440, physical_mm: 1800 },
        { rail: 2, cabinet: 1, kind: 'M', side: 'F', side_index: 1, used_mm: 100, capacity_mm: 1440, physical_mm: 1800 },
      ],
      items: [],
    };
    const svg = CV.renderCabinetSvg(broken, { cabinet: 1, showLegend: false });
    const xs = [...svg.matchAll(/<rect x="([\d.]+)" y="[\d.]+" width="104" height="660" rx="3" fill="#f8fafc"/g)].map((m) => Number(m[1]));
    assert.equal(xs.length, 2);
    assert.ok(xs[1] - xs[0] > 104, 'вторая рейка сдвинута в следующий слот');
  });

  it('раскладка движка без проставок рисуется без штриховки', () => {
    const clean = {
      used_cabinets: 1,
      cabinet_count: 1,
      rail_count: 2,
      rail_length_mm: 1800,
      free_fraction: 0.2,
      rails: [
        { rail: 1, cabinet: 1, kind: 'M', side: 'F', side_index: 1, used_mm: 200, capacity_mm: 1440, physical_mm: 1800 },
        { rail: 2, cabinet: 1, kind: 'M', side: 'F', side_index: 2, used_mm: 100, capacity_mm: 1440, physical_mm: 1800 },
      ],
      items: [],
    };
    const svg = CV.renderCabinetSvg(clean, { cabinet: 1, showLegend: false });
    assert.equal(railColumns(svg).length, 2);
    assert.equal(svg.includes('url(#cab-spacer)'), false, 'проставок нет');
    assert.ok(svg.includes('Кабельный короб'));
  });
});
