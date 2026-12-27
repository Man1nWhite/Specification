'use strict';

// Регрессионные векторы листа «1» (D23:D56): округление ROUNDUP и параметры
// D14–D17/D20. Ожидаемые значения сверены с tools/build_bom.py (compute_rows),
// тот же набор зафиксирован в `--check` там же.

const assert = require('node:assert/strict');
const test = require('node:test');
const { core } = require('./helpers');

const nonZero = (rows) =>
  Object.fromEntries(
    Object.entries(rows)
      .filter(([, v]) => Number(v))
      .map(([k, v]) => [k, Number(v)]),
  );

test('ROUNDUP: 0,28 × 100 / 4 → 7 (Excel), а не 8 из-за двоичной погрешности', () => {
  const rows = nonZero(core.bomRows({ L: { signals: 100, reserve: 0 } }, { d20: 0.28, cabinets: 3 }));
  assert.equal(rows[27], 7);
});

test('D15 = 2 удваивает резерв по группе R:U (строки 32, 52)', () => {
  const rows = nonZero(core.bomRows({ R: { signals: 20, reserve: 0 } }, { d15: 2, cabinets: 3 }));
  assert.deepEqual(rows, {
    23: 1,
    24: 1,
    25: 2,
    26: 2,
    27: 2,
    32: 20,
    41: 2,
    42: 4,
    43: 6,
    45: 8,
    46: 4,
    47: 2,
    48: 2,
    52: 20,
    56: 1,
  });
});

test('D14 = 2 и D20 = 0,28: строки 27, 28, 30', () => {
  const rows = nonZero(
    core.bomRows({ L: { signals: 100, reserve: 0 }, G: { signals: 5, reserve: 0 } }, { d14: 2, d20: 0.28, cabinets: 3 }),
  );
  assert.equal(rows[27], 7);
  assert.equal(rows[28], 2);
  assert.equal(rows[30], 26);
  assert.equal(rows[49], 5);
});

test('D16 = 2, D17 = 3: строки 34, 36, 42–44', () => {
  const rows = nonZero(core.bomRows({ Y: { signals: 30, reserve: 0 }, Z: { signals: 7, reserve: 0 } }, { d16: 2, d17: 3, cabinets: 3 }));
  assert.equal(rows[33], 1);
  assert.equal(rows[34], 8);
  assert.equal(rows[36], 3);
  assert.equal(rows[42], 8);
  assert.equal(rows[43], 17);
  assert.equal(rows[44], 30);
});
