// T29: scripts/place-project.js — мост «проект → раскладка». Здесь проверяется
// то, что нельзя увидеть в --check finished job: реакция на проект без входов,
// запись G10/io_inputs и идемпотентность на повторном прогоне.
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const { buildPlacement, applyCabinets, applyWorkInputs } = require('../scripts/place-project.js');
const { ROOT } = require('./helpers');

const read = (file) => JSON.parse(fs.readFileSync(path.join(ROOT, file), 'utf8'));
const pv = (v) => (v && typeof v === 'object' && 'value' in v ? v.value : v);
const canon = (v) =>
  Array.isArray(v)
    ? v.map(canon)
    : v && typeof v === 'object'
      ? Object.fromEntries(
          Object.keys(v)
            .sort()
            .map((k) => [k, canon(v[k])]),
        )
      : v;

test('без io_inputs и без файла матрицы — понятная ошибка, а не падение движка', () => {
  const project = read('project/anonymised-project.json');
  delete project.io_inputs;
  assert.throws(() => buildPlacement(project, null), /io_inputs/);
});

test('finished job: раскладка совпадает с сохранённым выводом макроса', () => {
  const project = read('project/anonymised-project.json');
  const { section, items, rails, cabinets } = buildPlacement(project, path.join(ROOT, 'roadmap/data/io_inputs.json'));
  const saved = read('project/placement.json');
  assert.equal(items, 1539);
  assert.equal(rails, 200);
  assert.equal(cabinets, 25);
  for (const [kp, pair] of Object.entries(section.controller_pairs)) {
    assert.deepEqual(canon(pair.items), canon(saved.controller_pairs[kp].items), kp);
  }
});

test('applyWorkInputs: G10 = сумма D21, D21 уходит в io_inputs', () => {
  const project = read('project/anonymised-project.json');
  project.tkp.G10 = { ...project.tkp.G10, value: 0 };
  project.io_inputs = {
    source: { document: 'тест', page: null, locator: 'io', section: null },
    status: 'derived',
    controller_pairs: { 'KP-1': { params: { D21: 0 }, cols: {} } },
  };
  const section = {
    controller_pairs: {
      'KP-1': { saved_D21: 2, rails: [{}, {}], cabinet_count: 2, items: [] },
    },
  };
  applyWorkInputs(project, section);
  assert.equal(pv(project.tkp.G10), 2);
  assert.equal(project.io_inputs.controller_pairs['KP-1'].saved_D21, 2);
  assert.equal(project.io_inputs.controller_pairs['KP-1'].params.D21, 2);
  // Матрица столбцов не переписывается: её считает new_job из Табл. А.2.
  assert.deepEqual(project.io_inputs.controller_pairs['KP-1'].cols, {});
});

test('applyWorkInputs идемпотентен: совпавшее значение не меняет provenance', () => {
  const project = read('project/anonymised-project.json');
  const before = JSON.stringify(project.tkp.G10);
  const section = {
    controller_pairs: Object.fromEntries(
      Object.entries(project.placement.controller_pairs).map(([kp, pair]) => [kp, { saved_D21: pair.saved_D21 }]),
    ),
  };
  applyWorkInputs(project, section);
  assert.equal(JSON.stringify(project.tkp.G10), before);
});

test('applyCabinets раскладывает шкафы пары по факту и не трогает чужие пары', () => {
  const project = read('project/anonymised-project.json');
  const section = {
    controller_pairs: {
      // Две рейки в первом шкафу, одна — во втором: три шкафа в паре.
      'KP-1': {
        saved_D21: 3,
        cabinet_count: 3,
        rails: [{ cabinet: 1 }, { cabinet: 1 }, { cabinet: 2 }],
        items: [],
      },
    },
  };
  applyCabinets(project, section);
  const kp1 = project.cabinets.filter((c) => String(pv(c.kp)) === 'KP-1');
  assert.equal(kp1.length, 3, 'число шкафов пары — из раскладки');
  assert.deepEqual(
    kp1.map((c) => Number(pv(c.rail_count))),
    [2, 1, 0],
  );
  // Новые шкафы не наследуют каналы первого: Табл. А.2 даёт каналы паре, а не шкафу.
  assert.equal(pv(kp1[1].signal_totals.di), 0);
  assert.ok(pv(kp1[0].signal_totals.di) > 0, 'итоги остаются на первом шкафу');
  const kp2 = project.cabinets.filter((c) => String(pv(c.kp)) === 'KP-2');
  assert.ok(kp2.length > 0, 'пары вне раскладки сохраняются как были');
});

test('applyCabinets молчит на проекте без шкафов', () => {
  const project = { cabinets: [] };
  applyCabinets(project, { controller_pairs: {} });
  assert.deepEqual(project.cabinets, []);
});
