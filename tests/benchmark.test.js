// Профили бенчмарка должны оставаться валидными: проект плотный, чертёж без
// дефектов, а само измерение возвращает осмысленные числа. Пороги времени не
// проверяются — результаты зависят от машины (см. README).
const assert = require('node:assert/strict');
const test = require('node:test');
const { makeState, measure, PROFILES, main } = require('../scripts/benchmark-routing');
const { core, layoutProblems } = require('./helpers');

test('профили бенчмарка строят схему без дефектов чертежа', () => {
  assert.ok(PROFILES.length >= 2, 'профиля не меньше двух');
  const models = PROFILES.map((p) => {
    const state = makeState(p.blocksPerRow);
    const model = core.buildScheme(state);
    assert.deepEqual(layoutProblems(model), [], `профиль «${p.name}»: дефекты чертежа`);
    assert.ok(model.blocks.length >= 25, `профиль «${p.name}»: проект плотный (${model.blocks.length} блоков)`);
    return model;
  });
  // Один и тот же проект при разной раскладке по рядам: число элементов совпадает.
  assert.equal(models[0].blocks.length, models[1].blocks.length, 'блоки совпадают у профилей');
  assert.equal(models[0].conns.length, models[1].conns.length, 'связи совпадают у профилей');
});

test('main() возвращает профили из бенчмарка', () => {
  const out = main();
  assert.equal(out.node, process.version, 'информация о узле');
  assert.equal(out.platform, process.platform, 'платформа');
  assert.equal(out.arch, process.arch, 'архитектура');
  for (const p of PROFILES) {
    assert.ok(out[p.name], `профиль «${p.name}» есть в выводе`);
    assert.ok(out[p.name].blocks > 0, `профиль «${p.name}»: блоки измерены`);
    assert.ok(out[p.name].connections > 0, `профиль «${p.name}»: связи измерены`);
  }
});

test('измерение возвращает конечные перцентили и честные счётчики', () => {
  const state = makeState(PROFILES[0].blocksPerRow);
  const model = core.buildScheme(state);
  const r = measure(state, { warmup: 2, iterations: 5 });
  ['p50Ms', 'p95Ms', 'p99Ms', 'maxMs'].forEach((k) => {
    assert.ok(Number.isFinite(r[k]) && r[k] >= 0, `${k} конечен и неотрицателен`);
  });
  assert.ok(r.p50Ms <= r.p95Ms && r.p95Ms <= r.p99Ms && r.p99Ms <= r.maxMs, 'перцентили не убывают');
  assert.equal(r.blocks, model.blocks.length, 'счётчик блоков честный');
  assert.equal(r.connections, model.conns.length, 'счётчик связей честный');
  assert.equal(r.warmup, 2);
  assert.equal(r.iterations, 5);
});
