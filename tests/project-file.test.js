// T3: общий файл проекта в Structural-Scheme, FORMAT_VERSION 2, без потери provenance.
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const core = require('../src/core.js');

const ROOT = path.resolve(__dirname, '..');
const raw = JSON.parse(fs.readFileSync(path.join(ROOT, 'project/anonymised-project.json'), 'utf8'));

test('round-trip keeps provenance and all sections', () => {
  const state = core.normalizeState(raw);
  assert.equal(state.provenance['autoCabs.0.diN'].status, 'stated');
  assert.equal(state.provenance['autoCabs.0.diN'].source.page, 47);
  assert.equal(state.sections.signals_answer_key.rows.value, 9819);
  assert.equal(state.sections.placement.total_items, 1539);
  const out = core.serializeState(state);
  assert.deepEqual(JSON.parse(out), raw, 'полный файл проекта восстановлен байт-в-байт по значению');
  assert.deepEqual(core.parseState(out), state, 'round-trip устойчив');
});

test('FORMAT_VERSION 2 migrates v1 without loss', () => {
  assert.equal(core.FORMAT_VERSION, 2);
  const v1 = JSON.stringify({
    format: core.FORMAT,
    version: 1,
    project: { title: 'Схема v1' },
    autoCabs: [{ id: 'a1', name: 'ША-01', diN: 32 }],
  });
  const state = core.parseState(v1);
  assert.equal(state.project.title, 'Схема v1');
  assert.equal(state.autoCabs[0].diN, 32);
  const out = JSON.parse(core.serializeState(state));
  assert.equal(out.version, 2);
  assert.equal(out.project.title, 'Схема v1');
  assert.deepEqual(core.parseState(JSON.stringify(out)), state);
  assert.equal(core.projectFileName(state), 'structural_scheme');
});

test('merged v1 и отсутствующая вложенная версия не теряют схему и разделы', () => {
  for (const [title, scheme] of [
    ['Old merged', { format: core.FORMAT, version: 1, project: { title: 'Old merged' }, autoCabs: [{ id: 'a' }] }],
    ['No nested version', { format: core.FORMAT, project: { title: 'No nested version' }, autoCabs: [{ id: 'b' }] }],
  ]) {
    const state = core.normalizeState({
      format: 'merged-asutp-project',
      version: 1,
      meta: { fileName: 'old' },
      scheme,
    });
    assert.equal(state.project.title, title);
    assert.equal(state.autoCabs.length, 1);
    assert.equal(state.sections.meta.fileName, 'old');
    const restored = core.parseState(core.serializeState(state));
    assert.equal(restored.project.title, title);
    assert.equal(restored.autoCabs.length, 1);
    assert.equal(restored.sections.meta.fileName, 'old');
  }
});

test('merged wrapper отклоняет будущие версии и неверный формат вложенной схемы', () => {
  const scheme = { format: core.FORMAT, version: 2, project: { title: 'x' }, autoCabs: [] };
  assert.throws(
    () =>
      core.normalizeState({
        format: 'merged-asutp-project',
        version: 99,
        scheme,
      }),
    /более новом формате/,
  );
  assert.throws(
    () =>
      core.normalizeState({
        format: 'merged-asutp-project',
        version: 1,
        scheme: { ...scheme, format: 'other' },
      }),
    /неверный формат/,
  );
  assert.throws(
    () =>
      core.normalizeState({
        format: 'merged-asutp-project',
        version: 1,
        scheme: { ...scheme, version: '2' },
      }),
    /верси/,
  );
});

test('KP-1 autoCab signals DI 752 DO 203 AI 208 AO 66', () => {
  const st = core.normalizeState(raw);
  const kp1 = st.autoCabs.find((c) => c.id === 'AUTO-KP-1');
  assert.deepEqual({ diN: kp1.diN, doN: kp1.doN, aiN: kp1.aiN, aoN: kp1.aoN }, { diN: 752, doN: 203, aiN: 208, aoN: 66 });
  assert.equal(st.provenance['autoCabs.0.diN'].status, 'stated');
  assert.equal(st.provenance['autoCabs.0.diN'].source.page, 47);
});

test('projectFileName очищает разделители путей и не-строки', () => {
  assert.equal(core.projectFileName({ sections: { meta: { fileName: '../../evil' } }, project: {} }), '_evil');
  assert.equal(core.projectFileName({ sections: { meta: { fileName: 'a/b:c' } }, project: {} }), 'a_b_c');
  assert.equal(core.projectFileName({ sections: { meta: { fileName: 123 } }, project: {} }), '123');
  assert.equal(core.projectFileName({ project: { fileName: 'my scheme' } }), 'my_scheme');
  assert.equal(core.projectFileName({}), 'structural_scheme');
});

test('serializeState не падает без списков и проекта', () => {
  const out = JSON.parse(core.serializeState({ sections: { meta: {} } }));
  assert.equal(out.scheme.version, 2);
  assert.deepEqual(out.scheme.opItems, []);
  assert.deepEqual(out.scheme.autoCabs, []);
  assert.equal(out.scheme.project.title, core.PROJECT_DEFAULTS.title);
});

test('job totals DI 3205 DO 1064 AI 2257 AO 759', () => {
  const s = core.mergedSummary(core.normalizeState(raw));
  assert.equal(s.autoCabs, 11);
  assert.equal(s.racks, 5);
  assert.equal(s.netCabs, 1);
  assert.equal(s.opItems, 6);
  assert.equal(s.di, 3205);
  assert.equal(s.do, 1064);
  assert.equal(s.ai, 2257);
  assert.equal(s.ao, 759);
});
