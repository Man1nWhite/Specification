// Опорные маршруты рассчитаны приложенным пользователем «index backup.html»,
// которого нет в репозитории. Их геометрия закреплена в
// tests/fixtures/backup-routes.json — машиночитаемой копии опорных кривых.
// Проверяем геометрию, а не реализацию: обход рядов и KVM остаются как в backup.
// Два отличия от backup — по просьбе пользователя: высота блоков зависит от числа
// строк описания (поэтому сдвинулись все Y), а связь RS-485 между шкафами выходит
// из нижней грани справа после стрелок сигналов.
const assert = require('node:assert/strict');
const { createHash } = require('node:crypto');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const { ROOT, core, sampleState } = require('./helpers');
const meta = require('./fixtures/backup-routes.json');
const { cases } = meta;

// Пока файла нет (sha256: null и файла на диске нет) — проверка пропускается:
// эталон зафиксирован только кривыми. Как только index backup.html приложен,
// тест обязателен: изменённый без записи hash файл валит прогон.
const sourcePath = path.join(ROOT, meta._source.file);
const hasSource = fs.existsSync(sourcePath);
test(
  'эталон backup: файл и записанный SHA-256 согласованы',
  {
    skip: !hasSource && meta._source.sha256 === null ? 'эталонный файл не приложен' : false,
  },
  () => {
    assert.ok(hasSource, `${meta._source.file} должен существовать, раз sha256 записан`);
    const actual = createHash('sha256').update(fs.readFileSync(sourcePath)).digest('hex');
    if (meta._source.sha256 === null) {
      assert.fail(`файл приложен, но SHA-256 не записан в _source.sha256 (сейчас ${actual})`);
    }
    assert.equal(actual, meta._source.sha256, 'файл изменился — перепроверьте backup-routes.json');
  },
);

// Доли масштаба (например, 190/7) дают длинные дроби: сверяем с точностью до сотых.
const round = (pts) => pts.map(([x, y]) => [Math.round(x * 100) / 100, Math.round(y * 100) / 100]);

for (const { perRow, width, routes } of cases) {
  test(`трассировка как в backup: ${perRow} блока в ряду`, () => {
    const state = sampleState();
    state.project.blocksPerRow = perRow;
    const model = core.buildScheme(state);
    assert.equal(model.width, width);
    for (const { src, tgt, pts } of routes) {
      const conn = model.conns.find((c) => c.src.id === src && c.tgt.id === tgt);
      assert.ok(conn, `${src} → ${tgt}`);
      assert.deepEqual(round(conn.pts), round(pts));
    }
  });
}
