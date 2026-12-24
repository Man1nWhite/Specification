// Опорные маршруты рассчитаны приложенным пользователем «index backup.html»,
// которого нет в репозитории. Их геометрия закреплена в
// tests/fixtures/backup-routes.json — машиночитаемой копии опорных кривых.
// Проверяем геометрию, а не реализацию: обход рядов и KVM остаются как в backup.
// Два отличия от backup — по просьбе пользователя: высота блоков зависит от числа
// строк описания (поэтому сдвинулись все Y), а связь RS-485 между шкафами выходит
// из нижней грани справа после стрелок сигналов.
const assert = require('node:assert/strict');
const test = require('node:test');
const { core, sampleState } = require('./helpers');
const { cases } = require('./fixtures/backup-routes.json');

// Доли масштаба (например, 190/7) дают длинные дроби: сверяем с точностью до сотых.
const round = pts => pts.map(([x, y]) => [Math.round(x * 100) / 100, Math.round(y * 100) / 100]);

for (const { perRow, width, routes } of cases) {
  test(`трассировка как в backup: ${perRow} блока в ряду`, () => {
    const state = sampleState();
    state.project.blocksPerRow = perRow;
    const model = core.buildScheme(state);
    assert.equal(model.width, width);
    for (const { src, tgt, pts } of routes) {
      const conn = model.conns.find(c => c.src.id === src && c.tgt.id === tgt);
      assert.ok(conn, `${src} → ${tgt}`);
      assert.deepEqual(round(conn.pts), round(pts));
    }
  });
}
