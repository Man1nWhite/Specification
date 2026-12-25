// Регрессия T26/T27: new_job находит таблицы при перекрёстных ссылках на
// подписи, чистит неразрывные пробелы чисел и берёт PDF по умолчанию из
// новейшей датированной папки; export_spec_excel кладёт листы в порядке
// KP-1, KP-2, …, KP-10 (не лексикографическом).
const assert = require('node:assert/strict');
const { execFileSync } = require('node:child_process');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const { ROOT } = require('./helpers');

// Пробы импортируют tools/*.py (pypdf/openpyxl): системный python3 их может
// не иметь — тогда тест честно skip, а не падает. Локально по AGENTS поднят
// .venv — берём его первым.
function runProbe(t, code) {
  const venvPy = path.join(ROOT, '.venv', 'bin', 'python');
  const bin = fs.existsSync(venvPy) ? venvPy : 'python3';
  try {
    return execFileSync(bin, ['-c', code], { cwd: ROOT, encoding: 'utf8' });
  } catch (err) {
    const text = String(err.stdout || '') + String(err.stderr || '') + String(err.message || '');
    if (/No module named '(pypdf|openpyxl)'/.test(text) || err.code === 'ENOENT') {
      t.skip('нет python с pypdf/openpyxl (нужен .venv по AGENTS)');
      return null;
    }
    throw err;
  }
}

const LOCATE_PROBE = `
import sys
sys.path.insert(0, 'tools')
import new_job

# clean_text: неразрывные пробелы (U+00A0/U+202F) -> обычные.
assert new_job.clean_text('1\\u00a0234\\u202f567') == '1 234 567'

# Подписи встречаются в перекрёстных ссылках; настоящие таблицы — ниже.
a2_row = 'КП-1 10 / 12 20 / 24 30 / 36 40 / 48 5 6 7 8'
a2_tot = 'Итого 10 / 12 20 / 24 30 / 36 40 / 48 5 6 7 8'
pages = {
    2: 'См. Табл. А.2 в приложении А',
    3: 'Таблица А.2\\n' + a2_row + '\\n' + a2_tot,
    4: 'См. Табл. 4.11 выше',
    5: 'Таблица 4.11\\nРезервированные контроллерные пары (по 3 ЦП):',
}
assert new_job.locate(pages) == {'a2': 3, 't411': 5}
pairs, totals = new_job.parse_a2(pages[3], 3, 'X')
assert pairs['КП-1']['di']['value'] == 10 and totals['ao']['value'] == 40
ctrl = new_job.parse_ctrls(pages[5], 5, 'X')
assert ctrl['value'] == 3 and ctrl['status'] == 'stated'
print('locate ok')
`;

const DISCOVERY_PROBE = `
import sys, tempfile
from pathlib import Path
sys.path.insert(0, 'tools')
import new_job

with tempfile.TemporaryDirectory() as tmp:
    base = Path(tmp)
    (base / '2026-01-15').mkdir(parents=True)
    (base / '2026-01-15' / 'a.pdf').write_bytes(b'x')
    (base / '2026-03-01').mkdir(parents=True)
    (base / '2026-03-01' / 'b.pdf').write_bytes(b'x')
    (base / '2026-03-01' / 'c.pdf').write_bytes(b'x')
    old_dir, old_def = new_job.PROJECTS_DIR, new_job.DEFAULT_PDF
    new_job.PROJECTS_DIR = base
    new_job.DEFAULT_PDF = base / '2026-11-23' / 'АСУ_ТП.pdf'
    try:
        assert new_job.find_default_pdf() == base / '2026-03-01' / 'b.pdf'
        fin = base / '2026-11-23'
        fin.mkdir()
        (fin / 'АСУ_ТП.pdf').write_bytes(b'x')
        assert new_job.find_default_pdf() == fin / 'АСУ_ТП.pdf'
        assert new_job.resolve_pdf(Path('явный.pdf')) == Path('явный.pdf')
    finally:
        new_job.PROJECTS_DIR, new_job.DEFAULT_PDF = old_dir, old_def
print('discovery ok')
`;

const EXPORT_PROBE = `
import sys
sys.path.insert(0, 'tools')
import export_spec_excel as e

wb, issues, rows, qty = e.build_workbook(e.DEFAULT_PROJECT)
expected = ['KP-%d' % n for n in range(1, 11)] + ['LSU-NOV']
assert wb.sheetnames == expected, wb.sheetnames
assert rows == 206 and qty == 4408
print('export order ok')
`;

test('new_job: clean_text/locate/parse при перекрёстных ссылках', (t) => {
  const out = runProbe(t, LOCATE_PROBE);
  if (out !== null) assert.match(out, /locate ok/);
});

test('new_job: PDF по умолчанию — finished, иначе новейшая папка', (t) => {
  const out = runProbe(t, DISCOVERY_PROBE);
  if (out !== null) assert.match(out, /discovery ok/);
});

test('export_spec_excel: листы KP-1..KP-10/LSU-NOV по порядку', (t) => {
  const out = runProbe(t, EXPORT_PROBE);
  if (out !== null) assert.match(out, /export order ok/);
});
