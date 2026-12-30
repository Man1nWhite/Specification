// Регрессия T26 → T28 → T29: загрузка ТЗ → скелет проекта → количества строк
// 23–56 (BOM) → раскладка по рейкам. Проверяется полный путь нового объекта на
// синтетическом PDF (tests/fixtures/tz-sample.pdf, без данных заказчика).
//
// Пробы импортируют tools/*.py (pypdf/openpyxl): системный python3 их может
// не иметь — тогда тест честно skip, а не падает. В CI зависимости ставит шаг
// pip install (см. .github/workflows/merged-ci.yml, джоба node), поэтому там
// путь выполняется целиком.
const assert = require('node:assert/strict');
const { execFileSync } = require('node:child_process');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const { ROOT } = require('./helpers');

function pythonBin() {
  const venvPy = path.join(ROOT, '.venv', 'bin', 'python');
  return fs.existsSync(venvPy) ? venvPy : 'python3';
}

function runProbe(t, code, args = []) {
  const bin = pythonBin();
  try {
    return execFileSync(bin, [...args, '-c', code], { cwd: ROOT, encoding: 'utf8' });
  } catch (err) {
    const text = String(err.stdout || '') + String(err.stderr || '') + String(err.message || '');
    if (/No module named '(pypdf|openpyxl)'|нет (pypdf|openpyxl)/.test(text) || err.code === 'ENOENT') {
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
        # Без --pdf кандидатов четыре: инструмент обязан предупредить.
        assert len(new_job.candidates()) == 4
    finally:
        new_job.PROJECTS_DIR, new_job.DEFAULT_PDF = old_dir, old_def
print('discovery ok')
`;

const EXPORT_PROBE = `
import sys
sys.path.insert(0, 'tools')
import export_spec_excel as e

wb, issues, rows, qty, no_vendor = e.build_workbook(e.DEFAULT_PROJECT)
expected = ['KP-%d' % n for n in range(1, 11)] + ['LSU-NOV']
assert wb.sheetnames == expected, wb.sheetnames
assert rows == 206 and qty == 4408
# Завод-изготовитель — только у собственных артикулов; чужие не выдумываются.
assert e.manufacturer_of('АРКС400.P410') == 'НВТ-Системы'
assert e.manufacturer_of('TREI S240HC-0') == ''
assert e.manufacturer_of('АРКС.конфигуратор.1.640') == 'НВТ-Системы'
print('export order ok')
`;

const BOM_PROBE = `
import json, subprocess, sys, tempfile
from pathlib import Path
sys.path.insert(0, 'tools')
import build_bom
build_bom._check()

# Finished job в файле не имеет раздела io_inputs: матрица берётся из
# acceptance/data/io_inputs.json, и пересчёт обязан дать те же 206 строк.
with tempfile.TemporaryDirectory() as tmp:
    out = Path(tmp) / 'p.json'
    subprocess.run([sys.executable, 'tools/build_bom.py', '--project',
                    'project/anonymised-project.json', '--out', str(out)],
                   check=True, capture_output=True)
    project = json.loads(out.read_text(encoding='utf-8'))
    assert project['specification']['total_rows'] == 206
    assert project['specification']['total_quantity'] == 4408
print('bom ok')
`;

// Полный путь нового объекта: синтетическое ТЗ → проект → BOM → раскладка →
// спецификация Excel. Числа проверяются на конкретном входе (2 пары).
const CHAIN_PROBE = `
import json, subprocess, sys, tempfile
from pathlib import Path
sys.path.insert(0, 'tools')
import new_job

pdf = Path('tests/fixtures/tz-sample.pdf')
assert pdf.is_file(), pdf
with tempfile.TemporaryDirectory() as tmp:
    out = Path(tmp) / 'project.json'
    rc = subprocess.run([sys.executable, 'tools/new_job.py', '--pdf', str(pdf),
                         '--code', 'TZ-SAMPLE-001', '--customer', 'Заказчик S',
                         '--object', 'Объект S', '--out', str(out)],
                        capture_output=True, text=True)
    assert rc.returncode == 0, rc.stderr
    project = json.loads(out.read_text(encoding='utf-8'))
    assert len(project['cabinets']) == 2
    assert len(project['io_inputs']['controller_pairs']) == 2
    assert project['specification']['rows'] == []

    sub = subprocess.run([sys.executable, 'tools/build_bom.py', '--project', str(out)],
                         capture_output=True, text=True)
    assert sub.returncode == 0, sub.stderr
    project = json.loads(out.read_text(encoding='utf-8'))
    spec = project['specification']
    assert spec['total_rows'] == 38, spec['total_rows']
    assert spec['total_quantity'] == 257, spec['total_quantity']
    # Каждое количество имеет происхождение и посчитано, а не выдумано.
    assert all(r['quantity']['status'] == 'derived' for r in spec['rows'])

    node = subprocess.run(['node', 'scripts/place-project.js', '--project', str(out)],
                          capture_output=True, text=True)
    assert node.returncode == 0, node.stderr + node.stdout
    placed = json.loads(out.read_text(encoding='utf-8'))
    assert placed['placement']['total_items'] == 72
    assert placed['tkp']['G10']['value'] == 2

    wb = subprocess.run([sys.executable, 'tools/export_spec_excel.py',
                         '--project', str(out), '--out', str(Path(tmp) / 'spec.xlsx')],
                        capture_output=True, text=True)
    assert wb.returncode == 0, wb.stderr
    assert '38 строк' in wb.stdout, wb.stdout
print('chain ok')
`;

test('new_job: clean_text/locate/parse при перекрёстных ссылках', (t) => {
  const out = runProbe(t, LOCATE_PROBE);
  if (out !== null) assert.match(out, /locate ok/);
});

test('new_job: PDF по умолчанию — finished, иначе новейшая папка', (t) => {
  const out = runProbe(t, DISCOVERY_PROBE);
  if (out !== null) assert.match(out, /discovery ok/);
});

test('export_spec_excel: листы KP-1..KP-10/LSU-NOV и завод-изготовитель', (t) => {
  const out = runProbe(t, EXPORT_PROBE);
  if (out !== null) assert.match(out, /export order ok/);
});

test('build_bom: 11 книг, матрица Табл. А.2 и 206 строк спецификации', (t) => {
  if (!fs.existsSync(path.join(ROOT, 'acceptance/data/io_inputs.json'))) {
    t.skip('нет acceptance/data/io_inputs.json (провенансные фикстуры удалены)');
    return;
  }
  const out = runProbe(t, BOM_PROBE);
  if (out !== null) assert.match(out, /BOM PASS/);
});

test('ТЗ → проект → BOM → раскладка → Excel одной цепочкой', (t) => {
  const out = runProbe(t, CHAIN_PROBE);
  if (out !== null) assert.match(out, /chain ok/);
});

test('place-project: раскладка совпадает с выводом макроса item-by-item', (t) => {
  if (!fs.existsSync(path.join(ROOT, 'acceptance/data/io_inputs.json'))) {
    t.skip('нет acceptance/data/io_inputs.json (провенансные фикстуры удалены)');
    return;
  }
  const out = execFileSync('node', ['scripts/place-project.js', '--check', '--io', 'acceptance/data/io_inputs.json'], {
    cwd: ROOT,
    encoding: 'utf8',
  });
  assert.match(out, /PLACE PASS: 1539 позиций/);
});
