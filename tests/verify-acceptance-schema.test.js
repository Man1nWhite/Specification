// Регрессия: check_schema в acceptance/tools/verify_acceptance.py обязан проверять
// свойства вне `properties` по схеме additionalProperties (а не пропускать их).
// Раньше при additionalProperties: {$ref} / {type} лишние ключи не проверялись.
const assert = require('node:assert/strict');
const { execFileSync } = require('node:child_process');
const test = require('node:test');
const { ROOT } = require('./helpers');

const PROBE = `
import importlib.util
spec = importlib.util.spec_from_file_location('vr', 'acceptance/tools/verify_acceptance.py')
m = importlib.util.module_from_spec(spec); spec.loader.exec_module(m)
# Тип свойства вне properties должен проверяться.
try:
    m.check_schema({'known': 1, 'extra': 123},
                   {'type': 'object', 'properties': {'known': {'type': 'integer'}},
                    'additionalProperties': {'type': 'string'}}, {})
    raise SystemExit('accepted bad additionalProperties value')
except AssertionError:
    pass
m.check_schema({'known': 1, 'extra': 'x'},
               {'type': 'object', 'properties': {'known': {'type': 'integer'}},
                'additionalProperties': {'type': 'string'}}, {})
# $ref в additionalProperties тоже должен применяться.
try:
    m.check_schema({'KP-1': 123},
                   {'type': 'object',
                    'additionalProperties': {'$ref': '#/$defs/placementGroup'},
                    'properties': {}},
                   {'$defs': {'placementGroup': {'type': 'object', 'required': ['items']}}})
    raise SystemExit('accepted bad $ref additionalProperties value')
except AssertionError:
    pass
print('additionalProperties checked')
`;

test('verify_acceptance.check_schema проверяет additionalProperties', () => {
  const out = execFileSync('python3', ['-c', PROBE], { cwd: ROOT, encoding: 'utf8' });
  assert.match(out, /additionalProperties checked/);
});
