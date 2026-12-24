// Линтер JavaScript (ESLint 9, flat config).
//
// Проверяются правила корректности, а не оформление: стиль уже держат
// `.gitattributes` (LF) и тесты, а полная переформатировка исходников спрятала бы
// содержательные правки в шуме. Python-часть линтует ruff (`tkp/ruff.toml`).
//
// Запуск: npm run lint   (входит в CI-джоб node вместе с тестами)
const browser = {
  window: 'readonly', document: 'readonly', self: 'readonly', globalThis: 'readonly',
  alert: 'readonly', confirm: 'readonly', console: 'readonly',
  setTimeout: 'readonly', clearTimeout: 'readonly', setInterval: 'readonly', clearInterval: 'readonly',
  URL: 'readonly', Blob: 'readonly', FileReader: 'readonly', Image: 'readonly',
  localStorage: 'readonly', navigator: 'readonly', DOMException: 'readonly', Event: 'readonly',
  KeyboardEvent: 'readonly', MutationObserver: 'readonly', HTMLElement: 'readonly',
  // Библиотеки страницы подключаются отдельными <script>: React, ReactDOM, htm,
  // SchemeCore (src/core.js) и placement (src/placement.js).
  React: 'readonly', ReactDOM: 'readonly', htm: 'readonly',
  // src/core.js и src/placement.js — UMD: проверяют `typeof module === 'object'`,
  // чтобы работать и в браузере, и через require() в тестах.
  module: 'readonly',
};
const node = {
  require: 'readonly', module: 'writable', exports: 'writable', process: 'readonly',
  __dirname: 'readonly', __filename: 'readonly', Buffer: 'readonly', console: 'readonly',
  setTimeout: 'readonly', clearTimeout: 'readonly', URL: 'readonly', TextEncoder: 'readonly',
  fetch: 'readonly',
};

module.exports = [
  {
    ignores: ['index.html', 'vendor/**', 'node_modules/**', 'src/styles.css', 'project/**', 'roadmap/**'],
  },
  {
    files: ['src/**/*.js'],
    languageOptions: { ecmaVersion: 2023, sourceType: 'script', globals: browser },
  },
  {
    files: ['scripts/**/*.js', 'tests/**/*.js', '*.js'],
    languageOptions: { ecmaVersion: 2023, sourceType: 'commonjs', globals: { ...node, ...browser } },
  },
  {
    files: ['**/*.js'],
    rules: {
      'no-undef': 'error',
      'no-unused-vars': ['error', { args: 'after-used', argsIgnorePattern: '^_', caughtErrors: 'none' }],
      'no-redeclare': 'error',
      'no-dupe-keys': 'error',
      'no-dupe-args': 'error',
      'no-duplicate-case': 'error',
      'no-unreachable': 'error',
      'no-fallthrough': 'error',
      'no-constant-condition': ['error', { checkLoops: false }],
      'no-empty': ['error', { allowEmptyCatch: true }],
      'no-var': 'error',
      'prefer-const': ['error', { destructuring: 'all' }],
      'no-prototype-builtins': 'error',
      'no-self-assign': 'error',
      'no-self-compare': 'error',
      'no-unmodified-loop-condition': 'error',
      'no-unused-private-class-members': 'error',
      'no-useless-catch': 'error',
      'require-atomic-updates': 'error',
      'use-isnan': 'error',
      'valid-typeof': 'error',
    },
  },
];
