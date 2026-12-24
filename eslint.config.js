// Статический анализ JavaScript: до этого гейта не было ни на одном из
// ~2 800 строк src/ (Python при этом проверялся ruff). Запуск: npm run lint.
const js = require('@eslint/js');
const globals = require('globals');

module.exports = [
  {
    ignores: ['node_modules/**', 'vendor/**', 'index.html', 'src/styles.css'],
  },
  js.configs.recommended,
  {
    files: ['**/*.js'],
    languageOptions: {
      ecmaVersion: 2023,
      sourceType: 'script',
      globals: {
        ...globals.browser,
        ...globals.node,
        // React и htm подключаются <script> из vendor/ и живут в window.
        React: 'readonly',
        ReactDOM: 'readonly',
        htm: 'readonly',
        globalThis: 'readonly',
      },
    },
    rules: {
      // Мёртвый код и лишние привязки запрещены. Аргументы и пойманные
      // исключения, оставленные намеренно (сигнатура колбэка, catch (_)), не
      // считаем ошибкой; префикс _ — тоже.
      'no-unused-vars': ['error', { args: 'none', caughtErrors: 'none', varsIgnorePattern: '^_' }],
    },
  },
];
