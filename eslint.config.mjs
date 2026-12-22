import js from '@eslint/js';
import prettier from 'eslint-config-prettier';
import globals from 'globals';

const sharedGlobals = {
  ...globals.node,
  ...globals.browser,
  ...globals.mocha,
  ...globals.jasmine,
  verquire: 'readonly',
};

const rules = {
  'arrow-body-style': 'off',
  'arrow-parens': ['error', 'as-needed'],
  'class-methods-use-this': 'off',
  'comma-dangle': [
    'error',
    {
      arrays: 'always-multiline',
      objects: 'always-multiline',
      imports: 'always-multiline',
      exports: 'always-multiline',
      functions: 'never',
    },
  ],
  'default-case': 'off',
  'func-names': ['off', 'never'],
  'global-require': 'off',
  // migrated from the retired .eslintrc (exceljs/exceljs#2867); eslint-plugin-import
  // is not loaded in this flat config, so the rule is inert unless the plugin is added
  'import/extensions': 'off',
  'grouped-accessor-pairs': 'off',
  'max-len': ['error', {code: 120, ignoreComments: true, ignoreStrings: true}],
  'no-await-in-loop': 'off',
  'no-console': ['error', {allow: ['warn']}],
  'no-unassigned-vars': 'off',
  'no-useless-assignment': 'off',
  'no-continue': 'off',
  'no-mixed-operators': 'off',
  'no-multi-assign': 'off',
  'no-param-reassign': 'off',
  'no-path-concat': 'off',
  'no-plusplus': 'off',
  'no-promise-executor-return': 'off',
  'no-prototype-builtins': 'off',
  'no-restricted-syntax': ['error', 'ForInStatement', 'LabeledStatement', 'WithStatement'],
  'no-return-assign': 'off',
  'no-trailing-spaces': ['error', {skipBlankLines: true}],
  'no-underscore-dangle': ['off', {allowAfterThis: true, allowAfterSuper: true}],
  'no-unused-vars': [
    'error',
    {vars: 'all', args: 'none', caughtErrors: 'none', ignoreRestSiblings: true},
  ],
  'no-use-before-define': ['error', {variables: false, classes: false, functions: false}],
  'object-curly-spacing': ['error', 'never'],
  'object-property-newline': ['off', {allowMultiplePropertiesPerLine: true}],
  'prefer-arrow-callback': 'off',
  'prefer-destructuring': ['warn', {array: false, object: true}],
  'prefer-object-spread': 'off',
  'prefer-rest-params': 'off',
  quotes: ['error', 'single'],
  radix: 'off',
  semi: ['error', 'always'],
  'space-before-function-paren': [
    'error',
    {anonymous: 'never', named: 'never', asyncArrow: 'always'},
  ],
  strict: 'off',
};

export default [
  {
    ignores: [
      'build/**',
      'coverage/**',
      'dist/**',
      'node_modules/**',
      'out/**',
      'spec/manual/public/**',
    ],
  },
  js.configs.recommended,
  prettier,
  {
    files: ['**/*.{js,cjs}'],
    languageOptions: {
      ecmaVersion: 'latest',
      sourceType: 'commonjs',
      globals: sharedGlobals,
    },
    linterOptions: {
      reportUnusedDisableDirectives: 'off',
    },
    rules,
  },
  {
    files: ['**/*.mjs'],
    languageOptions: {
      ecmaVersion: 'latest',
      sourceType: 'module',
      globals: sharedGlobals,
    },
    linterOptions: {
      reportUnusedDisableDirectives: 'off',
    },
    rules: {
      ...rules,
      'no-console': 'off',
    },
  },
  {
    files: ['spec/**/*.js'],
    rules: {
      'array-bracket-spacing': 'off',
      'brace-style': 'off',
      'max-len': 'off',
      'no-new': 'off',
      'no-sparse-arrays': 'off',
      'no-underscore-dangle': 'off',
      'object-property-newline': 'off',
      'prefer-object-spread': 'off',
    },
  },
  {
    files: ['test/**/*.js'],
    rules: {
      'max-len': 'off',
      'no-console': 'off',
      'no-new': 'off',
      'no-underscore-dangle': 'off',
      'spaced-comment': 'off',
    },
  },
];
