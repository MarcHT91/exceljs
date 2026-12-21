export default {
  '*.{js,mjs,ts}': ['prettier --write', 'eslint --fix'],
  '*.{json,md}': ['prettier --write'],
};
