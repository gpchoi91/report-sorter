const spfxProfile = require('@microsoft/eslint-config-spfx/lib/flat-profiles/react');

module.exports = [
  // api/는 자체 tsc·시험(api.yml)으로 검사하고, api-dist는 빌드 결과물
  { ignores: ['web/**', 'web-dist/**', 'api/**', 'api-dist/**'] },
  ...spfxProfile,
  {
    files: ['**/*.ts', '**/*.tsx'],
    languageOptions: {
      parserOptions: {
        tsconfigRootDir: __dirname,
        project: './tsconfig.json'
      }
    }
  }
];
