// 시험 묶고 돌리기: node api/test/run.mjs
import { build } from 'esbuild';
import { mkdtempSync } from 'fs';
import { tmpdir } from 'os';
import { dirname, join } from 'path';
import { fileURLToPath } from 'url';
import { spawnSync } from 'child_process';

const here = dirname(fileURLToPath(import.meta.url));
const out = join(mkdtempSync(join(tmpdir(), 'rsapi-test-')), 'api.test.cjs');
// 웹 로그인(web/auth.ts) 시험용: 브라우저 전용 꾸러미 둘은 가짜로 바꿔 끼운다(진짜 로그인은 하지 않음)
const stubs = {
  name: 'web-stubs',
  setup(b) {
    b.onResolve({ filter: /^@azure\/msal-browser$/ }, () => ({ path: join(here, 'stubs', 'msal-browser.ts') }));
    b.onResolve({ filter: /^@microsoft\/teams-js$/ }, () => ({ path: join(here, 'stubs', 'teams-js.ts') }));
  }
};
await build({
  entryPoints: [join(here, 'api.test.ts')],
  bundle: true,
  platform: 'node',
  target: 'node22',
  format: 'cjs',
  outfile: out,
  logLevel: 'warning',
  plugins: [stubs],
  external: ['@microsoft/*', '@fluentui/*', 'react', 'react-dom', '@azure/msal-browser']
});
const r = spawnSync(process.execPath, ['--test', out], { stdio: 'inherit' });
process.exit(r.status ?? 1);
