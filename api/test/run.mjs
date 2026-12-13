// 시험 묶고 돌리기: node api/test/run.mjs
import { build } from 'esbuild';
import { mkdtempSync } from 'fs';
import { tmpdir } from 'os';
import { dirname, join } from 'path';
import { fileURLToPath } from 'url';
import { spawnSync } from 'child_process';

const here = dirname(fileURLToPath(import.meta.url));
const out = join(mkdtempSync(join(tmpdir(), 'rsapi-test-')), 'api.test.cjs');
await build({ entryPoints: [join(here, 'api.test.ts')], bundle: true, platform: 'node', target: 'node22', format: 'cjs', outfile: out, logLevel: 'warning', external: ['@microsoft/*', '@fluentui/*', 'react', 'react-dom', '@azure/msal-browser'] });
const r = spawnSync(process.execPath, ['--test', out], { stdio: 'inherit' });
process.exit(r.status ?? 1);
