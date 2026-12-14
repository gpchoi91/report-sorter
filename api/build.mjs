// API 서버를 한 파일(api-dist/server.js)로 묶고 Azure Functions 설정 파일을 함께 둔다.
// 쓰기: node api/build.mjs   → api-dist/ 폴더를 함수 앱에 올린다(zip)
import { build } from 'esbuild';
import { cpSync, mkdirSync, readFileSync, rmSync } from 'fs';
import { dirname, join } from 'path';
import { fileURLToPath } from 'url';
import { execSync } from 'child_process';

const here = dirname(fileURLToPath(import.meta.url));
const out = join(here, '..', 'api-dist');
// 무엇이 올라갔는지 알 수 있게 '앱 버전+커밋'을 넣는다(GET / 의 version)
const pkg = JSON.parse(readFileSync(join(here, '..', 'package.json'), 'utf8'));
let sha = '';
try {
  sha = execSync('git rev-parse --short HEAD', { cwd: here, stdio: ['ignore', 'pipe', 'ignore'] }).toString().trim();
} catch {
  sha = '';
}
const buildVersion = `${pkg.version}${sha ? `+${sha}` : ''}`;
rmSync(out, { recursive: true, force: true });
mkdirSync(out, { recursive: true });
await build({
  entryPoints: [join(here, 'src', 'main.ts')],
  bundle: true,
  platform: 'node',
  target: 'node22',
  format: 'cjs',
  outfile: join(out, 'server.js'),
  sourcemap: true,
  legalComments: 'none',
  logLevel: 'warning',
  define: { RS_BUILD: JSON.stringify(buildVersion) },
  // 앱 코드가 브라우저 전용 패키지를 직접 부르지 않는지(부르면 묶음이 커지거나 실패) 확인용
  external: ['@microsoft/*', '@fluentui/*', 'react', 'react-dom', '@azure/msal-browser']
});
cpSync(join(here, 'host'), out, { recursive: true });
console.log(`api-dist 준비됨: ${out} (버전 ${buildVersion})`);
