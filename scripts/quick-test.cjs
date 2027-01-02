// 고치는 동안 쓰는 빠른 시험: 웹 묶기와 lint 없이, 있는 시험(*.test.ts, *.test.tsx)을 그대로 바로 돌리고 타입 검사를 함께 한다.
//   node scripts/quick-test.cjs                 main과 달라진 파일에 이어진 시험만
//   node scripts/quick-test.cjs services/rooms  이름에 이 글이 든 시험 파일만(여러 개 가능)
//   node scripts/quick-test.cjs --all           시험 모두
// 하나라도 실패하거나 돌린 시험이 없으면 0이 아닌 값으로 끝난다.
// 합치기 전 점검(check.yml의 scripts/check.sh와 heft test)을 대신하지 않는다: lint, 웹 묶기, api/, web/ 는 여기서 보지 않는다.
const fs = require('fs');
const path = require('path');
const { execFileSync, spawn } = require('child_process');

const root = path.resolve(__dirname, '..');
const mod = (p) => path.join(root, 'node_modules', p);
const cache = mod('.cache/quick-test');

// ---------------------------------------------------------------- 제스트가 파일마다 부르는 바꾸기(타입 검사 없이 글자만)

let options;
function compilerOptions() {
  if (options) return options;
  const ts = require(mod('typescript'));
  const file = path.join(root, 'tsconfig.json');
  const { config, error } = ts.readConfigFile(file, ts.sys.readFile);
  if (error) throw new Error(ts.flattenDiagnosticMessageText(error.messageText, '\n'));
  const o = ts.parseJsonConfigFileContent(config, ts.sys, root).options;
  // heft가 시험용으로 만드는 lib-commonjs와 같은 설정에서, 파일 하나씩 바꾸는 데 필요한 것만 다르게 한다
  options = {
    target: o.target, jsx: o.jsx, esModuleInterop: o.esModuleInterop, importHelpers: o.importHelpers,
    experimentalDecorators: o.experimentalDecorators, strict: o.strict,
    module: ts.ModuleKind.CommonJS, isolatedModules: true, sourceMap: true, inlineSources: true
  };
  return options;
}

module.exports = {
  process(source, fileName) {
    const r = require(mod('typescript')).transpileModule(source, { compilerOptions: compilerOptions(), fileName });
    return { code: r.outputText, map: r.sourceMapText };
  },
  getCacheKey(source, fileName) {
    const h = require('crypto').createHash('sha1');
    [source, '\0', path.relative(root, fileName), '\0', require(mod('typescript')).version, JSON.stringify(compilerOptions())].forEach((x) => h.update(x));
    return h.digest('hex');
  }
};

// ---------------------------------------------------------------- 돌릴 시험 고르기

const git = (...args) => execFileSync('git', ['-c', 'core.quotePath=false', ...args], { cwd: root, encoding: 'utf8', stdio: ['ignore', 'pipe', 'ignore'] }).split('\n').filter(Boolean);

/** main과 달라진 파일(커밋한 것, 아직 안 한 것, 새 파일) */
function changedFiles() {
  let committed;
  try {
    committed = git('diff', '--name-only', 'origin/main...HEAD');
  } catch {
    // 얕게 받은 사본이라 갈라진 곳을 모르면 지금 main과 바로 견준다
    committed = git('diff', '--name-only', 'origin/main', 'HEAD');
  }
  const all = [...committed, ...git('diff', '--name-only', 'HEAD'), ...git('ls-files', '--others', '--exclude-standard')];
  return [...new Set(all)].filter((f) => fs.existsSync(path.join(root, f)));
}

function runTests(args, related) {
  const heft = mod('@rushstack/heft-jest-plugin/lib-commonjs/exports');
  const config = {
    rootDir: root,
    roots: ['<rootDir>/src'],
    testMatch: ['<rootDir>/src/**/*.test.{ts,tsx}'],
    clearMocks: true,
    testEnvironment: mod('jest-environment-jsdom'),
    testEnvironmentOptions: { url: 'http://localhost/', customExportConditions: ['require', 'node', 'umd'] },
    moduleFileExtensions: ['ts', 'tsx', 'cjs', 'js', 'json', 'node', 'css'],
    transform: {
      '\\.tsx?$': __filename,
      '\\.(css|sass|scss)$': path.join(heft, 'jest-identity-mock-transform.js'),
      '\\.(eot|gif|jpe?g|png|svg|ttf|webp|woff2?)$': path.join(heft, 'jest-string-mock-transform.js')
    },
    transformIgnorePatterns: ['\\.c?js$'],
    cacheDirectory: path.join(cache, 'jest')
  };
  const cpus = require('os').availableParallelism();
  return require(mod('@jest/core'))
    .runCLI({ _: args, $0: 'quick-test', config: JSON.stringify(config), findRelatedTests: related, silent: true, maxWorkers: Math.max(1, Math.min(3, cpus - 1)) }, [root])
    .then((r) => r.results);
}

// ---------------------------------------------------------------- 타입 검사

/** heft가 temp/sass-ts에 만드는 것과 같은 scss 이름표. 새로 받은 사본에는 없어서 여기서 만든다 */
function writeScssTypes(dir) {
  const sass = require(mod('sass-embedded'));
  for (const f of fs.readdirSync(path.join(root, 'src'), { recursive: true }).filter((x) => x.endsWith('.module.scss'))) {
    const css = sass.compile(path.join(root, 'src', f)).css.replace(/\/\*[\s\S]*?\*\/|url\([^)]*\)|:global\((?:[^()]|\([^()]*\))*\)/g, '');
    const names = [...new Set([...css.matchAll(/\.(-?[A-Za-z_][\w-]*)/g)].map((m) => m[1]))];
    const text = `declare const styles: {\n${names.map((n) => `  ${JSON.stringify(n)}: string;`).join('\n')}\n};\nexport default styles;\n`;
    const out = path.join(dir, `${f}.d.ts`);
    fs.mkdirSync(path.dirname(out), { recursive: true });
    if (!fs.existsSync(out) || fs.readFileSync(out, 'utf8') !== text) fs.writeFileSync(out, text);
  }
}

function runTypes() {
  const types = path.join(cache, 'scss-types');
  writeScssTypes(types);
  const project = path.join(cache, 'tsconfig.json');
  const compilerOptions = { noEmit: true, incremental: true, tsBuildInfoFile: path.join(cache, 'types.tsbuildinfo'), rootDirs: [path.join(root, 'src'), types] };
  fs.writeFileSync(project, JSON.stringify({ extends: path.join(root, 'tsconfig.json'), compilerOptions }));
  return new Promise((done) => {
    let out = '';
    const p = spawn(process.execPath, [mod('typescript/bin/tsc'), '-p', project, '--pretty', 'false'], { cwd: root });
    p.stdout.on('data', (d) => (out += d));
    p.stderr.on('data', (d) => (out += d));
    p.on('error', (e) => done({ ok: false, out: String(e) }));
    p.on('close', (code) => done({ ok: code === 0, out }));
  });
}

// ---------------------------------------------------------------- 시작

async function main() {
  process.chdir(root);
  if (!fs.existsSync(mod('@jest/core'))) throw new Error('꾸러미가 없습니다. 먼저 npm ci를 돌리세요.');
  let args = process.argv.slice(2);
  let related = false;
  if (args.includes('--all')) args = [];
  else if (args.some((a) => a.startsWith('-'))) throw new Error('쓰는 법은 이 파일 맨 위에 있습니다.');
  else if (!args.length) {
    const files = changedFiles();
    const other = files.filter((f) => /^(api|web)\//.test(f));
    if (other.length) console.log(`api/와 web/의 ${other.length}개 파일은 여기서 보지 않습니다. bash scripts/check.sh 로 확인하세요.`);
    args = files.filter((f) => /^src\/.*\.(tsx?|scss|json)$/.test(f)).map((f) => path.join(root, f));
    if (!args.length) throw new Error('src/에서 main과 달라진 파일이 없습니다. 시험 이름을 적거나 --all을 붙이세요.');
    console.log(`달라진 파일 ${args.length}개에 이어진 시험을 돌립니다.`);
    related = true;
  }
  fs.mkdirSync(cache, { recursive: true });
  const start = Date.now();
  const typing = runTypes();
  const tests = await runTests(args, related);
  const types = await typing;
  if (!types.ok) console.log(`\n${types.out.trim()}`);
  const ok = tests.success && tests.numPassedTests > 0 && types.ok;
  console.log(`\n${ok ? '빠른 시험 통과' : '빠른 시험 실패'}: 시험 ${tests.numPassedTests}개 통과, ${tests.numFailedTests}개 실패, 타입 ${types.ok ? '이상 없음' : '오류 있음'}, ${((Date.now() - start) / 1000).toFixed(1)}초`);
  process.exit(ok ? 0 : 1);
}

if (require.main === module) {
  main().catch((e) => {
    console.error(`빠른 시험을 돌리지 못했습니다: ${e.message}`);
    process.exit(2);
  });
}
