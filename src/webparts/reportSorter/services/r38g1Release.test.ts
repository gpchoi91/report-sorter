/**
 * 38회차 g1 배포 시험(R38F-1·R38F-2·R38C-1).
 * release.yml·api.yml의 run 셸과 .github/scripts/apiPolicyGate.mjs를 임시 폴더(가짜 git 저장소, 가짜 gh·curl)에서 돌려 본다.
 * 워크플로 자체는 돌리지 않고, GitHub·API 서버 등 바깥에는 요청하지 않는다.
 */
import * as childProcess from 'child_process';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import * as ts from 'typescript';
import * as vm from 'vm';
import { API_KEY_YEAR_NOTE, FORMAL_NAME_RULES, NEXT_VERSION_STEP_NOTE, OLD_API_RUN_NOTE, ROLLBACK_24_NOTE, YEAR_STEPS } from './yearChecklist';
import { handoverFacts } from './handoverDoc';

const ROOT = path.join(__dirname, '../../../..');
const readRoot = (rel: string): string => fs.readFileSync(path.join(ROOT, rel), 'utf8');
const REL = readRoot('.github/workflows/release.yml');
const API = readRoot('.github/workflows/api.yml');
const GATE = '.github/scripts/apiPolicyGate.mjs';
const LIVE = '.github/scripts/apiLiveMain.sh';
const POLICY = readRoot('api/src/privacyPolicy.ts');

/** 워크플로 한 단계의 run 셸(들여쓰기를 벗김) */
function runOf(yml: string, step: string): string {
  const i = yml.indexOf(`- name: ${step}`);
  expect(i).toBeGreaterThan(0);
  const r = yml.indexOf('        run: |\n', i);
  const body = yml.slice(r + '        run: |\n'.length);
  const end = body.search(/\n {6}- (?:name|uses|id):|\n {2}[a-z-]+:\n|\n?$/);
  return body
    .slice(0, end < 0 ? undefined : end)
    .split('\n')
    .map((l) => l.replace(/^ {10}/, ''))
    .join('\n');
}

const canRun =
  process.platform !== 'win32' && childProcess.spawnSync('bash', ['-c', 'command -v git && command -v node && command -v sort && command -v paste'], { encoding: 'utf8' }).status === 0;
const itRun = canRun ? it : it.skip;

function bash(script: string, cwd: string, env: { [k: string]: string }): { status: number; out: string } {
  const r = childProcess.spawnSync('bash', ['-eo', 'pipefail', '-c', script], { cwd, env: { ...process.env, ...env }, encoding: 'utf8' });
  return { status: r.status === null ? -1 : r.status, out: `${r.stdout}${r.stderr}` };
}

const GIT = 'git -c user.name=t -c user.email=t@example.invalid';

/** API 모양: pre = 지침·쓰기 닫기 전(2.4.3), closed = 쓰기 닫기·키 만료만(2.4.4·2.4.5), policy = 지침 파일까지(2.4.6~) */
type ApiKind = 'pre' | 'closed' | 'policy';

interface IRepo {
  dir: string;
  shas: string[];
  add: (pkg: string, api: ApiKind, policy?: string) => string;
}

/** 가짜 저장소: 커밋마다 네 파일 버전과 api/src(ops·keys·privacyPolicy). 작업 폴더(main)에는 지금 검사 스크립트를 둠 */
function fakeRepo(commits: { pkg: string; api: ApiKind }[]): IRepo {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'r38g1-rel-'));
  const g = (args: string): string => {
    const r = bash(`${GIT} ${args}`, dir, {});
    if (r.status !== 0) throw new Error(r.out);
    return r.out.trim();
  };
  const write = (rel: string, text: string): void => {
    fs.mkdirSync(path.dirname(path.join(dir, rel)), { recursive: true });
    fs.writeFileSync(path.join(dir, rel), text);
  };
  g('init -q');
  write('deploy/.keep', '');
  write(GATE, readRoot(GATE));
  write(LIVE, readRoot(LIVE));
  const shas: string[] = [];
  const add = (pkg: string, api: ApiKind, policy: string = POLICY): string => {
    write('package.json', JSON.stringify({ name: 'x', version: pkg }));
    write('package-lock.json', JSON.stringify({ name: 'x', version: pkg, packages: { '': { version: pkg } } }));
    write('config/package-solution.json', JSON.stringify({ solution: { version: `${pkg}.0`, features: [{ version: `${pkg}.0` }] } }));
    write('src/webparts/reportSorter/services/version.ts', `export const APP_VERSION = '${pkg}';\n`);
    write('api/src/ops.ts', api === 'pre' ? `export const OPS = [];\n// ${pkg}\n` : `export const WRITES_CLOSED = true;\n// ${pkg}\n`);
    write('api/src/keys.ts', api === 'pre' ? 'export function keyName() {}\n' : 'export function keyExpired(rec) { return false; }\n');
    if (api === 'policy') write('api/src/privacyPolicy.ts', policy);
    else if (fs.existsSync(path.join(dir, 'api/src/privacyPolicy.ts'))) fs.unlinkSync(path.join(dir, 'api/src/privacyPolicy.ts'));
    g('add -A');
    g(`commit -q -m '${pkg}: 버전'`);
    const sha = g('rev-parse HEAD');
    shas.push(sha);
    // 작업 폴더는 늘 main: 지금 지침(검사 스크립트가 '지금 지침'으로 읽음)
    write('api/src/privacyPolicy.ts', POLICY);
    return sha;
  };
  commits.forEach((c) => add(c.pkg, c.api));
  return { dir, shas, add };
}

function setDeploy(dir: string, history: [string, string][], current: [string, string]): void {
  fs.writeFileSync(
    path.join(dir, 'deploy/production-history'),
    ['# 운영 배포 기록: 날짜 버전 커밋'].concat(history.map(([v, s], i) => `2026-12-${10 + i} ${v} ${s}`)).join('\n') + '\n'
  );
  fs.writeFileSync(path.join(dir, 'deploy/production-version'), `${current[0]} ${current[1]}\n`);
}

/** 운영 기록을 main에 커밋하고 origin(자기 자신)을 둠: 워크플로가 지금 main을 따로 받는 것(refs/remotes/live/main)을 흉내(39회차 R39C-2). 그 커밋 */
function publish(dir: string, msg = '운영 배포: 기록'): string {
  const r = bash(
    `${GIT} add -A && ${GIT} commit -q -m '${msg}' && git branch -M main && (git remote get-url origin >/dev/null 2>&1 || git remote add origin "$PWD") && git rev-parse HEAD`,
    dir,
    {}
  );
  expect([r.status, r.out]).toEqual([0, expect.any(String)]);
  return r.out.trim().split('\n').pop()!;
}

function gate(dir: string, args: string): { status: number; out: string } {
  return bash(`node ${GATE} ${args}`, dir, {});
}

/** '올릴 버전 정하기' → '배포 시작'(가짜 gh). 실행 요약·gh 호출·::warning:: 줄 */
function release(dir: string, input: string, skipApi = false): { mode: string; sum: string; calls: string; out: string } {
  const outFile = path.join(dir, 'gh-output');
  fs.writeFileSync(outFile, '');
  const d = bash(runOf(REL, '올릴 버전 정하기'), dir, { INPUT_VERSION: input, GITHUB_OUTPUT: outFile });
  expect([d.status, d.out]).toEqual([0, expect.any(String)]);
  const vars: { [k: string]: string } = {};
  fs.readFileSync(outFile, 'utf8')
    .split('\n')
    .filter(Boolean)
    .forEach((l) => (vars[l.slice(0, l.indexOf('='))] = l.slice(l.indexOf('=') + 1)));
  const bin = fs.mkdtempSync(path.join(os.tmpdir(), 'r38g1-bin-'));
  fs.writeFileSync(path.join(bin, 'gh'), `#!/bin/sh\necho "$@" >> "${bin}/gh-calls"\n`, { mode: 0o755 });
  const sum = path.join(bin, 'summary.md');
  const r = bash(runOf(REL, '배포 시작'), dir, {
    PATH: `${bin}:${process.env.PATH}`,
    GITHUB_STEP_SUMMARY: sum,
    MODE: vars.mode,
    VER: vars.ver,
    NEW_SHA: vars.sha,
    TOP_VER: vars.top_ver,
    TOP_SHA: vars.top_sha,
    ROLLED: vars.rolled,
    PREV_VER: vars.prev_ver,
    PREV_SHA: vars.prev_sha,
    SKIP_API: skipApi ? 'true' : 'false',
    GH_TOKEN: 'x'
  });
  expect([r.status, r.out]).toEqual([0, expect.any(String)]);
  return { mode: vars.mode, sum: fs.readFileSync(sum, 'utf8'), calls: fs.readFileSync(path.join(bin, 'gh-calls'), 'utf8'), out: r.out };
}

/** 운영 2.4.3(지침 전)·2.4.5(쓰기만 닫음)·2.4.6(지침) 기록, main 2.4.7 */
function history(): IRepo {
  const a = fakeRepo([
    { pkg: '2.4.3', api: 'pre' },
    { pkg: '2.4.5', api: 'closed' },
    { pkg: '2.4.6', api: 'policy' },
    { pkg: '2.4.7', api: 'policy' }
  ]);
  setDeploy(a.dir, [['v2.4.3', a.shas[0]], ['v2.4.5', a.shas[1]], ['v2.4.6', a.shas[2]]], ['v2.4.6', a.shas[2]]);
  return a;
}

const NOT_API = '되돌리지 않았습니다(개인정보 지침)';

/**
 * '더 엄한 지침' 시험에 더하는 칸 이름: 진짜 지침에 들어갈 리 없는 지어낸 이름(40회차 참고).
 * 진짜 지침에 학생 칸(예: 생년월일)을 더해도 이 시험들이 빈 글을 받아 실패하지 않게
 */
const FAKE_FIELD = 'zzTestOnlyField';
const STRICT_POLICY = POLICY.replace("  'senAccount',\n", `  'senAccount',\n  '${FAKE_FIELD}',\n`);

/** privacyPolicy.ts를 실제로 돌려 얻은 POLICY_OPS 작업 이름(검사 스크립트의 정규식과 다른 길로 읽음, 39회차 R39F-2) */
function realPolicyOps(text: string): string[] {
  const js = ts.transpileModule(text, { compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2019 } }).outputText;
  const mod: { exports: { POLICY_OPS?: { [k: string]: unknown } } } = { exports: {} };
  vm.runInNewContext(js, { module: mod, exports: mod.exports, require: () => ({}) });
  return Object.keys(mod.exports.POLICY_OPS || {});
}

/**
 * 지금 저장소 검사(main 단위 시험): 지금 커밋(HEAD)이 자기 개인정보 지침을 통과하고, 검사 스크립트가 POLICY_OPS를 하나도 빠뜨리지 않고 읽는지.
 * 운영 기록(deploy/production-version)은 보지 않음. 문제가 없으면 빈 목록
 */
function repoCheck(dir: string): string[] {
  const why: string[] = [];
  const g = bash(`node ${GATE} HEAD`, dir, {});
  if (g.status !== 0) why.push(`HEAD가 지침 검사에 걸림: ${g.out.trim()}`);
  const ops = bash(`node ${GATE} --ops HEAD`, dir, {});
  const text = bash('git show HEAD:api/src/privacyPolicy.ts', dir, {}).out;
  const real = realPolicyOps(text);
  const read = ops.out.trim().split(' ').filter(Boolean);
  if (ops.status !== 0 || !real.length || read.length !== real.length || real.some((n) => read.indexOf(n) < 0)) {
    why.push(`검사 스크립트가 읽은 작업 ${read.length}개, POLICY_OPS ${real.length}개: ${real.filter((n) => read.indexOf(n) < 0).join(', ')}`);
  }
  return why;
}

describe('R38F-1 지침 전 API로는 되돌리지 않는 문(apiPolicyGate.mjs)', () => {
  itRun('지침 파일이 없는 예전 API(2.4.3·2.4.5)는 막고, 지금 지침을 지키는 2.4.6~은 통과', () => {
    const a = history();
    const pre = gate(a.dir, a.shas[0]);
    expect(pre.status).toBe(1);
    expect(pre.out).toContain('개인정보 지침(api/src/privacyPolicy.ts)이 없는 예전 API');
    expect(gate(a.dir, a.shas[1]).status).toBe(1);
    expect(gate(a.dir, a.shas[2])).toEqual({ status: 0, out: '' });
    expect(gate(a.dir, 'HEAD').status).toBe(0);
  });
  itRun('지침 파일이 있어도 지금 지침보다 느슨하면 막음: 금지 작업을 풀거나·허용 목록에 없는 작업·선생님용 키로 넓힘·금지 칸을 뺌·쓰기를 엶', () => {
    const a = history();
    const looser = (from: string, to: string): string => {
      expect(POLICY).toContain(from);
      return a.add('2.4.8', 'policy', POLICY.replace(from, to));
    };
    const cases: [string, string, string][] = [
      ["  'circulars',\n", '', '지금 지침이 막은 작업을 막지 않습니다: circulars'],
      ["  me: { student: 'none', teacherKey: true },", "  me: { student: 'none', teacherKey: true },\n  'student-accounts': { student: 'numbers', teacherKey: true },", '허용 목록에 없는 작업이 열려 있습니다: student-accounts'],
      ["'admin-keys': { student: 'none', teacherKey: false },", "'admin-keys': { student: 'none', teacherKey: true },", '넓게 열린 작업이 있습니다(선생님용 키·학생 정보): admin-keys'],
      ["'course-overview': { student: 'counts', teacherKey: true },", "'course-overview': { student: 'numbers', teacherKey: true },", '넓게 열린 작업이 있습니다(선생님용 키·학생 정보): course-overview'],
      ["  'senAccount',\n", '', '지금 지침이 막은 칸을 막지 않습니다: senAccount']
    ];
    for (const [from, to, why] of cases) {
      const sha = looser(from, to);
      const r = gate(a.dir, sha);
      expect([r.status, r.out]).toEqual([1, expect.stringContaining(why)]);
    }
    // 같은 지침에 쓰기를 열었거나 키 만료를 뺀 커밋
    const open = a.add('2.4.9', 'policy');
    fs.writeFileSync(path.join(a.dir, 'api/src/ops.ts'), 'export const WRITES_CLOSED = false;\n');
    bash(`${GIT} commit -q -am open`, a.dir, {});
    const openSha = bash('git rev-parse HEAD', a.dir, {}).out.trim();
    expect(openSha).not.toBe(open);
    expect(gate(a.dir, openSha).out).toContain('쓰기 작업이 닫혀 있지 않습니다');
    // 작업 폴더(main)의 지침을 읽지 못하면 막음(지침 확인 없이 올리지 않음)
    fs.unlinkSync(path.join(a.dir, 'api/src/privacyPolicy.ts'));
    expect(gate(a.dir, a.shas[2]).out).toContain('지금 작업 폴더의 개인정보 지침');
  });
  itRun('--ops·--forbidden: 배포 확인 단계가 쓰는 작업 목록(지금 저장소)', () => {
    const ops = bash(`node ${GATE} --ops HEAD`, ROOT, {});
    expect(ops.status).toBe(0);
    const list = ops.out.trim().split(' ');
    expect(list).toEqual(expect.arrayContaining(['me', 'my-class', 'courses', 'send-chat', 'admin-keys']));
    expect(list).not.toContain('students');
    const forbidden = bash(`node ${GATE} --forbidden`, ROOT, {}).out.trim().split(' ');
    expect(forbidden).toEqual(expect.arrayContaining(['students', 'chat-messages', 'chats-recent', 'class-password-reset', 'circulars']));
    // 39회차 R39F-1·R39F-2: 지금 커밋(HEAD)만 봄. 운영 기록 커밋은 보지 않음(지침 전 버전으로 웹만 되돌린 동안·main 지침을 더 엄하게 바꾼 뒤에도 main 시험이 실패하지 않게)
    expect(repoCheck(ROOT)).toEqual([]);
  });
});

describe('R38F-1 운영 되돌리기: 지침 전 버전이면 API는 그대로 두고 웹만', () => {
  itRun('v2.4.3으로 되돌리기 → api.yml을 부르지 않고 실행 요약에 크게 알림(웹은 되돌림)', () => {
    const a = history();
    const r = release(a.dir, 'v2.4.3');
    expect(r.mode).toBe('version');
    expect(r.calls).toContain('workflow run pages.yml');
    expect(r.calls).not.toContain('api.yml');
    expect(r.sum).toContain(`- ⚠️ **API 서버는 v2.4.3(으)로 ${NOT_API}.**`);
    expect(r.sum).toContain('개인정보 지침(api/src/privacyPolicy.ts)이 없는 예전 API');
    expect(r.sum).toContain('웹만 v2.4.3(으)로 바꿨습니다');
    expect(r.out).toContain('::warning::API 서버는 v2.4.3(으)로 되돌리지 않았습니다');
    // 되돌린 동안 할 일은 그대로 찍음
    expect(r.sum).toContain('- 되돌리기(v2.4.3):');
  });
  itRun('v2.4.5(쓰기만 닫은 지침 전 API)도 같음, v2.4.6(지침)으로 되돌리기는 API도 함께', () => {
    const a = history();
    expect(release(a.dir, 'v2.4.5').calls).not.toContain('api.yml');
    const b = history();
    const r = release(b.dir, 'v2.4.6');
    expect(r.calls).toContain('workflow run api.yml --ref main -f mode=production -f confirm=production');
    expect(r.sum).not.toContain(NOT_API);
  });
  itRun("'API 서버는 그대로 두기'를 켜고 지침 전 버전으로 되돌려도 'production으로 바로 올려 주세요' 대신 지침 알림", () => {
    const a = history();
    const r = release(a.dir, 'v2.4.3', true);
    expect(r.calls).not.toContain('api.yml');
    expect(r.sum).toContain(NOT_API);
    expect(r.sum).not.toContain('production으로 바로 올려 주세요');
  });
  itRun('지금 main 올리기(버전 칸 비움)는 그대로 API도 올림', () => {
    const a = history();
    const r = release(a.dir, '');
    expect(r.mode).toBe('main');
    expect(r.calls).toContain('api.yml');
    expect(r.sum).not.toContain(NOT_API);
  });
});

describe('R38F-1 api.yml production: 운영 버전 커밋이 지침 전 API면 올리지 않음', () => {
  const step = (dir: string): { status: number; out: string; vars: string; head: string } => {
    const out = path.join(dir, 'gh-output');
    const sum = path.join(dir, 'gh-summary');
    fs.writeFileSync(out, '');
    fs.writeFileSync(sum, '');
    const r = bash(runOf(API, '운영 버전 커밋으로 바꾸기(production 만)'), dir, { GITHUB_OUTPUT: out, GITHUB_STEP_SUMMARY: sum });
    return { ...r, vars: fs.readFileSync(out, 'utf8'), head: bash('git rev-parse HEAD', dir, {}).out.trim() };
  };
  itRun('운영 버전 v2.4.5(되돌린 뒤 손으로 돌림) → ::error::로 멈추고 바꾸지 않음', () => {
    const a = history();
    setDeploy(a.dir, [['v2.4.5', a.shas[1]]], ['v2.4.5', a.shas[1]]);
    const main = publish(a.dir);
    const r = step(a.dir);
    expect(r.status).toBe(1);
    expect(r.out).toContain('::error::운영 버전 v2.4.5 의 API는 지금 개인정보 지침(docs/api-privacy-policy.md)을 지키지 않아 올리지 않습니다');
    expect(r.head).toBe(main);
  });
  itRun('운영 버전 v2.4.6 → 그 커밋으로 바꾸고 작업 목록·금지 작업·버전·커밋을 넘김', () => {
    const a = history();
    publish(a.dir);
    const r = step(a.dir);
    expect([r.status, r.out]).toEqual([0, expect.any(String)]);
    expect(r.head).toBe(a.shas[2]);
    expect(r.vars).toMatch(/^ops=me meals .*my-class/m);
    expect(r.vars).toMatch(/^forbidden=students chats-recent chat-messages class-password-reset/m);
    expect(r.vars).toContain('ver=v2.4.6');
    expect(r.vars).toContain(`sha=${a.shas[2]}`);
  });
  it('build 잡이 배포 확인 단계로 작업 목록을 넘기고, 확인 단계는 그 목록에 없는 작업만 경고로 건너뜀', () => {
    expect(API).toContain('deployed_ops: ${{ steps.prod.outputs.ops || steps.testmark.outputs.ops }}');
    expect(API).toContain('DEPLOYED_OPS: ${{ needs.build.outputs.deployed_ops }}');
    expect(API).toContain('FORBIDDEN_OPS: ${{ needs.build.outputs.forbidden_ops }}');
  });
});

/** 가짜 curl(배포 확인 단계용). FAKE_CFG: { open: 목록에 보일 작업, status: { 작업: 상태 코드 }, tools: 커넥터 도구 } */
const FAKE_CURL = `#!/usr/bin/env node
const a = process.argv.slice(2);
let fmt, out, method = 'GET', data = '', url = '';
for (let i = 0; i < a.length; i++) {
  const x = a[i];
  if (x === '-w') fmt = a[++i];
  else if (x === '-o') out = a[++i];
  else if (x === '-D') ++i;
  else if (x === '-X') method = a[++i];
  else if (x === '-d') data = a[++i];
  else if (x === '-H' || x === '-m') ++i;
  else if (/^https?:/.test(x)) url = x;
}
const cfg = JSON.parse(process.env.FAKE_CFG || '{}');
const u = new URL(url);
let code = 200, body;
if (u.pathname === '/v1/key') body = { ok: true, result: { role: 'teacher', lastDay: '2027-02-28' } };
else if (u.pathname === '/v1/ops') body = { ok: true, result: (cfg.open || []).map((name) => ({ name })) };
else if (u.pathname.startsWith('/v1/ops/')) {
  const name = decodeURIComponent(u.pathname.slice(8));
  const known = (cfg.open || []).indexOf(name) >= 0;
  code = (cfg.status || {})[name] || (name === 'send-chat' ? 403 : /^admin-/.test(name) ? 403 : known ? 200 : 404);
  body = code !== 200 ? { ok: false, error: '안 됨' } : name === 'class-reports' ? { ok: true, result: { class: '1-1', activities: [{ name: 'x', done: 0 }] } } : { ok: true, result: [] };
} else if (u.pathname === '/mcp') {
  const m = JSON.parse(data || '{}').method;
  body = m === 'initialize' ? { result: { protocolVersion: '2025-06-18' } } : m === 'tools/list' ? { result: { tools: (cfg.tools || ['me']).map((name) => ({ name })) } } : { result: { isError: false } };
}
if (!out) process.stdout.write(JSON.stringify(body));
if (fmt) process.stdout.write(fmt.replace('\\\\n', '\\n').replace('%{http_code}', String(code)));
`;

describe('R38F-2·R38C-1 배포 확인 단계: 올린 커밋에 없는 작업은 경고로 건너뛰고, 지침 확인은 늘 실패로', () => {
  const OPEN = 'me meals school-events teachers homerooms timetable free-teachers duties duty-roster weekly-plan polls trainings rooms room-week room-mine my-class class-reports class-teachers course-overview courses'.split(' ');
  const FORBIDDEN = 'students chats-recent chat-messages class-password-reset class-setuk-asks class-setuk-ask-delete setuk-asks-mine setuk-ask-done circulars circular-confirm';
  const smoke = (cfg: object, env: { [k: string]: string }): { status: number; out: string } => {
    const bin = fs.mkdtempSync(path.join(os.tmpdir(), 'r38g1-curl-'));
    fs.writeFileSync(path.join(bin, 'curl'), FAKE_CURL, { mode: 0o755 });
    return bash(runOf(API, '시험 키로 읽기 작업 확인'), bin, {
      PATH: `${bin}:${process.env.PATH}`,
      KEY: 'rst_fake',
      API_URL: 'https://api.example.invalid',
      FAKE_CFG: JSON.stringify(cfg),
      FORBIDDEN_OPS: FORBIDDEN,
      DEPLOYED_VER: 'v2.4.6',
      ...env
    });
  };
  // 지금 저장소의 작업 허용 목록(올린 커밋의 작업 목록 자리)
  const all = canRun ? bash(`node ${GATE} --ops HEAD`, ROOT, {}).out.trim() : '';
  itRun('지금 버전 그대로: 통과', () => {
    const r = smoke({ open: OPEN }, { DEPLOYED_OPS: all });
    expect([r.status, r.out]).toEqual([0, expect.stringContaining('뺀 작업·닫은 쓰기 작업이 목록에 없음')]);
    expect(r.out).not.toContain('::warning::');
  });
  itRun('되돌린 버전에 아직 없는 작업(room-mine)은 경고 한 줄로 건너뛰어 초록, 예전처럼 목록이 없으면 빨강', () => {
    const open = OPEN.filter((n) => n !== 'room-mine');
    const r = smoke({ open }, { DEPLOYED_OPS: all.replace(' room-mine', '') });
    expect(r.status).toBe(0);
    expect(r.out).toContain('::warning::room-mine: 올린 버전(v2.4.6)에 없는 작업이라 이 확인은 건너뜁니다');
    expect(smoke({ open }, { DEPLOYED_OPS: '' }).status).toBe(1);
  });
  itRun('지침 위반은 버전과 상관없이 실패: 금지 작업이 열림(200)·쓰기가 열림·목록에 금지 작업', () => {
    for (const cfg of [{ open: OPEN, status: { students: 200 } }, { open: OPEN, status: { 'circular-confirm': 200 } }, { open: OPEN, status: { 'send-chat': 400 } }, { open: [...OPEN, 'chat-messages'] }]) {
      const r = smoke(cfg, { DEPLOYED_OPS: `${all} students chat-messages` });
      expect([JSON.stringify(cfg), r.status]).toEqual([JSON.stringify(cfg), 1]);
    }
  });
});

describe('R38F-3·R38U-1·R38U-2·R38F-4·R38F-5 체크리스트·인수인계 글이 지금 API 동작대로', () => {
  const step = (id: string): string => {
    const s = YEAR_STEPS.find((x) => x.id === id);
    expect(s).toBeTruthy();
    return [s!.title, s!.what, s!.where, s!.when || '', s!.perms || '', ...(s!.cautions || [])].join(' ');
  };
  const every = JSON.stringify(YEAR_STEPS);
  const facts = handoverFacts({ rootFolder: '보고서', feedbackEmail: 'boss@test.example', dataFolder: 'D', appRootFolder: 'R' } as never)
    .map((f) => `${f.label} ${f.value}`)
    .join(' ');
  it('키 학년도 만료: 키·커넥터 다시 만들기 알림과 RS_SMOKE_KEY 바꾸기가 API 항목·3월 커넥터 항목·인수인계에 있음', () => {
    for (const w of ['2월 마지막 날', '3월 1일', 'RS_SMOKE_KEY', 'RS_SMOKE_KEY_TEST', '다시 연결', '되돌리지 말고']) expect(API_KEY_YEAR_NOTE).toContain(w);
    expect(step('apiServer')).toContain(API_KEY_YEAR_NOTE);
    expect(step('connector')).toContain(API_KEY_YEAR_NOTE);
    expect(facts).toContain(API_KEY_YEAR_NOTE);
    // 배포 항목의 시험 키 줄: 끝난 키는 건너뛰지 않고 실패(api.yml과 같은 말)
    expect(step('deploy')).toContain('학년도가 끝난 키(2월 마지막 날까지만 씀)면 건너뛰지 않고');
    expect(readRoot('.github/workflows/api.yml')).toContain('시험 키(RS_SMOKE_KEY)의 학년도가 끝났습니다');
  });
  it('뺀·닫은 API 기능(학생 이름 찾기·비밀번호 바꾸기·예약 취소·쓰기)을 있는 것처럼 쓰지 않음', () => {
    const app = `${every} ${facts} ${readRoot('src/webparts/reportSorter/components/AdminGuide.tsx')}`;
    for (const w of ['class-password-reset', 'room-cancel', 'students의 q', 'API 학생 찾기', '관리자용 키+앱 관리자만', '피클·Claude 연결에서는 관리자용 키로만']) expect(app).not.toContain(w);
    expect(FORMAL_NAME_RULES).toContain('번호·학번으로만 찾고 이름·정식 이름은 쓰지 않습니다');
    expect(step('apiServer')).toContain('쓰기 작업은 키 종류와 상관없이 닫혀 있고');
  });
  it('되돌리기 안내: 지침 전 버전이면 API는 그대로 두고 웹만(체크리스트·인수인계·README)', () => {
    expect(ROLLBACK_24_NOTE).toContain('지금 운영 그대로 두고 웹만 되돌아감');
    expect(ROLLBACK_24_NOTE).not.toContain('API도 함께 되돌아감');
    expect(every).toContain('API(피클·Claude 연결)는 v2.3.6으로 되돌아가지 않습니다');
    expect(facts).toContain('개인정보 지침 전 API(2.4.5 이하 등)로 되돌릴 때는 API는 그대로 두고 웹만 되돌아감');
    const md = readRoot('README.md');
    expect(md).toContain('API는 지금 운영 그대로 두고 웹만 되돌리며');
    expect(md).not.toContain('(API도 그 버전으로 되돌아감)');
  });
  it("‘다음 버전’ 글은 2.4.2로 굳혀 저절로 바뀌지 않는다고 안내(운영 배포 순서 ①·README·release.yml 주석)", () => {
    expect(NEXT_VERSION_STEP_NOTE).toContain('저절로 바뀌지 않습니다');
    expect(NEXT_VERSION_STEP_NOTE).not.toContain('저절로 바뀝니다');
    expect(readRoot('README.md')).not.toContain('그 숫자로 저절로 바뀝니다');
    expect(REL).not.toContain('version.ts에서 저절로 바뀜');
  });
});

describe('39회차 R39F-1 main 단위 시험은 지금 커밋만 봄(운영 기록 커밋은 보지 않음)', () => {
  itRun('지침 전 버전(v2.4.3)으로 웹만 되돌린 저장소에서도 지금 저장소 검사가 통과', () => {
    const a = history();
    setDeploy(a.dir, [['v2.4.3', a.shas[0]], ['v2.4.6', a.shas[2]], ['v2.4.3', a.shas[0]]], ['v2.4.3', a.shas[0]]);
    publish(a.dir, '운영 배포: v2.4.3');
    // 예전 시험(운영 기록 커밋을 지금 지침으로 검사)은 여기서 늘 실패했음
    expect(gate(a.dir, a.shas[0]).status).toBe(1);
    expect(repoCheck(a.dir)).toEqual([]);
  });
  itRun('main 지침을 더 엄하게 바꾼 뒤(운영 2.4.6은 아직 옛 지침)에도 통과', () => {
    const a = history();
    publish(a.dir);
    expect(POLICY).not.toContain(FAKE_FIELD);
    expect(STRICT_POLICY).not.toBe(POLICY);
    fs.writeFileSync(path.join(a.dir, 'api/src/privacyPolicy.ts'), STRICT_POLICY);
    publish(a.dir, '지침 더 엄하게');
    expect(gate(a.dir, a.shas[2]).out).toContain(`지금 지침이 막은 칸을 막지 않습니다: ${FAKE_FIELD}`);
    expect(repoCheck(a.dir)).toEqual([]);
  });
  itRun('검사 스크립트가 못 읽는 모양의 작업 줄이 있으면 실패(말없이 빠지지 않게, R39F-2)', () => {
    const a = history();
    const odd = POLICY.replace("  me: { student: 'none', teacherKey: true },", "  me: { teacherKey: true, student: 'none' },");
    expect(odd).not.toBe(POLICY);
    fs.writeFileSync(path.join(a.dir, 'api/src/privacyPolicy.ts'), odd);
    publish(a.dir, '모양 바꿈');
    const why = repoCheck(a.dir);
    expect(why.join(' ')).toContain('POLICY_OPS');
    expect(why.join(' ')).toContain('me');
  });
});

/** '올릴 버전 정하기'의 출력(가짜 저장소) */
function decide(dir: string, input: string): { [k: string]: string } {
  const outFile = path.join(dir, 'gh-output');
  fs.writeFileSync(outFile, '');
  const d = bash(runOf(REL, '올릴 버전 정하기'), dir, { INPUT_VERSION: input, GITHUB_OUTPUT: outFile });
  expect([d.status, d.out]).toEqual([0, expect.any(String)]);
  const vars: { [k: string]: string } = {};
  fs.readFileSync(outFile, 'utf8')
    .split('\n')
    .filter(Boolean)
    .forEach((l) => (vars[l.slice(0, l.indexOf('='))] = l.slice(l.indexOf('=') + 1)));
  return vars;
}

describe('39회차 R39F-2 운영 배포: 지금 main·다시 올리기는 지침에 걸리면 기록 전에 멈춤', () => {
  const CHECK = '개인정보 지침 확인(지금 main·다시 올리기는 기록 전에)';
  const check = (dir: string, input: string): { status: number; out: string; sum: string; mode: string } => {
    const v = decide(dir, input);
    const sum = path.join(dir, 'check-summary');
    fs.writeFileSync(sum, '');
    const r = bash(runOf(REL, CHECK), dir, { VER: v.ver, MODE: v.mode, NEW_SHA: v.sha, ROLLED: v.rolled, GITHUB_STEP_SUMMARY: sum });
    return { ...r, sum: fs.readFileSync(sum, 'utf8'), mode: v.mode };
  };
  it("이 단계는 '운영 버전 기록'보다 앞에 있음", () => {
    expect(REL.indexOf(`- name: ${CHECK}`)).toBeGreaterThan(REL.indexOf('- name: 버전 확인'));
    expect(REL.indexOf(`- name: ${CHECK}`)).toBeLessThan(REL.indexOf('- name: 운영 버전 기록'));
  });
  itRun('지침을 지키는 지금 main: 통과', () => {
    const a = history();
    const r = check(a.dir, '');
    expect([r.mode, r.status]).toEqual(['main', 0]);
  });
  itRun('지금 main의 API가 지침에 걸리면(쓰기를 엶) ::error::로 멈춤 — 운영 기록·웹·API 모두 그대로', () => {
    const a = history();
    a.add('2.4.8', 'policy');
    fs.writeFileSync(path.join(a.dir, 'api/src/ops.ts'), 'export const WRITES_CLOSED = false;\n');
    bash(`${GIT} commit -q -am open`, a.dir, {});
    const r = check(a.dir, '');
    expect([r.mode, r.status]).toEqual(['main', 1]);
    expect(r.out).toContain('::error::지금 main의 API가 지금 개인정보 지침(docs/api-privacy-policy.md)을 지키지 않아(쓰기 작업이 닫혀 있지 않습니다(WRITES_CLOSED)) v2.4.8 을(를) 운영에 올리지 않았습니다');
    expect(r.sum).toContain('운영 배포 멈춤(v2.4.8)');
    expect(r.sum).toContain('운영 기록·웹·API 모두 그대로');
    // 40회차 R40F-2: 지침 파일을 느슨하게 '맞추라'는 쪽으로 읽히지 않게
    expect(r.out).toContain('지침 파일(docs/api-privacy-policy.md·api/src/privacyPolicy.ts)은 느슨하게 하지 않습니다');
    expect(r.sum).toContain('지침 파일은 느슨하게 하지 않음');
    expect(`${r.out}${r.sum}`).not.toContain('지침 파일(api/src/privacyPolicy.ts)과 검사 스크립트(.github/scripts/apiPolicyGate.mjs)를 맞춘 뒤');
  });
  itRun('되돌리기(v2.4.3)·되돌린 운영 그대로 다시 올리기는 여기서 멈추지 않음(웹만 되돌림은 배포 시작이 정함)', () => {
    const a = history();
    const r = check(a.dir, 'v2.4.3');
    expect([r.mode, r.status]).toEqual(['version', 0]);
    const b = history();
    setDeploy(b.dir, [['v2.4.3', b.shas[0]], ['v2.4.6', b.shas[2]], ['v2.4.3', b.shas[0]]], ['v2.4.3', b.shas[0]]);
    const s2 = check(b.dir, 'v2.4.3');
    expect([s2.mode, s2.status]).toEqual(['same', 0]);
  });
  itRun("배포 시작 글은 mode에 맞게: 되돌린 운영 그대로 다시 올리기는 '다시 올리지 않았습니다', 되돌리기는 '되돌리지 않았습니다'", () => {
    const b = history();
    setDeploy(b.dir, [['v2.4.3', b.shas[0]], ['v2.4.6', b.shas[2]], ['v2.4.3', b.shas[0]]], ['v2.4.3', b.shas[0]]);
    const same = release(b.dir, 'v2.4.3');
    expect(same.mode).toBe('same');
    expect(same.calls).not.toContain('api.yml');
    expect(same.sum).toContain('API 서버는 v2.4.3(으)로 다시 올리지 않았습니다(개인정보 지침)');
    expect(same.sum).not.toContain(NOT_API);
    expect(same.sum).not.toContain('API 문제로 되돌리려던 것이면');
    const a = history();
    const back = release(a.dir, 'v2.4.3');
    expect(back.sum).toContain(NOT_API);
    expect(back.sum).toContain('API 문제로 되돌리려던 것이면');
    // API 실행을 시작하지 않은 되돌리기는 '이 되돌리기가 시작한 실행만 승인'이라 쓰지 않음
    expect(back.sum).toContain('이 되돌리기는 API 실행을 시작하지 않았으니 승인을 기다리는 API 실행은 모두 거절');
    expect(back.sum).not.toContain('이 되돌리기가 시작한 실행만 승인');
    const c = history();
    setDeploy(c.dir, [['v2.4.6', c.shas[2]], ['v2.4.7', c.shas[3]]], ['v2.4.7', c.shas[3]]);
    const ok = release(c.dir, 'v2.4.6');
    expect(ok.mode).toBe('version');
    expect(ok.calls).toContain('api.yml');
    expect(ok.sum).toContain('이 되돌리기가 시작한 실행만 승인');
    expect(ok.sum).toContain('옛 API 서버(피클 연결) 실행은 Re-run하지 않습니다');
  });
});

describe('39회차 R39C-2 API 운영 배포: 지금 main을 따로 받아 운영 기록·지침을 다시 봄(옛 실행 Re-run 막기)', () => {
  const build = (dir: string): { status: number; out: string; vars: string; head: string } => {
    const out = path.join(dir, 'gh-output');
    const sum = path.join(dir, 'gh-summary');
    fs.writeFileSync(out, '');
    fs.writeFileSync(sum, '');
    const r = bash(runOf(API, '운영 버전 커밋으로 바꾸기(production 만)'), dir, { GITHUB_OUTPUT: out, GITHUB_STEP_SUMMARY: sum });
    return { ...r, vars: fs.readFileSync(out, 'utf8'), head: bash('git rev-parse HEAD', dir, {}).out.trim() };
  };
  const deployCheck = (dir: string, ver: string, sha: string): { status: number; out: string } =>
    bash(runOf(API, '운영 기록·지침 다시 확인(production 만, 올리기 직전)'), dir, { BUILT_VER: ver, BUILT_SHA: sha, GITHUB_STEP_SUMMARY: path.join(dir, 'gh-summary') });
  itRun('그 뒤 운영 기록이 바뀐 옛 실행(Re-run): 빌드 잡에서 멈춤', () => {
    const a = history();
    const old = publish(a.dir, '운영 배포: v2.4.6');
    setDeploy(a.dir, [['v2.4.6', a.shas[2]], ['v2.4.7', a.shas[3]]], ['v2.4.7', a.shas[3]]);
    publish(a.dir, '운영 배포: v2.4.7');
    bash(`git checkout -q --detach ${old}`, a.dir, {});
    const r = build(a.dir);
    expect(r.status).toBe(1);
    expect(r.out).toContain('이 실행의 운영 버전은 v2.4.6');
    expect(r.out).toContain('지금 main의 운영 기록은 v2.4.7');
    expect(r.out).toContain('옛 실행은 Re-run하지 않습니다');
    expect(r.head).toBe(old);
    expect(r.vars).not.toContain('ops=');
  });
  itRun('운영 기록은 같아도 그 뒤 main 지침이 더 엄해졌으면 지금 main 지침으로 보고 멈춤(옛 실행의 지침으로는 통과)', () => {
    const a = history();
    const old = publish(a.dir, '운영 배포: v2.4.6');
    expect(STRICT_POLICY).not.toBe(POLICY);
    fs.writeFileSync(path.join(a.dir, 'api/src/privacyPolicy.ts'), STRICT_POLICY);
    publish(a.dir, '지침 더 엄하게');
    bash(`git checkout -q --detach ${old}`, a.dir, {});
    // 그 실행의 작업 폴더 지침으로만 보면 통과(예전 검사)
    expect(gate(a.dir, a.shas[2]).status).toBe(0);
    const r = build(a.dir);
    expect(r.status).toBe(1);
    expect(r.out).toContain(`지금 지침이 막은 칸을 막지 않습니다: ${FAKE_FIELD}`);
    expect(r.head).toBe(old);
  });
  itRun('지금 main을 받지 못하면 멈춤', () => {
    const a = history();
    publish(a.dir);
    bash('git remote remove origin', a.dir, {});
    const r = build(a.dir);
    expect(r.status).toBe(1);
    expect(r.out).toContain('지금 main을 받아 오지 못해');
  });
  itRun('배포 잡(Re-run failed jobs로 이 잡만 다시 돌 때): 빌드가 넘긴 버전·커밋이 지금 운영 기록과 같고 지침을 지킬 때만 통과', () => {
    const a = history();
    publish(a.dir, '운영 배포: v2.4.6');
    expect(deployCheck(a.dir, 'v2.4.6', a.shas[2]).status).toBe(0);
    const stale = deployCheck(a.dir, 'v2.4.5', a.shas[1]);
    expect([stale.status, stale.out]).toEqual([1, expect.stringContaining('옛 실행은 Re-run하지 않습니다')]);
    expect(deployCheck(a.dir, '', '').status).toBe(1);
    // 작업 폴더에 확인 때 꺼낸 것이 남지 않음
    expect(bash('git worktree list', a.dir, {}).out.trim().split('\n')).toHaveLength(1);
  });
  it('배포 잡은 지금 main을 받으려고 checkout하고, 확인은 azure 로그인·올리기 앞에 있음. 빌드 잡은 운영 커밋을 넘김', () => {
    const deploy = API.slice(API.indexOf('\n  deploy:'));
    expect(deploy.indexOf('- name: 운영 기록·지침 다시 확인(production 만, 올리기 직전)')).toBeLessThan(deploy.indexOf('uses: azure/login'));
    expect(deploy.indexOf('uses: actions/checkout@v4')).toBeLessThan(deploy.indexOf('- name: 운영 기록·지침 다시 확인'));
    expect(deploy.indexOf('uses: actions/download-artifact')).toBeGreaterThan(deploy.indexOf('uses: actions/checkout@v4'));
    expect(API).toContain('deployed_sha: ${{ steps.prod.outputs.sha }}');
    expect(API).toContain('BUILT_SHA: ${{ needs.build.outputs.deployed_sha }}');
  });
  it('옛 API 실행은 Re-run하지 않는다는 안내: 체크리스트 되돌리기·인수인계·README·api/README', () => {
    const facts = handoverFacts({ rootFolder: '보고서', feedbackEmail: 'boss@test.example', dataFolder: 'D', appRootFolder: 'R' } as never)
      .map((f) => `${f.label} ${f.value}`)
      .join(' ');
    expect(OLD_API_RUN_NOTE).toContain('Re-run하지 않습니다');
    expect(OLD_API_RUN_NOTE).toContain('2.4.7 전');
    expect(OLD_API_RUN_NOTE).not.toContain('2.4.6 이전');
    expect(OLD_API_RUN_NOTE).toContain('거절');
    expect(ROLLBACK_24_NOTE).toContain(OLD_API_RUN_NOTE);
    expect(facts).toContain(OLD_API_RUN_NOTE);
    expect(readRoot('README.md')).toContain('Re-run하지 않습니다(그때 워크플로로 다시 돌아 개인정보 지침 전 API가 다시 올라갈 수 있음');
    expect(readRoot('api/README.md')).toContain('옛 실행은 Re-run하지 말고');
  });
});

describe('40회차 R40F-2 운영 배포: 멈추는 것은 지금 main이 지침에 걸릴 때뿐, 다시 올리기의 옛 커밋만 걸리면 웹만', () => {
  const CHECK = '개인정보 지침 확인(지금 main·다시 올리기는 기록 전에)';
  const check = (dir: string, input: string): { status: number; out: string; sum: string; mode: string; rolled: string } => {
    const v = decide(dir, input);
    const sum = path.join(dir, 'check-summary');
    fs.writeFileSync(sum, '');
    const r = bash(runOf(REL, CHECK), dir, { VER: v.ver, MODE: v.mode, NEW_SHA: v.sha, ROLLED: v.rolled, GITHUB_STEP_SUMMARY: sum });
    return { ...r, sum: fs.readFileSync(sum, 'utf8'), mode: v.mode, rolled: v.rolled };
  };
  /** main 지침만 더 엄하게(지어낸 금지 칸 하나 더함, 버전 숫자 그대로) 커밋 */
  const stricter = (dir: string): void => {
    expect(POLICY).not.toContain(FAKE_FIELD);
    fs.writeFileSync(path.join(dir, 'api/src/privacyPolicy.ts'), STRICT_POLICY);
    publish(dir, '지침 더 엄하게');
  };
  const SKIP = '다시 올리지 않았습니다(개인정보 지침)';
  const HOW = '버전 칸을 비우고, 버전 숫자를 올린 지금 main을 올리면 API도 올라갑니다';
  const webOnly = (r: { calls: string; sum: string }): void => {
    expect(r.calls).toContain('workflow run pages.yml');
    expect(r.calls).not.toContain('api.yml');
    expect(r.sum).toContain(SKIP);
    expect(r.sum).toContain(`지금 지침이 막은 칸을 막지 않습니다: ${FAKE_FIELD}`);
    expect(r.sum).toContain('지금 main 지침이 이 버전보다 더 엄해');
    expect(r.sum).toContain('지침 파일은 느슨하게 하지 않습니다');
    expect(r.sum).toContain(HOW);
    expect(r.sum).not.toContain('API 문제로 되돌리려던 것이면');
  };
  itRun('다시 올리기(운영 v2.4.7 = main 버전, main 지침만 더 엄해짐): 멈추지 않고 웹만 다시 올림', () => {
    const a = history();
    setDeploy(a.dir, [['v2.4.6', a.shas[2]], ['v2.4.7', a.shas[3]]], ['v2.4.7', a.shas[3]]);
    stricter(a.dir);
    const c = check(a.dir, 'v2.4.7');
    expect([c.mode, c.status]).toEqual(['redeploy', 0]);
    expect(c.out).toContain("'배포 시작'이 웹만 다시 올리고 API는 건너뜁니다");
    expect(c.sum).toBe('');
    webOnly(release(a.dir, 'v2.4.7'));
  });
  itRun('지금 운영 버전 다시 올리기(운영 v2.4.6, main 2.4.7, main 지침만 더 엄해짐): 멈추지 않고 웹만', () => {
    const a = history();
    stricter(a.dir);
    const c = check(a.dir, 'v2.4.6');
    expect([c.mode, c.rolled, c.status]).toEqual(['same', '0', 0]);
    webOnly(release(a.dir, 'v2.4.6'));
  });
  itRun('웹만 되돌린 뒤(v2.4.5) 가장 새 버전(v2.4.7)을 다시 올리기도 웹은 올라감(예전에는 통째로 멈춤)', () => {
    const a = history();
    setDeploy(a.dir, [['v2.4.6', a.shas[2]], ['v2.4.7', a.shas[3]], ['v2.4.5', a.shas[1]]], ['v2.4.5', a.shas[1]]);
    stricter(a.dir);
    const c = check(a.dir, 'v2.4.7');
    expect([c.mode, c.rolled, c.status]).toEqual(['redeploy', '1', 0]);
    webOnly(release(a.dir, 'v2.4.7'));
  });
  itRun('지금 main 자체가 걸리면(쓰기를 엶) 다시 올리기·지금 운영 버전 다시 올리기도 멈춤(올릴 옛 커밋은 통과해도)', () => {
    const open = (dir: string): void => {
      fs.writeFileSync(path.join(dir, 'api/src/ops.ts'), 'export const WRITES_CLOSED = false;\n');
      publish(dir, 'open');
    };
    const a = history();
    setDeploy(a.dir, [['v2.4.6', a.shas[2]], ['v2.4.7', a.shas[3]]], ['v2.4.7', a.shas[3]]);
    open(a.dir);
    expect(gate(a.dir, a.shas[3]).status).toBe(0);
    const r = check(a.dir, 'v2.4.7');
    expect([r.mode, r.status]).toEqual(['redeploy', 1]);
    expect(r.out).toContain('::error::지금 main의 API가 지금 개인정보 지침');
    expect(r.out).toContain('쓰기 작업이 닫혀 있지 않습니다');
    expect(r.sum).toContain('운영 배포 멈춤(v2.4.7)');
    const b = history();
    open(b.dir);
    const s2 = check(b.dir, 'v2.4.6');
    expect([s2.mode, s2.status]).toEqual(['same', 1]);
  });
  itRun('지침 그대로인 다시 올리기는 그대로 API도 다시 올림', () => {
    const a = history();
    setDeploy(a.dir, [['v2.4.6', a.shas[2]], ['v2.4.7', a.shas[3]]], ['v2.4.7', a.shas[3]]);
    const c = check(a.dir, 'v2.4.7');
    expect([c.mode, c.status, c.out]).toEqual(['redeploy', 0, expect.stringContaining('개인정보 지침 확인: v2.4.7 통과')]);
    const r = release(a.dir, 'v2.4.7');
    expect(r.calls).toContain('workflow run api.yml --ref main -f mode=production -f confirm=production');
    expect(r.sum).not.toContain(SKIP);
  });
  // 41회차 R41U-1: 웹만 다시 올린 실행 요약이 실제 상태대로(같은 버전이면 '웹과 API 버전이 다르니' 없음, 같은 뜻 한 번, ② API 확인 없음)
  const DIFF = '웹과 API 버전이 다르니';
  const NO_API_STEP2 = '② 이 워크플로(이번 실행은 API 서버(피클 연결)를 부르지 않음(이 실행 뒤 rs-api 승인 요청이 오면 이 실행이 시작한 것이 아니니 거절. 새로 시작한 운영 배포의 승인은 그 실행 요약대로 함)';
  // 42회차 R42U-1: 되돌린 상태에서 웹만 다시 올리면 웹·API 버전이 같을 수도 있어 '다를 수 있으니', 지금 운영 API도 대개 지침을 안 지키니 되도록 빨리
  const MAY_DIFF = '웹과 API 버전이 다를 수 있으니';
  const LIVE_OLD = '지금 운영 API도 대개 이 버전이거나 그 전 버전이라 더 엄해진 지침을 아직 지키지 않습니다';
  const WHY = '까닭은 위 확인 결과입니다(대개 지금 main 지침이 이 버전보다 더 엄해져서 생김)';
  const WEB_ONLY_REDEPLOY_TAIL = '이번처럼 웹만 다시 올린 다시 올리기는 운영 기록·API가 그대로이고 웹도 멈추면 지금 운영 그대로이니 되돌리지 않고';
  const count = (text: string, w: string): number => text.split(w).length - 1;
  itRun('41회차: 다시 올리기·지금 운영 버전 다시 올리기(되돌린 상태 아님)는 웹·API가 같은 버전이라고 찍고, ② API 실행 확인 대신 승인 거절', () => {
    const a = history();
    setDeploy(a.dir, [['v2.4.6', a.shas[2]], ['v2.4.7', a.shas[3]]], ['v2.4.7', a.shas[3]]);
    stricter(a.dir);
    const r = release(a.dir, 'v2.4.7');
    expect(r.mode).toBe('redeploy');
    webOnly(r);
    expect(r.sum).not.toContain(DIFF);
    expect(r.sum).not.toContain('웹만 v2.4.7(으)로 바꿨습니다');
    expect(r.sum).toContain('웹은 v2.4.7(으)로 다시 올렸고, API(피클·Claude 연결)는 지금 운영 그대로(보통 같은 버전 v2.4.7)');
    expect(r.sum).toContain('지금 돌고 있는 API는 지금 개인정보 지침(docs/api-privacy-policy.md)을 아직 지키지 않습니다');
    expect(r.sum).toContain('rs-api 승인(Review deployments)을 기다리는 API 실행이 있으면 거절');
    expect(count(r.sum, '다시 올리지 않았습니다')).toBe(1);
    expect(count(r.sum, 'API(피클·Claude 연결)는 지금 운영 그대로')).toBe(1);
    expect(r.sum).not.toContain('지금 운영 API 그대로');
    expect(r.sum).toContain(NO_API_STEP2);
    expect(r.sum).toContain(WEB_ONLY_REDEPLOY_TAIL);
    expect(r.sum).toContain('새로 시작한 운영 배포의 승인은 그 실행 요약대로 함');
    expect(r.sum).not.toContain('② 이 워크플로(rs-api 승인 뒤');
    expect(r.out).toContain('::warning::API 서버는 v2.4.7(으)로 다시 올리지 않았습니다(개인정보 지침)');
    expect(r.out).not.toContain('웹만 v2.4.7(으)로 바꿨습니다');
    const b = history();
    stricter(b.dir);
    const s2 = release(b.dir, 'v2.4.6');
    expect(s2.mode).toBe('same');
    webOnly(s2);
    expect(s2.sum).not.toContain(DIFF);
    expect(s2.sum).toContain('보통 같은 버전 v2.4.6');
    expect(count(s2.sum, '다시 올리지 않았습니다')).toBe(1);
    // same은 운영 배포 순서를 찍지 않음(③ 확인만)
    expect(s2.sum).not.toContain('② 이 워크플로');
  });
  itRun('41회차: 되돌린 상태에서 다시 올리기·되돌린 것 다시 올리기는 웹·API가 다를 수 있어 그대로 알리고 까닭은 더 엄해진 main 지침', () => {
    const a = history();
    setDeploy(a.dir, [['v2.4.6', a.shas[2]], ['v2.4.7', a.shas[3]], ['v2.4.5', a.shas[1]]], ['v2.4.5', a.shas[1]]);
    stricter(a.dir);
    const r = release(a.dir, 'v2.4.7');
    expect(r.mode).toBe('redeploy');
    webOnly(r);
    expect(r.sum).not.toContain(DIFF);
    expect(r.sum).toContain(MAY_DIFF);
    expect(r.sum).toContain(WHY);
    expect(r.sum).not.toContain('까닭은 지금 main 지침이 이 버전보다 더 엄해졌기 때문입니다');
    expect(r.sum).toContain(LIVE_OLD);
    expect(r.sum).toContain('되도록 빨리 버전 칸을 비우고, 버전 숫자를 올린 지금 main을 올리면 API도 올라갑니다');
    expect(r.out).toContain('지금 운영 API도 대개 더 엄해진 지침을 아직 지키지 않으니 되도록 빨리');
    expect(r.sum).toContain(NO_API_STEP2);
    // 되돌린 상태의 다시 올리기는 운영 기록이 바뀌므로 '되돌리지 않고' 꼬리 없음(예전 되돌리기 안내 그대로)
    expect(r.sum).not.toContain(WEB_ONLY_REDEPLOY_TAIL);
    // 되돌린 것 다시 올리기(운영 v2.4.6을 v2.4.5로 되돌린 뒤 v2.4.6, main 2.4.7)
    const b = history();
    setDeploy(b.dir, [['v2.4.3', b.shas[0]], ['v2.4.6', b.shas[2]], ['v2.4.5', b.shas[1]]], ['v2.4.5', b.shas[1]]);
    stricter(b.dir);
    const t = release(b.dir, 'v2.4.6');
    expect(t.mode).toBe('restore');
    webOnly(t);
    expect(t.sum).not.toContain(DIFF);
    expect(t.sum).toContain(MAY_DIFF);
    expect(t.sum).toContain(WHY);
    // 지침 전 v2.4.5로 웹만 되돌렸으니 지금 운영 API는 걸린 v2.4.6 그대로: 지금 운영 API도 지침을 안 지킨다고 알림
    expect(t.sum).toContain(LIVE_OLD);
    expect(t.sum).toContain('되도록 빨리');
  });
  itRun('41회차: 되돌린 운영 그대로 다시 올리기는 까닭을 맞게(지침 전 버전이면 지침 전, 아니면 되돌린 상태를 끝낼 때 맞춰짐)', () => {
    // 지침 전 버전(v2.4.5)으로 되돌린 운영을 그대로 다시 올림: main 지침은 그대로
    const a = history();
    setDeploy(a.dir, [['v2.4.3', a.shas[0]], ['v2.4.6', a.shas[2]], ['v2.4.5', a.shas[1]]], ['v2.4.5', a.shas[1]]);
    const r = release(a.dir, 'v2.4.5');
    expect(r.mode).toBe('same');
    expect(r.calls).not.toContain('api.yml');
    expect(r.sum).toContain('- ⚠️ **API 서버는 v2.4.5(으)로 다시 올리지 않았습니다(개인정보 지침).**');
    expect(r.sum).toContain('올릴 버전(v2.4.5)이 개인정보 지침 전 버전이라 API(피클·Claude 연결)는 지금 운영 그대로');
    expect(r.sum).toContain('확인 결과: ');
    expect(r.sum).not.toContain('지침 전 버전이라(');
    expect(r.sum).not.toContain(LIVE_OLD);
    expect(r.sum).not.toContain('지금 main 지침이 이 버전보다');
    expect(r.sum).not.toContain(HOW);
    expect(r.sum).toContain(DIFF);
    expect(r.sum).toContain('- 되돌린 운영 그대로(v2.4.5');
    expect(r.out).toContain('올릴 버전이 지침 전 버전이라');
    // 지침을 지키는 v2.4.6으로 되돌린 운영을 그대로 다시 올림: main 지침만 더 엄해짐
    const b = history();
    setDeploy(b.dir, [['v2.4.6', b.shas[2]], ['v2.4.7', b.shas[3]], ['v2.4.6', b.shas[2]]], ['v2.4.6', b.shas[2]]);
    stricter(b.dir);
    const s2 = release(b.dir, 'v2.4.6');
    expect(s2.mode).toBe('same');
    expect(s2.calls).not.toContain('api.yml');
    expect(s2.sum).not.toContain(DIFF);
    expect(s2.sum).toContain(MAY_DIFF);
    expect(s2.sum).toContain(WHY);
    expect(s2.sum).toContain(LIVE_OLD);
    expect(s2.sum).toContain('되돌린 까닭이 풀리는 대로 되도록 빨리 되돌린 상태를 끝냅니다');
    expect(s2.sum).not.toContain('되돌린 상태를 끝낼 때');
    expect(s2.sum).not.toContain(HOW);
  });
  itRun("41회차: 'API 서버는 그대로 두기'를 켠 지금 main 올리기는 ②에 Run workflow로 새로 시작한 실행만 승인", () => {
    const a = history();
    const r = release(a.dir, '', true);
    expect(r.mode).toBe('main');
    expect(r.calls).not.toContain('api.yml');
    expect(r.sum).toContain('② 이 워크플로(이번 실행은 API 서버(피클 연결)를 부르지 않음(rs-api 승인 요청이 오면 위 경고대로 Run workflow로 새로 시작한 실행만 승인하고 나머지는 거절)');
    const b = history();
    const n = release(b.dir, '');
    expect(n.calls).toContain('api.yml');
    expect(n.sum).toContain('② 이 워크플로(rs-api 승인 뒤 Deploy web version to GitHub Pages와 API 서버(피클 연결) 두 실행 모두 성공 확인');
  });
  it('API 다시 올리는 법 글이 한 뜻(옛 실행 Re-run 말고 새로 실행)', () => {
    const notes = [OLD_API_RUN_NOTE, API_KEY_YEAR_NOTE, readRoot('README.md'), readRoot('api/README.md'), REL, readRoot(LIVE), JSON.stringify(YEAR_STEPS)].join('\n');
    expect(notes).not.toContain('늘 ‘운영 배포 / 되돌리기’로');
    expect(notes).not.toContain('늘 `운영 배포 / 되돌리기`로');
    expect(notes).not.toContain('production으로 바로 올려 주세요');
    expect(notes).not.toContain('그 실행을 다시 돌립니다');
    expect(notes).not.toContain('2.4.6 이전');
    expect(OLD_API_RUN_NOTE).toContain('새로 실행합니다');
    expect(OLD_API_RUN_NOTE).toContain('Run workflow에서 production');
    expect(API_KEY_YEAR_NOTE).toContain('옛 실행 Re-run 아님');
    expect(readRoot('README.md')).toContain('Run workflow에서 production');
    expect(REL).toContain('Run workflow에서 production으로 새로 올려 주세요');
  });
});
