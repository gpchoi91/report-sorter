/**
 * 38회차 g1 배포 시험(R38F-1·R38F-2·R38C-1).
 * release.yml·api.yml의 run 셸과 .github/scripts/apiPolicyGate.mjs를 임시 폴더(가짜 git 저장소, 가짜 gh·curl)에서 돌려 본다.
 * 워크플로 자체는 돌리지 않고, GitHub·API 서버 등 바깥에는 요청하지 않는다.
 */
import * as childProcess from 'child_process';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { API_KEY_YEAR_NOTE, FORMAL_NAME_RULES, NEXT_VERSION_STEP_NOTE, ROLLBACK_24_NOTE, YEAR_STEPS } from './yearChecklist';
import { handoverFacts } from './handoverDoc';

const ROOT = path.join(__dirname, '../../../..');
const readRoot = (rel: string): string => fs.readFileSync(path.join(ROOT, rel), 'utf8');
const REL = readRoot('.github/workflows/release.yml');
const API = readRoot('.github/workflows/api.yml');
const GATE = '.github/scripts/apiPolicyGate.mjs';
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
    // 지금 저장소의 지금 운영 버전 커밋은 통과(운영 배포가 API를 올림)
    const cur = readRoot('deploy/production-version').trim().split(/\s+/)[1];
    if (bash(`git cat-file -e ${cur}^{commit}`, ROOT, {}).status === 0) expect(bash(`node ${GATE} ${cur}`, ROOT, {}).status).toBe(0);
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
    const r = step(a.dir);
    expect(r.status).toBe(1);
    expect(r.out).toContain('::error::운영 버전 v2.4.5 의 API는 지금 개인정보 지침(docs/api-privacy-policy.md)을 지키지 않아 올리지 않습니다');
    expect(r.head).toBe(a.shas[3]);
  });
  itRun('운영 버전 v2.4.6 → 그 커밋으로 바꾸고 작업 목록·금지 작업·버전을 넘김', () => {
    const a = history();
    const r = step(a.dir);
    expect([r.status, r.out]).toEqual([0, expect.any(String)]);
    expect(r.head).toBe(a.shas[2]);
    expect(r.vars).toMatch(/^ops=me meals .*my-class/m);
    expect(r.vars).toMatch(/^forbidden=students chats-recent chat-messages class-password-reset/m);
    expect(r.vars).toContain('ver=v2.4.6');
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
