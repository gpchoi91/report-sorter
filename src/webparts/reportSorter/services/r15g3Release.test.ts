/**
 * 15회차 g3 배포 시험(R15F-2·R15F-5·R15F-6).
 * release.yml·pages.yml의 run 셸을 그대로 잘라 임시 폴더(가짜 git 저장소, 가짜 gh·npx)에서 bash로 돌려 본다.
 * 워크플로 자체는 돌리지 않고, GitHub 등 바깥에는 요청하지 않는다.
 */
import * as childProcess from 'child_process';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { GRAPH_RUNBOOK_VERSION } from './graphRunbook';

const ROOT = path.join(__dirname, '../../../..');
const readRoot = (rel: string): string => fs.readFileSync(path.join(ROOT, rel), 'utf8');
const REL = readRoot('.github/workflows/release.yml');

/** 워크플로 한 단계의 run 셸(들여쓰기를 벗김) */
function runOf(yml: string, step: string): string {
  const i = yml.indexOf(`- name: ${step}\n`);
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
  process.platform !== 'win32' && childProcess.spawnSync('bash', ['-c', 'command -v git && command -v node && command -v sort'], { encoding: 'utf8' }).status === 0;
const itRun = canRun ? it : it.skip;

function bash(script: string, cwd: string, env: { [k: string]: string }): { status: number; out: string } {
  const r = childProcess.spawnSync('bash', ['-eo', 'pipefail', '-c', script], { cwd, env: { ...process.env, ...env }, encoding: 'utf8' });
  return { status: r.status === null ? -1 : r.status, out: `${r.stdout}${r.stderr}` };
}

const RB = 'src/webparts/reportSorter/services/graphRunbook.ts';

/** 가짜 저장소: 커밋마다 package.json 버전·실행기 버전. 운영 기록·운영 버전은 커밋 sha로 채움 */
function fakeRepo(commits: { pkg: string; rb?: number }[]): { dir: string; shas: string[] } {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'r15g3-rel-'));
  const g = (args: string): string => {
    const r = bash(`git -c user.name=t -c user.email=t@example.invalid ${args}`, dir, {});
    if (r.status !== 0) throw new Error(r.out);
    return r.out.trim();
  };
  g('init -q');
  fs.mkdirSync(path.join(dir, 'deploy'));
  fs.mkdirSync(path.join(dir, path.dirname(RB)), { recursive: true });
  const shas: string[] = [];
  for (const c of commits) {
    fs.writeFileSync(path.join(dir, 'package.json'), JSON.stringify({ name: 'x', version: c.pkg }));
    if (c.rb !== undefined) fs.writeFileSync(path.join(dir, RB), `export const GRAPH_RUNBOOK_VERSION = ${c.rb};\n`);
    else if (fs.existsSync(path.join(dir, RB))) fs.unlinkSync(path.join(dir, RB));
    g('add -A');
    g(`commit -q -m '${c.pkg}: 버전'`);
    shas.push(g('rev-parse HEAD'));
  }
  return { dir, shas };
}

/** 운영 기록(버전·sha 쌍)과 지금 운영 버전 줄을 씀 */
function setDeploy(dir: string, history: [string, string][], current: [string, string] | undefined): void {
  fs.writeFileSync(
    path.join(dir, 'deploy/production-history'),
    ['# 운영 배포 기록: 날짜 버전 커밋'].concat(history.map(([v, s], i) => `2026-12-${10 + i} ${v} ${s}`)).join('\n') + '\n'
  );
  if (current) fs.writeFileSync(path.join(dir, 'deploy/production-version'), `${current[0]} ${current[1]}\n`);
}

function decide(dir: string, input: string): { status: number; out: string; vars: { [k: string]: string } } {
  const outFile = path.join(dir, 'gh-output');
  fs.writeFileSync(outFile, '');
  const r = bash(runOf(REL, '올릴 버전 정하기'), dir, { INPUT_VERSION: input, GITHUB_OUTPUT: outFile });
  const vars: { [k: string]: string } = {};
  fs.readFileSync(outFile, 'utf8')
    .split('\n')
    .filter(Boolean)
    .forEach((l) => (vars[l.slice(0, l.indexOf('='))] = l.slice(l.indexOf('=') + 1)));
  return { ...r, vars };
}

/** '올릴 버전 정하기' 결과로 '배포 시작'을 돌려 실행 요약을 받음(가짜 gh) */
function release(dir: string, input: string, extraEnv: { [k: string]: string } = {}): { mode: string; sum: string } {
  const d = decide(dir, input);
  expect(d.status).toBe(0);
  const bin = fs.mkdtempSync(path.join(os.tmpdir(), 'r15g3-bin-'));
  fs.writeFileSync(path.join(bin, 'gh'), `#!/bin/sh\necho "$@" >> "${bin}/gh-calls"\n`, { mode: 0o755 });
  const sum = path.join(bin, 'summary.md');
  const r = bash(runOf(REL, '배포 시작'), dir, {
    PATH: `${bin}:${process.env.PATH}`,
    GITHUB_STEP_SUMMARY: sum,
    MODE: d.vars.mode,
    VER: d.vars.ver,
    NEW_SHA: d.vars.sha,
    TOP_VER: d.vars.top_ver,
    TOP_SHA: d.vars.top_sha,
    ROLLED: d.vars.rolled,
    PREV_VER: d.vars.prev_ver,
    PREV_SHA: d.vars.prev_sha,
    SKIP_API: 'false',
    GH_TOKEN: 'x',
    ...extraEnv
  });
  expect([r.status, r.out]).toEqual([0, expect.any(String)]);
  expect(fs.readFileSync(path.join(bin, 'gh-calls'), 'utf8')).toContain('workflow run pages.yml');
  return { mode: d.vars.mode, sum: fs.readFileSync(sum, 'utf8') };
}

describe('R15F-2 실행 요약: 실행기 버전이 바뀐 배포에만 ‘다시 준비하기’', () => {
  itRun('바뀌면 vN(지금까지 vM) 다시 준비하기, 같으면 하지 않음, 못 읽으면 조건 문장', () => {
    // 2.4.1(v26) 운영 → main 2.4.2(v27)
    const a = fakeRepo([{ pkg: '2.4.1', rb: 26 }, { pkg: '2.4.2', rb: 27 }]);
    setDeploy(a.dir, [['v2.4.1', a.shas[0]]], ['v2.4.1', a.shas[0]]);
    const up = release(a.dir, '');
    expect(up.mode).toBe('main');
    expect(up.sum).toContain("- 실행기 v27(지금까지 v26): 배포 뒤 관리 › 실행기에서 '자동 작업 다시 준비하기'를 한 번");
    expect(up.sum).toContain('- 운영 배포 순서:');
    // 2.4.2(v27) 운영 → main 2.4.3(v27): 다시 준비하기 없음
    const b = fakeRepo([{ pkg: '2.4.2', rb: 27 }, { pkg: '2.4.3', rb: 27 }]);
    setDeploy(b.dir, [['v2.4.2', b.shas[0]]], ['v2.4.2', b.shas[0]]);
    const same = release(b.dir, '').sum;
    expect(same).toContain("- 실행기 v27: 운영에 올린 가장 새 버전(v2.4.2)과 같은 실행기라 '자동 작업 다시 준비하기'는 하지 않습니다");
    expect(same).not.toContain('지금까지 v');
    // 지난 운영 커밋에 graphRunbook.ts가 없으면(읽지 못함) 조건 문장
    const c = fakeRepo([{ pkg: '2.4.1' }, { pkg: '2.4.2', rb: 27 }]);
    setDeploy(c.dir, [['v2.4.1', c.shas[0]]], ['v2.4.1', c.shas[0]]);
    expect(release(c.dir, '').sum).toContain("- 실행기 v27: 지난 운영 버전의 실행기 버전을 읽지 못했습니다. 관리 첫 화면에 '실행기가 예전 버전입니다'가 뜨면");
  });
  itRun("'버전 확인'이 기록된 커밋(sha)으로 바꾸면 그 커밋의 실행기 버전으로 봄", () => {
    const a = fakeRepo([{ pkg: '2.4.1', rb: 26 }, { pkg: '2.4.2', rb: 27 }]);
    setDeploy(a.dir, [['v2.4.1', a.shas[0]]], ['v2.4.1', a.shas[0]]);
    expect(release(a.dir, '', { sha: a.shas[0] }).sum).toContain('- 실행기 v26: 운영에 올린 가장 새 버전(v2.4.1)과 같은 실행기');
  });
  // 16회차 R16F-4: 이번 버전이 가장 새 버전이면 그 바로 앞 운영 버전과 비교(아직 안 했으면 한 번). 자세한 것은 r16g3Release
  itRun('되돌린 동안(운영 2.4.1, 가장 새 2.4.2) 2.4.2 다시 올리기: 그 앞 운영 버전(2.4.1)과 비교', () => {
    const a = fakeRepo([{ pkg: '2.4.1', rb: 26 }, { pkg: '2.4.2', rb: 27 }]);
    setDeploy(a.dir, [['v2.4.1', a.shas[0]], ['v2.4.2', a.shas[1]], ['v2.4.1', a.shas[0]]], ['v2.4.1', a.shas[0]]);
    const re = release(a.dir, 'v2.4.2');
    expect(re.mode).toBe('redeploy');
    expect(re.sum).toContain('- 실행기 v27(그 앞 운영 버전 v2.4.1는 v26): v2.4.2을(를) 처음 올린 뒤');
  });
  it('release.yml에 실행기 버전을 박아 둔 요약 줄이 없음(주석은 v27에 들어간 일의 설명)', () => {
    const run = runOf(REL, '배포 시작');
    expect(run).not.toMatch(/실행기 v\d/);
    expect(run).toContain("grep -o 'GRAPH_RUNBOOK_VERSION = [0-9]*'");
    expect(REL).toContain('#     실행기 v27:');
    expect(readRoot('README.md')).toContain(`**실행기 v${GRAPH_RUNBOOK_VERSION}**`);
    expect(readRoot(RB)).toMatch(/GRAPH_RUNBOOK_VERSION = \d+/);
  });
});

describe('R15F-5 지금 운영 버전 다시 올리기·되돌린 뒤 다시 올리기', () => {
  itRun('main 버전 숫자를 먼저 올린 뒤 지금 운영 버전을 적으면 mode=same(되돌리기 아님, ③ 확인만)', () => {
    const a = fakeRepo([{ pkg: '2.4.1', rb: 27 }, { pkg: '2.4.2', rb: 27 }]);
    setDeploy(a.dir, [['v2.4.0', a.shas[0]], ['v2.4.1', a.shas[0]]], ['v2.4.1', a.shas[0]]);
    const r = release(a.dir, 'v2.4.1');
    expect(r.mode).toBe('same');
    expect(r.sum).toContain('- 지금 운영 버전 다시 올리기(v2.4.1): 운영에 있는 버전을 그대로 다시 올렸습니다(되돌리기 아님)');
    expect(r.sum).toContain('③ Teams를 닫았다 다시 열고');
    expect(r.sum).not.toContain('- 되돌리기(');
    expect(r.sum).not.toContain('- 운영 배포 순서:');
    expect(r.sum).not.toContain('- 실행기 v');
    // 예전 버전은 그대로 되돌리기
    const back = release(a.dir, 'v2.4.0');
    expect(back.mode).toBe('version');
    expect(back.sum).toContain('- 되돌리기(v2.4.0)');
  });
  itRun('되돌린 운영에서 다시 올리면(main·다시 올리기) 되돌린 동안 바뀐 것 확인 줄, 되돌리지 않았으면 없음', () => {
    const a = fakeRepo([{ pkg: '2.4.1', rb: 26 }, { pkg: '2.4.2', rb: 27 }]);
    setDeploy(a.dir, [['v2.4.1', a.shas[0]], ['v2.4.2', a.shas[1]], ['v2.4.1', a.shas[0]]], ['v2.4.1', a.shas[0]]);
    const re = release(a.dir, 'v2.4.2');
    expect(re.sum).toContain('- 되돌린 뒤 다시 올림(지금까지 운영은 v2.4.2보다 예전 버전): 되돌린 동안 바뀐 것을 확인합니다.');
    expect(re.sum).toContain("'학생을 넣을 수 없는 팀' 목록이 그대로인지");
    expect(re.sum).toContain("'실행기가 예전 버전입니다' 막대");
    const b = fakeRepo([{ pkg: '2.4.1', rb: 26 }, { pkg: '2.4.2', rb: 27 }]);
    setDeploy(b.dir, [['v2.4.1', b.shas[0]], ['v2.4.2', b.shas[1]]], ['v2.4.2', b.shas[1]]);
    const d = decide(b.dir, 'v2.4.2');
    expect([d.vars.mode, d.vars.rolled, d.vars.top_ver]).toEqual(['redeploy', '0', 'v2.4.2']);
    expect(release(b.dir, 'v2.4.2').sum).not.toContain('되돌린 뒤 다시 올림');
  });
  itRun('가장 새 버전은 숫자로 비교(v2.4.10 > v2.4.9), 운영 기록이 없어도 멈추지 않음', () => {
    const a = fakeRepo([{ pkg: '2.4.11', rb: 27 }]);
    setDeploy(a.dir, [['v2.4.9', a.shas[0]], ['v2.4.10', a.shas[0]], ['v2.4.9', a.shas[0]]], ['v2.4.9', a.shas[0]]);
    const d = decide(a.dir, '');
    expect([d.status, d.vars.top_ver, d.vars.rolled]).toEqual([0, 'v2.4.10', '1']);
    const e = fakeRepo([{ pkg: '1.0.0', rb: 27 }]);
    setDeploy(e.dir, [], undefined);
    const f = decide(e.dir, '');
    expect([f.status, f.vars.mode, f.vars.top_ver, f.vars.rolled]).toEqual([0, 'main', '', '0']);
    expect(release(e.dir, '').sum).toContain('- 실행기 v27: 지난 운영 버전의 실행기 버전을 읽지 못했습니다');
  });
  itRun('release.yml의 모든 run 셸이 bash 문법에 맞음(bash -n)', () => {
    for (const n of ['올릴 버전 정하기', '버전 확인', '운영 버전 기록', '배포 시작']) {
      const sh = runOf(REL, n).replace(/\$\{\{[^}]*\}\}/g, 'X');
      const r = childProcess.spawnSync('bash', ['-n'], { input: sh, encoding: 'utf8' });
      expect([n, r.status, r.stderr]).toEqual([n, 0, '']);
    }
  });
});

describe('R15F-6 pages.yml: main 테스트가 실패해도 되돌리기·다시 올리기는 운영 커밋으로', () => {
  // 저장소의 js-yaml로 읽음(타입이 없어 따로 node로 읽고 JSON으로 받음)
  const yr = childProcess.spawnSync(process.execPath, ['-e', "process.stdout.write(JSON.stringify(require('js-yaml').load(require('fs').readFileSync(process.argv[1], 'utf8'))))", path.join(ROOT, '.github/workflows/pages.yml')], { cwd: ROOT, encoding: 'utf8' });
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  const y: any = JSON.parse(yr.stdout || '{}');
  it('YAML 구조: build 출력 tests, 테스트 단계 id, main 빌드는 ok=1일 때만, 실패 표시 작업', () => {
    expect(y.jobs.build.outputs.tests).toBe('${{ steps.test.outputs.ok }}');
    const steps = y.jobs.build.steps as { name?: string; id?: string; if?: string; run?: string }[];
    const t = steps.find((s) => s.id === 'test')!;
    expect(t.run).toContain('npx heft test --clean');
    expect(steps.find((s) => s.name === '테스트 버전 만들기(main)')!.if).toBe("${{ steps.test.outputs.ok == '1' }}");
    const prod = steps.find((s) => (s.name || '').startsWith('운영 버전 만들기'))!;
    expect(prod.run).toContain('if [ ! -d "$RUNNER_TEMP/staging" ]; then');
    expect(y.jobs['tests-failed'].needs).toEqual(['build', 'deploy']);
    expect(y.jobs['tests-failed'].if).toBe("${{ always() && needs.build.outputs.tests == '0' }}");
    expect(y.jobs['tests-failed'].steps[0].run).toContain('exit 1');
    for (const s of steps.filter((x) => x.run)) {
      const r = childProcess.spawnSync('bash', ['-n'], { input: s.run!.replace(/\$\{\{[^}]*\}\}/g, 'X'), encoding: 'utf8' });
      expect([s.name, r.status, r.stderr]).toEqual([s.name, 0, '']);
    }
  });

  /** 테스트 단계 셸을 가짜 npx(성공/실패)로 돌림 */
  function testStep(pass: boolean, event: string, sameCode: boolean): { status: number; ok: string; sum: string } {
    const a = fakeRepo([{ pkg: '2.4.1', rb: 26 }].concat(sameCode ? [] : [{ pkg: '2.4.2', rb: 27 }]));
    if (sameCode) {
      // 코드가 같고 deploy 기록만 다른 커밋
      fs.writeFileSync(path.join(a.dir, 'deploy/production-version'), `v2.4.1 ${a.shas[0]}\n`);
      bash('git -c user.name=t -c user.email=t@example.invalid add -A && git -c user.name=t -c user.email=t@example.invalid commit -q -m d', a.dir, {});
    }
    const t = (y.jobs.build.steps as { id?: string; run: string }[]).find((s) => s.id === 'test')!;
    const bin = fs.mkdtempSync(path.join(os.tmpdir(), 'r15g3-npx-'));
    fs.writeFileSync(path.join(bin, 'npx'), `#!/bin/sh\nexit ${pass ? 0 : 1}\n`, { mode: 0o755 });
    const out = path.join(bin, 'out');
    const sum = path.join(bin, 'sum');
    fs.writeFileSync(out, '');
    fs.writeFileSync(sum, '');
    // 16회차 R16F-6: 운영 커밋으로 계속하는 길은 release.yml이 부른 실행(release=1)만. 손으로 돌린 실행은 r16g3Release
    const r = bash(t.run, a.dir, { PATH: `${bin}:${process.env.PATH}`, GITHUB_OUTPUT: out, GITHUB_STEP_SUMMARY: sum, EVENT: event, FROM_RELEASE: '1', PROD_REF: a.shas[0] });
    return { status: r.status, ok: fs.readFileSync(out, 'utf8').trim(), sum: fs.readFileSync(sum, 'utf8') };
  }
  itRun('테스트 통과: ok=1. 실패: push는 멈춤, 코드가 같으면 멈춤, 손으로 돌린 되돌리기(코드가 다름)는 ok=0으로 계속', () => {
    expect(testStep(true, 'push', false)).toMatchObject({ status: 0, ok: 'ok=1' });
    expect(testStep(false, 'push', false)).toMatchObject({ status: 1, ok: 'ok=0' });
    expect(testStep(false, 'workflow_dispatch', true)).toMatchObject({ status: 1, ok: 'ok=0' });
    const back = testStep(false, 'workflow_dispatch', false);
    expect(back).toMatchObject({ status: 0, ok: 'ok=0' });
    expect(back.sum).toContain('main 단위 테스트 실패: 운영은 기록된 커밋으로 올리고');
  });
  it('되돌리기 안내(README·release.yml)에 이 경우를 적음', () => {
    expect(REL).toContain('되돌릴 때 main 단위 테스트가 실패해 있어도 pages.yml은 운영 커밋으로 운영 웹을 만든다');
    expect(readRoot('README.md')).toContain('main 단위 테스트가 실패해 있어도 운영 웹은 운영 커밋으로 만듭니다');
  });
});
