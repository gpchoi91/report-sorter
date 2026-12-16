/**
 * 17회차 g2 배포 안내 시험(R17F-3 웹 실행이 테스트에서 멈추면 먼저 Re-run jobs, 참고: README '되돌린 것 다시 올리기' 괄호).
 * release.yml의 run 셸을 그대로 잘라 임시 폴더(가짜 git 저장소, 가짜 gh)에서 bash로 돌려 본다(16회차 g3 시험과 같은 틀).
 * 워크플로 자체는 돌리지 않고, GitHub 등 바깥에는 요청하지 않는다.
 */
import * as childProcess from 'child_process';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';

const ROOT = path.join(__dirname, '../../../..');
const readRoot = (rel: string): string => fs.readFileSync(path.join(ROOT, rel), 'utf8');
const REL = readRoot('.github/workflows/release.yml');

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
  process.platform !== 'win32' && childProcess.spawnSync('bash', ['-c', 'command -v git && command -v node && command -v sort'], { encoding: 'utf8' }).status === 0;
const itRun = canRun ? it : it.skip;

function bash(script: string, cwd: string, env: { [k: string]: string }): { status: number; out: string } {
  const r = childProcess.spawnSync('bash', ['-eo', 'pipefail', '-c', script], { cwd, env: { ...process.env, ...env }, encoding: 'utf8' });
  return { status: r.status === null ? -1 : r.status, out: `${r.stdout}${r.stderr}` };
}

const RB = 'src/webparts/reportSorter/services/graphRunbook.ts';
const GIT = 'git -c user.name=t -c user.email=t@example.invalid';

/** 가짜 저장소: 커밋마다 네 파일 버전(서로 같음)·실행기 버전. src/a.ts로 코드가 바뀐 커밋을 만듦 */
function fakeRepo(commits: { pkg: string; rb?: number; code?: string }[]): { dir: string; shas: string[]; commit: (msg: string) => string } {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'r17g2-rel-'));
  const g = (args: string): string => {
    const r = bash(`${GIT} ${args}`, dir, {});
    if (r.status !== 0) throw new Error(r.out);
    return r.out.trim();
  };
  const write = (rel: string, text: string): void => {
    fs.mkdirSync(path.dirname(path.join(dir, rel)), { recursive: true });
    fs.writeFileSync(path.join(dir, rel), text);
  };
  const commit = (msg: string): string => {
    g('add -A');
    g(`commit -q -m '${msg}'`);
    return g('rev-parse HEAD');
  };
  g('init -q');
  write('deploy/.keep', '');
  const shas: string[] = [];
  for (const c of commits) {
    write('package.json', JSON.stringify({ name: 'x', version: c.pkg }));
    write('package-lock.json', JSON.stringify({ name: 'x', version: c.pkg, packages: { '': { version: c.pkg } } }));
    write('config/package-solution.json', JSON.stringify({ solution: { version: `${c.pkg}.0`, features: [{ version: `${c.pkg}.0` }] } }));
    write('src/webparts/reportSorter/services/version.ts', `export const APP_VERSION = '${c.pkg}';\n`);
    write('src/a.ts', `${c.code || c.pkg}\n`);
    if (c.rb !== undefined) write(RB, `export const GRAPH_RUNBOOK_VERSION = ${c.rb};\n`);
    shas.push(commit(`${c.pkg}: 버전`));
  }
  return { dir, shas, commit };
}

/** 운영 기록(버전·sha 쌍)과 지금 운영 버전 줄을 씀(커밋하지 않음) */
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

/** '올릴 버전 정하기' 결과로 '배포 시작'을 돌려 실행 요약과 gh 호출을 받음(가짜 gh) */
function release(dir: string, input: string): { mode: string; sum: string; calls: string } {
  const d = decide(dir, input);
  expect([d.status, d.out]).toEqual([0, expect.any(String)]);
  const bin = fs.mkdtempSync(path.join(os.tmpdir(), 'r17g2-bin-'));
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
    GH_TOKEN: 'x'
  });
  expect([r.status, r.out]).toEqual([0, expect.any(String)]);
  return { mode: d.vars.mode, sum: fs.readFileSync(sum, 'utf8'), calls: fs.readFileSync(path.join(bin, 'gh-calls'), 'utf8') };
}


const RERUN = '먼저 그 실행을 열어 Re-run jobs로 한 번 다시 돌리고';
const BACK = '다시 돌려도 같은 시험에서 멈추면 바로 직전 운영 버전으로 되돌리고(버전 칸) main을 고친 뒤 버전 숫자를 올려 다시 올림';

describe('R17F-3 운영 배포 요약 ②: 웹 실행이 테스트에서 멈추면 먼저 Re-run jobs, 그래도 멈추면 되돌리기', () => {
  itRun('처음 올리는 다음 버전(mode=main)의 요약에 Re-run jobs가 되돌리기보다 앞에, 내부 번호 없음', () => {
    const a = fakeRepo([{ pkg: '2.4.1', rb: 27 }, { pkg: '2.4.2', rb: 27 }]);
    setDeploy(a.dir, [['v2.4.1', a.shas[0]]], ['v2.4.1', a.shas[0]]);
    const r = release(a.dir, '');
    expect(r.mode).toBe('main');
    const line = r.sum.split('\n').find((l) => l.indexOf('- 운영 배포 순서:') === 0)!;
    expect(line.indexOf(RERUN)).toBeGreaterThan(0);
    expect(line.indexOf(BACK)).toBeGreaterThan(line.indexOf(RERUN));
    expect(line).toContain('테스트 주소에서 같은 코드가 초록이었으면 대개 풀림');
    expect(line).not.toMatch(/R\d+[CUF]-\d+|\d+회차/);
    // pages는 그대로 release=1로 부름(다시 돌려도 같은 입력)
    expect(r.calls).toContain('workflow run pages.yml --ref main -f release=1');
  });
  itRun('다시 올리기(mode=redeploy)도 같은 운영 배포 순서 줄', () => {
    const a = fakeRepo([{ pkg: '2.4.1', rb: 27 }, { pkg: '2.4.2', rb: 27 }]);
    setDeploy(a.dir, [['v2.4.1', a.shas[0]], ['v2.4.2', a.shas[1]]], ['v2.4.2', a.shas[1]]);
    const r = release(a.dir, 'v2.4.2');
    expect(r.mode).toBe('redeploy');
    expect(r.sum).toContain(RERUN);
  });
  it('요약 ⓪-2 ❔ 할 일 앞말이 README·체크리스트와 같음(수업이나 담임 반이 있으면)', () => {
    expect(runOf(REL, '배포 시작')).toContain("수업이나 담임 반이 있으면 내 수업 분반·우리 반의 '팀에 구성원 넣기' 창을 한 번 연 뒤");
  });
});

describe("참고: README '되돌린 것 다시 올리기' 괄호가 실제 모드와 맞음", () => {
  itRun('되돌린 뒤 가장 새 운영 버전을 적을 때: main 숫자를 이미 올려 두었으면 restore, 아직 그 버전이면 redeploy(+운영 배포 순서·되돌린 뒤 다시 올림)', () => {
    const up = fakeRepo([{ pkg: '2.4.1', rb: 27 }, { pkg: '2.4.2', rb: 27 }, { pkg: '2.5.0', rb: 27 }]);
    setDeploy(up.dir, [['v2.4.1', up.shas[0]], ['v2.4.2', up.shas[1]], ['v2.4.1', up.shas[0]]], ['v2.4.1', up.shas[0]]);
    expect(release(up.dir, 'v2.4.2').mode).toBe('restore');
    const same = fakeRepo([{ pkg: '2.4.1', rb: 27 }, { pkg: '2.4.2', rb: 27 }]);
    setDeploy(same.dir, [['v2.4.1', same.shas[0]], ['v2.4.2', same.shas[1]], ['v2.4.1', same.shas[0]]], ['v2.4.1', same.shas[0]]);
    const r = release(same.dir, 'v2.4.2');
    expect(r.mode).toBe('redeploy');
    expect(r.sum).toContain('- 다시 올리기(v2.4.2)');
    expect(r.sum).toContain('- 운영 배포 순서:');
    expect(r.sum).toContain('- 되돌린 뒤 다시 올림(지금까지 운영은 v2.4.2보다 예전 버전)');
    const readme = readRoot('README.md');
    expect(readme).toContain('다시 올리면(main 버전 숫자를 이미 올려 둔 때) `되돌린 것 다시 올리기`');
    expect(readme).toContain('main 버전 숫자가 아직 그 버전이면 위 `다시 올리기`로 보고 운영 배포 순서와 되돌린 뒤 다시 올림 줄을 찍음');
  });
});
