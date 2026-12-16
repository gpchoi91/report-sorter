/**
 * 16회차 g3 배포 시험(R16C-4·R16F-4·R16F-5·R16F-6·R16F-8).
 * release.yml·pages.yml의 run 셸을 그대로 잘라 임시 폴더(가짜 git 저장소, 가짜 gh·npx)에서 bash로 돌려 본다.
 * 워크플로 자체는 돌리지 않고, GitHub 등 바깥에는 요청하지 않는다.
 */
import * as childProcess from 'child_process';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';

const ROOT = path.join(__dirname, '../../../..');
const readRoot = (rel: string): string => fs.readFileSync(path.join(ROOT, rel), 'utf8');
const REL = readRoot('.github/workflows/release.yml');
const PAGES = readRoot('.github/workflows/pages.yml');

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
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'r16g3-rel-'));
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
  const bin = fs.mkdtempSync(path.join(os.tmpdir(), 'r16g3-bin-'));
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

const NO_REPREPARE = "실행기 '자동 작업 다시 준비하기'는 누르지 않습니다";

describe('R16C-4 되돌린 상태에서 지금 운영 버전을 다시 올리면(mode=same) 되돌린 동안 할 일도 찍음', () => {
  itRun('운영 v2.4.1(되돌림, 가장 새 v2.4.2), main 2.5.0, 버전 칸 v2.4.1 → same + 되돌리기 주의·2.4.1 주의', () => {
    const a = fakeRepo([{ pkg: '2.4.1', rb: 24 }, { pkg: '2.4.2', rb: 27 }, { pkg: '2.5.0', rb: 27 }]);
    setDeploy(a.dir, [['v2.4.1', a.shas[0]], ['v2.4.2', a.shas[1]], ['v2.4.1', a.shas[0]]], ['v2.4.1', a.shas[0]]);
    const r = release(a.dir, 'v2.4.1');
    expect(r.mode).toBe('same');
    expect(r.sum).toContain('- 지금 운영 버전 다시 올리기(v2.4.1)');
    expect(r.sum).toContain(`- 되돌린 운영 그대로(v2.4.1, 운영에 올린 가장 새 버전은 v2.4.2): ${NO_REPREPARE}`);
    expect(r.sum).toContain('- 2.4.1로 되돌린 동안:');
    expect(r.sum).not.toContain('- 운영 배포 순서:');
  });
  itRun('되돌리지 않은 운영에서의 mode=same에는 되돌리기 주의가 없음(15회차 그대로)', () => {
    const a = fakeRepo([{ pkg: '2.4.1', rb: 27 }, { pkg: '2.4.2', rb: 27 }]);
    setDeploy(a.dir, [['v2.4.1', a.shas[0]]], ['v2.4.1', a.shas[0]]);
    const r = release(a.dir, 'v2.4.1');
    expect(r.mode).toBe('same');
    expect(r.sum).not.toContain(NO_REPREPARE);
    expect(r.sum).not.toContain('되돌린 운영 그대로');
  });
});

describe('R16F-5 되돌린 뒤 되돌리기 전의 가장 새 운영 버전을 다시 올리면(main 숫자는 이미 다음) 되돌리기가 아니라 restore', () => {
  itRun('운영 v2.4.1(되돌림), 가장 새 v2.4.2, main 2.5.0, 버전 칸 v2.4.2 → restore, ③ 확인·되돌린 동안 바뀐 것 확인', () => {
    const a = fakeRepo([{ pkg: '2.4.1', rb: 24 }, { pkg: '2.4.2', rb: 27 }, { pkg: '2.5.0', rb: 28 }]);
    setDeploy(a.dir, [['v2.4.1', a.shas[0]], ['v2.4.2', a.shas[1]], ['v2.4.1', a.shas[0]]], ['v2.4.1', a.shas[0]]);
    const d = decide(a.dir, 'v2.4.2');
    expect([d.vars.mode, d.vars.sha, d.vars.rolled]).toEqual(['restore', a.shas[1], '1']);
    const r = release(a.dir, 'v2.4.2');
    expect(r.sum).toContain('- 되돌린 것 다시 올리기(v2.4.2): 되돌리기 전에 운영에 있던 가장 새 버전을 다시 올렸습니다(되돌리기 아님).');
    expect(r.sum).toContain('③ Teams를 닫았다 다시 열고');
    expect(r.sum).toContain('- 되돌린 뒤 다시 올림(지금까지 운영은 v2.4.2보다 예전 버전)');
    expect(r.sum).not.toContain('- 되돌리기(');
    expect(r.sum).not.toContain(NO_REPREPARE);
    // 실행기 줄은 그 앞 운영 버전(v2.4.1 = v24)과 비교: 아직 안 했으면 한 번
    expect(r.sum).toContain('- 실행기 v27(그 앞 운영 버전 v2.4.1는 v24)');
    // 정말 예전 버전은 그대로 되돌리기
    const back = release(a.dir, 'v2.4.1');
    expect(back.mode).toBe('same');
    expect(back.sum).toContain(NO_REPREPARE);
  });
  itRun('되돌리지 않은 상태에서 예전 버전을 적으면 그대로 되돌리기(version)', () => {
    const a = fakeRepo([{ pkg: '2.4.1', rb: 24 }, { pkg: '2.4.2', rb: 27 }, { pkg: '2.5.0', rb: 27 }]);
    setDeploy(a.dir, [['v2.4.1', a.shas[0]], ['v2.4.2', a.shas[1]]], ['v2.4.2', a.shas[1]]);
    const r = release(a.dir, 'v2.4.1');
    expect(r.mode).toBe('version');
    expect(r.sum).toContain(`- 되돌리기(v2.4.1): ${NO_REPREPARE}`);
  });
});

describe('R16F-4 이번 버전이 운영에 올린 가장 새 버전이면 실행기 줄은 그 바로 앞 운영 버전과 비교', () => {
  itRun('다시 올리기(v2.4.2, 실행기 v27, 그 앞 v2.4.1 = v24): 아직 다시 준비하지 않았으면 한 번', () => {
    const a = fakeRepo([{ pkg: '2.4.1', rb: 24 }, { pkg: '2.4.2', rb: 27 }]);
    setDeploy(a.dir, [['v2.4.1', a.shas[0]], ['v2.4.2', a.shas[1]]], ['v2.4.2', a.shas[1]]);
    const r = release(a.dir, 'v2.4.2');
    expect(r.mode).toBe('redeploy');
    expect(r.sum).toContain('이 버전의 운영 배포 순서(아래 ⓪-2·③-2·실행기 줄)를 아직 마치지 않았으면 그대로');
    expect(r.sum).toContain(
      "- 실행기 v27(그 앞 운영 버전 v2.4.1는 v24): v2.4.2을(를) 처음 올린 뒤 관리 › 실행기에서 '자동 작업 다시 준비하기'를 아직 하지 않았으면 배포 뒤 한 번"
    );
    expect(r.sum).toContain("'마지막 저장' 줄이 v27");
    // 두 줄이 서로 반대로 읽히던 옛 문장이 나오지 않음
    expect(r.sum).not.toContain("운영에 올린 가장 새 버전(v2.4.2)과 같은 실행기라 '자동 작업 다시 준비하기'는 하지 않습니다");
  });
  itRun('그 앞 운영 버전과 실행기가 같으면 하지 않음, 같은 코드 main(가장 새 버전)도 같은 비교', () => {
    const a = fakeRepo([{ pkg: '2.4.1', rb: 27 }, { pkg: '2.4.2', rb: 27 }]);
    setDeploy(a.dir, [['v2.4.1', a.shas[0]], ['v2.4.2', a.shas[1]]], ['v2.4.2', a.shas[1]]);
    expect(release(a.dir, 'v2.4.2').sum).toContain("- 실행기 v27: 그 앞 운영 버전(v2.4.1)과 같은 실행기라 '자동 작업 다시 준비하기'는 하지 않습니다");
    const b = fakeRepo([{ pkg: '2.4.1', rb: 24 }, { pkg: '2.4.2', rb: 27 }]);
    setDeploy(b.dir, [['v2.4.1', b.shas[0]], ['v2.4.2', b.shas[1]]], ['v2.4.2', b.shas[1]]);
    const m = release(b.dir, '');
    expect(m.mode).toBe('main');
    expect(m.sum).toContain('- 실행기 v27(그 앞 운영 버전 v2.4.1는 v24)');
  });
  itRun('처음 올리는 다음 버전은 15회차처럼 가장 새 버전과 비교', () => {
    const a = fakeRepo([{ pkg: '2.4.1', rb: 24 }, { pkg: '2.4.2', rb: 27 }]);
    setDeploy(a.dir, [['v2.4.1', a.shas[0]]], ['v2.4.1', a.shas[0]]);
    expect(release(a.dir, '').sum).toContain("- 실행기 v27(지금까지 v24): 배포 뒤 관리 › 실행기에서 '자동 작업 다시 준비하기'를 한 번");
  });
  itRun('그 앞 운영 버전은 버전 숫자로(v2.4.10의 앞은 v2.4.9), 같은 버전 여러 줄·앞 버전 없음', () => {
    const a = fakeRepo([{ pkg: '2.4.11', rb: 27 }]);
    const s = a.shas[0];
    setDeploy(a.dir, [['v2.4.9', s], ['v2.4.10', s], ['v2.4.2', s], ['v2.4.10', s]], ['v2.4.10', s]);
    const d = decide(a.dir, 'v2.4.10');
    expect([d.status, d.vars.prev_ver, d.vars.prev_sha]).toEqual([0, 'v2.4.9', s]);
    expect(decide(a.dir, 'v2.4.2').vars.prev_ver).toBe('');
    const e = fakeRepo([{ pkg: '1.0.0', rb: 27 }]);
    setDeploy(e.dir, [], undefined);
    expect(decide(e.dir, '').vars).toMatchObject({ prev_ver: '', prev_sha: '' });
    // 앞 버전이 없으면 조건 문장
    setDeploy(e.dir, [['v1.0.0', e.shas[0]]], ['v1.0.0', e.shas[0]]);
    expect(release(e.dir, '').sum).toContain('- 실행기 v27: 지난 운영 버전의 실행기 버전을 읽지 못했습니다');
  });
});

describe('R16F-8 새 코드인데 지금 main 커밋의 테스트 성공 기록이 없으면 멈춤', () => {
  /** '버전 확인' 단계를 가짜 gh(성공 수 또는 실패)로 돌림 */
  function check(dir: string, ver: string, gh: string | 'fail', untested = ''): { status: number; out: string; sum: string; env: string } {
    const bin = fs.mkdtempSync(path.join(os.tmpdir(), 'r16g3-gh-'));
    fs.writeFileSync(path.join(bin, 'gh'), gh === 'fail' ? '#!/bin/sh\nexit 1\n' : `#!/bin/sh\necho ${gh}\n`, { mode: 0o755 });
    const sum = path.join(bin, 'sum');
    const envf = path.join(bin, 'env');
    fs.writeFileSync(sum, '');
    fs.writeFileSync(envf, '');
    const r = bash(runOf(REL, '버전 확인'), dir, {
      PATH: `${bin}:${process.env.PATH}`,
      VER: ver,
      GH_TOKEN: 'x',
      UNTESTED: untested,
      GITHUB_STEP_SUMMARY: sum,
      GITHUB_ENV: envf
    });
    return { ...r, sum: fs.readFileSync(sum, 'utf8'), env: fs.readFileSync(envf, 'utf8') };
  }
  itRun('기록 없음(0)·기록을 읽지 못함 → 멈춤, 기록 있음 → 통과', () => {
    const a = fakeRepo([{ pkg: '2.4.1' }, { pkg: '2.4.2' }]);
    setDeploy(a.dir, [['v2.4.1', a.shas[0]]], ['v2.4.1', a.shas[0]]);
    const none = check(a.dir, 'v2.4.2', '0');
    expect(none.status).toBe(1);
    expect(none.out).toContain('성공 기록이 없습니다');
    expect(none.out).toContain('API만 새 버전');
    const unread = check(a.dir, 'v2.4.2', 'fail');
    expect(unread.status).toBe(1);
    expect(unread.out).toContain('기록을 읽지 못했습니다');
    const ok = check(a.dir, 'v2.4.2', '1');
    expect([ok.status, ok.sum]).toEqual([0, '']);
  });
  itRun("'테스트 성공 기록이 없어도 올리기'를 켜면 경고만, 요약에 되돌리고 버전 숫자를 올리라는 안내", () => {
    const a = fakeRepo([{ pkg: '2.4.1' }, { pkg: '2.4.2' }]);
    setDeploy(a.dir, [['v2.4.1', a.shas[0]]], ['v2.4.1', a.shas[0]]);
    const r = check(a.dir, 'v2.4.2', '0', 'true');
    expect(r.status).toBe(0);
    expect(r.sum).toContain("'테스트 성공 기록이 없어도 올리기'를 켜서 올렸습니다");
    expect(r.sum).toContain('바로 직전 운영 버전으로 되돌리고(버전 칸), main을 고친 뒤에는 버전 숫자를 올려');
  });
  itRun('이미 운영에 올린 같은 코드(운영 기록만 바뀜)는 기록이 없어도 경고만 내고 기록된 커밋으로', () => {
    const a = fakeRepo([{ pkg: '2.4.1' }, { pkg: '2.4.2' }]);
    setDeploy(a.dir, [['v2.4.1', a.shas[0]], ['v2.4.2', a.shas[1]]], ['v2.4.2', a.shas[1]]);
    a.commit('운영 배포: v2.4.2');
    const r = check(a.dir, 'v2.4.2', 'fail');
    expect(r.status).toBe(0);
    expect(r.out).toContain('운영 기록만 바뀜');
    expect(r.env).toContain(`sha=${a.shas[1]}`);
    expect(r.sum).toContain('이미 운영에 올린 같은 코드라 그대로 다시 올림');
  });
  it('release.yml에 칸이 있고, 주석·README가 멈춘다고 적음(경고만이라는 옛 글 없음)', () => {
    expect(REL).toMatch(/\n {6}untested:\n {8}description: '테스트 성공 기록이 없어도 올리기\(/);
    expect(REL).toContain('UNTESTED: ${{ github.event.inputs.untested }}');
    expect(REL).not.toContain('성공한 기록이 없으면 경고만 남긴다');
    const readme = readRoot('README.md');
    expect(readme).not.toContain('성공 기록이 없으면 실행 요약에 경고만 남습니다');
    expect(readme).toContain('`버전 확인` 단계에서 멈춥니다');
    expect(readme).toContain('main을 고친 뒤에는 버전 숫자를 올려 다시 올립니다');
    expect(runOf(REL, '배포 시작')).toContain('바로 직전 운영 버전으로 되돌리고(버전 칸) main을 고친 뒤 버전 숫자를 올려 다시 올림');
  });
});

describe('R16F-6 pages.yml: 손으로 돌린 실행은 테스트 주소를 운영 커밋으로 바꾸지 않음, 되돌리기 안내는 README', () => {
  function testStep(fromRelease: string): { status: number; ok: string; out: string } {
    const a = fakeRepo([{ pkg: '2.4.1' }, { pkg: '2.4.2' }]);
    const bin = fs.mkdtempSync(path.join(os.tmpdir(), 'r16g3-npx-'));
    fs.writeFileSync(path.join(bin, 'npx'), '#!/bin/sh\nexit 1\n', { mode: 0o755 });
    const out = path.join(bin, 'out');
    const sum = path.join(bin, 'sum');
    fs.writeFileSync(out, '');
    fs.writeFileSync(sum, '');
    const r = bash(runOf(PAGES, '단위 테스트'), a.dir, {
      PATH: `${bin}:${process.env.PATH}`,
      GITHUB_OUTPUT: out,
      GITHUB_STEP_SUMMARY: sum,
      EVENT: 'workflow_dispatch',
      FROM_RELEASE: fromRelease,
      PROD_REF: a.shas[0]
    });
    return { status: r.status, ok: fs.readFileSync(out, 'utf8').trim(), out: r.out };
  }
  itRun('release가 부른 실행(release=1)만 운영 커밋으로 계속, 손으로 돌린 실행은 멈춤', () => {
    expect(testStep('1')).toMatchObject({ status: 0, ok: 'ok=0' });
    const hand = testStep('');
    expect(hand).toMatchObject({ status: 1, ok: 'ok=0' });
    expect(hand.out).toContain('아무것도 배포하지 않았습니다(테스트·운영 주소 모두 그대로)');
  });
  itRun('release.yml이 pages.yml을 release=1로 부름, pages.yml 입력·환경', () => {
    const a = fakeRepo([{ pkg: '2.4.1', rb: 27 }, { pkg: '2.4.2', rb: 27 }]);
    setDeploy(a.dir, [['v2.4.1', a.shas[0]]], ['v2.4.1', a.shas[0]]);
    expect(release(a.dir, '').calls).toContain('workflow run pages.yml --ref main -f release=1');
    expect(PAGES).toMatch(/workflow_dispatch:\n {4}inputs:\n {6}release:\n/);
    expect(PAGES).toContain('FROM_RELEASE: ${{ github.event.inputs.release }}');
  });
  itRun('되돌리기 요약·README: main 시험이 실패해 있으면 테스트 주소도 운영 커밋이라 README를 봄', () => {
    const a = fakeRepo([{ pkg: '2.4.0', rb: 24 }, { pkg: '2.4.1', rb: 24 }]);
    setDeploy(a.dir, [['v2.4.0', a.shas[0]], ['v2.4.1', a.shas[1]]], ['v2.4.1', a.shas[1]]);
    const back = release(a.dir, 'v2.4.0').sum;
    expect(back).toContain('main 단위 테스트가 실패해 있으면 테스트 주소도 운영 커밋이라 그 안내가 없으니 README를 봅니다');
    const readme = readRoot('README.md');
    expect(readme).toContain('테스트 주소 앱도 운영 커밋이라 체크리스트에 새 되돌리기 안내가 없으니 이 README를 봅니다');
    expect(readme).toContain('손으로 `Deploy web version to GitHub Pages`를 돌렸는데 main 단위 테스트가 실패하면 테스트·운영 주소 모두 그대로 두고 멈춥니다');
  });
});

describe('YAML·셸 문법(실행하지 않음)', () => {
  it('release.yml·pages.yml을 js-yaml로 읽고 모든 run 셸이 bash -n을 통과', () => {
    for (const f of ['release.yml', 'pages.yml']) {
      const yr = childProcess.spawnSync(
        process.execPath,
        ['-e', "process.stdout.write(JSON.stringify(require('js-yaml').load(require('fs').readFileSync(process.argv[1], 'utf8'))))", path.join(ROOT, '.github/workflows', f)],
        { cwd: ROOT, encoding: 'utf8' }
      );
      expect([f, yr.status]).toEqual([f, 0]);
      // eslint-disable-next-line @typescript-eslint/no-explicit-any
      const y: any = JSON.parse(yr.stdout);
      // eslint-disable-next-line @typescript-eslint/no-explicit-any
      const steps: any[] = Object.keys(y.jobs).reduce((a: any[], k: string) => a.concat(y.jobs[k].steps || []), []);
      for (const s of steps.filter((x) => x.run)) {
        const r = childProcess.spawnSync('bash', ['-n'], { input: String(s.run).replace(/\$\{\{[^}]*\}\}/g, 'X'), encoding: 'utf8' });
        expect([f, s.name, r.status, r.stderr]).toEqual([f, s.name, 0, '']);
      }
    }
  });
});
