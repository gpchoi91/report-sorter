/**
 * 14회차 g3 배포·문서 시험(R14F-2·R14F-3·R14F-5).
 * R14F-2는 release.yml의 '올릴 버전 정하기'·'배포 시작' 셸을 그대로 잘라 임시 폴더(가짜 git 저장소, 가짜 gh)에서 bash로 돌려 본다.
 * 워크플로 자체는 돌리지 않고, GitHub·Graph 등 바깥에는 요청하지 않는다.
 */
import * as childProcess from 'child_process';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { NEXT_AFTER_VERSION, RUNNER_NO_STUDENT_NOTE, RUNNER_REPREPARE_NOTE } from './yearChecklist';
import { APP_VERSION } from './version';
import { handoverFacts } from './handoverDoc';
import { GRAPH_RUNBOOK_VERSION } from './graphRunbook';

const ROOT = path.join(__dirname, '../../../..');
const readRoot = (rel: string): string => fs.readFileSync(path.join(ROOT, rel), 'utf8');
const YML = readRoot('.github/workflows/release.yml');

/** release.yml 한 단계의 run 셸(들여쓰기를 벗김) */
function runOf(step: string): string {
  const i = YML.indexOf(`- name: ${step}\n`);
  expect(i).toBeGreaterThan(0);
  const r = YML.indexOf('        run: |\n', i);
  const body = YML.slice(r + '        run: |\n'.length);
  const end = body.search(/\n {6}- (?:name|uses):|\n?$/);
  return body
    .slice(0, end < 0 ? undefined : end)
    .split('\n')
    .map((l) => l.replace(/^ {10}/, ''))
    .join('\n');
}

const canRun = process.platform !== 'win32' && childProcess.spawnSync('bash', ['-c', 'command -v git && command -v node'], { encoding: 'utf8' }).status === 0;
const itRun = canRun ? it : it.skip;

function bash(script: string, cwd: string, env: { [k: string]: string }): { status: number; out: string } {
  const r = childProcess.spawnSync('bash', ['-eo', 'pipefail', '-c', script], { cwd, env: { ...process.env, ...env }, encoding: 'utf8' });
  return { status: r.status === null ? -1 : r.status, out: `${r.stdout}${r.stderr}` };
}

/** 가짜 저장소: package.json 버전, 운영 기록, 커밋 하나 */
function fakeRepo(pkg: string, history: string[]): { dir: string; head: string } {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'r14g3-rel-'));
  fs.writeFileSync(path.join(dir, 'package.json'), JSON.stringify({ name: 'x', version: pkg }));
  fs.mkdirSync(path.join(dir, 'deploy'));
  fs.writeFileSync(path.join(dir, 'deploy/production-history'), ['# 운영 배포 기록: 날짜 버전 커밋'].concat(history).join('\n') + '\n');
  const g = (args: string): void => {
    const r = bash(`git -c user.name=t -c user.email=t@example.invalid ${args}`, dir, {});
    if (r.status !== 0) throw new Error(r.out);
  };
  g('init -q');
  g('add -A');
  g(`commit -q -m '${pkg}: 버전'`);
  const head = bash('git rev-parse HEAD', dir, {}).out.trim();
  return { dir, head };
}

function decide(repo: { dir: string }, input: string): { status: number; out: string; vars: { [k: string]: string } } {
  const outFile = path.join(repo.dir, 'gh-output');
  fs.writeFileSync(outFile, '');
  const r = bash(runOf('올릴 버전 정하기'), repo.dir, { INPUT_VERSION: input, GITHUB_OUTPUT: outFile });
  const vars: { [k: string]: string } = {};
  fs.readFileSync(outFile, 'utf8')
    .split('\n')
    .filter(Boolean)
    .forEach((l) => (vars[l.slice(0, l.indexOf('='))] = l.slice(l.indexOf('=') + 1)));
  return { ...r, vars };
}

function summary(mode: string, ver: string): string {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'r14g3-sum-'));
  const bin = path.join(dir, 'bin');
  fs.mkdirSync(bin);
  // 가짜 gh: 아무 데도 요청하지 않고 불린 것만 적음
  fs.writeFileSync(path.join(bin, 'gh'), `#!/bin/sh\necho "$@" >> "${dir}/gh-calls"\n`, { mode: 0o755 });
  const sum = path.join(dir, 'summary.md');
  const r = bash(runOf('배포 시작'), dir, { PATH: `${bin}:${process.env.PATH}`, GITHUB_STEP_SUMMARY: sum, MODE: mode, VER: ver, SKIP_API: 'false', GH_TOKEN: 'x' });
  expect(r.status).toBe(0);
  expect(fs.readFileSync(path.join(dir, 'gh-calls'), 'utf8')).toContain('workflow run pages.yml');
  return fs.readFileSync(sum, 'utf8');
}

describe('R14F-2 release.yml: 지금 main 버전을 버전 칸으로 다시 올리면 되돌리기가 아니라 다시 올리기', () => {
  const H = ['2026-12-15 v2.4.1 1111111111111111111111111111111111111111', '2026-12-20 v2.4.2 2222222222222222222222222222222222222222'];
  itRun('올릴 버전 정하기: 빈 칸 = main, 지금 main 버전 = redeploy, 예전 버전 = version(되돌리기)', () => {
    const repo = fakeRepo('2.4.2', H);
    const a = decide(repo, '  ');
    expect([a.status, a.vars.mode, a.vars.ver, a.vars.sha]).toEqual([0, 'main', 'v2.4.2', repo.head]);
    const b = decide(repo, 'v2.4.2');
    expect([b.status, b.vars.mode, b.vars.sha]).toEqual([0, 'redeploy', '2222222222222222222222222222222222222222']);
    expect(decide(repo, '2.4.2').vars.mode).toBe('redeploy');
    const c = decide(repo, 'v2.4.1');
    expect([c.status, c.vars.mode, c.vars.sha]).toEqual([0, 'version', '1111111111111111111111111111111111111111']);
  });
  itRun('2.4.1로 되돌린 뒤(기록 마지막 줄이 v2.4.1) 다시 v2.4.2를 적어도 redeploy, v2.4.1은 그대로 되돌리기', () => {
    const repo = fakeRepo('2.4.2', H.concat(['2026-12-21 v2.4.1 1111111111111111111111111111111111111111']));
    expect(decide(repo, 'v2.4.2').vars.mode).toBe('redeploy');
    expect(decide(repo, 'v2.4.1').vars.mode).toBe('version');
  });
  itRun('아직 올리지 않은 지금 main 버전·없는 버전은 그대로 멈춤', () => {
    const repo = fakeRepo('2.4.3', H);
    const a = decide(repo, 'v2.4.3');
    expect(a.status).toBe(1);
    expect(a.out).toContain('아직 운영에 올린 적 없는 지금 main 버전');
    expect(decide(repo, 'v9.9.9').status).toBe(1);
    // 예전 버전(지금 main 아님)은 되돌리기
    expect(decide(repo, 'v2.4.2').vars.mode).toBe('version');
  });
  itRun('배포 시작 요약: redeploy는 다시 올리기 줄 + 운영 배포 순서·실행기 줄, version은 되돌리기 줄만', () => {
    const re = summary('redeploy', 'v2.4.2');
    expect(re).toContain('- 다시 올리기(v2.4.2)');
    expect(re).toContain('되돌리기 아님');
    expect(re).toContain('- 운영 배포 순서:');
    // 15회차 R15F-2: 실행기 줄은 버전을 코드에서 읽음(여기는 git 저장소가 아니라 ‘읽지 못함’ 조건 문장). 자세한 것은 r15g3Release
    expect(re).toContain('- 실행기: 지난 운영 버전의 실행기 버전을 읽지 못했습니다');
    expect(re).toContain('운영 확인(바깥 링크)');
    expect(re).not.toContain('- 되돌리기(');
    const main = summary('main', 'v2.4.2');
    expect(main).toContain('- 운영 배포 순서:');
    expect(main).not.toContain('다시 올리기(');
    const back = summary('version', 'v2.4.1');
    expect(back).toContain('- 되돌리기(v2.4.1)');
    expect(back).toContain('2.4.1로 되돌린 동안');
    expect(back).not.toContain('- 운영 배포 순서:');
    expect(back).not.toContain('실행기 v2');
    // 되돌린 운영 앱 체크리스트에 없을 수 있어 README·테스트 주소를 가리킴
    expect(back).toContain('README');
    expect(back).toContain('테스트 주소(지금 main)');
    expect(summary('version', 'v2.4.0')).not.toContain('2.4.1로 되돌린 동안');
  });
  itRun('release.yml의 모든 run 셸이 bash 문법에 맞음(실행하지 않고 bash -n)', () => {
    const names = (YML.match(/- name: (.+)\n {8}(?:id: .+\n {8})?(?:if: .+\n {8})?(?:env:\n(?: {10}.+\n)+ {8})?run: \|/g) || []).map((m) => /- name: (.+)/.exec(m)![1]);
    expect(names).toEqual(['올릴 버전 정하기', '버전 확인', '개인정보 지침 확인(지금 main·다시 올리기는 기록 전에)', '운영 버전 기록', '배포 시작']);
    for (const n of names) {
      const sh = runOf(n).replace(/\$\{\{[^}]*\}\}/g, 'X');
      const r = childProcess.spawnSync('bash', ['-n'], { input: sh, encoding: 'utf8' });
      expect([n, r.status, r.stderr]).toEqual([n, 0, '']);
    }
  });
  it('README도 다시 올리기·되돌린 뒤 안내 자리를 적음', () => {
    const readme = readRoot('README.md');
    expect(readme).toContain('`다시 올리기`로 보고 운영 배포 순서를 그대로 찍습니다');
    expect(readme).toContain('테스트 주소(지금 main) 앱의 새 학년도 체크리스트 › 인수인계 문서(Word)의 `배포 권한 넘기기` 항목');
  });
});

describe('R14F-3 실행기 v26: ‘이미 v25로 준비했다면’ 글을 모두 뺌', () => {
  it('체크리스트·인수인계·README·release.yml', () => {
    const texts = [
      RUNNER_NO_STUDENT_NOTE,
      RUNNER_REPREPARE_NOTE,
      handoverFacts({ rootFolder: '보고서', dataFolder: 'D', appRootFolder: 'R' })
        .map((f) => f.value)
        .join('\n'),
      readRoot('README.md'),
      YML,
      readRoot('src/webparts/reportSorter/components/AdminGuide.tsx')
    ];
    for (const t of texts) {
      expect(t).not.toContain('이미 v25');
      expect(t).not.toContain('실행기 v25');
      expect(t).not.toContain('실행기(v25)');
    }
    expect(RUNNER_NO_STUDENT_NOTE.startsWith(`실행기 v${GRAPH_RUNBOOK_VERSION}:`)).toBe(true);
    // 15회차 R15C-6: 보호값을 못 읽어도 같음, 팀이 아닌 메일 그룹은 그대로
    expect(RUNNER_NO_STUDENT_NOTE).toContain('권한 명단 보호값을 잠시 읽지 못하면 그동안 학생 계정은 팀(팀인지 알 수 없는 그룹 포함)에 넣지 않고');
    // 2.4.2 때의 일(v24에서 v27)은 그대로 두고, 지금 버전은 따로 적음
    expect(RUNNER_REPREPARE_NOTE).toContain('v24에서 v27');
    expect(RUNNER_REPREPARE_NOTE).toContain(`이 버전은 v${GRAPH_RUNBOOK_VERSION}`);
    expect(readRoot('README.md')).toContain(`**실행기 v${GRAPH_RUNBOOK_VERSION}**`);
    // release.yml 주석은 v27에 들어간 일(학생을 넣을 수 없는 팀)을 적은 것. 지금 버전 숫자는 코드에서 읽어 찍음(r15g3Release)
    expect(YML).toContain('실행기 v27:');
  });
});

// ---------------------------------------------------------------- R14F-5

const cmpVer = (a: string, b: string): number => {
  const x = a.split('.').map(Number);
  const y = b.split('.').map(Number);
  for (let i = 0; i < 3; i++) if ((x[i] || 0) !== (y[i] || 0)) return (x[i] || 0) - (y[i] || 0);
  return 0;
};

/**
 * NEXT_AFTER_VERSION을 운영에 올린 버전으로 맞추는 일을 잊었는지. 운영에 올린 가장 새 버전(newest)이 NEXT_AFTER_VERSION보다 새로운데 앱 버전 숫자를
 * 그보다 더 올렸으면(그다음 버전을 올리는 날 ①) 막는다. ‘다음 버전’ 글은 2.4.2 이름으로 굳혀 두어(NEXT_VERSION) 저절로 바뀌지 않으므로,
 * 새 관리자 할 일이 생긴 버전이 아니면 숫자 하나만 바꾼다(38회차 R38F-5).
 * 그 버전을 올리는 날(앱 버전 = 가장 새 운영 버전)과 그다음 버전을 만드는 동안(숫자를 올리기 전)은 막지 않는다:
 * 운영 배포가 production-history에 줄을 더한 뒤 테스트가 실패하면 웹 배포가 멈추기 때문(pages.yml은 테스트가 통과해야 배포)
 */
function nextNoteStale(history: string, nextAfter: string, app: string): string | undefined {
  const vers = history
    .split('\n')
    .map((l) => /^\d{4}-\d{2}-\d{2} v(\d+\.\d+\.\d+) /.exec(l.trim()))
    .filter((m): m is RegExpExecArray => !!m)
    .map((m) => m[1]);
  if (vers.indexOf(nextAfter) < 0) return `NEXT_AFTER_VERSION(${nextAfter})이 운영 기록에 없습니다. 운영에 올린 버전이어야 합니다.`;
  const newest = vers.reduce((a, b) => (cmpVer(a, b) >= 0 ? a : b));
  if (cmpVer(newest, nextAfter) > 0 && cmpVer(app, newest) > 0)
    return (
      // 38회차 R38F-5: ‘다음 버전’ 글은 2.4.2 이름으로 굳혀 두었으니(NEXT_VERSION) 대개 숫자 하나만 바꾸면 된다
      `운영에 올린 v${newest}보다 NEXT_AFTER_VERSION(${nextAfter})이 예전입니다. 2.4.2로 굳힌 ‘다음 버전’ 글(yearChecklist.ts의 CHANGES_NEXT_NOTE·TEAM_CONSENT_NOTE 등)은 그대로 두고 ` +
      `NEXT_AFTER_VERSION을 '${newest}'로 바꾼 뒤 ${app}을 올리세요. v${newest}에 새 관리자 할 일이 있었으면 그 버전 이름과 운영 반영 날짜로 ‘다음 버전’ 글을 새로 쓰고, README ‘${newest}에서 바뀐 것’ 제목도 확인합니다.`
    );
  return undefined;
}

describe('R14F-5 ‘다음 버전’ 글을 굳히지 않고 그다음 버전 숫자를 올리면 실패', () => {
  const hist = (...v: string[]): string => ['# 운영 배포 기록: 날짜 버전 커밋'].concat(v.map((x, i) => `2026-12-${10 + i} v${x} ${String(i).repeat(40)}`)).join('\n');
  it('판정: 지금(2.4.1 운영, 다음 버전 만드는 중)·2.4.2 올리는 날·그 뒤 만드는 동안은 통과, 2.4.3으로 올리면 실패', () => {
    expect(nextNoteStale(hist('2.4.0', '2.4.1'), '2.4.1', '2.4.1')).toBeUndefined();
    expect(nextNoteStale(hist('2.4.0', '2.4.1'), '2.4.1', '2.4.2')).toBeUndefined();
    expect(nextNoteStale(hist('2.4.1', '2.4.2'), '2.4.1', '2.4.2')).toBeUndefined();
    expect(nextNoteStale(hist('2.4.1', '2.4.2'), '2.4.1', '2.4.3')).toContain("NEXT_AFTER_VERSION을 '2.4.2'로");
    expect(nextNoteStale(hist('2.4.1', '2.4.2'), '2.4.2', '2.4.3')).toBeUndefined();
    // 되돌린 뒤(마지막 줄이 예전 버전)도 가장 새 버전으로 봄
    expect(nextNoteStale(hist('2.4.1', '2.4.2', '2.4.1'), '2.4.1', '2.4.3')).toContain('v2.4.2');
    expect(nextNoteStale(hist('2.4.1', '2.4.10'), '2.4.1', '2.4.11')).toContain("'2.4.10'");
    expect(nextNoteStale(hist('2.4.1'), '2.4.5', '2.4.5')).toContain('운영 기록에 없습니다');
  });
  it('지금 저장소: deploy/production-history·NEXT_AFTER_VERSION·앱 버전', () => {
    expect(nextNoteStale(readRoot('deploy/production-history'), NEXT_AFTER_VERSION, APP_VERSION)).toBeUndefined();
  });
});
