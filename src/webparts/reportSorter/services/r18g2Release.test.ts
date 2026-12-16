/**
 * 18회차 g2 시험.
 *  R18F-2  pages.yml '운영 버전 읽기': 꺼낸 커밋의 운영 기록이 지금 main(그 단계에서 따로 받은 main)의 운영 기록과 다르면 멈춤
 *          (되돌리기·다른 배포 뒤 옛 실행을 Re-run해도 운영 웹만 옛 운영 버전으로 덮지 않게). 안내 세 곳(release 요약 ②·README ②·체크리스트 ②)
 *  R18U-2  실행기 studentPattern이 아예 읽히지 않는 정규식이어도 저장을 막는 글에 고칠 곳(STUDENT_PATTERN_FIX)이 붙음
 * pages.yml의 run 셸을 그대로 잘라 임시 폴더(가짜 git 저장소)에서 bash로 돌려 본다(16·17회차 g2·g3 시험과 같은 틀).
 * 워크플로 자체는 돌리지 않고, GitHub 등 바깥에는 요청하지 않는다.
 */
import * as childProcess from 'child_process';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { DEPLOY_ORDER } from './yearChecklist';
import { STUDENT_PATTERN_FIX, cleanTaskConfig, taskConfigProblems } from './graphRunner';

const ROOT = path.join(__dirname, '../../../..');
const readRoot = (rel: string): string => fs.readFileSync(path.join(ROOT, rel), 'utf8');
const PAGES = readRoot('.github/workflows/pages.yml');
const REL = readRoot('.github/workflows/release.yml');

/** 워크플로 한 단계의 run 셸(들여쓰기를 벗김). pages.yml은 다음 단계가 '- run: npm ci'라 run도 끝으로 봄 */
function runOf(yml: string, step: string): string {
  const i = yml.indexOf(`- name: ${step}`);
  expect(i).toBeGreaterThan(0);
  const r = yml.indexOf('        run: |\n', i);
  const body = yml.slice(r + '        run: |\n'.length);
  const end = body.search(/\n {6}- (?:name|uses|id|run):|\n {2}[a-z-]+:\n|\n?$/);
  return body
    .slice(0, end < 0 ? undefined : end)
    .split('\n')
    .map((l) => l.replace(/^ {10}/, ''))
    .join('\n');
}

const canRun = process.platform !== 'win32' && childProcess.spawnSync('bash', ['-c', 'command -v git'], { encoding: 'utf8' }).status === 0;
const itRun = canRun ? it : it.skip;

const GIT = 'git -c user.name=t -c user.email=t@example.invalid';

function bash(script: string, cwd: string, env: { [k: string]: string }): { status: number; out: string } {
  // GitHub Actions의 run 기본 셸(bash -e)과 같게
  const r = childProcess.spawnSync('bash', ['-eo', 'pipefail', '-c', script], { cwd, env: { ...process.env, ...env }, encoding: 'utf8' });
  return { status: r.status === null ? -1 : r.status, out: `${r.stdout}${r.stderr}` };
}

/**
 * 가짜 저장소: 코드 커밋을 만들고, 운영 기록 커밋을 이어 붙임. 커밋은 로컬 bare 저장소(remote)에도 올리고,
 * 그 저장소의 main 위치(지금 main)는 readProd가 따로 정함(origin/main을 손으로 옮기지 않고 checkout 순서를 흉내 냄)
 */
function fakeRepo(): {
  dir: string;
  remote: string;
  g: (args: string) => string;
  code: (v: string) => string;
  record: (ver: string, sha: string) => string;
} {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'r18g2-pages-'));
  const remote = fs.mkdtempSync(path.join(os.tmpdir(), 'r18g2-remote-'));
  const g = (args: string): string => {
    const r = bash(`${GIT} ${args}`, dir, {});
    if (r.status !== 0) throw new Error(r.out);
    return r.out.trim();
  };
  const commit = (msg: string): string => {
    g('add -A');
    g(`commit -q -m '${msg}'`);
    g(`push -q --force ${remote} HEAD:refs/heads/work`);
    return g('rev-parse HEAD');
  };
  g('init -q');
  g(`init -q --bare ${remote}`);
  fs.mkdirSync(path.join(dir, 'deploy'));
  fs.mkdirSync(path.join(dir, 'src'));
  return {
    dir,
    remote,
    g,
    code: (v: string): string => {
      fs.writeFileSync(path.join(dir, 'src/a.ts'), `${v}\n`);
      return commit(`코드 ${v}`);
    },
    record: (ver: string, sha: string): string => {
      fs.writeFileSync(path.join(dir, 'deploy/production-version'), `${ver} ${sha}\n`);
      return commit(`운영 ${ver}`);
    }
  };
}

/**
 * actions/checkout@v4(fetch-depth: 0, ref refs/heads/main, 그 실행의 커밋 runSha)의 꺼내기 순서 흉내:
 * 모든 가지·태그 받기 → origin/main이 runSha가 아니면(Re-run 등) '+runSha:refs/remotes/origin/main'으로 다시 받아 덮기 → checkout -B main.
 * 그래서 Re-run이면 origin/main도 옛 커밋이 됨(아래 expect로 확인). 새 빈 폴더에 꺼냄
 */
function checkoutLike(remote: string, runSha: string): string {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'r18g2-run-'));
  const g = (args: string): string => {
    const r = bash(`${GIT} ${args}`, dir, {});
    if (r.status !== 0) throw new Error(r.out);
    return r.out.trim();
  };
  g('init -q');
  g(`remote add origin ${remote}`);
  g("fetch -q --prune --no-recurse-submodules origin '+refs/heads/*:refs/remotes/origin/*' '+refs/tags/*:refs/tags/*'");
  const at = bash(`${GIT} rev-parse -q --verify refs/remotes/origin/main`, dir, {}).out.trim();
  if (at !== runSha) g(`fetch -q --no-tags origin +${runSha}:refs/remotes/origin/main`);
  g('checkout -q --force -B main refs/remotes/origin/main');
  expect(g('rev-parse HEAD')).toBe(runSha);
  expect(g('rev-parse refs/remotes/origin/main')).toBe(runSha);
  return dir;
}

/** 지금 main(원격 main 위치)을 정하고, 그 실행의 커밋을 checkout 순서대로 꺼내 '운영 버전 읽기'를 돌림. mainSha가 없으면 원격에 main이 없음 */
function readProd(a: ReturnType<typeof fakeRepo>, runSha: string, mainSha: string | undefined): { status: number; out: string; vars: string; sum: string } {
  if (mainSha) a.g(`--git-dir=${a.remote} update-ref refs/heads/main ${mainSha}`);
  else bash(`git --git-dir=${a.remote} update-ref -d refs/heads/main || true`, a.dir, {});
  const run = checkoutLike(a.remote, runSha);
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'r18g2-out-'));
  const out = path.join(tmp, 'out');
  const sum = path.join(tmp, 'sum');
  fs.writeFileSync(out, '');
  fs.writeFileSync(sum, '');
  const r = bash(runOf(PAGES, '운영 버전 읽기'), run, { GITHUB_OUTPUT: out, GITHUB_STEP_SUMMARY: sum });
  return { ...r, vars: fs.readFileSync(out, 'utf8'), sum: fs.readFileSync(sum, 'utf8') };
}

/** v2.4.1 운영 → v2.5.0 운영 배포(D) → v2.4.1로 되돌리기(E) */
function rolledBack(): { a: ReturnType<typeof fakeRepo>; c241: string; c250: string; before: string; d: string; e: string } {
  const a = fakeRepo();
  const c241 = a.code('2.4.1');
  const before = a.record('v2.4.1', c241);
  const c250 = a.code('2.5.0');
  const d = a.record('v2.5.0', c250);
  const e = a.record('v2.4.1', c241);
  return { a, c241, c250, before, d, e };
}

describe('R18F-2 pages.yml: 그 뒤 운영 기록이 바뀐 옛 실행은 다시 돌려도 운영 웹을 만들지 않음', () => {
  itRun('되돌리기 뒤 옛 운영 배포 실행(D)을 Re-run: 멈추고 까닭을 찍음, 운영 버전 출력 없음', () => {
    const { a, d, e } = rolledBack();
    const r = readProd(a, d, e);
    expect(r.status).toBe(1);
    expect(r.vars).toBe('');
    expect(r.out).toContain('::error::이 실행의 운영 버전은 v2.5.0');
    expect(r.out).toContain('지금 main의 운영 기록은 v2.4.1');
    expect(r.out).toContain('옛 실행은 다시 돌리지 않고 멈춥니다');
    expect(r.out).toContain('Actions › 운영 배포 / 되돌리기');
    expect(r.sum).toContain('⛔ 옛 실행이라 멈춤');
    expect(r.sum).toContain('가장 최근 Deploy web version to GitHub Pages 실행의 결과를 먼저 보고');
    for (const t of [r.out, r.sum]) expect(t).not.toMatch(/R\d+[CUF]-\d+|\d+회차/);
  });
  itRun('release.yml이 부른 가장 최근 실행(release=1, 꺼낸 커밋 = main 끝): 그대로 운영 버전을 내보냄', () => {
    const { a, c241, c250, d, e } = rolledBack();
    const back = readProd(a, e, e);
    expect([back.status, back.out]).toEqual([0, expect.stringContaining('운영: v2.4.1')]);
    expect(back.vars).toBe(`ref=${c241}\nver=v2.4.1\ncommit=${c241}\n`);
    // 되돌리기 전, 운영 배포가 막 부른 실행(D가 main 끝)
    const up = readProd(a, d, d);
    expect(up.status).toBe(0);
    expect(up.vars).toBe(`ref=${c250}\nver=v2.5.0\ncommit=${c250}\n`);
  });
  itRun('평소 main push: 운영 기록을 바꾸지 않은 커밋은 통과, 그사이 운영 배포가 있었던 옛 push 실행은 멈춤', () => {
    const { a, c241, before, d, e } = rolledBack();
    const x = a.code('2.4.2-dev');
    const push = readProd(a, x, x);
    expect(push.status).toBe(0);
    expect(push.vars).toBe(`ref=${c241}\nver=v2.4.1\ncommit=${c241}\n`);
    // main에 더 올라간 뒤 옛 push 실행(운영 기록 같음)을 다시 돌려도 운영 버전은 맞으니 통과
    expect(readProd(a, e, x).status).toBe(0);
    // 운영 배포(D) 전 push 실행을 D가 main일 때 다시 돌림 → 멈춤
    const old = readProd(a, before, d);
    expect(old.status).toBe(1);
    expect(old.out).toContain('이 실행의 운영 버전은 v2.4.1');
    expect(old.out).toContain('지금 main의 운영 기록은 v2.5.0');
  });
  itRun('버전 이름이 같아도 커밋이 다르면 멈춤, main 기록이 짧은 커밋이어도 같은 커밋이면 통과', () => {
    const a = fakeRepo();
    const c1 = a.code('1');
    const r1 = a.record('v2.4.1', c1);
    const c2 = a.code('2');
    const r2 = a.record('v2.4.1', c2);
    expect(readProd(a, r1, r2).status).toBe(1);
    const short = a.record('v2.4.1', c2.slice(0, 10));
    expect(readProd(a, r2, short).status).toBe(0);
  });
  itRun('지금 main을 받지 못하면(원격에 main 없음) 멈추고 까닭을 찍음', () => {
    const { a, e } = rolledBack();
    const r = readProd(a, e, undefined);
    expect(r.status).toBe(1);
    expect(r.vars).toBe('');
    // 지금 main은 그 단계에서 따로 받으므로 받기 실패로 멈춤(까닭 = git 첫 줄)
    expect(r.out).toContain('::error::지금 main을 받아 오지 못해(fatal:');
    expect(r.out).toContain('운영 웹을 만들지 않았습니다');
  });
  it('YAML: 운영 버전 읽기는 테스트·빌드보다 앞, checkout은 fetch-depth 0, 모든 run 셸 bash -n', () => {
    const yr = childProcess.spawnSync(
      process.execPath,
      ['-e', "process.stdout.write(JSON.stringify(require('js-yaml').load(require('fs').readFileSync(process.argv[1], 'utf8'))))", path.join(ROOT, '.github/workflows/pages.yml')],
      { cwd: ROOT, encoding: 'utf8' }
    );
    expect(yr.status).toBe(0);
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    const steps: any[] = JSON.parse(yr.stdout).jobs.build.steps;
    expect(steps[0].with['fetch-depth']).toBe(0);
    const iProd = steps.findIndex((s) => s.id === 'prod');
    expect(iProd).toBeGreaterThan(0);
    expect(steps.findIndex((s) => s.id === 'test')).toBeGreaterThan(iProd);
    expect(steps[iProd].run).toContain('git show refs/remotes/live/main:deploy/production-version');
    for (const s of steps.filter((x) => x.run)) {
      const r = childProcess.spawnSync('bash', ['-n'], { input: String(s.run).replace(/\$\{\{[^}]*\}\}/g, 'X'), encoding: 'utf8' });
      expect([s.name, r.status, r.stderr]).toEqual([s.name, 0, '']);
    }
  });
});

describe('R18F-2 안내 세 곳: Re-run은 그 실행이 가장 최근 것일 때만', () => {
  const order = (text: string, ...parts: string[]): void => {
    let at = -1;
    for (const p of parts) {
      const i = text.indexOf(p, at + 1);
      expect([p, i > at]).toEqual([p, true]);
      at = i;
    }
  };
  it('release.yml 요약 ②·README ②·체크리스트 ②: Re-run → 가장 최근 실행일 때만 → 그래도 멈추면 되돌리기', () => {
    const echo = REL.split('\n').find((l) => l.indexOf('echo "- 운영 배포 순서:') >= 0)!;
    order(
      echo,
      '먼저 그 실행을 열어 Re-run jobs로 한 번 다시 돌리고',
      '그 실행이 가장 최근 Deploy web version to GitHub Pages 실행일 때만 다시 돌리고',
      '옛 실행은 다시 돌리지 않고 가장 최근 실행의 결과를 봄',
      "'운영 버전 읽기'에서 멈춤",
      '다시 돌려도 같은 시험에서 멈추면 바로 직전 운영 버전으로 되돌리고(버전 칸)'
    );
    const readme = readRoot('README.md');
    order(
      readme,
      '`Re-run jobs`로 한 번 다시 돌립니다',
      '다만 그 실행이 가장 최근 `Deploy web version to GitHub Pages` 실행일 때만 다시 돌립니다',
      '옛 실행은 다시 돌리지 않고 가장 최근 실행의 결과를 봅니다',
      '`운영 버전 읽기` 단계에서 멈추고 운영 웹은 그대로',
      '다시 돌려도 같은 시험에서 멈추면 바로 직전 운영 버전으로 되돌리고(버전 칸)'
    );
    order(
      DEPLOY_ORDER,
      '‘Re-run jobs’로 한 번 다시 돌립니다',
      '다만 그 실행이 가장 최근 Deploy web version to GitHub Pages 실행일 때만 다시 돌립니다',
      '옛 실행은 다시 돌리지 않고 가장 최근 실행의 결과를 봅니다',
      '‘운영 버전 읽기’ 단계에서 멈추고 운영 웹은 그대로',
      '다시 돌려도 같은 시험에서 멈추면 바로 직전 운영 버전으로 되돌리고(버전 칸)',
      '③ Teams를'
    );
    // 안내 글이 가리키는 단계 이름이 pages.yml에 실제로 있음
    expect(PAGES).toContain('- name: 운영 버전 읽기');
    for (const t of [echo, DEPLOY_ORDER]) expect(t).not.toMatch(/R\d+[CUF]-\d+|\d+회차/);
    expect(readme.split('\n').find((l) => l.indexOf('2. **웹·API 올리기**') === 0)).not.toMatch(/R\d+[CUF]-\d+|\d+회차/);
    expect(REL).not.toContain('손으로');
  });
});

describe('R18U-2 깨진 정규식에도 고칠 곳 안내', () => {
  const base = { driveId: 'd', adminFolderId: 'a', settingsFolderId: 's', admins: ['adm@school.kr'] };
  it('studentPattern이 아예 읽히지 않으면 앞말 그대로 + 고칠 곳, 준비 실패 글로 이어도 문장이 맞음', () => {
    for (const bad of ['a)(b', '(', '[a-']) {
      const probs = taskConfigProblems(cleanTaskConfig({ ...base, studentPattern: bad }));
      expect(probs).toEqual([`학생 계정 주소 모양이 올바른 정규식이 아닙니다. ${STUDENT_PATTERN_FIX}`]);
      // AdminGraphRunner setup 실패 글과 같은 틀
      const text = `'설정 저장' 단계에서 멈췄습니다. ${probs.join(' ')} 다시 누르면 된 단계는 건너뛰고 이어서 합니다.`;
      expect(text).toContain("올바른 정규식이 아닙니다. 앱 설정 사이트의 '관리자 기록/실행기 자동 작업.json' 파일에서 studentPattern을 고치거나 지운 뒤 같은 단추를 다시 눌러 주세요");
      expect(text).toContain('지우면 앱 모양만 씁니다). 다시 누르면');
      expect(text).not.toMatch(/\.\.|\.\)\.|, \./);
    }
  });
});
