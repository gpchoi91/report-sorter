/**
 * 19회차 g2 시험.
 *  R19F-1  pages.yml '운영 버전 읽기': actions/checkout은 Re-run 때 origin/main을 그 실행의 옛 커밋으로 다시 맞춰 두므로,
 *          지금 main은 그 단계에서 따로 받아(refs/remotes/live/main) 비교한다. 받지 못하면 까닭을 찍고 멈춘다.
 * 로컬 bare 저장소를 원격으로 두고 checkout의 꺼내기 순서(모든 가지 받기 → origin/main이 실행 커밋이 아니면 그 커밋으로 덮어 받기 → checkout -B main)를
 * 흉내 낸 새 폴더에서 pages.yml의 run 셸을 그대로 잘라 GitHub Actions 기본 셸(bash -e)로 돌린다.
 * 워크플로 자체는 돌리지 않고, GitHub 등 바깥에는 요청하지 않는다.
 */
import * as childProcess from 'child_process';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { DEPLOY_ORDER } from './yearChecklist';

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
const STEP = runOf(PAGES, '운영 버전 읽기');

const canRun = process.platform !== 'win32' && childProcess.spawnSync('bash', ['-c', 'command -v git'], { encoding: 'utf8' }).status === 0;
const itRun = canRun ? it : it.skip;

const GIT = 'git -c user.name=t -c user.email=t@example.invalid';

function sh(script: string, cwd: string, env: { [k: string]: string } = {}, opts: string[] = ['-eo', 'pipefail']): { status: number; out: string } {
  const r = childProcess.spawnSync('bash', [...opts, '-c', script], { cwd, env: { ...process.env, ...env }, encoding: 'utf8' });
  return { status: r.status === null ? -1 : r.status, out: `${r.stdout}${r.stderr}` };
}
function git(cwd: string, args: string): string {
  const r = sh(`${GIT} ${args}`, cwd);
  if (r.status !== 0) throw new Error(r.out);
  return r.out.trim();
}

/** 원격(bare) + 일하는 저장소. 커밋은 원격 'work' 가지에도 올리고, 원격 main 위치는 setMain으로 따로 정함 */
function repo(): {
  remote: string;
  code: (v: string) => string;
  record: (ver: string, sha: string) => string;
  plain: (name: string) => string;
  setMain: (sha: string) => void;
} {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'r19g2-work-'));
  const remote = fs.mkdtempSync(path.join(os.tmpdir(), 'r19g2-remote-'));
  git(dir, 'init -q');
  git(dir, `init -q --bare ${remote}`);
  fs.mkdirSync(path.join(dir, 'deploy'));
  fs.mkdirSync(path.join(dir, 'src'));
  const commit = (msg: string): string => {
    git(dir, 'add -A');
    git(dir, `commit -q -m '${msg}'`);
    git(dir, `push -q --force ${remote} HEAD:refs/heads/work`);
    return git(dir, 'rev-parse HEAD');
  };
  return {
    remote,
    code: (v) => {
      fs.writeFileSync(path.join(dir, 'src/a.ts'), `${v}\n`);
      return commit(`코드 ${v}`);
    },
    record: (ver, sha) => {
      fs.writeFileSync(path.join(dir, 'deploy/production-version'), `${ver} ${sha}\n`);
      return commit(`운영 ${ver}`);
    },
    plain: (name) => {
      fs.writeFileSync(path.join(dir, `src/${name}.ts`), `${name}\n`);
      return commit(name);
    },
    setMain: (sha) => {
      git(dir, `--git-dir=${remote} update-ref refs/heads/main ${sha}`);
    }
  };
}

/** actions/checkout@v4(fetch-depth: 0)의 꺼내기 순서 흉내. 꺼낸 뒤 origin/main 위치를 함께 돌려줌 */
function checkoutLike(remote: string, runSha: string): { dir: string; originMain: string } {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'r19g2-run-'));
  git(dir, 'init -q');
  git(dir, `remote add origin ${remote}`);
  git(dir, "fetch -q --prune --no-recurse-submodules origin '+refs/heads/*:refs/remotes/origin/*' '+refs/tags/*:refs/tags/*'");
  // 'the ref we're interested in may have moved': origin/main이 실행 커밋과 다르면 그 커밋으로 덮어 다시 받음
  if (sh(`${GIT} rev-parse -q --verify refs/remotes/origin/main`, dir).out.trim() !== runSha) git(dir, `fetch -q --no-tags origin +${runSha}:refs/remotes/origin/main`);
  git(dir, 'checkout -q --force -B main refs/remotes/origin/main');
  expect(git(dir, 'rev-parse HEAD')).toBe(runSha);
  return { dir, originMain: git(dir, 'rev-parse refs/remotes/origin/main') };
}

/** 꺼낸 폴더에서 '운영 버전 읽기'를 GitHub 기본 셸(bash -e)로 돌림 */
function runStep(dir: string, script: string = STEP): { status: number; out: string; vars: string; sum: string } {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'r19g2-out-'));
  const out = path.join(tmp, 'out');
  const sum = path.join(tmp, 'sum');
  fs.writeFileSync(out, '');
  fs.writeFileSync(sum, '');
  const r = sh(script, dir, { GITHUB_OUTPUT: out, GITHUB_STEP_SUMMARY: sum }, ['--noprofile', '--norc', '-e']);
  return { ...r, vars: fs.readFileSync(out, 'utf8'), sum: fs.readFileSync(sum, 'utf8') };
}

/** main = B(운영 v2.4.1) → C(코드) → D(운영 v2.5.0 C) → E(되돌리기 v2.4.1 B) */
function rolledBack(): { r: ReturnType<typeof repo>; base: string; c: string; b: string; d: string; e: string } {
  const r = repo();
  const base = r.code('2.4.1');
  const b = r.record('v2.4.1', base);
  const c = r.code('2.5.0');
  const d = r.record('v2.5.0', c);
  const e = r.record('v2.4.1', base);
  return { r, base, c, b, d, e };
}

describe('R19F-1 pages.yml: Re-run 때 checkout이 origin/main을 옛 커밋으로 되돌려도 지금 main을 따로 받아 비교', () => {
  itRun('되돌리기(E) 뒤 옛 운영 배포 실행(D) Re-run: checkout 뒤 origin/main은 D인데도 멈춤, 운영 버전 출력 없음', () => {
    const { r, d, e } = rolledBack();
    r.setMain(e);
    const run = checkoutLike(r.remote, d);
    // 흉내가 실제 checkout과 같음: Re-run이면 origin/main도 그 실행의 옛 커밋(origin/main만 보면 늘 통과하던 까닭)
    expect(run.originMain).toBe(d);
    const x = runStep(run.dir);
    expect(x.status).toBe(1);
    expect(x.vars).toBe('');
    expect(x.out).toContain('::error::이 실행의 운영 버전은 v2.5.0');
    expect(x.out).toContain('지금 main의 운영 기록은 v2.4.1');
    expect(x.sum).toContain('⛔ 옛 실행이라 멈춤');
    // 따로 받은 지금 main이 E
    expect(git(run.dir, 'rev-parse refs/remotes/live/main')).toBe(e);
    // checkout이 맞춘 꺼낸 가지·origin/main은 건드리지 않음(뒤 단계의 HEAD·worktree 그대로)
    expect([git(run.dir, 'rev-parse HEAD'), git(run.dir, 'rev-parse refs/remotes/origin/main')]).toEqual([d, d]);
  });
  itRun('운영 배포(D) 전 push 실행(B)을 D가 main일 때 Re-run: 멈춤', () => {
    const { r, b, d } = rolledBack();
    r.setMain(d);
    const run = checkoutLike(r.remote, b);
    expect(run.originMain).toBe(b);
    const x = runStep(run.dir);
    expect(x.status).toBe(1);
    expect(x.out).toContain('이 실행의 운영 버전은 v2.4.1');
    expect(x.out).toContain('지금 main의 운영 기록은 v2.5.0');
  });
  itRun('release.yml이 부른 실행(release=1, 꺼낸 커밋 = main 끝)·평소 main push·운영 기록 같은 옛 실행: 그대로 통과', () => {
    const { r, base, c, d, e } = rolledBack();
    // 운영 배포가 막 부른 실행(D = main)
    r.setMain(d);
    const up = runStep(checkoutLike(r.remote, d).dir);
    expect([up.status, up.vars]).toEqual([0, `ref=${c}\nver=v2.5.0\ncommit=${c}\n`]);
    // 되돌리기가 부른 실행(E = main)
    r.setMain(e);
    const back = runStep(checkoutLike(r.remote, e).dir);
    expect([back.status, back.vars]).toEqual([0, `ref=${base}\nver=v2.4.1\ncommit=${base}\n`]);
    expect(back.out).toContain('운영: v2.4.1');
    // 평소 main push(운영 기록을 바꾸지 않은 커밋)
    const p = r.plain('next');
    r.setMain(p);
    const push = runStep(checkoutLike(r.remote, p).dir);
    expect([push.status, push.vars]).toEqual([0, `ref=${base}\nver=v2.4.1\ncommit=${base}\n`]);
    // main이 더 나아간 뒤의 옛 실행이라도 운영 기록이 같으면 통과(운영 웹은 맞게 만듦)
    const q = r.plain('later');
    r.setMain(q);
    expect(runStep(checkoutLike(r.remote, p).dir).status).toBe(0);
  });
  itRun('지금 main을 받지 못하면(원격에 닿지 못함) 멈추고 git이 알린 까닭을 찍음, 요약에도 남김', () => {
    const { r, e } = rolledBack();
    r.setMain(e);
    const run = checkoutLike(r.remote, e);
    git(run.dir, `remote set-url origin ${path.join(os.tmpdir(), 'r19g2-no-such-remote.git')}`);
    const x = runStep(run.dir);
    expect(x.status).toBe(1);
    expect(x.vars).toBe('');
    expect(x.out).toMatch(/::error::지금 main을 받아 오지 못해\(fatal: [^)]*r19g2-no-such-remote/);
    expect(x.out).toContain('운영 웹을 만들지 않았습니다(운영 웹·테스트 주소 모두 그대로)');
    expect(x.sum).toContain('⛔ 지금 main을 받아 오지 못해 멈춤(fatal:');
    for (const t of [x.out, x.sum]) expect(t).not.toMatch(/R\d+[CUF]-\d+|\d+회차/);
  });
  itRun('원격에 main 가지가 없어도 멈춤(까닭: 가지를 찾지 못함)', () => {
    const { r, e } = rolledBack();
    r.setMain(e);
    const run = checkoutLike(r.remote, e);
    sh(`git --git-dir=${r.remote} update-ref -d refs/heads/main`, run.dir);
    const x = runStep(run.dir);
    expect(x.status).toBe(1);
    expect(x.out).toMatch(/::error::지금 main을 받아 오지 못해\(fatal: [^)]*main/);
  });
  itRun('받은 main에 운영 기록 파일이 없으면 멈춤(읽지 못함)', () => {
    const { r, e } = rolledBack();
    r.setMain(e);
    const run = checkoutLike(r.remote, e);
    // 운영 기록이 없는 가지를 main으로
    const w = fs.mkdtempSync(path.join(os.tmpdir(), 'r19g2-orphan-'));
    git(w, 'init -q');
    fs.writeFileSync(path.join(w, 'x'), 'x\n');
    git(w, 'add -A');
    git(w, "commit -q -m 'x'");
    git(w, `push -q --force ${r.remote} HEAD:refs/heads/main`);
    const x = runStep(run.dir);
    expect(x.status).toBe(1);
    expect(x.vars).toBe('');
    expect(x.out).toContain('main의 운영 기록(deploy/production-version)을 읽지 못해 운영 웹을 만들지 않았습니다');
  });
  itRun('비교 대상을 origin/main으로 되돌리면(고치기 전) Re-run 장면이 통과해 버림 — 이 시험이 그 차이를 잡음', () => {
    const { r, d, e } = rolledBack();
    r.setMain(e);
    const old = STEP.replace(/if ! fetch_err=[\s\S]*?\n {2}exit 1\nfi\n/, '').replace('refs/remotes/live/main:deploy', 'origin/main:deploy');
    expect(old).not.toContain('live/main');
    const x = runStep(checkoutLike(r.remote, d).dir, old);
    expect([x.status, x.vars]).toEqual([0, expect.stringContaining('ver=v2.5.0')]);
  });
  it('YAML·주석: 지금 main은 그 단계에서 따로 받고, origin/main은 비교에 쓰지 않음. 주석이 실제 동작과 맞음', () => {
    expect(STEP).toContain('git fetch --no-tags --quiet --refmap= origin +refs/heads/main:refs/remotes/live/main');
    expect(STEP).toContain('git show refs/remotes/live/main:deploy/production-version');
    expect(STEP).not.toMatch(/origin\/main:/);
    // 받기가 비교보다 앞
    expect(STEP.indexOf('git fetch')).toBeLessThan(STEP.indexOf('git show refs/remotes/live/main'));
    // 옛 주석("checkout이 실행할 때의 origin/main을 받아 오므로")이 남지 않음
    expect(PAGES).not.toContain('실행할 때의 origin/main을 받아 오므로');
    expect(PAGES).toContain('checkout은 Re-run 때 origin/main을 그 실행의 옛 커밋으로');
    // echo 줄에 내부 번호 없음
    for (const l of STEP.split('\n').filter((x) => /^\s*echo /.test(x))) expect(l).not.toMatch(/R\d+[CUF]-\d+|\d+회차/);
    const yr = childProcess.spawnSync(
      process.execPath,
      ['-e', "process.stdout.write(JSON.stringify(require('js-yaml').load(require('fs').readFileSync(process.argv[1], 'utf8'))))", path.join(ROOT, '.github/workflows/pages.yml')],
      { cwd: ROOT, encoding: 'utf8' }
    );
    expect(yr.status).toBe(0);
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    const steps: any[] = JSON.parse(yr.stdout).jobs.build.steps;
    expect(steps[0].uses).toBe('actions/checkout@v4');
    expect(steps[0].with['fetch-depth']).toBe(0);
    // checkout이 인증을 남겨야 그 단계에서 받을 수 있음(persist-credentials를 끄지 않음)
    expect(steps[0].with['persist-credentials']).toBeUndefined();
    const prod = steps.find((s) => s.id === 'prod');
    expect(prod.run.trim()).toBe(STEP.trim());
    for (const s of steps.filter((x) => x.run)) {
      const b = childProcess.spawnSync('bash', ['-n'], { input: String(s.run).replace(/\$\{\{[^}]*\}\}/g, 'X'), encoding: 'utf8' });
      expect([s.name, b.status, b.stderr]).toEqual([s.name, 0, '']);
    }
  });
  it('안내 네 곳(pages.yml 머리 주석·release 요약 ②·README ②·체크리스트 ②)의 "옛 실행은 다시 돌려도 멈춤"이 가리키는 단계가 있음', () => {
    expect(PAGES).toContain("'운영 버전 읽기'에서 멈춘다");
    const echo = REL.split('\n').find((l) => l.indexOf('echo "- 운영 배포 순서:') >= 0)!;
    expect(echo).toContain("그사이 운영 기록이 바뀐 옛 실행은 다시 돌려도 '운영 버전 읽기'에서 멈춤");
    expect(readRoot('README.md')).toContain('그사이 운영 기록이 바뀐 옛 실행은 다시 돌려도 `운영 버전 읽기` 단계에서 멈추고 운영 웹은 그대로');
    expect(DEPLOY_ORDER).toContain('그사이 운영 기록이 바뀐 옛 실행은 다시 돌려도 ‘운영 버전 읽기’ 단계에서 멈추고 운영 웹은 그대로');
    expect(PAGES).toContain('      - name: 운영 버전 읽기\n        id: prod');
    expect(REL).not.toContain('손으로');
  });
});
