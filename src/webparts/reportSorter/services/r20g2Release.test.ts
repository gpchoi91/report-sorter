/**
 * 20회차 g2 시험.
 *  R20F-1  pages.yml: 'Re-run failed jobs'로 배포 잡만 다시 돌면 빌드 잡의 '운영 버전 읽기'는 다시 돌지 않고 그 실행의 옛 빌드 결과를 올린다.
 *          배포 잡의 deploy-pages 앞 '운영 버전 다시 확인'이 빌드 출력(ver·commit)을 지금 main의 운영 기록과 다시 비교해 다르면 멈춘다.
 *  (참고) README '2.4.2에서 바뀐 것' 제목의 운영 반영 날짜, 되돌리기 안내의 '대기 중인 옛 API 승인은 거절' 줄.
 * 로컬 bare 저장소를 원격으로 두고 actions/checkout의 꺼내기 순서를 흉내 낸 폴더에서, js-yaml로 읽은 pages.yml의 빌드 잡 '운영 버전 읽기'와
 * 배포 잡 '운영 버전 다시 확인' 셸을 그대로 GitHub Actions 기본 셸(bash -e)로 돌린다. 잡 출력·env의 ${{ }} 식은 YAML에 적힌 대로 이어 준다.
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
const README = readRoot('README.md');

/* eslint-disable @typescript-eslint/no-explicit-any */
function loadYaml(rel: string): any {
  const r = childProcess.spawnSync(
    process.execPath,
    ['-e', "process.stdout.write(JSON.stringify(require('js-yaml').load(require('fs').readFileSync(process.argv[1], 'utf8'))))", path.join(ROOT, rel)],
    { cwd: ROOT, encoding: 'utf8' }
  );
  expect(r.status).toBe(0);
  return JSON.parse(r.stdout);
}
const WF = loadYaml('.github/workflows/pages.yml');
const BUILD = WF.jobs.build;
const DEPLOY = WF.jobs.deploy;
const PROD_STEP: any = BUILD.steps.find((s: any) => s.id === 'prod');
const RECHECK: any = (DEPLOY.steps || []).find((s: any) => s.name === '운영 버전 다시 확인');
/* eslint-enable @typescript-eslint/no-explicit-any */

const canRun = process.platform !== 'win32' && childProcess.spawnSync('bash', ['-c', 'command -v git'], { encoding: 'utf8' }).status === 0;
const itRun = canRun ? it : it.skip;

const GIT = 'git -c user.name=t -c user.email=t@example.invalid';
const INTERNAL = /R\d+[CUF]-\d+|\d+회차/;
/** YAML에 적힌 `${{ … }}` 식 글(문자열 속 ${ 를 피하려고 이어 붙임) */
const DOLLAR = '$';
const ex = (s: string): string => `${DOLLAR}{{ ${s} }}`;

function sh(script: string, cwd: string, env: { [k: string]: string } = {}, opts: string[] = ['-eo', 'pipefail']): { status: number; out: string } {
  const r = childProcess.spawnSync('bash', [...opts, '-c', script], { cwd, env: { ...process.env, ...env }, encoding: 'utf8' });
  return { status: r.status === null ? -1 : r.status, out: `${r.stdout}${r.stderr}` };
}
function git(cwd: string, args: string): string {
  const r = sh(`${GIT} ${args}`, cwd);
  if (r.status !== 0) throw new Error(r.out);
  return r.out.trim();
}

/** 원격(bare) + 일하는 저장소. 커밋은 원격 'work' 가지에 올리고, 원격 main 위치는 setMain으로 정함 */
function repo(): { remote: string; code: (v: string) => string; record: (ver: string, sha: string) => string; plain: (n: string) => string; setMain: (sha: string) => void } {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'r20g2-work-'));
  const remote = fs.mkdtempSync(path.join(os.tmpdir(), 'r20g2-remote-'));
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
    plain: (n) => {
      fs.writeFileSync(path.join(dir, `src/${n}.ts`), `${n}\n`);
      return commit(n);
    },
    setMain: (sha) => {
      git(dir, `--git-dir=${remote} update-ref refs/heads/main ${sha}`);
    }
  };
}

/** actions/checkout@v4(fetch-depth: 0) 꺼내기 순서 흉내(실행 커밋을 꺼내고 origin/main도 그 커밋으로 맞춤) */
function checkoutLike(remote: string, runSha: string): string {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'r20g2-run-'));
  git(dir, 'init -q');
  git(dir, `remote add origin ${remote}`);
  git(dir, "fetch -q --prune --no-recurse-submodules origin '+refs/heads/*:refs/remotes/origin/*' '+refs/tags/*:refs/tags/*'");
  if (sh(`${GIT} rev-parse -q --verify refs/remotes/origin/main`, dir).out.trim() !== runSha) git(dir, `fetch -q --no-tags origin +${runSha}:refs/remotes/origin/main`);
  git(dir, 'checkout -q --force -B main refs/remotes/origin/main');
  expect(git(dir, 'rev-parse HEAD')).toBe(runSha);
  return dir;
}

function runShell(dir: string, script: string, env: { [k: string]: string }): { status: number; out: string; vars: { [k: string]: string }; sum: string } {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'r20g2-out-'));
  const out = path.join(tmp, 'out');
  const sum = path.join(tmp, 'sum');
  fs.writeFileSync(out, '');
  fs.writeFileSync(sum, '');
  const r = sh(script, dir, { ...env, GITHUB_OUTPUT: out, GITHUB_STEP_SUMMARY: sum }, ['--noprofile', '--norc', '-e']);
  const vars: { [k: string]: string } = {};
  for (const l of fs.readFileSync(out, 'utf8').split('\n')) {
    const i = l.indexOf('=');
    if (i > 0) vars[l.slice(0, i)] = l.slice(i + 1);
  }
  return { ...r, vars, sum: fs.readFileSync(sum, 'utf8') };
}

/** `${{ <prefix>.X }}` 식을 vals[X]로(YAML에 적힌 이음 그대로). 다른 식이면 시험 실패 */
function resolve(expr: string, prefix: string, vals: { [k: string]: string }): string {
  const t = String(expr).trim();
  expect([t.slice(0, 3), t.slice(-2)]).toEqual([`${DOLLAR}{{`, '}}']);
  const inner = t.slice(3, -2).trim();
  expect(inner.startsWith(`${prefix}.`)).toBe(true);
  const key = inner.slice(prefix.length + 1);
  expect(key).toMatch(/^[A-Za-z_-]+$/);
  return vals[key] || '';
}

/** 빌드 잡: '운영 버전 읽기'를 돌리고 잡 출력(outputs)을 YAML 식대로 만든다 */
function buildJob(remote: string, runSha: string): { status: number; out: string; outputs: { [k: string]: string } } {
  const x = runShell(checkoutLike(remote, runSha), PROD_STEP.run, {});
  const outputs: { [k: string]: string } = {};
  for (const k of Object.keys(BUILD.outputs)) {
    const v = String(BUILD.outputs[k]);
    if (v.indexOf('steps.prod.') >= 0) outputs[k] = resolve(v, 'steps.prod.outputs', x.vars);
  }
  return { status: x.status, out: x.out, outputs };
}

/** 배포 잡: 같은 실행 커밋을 꺼내 '운영 버전 다시 확인'을 빌드 잡 출력으로 돌린다(Re-run failed jobs면 빌드 출력은 첫 시도 것) */
function deployJob(remote: string, runSha: string, buildOut: { [k: string]: string }, prep?: (dir: string) => void): { status: number; out: string; sum: string } {
  expect(RECHECK).toBeDefined();
  const dir = checkoutLike(remote, runSha);
  if (prep) prep(dir);
  const env: { [k: string]: string } = {};
  for (const k of Object.keys(RECHECK.env || {})) env[k] = resolve(RECHECK.env[k], 'needs.build.outputs', buildOut);
  return runShell(dir, RECHECK.run, env);
}

/** main = B(운영 v2.4.1) → C(코드) → D(운영 v2.5.0 C) → E(되돌리기 v2.4.1 B) */
function history(): { r: ReturnType<typeof repo>; base: string; c: string; d: string; e: string } {
  const r = repo();
  const base = r.code('2.4.1');
  r.record('v2.4.1', base);
  const c = r.code('2.5.0');
  const d = r.record('v2.5.0', c);
  const e = r.record('v2.4.1', base);
  return { r, base, c, d, e };
}

describe('R20F-1 pages.yml 배포 잡: 배포 잡만 다시 돌아도(Re-run failed jobs) 운영 기록이 바뀌었으면 옛 빌드 결과를 올리지 않음', () => {
  itRun('운영 배포 실행(D)의 배포가 잠깐 실패 → 되돌리기(E) → 그 실행의 실패한 잡만 다시 실행: 배포 잡에서 멈춤', () => {
    const { r, c, d, e } = history();
    r.setMain(d);
    const b = buildJob(r.remote, d);
    expect(b.status).toBe(0);
    expect(b.outputs).toEqual({ ver: 'v2.5.0', commit: c });
    // 첫 시도의 배포 잡(main이 아직 D)은 통과 — 여기서 Pages가 잠깐 실패했다고 봄
    const first = deployJob(r.remote, d, b.outputs);
    expect(first.status).toBe(0);
    expect(first.out).toContain(`올림: v2.5.0 (${c.slice(0, 7)})`);
    // 되돌린 뒤 배포 잡만 다시: 빌드 출력은 첫 시도 것 그대로, checkout은 같은 옛 커밋
    r.setMain(e);
    const again = deployJob(r.remote, d, b.outputs);
    expect(again.status).toBe(1);
    expect(again.out).toContain(`::error::이 실행이 만든 운영 버전은 v2.5.0 (${c.slice(0, 7)})인데 지금 main의 운영 기록은 v2.4.1`);
    expect(again.out).toContain('옛 빌드 결과를 올리지 않고 멈춥니다(운영 웹·테스트 주소 모두 그대로)');
    expect(again.out).not.toContain('올림:');
    expect(again.sum).toContain('⛔ 옛 실행이라 배포 잡에서 멈춤');
    for (const t of [again.out, again.sum]) expect(t).not.toMatch(INTERNAL);
  });
  itRun('같은 장면에서 모든 잡 다시 실행이면 빌드 잡 운영 버전 읽기에서 먼저 멈춤(배포 잡까지 가지 않음)', () => {
    const { r, d, e } = history();
    r.setMain(e);
    const b = buildJob(r.remote, d);
    expect(b.status).toBe(1);
    expect(b.outputs).toEqual({ ver: '', commit: '' });
    // 빌드 출력이 비면 배포 잡도 올리지 않음
    const x = deployJob(r.remote, d, b.outputs);
    expect(x.status).toBe(1);
    expect(x.out).toContain('::error::빌드 잡이 넘긴 운영 버전을 읽지 못해');
    expect(x.sum).toContain('⛔ 빌드 잡이 넘긴 운영 버전이 없어 배포 잡에서 멈춤');
  });
  itRun('release=1 실행(운영 배포·되돌리기)·평소 main push·main이 운영 기록을 바꾸지 않고 더 나아간 뒤의 배포: 그대로 올림', () => {
    const { r, base, d, e } = history();
    r.setMain(d);
    const up = buildJob(r.remote, d);
    expect(deployJob(r.remote, d, up.outputs).status).toBe(0);
    r.setMain(e);
    const back = buildJob(r.remote, e);
    expect(back.outputs).toEqual({ ver: 'v2.4.1', commit: base });
    const bd = deployJob(r.remote, e, back.outputs);
    expect(bd.status).toBe(0);
    expect(bd.out).toContain(`올림: v2.4.1 (${base.slice(0, 7)})`);
    const p = r.plain('next');
    r.setMain(p);
    const push = buildJob(r.remote, p);
    expect(push.status).toBe(0);
    // 빌드와 배포 사이에 운영 기록을 바꾸지 않은 커밋이 main에 더 올라와도 그대로 올림(배포 잡만 다시 돌려도 같음)
    r.setMain(r.plain('later'));
    expect(deployJob(r.remote, p, push.outputs).status).toBe(0);
  });
  itRun('배포 직전에 지금 main을 받지 못하면 멈추고 git이 알린 까닭을 찍음', () => {
    const { r, d } = history();
    r.setMain(d);
    const b = buildJob(r.remote, d);
    const x = deployJob(r.remote, d, b.outputs, (dir) => git(dir, `remote set-url origin ${path.join(os.tmpdir(), 'r20g2-no-such-remote.git')}`));
    expect(x.status).toBe(1);
    expect(x.out).toMatch(/::error::지금 main을 받아 오지 못해\(fatal: [^)]*r20g2-no-such-remote/);
    expect(x.out).toContain('운영 웹을 올리지 않았습니다(운영 웹·테스트 주소 모두 그대로)');
    expect(x.sum).toContain('⛔ 배포 직전에 지금 main을 받아 오지 못해 멈춤(fatal:');
    expect(x.out).not.toContain('올림:');
  });
  itRun('받은 main에 운영 기록이 없으면 멈춤', () => {
    const { r, d } = history();
    r.setMain(d);
    const b = buildJob(r.remote, d);
    const w = fs.mkdtempSync(path.join(os.tmpdir(), 'r20g2-orphan-'));
    git(w, 'init -q');
    fs.writeFileSync(path.join(w, 'x'), 'x\n');
    git(w, 'add -A');
    git(w, "commit -q -m 'x'");
    git(w, `push -q --force ${r.remote} HEAD:refs/heads/main`);
    const x = deployJob(r.remote, d, b.outputs);
    expect(x.status).toBe(1);
    expect(x.out).toContain('main의 운영 기록(deploy/production-version)을 읽지 못해 운영 웹을 올리지 않았습니다');
  });
  it('YAML: 배포 잡은 꺼내기(fetch-depth 0, 인증 남김) → 운영 버전 다시 확인 → deploy-pages, 빌드 출력 ver·commit을 env로 받음', () => {
    expect(DEPLOY.needs).toBe('build');
    const names = DEPLOY.steps.map((s: { name?: string; uses?: string }) => s.name || s.uses);
    expect(names).toEqual(['actions/checkout@v4', '운영 버전 다시 확인', 'actions/deploy-pages@v4']);
    expect(DEPLOY.steps[0].with['fetch-depth']).toBe(0);
    expect(DEPLOY.steps[0].with['persist-credentials']).toBeUndefined();
    expect(DEPLOY.steps[2].id).toBe('deployment');
    expect(RECHECK.env).toEqual({ BUILT_VER: ex('needs.build.outputs.ver'), BUILT_COMMIT: ex('needs.build.outputs.commit') });
    expect(BUILD.outputs.ver).toBe(ex('steps.prod.outputs.ver'));
    expect(BUILD.outputs.commit).toBe(ex('steps.prod.outputs.commit'));
    expect(PROD_STEP.run).toContain('echo "commit=$here" >> "$GITHUB_OUTPUT"');
    // 지금 main은 '운영 버전 읽기'와 같은 방법으로 따로 받고, origin/main은 비교에 쓰지 않음
    expect(RECHECK.run).toContain('git fetch --no-tags --quiet --refmap= origin +refs/heads/main:refs/remotes/live/main');
    expect(RECHECK.run).not.toMatch(/origin\/main:/);
    expect(RECHECK.run.indexOf('git fetch')).toBeLessThan(RECHECK.run.indexOf('git show refs/remotes/live/main'));
    const bn = childProcess.spawnSync('bash', ['-n'], { input: String(RECHECK.run), encoding: 'utf8' });
    expect([bn.status, bn.stderr]).toEqual([0, '']);
    for (const l of String(RECHECK.run).split('\n').filter((x) => /^\s*echo /.test(x))) expect(l).not.toMatch(INTERNAL);
    // 머리 주석이 배포 잡의 다시 확인을 적음
    expect(PAGES).toContain("'Re-run failed jobs'(실패한 잡만 다시 실행)로 배포 잡만 다시 돌면");
  });
  it("안내 세 곳(README ②·체크리스트 ②·release 요약 ②): 'Re-run jobs'의 'Re-run failed jobs'(배포 잡만)도 멈춘다고 적고, 가리키는 단계가 배포 잡에 있음", () => {
    const echo = REL.split('\n').find((l) => l.indexOf('echo "- 운영 배포 순서:') >= 0)!;
    expect(echo).toContain('먼저 그 실행을 열어 Re-run jobs로 한 번 다시 돌리고');
    expect(echo).toContain("그사이 운영 기록이 바뀐 옛 실행은 Re-run failed jobs로 배포 잡만 다시 돌려도 배포 잡의 '운영 버전 다시 확인'에서 멈춤");
    expect(README).toContain('`Re-run jobs`로 한 번 다시 돌립니다');
    expect(README).toContain('그사이 운영 기록이 바뀐 옛 실행은 `Re-run failed jobs`로 배포 잡만 다시 돌려도 배포 잡의 `운영 버전 다시 확인` 단계에서 멈춤');
    expect(DEPLOY_ORDER).toContain('‘Re-run jobs’로 한 번 다시 돌립니다');
    expect(DEPLOY_ORDER).toContain('그사이 운영 기록이 바뀐 옛 실행은 ‘Re-run failed jobs’로 배포 잡만 다시 돌려도 배포 잡의 ‘운영 버전 다시 확인’ 단계에서 멈춤');
    expect(PAGES).toContain('      - name: 운영 버전 다시 확인\n        env:');
    for (const t of [echo, DEPLOY_ORDER]) expect(t).not.toMatch(INTERNAL);
    expect(REL).not.toContain('손으로');
  });
});

describe('(참고) 운영 반영 날짜·되돌리기 때 대기 중인 옛 API 승인', () => {
  it("README의 'X에서 바뀐 것' 제목은 운영 기록에 있는 버전이면 처음 올린 날짜를 적음(2.4.1·2.4.2)", () => {
    const first: { [v: string]: string } = {};
    for (const l of readRoot('deploy/production-history').split('\n')) {
      const m = /^(\d{4}-\d{2}-\d{2}) v(\d+\.\d+\.\d+) /.exec(l.trim());
      if (m && !first[m[2]]) first[m[2]] = m[1];
    }
    const heads = README.split('\n').filter((l) => /^### \d+\.\d+\.\d+에서 바뀐 것/.test(l));
    expect(heads.length).toBeGreaterThanOrEqual(2);
    for (const h of heads) {
      const v = /^### (\d+\.\d+\.\d+)에서/.exec(h)![1];
      if (first[v]) expect([v, h]).toEqual([v, expect.stringContaining(`${first[v]} 운영 반영`)]);
    }
    expect(README).toContain('### 2.4.2에서 바뀐 것(짧게, 2026-12-16 운영 반영)');
    // r14g3 시험의 실패 글이 실제 있는 제목 이름('X에서 바뀐 것')을 가리킴
    const r14 = readRoot('src/webparts/reportSorter/services/r14g3Release.test.ts');
    expect(r14).not.toContain('README ‘다음 버전에서 바뀐 것’');
    expect(r14).toContain(`README ‘${DOLLAR}{newest}에서 바뀐 것’ 제목`);
  });
  itRun("되돌리기 요약(release.yml back_lines)·README 되돌리기 줄: 대기 중인 옛 API 승인은 거절", () => {
    const i = REL.indexOf('          back_lines() {\n');
    const j = REL.indexOf('\n          }\n', i);
    expect([i > 0, j > i]).toEqual([true, true]);
    const fn = REL.slice(i, j + '\n          }\n'.length)
      .split('\n')
      .map((l) => l.replace(/^ {10}/, ''))
      .join('\n');
    const x = sh(`${fn}\nVER=v2.4.0\nback_lines '되돌리기(v2.4.0)'`, os.tmpdir());
    expect(x.status).toBe(0);
    expect(x.out).toContain('이 되돌리기 전에 시작돼 rs-api 승인(Review deployments)을 기다리는 옛 API 서버(피클 연결) 실행이 있으면 승인하지 말고 거절합니다');
    expect(x.out).not.toMatch(INTERNAL);
    const back = README.split('\n').find((l) => l.startsWith('- **되돌리기**'))!;
    expect(back).toContain('되돌리기 전에 시작돼 `rs-api` 승인(Review deployments)을 기다리는 옛 `API 서버(피클 연결)` 실행이 있으면 승인하지 말고 거절합니다');
  });
});
