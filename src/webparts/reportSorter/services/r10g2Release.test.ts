/**
 * 10회차 g2: release.yml '올릴 버전 정하기'·'버전 확인'·'운영 버전 기록' 셸 글을 그대로 떼어 가짜 git 저장소에서 돌려 본다(R10C-6·R10C-7·R10F-9).
 * 실제 GitHub·운영에는 아무것도 보내지 않는다: 원격은 임시 폴더의 빈 저장소, gh는 늘 실패하는 가짜(경고만 남는 길).
 * 셸·git이 없는 환경(Windows 등)에서는 건너뛴다.
 */
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { execFileSync, spawnSync } from 'child_process';

const ROOT = path.join(__dirname, '../../../..');
const YML = fs.readFileSync(path.join(ROOT, '.github/workflows/release.yml'), 'utf8');

/** release.yml에서 이름이 name인 단계의 if와 run 글(들여쓰기를 걷어 냄) */
function step(name: string): { if?: string; run: string } {
  const lines = YML.split('\n');
  const at = lines.findIndex((l) => l.trim() === `- name: ${name}`);
  if (at < 0) throw new Error(`단계 없음: ${name}`);
  const ind = lines[at].indexOf('-');
  let cond: string | undefined;
  for (let i = at + 1; i < lines.length; i++) {
    const l = lines[i];
    if (l.trim() && l.indexOf('-') === ind && l.trim().startsWith('- ')) break;
    const m = /^\s+if: (.*)$/.exec(l);
    if (m) cond = m[1].trim();
    if (/^\s+run: \|\s*$/.test(l)) {
      const body: string[] = [];
      let bodyInd = -1;
      for (let k = i + 1; k < lines.length; k++) {
        const b = lines[k];
        if (b.trim() === '') {
          body.push('');
          continue;
        }
        const n = b.length - b.trimStart().length;
        if (bodyInd < 0) bodyInd = n;
        if (n < bodyInd) break;
        body.push(b.slice(bodyInd));
      }
      return { if: cond, run: body.join('\n') };
    }
  }
  throw new Error(`run 없음: ${name}`);
}

const hasShell = ((): boolean => {
  if (process.platform === 'win32') return false;
  return ['bash', 'git'].every((c) => spawnSync(c, ['--version'], { stdio: 'ignore' }).status === 0);
})();
const maybe = hasShell ? describe : describe.skip;

interface IRun {
  ok: boolean;
  out: string;
  outputs: { [k: string]: string };
}

maybe('release.yml 셸 시뮬레이션(가짜 저장소, R10C-6·R10C-7·R10F-9)', () => {
  let dir = '';
  let repo = '';
  let bin = '';
  const git = (...a: string[]): string => execFileSync('git', a, { cwd: repo, encoding: 'utf8' }).trim();
  const write = (f: string, t: string): void => {
    fs.mkdirSync(path.dirname(path.join(repo, f)), { recursive: true });
    fs.writeFileSync(path.join(repo, f), t);
  };
  /** 네 버전 파일을 v로(only를 주면 그 파일만) */
  const setVersion = (v: string, only?: string): void => {
    const all = !only;
    if (all || only === 'package.json') write('package.json', JSON.stringify({ name: 'x', version: v }));
    if (all) write('package-lock.json', JSON.stringify({ name: 'x', version: v, packages: { '': { version: v } } }));
    if (all) write('config/package-solution.json', JSON.stringify({ solution: { version: `${v}.0`, features: [{ version: `${v}.0` }] } }));
    if (all) write('src/webparts/reportSorter/services/version.ts', `export const APP_VERSION = '${v}';\n`);
  };
  const commit = (msg: string): string => {
    git('add', '-A');
    git('commit', '-qm', msg);
    return git('rev-parse', 'HEAD');
  };
  const sh = (script: string, env: { [k: string]: string }, files: { out: string; env: string }): { ok: boolean; out: string } => {
    const r = spawnSync('bash', ['-e', '-c', script], {
      cwd: repo,
      encoding: 'utf8',
      env: { ...process.env, PATH: `${bin}:${process.env.PATH}`, GITHUB_OUTPUT: files.out, GITHUB_ENV: files.env, GITHUB_STEP_SUMMARY: path.join(dir, 'summary'), ...env }
    });
    return { ok: r.status === 0, out: `${r.stdout}${r.stderr}` };
  };
  /** 워크플로 한 번: 단계 셋을 차례로(앞 단계가 실패하면 멈춤). GitHub 식은 앞 단계 출력으로 바꿔 넣음 */
  const release = (input: string): IRun => {
    const out = path.join(dir, `out-${Math.random()}`);
    const envf = path.join(dir, `env-${Math.random()}`);
    fs.writeFileSync(out, '');
    fs.writeFileSync(envf, '');
    const files = { out, env: envf };
    const readKV = (f: string): { [k: string]: string } => {
      const o: { [k: string]: string } = {};
      fs.readFileSync(f, 'utf8')
        .split('\n')
        .filter(Boolean)
        .forEach((l) => {
          const i = l.indexOf('=');
          o[l.slice(0, i)] = l.slice(i + 1);
        });
      return o;
    };
    let log = '';
    const s1 = sh(step('올릴 버전 정하기').run, { INPUT_VERSION: input }, files);
    log += s1.out;
    const outputs = readKV(out);
    if (!s1.ok) return { ok: false, out: log, outputs };
    const check = step('버전 확인');
    // if 식: steps.v.outputs.mode == 'main'
    const m = /steps\.v\.outputs\.(\w+) == '(\w*)'/.exec(String(check.if));
    if (!m) throw new Error(`버전 확인 if를 읽지 못함: ${check.if}`);
    let envAdd: { [k: string]: string } = {};
    if ((outputs[m[1]] || '') === m[2]) {
      const s2 = sh(check.run, { VER: outputs.ver, GH_TOKEN: 'x' }, files);
      log += `[버전 확인 돎]\n${s2.out}`;
      if (!s2.ok) return { ok: false, out: log, outputs };
      envAdd = readKV(envf);
    } else log += '[버전 확인 건너뜀]\n';
    const rec = step('운영 버전 기록').run.replace(/\$\{\{ steps\.v\.outputs\.(\w+) \}\}/g, (_x, k: string) => outputs[k] || '');
    const s3 = sh(rec, envAdd, files);
    log += s3.out;
    return { ok: s3.ok, out: log, outputs };
  };
  const prod = (): string => {
    git('fetch', '-q', 'origin');
    git('reset', '-q', '--hard', 'origin/main');
    return fs.readFileSync(path.join(repo, 'deploy/production-version'), 'utf8').trim();
  };

  beforeAll(() => {
    dir = fs.mkdtempSync(path.join(os.tmpdir(), 'r10g2-rel-'));
    repo = path.join(dir, 'repo');
    bin = path.join(dir, 'bin');
    fs.mkdirSync(repo);
    fs.mkdirSync(bin);
    // gh: 지금 main 커밋의 pages 성공 기록 1건(16회차 R16F-8: 새 코드는 기록이 없으면 멈춤. 없을 때는 r16g3Release)
    fs.writeFileSync(path.join(bin, 'gh'), '#!/bin/sh\necho 1\n', { mode: 0o755 });
    execFileSync('git', ['init', '-q', '--bare', path.join(dir, 'origin.git')]);
    execFileSync('git', ['init', '-q', '-b', 'main', repo]);
    git('config', 'user.name', 'test');
    git('config', 'user.email', 'test@example.com');
    git('config', 'push.negotiate', 'false'); // 임시 맨 저장소로 올릴 때 협상 경고 줄이기
    git('remote', 'add', 'origin', path.join(dir, 'origin.git'));
    // 운영 2.4.0: 버전 커밋 + 배포 기록 커밋
    setVersion('2.4.0');
    write('src/a.ts', 'a1\n');
    const v240 = commit('2.4.0: 가상 버전');
    write('deploy/production-version', `v2.4.0 ${v240}\n`);
    write('deploy/production-history', `2026-12-01 v2.3.6 0000000000000000000000000000000000000000\n2026-12-15 v2.4.0 ${v240}\n`);
    commit('운영 배포: v2.4.0');
    git('push', '-q', 'origin', 'HEAD:main');
  });
  afterAll(() => {
    if (dir) fs.rmSync(dir, { recursive: true, force: true });
  });

  it('배포 직후 같은 main 다시 실행(deploy/만 바뀜) → 기록된 커밋으로 다시 배포만', () => {
    const before = prod();
    const r = release('');
    expect(r.ok).toBe(true);
    expect(r.outputs.mode).toBe('main');
    expect(r.out).toContain('[버전 확인 돎]');
    expect(r.out).toContain('운영 기록만 바뀜');
    expect(r.out).toContain('이미 운영 버전입니다');
    expect(prod()).toBe(before);
  });

  it('코드를 고치고 버전 숫자를 안 올림 → 멈춤', () => {
    write('src/a.ts', 'a2\n');
    commit('고침');
    git('push', '-q', 'origin', 'HEAD:main');
    const r = release('');
    expect(r.ok).toBe(false);
    expect(r.out).toContain('이미 다른 코드');
  });

  it('버전 칸에 띄어쓰기만 → main으로 보고 버전 확인을 건너뛰지 않음(R10C-7)', () => {
    const r = release('   ');
    expect(r.outputs.mode).toBe('main');
    expect(r.out).toContain('[버전 확인 돎]');
    expect(r.ok).toBe(false);
    expect(r.out).toContain('이미 다른 코드');
  });

  it('package.json만 올림 → 다른 세 파일 이름을 대며 멈춤', () => {
    setVersion('2.4.1', 'package.json');
    commit('package.json만');
    git('push', '-q', 'origin', 'HEAD:main');
    const r = release('');
    expect(r.ok).toBe(false);
    expect(r.out).toMatch(/package-lock\.json, services\/version\.ts, config\/package-solution\.json/);
  });

  it('처음 올리는 2.4.1을 버전 칸에 적음 → 버전 커밋을 찾아 올리지 않고 멈춤(R10F-9)', () => {
    setVersion('2.4.1');
    commit('2.4.1: 가상 버전 올림');
    write('src/a.ts', 'a3\n');
    commit('버전 올린 뒤 고침');
    git('push', '-q', 'origin', 'HEAD:main');
    for (const input of ['v2.4.1', '2.4.1', ' v2.4.1 ']) {
      const r = release(input);
      expect(r.ok).toBe(false);
      expect(r.out).toContain('처음 올리는 버전은 버전 칸을 비우고');
    }
  });

  it('네 파일 다 올리고 칸 비움 → 통과, 기록 줄 더함', () => {
    const head = git('rev-parse', 'HEAD');
    const r = release('');
    expect(r.ok).toBe(true);
    expect(r.out).toContain('[버전 확인 돎]');
    expect(prod()).toBe(`v2.4.1 ${head}`);
    expect(fs.readFileSync(path.join(repo, 'deploy/production-history'), 'utf8')).toContain(`v2.4.1 ${head}`);
  });

  it('되돌리기(v2.4.0) → 버전 확인 건너뜀, 기록된 커밋으로', () => {
    const v240 = fs.readFileSync(path.join(repo, 'deploy/production-history'), 'utf8').match(/v2\.4\.0 (\w+)/)![1];
    const r = release('v2.4.0');
    expect(r.ok).toBe(true);
    expect(r.outputs.mode).toBe('version');
    expect(r.out).toContain('[버전 확인 건너뜀]');
    expect(prod()).toBe(`v2.4.0 ${v240}`);
  });

  it('되돌린 뒤 칸 비우고 다시(main 코드 그대로) → v2.4.1 기록 커밋으로 다시 올림', () => {
    const v241 = fs.readFileSync(path.join(repo, 'deploy/production-history'), 'utf8').match(/v2\.4\.1 (\w+)/)![1];
    const r = release('');
    expect(r.ok).toBe(true);
    expect(r.out).toContain('운영 기록만 바뀜');
    expect(prod()).toBe(`v2.4.1 ${v241}`);
  });

  it('이미 올린 버전을 칸에 적어 다시 → 기록된 커밋, 이미 운영 버전이면 다시 배포만', () => {
    const before = prod();
    const r = release('v2.4.1');
    expect(r.ok).toBe(true);
    expect(r.out).toContain('이미 운영 버전입니다');
    expect(prod()).toBe(before);
  });

  it('없는 버전 → 찾지 못했다고 멈춤', () => {
    const r = release('v9.9.9');
    expect(r.ok).toBe(false);
    expect(r.out).toContain('찾지 못했습니다');
  });
});

describe('release.yml 글(R10F-4·R10U-6)', () => {
  it('버전 확인은 입력 원래 값이 아니라 다듬은 뒤의 mode로 켠다', () => {
    expect(step('버전 확인').if).toBe("${{ steps.v.outputs.mode == 'main' }}");
    expect(YML).not.toContain("github.event.inputs.version == ''");
  });
  it('Actions 실행 이름은 목록에 보이는 이름으로, 입력 예는 v2.4.0, 요약에 ④ 다시 준비하기', () => {
    expect(YML).not.toMatch(/Actions › pages|pages 실행|v1\.57\.1/);
    expect(YML).toContain('되돌릴 때는 예: v2.4.0');
    expect(YML).toMatch(/Deploy web version to GitHub Pages와 API 서버\(피클 연결\) 두 실행 모두 성공 확인/);
    expect(YML).toMatch(/④ 실행 프로그램\(실행기\) 버전이 바뀐 배포면/);
  });
});
