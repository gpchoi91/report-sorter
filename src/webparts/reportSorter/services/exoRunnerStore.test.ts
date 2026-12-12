const files: { [rel: string]: unknown } = {};
const meta: { [rel: string]: { lastModifiedBy?: { user?: { email?: string; displayName?: string } } } } = {};
const writes: string[] = [];
const failWrite = { n: 0 };
jest.mock('./store', () => ({
  readJson: async (_g: unknown, _l: unknown, rel: string) => (files[rel] === undefined ? undefined : JSON.parse(JSON.stringify(files[rel]))),
  writeJson: async (_g: unknown, _l: unknown, rel: string, obj: unknown) => {
    if (failWrite.n > 0) {
      failWrite.n--;
      throw new Error('잠김');
    }
    writes.push(rel);
    files[rel] = JSON.parse(JSON.stringify(obj));
  }
}));
jest.mock('./env', () => ({ isTestEnv: () => false }));

import { IMailOp, IMailRunLog, IRunnerConfig, RUNNER_FILE, RUNNER_LOG_FILE } from './exoRunner';
import { refreshRun, runMailOps, runnerTamper, settle, undoMarker } from './exoRunnerStore';
import { Graph } from './graph';

const cfg: IRunnerConfig = { v: 1, subscriptionId: 's', resourceGroup: 'rg', account: 'acc', location: 'koreacentral', organization: 'school.onmicrosoft.com' };
const loc = { driveId: 'd', folderId: 'f' };
const add = (g: string, m: string): IMailOp => ({ g, m, op: 'add' });
const rem = (g: string, m: string): IMailOp => ({ g, m, op: 'remove' });
const meInfo = { by: '관리자', email: 'admin@s.kr', source: '시험', title: '시험 실행' };
const err = (status: number): Error => Object.assign(new Error('x'), { status });

const fromB64 = (b: string): IMailOp[] => JSON.parse(decodeURIComponent(atob(b).replace(/[\s\S]/g, (c) => `%${c.charCodeAt(0).toString(16).padStart(2, '0')}`)));

/** 가짜 Graph(파일 정보만) */
const graph = {
  call: async (_m: string, p: string) => {
    const rel = [RUNNER_FILE, RUNNER_LOG_FILE].find((r) => decodeURIComponent(p).indexOf(r) >= 0);
    if (!rel || !meta[rel]) throw err(404);
    return meta[rel];
  }
} as unknown as Graph;

/** 가짜 Azure: 작업을 만들면 바로(또는 status가 정한 대로) 끝나고 모든 건 ok */
interface IFakeAzure {
  d: { sleep: () => Promise<void>; call: <T>(method: string, path: string, body?: unknown) => Promise<T> };
  jobs: { [id: string]: IMailOp[] };
  order: string[];
}
function azure(opts: { status?: (job: string, n: number) => string; failStart?: (n: number) => boolean } = {}): IFakeAzure {
  const jobs: { [id: string]: IMailOp[] } = {};
  const order: string[] = [];
  const reads: { [id: string]: number } = {};
  let starts = 0;
  const d = {
    sleep: () => Promise.resolve(),
    call: async <T,>(method: string, path: string, body?: unknown): Promise<T> => {
      const m = /\/jobs\/([^/?]+)(\/output)?/.exec(path);
      if (!m) throw new Error(`모르는 호출 ${path}`);
      const id = m[1];
      if (method === 'PUT') {
        starts++;
        if (opts.failStart && opts.failStart(starts)) throw err(403);
        // 앞 작업이 끝나기 전에 다음 작업을 만들면 안 된다(차례로)
        order.forEach((o) => expect((reads[o] || 0) > 0).toBe(true));
        jobs[id] = fromB64((body as { properties: { parameters: { OpsB64: string } } }).properties.parameters.OpsB64);
        order.push(id);
        return {} as T;
      }
      if (!jobs[id]) throw err(404);
      if (m[2]) return `RS_RESULT:${JSON.stringify({ ok: true, results: jobs[id].map((_, i) => ({ i, r: 'ok' })) })}` as unknown as T;
      reads[id] = (reads[id] || 0) + 1;
      return { properties: { status: opts.status ? opts.status(id, reads[id]) : 'Completed' } } as unknown as T;
    }
  };
  return { d, jobs, order };
}

const log = (): IMailRunLog => files[RUNNER_LOG_FILE] as IMailRunLog;

beforeEach(() => {
  Object.keys(files).forEach((k) => delete files[k]);
  Object.keys(meta).forEach((k) => delete meta[k]);
  writes.length = 0;
});

describe('실행 흐름', () => {
  it('하는 중 기록을 먼저 저장하고, 끝나면 결과 저장', async () => {
    const a = azure();
    const out = await runMailOps(graph, loc, cfg, [add('110@s.kr', 'a@s.kr'), rem('109@s.kr', 'a@s.kr')], meInfo, { deps: a.d });
    expect(out.pending).toBe(false);
    expect(out.rec.status).toBe('done');
    expect(out.rec.results).toHaveLength(2);
    expect(writes.length).toBeGreaterThanOrEqual(2);
    expect(log().runs[0].status).toBe('done');
    expect(log().runs[0].jobs).toHaveLength(1);
  });
  it('많으면 묶음을 하나씩 차례로 돌린다', async () => {
    const ops: IMailOp[] = [];
    for (let i = 0; i < 450; i++) ops.push(add('110@s.kr', `s${i}@s.kr`));
    const a = azure();
    const out = await runMailOps(graph, loc, cfg, ops, meInfo, { deps: a.d });
    expect(a.order).toHaveLength(2);
    expect(out.rec.chunks).toHaveLength(2);
    expect(out.rec.results).toHaveLength(450);
    expect(out.rec.status).toBe('done');
  });
  it('첫 작업을 못 만들면 기록을 지우고 오류', async () => {
    const a = azure({ failStart: () => true });
    await expect(runMailOps(graph, loc, cfg, [add('110@s.kr', 'a@s.kr')], meInfo, { deps: a.d })).rejects.toThrow();
    expect(log().runs).toHaveLength(0);
  });
  it('기록을 저장하지 못하면 시작하지 않는다', async () => {
    const a = azure();
    failWrite.n = 1;
    await expect(runMailOps(graph, loc, cfg, [add('110@s.kr', 'a@s.kr')], meInfo, { deps: a.d })).rejects.toThrow('시작하지 않았습니다');
    expect(a.order).toHaveLength(0);
  });
  it('시간 안에 안 끝나면 pending, 결과 다시 읽기로 마무리', async () => {
    let done = false;
    const a = azure({ status: () => (done ? 'Completed' : 'Running') });
    let t = 0;
    const d = { ...a.d, now: () => new Date((t += 60000)) };
    const out = await runMailOps(graph, loc, cfg, [add('110@s.kr', 'a@s.kr')], meInfo, { deps: d, waitMs: 120000 });
    expect(out.pending).toBe(true);
    expect(log().runs[0].status).toBe('running');
    done = true;
    const r = await refreshRun(graph, loc, cfg, log().runs[0], { deps: a.d });
    expect(r.pending).toBe(false);
    expect(r.rec.status).toBe('done');
    expect(log().runs[0].status).toBe('done');
  });
  it('시작하지 않은 묶음은 이어서 하기(resume)에서만 시작', async () => {
    const ops: IMailOp[] = [];
    for (let i = 0; i < 450; i++) ops.push(add('110@s.kr', `s${i}@s.kr`));
    const a = azure({ failStart: (n) => n === 2 });
    const out = await runMailOps(graph, loc, cfg, ops, meInfo, { deps: a.d });
    // 두 번째 작업을 못 만듦 → 그 묶음은 실패로 끝남
    expect(out.rec.status).toBe('failed');
    expect(out.rec.results!.filter((r) => r.r === 'fail')).toHaveLength(50);
    // 기록이 하는 중인데 둘째 묶음을 시작하기 전이면: 저절로 시작하지 않음
    const mid = { ...out.rec, status: 'running' as const, results: out.rec.results!.filter((r) => r.r === 'ok') };
    const r1 = await refreshRun(graph, loc, cfg, mid, { deps: a.d });
    expect(r1.resumable).toBe(true);
    expect(a.order).toHaveLength(1);
    const r2 = await refreshRun(graph, loc, cfg, mid, { deps: a.d, resume: true });
    expect(a.order).toHaveLength(2);
    expect(r2.rec.status).toBe('done');
  });
});

describe('되돌리기 표시', () => {
  it('모두 성공했을 때만 원래 기록에 되돌림 표시', () => {
    const base = { id: 'u', at: '', by: '', email: '', source: '', title: '', ops: [add('110@s.kr', 'a@s.kr')], jobs: ['j'], undoOf: 'r1' };
    const ok = settle({ ...base, status: 'running' }, [{ ok: true, results: [{ i: 0, r: 'ok' }] }]);
    const bad = settle({ ...base, status: 'running' }, [{ ok: true, results: [{ i: 0, r: 'fail', e: 'x' }] }]);
    const lg: IMailRunLog = { v: 1, runs: [{ ...base, id: 'r1', undoOf: undefined, status: 'done' }] };
    expect(undoMarker(ok)!(lg).runs[0].undoneBy).toBe('u');
    expect(undoMarker(bad)).toBeUndefined();
  });
});

describe('파일 지키기', () => {
  it('관리자·담당자가 아닌 분이 고친 설정이면 실행하지 않는다', async () => {
    meta[RUNNER_FILE] = { lastModifiedBy: { user: { email: 'student@s.kr', displayName: '학생' } } };
    const a = azure();
    await expect(runMailOps(graph, loc, cfg, [add('110@s.kr', 'a@s.kr')], meInfo, { deps: a.d, allowed: ['admin@s.kr'] })).rejects.toThrow('관리자·담당자가 아닌');
    expect(a.order).toHaveLength(0);
  });
  it('관리자가 고친 파일은 통과', () => {
    expect(runnerTamper({ lastModifiedBy: { user: { email: 'Admin@s.kr' } } }, ['admin@s.kr'], '설정')).toBeUndefined();
    expect(runnerTamper({ lastModifiedBy: { user: { email: 'x@s.kr' } } }, [], '설정')).toBeUndefined();
  });
  it('되돌리기는 기록 파일도 확인', async () => {
    meta[RUNNER_LOG_FILE] = { lastModifiedBy: { user: { email: 'x@s.kr' } } };
    const a = azure();
    await expect(runMailOps(graph, loc, cfg, [add('110@s.kr', 'a@s.kr')], { ...meInfo, undoOf: ['r1'] }, { deps: a.d, allowed: ['admin@s.kr'] })).rejects.toThrow('실행 기록');
    // 되돌리기가 아니면 기록 파일은 보지 않음
    await expect(runMailOps(graph, loc, cfg, [add('110@s.kr', 'a@s.kr')], meInfo, { deps: a.d, allowed: ['admin@s.kr'] })).resolves.toBeDefined();
  });
});
