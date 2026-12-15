import { Graph } from './graph';
import { IStoreLocation, readJson, updateJson, writeJson } from './store';
import { isTestEnv } from './env';
import {
  IMailOp,
  IMailRunLog,
  IMailRunRec,
  IRunnerConfig,
  IRunnerDeps,
  IRunnerJobOut,
  RUNNER_FILE,
  RUNNER_LOG_FILE,
  RUNNER_WAIT_MS,
  armError,
  chunkIndexes,
  cleanLog,
  conflictingOps,
  finalStatus,
  friendlyExo,
  mergeResults,
  newJobId,
  normalizeOps,
  opProblem,
  readJob,
  startJob,
  upsertRun,
  waitJob,
  RUNNER_MAX_PER_JOB
} from './exoRunner';

/**
 * 메일 그룹 자동 실행기: 설정·기록 파일 읽고 쓰기와 실행 흐름(화면 세 곳이 같이 씀).
 * 설정·기록은 '00. 앱 설정/관리자 기록' 폴더(간편 관리센터가 관리자·담당자만 편집하게 맞추는 폴더).
 */

export function runnerDeps(graph: Graph): IRunnerDeps {
  return { call: <T,>(m: string, p: string, b?: unknown, h?: Record<string, string>, s?: string[], raw?: boolean) => graph.call<T>(m, p, b, h, s, raw) };
}

const CACHE_MS = 5 * 60 * 1000;
let cache: { key: string; at: number; p: Promise<IRunnerConfig | undefined> } | undefined;
const locKey = (loc: IStoreLocation): string => `${loc.driveId}|${loc.folderId || loc.path || ''}`;
const st = (e: unknown): number | undefined => (e as { status?: number })?.status;

/** 저장된 실행기 설정(없으면 undefined). 한 번 읽은 것은 5분 동안 같이 쓴다 */
export function loadRunnerConfig(graph: Graph, loc: IStoreLocation, fresh?: boolean): Promise<IRunnerConfig | undefined> {
  const key = locKey(loc);
  if (!fresh && cache && cache.key === key && Date.now() - cache.at < CACHE_MS) return cache.p;
  const p = readJson<IRunnerConfig>(graph, loc, RUNNER_FILE).then((c) => (c && c.subscriptionId && c.account && c.resourceGroup && c.organization ? c : undefined));
  cache = { key, at: Date.now(), p };
  // 읽기 실패는 다음에 다시 읽게
  p.catch(() => {
    if (cache && cache.p === p) cache = undefined;
  });
  return p;
}

export async function saveRunnerConfig(graph: Graph, loc: IStoreLocation, c: IRunnerConfig): Promise<void> {
  await writeJson(graph, loc, RUNNER_FILE, c);
  cache = { key: locKey(loc), at: Date.now(), p: Promise.resolve(c) };
}

export function forgetRunnerConfig(): void {
  cache = undefined;
}

export async function loadRunLog(graph: Graph, loc: IStoreLocation): Promise<IMailRunLog> {
  return cleanLog(await readJson<IMailRunLog>(graph, loc, RUNNER_LOG_FILE));
}

/** 기록 새로 시작(관리자·담당자가 아닌 분이 고친 기록을 버릴 때) */
export async function resetRunLog(graph: Graph, loc: IStoreLocation): Promise<void> {
  await writeJson(graph, loc, RUNNER_LOG_FILE, { v: 1, runs: [] });
}

/** 이 창 안에서 기록 저장을 한 줄로 세운다(읽고-고쳐-쓰기가 겹쳐 서로 덮지 않게) */
let queue: Promise<unknown> = Promise.resolve();
function serial<T>(fn: () => Promise<T>): Promise<T> {
  const p = queue.then(fn, fn);
  queue = p.catch(() => undefined);
  return p;
}

/**
 * 최신 기록을 다시 읽어 이 기록만 넣고 판(ETag)을 보고 저장한다: 다른 관리자가 거의 같이 저장해도 서로 덮지 않는다
 * (그사이 바뀌었으면 다시 읽어 다시 넣음)
 */
export function saveRun(graph: Graph, loc: IStoreLocation, rec: IMailRunRec, also?: (log: IMailRunLog) => IMailRunLog): Promise<void> {
  return serial(async () => {
    await updateJson<IMailRunLog>(graph, loc, RUNNER_LOG_FILE, (cur) => {
      let next = upsertRun(cleanLog(cur), rec);
      if (also) next = also(next);
      return next;
    });
  });
}

function removeRun(graph: Graph, loc: IStoreLocation, id: string): Promise<void> {
  return serial(async () => {
    await updateJson<IMailRunLog>(graph, loc, RUNNER_LOG_FILE, (cur) => {
      const log = cleanLog(cur);
      if (!log.runs.some((r) => r.id === id)) return undefined;
      return { ...log, runs: log.runs.filter((r) => r.id !== id) };
    });
  });
}

// ---------------------------------------------------------------- 파일 지키기

export interface IFileMeta {
  lastModifiedBy?: { user?: { email?: string; displayName?: string }; application?: { displayName?: string } };
}

/**
 * 설정·기록 파일을 관리자·담당자가 아닌 분이 마지막으로 고쳤으면 믿지 않는다
 * (설정은 어느 Azure 구독에 작업을 보낼지, 기록은 되돌릴 때 누구를 어느 그룹에 넣고 뺄지를 정하기 때문).
 */
export function runnerTamper(meta: IFileMeta | undefined, allowed: string[] | undefined, what: string): string | undefined {
  if (!meta || !meta.lastModifiedBy) return undefined;
  const ok = (allowed || []).map((x) => String(x || '').trim().toLowerCase()).filter((x) => !!x);
  // 관리자·담당자 명단이 비었으면 누가 고쳐도 확인할 수 없다: 통과시키지 않는다(E-19)
  if (!ok.length) return `관리자·담당자 명단을 읽지 못해 ${what} 파일을 마지막으로 고친 분을 확인할 수 없어 실행을 멈췄습니다. 앱을 닫았다 다시 연 뒤 다시 해 주세요.`;
  const u = meta.lastModifiedBy.user;
  // 고친 분은 있는데 메일이 없으면(앱·시스템·지운 계정) 누구인지 확인할 수 없어 믿지 않는다
  if (!u || !u.email) {
    const who = (u && u.displayName) || (meta.lastModifiedBy.application && meta.lastModifiedBy.application.displayName) || '알 수 없음';
    return `${what} 파일을 마지막으로 고친 분(${who})이 관리자·담당자인지 확인할 수 없어 실행을 멈췄습니다. 관리 › 실행기 자동 작업에서 확인해 주세요.`;
  }
  if (ok.indexOf(u.email.trim().toLowerCase()) >= 0) return undefined;
  return `${what} 파일을 관리자·담당자가 아닌 분(${u.displayName || u.email})이 마지막으로 고쳐 실행을 멈췄습니다. 관리 › 실행기 자동 작업에서 확인해 주세요.`;
}

function filePath(loc: IStoreLocation, rel: string): string {
  const f = rel
    .split('/')
    .map((x) => encodeURIComponent(x))
    .join('/');
  return loc.folderId ? `/drives/${loc.driveId}/items/${loc.folderId}:/${f}:` : `/drives/${loc.driveId}/root:/${encodeURI(loc.path || '')}/${f}:`;
}

/** 파일을 마지막으로 고친 분 확인(없는 파일은 통과, 관리자·담당자 명단이 비면 확인 불가로 멈춤). 문제가 있으면 까닭 */
export async function fileTamper(graph: Graph, loc: IStoreLocation, rel: string, allowed: string[] | undefined, what: string): Promise<string | undefined> {
  try {
    const meta = await graph.call<IFileMeta>('GET', `${filePath(loc, rel)}?$select=lastModifiedBy`);
    return runnerTamper(meta, allowed, what);
  } catch (e) {
    if (st(e) === 404) return undefined;
    throw new Error(`${what} 파일을 확인하지 못했습니다. ${armError(e)}`);
  }
}

async function checkFile(graph: Graph, loc: IStoreLocation, rel: string, allowed: string[] | undefined, what: string): Promise<void> {
  const why = await fileTamper(graph, loc, rel, allowed, what);
  if (why) throw new Error(why);
}

// ---------------------------------------------------------------- 실행

export interface IRunMeta {
  by: string;
  email: string;
  source: string;
  title: string;
  /** 되돌리는 기록 id들(실패한 것만 다시 한 기록까지 함께 되돌림) */
  undoOf?: string[];
  /** '실패한 것만 다시'일 때 처음 기록 id(되돌릴 때 함께 묶음) */
  retryOf?: string;
}

export interface IRunOutcome {
  rec: IMailRunRec;
  /** 기다리는 시간 안에 끝나지 않음(Azure에서 계속 돎) */
  pending: boolean;
  /** 기록 저장 실패 등(실행은 됨) */
  warnings: string[];
  /** 시작한 작업은 다 끝났지만 아직 시작하지 않은 묶음이 남음('이어서 하기'로 계속) */
  resumable?: boolean;
}

/** 넘기기 전 검사: 잘못된 건·서로 지우는 건 */
export function opsErrors(ops: IMailOp[]): string[] {
  const e: string[] = [];
  ops.forEach((o) => {
    const p = opProblem(o);
    if (p) e.push(`${o.name || o.m}: ${p}`);
  });
  // 만들기·지우기·그룹 지우기(drop)가 있으면 모두 한 작업에 들어가므로(chunkIndexes) 실행기 한도를 넘으면 시간 초과·'too many'로 멈춘다
  if (ops.some((o) => o.op === 'create' || o.op === 'delete' || o.op === 'drop') && ops.length > RUNNER_MAX_PER_JOB)
    e.push(
      ops.some((o) => o.op === 'create')
        ? `그룹 만들기는 처음 회원을 한 번에 ${RUNNER_MAX_PER_JOB - 1}명까지 넣을 수 있습니다. 나머지는 만든 뒤 넣어 주세요.`
        : `그룹 지우기가 들어간 실행은 한 번에 ${RUNNER_MAX_PER_JOB}건까지입니다. 회원 넣기·빼기는 따로 실행해 주세요.`
    );
  const c = conflictingOps(ops);
  if (c.length) e.push(`같은 그룹에 넣고 빼는 건이 함께 있습니다: ${c.slice(0, 5).join(', ')}`);
  return e;
}

export function chunksOf(rec: Pick<IMailRunRec, 'ops' | 'chunks'>): number[][] {
  return rec.chunks && rec.chunks.length ? rec.chunks : chunkIndexes(rec.ops);
}

/**
 * 끝나지 않은 여러 묶음 실행: 화면을 닫아 아직 시작하지 않은 묶음이 남은 기록(반만 반영된 상태).
 * 막 시작한 것(5분 안)은 그 창에서 아직 하는 중일 수 있어 뺀다
 */
export function unfinishedRuns(log: IMailRunLog, now: number = Date.now()): IMailRunRec[] {
  return log.runs.filter((r) => r.status === 'running' && !r.simulated && r.jobs.length < chunksOf(r).length && now - Date.parse(r.at) > 5 * 60 * 1000);
}

/** 결과가 다 모였을 때 기록 마무리 */
export function settle(rec: IMailRunRec, outs: (IRunnerJobOut | undefined)[], at?: string): IMailRunRec {
  const results = mergeResults(chunksOf(rec), outs);
  const next: IMailRunRec = { ...rec, results, finishedAt: at || new Date().toISOString() };
  next.status = finalStatus(next, outs);
  const firstErr = outs.find((o) => o && !o.ok);
  if (firstErr) {
    const label = firstErr.stage === 'connect' ? 'Exchange 연결 실패' : firstErr.stage === 'config' ? '실행기 설정 오류' : firstErr.stage === 'start' ? '작업 시작 실패' : '실행기 오류';
    next.error = `${label}: ${friendlyExo(firstErr.error || '')}`.trim();
  } else delete next.error;
  return next;
}

/** 되돌리기 기록이 모두 성공했을 때만 원래 기록에 '되돌림' 표시 */
export function undoMarker(rec: IMailRunRec): ((log: IMailRunLog) => IMailRunLog) | undefined {
  if (!rec.undoOf || rec.status !== 'done') return undefined;
  const ids = rec.undoOf.split(',').filter((x) => !!x);
  return (log) => ({ ...log, runs: log.runs.map((r) => (ids.indexOf(r.id) >= 0 ? { ...r, undoneBy: rec.id } : r)) });
}

function tickText(running: boolean, ms: number, part: string, many: boolean): string {
  const min = Math.floor(ms / 60000);
  return `${running ? 'Exchange에서 바꾸는 중' : 'Azure가 실행기를 준비하는 중'}${part}… ${min ? `${min}분 지남` : '방금 시작'}(보통 1~3분). ${
    many ? '묶음을 차례로 돌리니 끝날 때까지 이 화면을 닫지 마세요(닫으면 남은 묶음은 시작되지 않음).' : '이 화면을 닫아도 Azure에서 계속됩니다.'
  }`;
}

/** 이 단계 오류면 남은 묶음도 똑같이 실패하므로 시작하지 않는다 */
const STOP_STAGES = ['connect', 'config', 'input'];

/**
 * 작업을 하나씩 차례로: 시작하지 않은 묶음은 시작하고(시작할 때마다 기록), 끝날 때까지 기다린다.
 * 마감까지 끝나지 않으면 끝난 묶음 결과만 적고 pending.
 */
async function drive(
  graph: Graph,
  loc: IStoreLocation,
  cfg: IRunnerConfig,
  start: IMailRunRec,
  outs: (IRunnerJobOut | undefined)[],
  d: IRunnerDeps,
  opts: { waitMs: number; allowStart: boolean; latest?: () => Promise<IMailRunRec | undefined>; onTick?: (text: string) => void },
  warnings: string[]
): Promise<IRunOutcome> {
  let rec: IMailRunRec = { ...start, jobs: start.jobs.slice() };
  const idx = chunksOf(rec);
  const many = idx.length > 1;
  const now = (): number => (d.now ? d.now().getTime() : Date.now());
  const save = async (what: string): Promise<void> => {
    await saveRun(graph, loc, rec).catch((e) => warnings.push(`${what} 기록을 저장하지 못했습니다(실행은 계속): ${armError(e)}`));
  };
  for (let i = 0; i < idx.length; i++) {
    if (outs[i]) continue;
    const part = many ? ` (${i + 1}/${idx.length})` : '';
    if (i >= rec.jobs.length) {
      if (!opts.allowStart) {
        rec = { ...rec, results: mergeResults(idx, outs) };
        await save('중간');
        return { rec, pending: true, warnings, resumable: true };
      }
      if (opts.latest) {
        // 다른 창이 그새 이 묶음을 시작했으면 두 번 시작하지 않는다
        const cur = await opts.latest();
        if (cur && (cur.jobs.length !== rec.jobs.length || cur.status !== 'running')) {
          warnings.push('다른 창에서 이미 이어서 하고 있습니다. 잠시 뒤 결과를 다시 읽어 주세요.');
          return { rec: cur, pending: cur.status === 'running', warnings };
        }
      }
      const id = newJobId();
      try {
        if (opts.onTick) opts.onTick(`Azure에 작업을 만드는 중${part}…`);
        await startJob(
          d,
          cfg,
          idx[i].map((k) => rec.ops[k]),
          !!rec.dry,
          id
        );
      } catch (e) {
        // 응답만 끊겼을 수 있다(네트워크·5xx): Azure에 작업이 만들어졌는지 같은 이름(id)으로 확인한다.
        // 만들어졌으면 이어 가고, 확인하지 못하면 기록을 지우지 않고 '확인 필요'로 남긴다(지우면 되돌리기 기록이 사라짐)
        const code = st(e);
        const maybe = !code || code >= 500;
        let made: boolean | undefined = false;
        if (maybe) {
          await (d.sleep || ((ms: number) => new Promise<void>((resolve) => setTimeout(resolve, ms))))(3000);
          made = await readJob(d, cfg, id).then(
            () => true,
            (e2) => (st(e2) === 404 ? false : undefined)
          );
        }
        if (made === undefined) {
          rec = { ...rec, jobs: rec.jobs.concat([id]), results: mergeResults(idx, outs), status: 'running' };
          warnings.push(`작업을 만들었는지 확인하지 못했습니다(응답이 끊김). 잠시 뒤 '결과 다시 읽기'로 확인해 주세요. ${armError(e)}`);
          await save('확인 필요');
          return { rec, pending: true, warnings };
        }
        if (!made) {
          if (i === 0 && !rec.jobs.length) throw new Error(armError(e));
          const err = armError(e);
          // eslint-disable-next-line require-atomic-updates
          for (let k = i; k < idx.length; k++) outs[k] = { ok: false, stage: 'start', error: err };
          break;
        }
      }
      rec = { ...rec, jobs: rec.jobs.concat([id]) };
      await save("'하는 중'");
    }
    let out: IRunnerJobOut | undefined;
    try {
      out = await waitJob(d, cfg, rec.jobs[i], {
        // 마감은 묶음마다 따로
        deadline: now() + opts.waitMs,
        onTick: (stt, ms) => opts.onTick && opts.onTick(tickText(stt === 'Running', ms, part, many))
      });
    } catch (e) {
      warnings.push(`작업 상태를 읽지 못했습니다(작업은 Azure에서 계속될 수 있음): ${armError(e)}`);
      out = undefined;
    }
    if (!out) {
      rec = { ...rec, results: mergeResults(idx, outs), status: 'running' };
      await save('중간');
      return { rec, pending: true, warnings };
    }
    // eslint-disable-next-line require-atomic-updates
    outs[i] = out;
    if (!out.ok && STOP_STAGES.indexOf(String(out.stage)) >= 0) {
      for (let k = i + 1; k < idx.length; k++) if (!outs[k]) outs[k] = { ok: false, stage: 'start', error: '앞 묶음이 같은 오류로 멈춰 시작하지 않았습니다(아무것도 바꾸지 않음).' };
      break;
    }
    if (i < idx.length - 1) {
      rec = { ...rec, results: mergeResults(idx, outs) };
      await save('중간');
    }
  }
  rec = settle(rec, outs);
  const mark = undoMarker(rec);
  await saveRun(graph, loc, rec, mark).catch((e) => warnings.push(`결과 기록을 저장하지 못했습니다: ${armError(e)}`));
  return { rec, pending: false, warnings };
}

/**
 * 실행: 검사 → '하는 중' 기록 먼저 저장(못 하면 시작하지 않음) → 묶음마다 작업 만들고 기다리기 → 결과 기록.
 * 첫 작업을 만들지 못하면(권한 없음 등) 기록을 지우고 throw(화면은 PowerShell 명령으로 안내).
 * 테스트 주소에서는 Azure를 부르지 않고 '시험'으로만 기록한다.
 */
export async function runMailOps(
  graph: Graph,
  loc: IStoreLocation,
  cfg: IRunnerConfig,
  rawOps: IMailOp[],
  meta: IRunMeta,
  opts: { dry?: boolean; deps?: IRunnerDeps; waitMs?: number; allowed?: string[]; onTick?: (text: string) => void } = {}
): Promise<IRunOutcome> {
  const ops = normalizeOps(rawOps);
  const bad = opsErrors(ops);
  if (bad.length) throw new Error(bad.join(' / '));
  if (!ops.length) throw new Error('바꿀 메일 그룹 회원이 없습니다.');
  const d = opts.deps || runnerDeps(graph);
  const warnings: string[] = [];
  const undoOf = meta.undoOf && meta.undoOf.length ? meta.undoOf.join(',') : undefined;
  const base: IMailRunRec = {
    id: newJobId(),
    at: new Date().toISOString(),
    by: meta.by,
    email: meta.email,
    source: meta.source,
    title: meta.title,
    ops,
    jobs: [],
    chunks: chunkIndexes(ops),
    status: 'running',
    ...(undoOf ? { undoOf } : {}),
    ...(meta.retryOf ? { retryOf: meta.retryOf } : {}),
    ...(opts.dry ? { dry: true } : {})
  };

  if (isTestEnv()) {
    const rec: IMailRunRec = { ...base, simulated: true, status: 'done', results: ops.map((_, i) => ({ i, r: 'dry' as const })), finishedAt: new Date().toISOString() };
    await saveRun(graph, loc, rec, undoMarker(rec)).catch((e) => warnings.push(`기록을 저장하지 못했습니다: ${armError(e)}`));
    return { rec, pending: false, warnings };
  }

  await checkFile(graph, loc, RUNNER_FILE, opts.allowed, '메일 그룹 자동 실행기 설정');
  if (undoOf) await checkFile(graph, loc, RUNNER_LOG_FILE, opts.allowed, '메일 그룹 실행 기록');

  try {
    await saveRun(graph, loc, base);
  } catch (e) {
    throw new Error(`실행 기록을 저장하지 못해 시작하지 않았습니다(기록이 없으면 되돌릴 수 없어서). ${armError(e)}`);
  }
  const now = (): number => (d.now ? d.now().getTime() : Date.now());
  try {
    return await drive(graph, loc, cfg, base, [], d, { waitMs: opts.waitMs === undefined ? RUNNER_WAIT_MS : opts.waitMs, allowStart: true, onTick: opts.onTick }, warnings);
  } catch (e) {
    // 작업을 하나도 만들지 못함: 빈 기록을 지운다
    await removeRun(graph, loc, base.id).catch(() => undefined);
    throw e;
  }
}

const OLD_JOB_MS = 2 * 24 * 60 * 60 * 1000;

/**
 * '하는 중' 기록의 결과를 Azure에서 다시 읽는다. 시작하지 않은 묶음은 resume일 때만 이어서 시작한다
 * (다른 창에서 아직 돌고 있을 수 있어 저절로 시작하지 않음). 끝났으면 기록을 고쳐 저장한다. 권한 오류(401·403)는 throw.
 */
export async function refreshRun(
  graph: Graph,
  loc: IStoreLocation,
  cfg: IRunnerConfig,
  rec: IMailRunRec,
  opts: { deps?: IRunnerDeps; waitMs?: number; allowed?: string[]; resume?: boolean; onTick?: (text: string) => void } = {}
): Promise<IRunOutcome> {
  const warnings: string[] = [];
  if (rec.status !== 'running' || rec.simulated) return { rec, pending: false, warnings };
  const d = opts.deps || runnerDeps(graph);
  const now = (): number => (d.now ? d.now().getTime() : Date.now());
  const idx = chunksOf(rec);
  const outs: (IRunnerJobOut | undefined)[] = idx.map(() => undefined);
  if (opts.resume && rec.jobs.length < idx.length) await checkFile(graph, loc, RUNNER_FILE, opts.allowed, '메일 그룹 자동 실행기 설정');
  for (let i = 0; i < rec.jobs.length && i < idx.length; i++) {
    try {
      const r = await readJob(d, cfg, rec.jobs[i]);
      if (r.finished) outs[i] = r.out;
    } catch (e) {
      const s = st(e);
      if (s === 401 || s === 403) throw new Error(armError(e));
      if (s === 404 && now() - Date.parse(rec.at) > OLD_JOB_MS) {
        outs[i] = { ok: false, stage: 'job', error: "Azure에 이 작업 기록이 없습니다(오래되어 지워졌을 수 있음). 결과를 알 수 없어 '실패한 것만 다시'로 다시 해 주세요(이미 된 건은 '이미 되어 있음'으로 나옴)." };
      }
    }
  }
  if (!rec.jobs.length && now() - Date.parse(rec.at) > 60 * 60 * 1000) {
    // 작업을 만들기 전에 끊긴 기록(1시간 지남): 아무것도 바뀌지 않았다
    const done = settle(rec, idx.map(() => ({ ok: false, stage: 'start', error: '작업을 만들기 전에 멈췄습니다(아무것도 바꾸지 않음).' })));
    await saveRun(graph, loc, done).catch((e) => warnings.push(`결과 기록을 저장하지 못했습니다: ${armError(e)}`));
    return { rec: done, pending: false, warnings };
  }
  try {
    return await drive(
      graph,
      loc,
      cfg,
      rec,
      outs,
      d,
      {
        waitMs: opts.waitMs === undefined ? (opts.resume ? RUNNER_WAIT_MS : 60 * 1000) : opts.waitMs,
        allowStart: !!opts.resume,
        latest: async () => (await loadRunLog(graph, loc)).runs.find((r) => r.id === rec.id),
        onTick: opts.onTick
      },
      warnings
    );
  } catch (e) {
    warnings.push(armError(e));
    return { rec, pending: true, warnings };
  }
}
