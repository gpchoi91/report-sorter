import { Graph } from './graph';
import { IStoreLocation, readJson, writeJson } from './store';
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
  armError,
  chunkOps,
  cleanLog,
  conflictingOps,
  finalStatus,
  mergeResults,
  newJobId,
  normalizeOps,
  opProblem,
  readJob,
  startJob,
  upsertRun,
  waitJobs
} from './exoRunner';

/**
 * 메일 그룹 자동 실행기: 설정·기록 파일 읽고 쓰기와 실행 흐름(화면 세 곳이 같이 씀).
 * 설정·기록은 '00. 앱 설정/관리자 기록' 폴더(간편 관리센터가 관리자·담당자만 편집하게 맞추는 폴더).
 */

export function runnerDeps(graph: Graph): IRunnerDeps {
  return { call: <T,>(m: string, p: string, b?: unknown, h?: Record<string, string>, s?: string[], raw?: boolean) => graph.call<T>(m, p, b, h, s, raw) };
}

let cache: { key: string; p: Promise<IRunnerConfig | undefined> } | undefined;
const locKey = (loc: IStoreLocation): string => `${loc.driveId}|${loc.folderId || loc.path || ''}`;

/** 저장된 실행기 설정(없으면 undefined). 한 번 읽은 것은 앱을 닫을 때까지 같이 쓴다 */
export function loadRunnerConfig(graph: Graph, loc: IStoreLocation, fresh?: boolean): Promise<IRunnerConfig | undefined> {
  const key = locKey(loc);
  if (!fresh && cache && cache.key === key) return cache.p;
  const p = readJson<IRunnerConfig>(graph, loc, RUNNER_FILE).then((c) => (c && c.subscriptionId && c.account && c.resourceGroup && c.organization ? c : undefined));
  cache = { key, p };
  // 읽기 실패는 다음에 다시 읽게
  p.catch(() => {
    if (cache && cache.p === p) cache = undefined;
  });
  return p;
}

export async function saveRunnerConfig(graph: Graph, loc: IStoreLocation, c: IRunnerConfig): Promise<void> {
  await writeJson(graph, loc, RUNNER_FILE, c);
  cache = { key: locKey(loc), p: Promise.resolve(c) };
}

export function forgetRunnerConfig(): void {
  cache = undefined;
}

export async function loadRunLog(graph: Graph, loc: IStoreLocation): Promise<IMailRunLog> {
  return cleanLog(await readJson<IMailRunLog>(graph, loc, RUNNER_LOG_FILE));
}

/** 최신 기록을 다시 읽어 이 기록만 넣고(다른 분 기록을 덮지 않게) 저장 */
export async function saveRun(graph: Graph, loc: IStoreLocation, rec: IMailRunRec, also?: (log: IMailRunLog) => IMailRunLog): Promise<void> {
  const log = await loadRunLog(graph, loc);
  let next = upsertRun(log, rec);
  if (also) next = also(next);
  await writeJson(graph, loc, RUNNER_LOG_FILE, next);
}

export interface IRunMeta {
  by: string;
  email: string;
  source: string;
  title: string;
  /** 되돌리는 기록 id들(실패한 것만 다시 한 기록까지 함께 되돌림) */
  undoOf?: string[];
}

export interface IRunOutcome {
  rec: IMailRunRec;
  /** 기다리는 시간 안에 끝나지 않음(Azure에서 계속 돎) */
  pending: boolean;
  /** 기록 저장 실패 등(실행은 됨) */
  warnings: string[];
}

/** 넘기기 전 검사: 잘못된 건·서로 지우는 건 */
export function opsErrors(ops: IMailOp[]): string[] {
  const e: string[] = [];
  ops.forEach((o) => {
    const p = opProblem(o);
    if (p) e.push(`${o.name || o.m}: ${p}`);
  });
  const c = conflictingOps(ops);
  if (c.length) e.push(`같은 그룹에 넣고 빼는 건이 함께 있습니다: ${c.slice(0, 5).join(', ')}`);
  return e;
}

/**
 * 실행: 작업 만들기 → '하는 중' 기록 → 결과 기다리기 → 결과 기록.
 * 첫 작업을 만들지 못하면(권한 없음 등) 아무것도 기록하지 않고 throw(화면은 PowerShell 명령으로 안내).
 * 테스트 주소에서는 Azure를 부르지 않고 '시험'으로만 기록한다.
 */
export async function runMailOps(
  graph: Graph,
  loc: IStoreLocation,
  cfg: IRunnerConfig,
  rawOps: IMailOp[],
  meta: IRunMeta,
  opts: { dry?: boolean; deps?: IRunnerDeps; waitMs?: number; onTick?: (text: string) => void } = {}
): Promise<IRunOutcome> {
  const ops = normalizeOps(rawOps);
  const bad = opsErrors(ops);
  if (bad.length) throw new Error(bad.join(' / '));
  if (!ops.length) throw new Error('바꿀 메일 그룹 회원이 없습니다.');
  const d = opts.deps || runnerDeps(graph);
  const warnings: string[] = [];
  const base: IMailRunRec = {
    id: newJobId(),
    at: new Date().toISOString(),
    by: meta.by,
    email: meta.email,
    source: meta.source,
    title: meta.title,
    ops,
    jobs: [],
    status: 'running',
    ...(meta.undoOf && meta.undoOf.length ? { undoOf: meta.undoOf.join(',') } : {})
  };
  const markUndo = (log: IMailRunLog): IMailRunLog =>
    meta.undoOf && meta.undoOf.length ? { ...log, runs: log.runs.map((r) => ((meta.undoOf as string[]).indexOf(r.id) >= 0 ? { ...r, undoneBy: base.id } : r)) } : log;

  if (isTestEnv()) {
    const rec: IMailRunRec = { ...base, simulated: true, status: 'done', results: ops.map((_, i) => ({ i, r: 'dry' as const })), finishedAt: new Date().toISOString() };
    await saveRun(graph, loc, rec, markUndo).catch((e) => warnings.push(`기록을 저장하지 못했습니다: ${armError(e)}`));
    return { rec, pending: false, warnings };
  }

  const chunks = chunkOps(ops);
  const jobs: string[] = [];
  let startErr: string | undefined;
  for (let i = 0; i < chunks.length; i++) {
    const id = newJobId();
    try {
      if (opts.onTick) opts.onTick(chunks.length > 1 ? `Azure에 작업을 만드는 중… (${i + 1}/${chunks.length})` : 'Azure에 작업을 만드는 중…');
      await startJob(d, cfg, chunks[i], !!opts.dry, id);
      jobs.push(id);
    } catch (e) {
      if (i === 0) throw new Error(armError(e));
      startErr = armError(e);
      break;
    }
  }
  let rec: IMailRunRec = { ...base, jobs };
  await saveRun(graph, loc, rec).catch((e) => warnings.push(`'하는 중' 기록을 저장하지 못했습니다(실행은 계속): ${armError(e)}`));

  const w = await waitJobs(d, cfg, jobs, {
    waitMs: opts.waitMs,
    onTick: (status, ms) => {
      if (!opts.onTick) return;
      const run = status.filter((s) => s === 'Running').length;
      const min = Math.floor(ms / 60000);
      opts.onTick(
        `${run ? 'Exchange에서 바꾸는 중' : 'Azure가 실행기를 준비하는 중'}… ${min ? `${min}분 지남` : '방금 시작'}(보통 1~3분, 새로 만든 계정은 Exchange에 퍼질 때까지 몇 분 더). 이 화면을 닫아도 Azure에서 계속됩니다.`
      );
    }
  });
  const outs: (IRunnerJobOut | undefined)[] = chunks.map((_, i) => (i < jobs.length ? w.outs[i] : { ok: false, stage: 'start', error: startErr || '작업을 만들지 못했습니다.' }));
  if (w.pending) {
    // 끝난 작업 결과만 먼저 적는다(끝나지 않은 건은 결과 없음)
    const partial = mergeResults(chunks, outs, ops);
    rec = { ...rec, results: partial, status: 'running' };
    await saveRun(graph, loc, rec, markUndo).catch((e) => warnings.push(`기록을 저장하지 못했습니다: ${armError(e)}`));
    return { rec, pending: true, warnings };
  }
  const results = mergeResults(chunks, outs, ops);
  rec = { ...rec, results, status: 'running', finishedAt: new Date().toISOString() };
  rec.status = finalStatus(rec, outs);
  const firstErr = outs.find((o) => o && !o.ok);
  if (firstErr) rec.error = `${firstErr.stage === 'connect' ? 'Exchange 연결 실패' : '실행기 오류'}: ${firstErr.error || ''}`.trim();
  await saveRun(graph, loc, rec, markUndo).catch((e) => warnings.push(`결과 기록을 저장하지 못했습니다: ${armError(e)}`));
  return { rec, pending: false, warnings };
}

/** '하는 중' 기록의 결과를 Azure에서 다시 읽는다(끝났으면 기록을 고쳐 저장) */
export async function refreshRun(graph: Graph, loc: IStoreLocation, cfg: IRunnerConfig, rec: IMailRunRec, deps?: IRunnerDeps): Promise<IMailRunRec> {
  if (rec.status !== 'running' || rec.simulated || !rec.jobs.length) return rec;
  const d = deps || runnerDeps(graph);
  const outs: (IRunnerJobOut | undefined)[] = [];
  for (let i = 0; i < rec.jobs.length; i++) {
    const r = await readJob(d, cfg, rec.jobs[i]);
    outs.push(r.finished ? r.out || { ok: false, stage: 'job', error: r.exception || `작업이 '${r.status}' 상태로 끝났습니다.` } : undefined);
  }
  const all = chunkOps(rec.ops);
  const fullOuts = all.map((_, i) => (i < outs.length ? outs[i] : { ok: false, stage: 'start', error: '작업을 만들지 못했습니다.' }));
  if (fullOuts.some((o) => !o)) {
    // 일부만 끝남: 끝난 것만 결과에 넣어 둔다
    const partial = mergeResults(all, fullOuts, rec.ops);
    if (partial.length === (rec.results || []).length) return rec;
    const mid: IMailRunRec = { ...rec, results: partial };
    await saveRun(graph, loc, mid);
    return mid;
  }
  const results = mergeResults(all, fullOuts, rec.ops);
  const next: IMailRunRec = { ...rec, results, finishedAt: new Date().toISOString(), status: 'running' };
  next.status = finalStatus(next, fullOuts);
  const firstErr = fullOuts.find((o) => o && !o.ok);
  if (firstErr) next.error = `${firstErr.stage === 'connect' ? 'Exchange 연결 실패' : '실행기 오류'}: ${firstErr.error || ''}`.trim();
  await saveRun(graph, loc, next);
  return next;
}
