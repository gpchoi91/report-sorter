import { Graph } from './graph';
import { IAppConfig, IAppData } from './config';
import { readJson, writeJson } from './store';
import { loadTeacherList } from './teachers';
import { DUTY_KINDS, DutyStore, dutyPool, isDutyManager } from './duty';
import { isoDate } from './dates';
import { audit } from './audit';

/** 앱 설정 폴더: 하루 한 번 자동 반영한 기록(잠금 겸용) */
export const POOL_SYNC_FILE = '지도 당번 자동 반영.json';

export interface IPoolSyncChange {
  kind: string;
  name: string;
  added: string[];
  removed: string[];
}
export interface IPoolSyncRun {
  day: string;
  at: string;
  by: string;
  changes: IPoolSyncChange[];
  error?: string;
}
export interface IPoolSyncLog {
  /** 마지막으로 확인한 날(이 날은 다시 안 함) */
  day: string;
  at: string;
  by: string;
  /** 바뀐 것이 있었던 실행(최근 30개) */
  runs: IPoolSyncRun[];
}

export function readPoolSyncLog(graph: Graph, data: IAppData): Promise<IPoolSyncLog | undefined> {
  return readJson<IPoolSyncLog>(graph, data.settingsLoc, POOL_SYNC_FILE).catch(() => undefined);
}

/**
 * 관리 › 지도 당번 선생님에서 정한 그룹·더한 분·뺀 분으로 지금 명단을 다시 만들어,
 * 각 지도 엑셀 '선생님' 시트와 다르면 고쳐 쓴다('저장하고 엑셀에 반영'을 대신 누르는 것).
 * 하루 처음 앱을 연 관리자·지도 당번 담당자가 뒤에서 한 번 한다. force면 오늘 했어도 다시.
 */
export async function dailyPoolSync(graph: Graph, cfg: IAppConfig, data: IAppData, myName: string, force = false): Promise<IPoolSyncRun | undefined> {
  if (!isDutyManager(cfg, data, myName)) return undefined;
  const pools = (data.settings.duty && data.settings.duty.pool) || {};
  const kinds = DUTY_KINDS.filter((k) => {
    const p = pools[k.key];
    return p && (p.groups.length || (p.include || []).length);
  });
  if (!kinds.length) return undefined;
  const today = isoDate(new Date());
  const log = await readPoolSyncLog(graph, data);
  if (!force && log && log.day === today) return undefined;
  const runs = (log && log.runs) || [];
  const at = new Date().toISOString();
  // 먼저 오늘 표시를 해서 다른 분이 같이 열어도 두 번 하지 않게
  await writeJson(graph, data.settingsLoc, POOL_SYNC_FILE, { day: today, at, by: myName, runs });
  const run: IPoolSyncRun = { day: today, at, by: myName, changes: [] };
  try {
    const store = new DutyStore(graph, data.settingsLoc, data.settings.files && data.settings.files.duty);
    const book = await store.load();
    if (!book) return run;
    const upn = data.me.userPrincipalName || data.me.mail || '';
    for (const k of kinds) {
      if (!store.parts[k.key].book) continue;
      const p = pools[k.key];
      const list = await loadTeacherList(graph, { groups: p.groups, include: p.include || [], exclude: p.exclude || [] }, upn);
      const people = dutyPool(list)
        .map((t) => ({ name: t.name, email: t.email }))
        .sort((a, b) => a.name.localeCompare(b.name, 'ko'));
      if (!people.length) continue; // 그룹을 못 읽었을 때 명단을 비우지 않게
      const old = (store.book && store.book.kindTeachers[k.key]) || [];
      const key = (t: { name: string; email?: string }): string => (t.email || t.name).trim().toLowerCase();
      const oldKeys = old.map(key);
      const newKeys = people.map(key);
      const added = people.filter((t) => oldKeys.indexOf(key(t)) < 0).map((t) => t.name);
      const removed = old.filter((t) => newKeys.indexOf(key(t)) < 0).map((t) => t.name);
      if (!added.length && !removed.length) continue;
      await store.writeKindTeachers(k, people);
      run.changes.push({ kind: k.key, name: k.name, added, removed });
    }
  } catch (e) {
    run.error = (e as Error).message;
  }
  if (run.changes.length || run.error) {
    await writeJson(graph, data.settingsLoc, POOL_SYNC_FILE, { day: today, at, by: myName, runs: [run].concat(runs).slice(0, 30) });
    if (run.changes.length)
      audit('duty', '지도 당번 선생님 자동 반영', run.changes.length, run.changes.map((c) => `${c.name} +${c.added.length} −${c.removed.length}`).join(', '));
  }
  return run;
}

/** 기록 한 줄: '경건반 +1명(김○○), −1명(이○○)' */
export function changeText(c: IPoolSyncChange): string {
  const parts: string[] = [];
  if (c.added.length) parts.push(`+${c.added.length}명(${c.added.join(', ')})`);
  if (c.removed.length) parts.push(`−${c.removed.length}명(${c.removed.join(', ')})`);
  return `${c.name} ${parts.join(', ')}`;
}
