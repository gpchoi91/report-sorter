import { Graph } from './graph';
import { IAppConfig, IAppData, ManagerData, managerWho } from './config';
import { readJson, writeJson } from './store';
import { loadTeacherList } from './teachers';
import { DUTY_KINDS, DutyStore, IDutyTeacher, dutyManagers, dutyPool, isDutyManager } from './duty';
import { IHomonymLink, IMyName, ISchoolAccounts, appHomonyms, deniedByHomonym, homonymLinks, linkedName, nameBase, nameParen, waitsForAccounts } from './names';
import { isoDate } from './dates';
import { audit } from './audit';

/**
 * 당번 '선생님' 시트에 쓸 이름(C1). 계정 이름에는 괄호가 없어 같은 이름 두 분이 늘 '김영수' 두 줄이 되므로,
 * 같은 이름이면(명단에 기본 이름이 같은 계정이 둘 이상이거나 앱이 아는 같은 이름 묶음) 이메일로 괄호 이름을 찾아 쓴다:
 * 담임 명단 이메일 → 지금 '선생님' 시트(손으로 고친 괄호 이름 유지) → 관리자 연결표.
 * 못 찾으면 기본 이름 그대로 두고 unresolved에 넣는다(관리자 안내: 관리 › 같은 이름 선생님에서 연결).
 */
export function dutyPoolNames(
  list: { name: string; email: string }[],
  known: { homerooms?: { teacherName: string; teacherEmail?: string }[]; links?: IHomonymLink[]; sheet?: IDutyTeacher[]; homonyms?: string[] } = {}
): { people: IDutyTeacher[]; unresolved: string[] } {
  const byBase: { [b: string]: string[] } = {};
  for (const t of list) {
    const b = nameBase(t.name);
    const m = (t.email || '').trim().toLowerCase();
    const l = byBase[b] || (byBase[b] = []);
    if (m && l.indexOf(m) < 0) l.push(m);
  }
  const hom = known.homonyms || [];
  const unresolved: string[] = [];
  const people = list.map((t) => {
    const b = nameBase(t.name);
    if (nameParen(t.name) || !((byBase[b] || []).length > 1 || hom.indexOf(b) >= 0)) return { name: t.name, email: t.email };
    const f = linkedName(t.email, b, known.homerooms || [], known.links || [], known.sheet || []);
    if (f) return { name: f.name, email: t.email };
    if (unresolved.indexOf(`${t.name}(${t.email})`) < 0) unresolved.push(`${t.name}(${t.email})`);
    return { name: t.name, email: t.email };
  });
  return { people: people.sort((a, b) => a.name.localeCompare(b.name, 'ko')), unresolved };
}

/** 이름만 적힌 지도 담당자 항목이 같은 이름 때문에 나인지 정하지 못한 것(안내용: HOMONYM_DENY_MSG) */
export function dutyManagerDenied(cfg: IAppConfig, data: ManagerData, myName: string, who: IMyName | undefined = managerWho(data)): boolean {
  if (!who || isDutyManager(cfg, data, myName, undefined, who)) return false;
  return DUTY_KINDS.some((k) => dutyManagers(data.settings, k.key).some((p) => !(p.email || '').trim() && deniedByHomonym(p.name, who)));
}

/** 이름만 적힌 지도 담당자 항목에 내 이름이 있는데 학교 계정 목록을 읽는 중이라 아직 판정하지 않음(타일 '확인 중') */
export function dutyManagerPending(cfg: IAppConfig, data: ManagerData, myName: string, who: IMyName | undefined): boolean {
  if (!who || isDutyManager(cfg, data, myName, undefined, who)) return false;
  return DUTY_KINDS.some((k) => dutyManagers(data.settings, k.key).some((p) => !(p.email || '').trim() && waitsForAccounts(p.name, who)));
}

/** 하루 한 번 당번 '선생님' 시트 맞추기를 이 계정이 해도 되는가(관리자·담당자, 판정은 학교 계정 목록까지 보고 엄격하게) */
export function poolSyncAllowed(cfg: IAppConfig, data: ManagerData, myName: string, school?: ISchoolAccounts): boolean {
  return isDutyManager(cfg, data, myName, undefined, managerWho(data, school ? { school } : {}));
}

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
  /** 같은 이름인데 괄호 이름을 몰라 기본 이름으로 넣은 분(관리자 안내) */
  unresolved?: string[];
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
export async function dailyPoolSync(
  graph: Graph,
  cfg: IAppConfig,
  data: IAppData,
  myName: string,
  force = false,
  school?: ISchoolAccounts
): Promise<IPoolSyncRun | undefined> {
  // 쓰기 경로라 담당자 판정은 처음 화면·당번 화면과 같은 학교 계정 목록으로(읽는 중이면 이름만 적힌 담당자는 아직 아님, C2)
  if (!poolSyncAllowed(cfg, data, myName, school)) return undefined;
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
      const old = (store.book && store.book.kindTeachers[k.key]) || [];
      // 같은 이름 선생님은 괄호 이름으로(담임 명단·지금 시트·연결표 이메일). 모르면 기본 이름 + 기록에 남김
      const named = dutyPoolNames(dutyPool(list), {
        homerooms: data.homerooms,
        links: homonymLinks(data.settings),
        sheet: old.concat((store.book && store.book.teachers) || []),
        homonyms: appHomonyms(data)
      });
      const people = named.people;
      if (!people.length) continue; // 그룹을 못 읽었을 때 명단을 비우지 않게
      if (named.unresolved.length) run.unresolved = (run.unresolved || []).concat(named.unresolved.filter((n) => (run.unresolved || []).indexOf(n) < 0));
      const key = (t: { name: string; email?: string }): string => (t.email || t.name).trim().toLowerCase();
      const oldKeys = old.map(key);
      const newKeys = people.map(key);
      const added = people.filter((t) => oldKeys.indexOf(key(t)) < 0).map((t) => t.name);
      const removed = old.filter((t) => newKeys.indexOf(key(t)) < 0).map((t) => t.name);
      // 괄호 이름만 바뀐 경우(같은 계정)도 고쳐 쓴다
      const renamed = people.some((t) => old.some((o) => key(o) === key(t) && o.name !== t.name));
      if (!added.length && !removed.length && !renamed) continue;
      await store.writeKindTeachers(k, people);
      run.changes.push({ kind: k.key, name: k.name, added, removed });
    }
  } catch (e) {
    run.error = (e as Error).message;
  }
  if (run.changes.length || run.error || (run.unresolved && run.unresolved.length)) {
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
