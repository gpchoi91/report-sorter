import { IStudent } from './classify';
import { INamedStudent, sameStudentName, studentNameKey } from './studentName';
import { IN_KINDS, OUT_KINDS, parseId, studentId } from './enrollment';
import { ICGroup, ICRun, ICUser, groupBlockReason, isMailOnlyGroup } from './m365Center';
import { ISaSku, NameFormat, classKey, displayNameOf, idOfUpn, isStudentUpn, matchGroups } from './studentAccounts';

/**
 * M365 간편 관리센터 › 🔄 학적변동 계정(1.89.0)
 * 학적변동 엑셀(전입·편입·재입학·전출·자퇴·휴학)과 학교 계정을 견주어 할 일을 만든다(순수 함수).
 *  - 전입·편입·재입학: 계정이 없으면 만들기(주소 {학년도}_{학번}@, 반 그룹, 학생 라이선스), 막혀 있으면 풀기,
 *    계정이 있어도 반 그룹(메일 그룹 포함)에 없으면 '반 그룹 넣기'(회원을 읽은 그룹만)
 *  - 전출·자퇴: 로그인 막기 + 라이선스 회수 → 막은 날부터 30일 뒤 삭제
 *  - 휴학: 로그인 막기
 * 할 일은 따로 저장하지 않는다. 처리하면 계정 상태가 바뀌어 저절로 목록에서 빠진다.
 */

export const DELETE_WAIT_DAYS = 30;
const DAY = 24 * 60 * 60 * 1000;

export type EaAction = 'create' | 'unblock' | 'group' | 'block' | 'hold' | 'delete' | 'wait' | 'check';

export const EA_ACTION_TEXT: Record<EaAction, string> = {
  create: '계정 만들기',
  unblock: '로그인 풀기',
  group: '반 그룹 넣기',
  block: '로그인 막기·라이선스 회수',
  hold: '로그인 막기(휴학)',
  delete: '계정 삭제',
  wait: '삭제 기다림',
  check: '확인 필요'
};

/** 학적변동 엑셀 한 줄(필요한 칸만) */
export interface IEaRow {
  kind: string;
  id: string;
  name: string;
  outDate: string;
  inDate: string;
  row?: number;
  /** 지난 학년도 시트에서 넘어온 줄이면 그 학년도(1.90.1). 막기·삭제가 남은 것만 할 일로 남는다 */
  year?: number;
}

export interface IEaItem {
  key: string;
  id: string;
  name: string;
  /** 학적변동 구분(전입 등). 명단 맞춰 보기에서 온 것은 '명단' */
  kind: string;
  /** 전입일자·전출일자(YYYY-MM-DD) */
  date: string;
  grade: number;
  cls: number;
  action: EaAction;
  source: 'enroll' | 'roster';
  /** 지금 계정(만들기 말고는 있음) */
  user?: ICUser;
  /** 만들 계정 주소 @ 앞 */
  local?: string;
  /** 만들 계정 표시 이름 */
  display?: string;
  /** 넣을 반 그룹 */
  groupId?: string;
  /** 반 그룹에 대한 알림(못 찾음·여럿·메일 그룹) */
  groupNote?: string;
  /** 알아 둘 점 */
  note?: string;
  /** 이것 때문에 할 수 없음 */
  problem?: string;
  /** 로그인을 막은 날(ISO) */
  since?: string;
  /** 이 날부터 삭제 가능(YYYY-MM-DD) */
  deleteFrom?: string;
  /** 막은 날을 몰라 삭제를 미룸(관리센터 기록도, 표시 파일에 남긴 날도 없음) */
  blockUnknown?: boolean;
  /** 막은 날이 '앱이 막힌 것을 처음 본 날'이다(관리센터 기록·직접 확인한 날이 아님): 관리자가 실제 막은 날을 넣을 수 있다 */
  blockFirstSeen?: boolean;
  /** 막은 날을 관리자가 직접 확인해 넣었다(넣은 분) */
  blockManualBy?: string;
  /** 이 할 일이 나온 학적변동 줄의 markKey('이미 처리함' 표시용) */
  mark?: string;
  /** 지난 학년도 기록에서 넘어온 할 일이면 그 학년도 */
  year?: number;
}

export interface IEaInput {
  rows: IEaRow[];
  users: ICUser[];
  groups: ICGroup[];
  runs: ICRun[];
  /** 계정 주소 앞자리(학년도 두 자리, 예 '26'). 빈 글자면 앞자리 없이 학번만 */
  prefix: string;
  domain: string;
  nameFormat: NameFormat;
  now: number;
  /** 테스트 주소: 시험 기록도 막은 날로 친다 */
  test?: boolean;
  /** 앱이 채운 주소와 다르게 만든 계정(학번|이름 → 실제 주소, '이미 처리함' 표시에 적힌 것) */
  aliases?: { [studentKey: string]: string };
  /** '이미 처리함'으로 표시한 할 일(`${markKey}#${action}`) — 그 단계만 뺀다(막기를 표시해도 30일 뒤 삭제는 다시 뜬다) */
  done?: string[];
  /** 반 그룹의 사용자 회원(그룹 id → 사용자 id). 읽은 그룹만 들어 있고, 없으면 회원 확인을 건너뛴다(1.90.1) */
  members?: { [groupId: string]: string[] | undefined };
  /** 표시 파일에 따로 남긴 막은 날(user id → ISO, 관리센터 기록이 잘려도 남음). enrollMarks.blocked */
  blockedSeen?: { [userId: string]: string };
  /** 관리자가 직접 확인해 넣은 막은 날(user id → 넣은 분·때). enrollMarks.blockedManual */
  blockedManual?: { [userId: string]: { by: string; at: string } };
  /**
   * 지금 학년도 학생 명단(학생 통합 자료 '학생' 시트, 비고의 정식 이름 포함). 주면 이번 학년도 학적변동 줄의 성명이 학생 시트 이름이나
   * 정식 이름과 같을 때 두 이름을 모두 그 학생 이름으로 보아 계정을 찾고, 두 이름으로 적힌 줄은 한 학생으로 묶는다(10회차 R10F-6)
   */
  roster?: IStudent[];
}

const lower = (s?: unknown): string => String(s || '').trim().toLowerCase();
/** 표시 이름에서 학번(26_10101·10101)과 빈칸·괄호를 뺀 이름 */
export const nameOf = (s?: unknown): string =>
  String(s || '')
    .replace(/(?:\d{2}_)?\d{5}/g, '')
    .replace(/\(.*?\)/g, '')
    .replace(/\s/g, '')
    .toLowerCase();
/**
 * 계정 표시 이름이 이 학생 이름인지. 학생 명단 줄(INamedStudent)을 주면 비고의 정식 이름도 같은 학생 이름으로 본다(9회차 R9F-5).
 * 학적변동 기록처럼 이름 하나만 있으면 그 이름만
 */
export const sameName = (u: Pick<ICUser, 'displayName'>, who: string | INamedStudent): boolean => {
  const d = nameOf(u.displayName);
  const names = typeof who === 'string' ? [who] : [who.name, who.formalName || ''];
  return !!d && names.some((n) => !!nameOf(n) && nameOf(n) === d);
};
/** 줄의 날짜(전입류는 전입일자, 나머지는 전출일자) */
const rowDay = (r: IEaRow): string => (IN_KINDS.indexOf(r.kind) >= 0 ? r.inDate || r.outDate : r.outDate || r.inDate) || '';
const enabled = (u: ICUser): boolean => u.accountEnabled !== false;
const isoDay = (ms: number): string => new Date(ms).toISOString().slice(0, 10);
const KST = 9 * 3600e3;

/** 학생 계정 주소 앞자리: 로그인 되는 학생 계정에서 가장 많이 쓰는 것(없으면 학년도 두 자리) */
export function studentPrefix(users: ICUser[], year: number): string {
  const n: { [p: string]: number } = {};
  users.forEach((u) => {
    if (!enabled(u) || !isStudentUpn(u.userPrincipalName)) return;
    const m = /^(?:(\d{2})_)?\d{5}@/.exec(lower(u.userPrincipalName));
    if (!m) return;
    const p = m[1] || '';
    n[p] = (n[p] || 0) + 1;
  });
  // 올해 학년도 앞자리로 된 계정이 하나라도 있으면 그것을 쓴다: 새 학년도로 넘어가는 중(새 앞자리 계정이 아직 적음)에
  // 다수결로 정하면 전입생 계정이 지난 앞자리로 만들어지고 졸업생 후보가 틀어진다(E-28·E-29)
  // (앞자리를 안 쓰는 학교(대부분 '학번@')는 그대로 둔다)
  const yy = String(year % 100).padStart(2, '0');
  const best = Object.keys(n).sort((a, b) => n[b] - n[a] || (a < b ? 1 : -1))[0];
  if (best && n[yy]) return yy;
  // 2월에 졸업생까지 모두 막아 올해 앞자리 계정이 없고 다음 학년도 앞자리만 남아도, 3월 전에는 올해 앞자리다(R3C-2)
  if (best === String((year + 1) % 100).padStart(2, '0')) return yy;
  return best !== undefined ? best : yy;
}

/** 앞자리를 다수결로 정했을 때와 다르면 알릴 말(올해 앞자리 계정이 아직 적음) */
export function studentPrefixNote(users: ICUser[], year: number): string | undefined {
  const n: { [p: string]: number } = {};
  users.forEach((u) => {
    if (!enabled(u) || !isStudentUpn(u.userPrincipalName)) return;
    const m = /^(?:(\d{2})_)?\d{5}@/.exec(lower(u.userPrincipalName));
    if (m) n[m[1] || ''] = (n[m[1] || ''] || 0) + 1;
  });
  const cur = studentPrefix(users, year);
  const most = Object.keys(n).sort((a, b) => n[b] - n[a] || (a < b ? 1 : -1))[0];
  if (most === undefined || most === cur) return undefined;
  return `새 학생 계정 앞자리는 올해 학년도 '${cur}_'로 정했습니다(아직 '${most ? `${most}_` : '앞자리 없음'}' 계정이 ${n[most]}개로 더 많음). 학교에서 다른 앞자리를 쓰면 만들기 전에 확인해 주세요.`;
}

/** 학생 계정 도메인: 학생 계정에서 가장 많이 쓰는 것 */
export function studentDomain(users: ICUser[], fallback: string): string {
  const n: { [d: string]: number } = {};
  users.forEach((u) => {
    if (!isStudentUpn(u.userPrincipalName)) return;
    const d = lower(u.userPrincipalName).split('@')[1];
    if (d) n[d] = (n[d] || 0) + 1;
  });
  return Object.keys(n).sort((a, b) => n[b] - n[a])[0] || lower(fallback);
}

/** 학생 표시 이름 형식(학번 이름 / 이름) */
export function studentNameFormat(users: ICUser[]): NameFormat {
  let withId = 0;
  let all = 0;
  users.forEach((u) => {
    const id = isStudentUpn(u.userPrincipalName) ? idOfUpn(u.userPrincipalName) : undefined;
    if (!id) return;
    all++;
    if (u.displayName.indexOf(id) >= 0) withId++;
  });
  return all && withId > all / 2 ? 'idName' : 'name';
}

/** 학생 라이선스: 학생 계정이 직접 받은 것 중 가장 많은 것(없으면 이름에 STUDENT가 있는 것) */
export function studentSku(users: ICUser[], skus: ISaSku[]): string | undefined {
  const have: { [id: string]: boolean } = {};
  skus.forEach((s) => (have[s.skuId] = true));
  const n: { [id: string]: number } = {};
  users.forEach((u) => {
    if (!isStudentUpn(u.userPrincipalName)) return;
    const byGroup: { [id: string]: boolean } = {};
    (u.licenseAssignmentStates || []).forEach((st) => st.assignedByGroup && (byGroup[st.skuId] = true));
    (u.assignedLicenses || []).forEach((l) => {
      if (have[l.skuId] && !byGroup[l.skuId]) n[l.skuId] = (n[l.skuId] || 0) + 1;
    });
  });
  const best = Object.keys(n).sort((a, b) => n[b] - n[a])[0];
  if (best) return best;
  const st = skus.find((s) => /STUDENT|STUUSE/.test(s.skuPartNumber));
  return st ? st.skuId : undefined;
}

/** 메일 주소가 반 모양(201@)인지 */
export const isClassMail = (g: Pick<ICGroup, 'mail'>, grade: number, cls: number): boolean => lower(g.mail).indexOf(`${grade}${String(cls).padStart(2, '0')}@`) === 0;

/** 반 그룹: 메일 주소가 반 모양(201@)인 그룹을 먼저, 그다음 앱에서 회원을 바꿀 수 있는 그룹 */
export function classGroup(groups: ICGroup[], grade: number, cls: number): { group?: ICGroup; note?: string } {
  const all = (matchGroups(groups)[classKey(grade, cls)] || []) as ICGroup[];
  if (!all.length) return { note: `${grade}학년 ${cls}반 그룹을 찾지 못했습니다. 만든 뒤 그룹은 따로 넣어 주세요.` };
  const mailLike = all.filter((g) => isClassMail(g, grade, cls));
  let pick = mailLike.length === 1 ? mailLike : all.filter((g) => !groupBlockReason(g));
  if (pick.length !== 1 && mailLike.length > 1) pick = mailLike;
  if (pick.length === 1) {
    const g = pick[0];
    if (isMailOnlyGroup(g)) return { group: g, note: `'${g.displayName}'은 앱에서 넣을 수 없는 메일 그룹입니다. 만든 뒤 이 학생이 '반 그룹 넣기'로 남고, 관리 센터에서 넣는 방법을 안내합니다.` };
    const why = groupBlockReason(g);
    return why ? { note: why } : { group: g };
  }
  return { note: `${grade}학년 ${cls}반 그룹이 여러 개입니다(${all.map((g) => g.displayName).join(', ')}). 넣을 그룹을 골라 주세요.` };
}

/** 관리센터 기록에서 이 계정의 로그인을 막은 가장 최근 때(되돌린 기록은 뺌) */
export function blockedAt(runs: ICRun[], userId: string, test?: boolean): string | undefined {
  let at: string | undefined;
  runs.forEach((r) => {
    if (r.rolledBackAt || (r.test && !test)) return;
    r.rows.forEach((row) => {
      if (row.userId !== userId) return;
      const hit = row.steps.some((s) => s.kind === 'signIn' && s.after === '막힘' && (s.result === 'ok' || s.result === 'simulated'));
      if (hit && (!at || r.at > at)) at = r.at;
    });
  });
  return at;
}

/**
 * 이 계정을 막은 때: 관리센터 기록(blockedAt)과 표시 파일에 남긴 날(blockedSeen) 중 늦은 것.
 * 남긴 날이 그 뒤 앱으로 로그인을 푼 때(allowedAt)보다 앞이면 옛 막기라 버린다. 모르면 undefined(삭제 보류)
 */
export function blockedSince(inp: Pick<IEaInput, 'runs' | 'test' | 'blockedSeen'>, userId: string): string | undefined {
  const run = blockedAt(inp.runs, userId, inp.test);
  let seen = inp.blockedSeen && inp.blockedSeen[userId];
  const al = allowedAt(inp.runs, userId, inp.test);
  if (seen && al && al > seen) seen = undefined;
  if (seen && isNaN(Date.parse(seen))) seen = undefined;
  if (run && seen) return run > seen ? run : seen;
  return run || seen;
}

/**
 * 표시 파일의 막은 날(blocked) 맞추기: 삭제를 기다리는 계정(막힘)마다 아직 없으면 남기고(관리센터 기록의 막은 날, 없으면 지금),
 * 다시 로그인되는 계정은 지운다(다음에 막으면 새로 셈). 기록이 20개로 잘려도 막은 날을 잃지 않게 한다.
 */
export function blockedSeenChanges(items: IEaItem[], inp: Pick<IEaInput, 'runs' | 'test' | 'users' | 'blockedSeen'>, nowIso: string): { add: { [userId: string]: string }; remove: string[] } {
  const seen = inp.blockedSeen || {};
  const add: { [userId: string]: string } = {};
  items.forEach((x) => {
    if ((x.action !== 'delete' && x.action !== 'wait') || x.source !== 'enroll' || !x.user || enabled(x.user)) return;
    const id = x.user.id;
    const run = blockedAt(inp.runs, id, inp.test);
    const cur = seen[id];
    const al = allowedAt(inp.runs, id, inp.test);
    // 이미 남긴 날이 있고 그 뒤 푼 기록이 없으면 그대로(앞당기거나 늦추지 않음)
    if (cur && !(al && al > cur)) return;
    add[id] = run && !(al && al > run) ? run : nowIso;
  });
  const remove = Object.keys(seen).filter((id) => {
    const u = inp.users.find((x) => x.id === id);
    return !!u && enabled(u);
  });
  // 푼 뒤 다시 막혀 새로 남길 것은 지우고 다시 더한다
  Object.keys(add).forEach((id) => seen[id] !== undefined && remove.indexOf(id) < 0 && remove.push(id));
  return { add, remove };
}

/** 직접 받은 라이선스(그룹으로 받은 것은 개인에게서 뺄 수 없음) */
export function directSkus(u: ICUser): string[] {
  const byGroup: { [id: string]: boolean } = {};
  (u.licenseAssignmentStates || []).forEach((st) => st.assignedByGroup && (byGroup[st.skuId] = true));
  return (u.assignedLicenses || []).map((l) => l.skuId).filter((id) => !byGroup[id]);
}

interface IIndex {
  byId: { [id: string]: ICUser[] };
  taken: { [addr: string]: ICUser };
}
function index(users: ICUser[]): IIndex {
  const byId: IIndex['byId'] = {};
  const taken: IIndex['taken'] = {};
  users.forEach((u) => {
    taken[lower(u.userPrincipalName)] = u;
    if (u.mail) taken[lower(u.mail)] = u;
    (u.proxyAddresses || []).forEach((p) => (taken[lower(p.replace(/^smtp:/i, ''))] = u));
    if (!isStudentUpn(u.userPrincipalName)) return;
    const id = idOfUpn(u.userPrincipalName);
    if (id) (byId[id] = byId[id] || []).push(u);
  });
  return { byId, taken };
}

/** 학번 계정 중 이름이 같은 것(주소 앞자리가 지금 것 → 로그인 되는 것 순) */
function pickSame(list: ICUser[], name: string | INamedStudent, want: string): ICUser | undefined {
  const same = list.filter((u) => sameName(u, name));
  same.sort((a, b) => (lower(b.userPrincipalName) === want ? 1 : 0) - (lower(a.userPrincipalName) === want ? 1 : 0) || (enabled(b) ? 1 : 0) - (enabled(a) ? 1 : 0));
  return same[0];
}

/** 만들 계정 한 명(전입·명단에서 빠진 학생 공통) */
function createItem(base: Omit<IEaItem, 'action'>, inp: IEaInput, ix: IIndex): IEaItem {
  const local = inp.prefix ? `${inp.prefix}_${base.id}` : base.id;
  const upn = `${local}@${lower(inp.domain)}`;
  const it: IEaItem = { ...base, action: 'create', local, display: displayNameOf(inp.nameFormat, base.id, base.name.trim()) };
  const other = ix.taken[upn];
  if (other) {
    it.action = 'check';
    it.user = other;
    it.problem = `${upn}을(를) '${other.displayName}' 계정이 쓰고 있습니다. 전출·졸업한 학생 계정이면 먼저 정리(삭제)한 뒤 만들어 주세요.`;
    return it;
  }
  const g = classGroup(inp.groups, base.grade, base.cls);
  if (g.group) it.groupId = g.group.id;
  if (g.note) it.groupNote = g.note;
  // 명단에서 찾은 학생은 학적변동 줄이 없어 '반 그룹 넣기'로 남지 않는다: 만든 뒤 그 자리의 상자로 넣는다(6회차 R6D-1)
  if (base.source === 'roster' && g.group && isMailOnlyGroup(g.group)) it.groupNote = `'${g.group.displayName}'은 메일 그룹입니다. 계정을 만든 뒤 바로 아래에 뜨는 '메일 그룹 넣기'로 넣습니다.`;
  const twin = inp.users.filter((u) => isStudentUpn(u.userPrincipalName) && sameName(u, base.name));
  if (twin.length) it.note = `같은 이름 학생 계정이 있습니다(${twin.map((u) => u.userPrincipalName).join(', ')}). 재입학한 같은 학생이면 그 계정을 다시 쓰는 편이 나을 수 있습니다.`;
  return it;
}

/** 'YYYY-MM-DD' 모양인지(엑셀에서 못 읽은 날짜는 원문 그대로 온다) */
const okDay = (d: string): boolean => /^\d{4}-\d{2}-\d{2}$/.test(d) && !isNaN(Date.parse(d));
/** 이 주소 계정을 관리센터에서 지웠는지(되돌린 기록은 뺌) */
export function deletedUpn(runs: ICRun[], upn: string, test?: boolean): boolean {
  const want = lower(upn);
  return runs.some((r) => !r.rolledBackAt && !(r.test && !test) && r.rows.some((row) => lower(row.upn) === want && row.steps.some((s) => s.kind === 'delete' && (s.result === 'ok' || s.result === 'simulated'))));
}
/** 같은 학생의 두 줄 중 뒤 줄인지: 두 날짜를 다 읽을 수 있을 때만 날짜로, 아니면 행 순서로 */
export function laterRow(r: IEaRow, cur: IEaRow): boolean {
  // 학년도가 다르면 올해 줄(year 없음)이, 지난 학년도끼리는 나중 학년도가 뒤
  const ry = r.year || 0;
  const cy = cur.year || 0;
  if (ry !== cy) return ry === 0 || (cy !== 0 && ry > cy);
  const d = rowDay(r);
  const cd = rowDay(cur);
  if (okDay(d) && okDay(cd) && d !== cd) return d > cd;
  return (r.row || 0) >= (cur.row || 0);
}
/** 이 계정의 로그인을 푼 가장 최근 때(되돌린 기록은 뺌) */
export function allowedAt(runs: ICRun[], userId: string, test?: boolean): string | undefined {
  let at: string | undefined;
  runs.forEach((r) => {
    if (r.rolledBackAt || (r.test && !test)) return;
    r.rows.forEach((row) => {
      if (row.userId !== userId) return;
      const hit = row.steps.some((s) => s.kind === 'signIn' && s.after === '로그인 됨' && (s.result === 'ok' || s.result === 'simulated'));
      if (hit && (!at || r.at > at)) at = r.at;
    });
  });
  return at;
}

/** '이미 처리함' 표시 열쇠: 같은 학생이라도 다른 학적변동(구분·날짜가 다른 줄)은 따로 */
export const markKey = (r: IEaRow): string => {
  const k = [String(r.id || '').trim(), nameOf(r.name), String(r.kind || '').trim(), String(r.inDate || '').trim(), String(r.outDate || '').trim()].join('|');
  // 날짜가 둘 다 빈 지난 학년도 줄은 올해 같은 줄과 겹치지 않게 학년도를 붙인다(날짜가 있으면 그 해에 표시한 열쇠 그대로)
  return r.year && !String(r.inDate || '').trim() && !String(r.outDate || '').trim() ? `${k}|y${r.year}` : k;
};
/** 이번 학년도 줄의 학생 명단 학생(학번이 같고 성명이 학생 시트 이름이나 정식 이름과 같은 학생이 꼭 한 명일 때만) */
function rosterStudentOf(roster: IStudent[] | undefined, r: IEaRow): IStudent | undefined {
  if (r.year || !roster) return undefined;
  const id = String(r.id || '').trim();
  const hit = roster.filter((s) => studentId(s) === id && sameStudentName(s, String(r.name || '').trim()));
  return hit.length === 1 ? hit[0] : undefined;
}
/** 계정 표시 이름과 견줄 이름: 학적변동 성명과, 명단 학생이면 그 학생의 다른 이름(학생 시트 이름 또는 정식 이름) */
export function rowWho(r: IEaRow, roster?: IStudent[]): INamedStudent {
  const s = rosterStudentOf(roster, r);
  if (!s) return { name: r.name };
  return { name: r.name, formalName: studentNameKey(s.name) === studentNameKey(r.name) ? s.formalName : s.name };
}
/** 학적변동 한 줄이 할 일 목록에서 쓰는 열쇠(IEaItem.key). roster를 주면 정식 이름으로 적은 줄도 학생 시트 이름 열쇠로(enrollTodo와 같게, R2H-2) */
export function rowItemKey(r: IEaRow, roster?: IStudent[]): string {
  const id = String(r.id || '').trim();
  const name = String(r.name || '').trim();
  const kind = String(r.kind || '').trim();
  if (IN_KINDS.concat(OUT_KINDS).indexOf(kind) < 0 || !parseId(id)) return `bad:${r.year ? `${r.year}-` : ''}${r.row || id}:${name}`;
  const s = rosterStudentOf(roster, r);
  return `e:${id}|${nameOf(s ? s.name : name)}`;
}
/** 학생(학번|이름)마다 가장 나중 줄 */
export function latestRows(rows: IEaRow[], roster?: IStudent[]): { [key: string]: IEaRow } {
  const last: { [k: string]: IEaRow } = {};
  rows.forEach((r) => {
    const k = rowItemKey(r, roster);
    if (k.indexOf('e:') !== 0) return;
    const row = { ...r, kind: String(r.kind).trim(), id: String(r.id).trim() };
    if (!last[k] || laterRow(row, last[k])) last[k] = row;
  });
  return last;
}

/** 표시 파일에서 '다른 주소로 만든 계정' 모으기: 열쇠 앞 두 칸(학번|이름) → upn(학생 계정 모양만) */
export function aliasesOf(marks: { [key: string]: { upn?: string } } | undefined, isStudent: (upn: string) => boolean = isStudentUpn): { [studentKey: string]: string } {
  const out: { [k: string]: string } = {};
  Object.keys(marks || {}).forEach((k) => {
    const m = marks![k];
    // 학생 계정 모양인 주소만(선생님·관리자 계정이 막기·삭제 대상이 되지 않게). 모양이 아닌 것은 파일에 남기고
    // 관리자에게 따로 보여 준다(enrollMarks.ignoredAliases). 모양은 실행기 설정의 학생 계정 모양을 쓸 수 있다
    if (m && typeof m.upn === 'string' && isStudentUpn(m.upn) && isStudent(m.upn)) out[k.split('|').slice(0, 2).join('|')] = m.upn;
  });
  return out;
}
/** '이미 처리함' 표시 열쇠(줄 + 그때 할 일) */
export const doneKey = (x: Pick<IEaItem, 'mark' | 'action'>): string => `${x.mark || ''}#${x.action}`;
export const isDone = (done: string[] | undefined, x: Pick<IEaItem, 'mark' | 'action'>): boolean => !!done && !!x.mark && done.indexOf(doneKey(x)) >= 0;

/** 지난 학년도에서 넘어온 줄이 남길 할 일 */
const CARRY_ACTIONS: EaAction[] = ['block', 'hold', 'delete', 'wait'];

/** 회원을 읽어 볼 반 그룹: 전입·편입·재입학 학생 반의 그룹(앱이 하나로 정한 것만) */
export function classGroupsToCheck(rows: IEaRow[], groups: ICGroup[]): string[] {
  const out: { [id: string]: boolean } = {};
  rows.forEach((r) => {
    if (r.year || IN_KINDS.indexOf(String(r.kind || '').trim()) < 0) return;
    const p = parseId(String(r.id || '').trim());
    if (!p) return;
    const g = classGroup(groups, p.grade, p.cls).group;
    if (g) out[g.id] = true;
  });
  return Object.keys(out);
}

/**
 * 전입·편입한 학생의 계정이 벌써 다음 학년도 주소로 바뀌었는가(2월 학생 계정 학년 전환 뒤, 달력은 아직 올해. R2H-3).
 * 이름이 같고 로그인되는 학생 계정이 하나뿐이고, 그 앞자리가 올해보다 크고 학년이 하나 오른(유급이면 그대로) 학번일 때만.
 * 명단에 같은 이름의 다른 학생이 있으면 그 학생 계정일 수 있어 아니라고 본다(계정 만들기 할 일을 그대로 보임)
 */
function movedOn(inp: IEaInput, r: IEaRow, who: INamedStudent, grade: number): boolean {
  const twins = inp.users.filter((u) => isStudentUpn(u.userPrincipalName) && enabled(u) && sameName(u, who));
  if (twins.length !== 1 || !/^\d{2}$/.test(inp.prefix)) return false;
  const m = /^(\d{2})_(\d{5})@/.exec(lower(twins[0].userPrincipalName));
  if (!m || Number(m[1]) !== (Number(inp.prefix) + 1) % 100) return false;
  const g = Number(m[2].charAt(0));
  if (g !== grade && g !== grade + 1) return false;
  return !(inp.roster || []).some((s) => [who.name, who.formalName || ''].some((n) => !!n && sameStudentName(s, n)) && studentId(s) !== r.id && studentId(s) !== m[2]);
}

/** 학적변동 기록 → 할 일. 같은 학생(학번+이름)은 가장 나중 줄(날짜 → 행 순)만 본다 */
export function enrollTodo(inp: IEaInput): IEaItem[] {
  const ix = index(inp.users);
  // 한국 날짜(UTC로 쓰면 아침 9시 전에는 어제가 된다)
  const today = isoDay(inp.now + KST);
  // 학번이 같아도 이름이 다르면 다른 학생(전출한 학생의 학번을 전입생이 받은 경우)
  const latest: { [k: string]: IEaRow } = {};
  const bad: IEaItem[] = [];
  const known = IN_KINDS.concat(OUT_KINDS);
  inp.rows.forEach((r) => {
    const id = String(r.id || '').trim();
    const name = String(r.name || '').trim();
    if (!r.kind || !name) return;
    const kind = String(r.kind).trim();
    const at = { key: `bad:${r.year ? `${r.year}-` : ''}${r.row || id}:${name}`, year: r.year, mark: markKey(r), id, name, kind, date: r.inDate || r.outDate, grade: 0, cls: 0, action: 'check' as const, source: 'enroll' as const };
    if (known.indexOf(kind) < 0) {
      bad.push({ ...at, problem: `구분 '${kind}'은(는) 앱이 아는 구분(${known.join('·')})이 아니라 계정을 바꾸지 않습니다. 필요하면 계정 바꾸기 탭에서 직접 해 주세요.` });
      return;
    }
    if (!parseId(id)) {
      const twin = inp.users.filter((u) => isStudentUpn(u.userPrincipalName) && sameName(u, name));
      bad.push({
        ...at,
        user: twin.length === 1 ? twin[0] : undefined,
        problem: `학번 '${id}'이(가) 5자리(학년1+반2+번호2)가 아니라 계정을 정할 수 없습니다. 학적변동 기록의 학번을 고쳐 주세요.${twin.length ? ` 같은 이름 계정: ${twin.map((u) => u.userPrincipalName).join(', ')}` : ''}`
      });
      return;
    }
    // 같은 학생을 학생 시트 이름과 정식 이름으로 적은 두 줄은 한 학생(학생 시트 이름 열쇠)으로 묶는다
    const k = rowItemKey(r, inp.roster).slice(2);
    const cur = latest[k];
    const row = { ...r, kind, id, name };
    if (!cur || laterRow(row, cur)) latest[k] = row;
  });
  const out: IEaItem[] = [];
  Object.keys(latest)
    .sort()
    .forEach((k) => {
      const r = latest[k];
      const id = r.id;
      const p = parseId(id)!;
      const name = r.name;
      const local = inp.prefix ? `${inp.prefix}_${id}` : id;
      const want = `${local}@${lower(inp.domain)}`;
      const cands = ix.byId[id] || [];
      // 다른 주소로 만든 계정(표시에 적힌 주소)도 같은 학생 계정으로 본다
      const alias = inp.aliases && inp.aliases[`${id}|${nameOf(name)}`];
      // 별칭도 학생 계정 모양일 때만(표시 파일이 잘못되거나 고쳐져도 선생님·관리자 계정을 막기·삭제 대상으로 잡지 않게)
      const who = rowWho(r, inp.roster);
      const same =
        pickSame(cands, who, want) || (alias && isStudentUpn(alias) ? inp.users.find((u) => isStudentUpn(u.userPrincipalName) && lower(u.userPrincipalName) === lower(alias)) : undefined);
      const twins = cands.filter((u) => sameName(u, who));
      const more = twins.length > 1 ? `같은 학번·이름 계정이 ${twins.length}개입니다(${twins.map((u) => u.userPrincipalName).join(', ')}). 나머지 계정도 확인해 주세요.` : undefined;
      const base = { key: `e:${k}`, id, name, kind: r.kind, grade: p.grade, cls: p.cls, source: 'enroll' as const, mark: markKey(r), year: r.year };
      if (IN_KINDS.indexOf(r.kind) >= 0) {
        const date = r.inDate || r.outDate;
        if (same) {
          if (enabled(same)) {
            // 반 그룹에 실제로 들어 있는지(메일 그룹은 앱이 못 넣어 관리 센터에서 넣은 뒤 여기서 확인된다)
            const g = classGroup(inp.groups, p.grade, p.cls).group;
            const mem = g && inp.members ? inp.members[g.id] : undefined;
            if (g && mem && mem.indexOf(same.id) < 0) out.push({ ...base, date, action: 'group', user: same, groupId: g.id });
            return;
          }
          const old = lower(same.userPrincipalName) !== want ? ` 주소가 ${same.userPrincipalName}(으)로 지금 학년도 주소(${want})와 다릅니다. 주소는 학생 계정 화면에서 바꿀 수 있습니다.` : '';
          out.push({ ...base, date, action: 'unblock', user: same, note: `계정이 있지만 로그인이 막혀 있습니다. 로그인을 풀고 라이선스를 다시 줍니다.${old}` });
          return;
        }
        if (movedOn(inp, r, who, p.grade)) return;
        out.push(createItem({ ...base, date }, inp, ix));
        return;
      }
      const date = r.outDate || r.inDate;
      if (!same) {
        // 이미 지운 계정(관리센터 기록)이면 같은 학번·이름을 받은 다른 학생 때문에 다시 묻지 않는다
        if (deletedUpn(inp.runs, want, inp.test)) return;
        // 이 학번을 받은 전입생 줄이 따로 있으면 그 학생 계정이다
        // (지난 학년도 줄은 같은 학년도이거나 그보다 나중 줄만: 해마다 학번을 다시 쓰므로)
        const reused = Object.keys(latest).some((k2) => k2 !== k && latest[k2].id === id && IN_KINDS.indexOf(latest[k2].kind) >= 0 && (latest[k2].year || 0) >= (r.year || 0) && !(r.year === undefined && latest[k2].year));
        if (reused) return;
        const other = cands.find((u) => lower(u.userPrincipalName) === want && enabled(u));
        if (other)
          out.push({
            ...base,
            date,
            action: 'check',
            user: other,
            problem: `${want} 계정의 이름이 '${other.displayName}'(으)로 학적변동 기록(${name})과 다릅니다. 같은 학생인지 확인해 주세요. 외국 이름처럼 일부러 다르게 적은 학생이면 학생 통합 자료 '학생' 시트 비고에 '정식 이름: …'으로 다른 이름을 적어 두면 같은 학생으로 봅니다.`
          });
        else {
          const twin = inp.users.filter((u) => isStudentUpn(u.userPrincipalName) && enabled(u) && sameName(u, who));
          if (twin.length) out.push({ ...base, date, action: 'check', user: twin[0], problem: `학번 ${id} 계정을 찾지 못했습니다. 같은 이름 계정(${twin.map((u) => u.userPrincipalName).join(', ')})이 이 학생이면 학적변동 기록의 학번을 확인해 주세요.` });
        }
        return;
      }
      if (!okDay(date)) {
        if (enabled(same) || directSkus(same).length || r.kind !== '휴학')
          out.push({ ...base, date, action: 'check', user: same, problem: `날짜('${date || '빈칸'}')를 읽지 못했습니다. 학적변동 기록의 ${r.kind === '휴학' ? '휴학' : '전출·자퇴'} 날짜를 2026.03.02. 모양으로 고쳐 주세요.` });
        return;
      }
      if (date > today) {
        out.push({ ...base, date, action: 'wait', user: same, note: `${r.kind}일(${date})이 아직 오지 않았습니다. 그날부터 ${r.kind === '휴학' ? '로그인 막기' : '로그인 막기·라이선스 회수'}가 뜹니다.` });
        return;
      }
      if (r.kind === '휴학') {
        // 휴학 뒤 다시 풀었으면(복학) 다시 막자고 하지 않는다
        const al = allowedAt(inp.runs, same.id, inp.test);
        if (enabled(same) && !(al && al.slice(0, 10) >= date)) out.push({ ...base, date, action: 'hold', user: same, note: ["휴학했다 돌아와 다니는 학생이면 막지 말고 '이미 처리함'을 체크해 주세요.", more || ''].filter((x) => !!x).join(' ') });
        return;
      }
      if (enabled(same) || directSkus(same).length) {
        out.push({ ...base, date, action: 'block', user: same, note: [enabled(same) ? '' : '로그인은 막혀 있지만 라이선스가 남아 있습니다.', more || ''].filter((x) => !!x).join(' ') || undefined });
        return;
      }
      // 30일은 막은 날과 전출일 중 늦은 날부터(휴학으로 먼저 막아 둔 학생이 전출하면 전출일부터).
      // 막은 날은 관리센터 기록과 표시 파일에 남긴 날 중 늦은 것. 둘 다 없으면(기록이 잘렸거나 관리 센터에서 직접 막음)
      // 전출일로 앞당겨 세지 않고 삭제를 미룬다(이 화면이 막힌 것을 처음 본 날을 남기면 그날부터 셈)
      const b = blockedSince(inp, same.id);
      if (!b) {
        out.push({
          ...base,
          date,
          action: 'wait',
          user: same,
          blockUnknown: true,
          note: [`막은 날을 몰라 아직 지우지 않습니다. 관리자가 이 화면을 열면 막힌 것을 처음 본 날을 남기고, 그날부터 ${DELETE_WAIT_DAYS}일 뒤에 지울 수 있습니다.`, more].filter((x) => !!x).join(' ')
        });
        return;
      }
      const outAt = `${date}T00:00:00.000Z`;
      const since = b > outAt ? b : outAt;
      const from = Date.parse(since) + DELETE_WAIT_DAYS * DAY;
      const fromRun = !!blockedAt(inp.runs, same.id, inp.test);
      const manual = !fromRun && inp.blockedManual && inp.blockedManual[same.id] && inp.blockedSeen && inp.blockedSeen[same.id] === b ? inp.blockedManual[same.id] : undefined;
      const why = fromRun ? undefined : manual ? `막은 날은 ${manual.by} 선생님이 Microsoft 365 관리 센터에서 확인해 넣은 날입니다.` : '관리센터 기록이 없어 앱이 막힌 것을 처음 본 날부터 셉니다.';
      out.push({
        ...base,
        date,
        action: from <= inp.now ? 'delete' : 'wait',
        user: same,
        since,
        deleteFrom: isoDay(from + KST),
        blockFirstSeen: !fromRun && !manual ? true : undefined,
        blockManualBy: manual ? manual.by : undefined,
        note: [why, more].filter((x) => !!x).join(' ') || undefined
      });
    });
  // 가장 나중 줄을 정한 뒤에 뺀다(표시한 줄 때문에 앞 줄이 되살아나지 않게)
  // 지난 학년도 줄은 막기·삭제(와 그 기다림)만 넘긴다: 3월에 학번이 바뀌어 만들기·확인은 새 명단 맞춰 보기로
  const carried = out.filter((x) => !x.year || CARRY_ACTIONS.indexOf(x.action) >= 0);
  // 올해 새 학번으로 재입학·편입한 같은 이름 학생이 있으면, 지난 학년도 계정을 막거나 지우지 말고 먼저 확인(다시 쓸 계정일 수 있음)
  const backNow = Object.keys(latest)
    .map((k) => latest[k])
    .filter((r) => !r.year && IN_KINDS.indexOf(r.kind) >= 0);
  const checked = carried.map((x): IEaItem => {
    if (!x.year || x.action === 'wait') return x;
    const back = backNow.find((r) => nameOf(r.name) === nameOf(x.name) && r.id !== x.id);
    if (!back) return x;
    return {
      ...x,
      action: 'check',
      problem: `올해 ${back.id} ${back.name} 학생의 ${back.kind} 기록이 있습니다. 같은 학생이면 이 계정(${x.user ? x.user.userPrincipalName : x.id})을 지우지 말고 다시 쓰는 편이 낫습니다. 다른 학생이면 계정 바꾸기 탭에서 직접 막기·삭제해 주세요.`
    };
  });
  return bad.concat(checked).filter((x) => !isDone(inp.done, x));
}




/** 학번|이름 */
export const rosterKey = (id: string, name: unknown): string => `${id}|${nameOf(name)}`;
/** 학적변동 기록에 나온 학생(학번|이름, 명단 맞춰 보기에서 다시 제안하지 않음) */
export const enrollKeys = (rows: IEaRow[]): string[] =>
  Array.from(new Set(rows.filter((r) => !!parseId(String(r.id || '').trim()) && String(r.name || '').trim()).map((r) => rosterKey(String(r.id).trim(), String(r.name)))));
/** 가장 나중 줄이 전입·편입·재입학인 학번(명단 반영 전이라 명단에 없어도 막자고 하지 않음) */
export function enrollInIds(rows: IEaRow[]): string[] {
  const last: { [k: string]: IEaRow } = {};
  rows.forEach((r) => {
    const id = String(r.id || '').trim();
    if (!parseId(id) || !r.kind) return;
    const row = { ...r, kind: String(r.kind).trim(), id };
    const k = rosterKey(id, r.name);
    if (!last[k] || laterRow(row, last[k])) last[k] = row;
  });
  return Array.from(new Set(Object.keys(last).filter((k) => IN_KINDS.indexOf(last[k].kind) >= 0).map((k) => last[k].id)));
}

export interface IRosterCheck {
  /** 명단에는 있는데 계정이 없거나 막힌 학생 */
  missing: IEaItem[];
  /** 지금 앞자리 학생 계정인데 명단에 없거나 이름이 다른 계정(로그인 되는 것만) */
  extra: { user: ICUser; why: string; nameOnly?: boolean }[];
  /** 반 그룹에 없는 학생 */
  wrongGroup: { user: ICUser; group: ICGroup; grade: number; cls: number }[];
}

/**
 * 학생 명단 ↔ 학교 계정 맞춰 보기. members = 반 그룹 id → 사용자 id 목록(읽은 그룹만)
 * 학적변동 할 일에 이미 있는 학생(skip = 학번|이름)은 missing에 넣지 않고,
 * 방금 전입한 학번(fresh)은 명단 반영 전이라 extra에 넣지 않는다.
 */
export function rosterCheck(students: IStudent[], inp: IEaInput, members: { [groupId: string]: string[] }, skip: string[] = [], fresh: string[] = []): IRosterCheck {
  const ix = index(inp.users);
  const res: IRosterCheck = { missing: [], extra: [], wrongGroup: [] };
  const roster: { [id: string]: IStudent } = {};
  students.forEach((s) => (roster[studentId(s)] = s));
  Object.keys(roster)
    .sort()
    .forEach((id) => {
      const s = roster[id];
      const local = inp.prefix ? `${inp.prefix}_${id}` : id;
      const want = `${local}@${lower(inp.domain)}`;
      // 같은 학번 계정 가운데 표시 이름이 학생 시트 이름이나 비고의 정식 이름인 것
      const same = pickSame(ix.byId[id] || [], s, want);
      const base = { key: `r:${id}`, id, name: s.name.trim(), kind: '명단', date: '', grade: s.grade, cls: s.cls, source: 'roster' as const };
      // 학적변동 기록에 학생 시트 이름이나 정식 이름으로 나온 학생은 다시 제안하지 않는다
      const skipped = skip.indexOf(rosterKey(id, s.name)) >= 0 || (!!s.formalName && skip.indexOf(rosterKey(id, s.formalName)) >= 0);
      if (!same) {
        if (!skipped) res.missing.push(createItem(base, inp, ix));
        return;
      }
      if (!enabled(same)) {
        if (!skipped) res.missing.push({ ...base, action: 'unblock', user: same, note: '명단에 있는데 로그인이 막혀 있습니다.' });
        return;
      }
      const g = classGroup(inp.groups, s.grade, s.cls).group;
      if (g && members[g.id] && members[g.id].indexOf(same.id) < 0) res.wrongGroup.push({ user: same, group: g, grade: s.grade, cls: s.cls });
    });
  const pre = inp.prefix ? `${inp.prefix}_` : '';
  inp.users.forEach((u) => {
    if (!enabled(u) || !isStudentUpn(u.userPrincipalName)) return;
    const upn = lower(u.userPrincipalName);
    if (pre ? upn.indexOf(pre) !== 0 : /^\d{2}_/.test(upn)) return;
    const id = idOfUpn(upn);
    if (!id || !parseId(id)) return;
    const s = roster[id];
    if (fresh.indexOf(id) >= 0 && (!s || !sameName(u, s))) return;
    if (!s) res.extra.push({ user: u, why: '학생 명단에 없는 학번입니다(전출·자퇴·졸업 학생 계정일 수 있음).' });
    else if (!sameName(u, s)) res.extra.push({ user: u, nameOnly: true, why: `명단의 ${id}은(는) '${s.name}' 학생인데 계정 이름이 다릅니다(이름만 다르면 막지 말고 표시 이름을 고쳐 주세요).` });
  });
  return res;
}

/** 처음 화면 칸에 셀 할 일 수(기다림·확인 필요는 빼고, 실제로 누를 수 있는 것만) */
export const actionable = (items: IEaItem[]): IEaItem[] => items.filter((x) => x.action !== 'wait' && !(x.action === 'check' && !x.problem));

/** 학적변동 할 일을 알릴 사람(관리센터 담당자, 없으면 관리자) */
export function notifyTargets(managers: { email?: string }[], admins: { email?: string }[], myMail: string): string[] {
  const me = lower(myMail);
  const from = managers.filter((p) => p.email).length ? managers : admins;
  return Array.from(new Set(from.map((p) => lower(p.email)).filter((x) => /@/.test(x) && x !== me)));
}

/** 학적변동 기록 때 담당자에게 보낼 채팅(학생 이름은 1:1 채팅에만) */
export function enrollNotifyHtml(e: { kind: string; id: string; name: string }, link?: string): string {
  const esc = (s: string): string => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const p = parseId(e.id);
  const who = `${p ? `${p.grade}학년 ${p.cls}반 ` : ''}${esc(e.name)}(${esc(e.id)})`;
  const what = IN_KINDS.indexOf(e.kind) >= 0 ? '계정을 만들어 주세요' : e.kind === '휴학' ? '로그인을 막아 주세요' : '로그인을 막고 라이선스를 회수해 주세요';
  const go = link ? ` <a href="${esc(link)}">학적변동 계정 열기</a>` : '';
  return `🔄 <b>학적변동 ${esc(e.kind)}</b>: ${who} 학생이 기록되었습니다. M365 간편 관리센터 › 학적변동 계정에서 ${what}.${go}`;
}
