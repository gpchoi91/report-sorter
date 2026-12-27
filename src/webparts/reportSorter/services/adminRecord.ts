import { Graph, friendlyError, isStatus } from './graph';
import type { IAppSettings, IPerson } from './config';
import { IJsonTag, IStoreLocation, writeJsonIf } from './store';

/**
 * 권한 명단 지키기(2.4.x, N-1·R1C-1·R1F-1~5·R1F-9~11).
 * '편의 기능 설정.json'은 모든 선생님이 쓰는 폴더에 있어 누구나 관리자·담당자 명단에 자기를 넣을 수 있었다.
 * 그래서 힘을 주는 명단(관리자, 수업 변경·학적변동·M365·지도 당번·연수·부서 공간·주간 계획 담당자)을 모두
 * '00. 앱 설정/권한 명단.json' 한 파일에 두고, 앱은 설정 파일의 그 칸을 믿지 않는다(설정 파일에는 사본만 적는다).
 *
 * 이 파일의 판(버전)마다 '고친 분(lastModifiedBy, SharePoint가 적는 값)'을 보고 믿을 수 있는 명단을 차례로 쌓는다.
 *  - 기본 관리자(앱 구성의 feedbackEmail)가 쓴 판은 통째로 믿는다(새 출발점).
 *  - 그 앞까지 믿은 명단의 관리자가 쓴 판도 통째로 믿는다. 관리자가 아닌 분이 쓴 판 위에 관리자가 다시 저장하면
 *    그 판부터 다시 믿는다(R1F-3: '바로 앞 판'이 아니라 '앞까지 믿은 명단'과 견준다).
 *  - 관리자가 아니면 자기가 들어 있는 담당자 명단(스스로 인수인계)만 받아들이고 나머지 칸은 앞 명단 그대로 둔다.
 *    주간 계획 부서 담당자는 그 부서 공간 부서 관리자(부장)도 바꿀 수 있다. 관리자·M365·부서 공간 명단은 관리자만.
 *  - 고친 분은 메일과 사용자 id(메일함 없는 관리 전용 계정·메일과 다른 로그인 이름, R1F-11) 둘 다로 견준다.
 *    id 표(ids)는 관리자(또는 기본 관리자)가 쓴 판의 것만 믿는다(담당자가 남의 메일에 자기 id를 붙이지 못하게).
 * 파일이 없거나(지움·이름 바꿈), 믿을 판이 없거나, 읽지 못하면 설정 파일로 돌아가지 않는다:
 * 기본 관리자 + 이 기기(또는 API 서버)가 마지막으로 확인한 명단만 쓴다(config.ts).
 * 사이트 소유자인 관리자가 앱을 열면 이 파일만 권한을 따로(관리자·기본 관리자 = 편집, 나머지 = 읽기) 맞춘다(secureAdminRecord).
 *
 * 고친 분(lastModifiedBy)을 믿을 수 있는 범위(R2C-7):
 *  - SharePoint는 편집 권한이 있는 분이 ValidateUpdateListItem(bNewDocumentUpdate) 등으로 지금 판의 '고친 분(Editor)'과
 *    '고친 때'를 다른 분으로 바꿔 적는 것을 막지 않는다. 그래서 편집 권한 = 고친 분을 속일 수 있는 힘으로 본다.
 *  - 그래서 3회차부터 이 파일의 편집 권한은 관리자·기본 관리자(와 지정된 다음 기본 관리자)에게만 준다(담당자 = 읽기, R2F-7).
 *    담당자의 스스로 인수인계는 설정 파일에 '인수인계 요청'으로 남기고 관리자가 확인해 반영한다(config.ts).
 *  - 값싼 확인 하나 더: 앱이 쓴 판의 내용에는 쓴 분의 메일·사용자 id(by·byId)가 들어 있다. 판의 고친 분과 내용의 쓴 분이
 *    맞지 않으면(앱으로 자기 이름으로 쓴 뒤 고친 분만 기본 관리자로 바꾼 판) 그 판은 받아들이지 않는다.
 *    내용까지 손으로 꾸민 판은 막지 못한다.
 *  - 남는 한계: 잠그기(사이트 소유자인 관리자가 앱을 한 번 열기) 전에는 설정 폴더에 편집 권한이 있는 누구나 판의 고친 분을 속일 수 있다.
 *    잠그지 못하면 기본 관리자에게 안내가 뜬다. 관리자는 원래 모든 명단을 바꿀 수 있으므로 관리자가 속이는 것은 위험이 아니다.
 */
export const ROLE_RECORD_FILE = '권한 명단.json';

/** 권한 명단에 두는 칸(설정과 같은 모양의 일부) */
export type IRoles = Pick<IAppSettings, 'admins' | 'classChangeManagers'> & {
  enrollment?: { managers?: IPerson[] };
  m365?: { managers?: IPerson[] };
  ttMake?: { managers?: IPerson[] };
  classAssign?: { managers?: IPerson[] };
  duty?: { managers?: { [kind: string]: IPerson[] } };
  training?: { managers?: { [deptId: string]: IPerson[] } };
  deptSpaces?: { [id: string]: { managers?: IPerson[] } };
  weeklyPlan?: { depts?: { [id: string]: { writers?: IPerson[] } }; posters?: IPerson[] };
};

/**
 * 설정 파일에 남은 '권한을 넓히는 칸'의 믿을 수 있는 값(R2F-6). 관리자가 앱에서 저장한 값만 여기에 적힌다.
 * 설정 파일(누구나 고침)의 값이 이보다 넓으면 이 값을 쓴다(좁히는 것은 설정 파일 값 그대로).
 *  - features: 기능별 공개 범위(all > managers > admin)
 *  - depts: 부서 묶음(id, 없으면 'name:이름') → 부서 인원(메일 소문자, 메일 없으면 'name:이름')
 *  - homonyms: 같은 이름 연결표 줄('이름\u0001메일 소문자')
 *  - files: 학교 자료 파일 링크(반 편성·담임 명단이 든 학생 통합 자료, 선생님 통합 자료, 학적변동 엑셀). 담임 판정의 원본이라
 *    누가 자기 엑셀로 바꾸면 스스로 담임이 될 수 있다(R3F-1). 빈 글 = 링크 없음(기본 경로). 없으면(예전 보호값) 설정 파일 값 그대로
 *  - dutyFiles: 지도 당번표 링크(지도 종류 → 링크, R4F-9). 실행기가 앱 권한으로 그 파일에 당번 시트를 쓰므로 함께 보호한다.
 *    적힌 종류만 쓰고(빈 칸 = 기본 위치), 없으면(5회차 앞 보호값) 설정 파일 값 그대로
 */
export interface IRoleGuard {
  features?: { [key: string]: GuardMode };
  depts?: { [dept: string]: string[] };
  homonyms?: string[];
  files?: { [kind in GuardFileKind]?: string };
  dutyFiles?: { [kind: string]: string };
  /** 지도 당번 선생님(지도 종류 → 그룹·더한 분·뺀 분, R5F-3). 실행기가 이 값대로 당번표 '선생님' 시트를 쓴다. 없으면(6회차 앞 보호값) 설정 파일 값 그대로 */
  dutyPool?: { [kind: string]: IGuardPool };
  /**
   * 학생을 넣을 수 없는 팀 id(소문자, 차례대로, 12회차 g1 R12C-12). 막는 칸이라 설정 파일에서 빠진 팀은 이 값으로 다시 넣는다(더한 팀은 그대로).
   * 없으면(12회차 앞 보호값) 설정 파일 값 그대로. 학교 전체 팀은 이 값과 상관없이 코드가 늘 막는다
   */
  noStudentTeams?: string[];
  /** 부서 공간에서 그 부서 선생님께 연 담당자용 기능(부서 번호 → 기능 key). 없으면 연 것이 없음(설정 파일에 적혀 있어도 열지 않음) */
  deptOpens?: { [dept: string]: string[] };
}
/** 보호하는 지도 당번 선생님 한 지도(설정 duty.pool과 같은 모양: 그룹 메일·더한 분·뺀 분 메일, 모두 소문자 메일) */
export interface IGuardPool {
  groups: { mail: string; name?: string }[];
  include: IPerson[];
  exclude: string[];
}
/** 지난 기본 관리자(R5F-2): 넘기기를 마친 때(until)까지 그분이 저장한 판도 판 사슬의 출발점으로 본다(연수 확인 판정) */
export interface IPastOrigin {
  email: string;
  until: string;
}
/** 보호하는 학교 자료 링크 종류(R3F-1) */
export type GuardFileKind = 'roster' | 'schedule' | 'enroll';
export const GUARD_FILE_KINDS: GuardFileKind[] = ['roster', 'schedule', 'enroll'];
export type GuardMode = 'all' | 'managers' | 'admin';

export interface IRoleRecord {
  v: 2;
  roles: IRoles;
  /** 메일(소문자) → 사용자 id(소문자). 판을 고친 분의 메일이 비었거나 다를 때 id로 견준다 */
  ids?: { [mail: string]: string };
  at?: string;
  /** 쓴 분 메일(앱이 적음) */
  by?: string;
  /** 쓴 분의 다른 메일(로그인 이름이 메일과 다를 때, R3C-13). 판의 고친 분이 by나 이것과 같으면 같은 분 */
  byAlt?: string;
  /** 쓴 분 사용자 id(앱이 적음, R2C-7 확인용) */
  byId?: string;
  /** 권한을 넓히는 설정 칸의 믿을 수 있는 값(R2F-6). 없으면(예전 명단) 설정 파일 값을 그대로 쓴다 */
  guard?: IRoleGuard;
  /** 다음 기본 관리자(R2F-12). 기본 관리자가 쓴 판에서만 바뀐다 */
  successor?: IPerson;
  /** 다음 기본 관리자를 정한 기본 관리자 메일(넘기기를 마칠 때 pastOrigins에 넣음, R5F-2). 기본 관리자 판에서만 바뀐다 */
  successorBy?: string;
  /** 지난 기본 관리자와 넘기기를 마친 때(R5F-2). 기본 관리자 판에서만 바뀐다 */
  pastOrigins?: IPastOrigin[];
}

/** 파일의 한 판(최근 것부터): 고친 분 메일·id(소문자, 모르면 빈 값) */
export interface IRoleVersion {
  id: string;
  by: string;
  byId?: string;
  at?: string;
}

/** 믿음의 출발점(기본 관리자) */
export interface IRoleOrigin {
  mails: string[];
  ids?: string[];
}

const lower = (s?: unknown): string => String(s || '').trim().toLowerCase();
const isObj = (v: unknown): v is Record<string, unknown> => !!v && typeof v === 'object' && !Array.isArray(v);
const BAD_KEYS = ['__proto__', 'constructor', 'prototype'];
const safeKey = (k: string): boolean => /^[^.]{1,80}$/.test(k) && BAD_KEYS.indexOf(k) < 0;

// ---------------------------------------------------------------- 칸 경로

/** 명단 칸 경로. '*'는 아무 열쇠(지도 종류·부서 번호) */
const ROLE_SPECS: string[][] = [
  ['admins'],
  ['classChangeManagers'],
  ['enrollment', 'managers'],
  ['m365', 'managers'],
  ['ttMake', 'managers'],
  ['classAssign', 'managers'],
  ['duty', 'managers', '*'],
  ['training', 'managers', '*'],
  ['deptSpaces', '*', 'managers'],
  ['weeklyPlan', 'depts', '*', 'writers'],
  ['weeklyPlan', 'posters']
];
/** 설정 파일에서 지울 칸(지도·연수는 명단 묶음째) */
const STRIP_SPECS: string[][] = [
  ['admins'],
  ['classChangeManagers'],
  ['enrollment', 'managers'],
  ['m365', 'managers'],
  ['ttMake', 'managers'],
  ['classAssign', 'managers'],
  ['duty', 'managers'],
  ['training', 'managers'],
  ['deptSpaces', '*', 'managers'],
  ['weeklyPlan', 'depts', '*', 'writers'],
  ['weeklyPlan', 'posters']
];

export function getAt(o: unknown, path: string[]): unknown {
  let cur: unknown = o;
  for (const k of path) {
    if (!isObj(cur) || !Object.prototype.hasOwnProperty.call(cur, k)) return undefined;
    cur = cur[k];
  }
  return cur;
}

/** 경로의 값을 바꾼(undefined면 지운) 새 객체. 원본은 건드리지 않는다 */
export function setAt<T>(o: T, path: string[], v: unknown): T {
  const [k, ...rest] = path;
  if (!safeKey(k)) return o;
  const base: Record<string, unknown> = isObj(o) ? { ...(o as Record<string, unknown>) } : {};
  if (!rest.length) {
    if (v === undefined) delete base[k];
    else base[k] = v;
    return base as T;
  }
  if (v === undefined && !isObj(base[k])) return base as T;
  base[k] = setAt(base[k], rest, v);
  return base as T;
}

function expand(o: unknown, spec: string[], at: string[] = []): string[][] {
  if (!spec.length) return [at];
  const [k, ...rest] = spec;
  if (k !== '*') return expand(getAt(o, [k]), rest, at.concat(k));
  if (!isObj(o)) return [];
  return Object.keys(o)
    .filter(safeKey)
    .reduce((acc, x) => acc.concat(expand(o[x], rest, at.concat(x))), [] as string[][]);
}

/** 이 객체(설정 또는 권한 명단)에 있는 명단 칸 경로들 */
export function rolePaths(o: unknown): string[][] {
  const out: string[][] = [];
  ROLE_SPECS.forEach((spec) =>
    expand(o, spec).forEach((p) => {
      if (getAt(o, p) !== undefined) out.push(p);
    })
  );
  return out;
}

/** 이 경로가 권한 명단 칸인가 */
export function isRolePath(path: string[]): boolean {
  return ROLE_SPECS.some((spec) => spec.length === path.length && spec.every((k, i) => k === '*' || k === path[i]));
}

/** 사람 목록을 깨끗하게(이름이 글자인 항목만, 이름·메일만 남김). 배열이 아니면 undefined */
export function cleanPeople(v: unknown): IPerson[] | undefined {
  if (!Array.isArray(v)) return undefined;
  return v
    .filter((p): p is IPerson => isObj(p) && typeof (p as { name?: unknown }).name === 'string')
    .map((p) => (typeof p.email === 'string' && p.email.trim() ? { name: p.name, email: p.email } : { name: p.name }));
}

/** 설정(또는 권한 명단)에서 명단 칸만 골라낸다. 배열이 아닌 칸(손으로 고치다 깨진 값)은 없는 것으로 본다(N-6) */
export function pickRoles(s: unknown): IRoles {
  let out: IRoles = {};
  rolePaths(s).forEach((p) => {
    const l = cleanPeople(getAt(s, p));
    if (l) out = setAt(out, p, l);
  });
  return out;
}

/** 설정에서 명단 칸을 모두 뺀다(설정 파일에 적힌 명단은 믿지 않음) */
export function stripRoles<T extends object>(s: T): T {
  let out = s;
  STRIP_SPECS.forEach((spec) =>
    expand(s, spec).forEach((p) => {
      if (getAt(out, p) !== undefined) out = setAt(out, p, undefined);
    })
  );
  return out;
}

/** 설정의 명단 칸을 모두 권한 명단 것으로 바꾼다(설정에 있던 명단 칸은 버림).
 * 부서 공간·주간 계획 부서는 설정에 그 부서가 있을 때만 넣는다(지운 부서가 이름 없이 되살아나지 않게) */
export function applyRoles<T extends object>(s: T, roles: IRoles): T {
  let out = stripRoles(s);
  rolePaths(roles).forEach((p) => {
    const l = cleanPeople(getAt(roles, p));
    if (!l) return;
    const inDept = p[0] === 'deptSpaces' || (p[0] === 'weeklyPlan' && p[1] === 'depts');
    if (inDept && !isObj(getAt(out, p.slice(0, -1)))) return;
    out = setAt(out, p, l);
  });
  return out;
}

const personKey = (p: IPerson): string => lower(p.email) || `name:${p.name.trim()}`;
const peopleKey = (l: unknown): string =>
  JSON.stringify(
    (cleanPeople(l) || [])
      .map(personKey)
      .filter((x, i, a) => a.indexOf(x) === i)
      .sort()
  );

export interface IRoleChange {
  path: string[];
  a: IPerson[];
  b: IPerson[];
}

/** 두 명단에서 사람이 다른 칸(순서·표시 이름 차이는 같게 봄. 수업 변경 담당자는 '정한 적 없음'과 빈 목록이 다름) */
export function roleDiff(a: IRoles, b: IRoles): IRoleChange[] {
  const keys: { [k: string]: string[] } = {};
  rolePaths(a)
    .concat(rolePaths(b))
    .forEach((p) => (keys[p.join('\u0001')] = p));
  return Object.keys(keys)
    .map((k) => keys[k])
    .filter((p) => {
      const x = getAt(a, p);
      const y = getAt(b, p);
      if (peopleKey(x) !== peopleKey(y)) return true;
      return p[0] === 'classChangeManagers' && (x === undefined) !== (y === undefined);
    })
    .map((p) => ({ path: p, a: cleanPeople(getAt(a, p)) || [], b: cleanPeople(getAt(b, p)) || [] }));
}

/** 명단의 모든 메일(소문자) */
export function roleMails(r: IRoles): string[] {
  const out: string[] = [];
  rolePaths(r).forEach((p) =>
    (cleanPeople(getAt(r, p)) || []).forEach((x) => {
      const m = lower(x.email);
      if (m && out.indexOf(m) < 0) out.push(m);
    })
  );
  return out;
}

// ---------------------------------------------------------------- 판마다 믿기

export function parseRoleRecord(raw: unknown): IRoleRecord | undefined {
  if (!isObj(raw)) return undefined;
  // 1회차(배포 전) 모양 { admins } 도 읽는다
  const src = isObj(raw.roles) ? raw.roles : Array.isArray(raw.admins) ? { admins: raw.admins } : undefined;
  if (!src) return undefined;
  const ids: { [mail: string]: string } = {};
  if (isObj(raw.ids))
    Object.keys(raw.ids).forEach((k) => {
      const v = (raw.ids as Record<string, unknown>)[k];
      if (typeof v === 'string' && /^[0-9a-f-]{8,64}$/i.test(v.trim()) && lower(k) && safeKey(lower(k))) ids[lower(k)] = lower(v);
    });
  const guard = parseGuard(raw.guard);
  const succ = cleanPeople([raw.successor]);
  return {
    v: 2,
    roles: pickRoles(src),
    ids,
    ...(typeof raw.at === 'string' ? { at: raw.at } : {}),
    ...(typeof raw.by === 'string' ? { by: raw.by } : {}),
    ...(typeof raw.byAlt === 'string' && raw.byAlt.trim() ? { byAlt: lower(raw.byAlt) } : {}),
    ...(typeof raw.byId === 'string' && /^[0-9a-f-]{8,64}$/i.test(raw.byId.trim()) ? { byId: lower(raw.byId) } : {}),
    ...(guard ? { guard } : {}),
    ...(succ && succ.length && lower(succ[0].email) ? { successor: { name: succ[0].name, email: lower(succ[0].email) } } : {}),
    ...(typeof raw.successorBy === 'string' && lower(raw.successorBy) ? { successorBy: lower(raw.successorBy) } : {}),
    ...(parsePast(raw.pastOrigins) ? { pastOrigins: parsePast(raw.pastOrigins) } : {})
  };
}

/** 지난 기본 관리자 목록(메일·끝난 때가 있는 줄만, 20개까지) */
function parsePast(v: unknown): IPastOrigin[] | undefined {
  if (!Array.isArray(v)) return undefined;
  const out = v
    .filter((x): x is Record<string, unknown> => isObj(x) && typeof x.email === 'string' && !!lower(x.email) && typeof x.until === 'string' && !isNaN(Date.parse(x.until)))
    .map((x) => ({ email: lower(x.email), until: String(x.until) }))
    .slice(-20);
  return out.length ? out : undefined;
}

/**
 * 넘기기 기록 칸(R5F-2). 기본 관리자가 저장할 때만 부른다(그 밖의 판은 acceptVersion이 앞 값을 지킴).
 *  - 다음 기본 관리자를 정하면 정한 분(me) 메일을 successorBy로 적는다(그 전에 정해 둔 지정은 넘기기 전 저장 때 지금 기본 관리자로 채움).
 *  - 다음 기본 관리자가 이미 지금 기본 관리자이면(앱 구성을 바꿔 배포함: 넘기기 끝) successorBy를 지난 기본 관리자로 적는다(끝난 때 = now).
 *  - 넘기기를 마친 뒤 '명단 다시 저장' 없이 지정을 지워도(넘기기 기록 지우기) 앞 기본 관리자를 먼저 적고 지운다(R6F-1).
 *  - successorBy가 없는 넘기기(이 칸이 생기기 전 앱 버전에서 정함): setBy = 판 사슬에서 다음 기본 관리자가 처음 보인 판을
 *    고친 분(R6C-3). 지금 기본 관리자 자신이면 앞 기본 관리자를 알 수 없어 적지 않는다(화면이 알림: handoverUnknown).
 *  - setBy가 없고 판 내용으로만 짐작한 분(guess)이 있으면, 기본 관리자가 화면에서 그분을 확인했을 때(confirmed가 guess와 같음)만
 *    setBy로 쓴다(R8C-2: 판 내용은 꾸밀 수 있어 저절로 쓰지 않음)
 */
export function handoverFields(
  cur: Pick<IRoleRecord, 'successor' | 'successorBy' | 'pastOrigins'>,
  successor: IPerson | undefined,
  o: { def: boolean; me: string; named: boolean; originMails: string[]; now?: string; setBy?: string; guess?: string; confirmed?: string }
): Pick<IRoleRecord, 'successorBy' | 'pastOrigins'> {
  const past = (cur.pastOrigins || []).slice();
  const origins = o.originMails.map(lower);
  const isDone = (p: IPerson | undefined): boolean => !!p && origins.indexOf(lower(p.email)) >= 0;
  // 앞 기본 관리자 후보: 적힌 successorBy, 없으면 다음 기본 관리자를 정한 판을 고친 분(지금 기본 관리자가 아닐 때만)
  const byOf = (p: IPerson | undefined): string | undefined => {
    if (cur.successorBy) return cur.successorBy;
    const g = lower(o.guess);
    const s = lower(o.setBy) || (o.def && g && lower(o.confirmed) === g ? g : '');
    return isDone(p) && s && origins.indexOf(s) < 0 ? s : undefined;
  };
  const record = (by: string | undefined): void => {
    if (o.def && by && origins.indexOf(by) < 0 && !past.some((p) => p.email === by)) past.push({ email: by, until: o.now || new Date().toISOString() });
  };
  // 넘기기를 마친 지정을 지움: 지우기 전에 앞 기본 관리자를 지난 기본 관리자로 남긴다(R6F-1)
  if (!successor && isDone(cur.successor)) record(byOf(cur.successor));
  let by = successor ? byOf(successor) : undefined;
  if (o.def && o.named && successor) by = lower(o.me) || undefined;
  const done = isDone(successor);
  // 이 칸이 생기기 전에 정한 다음 기본 관리자: 넘기기 전(지금 기본 관리자가 넘기는 분)에 저장하면 지금 기본 관리자로 채운다
  if (successor && !by && !done) by = origins[0] || undefined;
  if (done) record(by);
  return { ...(by ? { successorBy: by } : {}), ...(past.length ? { pastOrigins: past.slice(-20) } : {}) };
}

/**
 * 넘기기를 마쳤는데 앞 기본 관리자를 알 수 없는가(R6C-3): 이 기록 칸이 생기기 전 앱 버전에서 다음 기본 관리자를 정했고,
 * 정한 판을 고친 분도 판 사슬에서 찾지 못함. '명단 다시 저장'을 눌러도 넘기기 기록이 남지 않는다
 */
export function handoverUnknown(rec: Pick<IRoleRecord, 'successor' | 'successorBy' | 'pastOrigins'> | undefined, originMails: string[], setBy?: string): boolean {
  if (!rec || !rec.successor) return false;
  const origins = originMails.map(lower);
  if (origins.indexOf(lower(rec.successor.email)) < 0 || rec.successorBy) return false;
  const s = lower(setBy);
  return !s || origins.indexOf(s) >= 0;
}

/**
 * 앞 기본 관리자를 파일 버전 사슬로 알 수 없지만 지난 버전 내용으로 짐작한 분이 있을 때 기본 관리자에게 보일 글(R8C-2).
 * who = '이름(메일)' 또는 메일. 화면 글에는 '판' 대신 '지난 버전'(R9U-6)
 */
export const handoverGuessText = (who: string): string =>
  `앞 기본 관리자로 보이는 분: ${who}. 권한 명단 파일의 지난 버전으로 짐작한 것이고, 그 버전을 누가 고쳤는지 앱이 확인할 수 없어 저절로 적지 않았습니다. 이분이 다음 기본 관리자를 정한 앞 기본 관리자가 맞으면 '앞 기본 관리자로 적기'를 눌러 주세요(명단을 다시 저장하며 넘기기 기록이 남고, 넘기기 전에 남긴 연수증 '확인'도 그대로 인정됩니다). 모르거나 다른 분이면 누르지 마세요.`;

/** 화면에 보일 넘기기 기록(R5U-5·R6C-3). 앞 기본 관리자를 모를 때 판 내용으로만 짐작한 분이 있으면 guess(R8C-2) */
export function handoverState(
  rec: Pick<IRoleRecord, 'successor' | 'successorBy' | 'pastOrigins'>,
  originMails: string[],
  read?: { succSetBy?: string; succGuess?: string }
): Pick<IRoleRecord, 'successorBy' | 'pastOrigins'> & { unknown?: boolean; guess?: string } {
  const unknown = handoverUnknown(rec, originMails, read && read.succSetBy);
  const guess = unknown && read ? read.succGuess : undefined;
  return { successorBy: rec.successorBy, pastOrigins: rec.pastOrigins, ...(unknown ? { unknown: true } : {}), ...(guess ? { guess } : {}) };
}

/** 넘기기를 마친 뒤 새 기본 관리자가 명단을 다시 저장했는가(앞 기본 관리자가 지난 기본 관리자 목록에 들어감, R5U-5) */
export const handoverRecorded = (rec: Pick<IRoleRecord, 'successorBy' | 'pastOrigins'> | undefined): boolean =>
  !!rec && !!rec.successorBy && (rec.pastOrigins || []).some((p) => p.email === rec.successorBy);

const GUARD_MODES: GuardMode[] = ['all', 'managers', 'admin'];
/** 공개 범위의 넓이(작을수록 넓음) */
export const modeRank = (m: GuardMode): number => GUARD_MODES.indexOf(m);

function parseGuard(g: unknown): IRoleGuard | undefined {
  if (!isObj(g)) return undefined;
  const out: IRoleGuard = {};
  if (isObj(g.features)) {
    const f: { [key: string]: GuardMode } = {};
    Object.keys(g.features).forEach((k) => {
      const v = (g.features as Record<string, unknown>)[k];
      if (safeKey(k) && typeof v === 'string' && GUARD_MODES.indexOf(v as GuardMode) >= 0) f[k] = v as GuardMode;
    });
    out.features = f;
  }
  if (isObj(g.depts)) {
    const d: { [dept: string]: string[] } = {};
    Object.keys(g.depts).forEach((k) => {
      const v = (g.depts as Record<string, unknown>)[k];
      if (safeKey(k) && Array.isArray(v)) d[k] = v.filter((x): x is string => typeof x === 'string' && !!x.trim()).slice(0, 500);
    });
    out.depts = d;
  }
  if (Array.isArray(g.homonyms)) out.homonyms = g.homonyms.filter((x): x is string => typeof x === 'string' && !!x.trim()).slice(0, 500);
  if (isObj(g.files)) {
    const f: { [kind in GuardFileKind]?: string } = {};
    GUARD_FILE_KINDS.forEach((k) => {
      const v = (g.files as Record<string, unknown>)[k];
      f[k] = typeof v === 'string' ? v.trim().slice(0, 2000) : '';
    });
    out.files = f;
  }
  if (isObj(g.dutyFiles)) {
    const d: { [kind: string]: string } = {};
    Object.keys(g.dutyFiles).forEach((k) => {
      const v = (g.dutyFiles as Record<string, unknown>)[k];
      if (safeKey(k) && typeof v === 'string' && v.trim()) d[k] = v.trim().slice(0, 2000);
    });
    out.dutyFiles = d;
  }
  if (isObj(g.dutyPool)) {
    const d: { [kind: string]: IGuardPool } = {};
    Object.keys(g.dutyPool).forEach((k) => {
      const v = (g.dutyPool as Record<string, unknown>)[k];
      if (safeKey(k) && isObj(v)) d[k] = cleanPool(v);
    });
    out.dutyPool = d;
  }
  if (Array.isArray(g.noStudentTeams))
    out.noStudentTeams = g.noStudentTeams
      .filter((x): x is string => typeof x === 'string' && /^[0-9a-f-]{36}$/i.test(x.trim()))
      .map((x) => x.trim().toLowerCase())
      .filter((x, i, a) => a.indexOf(x) === i)
      .sort()
      .slice(0, 500);
  if (isObj(g.deptOpens)) {
    const d: { [dept: string]: string[] } = {};
    Object.keys(g.deptOpens).forEach((k) => {
      const v = (g.deptOpens as Record<string, unknown>)[k];
      const l = Array.isArray(v) ? v.filter((x): x is string => typeof x === 'string' && safeKey(x)).slice(0, 50) : [];
      if (safeKey(k) && l.length) d[k] = l;
    });
    if (Object.keys(d).length) out.deptOpens = d;
  }
  return out;
}

/** 지도 당번 선생님 한 지도를 견줄 수 있는 모양으로(메일 소문자, 차례대로, 깨진 줄 버림). 설정 값·권한 명단 값 모두 이것으로 다듬는다 */
export function cleanPool(v: unknown): IGuardPool {
  const o = isObj(v) ? v : {};
  const groups = (Array.isArray(o.groups) ? o.groups : [])
    .filter((x): x is Record<string, unknown> => isObj(x) && typeof x.mail === 'string' && !!lower(x.mail))
    .map((x) => ({ mail: lower(x.mail), ...(typeof x.name === 'string' && x.name.trim() ? { name: x.name.trim().slice(0, 200) } : {}) }))
    .slice(0, 50)
    .sort((a, b) => (a.mail < b.mail ? -1 : a.mail > b.mail ? 1 : 0));
  const pk = (p: IPerson): string => `${lower(p.email)}\u0001${p.name}`;
  const include = (cleanPeople(o.include) || [])
    .map((p) => (lower(p.email) ? { name: p.name.trim(), email: lower(p.email) } : { name: p.name.trim() }))
    .slice(0, 500)
    .sort((a, b) => (pk(a) < pk(b) ? -1 : pk(a) > pk(b) ? 1 : 0));
  const exclude = (Array.isArray(o.exclude) ? o.exclude : [])
    .map((x) => (typeof x === 'string' ? lower(x) : ''))
    .filter((x, i, a) => !!x && a.indexOf(x) === i)
    .slice(0, 500)
    .sort();
  return { groups, include, exclude };
}

const same = (a: unknown, b: unknown): boolean => JSON.stringify(a === undefined ? null : a) === JSON.stringify(b === undefined ? null : b);

/**
 * 내용의 쓴 분(by·byId)과 판의 고친 분이 어긋나는가(R2C-7). 견줄 수 있는 짝(둘 다 적힌 메일, 둘 다 적힌 id)이 하나라도 있고
 * 그 짝이 모두 다르면 어긋남. 견줄 짝이 없으면(옛 판·사람이 직접 만든 파일) 어긋나지 않은 것으로 본다.
 */
export function authorMismatch(r: Pick<IRoleRecord, 'by' | 'byId' | 'byAlt'>, v: IRoleVersion): boolean {
  const pairs: boolean[] = [];
  const by = lower(r.by);
  // 메일과 로그인 이름(UPN)이 다른 계정: 앱은 둘 다 적는다. 판의 고친 분이 어느 쪽이든 같은 분(R3C-13)
  if (by && v.by) pairs.push(by === v.by || (!!r.byAlt && lower(r.byAlt) === v.by));
  if (r.byId && v.byId) pairs.push(lower(r.byId) === v.byId);
  return pairs.length > 0 && pairs.every((x) => !x);
}

/** 이 판을 고친 분이 명단에 있는 분인가(메일, 또는 믿는 id 표의 사용자 id) */
function inList(list: unknown, ids: { [mail: string]: string } | undefined, v: IRoleVersion): boolean {
  return (cleanPeople(list) || []).some((p) => {
    const m = lower(p.email);
    if (!m) return false;
    if (v.by && m === v.by) return true;
    const id = ids && Object.prototype.hasOwnProperty.call(ids, m) ? ids[m] : '';
    return !!id && !!v.byId && id === v.byId;
  });
}

function isOrigin(o: IRoleOrigin, v: IRoleVersion): boolean {
  return (!!v.by && o.mails.indexOf(v.by) >= 0) || (!!v.byId && (o.ids || []).indexOf(v.byId) >= 0);
}

/** 관리자가 아닌 분이 이 칸을 바꿀 수 있는가(prev = 앞까지 믿은 명단) */
export function canEditList(prev: IRoleRecord, path: string[], v: IRoleVersion): boolean {
  const top = path[0];
  if (top === 'admins' || top === 'm365' || top === 'ttMake' || top === 'classAssign' || top === 'deptSpaces') return false;
  if (inList(getAt(prev.roles, path), prev.ids, v)) return true;
  // 주간 계획 부서 담당자: 그 부서 부장(부서 공간 부서 관리자)도 정한다
  if (top === 'weeklyPlan' && path[1] === 'depts') return inList(getAt(prev.roles, ['deptSpaces', path[2], 'managers']), prev.ids, v);
  return false;
}

/** 앞까지 믿은 명단(prev)에 판 하나(next)를 얹는다. all = 그 판을 모두 받아들였는지 */
export function acceptVersion(prev: IRoleRecord, next: IRoleRecord, v: IRoleVersion): { rec: IRoleRecord; all: boolean } {
  // 내용의 쓴 분과 판의 고친 분이 다르면(고친 분만 바꿔 적은 판) 아무것도 받아들이지 않는다(R2C-7)
  if (authorMismatch(next, v)) return { rec: prev, all: false };
  if (inList(prev.roles.admins, prev.ids, v)) {
    // 다음 기본 관리자는 기본 관리자 판에서만 바뀐다(R2F-12)
    // 넘기기 기록(successorBy·pastOrigins, R5F-2)도 같다: 관리자가 지난 기본 관리자를 꾸며 넣어 연수 판정의 출발점이 되지 못하게
    const rec: IRoleRecord = { ...next };
    delete rec.successor;
    delete rec.successorBy;
    delete rec.pastOrigins;
    if (prev.successor) rec.successor = prev.successor;
    if (prev.successorBy) rec.successorBy = prev.successorBy;
    if (prev.pastOrigins) rec.pastOrigins = prev.pastOrigins;
    // (예전 앱 버전이 이 칸 없이 저장해도 고친 흔적으로 보지 않는다: 앞 값을 그대로 지킬 뿐)
    return { rec, all: same(next.successor, prev.successor) };
  }
  let roles = prev.roles;
  let all = true;
  roleDiff(prev.roles, next.roles).forEach((d) => {
    if (!canEditList(prev, d.path, v)) {
      all = false;
      return;
    }
    const val = getAt(next.roles, d.path);
    roles = setAt(roles, d.path, val === undefined ? undefined : cleanPeople(val));
  });
  // id 표·넓히는 칸의 값·다음 기본 관리자는 관리자 판에서만 바뀐다
  if (JSON.stringify(next.ids || {}) !== JSON.stringify(prev.ids || {})) all = false;
  if (!same(next.guard, prev.guard) || !same(next.successor, prev.successor)) all = false;
  return { rec: { ...prev, roles }, all };
}

/** 판 사슬 처리 결과 */
export interface IRoleTrust {
  rec: IRoleRecord;
  /** 지금 판(맨 위)을 모두 받아들였는지 */
  latestOk: boolean;
  /** 지금 판의 내용을 읽었는지(읽은 사이 바뀌었는지 다시 볼 때) */
  readLatest: boolean;
  /** 이번에 거쳐 간 판마다 믿은 명단(오래된 것부터, 명단이 바뀐 판만). 연수 확인처럼 '그때 담당자였나'를 볼 때 */
  history: IRoleSnapshot[];
  /** history가 시작된 판(사슬의 출발점인 기본 관리자 판). 이보다 앞 시각은 '모름'(R3C-6) */
  since?: IVerMark;
  /** 지금 믿는 다음 기본 관리자가 사슬에 처음 보인 판(지정한 판, 늦게 잡히면 그 뒤 판). 인수 확인은 이 판 뒤의 판만 센다(R3F-2) */
  succFrom?: IVerMark;
}

/** 판 표시(id와 고친 때: 같은 id가 다시 쓰이는 일을 가리려고 때도 견준다) */
export interface IVerMark {
  id: string;
  at?: string;
}
const markOf = (v: IRoleVersion): IVerMark => ({ id: v.id, ...(v.at ? { at: v.at } : {}) });
const sameMark = (m: IVerMark | undefined, v: IRoleVersion): boolean => !!m && m.id === v.id && (m.at || '') === (v.at || '');

/** 어느 판 때 믿은 명단 */
export interface IRoleSnapshot {
  at: string;
  roles: IRoles;
}

/**
 * 믿을 수 있는 명단을 판 사슬로 정한다.
 * versions: 최근 판부터. load(i): i번째 판 내용(깨졌으면 undefined, 읽기 오류는 던짐).
 * from: 이미 처리한 판(index)과 그때의 명단(이어서 처리). 없으면 가장 최근의 기본 관리자 판부터.
 * 믿을 판이 하나도 없으면 undefined.
 */
export async function trustRoles(
  versions: IRoleVersion[],
  load: (i: number) => Promise<IRoleRecord | undefined>,
  origin: IRoleOrigin,
  from?: { index: number; rec: IRoleRecord; latestOk: boolean; since?: IVerMark; succFrom?: IVerMark }
): Promise<IRoleTrust | undefined> {
  const memo: { [i: number]: Promise<IRoleRecord | undefined> } = {};
  let readLatest = false;
  const get = (i: number): Promise<IRoleRecord | undefined> => {
    if (i === 0) readLatest = true;
    return (memo[i] = memo[i] || load(i));
  };
  let cur: IRoleRecord | undefined;
  let latestOk = false;
  const history: IRoleSnapshot[] = [];
  let since: IVerMark | undefined;
  let succFrom: IVerMark | undefined;
  let start = versions.length - 1;
  if (from && from.index >= 0 && from.index < versions.length) {
    cur = from.rec;
    latestOk = from.latestOk;
    since = from.since;
    succFrom = from.succFrom;
    start = from.index - 1;
  } else {
    // 가장 최근의 기본 관리자 판보다 오래된 판은 볼 필요가 없다(그 판이 새 출발점)
    for (let i = 0; i < versions.length; i++) {
      if (!isOrigin(origin, versions[i])) continue;
      const r = await get(i);
      if (r && !authorMismatch(r, versions[i])) {
        start = i;
        break;
      }
    }
  }
  for (let i = start; i >= 0; i--) {
    const v = versions[i];
    let ok = false;
    const before = cur;
    if (isOrigin(origin, v)) {
      const r = await get(i);
      if (r && !authorMismatch(r, v)) {
        cur = r;
        ok = true;
      }
    } else if (cur && related(cur, v)) {
      // 명단과 관계없는 분이 쓴 판은 내용을 읽지 않고 건너뛴다(고쳐도 소용없음)
      const r = await get(i);
      if (r) {
        const a = acceptVersion(cur, r, v);
        cur = a.rec;
        ok = a.all;
      }
    }
    if (i === 0) latestOk = ok;
    if (cur && (!before || !same(before.roles, cur.roles))) history.push({ at: v.at || '', roles: cur.roles });
    if (cur && !before && !since) since = markOf(v);
    // 다음 기본 관리자는 기본 관리자 판에서만 바뀐다: 바뀐(처음 보인) 판을 적어 둔다
    if (cur && (before ? !same(before.successor, cur.successor) : !!cur.successor)) succFrom = cur.successor ? markOf(v) : undefined;
  }
  return cur
    ? { rec: cur, latestOk, readLatest, history, ...(since ? { since } : {}), ...(cur.successor && succFrom ? { succFrom } : {}) }
    : undefined;
}

/**
 * 판 사슬이 믿은 명단 기록(history, 오래된 것부터)으로 '그때(at) 이 메일이 이 칸에 있었나'(config.wasInRoleAt의 판정, R3C-6).
 * since(사슬 시작 판의 때) 앞·기록 앞·이상한 시각은 모름(undefined). 관리자 칸에는 기본 관리자(originMails)도 늘 든다.
 */
export function roleAtTime(hist: IRoleSnapshot[], since: string | undefined, originMails: string[], path: string[], mail: string, at: string): boolean | undefined {
  const m = String(mail || '').trim().toLowerCase();
  const t = Date.parse(at);
  if (!m || isNaN(t)) return undefined;
  const s0 = since ? Date.parse(since) : NaN;
  if (isFinite(s0) && t < s0) return undefined;
  let hit: IRoleSnapshot | undefined;
  for (const h of hist) {
    const ht = Date.parse(h.at);
    if (!isNaN(ht) && ht <= t) hit = h;
  }
  if (!hit) return undefined;
  if (path.length === 1 && path[0] === 'admins' && originMails.indexOf(m) >= 0) return true;
  return (cleanPeople(getAt(hit.roles, path)) || []).some((p) => String(p.email || '').trim().toLowerCase() === m);
}

function related(rec: IRoleRecord, v: IRoleVersion): boolean {
  return rolePaths(rec.roles).some((p) => inList(getAt(rec.roles, p), rec.ids, v));
}

/** 깨진 설정 파일 글에서 "admins": [ … ] 안의 이름·이메일만 건진다(못 찾으면 빈 목록) */
export function salvageAdmins(raw: string): IPerson[] {
  const at = raw.indexOf('"admins"');
  if (at < 0) return [];
  const open = raw.indexOf('[', at);
  if (open < 0) return [];
  const close = raw.indexOf(']', open);
  const body = raw.slice(open, close < 0 ? undefined : close);
  const out: IPerson[] = [];
  (body.match(/\{[^{}]*\}?/g) || []).forEach((o) => {
    const email = (o.match(/"email"\s*:\s*"([^"]+)"/) || [])[1];
    const name = (o.match(/"name"\s*:\s*"([^"]+)"/) || [])[1];
    if (email && email.indexOf('@') > 0) out.push({ name: name || email, email });
  });
  return out;
}

/** 명단 칸 이름(안내 문구용) */
export function roleLabel(path: string[]): string {
  const [a, b] = path;
  if (a === 'admins') return '관리자';
  if (a === 'classChangeManagers') return '수업 변경 담당자';
  if (a === 'enrollment') return '학적변동 담당자';
  if (a === 'm365') return 'M365 담당자';
  if (a === 'ttMake') return '시간표 짜기 담당자';
  if (a === 'classAssign') return '반 배정 담당자';
  if (a === 'duty') return '지도 당번 담당자';
  if (a === 'training') return '연수 담당자';
  if (a === 'deptSpaces') return '부서 공간 부서 관리자';
  if (a === 'weeklyPlan' && b === 'posters') return '주간 계획 올리는 분';
  if (a === 'weeklyPlan') return '주간 계획 부서 담당자';
  return path.join('.');
}

// ---------------------------------------------------------------- 마지막으로 확인한 명단(기기·서버 기억)

/** 작은 글 저장소(웹 = localStorage, API·시험 = 메모리) */
export interface IRoleStore {
  get(k: string): string | undefined;
  set(k: string, v: string): void;
}
function memoryStore(): IRoleStore {
  const m: { [k: string]: string } = {};
  return {
    get: (k) => (Object.prototype.hasOwnProperty.call(m, k) ? m[k] : undefined),
    set: (k, v) => {
      m[k] = v;
    }
  };
}
function defaultStore(): IRoleStore {
  try {
    const ls = typeof window !== 'undefined' ? window.localStorage : undefined;
    if (ls) {
      ls.getItem('rs-probe');
      return {
        get: (k) => {
          try {
            return ls.getItem(k) || undefined;
          } catch {
            return undefined;
          }
        },
        set: (k, v) => {
          try {
            ls.setItem(k, v);
          } catch {
            /* 가득 참 등: 기억하지 않음 */
          }
        }
      };
    }
  } catch {
    /* 막힌 브라우저 */
  }
  return memoryStore();
}
let store: IRoleStore = defaultStore();
/** 시험·API: 기억 장소 바꾸기(없으면 새 메모리) */
export function setRoleStore(s?: IRoleStore): void {
  store = s || memoryStore();
}

const locKey = (loc: IStoreLocation): string => `${loc.driveId}|${loc.folderId || loc.path || ''}`;

/**
 * 이 설정 폴더에서 마지막으로 확인한 믿을 수 있는 명단(R2C-16: 그때의 파일 id와 함께 기억).
 * itemId를 주면(지금 파일이 있음) 다른 파일에서 확인한 기억은 버린다. 화면(권한 판정 대신 버티기)에만 쓰고,
 * 기억한 명단을 그대로 저장하는 일은 기본 관리자가 화면에서 보고 고를 때뿐이다.
 */
export function lastGoodRoles(loc: IStoreLocation, itemId?: string): IRoleRecord | undefined {
  try {
    const raw = store.get(`rs-roles-good|${locKey(loc)}`);
    if (!raw) return undefined;
    const o = JSON.parse(raw) as { rec?: unknown; itemId?: unknown };
    // 2회차 모양(명단만 적힘)도 읽는다
    const wrapped = isObj(o) && isObj(o.rec);
    if (wrapped && itemId && typeof o.itemId === 'string' && o.itemId && o.itemId !== itemId) return undefined;
    return parseRoleRecord(wrapped ? o.rec : o);
  } catch {
    return undefined;
  }
}
function keepGood(loc: IStoreLocation, rec: IRoleRecord, itemId: string): void {
  store.set(`rs-roles-good|${locKey(loc)}`, JSON.stringify({ rec, itemId }));
}

interface IChainMemo {
  upTo: { id: string; at?: string };
  rec: IRoleRecord;
  latestOk: boolean;
  history: IRoleSnapshot[];
  since?: IVerMark;
  succFrom?: IVerMark;
}
const markIn = (m: unknown): IVerMark | undefined =>
  isObj(m) && typeof m.id === 'string' && m.id ? { id: m.id, ...(typeof m.at === 'string' && m.at ? { at: m.at } : {}) } : undefined;
/** 판 사슬 기억 열쇠(3회차 기억에는 출발점·후임 지정 판이 없어 4회차에서 바꿈: 한 번 처음부터 다시 따라감) */
const CHAIN_KEY = 'rs-roles-chain2';
/** 기억해 둘 지난 명단 수(연수 확인의 '그때 담당자'용) */
const HISTORY_MAX = 40;
function chainMemo(loc: IStoreLocation, itemId: string, origin: string): IChainMemo | undefined {
  try {
    const raw = store.get(`${CHAIN_KEY}|${locKey(loc)}|${itemId}|${origin}`);
    const m = raw ? (JSON.parse(raw) as IChainMemo) : undefined;
    const rec = m && parseRoleRecord(m.rec);
    const history = m && Array.isArray(m.history) ? m.history.filter((h) => isObj(h) && typeof h.at === 'string').map((h) => ({ at: h.at, roles: pickRoles(h.roles) })) : [];
    if (!m || !rec || !m.upTo || typeof m.upTo.id !== 'string' || !m.upTo.id) return undefined;
    const since = markIn(m.since);
    const succFrom = markIn(m.succFrom);
    return { upTo: m.upTo, rec, latestOk: !!m.latestOk, history, ...(since ? { since } : {}), ...(succFrom ? { succFrom } : {}) };
  } catch {
    return undefined;
  }
}

/**
 * 안내 막대를 닫았는가(R1U-12·R2U-4). key = 안내 종류(오류 원문처럼 매번 바뀌는 글은 넣지 않음), days = 닫아 두는 날 수.
 * 권한이 멈춘 상태의 안내는 하루만 닫힌다(config.roleNoteInfo).
 */
export function noteDismissed(key: string, now: number = Date.now(), days: number = 7): boolean {
  const at = Number(store.get(`rs-role-note|${key}`) || 0);
  return !!at && now - at < days * 24 * 3600 * 1000;
}
export function dismissNote(key: string, now: number = Date.now()): void {
  store.set(`rs-role-note|${key}`, String(now));
}

// ---------------------------------------------------------------- 파일 읽기·쓰기

export type RoleRead =
  /** 믿을 수 있는 명단을 찾음 */
  | {
      kind: 'record';
      rec: IRoleRecord;
      latestOk: boolean;
      tag: IJsonTag;
      latestBy: string;
      /** 라이브러리 판 기록이 꺼져 지금 판 하나만 봄(R2F-14) */
      versioningOff?: boolean;
      /** 거쳐 간 판마다 믿은 명단(오래된 것부터) */
      history?: IRoleSnapshot[];
      /** 다음 기본 관리자가 지정된 판 뒤에 이 파일을 저장했는지(인수 확인, R2F-12·R3F-2) */
      successorSaved?: boolean;
      /** 거쳐 간 판 기록이 시작된 때(사슬 출발점 판의 고친 때). 이보다 앞은 '그때 담당자'를 모름 */
      since?: string;
      /**
       * 기본 관리자가 저장한 판이 오래되었거나 많이 밀렸거나 판 기록에서 이미 사라짐(R3F-6).
       * 라이브러리 판 수 제한·자동 정리로 그 판이 지워지면 이 기기의 기억이 없는 곳(새 기기·API 서버·실행기)에서 모든 권한이 멈춘다:
       * 기본 관리자에게 '명단 다시 저장'을 알린다
       */
      originStale?: boolean;
      /** 지금 판의 고친 분과 내용의 쓴 분이 달라 지금 판을 받아들이지 않음(R3C-13: 메일·로그인 이름이 다른 계정일 수 있음) */
      latestMismatch?: boolean;
      /** 다음 기본 관리자가 판 사슬에 처음 보인 판을 고친 분 메일(R6C-3: 정한 분을 적지 않은 예전 앱 버전의 넘기기) */
      succSetBy?: string;
      /**
       * 판 사슬로는 못 찾았지만 지난 판 내용으로 보아 다음 기본 관리자를 정한 것으로 보이는 분(R8C-2). 판 내용은 꾸밀 수 있어
       * 저절로 쓰지 않고, 지금 기본 관리자에게 보여 확인받은 뒤에만 앞 기본 관리자로 적는다
       */
      succGuess?: string;
    }
  /** 파일이 없음(아직 옮기기 전이거나 지워짐·이름 바뀜) */
  | { kind: 'absent' }
  /** 파일은 있지만 믿을 판이 없음. latest = 지금 판의 내용(믿지 않음: 기본 관리자가 보고 고를 때만) */
  | { kind: 'untrusted'; tag: IJsonTag; latestBy: string; latest?: IRoleRecord; versioningOff?: boolean }
  /** 읽지 못함(권한·망 오류·판 목록 실패): 잠깐일 수 있다 */
  | { kind: 'error'; why: string };

function filePath(loc: IStoreLocation): string {
  const f = encodeURIComponent(ROLE_RECORD_FILE);
  return loc.folderId ? `/drives/${loc.driveId}/items/${loc.folderId}:/${f}:` : `/drives/${loc.driveId}/root:/${encodeURI(loc.path || '')}/${f}:`;
}

function decode(buf: unknown): unknown {
  if (buf instanceof ArrayBuffer) {
    const text = new TextDecoder('utf-8').decode(buf).trim();
    if (!text) return undefined;
    try {
      return JSON.parse(text);
    } catch {
      return undefined;
    }
  }
  return buf;
}

interface IBy {
  user?: { email?: string; id?: string };
}
interface IVersionRow {
  id: string;
  lastModifiedBy?: IBy;
  lastModifiedDateTime?: string;
}
interface IMeta {
  id: string;
  eTag?: string;
  lastModifiedBy?: IBy;
  lastModifiedDateTime?: string;
}
const rowOf = (r: IVersionRow): IRoleVersion => ({
  id: r.id,
  by: lower(r.lastModifiedBy && r.lastModifiedBy.user && r.lastModifiedBy.user.email),
  byId: lower(r.lastModifiedBy && r.lastModifiedBy.user && r.lastModifiedBy.user.id),
  at: r.lastModifiedDateTime
});

/** 판 목록 쪽 수 한도(판 관리 제한과 상관없이 남은 판을 끝까지, R1C-10) */
const MAX_PAGES = 50;

/** 메일 → 사용자 id(못 찾으면 빈 값). 같은 실행 안에서는 기억한다 */
const idMemo: { [mail: string]: Promise<string> } = {};
export function userIdOf(graph: Pick<Graph, 'call'>, mail: string): Promise<string> {
  const m = lower(mail);
  if (!m) return Promise.resolve('');
  if (!Object.prototype.hasOwnProperty.call(idMemo, m))
    idMemo[m] = graph.call<{ id?: string }>('GET', `/users/${encodeURIComponent(m)}?$select=id`).then(
      (u) => lower(u && u.id),
      () => {
        delete idMemo[m];
        return '';
      }
    );
  return idMemo[m];
}

async function readMeta(graph: Graph, loc: IStoreLocation): Promise<IMeta | undefined> {
  const meta = await graph.call<IMeta>('GET', `${filePath(loc)}?$select=id,eTag,lastModifiedBy,lastModifiedDateTime`);
  return meta && meta.id ? meta : undefined;
}

/**
 * 권한 명단 파일을 읽어 믿을 수 있는 명단을 정한다(판 사슬). 오류는 던지지 않고 'error'로 돌려준다(R1F-2·R1F-9).
 * 믿을 수 있는 명단을 찾으면 이 기기(서버)에 기억한다(마지막으로 확인한 명단).
 */
export async function readRoleRecord(graph: Graph, loc: IStoreLocation, origin: IRoleOrigin, again: boolean = false): Promise<RoleRead> {
  let meta: IMeta | undefined;
  try {
    meta = await readMeta(graph, loc);
  } catch (e) {
    if (isStatus(e, 404)) return { kind: 'absent' };
    return { kind: 'error', why: isStatus(e, 403) ? '권한 명단 파일을 읽을 권한이 없습니다.' : friendlyError(e) };
  }
  if (!meta) return { kind: 'absent' };
  const itemId = meta.id;
  const tag: IJsonTag = { itemId, eTag: meta.eTag || '' };
  let rows: IVersionRow[] = [];
  try {
    let next: string | undefined = `/drives/${loc.driveId}/items/${itemId}/versions?$select=id,lastModifiedBy,lastModifiedDateTime`;
    for (let n = 0; next && n < MAX_PAGES; n++) {
      const page: { value?: IVersionRow[]; '@odata.nextLink'?: string } = await graph.call('GET', next);
      rows = rows.concat((page && page.value) || []);
      next = page && page['@odata.nextLink'];
    }
  } catch (e) {
    // 판 목록을 못 읽었는데 지금 판 하나만 보면 다른 관리자가 모두 빠진 명단이 굳을 수 있다(R1F-2): 읽기 실패로 본다
    return { kind: 'error', why: `권한 명단의 버전 기록을 읽지 못했습니다. ${friendlyError(e)}` };
  }
  // 판 기록이 정말 없으면(라이브러리 판 관리 꺼짐) 지금 판 하나만 본다.
  // Graph는 판 기록이 꺼져도 지금 판 하나를 돌려줄 수 있다: 판이 하나뿐이면 라이브러리 설정도 본다(R3F-12)
  const versioningOff = !rows.length || (rows.length === 1 && (await versioningDisabled(graph, loc, itemId)));
  if (!rows.length) rows = [{ id: '', lastModifiedBy: meta.lastModifiedBy, lastModifiedDateTime: meta.lastModifiedDateTime }];
  const versions = rows.map(rowOf);
  const latestBy = versions[0].by || versions[0].byId || '';
  // 판을 고친 분의 메일이 다르거나 빈 판이 있으면 기본 관리자 id도 구해 견준다
  const oMails = origin.mails.map(lower).filter((x) => !!x);
  let oIds = (origin.ids || []).map(lower).filter((x) => !!x);
  if (!oIds.length && versions.some((v) => !!v.byId && oMails.indexOf(v.by) < 0)) oIds = (await Promise.all(oMails.map((m) => userIdOf(graph, m)))).filter((x) => !!x);
  const o: IRoleOrigin = { mails: oMails, ids: oIds };
  const load = async (i: number): Promise<IRoleRecord | undefined> => {
    try {
      const buf =
        i === 0
          ? await graph.call<unknown>('GET', `/drives/${loc.driveId}/items/${itemId}/content`, undefined, undefined, undefined, true)
          : await graph.call<unknown>(
              'GET',
              `/drives/${loc.driveId}/items/${itemId}/versions/${encodeURIComponent(versions[i].id)}/content`,
              undefined,
              undefined,
              undefined,
              true
            );
      return parseRoleRecord(decode(buf));
    } catch (e) {
      // 정리된 지난 판(404)은 깨진 판처럼 건너뛴다. 그 밖의 오류는 읽기 실패
      if (isStatus(e, 404)) return undefined;
      throw e;
    }
  };
  const originKey = o.mails.join(',');
  const memo = chainMemo(loc, itemId, originKey);
  const at = memo ? versions.findIndex((v) => v.id === memo.upTo.id && (v.at || '') === (memo.upTo.at || '')) : -1;
  let t: IRoleTrust | undefined;
  try {
    t = await trustRoles(
      versions,
      load,
      o,
      memo && at >= 0 ? { index: at, rec: memo.rec, latestOk: memo.latestOk, since: memo.since, succFrom: memo.succFrom } : undefined
    );
    if (t && memo && at >= 0) t = { ...t, history: memo.history.concat(t.history) };
    // 판 목록과 지금 내용을 따로 읽어, 그 사이 누가 저장했으면 지금 내용이 다른 분의 판으로 보일 수 있다: 한 번 더 읽는다
    if (t && t.readLatest) {
      const after = await readMeta(graph, loc);
      if (!after || (after.eTag || '') !== (meta.eTag || '')) {
        if (!again) return readRoleRecord(graph, loc, origin, true);
        return { kind: 'error', why: '권한 명단이 읽는 사이 바뀌었습니다. 잠시 뒤 다시 열어 주세요.' };
      }
    }
  } catch (e) {
    return { kind: 'error', why: `권한 명단을 읽지 못했습니다. ${friendlyError(e)}` };
  }
  if (!t) {
    // 믿을 판은 없지만 지금 내용은 보여 줄 수 있게(기본 관리자가 바뀐 날 등, R2F-12). 못 읽으면 없이
    const latest = await load(0).catch(() => undefined);
    return { kind: 'untrusted', tag, latestBy, ...(latest ? { latest } : {}), ...(versioningOff ? { versioningOff } : {}) };
  }
  // 기억이 너무 커지지 않게 최근 것만 둔다. 잘라 내면 그 앞은 '모름'이 되게 출발점도 남은 첫 판으로 옮긴다
  const cut = t.history.length > HISTORY_MAX;
  const history = t.history.slice(-HISTORY_MAX);
  const since: IVerMark | undefined = cut ? { id: '', at: history[0].at } : t.since;
  keepGood(loc, t.rec, itemId);
  if (versions[0].id)
    store.set(
      `${CHAIN_KEY}|${locKey(loc)}|${itemId}|${originKey}`,
      JSON.stringify({ upTo: { id: versions[0].id, at: versions[0].at }, rec: t.rec, latestOk: t.latestOk, history, since, succFrom: t.succFrom })
    );
  const rec = t.rec;
  const succ = rec.successor;
  const successorSaved = !!succ && savedAfter(versions, t.succFrom, (v) => inList([succ], rec.ids, v));
  const setter = succ && o.mails.indexOf(lower(succ.email)) >= 0 && !rec.successorBy ? await successorSetterMemo(versions, load, t, o) : undefined;
  const succSetBy = setter && setter.by;
  const succGuess = setter && !setter.by ? setter.guess : undefined;
  const latestMismatch = !t.latestOk && !!(await load(0).then((r) => !!r && authorMismatch(r, versions[0])).catch(() => false));
  return {
    kind: 'record',
    rec,
    latestOk: t.latestOk,
    tag,
    latestBy,
    history,
    ...(since && since.at ? { since: since.at } : {}),
    ...(versioningOff ? { versioningOff } : {}),
    ...(succ ? { successorSaved } : {}),
    ...(!versioningOff && originStale(versions, o) ? { originStale: true } : {}),
    ...(latestMismatch ? { latestMismatch } : {}),
    ...(succSetBy ? { succSetBy } : {}),
    ...(succGuess ? { succGuess } : {})
  };
}

/** 앞 기본 관리자를 찾으려고 거슬러 읽을 지난 판 수(R6C-3) */
const SETTER_SCAN_MAX = 30;

/**
 * 넘기기를 마쳤는데 정한 분(successorBy)이 적혀 있지 않을 때(예전 앱 버전에서 다음 기본 관리자를 정함, R6C-3) 정한 분 메일을 찾는다.
 *  ① by: 판 사슬에서 다음 기본 관리자가 처음 보인 판의 고친 분(지금 기본 관리자가 아니면). 사슬이 믿은 판이라 저절로 쓴다
 *  ② guess: 아니면 최근 판부터 거슬러, 다음 기본 관리자가 이어서 적혀 있는 판들 가운데 가장 오래된 판(지정한 판)의 고친 분.
 *     그분이 판 사슬이 믿은 관리자 명단에 있었던 분일 때만. 판 내용(successor 칸)은 사슬이 받아들인 값이 아니라 꾸밀 수 있어(R8C-2)
 *     저절로 쓰지 않고 후보로만 돌려준다(지금 기본 관리자가 확인한 뒤에만 앞 기본 관리자로 적음). 거슬러 본 판 안에서
 *     다음 기본 관리자가 '없음 → 있음'으로 바뀐 판이 둘 이상이면(지정이 끊겼다 다시 생김: 누가 정했는지 가릴 수 없음) 후보도 없음.
 * 못 찾으면 undefined(화면이 '앞 기본 관리자를 알 수 없음'을 알림)
 */
export async function successorSetter(
  versions: IRoleVersion[],
  load: (i: number) => Promise<IRoleRecord | undefined>,
  t: Pick<IRoleTrust, 'rec' | 'history' | 'succFrom'>,
  o: IRoleOrigin
): Promise<{ by?: string; guess?: string } | undefined> {
  const succ = t.rec.successor;
  if (!succ) return undefined;
  const mail = lower(succ.email);
  const notOrigin = (m: string): boolean => !!m && o.mails.indexOf(m) < 0;
  const from = t.succFrom;
  const first = from ? versions.filter((v) => sameMark(from, v))[0] : undefined;
  if (first && notOrigin(first.by)) return { by: first.by };
  const admins: string[] = [];
  t.history.concat([{ at: '', roles: t.rec.roles }]).forEach((h) =>
    (cleanPeople(h.roles.admins) || []).forEach((p) => {
      const m = lower(p.email);
      if (m && admins.indexOf(m) < 0) admins.push(m);
    })
  );
  // 판마다 다음 기본 관리자가 이분으로 적혀 있는가(최근 판부터).
  // 적힌 구간이 끝난 뒤 다시 적힌 판을 만나면(구간 둘: 누가 정했는지 가릴 수 없음) 더 읽지 않고 멈춘다(R9C-5)
  const has: boolean[] = [];
  const n = Math.min(versions.length, SETTER_SCAN_MAX);
  for (let i = 0; i < n; i++) {
    const r = await load(i);
    const h = !!r && !authorMismatch(r, versions[i]) && !!r.successor && lower(r.successor.email) === mail;
    if (h && i > 0 && !has[i - 1] && has.indexOf(true) >= 0) return undefined;
    has.push(h);
  }
  let oldest = -1;
  for (let i = 0; i < n; i++) {
    if (!has[i]) {
      if (oldest >= 0) break;
      continue;
    }
    oldest = i;
  }
  // 거슬러 볼 수 있는 끝까지 이어졌으면 지정한 판이 더 앞일 수 있어 모른다
  if (oldest < 0 || oldest + 1 >= n) return undefined;
  // 다음 기본 관리자가 적힌 구간이 둘 이상이면(지정이 끊겼다 다시 생김) 누가 정했는지 가릴 수 없다(R8C-2)
  let runs = 0;
  for (let i = 0; i < n; i++) if (has[i] && (i + 1 >= n || !has[i + 1])) runs++;
  if (runs !== 1) return undefined;
  const by = versions[oldest].by;
  return notOrigin(by) && admins.indexOf(by) >= 0 ? { guess: by } : undefined;
}

/** 지난 판을 거슬러 본 결과를 기억하는 칸(한 칸만: 같은 판 목록이면 다시 읽지 않음, R9C-5) */
const SETTER_MEMO_KEY = 'rs-succ-setter';

/** 판 목록·사람이 같으면 같은 결과(지난 판 내용은 바뀌지 않음) → 글 하나로 줄인 열쇠 */
function setterMemoKey(versions: IRoleVersion[], t: Pick<IRoleTrust, 'rec' | 'succFrom'>, o: IRoleOrigin): string {
  const succ = t.rec.successor;
  const raw = [
    lower(succ ? succ.email : ''),
    o.mails.join(','),
    t.succFrom ? `${t.succFrom.id}@${t.succFrom.at || ''}` : '',
    ...versions.slice(0, SETTER_SCAN_MAX).map((v) => `${v.id}@${v.at || ''}@${v.by}`)
  ].join('|');
  let h = 5381;
  for (let i = 0; i < raw.length; i++) h = ((h * 33) ^ raw.charCodeAt(i)) >>> 0;
  return `${raw.length}:${h.toString(36)}`;
}

/**
 * successorSetter + 기억(R9C-5): '넘기기 끝남 + 정한 분 모름'인 동안 앱을 열 때마다 지난 판 30개를 다시 받지 않게,
 * 같은 판 목록이면 지난 결과를 쓴다. 새 판이 생기면 열쇠가 바뀌어 다시 본다. 읽기 오류는 기억하지 않는다
 */
export async function successorSetterMemo(
  versions: IRoleVersion[],
  load: (i: number) => Promise<IRoleRecord | undefined>,
  t: Pick<IRoleTrust, 'rec' | 'history' | 'succFrom'>,
  o: IRoleOrigin
): Promise<{ by?: string; guess?: string } | undefined> {
  const key = setterMemoKey(versions, t, o);
  try {
    const m = JSON.parse(store.get(SETTER_MEMO_KEY) || 'null') as { k?: string; r?: { by?: string; guess?: string } | null } | null;
    if (m && m.k === key) return m.r || undefined;
  } catch {
    /* 깨진 기억: 다시 본다 */
  }
  try {
    const r = await successorSetter(versions, load, t, o);
    store.set(SETTER_MEMO_KEY, JSON.stringify({ k: key, r: r || null }));
    return r;
  } catch {
    return undefined;
  }
}

/** 표시한 판(mark)보다 뒤에(최근에) 이 조건의 판이 있는가. 그 판이 목록에서 사라졌으면 고친 때로 견준다. 표시가 없으면 false */
export function savedAfter(versions: IRoleVersion[], mark: IVerMark | undefined, ok: (v: IRoleVersion) => boolean): boolean {
  if (!mark) return false;
  const cut = versions.findIndex((v) => sameMark(mark, v));
  const t = mark.at ? Date.parse(mark.at) : NaN;
  return versions.some((v, i) => (cut >= 0 ? i < cut : isFinite(t) && Date.parse(v.at || '') > t) && ok(v));
}

/** 기본 관리자 판을 다시 저장하라고 알릴 기준(R3F-6): 그 판 뒤로 쌓인 판 수, 그 판이 저장된 지 지난 날 */
export const ORIGIN_STALE_VERSIONS = 50;
export const ORIGIN_STALE_DAYS = 120;

/**
 * 기본 관리자가 저장한 가장 최근 판이 판 기록에서 사라졌거나(판 수 제한·자동 정리), 그 뒤로 판이 많이 쌓였거나, 오래되었는가.
 * 사라지면 판 사슬의 출발점이 없어 처음 여는 기기·API·실행기에서 모든 권한이 멈춘다.
 */
export function originStale(versions: IRoleVersion[], o: IRoleOrigin, now: number = Date.now()): boolean {
  const i = versions.findIndex((v) => isOrigin(o, v));
  if (i < 0) return true;
  if (i >= ORIGIN_STALE_VERSIONS) return true;
  const t = Date.parse(versions[i].at || '');
  return isFinite(t) && now - t > ORIGIN_STALE_DAYS * 24 * 3600 * 1000;
}

/** 판이 하나뿐일 때: 라이브러리 판 기록이 꺼져 있는지 SharePoint 설정으로 확인(R3F-12). 읽지 못하면 false(켜진 것으로 봄) */
async function versioningDisabled(graph: Graph, loc: IStoreLocation, itemId: string): Promise<boolean> {
  try {
    const sp = (graph as Partial<Pick<Graph, 'sp'>>).sp;
    if (typeof sp !== 'function') return false;
    const it = await graph.call<{ sharepointIds?: { listId?: string; siteUrl?: string } }>('GET', `/drives/${loc.driveId}/items/${itemId}?$select=sharepointIds`);
    const ids = it && it.sharepointIds;
    if (!ids || !ids.listId || !ids.siteUrl) return false;
    const lib = await sp.call(graph, ids.siteUrl, 'GET', `web/lists(guid'${ids.listId}')?$select=EnableVersioning`, undefined, undefined, true);
    return !!lib && (lib as { EnableVersioning?: boolean }).EnableVersioning === false;
  } catch {
    return false;
  }
}

/**
 * 다른 파일(설정 파일)의 판 기록에서 기본 관리자가 마지막으로 저장한 판의 내용(R2F-8: 옮기기 화면에서 확인된 이름 고르기).
 * 판 기록을 못 읽거나 기본 관리자 판이 없으면 undefined. 오류는 던지지 않는다.
 */
export async function originVersionOf(
  graph: Graph,
  loc: IStoreLocation,
  name: string,
  origin: IRoleOrigin
): Promise<{ body: unknown; at?: string } | undefined> {
  try {
    const f = encodeURIComponent(name);
    const path = loc.folderId ? `/drives/${loc.driveId}/items/${loc.folderId}:/${f}:` : `/drives/${loc.driveId}/root:/${encodeURI(loc.path || '')}/${f}:`;
    const meta = await graph.call<IMeta>('GET', `${path}?$select=id`);
    if (!meta || !meta.id) return undefined;
    let next: string | undefined = `/drives/${loc.driveId}/items/${meta.id}/versions?$select=id,lastModifiedBy,lastModifiedDateTime`;
    const oMails = origin.mails.map(lower).filter((x) => !!x);
    // 배열 하나에 채운다(await 사이에 다시 대입하지 않음)
    const oIds = (origin.ids || []).map(lower).filter((x) => !!x);
    for (let n = 0; next && n < 10; n++) {
      const page: { value?: IVersionRow[]; '@odata.nextLink'?: string } = await graph.call('GET', next);
      const rows = ((page && page.value) || []).map((r, i) => ({ r: rowOf(r), first: n === 0 && i === 0 }));
      if (!oIds.length && rows.some((x) => !!x.r.byId && oMails.indexOf(x.r.by) < 0)) {
        const found = await Promise.all(oMails.map((m) => userIdOf(graph, m)));
        found.filter((x) => !!x).forEach((x) => oIds.push(x));
      }
      const hit = rows.filter((x) => isOrigin({ mails: oMails, ids: oIds }, x.r))[0];
      if (hit) {
        const buf = hit.first
          ? await graph.call<unknown>('GET', `/drives/${loc.driveId}/items/${meta.id}/content`, undefined, undefined, undefined, true)
          : await graph.call<unknown>('GET', `/drives/${loc.driveId}/items/${meta.id}/versions/${encodeURIComponent(hit.r.id)}/content`, undefined, undefined, undefined, true);
        return { body: decode(buf), at: hit.r.at };
      }
      next = page && page['@odata.nextLink'];
    }
    return undefined;
  } catch {
    return undefined;
  }
}

/** 권한 명단 파일 쓰기(읽을 때의 판일 때만, 처음이면 없을 때만: R1F-25). 판이 다르면 StoreConflictError */
export async function writeRoleRecord(graph: Graph, loc: IStoreLocation, rec: IRoleRecord, tag: IJsonTag | undefined): Promise<IJsonTag> {
  return writeJsonIf(graph, loc, ROLE_RECORD_FILE, rec, tag);
}

/** 권한 명단 파일의 Graph 경로(권한 맞추기용) */
export function roleRecordPath(loc: IStoreLocation): string {
  return filePath(loc);
}
