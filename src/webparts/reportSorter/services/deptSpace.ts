import type { IAppSettings, IDeptSetting, IPerson } from './config';

/**
 * 부서 공간(2.1.0): 부서마다 처음 화면 타일 하나. 그 부서 선생님(과 관리자)에게만 보인다.
 *  - 학교 ⚙️ 관리 › 부서 공간: 부서 켜기·끄기, 부서 인원(교과·부서 묶음의 부서 명단과 같은 것), 부서 관리자
 *  - 부서 안: 📢 부서 공지, 📋 업무 분장, 바로가기(기존 기능), ⚙️ 부서 관리(부서 관리자·관리자)
 *  - 부서 안 내용은 부서마다 따로 파일: 앱 설정 폴더 '부서 공간/{부서 id}.json'
 */

export interface IDeptSpaceSetting {
  on?: boolean;
  /** 타일 아이콘(이모지 한 글자) */
  icon?: string;
  /** 부서 관리자(부서 안 ⚙️ 부서 관리를 쓰는 분). 학교 관리자가 정한다 */
  managers?: IPerson[];
}

export const DEPT_FOLDER = '부서 공간';
export const DEPT_ICON = '🏢';
export const DEPT_ICONS = ['🏢', '📘', '🧭', '💻', '🎓', '🧑‍🏫', '🏃', '🎨', '🔬', '🌱', '🗂️', '🛡️'];

export const lower = (s?: string): string => String(s || '').trim().toLowerCase();

export const validId = (id: string): boolean => /^[a-z0-9]{2,20}$/.test(id);

/** 새 부서 id(파일 이름에 쓰므로 영문·숫자만) */
export function newDeptId(taken: string[]): string {
  for (;;) {
    const id = `d${Math.random().toString(36).slice(2, 8)}`;
    if (taken.indexOf(id) < 0) return id;
  }
}

/** 부서 묶음에 id가 없는 부서에 id를 붙인다(이름이 같아도 id는 따로) */
export function withDeptIds(list: IDeptSetting[]): IDeptSetting[] {
  const taken = list.map((d) => d.id).filter((x): x is string => !!x && validId(x));
  const seen: string[] = [];
  return list.map((d) => {
    let id = d.id && validId(d.id) && seen.indexOf(d.id) < 0 ? d.id : '';
    if (!id) {
      id = newDeptId(taken.concat(seen));
    }
    seen.push(id);
    return { ...d, id };
  });
}

export function spaceOf(s: IAppSettings, id: string): IDeptSpaceSetting {
  const all = s.deptSpaces;
  const v = all && typeof all === 'object' && Object.prototype.hasOwnProperty.call(all, id) ? all[id] : undefined;
  return v && typeof v === 'object' ? v : {};
}

export function deptSpaceManagers(s: IAppSettings, id: string): IPerson[] {
  const l = spaceOf(s, id).managers;
  return Array.isArray(l) ? l.filter((p) => !!p && typeof p === 'object' && typeof p.name === 'string') : [];
}

export interface IDeptSpace {
  id: string;
  name: string;
  icon: string;
  on: boolean;
  people: IPerson[];
  managers: IPerson[];
}

/** 부서 공간 목록(부서 묶음 순서). 부서 묶음을 저장한 적이 없으면 비어 있다(관리 › 부서 공간에서 처음 저장할 때 만든다) */
export function deptSpaces(s: IAppSettings): IDeptSpace[] {
  const groups = Array.isArray(s.deptGroups) ? s.deptGroups : [];
  return groups
    .filter((g) => !!g && typeof g.name === 'string' && g.name.trim() && !!g.id && validId(g.id))
    .map((g) => {
      const sp = spaceOf(s, g.id as string);
      return {
        id: g.id as string,
        name: g.name.trim(),
        icon: typeof sp.icon === 'string' && sp.icon.trim() ? sp.icon.trim() : DEPT_ICON,
        on: sp.on === true,
        people: Array.isArray(g.people) ? g.people.filter((p) => !!p && typeof p === 'object') : [],
        managers: deptSpaceManagers(s, g.id as string)
      };
    });
}

/** 부서 관리자인지(이메일로만. 이름만 같은 분은 아님) */
export function isDeptManager(d: IDeptSpace, myMail: string): boolean {
  const me = lower(myMail);
  return !!me && d.managers.some((p) => lower(p.email) === me);
}

/** 부서 사람인지(부서 인원 또는 부서 관리자, 이메일로) */
export function isDeptMember(d: IDeptSpace, myMail: string): boolean {
  const me = lower(myMail);
  return !!me && (d.people.some((p) => lower(p.email) === me) || isDeptManager(d, myMail));
}

/** 처음 화면에 보일 부서 타일: 켠 부서 중 내가 속한 부서(관리자는 켠 부서 모두) */
export function myDeptSpaces(s: IAppSettings, myMail: string, admin: boolean): IDeptSpace[] {
  return deptSpaces(s).filter((d) => d.on && (admin || isDeptMember(d, myMail)));
}

// ---------------------------------------------------------------- 부서 안 내용(부서별 파일)

export type DeptTile = 'notice' | 'duties' | 'links';
export const DEPT_TILES: { key: DeptTile; icon: string; title: string; desc: string }[] = [
  { key: 'notice', icon: '📢', title: '부서 공지', desc: '부서 선생님께 알릴 일을 올리고 봅니다.' },
  { key: 'duties', icon: '📋', title: '업무 분장', desc: '부서 선생님별로 맡은 업무를 보고, 내 업무를 확인했다고 표시합니다.' },
  { key: 'links', icon: '🔗', title: '자주 쓰는 기능', desc: '부서에서 자주 쓰는 앱 기능으로 바로 갑니다.' }
];

export interface IDeptNotice {
  id: string;
  title: string;
  body: string;
  pin?: boolean;
  by: string;
  email: string;
  at: string;
  editedAt?: string;
}

export interface IDutyRow {
  id: string;
  name: string;
  email?: string;
  work: string;
  /** 본인이 확인한 때와 그때의 업무 글(업무가 바뀌면 다시 확인) */
  okAt?: string;
  okWork?: string;
}

export interface IDeptData {
  v: 1;
  notices: IDeptNotice[];
  duties: IDutyRow[];
  /** 부서 처음 화면 맨 위 소개 글 */
  intro?: string;
  /** 부서 안 타일 끄기(true = 숨김) */
  hidden?: { [k: string]: boolean };
  /** 자주 쓰는 기능 바로가기(기능 key) */
  links?: string[];
  updatedBy?: string;
  updatedAt?: string;
}

export const MAX_NOTICES = 200;
export const MAX_TITLE = 100;
export const MAX_BODY = 4000;
export const MAX_WORK = 1000;

export const deptFile = (id: string): string => `${DEPT_FOLDER}/${id}.json`;

export function emptyDept(): IDeptData {
  return { v: 1, notices: [], duties: [] };
}

const str = (v: unknown, max: number): string => (typeof v === 'string' ? v.slice(0, max) : '');

/** 손으로 고치다 깨진 값도 화면이 멈추지 않게 다듬는다 */
export function cleanDept(raw: unknown): IDeptData {
  const r = raw && typeof raw === 'object' && !Array.isArray(raw) ? (raw as Record<string, unknown>) : {};
  const notices = (Array.isArray(r.notices) ? r.notices : [])
    .filter((n): n is Record<string, unknown> => !!n && typeof n === 'object')
    .map((n) => ({
      id: str(n.id, 40),
      title: str(n.title, MAX_TITLE),
      body: str(n.body, MAX_BODY),
      pin: n.pin === true ? true : undefined,
      by: str(n.by, 60) || '(이름 없음)',
      email: str(n.email, 200),
      at: str(n.at, 40),
      editedAt: str(n.editedAt, 40) || undefined
    }))
    .filter((n) => n.id && (n.title.trim() || n.body.trim()))
    .slice(0, MAX_NOTICES);
  const duties = (Array.isArray(r.duties) ? r.duties : [])
    .filter((n): n is Record<string, unknown> => !!n && typeof n === 'object')
    .map((n) => ({
      id: str(n.id, 40),
      name: str(n.name, 60),
      email: str(n.email, 200) || undefined,
      work: str(n.work, MAX_WORK),
      okAt: str(n.okAt, 40) || undefined,
      okWork: typeof n.okWork === 'string' ? n.okWork.slice(0, MAX_WORK) : undefined
    }))
    .filter((n) => n.id && n.name.trim());
  const hidden: { [k: string]: boolean } = {};
  if (r.hidden && typeof r.hidden === 'object') DEPT_TILES.forEach((t) => (r.hidden as Record<string, unknown>)[t.key] === true && (hidden[t.key] = true));
  const links = Array.isArray(r.links) ? r.links.filter((k): k is string => typeof k === 'string' && /^[a-zA-Z0-9]{1,30}$/.test(k)) : undefined;
  const out: IDeptData = { v: 1, notices, duties };
  if (typeof r.intro === 'string' && r.intro.trim()) out.intro = r.intro.slice(0, 1000);
  if (Object.keys(hidden).length) out.hidden = hidden;
  if (links) out.links = links.filter((k, i, a) => a.indexOf(k) === i);
  if (typeof r.updatedBy === 'string') out.updatedBy = r.updatedBy.slice(0, 60);
  if (typeof r.updatedAt === 'string') out.updatedAt = r.updatedAt.slice(0, 40);
  return out;
}

/** 공지 순서: 고정 먼저, 그다음 최근 것 */
export function sortNotices(list: IDeptNotice[]): IDeptNotice[] {
  return list.slice().sort((a, b) => (a.pin === b.pin ? (a.at < b.at ? 1 : a.at > b.at ? -1 : 0) : a.pin ? -1 : 1));
}

export const newRowId = (): string => `${Date.now().toString(36)}${Math.random().toString(36).slice(2, 6)}`;

/** 업무 확인 상태: none = 업무 없음, todo = 아직, ok = 확인함, changed = 확인 뒤 업무가 바뀜 */
export function dutyState(r: IDutyRow): 'none' | 'todo' | 'ok' | 'changed' {
  if (!r.work.trim()) return 'none';
  if (!r.okAt) return 'todo';
  return r.okWork === r.work ? 'ok' : 'changed';
}

/**
 * 업무 분장 표를 부서 인원에 맞춘다: 인원에 있는데 표에 없는 분은 빈 줄로 더하고, 표에 있던 분은 그대로 둔다(빠진 분 줄은 지우지 않음 → 관리 화면에서 지움).
 * 이메일이 같으면 같은 분.
 */
export function syncDutyRows(rows: IDutyRow[], people: IPerson[]): IDutyRow[] {
  const out = rows.slice();
  people.forEach((p) => {
    const has = out.some((r) => (p.email ? lower(r.email) === lower(p.email) : !r.email && r.name === p.name));
    if (!has) out.push({ id: newRowId(), name: p.name, email: p.email, work: '' });
  });
  return out;
}

/**
 * 저장 직전에 최신 파일을 다시 읽어 내 변경만 얹는다(다른 분이 그사이 올린 공지·확인을 지우지 않게).
 * op는 최신 내용을 받아 바꾼 결과를 돌려준다.
 */
export function applyOp(latest: IDeptData, op: (d: IDeptData) => IDeptData, by: string): IDeptData {
  const next = op(cleanDept(latest));
  return { ...next, v: 1, updatedBy: by, updatedAt: new Date().toISOString() };
}

/** 이 부서에서 '자주 쓰는 기능'으로 고를 수 있는 기능(관리·탭으로 옮긴 기능 빼고) */
export function linkable(keys: string[], all: { key: string }[]): string[] {
  return keys.filter((k) => all.some((f) => f.key === k));
}
