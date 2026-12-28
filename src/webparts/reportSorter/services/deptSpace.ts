import type { IAppSettings, IDeptSetting, IPerson } from './config';
import { isoDate } from './dates';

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
  /** 저장할 때의 부서 이름(부서 묶음을 자동으로 되돌리거나 다시 불러와 번호가 없어졌을 때 같은 이름 부서에 번호를 이어 주려고) */
  name?: string;
  /**
   * 담당자용 기능 가운데 이 부서 선생님 모두에게 연 것(기능 key, DEPT_OPENABLE만). 학교 관리자만 바꾼다:
   * 부서 파일의 '자주 쓰는 기능'(links)은 부서 관리자도 고칠 수 있어 권한으로 쓰지 않는다
   */
  opens?: string[];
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

/** 부서 공간 설정에 적힌 이름 → 번호(번호 없는 부서에 이어 줄 때) */
export function idsByName(s: IAppSettings): { [name: string]: string } {
  const out: { [name: string]: string } = {};
  const all = s.deptSpaces && typeof s.deptSpaces === 'object' ? s.deptSpaces : {};
  Object.keys(all).forEach((id) => {
    const v = all[id];
    const n = v && typeof v === 'object' && typeof v.name === 'string' ? v.name.trim() : '';
    if (n && validId(id) && !Object.prototype.hasOwnProperty.call(out, n)) out[n] = id;
  });
  return out;
}

/** 부서 묶음에 id가 없는 부서에 id를 붙인다(이름이 같아도 id는 따로). byName이 있으면 같은 이름의 옛 번호를 먼저 이어 받는다 */
export function withDeptIds(list: IDeptSetting[], byName: { [name: string]: string } = {}): IDeptSetting[] {
  const taken = list.map((d) => d.id).filter((x): x is string => !!x && validId(x));
  const seen: string[] = [];
  return list.map((d) => {
    let id = d.id && validId(d.id) && seen.indexOf(d.id) < 0 ? d.id : '';
    const old = Object.prototype.hasOwnProperty.call(byName, (d.name || '').trim()) ? byName[(d.name || '').trim()] : '';
    if (!id && old && taken.indexOf(old) < 0 && seen.indexOf(old) < 0) id = old;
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

/**
 * 부서에 넣으면 그 부서 선생님께 열 수 있는 담당자용 기능. 계정·비밀번호를 바꾸는 M365 간편 관리센터는 넣지 않는다.
 * 여는 것뿐이라 담당자 명단 바꾸기·안내 보내기처럼 화면 안에서 담당자인지 다시 보는 일은 그대로 담당자만 한다
 */
export const DEPT_OPENABLE = ['classChange', 'duty', 'training', 'ttMake'];

/** 그 부서에 열어 둔 담당자용 기능(아는 것만, 겹치지 않게) */
export function deptOpens(s: IAppSettings, id: string): string[] {
  const l = spaceOf(s, id).opens;
  return Array.isArray(l) ? DEPT_OPENABLE.filter((k) => l.indexOf(k) >= 0) : [];
}

/** 켠 부서 공간에 이 기능을 넣어 둔 덕에 내가 열 수 있는가(부서 인원·부서 관리자). 메일과 로그인 이름이 다른 계정도 맞게 둘 다 본다 */
export function openedByDept(s: IAppSettings, key: string, me: { mail?: string; userPrincipalName?: string }): boolean {
  if (DEPT_OPENABLE.indexOf(key) < 0) return false;
  return deptSpaces(s).some((d) => d.on && deptOpens(s, d.id).indexOf(key) >= 0 && [me.mail, me.userPrincipalName].some((m) => isDeptMember(d, m || '')));
}

/** 처음 화면에 보일 부서 타일: 켠 부서 중 내가 속한 부서(관리자도 자기 부서만. 다른 부서는 관리 › 부서 공간의 '열기') */
export function myDeptSpaces(s: IAppSettings, myMail: string): IDeptSpace[] {
  return deptSpaces(s).filter((d) => d.on && isDeptMember(d, myMail));
}

/** 내가 열 수 있는 부서 공간(내 부서, 관리자는 켠 부서 모두) */
export function openableDept(s: IAppSettings, id: string, myMail: string, admin: boolean): IDeptSpace | undefined {
  return deptSpaces(s).find((d) => d.id === id && d.on && (admin || isDeptMember(d, myMail)));
}

// ---------------------------------------------------------------- 부서 안 내용(부서별 파일)

export type DeptTile = 'notice' | 'duties' | 'links';
export const DEPT_TILES: { key: DeptTile; icon: string; title: string; desc: string }[] = [
  { key: 'notice', icon: '📢', title: '부서 공지', desc: '부서 선생님께 알릴 일을 올리고 봅니다.' },
  { key: 'duties', icon: '📋', title: '업무 분장', desc: '부서 선생님별로 맡은 업무를 보고, 내 업무를 확인했다고 표시합니다.' },
  { key: 'links', icon: '🔗', title: '자주 쓰는 기능', desc: '부서에 등록한 앱 기능이 부서 처음 화면에 바로 보입니다.' }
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
    .filter((n) => n.id && (n.title.trim() || n.body.trim()));
  // 너무 많으면 고정 공지는 남기고 오래된 것부터 버린다
  const keep = sortNotices(notices).slice(0, MAX_NOTICES).map((n) => n.id);
  const kept = notices.filter((n) => keep.indexOf(n.id) >= 0);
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
  const out: IDeptData = { v: 1, notices: kept, duties };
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

/** 업무 확인 상태: none = 업무 없음, noAccount = 계정 없는 줄(본인이 확인할 수 없음), todo = 아직, ok = 확인함, changed = 확인 뒤 업무가 바뀜 */
export function dutyState(r: IDutyRow): 'none' | 'noAccount' | 'todo' | 'ok' | 'changed' {
  if (!r.work.trim()) return 'none';
  if (!lower(r.email)) return 'noAccount';
  if (!r.okAt) return 'todo';
  return r.okWork === r.work ? 'ok' : 'changed';
}

/**
 * 업무 분장 표를 부서 인원에 맞춘다: 인원에 있는데 표에 없는 분은 빈 줄로 더하고, 표에 있던 분은 그대로 둔다(빠진 분 줄은 지우지 않음 → 관리 화면에서 지움).
 * 이메일이 같으면 같은 분.
 */
export function syncDutyRows(rows: IDutyRow[], people: IPerson[]): IDutyRow[] {
  const out = rows.slice();
  // 이메일 없는 분은 이름으로 맞추되, 같은 이름 줄 하나는 한 분에게만(U-34: 같은 이름 두 분을 한 줄로 합치지 않게)
  const taken = new Set<string>();
  people.forEach((p) => {
    const has = p.email
      ? out.some((r) => lower(r.email) === lower(p.email))
      : out.some((r) => {
          if (r.email || r.name !== p.name || taken.has(r.id)) return false;
          taken.add(r.id);
          return true;
        });
    if (!has) {
      const row: IDutyRow = { id: newRowId(), name: p.name, email: p.email, work: '' };
      out.push(row);
      if (!p.email) taken.add(row.id);
    }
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

/** 업무 확인 수: 업무가 있고 계정이 있는 줄만 센다 */
export function dutyCounts(rows: IDutyRow[]): { ok: number; need: number } {
  const need = rows.filter((r) => ['todo', 'ok', 'changed'].indexOf(dutyState(r)) >= 0);
  return { ok: need.filter((r) => dutyState(r) === 'ok').length, need: need.length };
}

/** 내 줄(내 메일이 비면 없음) */
export function myDutyRow(rows: IDutyRow[], myMail: string): IDutyRow | undefined {
  const me = lower(myMail);
  return me ? rows.find((r) => lower(r.email) === me) : undefined;
}

/**
 * 내 업무 확인: 화면에서 본 업무 글(seenWork)이 지금 파일의 업무 글과 같을 때만 확인으로 적는다
 * (그사이 부서 관리자가 업무를 고쳤으면 바뀐 글을 보지 않고 확인하지 않게).
 */
export function confirmDuty(d: IDeptData, myMail: string, seenWork: string, at: string): { doc: IDeptData; ok: boolean } {
  const me = lower(myMail);
  const row = me ? d.duties.find((r) => lower(r.email) === me) : undefined;
  if (!row || row.work !== seenWork || !row.work.trim()) return { doc: d, ok: false };
  return { doc: { ...d, duties: d.duties.map((r) => (r === row ? { ...r, okAt: at, okWork: r.work } : r)) }, ok: true };
}

/**
 * 업무 분장 표 저장: 화면을 연 때의 표(start)와 비교해 내가 더하고·고치고·지운 줄만 최신 표(latest)에 얹는다
 * (다른 부서 관리자가 그사이 고친 줄과 선생님의 '확인'을 지우지 않게). 순서는 내 화면 순서를 따르고, 남이 더한 줄은 뒤에.
 */
export function mergeDutyRows(latest: IDutyRow[], start: IDutyRow[], mine: IDutyRow[]): IDutyRow[] {
  const startById: { [id: string]: IDutyRow } = {};
  start.forEach((r) => (startById[r.id] = r));
  const latestById: { [id: string]: IDutyRow } = {};
  latest.forEach((r) => (latestById[r.id] = r));
  const mineIds = mine.map((r) => r.id);
  const deleted = start.filter((r) => mineIds.indexOf(r.id) < 0).map((r) => r.id);
  const out: IDutyRow[] = [];
  mine.forEach((r) => {
    const was = startById[r.id];
    const cur = latestById[r.id];
    // 남이 이미 지운 줄을 내가 손대지 않았으면 되살리지 않는다
    if (was && !cur && was.name === r.name && was.work === r.work) return;
    // 내가 새로 더한 줄인데 그사이 다른 분이 같은 선생님 줄을 더했으면 겹치지 않게 버린다
    if (!was && r.email && latest.some((x) => lower(x.email) === lower(r.email))) return;
    const changed = !was || was.name !== r.name || was.work !== r.work || lower(was.email) !== lower(r.email);
    const base = cur || r;
    out.push(changed ? { ...base, name: r.name, email: r.email, work: r.work } : base);
  });
  latest.forEach((r) => {
    if (mineIds.indexOf(r.id) < 0 && deleted.indexOf(r.id) < 0) out.push(r);
  });
  return out;
}

/** 새 학년도: 모든 '확인'을 지워 다시 받는다 */
export function resetConfirms(d: IDeptData): IDeptData {
  return { ...d, duties: d.duties.map((r) => ({ id: r.id, name: r.name, email: r.email, work: r.work })) };
}

/** 고정하지 않은 공지 중 before(YYYY-MM-DD)보다 앞에 올린 것을 지운다 */
export function clearOldNotices(d: IDeptData, before: string): IDeptData {
  // 올린 시각은 UTC 글자라 학교(이 기기) 날짜로 바꿔 비교한다(오늘 아침 공지를 어제 것으로 보지 않게)
  return { ...d, notices: d.notices.filter((n) => n.pin || !n.at || isNaN(new Date(n.at).getTime()) || isoDate(new Date(n.at)) >= before) };
}

/** 처음 화면 부서 타일 한 줄: 새 공지 수(seenAt 뒤에 올린 남의 공지), 내 업무 확인이 필요한지 */
export function deptBadge(d: IDeptData, myMail: string, seenAt: string | undefined): { fresh: number; confirm: boolean } {
  const me = lower(myMail);
  const hid = d.hidden || {};
  // 부서 관리자가 숨긴 기능은 처음 화면에도 표시하지 않는다(들어가서 지울 수 없으니)
  const fresh = hid.notice ? 0 : d.notices.filter((n) => (!seenAt || n.at > seenAt) && lower(n.email) !== me).length;
  const row = myDutyRow(d.duties, myMail);
  const st = row ? dutyState(row) : 'none';
  return { fresh, confirm: !hid.duties && (st === 'todo' || st === 'changed') };
}
