import { shortName } from './classify';
import type { IAppData, IAppSettings } from './config';

/**
 * 선생님 이름 비교 공통 규칙(같은 이름 선생님 괄호 구분).
 * 학교는 같은 이름 선생님을 시간표·명단·당번표에 '김영수(국어)', '김영수(수학)'처럼 괄호로 과목을 적어 구분한다.
 * - 그 화면이 아는 이름 목록에 괄호만 다른 같은 이름이 둘 이상 있으면(homonymBases) 그 이름은 괄호까지 같아야 같은 분.
 * - 하나뿐이면 예전처럼 괄호·띄어쓰기·'선생님'을 무시하고 비교한다(sameTeacher).
 * - 같은 이름 묶음인데 괄호 없이 기본 이름만 적힌 칸은 누구인지 모르는 칸이다(어느 분과도 같지 않음).
 */

/** 처음 화면·기능 화면 안내: 내 계정이 같은 이름 선생님 중 누구인지 모를 때 */
export const HOMONYM_ME_MSG = '같은 이름 선생님이 있어 누구인지 확인하지 못했습니다. 관리자에게 계정 연결을 부탁해 주세요.';
/** 기본 이름만 적힌 칸 안내 */
export const HOMONYM_CELL_MSG = '같은 이름 선생님이 있어 괄호로 과목을 적어 주세요.';
/** 사용·관리 안내 한 줄 */
export const HOMONYM_GUIDE = "같은 이름 선생님은 시간표·명단에 '김영수(국어)'처럼 괄호로 과목을 적어 주세요.";

/** 관리자가 정한 연결표 한 줄: 괄호 이름 → 계정 */
export interface IHomonymLink {
  name: string;
  email: string;
}

/** 괄호 안 글자(띄어쓰기 뺌, 없으면 '') */
export function nameParen(n: string): string {
  const m = /\(([^)]*)\)/.exec(n || '');
  return m ? m[1].replace(/\s/g, '') : '';
}

/** 기본 이름(괄호·'선생님'·띄어쓰기 뺌) */
export function nameBase(n: string): string {
  return (n || '').replace(/\(.*\)|선생님|\s/g, '');
}

/** 비교용 열쇠: '김영수 (국어) 선생님' → '김영수(국어)' */
export function nameKey(n: string): string {
  const b = nameBase(n);
  const p = nameParen(n);
  return p ? `${b}(${p})` : b;
}

interface IPart {
  base: string;
  paren: string;
}

/** 칸 하나를 사람별로(쉼표·슬래시·가운뎃점, 괄호 없는 '김영연 박철수'처럼 3글자 이상 낱말 여럿이면 낱말마다) */
function partsOf(cell: string): IPart[] {
  const out: IPart[] = [];
  for (const chunk of (cell || '').split(/[,/·]/)) {
    const t = chunk.trim();
    if (!t) continue;
    const words = t.replace(/\([^)]*\)|선생님/g, ' ').trim().split(/\s+/).filter((x) => !!x);
    if (!/\(/.test(t) && words.length > 1 && words.every((w) => w.length >= 3)) words.forEach((w) => out.push({ base: w, paren: '' }));
    const base = nameBase(t);
    if (base) out.push({ base, paren: nameParen(t) });
  }
  return out;
}

/** 칸에 적힌 사람 이름(괄호 포함, 사람별) */
export function splitNameCell(cell: string): string[] {
  return partsOf(cell).map((p) => (p.paren ? `${p.base}(${p.paren})` : p.base));
}

/**
 * 교사 이름이 같은지(‘김영연’ vs ‘김영연(국어)’ 등 느슨하게). 괄호 안 글자는 비교하지 않는다.
 * 교사 칸에 여러 명이면 쉼표·슬래시·가운뎃점, 또는 공백('김영연 박철수', 낱말마다 3글자 이상)으로 나눈다.
 * 같은 이름 선생님이 있을 수 있는 곳에서는 sameName(homonyms와 함께)을 쓴다.
 */
export function sameTeacher(courseTeacher: string, myName: string): boolean {
  const noParen = courseTeacher.replace(/\([^)]*\)/g, ' ');
  const a = noParen.replace(/\s/g, '');
  const mine = myName.replace(/\([^)]*\)/g, ' ').trim();
  const cands = [mine.replace(/\s/g, ''), mine.split(/\s+/)[0]].filter((x) => !!x);
  const parts: string[] = [];
  for (const chunk of noParen.split(/[,/·]/)) {
    const words = chunk.trim().split(/\s+/).filter((x) => !!x);
    if (words.length > 1 && words.every((w) => w.length >= 3)) parts.push(...words);
    parts.push(words.join(''));
  }
  return !!a && cands.some((b) => a === b || parts.indexOf(b) >= 0);
}

/** 명단에 괄호(과목 등)만 다른 이름이 둘 이상 있는 기본 이름(예: 김영연(국어)·김영연(사회) → '김영연') */
export function homonymBases(names: string[]): string[] {
  const by: { [base: string]: string[] } = {};
  for (const n of names) {
    for (const p of partsOf(n || '')) {
      if (!p.base || !p.paren) continue;
      const l = by[p.base] || (by[p.base] = []);
      if (l.indexOf(p.paren) < 0) l.push(p.paren);
    }
  }
  return Object.keys(by).filter((b) => by[b].length >= 2);
}

/** 같은 이름 묶음: 기본 이름 → 괄호 이름들(명단에 적힌 글자 그대로, 처음 나온 것) */
export function homonymGroups(names: string[]): { base: string; names: string[] }[] {
  const hom = homonymBases(names);
  const out: { base: string; names: string[] }[] = hom.map((base) => ({ base, names: [] }));
  for (const n of names) {
    for (const p of partsOf(n || '')) {
      const g = out.find((x) => x.base === p.base);
      if (!g || !p.paren) continue;
      const key = `${p.base}(${p.paren})`;
      if (!g.names.some((x) => nameKey(x) === key)) g.names.push(key);
    }
  }
  out.forEach((g) => g.names.sort((a, b) => a.localeCompare(b, 'ko')));
  return out.sort((a, b) => a.base.localeCompare(b.base, 'ko'));
}

/** 같은 이름 묶음인데 괄호 없이 기본 이름만 적힌 칸인지(누구인지 모르는 칸) */
export function ambiguousName(name: string, homonyms: string[]): boolean {
  if (!homonyms.length) return false;
  return partsOf(name).some((p) => !p.paren && homonyms.indexOf(p.base) >= 0);
}

/**
 * 같은 선생님인지(공통 규칙). homonyms가 비었으면 sameTeacher와 똑같다.
 * 같은 이름 묶음의 이름은 두 쪽 모두 괄호가 있고 괄호까지 같아야 같은 분(한쪽이라도 기본 이름만이면 같지 않음).
 */
export function sameName(a: string, b: string, homonyms?: string[]): boolean {
  if (!sameTeacher(a, b)) return false;
  if (!homonyms || !homonyms.length) return true;
  const pa = partsOf(a);
  const pb = partsOf(b);
  let pair = false;
  for (const x of pa) {
    for (const y of pb) {
      if (x.base !== y.base) continue;
      pair = true;
      if (homonyms.indexOf(x.base) < 0) return true;
      if (x.paren && x.paren === y.paren) return true;
    }
  }
  if (pair) return false;
  // '홍길동 영어'처럼 첫 낱말로 맞은 경우: 같은 이름 묶음이 아니면 예전대로
  const mine = (b || '').replace(/\([^)]*\)|선생님/g, ' ').trim();
  const cands = [mine.replace(/\s/g, ''), mine.split(/\s+/)[0]];
  return !cands.some((c) => homonyms.indexOf(c) >= 0);
}

/** 이름 목록에서 이 이름과 같은 분(완전히 같은 글자 먼저, 없으면 공통 규칙으로 하나뿐일 때) */
export function findSameName(list: string[], name: string, homonyms?: string[]): string | undefined {
  const t = (name || '').trim();
  if (!t) return undefined;
  const exact = list.find((x) => x === t);
  if (exact !== undefined && !ambiguousName(t, homonyms || [])) return exact;
  return list.find((x) => sameName(x, t, homonyms));
}

/** 설정의 연결표(이름·이메일이 모두 있는 줄만) */
export function homonymLinks(settings: Pick<IAppSettings, 'homonyms'> | undefined): IHomonymLink[] {
  return ((settings && settings.homonyms) || []).filter((l) => !!l && !!l.name && !!l.email);
}

interface IHomeroomName {
  teacherName: string;
  teacherEmail?: string;
}

/**
 * 이름 → 계정 이메일(같은 이름 묶음일 때만 판정).
 * normal = 같은 이름 묶음이 아님(예전 방식으로 찾기), email = 담임 명단·연결표로 정해진 계정, unknown = 누구인지 모름(보내지 않음)
 */
export type HomonymLookup = { kind: 'normal' } | { kind: 'email'; email: string } | { kind: 'unknown' };

export function homonymEmail(
  name: string,
  homonyms: string[],
  homerooms: IHomeroomName[] = [],
  links: IHomonymLink[] = []
): HomonymLookup {
  const parts = partsOf(name);
  if (!homonyms.length || !parts.some((p) => homonyms.indexOf(p.base) >= 0)) return { kind: 'normal' };
  if (parts.length !== 1 || !parts[0].paren) return { kind: 'unknown' };
  const key = nameKey(name);
  const hr = homerooms.find((h) => !!h.teacherEmail && nameKey(h.teacherName) === key);
  if (hr) return { kind: 'email', email: hr.teacherEmail!.trim().toLowerCase() };
  const l = links.find((x) => nameKey(x.name) === key);
  if (l) return { kind: 'email', email: l.email.trim().toLowerCase() };
  return { kind: 'unknown' };
}

/** 이 계정(이메일)이 같은 이름 묶음 중 누구인지: 담임 명단 이메일 → 연결표 순(모르면 undefined) */
export function linkedName(email: string, base: string, homerooms: IHomeroomName[] = [], links: IHomonymLink[] = []): { name: string; via: 'homeroom' | 'link' } | undefined {
  const mail = (email || '').trim().toLowerCase();
  if (!mail) return undefined;
  const hr = homerooms.find((h) => !!h.teacherEmail && h.teacherEmail.trim().toLowerCase() === mail && nameBase(h.teacherName) === base && !!nameParen(h.teacherName));
  if (hr) return { name: nameKey(hr.teacherName), via: 'homeroom' };
  const l = links.find((x) => x.email.trim().toLowerCase() === mail && nameBase(x.name) === base && !!nameParen(x.name));
  if (l) return { name: nameKey(l.name), via: 'link' };
  return undefined;
}

/** 나는 누구인가 */
export interface IMyName {
  /** 비교에 쓸 내 이름(같은 이름 묶음이면 괄호 포함, 모르면 기본 이름) */
  name: string;
  /** 계정 표시 이름에서 괄호를 뗀 이름(예전 myName) */
  base: string;
  /** 같은 이름 선생님이 있는데 누구인지 정하지 못함('나'로 단정하지 않음) */
  unknown: boolean;
  via?: 'homeroom' | 'link' | 'display';
  /** 판정에 쓴 같은 이름 목록 */
  homonyms: string[];
}

/**
 * 내 이름 정하기. 기본 이름이 같은 이름 묶음에 있으면 이메일로 정한다:
 * (a) 담임 명단에 내 이메일이 있으면 그 줄 이름, (b) 관리자가 정한 연결표, (c) 계정 표시 이름 자체의 괄호(명단에 있는 괄호일 때).
 * 모르면 unknown(이름은 기본 이름 그대로, 같은 이름 묶음의 어느 칸과도 같지 않음).
 */
export function resolveMyName(
  me: { displayName: string; mail?: string; userPrincipalName?: string },
  names: string[],
  homerooms: IHomeroomName[] = [],
  links: IHomonymLink[] = []
): IMyName {
  const short = shortName(me.displayName);
  const all = names.concat(homerooms.map((h) => h.teacherName), links.map((l) => l.name));
  const homonyms = homonymBases(all);
  const base = nameBase(short);
  if (homonyms.indexOf(base) < 0) return { name: short, base: short, unknown: false, homonyms };
  const found = linkedName(me.mail || me.userPrincipalName || '', base, homerooms, links);
  if (found) return { name: found.name, base: short, unknown: false, via: found.via, homonyms };
  const p = nameParen(me.displayName || '');
  if (p && nameBase(me.displayName) === base) {
    const key = `${base}(${p})`;
    if (all.some((n) => splitNameCell(n).indexOf(key) >= 0)) return { name: key, base: short, unknown: false, via: 'display', homonyms };
  }
  return { name: short, base: short, unknown: true, homonyms };
}

type AppNameData = Pick<IAppData, 'homerooms' | 'timetable' | 'settings'>;

/** 앱이 처음부터 아는 선생님 이름: 수업 편성(교사 칸) + 담임 명단 + 연결표 */
export function appTeacherNames(data: AppNameData): string[] {
  const out: string[] = [];
  const add = (n: string): void => {
    const t = (n || '').trim();
    if (t && out.indexOf(t) < 0) out.push(t);
  };
  if (data.timetable) data.timetable.courses.forEach((c) => splitNameCell(c.teacher).forEach(add));
  (data.homerooms || []).forEach((h) => add(h.teacherName));
  homonymLinks(data.settings).forEach((l) => add(l.name));
  return out;
}

/** 이 화면의 같은 이름 목록(앱이 아는 이름 + 그 화면이 더 아는 이름: 교사 시간표 줄·당번 명단 등) */
export function appHomonyms(data: AppNameData, extra: string[] = []): string[] {
  return homonymBases(appTeacherNames(data).concat(extra));
}

/** 내 이름(앱이 아는 이름 + 그 화면이 더 아는 이름 기준) */
export function myTeacherName(data: AppNameData & Pick<IAppData, 'me'>, extra: string[] = []): IMyName {
  return resolveMyName(data.me, appTeacherNames(data).concat(extra), data.homerooms || [], homonymLinks(data.settings));
}

/** 이름 → 계정 찾기에 쓰는 앱 자료(담임 명단·연결표·앱이 아는 이름) */
export function homonymKnown(data: AppNameData): { homerooms: IHomeroomName[]; links: IHomonymLink[]; names: string[] } {
  return { homerooms: data.homerooms || [], links: homonymLinks(data.settings), names: appTeacherNames(data) };
}
