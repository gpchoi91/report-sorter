import { shortName } from './classify';
import type { IAppData, IAppSettings } from './config';

const lower = (e: string | undefined): string => (e || '').trim().toLowerCase();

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
/** 보기(오늘 한눈에·내 당번·내 수업 등): 기본 이름만 적힌 같은 이름 칸은 두 분 모두에게 보인다 */
export const HOMONYM_SHARED_MSG = '같은 이름 선생님이 있어 두 분 모두에게 보입니다(괄호로 과목을 적어 주세요).';
/** 카드·표 안의 짧은 표시(긴 안내는 화면 맨 위 한 번만) */
export const HOMONYM_TAG = '⚠ 같은 이름';
/** 자동·일괄 알림: 기본 이름만 적힌 칸이라 같은 이름 선생님께 함께 보냈을 때 메시지 끝 한 줄(사람 수를 모를 때) */
export const HOMONYM_SENT_BOTH = '(같은 이름 선생님이 있어 같은 이름 선생님께 함께 보냈습니다)';

/**
 * 기본 이름만 적힌 칸의 알림 끝 한 줄(사람 수에 맞게). sent = 실제로 보낸 분 수, missing = 계정을 찾지 못해 못 보낸 분 수.
 * 한 분께만 가고 빠진 분도 없으면 붙이지 않는다('')
 */
export function homonymSentNote(sent: number, missing: number = 0): string {
  const parts: string[] = [];
  if (sent >= 2) parts.push(`같은 이름 선생님 ${sent}분께 함께 보냈습니다`);
  if (missing > 0) parts.push(`같은 이름 선생님 중 ${missing}분께는 계정을 찾지 못해 보내지 못했습니다`);
  return parts.length ? `(${parts.join('. ')})` : '';
}

/** 보내는 분이 보는 결과·확인창: 같은 이름 선생님 중 계정을 못 찾아 빠진 분 */
export function homonymMissingMsg(missing: number): string {
  return missing > 0 ? `같은 이름 선생님 중 ${missing}분께는 보내지 못했습니다(계정을 찾지 못함)` : '';
}
/** 권한(담당자·담임 반 등): 누구인지 몰라 허용하지 않을 때 */
export const HOMONYM_DENY_MSG = '같은 이름 선생님이 있어 누구인지 확인하지 못해 이 권한을 쓸 수 없습니다. 관리자에게 계정 연결(또는 이메일로 지정)을 부탁해 주세요.';

/** 관리자가 정한 연결표 한 줄: 괄호 이름 → 계정 */
export interface IHomonymLink {
  name: string;
  email: string;
  /** 연결할 때 고른 계정 이름(관리 탭 표시용, 옛 연결표에는 없음) */
  account?: string;
}

/** 연결표 고치기 한 건: 이 괄호 이름을 이 계정으로(email 없으면 연결 풀기) */
export interface IHomonymEdit {
  name: string;
  email?: string;
  account?: string;
}

/**
 * 연결표 저장용: 저장 직전에 다시 읽은 최신 연결표(latest)에 내가 더하거나 뺀 연결만 반영한다(I2).
 * 다른 관리자가 그사이 더한 연결은 그대로 남는다. 한 계정에 괄호 이름 여러 개 연결 가능(C4: 한 분을 파일마다 다르게 적은 경우).
 */
export function applyHomonymEdits(latest: IHomonymLink[] | undefined, edits: IHomonymEdit[]): IHomonymLink[] {
  let out = (latest || []).filter((l) => !!l && !!l.name && !!l.email);
  for (const e of edits) {
    const key = nameKey(e.name);
    out = out.filter((l) => nameKey(l.name) !== key);
    const mail = lower(e.email);
    if (mail) out.push(e.account ? { name: key, email: mail, account: e.account } : { name: key, email: mail });
  }
  return out;
}

/** 전각 괄호（）를 반각()으로 */
export function normName(n: string): string {
  return (n || '').replace(/（/g, '(').replace(/）/g, ')');
}

/** 괄호 안 글자(띄어쓰기 뺌, 없으면 '') */
export function nameParen(n: string): string {
  const m = /\(([^)]*)\)/.exec(normName(n));
  return m ? m[1].replace(/\s/g, '') : '';
}

/** 기본 이름(괄호·'선생님'·띄어쓰기 뺌) */
export function nameBase(n: string): string {
  return normName(n).replace(/\(.*\)|선생님|\s/g, '');
}

/**
 * 칸을 사람 덩어리로: 괄호 밖의 쉼표·슬래시·가운뎃점, 그리고 괄호 뒤 공백 + 다음 이름('김영수(국어) 박철수(수학)')에서 나눈다.
 * 괄호 안의 쉼표·슬래시('김영수(국어/문학)')는 나누지 않는다. 전각 괄호는 반각으로 바꾼다.
 */
function chunksOf(cell: string): string[] {
  const t = normName(cell);
  const out: string[] = [];
  let cur = '';
  let depth = 0;
  for (let i = 0; i < t.length; i++) {
    const ch = t[i];
    if (ch === '(') depth++;
    else if (ch === ')') depth = Math.max(0, depth - 1);
    if (depth === 0 && /[,/·]/.test(ch)) {
      out.push(cur);
      cur = '';
      continue;
    }
    if (depth === 0 && /\s/.test(ch) && /\)\s*$/.test(cur)) {
      const rest = t.slice(i).replace(/^\s+/, '');
      if (rest && rest[0] !== '(' && !/^선생님/.test(rest)) {
        out.push(cur);
        cur = '';
        continue;
      }
    }
    cur += ch;
  }
  out.push(cur);
  return out;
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
  for (const chunk of chunksOf(cell)) {
    const t = chunk.trim();
    if (!t) continue;
    const words = t.replace(/\([^)]*\)|선생님/g, ' ').trim().split(/\s+/).filter((x) => !!x);
    if (!/\(/.test(t) && words.length > 1 && words.every((w) => w.length >= 3)) {
      words.forEach((w) => out.push({ base: w, paren: '' }));
      continue;
    }
    // '김영수 박철수(수학)': 괄호 앞 낱말이 여럿이고 모두 3글자 이상이면 앞 낱말은 따로(괄호는 마지막 낱말 것)
    const m = /^([^()]*\S)\s+([^\s()]+\s*\(.*)$/.exec(t);
    if (m && nameBase(m[2])) {
      const pre = m[1].split(/\s+/).filter((w) => !!w && w !== '선생님');
      if (pre.length && pre.every((w) => w.length >= 3) && nameBase(m[2]).length >= 3) {
        pre.forEach((w) => out.push({ base: w, paren: '' }));
        out.push({ base: nameBase(m[2]), paren: nameParen(m[2]) });
        continue;
      }
    }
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
  const chunks = chunksOf(courseTeacher || '').map((c) => c.replace(/\([^)]*\)/g, ' '));
  const a = chunks.join(',').replace(/\s/g, '');
  const mine = normName(myName).replace(/\([^)]*\)/g, ' ').trim();
  const cands = [mine.replace(/\s/g, ''), mine.split(/\s+/)[0]].filter((x) => !!x);
  const parts: string[] = [];
  for (const chunk of chunks) {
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

/** 이름 + 이메일 명단(당번 '선생님' 시트 등) */
export interface INamedMail {
  name: string;
  email?: string;
}

/**
 * 이름 → 계정 이메일(같은 이름 묶음일 때만 판정).
 * normal = 같은 이름 묶음이 아님(예전 방식으로 찾기), email = 담임 명단·당번 선생님 시트·연결표로 정해진 계정, unknown = 누구인지 모름(보내지 않음)
 */
export type HomonymLookup = { kind: 'normal' } | { kind: 'email'; email: string } | { kind: 'unknown' };

/** 괄호 이름(열쇠) → 이메일: 담임 명단 → 당번 선생님 시트 등 → 연결표 */
function mailOfKey(key: string, homerooms: IHomeroomName[], links: IHomonymLink[], people: INamedMail[]): string | undefined {
  const hr = homerooms.find((h) => !!lower(h.teacherEmail) && nameKey(h.teacherName) === key);
  if (hr) return lower(hr.teacherEmail);
  const pp = people.find((x) => !!lower(x.email) && nameKey(x.name) === key);
  if (pp) return lower(pp.email);
  const l = links.find((x) => nameKey(x.name) === key);
  if (l) return lower(l.email);
  return undefined;
}

export function homonymEmail(
  name: string,
  homonyms: string[],
  homerooms: IHomeroomName[] = [],
  links: IHomonymLink[] = [],
  people: INamedMail[] = []
): HomonymLookup {
  const parts = partsOf(name);
  if (!homonyms.length || !parts.some((p) => homonyms.indexOf(p.base) >= 0)) return { kind: 'normal' };
  if (parts.length !== 1 || !parts[0].paren) return { kind: 'unknown' };
  const mail = mailOfKey(nameKey(name), homerooms, links, people);
  return mail ? { kind: 'email', email: mail } : { kind: 'unknown' };
}

/** 학교 계정 목록의 한 분(선생님 명단: 학생 계정은 이미 뺀 것) */
export interface IAccount {
  name: string;
  displayName?: string;
  email: string;
}

/** 괄호 이름 → 이메일(담임 명단 → 당번 선생님 시트 등 → 연결표). 같은 이름 묶음이 아니어도 괄호 이름이 연결돼 있으면 쓴다 */
export function knownMailOf(name: string, homerooms: IHomeroomName[] = [], links: IHomonymLink[] = [], people: INamedMail[] = []): string | undefined {
  return mailOfKey(nameKey(name), homerooms, links, people);
}

/** 기본 이름만 적힌 칸을 함께 받을 분들 */
export interface ISharedTo {
  emails: string[];
  /** emails와 같은 순서의 이름(괄호 이름을 알면 괄호 이름, 계정 목록·명단으로만 찾은 분은 그 이름) */
  names: string[];
  /** 계정을 찾지 못해 못 보내는 분(괄호 이름) */
  missing: string[];
}

/**
 * 기본 이름만 적힌 같은 이름 칸('김영수')을 받을 분들(자동·일괄 알림용: 같은 이름 선생님 모두에게 보내고 끝에 homonymSentNote).
 * 받는 분 = 같은 기본 이름의 학교 계정 모두(accounts: 표시 이름의 괄호를 뗀 이름이 같은 선생님 계정)
 *  ∪ 괄호 이름을 담임 명단·당번 시트·연결표로 아는 계정 ∪ 명단에 기본 이름 + 이메일로 적힌 줄.
 * missing = 괄호 이름은 아는데 계정을 못 찾은 분. 계정 목록(accounts)을 읽었으면 목록에서 더 찾은 계정 수만큼 빼고 센다.
 * 같은 이름 칸이 아니면 모두 빈 목록.
 */
export function sharedEmails(
  name: string,
  homonyms: string[],
  names: string[],
  homerooms: IHomeroomName[] = [],
  links: IHomonymLink[] = [],
  people: INamedMail[] = [],
  accounts?: IAccount[]
): ISharedTo {
  const out: ISharedTo = { emails: [], names: [], missing: [] };
  const parts = partsOf(name);
  if (parts.length !== 1 || parts[0].paren || homonyms.indexOf(parts[0].base) < 0) return out;
  const base = parts[0].base;
  const keys: string[] = [];
  const all = names.concat(homerooms.map((h) => h.teacherName), people.map((x) => x.name));
  for (const n of all) for (const p of partsOf(n)) if (p.base === base && p.paren && keys.indexOf(`${base}(${p.paren})`) < 0) keys.push(`${base}(${p.paren})`);
  const add = (m: string | undefined, n: string): boolean => {
    const e = lower(m);
    if (!e || out.emails.indexOf(e) >= 0) return false;
    out.emails.push(e);
    out.names.push(n);
    return true;
  };
  const missingKeys: string[] = [];
  for (const k of keys.sort((a, b) => a.localeCompare(b, 'ko'))) {
    const m = mailOfKey(k, homerooms, links, people);
    if (!m) missingKeys.push(k);
    else add(m, k);
  }
  // 괄호 없이 기본 이름 + 이메일로 적힌 줄(담임 명단·당번 시트)과 학교 계정 목록의 같은 기본 이름 계정
  let extra = 0;
  homerooms.forEach((h) => !nameParen(h.teacherName) && nameBase(h.teacherName) === base && add(h.teacherEmail, base) && extra++);
  people.forEach((x) => !nameParen(x.name) && nameBase(x.name) === base && add(x.email, base) && extra++);
  (accounts || []).forEach((t) => nameBase(normName(t.displayName || t.name)) === base && add(t.email, normName(t.displayName || t.name).trim() || base) && extra++);
  const short = Math.max(0, missingKeys.length - extra);
  out.missing = missingKeys.slice(missingKeys.length - short);
  return out;
}

/** 이 계정(이메일)이 같은 이름 묶음 중 누구인지: 담임 명단 이메일 → 당번 선생님 시트 등 → 연결표 순(모르면 undefined) */
export function linkedName(
  email: string,
  base: string,
  homerooms: IHomeroomName[] = [],
  links: IHomonymLink[] = [],
  people: INamedMail[] = []
): { name: string; via: 'homeroom' | 'sheet' | 'link'; aliases: string[] } | undefined {
  const mail = lower(email);
  if (!mail) return undefined;
  const found: { name: string; via: 'homeroom' | 'sheet' | 'link' }[] = [];
  const add = (n: string, m: string | undefined, via: 'homeroom' | 'sheet' | 'link'): void => {
    if (lower(m) !== mail || nameBase(n) !== base || !nameParen(n)) return;
    const key = nameKey(n);
    if (!found.some((x) => x.name === key)) found.push({ name: key, via });
  };
  homerooms.forEach((h) => add(h.teacherName, h.teacherEmail, 'homeroom'));
  people.forEach((x) => add(x.name, x.email, 'sheet'));
  links.forEach((x) => add(x.name, x.email, 'link'));
  if (!found.length) return undefined;
  return { name: found[0].name, via: found[0].via, aliases: found.map((x) => x.name) };
}

/** 나는 누구인가 */
export interface IMyName {
  /** 비교에 쓸 내 이름(같은 이름 묶음이면 괄호 포함, 모르면 기본 이름) */
  name: string;
  /** 계정 표시 이름에서 괄호를 뗀 이름(예전 myName) */
  base: string;
  /** 같은 이름 선생님이 있는데 누구인지 정하지 못함('나'로 단정하지 않음) */
  unknown: boolean;
  via?: 'homeroom' | 'sheet' | 'link' | 'display';
  /** 판정에 쓴 같은 이름 목록 */
  homonyms: string[];
  /** 한 분을 파일마다 다른 괄호로 적은 경우: 내 계정에 연결된 괄호 이름 모두(첫 번째 = name) */
  aliases?: string[];
  /**
   * 내 계정으로 확인된 괄호 이름(담임 명단 이메일·당번 시트·연결표·계정 표시 이름의 괄호). 같은 이름 묶음이 아니어도 채운다.
   * 권한 판정에서 괄호 이름만 적힌 항목('김영수(국어)')은 여기에 있을 때만 나(C2)
   */
  confirmed?: string[];
}

/**
 * 내 이름 정하기. 기본 이름이 같은 이름 묶음에 있으면 이메일로 정한다:
 * (a) 담임 명단에 내 이메일이 있으면 그 줄 이름, (b) 당번 '선생님' 시트 등 화면이 아는 이름+이메일 명단(people),
 * (c) 관리자가 정한 연결표, (d) 계정 표시 이름 자체의 괄호(명단에 있는 괄호일 때).
 * 연결표 이름은 같은 이름 묶음을 만드는 데 쓰지 않는다(명단에서 사라진 연결이 묶음을 계속 만들지 않게, 풀이에만).
 * 모르면 unknown(이름은 기본 이름 그대로, 같은 이름 묶음의 어느 칸과도 같지 않음).
 */
export function resolveMyName(
  me: { displayName: string; mail?: string; userPrincipalName?: string },
  names: string[],
  homerooms: IHomeroomName[] = [],
  links: IHomonymLink[] = [],
  people: INamedMail[] = [],
  strict?: { accounts?: IAccount[] }
): IMyName {
  const short = shortName(normName(me.displayName));
  const all = names.concat(homerooms.map((h) => h.teacherName), people.map((x) => x.name));
  // 권한 판정(strict)은 연결표 이름·학교 계정 목록까지 같은 이름 근거로 본다
  const homonyms = strict ? strictHomonyms(all, links, homerooms, people, strict.accounts) : homonymBases(all);
  const base = nameBase(short);
  const found = linkedName(me.mail || me.userPrincipalName || '', base, homerooms, links, people);
  const p = nameParen(me.displayName || '');
  const displayKey = p && nameBase(me.displayName) === base ? `${base}(${p})` : undefined;
  const confirmed = ((found && found.aliases) || []).slice();
  if (displayKey && confirmed.indexOf(displayKey) < 0) confirmed.push(displayKey);
  if (homonyms.indexOf(base) < 0) return { name: short, base: short, unknown: false, homonyms, confirmed };
  if (found) return { name: found.name, base: short, unknown: false, via: found.via, homonyms, aliases: found.aliases, confirmed };
  if (displayKey) {
    const known = strict ? all.concat(links.map((l) => l.name)) : all;
    if (known.some((n) => splitNameCell(n).indexOf(displayKey) >= 0)) return { name: displayKey, base: short, unknown: false, via: 'display', homonyms, confirmed };
  }
  return { name: short, base: short, unknown: true, homonyms, confirmed };
}

/**
 * 권한 판정용 같은 이름 기본 이름: 어느 근거로든 둘 이상이면 같은 이름.
 * 시간표·담임 명단·당번표·당번 선생님 시트·연결표 이름에 괄호만 다른 이름이 둘 이상,
 * 또는 담임 명단·당번 시트·연결표·학교 계정 목록에서 그 기본 이름의 이메일이 둘 이상.
 */
export function strictHomonyms(
  names: string[],
  links: IHomonymLink[] = [],
  homerooms: IHomeroomName[] = [],
  people: INamedMail[] = [],
  accounts?: IAccount[]
): string[] {
  const out = homonymBases(names.concat(links.map((l) => l.name)));
  const mails: { [b: string]: string[] } = {};
  const add = (n: string, m: string | undefined): void => {
    const b = nameBase(n);
    const e = lower(m);
    if (!b || !e) return;
    const l = mails[b] || (mails[b] = []);
    if (l.indexOf(e) < 0) l.push(e);
  };
  homerooms.forEach((h) => add(h.teacherName, h.teacherEmail));
  people.forEach((x) => add(x.name, x.email));
  links.forEach((x) => add(x.name, x.email));
  (accounts || []).forEach((t) => add(t.displayName || t.name, t.email));
  Object.keys(mails).forEach((b) => mails[b].length >= 2 && out.indexOf(b) < 0 && out.push(b));
  return out;
}

/** 내 이름들(연결된 괄호 이름이 여럿이면 모두) */
export function myNames(me: IMyName): string[] {
  return me.aliases && me.aliases.length ? me.aliases : [me.name];
}

/**
 * 보기용(오늘 한눈에·내 당번·내 수업·시간표 강조): 이 칸이 내 것인가.
 * - 'mine': 내 칸(같은 이름 묶음이면 괄호까지 같음, 연결된 괄호 이름 어느 것이든)
 * - 'shared': 같은 이름 묶음인데 기본 이름만 적힌 칸 — 놓치지 않게 두 분 모두에게 보이고 옆에 HOMONYM_SHARED_MSG(짧게 HOMONYM_TAG)
 * - undefined: 내 칸 아님
 * 누구인지 모르는 나(unknown)도 기본 이름만 적힌 칸은 'shared'로 본다.
 */
export function mineOf(cell: string, me: IMyName, homonyms: string[] = me.homonyms): 'mine' | 'shared' | undefined {
  if (!cell) return undefined;
  if (!me.unknown && myNames(me).some((n) => sameName(cell, n, homonyms))) return 'mine';
  const base = nameBase(me.base);
  if (base && homonyms.indexOf(base) >= 0 && partsOf(cell).some((p) => !p.paren && p.base === base)) return 'shared';
  return undefined;
}

/**
 * 권한용(담당자·담임 반·요청 수락처럼 그 사람만 해야 하는 일): 이름만 적힌 항목이 나인가 — 엄격하게.
 * 같은 이름 묶음이면 내가 정해졌고(unknown 아님) 괄호 이름까지 같아야 한다. 기본 이름만 적힌 항목·누구인지 모르는 나는 허용하지 않는다.
 * 같은 이름 묶음이 아니면 괄호·띄어쓰기·'선생님'을 뗀 이름이 같을 때(첫 낱말 맞추기 같은 느슨한 비교는 하지 않음).
 */
export function isMeStrict(entryName: string, me: IMyName, homonyms: string[] = me.homonyms): boolean {
  const parts = partsOf(entryName);
  if (parts.length !== 1) return false;
  const base = parts[0].base;
  if (!base || base !== nameBase(me.base)) return false;
  if (parts[0].paren) {
    // 괄호 이름 항목은 내 계정이 그 괄호 이름으로 확인됐을 때만(C2: 한 분만 괄호로 적힌 담임 줄이 다른 김영수에게 열리지 않게)
    const key = `${base}(${parts[0].paren})`;
    if ((me.confirmed || []).indexOf(key) >= 0) return true;
    if (homonyms.indexOf(base) < 0) {
      // 어느 근거로도 같은 이름이 둘이 아니면(학교 계정 목록 포함) 예전처럼 이름으로 인정. 단 내 확인된 괄호 이름이 다르면 다른 분
      return !(me.confirmed || []).some((c) => nameBase(c) === base);
    }
    return !me.unknown && myNames(me).some((n) => nameKey(n) === key);
  }
  return homonyms.indexOf(base) < 0;
}

/** 내 계정이 같은 기본 이름의 어떤 괄호 이름으로든 확인됐는가 */
function identified(me: IMyName): boolean {
  return (me.confirmed || []).length > 0 || (!me.unknown && !!nameParen(me.name));
}

/**
 * 권한용: 이 이름만 적힌 항목이 같은 이름 때문에 판정할 수 없는가 → HOMONYM_DENY_MSG 안내.
 * 같은 이름 묶음인데 기본 이름만 적힌 항목, 또는 괄호 이름 항목인데 내 계정이 아직 어느 괄호 이름으로도 확인되지 않음
 */
export function deniedByHomonym(entryName: string, me: IMyName, homonyms: string[] = me.homonyms): boolean {
  const parts = partsOf(entryName);
  if (parts.length !== 1 || parts[0].base !== nameBase(me.base)) return false;
  if (parts[0].paren) return homonyms.indexOf(parts[0].base) >= 0 && !identified(me);
  return homonyms.indexOf(parts[0].base) >= 0;
}

type AppNameData = Pick<IAppData, 'homerooms' | 'timetable' | 'settings'>;

/**
 * 앱이 처음부터 아는 선생님 이름: 수업 편성(교사 칸) + 담임 명단.
 * 연결표 이름은 넣지 않는다(지금 어떤 명단에도 없는 연결이 같은 이름 묶음을 만들지 않게, C5). 연결표는 이름 → 계정 찾기에만 쓴다.
 */
export function appTeacherNames(data: AppNameData): string[] {
  const out: string[] = [];
  const add = (n: string): void => {
    const t = normName(n).trim();
    if (t && out.indexOf(t) < 0) out.push(t);
  };
  if (data.timetable) data.timetable.courses.forEach((c) => splitNameCell(c.teacher).forEach(add));
  (data.homerooms || []).forEach((h) => add(h.teacherName));
  return out;
}

/** 이 화면의 같은 이름 목록(앱이 아는 이름 + 그 화면이 더 아는 이름: 교사 시간표 줄·당번 명단 등) */
export function appHomonyms(data: AppNameData, extra: string[] = []): string[] {
  return homonymBases(appTeacherNames(data).concat(extra));
}

/** 내 이름(앱이 아는 이름 + 그 화면이 더 아는 이름 기준). people = 당번 '선생님' 시트처럼 이름+이메일 명단 */
export function myTeacherName(data: AppNameData & Pick<IAppData, 'me'>, extra: string[] = [], people: INamedMail[] = []): IMyName {
  return resolveMyName(data.me, appTeacherNames(data).concat(extra), data.homerooms || [], homonymLinks(data.settings), people);
}

/**
 * 권한 판정용 나(담당자·담임 반): 앱이 아는 이름 + 그 화면이 더 아는 이름(당번표 등) + 연결표 이름 + (있으면) 학교 계정 목록까지 보고
 * 어느 근거로든 같은 이름이 둘 이상이면 같은 이름 묶음으로 본다.
 */
export function permissionWho(
  data: AppNameData & Pick<IAppData, 'me'>,
  extra: { names?: string[]; people?: INamedMail[]; accounts?: IAccount[] } = {}
): IMyName {
  return resolveMyName(data.me, appTeacherNames(data).concat(extra.names || []), data.homerooms || [], homonymLinks(data.settings), extra.people || [], {
    accounts: extra.accounts
  });
}

/** 이름 → 계정 찾기에 쓰는 앱 자료(담임 명단·연결표·앱이 아는 이름) */
export function homonymKnown(data: AppNameData): { homerooms: IHomeroomName[]; links: IHomonymLink[]; names: string[] } {
  return { homerooms: data.homerooms || [], links: homonymLinks(data.settings), names: appTeacherNames(data) };
}
