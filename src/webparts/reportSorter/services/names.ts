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
/** 보기(오늘 한눈에·내 당번·내 수업 등): 기본 이름만 적힌 같은 이름 칸은 같은 이름 선생님 모두에게 보인다(사람 수와 상관없이, D1) */
export const HOMONYM_SHARED_MSG = '같은 이름 선생님이 있어 모두에게 보입니다(괄호로 과목을 적어 주세요).';
/** 카드·표 안의 짧은 표시(긴 안내는 화면 맨 위 한 번만) */
export const HOMONYM_TAG = '⚠ 같은 이름';
/** 자동·일괄 알림: 기본 이름만 적힌 칸이라 같은 이름 선생님께 함께 보냈을 때 메시지 끝 한 줄(사람 수를 모를 때) */
export const HOMONYM_SENT_BOTH = '(같은 이름 선생님이 있어 함께 보냈습니다)';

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
export const HOMONYM_DENY_MSG = '같은 이름 선생님이 있어 누구인지 확인하지 못했습니다. 담당자에 이메일을 적어 달라고 관리자에게 알려 주세요.';

/** 담당자 판정을 못 했을 때 관리자에게 부탁할 일(하나, C2) */
export const HOMONYM_FIX_MANAGER = '담당자에 이메일을 적어 달라고 관리자에게 알려 주세요.';

/** 담당자 목록 안내(한 문장 + 할 일 하나, 짧게: C2·D 낮음) */
export function managerDenyMsg(lists: string): string {
  return `${lists} 담당자 목록에 이름만 적혀 있어 누구인지 확인하지 못했습니다. ${HOMONYM_FIX_MANAGER}`;
}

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
 * 이름 뒤 '과/와'(괄호 이름이면 괄호 앞 이름 끝 받침으로 정함, R15U-6). '박민준(물리)' → '과', '김영수(물리)' → '와'.
 * 한글이 아니면 '와'(roleGuard josa와 같은 규칙)
 */
export function gwaWa(n: string): '과' | '와' {
  // 보이는 글자 그대로(괄호만 떼고): '가선생님(물리)'은 '님' 뒤라 '과'
  const c = normName(n).replace(/\([^)]*\)/g, '').trim().slice(-1).charCodeAt(0);
  return c >= 0xac00 && c <= 0xd7a3 && (c - 0xac00) % 28 > 0 ? '과' : '와';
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

/** 칸 하나를 사람별로(쉼표·슬래시·가운뎃점, 괄호 없는 '김마상 박철수'처럼 3글자 이상 낱말 여럿이면 낱말마다) */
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
 * 교사 이름이 같은지(‘김마상’ vs ‘김마상(국어)’ 등 느슨하게). 괄호 안 글자는 비교하지 않는다.
 * 교사 칸에 여러 명이면 쉼표·슬래시·가운뎃점, 또는 공백('김마상 박철수', 낱말마다 3글자 이상)으로 나눈다.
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

/** 명단에 괄호(과목 등)만 다른 이름이 둘 이상 있는 기본 이름(예: 김마상(국어)·김마상(사회) → '김마상') */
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

/** 관리 › 같은 이름 선생님 탭의 묶음 하나 */
export interface IAdminHomonymGroup {
  base: string;
  /** 괄호 이름들(연결할 수 있는 이름) */
  names: string[];
  /**
   * 괄호만 다른 이름이 둘 이상이 아닌데 보이는 까닭: accounts = 학교 계정에 같은 기본 이름 계정이 둘 이상,
   * homeroom = 이메일 없는 괄호 담임 줄(계정 목록을 못 읽어 한 분뿐인지 모름), bare = 괄호 없이 기본 이름만 적혔는데 계정이 겹침(4회차 C2)
   */
  why?: 'accounts' | 'homeroom' | 'bare';
  /** 기본 이름만 적힌 담임 줄·담당자가 있고 같은 기본 이름 계정이 둘 이상(이메일을 적어야 열림, 4회차 C2) */
  bare?: boolean;
  /** 같은 기본 이름 학교 계정(계정이 겹칠 때만, 관리자가 이메일을 보고 고르게) */
  accounts?: { name: string; email: string }[];
}

/**
 * 관리 › 같은 이름 선생님 탭에 보일 묶음: 명단에 괄호만 다른 이름이 둘 이상인 묶음(homonymGroups)에 더해,
 * 괄호 이름이 하나뿐이어도 학교 계정 목록에 같은 기본 이름 교사 계정이 둘 이상이면(계정 기준) 연결할 수 있게 보인다.
 * 이메일 없는 괄호 담임 줄은 계정 목록을 못 읽었을 때만 보인다(읽었고 계정이 하나뿐이면 그대로 열려 할 일이 없음, 4회차 C6).
 * 괄호 없이 기본 이름만 적힌 이름(담임 줄·담당자 = others 포함)도 같은 기본 이름 계정이 둘 이상이면 '계정이 겹치는 이름'으로 보인다(4회차 C2).
 */
export function adminHomonymGroups(names: string[], homerooms: IHomeroomName[] = [], accounts?: IAccount[], others: string[] = []): IAdminHomonymGroup[] {
  const out: IAdminHomonymGroup[] = homonymGroups(names);
  const read = !!accounts && accounts.length > 0;
  const ident = accountIdentity(accounts);
  const acctsOf = (base: string): { name: string; email: string }[] => {
    const ids: string[] = [];
    const list: { name: string; email: string }[] = [];
    (accounts || []).forEach((t) => {
      const dn = normName(t.displayName || t.name);
      if (nameBase(dn) !== base) return;
      const k = ident.of(t.email);
      if (!k || ids.indexOf(k) >= 0) return;
      ids.push(k);
      list.push({ name: dn.trim() || base, email: lower(t.email) });
    });
    return list;
  };
  const all = names.concat(homerooms.map((h) => h.teacherName), others);
  const singles: { [base: string]: string[] } = {};
  const bares: string[] = [];
  for (const n of all)
    for (const p of partsOf(n || '')) {
      if (!p.base) continue;
      if (!p.paren) {
        if (bares.indexOf(p.base) < 0) bares.push(p.base);
        continue;
      }
      if (out.some((g) => g.base === p.base)) continue;
      const l = singles[p.base] || (singles[p.base] = []);
      const key = `${p.base}(${p.paren})`;
      if (l.indexOf(key) < 0) l.push(key);
    }
  Object.keys(singles).forEach((base) => {
    const hrNoMail = homerooms.some((h) => !(h.teacherEmail || '').trim() && nameBase(h.teacherName) === base && !!nameParen(h.teacherName));
    const accts = acctsOf(base);
    const why = accts.length >= 2 ? 'accounts' : hrNoMail && !read ? 'homeroom' : undefined;
    if (why) out.push({ base, names: singles[base].sort((a, b) => a.localeCompare(b, 'ko')), why, ...(accts.length >= 2 ? { accounts: accts } : {}) });
  });
  // 괄호 없이 기본 이름만 적힌 이름: 계정이 겹치면 이메일을 적어야 담임 반·담당자 권한이 열린다
  bares.forEach((base) => {
    const accts = acctsOf(base);
    if (accts.length < 2) return;
    const g = out.find((x) => x.base === base);
    if (g) {
      g.bare = true;
      if (!g.accounts) g.accounts = accts;
    } else out.push({ base, names: [], why: 'bare', bare: true, accounts: accts });
  });
  return out.sort((a, b) => a.base.localeCompare(b.base, 'ko'));
}

/** 학교 계정 목록을 읽었는데 연결된 계정이 목록에 없는 연결(전출 등, C4: 판정에서 무시, 관리 탭에 '계정 없음') */
export function goneLinks(links: IHomonymLink[], accounts?: IAccount[]): IHomonymLink[] {
  if (!accounts || !accounts.length) return [];
  const ident = accountIdentity(accounts);
  return links.filter((l) => !ident.has(l.email));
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
  /** 계정 아이디(같은 계정인지 이것으로 센다, I3). 옛 자료·테스트에는 없을 수 있다 */
  id?: string;
  name: string;
  displayName?: string;
  /** 메일 주소(없으면 UPN) */
  email: string;
  /** 로그인 주소(UPN). 담임 명단·시트에 mail 대신 UPN이 적혀도 같은 계정으로 본다 */
  upn?: string;
}

/** 학교 계정 목록 읽기 상태(앱 시작 때 한 번 읽어 세션 동안 같은 목록을 쓴다) */
export type AcctStatus = 'loading' | 'failed' | 'ready';
export interface ISchoolAccounts {
  status: AcctStatus;
  /** 읽은 목록(ready일 때만 채움) */
  list: IAccount[];
}
export const ACCOUNTS_LOADING: ISchoolAccounts = { status: 'loading', list: [] };

/** 읽은 목록을 상태로(빈 목록은 읽기 실패와 같게 본다) */
export function accountsReady(list: IAccount[] | undefined): ISchoolAccounts {
  return list && list.length ? { status: 'ready', list } : { status: 'failed', list: [] };
}

/**
 * 계정 동일성: 이메일 → 계정 열쇠. 학교 계정 목록의 mail·UPN 어느 쪽과 맞아도 그 계정(id)으로 센다(I3).
 * mine = 내 이메일들(mail·UPN): 나와 같은 계정이면 '#me'
 */
export function accountIdentity(accounts: IAccount[] | undefined, mine: string[] = []): { of: (email: string | undefined) => string; has: (email: string | undefined) => boolean } {
  const by: { [mail: string]: string } = {};
  (accounts || []).forEach((a, i) => {
    const k = a.id ? `id:${a.id}` : `acct:${i}:${lower(a.email)}`;
    [a.email, a.upn].forEach((m) => {
      const e = lower(m);
      if (e && !by[e]) by[e] = k;
    });
  });
  const myMails = mine.map(lower).filter((x) => !!x);
  const myKeys = myMails.map((m) => by[m]).filter((x) => !!x);
  const of = (email: string | undefined): string => {
    const e = lower(email);
    if (!e) return '';
    if (myMails.indexOf(e) >= 0) return '#me';
    const k = by[e];
    if (k && myKeys.indexOf(k) >= 0) return '#me';
    return k || e;
  };
  return { of, has: (email) => !!by[lower(email)] };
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

/** 못 찾은 분을 이름 없이 셀 때 받는 사람 표·결과에 쓰는 이름(이름을 추정하지 않는다) */
export function missingLabel(base: string, i: number, n: number): string {
  return `${base}(계정 못 찾은 같은 이름 선생님${n > 1 ? ` ${i + 1}` : ''})`;
}

/**
 * 기본 이름만 적힌 같은 이름 칸('김영수')을 받을 분들(자동·일괄 알림용: 같은 이름 선생님 모두에게 보내고 끝에 homonymSentNote).
 * 받는 분 = 같은 기본 이름의 학교 계정 모두(accounts: 표시 이름의 괄호를 뗀 이름이 같은 선생님 계정)
 *  ∪ 괄호 이름을 담임 명단·당번 시트·연결표로 아는 계정 ∪ 명단에 기본 이름 + 이메일로 적힌 줄.
 * 같은 계정은 한 번만(계정 목록의 mail·UPN·id로 같은 분, I3·C6).
 * missing = 못 보내는 분:
 *  - 계정 목록을 읽었으면: 같은 기본 이름 계정은 모두 받으므로 비운다. 단 아는 이메일이 학교 계정 목록에 없는 분(떠난 분)은
 *    그 계정으로 보내지 않고 missing에 넣는다(C7).
 *  - 못 읽었으면: 괄호 이름은 아는데 계정을 못 찾은 분. 명단의 기본 이름 + 이메일 줄로 더 찾은 분이 있으면
 *    누가 빠졌는지 알 수 없어 이름 대신 '계정 못 찾은 같은 이름 선생님'으로 수만 센다(missingLabel).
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
  const ready = !!accounts && accounts.length > 0;
  const ident = accountIdentity(accounts);
  const seen: string[] = [];
  const keys: string[] = [];
  const all = names.concat(homerooms.map((h) => h.teacherName), people.map((x) => x.name));
  for (const n of all) for (const p of partsOf(n)) if (p.base === base && p.paren && keys.indexOf(`${base}(${p.paren})`) < 0) keys.push(`${base}(${p.paren})`);
  const gone: string[] = [];
  /** 받는 분 더하기(같은 계정이면 한 번). 계정 목록을 읽었는데 목록에 없는 이메일은 떠난 분 → gone */
  const add = (m: string | undefined, n: string): boolean => {
    const e = lower(m);
    if (!e) return false;
    if (ready && !ident.has(e)) {
      if (gone.indexOf(n) < 0) gone.push(n);
      return false;
    }
    const id = ident.of(e);
    if (seen.indexOf(id) >= 0) return false;
    seen.push(id);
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
  const sameBase = (accounts || []).filter((t) => nameBase(normName(t.displayName || t.name)) === base);
  sameBase.forEach((t) => add(t.email, normName(t.displayName || t.name).trim() || base) && extra++);
  if (ready) {
    // 학교 계정 목록의 같은 기본 이름 계정을 모두 넣었다: 괄호 이름만 아는 분도 그 안에 있다고 본다(C6: 한 분을 두 괄호로 적은 경우 등).
    // 목록에 그 이름 계정이 하나도 없을 때만 괄호 이름을 빠진 분으로
    out.missing = (sameBase.length ? [] : missingKeys).concat(gone);
  } else if (!extra) {
    out.missing = missingKeys;
  } else {
    const short = Math.max(0, missingKeys.length - extra);
    for (let i = 0; i < short; i++) out.missing.push(missingLabel(base, i, short));
  }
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
   * 내 계정으로 확인된 괄호 이름(담임 명단 이메일·당번 시트·연결표·계정 표시 이름의 괄호(명단에 있는 괄호일 때)). 같은 이름 묶음이 아니어도 채운다.
   * 권한 판정에서 괄호 이름만 적힌 항목('김영수(국어)')은 여기에 있을 때만 나(C2)
   */
  confirmed?: string[];
  /** 권한 판정용: 담임 명단·당번 시트·연결표로 다른 계정에 연결된 내 기본 이름의 이름(괄호 이름 또는 기본 이름) */
  others?: string[];
  /** 권한 판정용: 같은 이름 근거가 연결표뿐인 기본 이름(떠난 분의 연결이 남은 경우 등, C4 안내) */
  linkOnly?: string[];
  /** 권한 판정에 쓴 학교 계정 목록 상태(없으면 예전처럼 앱이 아는 자료로만) */
  acct?: AcctStatus;
}

/**
 * 내 이름 정하기. 기본 이름이 같은 이름 묶음에 있으면 이메일로 정한다:
 * (a) 담임 명단에 내 이메일이 있으면 그 줄 이름, (b) 당번 '선생님' 시트 등 화면이 아는 이름+이메일 명단(people),
 * (c) 관리자가 정한 연결표, (d) 계정 표시 이름 자체의 괄호(명단에 있는 괄호일 때).
 * 연결표 이름은 같은 이름 묶음을 만드는 데 쓰지 않는다(명단에서 사라진 연결이 묶음을 계속 만들지 않게, 풀이에만).
 * 모르면 unknown(이름은 기본 이름 그대로, 같은 이름 묶음의 어느 칸과도 같지 않음).
 * strict(권한 판정): 연결표 이름·학교 계정 목록까지 같은 이름 근거로 본다. 계정 목록을 읽었으면(acct 'ready')
 * 목록에 없는 계정(떠난 분)의 연결·이메일은 판정에서 뺀다(C4).
 */
export function resolveMyName(
  me: { displayName: string; mail?: string; userPrincipalName?: string },
  names: string[],
  homerooms: IHomeroomName[] = [],
  links: IHomonymLink[] = [],
  people: INamedMail[] = [],
  strict?: { accounts?: IAccount[]; acct?: AcctStatus }
): IMyName {
  const short = shortName(normName(me.displayName));
  const base = nameBase(short);
  const myMails = [me.mail, me.userPrincipalName].map(lower).filter((x) => !!x);
  const acct: AcctStatus | undefined = strict ? strict.acct || (strict.accounts && strict.accounts.length ? 'ready' : undefined) : undefined;
  const ready = acct === 'ready' && !!strict && !!strict.accounts && strict.accounts.length > 0;
  const ident = accountIdentity(ready ? strict!.accounts : undefined, myMails);
  // 계정 목록을 읽었으면 목록에 없는 계정(떠난 분)의 연결·이메일은 판정에서 뺀다(C4)
  const live = (m: string | undefined): boolean => !ready || ident.of(m) === '#me' || ident.has(m);
  const jLinks = strict ? links.filter((l) => live(l.email)) : links;
  const jHomerooms = strict ? homerooms.map((h) => (h.teacherEmail && !live(h.teacherEmail) ? { teacherName: h.teacherName } : h)) : homerooms;
  const jPeople = strict ? people.map((x) => (x.email && !live(x.email) ? { name: x.name } : x)) : people;
  const all = names.concat(homerooms.map((h) => h.teacherName), people.map((x) => x.name));
  const homonyms = strict
    ? strictHomonyms(all, jLinks, jHomerooms, jPeople, ready ? strict.accounts : undefined, { name: short, mails: myMails })
    : homonymBases(all);
  const found = linkedName(myMails[0] || '', base, jHomerooms, jLinks, jPeople) || (myMails[1] ? linkedName(myMails[1], base, jHomerooms, jLinks, jPeople) : undefined);
  const p = nameParen(me.displayName || '');
  const displayKey = p && nameBase(me.displayName) === base ? `${base}(${p})` : undefined;
  const known = strict ? all.concat(jLinks.map((l) => l.name)) : all;
  const displayKnown = !!displayKey && known.some((n) => splitNameCell(n).indexOf(displayKey) >= 0);
  const confirmed = ((found && found.aliases) || []).slice();
  // 표시 이름의 괄호는 명단에 있는 괄호일 때만 확인된 이름으로(C5: '홍길동(대진고)' 같은 표시 이름이 담임 줄 '홍길동(부장)'을 막지 않게)
  if (displayKey && displayKnown && confirmed.indexOf(displayKey) < 0) confirmed.push(displayKey);
  const extra: Partial<IMyName> = {};
  if (strict) {
    // 다른 계정에 연결된 내 기본 이름의 이름들
    const others: string[] = [];
    const other = (n: string, m: string | undefined): void => {
      if (!lower(m) || nameBase(n) !== base || ident.of(m) === '#me') return;
      const k = nameKey(n);
      if (others.indexOf(k) < 0) others.push(k);
    };
    jHomerooms.forEach((h) => other(h.teacherName, h.teacherEmail));
    jPeople.forEach((x) => other(x.name, x.email));
    jLinks.forEach((l) => other(l.name, l.email));
    const noLinks = strictHomonyms(all, [], jHomerooms, jPeople, ready ? strict.accounts : undefined, { name: short, mails: myMails });
    extra.others = others;
    extra.linkOnly = homonyms.filter((b) => noLinks.indexOf(b) < 0);
    if (acct) extra.acct = acct;
  }
  if (homonyms.indexOf(base) < 0) return { name: short, base: short, unknown: false, homonyms, confirmed, ...extra };
  if (found) return { name: found.name, base: short, unknown: false, via: found.via, homonyms, aliases: found.aliases, confirmed, ...extra };
  if (displayKey && displayKnown) return { name: displayKey, base: short, unknown: false, via: 'display', homonyms, confirmed, ...extra };
  return { name: short, base: short, unknown: true, homonyms, confirmed, ...extra };
}

/**
 * 권한 판정용 같은 이름 기본 이름: 어느 근거로든 둘 이상이면 같은 이름.
 * 시간표·담임 명단·당번표·당번 선생님 시트·연결표 이름에 괄호만 다른 이름이 둘 이상,
 * 또는 담임 명단·당번 시트·연결표·학교 계정 목록(·나)에서 그 기본 이름의 계정이 둘 이상.
 * 계정 수는 계정 기준: 학교 계정 목록의 mail·UPN 어느 쪽과 맞아도 같은 계정(id)으로 센다(I3). me = 나(mail·UPN은 한 계정)
 */
export function strictHomonyms(
  names: string[],
  links: IHomonymLink[] = [],
  homerooms: IHomeroomName[] = [],
  people: INamedMail[] = [],
  accounts?: IAccount[],
  me?: { name: string; mails: string[] }
): string[] {
  const out = homonymBases(names.concat(links.map((l) => l.name)));
  const ident = accountIdentity(accounts, me ? me.mails : []);
  const ids: { [b: string]: string[] } = {};
  const add = (n: string, m: string | undefined): void => {
    const b = nameBase(normName(n));
    const k = ident.of(m);
    if (!b || !k) return;
    const l = ids[b] || (ids[b] = []);
    if (l.indexOf(k) < 0) l.push(k);
  };
  homerooms.forEach((h) => add(h.teacherName, h.teacherEmail));
  people.forEach((x) => add(x.name, x.email));
  links.forEach((x) => add(x.name, x.email));
  (accounts || []).forEach((t) => add(t.displayName || t.name, t.email));
  if (me) me.mails.slice(0, 1).forEach((m) => add(me.name, m));
  Object.keys(ids).forEach((b) => ids[b].length >= 2 && out.indexOf(b) < 0 && out.push(b));
  return out;
}

/** 내 이름들(연결된 괄호 이름이 여럿이면 모두) */
export function myNames(me: IMyName): string[] {
  return me.aliases && me.aliases.length ? me.aliases : [me.name];
}

/**
 * 보기용(오늘 한눈에·내 당번·내 수업·시간표 강조): 이 칸이 내 것인가.
 * - 'mine': 내 칸(같은 이름 묶음이면 괄호까지 같음, 연결된 괄호 이름 어느 것이든)
 * - 'shared': 같은 이름 묶음인데 기본 이름만 적힌 칸 — 놓치지 않게 같은 이름 선생님 모두에게 보이고 옆에 HOMONYM_SHARED_MSG(짧게 HOMONYM_TAG)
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
 * 권한 판정을 못 한 까닭(안내 고르기용).
 * loading = 학교 계정 목록을 읽는 중(읽은 뒤 다시 판정), homonym = 같은 이름 선생님이 있어 누구인지 모름,
 * linkOnly = 같은 이름 근거가 연결표뿐(예전 연결이 남음), paren = 내 계정에 연결된 괄호와 항목의 괄호가 다름(C5),
 * other = 그 이름이 다른 선생님 계정에 연결돼 있음(안내 없이 남의 것),
 * failed = 학교 계정 목록을 읽지 못했는데 괄호 이름 항목이 내 계정으로 확인되지 않음(4회차 C1)
 */
export type DenyWhy = 'loading' | 'failed' | 'homonym' | 'linkOnly' | 'paren' | 'other';

export interface IPermCheck {
  ok: boolean;
  why?: DenyWhy;
  /** paren일 때 내 계정에 연결된 괄호 이름 */
  mine?: string;
  /** cellPermission: 이 판정을 낸 칸 안의 이름(까닭별 안내에 적음, R14U-4) */
  name?: string;
}

/**
 * 권한용(담당자·담임 반·요청 수락처럼 그 사람만 해야 하는 일): 이름만 적힌 항목이 나인가 — 엄격하게.
 * - 괄호 이름 항목('김영수(국어)'): 내 계정이 그 괄호 이름으로 확인됐으면 나. 그 이름이 다른 계정에 연결돼 있으면 남.
 *   내 확인된 괄호 이름이 다르면 닫고 안내(C5). 같은 이름 근거(학교 계정 목록의 같은 기본 이름 계정 둘 이상 포함)가 있으면 닫고 안내(C1).
 *   계정 목록을 읽는 중이면 닫아 둔다(열렸다 닫히지 않게). 그 밖(계정 목록에 나 하나뿐, 또는 목록을 못 읽음)은 이름으로 인정.
 * - 기본 이름만 적힌 항목('김영수'): 같은 이름 근거가 있거나 그 이름이 다른 계정에 연결돼 있으면 불허, 계정 목록을 읽는 중이면 닫아 둔다.
 * 같은 이름 묶음이 아니면 괄호·띄어쓰기·'선생님'을 뗀 이름이 같을 때(첫 낱말 맞추기 같은 느슨한 비교는 하지 않음).
 */
export function permissionCheck(entryName: string, me: IMyName, homonyms: string[] = me.homonyms): IPermCheck {
  const parts = partsOf(entryName);
  if (parts.length !== 1) return { ok: false };
  const base = parts[0].base;
  if (!base || base !== nameBase(me.base)) return { ok: false };
  const conf = me.confirmed || [];
  const others = me.others || [];
  const isHom = homonyms.indexOf(base) >= 0;
  const homWhy: DenyWhy = (me.linkOnly || []).indexOf(base) >= 0 ? 'linkOnly' : 'homonym';
  if (parts[0].paren) {
    const key = `${base}(${parts[0].paren})`;
    if (conf.indexOf(key) >= 0) return { ok: true };
    if (others.indexOf(key) >= 0) return { ok: false, why: 'other' };
    const mine = conf.find((c) => nameBase(c) === base);
    if (mine) return { ok: false, why: 'paren', mine };
    if (isHom) return !me.unknown && myNames(me).some((n) => nameKey(n) === key) ? { ok: true } : { ok: false, why: homWhy };
    if (me.acct === 'loading') return { ok: false, why: 'loading' };
    // 계정 목록을 못 읽었으면 괄호 이름 항목은 내 계정으로 확인된 경우에만(괄호는 학교가 같은 이름이라고 적은 표시, 4회차 C1)
    if (me.acct === 'failed') return { ok: false, why: 'failed' };
    return { ok: true };
  }
  if (isHom || others.some((o) => nameBase(o) === base)) return { ok: false, why: homWhy };
  if (me.acct === 'loading') return { ok: false, why: 'loading' };
  return { ok: true };
}

export function isMeStrict(entryName: string, me: IMyName, homonyms: string[] = me.homonyms): boolean {
  return permissionCheck(entryName, me, homonyms).ok;
}

/**
 * 권한용: 이름이 여럿 적힐 수 있는 칸(수업 교사 칸 '김영수, 박민지' 등)이 나인가 — 이름마다 permissionCheck(13회차 g2, R13C-4).
 * 한 이름이라도 엄격하게 나면 ok. 아니면 읽는 중(loading)을 먼저, 그다음 같은 이름 까닭(homonym·linkOnly·paren·failed), 그 밖은 남(why 없음)
 */
export function cellPermission(cell: string, me: IMyName, homonyms: string[] = me.homonyms): IPermCheck {
  const checks = splitNameCell(cell).map((n): IPermCheck => ({ ...permissionCheck(n, me, homonyms), name: n }));
  const ok = checks.find((c) => c.ok);
  if (ok) return ok;
  return checks.find((c) => c.why === 'loading') || checks.find((c) => !!c.why && c.why !== 'other') || { ok: false };
}

/**
 * 권한용: 이 이름만 적힌 항목이 같은 이름 때문에 판정할 수 없는가 → 안내(denyMessage).
 * 계정 목록을 읽는 중(loading)과 남의 이름(other)은 안내하지 않는다(읽는 중은 waitsForAccounts로 '확인 중')
 */
export function deniedByHomonym(entryName: string, me: IMyName, homonyms: string[] = me.homonyms): boolean {
  const c = permissionCheck(entryName, me, homonyms);
  return !c.ok && (c.why === 'homonym' || c.why === 'linkOnly' || c.why === 'paren' || c.why === 'failed');
}

/** 권한용: 학교 계정 목록을 읽는 중이라 아직 판정하지 않은 항목인가(타일·화면은 '확인 중') */
export function waitsForAccounts(entryName: string, me: IMyName, homonyms: string[] = me.homonyms): boolean {
  return permissionCheck(entryName, me, homonyms).why === 'loading';
}

/** 계정 목록을 읽는 중 안내 */
export const ACCOUNTS_LOADING_MSG = '학교 계정 목록을 확인하는 중입니다. 확인이 끝나면 열립니다.';
/** 계정 목록을 못 읽었을 때 안내 */
export const ACCOUNTS_FAILED_MSG = '학교 계정 목록을 읽지 못해 앱이 아는 명단(담임 명단·연결표)으로만 확인했습니다. 다시 열면 다시 읽습니다.';

/** 계정 목록을 못 읽어 괄호 이름 항목을 확인하지 못했을 때(4회차 C1) */
export const ACCOUNTS_FAILED_DENY_MSG = '학교 계정 목록을 읽지 못해 확인하지 못했습니다. 앱을 다시 열어 주세요.';

/** 괄호 담임 줄 판정을 못 했을 때 관리자가 할 일(한 문장, C1·C8) */
export const HOMONYM_FIX_HOMEROOM = '관리 › 같은 이름 선생님에서 계정을 연결하거나 담임 명단에 이메일을 적어 주세요.';
/** 기본 이름만 적힌 담임 줄: 할 일은 이메일 적기 하나(4회차 C2) */
export const HOMONYM_FIX_HOMEROOM_MAIL = '담임 명단에 이메일을 적어 달라고 관리자에게 알려 주세요.';

/**
 * 판정을 못 한 까닭별 안내(조치 하나씩, C8). what = 'manager'(담당자 목록) | 'homeroom'(담임 명단)
 */
export function denyMessage(c: IPermCheck, entryName: string, what: 'manager' | 'homeroom'): string {
  const where = what === 'homeroom' ? '담임 명단' : '담당자 목록';
  if (c.why === 'loading') return ACCOUNTS_LOADING_MSG;
  if (c.why === 'failed') return ACCOUNTS_FAILED_DENY_MSG;
  if (c.why === 'paren')
    return `${where}의 '${nameKey(entryName)}'${gwaWa(entryName)} 내 계정에 연결된 '${c.mine}'의 괄호가 다릅니다. 같은 분이면 관리자에게 관리 › 같은 이름 선생님에서 '${nameKey(entryName)}'도 내 계정에 연결해 달라고 부탁해 주세요.`;
  if (c.why === 'linkOnly')
    return `관리 › 같은 이름 선생님에 남아 있는 예전 연결 때문에 누구인지 확인하지 못했습니다. 떠난 분의 연결이면 관리자에게 그 연결을 지워 달라고 부탁해 주세요.`;
  if (what === 'homeroom')
    return nameParen(entryName)
      ? `같은 이름 선생님이 있어 누구의 반인지 확인하지 못했습니다. 관리자에게 부탁해 주세요: ${HOMONYM_FIX_HOMEROOM}`
      : `같은 이름 선생님이 있어 누구의 반인지 확인하지 못했습니다. ${HOMONYM_FIX_HOMEROOM_MAIL}`;
  return HOMONYM_DENY_MSG;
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
  extra: { names?: string[]; people?: INamedMail[]; accounts?: IAccount[]; school?: ISchoolAccounts } = {}
): IMyName {
  // 학교 계정 목록: 앱 시작 때 한 번 읽은 것(school)을 모든 권한 판정에 같게 쓴다(I1·I2·C2)
  const school = extra.school;
  const accounts = school ? (school.status === 'ready' ? school.list : undefined) : extra.accounts;
  const acct: AcctStatus | undefined = school ? school.status : accounts && accounts.length ? 'ready' : undefined;
  return resolveMyName(data.me, appTeacherNames(data).concat(extra.names || []), data.homerooms || [], homonymLinks(data.settings), extra.people || [], {
    accounts,
    acct
  });
}

/** 이름 → 계정 찾기에 쓰는 앱 자료(담임 명단·연결표·앱이 아는 이름) */
export function homonymKnown(data: AppNameData): { homerooms: IHomeroomName[]; links: IHomonymLink[]; names: string[] } {
  return { homerooms: data.homerooms || [], links: homonymLinks(data.settings), names: appTeacherNames(data) };
}
