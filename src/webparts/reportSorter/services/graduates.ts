import { ICUser } from './m365Center';
import { isStudentUpn } from './studentAccounts';
import { nameOf, studentPrefix } from './enrollAccounts';
import { CENTER_FOLDER } from './centerFolder';
import { GRAD_FILE } from './graphRunbook';

/**
 * ③ 졸업생 계정 정리(2026-12-12 사용자: "졸업생 알아서 삭제하도록. 삭제 전에 학생들 명단이 맞는지는 내가 반드시 확인").
 * 후보 = 학생 계정 모양이면서 주소 앞자리(26_ 등)가 지금 학생 계정 앞자리보다 오래된 계정(학년 전환 때 주소가 바뀌지 않은 졸업생).
 * 관리자가 후보를 하나씩 확인해 승인한 명단만 '관리자 기록/졸업생 계정 정리.json'에 저장 → 실행기가 막는 날에 로그인 막기·라이선스 회수,
 * 지우는 날에 삭제(30일 안 되살리기 가능). 지우기 전까지 명단에서 빼거나 묶음을 취소할 수 있다.
 */

export const GRAD_PATH = `${CENTER_FOLDER}/${GRAD_FILE}`;
export const GRAD_MAX = 600;
/** 막은 뒤 지우기까지 기본 날 수 */
export const GRAD_DELETE_AFTER = 30;

export interface IGradUser {
  id: string;
  upn: string;
  name: string;
}
export interface IGradBatch {
  id: string;
  approvedBy: string;
  approvedByMail: string;
  approvedAt: string;
  /** YYYY-MM-DD(한국 날짜): 이날부터 막기·라이선스 회수 */
  blockOn: string;
  /** YYYY-MM-DD: 이날부터 삭제 */
  deleteOn: string;
  users: IGradUser[];
  /** 승인 뒤 명단에서 뺀 계정 id */
  removed: string[];
  cancelled?: boolean;
  cancelledBy?: string;
  cancelledAt?: string;
}
export interface IGradFile {
  v: 1;
  batches: IGradBatch[];
}

/** 실행기 결과 한 계정 */
export interface IGradState {
  upn?: string;
  batch?: string;
  blockedAt?: string;
  licAt?: string;
  deletedAt?: string;
  goneAt?: string;
  error?: string;
}

export interface IGradCandidate {
  user: ICUser;
  prefix: string;
  /** 바로 앞 학년도 앞자리의 3학년 계정(졸업생일 가능성이 큼, 처음부터 고름) */
  likely: boolean;
  /** 지금 명단의 학생 계정과 같은 주소(재학생, 고를 수 없음) */
  inRoster: boolean;
  /** 지금 명단에 같은 이름 학생이 있음(재학생일 수 있어 기본 해제) */
  nameInRoster: boolean;
  /** 이미 승인된 묶음에 있음 */
  inBatch?: string;
}

const lower = (s?: unknown): string => String(s || '').trim().toLowerCase();
const DAY = /^\d{4}-\d{2}-\d{2}$/;

export function cleanGradFile(x: unknown): IGradFile {
  const o = (x && typeof x === 'object' ? x : {}) as Partial<IGradFile>;
  const batches = (Array.isArray(o.batches) ? o.batches : [])
    .filter((b) => b && typeof b === 'object' && DAY.test(String(b.blockOn)) && DAY.test(String(b.deleteOn)) && Array.isArray(b.users))
    .map((b) => ({
      ...b,
      id: String(b.id || ''),
      users: b.users.filter((u) => u && /^[0-9a-f-]{36}$/i.test(String(u.id))).map((u) => ({ id: String(u.id), upn: lower(u.upn), name: String(u.name || '') })),
      removed: Array.isArray(b.removed) ? b.removed.map(String) : []
    }));
  return { v: 1, batches };
}

/** 한국 날짜(YYYY-MM-DD) */
export function kstDay(ms: number, addDays: number = 0): string {
  return new Date(ms + 9 * 3600e3 + addDays * 86400e3).toISOString().slice(0, 10);
}

const finished = (s?: IGradState): boolean => !!(s && (s.deletedAt || s.goneAt));

/** 아직 진행 중인(취소 안 됨·명단에서 안 뺌·아직 안 지움) 묶음 계정 id → 묶음 id */
export function activeGradIds(f: IGradFile, states: { [id: string]: IGradState } = {}): { [id: string]: string } {
  const out: { [id: string]: string } = {};
  f.batches.forEach((b) => {
    if (b.cancelled) return;
    b.users.forEach((u) => b.removed.indexOf(u.id) < 0 && !finished(states[u.id]) && !out[u.id] && (out[u.id] = b.id));
  });
  return out;
}

/**
 * 졸업생을 가를 지금 앞자리. studentPrefix와 같지만, 다음 학년도 앞자리 계정이 올해 것보다 많으면(2월에 학생 계정 학년 전환을 마침)
 * 달력이 아직 올해여도 그 앞자리로 본다(R2H-3: 3월 1일 전에는 졸업생이 한 명도 안 찾아졌음).
 * 3월 전 전입생 계정은 올해 앞자리로 만들어야 하므로 studentPrefix는 그대로 둔다
 */
function gradPrefix(users: ICUser[], year: number): string {
  const two = (y: number): string => String(y % 100).padStart(2, '0');
  const count = (p: string): number =>
    users.filter((u) => u.accountEnabled !== false && isStudentUpn(u.userPrincipalName) && lower(u.userPrincipalName).indexOf(`${p}_`) === 0).length;
  return count(two(year + 1)) > count(two(year)) ? two(year + 1) : studentPrefix(users, year);
}

/** 졸업생 후보(앞자리가 지금보다 오래된 학생 계정) */
export function gradCandidates(
  users: ICUser[],
  year: number,
  rosterNames: string[],
  f: IGradFile,
  rosterMails: string[] = [],
  states: { [id: string]: IGradState } = {}
): { prefix: string; list: IGradCandidate[] } {
  const cur = gradPrefix(users, year);
  const mails: { [m: string]: boolean } = {};
  rosterMails.forEach((m) => m && (mails[lower(m)] = true));
  const names: { [n: string]: boolean } = {};
  rosterNames.forEach((n) => {
    const k = nameOf(n);
    if (k) names[k] = true;
  });
  const active = activeGradIds(f, states);
  const list: IGradCandidate[] = [];
  // '00' 아래 앞자리는 없다('-1'을 만들지 않음, E-44)
  const prevPrefix = cur === '00' ? '' : String(Number(cur) - 1).padStart(2, '0');
  if (!/^\d{2}$/.test(cur)) return { prefix: cur, list };
  users.forEach((u) => {
    if (u.onPremisesSyncEnabled || !isStudentUpn(u.userPrincipalName)) return;
    const m = /^(\d{2})_(\d)\d{2,4}@/.exec(lower(u.userPrincipalName));
    if (!m || Number(m[1]) >= Number(cur)) return;
    if (states[u.id] && finished(states[u.id])) return;
    list.push({
      user: u,
      prefix: m[1],
      likely: !!prevPrefix && m[1] === prevPrefix && m[2] === '3',
      inRoster: !!mails[lower(u.userPrincipalName)] || !!(u.mail && mails[lower(u.mail)]),
      nameInRoster: !!names[nameOf(u.displayName)],
      inBatch: active[u.id]
    });
  });
  list.sort((a, b) => (a.prefix < b.prefix ? -1 : a.prefix > b.prefix ? 1 : lower(a.user.userPrincipalName) < lower(b.user.userPrincipalName) ? -1 : 1));
  return { prefix: cur, list };
}

export function gradDateProblem(blockOn: string, deleteOn: string, today: string): string | undefined {
  if (!DAY.test(blockOn) || !DAY.test(deleteOn)) return '날짜를 골라 주세요.';
  if (blockOn < today) return '막는 날은 오늘이나 그 뒤여야 합니다.';
  if (deleteOn < blockOn) return '지우는 날은 막는 날과 같거나 뒤여야 합니다.';
  if (deleteOn < kstDay(Date.parse(`${blockOn}T00:00:00Z`) - 9 * 3600e3, 7)) return '막은 뒤 7일 이상 지나서 지우게 해 주세요(그사이 잘못 고른 계정을 찾을 수 있게).';
  return undefined;
}

/** 새 묶음 더하기 */
export function addGradBatch(f: IGradFile, b: Omit<IGradBatch, 'removed'>, states: { [id: string]: IGradState } = {}): IGradFile {
  const active = activeGradIds(f, states);
  const users = b.users.filter((u) => !active[u.id]);
  if (!users.length) throw new Error('고른 계정이 모두 이미 정리 명단에 있습니다.');
  const total = Object.keys(active).length + users.length;
  if (total > GRAD_MAX) throw new Error(`정리 명단은 모두 ${GRAD_MAX}명까지입니다.`);
  return { v: 1, batches: f.batches.concat([{ ...b, users, removed: [] }]) };
}

/** 지우기 전 계정 하나 빼기 */
export function removeFromBatch(f: IGradFile, batchId: string, userId: string): IGradFile {
  return { v: 1, batches: f.batches.map((b) => (b.id === batchId && b.removed.indexOf(userId) < 0 ? { ...b, removed: b.removed.concat([userId]) } : b)) };
}

export function cancelBatch(f: IGradFile, batchId: string, by: string, at: string): IGradFile {
  return { v: 1, batches: f.batches.map((b) => (b.id === batchId ? { ...b, cancelled: true, cancelledBy: by, cancelledAt: at } : b)) };
}

/** 계정 상태 글 */
export function gradStateText(b: IGradBatch, s: IGradState | undefined, today: string): string {
  if (s && s.deletedAt) return `지움(${s.deletedAt.slice(0, 10)}, 30일 안 되살리기 가능)`;
  if (s && s.goneAt) return '이미 없음';
  if (s && s.error) return `멈춤: ${gradErrorText(s.error)}`;
  if (s && s.blockedAt) {
    // 실제로 막은 날에서 7일 지나야 지움
    const t = Date.parse(s.blockedAt);
    const from = isFinite(t) ? kstDay(t, 7) : b.deleteOn;
    return `막음 → ${from > b.deleteOn ? from : b.deleteOn} 지움 예정`;
  }
  if (today < b.blockOn) return `${b.blockOn} 막기 예정`;
  return '다음 실행 때 막음';
}

export function gradErrorText(e: string): string {
  if (/address changed/.test(e)) return '승인 뒤 계정 주소가 바뀌어 건드리지 않음';
  if (/not a student/.test(e)) return '학생 계정 모양이 아님';
  if (/admin role/.test(e)) return '관리자 역할이 있는 계정';
  if (/synced/.test(e)) return '학교 서버 동기화 계정';
  if (/app admin or manager/.test(e)) return '앱 관리자·담당자 계정';
  if (/calendar has no events/.test(e)) return '학사력에 일정이 하나도 없어 예전 파일을 그대로 둠';
  if (/re-enabled/.test(e)) return '막은 뒤 누가 로그인을 다시 풀어 멈춤(확인 뒤 명단에서 빼거나 다시 막기)';
  if (/over the limit/.test(e)) return '명단이 너무 많아 이번엔 건너뜀';
  return e.slice(0, 120);
}
