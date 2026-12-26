import { isTestEnv } from './env';

/**
 * 학생 비밀번호 변경 권한(사용자 요청 2026-12-25): 담임이 아닌 선생님도 관리자가 정한 학년·반 학생의 비밀번호를, 정한 기간에만 바꾸게 한다.
 *
 * 실제 권한은 M365(Entra)에 있다. 권한 하나마다 관리 단위(administrative unit)를 하나 만들어 그 반 학생을 넣고,
 * 시작 시각에 그 선생님에게 '그 관리 단위 안에서만' 비밀번호 관리자 역할을 준 뒤 끝나는 시각에 역할과 관리 단위를 지운다.
 * 주고 거두는 일은 실행기(Azure Automation, pwGrantRunbook.ts)가 한다: 아무도 앱을 열지 않아도 끝나는 시각에 거두기 위해서다.
 * 담임 권한(classPassword.ts의 반별 관리 단위)과는 표시(PW_MARK)가 달라 서로 건드리지 않는다.
 *
 * 파일 두 개
 *  - PW_GRANT_FILE('관리자 기록' 폴더, 관리자·담당자만 편집): 권한 목록. 실행기는 마지막으로 고친 분이 관리자일 때만 믿는다
 *  - PW_NOTICE_FILE(앱 설정 폴더, 선생님 누구나 읽음): 지금 쓸 수 있는 권한 안내. 탭을 보일지만 정한다.
 *    누가 이 파일을 고쳐 자기를 넣어도 탭만 보일 뿐, M365 권한이 없어 비밀번호는 바뀌지 않는다
 *
 * 편의 기능 API(키·Claude 커넥터)에는 연결하지 않는다(docs/api-privacy-policy.md).
 */

/** 운영에 열림(2.4.19, 사용자 결정 2026-12-25). false로 되돌리면 운영에서는 탭·관리 화면이 보이지 않고 아무 일도 하지 않는다(테스트 주소에서만 보임) */
export const PW_GRANT_LIVE: boolean = true;
export const pwGrantOpen = (): boolean => PW_GRANT_LIVE || isTestEnv();

/** 'centerFolder.CENTER_FOLDER/…'. guides.ts가 이 파일을 읽어 순환을 피하려고 글로 적는다(시험으로 같은지 확인) */
export const PW_GRANT_NAME = '학생 비밀번호 변경 권한.json';
export const PW_GRANT_FILE = `관리자 기록/${PW_GRANT_NAME}`;
export const PW_NOTICE_FILE = '학생 비밀번호 변경 권한 안내.json';
/** 앱이 만든 임시 권한 관리 단위 표시(설명 앞부분). 담임용 AU_MARK와 앞부분이 겹치면 안 된다 */
export const PW_MARK = '[대진고 편의 기능] 학생 비밀번호 임시 권한';
export const PW_AU_NAME = '학생 비밀번호 임시 권한 ';

/** 한 번에 줄 수 있는 가장 긴 기간(일, 시작하는 날 포함). 실행기도 이보다 길면 주지 않는다 */
export const MAX_DAYS = 31;
export const MAX_TEACHERS = 20;
/** 끝까지 적어도 이만큼은 남아야 한다(초): 실행기가 주고 거둘 틈 */
export const MIN_LEFT = 3600;
/** 끝난 권한을 목록에 남기는 날 수 */
export const KEEP_DAYS = 180;

export interface IPwTeacher {
  name: string;
  email: string;
}
export interface IPwGrant {
  id: string;
  teachers: IPwTeacher[];
  /** '1-3' */
  classes: string[];
  /** 시작·끝(초, epoch). 끝 시각이 되면 쓸 수 없다 */
  from: number;
  until: number;
  why?: string;
  by: string;
  byMail: string;
  at: string;
  /** 끝나기 전에 거두거나 예약을 취소함(초) */
  ended?: number;
  endedBy?: string;
}
export interface IPwGrantFile {
  v: 1;
  grants: IPwGrant[];
  /** 반 → 학생 계정(MS 계정, 저장할 때 명단에서). 실행기가 관리 단위에 넣을 학생 */
  students: { [cls: string]: string[] };
  /** 위 학생을 적은 명단의 학년도(모르면 없음) */
  rosterYear?: number;
  at?: string;
  by?: string;
}
export interface IPwNotice {
  v: 1;
  at?: string;
  grants: { id: string; emails: string[]; classes: string[]; from: number; until: number }[];
}

const low = (s: unknown): string => String(s || '').trim().toLowerCase();
const DAY = 86400;
const KST = 9 * 3600;
export const nowSec = (): number => Math.floor(Date.now() / 1000);

// ---------------------------------------------------------------- 시각(모두 한국 시각으로)

/** 그 시각이 든 날의 0시(한국 시각, 초) */
export const dayStart = (sec: number): number => Math.floor((sec + KST) / DAY) * DAY - KST;
const parts = (sec: number): { y: number; m: number; d: number; w: number; h: number; mi: number } => {
  const x = new Date((sec + KST) * 1000);
  return { y: x.getUTCFullYear(), m: x.getUTCMonth() + 1, d: x.getUTCDate(), w: x.getUTCDay(), h: x.getUTCHours(), mi: x.getUTCMinutes() };
};
const p2 = (n: number): string => String(n).padStart(2, '0');
export const isoDay = (sec: number): string => {
  const p = parts(sec);
  return `${p.y}-${p2(p.m)}-${p2(p.d)}`;
};
export const isoTime = (sec: number): string => {
  const p = parts(sec);
  return `${p2(p.h)}:${p2(p.mi)}`;
};
/** '2026-12-28', '08:00' → 초. 틀린 날짜면 undefined */
export function secOf(day: string, time: string = '00:00'): number | undefined {
  const a = /^(\d{4})-(\d{2})-(\d{2})$/.exec(day);
  const b = /^(\d{2}):(\d{2})$/.exec(time);
  if (!a || !b) return undefined;
  const t = Date.UTC(+a[1], +a[2] - 1, +a[3], +b[1], +b[2]) / 1000 - KST;
  return isoDay(t) === day && isoTime(t) === time ? t : undefined;
}

export type Span = 'd1' | 'd2' | 'w1' | 'm1' | 'custom';
export const SPANS: { key: Span; text: string }[] = [
  { key: 'd1', text: '하루' },
  { key: 'd2', text: '이틀' },
  { key: 'w1', text: '일주일' },
  { key: 'm1', text: '한 달' },
  { key: 'custom', text: '직접 정하기' }
];
/** 기간의 끝(끝나는 날 밤 12시 = 다음 날 0시). 시작하는 날을 하루로 센다. 한 달 = 다음 달 같은 날의 전날까지 */
export function spanEnd(from: number, span: Exclude<Span, 'custom'>): number {
  const s = dayStart(from);
  if (span === 'd1') return s + DAY;
  if (span === 'd2') return s + 2 * DAY;
  if (span === 'w1') return s + 7 * DAY;
  const p = parts(s);
  const last = new Date(Date.UTC(p.y, p.m + 1, 0)).getUTCDate();
  return Date.UTC(p.y, p.m, Math.min(p.d, last)) / 1000 - KST;
}
/** 그 시각이 든 학년도가 끝나는 때(3월 1일 0시): 새 학년도 명단으로 바뀌면 반 학생이 달라지므로 넘길 수 없다 */
export function schoolYearEnd(sec: number): number {
  const p = parts(sec);
  return Date.UTC(p.m >= 3 ? p.y + 1 : p.y, 2, 1) / 1000 - KST;
}

const WEEK = ['일', '월', '화', '수', '목', '금', '토'];
export const dayText = (sec: number): string => {
  const p = parts(sec);
  return `${p.m}월 ${p.d}일(${WEEK[p.w]})`;
};
export function timeText(sec: number): string {
  const p = parts(sec);
  const h = p.h % 12 || 12;
  return `${p.h < 12 ? '오전' : '오후'} ${h}시${p.mi ? ` ${p.mi}분` : ''}`;
}
/** 끝 시각: 0시면 '전날 밤 12시' */
export const untilText = (until: number): string => (dayStart(until) === until ? `${dayText(until - 1)} 밤 12시` : `${dayText(until)} ${timeText(until)}`);
export const fromText = (from: number): string => `${dayText(from)} ${timeText(from)}`;

// ---------------------------------------------------------------- 반

export const clsKey = (g: number, c: number): string => `${g}-${c}`;
const clsNum = (k: string): number => {
  const m = /^(\d)-(\d{1,2})$/.exec(k);
  return m ? +m[1] * 100 + +m[2] : 0;
};
export const sortClasses = (l: string[]): string[] => Array.from(new Set(l.filter((k) => clsNum(k) > 0))).sort((a, b) => clsNum(a) - clsNum(b));
/** '1학년 전체, 2학년 1반~3반·5반'. all = 학교의 모든 반 */
export function classesText(list: string[], all: string[]): string {
  const l = sortClasses(list);
  const a = sortClasses(all);
  if (!l.length) return '고른 반 없음';
  const has = (k: string): boolean => l.indexOf(k) >= 0;
  if (a.length && a.every(has)) return '전체 학년';
  return Array.from(new Set(l.map((k) => k.charAt(0))))
    .map((g) => {
      const mine = l.filter((k) => k.charAt(0) === g).map((k) => clsNum(k) % 100);
      const every = a.filter((k) => k.charAt(0) === g);
      if (every.length > 1 && every.every(has)) return `${g}학년 전체`;
      const runs: string[] = [];
      for (let i = 0; i < mine.length; ) {
        let j = i;
        while (j + 1 < mine.length && mine[j + 1] === mine[j] + 1) j++;
        if (j - i >= 2) runs.push(`${mine[i]}반~${mine[j]}반`);
        else for (let k = i; k <= j; k++) runs.push(`${mine[k]}반`);
        i = j + 1;
      }
      return `${g}학년 ${runs.join('·')}`;
    })
    .join(', ');
}

// ---------------------------------------------------------------- 권한 목록

export type GrantState = 'on' | 'wait' | 'over' | 'ended' | 'cancelled';
export function grantState(g: Pick<IPwGrant, 'from' | 'until' | 'ended'>, now: number): GrantState {
  if (g.ended) return g.ended < g.from ? 'cancelled' : 'ended';
  if (now >= g.until) return 'over';
  return now >= g.from ? 'on' : 'wait';
}
export const isLive = (g: Pick<IPwGrant, 'from' | 'until' | 'ended'>, now: number): boolean => {
  const s = grantState(g, now);
  return s === 'on' || s === 'wait';
};
/** 남은 날(끝나는 날 포함): 오늘 끝나면 0 */
export const daysLeft = (until: number, now: number): number => Math.round((dayStart(until - 1) - dayStart(now)) / DAY);

const cleanMail = (x: unknown): string => {
  const m = low(x);
  return /^[^@\s]+@[^@\s]+$/.test(m) ? m : '';
};
const isSec = (x: unknown): x is number => typeof x === 'number' && isFinite(x) && x > 0 && Math.floor(x) === x;

function cleanGrant(x: unknown): IPwGrant | undefined {
  const g = (x && typeof x === 'object' ? x : {}) as Partial<IPwGrant>;
  if (!/^[a-z0-9]{6,20}$/.test(String(g.id || '')) || !isSec(g.from) || !isSec(g.until) || g.until <= g.from) return undefined;
  const teachers = (Array.isArray(g.teachers) ? g.teachers : []).map((t) => ({ name: String((t && t.name) || ''), email: cleanMail(t && t.email) })).filter((t) => !!t.email);
  const classes = sortClasses((Array.isArray(g.classes) ? g.classes : []).map(String));
  if (!teachers.length || !classes.length) return undefined;
  return {
    id: String(g.id),
    teachers,
    classes,
    from: g.from,
    until: g.until,
    ...(g.why ? { why: String(g.why) } : {}),
    by: String(g.by || ''),
    byMail: cleanMail(g.byMail),
    at: String(g.at || ''),
    ...(isSec(g.ended) ? { ended: g.ended, endedBy: String(g.endedBy || '') } : {})
  };
}
export function cleanGrantFile(x: unknown): IPwGrantFile {
  const f = (x && typeof x === 'object' ? x : {}) as Partial<IPwGrantFile>;
  const seen: { [id: string]: boolean } = {};
  const grants: IPwGrant[] = [];
  (Array.isArray(f.grants) ? f.grants : []).forEach((g) => {
    const c = cleanGrant(g);
    if (!c || seen[c.id]) return;
    seen[c.id] = true;
    grants.push(c);
  });
  const students: { [k: string]: string[] } = {};
  if (f.students && typeof f.students === 'object')
    Object.keys(f.students).forEach((k) => {
      const l = f.students![k];
      if (clsNum(k) && Array.isArray(l)) students[k] = l.map(cleanMail).filter((m) => !!m);
    });
  return { v: 1, grants, students, ...(isSec(f.rosterYear) ? { rosterYear: f.rosterYear } : {}), ...(f.at ? { at: String(f.at) } : {}), ...(f.by ? { by: String(f.by) } : {}) };
}

/** 저장 전 확인(고칠 점 하나, 없으면 undefined) */
export function grantProblem(g: Pick<IPwGrant, 'teachers' | 'classes' | 'from' | 'until'>, now: number, isStudent: (mail: string) => boolean): string | undefined {
  if (!g.teachers.length) return '선생님을 한 분 이상 골라 주세요.';
  if (g.teachers.length > MAX_TEACHERS) return `한 번에 ${MAX_TEACHERS}분까지 고를 수 있습니다.`;
  const bare = g.teachers.filter((t) => !cleanMail(t.email));
  if (bare.length) return `${bare.map((t) => t.name).join(', ')} 선생님은 이메일이 없어 권한을 줄 수 없습니다. 목록에서 다시 골라 주세요.`;
  const st = g.teachers.filter((t) => isStudent(t.email));
  if (st.length) return `${st.map((t) => t.name).join(', ')}: 학생 계정에는 권한을 줄 수 없습니다.`;
  if (!g.classes.length) return '반을 하나 이상 골라 주세요.';
  if (!isSec(g.from) || !isSec(g.until)) return '시작과 끝 날짜를 확인해 주세요.';
  if (g.until <= g.from) return '끝나는 날이 시작보다 빠릅니다.';
  if (g.until - Math.max(now, g.from) < MIN_LEFT) return '끝나는 시각까지 한 시간도 남지 않습니다. 기간을 늘려 주세요.';
  if (Math.round((g.until - dayStart(g.from)) / DAY) > MAX_DAYS) return `한 번에 ${MAX_DAYS}일까지 줄 수 있습니다. 더 필요하면 끝날 무렵에 새로 주세요.`;
  if (g.until > schoolYearEnd(Math.max(now, g.from))) return '3월 1일을 넘길 수 없습니다(새 학년도에는 반 학생이 바뀝니다). 2월 말까지로 정해 주세요.';
  return undefined;
}

export const newGrantId = (rand: () => number = Math.random): string => {
  const c = 'abcdefghjkmnpqrstuvwxyz23456789';
  let s = '';
  for (let i = 0; i < 10; i++) s += c.charAt(Math.floor(rand() * c.length));
  return s;
};

/** 목록에 얹기(같은 id는 바꾸기)·오래 전에 끝난 것 빼기 */
export function putGrant(f: IPwGrantFile, g: IPwGrant, now: number): IPwGrantFile {
  const keep = f.grants.filter((x) => x.id !== g.id && (isLive(x, now) || (x.ended || x.until) > now - KEEP_DAYS * DAY));
  return { ...f, grants: [g].concat(keep) };
}

/** 남은 권한이 걸린 반의 학생 계정만 파일에 둔다. 계정이 없거나 이름으로 짐작한 계정은 넣지 않는다 */
export function studentsFor(grants: IPwGrant[], roster: { grade: number; cls: number; email?: string }[], now: number): { [cls: string]: string[] } {
  const want: { [k: string]: string[] } = {};
  grants.filter((g) => isLive(g, now)).forEach((g) => g.classes.forEach((k) => (want[k] = want[k] || [])));
  roster.forEach((s) => {
    const k = clsKey(s.grade, s.cls);
    const m = cleanMail(s.email);
    if (want[k] && m && want[k].indexOf(m) < 0) want[k].push(m);
  });
  Object.keys(want).forEach((k) => want[k].sort());
  return want;
}

/** 남은 권한을 준 뒤에 학생 명단이 다른 학년도 것으로 바뀌었는가('1-3'이 이제 다른 학생들) */
export const rosterMoved = (f: IPwGrantFile, year: number | undefined, now: number): boolean =>
  f.rosterYear !== undefined && year !== undefined && f.rosterYear !== year && f.grants.some((g) => isLive(g, now));

/**
 * 저장할 학생 목록(old = 저장하기 전 파일). 명단을 못 읽었거나 명단 학년도가 바뀌었으면 새로 적지 않고 파일에 있던 학생을 그대로 둔다:
 * 권한 하나를 거둘 때 다른 선생님의 학생이 비워지거나, 새 학년도 같은 반 학생으로 바뀌지 않게.
 * untrusted: 관리자가 아닌 분이 고친 파일이라 적힌 학생도 믿지 않음(그때는 비워 둠)
 */
export function keepStudents(
  old: IPwGrantFile,
  grants: IPwGrant[],
  roster: { grade: number; cls: number; email?: string }[],
  now: number,
  year?: number,
  untrusted?: boolean
): Pick<IPwGrantFile, 'students' | 'rosterYear'> {
  const hold = !roster.length || rosterMoved(old, year, now);
  const students = studentsFor(grants, hold ? [] : roster, now);
  if (hold && !untrusted) Object.keys(students).forEach((k) => (students[k] = old.students[k] || []));
  const y = hold || year === undefined ? old.rosterYear : year;
  return { students, ...(y !== undefined ? { rosterYear: y } : {}) };
}

// ---------------------------------------------------------------- 선생님 화면(안내 파일)

/** 테스트 주소에서 실행기 대신 앱이 만드는 안내(실제 권한은 주지 않음) */
export function noticeOf(f: IPwGrantFile, now: number, at: string): IPwNotice {
  return {
    v: 1,
    at,
    grants: f.grants.filter((g) => isLive(g, now)).map((g) => ({ id: g.id, emails: g.teachers.map((t) => t.email), classes: g.classes, from: g.from, until: g.until }))
  };
}
export interface IMyGrant {
  id: string;
  classes: string[];
  from: number;
  until: number;
}
/** 지금 내가 쓸 수 있는 권한(끝나는 때가 늦은 것부터) */
export function myGrants(n: unknown, mails: (string | undefined)[], now: number): IMyGrant[] {
  const me = mails.map(cleanMail).filter((m) => !!m);
  const list = (n && typeof n === 'object' && Array.isArray((n as IPwNotice).grants) ? (n as IPwNotice).grants : []) as Partial<IPwNotice['grants'][0]>[];
  return list
    .filter((g) => !!g && isSec(g.from) && isSec(g.until) && now >= g.from && now < g.until && Array.isArray(g.emails) && g.emails.some((e) => me.indexOf(low(e)) >= 0))
    .map((g) => ({ id: String(g.id || ''), classes: sortClasses((Array.isArray(g.classes) ? g.classes : []).map(String)), from: g.from!, until: g.until! }))
    .filter((g) => g.classes.length > 0)
    .sort((a, b) => b.until - a.until);
}

/** 사용 기록에 남기는 글: 반 전체면 '1-3 모두', 아니면 학번. 이름·비밀번호는 적지 않는다 */
export function auditDetail(grantIds: string[], done: { cls: string; sid: string }[], classSize: { [cls: string]: number }, failed: number): string {
  const by: { [k: string]: string[] } = {};
  done.forEach((d) => (by[d.cls] = by[d.cls] || []).push(d.sid));
  const t = sortClasses(Object.keys(by)).map((k) => (classSize[k] > 1 && by[k].length >= classSize[k] ? `${k} 모두(${by[k].length}명)` : by[k].sort().join(' ')));
  return `권한 ${grantIds.join(',')}: ${t.join(', ') || '없음'}${failed ? ` / 실패 ${failed}` : ''}`;
}
export const PW_AUDIT_ACTION = '학생 비밀번호 바꿈(받은 권한)';
/** 이 권한으로 바꾼 기록만 */
export const auditOfGrant = <T extends { action: string; detail?: string }>(list: T[], id: string): T[] =>
  list.filter((e) => {
    const m = /^권한 ([a-z0-9,]+):/.exec(String(e.detail || ''));
    return e.action === PW_AUDIT_ACTION && !!m && m[1].split(',').indexOf(id) >= 0;
  });
/** 권한이 걸친 달('YYYY-MM') */
export function monthsOf(g: Pick<IPwGrant, 'from' | 'until'>, now: number): string[] {
  const out: string[] = [];
  const end = Math.min(g.until, now);
  for (let t = g.from; ; t += 20 * DAY) {
    const m = isoDay(Math.min(t, Math.max(end, g.from))).slice(0, 7);
    if (out.indexOf(m) < 0) out.push(m);
    if (t >= end) break;
  }
  return out;
}
