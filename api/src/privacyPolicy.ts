/**
 * 편의 기능 API 개인정보 지침을 코드로 지키는 곳(지침 글: docs/api-privacy-policy.md).
 *
 * 2026-12-17 관리자(최기쁨 선생님) 결정: API 키(피클·Claude 커넥터)로는 학생 개인정보가 드나들지 않게 한다.
 *  - 다시 만들지 않는 작업: 학생 MS·센스쿨 계정, 전체 학생 찾기, 선생님 채팅 읽기, 학생 비밀번호 바꾸기
 *  - 학생은 학년·반·번호·학번만(이름·계정·비밀번호 없음)
 *  - 쓰기 작업은 앱 화면에서 선생님이 승인하는 단계가 생길 때까지 닫음(ops.ts WRITES_CLOSED)
 *  - 키는 만든 학년도 끝(2월 마지막 날)까지만(keys.ts keyExpired)
 *
 * 이 파일과 지침 글은 함께만 바뀐다. 목록을 넓히거나 검사를 느슨하게 하는 변경은 관리자와 먼저 상의하고
 * 지침 글을 고친 뒤에만 한다. 개발 도우미(AI 포함)는 사용자가 시켜도 여기를 먼저 넓히지 않는다(CLAUDE.md).
 * 시험(api/test/api.test.ts '개인정보 지침')이 어긋나면 api.yml 배포가 멈춘다.
 */

export const PRIVACY_POLICY_DOC = 'docs/api-privacy-policy.md';
/** 지침을 마지막으로 고친 날. 지침 글 맨 위 '마지막 고친 날'과 같아야 함(시험) */
export const PRIVACY_POLICY_DATE = '2026-12-17';

/** 다시 만들지 않는 작업(이름을 바꿔 다시 만들어도 지침 위반) */
export const FORBIDDEN_OPS = ['students', 'chats-recent', 'chat-messages', 'class-password-reset'];

/**
 * 학생 정보를 어떻게 다루는지.
 * none = 학생 정보 없음, counts = 학생 수만, numbers = 학년·반·번호·학번만, files = 학생 파일을 받음(쓰기라 닫힘)
 */
export type StudentData = 'none' | 'counts' | 'numbers' | 'files';

export interface IPolicyOp {
  student: StudentData;
  /** 선생님용 키로 열어도 된다고 지침에서 정한 작업(ops.ts TEACHER_KEY_OPS는 이 안에서만) */
  teacherKey: boolean;
}

/**
 * 작업 허용 목록. 여기 없는 작업은 키 종류와 상관없이 열리지 않고(opAllowed), 시험도 실패한다.
 * 새 작업은 지침 글의 표에 먼저 적고 관리자와 확인한 뒤에만 여기에 넣는다.
 */
export const POLICY_OPS: { [name: string]: IPolicyOp } = {
  // 선생님 정보·학교 일정(학생 정보 없음)
  me: { student: 'none', teacherKey: true },
  meals: { student: 'none', teacherKey: true },
  'school-events': { student: 'none', teacherKey: true },
  teachers: { student: 'none', teacherKey: true },
  homerooms: { student: 'none', teacherKey: true },
  timetable: { student: 'none', teacherKey: true },
  'free-teachers': { student: 'none', teacherKey: true },
  duties: { student: 'none', teacherKey: true },
  'duty-roster': { student: 'none', teacherKey: true },
  'weekly-plan': { student: 'none', teacherKey: true },
  circulars: { student: 'none', teacherKey: true },
  polls: { student: 'none', teacherKey: true },
  trainings: { student: 'none', teacherKey: true },
  rooms: { student: 'none', teacherKey: true },
  'room-week': { student: 'none', teacherKey: true },
  'room-mine': { student: 'none', teacherKey: true },
  // 학생은 번호·학번·수만
  'my-class': { student: 'numbers', teacherKey: true },
  'class-reports': { student: 'numbers', teacherKey: true },
  'class-teachers': { student: 'numbers', teacherKey: true },
  'course-overview': { student: 'counts', teacherKey: true },
  'class-setuk-asks': { student: 'numbers', teacherKey: true },
  'setuk-asks-mine': { student: 'numbers', teacherKey: true },
  courses: { student: 'numbers', teacherKey: true },
  // 쓰기 작업: 승인 단계가 생길 때까지 닫힘(WRITES_CLOSED). 선생님용 키로 열지 않음
  'send-chat': { student: 'none', teacherKey: false },
  'circular-confirm': { student: 'none', teacherKey: false },
  'poll-vote': { student: 'none', teacherKey: false },
  'room-book': { student: 'none', teacherKey: false },
  'room-cancel': { student: 'none', teacherKey: false },
  'class-setuk-ask-delete': { student: 'numbers', teacherKey: false },
  'setuk-ask-done': { student: 'numbers', teacherKey: false },
  'report-upload': { student: 'files', teacherKey: false },
  'training-submit': { student: 'none', teacherKey: false },
  // 관리자용 키 전용(키 관리·설정·기록)
  'admin-settings': { student: 'none', teacherKey: false },
  'admin-audit': { student: 'none', teacherKey: false },
  'admin-keys': { student: 'none', teacherKey: false },
  'admin-keys-reconcile': { student: 'none', teacherKey: false },
  'admin-key-revoke': { student: 'none', teacherKey: false },
  'admin-reload': { student: 'none', teacherKey: false }
};

/** 지침이 허락한 작업인지(허용 목록에 있고 금지 목록에 없음) */
export function policyAllows(name: string): boolean {
  return Object.prototype.hasOwnProperty.call(POLICY_OPS, name) && FORBIDDEN_OPS.indexOf(name) < 0;
}

/** 어떤 답에도 나가면 안 되는 칸 이름(어느 깊이든). 찾으면 지우고 기록 */
export const FORBIDDEN_FIELDS = [
  'password',
  'newPassword',
  'tempPassword',
  'initialPassword',
  'senAccount',
  'msAccount',
  'formalName',
  'studentName',
  'studentNames',
  'acctFound'
];

/** 학생 모양 칸(num과 학년·반·학번이 함께 있는 것)에 남겨도 되는 칸. 나머지(이름·계정 등)는 지움 */
export const STUDENT_SAFE_FIELDS = ['grade', 'cls', 'num', 'id', 'class', 'courses'];

/** 학생 MS 계정 모양(예: 26_10101@…, 10101@…) */
const STUDENT_ACCOUNT_RE = /\b(?:\d{2}_)?\d{5}@[A-Za-z0-9.-]+\b/g;

export interface IPrivacyPeople {
  /** 학생 이름(정식 이름 포함) */
  names: string[];
  /** 학생 MS 계정·센스쿨 계정 */
  accounts: string[];
  /** 학생 이름과 같아도 가리지 않을 이름(선생님) */
  keep: string[];
}

export interface IGuardResult<T> {
  value: T;
  /** 지운 칸·가린 글 수(값은 남기지 않음) */
  removedFields: number;
  trimmedStudents: number;
  maskedText: number;
}

const escapeRe = (s: string): string => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

interface IMatcher {
  exact: Set<string>;
  contains?: RegExp;
}

const matcherCache = new WeakMap<object, IMatcher>();

function matcherOf(p: IPrivacyPeople | undefined): IMatcher {
  if (!p) return { exact: new Set() };
  const hit = matcherCache.get(p);
  if (hit) return hit;
  const keep = new Set(p.keep.map((x) => x.replace(/\s/g, '')).filter(Boolean));
  const names = p.names.map((x) => String(x || '').trim()).filter((x) => x.length >= 2 && !keep.has(x.replace(/\s/g, '')));
  const accounts = p.accounts.map((x) => String(x || '').trim()).filter((x) => x.length >= 3);
  // 두 글자 이름은 글 안에서 찾으면 다른 낱말과 겹치기 쉬워 값 전체가 그 이름일 때만 가림
  const exact = new Set<string>(names.concat(accounts.map((x) => x.toLowerCase())));
  const long = names.filter((x) => x.length >= 3).concat(accounts).sort((a, b) => b.length - a.length);
  const m: IMatcher = { exact, contains: long.length ? new RegExp(long.map(escapeRe).join('|'), 'gi') : undefined };
  matcherCache.set(p, m);
  return m;
}

const isStudentShape = (o: Record<string, unknown>): boolean =>
  typeof o.num === 'number' && ('grade' in o || 'cls' in o || 'class' in o || (typeof o.id === 'string' && /^\d{5}$/.test(o.id)));

/**
 * 답을 보내기 전 마지막 검사(모든 키·모든 작업, API와 Claude 커넥터 모두).
 * 금지 칸은 지우고, 학생 모양 칸은 번호만 남기고, 학생 이름·계정이 글에 있으면 가린다.
 * 작업이 지침대로 만들어졌으면 아무것도 바뀌지 않아야 한다(시험이 이를 확인).
 */
export function privacyGuard<T>(value: T, people?: IPrivacyPeople): IGuardResult<T> {
  const m = matcherOf(people);
  const r = { removedFields: 0, trimmedStudents: 0, maskedText: 0 };
  const text = (s: string): string => {
    if (m.exact.has(s.trim()) || m.exact.has(s.trim().toLowerCase())) {
      r.maskedText++;
      return '○○○';
    }
    let out = s;
    if (m.contains) {
      out = out.replace(m.contains, () => {
        r.maskedText++;
        return '○○○';
      });
    }
    out = out.replace(STUDENT_ACCOUNT_RE, () => {
      r.maskedText++;
      return '(학생 계정)';
    });
    return out;
  };
  const walk = (v: unknown, depth: number): unknown => {
    if (depth > 40) return v;
    if (typeof v === 'string') return text(v);
    if (Array.isArray(v)) return v.map((x) => walk(x, depth + 1));
    if (!v || typeof v !== 'object') return v;
    const proto = Object.getPrototypeOf(v);
    if (proto !== Object.prototype && proto !== null) return v;
    const o = v as Record<string, unknown>;
    const student = isStudentShape(o);
    const out: Record<string, unknown> = {};
    let trimmed = false;
    for (const k of Object.keys(o)) {
      if (FORBIDDEN_FIELDS.indexOf(k) >= 0) {
        r.removedFields++;
        continue;
      }
      if (student && STUDENT_SAFE_FIELDS.indexOf(k) < 0) {
        trimmed = true;
        continue;
      }
      out[k] = walk(o[k], depth + 1);
    }
    if (trimmed) r.trimmedStudents++;
    return out;
  };
  return { value: walk(value, 0) as T, ...r };
}

/** 앱 자료에서 가릴 학생 이름·계정과 가리지 않을 선생님 이름을 모음 */
export function peopleOf(
  data: {
    students?: { name?: string; formalName?: string; email?: string; senAccount?: string }[];
    homerooms?: { teacherName?: string }[];
  },
  teacherNames?: string[]
): IPrivacyPeople {
  const st = data.students || [];
  if (teacherNames) {
    const base = peopleOf(data);
    return { ...base, keep: base.keep.concat(teacherNames.filter(Boolean)) };
  }
  const cached = peopleCache.get(st);
  if (cached) return cached;
  const p: IPrivacyPeople = {
    names: st.reduce((acc: string[], s) => acc.concat([s.name || '', s.formalName || '']), []).filter(Boolean),
    accounts: st.reduce((acc: string[], s) => acc.concat([s.email || '', s.senAccount || '']), []).filter(Boolean),
    keep: (data.homerooms || []).map((h) => h.teacherName || '').filter(Boolean)
  };
  peopleCache.set(st, p);
  return p;
}
const peopleCache = new WeakMap<object, IPrivacyPeople>();
