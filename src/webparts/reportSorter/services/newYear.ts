import { IHomeroom, IStudent, allNames } from './classify';
import { CLUB_NAME_BAD, badClubNames, clubNameError } from './clubEdit';
import { buildTimetable } from './timetable';
import { parseSchedule } from './schedule';
import { joinClubCell, splitClubCell } from './roster';
import { hasPrevValues, isPrevHeader, prevBlankOf, prevIdOf, prevMailOf } from './studentAccounts';
import { friendlyError } from './graph';
import { FORMAL_NAME_EXAMPLE, FORMAL_NAME_LABEL, dropBlankFormal, formalNameFromNote, hasFormalLabel, sameStudentName, studentNameKey, studentNameKeys } from './studentName';

/**
 * 새 학년도 바꾸기(관리 › 새 학년도 바꾸기)의 순수 함수: 올린 엑셀 시트 알아보기, 읽기, 검사, 미리 보기, 바꿀 줄 만들기.
 * 쓰기(보관본·교체·다시 확인·되돌리기)는 newYearApply.ts.
 *
 * 개인정보 원칙: 생년월일·학생 전화·보호자 전화는 교육정보부 통합 자료이나 앱 설정 파일에 넣지 않는다.
 * 반별 '학생 상세' 파일(그 반 담임·관리자만 권한)에만 쓰고, 그 쓰기는 우리 반 기능이 권한을 거는 함수를 등록했을 때만 한다.
 */

export type NyKind = 'homeroom' | 'student' | 'course' | 'enroll' | 'clubList' | 'club';
export const NY_KINDS: NyKind[] = ['homeroom', 'student', 'course', 'enroll', 'clubList', 'club'];
export const NY_LABEL: Record<NyKind | 'schedule', string> = {
  homeroom: '반·담임',
  student: '학생',
  course: '담당 수업',
  enroll: '수강(나이스 학생편성현황)',
  clubList: '동아리 목록',
  club: '학생 동아리 편성',
  schedule: '시간표'
};

export interface INySheet {
  /** 올린 파일 이름 */
  file: string;
  /** 시트 이름 */
  sheet: string;
  rows: string[][];
}

export interface INyIssue {
  level: 'error' | 'warn';
  /** 어느 자료의 문제인지 */
  kind: NyKind | 'schedule' | 'all';
  text: string;
  /** 엑셀 줄 번호(1부터) */
  rows?: number[];
}

const norm = (s: string): string => String(s || '').replace(/[\s_·.()]/g, '').toLowerCase();
/** 올린 줄 raw에서 비고 칸 열쇠(norm('비고')) */
const NOTE_KEY = norm('비고');
const str = (v: unknown): string => (v === undefined || v === null ? '' : String(v).trim());
const num = (v: string): number => {
  const m = /\d+/.exec(str(v));
  return m ? Number(m[0]) : NaN;
};

/** 열 이름 별칭(공백·점·괄호·밑줄은 무시하고 비교) */
const ALIAS = {
  id: ['학번'],
  grade: ['학년'],
  cls: ['반'],
  num: ['번호', '번'],
  name: ['이름', '성명', '학생명', '학생이름'],
  email: ['계정', '이메일', '메일', 'email', 'e-mail', 'ms계정', '학생계정', '계정이메일', '학생이메일', 'm365계정', '아이디'],
  /** SEN스쿨 아이디(비밀번호는 받지도 적지도 않음) */
  sen: ['센스쿨계정', 'sen스쿨계정', '센스쿨', 'sen스쿨', '센스쿨아이디', 'sen스쿨아이디'],
  birth: ['생년월일', '생일', '출생일'],
  phone: ['학생전화', '학생전화번호', '학생연락처', '학생휴대폰', '휴대폰', '휴대전화', '전화번호', '연락처', '핸드폰'],
  parentPhone: ['보호자전화', '보호자연락처', '보호자휴대폰', '보호자전화번호', '학부모전화', '학부모연락처', '부모연락처', '보호자'],
  teacher: ['담임', '담임교사', '담임선생님', '담임성명', '담임이름'],
  teacherEmail: ['담임이메일', '담임계정', '담임메일', '교사이메일'],
  club: ['동아리', '동아리명', '동아리이름', '창체동아리', '동아리부서'],
  clubTeacher: ['지도교사', '지도교사명', '담당교사', '동아리담당', '동아리교사', '지도선생님'],
  clubTeacherEmail: ['지도교사이메일', '지도교사계정', '담당교사이메일', '담당교사계정'],
  clubPlace: ['수업위치', '활동장소', '동아리장소', '장소', '동아리교실']
};
type Field = keyof typeof ALIAS;

/** 머리글 이름이 앱이 아는 칸이면 그 이름(학번·담임 등), 모르면 undefined */
export function fieldOfHeader(h: string): string | undefined {
  const n = norm(h);
  return n ? (Object.keys(ALIAS) as Field[]).find((f) => ALIAS[f].map(norm).indexOf(n) >= 0) : undefined;
}

/** 머리글 줄에서 그 별칭의 열 위치(없으면 -1). 정확히 같은 이름 먼저, 없으면 없음 */
export function colOf(header: string[], field: Field): number {
  const want = ALIAS[field].map(norm);
  const h = header.map(norm);
  for (const w of want) {
    const i = h.indexOf(w);
    if (i >= 0) return i;
  }
  return -1;
}

/** 앞 30줄에서 조건에 맞는 첫 머리글 줄(없으면 -1) */
function headerRow(rows: string[][], ok: (h: string[]) => boolean): number {
  for (let r = 0; r < Math.min(rows.length, 30); r++) if (ok(rows[r] || [])) return r;
  return -1;
}

const has = (h: string[], f: Field): boolean => colOf(h, f) >= 0;
const hasAll = (h: string[], names: string[]): boolean => names.every((n) => h.map(norm).indexOf(norm(n)) >= 0);

const COURSE_TEACHER = ['교사', '담당 교사', '담당교사', '교사명'].map(norm);
const isCourseHead = (h: string[]): boolean => hasAll(h, ['학년', '블록', '이동반', '개설강의실']) && h.map(norm).some((x) => COURSE_TEACHER.indexOf(x) >= 0);
const isEnrollHead = (h: string[]): boolean => hasAll(h, ['반', '번호', '개설강의실']) && has(h, 'name') && !hasAll(h, ['블록', '이동반']);
/** 학년·반·번호·이름에 계정 또는 학번이 함께 있음(수강 시트가 아님) */
const isRosterLikeHead = (h: string[]): boolean =>
  has(h, 'name') && has(h, 'grade') && has(h, 'cls') && has(h, 'num') && (has(h, 'email') || has(h, 'id')) && !hasAll(h, ['개설강의실']);
/**
 * 학생 통합 자료 '학생' 시트 모양: 학년·반·번호·이름에 계정이 있음(동아리 열이 있어도 학생 명단, 계정 칸이 모두 비어도 머리글로 봄).
 * 계정 열 없이 학번과 동아리 열이 함께 있으면 학생 동아리 편성으로 본다(시트 이름이 '학생'이면 학생 명단).
 * 학생 동아리 편성과 헷갈리지 않게 동아리 편성보다 먼저 본다.
 */
const isIntegratedStudentHead = (h: string[]): boolean => isRosterLikeHead(h) && (has(h, 'email') || !has(h, 'club'));
const isClubHead = (h: string[]): boolean => has(h, 'club') && has(h, 'name') && (has(h, 'id') || (has(h, 'grade') && has(h, 'cls') && has(h, 'num'))) && !isIntegratedStudentHead(h);
/** 동아리 목록(2.3.0): 동아리마다 한 줄, 학생 칸 없음 */
const isClubListHead = (h: string[]): boolean => has(h, 'club') && (has(h, 'clubTeacher') || has(h, 'clubPlace')) && !has(h, 'name') && !has(h, 'id');
const isHomeroomHead = (h: string[]): boolean => has(h, 'grade') && has(h, 'cls') && has(h, 'teacher') && !has(h, 'name');
const isStudentHead = (h: string[]): boolean =>
  isIntegratedStudentHead(h) || (has(h, 'name') && (has(h, 'id') || (has(h, 'grade') && has(h, 'cls') && has(h, 'num'))) && !hasAll(h, ['개설강의실']) && !has(h, 'club'));

/** 학생 명단으로 읽을 머리글(시트 이름이 '학생'이면 계정 열 없이 동아리 열이 있어도 학생으로 고른다) */
const isStudentReadHead = (h: string[]): boolean => isStudentHead(h) || isRosterLikeHead(h);

/** 통합 자료의 시트 이름 → 종류(머리글이 그 종류로도 읽힐 때만 씀) */
const SHEET_HINT: { [name: string]: NyKind } = { 학생: 'student', '반·담임': 'homeroom', 반담임: 'homeroom', 수강: 'enroll', '담당 수업': 'course', 담당수업: 'course' };

/** 시트가 어떤 자료인지 알아본다(모르면 undefined). sheet: 시트 이름(통합 자료의 '학생'·'반·담임'·'수강'·'담당 수업'이면 그 종류를 먼저 봄) */
export function detectKind(rows: string[][], sheet?: string): NyKind | undefined {
  const hint = sheet !== undefined ? SHEET_HINT[sheet.trim()] || SHEET_HINT[sheet.replace(/\s/g, '')] : undefined;
  const byHint: Partial<Record<NyKind, (h: string[]) => boolean>> = { student: isStudentReadHead, homeroom: isHomeroomHead, enroll: isEnrollHead, course: isCourseHead };
  if (hint && byHint[hint] && headerRow(rows, byHint[hint]!) >= 0) return hint;
  const tests: [NyKind, (h: string[]) => boolean][] = [
    ['course', isCourseHead],
    ['enroll', isEnrollHead],
    ['club', isClubHead],
    ['clubList', isClubListHead],
    ['homeroom', isHomeroomHead],
    ['student', isStudentHead]
  ];
  for (const [k, t] of tests) if (headerRow(rows, t) >= 0) return k;
  return undefined;
}

// ---------------- 읽기 ----------------

export interface INyStudent extends IStudent {
  /** 5자리 학번 */
  id: string;
  birth?: string;
  phone?: string;
  parentPhone?: string;
  /** 엑셀 줄 번호(1부터) */
  row: number;
  /** 센스쿨 계정 칸에 '지움'·'-'를 적음(지금 값을 이어받지 않고 비움) */
  senClear?: boolean;
  /** 올린 시트의 머리글 이름(정리한 것) → 값. 통합 자료 시트의 다른 열을 같은 이름으로 채우는 데 쓴다 */
  raw: { [h: string]: string };
}

export interface INyHomeroom extends IHomeroom {
  row: number;
  /** 올린 파일의 모든 열(부담임·교실처럼 통합 자료에만 있는 열도 같은 이름이면 옮긴다) */
  raw?: { [h: string]: string };
}

export interface INyClub {
  id: string;
  name: string;
  club: string;
  /** 2.2 이전 한 파일 모양으로 올리면 학생 줄마다 지도 교사가 있다(새 '학생 동아리 편성'에는 없음) */
  teacher: string;
  teacherEmail: string;
  row: number;
}

/** 동아리 목록 한 줄(2.3.0) */
export interface INyClubInfo {
  club: string;
  teacher: string;
  teacherEmail: string;
  place: string;
  row: number;
}

const pad2 = (n: number): string => (n < 10 ? `0${n}` : String(n));
export const studentId = (g: number, c: number, n: number): string => `${g}${pad2(c)}${pad2(n)}`;

/** 생년월일 → '2009.03.03.'(못 알아보면 적힌 그대로) */
export function birthText(v: string): string {
  const s = str(v);
  if (!s) return '';
  let m = /^(\d{4})\D+(\d{1,2})\D+(\d{1,2})/.exec(s);
  if (m) return `${m[1]}.${pad2(Number(m[2]))}.${pad2(Number(m[3]))}.`;
  m = /^(\d{4})(\d{2})(\d{2})$/.exec(s);
  if (m) return `${m[1]}.${m[2]}.${m[3]}.`;
  // 엑셀 날짜 일련번호(예: 40240 = 2010.03.03.)가 글자로 들어온 경우
  if (/^\d{5}(\.0+)?$/.test(s) && Number(s) >= 25000 && Number(s) <= 60000) {
    const d = new Date(Date.UTC(1899, 11, 30) + Math.floor(Number(s)) * 86400000);
    return `${d.getUTCFullYear()}.${pad2(d.getUTCMonth() + 1)}.${pad2(d.getUTCDate())}.`;
  }
  m = /^(\d{2})(\d{2})(\d{2})$/.exec(s);
  if (m) {
    const yy = Number(m[1]);
    return `${yy > 50 ? 1900 + yy : 2000 + yy}.${m[2]}.${m[3]}.`;
  }
  return s;
}

/** 전화번호 → 글자(앞 0이 엑셀 숫자로 사라진 010… 은 되살림) */
export function phoneText(v: string): string {
  const s = str(v);
  if (!s) return '';
  // 숫자만 적힌 휴대전화(앞 0이 빠졌을 수 있음)는 010-1234-5678 꼴로
  let d = s.replace(/[\s-]/g, '');
  if (/^1\d{8,9}$/.test(d)) d = `0${d}`;
  if (/^01\d{9}$/.test(d)) return `${d.slice(0, 3)}-${d.slice(3, 7)}-${d.slice(7)}`;
  if (/^01\d{8}$/.test(d)) return `${d.slice(0, 3)}-${d.slice(3, 6)}-${d.slice(6)}`;
  return s;
}

const rawOf = (header: string[], row: string[]): { [h: string]: string } => {
  const o: { [h: string]: string } = {};
  header.forEach((h, i) => {
    const k = norm(h);
    if (k && o[k] === undefined) o[k] = str(row[i]);
  });
  return o;
};

/** 이 글자를 센스쿨 계정 칸에 적으면 지금 값을 지운다(빈 칸은 그대로 두거나 이어받음) */
export const SEN_CLEAR = ['지움', '-'];
/** 비밀번호 열로 보이는 머리글(읽지 않고 알린다) */
export const SEN_PASSWORD_HEAD = /비밀번호|비번|password|pw/i;

/** 센스쿨 계정 값으로 받을 수 있는지(아이디 하나만: 띄어쓰기·/·:·|·,·; 없음, 비밀번호 낱말 없음) */
export function senValueOk(v: string): boolean {
  const t = String(v || '').trim();
  if (!t) return false;
  if (/[\s/:|,;\\]/.test(t)) return false;
  if (/비밀번호|비번|password|passwd/i.test(t)) return false;
  return true;
}

/** 학생 줄의 센스쿨 계정 칸 → INyStudent 조각(빈 칸은 없음, '지움'은 senClear, 모양이 틀리면 odd에 학번·줄만 적고 넣지 않음) */
function senCell(v: string, row: number, id: string, odd: string[]): Pick<INyStudent, 'senAccount' | 'senClear'> {
  if (!v) return {};
  if (SEN_CLEAR.indexOf(v) >= 0) return { senClear: true };
  if (!senValueOk(v)) {
    odd.push(`${id}(엑셀 ${row}줄)`);
    return {};
  }
  return { senAccount: v };
}

/** 학생 명단 시트 읽기. 빈 줄은 건너뛰고, 학번·이름 중 하나만 있는 줄은 문제로 알린다 */
export function readStudents(rows: string[][]): { list: INyStudent[]; issues: INyIssue[] } {
  const h = headerRow(rows, isStudentReadHead);
  const issues: INyIssue[] = [];
  if (h < 0) return { list: [], issues: [{ level: 'error', kind: 'student', text: "학생 명단에서 '학번(또는 학년·반·번호)·이름' 머리글을 찾지 못했습니다." }] };
  const H = rows[h];
  const c = {
    id: colOf(H, 'id'),
    grade: colOf(H, 'grade'),
    cls: colOf(H, 'cls'),
    num: colOf(H, 'num'),
    name: colOf(H, 'name'),
    email: colOf(H, 'email'),
    birth: colOf(H, 'birth'),
    phone: colOf(H, 'phone'),
    parentPhone: colOf(H, 'parentPhone'),
    club: colOf(H, 'club'),
    sen: colOf(H, 'sen')
  };
  // 나이스 명단은 '학적상태'·'비고' 열에 전출·휴학을 적기도 한다
  // 학적상태 계열 열은 낱말이 들어 있으면, '비고'는 전출·자퇴 등으로 시작할 때만 본다('체육 면제', '작년에 전학 옴'은 아님)
  const statusCols = H.map((v, i) => (/^(학적|학적상태|재적|재적상태|상태|학적변동)$/.test(str(v).replace(/\s/g, '')) ? i : -1)).filter((i) => i >= 0);
  const noteCols = H.map((v, i) => (/^(비고|메모)$/.test(str(v).replace(/\s/g, '')) ? i : -1)).filter((i) => i >= 0);
  // '보호자' 한 낱말 열이 보호자 이름일 수도 있어, 전화번호처럼 보일 때만 전화로 본다
  const list: INyStudent[] = [];
  const bad: number[] = [];
  const range: number[] = [];
  const moved: number[] = [];
  const senOdd: string[] = [];
  for (let r = h + 1; r < rows.length; r++) {
    const row = rows[r] || [];
    const at = (i: number): string => (i >= 0 ? str(row[i]) : '');
    const name = at(c.name);
    const idText = at(c.id).replace(/\s/g, '');
    let g = c.grade >= 0 ? num(at(c.grade)) : NaN;
    let cl = c.cls >= 0 ? num(at(c.cls)) : NaN;
    let n = c.num >= 0 ? num(at(c.num)) : NaN;
    const m = /^(\d)(\d{2})(\d{2})$/.exec(idText);
    if (m && (isNaN(g) || isNaN(cl) || isNaN(n))) {
      g = Number(m[1]);
      cl = Number(m[2]);
      n = Number(m[3]);
    }
    const anyId = !!idText || !isNaN(g) || !isNaN(cl) || !isNaN(n);
    if (!name && !anyId) continue;
    if (!name || isNaN(g) || isNaN(cl) || isNaN(n)) {
      bad.push(r + 1);
      continue;
    }
    if (!(g >= 1 && g <= 3) || !(cl >= 1 && cl <= 20) || !(n >= 1 && n <= 99)) {
      range.push(r + 1);
      continue;
    }
    const id = studentId(g, cl, n);
    if (m && idText !== id) bad.push(r + 1);
    if (/\((전출|전학|자퇴|휴학|퇴학|유예|면제)\)|전출$|자퇴$/.test(name) || statusCols.some((i) => /전출|자퇴|휴학|퇴학|유예|제적/.test(at(i))) || noteCols.some((i) => /^(전출|자퇴|휴학|퇴학|제적)/.test(at(i)))) moved.push(r + 1);
    const pp = at(c.parentPhone);
    list.push({
      grade: g,
      cls: cl,
      num: n,
      name,
      id,
      email: at(c.email) || undefined,
      // 센스쿨 계정 칸은 없거나 비어도 된다(학기 초에 받음). 학기 중 올리기와 같은 검사: '지움'·'-'는 지우기,
      // 아이디 모양이 아니면 넣지 않는다(값은 알림에 적지 않음, 검토 6회차 G3)
      ...senCell(at(c.sen), r + 1, id, senOdd),
      birth: birthText(at(c.birth)) || undefined,
      phone: phoneText(at(c.phone)) || undefined,
      parentPhone: /\d{3,}/.test(pp) ? phoneText(pp) : undefined,
      // 동아리 칸(학생 통합 자료): 비었으면 아직 정하지 않은 것
      ...(joinClubCell(splitClubCell(at(c.club))) ? { club: joinClubCell(splitClubCell(at(c.club))) } : {}),
      row: r + 1,
      raw: rawOf(H, row)
    });
  }
  if (bad.length) issues.push({ level: 'error', kind: 'student', text: `학번(또는 학년·반·번호)이나 이름이 비었거나, 학번과 학년·반·번호가 서로 다른 줄이 ${bad.length}개 있습니다.`, rows: bad });
  if (range.length) issues.push({ level: 'error', kind: 'student', text: `학년(1~3)·반(1~20)·번호(1~99) 범위를 벗어난 줄이 ${range.length}개 있습니다.`, rows: range });
  if (moved.length) issues.push({ level: 'warn', kind: 'student', text: `전출·자퇴·휴학 등으로 적힌 학생이 ${moved.length}명 있습니다(이름 또는 학적상태·비고 열). 지금 다니는 학생만 남겨 주세요.`, rows: moved });
  if (H.some((x) => SEN_PASSWORD_HEAD.test(str(x).replace(/\s/g, ''))))
    issues.push({ level: 'warn', kind: 'student', text: '비밀번호 열은 읽지 않았습니다. 파일에서 그 열을 지우고, 비밀번호는 어디에도 적지 않습니다.' });
  if (senOdd.length)
    issues.push({
      level: 'warn',
      kind: 'student',
      text: `센스쿨 계정 칸에 띄어쓰기나 / : 같은 글자가 있어 넣지 않은 학생 ${senOdd.length}명: ${senOdd.slice(0, 10).join(', ')}${senOdd.length > 10 ? ' 외' : ''}. 아이디만 적고 비밀번호는 적지 않습니다.`
    });
  return { list, issues };
}


/** 담임 명단 시트 읽기 */
export function readHomerooms(rows: string[][]): { list: INyHomeroom[]; issues: INyIssue[] } {
  const h = headerRow(rows, isHomeroomHead);
  if (h < 0) return { list: [], issues: [{ level: 'error', kind: 'homeroom', text: "담임 명단에서 '학년·반·담임' 머리글을 찾지 못했습니다." }] };
  const H = rows[h];
  const gi = colOf(H, 'grade');
  const ci = colOf(H, 'cls');
  const ti = colOf(H, 'teacher');
  let ei = colOf(H, 'teacherEmail');
  if (ei < 0) ei = colOf(H, 'email');
  const list: INyHomeroom[] = [];
  const bad: number[] = [];
  const skipped: number[] = [];
  const badMail: number[] = [];
  for (let r = h + 1; r < rows.length; r++) {
    const row = rows[r] || [];
    const g = num(str(row[gi]));
    const c = num(str(row[ci]));
    const t = str(row[ti]);
    if (isNaN(g) && isNaN(c) && !t) continue;
    // 합계·소계 줄, 담임이 비었거나 '미정'인 반은 건너뛰고 알린다(그 반은 담임 알림이 가지 않음)
    if (row.some((v) => /^(합계|소계|계|총계)$/.test(str(v)))) continue;
    if (!(g >= 1 && g <= 3) || !(c >= 1 && c <= 20)) {
      bad.push(r + 1);
      continue;
    }
    if (!t || /^(미정|없음|공석|-|—)$/.test(t)) {
      skipped.push(r + 1);
      continue;
    }
    const e = ei >= 0 ? str(row[ei]) : '';
    // 전화번호처럼 보이는 값만 막는다(칸 밀림). '추후 안내' 같은 글은 이메일 없음으로 본다(점검자·확인자 4회차)
    if (e && e.indexOf('@') < 0 && (e.match(/\d/g) || []).length >= 7 && /^[\d\s()+-]+$/.test(e)) badMail.push(r + 1);
    list.push({ grade: g, cls: c, teacherName: t, teacherEmail: e.indexOf('@') > 0 ? e : undefined, row: r + 1, raw: rawOf(H, row) });
  }
  const issues: INyIssue[] = [];
  // 이메일 칸에 다른 값(전화번호 등)이 있으면 칸이 밀린 것일 수 있어 막는다(확인자 3회차)
  if (badMail.length) issues.push({ level: 'error', kind: 'homeroom', text: `담임 이메일 칸에 전화번호 같은 값이 있는 줄이 ${badMail.length}개 있습니다. 열이 밀리지 않았는지 확인해 주세요. 이메일을 아직 모르면 칸을 비워 두면 됩니다.`, rows: badMail });
  if (bad.length) issues.push({ level: 'error', kind: 'homeroom', text: `학년(1~3)·반(1~20)을 알아볼 수 없는 줄이 ${bad.length}개 있습니다.`, rows: bad });
  if (skipped.length) issues.push({ level: 'warn', kind: 'homeroom', text: `담임이 비었거나 '미정'인 반 ${skipped.length}개는 담임 명단에서 뺍니다(담임이 정해지면 다시 올려 주세요. 그동안 그 반은 담임 알림이 가지 않음).`, rows: skipped });
  return { list, issues };
}

/** 동아리 목록 시트 읽기(동아리명·담당 교사·담당 교사 이메일·수업 위치) */
export function readClubList(rows: string[][]): { list: INyClubInfo[]; issues: INyIssue[] } {
  const h = headerRow(rows, isClubListHead);
  if (h < 0) return { list: [], issues: [{ level: 'error', kind: 'clubList', text: "동아리 목록에서 '동아리명·담당 교사·수업 위치' 머리글을 찾지 못했습니다." }] };
  const H = rows[h];
  const c = { club: colOf(H, 'club'), teacher: colOf(H, 'clubTeacher'), email: colOf(H, 'clubTeacherEmail'), place: colOf(H, 'clubPlace') };
  const list: INyClubInfo[] = [];
  const bad: number[] = [];
  for (let r = h + 1; r < rows.length; r++) {
    const row = rows[r] || [];
    const at = (i: number): string => (i >= 0 ? str(row[i]) : '');
    const club = at(c.club);
    const rest = at(c.teacher) || at(c.email) || at(c.place);
    if (!club) {
      if (rest) bad.push(r + 1);
      continue;
    }
    list.push({ club, teacher: at(c.teacher), teacherEmail: at(c.email), place: at(c.place), row: r + 1 });
  }
  const issues: INyIssue[] = [];
  if (bad.length) issues.push({ level: 'error', kind: 'clubList', text: `동아리명이 빈 줄이 ${bad.length}개 있습니다.`, rows: bad });
  return { list, issues };
}

/** 학생 동아리 편성 시트 읽기(학번·이름·동아리명. 2.2 이전 모양이면 지도 교사·지도 교사 이메일도) */
export function readClubs(rows: string[][]): { list: INyClub[]; issues: INyIssue[] } {
  const h = headerRow(rows, isClubHead);
  if (h < 0) return { list: [], issues: [{ level: 'error', kind: 'club', text: "동아리 명단에서 '학번·이름·동아리' 머리글을 찾지 못했습니다." }] };
  const H = rows[h];
  const c = {
    id: colOf(H, 'id'),
    grade: colOf(H, 'grade'),
    cls: colOf(H, 'cls'),
    num: colOf(H, 'num'),
    name: colOf(H, 'name'),
    club: colOf(H, 'club'),
    teacher: colOf(H, 'clubTeacher'),
    email: colOf(H, 'clubTeacherEmail')
  };
  const list: INyClub[] = [];
  const bad: number[] = [];
  for (let r = h + 1; r < rows.length; r++) {
    const row = rows[r] || [];
    const at = (i: number): string => (i >= 0 ? str(row[i]) : '');
    let id = at(c.id).replace(/\s/g, '');
    if (!/^\d{5}$/.test(id)) {
      const g = num(at(c.grade));
      const cl = num(at(c.cls));
      const n = num(at(c.num));
      id = !isNaN(g) && !isNaN(cl) && !isNaN(n) ? studentId(g, cl, n) : '';
    }
    const name = at(c.name);
    const club = at(c.club);
    if (!id && !name && !club) continue;
    if (!id || !name || !club) {
      bad.push(r + 1);
      continue;
    }
    // 한 칸의 '미술부, 축구부'는 두 동아리로 나눠 받는다(학생 시트 동아리 칸과 같게)
    splitClubCell(club).forEach((one) => list.push({ id, name, club: one, teacher: at(c.teacher), teacherEmail: at(c.email), row: r + 1 }));
  }
  const issues: INyIssue[] = [];
  if (bad.length) issues.push({ level: 'error', kind: 'club', text: `학번·이름·동아리명 가운데 빈 칸이 있는 줄이 ${bad.length}개 있습니다.`, rows: bad });
  return { list, issues };
}

// ---------------- 검사 ----------------

const lower = (s?: string): string => (s || '').trim().toLowerCase();
const short = (rows: number[], max: number = 8): string => (rows.length > max ? `${rows.slice(0, max).join(', ')} 외 ${rows.length - max}줄` : rows.join(', '));
export const rowsText = short;

/** 같은 값끼리 묶어 둘 이상인 묶음만 */
function dupGroups<T>(list: T[], key: (x: T) => string): T[][] {
  const by: { [k: string]: T[] } = {};
  list.forEach((x) => {
    const k = key(x);
    if (!k) return;
    (by[k] = by[k] || []).push(x);
  });
  return Object.keys(by)
    .map((k) => by[k])
    .filter((g) => g.length > 1);
}

export function checkStudents(list: INyStudent[]): INyIssue[] {
  const out: INyIssue[] = [];
  const ids = dupGroups(list, (s) => s.id);
  if (ids.length)
    out.push({
      level: 'error',
      kind: 'student',
      text: `같은 학번(같은 반·같은 번호)이 두 번 이상 나옵니다: ${ids.slice(0, 5).map((g) => `${g[0].id}(${g.map((s) => s.name).join('·')})`).join(', ')}${ids.length > 5 ? ` 외 ${ids.length - 5}개` : ''}`,
      rows: ([] as number[]).concat(...ids.map((g) => g.map((s) => s.row)))
    });
  const mails = dupGroups(list, (s) => lower(s.email));
  if (mails.length)
    out.push({
      level: 'error',
      kind: 'student',
      text: `같은 MS 계정을 두 학생이 함께 씁니다: ${mails.slice(0, 5).map((g) => `${g[0].email}(${g.map((s) => s.id).join('·')})`).join(', ')}${mails.length > 5 ? ` 외 ${mails.length - 5}개` : ''}`,
      rows: ([] as number[]).concat(...mails.map((g) => g.map((s) => s.row)))
    });
  const badMail = list.filter((s) => s.email && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(s.email));
  if (badMail.length) out.push({ level: 'error', kind: 'student', text: `MS 계정 칸에 메일 모양이 아닌 값이 ${badMail.length}개 있습니다.`, rows: badMail.map((s) => s.row) });
  const noMail = list.filter((s) => !s.email);
  if (noMail.length) out.push({ level: 'warn', kind: 'student', text: `MS 계정이 없는 학생이 ${noMail.length}명 있습니다. 보고서 분류는 되지만 학생 계정 연결은 빠집니다.`, rows: noMail.map((s) => s.row) });
  // 같은 이름 + 같은 생년월일인데 학번이 다르면 같은 학생이 두 번 들어갔을 수 있다
  const twins = dupGroups(list, (s) => (s.birth ? `${s.name.replace(/\s/g, '')}|${s.birth}` : ''));
  if (twins.length)
    out.push({
      level: 'warn',
      kind: 'student',
      text: `이름과 생년월일이 같은 학생이 다른 학번으로 두 번 이상 있습니다(같은 학생이 두 번 들어갔는지 확인): ${twins.slice(0, 5).map((g) => `${g[0].name}(${g.map((s) => s.id).join('·')})`).join(', ')}`,
      rows: ([] as number[]).concat(...twins.map((g) => g.map((s) => s.row)))
    });
  return out;
}

export function checkHomerooms(list: INyHomeroom[], students?: INyStudent[]): INyIssue[] {
  const out: INyIssue[] = [];
  const cls = dupGroups(list, (h) => `${h.grade}-${h.cls}`);
  if (cls.length)
    out.push({
      level: 'error',
      kind: 'homeroom',
      text: `한 반에 담임 줄이 두 개 이상입니다: ${cls.map((g) => `${g[0].grade}-${g[0].cls}(${g.map((h) => h.teacherName).join('·')})`).join(', ')}`,
      rows: ([] as number[]).concat(...cls.map((g) => g.map((h) => h.row)))
    });
  const two = dupGroups(list, (h) => lower(h.teacherEmail) || `name:${h.teacherName.replace(/\s/g, '')}`);
  if (two.length)
    out.push({
      level: 'warn',
      kind: 'homeroom',
      text: `두 반 이상을 맡은 선생님이 있습니다(맞으면 그대로 두세요): ${two.map((g) => `${g[0].teacherName}(${g.map((h) => `${h.grade}-${h.cls}`).join('·')})`).join(', ')}`
    });
  const noMail = list.filter((h) => !h.teacherEmail);
  if (noMail.length)
    out.push({
      level: 'warn',
      kind: 'homeroom',
      text: `담임 이메일이 빈 반이 ${noMail.length}개 있습니다(${noMail.map((h) => `${h.grade}-${h.cls}`).join(', ')}). 이름이 같은 선생님이 있으면 담임 알림이 가지 않고 담임 화면도 열리지 않으니 이메일을 적어 주세요.`,
      rows: noMail.map((h) => h.row)
    });
  if (students && students.length) {
    const hasHr = (g: number, c: number): boolean => list.some((h) => h.grade === g && h.cls === c);
    const missing: string[] = [];
    students.forEach((s) => {
      const k = `${s.grade}-${s.cls}`;
      if (!hasHr(s.grade, s.cls) && missing.indexOf(k) < 0) missing.push(k);
    });
    if (missing.length) out.push({ level: 'warn', kind: 'homeroom', text: `학생은 있는데 담임 명단에 없는 반: ${missing.join(', ')}. 이 반 보고서는 담임 알림이 가지 않습니다.` });
    const empty = list.filter((h) => !students.some((s) => s.grade === h.grade && s.cls === h.cls));
    if (empty.length) out.push({ level: 'warn', kind: 'homeroom', text: `담임은 있는데 학생이 없는 반: ${empty.map((h) => `${h.grade}-${h.cls}`).join(', ')}` });
  }
  return out;
}

/** clubList: 함께 올린 동아리 목록. keepList: 지금 동아리 목록이 있어 그대로 씀(알림 안 함). formalOf: 올린 비고에 없을 때 지금 '학생' 시트에서 이어받는 정식 이름(planSenCarry) */
export function checkClubs(list: INyClub[], students?: INyStudent[], clubList?: INyClubInfo[], keepList?: boolean, formalOf?: (s: INyStudent) => string): INyIssue[] {
  const out: INyIssue[] = [];
  // 학생 줄의 쉼표는 읽을 때 여러 동아리로 나눴다(readClubs). 쉼표는 동아리 목록 이름에서만 막는다(checkClubList)
  const two = dupGroups(list, (c) => c.id);
  if (two.length) out.push({ level: 'warn', kind: 'club', text: `두 동아리 이상에 들어간 학생이 ${two.length}명 있습니다(맞으면 그대로 두세요).`, rows: ([] as number[]).concat(...two.map((g) => g.map((c) => c.row))) });
  if (students && students.length) {
    const ids: { [k: string]: INyStudent } = {};
    students.forEach((s) => (ids[s.id] = s));
    const unknown = list.filter((c) => ids[c.id] === undefined);
    if (unknown.length) out.push({ level: 'warn', kind: 'club', text: `학생 명단에 없는 학번이 ${unknown.length}줄 있습니다.`, rows: unknown.map((c) => c.row) });
    // 실제로 넣을 때(putClubsInRecords)와 같은 규칙: 띄어쓰기·영문 대소문자 무시, 비고의 정식 이름도 같은 학생 이름
    const other = list.filter((c) => {
      const s = ids[c.id];
      return !!s && !sameStudentName({ name: s.name, formalName: formalNameFromNote(str((s.raw || {})[NOTE_KEY])) || (formalOf && formalOf(s)) || undefined }, c.name);
    });
    if (other.length) out.push({ level: 'error', kind: 'club', text: `학번은 있는데 이름이 학생 명단과 다른 줄이 ${other.length}개 있습니다(학번을 확인해 주세요).`, rows: other.map((c) => c.row) });
  }
  if (clubList && clubList.length) {
    // 담당 교사·수업 위치는 동아리 목록에서 붙는다
    const known: { [k: string]: true } = {};
    clubList.forEach((d) => (known[norm(d.club)] = true));
    const unknown = list.filter((c) => !known[norm(c.club)]);
    if (unknown.length)
      out.push({
        level: 'warn',
        kind: 'club',
        text: `동아리 목록에 없는 동아리 이름이 ${unknown.length}줄 있습니다(${Array.from(new Set(unknown.map((c) => c.club))).slice(0, 5).join(', ')}). 이름이 같은지 확인해 주세요. 그대로 두면 담당 교사 없이 보입니다.`,
        rows: unknown.map((c) => c.row)
      });
  } else if (list.some((c) => !!c.teacher)) {
    // 2.2 이전 한 파일 모양: 학생 줄의 지도 교사로 동아리 목록을 만든다
    const noTeacher = list.filter((c) => !c.teacher);
    if (noTeacher.length) out.push({ level: 'warn', kind: 'club', text: `지도 교사가 빈 줄이 ${noTeacher.length}개 있습니다.`, rows: noTeacher.map((c) => c.row) });
  } else if (!keepList) {
    out.push({ level: 'warn', kind: 'club', text: '동아리 목록을 함께 올리지 않아 담당 교사·수업 위치는 지금 동아리 목록을 그대로 씁니다.' });
  }
  return out;
}

/** 동아리 목록 검사: 같은 동아리가 두 줄, 담당 교사가 빈 동아리, 학교 계정에서 찾지 못한 이메일 */
export function checkClubList(list: INyClubInfo[], knownEmail?: { [m: string]: true }): INyIssue[] {
  const out: INyIssue[] = [];
  const commas = list.filter((c) => CLUB_NAME_BAD.test(c.club));
  if (commas.length) out.push({ level: 'error', kind: 'clubList', text: clubNameError(badClubNames(commas.map((c) => c.club))), rows: commas.map((c) => c.row) });
  const two = dupGroups(list, (c) => norm(c.club));
  if (two.length)
    out.push({ level: 'error', kind: 'clubList', text: `같은 동아리가 두 줄 이상 있습니다: ${two.map((g) => g[0].club).join(', ')}. 한 줄로 합쳐 주세요(담당 교사가 둘이면 쉼표로).`, rows: ([] as number[]).concat(...two.map((g) => g.map((c) => c.row))) });
  const noTeacher = list.filter((c) => !c.teacher);
  if (noTeacher.length) out.push({ level: 'warn', kind: 'clubList', text: `담당 교사가 빈 동아리가 ${noTeacher.length}개 있습니다.`, rows: noTeacher.map((c) => c.row) });
  if (knownEmail) {
    const gone = list.filter((c) => c.teacherEmail && c.teacherEmail.split(/[,;\s]+/).some((e) => !!e && !knownEmail[e.toLowerCase()]));
    if (gone.length) out.push({ level: 'warn', kind: 'clubList', text: `학교 계정에서 찾지 못한 담당 교사 이메일이 ${gone.length}줄 있습니다. 오타인지 확인해 주세요.`, rows: gone.map((c) => c.row) });
  }
  return out;
}

/**
 * 수업 자료 두 시트를 앱과 같은 방법으로 읽어 본다(실패하면 문제 하나).
 * 둘 중 하나만 올렸으면 current(지금 통합 자료의 담당 수업·수강 시트)와 함께 읽어 본다(올린 시트만 바꿈).
 */
export function checkCourses(
  upCourse: string[][] | undefined,
  upEnroll: string[][] | undefined,
  students: IStudent[],
  current?: { course?: string[][]; enroll?: string[][]; error?: string }
): { issues: INyIssue[]; courses?: number; studentsInTt?: number; unknownStudents?: number } {
  if (!upCourse && !upEnroll) return { issues: [] };
  const courseRows = upCourse || (current && current.course);
  const enrollRows = upEnroll || (current && current.enroll);
  if (!courseRows || !enrollRows)
    return {
      issues: [
        {
          level: 'error',
          kind: upCourse ? 'enroll' : 'course',
          text: `${upCourse ? "'담당 수업'만" : "'수강(나이스 학생편성현황)'만"} 올려 지금 ${upCourse ? "학생 통합 자료의 '수강'" : "선생님 통합 자료의 '담당 수업'"} 시트와 함께 읽어 보려 했는데, 그 시트를 읽지 못했습니다${
            current && current.error ? `(${current.error})` : ''
          }. 두 가지를 함께 올리거나 파일 연결을 확인해 주세요.`
        }
      ]
    };
  try {
    const tt = buildTimetable(courseRows, enrollRows, students);
    const issues: INyIssue[] = [];
    if (!tt.courses.length) issues.push({ level: 'error', kind: 'course', text: '담당 수업에서 수업을 하나도 읽지 못했습니다.' });
    if (upEnroll && !sheetRecords(enrollRows, 'enroll').length)
      issues.push({ level: 'warn', kind: 'enroll', text: '수강에 학생 줄이 하나도 없습니다. 바꾸면 학생 통합 자료의 수강 시트가 비워집니다. 일부러 비우는 것이 아니면 빈 양식을 그대로 올리지 않았는지 확인해 주세요.' });
    // 검토 11회차 L7: 수강은 시트를 통째로 바꾸므로 지금 '수강' 시트의 절반도 안 되면 몇 명 것만 올렸는지 알린다
    const upN = upEnroll ? sheetRecords(upEnroll, 'enroll').length : 0;
    const curN = upEnroll && current && current.enroll ? sheetRecords(current.enroll, 'enroll').length : 0;
    if (upN && curN >= 20 && upN * 2 < curN)
      issues.push({
        level: 'warn',
        kind: 'enroll',
        text: `올린 수강이 ${upN}줄로 지금 학생 통합 자료 '수강' 시트 ${curN}줄의 절반이 안 됩니다. 수강은 시트를 통째로 바꾸므로 올린 파일에 없는 학생의 수강은 사라집니다. 전체 학생 수강(나이스 학생편성현황 전체)인지 확인해 주세요. '수강' 시트가 이미 새 학년도이고 학생 몇 명만 고치려면 '학기 중 다시 올리기'를 씁니다.`
      });
    if (tt.unmatchedRows) issues.push({ level: 'warn', kind: 'enroll', text: `수강에 담당 수업에 없는 수업 줄이 ${tt.unmatchedRows}개 있습니다(강의실·과목 이름을 확인).` });
    const ids: { [k: string]: true } = {};
    students.forEach((s) => (ids[studentId(s.grade, s.cls, s.num)] = true));
    const unknown = students.length ? tt.students.filter((s) => !ids[studentId(s.grade, s.cls, s.num)]).length : 0;
    if (unknown) issues.push({ level: 'warn', kind: 'enroll', text: `수강에 학생 명단에 없는 학생이 ${unknown}명 있습니다.` });
    // 검토 2회차 Y12: 개설강의실이 빈 수강 줄이 많거나 한 학년의 수업·수강이 통째로 없으면 알린다(잘못 내려받은 파일 의심)
    const filled = tt.students.reduce((a, s) => a + s.courses.length, 0);
    if (tt.emptyRows >= 5 && tt.emptyRows * 5 >= tt.emptyRows + filled)
      issues.push({
        level: 'warn',
        kind: 'enroll',
        text: `수강에 개설강의실이 빈 줄이 ${tt.emptyRows}개(전체 ${tt.emptyRows + filled}줄 중) 있습니다. 이 줄의 학생은 시간표에 수업이 들어가지 않습니다. 나이스에서 개설강의실까지 나오게 내려받았는지 확인해 주세요.`
      });
    const grades: { [g: number]: true } = {};
    students.forEach((s) => s.grade >= 1 && s.grade <= 3 && (grades[s.grade] = true));
    tt.students.forEach((s) => (grades[s.grade] = true));
    Object.keys(grades)
      .map(Number)
      .sort()
      .forEach((g) => {
        const real = tt.courses.filter((c) => c.grade === g && c.remark !== '편성표에 없는 수업').length;
        const enrolled = tt.students.filter((s) => s.grade === g && s.courses.length).length;
        if (!real && tt.courses.length)
          issues.push({ level: 'warn', kind: 'course', text: `담당 수업에 ${g}학년 수업이 하나도 없습니다. ${g}학년 시간표가 비거나 임시 수업으로만 보입니다.` });
        if (!enrolled && tt.students.length)
          issues.push({ level: 'warn', kind: 'enroll', text: `수강에 수업이 들어간 ${g}학년 학생이 한 명도 없습니다. ${g}학년 수강 자료가 빠지지 않았는지 확인해 주세요.` });
      });
    for (const w of tt.warnings || []) issues.push({ level: 'warn', kind: 'course', text: w });
    return { issues, courses: tt.courses.length, studentsInTt: tt.students.length, unknownStudents: unknown };
  } catch (e) {
    return { issues: [{ level: 'error', kind: 'course', text: `수업 자료를 앱이 읽지 못했습니다: ${friendlyError(e)}` }] };
  }
}

/** 시간표 파일 검사 */
export function checkSchedule(sheets: { name: string; rows: string[][] }[] | undefined): {
  issues: INyIssue[];
  teachers?: number;
  classes?: number;
  /** 올린 파일에 있는 격자(바꿀 종류) */
  kinds?: ('teacher' | 'class')[];
} {
  if (!sheets) return { issues: [] };
  try {
    const s = parseSchedule(sheets);
    if (!s.teacher && !s.cls) return { issues: [{ level: 'error', kind: 'schedule', text: "시간표 파일에서 첫 칸이 '교사'·'학급'인 시간표 표를 찾지 못했습니다." }] };
    const issues: INyIssue[] = [];
    // 올린 파일에 없는 종류의 격자는 바꾸지 않고 지금 시트를 그대로 둔다(한 가지만 다시 올리는 경우)
    if (!s.teacher) issues.push({ level: 'warn', kind: 'schedule', text: '올린 파일에 교사 시간표 표가 없어 지금 교사 시간표는 그대로 둡니다(학급 시간표만 바꿈).' });
    if (!s.cls) issues.push({ level: 'warn', kind: 'schedule', text: '올린 파일에 학급 시간표 표가 없어 지금 학급 시간표는 그대로 둡니다(교사 시간표만 바꿈).' });
    const t = s.teacher ? s.teacher.rows.length : 0;
    const c = s.cls ? s.cls.rows.length : 0;
    // 빈 양식을 그대로 올리면 시간표가 통째로 비워진다(확인자·점검자 1회차)
    // 일부러 지난 시간표를 비우는 경우도 있어 막지 않고 경고(확인자 2회차)
    const kinds = ([s.teacher ? 'teacher' : '', s.cls ? 'class' : ''] as const).filter((k): k is 'teacher' | 'class' => !!k);
    if (!t && !c)
      return {
        issues: [{ level: 'warn', kind: 'schedule', text: '시간표 파일에 선생님·학급 줄이 하나도 없습니다. 바꾸면 시간표가 비워집니다. 일부러 비우는 것이 아니면 빈 양식을 그대로 올리지 않았는지 확인해 주세요.' }],
        teachers: s.teacher ? 0 : undefined,
        classes: s.cls ? 0 : undefined,
        kinds
      };
    if (s.teacher && !t) issues.push({ level: 'warn', kind: 'schedule', text: "'교사' 시트에 선생님 줄이 없습니다(빈 선생님 찾기·수업 변경 안내가 안 됩니다)." });
    if (s.cls && !c) issues.push({ level: 'warn', kind: 'schedule', text: "'학급' 시트에 반 줄이 없습니다." });
    return { issues, teachers: s.teacher ? s.teacher.rows.length : undefined, classes: s.cls ? s.cls.rows.length : undefined, kinds };
  } catch (e) {
    return { issues: [{ level: 'error', kind: 'schedule', text: `시간표 파일을 읽지 못했습니다: ${friendlyError(e)}` }] };
  }
}

// ---------------- 미리 보기(지금 → 새 학년도) ----------------

export interface INyDiff {
  homerooms: { grade: number; cls: number; before?: string; after?: string }[];
  /** 학년별 반 수·학생 수 */
  counts: { grade: number; classesBefore: number; classesAfter: number; studentsBefore: number; studentsAfter: number }[];
  /** 계정 메일로 이어지는 학생(진급 등) */
  kept: number;
  /** 새로 들어온 학생(계정 메일이 지금 명단에 없음) */
  added: number;
  /** 빠지는 학생(지금 명단에만 있음, 졸업·전출) */
  removed: number;
  /** 메일이 없어 비교하지 못한 학생 */
  unknown: number;
}

export function diffRoster(curHr: IHomeroom[], curSt: IStudent[], newHr?: IHomeroom[], newSt?: IStudent[]): INyDiff {
  const homerooms: INyDiff['homerooms'] = [];
  if (newHr) {
    const keys: string[] = [];
    curHr.concat(newHr).forEach((h) => {
      const k = `${h.grade}-${h.cls}`;
      if (keys.indexOf(k) < 0) keys.push(k);
    });
    keys
      .map((k) => k.split('-').map(Number))
      .sort((a, b) => a[0] - b[0] || a[1] - b[1])
      .forEach(([g, c]) => {
        const b = curHr.find((h) => h.grade === g && h.cls === c);
        const a = newHr.find((h) => h.grade === g && h.cls === c);
        homerooms.push({ grade: g, cls: c, before: b && b.teacherName, after: a && a.teacherName });
      });
  }
  const counts: INyDiff['counts'] = [];
  for (let g = 1; g <= 3; g++) {
    const hb = curHr.filter((h) => h.grade === g).length;
    const ha = newHr ? newHr.filter((h) => h.grade === g).length : hb;
    const sb = curSt.filter((s) => s.grade === g).length;
    const sa = newSt ? newSt.filter((s) => s.grade === g).length : sb;
    if (hb || ha || sb || sa) counts.push({ grade: g, classesBefore: hb, classesAfter: ha, studentsBefore: sb, studentsAfter: sa });
  }
  let kept = 0;
  let added = 0;
  let removed = 0;
  let unknown = 0;
  if (newSt) {
    const cur: { [m: string]: true } = {};
    curSt.forEach((s) => {
      if (s.email) cur[lower(s.email)] = true;
    });
    const nxt: { [m: string]: true } = {};
    newSt.forEach((s) => {
      if (!s.email) {
        unknown++;
        return;
      }
      nxt[lower(s.email)] = true;
      if (cur[lower(s.email)]) kept++;
      else added++;
    });
    curSt.forEach((s) => {
      if (s.email && !nxt[lower(s.email)]) removed++;
    });
  }
  return { homerooms, counts, kept, added, removed, unknown };
}

// ---------------- 통합 자료 시트에 쓸 줄 ----------------

/** 교육정보부 통합 자료에는 쓰지 않는 개인정보 열 */
const PII_FIELDS: Field[] = ['birth', 'phone', 'parentPhone'];
/** 이름에 이 낱말이 들어간 열은 모두 개인정보로 본다(보호자 휴대전화·주소·주민등록번호·생년월일(6자리) 등) */
const PII_WORDS = ['전화', '연락처', '휴대', '핸드폰', '폰', 'hp', '모바일', 'mobile', 'phone', 'tel', '생년', '생일', '출생', '주민', '주소', '비상연락'];
export function isPiiHeader(h: string): boolean {
  const n = norm(h);
  if (!n) return false;
  return PII_FIELDS.some((f) => ALIAS[f].map(norm).indexOf(n) >= 0) || PII_WORDS.some((w) => n.indexOf(w) >= 0);
}

export interface INyRows {
  /** 통합 자료 시트의 머리글 순서대로 채운 줄 */
  rows: string[][];
  /** 채울 값이 없어 비워지는 열(머리글 이름) */
  blank: string[];
  /** 개인정보라 일부러 비우는 열 */
  pii: string[];
}

/**
 * 통합 자료 시트(target 머리글)에 쓸 줄을 만든다. 아는 열(학년·반·번호·이름·계정·담임 등)은 읽은 값으로,
 * 나머지 열은 올린 시트의 같은 이름 열 값으로 채운다. 같은 이름 열이 없으면 비운다(blank).
 */
export function rowsForSheet(target: string[], records: INyRecord[]): INyRows {
  const blank: string[] = [];
  const pii: string[] = [];
  const cols = target.map((h) => {
    const n = norm(h);
    const field = n ? (Object.keys(ALIAS) as Field[]).find((f) => ALIAS[f].map(norm).indexOf(n) >= 0) : undefined;
    return { n, field, pii: !!n && isPiiHeader(h), used: false };
  });
  const rows = records.map((r) =>
    cols.map((c) => {
      if (!c.n || c.pii) return '';
      const k = c.field ? r.known[c.field] : undefined;
      if (k !== undefined && k !== '') {
        c.used = true;
        return String(k);
      }
      // 앱이 읽은 칸(담임 이메일 등)이 비었으면 올린 칸 값을 그대로 쓰지 않는다(칸이 밀린 값이 들어가지 않게, 확인자 3회차)
      if (c.field && Object.prototype.hasOwnProperty.call(r.known, c.field)) return '';
      const v = r.raw[c.n];
      // 빈 값은 '쓴 열'로 세지 않는다(모든 줄이 빈 열은 '비워집니다'로 알림, 확인자 2회차)
      if (v !== undefined && v !== '') {
        c.used = true;
        return v;
      }
      return '';
    })
  );
  cols.forEach((c, i) => {
    if (c.pii) pii.push(target[i]);
    // 센스쿨 계정은 받기 전(2월)이면 모두 비어 있는 것이 보통이라 '비워집니다'로 알리지 않는다
    else if (c.n && !c.used && records.length && c.field !== 'sen') blank.push(target[i]);
  });
  return { rows, blank, pii };
}

export interface INyRecord {
  known: { [f: string]: string | number | undefined };
  raw: { [h: string]: string };
}

/** 학번 → 그 학번 학생들의 이름·동아리(같은 학번이 둘 이상이면 이름으로 가린다). formalName: 학생 시트 비고의 정식 이름 */
export type IClubKeep = { [id: string]: { name: string; club: string; formalName?: string }[] };

/**
 * keep에서 학번과 이름이 같은 학생의 동아리(없으면 빈 글자).
 * 이름은 앱 공통 규칙(띄어쓰기·영문 대소문자 무시, 비고의 정식 이름도 같은 학생 이름, 10회차 R10C-2)
 */
export function keptClub(keep: IClubKeep | undefined, id: string, name: string): string {
  const list = keep ? keep[id] || [] : [];
  const hit = list.filter((k) => sameStudentName(k, name));
  return hit.length ? joinClubCell(([] as string[]).concat(...hit.map((k) => splitClubCell(k.club)))) : '';
}

/**
 * keepClubs: 지금 '학생' 시트의 동아리 칸(학번 → 이름·동아리). 올린 학생 줄의 동아리 칸이 비었으면(열이 없거나 칸이 빔)
 * 학번과 이름이 같은 학생의 지금 동아리를 그대로 남긴다. 빈 칸은 '아직 정하지 않음'이라
 * 전입생만 더해 다시 올려도 앱에서 넣은 동아리가 지워지지 않게 한다(일부러 빼려면 앱의 동아리 고치기에서).
 */
export function studentRecords(
  list: INyStudent[],
  keepClubs?: IClubKeep,
  keepSen?: ISenKeep | ((s: INyStudent) => string),
  keepFormal?: (s: INyStudent) => string,
  keepName?: (s: INyStudent) => string
): INyRecord[] {
  return list
    .slice()
    .sort((a, b) => a.grade - b.grade || a.cls - b.cls || a.num - b.num)
    .map((s) => {
      // 센스쿨 계정: 올린 칸이 비었으면 지금 '학생' 시트 값을 이어받는다(칸이 밀리지 않게 늘 known에 둔다).
      // keepSen이 함수면 planSenCarry가 정한 값(지난 학번·지난 계정 열, MS 계정, 이름과 지난 학년), 표면 같은 학번·이름 학생의 값.
      // '지움'·'-'로 적은 학생은 이어받지 않고 비운다
      const sen = s.senAccount || (s.senClear ? '' : typeof keepSen === 'function' ? keepSen(s) : keptSen(keepSen, s.id, s.name));
      // 이름: 올린 이름이 지금 학생의 정식 이름이면 학생 시트 이름(부르는 이름)을 그대로 둔다(planSenCarry가 정함, 10회차 R10C-2·R10F-2)
      const name = (keepName && keepName(s)) || s.name;
      const known: INyRecord['known'] = { id: s.id, grade: s.grade, cls: s.cls, num: s.num, name, email: s.email || '', sen };
      if (s.club) known.club = s.club;
      else {
        const keep = keptClub(keepClubs, s.id, s.name);
        if (keep) known.club = keep;
      }
      // 정식 이름: 올린 비고에 '정식 이름' 머리말이 없으면 지금 '학생' 시트 같은 학생 비고의 정식 이름을 비고 끝에 이어 붙인다(9회차 R9F-3).
      // 머리말이 있으면 이어받지 않는다. '정식 이름: 없음'·'정식 이름: -'처럼 비운 값이면 그 토막을 지워 정식 이름을 없앤다(10회차 R10C-5·R10F-3)
      const up = str(s.raw[NOTE_KEY]);
      if (hasFormalLabel(up)) {
        const note = dropBlankFormal(up);
        return { known, raw: note === up ? s.raw : { ...s.raw, [NOTE_KEY]: note } };
      }
      const formal = keepFormal ? keepFormal(s) : '';
      if (formal) return { known, raw: { ...s.raw, [NOTE_KEY]: up ? `${up}, ${FORMAL_NAME_LABEL}: ${formal}` : `${FORMAL_NAME_LABEL}: ${formal}` } };
      return { known, raw: s.raw };
    });
}

/** 학번 → 그 학번 학생들의 이름·센스쿨 계정(같은 학번이 둘 이상이면 이름으로 가린다) */
export type ISenKeep = { [id: string]: { name: string; sen: string }[] };

/** keep에서 학번과 이름이 같은 학생 한 명의 센스쿨 계정(없거나 둘 이상이면 빈 글자) */
export function keptSen(keep: ISenKeep | undefined, id: string, name: string): string {
  const list = keep ? keep[id] || [] : [];
  const sq = (v: string): string => String(v || '').replace(/\s/g, '');
  const hit = list.filter((k) => sq(k.name) === sq(name) && k.sen);
  return hit.length === 1 ? hit[0].sen : '';
}

/** 지금 '학생' 시트 줄에서 학번 → 이름·센스쿨 계정(칸이 찬 학생만). 같은 학년도 명단을 다시 올릴 때 빈 칸을 지우지 않게 쓴다 */
export function senInStudentSheet(rows: string[][]): ISenKeep {
  const out: ISenKeep = {};
  readStudents(rows).list.forEach((s) => {
    if (s.senAccount) (out[s.id] = out[s.id] || []).push({ name: s.name, sen: s.senAccount });
  });
  return out;
}

export interface ISenCarry {
  /** 올린 학생 → 이어받은 센스쿨 계정(올린 칸이 비었을 때만 쓴다) */
  senOf: (s: INyStudent) => string;
  /** 올린 칸이 비었는데 지금 값을 이어받은 학생 수 */
  carried: number;
  /** 지금 시트에 센스쿨 계정이 있는데 새 명단에서 그 학생을 찾지 못해 비워지는 학생 수 */
  dropped: number;
  /** dropped 가운데 지금 3학년(다른 학년도면 졸업생일 수 있음) */
  droppedTop: number;
  /** 지금 시트에 센스쿨 계정이 하나라도 있는지 */
  any: boolean;
  /** carried 가운데 이름과 지난 학년으로만 찾은 학생 수(확인해 달라고 따로 알린다, 검토 7회차 H1) */
  byName?: number;
  /** 올린 학생 → 이어받을 정식 이름(지금 '학생' 시트 같은 학생 비고의 '정식 이름:', 올린 비고에 정식 이름이 없을 때만 쓴다, 9회차 R9F-3) */
  formalOf?: (s: INyStudent) => string;
  /** 정식 이름을 이어받는 학생 수 */
  formalCarried?: number;
  /** formalCarried 가운데 이름과 지난 학년으로만 찾은 학생 수 */
  formalByName?: number;
  /** 지금 시트에 정식 이름이 있는데 새 명단에서 그 학생을 찾지 못해(또는 둘 이상이 가리켜) 이어받지 못한 학생 수 */
  formalDropped?: number;
  /** 같은 학년도 명단인지(미리 보기에서 학번을 '지금 학번'·'지난 학번'으로 밝힘) */
  sameYear?: boolean;
  /** 미리 보기에 보일 학번 목록(10회차 R10U-1): 정식 이름을 이어받는 학생(새 학번)·그 가운데 이름과 지난 학년으로만 찾은 학생(새 학번)·이어받지 못한 학생(지금 시트 학번) */
  formalIds?: { carried: string[]; byName: string[]; dropped: string[]; cleared: string[]; nameKept: string[] };
  /** 올린 학생 → 그대로 둘 학생 시트 이름(올린 이름이 지금 학생의 정식 이름일 때만, 10회차 R10C-2·R10F-2) */
  nameOf?: (s: INyStudent) => string;
}

/** 올린 명단에서 이 학생이 유급(같은 학년 다시 다님)으로 적혔는지('유급' 열이 있을 때만) */
const REPEAT_COL = ['유급', '유급여부', '유급생'].map(norm);
const repeatOf = (s: INyStudent): boolean => {
  const raw = s.raw || {};
  return REPEAT_COL.some((k) => /^(y|yes|o|v|예|네|유급|1|true|○|●|✓|✔)$/i.test(str(raw[k]).replace(/\s/g, '')));
};

/** 지금 '학생' 시트 학생과 올린 명단 학생의 짝 */
export interface ISamePairs {
  cur: INyStudent[];
  /** 지금 학생의 정식 이름(비고, 없으면 빈 글자) */
  curFormal: string[];
  /** 올린 학생 차례 → 지금 학생 차례(못 찾으면 -1) */
  picks: number[];
  /** 지금 학생 차례 → 그 학생을 가리킨 올린 학생 수(둘 이상이면 짝으로 쓰지 않는다) */
  claims: { [i: number]: number };
  /** 이름과 지난 학년으로만 찾은 올린 학생 차례 */
  viaName: { [k: number]: true };
}

/** 올해 처음 바꿀 때 남긴 짝(사진 옮기기 짝 목록): 지난해 학번 a → 그때 새 학번 b */
export interface ILastPair {
  a: string;
  af?: string;
  b: string;
  bn: string;
  ask?: boolean;
  no?: boolean;
}

/** 올린 줄의 '지난 학번'(없으면 '지난 계정' 26_10103@… 속 학번) */
const lastIdOf = (s: INyStudent): string => prevIdOf(s) || (/^\d{2}_(\d{5})@/.exec(prevMailOf(s)) || ['', ''])[1];

/**
 * 같은 학생 찾기(규칙은 planSenCarry 설명의 1)~4)). 센스쿨 계정·정식 이름과 동아리·사진 옮기기가 같은 짝을 쓴다.
 * last: 같은 학년도 명단을 다시 올릴 때(임시 → 확정) 올해 처음 바꾸며 남긴 짝 목록. 확정 명단의 '지난 학번'에는 보통 지난해 학번이
 * 적혀 있어, 지금 시트에서 못 찾으면 이것으로 잇는다
 */
export function pairStudents(curRows: string[][] | undefined, list: INyStudent[], sameYear: boolean, last?: ILastPair[]): ISamePairs {
  const cur = curRows ? readStudents(curRows).list : [];
  // 이름 비교는 앱 공통 규칙(띄어쓰기·영문 대소문자 무시, 지금 시트 비고의 정식 이름도 같은 학생 이름, 8회차 A·9회차 R9F-3)
  const sq = (v: string | undefined): string => studentNameKey(v);
  const curFormal = cur.map((c) => formalNameFromNote(c.raw[NOTE_KEY]) || '');
  const lower = (v: string | undefined): string => String(v || '').trim().toLowerCase();
  const by: { [k: string]: number[] } = {};
  const add = (k: string, i: number): void => {
    (by[k] = by[k] || []).push(i);
  };
  cur.forEach((c, i) => {
    const names = studentNameKeys({ name: c.name, formalName: curFormal[i] });
    if (sameYear) names.forEach((n) => add(`i:${c.id}|${n}`, i));
    add(`p:${c.id}`, i);
    if (c.email) add(`e:${lower(c.email)}`, i);
    names.forEach((n) => add(`n:${n}|${c.grade}`, i));
  });
  const one = (k: string): number => (by[k] && by[k].length === 1 ? by[k][0] : -1);
  const sameName = (i: number, s: INyStudent): boolean => i >= 0 && sameStudentName({ name: cur[i].name, formalName: curFormal[i] }, s.name);
  // 올린 명단 쪽에서도 이름·(찾을) 학년이 한 명뿐인지
  const wantGrade = (s: INyStudent): number => (repeatOf(s) ? s.grade : s.grade - 1);
  const upCount: { [k: string]: number } = {};
  if (!sameYear) list.forEach((s) => (upCount[`${sq(s.name)}|${wantGrade(s)}`] = (upCount[`${sq(s.name)}|${wantGrade(s)}`] || 0) + 1));
  // 지난 학번·지난 계정 열에 한 명이라도 값을 적었으면 그 칸이 빈 학생은 새로 온 학생이라 이름으로 찾지 않는다.
  // 머리글만 있고 모두 비었으면(빈 양식 그대로) 이름과 지난 학년으로 찾는다(검토 8회차 I2)
  const prevCols = hasPrevValues(list);
  const viaName: { [k: number]: true } = {};
  const pick = (s: INyStudent, k: number): number => {
    if (sameYear) {
      const i = one(`i:${s.id}|${sq(s.name)}`);
      if (i >= 0) return i;
    }
    const pid = prevIdOf(s);
    if (pid) {
      const i = one(`p:${pid}`);
      if (sameName(i, s)) return i;
    }
    const pm = prevMailOf(s);
    if (pm) {
      const i = one(`e:${pm}`);
      if (sameName(i, s)) return i;
    }
    if (s.email) {
      // 주소가 같아도 이름이 다르면 다른 학생(지난해 같은 학번이던 학생의 주소일 수 있음)
      const i = one(`e:${lower(s.email)}`);
      if (sameName(i, s)) return i;
    }
    if (!sameYear && s.name && !(prevCols && prevBlankOf(s))) {
      const nk = `${sq(s.name)}|${wantGrade(s)}`;
      if (upCount[nk] === 1) {
        const i = one(`n:${nk}`);
        if (i >= 0) viaName[k] = true;
        return i;
      }
    }
    return -1;
  };
  const picks = list.map(pick);
  if (sameYear && last)
    list.forEach((s, k) => {
      const id = picks[k] < 0 && lastIdOf(s);
      const p = id ? last.filter((x) => x.a === id && !x.ask && !x.no && sameStudentName({ name: x.bn, formalName: x.af }, s.name))[0] : undefined;
      if (p) cur.forEach((c, i) => c.id === p.b && sameName(i, s) && (picks[k] = i));
    });
  const claims: { [i: number]: number } = {};
  picks.forEach((i) => {
    if (i >= 0) claims[i] = (claims[i] || 0) + 1;
  });
  return { cur, curFormal, picks, claims, viaName };
}

/**
 * 새 학년도 바꾸기에서 지금 '학생' 시트(curRows)의 센스쿨 계정을 올린 명단(list)으로 이어받는다(검토 6회차 G1).
 * MS 계정은 '학년도 뒤 두 자리_지금 학번'이라 학년 전환 때 학번과 함께 바뀌고, '학생' 시트에는 생년월일이 없다.
 * 그래서 같은 학생을 이 순서로 찾는다(같은 학년도면 학번·이름을 맨 먼저 본다).
 *  1) 올린 명단의 '지난 학번'·'지난 계정' 열(학생 계정 화면과 같은 규칙)을 지금 시트의 학번·MS 계정과 맞춘다(이름도 같을 때)
 *  2) MS 계정이 똑같고 이름도 같은 학생(아직 주소를 바꾸기 전이거나 두 쪽 모두 바꾼 뒤)
 *  3) 다른 학년도면 이름이 같고 지금 학년이 새 학년보다 하나 낮은 학생('유급' 열에 표시한 학생은 같은 학년).
 *     두 쪽 모두에서 그 이름·학년 학생이 한 명뿐일 때만
 *     올린 명단의 '지난 학번'·'지난 계정' 열에 한 명이라도 값이 있는데 그 학생 줄이 비었으면 새로 온 학생(전입생)으로 보고 이 단계를 건너뛴다
 *     (검토 7회차 H1, 8회차 I2: 머리글만 있고 모두 비었으면 이 규칙을 쓰지 않음)
 *  4) 그래도 없으면 비운다. 지금 시트의 한 학생을 둘 이상이 가리키면 모두 비운다(엉뚱한 학생에게 넘어가지 않게).
 */
export function planSenCarry(curRows: string[][] | undefined, list: INyStudent[], sameYear: boolean, last?: ILastPair[]): ISenCarry {
  const { cur, curFormal, picks, claims, viaName } = pairStudents(curRows, list, sameYear, last);
  const used: { [i: number]: true } = {};
  const got: { [row: number]: string } = {};
  const gotFormal: { [row: number]: string } = {};
  const formalKept: { [i: number]: true } = {};
  const gotName: { [row: number]: string } = {};
  const ids: Required<ISenCarry>['formalIds'] = { carried: [], byName: [], dropped: [], cleared: [], nameKept: [] };
  let formalByName = 0;
  let carried = 0;
  let byName = 0;
  let formalCarried = 0;
  list.forEach((s, k) => {
    const i = picks[k];
    if (i < 0 || claims[i] !== 1) return;
    used[i] = true;
    if (!s.senAccount && !s.senClear && cur[i].senAccount) {
      got[s.row] = cur[i].senAccount as string;
      carried++;
      if (viaName[k]) byName++;
    }
    // 정식 이름: 센스쿨 계정과 같은 학생에게 넘긴다. 이름과 지난 학년으로만 찾은 학생은 따로 세어 확인해 달라고 알린다
    if (!curFormal[i]) return;
    formalKept[i] = true;
    const up = str(s.raw[NOTE_KEY]);
    const upFormal = formalNameFromNote(up);
    // 올린 이름이 지금 정식 이름(나이스 명단 그대로)이고 학생 시트 이름과 다르면 학생 시트 이름(부르는 이름)을 그대로 둔다.
    // 올린 비고가 정식 이름을 지우거나 다른 정식 이름을 적었으면 올린 이름을 쓴다(10회차 R10C-2·R10F-2)
    const nk = studentNameKey(s.name);
    if (nk !== studentNameKey(cur[i].name) && nk === studentNameKey(curFormal[i]) && (!hasFormalLabel(up) || studentNameKey(upFormal) === nk)) {
      gotName[s.row] = cur[i].name;
      ids.nameKept.push(s.id);
    }
    if (hasFormalLabel(up)) {
      if (!upFormal) ids.cleared.push(s.id);
      return;
    }
    gotFormal[s.row] = curFormal[i];
    formalCarried++;
    ids.carried.push(s.id);
    if (viaName[k]) {
      formalByName++;
      ids.byName.push(s.id);
    }
  });
  // 다른 학년도면 지금 3학년(졸업생)은 빠지는 것이 보통이라 세지 않는다
  cur.forEach((c, i) => {
    if (curFormal[i] && !formalKept[i] && (sameYear || c.grade !== 3)) ids.dropped.push(c.id);
  });
  const formalDropped = ids.dropped.length;
  const lost = cur.map((c, i) => (c.senAccount && !used[i] ? i : -1)).filter((i) => i >= 0);
  return {
    senOf: (s) => got[s.row] || '',
    carried,
    dropped: lost.length,
    droppedTop: sameYear ? 0 : lost.filter((i) => cur[i].grade === 3).length,
    any: cur.some((c) => !!c.senAccount),
    byName,
    formalOf: (s) => gotFormal[s.row] || '',
    formalCarried,
    formalByName,
    formalDropped,
    sameYear,
    formalIds: ids,
    nameOf: (s) => gotName[s.row] || ''
  };
}

/** 미리 보기 줄(지금 시트에 센스쿨 계정이 하나도 없으면 undefined) */
export function senCarryText(c: ISenCarry): string | undefined {
  if (!c.any) return undefined;
  const how = c.sameYear
    ? "번호가 바뀐 학생은 올린 명단의 '지난 학번'에 지금 '학생' 시트의 학번을 적으면 이어받습니다."
    : "같은 학생은 올린 명단의 '지난 학번'·'지난 계정' 열, 똑같은 MS 계정, 이름과 지난 학년(한 명뿐일 때) 순서로 찾습니다. '지난 학번'·'지난 계정' 열(학생 명단 빈 양식에 있음)에 지난해 학번이나 MS 계정을 적으면 정확히 이어받습니다. 모두 비워 두면 이름과 지난 학년으로 찾고, 한 명이라도 적으면 빈 학생은 새로 온 학생으로 봅니다.";
  const top = c.droppedTop ? ` 비워지는 학생 가운데 ${c.droppedTop}명은 지금 3학년(졸업생)입니다.` : '';
  const tail = c.dropped ? ` ${how}${top} 비워진 학생은 3월에 학번·센스쿨 계정 파일을 '학기 중 다시 올리기'로 올려 채웁니다.` : '';
  // 이름과 지난 학년으로만 찾은 학생은 따로 알린다(동명이인·전입생이 섞일 수 있음, 검토 7회차 H1, 8회차 I3)
  const named = c.byName ? ` 이어받은 ${c.carried}명 가운데 ${c.byName}명은 이름과 지난 학년으로만 찾았습니다. 정확히 하려면 모든 학생의 '지난 학번' 열을 채워 다시 올려 주세요(한 명이라도 적으면 '지난 학번'이 빈 학생은 새로 온 학생으로 봅니다).` : '';
  return `센스쿨 계정 ${c.carried}명 이어받음, ${c.dropped}명 비워짐.${named}${tail}`;
}

/**
 * 미리 보기 줄: 정식 이름(학생 시트 비고) 이어받기(이어받거나 못 받거나 지우거나 이름을 그대로 둔 학생이 없으면 undefined, 9회차 R9F-3).
 * 누구인지 학번을 함께 보인다(10명 넘으면 '외 N명', 이름은 보이지 않음, 10회차 R10U-1)
 */
export function formalCarryText(c: ISenCarry): string | undefined {
  const ids = c.formalIds || { carried: [], byName: [], dropped: [], cleared: [], nameKept: [] };
  const kept = c.formalCarried || 0;
  const lost = c.formalDropped || 0;
  if (!kept && !lost && !ids.cleared.length && !ids.nameKept.length) return undefined;
  // 새 학년도면 어느 학번인지 늘 밝힌다(이어받는 쪽은 새 학번, 이어받지 못한 쪽은 지난 학번, 11회차 R11U-16)
  const newYear = c.sameYear === false;
  const list = (l: string[], what = newYear ? '새 학번' : '학번'): string => (l.length ? `(${what} ${allNames(l, '명', 10)})` : '');
  const was = newYear ? '지난 학번' : '학번';
  const named = c.formalByName ? ` 그 가운데 ${c.formalByName}명${list(ids.byName, '새 학번')}은 이름과 지난 학년으로만 찾았으니 바꾼 뒤 '학생' 시트 비고를 확인해 주세요.` : '';
  const head = kept ? `올린 비고에 정식 이름이 없는 학생 ${kept}명${list(ids.carried)}은 지금 '학생' 시트 비고의 '${FORMAL_NAME_LABEL}: …'을 이어받습니다.${named}` : '';
  const name = ids.nameKept.length
    ? ` 올린 이름이 지금 비고의 정식 이름과 같은 학생 ${ids.nameKept.length}명${list(ids.nameKept)}은 학생 시트 이름(부르는 이름)을 그대로 둡니다.`
    : '';
  const cleared = ids.cleared.length ? ` 올린 비고에 '${FORMAL_NAME_LABEL}: 없음'처럼 적은 학생 ${ids.cleared.length}명${list(ids.cleared)}은 정식 이름을 지웁니다.` : '';
  const tail = lost
    ? ` 지금 비고에 정식 이름이 있는 학생 ${lost}명${list(ids.dropped, was)}은 새 명단에서 같은 학생을 확실히 찾지 못해 이어받지 않습니다. 바꾼 뒤 새 명단에서 이 학생들의 '학생' 시트 비고에 '${FORMAL_NAME_EXAMPLE}'처럼 다시 적어 주세요.`
    : '';
  return (head + name + cleared + tail).trim();
}

/**
 * 학번과 센스쿨 계정만 있는 시트(학기 중 다시 올리기, 3월에 받은 SEN스쿨 아이디)의 머리글 줄(없으면 -1).
 * 이름·학년·반·번호·MS 계정은 함께 있어도 되고, 생년월일·전화·동아리가 있으면 이 모양으로 보지 않는다.
 */
export function senSheetHeader(rows: string[][]): number {
  return headerRow(rows, (h) => has(h, 'id') && has(h, 'sen') && !has(h, 'birth') && !has(h, 'phone') && !has(h, 'parentPhone') && !has(h, 'club') && !hasAll(h, ['개설강의실']));
}

/** 학번과 센스쿨 계정 열이 함께 있는 머리글 줄(다른 열이 있어도 됨, 없으면 -1). '학생' 시트 속 센스쿨 계정 열을 찾을 때 쓴다 */
export function senColumnHeader(rows: string[][]): number {
  return headerRow(rows, (h) => has(h, 'id') && has(h, 'sen'));
}

/** 앞 30줄 가운데 센스쿨 계정 머리글이 있는 줄이 있는지 */
export function hasSenColumn(rows: string[][]): boolean {
  return headerRow(rows, (h) => has(h, 'sen')) >= 0;
}

/** members(학번·이름·동아리) → IClubKeep(동아리가 있는 학생만) */
export function clubKeepOf(members: { id: string; name: string; club: string }[]): IClubKeep {
  const keep: IClubKeep = {};
  members.forEach((m) => {
    if (!m.id || !m.club) return;
    (keep[m.id] = keep[m.id] || []).push({ name: m.name, club: m.club });
  });
  return keep;
}

/**
 * 올린 학생 줄의 동아리 값이 앱에서 넣어 둔 동아리(app)를 바꾸는 학생의 학번(검토 2회차 Y11).
 * 올린 칸이 차 있고 앱 동아리와 다르면 바뀐다. blankLoses면(동아리 편성을 함께 올려 칸 전체를 그 편성으로 채울 때)
 * 올린 칸이 비어도 앱 동아리가 없어지므로 센다.
 */
export function replacedClubs(records: INyRecord[], app: IClubKeep | undefined, blankLoses?: boolean): string[] {
  if (!app) return [];
  const norm = (v: string): string =>
    splitClubCell(v)
      .map((x) => x.replace(/\s/g, ''))
      .sort()
      .join(',');
  const out: string[] = [];
  records.forEach((r) => {
    const id = String(r.known.id || '');
    const was = keptClub(app, id, String(r.known.name || ''));
    if (!was) return;
    const now = String(r.known.club || '');
    if (!now && !blankLoses) return;
    if (norm(now) !== norm(was) && out.indexOf(id) < 0) out.push(id);
  });
  return out;
}

/**
 * 학생 동아리 편성만 올려 지금 동아리(keep: 학생 시트 동아리 칸이나 앱 설정 폴더 파일)를 통째로 바꿀 때
 * 동아리가 바뀌거나 비워지는 학생(학번). 올린 편성에 없는 학생과 학번은 같은데 이름이 다른 학생은 비워진다
 */
export function clubUploadReplaced(keep: IClubKeep | undefined, members: string[][]): { ids: string[]; cleared: string[] } {
  const ids: string[] = [];
  const cleared: string[] = [];
  if (!keep) return { ids, cleared };
  const sq = (v: string): string => String(v || '').replace(/\s/g, '');
  const normSet = (v: string[]): string =>
    ([] as string[])
      .concat(...v.map((x) => splitClubCell(x)))
      .map(sq)
      .filter((x, i, a) => x && a.indexOf(x) === i)
      .sort()
      .join(',');
  Object.keys(keep).forEach((id) =>
    keep[id].forEach((k) => {
      if (!splitClubCell(k.club).length) return;
      const want = members.filter((m) => String(m[0] || '').trim() === id && sq(m[1]) === sq(k.name)).map((m) => String(m[2] || ''));
      if (normSet(want) === normSet([k.club])) return;
      if (ids.indexOf(id) < 0) ids.push(id);
      if (!normSet(want) && cleared.indexOf(id) < 0) cleared.push(id);
    })
  );
  return { ids, cleared };
}

/** clubUploadReplaced 결과를 미리 보기에 알릴 글(없으면 undefined, 학번은 8개까지) */
export function clubUploadReplacedText(r: { ids: string[]; cleared: string[] }, where: string): string | undefined {
  if (!r.ids.length) return undefined;
  const head = r.ids.slice(0, 8).join(', ');
  return `올린 학생 동아리 편성이 ${where}의 동아리를 바꾸는 학생이 ${r.ids.length}명 있습니다(${head}${r.ids.length > 8 ? ' 외' : ''})${
    r.cleared.length ? `. 그 가운데 ${r.cleared.length}명은 올린 편성에 없어(또는 이름이 달라) 동아리가 비워집니다` : ''
  }. 바꾸기를 하면 올린 편성대로 바뀝니다.`;
}

/**
 * 올린 학생 명단에만 있고 통합 자료 '학생' 시트에는 없는 열(값이 있는 열만, 개인정보 열은 뺌).
 * 이 열은 '학생' 시트에 넣지 않으므로 미리 보기에 알린다
 */
export function droppedStudentColumns(rows: string[][], target: string[]): string[] {
  const h = headerRow(rows, isStudentReadHead);
  if (h < 0) return [];
  const fieldOf = (n: string): string | undefined => (n ? (Object.keys(ALIAS) as Field[]).find((f) => ALIAS[f].map(norm).indexOf(n) >= 0) : undefined);
  const tn = target.map(norm).filter((x) => x);
  const tf = tn.map(fieldOf).filter((x) => x);
  const out: string[] = [];
  (rows[h] || []).forEach((head, i) => {
    const n = norm(head);
    // '지난 학번'·'지난 계정'은 같은 학생을 찾는 데만 쓰는 열이라 알리지 않는다(양식에 있는 열, 검토 7회차 H11)
    if (!n || isPiiHeader(head) || isPrevHeader(head)) return;
    const f = fieldOf(n);
    if (tn.indexOf(n) >= 0 || (f && tf.indexOf(f) >= 0)) return;
    if (!rows.slice(h + 1).some((r) => str((r || [])[i]) !== '')) return;
    if (out.indexOf(str(head)) < 0) out.push(str(head));
  });
  return out;
}

/** replacedClubs 결과를 미리 보기에 알릴 글(없으면 undefined) */
export function replacedClubsText(ids: string[]): string | undefined {
  if (!ids.length) return undefined;
  const head = ids.slice(0, 8).join(', ');
  return `올린 동아리 값이 앱에서 넣어 둔 동아리를 바꾸는 학생이 ${ids.length}명 있습니다(${head}${ids.length > 8 ? ' 외' : ''}). 바꾸기를 하면 올린 값으로 바뀝니다.`;
}

/**
 * 동아리 칸이 빈 학생 줄을 members(학번·이름·동아리)로 채운다(학번과 이름이 같은 학생만, 찬 칸은 그대로).
 * 새 학년도 '학생' 시트를 바꿀 때 그 학년도에 앱에서 미리 넣어 둔 동아리(앱 설정 폴더)를 옮기는 데 쓴다.
 * header·rows: 통합 자료 '학생' 시트 머리글과 쓸 줄(INySheetPlan). 동아리 열이 없으면 그대로
 */
export function fillBlankClubs(header: string[], rows: string[][], members: { id: string; name: string; club: string }[]): { rows: string[][]; filled: number } {
  const ki = colOf(header, 'club');
  if (ki < 0 || !members.length) return { rows, filled: 0 };
  const keep: IClubKeep = {};
  members.forEach((m) => {
    if (!m.id || !m.club) return;
    (keep[m.id] = keep[m.id] || []).push({ name: m.name, club: m.club });
  });
  const ii = colOf(header, 'id');
  const gi = colOf(header, 'grade');
  const ci = colOf(header, 'cls');
  const ni = colOf(header, 'num');
  const nm = colOf(header, 'name');
  let filled = 0;
  const out = rows.map((r) => {
    if (str(r[ki]) || nm < 0) return r;
    let id = ii >= 0 ? str(r[ii]).replace(/\s/g, '') : '';
    if (!/^\d{5}$/.test(id) && gi >= 0 && ci >= 0 && ni >= 0) {
      const g = num(r[gi]);
      const c = num(r[ci]);
      const n = num(r[ni]);
      if (!isNaN(g) && !isNaN(c) && !isNaN(n)) id = studentId(g, c, n);
    }
    const club = /^\d{5}$/.test(id) ? keptClub(keep, id, str(r[nm])) : '';
    if (!club) return r;
    filled++;
    const next = r.slice();
    while (next.length <= ki) next.push('');
    next[ki] = club;
    return next;
  });
  return { rows: out, filled };
}

/**
 * 함께 올린 학생 동아리 편성(학번·이름·동아리명 줄, 그 학년도 전체)을 '학생' 시트 동아리 칸에 넣는다.
 * 학번과 이름이 함께 같은 학생에게만 넣고(같은 학번 두 줄이면 이름으로 가림), 편성에 없는 학생 동아리 칸은 비운다.
 * missing: 학생 명단에서 찾지 못한 편성 줄의 학번
 */
export function putClubsInRecords(records: INyRecord[], members: string[][]): { put: number; missing: string[] } {
  const key = (v: unknown): string => String(v === undefined || v === null ? '' : v).replace(/\s/g, '');
  const by = new Map<INyRecord, string[]>();
  const missing: string[] = [];
  let put = 0;
  members.forEach((m) => {
    const id = key(m[0]);
    const name = key(m[1]);
    const club = String(m[2] || '').trim();
    if (!id || !club) return;
    // 이름은 학생 시트 이름이나 비고의 정식 이름(나이스 편성표의 정식 이름도 같은 학생, 10회차 R10C-2)
    const at = records.filter((r) => key(r.known.id) === id && sameStudentName({ name: String(r.known.name || ''), formalName: formalNameFromNote(str(r.raw[NOTE_KEY])) }, name));
    if (at.length !== 1) {
      if (missing.indexOf(id) < 0) missing.push(id);
      return;
    }
    const cur = by.get(at[0]) || [];
    cur.push(club);
    by.set(at[0], cur);
    put++;
  });
  records.forEach((r) => (r.known.club = joinClubCell(by.get(r) || [])));
  return { put, missing };
}

/**
 * 같은 학년도 명단을 다시 올릴 때 이어받을 동아리: 지금 '학생' 시트 동아리 칸에, 반·번호가 바뀐 학생(센스쿨 계정과 같은 짝, pairStudents)은 새 학번으로도 넣는다.
 * lost: 동아리가 있는데 새 명단에서 같은 학생인지 알 수 없어 비워지는 학생의 지금 학번(새 명단에 이름도 학번도 없는 전출생은 세지 않음)
 */
export function clubsForSameYear(curRows: string[][], list: INyStudent[], last?: ILastPair[]): { keep: IClubKeep; lost: string[] } {
  const keep = clubsInStudentSheet(curRows);
  const { cur, curFormal, picks, claims } = pairStudents(curRows, list, true, last);
  list.forEach((s, k) => {
    const c = cur[picks[k]];
    if (!c || claims[picks[k]] !== 1 || c.id === s.id || !c.club) return;
    (keep[s.id] = keep[s.id] || []).push({ name: c.name, club: c.club, ...(curFormal[picks[k]] ? { formalName: curFormal[picks[k]] } : {}) });
  });
  const lost: string[] = [];
  cur.forEach((c, i) => {
    if (!c.club || claims[i] === 1 || lost.indexOf(c.id) >= 0) return;
    const same = (s: INyStudent): boolean => sameStudentName({ name: c.name, formalName: curFormal[i] }, s.name);
    if (list.some((s) => s.id === c.id && same(s))) return;
    if (list.some((s) => !s.club && (s.id === c.id || same(s)) && !keptClub(keep, s.id, s.name))) lost.push(c.id);
  });
  return { keep, lost };
}

/** clubsForSameYear의 lost를 미리 보기에 알릴 글(없으면 undefined) */
export function lostClubsText(ids: string[]): string | undefined {
  if (!ids.length) return undefined;
  return `지금 동아리가 있는 학생 ${ids.length}명(지금 학번 ${allNames(ids, '명', 10)})은 새 명단에서 같은 학생인지 알 수 없어 동아리 칸이 비워집니다. 올린 명단의 '지난 학번'에 지금 학번을 적으면 이어받고, 그대로 바꾸면 앱에서 동아리를 다시 넣어 주세요.`;
}

/** 지금 '학생' 시트 줄에서 학번 → 이름·동아리(동아리 칸이 찬 학생만, 같은 학번 여러 줄도 모두) */
export function clubsInStudentSheet(rows: string[][]): IClubKeep {
  const out: IClubKeep = {};
  readStudents(rows).list.forEach((s) => {
    const formalName = formalNameFromNote(s.raw[NOTE_KEY]);
    if (s.club) (out[s.id] = out[s.id] || []).push({ name: s.name, club: s.club, ...(formalName ? { formalName } : {}) });
  });
  return out;
}

export function homeroomRecords(list: INyHomeroom[]): INyRecord[] {
  return list
    .slice()
    .sort((a, b) => a.grade - b.grade || a.cls - b.cls)
    .map((h) => ({ known: { grade: h.grade, cls: h.cls, teacher: h.teacherName, teacherEmail: h.teacherEmail || '', email: h.teacherEmail || '' }, raw: h.raw || {} }));
}

/** 수업 시트(이동반 편성·학생편성현황)는 같은 이름 열끼리 그대로 옮긴다 */
export function sheetRecords(rows: string[][], isHead: 'course' | 'enroll'): INyRecord[] {
  const h = headerRow(rows, isHead === 'course' ? isCourseHead : isEnrollHead);
  if (h < 0) return [];
  const H = rows[h];
  const out: INyRecord[] = [];
  for (let r = h + 1; r < rows.length; r++) {
    const row = rows[r] || [];
    if (!row.some((v) => str(v))) continue;
    out.push({ known: {}, raw: rawOf(H, row) });
  }
  return out;
}

/** 통합 자료 시트의 머리글 줄 찾기(앱이 읽는 방법과 같게) */
export function targetHeader(rows: string[][], kind: 'homeroom' | 'student' | 'course' | 'enroll'): number {
  const t = { homeroom: (h: string[]) => hasAll(h, ['학년', '반']) && has(h, 'teacher'), student: (h: string[]) => hasAll(h, ['학년', '반', '번호']) && has(h, 'name'), course: isCourseHead, enroll: isEnrollHead }[kind];
  return headerRow(rows, t);
}

/** 수업(학생편성현황)에서 학년도·학기 표시(시트 이름 보조용) */
export function enrollTerm(rows: string[][]): string | undefined {
  const h = headerRow(rows, isEnrollHead);
  if (h < 0) return undefined;
  const H = rows[h].map(norm);
  const yi = H.indexOf('학년도');
  const si = H.indexOf('학기');
  const r = rows[h + 1] || [];
  const y = yi >= 0 ? num(str(r[yi])) : NaN;
  const s = si >= 0 ? num(str(r[si])) : NaN;
  if (isNaN(y)) return undefined;
  return isNaN(s) ? `${y}` : `${y}-${s}`;
}

// ---------------- 우리 반(학생 상세·동아리) 파일 ----------------

export const DETAIL_FOLDER = '우리 반';
export const DETAIL_HEADERS = ['학년', '반', '번호', '이름', '학번', 'MS 계정', '생년월일', '학생 전화', '보호자 전화', '비고'];
/** 2.2 이전 한 파일 모양(옛 양식으로 올려도 읽음) */
export const CLUB_HEADERS = ['학번', '이름', '동아리명', '지도 교사', '지도 교사 이메일'];
export const CLUB_LIST_HEADERS = ['동아리명', '담당 교사', '담당 교사 이메일', '수업 위치'];
export const CLUB_MEMBER_HEADERS = ['학번', '이름', '동아리명'];
export const CLUB_LIST_FILE = '동아리 목록.xlsx';
export const CLUB_MEMBER_FILE = '학생 동아리 편성.xlsx';
export const detailFileName = (g: number, c: number): string => `학생 상세 ${g}-${c}.xlsx`;

export function detailRows(list: INyStudent[], g: number, c: number): string[][] {
  return list
    .filter((s) => s.grade === g && s.cls === c)
    .sort((a, b) => a.num - b.num)
    .map((s) => [String(s.grade), String(s.cls), String(s.num), s.name, s.id, s.email || '', s.birth || '', s.phone || '', s.parentPhone || '', '']);
}

const splitList = (v: string, re: RegExp): string[] => v.split(re).map((x) => x.trim());

/**
 * 새 학년도 바꾸기에 쓸 동아리 두 파일의 줄(머리글 빼고, 2.3.0).
 * - dir: 동아리 목록. 함께 올린 목록, 없으면 옛 한 파일 모양의 학생 줄 지도 교사로 만든다. 둘 다 없으면 undefined(지금 목록 그대로)
 * - members: 학생 동아리 편성(학번 순, 같은 학생·동아리는 한 줄). 동아리 이름은 목록에 적힌 대로 맞춘다
 * people: 학교 계정(이름·이메일). 담당 교사 이메일이 비면 이름이 한 분과만 맞을 때 채운다
 */
export function clubPlanRows(
  list: INyClub[] | undefined,
  dirList: INyClubInfo[] | undefined,
  people: { name: string; email: string }[] = []
): { dir?: string[][]; members?: string[][]; filled: number } {
  const dirBy: { [k: string]: { club: string; t: string[]; e: string[]; place: string } } = {};
  const order: string[] = [];
  const addTeachers = (d: { t: string[]; e: string[] }, names: string, emails: string): void => {
    const es = splitList(emails, /[,;/]/);
    splitList(names, /[,/·]/)
      .filter((x) => x)
      .forEach((t, i) => {
        if (d.t.indexOf(t) >= 0) return;
        d.t.push(t);
        d.e.push(es[i] || '');
      });
  };
  const put = (club: string): { club: string; t: string[]; e: string[]; place: string } => {
    const k = norm(club);
    if (!dirBy[k]) {
      dirBy[k] = { club, t: [], e: [], place: '' };
      order.push(k);
    }
    return dirBy[k];
  };
  if (dirList && dirList.length)
    dirList.forEach((c) => {
      if (dirBy[norm(c.club)]) return;
      const d = put(c.club);
      addTeachers(d, c.teacher, c.teacherEmail);
      d.place = c.place;
    });
  else if (list && list.some((c) => !!c.teacher)) list.forEach((c) => addTeachers(put(c.club), c.teacher, c.teacherEmail));
  let filled = 0;
  const teachersOnly = people.filter((p) => !!p.email && !/^\d/.test(p.email));
  order.forEach((k) => {
    const d = dirBy[k];
    d.e = d.e.map((e, i) => {
      if (e) return e;
      const hit = Array.from(new Set(teachersOnly.filter((p) => norm(p.name) === norm(d.t[i])).map((p) => p.email.toLowerCase())));
      if (hit.length !== 1) return '';
      filled++;
      return hit[0];
    });
  });
  const dir = order.length ? order.map((k) => dirBy[k]).map((d) => [d.club, d.t.join(', '), d.e.some((e) => e) ? d.e.join(', ') : '', d.place]) : undefined;
  let members: string[][] | undefined;
  if (list) {
    const seen: { [k: string]: true } = {};
    members = list
      .slice()
      .sort((a, b) => (a.id < b.id ? -1 : a.id > b.id ? 1 : a.row - b.row))
      .map((c) => [c.id, c.name, dirBy[norm(c.club)] ? dirBy[norm(c.club)].club : c.club])
      .filter((r) => {
        const k = `${r[0]}|${norm(r[2])}`;
        if (seen[k]) return false;
        seen[k] = true;
        return true;
      });
  }
  return { dir, members, filled };
}

/**
 * 반별 '학생 상세' 파일을 안전하게(그 반 담임·관리자 권한으로) 쓰는 함수. 우리 반 기능이 등록한다.
 * lost: 담임이 적은 비고를 이어받지 못한 학생 수(mergePrevious).
 * 등록되지 않았으면 새 학년도 바꾸기는 생년월일·전화번호를 어디에도 저장하지 않는다.
 */
export type DetailWriter = (year: number, grade: number, cls: number, headers: string[], rows: string[][]) => Promise<void | { lost?: number }>;
let detailWriter: DetailWriter | undefined;
export function setDetailWriter(fn: DetailWriter | undefined): void {
  detailWriter = fn;
}
export function getDetailWriter(): DetailWriter | undefined {
  return detailWriter;
}

// ---------------- 학년도 ----------------

/**
 * 바꿀 학년도 기본값: 10~12월(새 학년도 준비)이면 다음 해, 1~9월이면 올해.
 * 3월 초 전환·2학기(8월) 수업 바꾸기 모두 올해 학년도가 기본(확인자 1회차).
 */
export function nextSchoolYear(d: Date = new Date()): number {
  return d.getMonth() >= 9 ? d.getFullYear() + 1 : d.getFullYear();
}

/** 지금이 아직 지난 학년도 보고서가 올라오는 때(새 학년도 3월 1일 전)인가 */
export function beforeYearStart(year: number, d: Date = new Date()): boolean {
  return d.getTime() < new Date(year, 2, 1).getTime();
}

export function hasErrors(issues: INyIssue[]): boolean {
  return issues.some((i) => i.level === 'error');
}
