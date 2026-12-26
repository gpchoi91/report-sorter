import { IHomeroom, IStudent, toStudentId } from './classify';
import { parseId } from './enrollment';
import { COMMON_BLOCK, ICourse, ITimetable, ITTStudent, courseLabel } from './timetable';
import { IScheduleGrid, IScheduleRow, blockList, parseClassName, parseClassSlot, slotTexts } from './schedule';
import { homonymBases, sameName, splitNameCell } from './names';
import { sameStudentName, sameStudentNames, studentNameKey, studentNameKeys } from './studentName';
import { splitClubCell } from './roster';
import { fitEnd } from './dates';

/**
 * 담임용 '우리 반'(1.65.0).
 * 앱 설정 폴더 '우리 반/{2026학년도}/' 아래에
 *  - 학생 정보/학생 상세 {학년}-{반}.xlsx: 반마다 한 파일. 그 반 담임·관리자만 열 수 있게 권한을 따로 둔다(생년월일·전화 = 개인정보)
 *      시트 '학생': 학년|반|번호|이름|학번|계정|생년월일|학생 전화|보호자 전화|비고
 *      시트 '상담': 날짜|학번|이름|구분|내용|적은 사람
 *  - 동아리 목록.xlsx: 모든 선생님이 읽음(2.3.0). 시트 '동아리 목록': 동아리명|담당 교사|담당 교사 이메일|수업 위치(교사 여러 분이면 쉼표)
 *  - 학생 동아리 편성.xlsx: 모든 선생님이 읽음(2.3.0). 시트 '학생 동아리': 학번|이름|동아리명. 담당 교사·수업 위치는 목록에서 붙인다
 *  - 동아리 편성.xlsx: 2.2 이전 한 파일(학번|이름|동아리명|지도 교사|지도 교사 이메일). 새 두 파일이 없을 때만 읽고, 앱은 이 파일에 쓰지 않는다
 * 여기 함수는 모두 순수 함수(엑셀·Graph는 화면·저장소 쪽에서).
 */

export const MYCLASS_DIR = '우리 반';
export const DETAIL_DIR = '학생 정보';
/** 2.2 이전 한 파일(읽기만) */
export const CLUB_FILE = '동아리 편성.xlsx';
export const CLUB_LIST_FILE = '동아리 목록.xlsx';
export const CLUB_MEMBER_FILE = '학생 동아리 편성.xlsx';
export const DETAIL_SHEET = '학생';
export const COUNSEL_SHEET = '상담';
export const CLUB_SHEET = '동아리';
export const CLUB_LIST_SHEET = '동아리 목록';
export const CLUB_MEMBER_SHEET = '학생 동아리';
export const DETAIL_HEAD = ['학년', '반', '번호', '이름', '학번', 'MS 계정', '생년월일', '학생 전화', '보호자 전화', '비고', '명단'];
export const COUNSEL_HEAD = ['날짜', '학번', '이름', '구분', '내용', '적은 사람'];
export const CLUB_HEAD = ['학번', '이름', '동아리명', '지도 교사', '지도 교사 이메일'];
export const CLUB_LIST_HEAD = ['동아리명', '담당 교사', '담당 교사 이메일', '수업 위치'];
export const CLUB_MEMBER_HEAD = ['학번', '이름', '동아리명'];

export const detailFileName = (grade: number, cls: number): string => `학생 상세 ${grade}-${cls}.xlsx`;
/** 학년도 폴더 이름('2026학년도') */
export const yearDir = (year: number): string => `${year}학년도`;
export const detailPath = (year: number, grade: number, cls: number): string => `${MYCLASS_DIR}/${yearDir(year)}/${DETAIL_DIR}/${detailFileName(grade, cls)}`;
export const clubPath = (year: number): string => `${MYCLASS_DIR}/${yearDir(year)}/${CLUB_FILE}`;
export const clubListPath = (year: number): string => `${MYCLASS_DIR}/${yearDir(year)}/${CLUB_LIST_FILE}`;
export const clubMemberPath = (year: number): string => `${MYCLASS_DIR}/${yearDir(year)}/${CLUB_MEMBER_FILE}`;

type Cell = string | number | boolean | Date | undefined | null; // eslint-disable-line @rushstack/no-new-null

const p2 = (n: number): string => (n < 10 ? `0${n}` : String(n));

function str(v: Cell): string {
  if (v === undefined || v === null) return '';
  if (v instanceof Date) return isNaN(v.getTime()) ? '' : `${v.getUTCFullYear()}-${p2(v.getUTCMonth() + 1)}-${p2(v.getUTCDate())}`;
  return String(v).trim();
}
function num(v: Cell): number {
  const m = /\d+/.exec(str(v));
  return m ? Number(m[0]) : NaN;
}
const lower = (s?: string): string => (s || '').trim().toLowerCase();
const squash = (s: string): string => s.replace(/\s/g, '');

function col(header: Cell[], ...names: string[]): number {
  const t = header.map((h) => squash(str(h)));
  for (const n of names) {
    const i = t.indexOf(squash(n));
    if (i >= 0) return i;
  }
  return -1;
}

function findHeader(rows: Cell[][], test: (texts: string[]) => boolean, maxScan: number = 20): number {
  for (let r = 0; r < Math.min(rows.length, maxScan); r++) {
    const texts = (rows[r] || []).map((v) => squash(str(v)));
    if (test(texts)) return r;
  }
  return -1;
}

// ---------------------------------------------------------------- 학생 상세 정보

export interface IStudentDetail {
  /** 학번(20103) */
  id: string;
  grade: number;
  cls: number;
  num: number;
  name: string;
  email?: string;
  /** '2009.03.03.' */
  birth?: string;
  phone?: string;
  parentPhone?: string;
  note?: string;
  /** 담임이 직접 정한 명단 상태: '빠짐' = 명단에서 뺌, '유지' = 학적변동에 빠졌다고 나와도 남김(1.70.0) */
  mark?: RosterMark;
  /**
   * 앱이 모르는 열(담임이 반 파일에 덧붙인 열): 머리글 → 값.
   * 반 파일을 읽을 때만 채우고(keepExtra), 저장할 때 앱 열 뒤에 그대로 다시 쓴다(2.4.1 C-2: 저장하면 사라지지 않게)
   */
  extra?: { [head: string]: string };
}

export type RosterMark = '빠짐' | '유지';

/** 생년월일을 '2009.03.03.'로(엑셀 날짜·일련번호·'2009-03-03'·'20090303'·'2009. 3. 3.' 모두). 모르는 모양은 그대로 */
export function normBirth(v: Cell): string {
  if (v === undefined || v === null || v === '') return '';
  if (v instanceof Date) {
    if (isNaN(v.getTime())) return '';
    return `${v.getUTCFullYear()}.${p2(v.getUTCMonth() + 1)}.${p2(v.getUTCDate())}.`;
  }
  if (typeof v === 'number' && v > 3000 && v < 80000) {
    // 엑셀 날짜 일련번호(1900 체계)
    const d = new Date(Date.UTC(1899, 11, 30) + Math.round(v) * 86400000);
    return `${d.getUTCFullYear()}.${p2(d.getUTCMonth() + 1)}.${p2(d.getUTCDate())}.`;
  }
  const s = String(v).trim();
  const ymd = (y: number, m: number, d: number): string | undefined =>
    y >= 1900 && y <= 2100 && m >= 1 && m <= 12 && d >= 1 && d <= 31 ? `${y}.${p2(m)}.${p2(d)}.` : undefined;
  let m = /^(\d{4})\s*[.\-/년]\s*(\d{1,2})\s*[.\-/월]\s*(\d{1,2})\s*[.일]?\s*(?:\d{1,2}:\d{2}(?::\d{2})?)?$/.exec(s);
  if (m) return ymd(+m[1], +m[2], +m[3]) || s;
  m = /^(\d{4})(\d{2})(\d{2})$/.exec(s);
  if (m) return ymd(+m[1], +m[2], +m[3]) || s;
  if (/^\d{5}$/.test(s)) return normBirth(Number(s));
  return s;
}

/** 전화번호를 '010-1234-5678'로(숫자로 바뀌어 앞 0이 빠진 것도 살림). 모르는 모양은 그대로 */
export function normPhone(v: Cell): string {
  const raw = str(v);
  if (!raw) return '';
  let d = raw.replace(/\D/g, '');
  if (!d) return raw;
  if (d.length === 10 && /^1[016789]/.test(d)) d = `0${d}`;
  if (/^01\d{9}$/.test(d)) return `${d.slice(0, 3)}-${d.slice(3, 7)}-${d.slice(7)}`;
  if (/^01\d{8}$/.test(d)) return `${d.slice(0, 3)}-${d.slice(3, 6)}-${d.slice(6)}`;
  if (/^02\d{7,8}$/.test(d)) return `02-${d.slice(2, d.length - 4)}-${d.slice(-4)}`;
  if (/^0\d{9,10}$/.test(d)) return `${d.slice(0, 3)}-${d.slice(3, d.length - 4)}-${d.slice(-4)}`;
  return raw;
}

/** 전화 걸기 주소(tel:)에 쓸 숫자만 */
export const telHref = (phone: string): string => `tel:${phone.replace(/[^\d+]/g, '')}`;

/** 시트를 읽을 때 머리글 줄과 읽은 줄(0부터 센 줄 번호) */
export interface IParseTrace {
  header?: number;
  used: number[];
}

/** 앱이 모르는 열: 머리글이 빈 열은 '추가 열 N'으로 이름을 붙이고, 머리글이 겹치면 뒤 열에 번호를 붙인다 */
function extraColumns(rows: Cell[][], h: number, known: number[]): { i: number; head: string }[] {
  const H = rows[h] || [];
  const width = rows.slice(h).reduce((m, r) => Math.max(m, (r || []).length), 0);
  const extraCols: { i: number; head: string }[] = [];
  for (let i = 0; i < width; i++) {
    if (known.indexOf(i) >= 0) continue;
    const head = str(H[i]);
    if (head) extraCols.push({ i, head });
    else if (rows.slice(h + 1).some((r) => !!str((r || [])[i]))) extraCols.push({ i, head: `추가 열 ${i + 1}` });
  }
  const used: { [k: string]: number } = {};
  extraCols.forEach((c) => {
    used[c.head] = (used[c.head] || 0) + 1;
    if (used[c.head] > 1) c.head = `${c.head} (${used[c.head]})`;
  });
  return extraCols;
}

/**
 * 학생 상세 시트 읽기. 머리글은 '이름(성명)'과 '학번' 또는 '학년·반·번호'가 있으면 된다(NEIS 내려받기 모양도).
 * 학번만 있으면 학년·반·번호를 학번에서, 학년·반·번호만 있으면 학번을 만든다. 같은 학번은 뒤 줄을 버리고 warnings에 남긴다.
 */
export function parseStudentDetails(
  rows: Cell[][],
  /** trace: 머리글 줄과 학생으로 읽은 줄(0부터 센 줄 번호)을 채워 준다(읽지 못한 줄을 알려 주려고, R1U-8) */
  opts: { keepExtra?: boolean; trace?: IParseTrace } = {}
): { list: IStudentDetail[]; warnings: string[] } {
  const h = findHeader(
    rows,
    (t) => (t.indexOf('이름') >= 0 || t.indexOf('성명') >= 0) && (t.indexOf('학번') >= 0 || (t.indexOf('학년') >= 0 && t.indexOf('반') >= 0 && t.indexOf('번호') >= 0))
  );
  if (h < 0) throw new Error("학생 정보 엑셀에서 '이름'과 '학번'(또는 '학년·반·번호') 머리글을 찾지 못했습니다.");
  const H = rows[h];
  if (opts.trace) opts.trace.header = h;
  const ci = {
    grade: col(H, '학년'),
    cls: col(H, '반'),
    num: col(H, '번호'),
    name: col(H, '이름', '성명', '학생 이름'),
    id: col(H, '학번'),
    email: col(H, 'MS 계정', '계정', '이메일', '학생 계정', '메일'),
    birth: col(H, '생년월일', '생일'),
    phone: col(H, '학생 전화', '학생 연락처', '학생 휴대전화', '휴대전화', '휴대폰', '전화번호', '연락처'),
    parent: col(H, '보호자 전화', '보호자 연락처', '보호자 휴대전화', '학부모 전화', '학부모 연락처', '부모 연락처'),
    note: col(H, '비고', '메모'),
    mark: col(H, '명단', '명단 상태')
  };
  // 앱이 모르는 열(반 파일을 읽을 때만): 머리글이 빈 열은 '추가 열 N'으로 이름을 붙여 남긴다
  const extraCols = opts.keepExtra ? extraColumns(rows, h, Object.keys(ci).map((k) => ci[k as keyof typeof ci])) : [];
  const list: IStudentDetail[] = [];
  const warnings: string[] = [];
  const seen: { [id: string]: boolean } = {};
  const dups: string[] = [];
  for (let r = h + 1; r < rows.length; r++) {
    const row = rows[r] || [];
    const name = str(row[ci.name]);
    if (!name) continue;
    let grade = ci.grade >= 0 ? num(row[ci.grade]) : NaN;
    let cls = ci.cls >= 0 ? num(row[ci.cls]) : NaN;
    let n = ci.num >= 0 ? num(row[ci.num]) : NaN;
    if (!(grade >= 1 && cls >= 1 && n >= 1) && ci.id >= 0) {
      const p = parseId(str(row[ci.id]).replace(/\D/g, '').slice(-5));
      if (p) ({ grade, cls, num: n } = p);
    }
    if (!(grade >= 1 && grade <= 3 && cls >= 1 && n >= 1)) continue;
    const id = toStudentId({ grade, cls, num: n });
    // 같은 학번이라도 이름이 다르면 다른 학생(빠진 학생 번호를 전입생이 이어 씀)
    const sk = `${id}|${squash(name)}`;
    if (seen[sk]) {
      dups.push(id);
      continue;
    }
    seen[sk] = true;
    if (opts.trace) opts.trace.used.push(r);
    const email = ci.email >= 0 ? str(row[ci.email]) : '';
    const d: IStudentDetail = { id, grade, cls, num: n, name };
    if (email.indexOf('@') > 0) d.email = email;
    const birth = ci.birth >= 0 ? normBirth(row[ci.birth]) : '';
    if (birth) d.birth = birth;
    const phone = ci.phone >= 0 ? normPhone(row[ci.phone]) : '';
    if (phone) d.phone = phone;
    const parent = ci.parent >= 0 ? normPhone(row[ci.parent]) : '';
    if (parent) d.parentPhone = parent;
    const note = ci.note >= 0 ? str(row[ci.note]) : '';
    if (note) d.note = note;
    const mark = ci.mark >= 0 ? str(row[ci.mark]) : '';
    if (mark === '빠짐' || mark === '유지') d.mark = mark;
    if (extraCols.length) {
      const extra: { [head: string]: string } = {};
      extraCols.forEach((c) => (extra[c.head] = str(row[c.i])));
      if (Object.keys(extra).some((k) => !!extra[k])) d.extra = extra;
    }
    list.push(d);
  }
  if (dups.length) warnings.push(`같은 학번이 두 번 이상 있어 첫 줄만 썼습니다: ${dups.slice(0, 5).join(', ')}${dups.length > 5 ? ` 외 ${dups.length - 5}건` : ''}`);
  list.sort((a, b) => a.grade - b.grade || a.cls - b.cls || a.num - b.num);
  return { list, warnings };
}

/** 학생 상세 → 시트 줄(머리글 포함). 모두 글자로(전화 앞 0·날짜 모양 그대로) */
export function detailRows(list: IStudentDetail[]): string[][] {
  // 앱이 모르는 열(담임이 덧붙인 열)은 앱 열 뒤에 처음 나온 순서대로 다시 쓴다
  const extraHead: string[] = [];
  list.forEach((d) => Object.keys(d.extra || {}).forEach((k) => extraHead.indexOf(k) < 0 && extraHead.push(k)));
  return [DETAIL_HEAD.concat(extraHead)].concat(
    list.map((d) =>
      [String(d.grade), String(d.cls), String(d.num), d.name, d.id, d.email || '', d.birth || '', d.phone || '', d.parentPhone || '', d.note || '', d.mark || ''].concat(
        extraHead.map((k) => (d.extra && d.extra[k]) || '')
      )
    )
  );
}

/** 반별로 나누기(키 '2-1') */
export function splitByClass<T extends { grade: number; cls: number }>(list: T[]): { grade: number; cls: number; list: T[] }[] {
  const by: { [k: string]: { grade: number; cls: number; list: T[] } } = {};
  const out: { grade: number; cls: number; list: T[] }[] = [];
  for (const x of list) {
    const k = `${x.grade}-${x.cls}`;
    if (!by[k]) out.push((by[k] = { grade: x.grade, cls: x.cls, list: [] }));
    by[k].list.push(x);
  }
  return out.sort((a, b) => a.grade - b.grade || a.cls - b.cls);
}

/**
 * 계정 명단(앱이 아는 학생)과 상세 정보를 합쳐 우리 반 학생 목록. 계정 명단이 기준이고, 상세에만 있는 학생은 뒤에 붙인다(전입 등).
 * 이름이 다르면 mismatch로 표시(학번이 바뀐 학생 확인용)
 */
export interface IClassStudent extends IStudentDetail {
  /** 상세 파일에 없음 */
  noDetail?: boolean;
  /** 계정 명단에 없음(상세에만) */
  noRoster?: boolean;
  /** 계정 명단 이름과 상세 이름이 다름(상세 이름). 이 줄엔 상세를 붙이지 않음 */
  mismatch?: string;
  /** 학번은 같지만 이름이 다른 상세 줄(계정 명단 이름). 알림·세특 대상에서 뺌 */
  staleOf?: string;
  /** 반에서 빠짐(학적변동 전출·자퇴·휴학, 또는 담임이 뺌) */
  left?: IRosterChange;
  /** 앞으로 빠질 예정(학적변동 날짜가 아직 안 됨): 그날까지는 반 학생 */
  leaving?: IRosterChange;
  /** 학적변동으로 들어옴(전입·편입·재입학) */
  joined?: IRosterChange;
  /** 들어올 예정(날짜가 아직 안 됨): 반 학생으로 세지 않음 */
  coming?: IRosterChange;
  /** 명단에 계정이 없어 학교 계정에서 찾아 붙인 주소 */
  acctFound?: boolean;
  /** 센스쿨 계정 아이디(학생 통합 자료 '학생' 시트, 받기 전이면 없음) */
  senAccount?: string;
  /** 학생 시트 비고의 정식 이름(외국 이름 등). 이름 비교에만 쓴다(studentName.ts) */
  formalName?: string;
}

export interface IRosterChange {
  /** 학적변동 구분(전입·전출 등) 또는 '빠짐'(담임) */
  kind: string;
  /** YYYY-MM-DD(모르면 '') */
  date: string;
  src: '학적변동' | '담임';
}

/** 학적변동 기록 한 줄(필요한 칸만) */
export interface IEnrollMove {
  kind: string;
  id: string;
  name: string;
  outDate: string;
  inDate: string;
}

const MOVE_IN = ['전입', '편입', '재입학'];
const MOVE_OUT = ['전출', '자퇴', '휴학', '전학', '퇴학', '제적', '유예', '면제'];

/**
 * 우리 반 학번인데 명단의 어느 학생에게도 붙이지 못한 나가는 기록(이름 오타·동명이인 표시 등).
 * 학생 정보 탭에 '반영 못 한 기록'으로 보여 준다.
 */
export function unmatchedMoves(list: IClassStudent[], moves: IEnrollMove[] | undefined, grade: number, cls: number): IEnrollMove[] {
  const out: IEnrollMove[] = [];
  (moves || []).forEach((m) => {
    const kind = squash(m.kind || '');
    if (MOVE_OUT.indexOf(kind) < 0) return;
    const id = String(m.id || '').replace(/\D/g, '').slice(-5);
    const p = parseId(id);
    if (!p || p.grade !== grade || p.cls !== cls) return;
    const same = list.filter((s) => s.id === id && !s.staleOf);
    const name = (m.name || '').trim();
    const ok = name ? same.some((s) => sameStudentName(s, name)) : same.length === 1;
    if (ok) return;
    // 이름이 다른 반 학생이 그 번호에 있을 때만(명단에서 이미 지운 전출생, 번호를 이어받은 전입생은 알리지 않음)
    if (!same.some((s) => !s.left && !s.joined && !s.coming)) return;
    out.push({ ...m, id, kind });
  });
  return out;
}

type RosterHistory = { year: number; status?: string; rolledBackAt?: string; parts?: string[]; backups?: { kind: string; rolledBackAt?: string }[] }[] | undefined;

/** 끝났고 되돌리지 않은 새 학년도 바꾸기 기록(명단 파일을 되돌린 기록은 뺌) */
function liveHistory(history: RosterHistory): NonNullable<RosterHistory> {
  return (history || []).filter(
    (h) =>
      h &&
      h.status === 'done' &&
      !h.rolledBackAt &&
      typeof h.year === 'number' &&
      !(h.backups && h.backups.some((b) => b.kind === 'roster') && h.backups.filter((b) => b.kind === 'roster').every((b) => !!b.rolledBackAt))
  );
}

/**
 * 앱에서 '학생 명단'을 그 학년도 명단으로 바꾼 기록이 있는가(검토 11회차 L6).
 * 있으면 MS 계정 주소가 아직 지난 학년도 앞자리여도(학생 계정 학년 전환 전) 명단은 그 학년도로 본다
 */
export function rosterSwitchedTo(history: RosterHistory, year: number): boolean {
  return liveHistory(history).some((h) => h.year === year && (h.parts || []).indexOf('학생 명단') >= 0);
}

/**
 * 명단 학년도를 알려 주는 표시(사진 2회차 Q4): 앱에서 '학생 명단'을 바꾼 마지막 학년도(histLast)와
 * 수강 시트 학년도 칸(fileYear, 수강만 바꾼 기록과 같은 학년도면 빼고). 둘 다 없으면 rosterYearOf의 학년도는 달로 짐작한 것이다.
 * now(지금 학년도): 수강만 바꾼 기록이 있어도 그 학년도가 이미 지난 학년도면 빼지 않는다. '학생' 시트는 그보다 새것일 수 없다
 * (새것이면 '학생 명단'을 바꾼 기록이 있음). 전입생 수강만 앱에서 올린 학교도 3월에 지난 학년도 명단으로 알게(R2F-1)
 */
export function rosterYearMarks(history: RosterHistory, fileYear?: number, now?: number): { histLast?: number; fileYear?: number } {
  const live = liveHistory(history);
  const done = live.filter((h) => (h.parts || []).indexOf('학생 명단') >= 0);
  const histLast = done.length ? Math.max(...done.map((h) => h.year)) : undefined;
  let fy = typeof fileYear === 'number' && isFinite(fileYear) ? fileYear : undefined;
  // 수강 시트만 새 학년도로 바꾼 기록이 있으면 그 학년도는 '학생' 시트 학년도가 아니다
  const past = fy !== undefined && now !== undefined && fy < now;
  if (fy !== undefined && !past && (histLast === undefined || histLast < fy) && live.some((h) => h.year === fy && (h.parts || []).indexOf('수업(수강)') >= 0)) fy = undefined;
  return { ...(histLast !== undefined ? { histLast } : {}), ...(fy !== undefined ? { fileYear: fy } : {}) };
}

/**
 * 명단(담임·학생)이 어느 학년도 것인지(1.70.0, 학적변동 시트·학생 상세 폴더를 그 학년도로 고르기 위해).
 * 새 학년도 바꾸기 기록 중 '학생 명단'을 바꾼(그 명단 파일을 되돌리지 않은) 끝난 기록만 센다(시간표·동아리만 바꾼 기록은 안 셈).
 * - 그 학년도가 지금 학년도보다 뒤면 그 학년도(2월에 미리 바꾼 경우).
 * - 바로 앞 학년도이고 지금이 3~4월이면 stale(3월이 됐는데 아직 명단을 안 바꿈): 학적변동을 반영하지 않는다.
 *   5월부터는 앱 밖에서 명단을 고친 학교일 수 있어 지금 학년도로 본다(1년 내내 꺼지지 않게).
 * - 기록도 파일 학년도도 없으면 지금 학년도. 다만 3~4월이면 아직 지난 학년도 명단일 수 있어 stale로 본다(guess: 짐작).
 * fileYear: 학생 통합 자료 '수강' 시트의 학년도(파일 자체가 말하는 학년도). 기록이 없을 때(앱 밖에서 처음 만든 파일 등)에도
 * 명단 학년도를 알 수 있게 기록과 함께 본다. 둘 중 늦은 학년도를 쓴다(명단은 앞으로만 바뀜).
 * 파일 학년도로 지난 학년도임을 알면 5월 뒤에도 stale로 둔다(파일이 직접 말하므로).
 * 수강만 바꾼 기록(학생 명단은 안 바꿈)과 같은 학년도면 '학생' 시트 학년도가 아니므로 파일 학년도를 쓰지 않는다(이미 지난 학년도면 씀)
 * account: '학생' 시트 MS 계정으로 확실히 아는 학년도(accountRosterYear). 있으면 기록·달보다 먼저 따른다: 계정 속 학번이 줄 학번과
 * 맞으니 시트 학번이 그 학년도의 학번이다(R2F-1: 사진만 이것을 봐서 봉사활동·우리 반·과제와 학년도가 갈렸다)
 */
export function rosterYearOf(
  history: RosterHistory,
  now: number,
  today: Date = new Date(),
  fileYear?: number,
  account?: number
): { year: number; stale?: number; guess?: boolean } {
  if (account !== undefined) return account < now ? { year: now, stale: account } : { year: account };
  const { histLast, fileYear: fy } = rosterYearMarks(history, fileYear, now);
  const m = today.getMonth();
  // 기록도 파일 학년도(수강 시트 학년도 칸)도 없으면 3·4월에는 아직 지난 학년도 명단일 수 있다고 본다(알고 있는 stale과 같게)
  // 이때 stale은 짐작뿐이라 guess를 붙인다(학기 중 센스쿨 계정은 막지 않고 확인만 받음, 검토 8회차 I1)
  if (histLast === undefined && fy === undefined) return m === 2 || m === 3 ? { year: now, stale: now - 1, guess: true } : { year: now };
  const last = Math.max(histLast === undefined ? -Infinity : histLast, fy === undefined ? -Infinity : fy);
  if (last > now) return { year: last };
  if (last === now - 1 && (fy === last || m === 2 || m === 3)) return { year: now, stale: last };
  return { year: now };
}

/** 지금 '학생' 시트가 담은 학년도(stale이면 지난 학년도) */
export function rosterSheetYearOf(r: { year: number; stale?: number }): number {
  return r.stale !== undefined ? r.stale : r.year;
}

/**
 * 반 기록(봉사활동·자리표·학생 정보·출결)을 읽고 쌓을 학년도: 3월이 됐어도 아직 지난 학년도 명단이면 그 학년도
 * (지금 명단의 학생·학번과 맞게). 지난 학년도 명단이라는 것이 짐작뿐이면(guess) 지금 학년도로 본다
 */
export function rosterRecordYearOf(r: { year: number; stale?: number; guess?: boolean }): number {
  return r.guess ? r.year : rosterSheetYearOf(r);
}

/** 반 학생으로 세는가(빠짐·들어올 예정·이름 다른 상세 줄 제외) */
export function isActive(s: IClassStudent): boolean {
  return !s.left && !s.coming && !s.staleOf;
}

/**
 * 학적변동 기록을 우리 반 학생 목록에 반영(1.70.0).
 * - 학번이 우리 반인 기록만 본다. 같은 학생(학번+이름, 이름이 비면 학번만)은 날짜가 가장 늦은 기록이 이긴다(전출 뒤 재입학 등).
 * - 나가는 기록(전출·자퇴·휴학…): 날짜가 오늘이거나 지났으면 left, 앞날이면 leaving(그날까지는 반 학생).
 * - 들어오는 기록(전입·편입·재입학): 명단에 없으면 줄을 더한다. 날짜가 앞날이면 coming(아직 반 학생 아님).
 * - 담임이 정한 mark가 먼저: '빠짐' = 뺌, '유지' = 학적변동이 빠졌다고 해도 남김.
 * - 날짜가 빈 기록은 이미 지난 것으로 본다. 모르는 구분은 무시한다.
 */
export function applyEnrollment(list: IClassStudent[], moves: IEnrollMove[] | undefined, grade: number, cls: number, today: string): IClassStudent[] {
  const out: IClassStudent[] = list.map((s) => {
    const c: IClassStudent = { ...s };
    delete c.left;
    delete c.leaving;
    delete c.joined;
    delete c.coming;
    return c;
  });
  const keyOf = (id: string, name: string): string => `${id}|${squash(name)}`;
  // 학생마다 가장 늦은 기록
  const latest: { [k: string]: { m: IEnrollMove; dir: 'in' | 'out'; date: string; i: number } } = {};
  (moves || []).forEach((m, i) => {
    const kind = squash(m.kind || '');
    const dir = MOVE_IN.indexOf(kind) >= 0 ? 'in' : MOVE_OUT.indexOf(kind) >= 0 ? 'out' : undefined;
    if (!dir) return;
    const id = String(m.id || '').replace(/\D/g, '').slice(-5);
    const p = parseId(id);
    if (!p || p.grade !== grade || p.cls !== cls) return;
    const date = (dir === 'in' ? m.inDate || m.outDate : m.outDate || m.inDate) || '';
    // 이름이 빈 기록: 그 학번 학생이 꼭 한 명일 때만 그 학생 기록으로 본다(번호 재사용 때 엉뚱한 학생에 붙지 않게)
    let name = (m.name || '').trim();
    if (!name) {
      const same = out.filter((s) => s.id === id && !s.staleOf);
      if (same.length !== 1) return;
      name = same[0].name;
    }
    // 같은 학생을 학생 시트 이름과 비고의 정식 이름으로 적은 두 기록은 한 학생(학생 시트 이름)으로 묶는다(10회차 R10F-6)
    const same = out.filter((s) => s.id === id && !s.staleOf && sameStudentName(s, name));
    const k = keyOf(id, same.length === 1 ? same[0].name : name);
    const prev = latest[k];
    // 같은 날이면 뒤 줄(나중에 적은 기록)
    if (!prev || (date || '0000') > (prev.date || '0000') || ((date || '0000') === (prev.date || '0000') && i > prev.i)) latest[k] = { m: { ...m, id, kind, name }, dir, date, i };
  });
  const find = (id: string, name: string): IClassStudent | undefined =>
    out.find((s) => s.id === id && !s.staleOf && (!name || sameStudentName(s, name)));
  Object.keys(latest).forEach((k) => {
    const { m, dir, date } = latest[k];
    const ch: IRosterChange = { kind: m.kind, date, src: '학적변동' };
    const future = !!date && date > today;
    const s = find(m.id, m.name);
    if (dir === 'out') {
      if (!s) return;
      if (future) s.leaving = ch;
      else s.left = ch;
      return;
    }
    if (s) {
      if (future) s.coming = ch;
      else s.joined = ch;
      return;
    }
    if (!m.name) return;
    const p = parseId(m.id)!;
    out.push({ id: m.id, grade, cls, num: p.num, name: m.name, noRoster: true, ...(future ? { coming: ch } : { joined: ch }) });
  });
  out.forEach((s) => {
    if (s.mark === '빠짐') {
      if (!s.left) s.left = { kind: '빠짐', date: '', src: '담임' };
      delete s.leaving;
      delete s.coming;
    } else if (s.mark === '유지') {
      delete s.left;
      delete s.leaving;
      delete s.coming;
    }
  });
  return out.sort((a, b) => a.num - b.num || (a.staleOf ? 1 : 0) - (b.staleOf ? 1 : 0));
}

/** 상세 목록에서 이 학생 줄(학번+이름. 이름은 학생 시트 이름이나 비고의 정식 이름 가운데 하나가 같으면 됨) */
export function sameStudent(a: { id: string; name: string; formalName?: string }, b: { id: string; name: string; formalName?: string }): boolean {
  return a.id === b.id && sameStudentNames(a, b);
}

/**
 * 열어 둔 창의 학생을 새 목록에서 다시 찾기(11회차 R11U-2: '파일 다시 읽기' 뒤 창의 학생이 예전 값으로 남아 저장하면 줄이 하나 더 생기지 않게).
 * 학번·이름이 같은 학생이 있으면 그 학생, 없고 같은 학번(같은 종류: 상세 줄만 남은 학생인지)이 한 명뿐이면 이름이 바뀐 것으로 보고 그 학생(renamed),
 * 그것도 아니면 못 찾음({})
 */
export function reopenStudent<T extends { id: string; name: string; formalName?: string; staleOf?: string }>(list: T[], s: T): { s?: T; renamed?: boolean } {
  const kin = list.filter((x) => x.id === s.id && !!x.staleOf === !!s.staleOf);
  const same = kin.find((x) => sameStudent(x, s));
  if (same) return { s: same };
  return kin.length === 1 ? { s: kin[0], renamed: true } : {};
}

/** 학생 정보 고치기 창이 고치는 칸(12회차 R12U-4) */
export type StudentEditKey = 'phone' | 'parentPhone' | 'note' | 'mark';
export type StudentEditValues = Record<StudentEditKey, string>;
export const STUDENT_EDIT_KEYS: StudentEditKey[] = ['phone', 'parentPhone', 'note', 'mark'];
export const STUDENT_EDIT_LABEL: Record<StudentEditKey, string> = { phone: '학생 전화', parentPhone: '보호자 전화', note: '비고', mark: '우리 반 명단' };

/** 우리 반 명단 칸의 선택지(값 '' = 학적변동 따르기). 고치기 창의 단추와 '양쪽에서 고침' 안내가 같은 이름을 쓴다(13회차 R13U-1) */
export const STUDENT_MARK_CHOICES: { key: string; text: string }[] = [
  { key: '', text: '학적변동 따르기' },
  { key: '빠짐', text: '반에서 빼기' },
  { key: '유지', text: '반에 남기기' }
];

/** 칸 값을 화면에 보일 글로(명단 칸은 선택지 이름, 빈 칸은 '빈칸'. 따옴표는 붙이지 않음) */
export function studentEditShown(k: StudentEditKey, v: string): string {
  if (k === 'mark') {
    const c = STUDENT_MARK_CHOICES.find((x) => x.key === (v || ''));
    return c ? c.text : v;
  }
  return v || '빈칸';
}

/** 견주기 좋게 다듬은 칸 값(전화는 같은 모양, 비고는 앞뒤 빈칸 없이, 명단 표시는 '' = 학적변동 따르기) */
export function studentEditOf(x: { phone?: string; parentPhone?: string; note?: string; mark?: string } | undefined): StudentEditValues {
  const v = x || {};
  return { phone: normPhone(v.phone || ''), parentPhone: normPhone(v.parentPhone || ''), note: (v.note || '').trim(), mark: v.mark || '' };
}

/**
 * 학생 정보 고치기 저장 계획(12회차 R12U-4: 창을 연 때의 값으로 네 칸을 모두 덮어써 그사이 다른 분이 고친 칸이 사라지던 것).
 * open = 창을 연 때(또는 마지막으로 맞춘 때)의 값, mine = 지금 창의 값, latest = 저장 직전에 다시 읽은 파일의 값(그 학생 줄이 없으면 undefined).
 * 내가 바꾼 칸만 patch에 넣는다. 그 칸을 파일에서도 다른 값으로 바꿨으면(양쪽에서 고침) conflicts에 넣고, 이때는 아무것도 저장하지 않는다
 */
export function planStudentEdit(
  open: StudentEditValues,
  mine: StudentEditValues,
  latest: StudentEditValues | undefined
): { patch: Partial<IStudentDetail>; changed: StudentEditKey[]; conflicts: { key: StudentEditKey; theirs: string }[] } {
  const now = latest || open;
  const changed = STUDENT_EDIT_KEYS.filter((k) => mine[k] !== open[k]);
  const conflicts = changed.filter((k) => now[k] !== open[k] && now[k] !== mine[k]).map((k) => ({ key: k, theirs: now[k] }));
  const patch: Partial<IStudentDetail> = {};
  if (!conflicts.length)
    changed.forEach((k) => {
      if (k === 'mark') patch.mark = (mine.mark || undefined) as RosterMark | undefined;
      else patch[k] = mine[k];
    });
  return { patch, changed, conflicts };
}

export function mergeClassStudents(roster: IStudent[], details: IStudentDetail[] | undefined, grade: number, cls: number): IClassStudent[] {
  const mine = roster.filter((s) => s.grade === grade && s.cls === cls);
  const pool = (details || []).slice();
  const used: boolean[] = pool.map(() => false);
  const take = (pred: (d: IStudentDetail) => boolean): IStudentDetail | undefined => {
    const i = pool.findIndex((d, k) => !used[k] && pred(d));
    if (i < 0) return undefined;
    used[i] = true;
    return pool[i];
  };
  const stale: IClassStudent[] = [];
  const out: IClassStudent[] = mine.map((s) => {
    const id = toStudentId(s);
    // 학번+이름(학생 시트 이름 또는 비고의 정식 이름)이 같은 줄 먼저, 없으면 같은 학번 줄(이름 다름)
    const d = take((x) => x.id === id && sameStudentName(s, x.name)) || take((x) => x.id === id);
    const base: IClassStudent = { id, grade, cls, num: s.num, name: s.name, email: s.email, ...(s.senAccount ? { senAccount: s.senAccount } : {}) };
    if (s.formalName) base.formalName = s.formalName;
    if (!d) return details ? { ...base, noDetail: true } : base;
    // 이름이 다르면 다른 학생일 수 있으니 상세(생년월일·전화)를 붙이지 않고 상세 줄을 따로 보여 줌
    if (!sameStudentName(s, d.name)) {
      stale.push({ ...d, noRoster: true, staleOf: s.name });
      return { ...base, noDetail: true, mismatch: d.name };
    }
    return { ...d, ...base, email: s.email || d.email };
  });
  pool
    .filter((d, k) => !used[k] && d.grade === grade && d.cls === cls)
    .forEach((d) => out.push({ ...d, noRoster: true }));
  return out.concat(stale.filter((d) => d.grade === grade && d.cls === cls)).sort((a, b) => a.num - b.num || (a.staleOf ? 1 : 0) - (b.staleOf ? 1 : 0));
}

// ---------------------------------------------------------------- 생일

/** 생년월일의 월·일('2009.03.03.' → [3, 3]) */
export function birthMonthDay(birth?: string): [number, number] | undefined {
  const m = /^(\d{4})\.(\d{2})\.(\d{2})\.$/.exec(birth || '');
  return m ? [+m[2], +m[3]] : undefined;
}

/** from(포함)부터 days일 안에 생일인 학생(가까운 날 순). 2월 29일생은 평년에 2월 28일로 */
export function upcomingBirthdays<T extends { birth?: string; name: string }>(list: T[], from: Date, days: number): { s: T; date: Date; inDays: number }[] {
  const start = new Date(from.getFullYear(), from.getMonth(), from.getDate());
  const out: { s: T; date: Date; inDays: number }[] = [];
  for (const s of list) {
    const md = birthMonthDay(s.birth);
    if (!md) continue;
    for (const y of [start.getFullYear(), start.getFullYear() + 1]) {
      let d = new Date(y, md[0] - 1, md[1]);
      if (md[0] === 2 && md[1] === 29 && d.getMonth() !== 1) d = new Date(y, 1, 28);
      const inDays = Math.round((d.getTime() - start.getTime()) / 86400000);
      if (inDays >= 0 && inDays < days) {
        out.push({ s, date: d, inDays });
        break;
      }
    }
  }
  return out.sort((a, b) => a.inDays - b.inDays || a.s.name.localeCompare(b.s.name, 'ko'));
}

// ---------------------------------------------------------------- 상담 기록

export interface ICounsel {
  /** YYYY-MM-DD */
  date: string;
  id: string;
  name: string;
  kind: string;
  text: string;
  by: string;
  /** 앱이 모르는 열(담임이 상담 시트에 덧붙인 열): 머리글 → 값. 저장할 때 다시 쓴다 */
  extra?: { [head: string]: string };
}

export const COUNSEL_KINDS = ['학업', '진로', '교우', '가정', '생활', '건강', '학부모', '기타'];

/**
 * 상담 기록 시트 읽기. keepExtra면 앱이 모르는 열(담임이 덧붙인 열)도 extra로 들고 있다가 저장할 때 다시 쓴다(R1C-8: 저장하면 사라지지 않게).
 * trace에 머리글 줄과 읽은 줄을 채운다(읽지 못한 줄 안내용)
 */
export function parseCounsels(rows: Cell[][], opts: { keepExtra?: boolean; trace?: IParseTrace } = {}): ICounsel[] {
  const h = findHeader(rows, (t) => t.indexOf('날짜') >= 0 && t.indexOf('학번') >= 0 && t.indexOf('내용') >= 0);
  if (h < 0) return [];
  if (opts.trace) opts.trace.header = h;
  const H = rows[h];
  const ci = { date: col(H, '날짜'), id: col(H, '학번'), name: col(H, '이름'), kind: col(H, '구분'), text: col(H, '내용'), by: col(H, '적은 사람') };
  const extraCols = opts.keepExtra ? extraColumns(rows, h, Object.keys(ci).map((k) => ci[k as keyof typeof ci])) : [];
  const out: ICounsel[] = [];
  for (let r = h + 1; r < rows.length; r++) {
    const row = rows[r] || [];
    const text = str(row[ci.text]);
    const id = str(row[ci.id]);
    if (!text && !id) continue;
    if (opts.trace) opts.trace.used.push(r);
    const b = normBirth(row[ci.date] as Cell);
    const m = /^(\d{4})\.(\d{2})\.(\d{2})\.$/.exec(b);
    const c: ICounsel = { date: m ? `${m[1]}-${m[2]}-${m[3]}` : str(row[ci.date]), id, name: str(row[ci.name]), kind: str(row[ci.kind]), text, by: ci.by >= 0 ? str(row[ci.by]) : '' };
    if (extraCols.length) {
      const extra: { [head: string]: string } = {};
      extraCols.forEach((x) => (extra[x.head] = str(row[x.i])));
      if (Object.keys(extra).some((k) => !!extra[k])) c.extra = extra;
    }
    out.push(c);
  }
  return out.sort((a, b) => (a.date < b.date ? 1 : a.date > b.date ? -1 : 0));
}

/**
 * 엑셀(xlsx) 칸에 넣을 수 없는 글자를 뺀 글(11회차 R11F-10).
 * 다른 프로그램에서 붙여 넣은 제어 문자(탭·줄바꿈 말고 \u0000~\u001F, \u007F~\u009F)는 엑셀 라이브러리가 저장할 때 말없이 지워,
 * 다시 읽은 기록이 화면과 달라 다음 저장이 '파일에 보이지 않아' 멈췄다. \uFFFE·\uFFFF는 저장하면 파일을 다시 읽지 못하게 만들고,
 * 짝 없는 대리 글자(반쪽 이모지)는 '�'로 바뀐다. 저장 전에 같은 규칙으로 정리해 화면·파일·견주기가 늘 같게 한다
 */
export function cleanCellText(v: string): string {
  // eslint-disable-next-line no-control-regex
  const t = String(v || '').replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F-\u009F\uFFFE\uFFFF]/g, '');
  if (!/[\uD800-\uDFFF]/.test(t)) return t;
  let out = '';
  for (let i = 0; i < t.length; i++) {
    const c = t.charCodeAt(i);
    if (c >= 0xd800 && c <= 0xdbff && i + 1 < t.length && t.charCodeAt(i + 1) >= 0xdc00 && t.charCodeAt(i + 1) <= 0xdfff) {
      out += t.charAt(i) + t.charAt(i + 1);
      i++;
    } else out += c >= 0xd800 && c <= 0xdfff ? '\ufffd' : t.charAt(i);
  }
  return out;
}

/** 상담 기록 하나를 가리키는 글자(날짜·학번·이름·구분·내용·적은 사람, 빈칸과 엑셀에 넣을 수 없는 글자는 무시: 저장했다 다시 읽어도 같게) */
export function counselKey(c: ICounsel): string {
  return [c.date, c.id, c.name, c.kind, c.text, c.by].map((v) => squash(cleanCellText(String(v || '')))).join('|');
}

/**
 * 상담 기록 하나 지우기: 같은 기록이 여럿이어도 첫 하나만 뺀다(예전에는 같은 기록을 모두 지웠다).
 * 지울 기록이 없으면 undefined(그사이 다른 곳에서 지웠거나 바뀜)
 */
export function removeOneCounsel(list: ICounsel[], c: ICounsel): ICounsel[] | undefined {
  const k = counselKey(c);
  const i = list.findIndex((x) => counselKey(x) === k);
  if (i < 0) return undefined;
  return list.slice(0, i).concat(list.slice(i + 1));
}

export function counselRows(list: ICounsel[]): string[][] {
  // 담임이 덧붙인 열은 앱 열 뒤에 처음 나온 순서대로 다시 쓴다
  const extraHead: string[] = [];
  list.forEach((c) => Object.keys(c.extra || {}).forEach((k) => extraHead.indexOf(k) < 0 && extraHead.push(k)));
  return [COUNSEL_HEAD.concat(extraHead)].concat(list.map((c) => [c.date, c.id, c.name, c.kind, c.text, c.by].concat(extraHead.map((k) => (c.extra && c.extra[k]) || ''))));
}

// ---------------------------------------------------------------- 동아리

export interface IClubTeacher {
  name: string;
  email?: string;
}
export interface IClubRow {
  id: string;
  name: string;
  club: string;
  /** 담당 교사(2.3.0부터 동아리 목록에서 붙임) */
  teachers: IClubTeacher[];
  /** 수업 위치(동아리 목록) */
  place?: string;
}

/** '김영수, 이민지' / 'a@x, b@x' → 같은 순서로 짝짓기 */
function pairTeachers(names: string, emails: string): IClubTeacher[] {
  const ns = splitNameCell(names);
  // 자리를 지켜 짝짓는다: '김영수, 이민지' + ', b@x' → 김영수(없음), 이민지(b@x)
  const raw = emails.trim() ? emails.split(/[,;]/).map((x) => x.trim()) : [];
  // 쉼표 없이 공백으로만 나눈 여러 주소('a@x b@x')
  const es = raw.length === 1 && ns.length > 1 ? raw[0].split(/[\s/]+/).filter((x) => !!x) : raw;
  return ns.map((n, i) => (es[i] && es[i].indexOf('@') > 0 ? { name: n, email: es[i].toLowerCase() } : { name: n }));
}

export function parseClubs(rows: Cell[][]): { list: IClubRow[]; warnings: string[] } {
  const h = findHeader(rows, (t) => t.indexOf('학번') >= 0 && (t.indexOf('동아리명') >= 0 || t.indexOf('동아리') >= 0));
  if (h < 0) throw new Error("동아리 엑셀에서 '학번·동아리명' 머리글을 찾지 못했습니다.");
  const H = rows[h];
  const ci = {
    id: col(H, '학번'),
    name: col(H, '이름', '성명'),
    club: col(H, '동아리명', '동아리', '부서명'),
    teacher: col(H, '지도 교사', '지도교사', '담당 교사', '담당교사', '교사'),
    email: col(H, '지도 교사 이메일', '지도교사 이메일', '담당 교사 이메일', '담당교사 이메일', '교사 이메일', '이메일'),
    place: col(H, '수업 위치', '수업위치', '장소', '활동 장소', '교실')
  };
  const list: IClubRow[] = [];
  const noTeacher: string[] = [];
  const mismatch: string[] = [];
  for (let r = h + 1; r < rows.length; r++) {
    const row = rows[r] || [];
    const id = str(row[ci.id]).replace(/\D/g, '').slice(-5);
    const club = str(row[ci.club]);
    if (!parseId(id) || !club) continue;
    const em = ci.email >= 0 ? str(row[ci.email]) : '';
    const teachers = ci.teacher >= 0 ? pairTeachers(str(row[ci.teacher]), em) : [];
    if (ci.teacher >= 0 && !teachers.length && noTeacher.indexOf(club) < 0) noTeacher.push(club);
    const emCount = em.trim() ? (/[,;]/.test(em) ? em.split(/[,;]/).length : em.trim().split(/[\s/]+/).length) : 0;
    if (emCount && teachers.length && emCount !== teachers.length && mismatch.indexOf(club) < 0) mismatch.push(club);
    const place = ci.place >= 0 ? str(row[ci.place]) : '';
    // 한 칸의 '미술부, 축구부'는 두 동아리(학생 시트 동아리 칸과 같게)
    splitClubCell(club).forEach((one) => list.push({ id, name: ci.name >= 0 ? str(row[ci.name]) : '', club: one, teachers, ...(place ? { place } : {}) }));
  }
  const more = (a: string[]): string => `${a.slice(0, 5).join(', ')}${a.length > 5 ? ` 외 ${a.length - 5}개` : ''}`;
  const warnings: string[] = [];
  if (noTeacher.length) warnings.push(`지도 교사가 비어 있는 동아리: ${more(noTeacher)}`);
  if (mismatch.length) warnings.push(`지도 교사 수와 이메일 수가 다른 동아리(쉼표 자리대로 짝지음): ${more(mismatch)}`);
  return { list, warnings };
}

export function clubRows(list: IClubRow[]): string[][] {
  return [CLUB_HEAD.slice()].concat(
    list.map((c) => [c.id, c.name, c.club, c.teachers.map((t) => t.name).join(', '), c.teachers.some((t) => !!t.email) ? c.teachers.map((t) => t.email || '').join(', ') : ''])
  );
}

/** 동아리 목록 한 줄(2.3.0): 동아리마다 한 번 */
export interface IClubInfo {
  club: string;
  teachers: IClubTeacher[];
  place: string;
}

/** 동아리 이름 비교 열쇠(띄어쓰기·대소문자 무시) */
export const clubKey = (club: string): string => squash(club).toLowerCase();

/** 동아리 목록 시트 읽기: 동아리명|담당 교사|담당 교사 이메일|수업 위치. 같은 동아리가 두 줄이면 앞 줄을 쓴다 */
export function parseClubList(rows: Cell[][]): { list: IClubInfo[]; warnings: string[]; unread: number } {
  const h = findHeader(rows, (t) => t.indexOf('동아리명') >= 0 || (t.indexOf('동아리') >= 0 && t.indexOf('학번') < 0));
  if (h < 0) throw new Error("동아리 목록 엑셀에서 '동아리명' 머리글을 찾지 못했습니다.");
  const H = rows[h];
  const ci = {
    club: col(H, '동아리명', '동아리', '동아리 이름', '부서명'),
    teacher: col(H, '담당 교사', '담당교사', '지도 교사', '지도교사', '교사'),
    email: col(H, '담당 교사 이메일', '담당교사 이메일', '지도 교사 이메일', '지도교사 이메일', '교사 이메일', '이메일'),
    place: col(H, '수업 위치', '수업위치', '장소', '활동 장소', '교실')
  };
  const list: IClubInfo[] = [];
  const dup: string[] = [];
  const noTeacher: string[] = [];
  let unread = 0;
  for (let r = h + 1; r < rows.length; r++) {
    const row = rows[r] || [];
    const club = str(row[ci.club]);
    const t = ci.teacher >= 0 ? str(row[ci.teacher]) : '';
    const em = ci.email >= 0 ? str(row[ci.email]) : '';
    const place = ci.place >= 0 ? str(row[ci.place]) : '';
    if (!club) {
      if (t || em || place) unread++;
      continue;
    }
    if (list.some((x) => clubKey(x.club) === clubKey(club))) {
      if (dup.indexOf(club) < 0) dup.push(club);
      continue;
    }
    const teachers = pairTeachers(t, em);
    if (!teachers.length) noTeacher.push(club);
    list.push({ club, teachers, place });
  }
  const more = (a: string[]): string => `${a.slice(0, 5).join(', ')}${a.length > 5 ? ` 외 ${a.length - 5}개` : ''}`;
  const warnings: string[] = [];
  if (dup.length) warnings.push(`동아리 목록에 두 번 적힌 동아리(앞 줄을 씀): ${more(dup)}`);
  if (noTeacher.length) warnings.push(`담당 교사가 비어 있는 동아리: ${more(noTeacher)}`);
  if (unread) warnings.push(`동아리명이 빈 줄 ${unread}개는 읽지 않았습니다.`);
  return { list, warnings, unread };
}

export function clubListRows(list: IClubInfo[]): string[][] {
  return [CLUB_LIST_HEAD.slice()].concat(
    list.map((c) => [c.club, c.teachers.map((t) => t.name).join(', '), c.teachers.some((t) => !!t.email) ? c.teachers.map((t) => t.email || '').join(', ') : '', c.place || ''])
  );
}

export function clubMemberRows(list: { id: string; name: string; club: string }[]): string[][] {
  return [CLUB_MEMBER_HEAD.slice()].concat(list.map((c) => [c.id, c.name, c.club]));
}

/**
 * 학생 편성에 동아리 목록의 담당 교사·수업 위치를 붙인다. 동아리 이름은 목록에 적힌 대로 맞춘다.
 * unknown: 목록에 없는 동아리(학생 화면에는 담당 교사 없이 보임)
 */
export function joinClubs(members: { id: string; name: string; club: string }[], dir: IClubInfo[]): { list: IClubRow[]; unknown: string[] } {
  const by: { [k: string]: IClubInfo } = {};
  dir.forEach((d) => {
    if (!by[clubKey(d.club)]) by[clubKey(d.club)] = d;
  });
  const unknown: string[] = [];
  const list = members.map((m) => {
    const d = by[clubKey(m.club)];
    if (!d) {
      if (unknown.indexOf(m.club) < 0) unknown.push(m.club);
      return { id: m.id, name: m.name, club: m.club, teachers: [] };
    }
    return { id: m.id, name: m.name, club: d.club, teachers: d.teachers.map((t) => ({ ...t })), ...(d.place ? { place: d.place } : {}) };
  });
  return { list, unknown };
}

/**
 * 2.2 이전 한 파일(학생 줄마다 지도 교사) → 동아리 목록 + 학생 편성.
 * 동아리마다 지도 교사가 적힌 첫 줄을 쓰고, 줄마다 다르게 적힌 동아리는 differ로 알려 준다.
 */
export function splitClubRows(list: IClubRow[]): { dir: IClubInfo[]; members: { id: string; name: string; club: string }[]; differ: string[] } {
  const dir: IClubInfo[] = [];
  const differ: string[] = [];
  const sig = (t: IClubTeacher[]): string => t.map((x) => `${squash(x.name)}/${lower(x.email)}`).join(',');
  list.forEach((r) => {
    const d = dir.filter((x) => clubKey(x.club) === clubKey(r.club))[0];
    if (!d) {
      dir.push({ club: r.club, teachers: r.teachers.map((t) => ({ ...t })), place: r.place || '' });
      return;
    }
    if (!d.teachers.length && r.teachers.length) d.teachers = r.teachers.map((t) => ({ ...t }));
    else if (r.teachers.length && sig(r.teachers) !== sig(d.teachers) && differ.indexOf(d.club) < 0) differ.push(d.club);
    if (!d.place && r.place) d.place = r.place;
  });
  const members = list.map((r) => {
    const d = dir.filter((x) => clubKey(x.club) === clubKey(r.club))[0];
    return { id: r.id, name: r.name, club: d ? d.club : r.club };
  });
  return { dir, members, differ };
}

/** 이메일이 빈 담당 교사를 이름으로 찾아 채운다(같은 이름이 한 분일 때만). filled: 채운 수 */
export function fillTeacherEmails(dir: IClubInfo[], people: { name: string; email?: string }[]): { dir: IClubInfo[]; filled: number; notFound: string[] } {
  let filled = 0;
  const notFound: string[] = [];
  const out = dir.map((d) => ({
    ...d,
    teachers: d.teachers.map((t) => {
      if (t.email) return t;
      const hit = people.filter((p) => !!p.email && squash(p.name) === squash(t.name));
      const emails = Array.from(new Set(hit.map((p) => lower(p.email))));
      if (emails.length === 1) {
        filled++;
        return { name: t.name, email: emails[0] };
      }
      if (notFound.indexOf(t.name) < 0) notFound.push(t.name);
      return t;
    })
  }));
  return { dir: out, filled, notFound };
}

// ---------------------------------------------------------------- 우리 반에 들어오는 선생님

/** 선생님 한 분이 우리 반에서 맡은 일(과목·동아리) */
export interface IClassDuty {
  kind: 'subject' | 'club';
  /** '화작'·'로봇 동아리' */
  subject: string;
  /** '2학년 B블록 3반'·'공통'·'동아리' */
  label: string;
  /** 우리 반 학생 학번 */
  students: string[];
  /** 그 학생들의 '학번|이름'(이름을 아는 학생만: 전출생의 번호를 새 학생이 이어 써도 가린다) */
  who?: string[];
}

export interface IClassTeacher {
  name: string;
  email?: string;
  duties: IClassDuty[];
}

/** 학생 한 명(학번·이름, 비고의 정식 이름) */
export interface IWho {
  id: string;
  name: string;
  formalName?: string;
}
const whoKey = (s: IWho): string => `${s.id}|${s.name}`;

/**
 * 수강 명단에서 이 학생의 줄. 학번이 같아도 이름이 다르면(번호가 바뀐 명단을 올리고 수강은 아직 옛 번호, 전출생의 번호를 새 학생이 이어 씀)
 * 다른 학생의 수업이라 없는 것으로 본다(엉뚱한 선생님께 알림이 가지 않게, R5B-2). 이름이 빈 줄은 학번만으로
 */
export function enrolledAs(tt: ITimetable | undefined, s: IWho): ITTStudent | undefined {
  const st = tt && tt.byId ? tt.byId[s.id] : undefined;
  return st && (!st.name || sameStudentNames(st, s)) ? st : undefined;
}

/** 수강 명단에서 찾지 못한 학생인가(그 학년에 수강 자료가 있을 때만. 1학년처럼 수강 자료가 없는 학년은 아님) */
export function notEnrolled(tt: ITimetable | undefined, s: IWho): boolean {
  const st = enrolledAs(tt, s);
  return !!tt && !(st && st.courses.length) && (tt.courses || []).some((c) => c.grade === Number(s.id.charAt(0)) && (c.students || []).length > 0);
}

/** 동아리 편성 줄이 이 학생 것인가(이름이 빈 줄은 학번만으로) */
const clubOf = (c: IClubRow, s: IWho): boolean => c.id === s.id && (!c.name || sameStudentName(s, c.name));

/**
 * 우리 반 학생이 듣는 수업의 선생님 + 동아리 지도 선생님(같은 선생님은 한 줄로, 같은 이름 선생님은 괄호까지 같아야 한 분).
 * students = 우리 반 학생(전출 학생도 남기려면 넣는다). 학번만 주면 이름은 견주지 않는다(편의 기능 API)
 */
export function classTeachers(tt: ITimetable | undefined, students: (string | IWho)[], clubs: IClubRow[] = [], row?: IScheduleRow, teacherNames?: string[]): IClassTeacher[] {
  const names: string[] = (teacherNames || []).slice();
  if (tt) tt.courses.forEach((c) => names.push(...splitNameCell(c.teacher || '')));
  clubs.forEach((c) => c.teachers.forEach((t) => names.push(t.name)));
  const hom = homonymBases(names);
  const out: IClassTeacher[] = [];
  const find = (name: string, email?: string): IClassTeacher => {
    const em = lower(email);
    let t = out.find((x) => (em && lower(x.email) === em) || (sameName(x.name, name, hom) && (!em || !x.email || lower(x.email) === em)));
    if (!t) out.push((t = { name, duties: [] }));
    if (em && !t.email) t.email = em;
    return t;
  };
  const addDuty = (t: IClassTeacher, d: Omit<IClassDuty, 'students'>, w: string | IWho): void => {
    let x = t.duties.find((y) => y.kind === d.kind && y.subject === d.subject && y.label === d.label);
    if (!x) t.duties.push((x = { ...d, students: [] }));
    const id = typeof w === 'string' ? w : w.id;
    if (x.students.indexOf(id) < 0) x.students.push(id);
    if (typeof w === 'string') return;
    x.who = x.who || [];
    if (x.who.indexOf(whoKey(w)) < 0) x.who.push(whoKey(w));
  };
  const enrolled = (w: string | IWho): ITTStudent | undefined => (typeof w === 'string' ? tt && tt.byId[w] : enrolledAs(tt, w));
  if (tt) {
    for (const w of students) {
      const s = enrolled(w);
      if (!s) continue;
      for (const c of s.courses) {
        for (const n of splitNameCell(c.teacher || '')) addDuty(find(n), { kind: 'subject', subject: c.subject, label: c.block === COMMON_BLOCK ? '공통' : courseLabel(c) }, w);
      }
    }
  }
  // 수강 명단에 없는 학생(1학년·전입생)이나 명단에 없는 공통 과목: 학급 시간표 칸의 '과목 선생님'으로 보충
  if (row) {
    const seen: { [k: string]: boolean } = {};
    for (const slot of row.slots) {
      for (const t of slotTexts(slot)) {
        if (/^[A-H](?:[/·,][A-H])*$/.test(t.trim())) continue;
        const p = parseClassSlot(t, teacherNames);
        if (!p.subject || !p.teacher || p.block) continue;
        for (const n of splitNameCell(p.teacher)) {
          const key = `${n}|${p.subject}`;
          if (seen[key]) continue;
          seen[key] = true;
          const tch = find(n);
          const before = tch.duties.length;
          for (const w of students) {
            const st = enrolled(w);
            // 수강 명단에 있는 학생은 그 과목을 들을 때만(같은 과목 다른 선생님 수업이면 넣지 않음)
            if (st && st.courses.some((c) => c.subject === p.subject || splitNameCell(c.teacher || '').some((x) => sameName(x, n, hom)))) continue;
            addDuty(tch, { kind: 'subject', subject: p.subject, label: '반 시간표' }, w);
          }
          if (!tch.duties.length && !before) out.splice(out.indexOf(tch), 1);
        }
      }
    }
  }
  for (const c of clubs)
    for (const w of students) {
      if (typeof w === 'string' ? w !== c.id : !clubOf(c, w)) continue;
      for (const t of c.teachers) addDuty(find(t.name, t.email), { kind: 'club', subject: c.club, label: '동아리' }, w);
    }
  out.forEach((t) => {
    t.duties.sort((a, b) => (a.kind === b.kind ? a.subject.localeCompare(b.subject, 'ko') : a.kind === 'subject' ? -1 : 1));
    t.duties.forEach((d) => d.students.sort());
  });
  return out.sort((a, b) => a.name.localeCompare(b.name, 'ko'));
}

/** 학생 한 명의 수업·선생님 + 동아리(학번만 주면 이름은 견주지 않는다) */
export function studentLines(tt: ITimetable | undefined, who: string | IWho, clubs: IClubRow[] = []): { kind: 'subject' | 'club'; subject: string; label: string; teacher: string; room?: string; course?: ICourse }[] {
  const out: { kind: 'subject' | 'club'; subject: string; label: string; teacher: string; room?: string; course?: ICourse }[] = [];
  const s = typeof who === 'string' ? tt && tt.byId[who] : enrolledAs(tt, who);
  if (s) s.courses.forEach((c) => out.push({ kind: 'subject', subject: c.subject, label: c.block === COMMON_BLOCK ? '공통' : courseLabel(c), teacher: c.teacher, room: c.room, course: c }));
  clubs.filter((c) => (typeof who === 'string' ? c.id === who : clubOf(c, who))).forEach((c) => out.push({ kind: 'club', subject: c.club, label: '동아리', teacher: c.teachers.map((t) => t.name).join(', '), ...(c.place ? { room: c.place } : {}) }));
  return out;
}

// ---------------------------------------------------------------- 반 시간표에서 그날 교시별 선생님

/** 학급 시간표에서 우리 반 줄 */
export function classRow(grid: IScheduleGrid | undefined, grade: number, cls: number): IScheduleRow | undefined {
  if (!grid) return undefined;
  return grid.rows.find((r) => {
    const g = parseClassName(r.name);
    return !!g && g.grade === grade && g.cls === cls;
  });
}

export interface IPeriodTeacher {
  period: number;
  subject: string;
  /** 선생님 이름들(합반·공동 수업이면 여럿). 모르면 [] */
  teachers: string[];
  block?: string;
  /** 선택 블록인데 이 학생 수업을 수강 명단에서 못 찾음 */
  unknown?: boolean;
}

/**
 * 그 요일(0=월) 그 학생이 교시마다 누구에게 수업을 듣는지.
 * 공통 수업 칸('체육 김아상')은 칸의 선생님, 선택 블록 칸('B_화작 홍길동' 또는 'B')은 그 학생의 그 블록 수업 선생님(수강 명단).
 * 칸에 줄이 여러 개면(블록 둘) 학생이 듣는 블록 쪽을 고른다.
 */
export function periodTeachers(row: IScheduleRow | undefined, day: number, st: ITTStudent | undefined, teacherNames?: string[]): IPeriodTeacher[] {
  if (!row) return [];
  const out: IPeriodTeacher[] = [];
  const slots = row.slots.filter((s) => s.day === day).sort((a, b) => a.period - b.period);
  for (const slot of slots) {
    // 칸에 블록 글자만 있으면('B', 'A/B') 그 블록
    const parts = slotTexts(slot).map((t) => (/^[A-H](?:[/·,][A-H])*$/.test(t.trim()) ? { block: t.trim(), subject: '' } : parseClassSlot(t, teacherNames)));
    const blocked = parts.filter((p) => !!p.block);
    if (blocked.length) {
      // 학생이 듣는 블록 수업
      let hit: { p: (typeof parts)[number]; c: ICourse } | undefined;
      for (const p of blocked) {
        const bl = blockList(p.block);
        const c = st && st.courses.find((x) => bl.indexOf(x.block) >= 0);
        if (c) {
          hit = { p, c };
          break;
        }
      }
      if (hit) out.push({ period: slot.period, subject: hit.c.subject, teachers: splitNameCell(hit.c.teacher || ''), block: hit.c.block });
      else out.push({ period: slot.period, subject: blocked.map((p) => p.subject || `${p.block}블록`).join('·'), teachers: [], block: blocked[0].block, unknown: true });
      continue;
    }
    const p = parts[0];
    if (!p || !p.subject) continue;
    out.push({ period: slot.period, subject: p.subject, teachers: p.teacher ? splitNameCell(p.teacher) : [] });
  }
  return out;
}

// ---------------------------------------------------------------- 출결·학적 알림

export type AttendKind = '결석' | '지각' | '조퇴' | '결과' | '전출' | '전학';

/** 전출·전학: 시간표와 상관없이 그 학생의 모든 교과·동아리 선생님께 알림 */
export function isMoveKind(k: AttendKind): boolean {
  return k === '전출' || k === '전학';
}
export const ATTEND_KINDS: { key: AttendKind; icon: string; help: string }[] = [
  { key: '결석', icon: '🏠', help: '그날 모든 교시 선생님께 알립니다.' },
  { key: '조퇴', icon: '🚪', help: '고른 교시부터 마지막 교시까지 선생님께 알립니다.' },
  { key: '지각', icon: '⏰', help: '고른 교시 선생님께 알립니다.' },
  { key: '결과', icon: '📍', help: '수업 중 빠진 교시 선생님께 알립니다.' },
  { key: '전출', icon: '🚚', help: '그 학생의 모든 교과·동아리 선생님께 알립니다. 그 학생 세특을 언제까지 써 달라는 부탁을 함께 보낼 수 있습니다.' },
  { key: '전학', icon: '🏫', help: '그 학생의 모든 교과·동아리 선생님께 알립니다. 그 학생 세특을 언제까지 써 달라는 부탁을 함께 보낼 수 있습니다.' }
];

/** 알림 한 건(학생 한 명·한 날) */
export interface IAttendItem {
  id: string;
  name: string;
  /** YYYY-MM-DD(전출이면 전출일) */
  date: string;
  kind: AttendKind;
  /** 이 선생님 수업 교시와 과목(전출이면 맡은 과목·동아리) */
  periods: { period?: number; subject: string }[];
  /** 조퇴: 몇 교시부터(날마다 다를 때) */
  from?: number;
}

export interface IAttendRecipient {
  name: string;
  email?: string;
  items: IAttendItem[];
}

const DOW = ['일', '월', '화', '수', '목', '금', '토'];
export function dayLabel(iso: string): string {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(iso);
  if (!m) return iso;
  const d = new Date(+m[1], +m[2] - 1, +m[3]);
  return `${+m[2]}/${+m[3]}(${DOW[d.getDay()]})`;
}
/** 0=월 … 4=금, 5=토, 일요일·잘못된 날이면 -1 */
export function weekdayIndex(iso: string): number {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(iso);
  if (!m) return -1;
  const d = new Date(+m[1], +m[2] - 1, +m[3]);
  // 달력에 없는 날(2/30 등)은 다음 달로 넘어가므로 막는다
  if (d.getMonth() !== +m[2] - 1 || d.getDate() !== +m[3]) return -1;
  const g = d.getDay();
  return g === 0 ? -1 : g - 1;
}

/** 평일 수 한도 */
export const MAX_ATTEND_DAYS = 14;

/**
 * from~to 사이 평일(YYYY-MM-DD), 최대 14일.
 * 끝 날이 시작일보다 앞이면 끝 날을 시작일과 같게 본다(예전처럼 둘을 조용히 바꿔 세지 않는다, 10회차)
 */
export function weekdaysBetween(from: string, to: string): string[] {
  const out: string[] = [];
  to = fitEnd(from, to);
  const m1 = /^(\d{4})-(\d{2})-(\d{2})$/.exec(from);
  const m2 = /^(\d{4})-(\d{2})-(\d{2})$/.exec(to || from);
  if (!m1 || !m2) return out;
  const d = new Date(+m1[1], +m1[2] - 1, +m1[3]);
  const end = new Date(+m2[1], +m2[2] - 1, +m2[3]);
  const p = (n: number): string => (n < 10 ? `0${n}` : String(n));
  const endT = end.getTime();
  for (let i = 0; i < 31 && out.length < MAX_ATTEND_DAYS; i++) {
    const day = new Date(d.getFullYear(), d.getMonth(), d.getDate() + i);
    if (day.getTime() > endT) break;
    const k = `${day.getFullYear()}-${p(day.getMonth() + 1)}-${p(day.getDate())}`;
    if (weekdayIndex(k) >= 0 && weekdayIndex(k) < 5) out.push(k);
  }
  return out;
}

/**
 * 받는 선생님 계산.
 * 결석 = 그날 모든 교시, 조퇴 = from교시부터 끝까지, 지각·결과 = 고른 교시(periods), 전출·전학 = 그 학생의 모든 수업·동아리.
 * 같은 선생님은 한 줄로(이메일 → 같은 이름 규칙). 선생님을 모르는 교시는 unknownSlots로 돌려 화면에 알린다.
 */
export function attendRecipients(o: {
  kind: AttendKind;
  students: IWho[];
  dates: string[];
  /** 조퇴: 몇 교시부터 */
  from?: number;
  /** 지각·결과: 교시들 */
  periods?: number[];
  row?: IScheduleRow;
  tt?: ITimetable;
  clubs?: IClubRow[];
  teacherNames?: string[];
  /** 전출: 반 선생님 목록(classTeachers 결과, 반 시간표 보충 포함). 주면 tt·clubs 대신 이것으로 */
  classList?: IClassTeacher[];
}): { list: IAttendRecipient[]; unknownSlots: { id: string; date: string; period: number; subject: string }[]; noClass: string[] } {
  const names: string[] = (o.teacherNames || []).slice();
  if (o.tt) o.tt.courses.forEach((c) => names.push(...splitNameCell(c.teacher || '')));
  (o.clubs || []).forEach((c) => c.teachers.forEach((t) => names.push(t.name)));
  (o.classList || []).forEach((t) => names.push(t.name));
  const hom = homonymBases(names);
  const list: IAttendRecipient[] = [];
  const unknownSlots: { id: string; date: string; period: number; subject: string }[] = [];
  const noClass: string[] = [];
  const get = (name: string, email?: string): IAttendRecipient => {
    const em = lower(email);
    let r = list.find((x) => (em && lower(x.email) === em) || (sameName(x.name, name, hom) && (!em || !x.email || lower(x.email) === em)));
    if (!r) list.push((r = { name, items: [] }));
    if (em && !r.email) r.email = em;
    return r;
  };
  const push = (r: IAttendRecipient, base: Omit<IAttendItem, 'periods'>, p: { period?: number; subject: string }): void => {
    let it = r.items.find((x) => x.id === base.id && x.name === base.name && x.date === base.date && x.kind === base.kind);
    if (!it) r.items.push((it = { ...base, periods: [] }));
    if (!it.periods.some((x) => x.period === p.period && x.subject === p.subject)) it.periods.push(p);
  };
  for (const s of o.students) {
    const st = enrolledAs(o.tt, s);
    if (isMoveKind(o.kind) && o.classList) {
      const date = o.dates[0] || '';
      const base = { id: s.id, name: s.name, date, kind: o.kind };
      for (const t of o.classList)
        for (const d of t.duties) if (d.who ? d.who.indexOf(whoKey(s)) >= 0 : d.students.indexOf(s.id) >= 0) push(get(t.name, t.email), base, { subject: d.kind === 'club' ? `${d.subject}(동아리)` : d.subject });
      continue;
    }
    if (isMoveKind(o.kind)) {
      const date = o.dates[0] || '';
      const base = { id: s.id, name: s.name, date, kind: o.kind };
      if (st) st.courses.forEach((c) => splitNameCell(c.teacher || '').forEach((n) => push(get(n), base, { subject: c.subject })));
      (o.clubs || []).filter((c) => clubOf(c, s)).forEach((c) => c.teachers.forEach((t) => push(get(t.name, t.email), base, { subject: `${c.club}(동아리)` })));
      continue;
    }
    for (const date of o.dates) {
      const day = weekdayIndex(date);
      const all = day >= 0 ? periodTeachers(o.row, day, st, o.teacherNames) : [];
      if (!all.length) {
        noClass.push(`${s.name} ${dayLabel(date)}`);
        continue;
      }
      const want =
        o.kind === '결석'
          ? all
          : o.kind === '조퇴'
            ? all.filter((x) => x.period >= (o.from || 1))
            : all.filter((x) => (o.periods || []).indexOf(x.period) >= 0);
      const base = { id: s.id, name: s.name, date, kind: o.kind };
      for (const p of want) {
        if (!p.teachers.length) {
          unknownSlots.push({ id: s.id, date, period: p.period, subject: p.subject });
          continue;
        }
        p.teachers.forEach((n) => push(get(n), base, { period: p.period, subject: p.subject }));
      }
    }
  }
  list.forEach((r) => {
    r.items.sort((a, b) => (a.date < b.date ? -1 : a.date > b.date ? 1 : a.id < b.id ? -1 : 1));
    r.items.forEach((it) => it.periods.sort((a, b) => (a.period || 0) - (b.period || 0)));
  });
  return { list: list.sort((a, b) => a.name.localeCompare(b.name, 'ko')), unknownSlots, noClass };
}

function esc(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/** 학번 → '2-1 3번' */
export function idLabel(id: string): string {
  const p = parseId(id);
  return p ? `${p.grade}-${p.cls} ${p.num}번` : id;
}

/**
 * 출결 알림 한 분께 보낼 채팅(사유는 담임이 적었을 때만, 생년월일·전화 같은 개인정보는 넣지 않음).
 * setukDue(YYYY-MM-DD)를 주면 전출·전학 학생마다 그 선생님 과목 세특을 그날까지 써 달라는 부탁을 붙인다.
 */
export function attendHtml(
  r: IAttendRecipient,
  o: { by: string; appName: string; reason?: string; extra?: string; sharedNote?: string; from?: number; setukDue?: string; doneLink?: string; noDoneHint?: boolean }
): string {
  const lines = r.items.map((it) => {
    const who = `<b>${esc(idLabel(it.id))} ${esc(it.name)}</b>`;
    if (isMoveKind(it.kind)) {
      const subj = it.periods.map((p) => esc(p.subject)).join(', ');
      const ask = o.setukDue
        ? `<br>&nbsp;&nbsp;✍️ <b>세특 작성 부탁</b>: ${esc(it.name)} 학생의 세특(${subj})을 <b>${esc(dayLabel(o.setukDue))}까지</b> 작성해 주세요.`
        : '';
      return `• ${who} 학생이 ${it.date ? `${esc(dayLabel(it.date))} ` : ''}<b>${esc(it.kind)}</b>합니다. <span style="color:#777">— 선생님 수업: ${subj}</span>${ask}`;
    }
    const ps = it.periods.map((p) => `${p.period}교시 ${esc(p.subject)}`).join(', ');
    const what =
      it.kind === '조퇴' && (it.from || o.from) ? `${it.from || o.from}교시부터 <b>조퇴</b>` : it.kind === '결과' ? '<b>결과</b>(수업 중 빠짐)' : `<b>${esc(it.kind)}</b>`;
    return `• ${who} 학생이 ${esc(dayLabel(it.date))} ${what}합니다. <span style="color:#777">— 선생님 수업: ${ps}</span>`;
  });
  return [
    `<b>📣 ${esc(r.name)} 선생님, ${esc(o.by)} 출결·학적 안내입니다.</b><br>`,
    lines.join('<br>'),
    o.setukDue && !o.noDoneHint && r.items.some((it) => isMoveKind(it.kind))
      ? `<br><br>✅ 세특을 다 쓰셨으면 ${
          o.doneLink ? `<a href="${esc(o.doneLink)}">${esc(o.appName)} 처음 화면</a>` : `${esc(o.appName)} 앱 처음 화면`
        } 맨 위 '✍️ 세특 부탁'에서 <b>작성했어요</b>를 눌러 주세요. 담임 선생님이 현황을 봅니다.`
      : '',
    o.reason && o.reason.trim() ? `<br>사유: ${esc(o.reason.trim())}` : '',
    o.extra && o.extra.trim() ? `<br><br>${esc(o.extra.trim()).replace(/\n/g, '<br>')}` : '',
    o.sharedNote ? `<br>${esc(o.sharedNote)}` : '',
    `<br><br><i>※ 담임 선생님이 ${esc(o.appName)} 앱으로 보낸 메시지입니다. NEIS 출결은 담임 선생님이 따로 처리합니다.</i>`
  ].join('');
}

/** 담임 반 표시('2학년 1반 김하늘') */
export function classTitle(h: Pick<IHomeroom, 'grade' | 'cls'> & { teacherName?: string }): string {
  return `${h.grade}학년 ${h.cls}반${h.teacherName ? ` ${h.teacherName}` : ''}`;
}

/** 자유 글 → 채팅 html(줄바꿈 유지) */
export function textHtml(text: string): string {
  return esc(text.trim()).replace(/\n/g, '<br>');
}

/* ── 명단에 계정이 없는 학생(전입생 등)의 학교 계정 찾기 ── */

/**
 * 같은 반(또는 학교) 학생들의 계정 주소 모양(예: 26_10415@학교)으로 학번 id 학생의 주소를 짐작한다.
 * 학번과 앞부분이 맞는 주소가 가장 많은 모양을 쓴다. 모양을 모르면 undefined
 */
export function guessStudentUpn(list: { id: string; email?: string }[], id: string): string | undefined {
  if (!/^\d{5}$/.test(id)) return undefined;
  const count: { [k: string]: number } = {};
  list.forEach((s) => {
    const m = /^([^@\s]*?)(\d{5})@([^@\s]+)$/.exec((s.email || '').trim().toLowerCase());
    if (!m || m[2] !== s.id) return;
    const k = `${m[1]}\u0000${m[3]}`;
    count[k] = (count[k] || 0) + 1;
  });
  const best = Object.keys(count).sort((a, b) => count[b] - count[a] || (a < b ? -1 : 1))[0];
  if (!best) return undefined;
  const [pre, domain] = best.split('\u0000');
  return `${pre}${id}@${domain}`;
}

/**
 * 찾은 계정의 표시 이름이 학생 이름과 맞는지(공백·영문 대소문자 무시, '10428 최학생'처럼 앞뒤 글자가 붙어도 됨).
 * formalName(학생 시트 비고의 정식 이름)이 표시 이름에 들어 있어도 맞음(9회차 R9F-5)
 */
export function accountNameFits(displayName: string | undefined, name: string, formalName?: string): boolean {
  const d = studentNameKey(displayName);
  return !!d && studentNameKeys({ name: name || '', formalName }).some((n) => d.indexOf(n) >= 0);
}

/** 학교 계정에서 찾은 주소를 명단에 계정이 없는 학생에게 붙인다(key = 학번|이름). 붙인 학생은 acctFound */
export function withFoundAccounts<T extends { id: string; name: string; email?: string }>(list: T[], found: { [key: string]: string }): (T & { acctFound?: boolean })[] {
  return list.map((s) => {
    if (s.email) return s;
    const mail = found[`${s.id}|${squash(s.name)}`];
    return mail ? { ...s, email: mail, acctFound: true } : s;
  });
}

export const foundKey = (id: string, name: string): string => `${id}|${squash(name)}`;
