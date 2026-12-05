import { IHomeroom, IStudent, toStudentId } from './classify';
import { findHeaderRow } from './roster';

/**
 * 수업·분반 조회용 데이터.
 * 명단 엑셀의 수식 시트(분반 명단·학생별 시간표·반별 조회 …)는 읽지 않고,
 * 원본인 '이동반 편성(입력)'(수업 한 줄 = 강의실 하나)과
 * 숨김 시트 '학생편성현황(…)'(학생 한 명의 수업 하나 = 한 줄)을 읽어 앱에서 계산한다.
 */

export const COMMON_BLOCK = '공통';

export interface ICourse {
  key: string;
  grade: number;
  /** A~H 또는 '공통' */
  block: string;
  /** 이동반 번호(공통이면 반 번호) */
  section: number;
  subject: string;
  /** 편성표에 쓰는 짧은 이름(없으면 과목명) */
  short: string;
  teacher: string;
  room: string;
  course: string;
  remark: string;
  students: ITTStudent[];
}

export interface ITTStudent {
  id: string;
  grade: number;
  cls: number;
  num: number;
  name: string;
  email?: string;
  courses: ICourse[];
}

export interface ITimetable {
  year?: number;
  semester?: number;
  courses: ICourse[];
  students: ITTStudent[];
  /** 학번 → 학생 */
  byId: { [id: string]: ITTStudent };
  /** 편성표에 없는 수업으로 들어간 줄 수(확인용) */
  unmatchedRows: number;
  /** 수강 정보가 없는 줄(학적 반영 등) */
  emptyRows: number;
}

type Cell = string | number | undefined;

function str(v: Cell): string {
  return v === undefined || (v as unknown) === null ? '' : String(v).trim();
}
function num(v: Cell): number {
  const m = /\d+/.exec(str(v));
  return m ? Number(m[0]) : NaN;
}
function col(header: Cell[], ...names: string[]): number {
  const t = header.map((h) => str(h).replace(/\s/g, ''));
  for (const n of names) {
    const i = t.indexOf(n.replace(/\s/g, ''));
    if (i >= 0) return i;
  }
  return -1;
}

/** 강의실 이름에서 블록을 짐작: '탐D - …', '선A-…' → D, A. 숫자로 시작하면 공통 */
export function blockFromRoom(room: string): string {
  const m = /^[가-힣]{0,2}\s*([A-Z])(?![A-Za-z])/.exec(room.trim());
  return m ? m[1] : COMMON_BLOCK;
}

/** 블록 정렬: A, B, … H, 공통 */
export function blockOrder(b: string): number {
  if (b === COMMON_BLOCK) return 100;
  return b.length === 1 && b >= 'A' && b <= 'Z' ? b.charCodeAt(0) - 64 : 50;
}

export function compareCourse(a: ICourse, b: ICourse): number {
  return (
    a.grade - b.grade ||
    blockOrder(a.block) - blockOrder(b.block) ||
    (a.block === COMMON_BLOCK ? a.subject.localeCompare(b.subject) || a.section - b.section : a.section - b.section || a.subject.localeCompare(b.subject))
  );
}

function courseKey(grade: number, room: string, course: string): string {
  return `${grade}|${room}|${course}`;
}

/** 시트 맨 위 '학년도 2026', '학기 2' 같은 칸을 찾는다 */
function findLabelValue(rows: Cell[][], label: string, maxScan: number = 12): number | undefined {
  for (let r = 0; r < Math.min(rows.length, maxScan); r++) {
    const row = rows[r] || [];
    for (let c = 0; c < row.length - 1; c++) {
      if (str(row[c]) === label) {
        const v = num(row[c + 1]);
        if (!isNaN(v)) return v;
      }
    }
  }
  return undefined;
}

/**
 * @param courseRows  '이동반 편성(입력)' 시트
 * @param enrollRows  '학생편성현황(…)' 시트
 * @param roster      '계정' 시트 학생(계정 주소를 붙이는 데 씀)
 */
export function buildTimetable(courseRows: Cell[][], enrollRows: Cell[][], roster: IStudent[]): ITimetable {
  // ---- 수업(이동반 편성) ----
  const h = findHeaderRow(courseRows, ['학년', '블록', '이동반', '교사']);
  if (h < 0) throw new Error("'이동반 편성(입력)' 시트에서 '학년·블록·이동반·교사' 머리글을 찾지 못했습니다.");
  const H = courseRows[h];
  const ci = {
    grade: col(H, '학년'),
    block: col(H, '블록'),
    section: col(H, '이동반'),
    subject: col(H, '과목명', '과목'),
    short: col(H, '표시 과목', '약칭'),
    teacher: col(H, '교사', '담당 교사'),
    remark: col(H, '비고'),
    room: col(H, '개설강의실', '강의실'),
    course: col(H, '개설과목')
  };
  if (ci.room < 0) throw new Error("'이동반 편성(입력)' 시트에 '개설강의실' 열이 없습니다.");

  const courses: ICourse[] = [];
  const courseBy: { [k: string]: ICourse } = {};
  const roomBy: { [k: string]: ICourse[] } = {};
  for (let r = h + 1; r < courseRows.length; r++) {
    const row = courseRows[r] || [];
    const grade = num(row[ci.grade]);
    const room = str(row[ci.room]);
    if (!(grade >= 1 && grade <= 3) || !room) continue;
    const subject = str(row[ci.subject]) || str(row[ci.course]).replace(/\(\d+\)$/, '');
    const c: ICourse = {
      key: courseKey(grade, room, str(row[ci.course])),
      grade,
      block: str(row[ci.block]) || blockFromRoom(room),
      section: num(row[ci.section]) || 0,
      subject,
      short: (ci.short >= 0 && str(row[ci.short])) || subject,
      teacher: str(row[ci.teacher]),
      room,
      course: str(row[ci.course]),
      remark: ci.remark >= 0 ? str(row[ci.remark]) : '',
      students: []
    };
    if (courseBy[c.key]) continue;
    courses.push(c);
    courseBy[c.key] = c;
    const rk = `${grade}|${room}`;
    (roomBy[rk] = roomBy[rk] || []).push(c);
  }

  // ---- 학생 수강(학생편성현황) ----
  const eh = findHeaderRow(enrollRows, ['반', '번호', '성명', '개설강의실']);
  if (eh < 0) throw new Error("'학생편성현황' 시트에서 '반·번호·성명·개설강의실' 머리글을 찾지 못했습니다.");
  const E = enrollRows[eh];
  const ei = {
    grade: col(E, '계열/학년/학과', '학년'),
    cls: col(E, '반'),
    num: col(E, '번호'),
    name: col(E, '성명', '이름'),
    course: col(E, '개설과목(학점)', '개설과목'),
    room: col(E, '개설강의실')
  };

  const emailOf: { [id: string]: string | undefined } = {};
  for (const s of roster) emailOf[toStudentId(s)] = s.email;

  const byId: { [id: string]: ITTStudent } = {};
  const students: ITTStudent[] = [];
  const getStudent = (grade: number, cls: number, n: number, name: string): ITTStudent => {
    const id = toStudentId({ grade, cls, num: n });
    let s = byId[id];
    if (!s) {
      s = { id, grade, cls, num: n, name, email: emailOf[id], courses: [] };
      byId[id] = s;
      students.push(s);
    }
    return s;
  };

  let unmatchedRows = 0;
  let emptyRows = 0;
  for (let r = eh + 1; r < enrollRows.length; r++) {
    const row = enrollRows[r] || [];
    const grade = num(row[ei.grade]);
    const cls = num(row[ei.cls]);
    const n = num(row[ei.num]);
    const name = str(row[ei.name]);
    if (!(grade >= 1 && grade <= 3) || !(cls >= 1) || !(n >= 1) || !name) continue;
    const s = getStudent(grade, cls, n, name);
    const room = str(row[ei.room]);
    const courseName = str(row[ei.course]);
    if (!room) {
      emptyRows++;
      continue;
    }
    let c = courseBy[courseKey(grade, room, courseName)];
    if (!c) {
      const same = roomBy[`${grade}|${room}`];
      if (same && same.length === 1) c = same[0];
    }
    if (!c) {
      // 편성표에 아직 없는 수업: 강의실 이름으로 임시 수업을 만든다
      unmatchedRows++;
      const subject = courseName.replace(/\(\d+\)$/, '') || room;
      c = {
        key: courseKey(grade, room, courseName),
        grade,
        block: blockFromRoom(room),
        section: 0,
        subject,
        short: subject,
        teacher: '',
        room,
        course: courseName,
        remark: '편성표에 없는 수업',
        students: []
      };
      courses.push(c);
      courseBy[c.key] = c;
    }
    if (c.students.indexOf(s) < 0) c.students.push(s);
    if (s.courses.indexOf(c) < 0) s.courses.push(c);
  }

  // 계정 명단에만 있고 수강 정보가 없는 학생도 찾을 수 있게
  for (const st of roster) {
    if (!byId[toStudentId(st)]) getStudent(st.grade, st.cls, st.num, st.name);
  }

  const byStudent = (a: ITTStudent, b: ITTStudent): number => a.grade - b.grade || a.cls - b.cls || a.num - b.num;
  students.sort(byStudent);
  courses.sort(compareCourse);
  for (const c of courses) c.students.sort(byStudent);
  for (const s of students) s.courses.sort(compareCourse);

  return {
    year: findLabelValue(courseRows, '학년도'),
    semester: findLabelValue(courseRows, '학기'),
    courses,
    students,
    byId,
    unmatchedRows,
    emptyRows
  };
}

/** 학번·이름 검색 */
export function searchStudents(tt: ITimetable, q: string, limit: number = 40): ITTStudent[] {
  const t = q.replace(/\s/g, '');
  if (!t) return [];
  if (/^\d+$/.test(t)) {
    // 5자리 학번이면 정확히, 짧으면 앞자리 일치(예: 301 → 3학년 1반)
    return tt.students.filter((s) => s.id.indexOf(t) === 0).slice(0, limit);
  }
  const m = /^(\d)-(\d{1,2})(?:-(\d{1,2}))?$/.exec(t);
  if (m) {
    return tt.students
      .filter((s) => s.grade === +m[1] && s.cls === +m[2] && (!m[3] || s.num === +m[3]))
      .slice(0, limit);
  }
  return tt.students.filter((s) => s.name.indexOf(t) >= 0).slice(0, limit);
}

/** 선택 수업 수 · 공통 수업 수 */
export function countKinds(courses: ICourse[]): { elective: number; common: number } {
  let common = 0;
  for (const c of courses) if (c.block === COMMON_BLOCK) common++;
  return { elective: courses.length - common, common };
}

/** 교사 이름이 같은지(‘김영연’ vs ‘김영연(국어)’ 등 느슨하게) */
export function sameTeacher(courseTeacher: string, myName: string): boolean {
  const a = courseTeacher.replace(/\(.*\)|\s/g, '');
  const mine = myName.replace(/\(.*\)/g, '').trim();
  const cands = [mine.replace(/\s/g, ''), mine.split(/\s+/)[0]].filter((x) => !!x);
  const parts = a.split(/[,/·]/);
  return !!a && cands.some((b) => a === b || parts.indexOf(b) >= 0);
}

export function homeroomOf(homerooms: IHomeroom[], grade: number, cls: number): IHomeroom | undefined {
  return homerooms.find((h) => h.grade === grade && h.cls === cls);
}

/** '2학년 A블록 3반' 같은 수업 이름 */
export function courseLabel(c: ICourse): string {
  return c.block === COMMON_BLOCK ? `${c.grade}학년 ${c.section}반 공통` : `${c.grade}학년 ${c.block}블록 ${c.section}반`;
}
