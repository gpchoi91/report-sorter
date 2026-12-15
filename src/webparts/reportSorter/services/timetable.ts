import { IHomeroom, IStudent, toStudentId } from './classify';
import { homonymBases, sameName } from './names';
import { FORMAL_NAME_FIX, sameStudentName, studentNameKey } from './studentName';

/**
 * 수업·분반 조회용 데이터.
 * 선생님 통합 자료의 '담당 수업'(수업 한 줄 = 강의실 하나, 이동반 편성)과
 * 학생 통합 자료의 '수강'(나이스 학생편성현황 모양, 학생 한 명의 수업 하나 = 한 줄)을 읽어 앱에서 계산한다.
 * 두 시트는 다른 파일에 있으므로 줄만 받는다.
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
  /** MS 계정 */
  email?: string;
  /** 센스쿨 계정 아이디(없으면 비움) */
  senAccount?: string;
  /** 학생 시트 비고의 정식 이름(외국 이름 등). 수강 시트에 이 이름으로 적혀도 같은 학생(name은 학생 시트 이름) */
  formalName?: string;
  /** 수강 시트에는 있는데 학생 시트(학생 명단)에 그 학번이 없음(전출 등으로 명단에서 빠진 학생, R12F-10). 학생 시트가 비었으면 붙이지 않는다 */
  noRoster?: boolean;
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
  /** 관리자가 확인할 것(번호 중복, 학기 다름 등). 화면 위에 노란 안내로 보인다 */
  warnings: string[];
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

/** 강의실 이름에서 블록을 짐작: '탐D - …', '선A-…' → D, A. 숫자로 시작하거나 'B동 201'·'PC실'이면 공통 */
export function blockFromRoom(room: string): string {
  const m = /^[가-힣]{0,2}\s*([A-Z])(?![A-Za-z가-힣])/.exec(room.trim());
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

/** 수업 열쇠: 공백 차이('문학 (3)' vs '문학(3)')는 같은 수업으로 */
function courseKey(grade: number, room: string, course: string): string {
  return `${grade}|${room.replace(/\s+/g, '')}|${course.replace(/\s+/g, '')}`;
}

/** 머리글 줄 찾기: 각 묶음 중 하나라도 있으면 됨(별칭 허용, 공백 무시) */
function findHeader(rows: Cell[][], groups: string[][], maxScan: number = 30): number {
  for (let r = 0; r < Math.min(rows.length, maxScan); r++) {
    const texts = (rows[r] || []).map((v) => str(v).replace(/\s/g, ''));
    if (groups.every((g) => g.some((k) => texts.indexOf(k.replace(/\s/g, '')) >= 0))) return r;
  }
  return -1;
}

/**
 * '수강' 시트(나이스 학생편성현황 모양)의 학년도 열에서 가장 많이 적힌 학년도(같으면 이른 학년도: 아직 지난 학년도 명단일 수 있게).
 * 학생 통합 자료가 어느 학년도 것인지 파일 자체로 아는 데 쓴다. 열이 없거나 값이 없으면 undefined
 */
export function enrollSheetYear(rows: Cell[][]): number | undefined {
  const h = findHeader(rows, [['반'], ['번호'], ['성명', '이름'], ['학년도']]);
  if (h < 0) return undefined;
  const yc = col(rows[h], '학년도');
  if (yc < 0) return undefined;
  const count: { [y: number]: number } = {};
  for (let r = h + 1; r < rows.length; r++) {
    const v = num((rows[r] || [])[yc]);
    if (v >= 2000 && v <= 2999) count[v] = (count[v] || 0) + 1;
  }
  let best: number | undefined;
  Object.keys(count)
    .map(Number)
    .forEach((y) => {
      if (best === undefined || count[y] > count[best] || (count[y] === count[best] && y < best)) best = y;
    });
  return best;
}

/** 시트 맨 위 '학년도 2026', '학기 2' 같은 칸을 찾는다('2026학년도 2학기' 한 칸도) */
export function findLabelValue(rows: Cell[][], label: string, maxScan: number = 20): number | undefined {
  const n = Math.min(rows.length, maxScan);
  for (let r = 0; r < n; r++) {
    const row = rows[r] || [];
    for (let c = 0; c < row.length - 1; c++) {
      if (str(row[c]) === label) {
        const v = num(row[c + 1]);
        if (!isNaN(v)) return v;
      }
    }
  }
  const re = label === '학년도' ? /(\d{4})\s*학년도/ : label === '학기' ? /(?:^|[^\d])([12])\s*학기/ : undefined;
  if (!re) return undefined;
  for (let r = 0; r < n; r++) {
    for (const v of rows[r] || []) {
      const m = re.exec(str(v));
      if (m) return Number(m[1]);
    }
  }
  return undefined;
}

/**
 * @param courseRows  선생님 통합 자료 '담당 수업' 시트
 * @param enrollRows  학생 통합 자료 '수강' 시트(개설강의실이 빈 줄은 이동반을 정하기 전으로 보고 건너뜀)
 * @param roster      학생 통합 자료 '학생' 시트 학생(계정 주소를 붙이는 데 씀)
 */
export function buildTimetable(courseRows: Cell[][], enrollRows: Cell[][], roster: IStudent[]): ITimetable {
  // ---- 수업(이동반 편성) ----
  const h = findHeader(courseRows, [['학년'], ['블록'], ['이동반'], ['교사', '담당 교사', '담당교사', '교사명']]);
  if (h < 0) throw new Error("'담당 수업' 시트에서 '학년·블록·이동반·교사' 머리글을 찾지 못했습니다. 머리글 이름을 확인해 주세요.");
  const H = courseRows[h];
  const ci = {
    grade: col(H, '학년'),
    block: col(H, '블록'),
    section: col(H, '이동반'),
    subject: col(H, '과목명', '과목'),
    short: col(H, '표시 과목', '약칭'),
    teacher: col(H, '교사', '담당 교사', '교사명'),
    remark: col(H, '비고'),
    room: col(H, '개설강의실', '강의실'),
    course: col(H, '개설과목')
  };
  if (ci.room < 0) throw new Error("'담당 수업' 시트에 '개설강의실' 열이 없습니다.");

  // 같은 이름 선생님(괄호만 다름)은 합칠 때 괄호까지 본다
  const homonyms = homonymBases(courseRows.slice(h + 1).map((row) => str((row || [])[ci.teacher])));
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
    const dup = courseBy[c.key];
    if (dup) {
      // 같은 강의실·같은 과목 두 줄(공동 수업·합반): 교사만 합친다
      if (c.teacher && !sameName(dup.teacher, c.teacher, homonyms)) dup.teacher = dup.teacher ? `${dup.teacher}, ${c.teacher}` : c.teacher;
      continue;
    }
    courses.push(c);
    courseBy[c.key] = c;
    const rk = `${grade}|${room}`;
    (roomBy[rk] = roomBy[rk] || []).push(c);
  }

  // ---- 학생 수강('수강' 시트, 나이스 학생편성현황 모양) ----
  const eh = findHeader(enrollRows, [['반'], ['번호'], ['성명', '이름'], ['개설강의실']]);
  if (eh < 0) throw new Error("'수강' 시트에서 '반·번호·성명·개설강의실' 머리글을 찾지 못했습니다. 머리글 이름을 확인해 주세요.");
  const E = enrollRows[eh];
  const ei = {
    grade: col(E, '계열/학년/학과', '학년'),
    cls: col(E, '반'),
    num: col(E, '번호'),
    name: col(E, '성명', '이름'),
    course: col(E, '개설과목(학점)', '개설과목'),
    room: col(E, '개설강의실'),
    year: col(E, '학년도'),
    semester: col(E, '학기')
  };
  const warnings: string[] = [];

  // 학번 → 학생 시트의 이름·계정. 수강 줄의 이름과 같을 때만 계정을 붙인다(번호가 밀린 줄에 남의 계정이 붙지 않게).
  // 이름 비교는 studentName.ts 공통 규칙: 학생 시트 이름이나 비고의 정식 이름 가운데 하나와 같으면 같은 학생(8회차 A)
  const rosterOf: { [id: string]: IStudent } = {};
  for (const s of roster) rosterOf[toStudentId(s)] = s;
  /** 학번이 학생 시트에 있는데 이름이 달라 계정을 붙이지 않은 학생 */
  const nameDiff: string[] = [];
  /** 이 수강 줄(학번·이름)에 맞는 학생 시트 줄(이름이 다르면 없음) */
  const rosterFor = (id: string, name: string): IStudent | undefined => {
    const r = rosterOf[id];
    if (!r) return undefined;
    if (!sameStudentName(r, name)) {
      if (nameDiff.indexOf(id) < 0) nameDiff.push(id);
      return undefined;
    }
    return r;
  };

  const byId: { [id: string]: ITTStudent } = {};
  const students: ITTStudent[] = [];
  /** 같은 번호에 다른 이름(번호 중복 입력 의심) */
  const dupNames: { [id: string]: string[] } = {};
  const getStudent = (grade: number, cls: number, n: number, name: string): ITTStudent => {
    const id = toStudentId({ grade, cls, num: n });
    let s = byId[id];
    if (!s) {
      // MS 계정·센스쿨 계정은 학번·이름이 학생 시트와 같을 때만. 이름이 맞으면 화면에는 학생 시트 이름을 보인다
      const r = rosterFor(id, name);
      s = { id, grade, cls, num: n, name: r ? r.name : name, email: r ? r.email : undefined, courses: [] };
      if (r && r.senAccount) s.senAccount = r.senAccount;
      if (r && r.formalName) s.formalName = r.formalName;
      if (roster.length && !rosterOf[id]) s.noRoster = true;
      byId[id] = s;
      students.push(s);
    } else if (!sameStudentName(s, name)) {
      const l = (dupNames[id] = dupNames[id] || [s.name]);
      if (!l.some((x) => studentNameKey(x) === studentNameKey(name))) l.push(name);
    }
    return s;
  };

  let unmatchedRows = 0;
  let emptyRows = 0;
  let dataRows = 0;
  const enrollYears: { [v: number]: number } = {};
  const enrollSems: { [v: number]: number } = {};
  for (let r = eh + 1; r < enrollRows.length; r++) {
    const row = enrollRows[r] || [];
    const grade = num(row[ei.grade]);
    const cls = num(row[ei.cls]);
    const n = num(row[ei.num]);
    const name = str(row[ei.name]);
    if (name && str(row[ei.room])) dataRows++;
    if (!(grade >= 1 && grade <= 3) || !(cls >= 1) || !(n >= 1) || !name) continue;
    if (ei.year >= 0 && !isNaN(num(row[ei.year]))) enrollYears[num(row[ei.year])] = 1;
    if (ei.semester >= 0 && !isNaN(num(row[ei.semester]))) enrollSems[num(row[ei.semester])] = 1;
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

  // 수강 줄은 있는데 한 명도 못 읽었으면 열 이름이 바뀐 것: 조용히 0명으로 두지 않는다
  if (dataRows > 0 && students.length === 0) {
    const miss = [
      ei.grade < 0 && "'계열/학년/학과'(또는 '학년')",
      ei.cls < 0 && "'반'",
      ei.num < 0 && "'번호'",
      ei.name < 0 && "'성명'"
    ].filter((x): x is string => !!x);
    throw new Error(
      `'수강' 시트에서 학년·반·번호·성명을 읽지 못했습니다${miss.length ? `(${miss.join('·')} 열이 없음)` : ''}. 머리글 이름을 확인해 주세요.`
    );
  }

  const dupIds = Object.keys(dupNames).sort();
  if (nameDiff.length)
    warnings.push(
      `수강 시트와 학생 시트에서 같은 학번인데 이름이 다른 학생이 ${nameDiff.length}명 있습니다(학번 ${nameDiff.slice(0, 5).join(', ')}${
        nameDiff.length > 5 ? ' 등' : ''
      }). 다른 학생의 계정이 붙지 않도록 이 학생들은 계정 없이 보입니다. 두 시트의 번호·이름을 확인해 주세요. ${FORMAL_NAME_FIX}`
    );
  if (dupIds.length) {
    const sample = dupIds.slice(0, 5).map((id) => `${id}(${dupNames[id].join('·')})`);
    warnings.push(
      `수강 시트에 같은 학번에 다른 이름이 ${dupIds.length}건 있습니다: ${sample.join(', ')}${dupIds.length > 5 ? ' 등' : ''}. 한 학생으로 합쳐 보이니 번호를 확인해 주세요.`
    );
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

  const year = findLabelValue(courseRows, '학년도');
  const semester = findLabelValue(courseRows, '학기');
  const ys = Object.keys(enrollYears).map(Number);
  const ss = Object.keys(enrollSems).map(Number);
  if ((year && ys.length && ys.indexOf(year) < 0) || (semester && ss.length && ss.indexOf(semester) < 0)) {
    warnings.push(
      `수강 시트는 ${ys.join('·')}학년도 ${ss.join('·')}학기 것인데, 담당 수업은 ${year || '?'}학년도 ${semester || '?'}학기입니다. 학생 명단이 지난 학기 것일 수 있으니 관리자에게 확인해 주세요.`
    );
  }

  return {
    year,
    semester,
    courses,
    students,
    byId,
    unmatchedRows,
    emptyRows,
    warnings
  };
}

/** 학번·이름 검색: 맞는 학생 전부 */
export function searchStudentsAll(tt: ITimetable, q: string): ITTStudent[] {
  // 전각 숫자(２０１０１)는 보통 숫자로, 공백·대소문자는 무시
  let t = (q.normalize ? q.normalize('NFKC') : q).replace(/\s/g, '').toLowerCase();
  if (!t) return [];
  // '2학년 1반 3번' → '2-1-3'
  const k = /^(\d)학년(\d{1,2})반(?:(\d{1,2})번?)?$/.exec(t);
  if (k) t = `${k[1]}-${k[2]}${k[3] ? `-${k[3]}` : ''}`;
  if (/^\d+$/.test(t)) {
    // 5자리 학번이면 정확히, 짧으면 앞자리 일치(예: 301 → 3학년 1반)
    return tt.students.filter((s) => s.id.indexOf(t) === 0);
  }
  const m = /^(\d)-(\d{1,2})(?:-(\d{1,2}))?$/.exec(t);
  if (m) {
    return tt.students.filter((s) => s.grade === +m[1] && s.cls === +m[2] && (!m[3] || s.num === +m[3]));
  }
  // 학생 시트 이름 또는 비고의 정식 이름(영문은 대소문자 무시)
  return tt.students.filter((s) => [s.name, s.formalName].some((n) => !!n && studentNameKey(n).indexOf(t) >= 0));
}

/** 학번·이름 검색(앞 limit명만) */
export function searchStudents(tt: ITimetable, q: string, limit: number = 40): ITTStudent[] {
  return searchStudentsAll(tt, q).slice(0, limit);
}

/** 선택 수업 수 · 공통 수업 수 */
export function countKinds(courses: ICourse[]): { elective: number; common: number } {
  let common = 0;
  for (const c of courses) if (c.block === COMMON_BLOCK) common++;
  return { elective: courses.length - common, common };
}

/** 교사 이름 비교는 공통 규칙(names.ts)을 쓴다. 예전 가져오기 경로를 위해 다시 내보낸다 */
export { sameTeacher } from './names';

/** 교사 칸을 사람별로 나누기(과목 요약 등) */
export function splitTeachers(courseTeacher: string): string[] {
  const out: string[] = [];
  for (const chunk of courseTeacher.split(/[,/·]/)) {
    const t = chunk.trim();
    if (!t) continue;
    const words = t.replace(/\([^)]*\)/g, ' ').trim().split(/\s+/);
    if (words.length > 1 && words.every((w) => w.length >= 3) && !/\(/.test(t)) out.push(...words);
    else out.push(t);
  }
  return out;
}

export function homeroomOf(homerooms: IHomeroom[], grade: number, cls: number): IHomeroom | undefined {
  return homerooms.find((h) => h.grade === grade && h.cls === cls);
}

/** '2학년 A블록 3반' 같은 수업 이름(편성표에 없는 수업은 반 번호 없이) */
export function courseLabel(c: ICourse): string {
  if (!c.section) return c.block === COMMON_BLOCK ? `${c.grade}학년 공통` : `${c.grade}학년 ${c.block}블록`;
  return c.block === COMMON_BLOCK ? `${c.grade}학년 ${c.section}반 공통` : `${c.grade}학년 ${c.block}블록 ${c.section}반`;
}

/** 교사 칸 표시 글자(비었으면 이유) */
export function teacherText(c: ICourse): string {
  return c.teacher || (c.section ? '(미입력)' : '(편성표에 없음)');
}
