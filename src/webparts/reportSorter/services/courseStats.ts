import { COMMON_BLOCK, ICourse, ITimetable, blockOrder, splitTeachers } from './timetable';

/**
 * 수업·분반 조회 2단계(한눈에 보기·이동반 편성표·분반 현황)에 쓰는 계산.
 * 모두 이미 읽은 시간표(ITimetable)로만 계산하고 엑셀을 다시 읽지 않는다.
 */

export interface IBlockSummary {
  block: string;
  courses: number;
  /** 이 블록 수업을 듣는 학생 수(한 명은 한 번만) */
  students: number;
  min: number;
  max: number;
  avg: number;
}

export interface ISubjectSummary {
  subject: string;
  blocks: string[];
  sections: number;
  students: number;
  teachers: string[];
}

/** 한 학년의 선택(이동) 수업 */
export function electives(tt: ITimetable, grade: number): ICourse[] {
  return tt.courses.filter((c) => c.grade === grade && c.block !== COMMON_BLOCK);
}

export function blocksOf(courses: ICourse[]): string[] {
  const out: string[] = [];
  courses.forEach((c) => out.indexOf(c.block) < 0 && out.push(c.block));
  return out.sort((a, b) => blockOrder(a) - blockOrder(b));
}

export function blockSummary(courses: ICourse[]): IBlockSummary[] {
  return blocksOf(courses).map((block) => {
    const list = courses.filter((c) => c.block === block);
    const sizes = list.map((c) => c.students.length);
    const seen: { [id: string]: boolean } = {};
    list.forEach((c) => c.students.forEach((s) => (seen[s.id] = true)));
    const total = sizes.reduce((a, b) => a + b, 0);
    return {
      block,
      courses: list.length,
      students: Object.keys(seen).length,
      min: sizes.length ? Math.min(...sizes) : 0,
      max: sizes.length ? Math.max(...sizes) : 0,
      avg: list.length ? Math.round((total / list.length) * 10) / 10 : 0
    };
  });
}

export function subjectSummary(courses: ICourse[]): ISubjectSummary[] {
  const by: { [s: string]: ISubjectSummary } = {};
  for (const c of courses) {
    const x = (by[c.subject] = by[c.subject] || { subject: c.subject, blocks: [], sections: 0, students: 0, teachers: [] });
    x.sections++;
    x.students += c.students.length;
    if (x.blocks.indexOf(c.block) < 0) x.blocks.push(c.block);
    for (const t of splitTeachers(c.teacher)) if (x.teachers.indexOf(t) < 0) x.teachers.push(t);
  }
  const out = Object.keys(by).map((k) => by[k]);
  out.forEach((x) => x.blocks.sort((a, b) => blockOrder(a) - blockOrder(b)));
  return out.sort((a, b) => b.students - a.students || a.subject.localeCompare(b.subject));
}

/** 편성표: 블록(줄) × 이동반 번호(칸). 이동반 번호가 없는 수업(편성표에 없는 수업)은 outside로 따로 */
export function courseGrid(courses: ICourse[]): {
  blocks: string[];
  sections: number[];
  cell: (block: string, section: number) => ICourse[];
  outside: ICourse[];
} {
  const outside = courses.filter((c) => !c.section);
  courses = courses.filter((c) => !!c.section);
  const blocks = blocksOf(courses);
  const secs: number[] = [];
  courses.forEach((c) => secs.indexOf(c.section) < 0 && secs.push(c.section));
  secs.sort((a, b) => a - b);
  const map: { [k: string]: ICourse[] } = {};
  for (const c of courses) (map[`${c.block}|${c.section}`] = map[`${c.block}|${c.section}`] || []).push(c);
  return { blocks, sections: secs, cell: (b, s) => map[`${b}|${s}`] || [], outside };
}

/** 수업 학생이 어느 반에서 왔는지: [{grade, cls, n}] */
export function classSpread(c: ICourse): { grade: number; cls: number; n: number }[] {
  const by: { [k: string]: { grade: number; cls: number; n: number } } = {};
  for (const s of c.students) {
    const k = `${s.grade}-${s.cls}`;
    (by[k] = by[k] || { grade: s.grade, cls: s.cls, n: 0 }).n++;
  }
  return Object.keys(by)
    .map((k) => by[k])
    .sort((a, b) => a.grade - b.grade || a.cls - b.cls);
}

/** 반 × 블록: 그 반 학생들이 그 블록에서 듣는 수업 수 */
export function classBlockMatrix(
  tt: ITimetable,
  grade: number
): { classes: number[]; blocks: string[]; cell: (cls: number, block: string) => { courses: number; students: number } } {
  const list = electives(tt, grade);
  const blocks = blocksOf(list);
  const classes: number[] = [];
  tt.students.filter((s) => s.grade === grade).forEach((s) => classes.indexOf(s.cls) < 0 && classes.push(s.cls));
  classes.sort((a, b) => a - b);
  const map: { [k: string]: { set: { [key: string]: boolean }; students: number } } = {};
  for (const c of list)
    for (const s of c.students) {
      const k = `${s.cls}|${c.block}`;
      const m = (map[k] = map[k] || { set: {}, students: 0 });
      m.set[c.key] = true;
      m.students++;
    }
  return {
    classes,
    blocks,
    cell: (cls, block) => {
      const m = map[`${cls}|${block}`];
      return m ? { courses: Object.keys(m.set).length, students: m.students } : { courses: 0, students: 0 };
    }
  };
}
