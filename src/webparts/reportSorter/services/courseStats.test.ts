import { ICourse, ITTStudent, ITimetable } from './timetable';
import { blockSummary, classBlockMatrix, classSpread, courseGrid, electives, subjectSummary } from './courseStats';

const st = (grade: number, cls: number, num: number): ITTStudent => ({ id: `${grade}${String(cls).padStart(2, '0')}${String(num).padStart(2, '0')}`, grade, cls, num, name: `s${cls}${num}`, courses: [] });
const s1 = st(2, 1, 1);
const s2 = st(2, 1, 2);
const s3 = st(2, 2, 1);
const course = (block: string, section: number, subject: string, teacher: string, students: ITTStudent[]): ICourse => ({
  key: `2|${block}${section}|${subject}`,
  grade: 2,
  block,
  section,
  subject,
  short: subject,
  teacher,
  room: `${block}-${section}`,
  course: subject,
  remark: '',
  students
});
const cs = [course('A', 1, '물리', '김', [s1, s2]), course('A', 2, '화학', '이', [s3]), course('B', 1, '물리', '박', [s1]), course('공통', 1, '국어', '최', [s1, s2])];
const tt = { courses: cs, students: [s1, s2, s3], byId: {}, unmatchedRows: 0, emptyRows: 0 } as ITimetable;

describe('수업 통계', () => {
  it('선택 수업만', () => {
    expect(electives(tt, 2).map((c) => c.subject)).toEqual(['물리', '화학', '물리']);
  });
  it('블록 요약', () => {
    const b = blockSummary(electives(tt, 2));
    expect(b.map((x) => [x.block, x.courses, x.students, x.min, x.max, x.avg])).toEqual([
      ['A', 2, 3, 1, 2, 1.5],
      ['B', 1, 1, 1, 1, 1]
    ]);
  });
  it('과목 요약(학생 많은 순)', () => {
    const s = subjectSummary(electives(tt, 2));
    expect(s[0]).toEqual({ subject: '물리', blocks: ['A', 'B'], sections: 2, students: 3, teachers: ['김', '박'] });
  });
  it('편성표 칸', () => {
    const g = courseGrid(electives(tt, 2));
    expect(g.blocks).toEqual(['A', 'B']);
    expect(g.sections).toEqual([1, 2]);
    expect(g.cell('A', 2).map((c) => c.subject)).toEqual(['화학']);
    expect(g.cell('B', 2)).toEqual([]);
  });
  it('반별 분포와 반×블록', () => {
    expect(classSpread(cs[0])).toEqual([{ grade: 2, cls: 1, n: 2 }]);
    const m = classBlockMatrix(tt, 2);
    expect(m.classes).toEqual([1, 2]);
    expect(m.cell(1, 'A')).toEqual({ courses: 1, students: 2 });
    expect(m.cell(2, 'B')).toEqual({ courses: 0, students: 0 });
  });
});
