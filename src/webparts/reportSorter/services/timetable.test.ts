import { blockFromRoom, buildTimetable, searchStudents, sameTeacher, COMMON_BLOCK } from './timetable';
import { IStudent } from './classify';

const courseRows = [
  ['2026학년도 2학기 교사 이동반 편성 (입력)'],
  [],
  ['학년도', 2026],
  ['학기', 2],
  [],
  ['학년', '블록', '이동반', '과목명', '약칭', '교사', '수강 인원', '비고', '확인', '개설강의실', '개설과목', '표시 과목'],
  [2, 'A', 3, '경제', '경제', '김영연', 2, '', '', '탐A-경제', '경제(3)', '경제'],
  [2, '공통', 1, '미술 감상과 비평', '', '고동현', 1, '', '', '1(2학년 1반)', '미술 감상과 비평(2)', '미술 감상과 비평'],
  [2, '공통', 1, '문학', '', '박국어', 1, '', '', '1(2학년 1반)', '문학(3)', '문학']
] as (string | number)[][];

const enrollRows = [
  ['편성 학생', '', '', '', '', '', '개설 과목'],
  ['학년도', '학기', '계열/학년/학과', '반', '번호', '성명', '편제명', '개설과목(학점)', '개설강의실'],
  [2026, 2, '2학년', '1반', 11, '유태원', '사회', '경제(3)', '탐A-경제'],
  [2026, 2, '2학년', '1반', 11, '유태원', '예술', '미술 감상과 비평(2)', '1(2학년 1반)'],
  [2026, 2, '2학년', '1반', 11, '유태원', '국어', '문학(3)', '1(2학년 1반)'],
  [2026, 2, '2학년', '2반', 3, '김태현', '사회', '경제(3)', '탐A-경제'],
  [2026, 2, '2학년', '2반', 3, '김태현', '과학', '지구과학(3)', '탐B - 지구과학'],
  [2026, 2, '2학년', '9반', 28, '서지언', '학적 반영 / 수강정보 미확인', '', '']
] as (string | number)[][];

const roster: IStudent[] = [
  { grade: 2, cls: 1, num: 11, name: '유태원', email: '26_20111@daejin.sen.hs.kr' },
  { grade: 3, cls: 11, num: 1, name: '새학생' }
];

describe('timetable', () => {
  const tt = buildTimetable(courseRows, enrollRows, roster);

  it('학년도·학기', () => {
    expect(tt.year).toBe(2026);
    expect(tt.semester).toBe(2);
  });

  it('같은 강의실의 공통 과목을 과목으로 구분', () => {
    const s = tt.byId['20111'];
    expect(s.email).toBe('26_20111@daejin.sen.hs.kr');
    expect(s.courses.map((c) => c.subject)).toEqual(['경제', '문학', '미술 감상과 비평']);
    expect(s.courses[0].teacher).toBe('김영연');
  });

  it('수업별 학생', () => {
    const eco = tt.courses.find((c) => c.subject === '경제')!;
    expect(eco.students.map((s) => s.id)).toEqual(['20111', '20203']);
  });

  it('편성표에 없는 수업은 강의실로 블록 추정', () => {
    const c = tt.byId['20203'].courses.find((x) => x.subject === '지구과학')!;
    expect(c.block).toBe('B');
    expect(c.teacher).toBe('');
    expect(tt.unmatchedRows).toBe(1);
    expect(tt.emptyRows).toBe(1);
  });

  it('계정 명단에만 있는 학생도 찾기', () => {
    expect(tt.byId['31101'].name).toBe('새학생');
    expect(tt.byId['20928'].courses.length).toBe(0);
  });

  it('검색', () => {
    expect(searchStudents(tt, '201').map((s) => s.id)).toEqual(['20111']);
    expect(searchStudents(tt, '2-2-3').map((s) => s.name)).toEqual(['김태현']);
    expect(searchStudents(tt, '태').length).toBe(2);
  });

  it('블록 추정·교사 비교', () => {
    expect(blockFromRoom('탐D - 독서토론과글쓰기')).toBe('D');
    expect(blockFromRoom('선A-물리Ⅱ')).toBe('A');
    expect(blockFromRoom('1(2학년 1반)')).toBe(COMMON_BLOCK);
    expect(sameTeacher('김영연', '김영연')).toBe(true);
    expect(sameTeacher('김영연', '김영')).toBe(false);
  });
});

describe('sameTeacher', () => {
  it('표시 이름 형태', () => {
    expect(sameTeacher('김영연', '김영연 선생님')).toBe(true);
    expect(sameTeacher('김영연', '김영연(국어)')).toBe(true);
    expect(sameTeacher('김영연, 이진', '이진')).toBe(true);
  });
});
