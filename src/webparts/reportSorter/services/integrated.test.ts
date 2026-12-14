import { parseHomerooms, parseStudents } from './roster';
import { buildTimetable } from './timetable';
import { detectKind, putClubsInRecords, studentRecords, readStudents } from './newYear';
import { DEFAULT_CONFIG, missingSheetText, sheetOf, sheetParse } from './config';

/** 학생 통합 자료 '학생' 시트(작성 방법 줄이 위에 있어도 머리글을 찾는다) */
const STUDENT = [
  ['학번', '학년', '반', '번호', '이름', '계정', '동아리', '비고'],
  ['10101', 1, 1, 1, '김가', '26_10101@x', '축구부', ''],
  ['10102', 1, 1, 2, '김가', '', '', '전입 예정'],
  ['10103', '', '', '', '이나', '26_10103@x', '축구부, 독서부', ''],
  ['', '', '', '', '', '', '', ''],
  ['20101', 2, 1, 1, '박다', '26_20101@x', '', '']
] as (string | number)[][];

describe('통합 자료: 학생·반·담임 시트 읽기', () => {
  it('계정·동아리가 빈 학생도 읽고, 학년·반·번호가 비면 학번으로 채운다', () => {
    const s = parseStudents(STUDENT);
    expect(s.map((x) => [x.grade, x.cls, x.num, x.name, x.email || '', x.club || ''])).toEqual([
      [1, 1, 1, '김가', '26_10101@x', '축구부'],
      [1, 1, 2, '김가', '', ''],
      [1, 1, 3, '이나', '26_10103@x', '축구부, 독서부'],
      [2, 1, 1, '박다', '26_20101@x', '']
    ]);
    expect(s[1].email).toBeUndefined();
    expect(s[1].club).toBeUndefined();
  });

  it('반·담임 시트(학년|반|담임|담임 이메일), 담임 이메일이 비어도 읽는다', () => {
    const h = parseHomerooms([
      ['학년', '반', '담임', '담임 이메일'],
      [1, 1, '김담임', 'k@x'],
      [1, 2, '이담임', '']
    ]);
    expect(h.length).toBe(2);
    expect(h[0].teacherName).toBe('김담임');
    expect(h[1].teacherEmail || '').toBe('');
  });

  it('머리글 이름이 다르면 파일·시트 이름을 담은 한국어 오류(앱이 멈추지 않음)', () => {
    expect(() => sheetParse('roster', '학생', () => parseStudents([['아무', '것']]))).toThrow("학생 통합 자료 '학생' 시트: ");
  });

  it('시트 이름에 공백이 있어도 찾고, 없으면 비슷한 이름을 알려 준다', () => {
    expect(sheetOf(DEFAULT_CONFIG, 'homeroom', ['작성 방법', '반 · 담임', '학생'])).toBe('반 · 담임');
    expect(sheetOf(DEFAULT_CONFIG, 'homeroom', ['작성 방법', '학생'])).toBeUndefined();
    expect(sheetOf(DEFAULT_CONFIG, 'student', ['작성 방법', ' 학생 '])).toBe(' 학생 ');
    expect(sheetOf(DEFAULT_CONFIG, 'course', ['담당수업'])).toBe('담당수업');
    expect(missingSheetText('schedule', '담당 수업', ['담당수업 '])).toContain("'담당수업 '");
  });
});

describe('통합 자료: 담당 수업(선생님 통합 자료)과 수강(학생 통합 자료)으로 수업 조회', () => {
  const course = [
    ['학년도', 2026],
    ['학기', 2],
    [],
    ['학년', '블록', '이동반', '과목명', '약칭', '교사', '수강 인원', '비고', '확인', '개설강의실', '개설과목', '표시 과목'],
    [2, 'A', 1, '경제', '경제', '김경제', 1, '', '', '탐A-경제', '경제(3)', '경제'],
    // 개설강의실이 아직 빈 줄(나중에 채움): 건너뛰고 오류는 내지 않는다
    [2, 'B', 1, '지리', '', '이지리', '', '', '', '', '', '']
  ] as (string | number)[][];
  const enroll = [
    ['학년도', '학기', '계열/학년/학과', '반', '번호', '성명', '편제명', '개설과목(학점)', '개설강의실'],
    [2026, 2, '2학년', '1반', 1, '박다', '사회', '경제(3)', '탐A-경제'],
    [2026, 2, '2학년', '1반', 1, '박다', '사회', '지리(3)', ''],
    [2026, 2, '2학년', '1반', 2, '최라', '학적 반영 / 수강정보 미확인', '', '']
  ] as (string | number)[][];

  it('빈 개설강의실 줄이 있어도 읽고, 그 수강 줄은 빈 줄로 센다', () => {
    const tt = buildTimetable(course, enroll, parseStudents(STUDENT));
    expect(tt.year).toBe(2026);
    expect(tt.courses.map((c) => c.subject)).toEqual(['경제']);
    expect(tt.byId['20101'].courses.map((c) => c.teacher)).toEqual(['김경제']);
    expect(tt.byId['20101'].email).toBe('26_20101@x');
    expect(tt.emptyRows).toBe(2);
  });
});

describe('통합 자료: 올린 시트 알아보기', () => {
  it("통합 자료 '학생' 시트(동아리 열 있음)는 동아리 편성이 아니라 학생", () => {
    expect(detectKind(STUDENT.map((r) => r.map(String)), '학생')).toBe('student');
    expect(detectKind(STUDENT.map((r) => r.map(String)))).toBe('student');
  });
  it('반·담임·담당 수업·수강 시트 이름과 머리글로 알아본다', () => {
    expect(detectKind([['학년', '반', '담임', '담임 이메일']], '반·담임')).toBe('homeroom');
    expect(detectKind([['학년', '블록', '이동반', '과목명', '약칭', '교사', '수강 인원', '비고', '확인', '개설강의실', '개설과목', '표시 과목']], '담당 수업')).toBe('course');
    expect(detectKind([['학년도', '학기', '계열/학년/학과', '반', '번호', '성명', '편제명', '개설과목(학점)', '개설강의실']], '수강')).toBe('enroll');
  });
  it('시트 이름이 학생이어도 머리글이 맞지 않으면 이름만 믿지 않는다', () => {
    expect(detectKind([['동아리명', '담당 교사', '수업 위치']], '학생')).toBe('clubList');
  });
});

describe('통합 자료: 학생 시트 동아리 칸 넣기', () => {
  const rows = STUDENT.map((r) => r.map(String));
  it('다시 올린 학생 파일에 동아리 열이 없으면 같은 학번·이름 학생 동아리를 남긴다', () => {
    const up = readStudents([['학번', '이름', '계정'], ['10101', '김가', ''], ['10102', '김가', '']]).list;
    const keep = { '10101': { name: '김가', club: '축구부' }, '10102': { name: '다른', club: '독서부' } };
    const recs = studentRecords(up, keep);
    expect(recs.map((r) => r.known.club || '')).toEqual(['축구부', '']);
  });
  it('함께 올린 동아리 편성은 학번·이름이 같은 학생에게, 없는 학번은 missing', () => {
    const recs = studentRecords(readStudents(rows).list);
    const r = putClubsInRecords(recs, [
      ['10101', '김가', '미술부'],
      ['10101', '김가', '독서부'],
      ['10102', '다른이름', '축구부'],
      ['30101', '없음', '축구부']
    ]);
    expect(r.put).toBe(2);
    expect(r.missing).toEqual(['10102', '30101']);
    expect(recs.map((x) => x.known.club)).toEqual(['미술부, 독서부', '', '', '']);
  });
});
