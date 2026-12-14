import { parseHomerooms, parseStudents, studentSheetWarnings } from './roster';
import { cellText } from './excelSplit';
import { buildTimetable } from './timetable';
import { clubsInStudentSheet, detectKind, fillBlankClubs, putClubsInRecords, studentRecords, readStudents } from './newYear';
import { DATA_FOLDER, DEFAULT_CONFIG, LEGACY_CONFIG_VALUES, TEACHER_FILE_NAME, enrollSheetOf, enrollSheetWarning, missingConfiguredSheetText, missingSheetText, scheduleFilePath, sheetOf, sheetParse } from './config';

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

  it('수강 줄 이름이 학생 시트와 다르면(번호가 밀림) 그 학번 계정을 붙이지 않고 학번만 알린다', () => {
    const moved = enroll.map((r, i) => (i === 1 || i === 2 ? r.map((v, j) => (j === 5 ? '홍길' : v)) : r));
    const tt = buildTimetable(course, moved, parseStudents(STUDENT));
    expect(tt.byId['20101'].email).toBeUndefined();
    const w = tt.warnings.join(' ');
    expect(w).toContain('20101');
    expect(w).not.toContain('박다');
  });
});

describe('통합 자료: 읽기 점검(리뷰 R1·R5·R7·R9)', () => {
  it('하이퍼링크 칸의 글자가 서식 있는 글자여도 글자로 읽는다', () => {
    expect(cellText({ text: { richText: [{ text: '26_' }, { text: '10101@x' }] }, hyperlink: 'mailto:26_10101@x' } as never)).toBe('26_10101@x');
    expect(cellText({ formula: 'A1', result: { richText: [{ text: '가' }] } } as never)).toBe('가');
  });

  it("'학생' 시트에 계정·동아리 열이 없으면 알린다(읽기는 그대로)", () => {
    const w = studentSheetWarnings([['학번', '학년', '반', '번호', '이름', 'MS 계정'], ['10101', 1, 1, 1, '가', 'a@x']]);
    expect(w.length).toBe(2);
    expect(w[0]).toContain("'계정' 열");
    expect(w[1]).toContain("'동아리' 열");
    expect(studentSheetWarnings(STUDENT)).toEqual([]);
  });

  it('수강으로 시작하는 시트가 여럿이면 늘 파일에서 맨 앞 시트를 읽고 알린다', () => {
    const names = ['학생', '수강(2학기)', '수강(1학기)'];
    expect(enrollSheetOf(DEFAULT_CONFIG, names)).toBe('수강(2학기)');
    expect(enrollSheetWarning(DEFAULT_CONFIG, names)).toContain("'수강(2학기)'");
    expect(enrollSheetWarning(DEFAULT_CONFIG, ['수강', '수강(보관)'])).toBeUndefined();
  });

  it('옛 파일 링크가 남아 있으면 다시 연결하라고 알린다', () => {
    const settings = { files: { roster: 'https://x/옛 명단.xlsx' } } as never;
    expect(missingConfiguredSheetText(DEFAULT_CONFIG, settings, 'student', ['담임 명단', '계정'])).toContain('옛 파일로 보입니다');
    expect(missingConfiguredSheetText(DEFAULT_CONFIG, {} as never, 'student', ['담임 명단'])).not.toContain('옛 파일');
    expect(LEGACY_CONFIG_VALUES.some((v) => v.indexOf('시간표(담임, 반별).xlsx') >= 0)).toBe(true);
  });
});

describe('통합 자료: 선생님 통합 자료 경로(검토 3회차 Z8)', () => {
  it('기본 구성은 지금과 같은 경로, 학생 통합 자료 경로만 바꾸면 같은 폴더에서 찾는다', () => {
    expect(DEFAULT_CONFIG.scheduleFilePath).toBeUndefined();
    expect(scheduleFilePath(DEFAULT_CONFIG)).toBe(`${DATA_FOLDER}/${TEACHER_FILE_NAME}`);
    expect(DEFAULT_CONFIG.rosterFilePath).toBe(`${DATA_FOLDER}/대진고 학생 통합 자료.xlsx`);
    expect(scheduleFilePath({ ...DEFAULT_CONFIG, rosterFilePath: '새 폴더/학생.xlsx' })).toBe(`새 폴더/${TEACHER_FILE_NAME}`);
    expect(scheduleFilePath({ ...DEFAULT_CONFIG, rosterFilePath: '새 폴더/학생.xlsx', scheduleFilePath: '딴 곳/선생님.xlsx' })).toBe('딴 곳/선생님.xlsx');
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
  it('계정 열 없이 학번·학년·반·번호·이름·동아리명이면 동아리 편성, 시트 이름이 학생이면 학생(검토 3회차 Z6)', () => {
    const club = [['학번', '학년', '반', '번호', '이름', '동아리명'], ['10101', '1', '1', '1', '가', '축구부']];
    expect(detectKind(club)).toBe('club');
    expect(detectKind(club, '동아리')).toBe('club');
    expect(detectKind(club, '학생')).toBe('student');
    // 계정 칸이 모두 비어도 계정 머리글이 있으면 학생 명단
    const blank = STUDENT.map((r, i) => r.map((v, j) => (i > 0 && STUDENT[0][j] === '계정' ? '' : String(v))));
    expect(detectKind(blank)).toBe('student');
    expect(detectKind(blank, '학생')).toBe('student');
    // 동아리 열 없는 옛 학생 명단(학번 있음, 계정 없음)은 그대로 학생
    expect(detectKind([['학번', '학년', '반', '번호', '이름'], ['10101', '1', '1', '1', '가']])).toBe('student');
  });
  it('시트 이름이 학생이어도 머리글이 맞지 않으면 이름만 믿지 않는다', () => {
    expect(detectKind([['동아리명', '담당 교사', '수업 위치']], '학생')).toBe('clubList');
  });
});

describe('통합 자료: 학생 시트 동아리 칸 넣기', () => {
  const rows = STUDENT.map((r) => r.map(String));
  it('다시 올린 학생 파일에 동아리 열이 없으면 같은 학번·이름 학생 동아리를 남긴다', () => {
    const up = readStudents([['학번', '이름', '계정'], ['10101', '김가', ''], ['10102', '김가', '']]).list;
    const keep = { '10101': [{ name: '김가', club: '축구부' }], '10102': [{ name: '다른', club: '독서부' }] };
    const recs = studentRecords(up, keep);
    expect(recs.map((r) => r.known.club || '')).toEqual(['축구부', '']);
  });
  it('동아리 열이 있어도 빈 칸이면 지금 동아리를 남기고, 찬 칸은 올린 값을 쓴다', () => {
    const H = ['학번', '학년', '반', '번호', '이름', '동아리'];
    const up = readStudents([H, ['10101', '1', '1', '1', '김가', ''], ['10102', '1', '1', '2', '이나', '미술부'], ['10103', '1', '1', '3', '박다', '']]).list;
    const keep = { '10101': [{ name: '김가', club: '축구부' }], '10102': [{ name: '이나', club: '독서부' }] };
    expect(studentRecords(up, keep).map((r) => r.known.club || '')).toEqual(['축구부', '미술부', '']);
  });
  it('같은 학번이 두 줄이면 이름이 같은 학생의 동아리만 남긴다', () => {
    const cur = [['학번', '학년', '반', '번호', '이름', '동아리'], ['10104', '1', '1', '4', '박다', '축구부'], ['10104', '1', '1', '4', '최라', '독서부']];
    const keep = clubsInStudentSheet(cur);
    expect(keep['10104'].length).toBe(2);
    const up = readStudents([['학번', '이름'], ['10104', '최라']]).list;
    expect(studentRecords(up, keep)[0].known.club).toBe('독서부');
  });
  it('빈 동아리 칸만 앱 설정 폴더 동아리로 채운다(학번·이름이 같은 학생만)', () => {
    const header = ['학번', '이름', '계정', '동아리'];
    const out = fillBlankClubs(
      header,
      [
        ['10101', '김가', '', ''],
        ['10102', '이나', '', '축구부'],
        ['10103', '박다', '', '']
      ],
      [
        { id: '10101', name: '김가', club: '미술부' },
        { id: '10101', name: '김가', club: '독서부' },
        { id: '10102', name: '이나', club: '독서부' },
        { id: '10103', name: '다른', club: '독서부' }
      ]
    );
    expect(out.filled).toBe(1);
    expect(out.rows.map((r) => r[3])).toEqual(['미술부, 독서부', '축구부', '']);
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
