import {
  beforeYearStart,
  birthText,
  checkClubs,
  checkCourses,
  checkHomerooms,
  checkSchedule,
  checkStudents,
  checkClubList,
  clubPlanRows,
  readClubList,
  detailRows,
  detectKind,
  diffRoster,
  hasErrors,
  homeroomRecords,
  isPiiHeader,
  nextSchoolYear,
  phoneText,
  readClubs,
  readHomerooms,
  readStudents,
  rowsForSheet,
  sheetRecords,
  studentRecords,
  targetHeader
} from './newYear';
import { backupName, cellValue, columnBlocks, historyOf, sameHeader, withHistory } from './newYearApply';
import { parseHomerooms, parseStudents } from './roster';

const STU = [
  ['2027학년도 학생 명단'],
  ['학번', '성명', '이메일', '생년월일', '학생 전화', '보호자 연락처'],
  ['10101', '김하나', 'a@s.kr', '2010-03-03', '1012345678', '010-1111-2222'],
  ['10102', '이두리', 'b@s.kr', '20100405', '010-2222-3333', ''],
  ['', '', '', '', '', ''],
  ['20315', '박세나', 'c@s.kr', '', '', '']
];

describe('새 학년도: 시트 알아보기', () => {
  it('머리글로 종류를 알아본다', () => {
    expect(detectKind(STU)).toBe('student');
    expect(detectKind([['학년', '반', '담임', '담임 이메일']])).toBe('homeroom');
    expect(detectKind([['학년', '블록', '이동반', '과목명', '교사', '개설강의실', '개설과목']])).toBe('course');
    expect(detectKind([['학년도', '학기', '계열/학년/학과', '반', '번호', '성명', '개설과목(학점)', '개설강의실']])).toBe('enroll');
    expect(detectKind([['학번', '이름', '동아리명', '지도 교사']])).toBe('club');
    expect(detectKind([['교사', '월'], ['', '1']])).toBeUndefined();
  });
});

describe('새 학년도: 학생 명단 읽기', () => {
  it('학번을 학년·반·번호로 나누고 생년월일·전화는 글자로 맞춘다', () => {
    const r = readStudents(STU);
    expect(r.issues).toEqual([]);
    expect(r.list.map((s) => [s.id, s.grade, s.cls, s.num, s.name])).toEqual([
      ['10101', 1, 1, 1, '김하나'],
      ['10102', 1, 1, 2, '이두리'],
      ['20315', 2, 3, 15, '박세나']
    ]);
    expect(r.list[0].birth).toBe('2010.03.03.');
    expect(r.list[1].birth).toBe('2010.04.05.');
    expect(r.list[0].phone).toBe('010-1234-5678');
    expect(r.list[0].parentPhone).toBe('010-1111-2222');
    expect(r.list[0].row).toBe(3);
  });
  it('학년·반·번호 열만 있어도 읽고, 빈 칸 줄은 문제로 알린다', () => {
    const r = readStudents([
      ['학년', '반', '번호', '이름', '계정'],
      ['1', '2', '3', '홍길동', 'x@s.kr'],
      ['1', '2', '', '빈번호', ''],
      ['4', '1', '1', '범위밖', '']
    ]);
    expect(r.list.length).toBe(1);
    expect(r.list[0].id).toBe('10203');
    expect(r.issues.map((i) => i.rows)).toEqual([[3], [4]]);
    expect(hasErrors(r.issues)).toBe(true);
  });
  it('학번과 학년·반·번호가 다르면 문제', () => {
    const r = readStudents([
      ['학번', '학년', '반', '번호', '이름'],
      ['10101', '1', '1', '2', '김']
    ]);
    expect(hasErrors(r.issues)).toBe(true);
  });
  it('생년월일·전화 모양 맞추기', () => {
    expect(birthText('2009.3.3')).toBe('2009.03.03.');
    expect(birthText('090303')).toBe('2009.03.03.');
    expect(birthText('')).toBe('');
    expect(phoneText('1012345678')).toBe('010-1234-5678');
    expect(phoneText('02-123-4567')).toBe('02-123-4567');
  });
});

describe('새 학년도: 검사', () => {
  it('같은 학번·같은 메일·메일 모양을 잡는다', () => {
    const r = readStudents([
      ['학번', '이름', '계정'],
      ['10101', '가', 'a@s.kr'],
      ['10101', '나', 'A@s.kr'],
      ['10102', '다', 'not-mail'],
      ['10103', '라', '']
    ]);
    const issues = checkStudents(r.list);
    const texts = issues.map((i) => i.text).join('\n');
    expect(texts).toMatch(/같은 학번/);
    expect(texts).toMatch(/같은 MS 계정/);
    expect(texts).toMatch(/메일 모양/);
    expect(texts).toMatch(/MS 계정이 없는 학생이 1명/);
    expect(issues.filter((i) => i.level === 'error').length).toBe(3);
  });
  it('이름·생년월일이 같은 다른 학번은 경고', () => {
    const r = readStudents([
      ['학번', '이름', '생년월일'],
      ['10101', '김 하나', '2010-01-01'],
      ['10205', '김하나', '2010.01.01']
    ]);
    const issues = checkStudents(r.list);
    expect(issues.some((i) => i.level === 'warn' && /이름과 생년월일/.test(i.text))).toBe(true);
  });
  it('담임: 한 반 두 줄은 문제, 두 반 담임·이메일 없음·담임 없는 반은 경고', () => {
    const hr = readHomerooms([
      ['학년', '반', '담임', '담임 이메일'],
      ['1', '1', '김선생', 'k@s.kr'],
      ['1', '1', '이선생', 'l@s.kr'],
      ['1', '2', '김선생', 'k@s.kr'],
      ['2', '1', '박선생', '']
    ]);
    const st = readStudents([
      ['학번', '이름'],
      ['10101', '가'],
      ['30101', '나']
    ]).list;
    const issues = checkHomerooms(hr.list, st);
    expect(issues.filter((i) => i.level === 'error').length).toBe(1);
    const w = issues.filter((i) => i.level === 'warn').map((i) => i.text).join('\n');
    expect(w).toMatch(/두 반 이상/);
    expect(w).toMatch(/담임 이메일이 빈 반이 1개/);
    expect(w).toMatch(/담임 명단에 없는 반: 3-1/);
    expect(w).toMatch(/학생이 없는 반: 1-2, 2-1/);
  });
  it('동아리: 이름이 다른 학번은 문제, 명단에 없는 학번은 경고', () => {
    const cl = readClubs([
      ['학번', '이름', '동아리명', '지도 교사'],
      ['10101', '가', '과학탐구', '김영수'],
      ['10102', '틀림', '미술', ''],
      ['39999', '없음', '밴드', '이민지']
    ]);
    const st = readStudents([
      ['학번', '이름'],
      ['10101', '가'],
      ['10102', '나']
    ]).list;
    const issues = checkClubs(cl.list, st);
    expect(issues.some((i) => i.level === 'error' && /이름이 학생 명단과 다른/.test(i.text))).toBe(true);
    expect(issues.some((i) => i.level === 'warn' && /없는 학번/.test(i.text))).toBe(true);
    expect(issues.some((i) => /지도 교사가 빈/.test(i.text))).toBe(true);
  });
  it('수업 자료는 두 시트를 함께 올려야 한다', () => {
    expect(hasErrors(checkCourses([['학년', '블록', '이동반', '교사', '개설강의실']], undefined, []).issues)).toBe(true);
    expect(checkCourses(undefined, undefined, []).issues).toEqual([]);
  });
  it('담당 수업이나 수강 하나만 올리면 지금 다른 시트와 함께 센다', () => {
    const CH = ['학년', '블록', '이동반', '과목명', '약칭', '교사', '수강 인원', '비고', '확인', '개설강의실', '개설과목', '표시 과목'];
    const EH = ['학년도', '학기', '계열/학년/학과', '반', '번호', '성명', '편제명', '개설과목(학점)', '개설강의실'];
    const co = [['학년도', '2027'], ['학기', '1'], [''], CH, ['2', 'A', '1', '국어', '국', '김가', '', '', '', 'A1', '국어', '국어']];
    const en = [EH, ['2027', '1', '2학년', '1', '1', '가', '', '국어(3)', 'A1']];
    const onlyCourse = checkCourses(co, undefined, [], { enroll: en });
    expect(hasErrors(onlyCourse.issues)).toBe(false);
    expect(onlyCourse.courses).toBe(1);
    const onlyEnroll = checkCourses(undefined, en, [], { course: co });
    expect(hasErrors(onlyEnroll.issues)).toBe(false);
    expect(onlyEnroll.courses).toBe(1);
    // 지금 시트를 읽지 못했으면 그 까닭과 함께 막는다
    const bad = checkCourses(co, undefined, [], { error: '파일 없음' });
    expect(hasErrors(bad.issues)).toBe(true);
    expect(bad.issues[0].text).toContain('파일 없음');
  });
  it('개설강의실이 빈 수강 줄이 많거나 한 학년 수업·수강이 통째로 없으면 알린다(검토 2회차 Y12)', () => {
    const CH = ['학년', '블록', '이동반', '과목명', '약칭', '교사', '수강 인원', '비고', '확인', '개설강의실', '개설과목', '표시 과목'];
    const EH = ['학년도', '학기', '계열/학년/학과', '반', '번호', '성명', '편제명', '개설과목(학점)', '개설강의실'];
    const co = [CH, ['2', 'A', '1', '국어', '국', '김가', '', '', '', 'A1', '국어', '국어']];
    const en = [EH].concat(Array.from({ length: 8 }, (_, i) => ['2027', '1', '2학년', '1', String(i + 1), `학생${i}`, '', '국어(3)', i < 5 ? '' : 'A1']));
    const r = checkCourses(co, en, [{ grade: 1, cls: 1, num: 1, name: '일' } as never]);
    const t = r.issues.map((i) => i.text).join(' ');
    expect(t).toContain('개설강의실이 빈 줄이 5개');
    expect(t).toContain('1학년 수업이 하나도 없습니다');
    expect(t).toContain('수업이 들어간 1학년 학생이 한 명도 없습니다');
    expect(t).not.toContain('2학년 수업이 하나도');
    expect(hasErrors(r.issues)).toBe(false);
    // 빈 줄이 조금뿐이면(전입·학적 반영 등) 알리지 않는다
    const few = [EH].concat(Array.from({ length: 20 }, (_, i) => ['2027', '1', '2학년', '1', String(i + 1), `학생${i}`, '', '국어(3)', i < 2 ? '' : 'A1']));
    expect(checkCourses(co, few, []).issues.some((i) => /개설강의실이 빈/.test(i.text))).toBe(false);
  });
  it('시간표 격자를 한 가지만 올리면 그 종류만 바꾸고 다른 것은 그대로 둔다고 알린다', () => {
    const r = checkSchedule([{ name: '학급 시간표', rows: [['학급', '월'], ['', '1교시'], ['1-1', '국어']] }]);
    expect(hasErrors(r.issues)).toBe(false);
    expect(r.kinds).toEqual(['class']);
    expect(r.teachers).toBeUndefined();
    expect(r.classes).toBe(1);
    expect(r.issues.map((i) => i.text).join(' ')).toContain('지금 교사 시간표는 그대로');
  });
  it('시간표 표가 없으면 문제', () => {
    expect(hasErrors(checkSchedule([{ name: 'x', rows: [['아무것도']] }]).issues)).toBe(true);
    expect(checkSchedule(undefined).issues).toEqual([]);
  });
});

describe('새 학년도: 명단 엑셀에 쓸 줄', () => {
  it('명단 시트 머리글 순서대로 채우고, 같은 이름 열은 올린 값으로, 없는 열은 비운다', () => {
    const st = readStudents([
      ['학번', '성명', '이메일', '비밀번호', '생년월일'],
      ['20102', '나', 'n@s.kr', 'pw2', '2009-01-01'],
      ['10101', '가', 'g@s.kr', 'pw1', '2010-01-01']
    ]).list;
    const r = rowsForSheet(['학년', '반', '번호', '이름', '계정', '비밀번호', '메모', '생년월일'], studentRecords(st));
    expect(r.rows).toEqual([
      ['1', '1', '1', '가', 'g@s.kr', 'pw1', '', ''],
      ['2', '1', '2', '나', 'n@s.kr', 'pw2', '', '']
    ]);
    expect(r.blank).toEqual(['메모']);
    expect(r.pii).toEqual(['생년월일']);
    // 앱이 다시 읽으면 같은 학생 수
    expect(parseStudents([['학년', '반', '번호', '이름', '계정', '비밀번호', '메모', '생년월일'], ...r.rows]).length).toBe(2);
  });
  it('담임 명단: 담임 이메일 열·이메일 열 모두 채운다', () => {
    const hr = readHomerooms([
      ['학년', '반', '담임', '이메일'],
      ['2', '1', '박', 'p@s.kr'],
      ['1', '3', '김', 'k@s.kr']
    ]).list;
    const r = rowsForSheet(['학년', '반', '담임', '담임 이메일'], homeroomRecords(hr));
    expect(r.rows).toEqual([
      ['1', '3', '김', 'k@s.kr'],
      ['2', '1', '박', 'p@s.kr']
    ]);
    expect(parseHomerooms([['학년', '반', '담임', '담임 이메일'], ...r.rows]).map((h) => h.teacherEmail)).toEqual(['k@s.kr', 'p@s.kr']);
    expect(rowsForSheet(['학년', '반', '담임', '이메일'], homeroomRecords(hr)).rows[0][3]).toBe('k@s.kr');
  });
  it('수업 시트는 같은 이름 열끼리 옮긴다', () => {
    const rows = [
      ['학년', '블록', '이동반', '과목명', '교사', '개설강의실', '개설과목'],
      ['2', 'A', '1', '물리학', '김', '2A1', '물리학Ⅰ(3)'],
      ['', '', '', '', '', '', '']
    ];
    const r = rowsForSheet(['학년', '블록', '이동반', '과목명', '교사', '비고', '개설강의실', '개설과목'], sheetRecords(rows, 'course'));
    expect(r.rows).toEqual([['2', 'A', '1', '물리학', '김', '', '2A1', '물리학Ⅰ(3)']]);
    expect(r.blank).toEqual(['비고']);
  });
  it('개인정보 열 알아보기', () => {
    expect(isPiiHeader('생년월일')).toBe(true);
    expect(isPiiHeader('보호자 연락처')).toBe(true);
    expect(isPiiHeader('계정')).toBe(false);
  });
  it('명단 엑셀 머리글 줄 찾기(앱이 읽는 방법과 같게)', () => {
    expect(targetHeader([['제목'], ['학년', '반', '번호', '이름', '계정']], 'student')).toBe(1);
    expect(targetHeader([['학년', '반', '담임', '담임 이메일']], 'homeroom')).toBe(0);
    expect(targetHeader([['아무것도']], 'homeroom')).toBe(-1);
  });
});

describe('새 학년도: 미리 보기', () => {
  it('계정 메일로 이어지는·새·빠지는 학생을 센다', () => {
    const cur = [
      { grade: 1, cls: 1, num: 1, name: '가', email: 'a@s.kr' },
      { grade: 3, cls: 1, num: 1, name: '졸업', email: 'z@s.kr' }
    ];
    const next = [
      { grade: 2, cls: 3, num: 5, name: '가', email: 'A@s.kr' },
      { grade: 1, cls: 1, num: 1, name: '신입', email: 'n@s.kr' },
      { grade: 1, cls: 1, num: 2, name: '메일없음' }
    ];
    const d = diffRoster([{ grade: 1, cls: 1, teacherName: '김' }], cur, [{ grade: 1, cls: 1, teacherName: '이' }], next);
    expect([d.kept, d.added, d.removed, d.unknown]).toEqual([1, 1, 1, 1]);
    expect(d.homerooms).toEqual([{ grade: 1, cls: 1, before: '김', after: '이' }]);
    expect(d.counts.find((c) => c.grade === 3)).toEqual({ grade: 3, classesBefore: 0, classesAfter: 0, studentsBefore: 1, studentsAfter: 0 });
  });
});

describe('새 학년도: 우리 반 파일', () => {
  it('반별 학생 상세 줄(번호순)', () => {
    const st = readStudents(STU).list;
    expect(detailRows(st, 1, 1)).toEqual([
      ['1', '1', '1', '김하나', '10101', 'a@s.kr', '2010.03.03.', '010-1234-5678', '010-1111-2222', ''],
      ['1', '1', '2', '이두리', '10102', 'b@s.kr', '2010.04.05.', '010-2222-3333', '', '']
    ]);
  });
  it('옛 한 파일 모양: 지도 교사 칸으로 동아리 목록을 만들고, 편성은 학생·동아리 한 줄씩', () => {
    const cl = readClubs([
      ['학번', '이름', '동아리명', '지도 교사', '지도 교사 이메일'],
      ['10102', '나', '밴드', '김영수', 'k@s.kr'],
      ['10102', '나', '밴드', '이민지', 'l@s.kr'],
      ['10101', '가', '과학', '박,최', 'p@s.kr, c@s.kr']
    ]).list;
    const r = clubPlanRows(cl, undefined);
    expect(r.dir).toEqual([
      ['밴드', '김영수, 이민지', 'k@s.kr, l@s.kr', ''],
      ['과학', '박, 최', 'p@s.kr, c@s.kr', '']
    ]);
    expect(r.members).toEqual([
      ['10101', '가', '과학'],
      ['10102', '나', '밴드']
    ]);
  });
  it('두 파일 모양: 목록의 동아리 이름에 맞추고, 비어 있는 담당 교사 이메일은 이름이 한 분과만 맞을 때 채움', () => {
    const dir = readClubList([
      ['동아리명', '담당 교사', '담당 교사 이메일', '수업 위치'],
      ['로봇 공학', '김로봇', '', '과학실'],
      ['방송', '박방송', 'b@s.kr', '방송실']
    ]);
    expect(dir.issues).toEqual([]);
    const cl = readClubs([
      ['학번', '이름', '동아리명'],
      ['10101', '가', '로봇공학'],
      ['10102', '나', '방송']
    ]).list;
    const r = clubPlanRows(cl, dir.list, [
      { name: '김로봇', email: 'kim@s.kr' },
      { name: '김로봇', email: '26_10101@s.kr' }
    ]);
    expect(r.dir).toEqual([
      ['로봇 공학', '김로봇', 'kim@s.kr', '과학실'],
      ['방송', '박방송', 'b@s.kr', '방송실']
    ]);
    expect(r.members).toEqual([
      ['10101', '가', '로봇 공학'],
      ['10102', '나', '방송']
    ]);
    expect(r.filled).toBe(1);
    expect(checkClubs(cl, undefined, dir.list)).toEqual([]);
    expect(checkClubs([{ ...cl[0], club: '없는동아리' }], undefined, dir.list).map((i) => i.text).join(' ')).toContain('동아리 목록에 없는');
  });
  it('동아리 목록 검사: 같은 동아리 두 줄은 오류, 담당 교사 빈 동아리·모르는 이메일은 경고', () => {
    const dir = readClubList([
      ['동아리명', '담당 교사', '담당 교사 이메일', '수업 위치'],
      ['방송', '박방송', 'x@s.kr', ''],
      ['방송', '김', '', ''],
      ['로봇', '', '', '']
    ]).list;
    const is = checkClubList(dir, { 'b@s.kr': true });
    expect(is.some((i) => i.level === 'error')).toBe(true);
    expect(is.filter((i) => i.level === 'warn').length).toBeGreaterThanOrEqual(2);
  });
});

describe('새 학년도: 쓰기 도우미', () => {
  it('엑셀이 날짜·수식으로 바꿀 글자는 글자로', () => {
    expect(cellValue('12')).toBe(12);
    expect(cellValue('012')).toBe("'012");
    expect(cellValue('2-1')).toBe("'2-1");
    expect(cellValue('=SUM(A1)')).toBe("'=SUM(A1)");
    expect(cellValue('물리학Ⅰ(3)')).toBe('물리학Ⅰ(3)');
    expect(cellValue('')).toBe('');
    expect(cellValue('a@s.kr')).toBe('a@s.kr');
  });
  it('머리글 비교는 공백·뒤쪽 빈 칸을 무시', () => {
    expect(sameHeader(['학년', '반', '담임 이메일', ''], ['학년', '반', '담임이메일'])).toBe(true);
    expect(sameHeader(['학년', '반'], ['반', '학년'])).toBe(false);
  });
  it('수식 열을 건너뛴 이어진 열 묶음', () => {
    expect(columnBlocks(5, [false, false, true, false, false])).toEqual([
      { a: 0, b: 1 },
      { a: 3, b: 4 }
    ]);
    expect(columnBlocks(2, [true, true])).toEqual([]);
  });
  it('보관본 이름', () => {
    expect(backupName('명단.xlsx', '2026학년도 보관 2027-03-01 0930')).toBe('명단(2026학년도 보관 2027-03-01 0930).xlsx');
  });
  it('기록은 최근 10개만', () => {
    const h = Array.from({ length: 12 }, (_, i) => ({ at: String(i), by: 'x', year: 2027, parts: [], backups: [] }));
    expect(historyOf(withHistory({}, h)).length).toBe(10);
    expect(historyOf({})).toEqual([]);
  });
});

describe('새 학년도: 학년도', () => {
  it('3월부터 새 학년도', () => {
    expect(nextSchoolYear(new Date(2026, 11, 10))).toBe(2027);
    expect(nextSchoolYear(new Date(2027, 1, 20))).toBe(2027);
    expect(nextSchoolYear(new Date(2027, 2, 2))).toBe(2027);
    expect(nextSchoolYear(new Date(2027, 9, 2))).toBe(2028);
    expect(beforeYearStart(2027, new Date(2027, 1, 28))).toBe(true);
    expect(beforeYearStart(2027, new Date(2027, 2, 1))).toBe(false);
  });
});

describe('새 학년도: 1회차 검토 보완', () => {
  it('엑셀이 숫자·날짜로 바꿀 글자는 따옴표를 붙인다', () => {
    expect(cellValue('10101')).toBe(10101);
    expect(cellValue('0101')).toBe("'0101");
    expect(cellValue('2-1')).toBe("'2-1");
    expect(cellValue('=SUM(A1)')).toBe("'=SUM(A1)");
    expect(cellValue('TRUE')).toBe("'TRUE");
    expect(cellValue('Mar-5')).toBe("'Mar-5");
    expect(cellValue('010-1234-5678')).toBe("'010-1234-5678");
    expect(cellValue('김하나')).toBe('김하나');
    expect(cellValue('')).toBe('');
  });

  it('개인정보 머리글을 넓게 알아본다', () => {
    for (const h of ['휴대폰', '핸드폰 번호', '비상연락처', '생일', '주소', '보호자 연락처']) expect(isPiiHeader(h)).toBe(true);
    for (const h of ['이름', '학번', '계정', '담임']) expect(isPiiHeader(h)).toBe(false);
  });

  it('담임 명단의 합계 줄은 건너뛰고, 미정인 반은 빼고 알린다', () => {
    const r = readHomerooms([
      ['학년', '반', '담임'],
      ['1', '1', '김가'],
      ['1', '2', '미정'],
      ['합계', '', '']
    ]);
    expect(r.list.map((x) => x.teacherName)).toEqual(['김가']);
    expect(r.issues.length).toBe(1);
    expect(r.issues[0].level).toBe('warn');
    expect(r.issues[0].rows).toEqual([3]);
  });
});
