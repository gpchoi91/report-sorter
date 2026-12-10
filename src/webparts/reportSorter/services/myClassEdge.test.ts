// exceljs 가 쓰는 uuid 는 ESM 이라 jest 에서 못 읽는다 → 가짜로 대체
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));

import { TextDecoder as NodeTextDecoder, TextEncoder as NodeTextEncoder } from 'util';

const g0 = global as unknown as Record<string, unknown>;
if (!g0.TextEncoder) g0.TextEncoder = NodeTextEncoder;
if (!g0.TextDecoder) g0.TextDecoder = NodeTextDecoder;

/**
 * 담임용 '우리 반' 오류 상황 회귀 테스트(myClass·myClassStore·setuk·myClassSend).
 * 각 it 이름 = '상황 → 기대'.
 */
import { Graph, GraphError, IDriveItem } from './graph';
import { IStoreLocation } from './store';
import { IStudent } from './classify';
import { IScheduleRow } from './schedule';
import { buildTimetable } from './timetable';
import {
  IAttendRecipient,
  IClubRow,
  IStudentDetail,
  attendHtml,
  attendRecipients,
  classTeachers,
  clubRows,
  counselRows,
  detailRows,
  idLabel,
  mergeClassStudents,
  normBirth,
  normPhone,
  parseClubs,
  parseCounsels,
  parseStudentDetails,
  periodTeachers,
  splitByClass,
  telHref,
  upcomingBirthdays,
  weekdayIndex,
  weekdaysBetween
} from './myClass';
import {
  grantClassFile,
  importDetails,
  makeDetailWriter,
  mergePrevious,
  readDetail,
  regrantAll,
  restrictFolder,
  saveDetail,
  schoolEmails,
  textWorkbook
} from './myClassStore';
import { resolveTeacher } from './myClassSend';
import {
  ISetukRequest,
  ISetukState,
  SetukStore,
  doneOf,
  isOverdue,
  itemKey,
  myPart,
  newSetukId,
  personProgress,
  requestProgress,
  setukDoneHtml,
  setukRequestHtml,
  waitingPeople
} from './setuk';

// ---------------------------------------------------------------- 공통 재료

const roster: IStudent[] = [
  { grade: 2, cls: 1, num: 1, name: '홍길동', email: '26_20101@s.kr' },
  { grade: 2, cls: 1, num: 2, name: '김민준', email: '26_20102@s.kr' },
  { grade: 2, cls: 2, num: 1, name: '이서연', email: '26_20201@s.kr' }
];

function tt(): ReturnType<typeof buildTimetable> {
  const courses = [
    ['학년', '블록', '이동반', '과목명', '교사', '개설강의실', '개설과목'],
    [2, '공통', 1, '문학', '김하늘', '201', '문학(1)'],
    [2, 'B', 1, '화작', '이바다', 'B1', '화작(1)'],
    [2, 'B', 2, '언매', '박구름', 'B2', '언매(1)'],
    [2, '공통', 2, '문학', '김하늘', '202', '문학(2)']
  ];
  const enroll = [
    ['계열/학년/학과', '반', '번호', '성명', '개설과목(학점)', '개설강의실'],
    [2, 1, 1, '홍길동', '문학(1)', '201'],
    [2, 1, 1, '홍길동', '화작(1)', 'B1'],
    [2, 1, 2, '김민준', '문학(1)', '201'],
    [2, 1, 2, '김민준', '언매(1)', 'B2'],
    [2, 2, 1, '이서연', '문학(2)', '202']
  ];
  return buildTimetable(courses, enroll, roster);
}

/** 같은 이름 선생님(괄호) 시간표: 국어·수학 둘 다 김영수 */
function homTT(): ReturnType<typeof buildTimetable> {
  const courses = [
    ['학년', '블록', '이동반', '과목명', '교사', '개설강의실', '개설과목'],
    [2, '공통', 1, '국어', '김영수(국어)', '201', '국어(1)'],
    [2, '공통', 2, '수학', '김영수(수학)', '202', '수학(1)']
  ];
  const enroll = [
    ['계열/학년/학과', '반', '번호', '성명', '개설과목(학점)', '개설강의실'],
    [2, 1, 1, '홍길동', '국어(1)', '201'],
    [2, 1, 2, '김민준', '수학(1)', '202']
  ];
  return buildTimetable(courses, enroll, roster);
}

/** 월(0): 1 문학 김하늘, 2 B_화작 이바다, 3 B, 4 체육 김황섭 / 화(1): 1 문학 김하늘 */
const rowA: IScheduleRow = {
  name: '2학년 1반',
  slots: [
    { day: 0, period: 1, text: '문학 김하늘' },
    { day: 0, period: 2, text: 'B_화작 이바다' },
    { day: 0, period: 3, text: 'B' },
    { day: 0, period: 4, text: '체육 김황섭' },
    { day: 1, period: 1, text: '문학 김하늘' }
  ]
};
const MON = '2026-12-14';
const TUE = '2026-12-15';
const S1 = { id: '20101', name: '홍길동' };
const S2 = { id: '20102', name: '김민준' };
const S5 = { id: '20105', name: '전입생' };

// ================================================================ 학생 상세 읽기

describe('학생 상세 읽기(parseStudentDetails) 오류 상황', () => {
  it('별칭 머리글(성명·휴대폰·학부모 연락처·메모)도 읽는다 → 같은 칸으로 매핑', () => {
    const r = parseStudentDetails([
      ['학년', '반', '번호', '성명', '생일', '휴대폰', '학부모 연락처', '메모'],
      [2, 1, 1, '홍길동', '2009-03-03', '01011112222', '01033334444', '안경']
    ]);
    expect(r.list[0]).toMatchObject({ name: '홍길동', birth: '2009.03.03.', phone: '010-1111-2222', parentPhone: '010-3333-4444', note: '안경' });
  });
  it('학번만 있고 학년·반·번호 칸이 없다 → 학번에서 풀어낸다', () => {
    const r = parseStudentDetails([
      ['학번', '이름'],
      ['20315', '박학번']
    ]);
    expect(r.list[0]).toMatchObject({ id: '20315', grade: 2, cls: 3, num: 15 });
  });
  it('학년·반·번호만 있고 학번 칸이 없다 → 학번을 만든다', () => {
    const r = parseStudentDetails([
      ['학년', '반', '번호', '이름'],
      [3, 12, 4, '최열두']
    ]);
    expect(r.list[0].id).toBe('31204');
  });
  it('학번 칸에 글자가 섞여도(예: 20101번) 숫자만 써서 읽는다', () => {
    const r = parseStudentDetails([
      ['학번', '이름'],
      ['20101번', '홍길동']
    ]);
    expect(r.list[0].id).toBe('20101');
  });
  it('같은 학번이 일곱 번 겹친다 → 첫 줄만 쓰고 경고에 "외 2건"', () => {
    const dup: (string | number)[][] = [['학번', '이름']];
    for (let i = 0; i < 7; i++) dup.push([`2010${i + 1}`, `a${i}`], [`2010${i + 1}`, `b${i}`]);
    const r = parseStudentDetails(dup);
    expect(r.list).toHaveLength(7);
    expect(r.list.every((s) => s.name.indexOf('a') === 0)).toBe(true);
    expect(r.warnings[0]).toContain('외 2건');
  });
  it('이름이 빈 줄·모두 빈 줄·빈 배열 줄이 섞여 있다 → 건너뛴다', () => {
    const r = parseStudentDetails([['학번', '이름'], ['20101', ''], [], ['', ''], ['20102', '김민준']]);
    expect(r.list.map((s) => s.id)).toEqual(['20102']);
  });
  it('학년이 4이거나 번호가 0이다 → 그 줄은 버린다', () => {
    const r = parseStudentDetails([
      ['학년', '반', '번호', '이름'],
      [4, 1, 1, '사학년'],
      [2, 1, 0, '영번'],
      [2, 0, 1, '영반'],
      [2, 1, 1, '정상']
    ]);
    expect(r.list.map((s) => s.name)).toEqual(['정상']);
  });
  it('학번 줄이 뒤죽박죽이다 → 학년·반·번호순으로 정렬한다', () => {
    const r = parseStudentDetails([
      ['학번', '이름'],
      ['30101', 'c'],
      ['20102', 'b'],
      ['10205', 'a'],
      ['20101', 'b0']
    ]);
    expect(r.list.map((s) => s.id)).toEqual(['10205', '20101', '20102', '30101']);
  });
  it('계정 칸에 @ 없는 글자 → 이메일로 보지 않는다', () => {
    const r = parseStudentDetails([
      ['학번', '이름', '계정'],
      ['20101', '홍길동', '없음'],
      ['20102', '김민준', 'k@s.kr']
    ]);
    expect(r.list[0].email).toBeUndefined();
    expect(r.list[1].email).toBe('k@s.kr');
  });
  it('전화가 숫자 1012345678(앞 0 빠짐)이다 → 010-1234-5678', () => {
    const r = parseStudentDetails([
      ['학번', '이름', '학생 전화', '보호자 전화'],
      ['20101', '홍길동', 1012345678, 1098765432]
    ]);
    expect(r.list[0].phone).toBe('010-1234-5678');
    expect(r.list[0].parentPhone).toBe('010-9876-5432');
  });
  it('생년월일 여러 모양(2009-3-3·20090303·엑셀 숫자·Date)이 한 시트에 섞였다 → 모두 2009.03.03.', () => {
    const r = parseStudentDetails([
      ['학번', '이름', '생년월일'],
      ['20101', 'a', '2009-3-3'],
      ['20102', 'b', '20090303'],
      ['20103', 'c', 39875],
      ['20104', 'd', new Date(Date.UTC(2009, 2, 3))]
    ]);
    expect(r.list.map((s) => s.birth)).toEqual(['2009.03.03.', '2009.03.03.', '2009.03.03.', '2009.03.03.']);
  });
  it('머리글이 26번째 줄에 있다(20줄 안에 없음) → 찾지 못해 오류', () => {
    const rows: string[][] = [];
    for (let i = 0; i < 25; i++) rows.push(['잡담']);
    rows.push(['학번', '이름']);
    expect(() => parseStudentDetails(rows)).toThrow('머리글');
  });
  it('위쪽에 제목 줄이 있고 머리글이 3번째 줄이다 → 정상', () => {
    const r = parseStudentDetails([['2026 명단'], [], ['학번', '이름'], ['20101', '홍길동']]);
    expect(r.list).toHaveLength(1);
  });
});

describe('normBirth·normPhone·telHref 오류 상황', () => {
  it('잘못된 Date(NaN)·빈 값·undefined → 빈 글자', () => {
    expect(normBirth(new Date('x'))).toBe('');
    expect(normBirth('')).toBe('');
    expect(normBirth(undefined)).toBe('');
  });
  it('한글 날짜 "2009년 3월 3일"과 시각이 붙은 "2009-03-03 00:00:00" → 같은 모양', () => {
    expect(normBirth('2009년 3월 3일')).toBe('2009.03.03.');
    expect(normBirth('2009-03-03 00:00:00')).toBe('2009.03.03.');
  });
  it('범위 밖 연도·월·일(1800-01-01, 2009-02-45, 20091301) → 모르는 모양은 그대로', () => {
    expect(normBirth('1800-01-01')).toBe('1800-01-01');
    expect(normBirth('2009-02-45')).toBe('2009-02-45');
    expect(normBirth('20091301')).toBe('20091301');
  });
  it('작은 숫자(100)는 엑셀 날짜가 아니다 → 그대로 글자', () => {
    expect(normBirth(100)).toBe('100');
  });
  it('다섯 자리 글자 "39875"는 엑셀 일련번호로 본다 → 2009.03.03.', () => {
    expect(normBirth('39875')).toBe('2009.03.03.');
  });
  it('전화 공백·괄호·점이 섞였다("010 1234.5678", "(010)1234-5678") → 010-1234-5678', () => {
    expect(normPhone('010 1234.5678')).toBe('010-1234-5678');
    expect(normPhone('(010)1234-5678')).toBe('010-1234-5678');
  });
  it('10자리 휴대전화 0101234567 → 010-123-4567', () => {
    expect(normPhone('0101234567')).toBe('010-123-4567');
  });
  it('숫자가 없거나 너무 짧다("abc", "12345") → 원문 그대로', () => {
    expect(normPhone('abc')).toBe('abc');
    expect(normPhone('12345')).toBe('12345');
  });
  it('국가번호 +82 10-1234-5678 → 모르는 모양은 원문 그대로(깨뜨리지 않음)', () => {
    expect(normPhone('+82 10-1234-5678')).toBe('+82 10-1234-5678');
  });
  it('telHref는 숫자와 +만 남긴다 → tel:01012345678, 빈 값은 tel:', () => {
    expect(telHref('010-1234-5678')).toBe('tel:01012345678');
    expect(telHref('+82 10-1234')).toBe('tel:+82101234');
    expect(telHref('')).toBe('tel:');
  });
});

// ================================================================ 합치기·나누기·생일

describe('반 나누기·학생 합치기 오류 상황', () => {
  it('빈 목록 → 빈 배열', () => {
    expect(splitByClass([])).toEqual([]);
  });
  it('10반이 2반 뒤에 온다(숫자 정렬) → 문자열 정렬이 아님', () => {
    const g = splitByClass([
      { grade: 2, cls: 10 },
      { grade: 2, cls: 2 },
      { grade: 1, cls: 11 }
    ]);
    expect(g.map((x) => `${x.grade}-${x.cls}`)).toEqual(['1-11', '2-2', '2-10']);
  });
  it('상세가 빈 배열이다(파일은 있으나 학생 없음) → 모든 학생에 noDetail', () => {
    const m = mergeClassStudents(roster, [], 2, 1);
    expect(m.every((s) => s.noDetail)).toBe(true);
  });
  it('상세 파일 자체가 없다(undefined) → noDetail 표시 없이 명단만', () => {
    expect(mergeClassStudents(roster, undefined, 2, 1).some((s) => s.noDetail)).toBe(false);
  });
  it('상세 이름에 공백만 다르다("홍 길동") → mismatch 아님', () => {
    const m = mergeClassStudents(roster, [{ id: '20101', grade: 2, cls: 1, num: 1, name: '홍 길동' }], 2, 1);
    expect(m[0].mismatch).toBeUndefined();
  });
  it('다른 반 상세(2-2)가 섞여 있다 → 우리 반(2-1) 목록에 붙이지 않는다', () => {
    const m = mergeClassStudents(roster, [{ id: '20201', grade: 2, cls: 2, num: 1, name: '이서연' }], 2, 1);
    expect(m.map((s) => s.id)).toEqual(['20101', '20102']);
  });
  it('명단에 이메일이 없으면 상세 이메일을 쓴다 → 명단 이메일이 있으면 명단 우선', () => {
    const r2: IStudent[] = [{ grade: 2, cls: 1, num: 1, name: '홍길동' }, { grade: 2, cls: 1, num: 2, name: '김민준', email: 'r@s.kr' }];
    const m = mergeClassStudents(
      r2,
      [
        { id: '20101', grade: 2, cls: 1, num: 1, name: '홍길동', email: 'd@s.kr' },
        { id: '20102', grade: 2, cls: 1, num: 2, name: '김민준', email: 'd2@s.kr' }
      ],
      2,
      1
    );
    expect(m[0].email).toBe('d@s.kr');
    expect(m[1].email).toBe('r@s.kr');
  });
  it('상세에만 있는 학생은 번호순으로 정렬된다 → noRoster 표시', () => {
    const m = mergeClassStudents(roster, [{ id: '20103', grade: 2, cls: 1, num: 3, name: '전입' }], 2, 1);
    expect(m.map((s) => s.num)).toEqual([1, 2, 3]);
    expect(m[2].noRoster).toBe(true);
  });
});

describe('생일(upcomingBirthdays) 오류 상황', () => {
  it('오늘이 생일이다 → inDays 0', () => {
    const r = upcomingBirthdays([{ name: 'A', birth: '2009.12.10.' }], new Date(2026, 11, 10), 7);
    expect(r[0].inDays).toBe(0);
  });
  it('기준 시각이 밤 23:59여도 날짜로 센다 → 내일 생일은 inDays 1', () => {
    const r = upcomingBirthdays([{ name: 'A', birth: '2009.12.11.' }], new Date(2026, 11, 10, 23, 59), 7);
    expect(r[0].inDays).toBe(1);
  });
  it('days=1이면 오늘 생일만 → 내일은 제외', () => {
    const r = upcomingBirthdays(
      [
        { name: 'A', birth: '2009.12.10.' },
        { name: 'B', birth: '2009.12.11.' }
      ],
      new Date(2026, 11, 10),
      1
    );
    expect(r.map((x) => x.s.name)).toEqual(['A']);
  });
  it('12월 말에 1월 초 생일(해 넘김) → 다음 해 날짜', () => {
    const r = upcomingBirthdays([{ name: 'B', birth: '2009.01.03.' }], new Date(2026, 11, 30), 7);
    expect(r[0].date.getFullYear()).toBe(2027);
    expect(r[0].inDays).toBe(4);
  });
  it('2월 29일생, 평년 2월 28일 아침 → 오늘 생일(inDays 0)', () => {
    const r = upcomingBirthdays([{ name: 'L', birth: '2008.02.29.' }], new Date(2027, 1, 28), 2);
    expect(r[0].inDays).toBe(0);
    expect(r[0].date.getMonth()).toBe(1);
  });
  it('2월 29일생, 윤년(2028) 2월 28일 → 내일(29일)', () => {
    const r = upcomingBirthdays([{ name: 'L', birth: '2008.02.29.' }], new Date(2028, 1, 28), 3);
    expect(r[0].inDays).toBe(1);
    expect(r[0].date.getDate()).toBe(29);
  });
  it('2월 29일생, 평년 연말에서 보면 윤년 29일로 간다 → inDays 61', () => {
    const r = upcomingBirthdays([{ name: 'L', birth: '2008.02.29.' }], new Date(2027, 11, 30), 70);
    expect(r[0].date.getDate()).toBe(29);
    expect(r[0].inDays).toBe(61);
  });
  it('생년월일이 비었거나 모양이 다르다(2009-03-03) → 목록에서 빠진다', () => {
    const r = upcomingBirthdays([{ name: 'A' }, { name: 'B', birth: '2009-03-03' }, { name: 'C', birth: '' }], new Date(2026, 2, 1), 30);
    expect(r).toEqual([]);
  });
  it('같은 날 생일이 둘이다 → 이름순', () => {
    const r = upcomingBirthdays(
      [
        { name: '하나', birth: '2009.12.12.' },
        { name: '가나', birth: '2009.12.12.' }
      ],
      new Date(2026, 11, 10),
      7
    );
    expect(r.map((x) => x.s.name)).toEqual(['가나', '하나']);
  });
});

// ================================================================ 상담·동아리

describe('상담 기록 왕복 오류 상황', () => {
  it('상담 내용에 줄바꿈·쉼표·따옴표가 있다 → 시트로 쓰고 읽어도 그대로', () => {
    const list = [{ date: '2026-05-10', id: '20101', name: '홍길동', kind: '학업', text: '1줄\n2줄, "인용"', by: '담임' }];
    expect(parseCounsels(counselRows(list))).toEqual(list);
  });
  it('머리글이 없다 → 오류가 아니라 빈 목록', () => {
    expect(parseCounsels([['가', '나']])).toEqual([]);
  });
  it('날짜가 Date 객체·"2026-3-4" → YYYY-MM-DD로, 최근 것부터', () => {
    const r = parseCounsels([
      ['날짜', '학번', '이름', '구분', '내용', '적은 사람'],
      [new Date(Date.UTC(2026, 2, 3)), '20101', 'a', '진로', 'x', ''],
      ['2026-3-4', '20101', 'a', '진로', 'y', '']
    ]);
    expect(r.map((c) => c.date)).toEqual(['2026-03-04', '2026-03-03']);
  });
  it('내용도 학번도 빈 줄 → 건너뛴다, 내용만 있어도 남긴다', () => {
    const r = parseCounsels([
      ['날짜', '학번', '이름', '구분', '내용'],
      ['2026-03-03', '', '', '', ''],
      ['2026-03-04', '', '', '', '메모만']
    ]);
    expect(r).toHaveLength(1);
    expect(r[0].text).toBe('메모만');
  });
  it('"적은 사람" 칸이 없는 옛 파일 → by는 빈 글자', () => {
    const r = parseCounsels([
      ['날짜', '학번', '이름', '구분', '내용'],
      ['2026-03-03', '20101', 'a', '진로', 'x']
    ]);
    expect(r[0].by).toBe('');
  });
  it('날짜 모양을 못 알아본다("어제") → 그대로 두고 줄은 잃지 않는다', () => {
    const r = parseCounsels([
      ['날짜', '학번', '이름', '구분', '내용'],
      ['어제', '20101', 'a', '진로', 'x'],
      ['2026-03-03', '20101', 'a', '진로', 'y']
    ]);
    expect(r.find((c) => c.text === 'x')!.date).toBe('어제');
    expect(r).toHaveLength(2);
  });
});

describe('동아리 시트 오류 상황', () => {
  const H = ['학번', '이름', '동아리명', '지도 교사', '지도 교사 이메일'];
  it('지도 교사 둘 + 이메일 둘 → 같은 순서로 짝짓고 소문자로', () => {
    const r = parseClubs([H, ['20101', 'a', '로봇', '이바다, 박구름', 'B@S.kr, c@s.kr']]);
    expect(r.list[0].teachers).toEqual([
      { name: '이바다', email: 'b@s.kr' },
      { name: '박구름', email: 'c@s.kr' }
    ]);
  });
  it('이메일이 일부만(", b@x") → 첫 분은 이메일 없음, 둘째 분만 있음, 경고 없음', () => {
    const r = parseClubs([H, ['20101', 'a', '로봇', '이바다, 박구름', ', b@s.kr']]);
    expect(r.list[0].teachers).toEqual([{ name: '이바다' }, { name: '박구름', email: 'b@s.kr' }]);
    expect(r.warnings).toEqual([]);
  });
  it('이메일 수가 다르다(교사 둘·이메일 하나) → 경고에 동아리 이름', () => {
    const r = parseClubs([H, ['20101', 'a', '로봇', '이바다, 박구름', 'b@s.kr']]);
    expect(r.warnings.join('\n')).toContain('로봇');
    expect(r.warnings.join('\n')).toContain('이메일 수');
  });
  it('이메일을 쉼표 없이 공백으로 이었다("b@s c@s") → 교사 순서대로 짝짓기', () => {
    const r = parseClubs([H, ['20101', 'a', '로봇', '이바다, 박구름', 'b@s.kr c@s.kr']]);
    expect(r.list[0].teachers.map((t) => t.email)).toEqual(['b@s.kr', 'c@s.kr']);
  });
  it('지도 교사 칸이 비었다 → 경고, 교사 목록은 빈 배열', () => {
    const r = parseClubs([H, ['20101', 'a', '미술', '', '']]);
    expect(r.list[0].teachers).toEqual([]);
    expect(r.warnings[0]).toContain('미술');
  });
  it('지도 교사 없는 동아리가 일곱 곳 → 경고는 다섯 곳까지만 쓰고 "외 2개"', () => {
    const rows = [H];
    for (let i = 1; i <= 7; i++) rows.push([`2010${i}`, 'a', `동${i}`, '', '']);
    const r = parseClubs(rows);
    expect(r.warnings[0]).toContain('외 2개');
  });
  it('학번이 틀렸거나 동아리명이 빈 줄 → 건너뛴다', () => {
    const r = parseClubs([H, ['abc', 'a', '로봇', '이바다', ''], ['20101', 'a', '', '이바다', ''], ['20102', 'b', '로봇', '이바다', '']]);
    expect(r.list.map((c) => c.id)).toEqual(['20102']);
  });
  it('머리글이 없다 → 알기 쉬운 오류', () => {
    expect(() => parseClubs([['가', '나']])).toThrow('머리글');
  });
  it('이메일 일부만 있는 동아리도 시트로 쓰고 읽으면 같다(왕복)', () => {
    const list: IClubRow[] = [{ id: '20101', name: 'a', club: '로봇', teachers: [{ name: '이바다' }, { name: '박구름', email: 'b@s.kr' }] }];
    expect(parseClubs(clubRows(list)).list).toEqual(list);
  });
  it('이메일이 하나도 없는 동아리는 이메일 칸이 빈 글자 → 왕복해도 같다', () => {
    const list: IClubRow[] = [{ id: '20101', name: 'a', club: '로봇', teachers: [{ name: '이바다' }] }];
    expect(clubRows(list)[1][4]).toBe('');
    expect(parseClubs(clubRows(list)).list).toEqual(list);
  });
});

// ================================================================ 우리 반 선생님

describe('classTeachers 오류 상황', () => {
  it('같은 이름 선생님(괄호)이 둘이다 → 괄호까지 다르면 따로 한 줄씩', () => {
    const t = classTeachers(homTT(), ['20101', '20102']);
    expect(t.map((x) => x.name).sort()).toEqual(['김영수(국어)', '김영수(수학)']);
    expect(t.find((x) => x.name === '김영수(국어)')!.duties[0].students).toEqual(['20101']);
  });
  it('같은 이름인데 이메일이 다른 동아리 선생님 둘 → 이메일로 구분해 두 줄', () => {
    const clubs: IClubRow[] = [
      { id: '20101', name: 'a', club: '로봇', teachers: [{ name: '김영수', email: 'a@s.kr' }] },
      { id: '20101', name: 'a', club: '미술', teachers: [{ name: '김영수', email: 'b@s.kr' }] }
    ];
    const t = classTeachers(undefined, ['20101'], clubs);
    expect(t).toHaveLength(2);
    expect(t.map((x) => x.email).sort()).toEqual(['a@s.kr', 'b@s.kr']);
  });
  it('수업 선생님(이메일 없음)이 동아리에도(이메일 있음) → 한 줄로 합치고 이메일 채움', () => {
    const clubs: IClubRow[] = [{ id: '20101', name: 'a', club: '로봇', teachers: [{ name: '이바다', email: 'b@s.kr' }] }];
    const t = classTeachers(tt(), ['20101'], clubs);
    const lee = t.filter((x) => x.name === '이바다');
    expect(lee).toHaveLength(1);
    expect(lee[0].email).toBe('b@s.kr');
    expect(lee[0].duties.map((d) => d.kind)).toEqual(['subject', 'club']);
  });
  it('수강 명단에 없는 전입생·1학년 → 반 시간표 칸의 선생님으로 보충("반 시간표")', () => {
    const row: IScheduleRow = { name: '2학년 1반', slots: [{ day: 0, period: 1, text: '체육 김황섭' }] };
    const t = classTeachers(tt(), ['20105'], [], row);
    expect(t).toHaveLength(1);
    expect(t[0].name).toBe('김황섭');
    expect(t[0].duties[0]).toEqual({ kind: 'subject', subject: '체육', label: '반 시간표', students: ['20105'] });
  });
  it('수강 명단이 아예 없다(tt undefined) → 반 시간표 줄만으로 모든 학생 보충', () => {
    const row: IScheduleRow = { name: '1학년 1반', slots: [{ day: 0, period: 1, text: '국어 박국어' }] };
    const t = classTeachers(undefined, ['10101', '10102'], [], row);
    expect(t[0].duties[0].students).toEqual(['10101', '10102']);
  });
  it('같은 과목을 다른 선생님께 듣는 수강생 → 반 시간표 선생님으로 보충하지 않는다', () => {
    const row: IScheduleRow = { name: '2학년 1반', slots: [{ day: 0, period: 1, text: '문학 박다른' }] };
    const t = classTeachers(tt(), ['20101'], [], row);
    expect(t.some((x) => x.name === '박다른')).toBe(false);
    expect(t.map((x) => x.name)).toEqual(['김하늘', '이바다']);
  });
  it('반 시간표에 같은 칸이 여러 날 반복된다 → 한 분 한 과목은 한 번만', () => {
    const row: IScheduleRow = {
      name: '2학년 1반',
      slots: [
        { day: 0, period: 4, text: '체육 김황섭' },
        { day: 2, period: 4, text: '체육 김황섭' }
      ]
    };
    const t = classTeachers(tt(), ['20105'], [], row);
    expect(t[0].duties).toHaveLength(1);
  });
  it('블록 글자만 있는 칸("B")·블록 칸("B_화작 이바다")은 보충 대상이 아니다', () => {
    const row: IScheduleRow = {
      name: '2학년 1반',
      slots: [
        { day: 0, period: 2, text: 'B_화작 이바다' },
        { day: 0, period: 3, text: 'B' }
      ]
    };
    expect(classTeachers(undefined, ['20105'], [], row)).toEqual([]);
  });
  it('우리 반이 아닌 학생의 동아리 줄 → 우리 반 선생님 명단에 넣지 않는다', () => {
    const clubs: IClubRow[] = [{ id: '20201', name: 'z', club: '로봇', teachers: [{ name: '타반선생' }] }];
    const t = classTeachers(tt(), ['20101'], clubs);
    expect(t.some((x) => x.name === '타반선생')).toBe(false);
  });
  it('시간표·동아리·줄 모두 없다 → 빈 목록', () => {
    expect(classTeachers(undefined, ['20101'])).toEqual([]);
  });
});

describe('periodTeachers 오류 상황', () => {
  const st = (): ReturnType<typeof tt>['byId'][string] => tt().byId['20101'];
  it('칸에 "B" 글자만 → 그 학생 B블록 수업의 선생님', () => {
    const p = periodTeachers(rowA, 0, st());
    expect(p.find((x) => x.period === 3)).toMatchObject({ subject: '화작', teachers: ['이바다'], block: 'B' });
  });
  it('칸이 "A/B" → B블록도 듣는 학생은 B 수업으로', () => {
    const row: IScheduleRow = { name: '2학년 1반', slots: [{ day: 0, period: 5, text: 'A/B' }] };
    expect(periodTeachers(row, 0, st())[0]).toMatchObject({ subject: '화작', teachers: ['이바다'] });
  });
  it('칸에 블록 줄이 둘("A_문학", "B_화작") → 학생이 듣는 블록 줄 쪽 선생님', () => {
    const row: IScheduleRow = { name: '2학년 1반', slots: [{ day: 0, period: 2, text: '', lines: ['A_문학 김하늘', 'B_화작 이바다'] }] };
    expect(periodTeachers(row, 0, st())[0]).toMatchObject({ subject: '화작', teachers: ['이바다'] });
    expect(periodTeachers(row, 0, tt().byId['20102'])[0]).toMatchObject({ subject: '언매', teachers: ['박구름'] });
  });
  it('블록은 있는데 학생이 그 블록 수업이 없다 → unknown 표시, 선생님 빈 배열', () => {
    const row: IScheduleRow = { name: '2학년 1반', slots: [{ day: 0, period: 2, text: 'C_심화 최심화' }] };
    const p = periodTeachers(row, 0, st());
    expect(p[0]).toMatchObject({ unknown: true, teachers: [], block: 'C', subject: '심화' });
  });
  it('학생 정보 자체가 없다(undefined) → 블록 칸은 unknown', () => {
    const p = periodTeachers(rowA, 0, undefined);
    expect(p.filter((x) => x.unknown).map((x) => x.period)).toEqual([2, 3]);
  });
  it('공통 칸("체육 김황섭") → 칸의 선생님, 블록 없음', () => {
    const p = periodTeachers(rowA, 0, st());
    expect(p.find((x) => x.period === 4)).toEqual({ period: 4, subject: '체육', teachers: ['김황섭'] });
  });
  it('빈 칸·공백 칸 → 교시 목록에서 빠진다', () => {
    const row: IScheduleRow = {
      name: '2학년 1반',
      slots: [
        { day: 0, period: 1, text: '' },
        { day: 0, period: 2, text: '   ' }
      ]
    };
    expect(periodTeachers(row, 0, st())).toEqual([]);
  });
  it('시간표 줄이 없다(undefined) → 빈 배열', () => {
    expect(periodTeachers(undefined, 0, st())).toEqual([]);
  });
  it('다른 요일 칸은 섞이지 않고, 교시는 순서대로 → 입력이 뒤섞여도 정렬', () => {
    const row: IScheduleRow = {
      name: '2학년 1반',
      slots: [
        { day: 1, period: 1, text: '미술 박미술' },
        { day: 0, period: 3, text: '수학 최수학' },
        { day: 0, period: 1, text: '국어 이국어' }
      ]
    };
    expect(periodTeachers(row, 0, st()).map((x) => x.period)).toEqual([1, 3]);
  });
  it('선생님 이름이 없는 칸("자율") → 선생님 빈 배열로 나온다', () => {
    const row: IScheduleRow = { name: '2학년 1반', slots: [{ day: 0, period: 1, text: '자율' }] };
    expect(periodTeachers(row, 0, st())).toEqual([{ period: 1, subject: '자율', teachers: [] }]);
  });
});

// ================================================================ 출결 알림

describe('attendRecipients 오류 상황', () => {
  const base = { row: rowA, tt: tt() };
  it('결석: 그날 모든 교시 선생님, 같은 분은 한 줄(이바다 2·3교시)', () => {
    const r = attendRecipients({ kind: '결석', students: [S1], dates: [MON], ...base });
    expect(r.list.map((x) => x.name)).toEqual(['김하늘', '김황섭', '이바다']);
    expect(r.list[2].items[0].periods.map((p) => p.period)).toEqual([2, 3]);
  });
  it('결석 여러 날(화·월 순서로 줘도) → 같은 선생님 한 줄 안에 날짜별 항목, 날짜순', () => {
    const r = attendRecipients({ kind: '결석', students: [S1], dates: [TUE, MON], ...base });
    const kim = r.list.find((x) => x.name === '김하늘')!;
    expect(kim.items.map((i) => i.date)).toEqual([MON, TUE]);
  });
  it('결석 날짜에 금·토·일(수업 없는 줄)이 섞였다 → 수업 없는 날은 noClass', () => {
    const r = attendRecipients({ kind: '결석', students: [S1], dates: ['2026-12-11', '2026-12-12', '2026-12-13', MON], ...base });
    expect(r.noClass).toHaveLength(3);
    expect(r.noClass[0]).toContain('홍길동');
    expect(r.list.length).toBeGreaterThan(0);
  });
  it('시간표 줄이 없다(row undefined) → 모든 날이 noClass, 받는 사람 없음', () => {
    const r = attendRecipients({ kind: '결석', students: [S1], dates: [MON, TUE], tt: tt() });
    expect(r.list).toEqual([]);
    expect(r.noClass).toHaveLength(2);
  });
  it('조퇴 from 4교시 → 4교시 이후 선생님만', () => {
    const r = attendRecipients({ kind: '조퇴', students: [S1], dates: [MON], from: 4, ...base });
    expect(r.list.map((x) => x.name)).toEqual(['김황섭']);
  });
  it('조퇴인데 from을 안 줬다 → 1교시부터(모든 교시)', () => {
    const r = attendRecipients({ kind: '조퇴', students: [S1], dates: [MON], ...base });
    expect(r.list).toHaveLength(3);
  });
  it('조퇴 from이 마지막 교시보다 크다(99) → 받는 사람 없음·noClass도 아님', () => {
    const r = attendRecipients({ kind: '조퇴', students: [S1], dates: [MON], from: 99, ...base });
    expect(r.list).toEqual([]);
    expect(r.noClass).toEqual([]);
  });
  it('지각 periods [2] → 2교시 선생님만', () => {
    const r = attendRecipients({ kind: '지각', students: [S1], dates: [MON], periods: [2], ...base });
    expect(r.list.map((x) => x.name)).toEqual(['이바다']);
    expect(r.list[0].items[0].periods.map((p) => p.period)).toEqual([2]);
  });
  it('지각인데 periods를 안 골랐다 → 아무에게도 보내지 않는다', () => {
    const r = attendRecipients({ kind: '지각', students: [S1], dates: [MON], ...base });
    expect(r.list).toEqual([]);
  });
  it('결과 periods [1, 4] → 1·4교시 선생님 둘', () => {
    const r = attendRecipients({ kind: '결과', students: [S1], dates: [MON], periods: [1, 4], ...base });
    expect(r.list.map((x) => x.name)).toEqual(['김하늘', '김황섭']);
  });
  it('수강 명단에 없는 학생의 선택 블록 교시 → unknownSlots로 돌려주고 받는 사람엔 넣지 않음', () => {
    const r = attendRecipients({ kind: '결석', students: [S5], dates: [MON], ...base });
    expect(r.unknownSlots.map((u) => `${u.period}:${u.subject}`)).toEqual(['2:화작', '3:B블록']);
    expect(r.list.map((x) => x.name)).toEqual(['김하늘', '김황섭']);
  });
  it('같은 선생님께 가는 학생 둘(문학) → 한 줄에 항목 둘', () => {
    const r = attendRecipients({ kind: '결석', students: [S1, S2], dates: [MON], ...base });
    const kim = r.list.filter((x) => x.name === '김하늘');
    expect(kim).toHaveLength(1);
    expect(kim[0].items.map((i) => i.id)).toEqual(['20101', '20102']);
  });
  it('전출: 수업 선생님 + 동아리 선생님(과목 뒤에 "(동아리)")', () => {
    const clubs: IClubRow[] = [{ id: '20101', name: 'a', club: '로봇', teachers: [{ name: '박동아' }] }];
    const r = attendRecipients({ kind: '전출', students: [S1], dates: [MON], tt: tt(), clubs });
    expect(r.list.map((x) => x.name)).toEqual(['김하늘', '박동아', '이바다']);
    expect(r.list.find((x) => x.name === '박동아')!.items[0].periods[0].subject).toBe('로봇(동아리)');
  });
  it('전출인데 시간표(tt)도 줄(row)도 없고 동아리만 → 동아리 선생님께만 간다', () => {
    const clubs: IClubRow[] = [{ id: '20101', name: 'a', club: '로봇', teachers: [{ name: '박동아', email: 'P@S.kr' }] }];
    const r = attendRecipients({ kind: '전출', students: [S1], dates: [MON], clubs });
    expect(r.list).toHaveLength(1);
    expect(r.list[0].email).toBe('p@s.kr');
  });
  it('전출 날짜 목록이 비었다 → 날짜 빈 글자로도 오류 없이', () => {
    const r = attendRecipients({ kind: '전출', students: [S1], dates: [], tt: tt() });
    expect(r.list.length).toBeGreaterThan(0);
    expect(r.list[0].items[0].date).toBe('');
  });
  it('전출: 수업 선생님(이메일 없음)이 동아리에도(이메일 있음) → 한 줄로 합치고 이메일 채움', () => {
    const clubs: IClubRow[] = [{ id: '20101', name: 'a', club: '로봇', teachers: [{ name: '이바다', email: 'b@s.kr' }] }];
    const r = attendRecipients({ kind: '전출', students: [S1], dates: [MON], tt: tt(), clubs });
    const lee = r.list.filter((x) => x.name === '이바다');
    expect(lee).toHaveLength(1);
    expect(lee[0].email).toBe('b@s.kr');
    expect(lee[0].items).toHaveLength(1);
    expect(lee[0].items[0].periods.map((p) => p.subject).sort()).toEqual(['로봇(동아리)', '화작']);
  });
  it('전출: 같은 이름·다른 이메일 동아리 선생님 둘 → 두 줄', () => {
    const clubs: IClubRow[] = [
      { id: '20101', name: 'a', club: '로봇', teachers: [{ name: '김영수', email: 'a@s.kr' }] },
      { id: '20101', name: 'a', club: '미술', teachers: [{ name: '김영수', email: 'b@s.kr' }] }
    ];
    const r = attendRecipients({ kind: '전출', students: [S1], dates: [MON], clubs });
    expect(r.list).toHaveLength(2);
  });
  it('같은 이름 선생님(괄호)이 시간표 칸에 괄호까지 있다 → 다른 분으로 센다', () => {
    const row: IScheduleRow = {
      name: '2학년 1반',
      slots: [
        { day: 0, period: 1, text: '국어 김영수(국어)' },
        { day: 0, period: 2, text: '수학 김영수(수학)' }
      ]
    };
    const r = attendRecipients({ kind: '결석', students: [S1], dates: [MON], row, tt: homTT() });
    expect(r.list.map((x) => x.name).sort()).toEqual(['김영수(국어)', '김영수(수학)']);
  });
  it('학생 목록이 비었다 → 빈 결과', () => {
    const r = attendRecipients({ kind: '결석', students: [], dates: [MON], ...base });
    expect(r).toEqual({ list: [], unknownSlots: [], noClass: [] });
  });
  it('받는 사람은 가나다순', () => {
    const r = attendRecipients({ kind: '결석', students: [S1], dates: [MON], ...base });
    const names = r.list.map((x) => x.name);
    expect(names).toEqual(names.slice().sort((a, b) => a.localeCompare(b, 'ko')));
  });
});

describe('날짜 도우미 오류 상황', () => {
  it('weekdayIndex: 월=0 … 금=4, 토=5, 일=-1', () => {
    expect(['2026-12-14', '2026-12-18', '2026-12-19', '2026-12-20'].map(weekdayIndex)).toEqual([0, 4, 5, -1]);
  });
  it('weekdayIndex: 모양이 틀린 글자(빈 글자·슬래시·한 자리 월) → -1', () => {
    expect(weekdayIndex('')).toBe(-1);
    expect(weekdayIndex('2026/12/14')).toBe(-1);
    expect(weekdayIndex('2026-1-4')).toBe(-1);
  });
  it('weekdayIndex: 없는 날짜(2026-02-30)는 다른 날로 넘어가 버리지 않고 -1', () => {
    expect(weekdayIndex('2026-02-30')).toBe(-1);
  });
  it('weekdaysBetween: 끝이 시작보다 앞이면 뒤바꿔 센다', () => {
    expect(weekdaysBetween('2026-12-15', '2026-12-14')).toEqual(['2026-12-14', '2026-12-15']);
  });
  it('weekdaysBetween: 14일 한도 → 3개월 구간도 14일에서 멈춘다', () => {
    const r = weekdaysBetween('2026-12-01', '2027-03-01');
    expect(r).toHaveLength(14);
    expect(r[13]).toBe('2026-12-18');
  });
  it('weekdaysBetween: 잘못된 날짜·빈 시작 → 빈 배열', () => {
    expect(weekdaysBetween('abc', '2026-12-14')).toEqual([]);
    expect(weekdaysBetween('', '2026-12-14')).toEqual([]);
    expect(weekdaysBetween('2026-12-14', 'zzz')).toEqual([]);
  });
  it('weekdaysBetween: 끝 날짜를 안 주면 하루만', () => {
    expect(weekdaysBetween('2026-12-14', '')).toEqual(['2026-12-14']);
  });
  it('weekdaysBetween: 토·일만 있는 구간 → 빈 배열', () => {
    expect(weekdaysBetween('2026-12-12', '2026-12-13')).toEqual([]);
  });
  it('weekdaysBetween: 연말→연초(12/30~1/4) → 12/30·12/31·1/1·1/4', () => {
    expect(weekdaysBetween('2026-12-30', '2027-01-04')).toEqual(['2026-12-30', '2026-12-31', '2027-01-01', '2027-01-04']);
  });
  it('idLabel: 학번 → "2-1 3번", 모르는 글자는 그대로', () => {
    expect(idLabel('20103')).toBe('2-1 3번');
    expect(idLabel('31215')).toBe('3-12 15번');
    expect(idLabel('abc')).toBe('abc');
    expect(idLabel('')).toBe('');
  });
});

describe('attendHtml 오류 상황', () => {
  const rec = (name: string = '홍길동', subject: string = '문학'): IAttendRecipient => ({
    name: '김하늘',
    items: [{ id: '20101', name, date: MON, kind: '결석', periods: [{ period: 1, subject }] }]
  });
  const o = { by: '2학년 1반', appName: '앱' };
  it('학생 이름·과목에 <script>가 들어 있다 → 이스케이프', () => {
    const h = attendHtml(rec('<script>alert(1)</script>', '<img onerror=x>'), o);
    expect(h).not.toContain('<script>');
    expect(h).not.toContain('<img');
    expect(h).toContain('&lt;script&gt;');
  });
  it('선생님 이름·담임 반 이름·앱 이름·사유·추가 글에도 이스케이프', () => {
    const r = rec();
    r.name = '<b>김</b>';
    const h = attendHtml(r, { by: '<i>반</i>', appName: '"앱"<', reason: '<u>병원</u>', extra: '<s>추가</s>\n둘째 줄' });
    expect(h).not.toContain('<b>김</b>');
    expect(h).not.toContain('<i>반</i>');
    expect(h).not.toContain('<u>');
    expect(h).not.toContain('<s>');
    expect(h).toContain('&quot;앱&quot;');
    expect(h).toContain('추가&lt;/s&gt;<br>둘째 줄');
  });
  it('사유가 공백뿐이거나 없다 → "사유"라는 글이 들어가지 않는다', () => {
    expect(attendHtml(rec(), { ...o, reason: '   ' })).not.toContain('사유');
    expect(attendHtml(rec(), o)).not.toContain('사유');
    expect(attendHtml(rec(), { ...o, reason: ' 병원 ' })).toContain('사유: 병원');
  });
  it('학생 객체에 생년월일·전화가 딸려 있어도 알림 글에는 절대 안 들어간다', () => {
    const stu = { id: '20101', name: '홍길동', birth: '2009.03.03.', phone: '010-1234-5678', parentPhone: '010-9999-0000' };
    const r = attendRecipients({ kind: '결석', students: [stu], dates: [MON], row: rowA, tt: tt() });
    const all = r.list.map((x) => attendHtml(x, { ...o, reason: '병원' })).join('');
    expect(all).not.toContain('2009');
    expect(all).not.toContain('010-');
    expect(all).not.toContain('birth');
    expect(JSON.stringify(r)).not.toContain('010-1234');
  });
  it('조퇴 from이 있으면 "N교시부터 조퇴", 결과는 "수업 중 빠짐", 전출은 전출 문구와 과목', () => {
    const r = rec();
    r.items[0].kind = '조퇴';
    expect(attendHtml(r, { ...o, from: 3 })).toContain('3교시부터 <b>조퇴</b>');
    r.items[0].kind = '결과';
    expect(attendHtml(r, o)).toContain('수업 중 빠짐');
    r.items[0].kind = '전출';
    r.items[0].periods = [{ subject: '화작' }];
    const h = attendHtml(r, o);
    expect(h).toContain('<b>전출</b>합니다');
    expect(h).toContain('화작');
  });
  it('이름에 따옴표가 있다 → &quot;로', () => {
    expect(attendHtml(rec('홍"길동'), o)).toContain('홍&quot;길동');
  });
  it('공유 안내(sharedNote)가 있을 때만 본문에 붙는다', () => {
    expect(attendHtml(rec(), { ...o, sharedNote: '⚠ 같은 이름 선생님께 함께' })).toContain('같은 이름 선생님께 함께');
    expect(attendHtml(rec(), o)).not.toContain('같은 이름');
  });
});

// ================================================================ 선생님 계정 찾기

describe('resolveTeacher 오류 상황', () => {
  const teachers = [
    { id: '1', name: '김영수', displayName: '김영수(국어)', email: 'k1@s.kr', upn: 'k1@school.onmicrosoft.com' },
    { id: '2', name: '김영수', displayName: '김영수(수학)', email: 'k2@s.kr' },
    { id: '3', name: '이바다', email: 'b@s.kr' },
    { id: '4', name: '박철수', email: 'p1@s.kr' },
    { id: '5', name: '박철수', email: 'p2@s.kr' }
  ];
  const base = { teachers, hom: ['김영수'], names: ['김영수(국어)', '김영수(수학)', '이바다'], homerooms: [{ teacherName: '김영수(국어)', teacherEmail: 'k1@s.kr' }], links: [] };
  it('이메일이 UPN과 일치(대소문자 무시) → 그 계정', () => {
    const r = resolveTeacher('누구', 'K1@School.OnMicrosoft.com', { ...base, allowShared: false });
    expect(r).toMatchObject({ state: 'ok' });
    expect(r.list[0].id).toBe('1');
  });
  it('이메일을 줬는데 계정에 없다 → missing(이름으로 대충 찾지 않음)', () => {
    expect(resolveTeacher('이바다', 'zzz@s.kr', { ...base, allowShared: true }).state).toBe('missing');
  });
  it('같은 이름 묶음의 기본 이름만("김영수") + 알림(allowShared) → shared, 둘 다', () => {
    const r = resolveTeacher('김영수', undefined, { ...base, allowShared: true });
    expect(r.state).toBe('shared');
    expect(r.list.map((t) => t.id).sort()).toEqual(['1', '2']);
  });
  it('같은 이름 묶음의 기본 이름만 + allowShared=false → unknown, 목록 비어 있음', () => {
    const r = resolveTeacher('김영수', undefined, { ...base, allowShared: false });
    expect(r).toEqual({ state: 'unknown', list: [] });
  });
  it('담임 명단에 없는 괄호 이름("김영수(수학)") → unknown(allowShared여도 공유하지 않음)', () => {
    expect(resolveTeacher('김영수(수학)', undefined, { ...base, allowShared: true }).state).toBe('unknown');
  });
  it('계정 이름이 같은 두 분인데 같은 이름 묶음이 아니다("박철수") → unknown', () => {
    expect(resolveTeacher('박철수', undefined, { ...base, allowShared: true }).state).toBe('unknown');
  });
  it('계정이 하나도 없는 이름 → missing, 목록 비어 있음', () => {
    expect(resolveTeacher('없는분', undefined, { ...base, allowShared: false })).toEqual({ state: 'missing', list: [] });
  });
  it('이름 칸에 "이바다, 박구름"처럼 여럿이면 첫 분 기준으로 찾는다', () => {
    expect(resolveTeacher('이바다, 박구름', undefined, { ...base, allowShared: false }).list.map((t) => t.id)).toEqual(['3']);
  });
  it('담임 명단 이메일은 있는데 계정에는 없다(퇴직) → missing', () => {
    const b2 = { ...base, homerooms: [{ teacherName: '김영수(국어)', teacherEmail: 'gone@s.kr' }] };
    expect(resolveTeacher('김영수(국어)', undefined, { ...b2, allowShared: false }).state).toBe('missing');
  });
});

// ================================================================ mergePrevious·schoolEmails

const D = (id: string, name: string, extra: Partial<IStudentDetail> = {}): IStudentDetail => ({
  id,
  grade: +id[0],
  cls: +id.slice(1, 3),
  num: +id.slice(3),
  name,
  ...extra
});

describe('mergePrevious 오류 상황', () => {
  it('예전 파일이 없다 → 새 명단 그대로, 상담 없음, dropped·renamed 0', () => {
    const list = [D('20101', '홍길동')];
    expect(mergePrevious(list, undefined)).toEqual({ students: list, counsels: [], dropped: 0, renamed: 0 });
  });
  it('학번·이름이 같다 → 예전 전화·보호자 전화·비고를 이어받는다', () => {
    const m = mergePrevious([D('20101', '홍길동')], { students: [D('20101', '홍길동', { phone: '010-1', parentPhone: '010-2', note: '메모' })], counsels: [] });
    expect(m.students[0]).toMatchObject({ phone: '010-1', parentPhone: '010-2', note: '메모' });
  });
  it('새 명단에 값이 있다 → 새 값 우선(예전 값으로 덮지 않음)', () => {
    const m = mergePrevious([D('20101', '홍길동', { phone: '010-NEW' })], { students: [D('20101', '홍길동', { phone: '010-OLD', note: 'old' })], counsels: [] });
    expect(m.students[0].phone).toBe('010-NEW');
    expect(m.students[0].note).toBe('old');
  });
  it('학번은 같고 이름이 다르다(학년도가 바뀜) → 전화·비고를 이어받지 않는다', () => {
    const m = mergePrevious([D('20101', '새학생')], { students: [D('20101', '옛학생', { phone: '010-OLD', note: 'old' })], counsels: [] });
    expect(m.students[0].phone).toBeUndefined();
    expect(m.students[0].note).toBeUndefined();
  });
  it('이름에 공백만 다르다("홍 길동") → 같은 학생으로 이어받는다', () => {
    const m = mergePrevious([D('20101', '홍길동')], { students: [D('20101', '홍 길동', { phone: '010-1' })], counsels: [] });
    expect(m.students[0].phone).toBe('010-1');
  });
  it('이름이 다른 학번의 예전 상담 기록 → 지우지 않고 파일에 남긴다(화면은 학번+이름이 맞을 때만 보여 줌), renamed로 센다', () => {
    const c = { date: '2026-03-03', id: '20101', name: '옛학생', kind: '진로', text: 'x', by: '담임' };
    const m = mergePrevious([D('20101', '새학생')], { students: [D('20101', '옛학생')], counsels: [c] });
    expect(m.counsels).toEqual([c]);
    expect(m.renamed).toBe(1);
  });
  it('상담 기록에 이름이 비었다 → 학번만 보고 남긴다', () => {
    const c = { date: '2026-03-03', id: '20101', name: '', kind: '진로', text: 'x', by: '담임' };
    expect(mergePrevious([D('20101', '새학생')], { students: [], counsels: [c] }).counsels).toEqual([c]);
  });
  it('새 명단에 없는 학번(전출)의 상담 기록 → 남긴다', () => {
    const c = { date: '2026-03-03', id: '20199', name: '전출생', kind: '진로', text: 'x', by: '담임' };
    expect(mergePrevious([D('20101', '홍길동')], { students: [], counsels: [c] }).counsels).toEqual([c]);
  });
  it('예전 파일에 있던 학생이 새 명단에서 빠졌다 → dropped 수로 센다', () => {
    const m = mergePrevious([D('20101', '홍길동')], { students: [D('20101', '홍길동'), D('20102', 'a'), D('20103', 'b')], counsels: [] });
    expect(m.dropped).toBe(2);
  });
});

describe('2회차 추가 상황', () => {
  it('schoolEmails: 도메인 여럿(학교 메일·onmicrosoft 로그인) → 둘 다 허용', () => {
    expect(schoolEmails(['a@s.kr', 'b@s.onmicrosoft.com', 'c@gmail.com'], ['s.kr', 's.onmicrosoft.com'])).toEqual({ ok: ['a@s.kr', 'b@s.onmicrosoft.com'], bad: ['c@gmail.com'] });
  });
  it('attendRecipients 전출 + classList → 반 시간표로 보충된 선생님(수강 명단에 없는 1학년)께도 간다', () => {
    const r = attendRecipients({
      kind: '전출',
      students: [{ id: '10101', name: '가' }],
      dates: ['2026-12-14'],
      classList: [
        { name: '김국어', duties: [{ kind: 'subject', subject: '국어', label: '반 시간표', students: ['10101', '10102'] }] },
        { name: '이수학', duties: [{ kind: 'subject', subject: '수학', label: '반 시간표', students: ['10102'] }] },
        { name: '박동아리', email: 'p@s.kr', duties: [{ kind: 'club', subject: '로봇', label: '동아리', students: ['10101'] }] }
      ]
    });
    expect(r.list.map((x) => x.name)).toEqual(['김국어', '박동아리']);
    expect(r.list[1].items[0].periods[0].subject).toBe('로봇(동아리)');
  });
});

describe('schoolEmails 오류 상황', () => {
  it('도메인이 다르다(gmail) → bad에 원문 그대로, ok에는 없음', () => {
    expect(schoolEmails(['A@Gmail.com', 't@s.kr'], 's.kr')).toEqual({ ok: ['t@s.kr'], bad: ['A@Gmail.com'] });
  });
  it('오타(@ 둘·공백·@ 없음·도메인 비어 있음) → 모두 bad', () => {
    expect(schoolEmails(['a@@s.kr', 'a b@s.kr', 'abc', 'a@'], 's.kr').bad).toHaveLength(4);
  });
  it('대문자 이메일·대문자 도메인 → 소문자로 맞춰 ok', () => {
    expect(schoolEmails(['T@S.KR'], 'S.kr').ok).toEqual(['t@s.kr']);
  });
  it('같은 이메일이 대소문자만 달리 둘 → 한 번만', () => {
    expect(schoolEmails(['t@s.kr', 'T@s.kr'], 's.kr').ok).toEqual(['t@s.kr']);
  });
  it('앞뒤 공백과 빈 칸 → 공백은 떼고 빈 칸은 무시(bad에도 없음)', () => {
    expect(schoolEmails([' t@s.kr ', '', '   '], 's.kr')).toEqual({ ok: ['t@s.kr'], bad: [] });
  });
  it('도메인을 "@s.kr"처럼 @ 붙여 주어도 된다', () => {
    expect(schoolEmails(['t@s.kr'], '@s.kr').ok).toEqual(['t@s.kr']);
  });
  it('도메인을 아예 안 주면(부르는 쪽이 이미 확인) 모양만 맞으면 ok', () => {
    expect(schoolEmails(['t@x.com'])).toEqual({ ok: ['t@x.com'], bad: [] });
  });
  it('도메인을 주었는데 비었다(빈 글자·빈 목록) → 아무도 허용하지 않음(fail-closed)', () => {
    expect(schoolEmails(['t@x.com'], '')).toEqual({ ok: [], bad: ['t@x.com'] });
    expect(schoolEmails(['t@x.com'], [])).toEqual({ ok: [], bad: ['t@x.com'] });
  });
  it('서브도메인("t@mail.s.kr")은 학교 도메인이 아니다 → bad', () => {
    expect(schoolEmails(['t@mail.s.kr'], 's.kr').bad).toEqual(['t@mail.s.kr']);
  });
});

// ================================================================ 가짜 Graph(우리 반 파일·권한)

interface IFileRec {
  item: IDriveItem;
  buf?: ArrayBuffer;
}
interface IFakeOpts {
  /** 폴더가 이미 고유 권한 */
  folderUnique?: boolean;
  /** 폴더에 이미 있는 권한 */
  assignments?: { PrincipalId: number; RoleDefinitionBindings: { RoleTypeKind: number }[] }[];
  /** ensureuser가 실패할 이메일 */
  ensureFail?: string[];
  /** 소유자 그룹 읽기 실패 */
  ownersErr?: Error;
  /** sharepointIds를 못 받는 항목 id */
  noSpIds?: (id: string) => boolean;
  /** breakroleinheritance를 해도 고유 권한이 안 되는 경우 */
  breakNoop?: boolean;
  /** childAt이 던질 오류(상대 경로 일부) */
  childAtErr?: { [relPart: string]: Error };
  /** downloadItem이 던질 오류(항목 id) */
  downloadErr?: { [id: string]: Error };
  /** invite 실패(항목 id) */
  inviteErr?: (id: string) => Error | undefined;
  /** upload/PUT 실패(상대 경로 또는 PUT 경로) */
  uploadErr?: (rel: string) => Error | undefined;
  /** 학생 정보 폴더가 없는 상태로 시작 */
  noFolder?: boolean;
}

const FOLDER_REL = '우리 반/2026학년도/학생 정보';
const loc: IStoreLocation = { driveId: 'd', folderId: 'ROOT' };

function fileId(rel: string): string {
  const m = /학생 상세 (\d+)-(\d+)\.xlsx$/.exec(rel);
  return m ? `file-${m[1]}-${m[2]}` : `f-${rel}`;
}

interface IFake {
  g: Graph;
  ev: string[];
  uploads: string[];
  invites: { id: string; emails: string[]; body: Record<string, unknown> }[];
  deletes: number[];
  grants: string[];
  puts: { path: string; headers?: Record<string, string> }[];
  created: string[];
  files: { [rel: string]: IFileRec };
  seed: (rel: string, buf: ArrayBuffer) => IDriveItem;
  unique: { [key: string]: boolean };
}

function fakeGraph(o: IFakeOpts = {}): IFake {
  const ev: string[] = [];
  const uploads: string[] = [];
  const invites: { id: string; emails: string[]; body: Record<string, unknown> }[] = [];
  const deletes: number[] = [];
  const grants: string[] = [];
  const puts: { path: string; headers?: Record<string, string> }[] = [];
  const created: string[] = [];
  const files: { [rel: string]: IFileRec } = {};
  const byId: { [id: string]: IFileRec } = {};
  const unique: { [key: string]: boolean } = { FOLDER: !!o.folderUnique };
  const ensured: { [email: string]: number } = {};
  const register = (rel: string, item: IDriveItem, buf?: ArrayBuffer): IDriveItem => {
    files[rel] = { item, buf };
    byId[item.id] = files[rel];
    return item;
  };
  if (!o.noFolder) register(FOLDER_REL, { id: 'FOLDER', name: '학생 정보', webUrl: '', folder: { childCount: 0 } });
  const fake = {
    childAt: async (_d: string, _f: string, rel: string): Promise<IDriveItem | undefined> => {
      ev.push(`childAt:${rel}`);
      const errs = o.childAtErr || {};
      for (const k of Object.keys(errs)) if (rel.indexOf(k) >= 0) throw errs[k];
      return files[rel] ? files[rel].item : undefined;
    },
    createFolderIn: async (_d: string, _p: string, name: string): Promise<IDriveItem> => {
      created.push(name);
      const it: IDriveItem = { id: name === '학생 정보' ? 'FOLDER' : `fold-${name}`, name, webUrl: '', folder: { childCount: 0 } };
      if (name === '학생 정보') register(FOLDER_REL, it);
      return it;
    },
    uploadAt: async (_d: string, _f: string, rel: string, data: ArrayBuffer): Promise<IDriveItem> => {
      ev.push(`upload:${rel}`);
      const e = o.uploadErr && o.uploadErr(rel);
      if (e) throw e;
      uploads.push(rel);
      return register(rel, { id: fileId(rel), name: rel.split('/').pop() || '', webUrl: '', eTag: 'e1' }, data);
    },
    downloadItem: async (it: IDriveItem): Promise<ArrayBuffer> => {
      const e = (o.downloadErr || {})[it.id];
      if (e) throw e;
      return byId[it.id].buf as ArrayBuffer;
    },
    listChildren: async (): Promise<IDriveItem[]> =>
      Object.keys(files)
        .filter((k) => k.indexOf(`${FOLDER_REL}/`) === 0)
        .map((k) => files[k].item),
    call: async (method: string, path: string, body?: unknown, headers?: Record<string, string>): Promise<unknown> => {
      ev.push(`call:${method} ${path}`);
      const sp = /\/items\/([^?/]+)\?\$select=sharepointIds/.exec(path);
      if (method === 'GET' && sp) {
        if (o.noSpIds && o.noSpIds(sp[1])) return {};
        return { sharepointIds: { siteUrl: 'https://x.sharepoint.com/sites/s', listId: 'L', listItemId: sp[1] } };
      }
      const inv = /\/items\/([^/]+)\/invite$/.exec(path);
      if (method === 'POST' && inv) {
        const e = o.inviteErr && o.inviteErr(inv[1]);
        if (e) throw e;
        const b = body as { recipients: { email: string }[] };
        invites.push({ id: inv[1], emails: b.recipients.map((r) => r.email), body: body as Record<string, unknown> });
        ev.push(`invite:${inv[1]}`);
        return {};
      }
      if (method === 'PUT' && /\/content$/.test(path)) {
        puts.push({ path, headers });
        const e = o.uploadErr && o.uploadErr(path);
        if (e) throw e;
        // 항목 id로 덮어쓰기(If-Match 저장): 그 파일 내용을 바꾼다
        const pm = /\/items\/([^/]+)\/content$/.exec(path);
        if (pm && byId[pm[1]] && body && typeof body === 'object' && 'byteLength' in (body as object)) {
          byId[pm[1]].buf = body as ArrayBuffer;
          uploads.push(pm[1]);
          return byId[pm[1]].item;
        }
        return { id: 'put', name: 'x.xlsx', webUrl: '' };
      }
      return {};
    },
    sp: async (_site: string, method: string, path: string, body?: unknown, extra?: Record<string, string>): Promise<unknown> => {
      ev.push(`sp:${method} ${path}${extra ? ` ${JSON.stringify(extra)}` : ''}`);
      const im = /items\(([^)]*)\)/.exec(path);
      const key = im ? im[1] : '';
      if (/\$select=HasUniqueRoleAssignments/.test(path)) return { HasUniqueRoleAssignments: !!unique[key] };
      if (/breakroleinheritance/.test(path)) {
        if (!o.breakNoop) unique[key] = true;
        return {};
      }
      if (/resetroleinheritance/.test(path)) {
        unique[key] = false;
        return {};
      }
      if (path.indexOf('web/associatedownergroup') === 0) {
        if (o.ownersErr) throw o.ownersErr;
        return { Id: 3 };
      }
      const rd = /roledefinitions\/getbytype\((\d+)\)/.exec(path);
      if (rd) return { Id: 1000 + Number(rd[1]) };
      if (path === 'web/ensureuser') {
        const email = String((body as { logonName: string }).logonName).split('|').pop() || '';
        if ((o.ensureFail || []).indexOf(email) >= 0) throw new GraphError(404, '사용자를 찾을 수 없음');
        if (!ensured[email]) ensured[email] = 100 + Object.keys(ensured).length;
        return { Id: ensured[email] };
      }
      const add = /addroleassignment\(principalid=(\d+),roledefid=(\d+)\)/.exec(path);
      if (add) {
        grants.push(`${add[1]}:${add[2]}`);
        return {};
      }
      const del = /getbyprincipalid\((\d+)\)/.exec(path);
      if (del && extra && extra['X-HTTP-Method'] === 'DELETE') {
        deletes.push(Number(del[1]));
        return {};
      }
      if (/\/roleassignments\?/.test(path)) return { value: o.assignments || [] };
      return {};
    }
  };
  return {
    g: fake as unknown as Graph,
    ev,
    uploads,
    invites,
    deletes,
    grants,
    puts,
    created,
    files,
    unique,
    seed: (rel: string, buf: ArrayBuffer): IDriveItem => register(rel, { id: fileId(rel), name: rel.split('/').pop() || '', webUrl: '', eTag: 'e0' }, buf)
  };
}

type ClassIn = { grade: number; cls: number; list: IStudentDetail[]; homeroomEmails: string[]; keepGrant?: boolean };
const relOf = (grade: number, cls: number): string => `${FOLDER_REL}/학생 상세 ${grade}-${cls}.xlsx`;
const cls21 = (emails: string[] = ['t21@s.kr']): ClassIn => ({ grade: 2, cls: 1, list: [D('20101', '홍길동'), D('20102', '김민준')], homeroomEmails: emails });
const cls22 = (emails: string[] = ['t22@s.kr']): ClassIn => ({ grade: 2, cls: 2, list: [D('20201', '이서연')], homeroomEmails: emails });
const imp = (f: IFake, classes: ClassIn[], extra: Partial<Parameters<typeof importDetails>[0]> = {}): ReturnType<typeof importDetails> =>
  importDetails({ graph: f.g, loc, year: 2026, classes, adminEmails: ['admin@s.kr'], domain: 's.kr', ...extra });

async function seedDetail(f: IFake, grade: number, cls: number, students: IStudentDetail[], counsels: Parameters<typeof counselRows>[0] = []): Promise<void> {
  const buf = await textWorkbook([
    { name: '학생', rows: detailRows(students) },
    { name: '상담', rows: counselRows(counsels) }
  ]);
  f.seed(relOf(grade, cls), buf);
}

describe('makeDetailWriter(새 학년도 바꾸기 연결)', () => {
  const H = ['학년', '반', '번호', '이름', '학번', '계정', '생년월일', '학생 전화', '보호자 전화', '비고'];
  it('관리자만 보게 저장하고 담임 권한은 주지 않음, 다른 반 줄은 무시', async () => {
    const f = fakeGraph();
    const w = makeDetailWriter(f.g, loc, () => ['admin@s.kr']);
    await w(2026, 2, 1, H, [['2', '1', '1', '홍길동', '20101', '', '2009.03.03.', '010-1234-5678', '', ''], ['2', '2', '1', '이서연', '20201', '', '', '', '', '']]);
    expect(f.uploads).toEqual([relOf(2, 1)]);
    expect(f.invites).toEqual([]);
  });
  it('그 반 학생 줄이 없으면 오류', async () => {
    const f = fakeGraph();
    const w = makeDetailWriter(f.g, loc, () => ['admin@s.kr']);
    await expect(w(2026, 2, 1, H, [])).rejects.toThrow('읽지 못했습니다');
    expect(f.uploads).toEqual([]);
  });
  it('폴더 제한 실패면 오류(파일 없음)', async () => {
    const f = fakeGraph({ ownersErr: new GraphError(403, '권한 없음') });
    const w = makeDetailWriter(f.g, loc, () => ['admin@s.kr']);
    await expect(w(2026, 2, 1, H, [['2', '1', '1', '홍길동', '20101', '', '', '', '', '']])).rejects.toThrow('권한 없음');
    expect(f.uploads).toEqual([]);
  });
});

describe('importDetails: 공동 담임 일부만 찾은 반(keepGrant)', () => {
  it('새 파일: 저장하되 권한을 주지 않음(관리자만), untouched', async () => {
    const f = fakeGraph();
    const r = await imp(f, [{ ...cls21(['t21@s.kr']), keepGrant: true }]);
    expect(f.uploads).toEqual([relOf(2, 1)]);
    expect(f.invites).toEqual([]);
    expect(r.results[0]).toMatchObject({ ok: false, saved: true, untouched: true, granted: [] });
    expect(r.results[0].error).toContain('관리자만');
  });
  it('기존 파일: 내용만 바꾸고 권한은 그대로', async () => {
    const f = fakeGraph();
    await seedDetail(f, 2, 1, [D('20101', '홍길동')]);
    const r = await imp(f, [{ ...cls21(['t21@s.kr']), keepGrant: true }, cls22()]);
    expect(f.invites.map((i) => i.id)).toEqual(['file-2-2']);
    expect(r.results[0]).toMatchObject({ ok: false, saved: true, untouched: true });
    expect(r.results[0].error).toContain('그대로');
    expect(r.results[1].ok).toBe(true);
  });
});

describe('importDetails: 순서·실패 오류 상황', () => {
  it('정상: 폴더 권한 제한 → 파일 저장 → 담임 권한 공유 순서, 결과 ok·granted', async () => {
    const f = fakeGraph();
    const r = await imp(f, [cls21()]);
    const iBreak = f.ev.findIndex((e) => /breakroleinheritance/.test(e));
    const iUpload = f.ev.findIndex((e) => e.indexOf('upload:') === 0);
    const iInvite = f.ev.findIndex((e) => e.indexOf('invite:') === 0);
    expect(iBreak).toBeGreaterThanOrEqual(0);
    expect(iBreak).toBeLessThan(iUpload);
    expect(iUpload).toBeLessThan(iInvite);
    expect(r.results[0]).toMatchObject({ ok: true, saved: true, granted: ['t21@s.kr'], count: 2 });
  });
  it('폴더 제한이 실패(소유자 그룹 읽기 403) → 예외, 파일을 하나도 만들지 않는다', async () => {
    const f = fakeGraph({ ownersErr: new GraphError(403, '권한 없음') });
    await expect(imp(f, [cls21(), cls22()])).rejects.toThrow('권한 없음');
    expect(f.uploads).toEqual([]);
    expect(f.invites).toEqual([]);
  });
  it('폴더의 sharepointIds를 못 받는다 → 오류 메시지, 파일 없음', async () => {
    const f = fakeGraph({ noSpIds: (id) => id === 'FOLDER' });
    await expect(imp(f, [cls21()])).rejects.toThrow('아직 받지 못했습니다');
    expect(f.uploads).toEqual([]);
  });
  it('권한 상속을 끊었는데도 고유 권한이 아니다 → 오류, 파일 없음', async () => {
    const f = fakeGraph({ breakNoop: true });
    await expect(imp(f, [cls21()])).rejects.toThrow('나누지 못했습니다');
    expect(f.uploads).toEqual([]);
  });
  it('학생 정보 폴더가 없다 → 우리 반·학년도·학생 정보 폴더를 차례로 만든 뒤 진행', async () => {
    const f = fakeGraph({ noFolder: true });
    const r = await imp(f, [cls21()]);
    expect(f.created).toEqual(['우리 반', '2026학년도', '학생 정보']);
    expect(r.results[0].ok).toBe(true);
  });
  it('예전 파일 읽기가 일시 오류(500) → 그 반은 건너뛰고 덮어쓰지 않는다, 다른 반은 계속', async () => {
    const f = fakeGraph({ childAtErr: { '학생 상세 2-1.xlsx': new GraphError(500, '서버 오류') } });
    const r = await imp(f, [cls21(), cls22()]);
    expect(f.uploads).toEqual([relOf(2, 2)]);
    expect(r.results[0]).toMatchObject({ grade: 2, cls: 1, ok: false, granted: [] });
    expect(r.results[0].error).toContain('건너뛰었습니다');
    expect(r.results[1].ok).toBe(true);
    expect(f.invites.map((i) => i.id)).toEqual(['file-2-2']);
  });
  it('예전 파일 내려받기가 500 → 건너뜀(상담 기록을 지우지 않는다)', async () => {
    const f = fakeGraph({ downloadErr: { 'file-2-1': new GraphError(500, '다운로드 실패') } });
    await seedDetail(f, 2, 1, [D('20101', '홍길동')], [{ date: '2026-03-03', id: '20101', name: '홍길동', kind: '진로', text: '중요', by: '담임' }]);
    const r = await imp(f, [cls21()]);
    expect(r.results[0].ok).toBe(false);
    expect(f.uploads).toEqual([]);
  });
  it('예전 파일 읽기가 403 → "권한이 없어 건너뛰었습니다", 파일·공유 없음', async () => {
    const f = fakeGraph({ childAtErr: { '학생 상세 2-1.xlsx': new GraphError(403, 'denied') } });
    const r = await imp(f, [cls21()]);
    expect(r.results[0]).toMatchObject({ ok: false, granted: [] });
    expect(r.results[0].error).toContain('열 권한이 없어');
    expect(f.uploads).toEqual([]);
    expect(f.invites).toEqual([]);
  });
  it('예전 파일 내려받기가 401 → denied로 보고 건너뜀', async () => {
    const f = fakeGraph({ downloadErr: { 'file-2-1': new GraphError(401, 'auth') } });
    await seedDetail(f, 2, 1, [D('20101', '홍길동')]);
    const r = await imp(f, [cls21()]);
    expect(r.results[0].error).toContain('열 권한이 없어');
  });
  it('권한 공유(invite) 실패 → saved=true·ok=false, 오류에 "관리자만 봄", granted 비어 있음', async () => {
    const f = fakeGraph({ inviteErr: () => new GraphError(500, '공유 실패') });
    const r = await imp(f, [cls21()]);
    expect(r.results[0]).toMatchObject({ ok: false, saved: true, granted: [] });
    expect(r.results[0].error).toContain('관리자만 봄');
    expect(f.uploads).toEqual([relOf(2, 1)]);
  });
  it('한 반의 invite만 실패 → 다른 반은 정상 처리', async () => {
    const f = fakeGraph({ inviteErr: (id) => (id === 'file-2-1' ? new GraphError(500, 'x') : undefined) });
    const r = await imp(f, [cls21(), cls22()]);
    expect(r.results.map((x) => x.ok)).toEqual([false, true]);
  });
  it('파일 저장(upload) 자체가 실패 → ok=false, saved 없음, 공유 시도 안 함, 다음 반 계속', async () => {
    const f = fakeGraph({ uploadErr: (rel) => (rel.indexOf('2-1.xlsx') >= 0 ? new GraphError(507, '용량 부족') : undefined) });
    const r = await imp(f, [cls21(), cls22()]);
    expect(r.results[0]).toMatchObject({ ok: false, granted: [] });
    expect(r.results[0].saved).toBeUndefined();
    expect(f.invites.map((i) => i.id)).toEqual(['file-2-2']);
  });
  it('학교 도메인이 아닌 담임 이메일 → skipped에 남고 invite에는 안 들어간다', async () => {
    const f = fakeGraph();
    const r = await imp(f, [cls21(['t21@s.kr', 'me@gmail.com', 'typo@@s.kr'])]);
    expect(r.results[0].skipped).toEqual(['me@gmail.com', 'typo@@s.kr']);
    expect(f.invites[0].emails).toEqual(['t21@s.kr']);
    expect(r.results[0].granted).toEqual(['t21@s.kr']);
  });
  it('담임 이메일이 모두 학교 밖이다 → invite를 보내지 않고(관리자만) ok', async () => {
    const f = fakeGraph();
    const r = await imp(f, [cls21(['me@gmail.com'])]);
    expect(f.invites).toEqual([]);
    expect(r.results[0]).toMatchObject({ ok: true, granted: [], skipped: ['me@gmail.com'] });
  });
  it('담임 이메일이 비었다([]) → invite 없이 ok, skipped는 없음', async () => {
    const f = fakeGraph();
    const r = await imp(f, [cls21([])]);
    expect(f.invites).toEqual([]);
    expect(r.results[0].skipped).toBeUndefined();
    expect(r.results[0].ok).toBe(true);
  });
  it('invite 내용: 편집(write)·알림 메일 없음·로그인 필요', async () => {
    const f = fakeGraph();
    await imp(f, [cls21()]);
    expect(f.invites[0].body).toMatchObject({ roles: ['write'], sendInvitation: false, requireSignIn: true });
  });
  it('관리자 한 명의 ensureuser 실패 → warnings로 알리고 나머지 관리자·파일 저장은 계속', async () => {
    const f = fakeGraph({ ensureFail: ['gone@s.kr'] });
    const r = await imp(f, [cls21()], { adminEmails: ['gone@s.kr', 'ok@s.kr'] });
    expect(r.warnings).toHaveLength(1);
    expect(r.warnings[0]).toContain('gone@s.kr');
    expect(f.grants.filter((x) => /:1003$/.test(x))).toHaveLength(1);
    expect(r.results[0].ok).toBe(true);
  });
  it('관리자가 모두 실패 → warnings 둘, 소유자 그룹만 허용한 채로 계속', async () => {
    const f = fakeGraph({ ensureFail: ['a@s.kr', 'b@s.kr'] });
    const r = await imp(f, [cls21()], { adminEmails: ['a@s.kr', 'b@s.kr'] });
    expect(r.warnings).toHaveLength(2);
    expect(r.results[0].ok).toBe(true);
  });
  it('예전 파일의 전화·상담 기록을 이어받고 빠진 학생 수(dropped)를 알린다', async () => {
    const f = fakeGraph();
    await seedDetail(
      f,
      2,
      1,
      [D('20101', '홍길동', { phone: '010-1111-2222', note: '안경' }), D('20109', '떠난학생')],
      [{ date: '2026-03-03', id: '20101', name: '홍길동', kind: '진로', text: '이어받을 상담', by: '담임' }]
    );
    const r = await imp(f, [cls21()]);
    expect(r.results[0]).toMatchObject({ ok: true, dropped: 1, count: 2 });
    const after = await readDetail(f.g, loc, 2026, 2, 1);
    if (after.state !== 'ok') throw new Error('읽기 실패');
    expect(after.students.find((s) => s.id === '20101')).toMatchObject({ phone: '010-1111-2222', note: '안경' });
    expect(after.counsels.map((c) => c.text)).toEqual(['이어받을 상담']);
  });
  it('같은 학번에 이름이 다르면 예전 전화는 이어받지 않고, 상담 기록은 지우지 않고 남긴다(저장 결과 확인)', async () => {
    const f = fakeGraph();
    await seedDetail(f, 2, 1, [D('20101', '옛학생', { phone: '010-OLD' })], [{ date: '2026-03-03', id: '20101', name: '옛학생', kind: '진로', text: '옛 상담', by: '담임' }]);
    await imp(f, [cls21()]);
    const after = await readDetail(f.g, loc, 2026, 2, 1);
    if (after.state !== 'ok') throw new Error('읽기 실패');
    expect(after.counsels).toHaveLength(1);
    expect(after.students.find((s) => s.id === '20101')!.phone).toBeUndefined();
  });
  it('onStep: 반마다 호출되고 마지막은 (전체, 전체)', async () => {
    const f = fakeGraph();
    const steps: string[] = [];
    await imp(f, [cls21(), cls22()], { onStep: (d, t) => steps.push(`${d}/${t}`) });
    expect(steps).toEqual(['0/2', '1/2', '2/2']);
  });
  it('반 목록이 비었다 → 폴더 제한만 하고 결과는 빈 배열', async () => {
    const f = fakeGraph();
    const r = await imp(f, []);
    expect(r.results).toEqual([]);
    expect(f.uploads).toEqual([]);
  });
});

describe('restrictFolder·grantClassFile 오류 상황', () => {
  it('폴더가 아직 상속 중 → 권한 복사 없이 상속을 끊고, 소유자(5)·관리자(3)만 허용', async () => {
    const f = fakeGraph();
    await restrictFolder(f.g, 'd', 'FOLDER', ['Admin@S.kr']);
    expect(f.ev.some((e) => /breakroleinheritance\(copyRoleAssignments=false,clearSubscopes=false\)/.test(e))).toBe(true);
    expect(f.grants).toEqual(['3:1005', '100:1003']);
  });
  it('이미 고유 권한 → 상속을 다시 끊지 않고, 허용 밖 principal은 DELETE', async () => {
    const f = fakeGraph({
      folderUnique: true,
      assignments: [
        { PrincipalId: 3, RoleDefinitionBindings: [{ RoleTypeKind: 5 }] },
        { PrincipalId: 100, RoleDefinitionBindings: [{ RoleTypeKind: 3 }] },
        { PrincipalId: 55, RoleDefinitionBindings: [{ RoleTypeKind: 3 }] },
        { PrincipalId: 56, RoleDefinitionBindings: [{ RoleTypeKind: 2 }] }
      ]
    });
    await restrictFolder(f.g, 'd', 'FOLDER', ['admin@s.kr']);
    expect(f.ev.some((e) => /breakroleinheritance/.test(e))).toBe(false);
    expect(f.deletes).toEqual([55, 56]);
  });
  it('제한된 접근(RoleTypeKind 1)만 가진 사람 → 남긴다(담임 경로 통과용)', async () => {
    const f = fakeGraph({
      folderUnique: true,
      assignments: [
        { PrincipalId: 77, RoleDefinitionBindings: [{ RoleTypeKind: 1 }] },
        { PrincipalId: 78, RoleDefinitionBindings: [{ RoleTypeKind: 1 }, { RoleTypeKind: 1 }] }
      ]
    });
    await restrictFolder(f.g, 'd', 'FOLDER', []);
    expect(f.deletes).toEqual([]);
  });
  it('제한된 접근과 편집 권한을 함께 가진 사람 → 편집이 섞여 있으니 뺀다', async () => {
    const f = fakeGraph({ folderUnique: true, assignments: [{ PrincipalId: 79, RoleDefinitionBindings: [{ RoleTypeKind: 1 }, { RoleTypeKind: 3 }] }] });
    await restrictFolder(f.g, 'd', 'FOLDER', []);
    expect(f.deletes).toEqual([79]);
  });
  it('권한 종류 목록이 비어 있는 principal → 뺀다', async () => {
    const f = fakeGraph({ folderUnique: true, assignments: [{ PrincipalId: 80, RoleDefinitionBindings: [] }] });
    await restrictFolder(f.g, 'd', 'FOLDER', []);
    expect(f.deletes).toEqual([80]);
  });
  it('관리자 계정 ensureuser가 실패해도 허용 밖 사람 정리는 계속', async () => {
    const f = fakeGraph({ folderUnique: true, ensureFail: ['gone@s.kr'], assignments: [{ PrincipalId: 55, RoleDefinitionBindings: [{ RoleTypeKind: 3 }] }] });
    const r = await restrictFolder(f.g, 'd', 'FOLDER', ['gone@s.kr']);
    expect(r.warnings).toHaveLength(1);
    expect(f.deletes).toEqual([55]);
  });
  it('grantClassFile: 반 파일이 고유 권한이면 먼저 상속으로 되돌린 뒤 공유', async () => {
    const f = fakeGraph();
    f.unique['file-2-1'] = true;
    await grantClassFile(f.g, 'd', 'file-2-1', ['t@s.kr']);
    const iReset = f.ev.findIndex((e) => /resetroleinheritance/.test(e));
    const iInvite = f.ev.findIndex((e) => e.indexOf('invite:') === 0);
    expect(iReset).toBeGreaterThanOrEqual(0);
    expect(iReset).toBeLessThan(iInvite);
  });
  it('grantClassFile: 이미 상속이면 reset을 부르지 않는다', async () => {
    const f = fakeGraph();
    await grantClassFile(f.g, 'd', 'file-2-1', ['t@s.kr']);
    expect(f.ev.some((e) => /resetroleinheritance/.test(e))).toBe(false);
  });
  it('grantClassFile: 담임 이메일이 없다 → 되돌리기만 하고 invite 없음', async () => {
    const f = fakeGraph();
    f.unique['file-2-1'] = true;
    await grantClassFile(f.g, 'd', 'file-2-1', []);
    expect(f.invites).toEqual([]);
    expect(f.unique['file-2-1']).toBe(false);
  });
  it('grantClassFile: sharepointIds가 없다 → "SharePoint 파일 정보를 아직 받지 못했습니다" 오류', async () => {
    const f = fakeGraph({ noSpIds: () => true });
    await expect(grantClassFile(f.g, 'd', 'file-2-1', ['t@s.kr'])).rejects.toThrow('SharePoint 파일 정보를 아직 받지 못했습니다');
  });
});

describe('saveDetail 오류 상황', () => {
  const stu = [D('20101', '홍길동')];
  it('base의 eTag가 낡았다(412) → "다시 열어 주세요" 친절한 오류', async () => {
    const f = fakeGraph({ uploadErr: (p) => (/\/content$/.test(p) ? new GraphError(412, 'precondition') : undefined) });
    await expect(saveDetail(f.g, loc, 2026, 2, 1, stu, [], { id: 'file-2-1', name: 'x', webUrl: '', eTag: 'old' })).rejects.toThrow('다시 열어 주세요');
  });
  it('base 저장 중 500 → 친절한 오류로 바꾸지 않고 그대로 던진다', async () => {
    const f = fakeGraph({ uploadErr: (p) => (/\/content$/.test(p) ? new GraphError(500, '서버 오류') : undefined) });
    await expect(saveDetail(f.g, loc, 2026, 2, 1, stu, [], { id: 'file-2-1', name: 'x', webUrl: '', eTag: 'e' })).rejects.toThrow('서버 오류');
  });
  it('base가 있으면 If-Match에 eTag를 실어 그 항목에 쓴다', async () => {
    const f = fakeGraph();
    await saveDetail(f.g, loc, 2026, 2, 1, stu, [], { id: 'file-2-1', name: 'x', webUrl: '', eTag: 'E7' });
    expect(f.puts[0].path).toBe('/drives/d/items/file-2-1/content');
    expect(f.puts[0].headers).toEqual({ 'If-Match': 'E7' });
    expect(f.uploads).toEqual([]);
  });
  it('base에 eTag가 없다 → 덮어쓰지 않고 오류(보호가 조용히 풀리지 않게)', async () => {
    const f = fakeGraph();
    await expect(saveDetail(f.g, loc, 2026, 2, 1, stu, [], { id: 'file-2-1', name: 'x', webUrl: '' })).rejects.toThrow(/판 정보/);
    expect(f.puts).toEqual([]);
  });
  it('base가 없다(관리자 올리기) → 경로에 쓴다', async () => {
    const f = fakeGraph();
    await saveDetail(f.g, loc, 2026, 2, 1, stu, []);
    expect(f.uploads).toEqual([relOf(2, 1)]);
    expect(f.puts).toEqual([]);
  });
  it('쓴 파일을 다시 읽으면 학생·상담이 그대로(왕복) → 전화 앞 0 유지', async () => {
    const f = fakeGraph();
    const list = [D('20101', '홍길동', { phone: '010-0000-1111', birth: '2009.03.03.' })];
    const cs = [{ date: '2026-03-03', id: '20101', name: '홍길동', kind: '진로', text: '내용', by: '담임' }];
    await saveDetail(f.g, loc, 2026, 2, 1, list, cs);
    const r = await readDetail(f.g, loc, 2026, 2, 1);
    if (r.state !== 'ok') throw new Error('읽기 실패');
    expect(r.students[0]).toMatchObject({ phone: '010-0000-1111', birth: '2009.03.03.' });
    expect(r.counsels).toEqual(cs);
  });
});

describe('regrantAll 오류 상황', () => {
  it('담임 명단에 있는 반 → 권한 다시 공유, 명단에 없는 반 파일 → 관리자만(빈 공유)', async () => {
    const f = fakeGraph();
    await seedDetail(f, 2, 1, [D('20101', '홍길동')]);
    await seedDetail(f, 2, 9, [D('20901', '옛반')]);
    const r = await regrantAll({ graph: f.g, loc, year: 2026, classes: [{ grade: 2, cls: 1, homeroomEmails: ['t@s.kr'] }], adminEmails: ['admin@s.kr'], domain: 's.kr' });
    expect(f.invites.map((i) => i.id)).toEqual(['file-2-1']);
    expect(r.results.map((x) => `${x.grade}-${x.cls}:${x.ok}:${x.granted.length}`)).toEqual(['2-1:true:1', '2-9:true:0']);
  });
  it('명단에 있는데 파일이 아직 없는 반 → 결과에 \'파일 없음(올리기 필요)\'로 알리고 권한은 건드리지 않음', async () => {
    const f = fakeGraph();
    const r = await regrantAll({ graph: f.g, loc, year: 2026, classes: [{ grade: 2, cls: 3, homeroomEmails: ['t@s.kr'] }], adminEmails: [], domain: 's.kr' });
    expect(r.results).toHaveLength(1);
    expect(r.results[0]).toMatchObject({ grade: 2, cls: 3, ok: false, untouched: true });
    expect(f.invites).toEqual([]);
  });
  it('지난 학년도 닫기(closeOnly): 폴더가 없으면 만들지 않고 \'닫을 파일 없음\' 경고', async () => {
    const f = fakeGraph({ noFolder: true });
    const r = await regrantAll({ graph: f.g, loc, year: 2025, classes: [], adminEmails: [], closeOnly: true });
    expect(r.results).toEqual([]);
    expect(r.warnings.join(' ')).toMatch(/닫을 파일이 없습니다/);
    expect(f.created).toEqual([]);
  });
  it('한 반의 공유가 실패 → 그 반만 ok=false, 나머지는 계속', async () => {
    const f = fakeGraph({ inviteErr: (id) => (id === 'file-2-1' ? new GraphError(500, '공유 실패') : undefined) });
    await seedDetail(f, 2, 1, [D('20101', '홍길동')]);
    await seedDetail(f, 2, 2, [D('20201', '이서연')]);
    const r = await regrantAll({
      graph: f.g,
      loc,
      year: 2026,
      classes: [
        { grade: 2, cls: 1, homeroomEmails: ['a@s.kr'] },
        { grade: 2, cls: 2, homeroomEmails: ['b@s.kr'] }
      ],
      adminEmails: [],
      domain: 's.kr'
    });
    expect(r.results.map((x) => x.ok)).toEqual([false, true]);
  });
  it('폴더 제한이 실패 → 예외(아무 파일 권한도 건드리지 않음)', async () => {
    const f = fakeGraph({ ownersErr: new GraphError(403, '막힘') });
    await seedDetail(f, 2, 1, [D('20101', '홍길동')]);
    await expect(regrantAll({ graph: f.g, loc, year: 2026, classes: [{ grade: 2, cls: 1, homeroomEmails: ['a@s.kr'] }], adminEmails: [], domain: 's.kr' })).rejects.toThrow('막힘');
    expect(f.invites).toEqual([]);
  });
  it('학교 밖 이메일 → skipped에 남기고 공유하지 않는다', async () => {
    const f = fakeGraph();
    await seedDetail(f, 2, 1, [D('20101', '홍길동')]);
    const r = await regrantAll({ graph: f.g, loc, year: 2026, classes: [{ grade: 2, cls: 1, homeroomEmails: ['a@s.kr', 'x@naver.com'] }], adminEmails: [], domain: 's.kr' });
    expect(r.results[0].skipped).toEqual(['x@naver.com']);
    expect(f.invites[0].emails).toEqual(['a@s.kr']);
  });
});

// ================================================================ 세특: 순수 함수

const SR: ISetukRequest = {
  id: '20261210-090000-me-abc',
  kind: '과세특',
  grade: 2,
  cls: 1,
  by: '최기쁨',
  byEmail: 'me@s.kr',
  byId: 'u-me',
  at: '2026-12-10T00:00:00Z',
  due: '2026-12-24',
  note: '<b>500자</b>',
  to: [
    {
      id: 't1',
      name: '이바다',
      email: 'B@s.kr',
      items: [
        { key: '화작|2학년 B블록 1반', subject: '화작', label: '2학년 B블록 1반', students: [{ id: '20101', name: '홍길동' }] },
        { key: '로봇|동아리', subject: '로봇', label: '동아리', students: [{ id: '20101', name: '홍길동' }] }
      ]
    },
    { id: 't2', name: '김하늘', email: 'ha@s.kr', items: [{ key: '문학|공통', subject: '문학', label: '공통', students: [{ id: '20101', name: '홍길동' }, { id: '20102', name: '김민준' }] }] }
  ]
};
const st0 = (r: ISetukRequest = SR): ISetukState => ({ r, done: {} });

describe('세특 순수 함수 오류 상황', () => {
  it('newSetukId: 시각·계정 앞부분·임의 3글자 모양', () => {
    const id = newSetukId('Me.Teacher@s.kr', new Date(2026, 11, 10, 9, 5, 7));
    expect(id).toMatch(/^20261210-090507-me\.teacher-[0-9a-z]{3}$/);
  });
  it('newSetukId: 이메일 앞부분에 쓸 수 없는 글자(/ #)가 있다 → _로 바뀐다', () => {
    expect(newSetukId('a/b#c@s.kr', new Date(2026, 0, 1))).toMatch(/-a_b_c-/);
  });
  it('itemKey: 과목|라벨', () => {
    expect(itemKey('화작', '2학년 B블록 1반')).toBe('화작|2학년 B블록 1반');
  });
  it('doneOf: 대소문자 다른 이메일로도 찾고, 기록이 없으면 undefined', () => {
    const s: ISetukState = { r: SR, done: { 'b@s.kr': { email: 'b@s.kr', items: {} } } };
    expect(doneOf(s, ' B@S.KR ')).toBeDefined();
    expect(doneOf(s, 'x@s.kr')).toBeUndefined();
  });
  it('personProgress: 완료 기록이 아예 없다 → done 0, at 없음', () => {
    expect(personProgress(st0(), SR.to[0])).toEqual({ done: 0, total: 2, at: undefined });
  });
  it('personProgress: 일부만 끝났다 → at 없음, 모두 끝나면 가장 늦은 시각', () => {
    const s = st0();
    s.done['b@s.kr'] = { email: 'b@s.kr', items: { '화작|2학년 B블록 1반': { at: '2026-12-11T01:00:00Z' } } };
    expect(personProgress(s, SR.to[0]).at).toBeUndefined();
    s.done['b@s.kr'].items['로봇|동아리'] = { at: '2026-12-09T01:00:00Z' };
    expect(personProgress(s, SR.to[0])).toEqual({ done: 2, total: 2, at: '2026-12-11T01:00:00Z' });
  });
  it('personProgress: 요청에 없는 과목 열쇠가 완료 기록에 남아 있다 → 세지 않는다', () => {
    const s = st0();
    s.done['b@s.kr'] = { email: 'b@s.kr', items: { '없는|과목': { at: '2026-12-11T01:00:00Z' } } };
    expect(personProgress(s, SR.to[0]).done).toBe(0);
  });
  it('requestProgress: 받는 사람이 없다 → 모두 0', () => {
    expect(requestProgress(st0({ ...SR, to: [] }))).toEqual({ done: 0, total: 0, people: 0, peopleDone: 0 });
  });
  it('requestProgress: 맡은 과목이 0개인 사람은 peopleDone에 세지 않는다', () => {
    const r: ISetukRequest = { ...SR, to: [{ id: 'x', name: '빈', email: 'x@s.kr', items: [] }] };
    expect(requestProgress(st0(r))).toEqual({ done: 0, total: 0, people: 1, peopleDone: 0 });
  });
  it('waitingPeople: 나(myId)는 빼고, 다 쓴 분도 뺀다', () => {
    const s = st0();
    s.done['ha@s.kr'] = { email: 'ha@s.kr', items: { '문학|공통': { at: '2026-12-11T00:00:00Z' } } };
    expect(waitingPeople(s).map((p) => p.id)).toEqual(['t1']);
    expect(waitingPeople(s, 't1')).toEqual([]);
  });
  it('waitingPeople: 맡은 과목이 0개인 사람은 기다리는 사람이 아니다', () => {
    const r: ISetukRequest = { ...SR, to: [{ id: 'x', name: '빈', email: 'x@s.kr', items: [] }] };
    expect(waitingPeople(st0(r))).toEqual([]);
  });
  it('isOverdue: 마감일 당일은 아직 아니고 다음 날부터, 마감(closed)·마감일 없음은 아님', () => {
    expect(isOverdue(SR, '2026-12-24')).toBe(false);
    expect(isOverdue(SR, '2026-12-25')).toBe(true);
    expect(isOverdue({ ...SR, closed: true }, '2027-01-01')).toBe(false);
    expect(isOverdue({ ...SR, due: undefined }, '2027-01-01')).toBe(false);
  });
  it('myPart: 이메일 대소문자·공백이 달라도 찾고, 없으면 undefined', () => {
    expect(myPart(SR, ' b@S.KR ')!.id).toBe('t1');
    expect(myPart(SR, 'nobody@s.kr')).toBeUndefined();
    expect(myPart(SR, '')).toBeUndefined();
  });
  it('setukRequestHtml: 메모·이름의 HTML은 이스케이프, 다시 알림이면 제목이 바뀐다', () => {
    const r: ISetukRequest = { ...SR, by: '<i>담임</i>', to: [{ ...SR.to[0], name: '<b>이</b>' }, SR.to[1]] };
    const h = setukRequestHtml({ r, p: r.to[0], appName: '앱<' });
    expect(h).not.toContain('<i>담임</i>');
    expect(h).not.toContain('<b>이</b>');
    expect(h).toContain('&lt;b&gt;500자&lt;/b&gt;');
    expect(h).toContain('세특 작성 요청');
    expect(setukRequestHtml({ r, p: r.to[0], appName: '앱', remind: true })).toContain('다시 알림');
  });
  it('setukRequestHtml: 이미 끝낸 과목(doneKeys)은 목록에서 빼고, 링크의 따옴표는 이스케이프', () => {
    const h = setukRequestHtml({ r: SR, p: SR.to[0], appName: '앱', doneKeys: ['화작|2학년 B블록 1반'], link: 'https://x/?a="b"' });
    expect(h).not.toContain('화작');
    expect(h).toContain('로봇');
    expect(h).toContain('href="https://x/?a=&quot;b&quot;"');
  });
  it('setukRequestHtml: 마감일·링크·메모가 없다 → 마감 글 없이 앱 안내 문구', () => {
    const h = setukRequestHtml({ r: { ...SR, due: undefined, note: '' }, p: SR.to[1], appName: '앱' });
    expect(h).not.toContain('까지');
    expect(h).toContain('받은 세특 요청');
    expect(h).not.toContain('blockquote');
  });
  it('setukDoneHtml: 이름·과목·한마디 이스케이프, 모두 마쳤을 때만 "모두 마쳤습니다"', () => {
    const items = [{ ...SR.to[0].items[0], subject: '<u>화작</u>' }];
    const h = setukDoneHtml({ r: SR, who: '<b>이</b>', items, all: false, memo: '<s>끝</s>', appName: '앱' });
    expect(h).not.toContain('<u>');
    expect(h).not.toContain('<b>이</b>');
    expect(h).not.toContain('<s>');
    expect(h).not.toContain('모두 마쳤습니다');
    expect(setukDoneHtml({ r: SR, who: '이', items, all: true, appName: '앱' })).toContain('모두 마쳤습니다');
  });
});

// ================================================================ 가짜 Graph(메모리 파일 시스템) + SetukStore

interface INode {
  id: string;
  name: string;
  parent: string;
  folder: boolean;
  data?: Uint8Array;
  eTag: string;
}

interface IMem {
  g: Graph;
  nodes: { [id: string]: INode };
  failPut: Error[];
  st: { puts: number; uploads: string[]; deletes: string[] };
  readText: (rel: string) => string | undefined;
  seedText: (rel: string, text: string) => void;
}

function memGraph(): IMem {
  const nodes: { [id: string]: INode } = { ROOT: { id: 'ROOT', name: '', parent: '', folder: true, eTag: '0' } };
  let seq = 0;
  const failPut: Error[] = [];
  const st = { puts: 0, uploads: [] as string[], deletes: [] as string[] };
  const kids = (id: string): INode[] => Object.keys(nodes).map((k) => nodes[k]).filter((n) => n.parent === id);
  const walk = (rel: string, create: boolean): INode | undefined => {
    let cur = nodes.ROOT;
    const parts = rel.split('/').filter(Boolean);
    for (let i = 0; i < parts.length; i++) {
      let next = kids(cur.id).find((k) => k.name === parts[i]);
      if (!next) {
        if (!create) return undefined;
        const id = `n${++seq}`;
        next = nodes[id] = { id, name: parts[i], parent: cur.id, folder: i < parts.length - 1, eTag: `"${seq}"` };
      }
      cur = next;
    }
    return cur;
  };
  const item = (n: INode): IDriveItem => ({ id: n.id, name: n.name, webUrl: `https://w/${n.id}`, eTag: n.eTag, ...(n.folder ? { folder: { childCount: 0 } } : {}) });
  const bytes = (d: ArrayBuffer): Uint8Array => new Uint8Array(d.slice(0));
  const fake = {
    childAt: async (_d: string, _f: string, rel: string): Promise<IDriveItem | undefined> => {
      const n = walk(rel, false);
      return n ? item(n) : undefined;
    },
    listChildren: async (_d: string, id: string): Promise<IDriveItem[]> => kids(id).map(item),
    downloadItem: async (it: IDriveItem): Promise<ArrayBuffer> => {
      const d = nodes[it.id].data || new Uint8Array(0);
      const ab = new ArrayBuffer(d.length);
      new Uint8Array(ab).set(d);
      return ab;
    },
    uploadAt: async (_d: string, _f: string, rel: string, data: ArrayBuffer): Promise<IDriveItem> => {
      st.uploads.push(rel);
      const n = walk(rel, true) as INode;
      n.folder = false;
      n.data = bytes(data);
      n.eTag = `"${++seq}"`;
      return item(n);
    },
    call: async (method: string, path: string, body?: unknown, headers?: Record<string, string>): Promise<unknown> => {
      const m = /\/items\/([^/]+)(\/content)?$/.exec(path);
      const id = m ? m[1] : '';
      if (method === 'PUT') {
        st.puts++;
        const e = failPut.shift();
        if (e) throw e;
        const n = nodes[id];
        if (headers && headers['If-Match'] && headers['If-Match'] !== n.eTag) throw new GraphError(412, 'etag');
        n.data = bytes(body as ArrayBuffer);
        n.eTag = `"${++seq}"`;
        return item(n);
      }
      if (method === 'DELETE') {
        st.deletes.push(id);
        const drop = (x: string): void => {
          kids(x).forEach((k) => drop(k.id));
          delete nodes[x];
        };
        drop(id);
        return {};
      }
      return {};
    }
  };
  return {
    g: fake as unknown as Graph,
    nodes,
    failPut,
    st,
    readText: (rel: string): string | undefined => {
      const n = walk(rel, false);
      return n && n.data ? new NodeTextDecoder().decode(n.data) : undefined;
    },
    seedText: (rel: string, text: string): void => {
      const n = walk(rel, true) as INode;
      n.folder = false;
      n.data = new Uint8Array(new NodeTextEncoder().encode(text));
    }
  };
}

const reqOf = (id: string, extra: Partial<ISetukRequest> = {}): ISetukRequest => ({ ...SR, id, ...extra });
const ME = { name: '이바다', email: 'B@s.kr' };
const K1 = '화작|2학년 B블록 1반';

describe('SetukStore 오류 상황', () => {
  let store: SetukStore;
  let m: IMem;
  beforeEach(() => {
    jest.spyOn(global, 'setTimeout').mockImplementation(((fn: () => void) => {
      fn();
      return 0;
    }) as unknown as typeof setTimeout);
    m = memGraph();
    store = new SetukStore(m.g, { driveId: 'd', folderId: 'ROOT' });
  });
  afterEach(() => {
    jest.restoreAllMocks();
  });

  it('create: 처음 번호 → 요청.json 저장, 같은 번호를 또 보내면 "이미 있습니다" 오류', async () => {
    await store.create(reqOf('A1'));
    expect(m.readText('세특 요청/A1/요청.json')).toContain('"id": "A1"');
    await expect(store.create(reqOf('A1'))).rejects.toThrow('같은 번호의 요청이 이미 있습니다');
  });
  it('folders: 세특 요청 폴더가 없다 → 빈 목록, 있으면 이름 내림차순(최신 먼저)', async () => {
    expect(await store.folders()).toEqual([]);
    await store.create(reqOf('20261201-a'));
    await store.create(reqOf('20261205-a'));
    expect((await store.folders()).map((f) => f.name)).toEqual(['20261205-a', '20261201-a']);
  });
  it('patch: 처음 한 번 412 → 다시 읽고 재시도해 성공', async () => {
    await store.create(reqOf('A1'));
    m.failPut.push(new GraphError(412, '동시 수정'));
    const r = await store.patch('A1', (l) => ({ ...l, closed: true }));
    expect(r.r.closed).toBe(true);
    expect(m.st.puts).toBe(2);
    expect(m.readText('세특 요청/A1/요청.json')).toContain('"closed": true');
  });
  it('patch: 400(If-Match 미지원) → 경로 쓰기로 폴백해 성공', async () => {
    await store.create(reqOf('A1'));
    m.failPut.push(new GraphError(400, 'If-Match 미지원'));
    const before = m.st.uploads.length;
    const r = await store.patch('A1', (l) => ({ ...l, closed: true }));
    expect(r.r.closed).toBe(true);
    expect(m.st.uploads.length).toBe(before + 1);
    expect(m.st.puts).toBe(1);
  });
  it('patch: 5번 모두 412 → "동시에 고치고 있습니다" 오류, 정확히 5번 시도', async () => {
    await store.create(reqOf('A1'));
    for (let i = 0; i < 5; i++) m.failPut.push(new GraphError(412, 'x'));
    await expect(store.patch('A1', (l) => ({ ...l, closed: true }))).rejects.toThrow('동시에 고치고 있습니다');
    expect(m.st.puts).toBe(5);
  });
  it('patch: 4번 412 뒤 5번째 성공 → 성공', async () => {
    await store.create(reqOf('A1'));
    for (let i = 0; i < 4; i++) m.failPut.push(new GraphError(412, 'x'));
    const r = await store.patch('A1', (l) => ({ ...l, closed: true }));
    expect(r.r.closed).toBe(true);
    expect(m.st.puts).toBe(5);
  });
  it('patch: 412·400이 아닌 오류(500) → 다시 시도하지 않고 그대로 던진다', async () => {
    await store.create(reqOf('A1'));
    m.failPut.push(new GraphError(500, '서버 오류'));
    await expect(store.patch('A1', (l) => ({ ...l, closed: true }))).rejects.toThrow('서버 오류');
    expect(m.st.puts).toBe(1);
  });
  it('patch: 고치는 함수가 undefined → 쓰지 않고 현재 상태 그대로', async () => {
    await store.create(reqOf('A1'));
    const r = await store.patch('A1', () => undefined);
    expect(r.r.id).toBe('A1');
    expect(m.st.puts).toBe(0);
  });
  it('patch: 그사이 담임이 지웠다 → 지워진 요청 오류(gone 표시)', async () => {
    await expect(store.patch('없음', (l) => l)).rejects.toMatchObject({ gone: true });
  });
  it('patch: 412 뒤에는 최신 파일을 다시 읽어 함수에 준다', async () => {
    await store.create(reqOf('A1', { reminded: ['t1'] }));
    m.failPut.push(new GraphError(412, 'x'));
    m.seedText('세특 요청/A1/요청.json', JSON.stringify(reqOf('A1', { reminded: ['t1', 't2'] })));
    const seen: number[] = [];
    await store.patch('A1', (l) => {
      seen.push((l.reminded || []).length);
      return { ...l, closed: true };
    });
    expect(seen).toEqual([2, 2]);
  });
  it('mark: 받는 분이 아니다 → 오류, 완료 파일을 만들지 않는다', async () => {
    await store.create(reqOf('A1'));
    await expect(store.mark('A1', { name: '외부', email: 'x@s.kr' }, [K1], true)).rejects.toThrow('받은 선생님이 아니라');
    expect(m.readText('세특 요청/A1/완료 x@s.kr.json')).toBeUndefined();
  });
  it('mark: 완료 → 대소문자 다른 이메일로도 소문자 파일 이름, memo는 앞뒤 공백 뗌', async () => {
    await store.create(reqOf('A1'));
    const s = await store.mark('A1', ME, [K1], true, '  잘 썼어요  ');
    expect(m.readText('세특 요청/A1/완료 b@s.kr.json')).toContain('잘 썼어요');
    expect(s.done['b@s.kr'].items[K1].memo).toBe('잘 썼어요');
  });
  it('mark: 공백뿐인 memo → memo 항목을 만들지 않는다', async () => {
    await store.create(reqOf('A1'));
    const s = await store.mark('A1', ME, [K1], true, '   ');
    expect(s.done['b@s.kr'].items[K1]).not.toHaveProperty('memo');
  });
  it('mark: 요청에 없는 열쇠 → 무시(완료 기록에 안 들어감)', async () => {
    await store.create(reqOf('A1'));
    const s = await store.mark('A1', ME, ['없는|열쇠', K1], true);
    expect(Object.keys(s.done['b@s.kr'].items)).toEqual([K1]);
  });
  it('mark: 이미 완료한 열쇠를 또 완료 → 처음 시각·한마디를 유지', async () => {
    await store.create(reqOf('A1'));
    const s1 = await store.mark('A1', ME, [K1], true, '처음');
    const at1 = s1.done['b@s.kr'].items[K1].at;
    const s2 = await store.mark('A1', ME, [K1], true, '두번째');
    expect(s2.done['b@s.kr'].items[K1]).toEqual({ at: at1, memo: '처음' });
  });
  it('mark: 마감된 요청에서 완료는 막고, 취소(on=false)는 허용', async () => {
    await store.create(reqOf('A1'));
    await store.mark('A1', ME, [K1], true);
    await store.patch('A1', (l) => ({ ...l, closed: true }));
    await expect(store.mark('A1', ME, ['로봇|동아리'], true)).rejects.toThrow('마감');
    const s = await store.mark('A1', ME, [K1], false);
    expect(s.done['b@s.kr'].items[K1]).toBeUndefined();
  });
  it('mark: 지워진 요청 → gone 오류', async () => {
    await expect(store.mark('없음', ME, [K1], true)).rejects.toMatchObject({ gone: true });
  });
  it('mark: 다른 선생님 완료 파일은 건드리지 않는다', async () => {
    await store.create(reqOf('A1'));
    await store.mark('A1', { name: '김하늘', email: 'ha@s.kr' }, ['문학|공통'], true);
    const before = m.readText('세특 요청/A1/완료 ha@s.kr.json');
    await store.mark('A1', ME, [K1], true);
    expect(m.readText('세특 요청/A1/완료 ha@s.kr.json')).toBe(before);
  });
  it('list: want 필터로 이름을 거르고, limit보다 많으면 more=true', async () => {
    for (const id of ['20261201-a', '20261202-a', '20261203-b']) await store.create(reqOf(id));
    const all = await store.list(2);
    expect(all.items.map((s) => s.r.id)).toEqual(['20261203-b', '20261202-a']);
    expect(all.more).toBe(true);
    const only = await store.list(5, (n) => n.indexOf('-a') > 0);
    expect(only.items.map((s) => s.r.id)).toEqual(['20261202-a', '20261201-a']);
    expect(only.more).toBe(false);
  });
  it('list: 한 요청 읽기가 실패(깨진 JSON) → failed 1, 나머지는 정상', async () => {
    await store.create(reqOf('20261201-a'));
    await store.create(reqOf('20261202-a'));
    m.seedText('세특 요청/20261201-a/요청.json', '{깨진 json');
    const r = await store.list(10);
    expect(r.failed).toBe(1);
    expect(r.items.map((s) => s.r.id)).toEqual(['20261202-a']);
  });
  it('list: 요청.json 모양이 틀렸다(to 없음) → 실패로 세지 않고 목록에서만 빠진다', async () => {
    await store.create(reqOf('20261201-a'));
    m.seedText('세특 요청/20261202-a/요청.json', JSON.stringify({ id: 'x' }));
    const r = await store.list(10);
    expect(r.items.map((s) => s.r.id)).toEqual(['20261201-a']);
    expect(r.failed).toBe(0);
  });
  it('list: 요청.json이 없는 빈 폴더 → 목록에서 빠짐', async () => {
    await store.create(reqOf('20261201-a'));
    m.seedText('세특 요청/20261202-a/메모.txt', 'x');
    expect((await store.list(10)).items).toHaveLength(1);
  });
  it('list: 완료 파일 하나가 깨져 있으면 그 요청을 failed로 센다(완료한 분이 아직으로 보여 다시 알림이 가지 않게)', async () => {
    await store.create(reqOf('A1'));
    await store.mark('A1', ME, [K1], true);
    m.seedText('세특 요청/A1/완료 ha@s.kr.json', '{깨짐');
    const r = await store.list(5);
    expect(r.items).toHaveLength(0);
    expect(r.failed).toBe(1);
  });
  it('reload: 없는 번호 → undefined', async () => {
    expect(await store.reload('없음')).toBeUndefined();
  });
  it('remove: 요청 폴더를 통째로 지운다, 없는 번호는 아무 일 없음', async () => {
    await store.create(reqOf('A1'));
    await store.remove('A1');
    expect(await store.reload('A1')).toBeUndefined();
    await expect(store.remove('A1')).resolves.toBeUndefined();
    expect(m.st.deletes).toHaveLength(1);
  });
});

// ================================================================ MyClassSetuk.tsx 도우미

describe('inSchoolYear·localDay (MyClassSetuk.tsx)', () => {
  // 컴포넌트 파일은 scss 모듈·fluent를 끌어오므로 지연 로드(실패하면 이 묶음만 실패로 알림)
  let mod: { inSchoolYear: (n: string, y: number) => boolean; localDay: (iso: string) => string } | undefined;
  beforeAll(() => {
    try {
      // eslint-disable-next-line @typescript-eslint/no-require-imports
      mod = require('../components/MyClassSetuk');
    } catch {
      mod = undefined;
    }
  });
  const need = (): NonNullable<typeof mod> => {
    if (!mod) throw new Error('MyClassSetuk.tsx를 jest에서 불러오지 못했습니다(scss/fluent)');
    return mod;
  };
  it('3월 1일 0시 경계: 20260301 → 2026학년도 안, 20260228 → 지난 학년도', () => {
    expect(need().inSchoolYear('20260301-090000-a', 2026)).toBe(true);
    expect(need().inSchoolYear('20260228-235959-a', 2026)).toBe(false);
  });
  it('다음 해 2월 말(20270228)까지 2026학년도, 20270301부터 다음 학년도', () => {
    expect(need().inSchoolYear('20270228-000000-a', 2026)).toBe(true);
    expect(need().inSchoolYear('20270301-000000-a', 2026)).toBe(false);
  });
  it('2월 번호(20260215)는 2026학년도가 아니라 2025학년도', () => {
    expect(need().inSchoolYear('20260215-100000-a', 2026)).toBe(false);
    expect(need().inSchoolYear('20260215-100000-a', 2025)).toBe(true);
  });
  it('폴더 이름이 날짜로 시작하지 않는다("메모") → 어느 학년도도 아님', () => {
    expect(need().inSchoolYear('메모', 2026)).toBe(false);
    expect(need().inSchoolYear('', 2026)).toBe(false);
    expect(need().inSchoolYear('2026030', 2026)).toBe(false);
  });
  it('localDay: 한낮 UTC 시각 → 그 날짜 "M/D"', () => {
    expect(need().localDay('2026-12-10T12:00:00Z')).toBe('12/10');
  });
  it('localDay: UTC 자정 직전(23:59Z) → 이 기기 시간대 날짜로 센다(UTC 날짜로 고정하지 않음)', () => {
    const t = new Date('2026-12-09T23:59:00Z');
    expect(need().localDay('2026-12-09T23:59:00Z')).toBe(`${t.getMonth() + 1}/${t.getDate()}`);
  });
  it('localDay: 읽을 수 없는 글자 → 5~10번째 글자를 그대로(오류 없이)', () => {
    expect(need().localDay('2026-13-45')).toBe('13-45');
    expect(need().localDay('abc')).toBe('');
  });
});
