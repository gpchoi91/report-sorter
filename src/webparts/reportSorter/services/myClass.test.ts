import {
  attendHtml,
  attendRecipients,
  classTeachers,
  clubRows,
  counselRows,
  detailRows,
  mergeClassStudents,
  normBirth,
  normPhone,
  parseClubs,
  parseCounsels,
  parseStudentDetails,
  periodTeachers,
  sameStudent,
  splitByClass,
  upcomingBirthdays,
  weekdayIndex,
  weekdaysBetween
} from './myClass';
import { buildTimetable } from './timetable';
import { IScheduleRow } from './schedule';
import { resolveTeacher } from './myClassSend';

const roster = [
  { grade: 2, cls: 1, num: 1, name: '홍길동', email: '26_20101@s.kr' },
  { grade: 2, cls: 1, num: 2, name: '김다온', email: '26_20102@s.kr' },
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
    [2, 1, 2, '김다온', '문학(1)', '201'],
    [2, 1, 2, '김다온', '언매(1)', 'B2'],
    [2, 2, 1, '이서연', '문학(2)', '202']
  ];
  return buildTimetable(courses, enroll, roster);
}

describe('학생 상세 정보 읽기', () => {
  it('학년·반·번호 머리글과 별칭(성명·연락처·학부모 전화)을 읽고 전화·생년월일을 고른 모양으로', () => {
    const r = parseStudentDetails([
      ['2026학년도 학생 명단'],
      ['학년', '반', '번호', '성명', '생년월일', '연락처', '학부모 연락처', '비고'],
      [2, 1, 1, '홍길동', '2009-03-03', 1012345678, '010 9876 5432', '알레르기'],
      [2, 1, 2, '김다온', '20090415', '', '', ''],
      ['', '', '', '', '', '', '', '']
    ]);
    expect(r.list).toHaveLength(2);
    expect(r.list[0]).toEqual({ id: '20101', grade: 2, cls: 1, num: 1, name: '홍길동', birth: '2009.03.03.', phone: '010-1234-5678', parentPhone: '010-9876-5432', note: '알레르기' });
    expect(r.list[1].birth).toBe('2009.04.15.');
  });
  it('학번만 있는 모양(NEIS 내려받기)도 학년·반·번호를 학번에서', () => {
    const r = parseStudentDetails([
      ['학번', '이름', '생년월일'],
      ['20101', '홍길동', new Date(Date.UTC(2009, 2, 3))]
    ]);
    expect(r.list[0]).toMatchObject({ id: '20101', grade: 2, cls: 1, num: 1, birth: '2009.03.03.' });
  });
  it('같은 학번·이름이 두 줄이면 첫 줄만 쓰고 알린다', () => {
    const r = parseStudentDetails([
      ['학번', '이름'],
      ['20101', '홍길동'],
      ['20101', '홍길동']
    ]);
    expect(r.list).toHaveLength(1);
    expect(r.warnings[0]).toContain('20101');
  });
  it('머리글이 없으면 알기 쉬운 오류', () => {
    expect(() => parseStudentDetails([['가', '나']])).toThrow('머리글');
  });
  it('시트로 쓰고 다시 읽으면 같다(모두 글자)', () => {
    const list = parseStudentDetails([
      ['학년', '반', '번호', '이름', '계정', '생년월일', '학생 전화', '보호자 전화'],
      [2, 1, 1, '홍길동', '26_20101@s.kr', '2009.03.03.', '010-1111-2222', '02-123-4567']
    ]).list;
    const again = parseStudentDetails(detailRows(list)).list;
    expect(again).toEqual(list);
    expect(detailRows(list)[1].every((c) => typeof c === 'string')).toBe(true);
  });
});

describe('전화·생년월일 모양', () => {
  it('전화', () => {
    expect(normPhone('01012345678')).toBe('010-1234-5678');
    expect(normPhone(1012345678)).toBe('010-1234-5678');
    expect(normPhone('0212345678')).toBe('02-1234-5678');
    expect(normPhone('031-123-4567')).toBe('031-123-4567');
    expect(normPhone('없음')).toBe('없음');
    expect(normPhone('')).toBe('');
  });
  it('생년월일', () => {
    expect(normBirth('2009. 3. 3.')).toBe('2009.03.03.');
    expect(normBirth('2009/03/03')).toBe('2009.03.03.');
    expect(normBirth(39875)).toBe('2009.03.03.');
    expect(normBirth('2009-13-40')).toBe('2009-13-40');
    expect(normBirth(undefined)).toBe('');
  });
});

describe('우리 반 학생 합치기·나누기', () => {
  it('계정 명단이 기준, 상세에만 있는 학생은 뒤에, 이름이 다르면 표시', () => {
    const details = [
      { id: '20101', grade: 2, cls: 1, num: 1, name: '홍길동', birth: '2009.03.03.' },
      { id: '20102', grade: 2, cls: 1, num: 2, name: '김나온', birth: '2009.05.05.', phone: '010-1111-2222' },
      { id: '20103', grade: 2, cls: 1, num: 3, name: '전입생' }
    ];
    const m = mergeClassStudents(roster, details, 2, 1);
    expect(m.map((s) => s.id)).toEqual(['20101', '20102', '20102', '20103']);
    expect(m[0].birth).toBe('2009.03.03.');
    expect(m[0].email).toBe('26_20101@s.kr');
    // 이름이 다르면 다른 학생일 수 있어 생년월일·전화를 붙이지 않고 상세 줄을 따로
    expect(m[1].mismatch).toBe('김나온');
    expect(m[1].birth).toBeUndefined();
    expect(m[1].phone).toBeUndefined();
    expect(m[1].noDetail).toBe(true);
    expect(m[2].staleOf).toBe(m[1].name);
    expect(m[2].name).toBe('김나온');
    expect(m[2].noRoster).toBe(true);
    expect(m[3].noRoster).toBe(true);
    expect(m[3].staleOf).toBeUndefined();
  });
  it('이름 띄어쓰기만 다르면 같은 학생으로 합침', () => {
    const r0 = roster.filter((s) => s.num === 1);
    const m = mergeClassStudents(r0, [{ id: '20101', grade: 2, cls: 1, num: 1, name: '홍 길동', birth: '2009.03.03.' }], 2, 1);
    expect(m).toHaveLength(1);
    expect(m[0].birth).toBe('2009.03.03.');
    expect(m[0].mismatch).toBeUndefined();
  });
  it('sameStudent: 학번과 이름(띄어쓰기 무시)이 같아야 같은 학생', () => {
    expect(sameStudent({ id: '1', name: '홍 길동' }, { id: '1', name: '홍길동' })).toBe(true);
    expect(sameStudent({ id: '1', name: '홍길동' }, { id: '1', name: '김나온' })).toBe(false);
    expect(sameStudent({ id: '1', name: '홍길동' }, { id: '2', name: '홍길동' })).toBe(false);
  });
  it('출결 안내 첫 줄에 반 이름이 겹치지 않음', () => {
    const html = attendHtml(
      { id: 't', name: '김선생', email: 't@s.kr', items: [{ id: '20101', name: '홍길동', kind: '결석', date: '2026-12-11', periods: [{ period: 1, subject: '국어' }] }] } as never,
      { by: '2학년 1반', appName: '앱' }
    );
    expect(html).toContain('2학년 1반 출결·학적 안내');
    expect(html).not.toContain('반 반');
  });
  it('상세 파일이 없으면 noDetail 표시 없이 명단만', () => {
    const m = mergeClassStudents(roster, undefined, 2, 1);
    expect(m).toHaveLength(2);
    expect(m[0].noDetail).toBeUndefined();
  });
  it('반별로 나누기', () => {
    const g = splitByClass([
      { grade: 2, cls: 2, id: 'a' },
      { grade: 1, cls: 3, id: 'b' },
      { grade: 2, cls: 2, id: 'c' }
    ]);
    expect(g.map((x) => `${x.grade}-${x.cls}:${x.list.length}`)).toEqual(['1-3:1', '2-2:2']);
  });
});

describe('생일', () => {
  it('7일 안 생일을 가까운 순으로, 해를 넘겨도', () => {
    const list = [
      { name: 'A', birth: '2009.12.31.' },
      { name: 'B', birth: '2009.01.02.' },
      { name: 'C', birth: '2009.06.01.' },
      { name: 'D' }
    ];
    const r = upcomingBirthdays(list, new Date(2026, 11, 30), 7);
    expect(r.map((x) => `${x.s.name}${x.inDays}`)).toEqual(['A1', 'B3']);
  });
  it('2월 29일생은 평년에 2월 28일', () => {
    const r = upcomingBirthdays([{ name: 'L', birth: '2008.02.29.' }], new Date(2027, 1, 27), 3);
    expect(r[0].date.getDate()).toBe(28);
  });
});

describe('상담 기록·동아리 시트', () => {
  it('상담 기록을 쓰고 읽으면 최근 것부터', () => {
    const list = [
      { date: '2026-03-02', id: '20101', name: '홍길동', kind: '진로', text: '이과 희망', by: '최나상' },
      { date: '2026-05-10', id: '20101', name: '홍길동', kind: '학업', text: '수학 상담', by: '최나상' }
    ];
    expect(parseCounsels(counselRows(list)).map((c) => c.date)).toEqual(['2026-05-10', '2026-03-02']);
  });
  it('동아리: 지도 교사 둘은 쉼표, 이메일도 같은 순서', () => {
    const r = parseClubs([
      ['학번', '이름', '동아리명', '지도 교사', '지도 교사 이메일'],
      ['20101', '홍길동', '로봇', '이바다, 박구름', 'b@s.kr, c@s.kr'],
      ['20102', '김다온', '미술', '', '']
    ]);
    expect(r.list[0].teachers).toEqual([
      { name: '이바다', email: 'b@s.kr' },
      { name: '박구름', email: 'c@s.kr' }
    ]);
    expect(r.warnings[0]).toContain('미술');
    expect(parseClubs(clubRows(r.list)).list).toEqual(r.list);
  });
});

describe('우리 반 선생님', () => {
  it('공통·선택 수업 선생님 + 동아리 선생님을 한 줄씩', () => {
    const t = classTeachers(tt(), ['20101', '20102'], [{ id: '20101', name: '홍길동', club: '로봇', teachers: [{ name: '이바다', email: 'b@s.kr' }] }]);
    expect(t.map((x) => x.name)).toEqual(['김하늘', '박구름', '이바다']);
    const kim = t.find((x) => x.name === '김하늘')!;
    expect(kim.duties).toEqual([{ kind: 'subject', subject: '문학', label: '공통', students: ['20101', '20102'] }]);
    const lee = t.find((x) => x.name === '이바다')!;
    expect(lee.email).toBe('b@s.kr');
    expect(lee.duties.map((d) => d.kind)).toEqual(['subject', 'club']);
  });
});

describe('교시별 선생님·출결 알림', () => {
  // 화요일(1): 1교시 공통 문학, 2교시 B블록
  const row: IScheduleRow = {
    name: '2학년 1반',
    slots: [
      { day: 1, period: 1, text: '문학 김하늘' },
      { day: 1, period: 2, text: 'B_화작 이바다' },
      { day: 1, period: 3, text: 'B' },
      { day: 1, period: 4, text: '자율' }
    ]
  };
  it('선택 블록 칸은 그 학생 수업의 선생님', () => {
    const t = tt();
    const p = periodTeachers(row, 1, t.byId['20102'], ['김하늘', '이바다', '박구름']);
    expect(p.map((x) => `${x.period}:${x.subject}:${x.teachers.join()}`)).toEqual(['1:문학:김하늘', '2:언매:박구름', '3:언매:박구름', '4:자율:']);
  });
  it('결석: 그날 모든 교시, 같은 선생님은 한 줄, 선생님 없는 교시는 따로', () => {
    const r = attendRecipients({ kind: '결석', students: [{ id: '20101', name: '홍길동' }], dates: ['2026-12-15'], row, tt: tt(), teacherNames: ['김하늘', '이바다'] });
    expect(r.list.map((x) => `${x.name}:${x.items[0].periods.map((p) => p.period).join(',')}`)).toEqual(['김하늘:1', '이바다:2,3']);
    expect(r.unknownSlots.map((u) => u.period)).toEqual([4]);
  });
  it('조퇴: 고른 교시부터', () => {
    const r = attendRecipients({ kind: '조퇴', students: [{ id: '20101', name: '홍길동' }], dates: ['2026-12-15'], from: 3, row, tt: tt() });
    expect(r.list.map((x) => x.name)).toEqual(['이바다']);
    expect(r.list[0].items[0].periods.map((p) => p.period)).toEqual([3]);
  });
  it('주말·수업 없는 날은 noClass', () => {
    const r = attendRecipients({ kind: '결석', students: [{ id: '20101', name: '홍길동' }], dates: ['2026-12-13'], row, tt: tt() });
    expect(r.list).toHaveLength(0);
    expect(r.noClass).toHaveLength(1);
  });
  it('전출: 모든 수업·동아리 선생님', () => {
    const r = attendRecipients({ kind: '전출', students: [{ id: '20101', name: '홍길동' }], dates: ['2026-12-15'], tt: tt(), clubs: [{ id: '20101', name: '홍길동', club: '로봇', teachers: [{ name: '박구름' }] }] });
    expect(r.list.map((x) => x.name)).toEqual(['김하늘', '박구름', '이바다']);
  });
  it('전학: 전출과 같은 선생님, 문구는 전학', () => {
    const base = { students: [{ id: '20101', name: '홍길동' }], dates: ['2026-12-15'], tt: tt(), clubs: [{ id: '20101', name: '홍길동', club: '로봇', teachers: [{ name: '박구름' }] }] };
    const a = attendRecipients({ kind: '전학', ...base });
    const b = attendRecipients({ kind: '전출', ...base });
    expect(a.list.map((x) => x.name)).toEqual(b.list.map((x) => x.name));
    const h = attendHtml(a.list[0], { by: '2학년 1반', appName: '앱' });
    expect(h).toContain('<b>전학</b>합니다');
    expect(h).not.toContain('세특');
  });
  it('전출·전학 세특 부탁: 마감일과 그 선생님 과목이 붙고, 결석에는 붙지 않음', () => {
    const r = attendRecipients({ kind: '전출', students: [{ id: '20101', name: '홍길동' }], dates: ['2026-12-15'], tt: tt(), clubs: [{ id: '20101', name: '홍길동', club: '로봇', teachers: [{ name: '박구름' }] }] });
    const club = r.list.find((x) => x.name === '박구름')!;
    const h = attendHtml(club, { by: '2학년 1반', appName: '앱', setukDue: '2026-12-18' });
    expect(h).toContain('세특 작성 부탁');
    expect(h).toContain('홍길동 학생의 세특(로봇(동아리))');
    expect(h).toContain('12/18(금)까지');
    const ab = attendRecipients({ kind: '결석', students: [{ id: '20101', name: '홍길동' }], dates: ['2026-12-15'], row, tt: tt() });
    expect(attendHtml(ab.list[0], { by: '2학년 1반', appName: '앱', setukDue: '2026-12-18' })).not.toContain('세특');
  });
  it('채팅 문구: 사유는 적었을 때만, 개인정보 없음, 이름은 이스케이프', () => {
    const t = tt();
    t.byId['20101'].name = '<b>홍</b>';
    const r = attendRecipients({ kind: '조퇴', students: [{ id: '20101', name: '<b>홍</b>' }], dates: ['2026-12-15'], from: 2, row, tt: t });
    const h = attendHtml(r.list[0], { by: '2학년 1반', appName: '앱', from: 2 });
    expect(h).toContain('2교시부터 <b>조퇴</b>');
    expect(h).toContain('&lt;b&gt;홍');
    expect(h).not.toContain('사유');
    expect(attendHtml(r.list[0], { by: '2학년 1반', appName: '앱', reason: '병원' })).toContain('사유: 병원');
  });
  it('요일·평일 날짜', () => {
    expect(weekdayIndex('2026-12-14')).toBe(0);
    expect(weekdayIndex('2026-12-13')).toBe(-1);
    expect(weekdaysBetween('2026-12-11', '2026-12-15')).toEqual(['2026-12-11', '2026-12-14', '2026-12-15']);
    // 끝이 시작보다 앞이면 끝 = 시작(10회차: 예전처럼 뒤바꾸지 않음)
    expect(weekdaysBetween('2026-12-15', '2026-12-11')).toEqual(['2026-12-15']);
  });
});

describe('받는 선생님 계정 찾기(같은 이름 규칙)', () => {
  const teachers = [
    { id: '1', name: '김영수', displayName: '김영수(국어)', email: 'k1@s.kr' },
    { id: '2', name: '김영수', displayName: '김영수(수학)', email: 'k2@s.kr' },
    { id: '3', name: '이바다', email: 'b@s.kr' }
  ];
  const base = { teachers, hom: ['김영수'], names: ['김영수(국어)', '김영수(수학)', '이바다'], homerooms: [{ teacherName: '김영수(국어)', teacherEmail: 'k1@s.kr' }], links: [] };
  it('보통 이름은 하나', () => {
    expect(resolveTeacher('이바다', undefined, { ...base, allowShared: false }).list.map((t) => t.id)).toEqual(['3']);
  });
  it('이메일이 있으면 그 계정', () => {
    expect(resolveTeacher('누구', 'K2@s.kr', { ...base, allowShared: false }).list.map((t) => t.id)).toEqual(['2']);
  });
  it('괄호 이름은 담임 명단 이메일로', () => {
    const r = resolveTeacher('김영수(국어)', undefined, { ...base, allowShared: false });
    expect(r.state).toBe('ok');
    expect(r.list[0].id).toBe('1');
  });
  it('기본 이름만: 세특 같은 개인 일은 모름, 알림은 같은 이름 모두', () => {
    expect(resolveTeacher('김영수', undefined, { ...base, allowShared: false }).state).toBe('unknown');
    const sh = resolveTeacher('김영수', undefined, { ...base, allowShared: true });
    expect(sh.state).toBe('shared');
    expect(sh.list.map((t) => t.id).sort()).toEqual(['1', '2']);
  });
  it('없는 분은 missing', () => {
    expect(resolveTeacher('없는분', undefined, { ...base, allowShared: true }).state).toBe('missing');
  });
});
