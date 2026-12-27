import { busyBySlot, freeTeachers, parseClassSlot, parseGrid, parseSchedule, parseTeacherSlot, roomToClass } from './schedule';

const rows = [
  ['2026학년도 2학기 교사시간표 (확정) — 교사별 주간 시간표'],
  ['설명'],
  [],
  ['교사', '월', null, '화', null],
  [null, '1교시', '2교시', '1교시', '2교시'],
  ['김바상', '209 화언', null, null, '304 E_화작'],
  ['인마온', null, '302 논술', '1학년 체육관 체육', null],
  [],
  ['합계']
];

describe('schedule', () => {
  it('격자 읽기', () => {
    const g = parseGrid('t', rows)!;
    expect(g.kind).toBe('teacher');
    expect(g.periods).toBe(2);
    expect(g.rows.map((r) => r.name)).toEqual(['김바상', '인마온']);
    expect(g.rows[0].slots).toEqual([
      { day: 0, period: 1, text: '209 화언' },
      { day: 1, period: 2, text: '304 E_화작' }
    ]);
    expect(g.title).toContain('교사시간표');
  });
  it('칸 나누기', () => {
    expect(parseTeacherSlot('304 E_화작')).toEqual({ room: '304', block: 'E', subject: '화작' });
    expect(parseTeacherSlot('논술')).toEqual({ room: undefined, subject: '논술' });
    expect(parseTeacherSlot('1학년 체육관 체육')).toEqual({ room: '1학년', subject: '체육관 체육' });
    expect(parseTeacherSlot('E_화작')).toEqual({ room: undefined, block: 'E', subject: '화작' });
    expect(parseClassSlot('D_한탐 남하상')).toEqual({ teacher: '남하상', block: 'D', subject: '한탐' });
    expect(parseClassSlot('자율')).toEqual({ subject: '자율' });
  });
  it('강의실 이름에 숫자가 없거나 낱말이 둘이어도 묶음 글자 앞은 강의실로 읽는다', () => {
    expect(parseTeacherSlot('물리실 A_역학')).toEqual({ room: '물리실', block: 'A', subject: '역학' });
    expect(parseTeacherSlot('2학년 체육관 A_스포')).toEqual({ room: '2학년 체육관', block: 'A', subject: '스포' });
    expect(parseTeacherSlot('과학실1 A/B_화학')).toEqual({ room: '과학실1', block: 'A/B', subject: '화학' });
  });
  it('강의실 → 반', () => {
    expect(roomToClass('209', ['2학년 9반'])).toBe('2학년 9반');
    expect(roomToClass('311', ['2학년 9반'])).toBeUndefined();
  });
  it('빈 시간 찾기', () => {
    const g = parseGrid('t', rows)!;
    const b = busyBySlot(g, ['김바상', '인마온']);
    expect(b.length).toBe(10); // 5일 × 2교시
    expect(b.find((x) => x.day === 0 && x.period === 1)!.busy).toEqual(['김바상']);
    expect(b.find((x) => x.day === 2 && x.period === 1)!.busy).toEqual([]);
  });
  it('보강 가능한 선생님', () => {
    const g = parseGrid('t', rows)!;
    // 월 2교시: 김바상은 비고 인마온는 수업
    const f = freeTeachers(g, 0, 2);
    expect(f.map((t) => t.name)).toEqual(['김바상']);
    expect(f[0]).toEqual({ name: '김바상', dayCount: 1, weekCount: 2, before: true, after: false });
    // 화 1교시: 인마온 수업, 김바상 빔
    expect(freeTeachers(g, 1, 1).map((t) => t.name)).toEqual(['김바상']);
    // 수 1교시: 둘 다 빔, 그날 수업 수가 같으면 주당 수업 적은 순
    expect(freeTeachers(g, 2, 1).map((t) => t.name)).toEqual(['김바상', '인마온']);
  });
});

describe('숨긴 시간표 시트(R5F-3)', () => {
  const grid = (kind: string, name: string): string[][] => [[kind, '월', ''], ['', '1교시', '2교시'], [name, '국어', '수학']];
  it('보이는 시트를 먼저 쓰고, 그 종류가 숨긴 시트에만 있으면 숨긴 것도 읽는다', () => {
    const s = parseSchedule([
      { name: '1학기', rows: grid('교사', '가나다'), hidden: true },
      { name: '2학기', rows: grid('교사', '라마바') },
      { name: '학급', rows: grid('학급', '1-1'), hidden: true }
    ]);
    expect(s.teacher!.sheet).toBe('2학기');
    expect(s.cls!.sheet).toBe('학급');
    // 숨긴 시트는 '같은 종류의 시트가 더 있습니다' 안내에도 넣지 않는다
    expect(s.skipped).toBeUndefined();
  });
});
