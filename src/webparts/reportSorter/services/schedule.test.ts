import { parseClassSlot, parseGrid, parseTeacherSlot, roomToClass } from './schedule';

const rows = [
  ['2026학년도 2학기 교사시간표 (확정) — 교사별 주간 시간표'],
  ['설명'],
  [],
  ['교사', '월', null, '화', null],
  [null, '1교시', '2교시', '1교시', '2교시'],
  ['김곤선', '209 화언', null, null, '304 E_화작'],
  ['인선희', null, '302 논술', '1학년 체육관 체육', null],
  [],
  ['합계']
];

describe('schedule', () => {
  it('격자 읽기', () => {
    const g = parseGrid('t', rows)!;
    expect(g.kind).toBe('teacher');
    expect(g.periods).toBe(2);
    expect(g.rows.map((r) => r.name)).toEqual(['김곤선', '인선희']);
    expect(g.rows[0].slots).toEqual([
      { day: 0, period: 1, text: '209 화언' },
      { day: 1, period: 2, text: '304 E_화작' }
    ]);
    expect(g.title).toContain('교사시간표');
  });
  it('칸 나누기', () => {
    expect(parseTeacherSlot('304 E_화작')).toEqual({ room: '304', block: 'E', subject: '화작' });
    expect(parseTeacherSlot('논술')).toEqual({ room: undefined, subject: '논술' });
    expect(parseClassSlot('D_한탐 남은님')).toEqual({ teacher: '남은님', block: 'D', subject: '한탐' });
    expect(parseClassSlot('자율')).toEqual({ subject: '자율' });
  });
  it('강의실 → 반', () => {
    expect(roomToClass('209', ['2학년 9반'])).toBe('2학년 9반');
    expect(roomToClass('311', ['2학년 9반'])).toBeUndefined();
  });
});
