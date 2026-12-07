import { cleanDishes, eventsFromRows, mealsFromRows, parseNeis } from './neis';

describe('neis', () => {
  it('INFO-200은 빈 결과', () => {
    expect(parseNeis({ RESULT: { CODE: 'INFO-200', MESSAGE: '해당하는 데이터가 없습니다.' } }, 'SchoolSchedule').rows).toEqual([]);
  });
  it('인증키 오류는 알기 쉬운 말', () => {
    expect(() => parseNeis({ RESULT: { CODE: 'ERROR-290' } }, 'SchoolSchedule')).toThrow(/인증키/);
  });
  it('head·row 읽기', () => {
    const r = parseNeis(
      { SchoolSchedule: [{ head: [{ list_total_count: 2 }, { RESULT: { CODE: 'INFO-000' } }] }, { row: [{ AA_YMD: '20261225' }, { AA_YMD: '20261226' }] }] },
      'SchoolSchedule'
    );
    expect(r.total).toBe(2);
    expect(r.rows.length).toBe(2);
  });
  it('메뉴에서 알레르기 번호를 뗀다', () => {
    expect(cleanDishes('찹쌀밥<br/>쇠고기미역국 (5.6.16.)<br/>배추김치9.13.<br/>우유 2')).toEqual(['찹쌀밥', '쇠고기미역국', '배추김치', '우유 2']);
  });
  it('휴업일·공휴일만 당번 없는 날', () => {
    const ev = eventsFromRows([
      { AA_YMD: '20261225', EVENT_NM: '성탄절', SBTR_DD_SC_NM: '공휴일' },
      { AA_YMD: '20261210', EVENT_NM: '기말고사', SBTR_DD_SC_NM: '해당없음' },
      { AA_YMD: '20261210', EVENT_NM: '학부모 상담', SBTR_DD_SC_NM: '해당없음' },
      { AA_YMD: '20261212', EVENT_NM: '토요휴업일', SBTR_DD_SC_NM: '휴업일' }
    ]);
    expect(ev['2026-12-25'].off).toBe(true);
    expect(ev['2026-12-10']).toEqual({ date: '2026-12-10', name: '기말고사, 학부모 상담', off: false });
    expect(ev['2026-12-12']).toBeUndefined();
  });
  it('급식은 조·중·석 순서', () => {
    const m = mealsFromRows([
      { MLSV_YMD: '20261207', MMEAL_SC_NM: '석식', DDISH_NM: '밥' },
      { MLSV_YMD: '20261207', MMEAL_SC_NM: '중식', DDISH_NM: '국수', CAL_INFO: '700 Kcal' }
    ]);
    expect(m['2026-12-07'].map((x) => x.kind)).toEqual(['중식', '석식']);
  });
});
