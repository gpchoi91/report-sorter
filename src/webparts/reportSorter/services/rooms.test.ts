import { mondayOf, periodsOf, repeatDates, slotKey, splitSlot } from './rooms';

describe('특별실 예약', () => {
  it('그 주 월요일', () => {
    expect(mondayOf('2026-12-07')).toBe('2026-12-07');
    expect(mondayOf('2026-12-11')).toBe('2026-12-07');
    expect(mondayOf('2026-12-13')).toBe('2026-12-07');
    expect(mondayOf('2027-01-01')).toBe('2026-12-28');
  });
  it('칸 열쇠', () => {
    expect(slotKey('2026-12-08', 3)).toBe('2026-12-08|3');
    expect(splitSlot('2026-12-08|3')).toEqual({ date: '2026-12-08', period: 3 });
  });
  it('매주 반복', () => {
    expect(repeatDates('2026-12-08', 3)).toEqual(['2026-12-08', '2026-12-15', '2026-12-22']);
    expect(repeatDates('2026-12-08', 0)).toEqual(['2026-12-08']);
  });
  it('교시 수 기본값과 범위', () => {
    expect(periodsOf(undefined)).toBe(7);
    expect(periodsOf({ list: [], periods: 9 })).toBe(9);
    expect(periodsOf({ list: [], periods: 40 })).toBe(10);
  });
});
