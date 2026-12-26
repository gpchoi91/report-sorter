import { FALLBACK_NOTE, eventsInRange, loadCalendarEvents, parseIcs, setDirectCalendar, storedEvents, weekEventsOf } from './schoolCal';

const ICS = [
  'BEGIN:VCALENDAR',
  'BEGIN:VEVENT',
  'SUMMARY:동아리9(1\\,2)',
  'DTSTART;VALUE=DATE:20260826',
  'DTEND;VALUE=DATE:20260827',
  'UID:abc',
  ' def',
  'END:VEVENT',
  'BEGIN:VEVENT',
  'SUMMARY:2학기 기말고사',
  'DTSTART;VALUE=DATE:20261207',
  'DTEND;VALUE=DATE:20261210',
  'END:VEVENT',
  'BEGIN:VEVENT',
  'SUMMARY:교직원 회의',
  'DTSTART;TZID=Korea Standard Time:20261209T153000',
  'DTEND;TZID=Korea Standard Time:20261209T163000',
  'END:VEVENT',
  'END:VCALENDAR'
].join('\r\n');

describe('schoolCal', () => {
  it('하루 종일·여러 날·시간 일정', () => {
    const ev = parseIcs(ICS);
    expect(ev[0]).toEqual({ start: '2026-08-26', end: '2026-08-26', name: '동아리9(1,2)' });
    expect(ev[1]).toEqual({ start: '2026-12-07', end: '2026-12-09', name: '2학기 기말고사' });
    expect(ev[2]).toEqual({ start: '2026-12-09', end: '2026-12-09', name: '교직원 회의' });
  });
  it('기간 안 날짜별로 편다', () => {
    const m = eventsInRange(parseIcs(ICS), '2026-12-07', '2026-12-11');
    expect(Object.keys(m).sort()).toEqual(['2026-12-07', '2026-12-08', '2026-12-09']);
    expect(m['2026-12-09']).toEqual(['2학기 기말고사', '교직원 회의']);
  });
  it('Power Automate가 저장한 Outlook 일정', () => {
    const ev = storedEvents({ value: [{ subject: '기말고사(1,2)', start: '2026-12-10T00:00:00.0000000', end: '2026-12-11T00:00:00.0000000', isAllDay: true }] });
    expect(ev).toEqual([{ start: '2026-12-10', end: '2026-12-10', name: '기말고사(1,2)' }]);
    expect(storedEvents({ value: [{ subject: '아침 회의', start: '2026-12-08T23:30:00.0000000', end: '2026-12-09T00:30:00.0000000', isAllDay: false }] })).toEqual([
      { start: '2026-12-09', end: '2026-12-09', name: '아침 회의' }
    ]);
  });
});

describe('주간 계획에 넣을 학사일정(DUT-4)', () => {
  const day = { '2026-12-24': { date: '2026-12-24', name: '방학식, 대청소', off: false } };
  it('날짜마다 이름을 나누고, 못 읽은 것이 있으면 읽은 것만 주고 ok=false', () => {
    const events = { '2026-12-24': ['방학식', '대청소'] };
    expect(weekEventsOf({ ev: day, warn: [] })).toEqual({ events, ok: true });
    // 예비 자료로 대신한 것은 읽은 것
    expect(weekEventsOf({ ev: day, warn: [FALLBACK_NOTE], calUnread: false }).ok).toBe(true);
    expect(weekEventsOf({ ev: day, warn: ['NEIS에 연결하지 못했습니다.'] })).toEqual({ events, ok: false });
    expect(weekEventsOf({ ev: {}, warn: [], calUnread: true })).toEqual({ events: {}, ok: false });
  });
  it('실제 읽기: 학사력을 바로도 예비로도 못 읽으면(던지지 않음) ok=false', async () => {
    setDirectCalendar('k', async () => Promise.reject(new Error('권한 없음')));
    try {
      const r = await loadCalendarEvents(undefined, undefined, '2026-12-21', '2026-12-25');
      expect(weekEventsOf(r)).toEqual({ events: {}, ok: false });
    } finally {
      setDirectCalendar('', undefined);
    }
  });
});
