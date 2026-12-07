import { eventsInRange, parseIcs, storedEvents } from './schoolCal';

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
