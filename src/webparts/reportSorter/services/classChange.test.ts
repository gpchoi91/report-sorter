import { buildNotices, classSummary, noticeGroup, changeDates, nearestDate, noticeHtml, parseCover, parseDiff, remapDates, reminderHtml, remindFields, slotClass } from './classChange';
import { IScheduleGrid } from './schedule';

const today = new Date(2026, 11, 5); // 2026-12-05(토)

describe('classChange', () => {
  it('가까운 날짜', () => {
    expect(nearestDate(12, 1, today)).toBe('2026-12-01');
    expect(nearestDate(1, 5, today)).toBe('2027-01-05');
  });

  it('블록 수업은 반 수업이 아님', () => {
    expect(slotClass('105 국어')).toEqual({ grade: 1, cls: 5 });
    expect(slotClass('304 E_화작')).toBeUndefined();
  });

  it('보강수업 현황 읽기', () => {
    const rows = [
      ['임지예T 보강수업 현황'],
      ['날짜', '교시', '학반', '과목', '보강수업선생님'],
      ['12.7', '2', '102', '국어', '김철수'],
      [null, '3교시', '105', '국어', '박영희 선생님']
    ];
    const r = parseCover(rows, today)!;
    expect(r.absent).toBe('임지예');
    const cover = r.changes.filter((c) => c.kind === 'cover');
    expect(cover.map((c) => [c.date, c.period, c.teacher, c.grade, c.cls])).toEqual([
      ['2026-12-07', 2, '김철수', 1, 2],
      ['2026-12-07', 3, '박영희', 1, 5]
    ]);
    const hr = (g: number, c: number): string => `담임${g}${c}`;
    const ns = buildNotices(r.changes, hr);
    const names = ns.map((n) => n.name);
    expect(names).toEqual(expect.arrayContaining(['김철수', '박영희', '임지예', '담임12', '담임15']));
    const absent = ns.find((n) => n.name === '임지예')!;
    expect(noticeGroup(absent)).toBe('original');
    expect(noticeGroup(ns.find((n) => n.name === '김철수')!)).toBe('changed');
    expect(noticeGroup(ns.find((n) => n.name === '담임12')!)).toBe('homeroom');
    expect(absent.byDate['2026-12-07']).toHaveLength(2);
    // 담임에게는 결강 쪽(out)이 겹치지 않는다
    expect(ns.find((n) => n.name === '담임12')!.byDate['2026-12-07']).toEqual(['1학년 2반 2교시 · 임지예 선생님 → 김철수 선생님 보강']);
  });

  it('수업변경 시간표와 학기 시간표 비교', () => {
    const base: IScheduleGrid = {
      sheet: 't',
      title: '',
      kind: 'teacher',
      periods: 2,
      rows: [{ name: '김주은', slots: [{ day: 0, period: 1, text: '105 국어' }, { day: 1, period: 2, text: '102 국어' }] }]
    };
    const rows = [
      ['김주은', '월(7)', '화(8)', '수(9)', '목(10)', '금(11)'],
      ['1교시', '', '', '', '', ''],
      ['2교시', '', '102\n국어', '', '', '203 문학'],
      ['1-1', '월(7)', '화(8)', '수(9)', '목(10)', '금(11)'],
      ['1교시', 'x', '', '', '', '']
    ];
    const r = parseDiff(rows, base, today)!;
    expect(r.changes.map((c) => [c.date, c.period, c.kind])).toEqual([
      ['2026-12-07', 1, 'out'],
      ['2026-12-11', 2, 'in']
    ]);
    expect(changeDates(r.changes)).toEqual(['2026-12-07', '2026-12-11']);
    const moved = remapDates(r.changes, { '2026-12-07': '2026-12-08' });
    expect(moved[0].date).toBe('2026-12-08');
  });

  it('반 요약', () => {
    expect(classSummary([205, 102, 201, 105])).toBe('1학년 2반·5반, 2학년 1반·5반');
  });

  it('안내 문구에 앱 자동 발송·답장 불필요 안내', () => {
    const ns = buildNotices([{ date: '2026-12-07', period: 2, kind: 'cover', teacher: '김철수', other: '임지예', grade: 1, cls: 2 }], () => undefined);
    const html = noticeHtml(ns[0], '{이름} 선생님, 안녕하세요.', '문의: 김태완 선생님', '대진고 편의 기능');
    expect(html).toContain('김철수 선생님, 안녕하세요.');
    expect(html).toContain('12월 7일(월)');
    expect(html).toContain('📌 수업이 바뀌는 날과 반');
    expect(html).toContain('12월 7일(월) 1학년 2반');
    expect(reminderHtml(ns[0], '2026-12-07', '김태완')).toContain('1학년 2반 수업 변경이 있습니다');
    expect(html).toContain('대진고 편의 기능 앱에서 자동으로 보낸 안내');
    expect(html).toContain('답장하지 않으셔도 됩니다');
    expect(reminderHtml(ns[0], '2026-12-07', '김태완')).toContain('답장하지 않으셔도 됩니다');
    const f = remindFields(ns[0], 'a@b.c', '2026-12-07', '김태완');
    expect(f).toMatchObject({ NotifyDate: '2026-12-07', ToEmail: 'a@b.c', Sent: false });
  });
});
