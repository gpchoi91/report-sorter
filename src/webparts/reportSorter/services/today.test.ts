import * as fs from 'fs';
import * as path from 'path';
import { htmlToText, isChangeTitle, myRow, noticeLines, offEventName, slotsOn, targetDay } from './today';
import { IScheduleGrid } from './schedule';

describe('오늘 한눈에', () => {
  it('주말이면 다음 월요일', () => {
    expect(targetDay(new Date(2026, 11, 7, 9))).toEqual({ date: '2026-12-07', day: 0, ahead: false });
    expect(targetDay(new Date(2026, 11, 11, 9))).toEqual({ date: '2026-12-11', day: 4, ahead: false });
    expect(targetDay(new Date(2026, 11, 12, 9))).toEqual({ date: '2026-12-14', day: 0, ahead: true });
    expect(targetDay(new Date(2026, 11, 13, 9))).toEqual({ date: '2026-12-14', day: 0, ahead: true });
  });
  it('내 줄과 그날 수업', () => {
    const g: IScheduleGrid = {
      sheet: 's',
      title: 't',
      kind: 'teacher',
      periods: 7,
      rows: [
        { name: '김철수(국어)', slots: [{ day: 0, period: 3, text: '209 국어' }, { day: 0, period: 1, text: '105 국어' }, { day: 1, period: 2, text: '301 국어' }] },
        { name: '이영희', slots: [] }
      ]
    };
    const r = myRow(g, '김철수');
    expect(r && r.name).toBe('김철수(국어)');
    expect(slotsOn(r, 0).map((s) => s.period)).toEqual([1, 3]);
    expect(myRow(g, '박민수')).toBeUndefined();
  });
  it('HTML을 글로', () => {
    expect(htmlToText('<p><b>안내</b></p><p>1교시 &amp; 2교시<br>바뀜</p>')).toBe('안내\n1교시 & 2교시\n바뀜');
  });
  it('당일 알림에서 바뀐 수업 줄만', () => {
    const t = htmlToText('<b>⏰ 오늘(12/7) 2-3 수업 변경이 있습니다</b><br>· 3교시 2-3 국어 → 수학(이영희)<br>· 5교시 보강<br><br><i>※ 김철수 선생님이 보낸 안내</i>');
    expect(noticeLines(t)).toEqual(['3교시 2-3 국어 → 수학(이영희)', '5교시 보강']);
    expect(noticeLines('안내\n※ 꼬리말')).toEqual(['안내']);
  });
});

describe('오늘 한눈에 점검(DUT-11·12)', () => {
  it('DUT-11 바뀐 수업에는 수업 변경 알림만(당번·감독·연수증 독촉·한눈에 글은 뺌)', () => {
    expect(['가나다 2026-12-24', '당번|lunch|2026-12-24', '감독|a', '연수|tr1|a@x.kr', '한눈에|a@x.kr|2026-12-24', undefined].map(isChangeTitle)).toEqual([true, false, false, false, false, true]);
    // 아침 채팅도 같은 함수로 가린다
    expect(fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/services/todayDigest.ts'), 'utf8')).toContain('=== email && isChangeTitle(x.fields.Title)');
  });
  it('DUT-12 학사일정에 휴업일로 든 날만 그 이름', () => {
    const ev = [
      { date: '2026-12-28', name: '재량휴업일', off: true },
      { date: '2026-12-29', name: '방학식', off: false }
    ];
    expect(offEventName(ev, '2026-12-28')).toBe('재량휴업일');
    expect(offEventName(ev, '2026-12-29')).toBeUndefined();
    expect(offEventName(ev, '2026-12-30')).toBeUndefined();
  });
});
