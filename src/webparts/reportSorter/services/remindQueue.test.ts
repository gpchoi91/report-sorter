import { toQueued } from './remindQueue';

describe('예약된 당일 알림', () => {
  it('당번·보낸 알림은 빼고 날짜·이름 순', () => {
    const q = toQueued([
      { id: '1', fields: { Title: '이영희 2026-12-08', NotifyDate: '2026-12-08', ToEmail: 'lee@x', Message: '<b>⏰ 오늘</b><br>· 3교시 국어<br><i>※ 꼬리</i>', Sender: '최기쁨' } },
      { id: '2', fields: { Title: '김철수 2026-12-07', NotifyDate: '2026-12-07', ToEmail: 'kim@x', Message: '· 1교시', Sender: '최기쁨' } },
      { id: '3', fields: { Title: '당번|lunch|2026-12-07|1|지도 1', NotifyDate: '2026-12-07', ToEmail: 'a@x' } },
      { id: '4', fields: { Title: '박민수 2026-12-07', NotifyDate: '2026-12-07', ToEmail: 'park@x', Sent: true } }
    ]);
    expect(q.map((x) => [x.id, x.name, x.date])).toEqual([
      ['2', '김철수', '2026-12-07'],
      ['1', '이영희', '2026-12-08']
    ]);
    expect(q[1].lines).toEqual(['3교시 국어']);
  });
});
