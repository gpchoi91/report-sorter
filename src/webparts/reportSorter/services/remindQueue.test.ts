import { RemindQueue, toQueued } from './remindQueue';
import { Graph } from './graph';
import { IAppConfig } from './config';

describe('예약된 당일 알림', () => {
  it('당번·보낸 알림은 빼고 날짜·이름 순', () => {
    const q = toQueued([
      { id: '1', fields: { Title: '이영희 2026-12-08', NotifyDate: '2026-12-08', ToEmail: 'lee@x', Message: '<b>⏰ 오늘</b><br>· 3교시 국어<br><i>※ 꼬리</i>', Sender: '최나상' } },
      { id: '2', fields: { Title: '김철수 2026-12-07', NotifyDate: '2026-12-07', ToEmail: 'kim@x', Message: '· 1교시', Sender: '최나상' } },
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

describe('[2회차] 날짜로 거르지 못하면 전체를 읽고 알린다(D-37)', () => {
  const make = (filterFails: boolean): { q: RemindQueue; urls: string[] } => {
    const urls: string[] = [];
    const g = {
      call: async (_m: string, url: string) => {
        urls.push(url);
        if (filterFails && url.indexOf('$filter') >= 0) throw new Error('HTTP 400');
        return { value: [{ id: '1', fields: { Title: '이영희 2026-12-15', NotifyDate: '2026-12-15', ToEmail: 'lee@x', Message: '· 1교시' } }] };
      }
    };
    const q = new RemindQueue(g as unknown as Graph, {} as IAppConfig);
    (q as unknown as { ref: unknown }).ref = { siteId: 's', listId: 'l', webUrl: '' };
    return { q, urls };
  };
  it('거르기가 되면 readAll = false', async () => {
    const { q } = make(false);
    expect((await q.pending('2026-12-14')).length).toBe(1);
    expect(q.readAll).toBe(false);
  });
  it('거르기가 안 되면 전체를 읽고 readAll = true', async () => {
    const { q, urls } = make(true);
    expect((await q.pending('2026-12-14')).length).toBe(1);
    expect(q.readAll).toBe(true);
    expect(urls[1].indexOf('$filter')).toBe(-1);
  });
});
