import { DutyReminders, IRemindFields, IRemindItem, reconcileReminders, remindTitle } from './dutyRemind';
import { Graph } from './graph';
import { IAppConfig } from './config';

const T = (slot: string, before: number = 0, date: string = '2026-12-16'): string => remindTitle({ cc: false, kind: 'lunch', date, before, rest: slot });
const CC = (email: string, before: number = 0, date: string = '2026-12-16'): string => remindTitle({ cc: true, kind: 'lunch', date, before, rest: email });

let seq = 0;
const old = (title: string, to: string, notifyDate: string, extra: Partial<IRemindItem> = {}): IRemindItem => {
  const cc = title.indexOf('당번사본|') === 0;
  const parts = title.split('|');
  return { cc, kind: parts[1], date: parts[2], before: Number(parts[3]), rest: parts[4], id: `o${++seq}`, title, notifyDate, to, sent: false, ...extra };
};
const neu = (title: string, to: string, notifyDate: string): IRemindFields => ({ Title: title, NotifyDate: notifyDate, ToEmail: to, Message: 'm', Sent: false, Sender: '담당' });

describe('reconcileReminders(바뀐 선생님 몫만 바꿔 끼우기, D-3)', () => {
  it('바뀌지 않은 선생님 알림은 그대로 두고 바뀐 자리만 바꾼다', () => {
    const a = old(T('지도 1'), 'a@x', '2026-12-16');
    const b = old(T('지도 2'), 'B@x', '2026-12-16');
    const r = reconcileReminders([a, b], [neu(T('지도 1'), 'a@x', '2026-12-16'), neu(T('지도 2'), 'c@x', '2026-12-16')], '2026-12-15');
    expect(r.kept).toBe(1);
    expect(r.add.map((x) => x.ToEmail)).toEqual(['c@x']);
    expect(r.remove).toEqual([b.id]);
  });

  it('이메일 대소문자만 다르면 같은 분', () => {
    const a = old(T('지도 1'), 'A@X', '2026-12-16');
    const r = reconcileReminders([a], [neu(T('지도 1'), 'a@x', '2026-12-16')], '2026-12-15');
    expect(r).toEqual({ add: [], remove: [], kept: 1 });
  });

  it('오늘 보낼 차례인(아침 시각이 지난) 바뀌지 않은 알림은 지우지 않는다', () => {
    const a = old(T('지도 1'), 'a@x', '2026-12-14');
    const r = reconcileReminders([a], [neu(T('지도 1'), 'a@x', '2026-12-14')], '2026-12-15');
    expect(r).toEqual({ add: [], remove: [], kept: 1 });
  });

  it('오늘 알림의 선생님이 바뀌면 새 오늘 알림으로 바꿔 끼운다(지우기만 하지 않음)', () => {
    const a = old(T('지도 1'), 'a@x', '2026-12-14', { failed: '보내기 실패', tries: 1 });
    const r = reconcileReminders([a], [neu(T('지도 1'), 'c@x', '2026-12-14')], '2026-12-15');
    expect(r.add.map((x) => x.ToEmail)).toEqual(['c@x']);
    expect(r.remove).toEqual([a.id]);
  });

  it('새 계획에서 빠진 오늘 알림(바꿔 끼울 것 없음)은 남긴다', () => {
    const a = old(T('지도 1'), 'a@x', '2026-12-14');
    const r = reconcileReminders([a], [], '2026-12-15');
    expect(r).toEqual({ add: [], remove: [], kept: 0 });
  });

  it('오늘 걸린 옛 알림이 없으면 아침 시각이 지난 오늘 알림은 새로 걸지 않는다', () => {
    const r = reconcileReminders([], [neu(T('지도 1'), 'a@x', '2026-12-14'), neu(T('지도 1', 1), 'a@x', '2026-12-15')], '2026-12-15');
    expect(r.add.map((x) => x.NotifyDate)).toEqual(['2026-12-15']);
  });

  it('앞으로의 알림 중 당번이 없어진 자리는 지운다', () => {
    const a = old(T('지도 3'), 'a@x', '2026-12-16');
    expect(reconcileReminders([a], [], '2026-12-15').remove).toEqual([a.id]);
  });

  it('담당자 사본은 내용이 바뀌었으니 늘 바꿔 끼운다', () => {
    const c = old(CC('m@x'), 'm@x', '2026-12-16');
    const r = reconcileReminders([c], [neu(CC('m@x'), 'm@x', '2026-12-16')], '2026-12-15');
    expect(r.add.length).toBe(1);
    expect(r.remove).toEqual([c.id]);
  });

  it('보낸 알림은 손대지 않는다', () => {
    const a = old(T('지도 1'), 'a@x', '2026-12-16', { sent: true });
    const r = reconcileReminders([a], [neu(T('지도 1'), 'c@x', '2026-12-16')], '2026-12-15');
    expect(r.remove).toEqual([]);
    expect(r.add.length).toBe(1);
  });
});

describe('DutyReminders.replace(새 알림을 먼저 걸고 옛 알림을 지움, D-3·D-14)', () => {
  const make = (o: { failAddAt?: number; deleteStatus?: { [id: string]: number } } = {}): { r: DutyReminders; log: string[] } => {
    const log: string[] = [];
    let adds = 0;
    const g = {
      addListItem: async (_s: string, _l: string, f: { Title: string }) => {
        if (o.failAddAt !== undefined && adds === o.failAddAt) throw new Error('throttled');
        adds++;
        log.push(`add ${f.Title}`);
      },
      call: async (method: string, path: string) => {
        const id = path.split('/').pop()!;
        const st = o.deleteStatus && o.deleteStatus[id];
        if (st) throw Object.assign(new Error(`HTTP ${st}`), { status: st });
        log.push(`${method} ${id}`);
        return {};
      }
    };
    const r = new DutyReminders(g as unknown as Graph, {} as IAppConfig);
    (r as unknown as { ref: Promise<unknown> }).ref = Promise.resolve({ siteId: 's', listId: 'l', webUrl: '' });
    return { r, log };
  };

  it('모두 더한 뒤에 지운다', async () => {
    const { r, log } = make();
    const res = await r.replace([neu('A', 'a@x', '2026-12-15'), neu('B', 'b@x', '2026-12-15')], ['1', '2']);
    expect(res).toEqual({ added: 2, removed: 2 });
    expect(log).toEqual(['add A', 'add B', 'DELETE 1', 'DELETE 2']);
  });

  it('더하다 멈추면 옛 알림은 하나도 지우지 않고 건수를 알린다', async () => {
    const { r, log } = make({ failAddAt: 1 });
    await expect(r.replace([neu('A', 'a@x', '2026-12-15'), neu('B', 'b@x', '2026-12-15')], ['1'])).rejects.toThrow('2건 중 1건');
    expect(log).toEqual(['add A']);
  });

  it('이미 없는 옛 알림(404)은 지운 것으로 보고, 다른 실패는 알린다', async () => {
    const ok = make({ deleteStatus: { '1': 404 } });
    await expect(ok.r.replace([], ['1', '2'])).resolves.toEqual({ added: 0, removed: 2 });
    const bad = make({ deleteStatus: { '2': 500 } });
    await expect(bad.r.replace([neu('A', 'a@x', '2026-12-15')], ['1', '2'])).rejects.toThrow('옛 알림 1건');
  });
});
