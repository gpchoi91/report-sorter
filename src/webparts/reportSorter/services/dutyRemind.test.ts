import { DutyReminders, IRemindFields, IRemindItem, alreadySent, firstNotifyDay, planReminders, reconcileReminders, remindTitle, replaceText } from './dutyRemind';
import { DUTY_KINDS } from './duty';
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

describe('DutyReminders.replace(새 알림을 먼저 걸고 옛 알림을 지움, D-3·D-14·R1U-2)', () => {
  const make = (o: { failAddAt?: number; deleteStatus?: { [id: string]: number }; noId?: boolean } = {}): { r: DutyReminders; log: string[] } => {
    const log: string[] = [];
    let adds = 0;
    const g = {
      call: async (method: string, path: string, body?: { fields: { Title: string } }) => {
        if (method === 'POST') {
          if (o.failAddAt !== undefined && adds === o.failAddAt) throw new Error('throttled');
          adds++;
          log.push(`add ${body!.fields.Title}`);
          return o.noId ? {} : { id: `n${adds}` };
        }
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
    expect(res).toMatchObject({ added: 2, removed: 2, total: 2, stopped: false, leftover: 0, failedRemove: 0 });
    expect(log).toEqual(['add A', 'add B', 'DELETE 1', 'DELETE 2']);
    expect(replaceText(res, '').level).toBe('ok');
  });

  it('더하다 멈추면 옛 알림은 하나도 지우지 않고, 이번에 건 새 알림은 되돌린다(두 번 가지 않게)', async () => {
    const { r, log } = make({ failAddAt: 1 });
    const res = await r.replace([neu('A', 'a@x', '2026-12-15'), neu('B', 'b@x', '2026-12-15')], ['1']);
    expect(res).toMatchObject({ added: 0, removed: 0, stopped: true, leftover: 0 });
    expect(log).toEqual(['add A', 'DELETE n1']);
    const t = replaceText(res, '다시 해 주세요.');
    expect(t.level).toBe('err');
    expect(t.text).toContain('옛 알림은 그대로');
    expect(t.text).not.toContain('Error');
  });

  it('되돌리지 못한 새 알림이 있으면 두 번 갈 수 있다고 주의로 알린다', async () => {
    const { r } = make({ failAddAt: 1, deleteStatus: { n1: 500 } });
    const res = await r.replace([neu('A', 'a@x', '2026-12-15'), neu('B', 'b@x', '2026-12-15')], ['1']);
    expect(res).toMatchObject({ stopped: true, leftover: 1, added: 1 });
    const t = replaceText(res, '');
    expect(t.level).toBe('warn');
    expect(t.text).toContain('두 번 갈 수');
  });

  it('번호를 모르는 새 알림은 되돌리지 못한 것으로 센다', async () => {
    const { r } = make({ failAddAt: 1, noId: true });
    const res = await r.replace([neu('A', 'a@x', '2026-12-15'), neu('B', 'b@x', '2026-12-15')], []);
    expect(res.leftover).toBe(1);
  });

  it('이미 없는 옛 알림(404)은 지운 것으로 보고, 다른 실패는 주의로 알린다', async () => {
    const ok = make({ deleteStatus: { '1': 404 } });
    await expect(ok.r.replace([], ['1', '2'])).resolves.toMatchObject({ added: 0, removed: 2, failedRemove: 0 });
    const bad = make({ deleteStatus: { '2': 500 } });
    const res = await bad.r.replace([neu('A', 'a@x', '2026-12-15')], ['1', '2']);
    expect(res).toMatchObject({ added: 1, removed: 1, failedRemove: 1, stopped: false });
    const t = replaceText(res, '');
    expect(t.level).toBe('warn');
    expect(t.text).toContain('옛 알림 1건');
  });
});

describe('firstNotifyDay(오늘 알림을 걸 수 있는 시각, D-18)', () => {
  const at = (h: number, m: number): Date => new Date(2026, 11, 14, h, m);
  it('아침 7시 20분이 지나도 저녁 6시 40분 전이면 오늘부터', () => {
    expect(firstNotifyDay('2026-12-14', at(7, 25))).toBe('2026-12-14');
    expect(firstNotifyDay('2026-12-14', at(18, 39))).toBe('2026-12-14');
  });
  it('저녁 6시 40분부터는 내일부터', () => {
    expect(firstNotifyDay('2026-12-14', at(18, 40))).toBe('2026-12-15');
  });
});

describe('이미 보낸 알림 다시 걸지 않기(D-18)', () => {
  it('alreadySent: 같은 제목·받는 분·알림 날이고 보낸 것만', () => {
    const f = neu(T('지도 1'), 'a@x', '2026-12-14');
    expect(alreadySent(f, [old(T('지도 1'), 'A@X', '2026-12-14T00:00:00Z', { sent: true })])).toBe(true);
    expect(alreadySent(f, [old(T('지도 1'), 'a@x', '2026-12-14', { sent: false })])).toBe(false);
    expect(alreadySent(f, [old(T('지도 1'), 'b@x', '2026-12-14', { sent: true })])).toBe(false);
  });
  it('reconcile: 오늘 이미 간 바뀌지 않은 분 알림은 다시 걸지 않고, 바뀐 분은 새로 건다', () => {
    const a = old(T('지도 1'), 'a@x', '2026-12-14', { sent: true });
    const b = old(T('지도 2'), 'b@x', '2026-12-14', { sent: true });
    const r = reconcileReminders([a, b], [neu(T('지도 1'), 'a@x', '2026-12-14'), neu(T('지도 2'), 'c@x', '2026-12-14')], '2026-12-14');
    expect(r.add.map((x) => x.ToEmail)).toEqual(['c@x']);
    expect(r.remove).toEqual([]);
    expect(r.kept).toBe(1);
  });
});

describe('planReminders(쉬는 날·주말 당번, D-17)', () => {
  const kind = DUTY_KINDS[0];
  const base = {
    kind,
    befores: [0],
    cc: [],
    sender: '담당',
    html: (): string => 'h',
    ccHtml: (): string => 'c'
  };
  const entry = { name: '가나', slot: '자리 1', email: 'a@x', desc: '' };
  it('당번 날이 쉬는 날이면 걸지 않고 그 날을 알린다', () => {
    const p = planReminders({ ...base, today: '2026-12-14', days: [{ date: '2026-12-25', entries: [entry] }, { date: '2026-12-16', entries: [entry] }] });
    expect(p.offDays).toEqual(['2026-12-25']);
    expect(p.items.map((x) => x.NotifyDate)).toEqual(['2026-12-16']);
  });
  it('담당자가 정한 쉬는 날도 건너뛴다', () => {
    const p = planReminders({ ...base, today: '2026-12-14', off: (d) => d === '2026-12-16', days: [{ date: '2026-12-16', entries: [entry] }] });
    expect(p.offDays).toEqual(['2026-12-16']);
    expect(p.items).toEqual([]);
  });
  it('주말 당번(쉬는 날 아님)의 당일 알림은 앞 평일 아침으로', () => {
    // 토요일 2026-12-19를 등교일로 본다(off가 false)
    const p = planReminders({ ...base, today: '2026-12-14', off: () => false, days: [{ date: '2026-12-19', entries: [entry] }] });
    expect(p.items.map((x) => x.NotifyDate)).toEqual(['2026-12-18']);
    expect(p.items[0].Title).toBe(remindTitle({ cc: false, kind: kind.key, date: '2026-12-19', before: 0, rest: '자리 1' }));
  });
});
