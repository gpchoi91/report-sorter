import { DutyReminders, IRemindFields, IRemindItem, alreadySent, duplicateReminders, firstNotifyDay, planReminders, reconcileReminders, remindTitle, replaceText, staleReminders } from './dutyRemind';
import { DUTY_KINDS, copyHtml, dutyWhen, noticeHtml } from './duty';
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
  it('아침 7시 20분이 지나도 밤 11시 40분 전이면 오늘부터(10회차: 흐름 0~23시)', () => {
    expect(firstNotifyDay('2026-12-14', at(7, 25))).toBe('2026-12-14');
    expect(firstNotifyDay('2026-12-14', at(18, 40))).toBe('2026-12-14');
    expect(firstNotifyDay('2026-12-14', at(23, 39))).toBe('2026-12-14');
  });
  it('밤 11시 40분부터는 내일부터', () => {
    expect(firstNotifyDay('2026-12-14', at(23, 40))).toBe('2026-12-15');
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
  it('10회차: 주말 당번(쉬는 날 아님)의 당일 알림은 그날(토) 아침에(흐름이 매일 돎, 앞 평일로 당기지 않음)', () => {
    // 토요일 2026-12-19를 등교일로 본다(off가 false)
    const p = planReminders({ ...base, today: '2026-12-14', off: () => false, days: [{ date: '2026-12-19', entries: [entry] }] });
    expect(p.items.map((x) => x.NotifyDate)).toEqual(['2026-12-19']);
    expect(p.items[0].Title).toBe(remindTitle({ cc: false, kind: kind.key, date: '2026-12-19', before: 0, rest: '자리 1' }));
  });
});

describe('[3회차→10회차] 주말 당번 당일 알림 문구(R2F-4, 10회차부터 그날 아침)', () => {
  const kind = DUTY_KINDS[0];
  const entry = { name: '가나', slot: '자리 1', email: 'a@x', desc: '' };
  const html = (e: { name: string; slot: string; desc?: string }, date: string, before: number, notifyDate: string): string =>
    noticeHtml({ kind, name: e.name, duties: [{ date, slot: e.slot, desc: e.desc }], notice: '', by: '담당', appName: '앱', before, notifyDate });
  const ccHtml = (date: string, before: number, entries: { slot: string; name: string }[], notifyDate: string): string =>
    copyHtml({ kind, date, entries, notice: '', before, appName: '앱', notifyDate });
  const plan = (befores: number[], off: (d: string) => boolean = () => false): ReturnType<typeof planReminders> =>
    planReminders({ kind, befores, cc: [{ name: '담당', email: 'm@x' }], sender: '담당', today: '2026-12-14', off, html, ccHtml, days: [{ date: '2026-12-19', entries: [entry] }] });

  it('토요일 당번 당일 알림은 토요일 아침에 "오늘"로 간다(제목은 예전 그대로 before=0)', () => {
    const p = plan([0]);
    const t = p.items.find((x) => !x.Title.startsWith('당번사본'))!;
    const c = p.items.find((x) => x.Title.startsWith('당번사본'))!;
    expect(t.NotifyDate).toBe('2026-12-19');
    expect(c.NotifyDate).toBe('2026-12-19');
    expect(t.Title).toBe('당번|' + kind.key + '|2026-12-19|0|자리 1');
    expect(t.Message).toContain('오늘');
    expect(t.Message).not.toContain('내일(토)');
    expect(c.Message).toContain('오늘');
  });

  it('금요일이 쉬는 날이어도 당일 알림은 그날(토) 그대로(당길 일이 없음)', () => {
    const p = plan([0], (d) => d === '2026-12-18');
    const t = p.items.find((x) => !x.Title.startsWith('당번사본'))!;
    expect(t.NotifyDate).toBe('2026-12-19');
  });

  it("'1일 전'도 고르면 금요일(1일 전)과 토요일(당일) 한 통씩 간다(같은 날 두 통이 아님)", () => {
    const p = plan([0, 1]);
    const mine = p.items.filter((x) => x.ToEmail === 'a@x');
    expect(mine.map((x) => `${x.Title}@${x.NotifyDate}`).sort()).toEqual(
      ['당번|' + kind.key + '|2026-12-19|0|자리 1@2026-12-19', '당번|' + kind.key + '|2026-12-19|1|자리 1@2026-12-18'].sort()
    );
    expect(p.items.filter((x) => x.ToEmail === 'm@x').length).toBe(2);
  });

  it('평일 당번 당일 알림은 그대로 "오늘"', () => {
    const p = planReminders({ kind, befores: [0, 1], cc: [], sender: '담당', today: '2026-12-14', off: () => false, html, ccHtml, days: [{ date: '2026-12-16', entries: [entry] }] });
    expect(p.items.map((x) => x.NotifyDate)).toEqual(['2026-12-16', '2026-12-15']);
    expect(p.items[0].Message).toContain('오늘');
    expect(p.items[1].Message).toContain('12월 16일(수)');
  });

  it('dutyWhen: 같은 날 오늘, 다음 날 내일(요일), 그 밖은 날짜', () => {
    expect(dutyWhen('2026-12-19', '2026-12-19')).toBe('오늘');
    expect(dutyWhen('2026-12-19', undefined)).toBe('오늘');
    expect(dutyWhen('2026-12-19', '2026-12-18')).toBe('내일(토)');
    expect(dutyWhen('2026-12-21', '2026-12-18')).toBe('12월 21일(월)');
  });
});

describe('[3회차] 예약하기가 지울 옛 알림(R2C-5 쉬는 날, D-47 다른 며칠 전)', () => {
  const K = 'lunch';
  const f = (title: string, to: string, notify: string): IRemindFields => neu(title, to, notify);
  const run = (existing: IRemindItem[], planItems: IRemindFields[], o: Partial<{ off: (d: string) => boolean; dates: string[]; firstDay: string }> = {}): ReturnType<typeof staleReminders> =>
    staleReminders(existing, {
      kind: K,
      dates: o.dates || ['2026-12-16', '2026-12-17'],
      plan: planItems,
      adds: planItems.filter((x) => !alreadySent(x, existing)),
      off: o.off || (() => false),
      firstDay: o.firstDay || '2026-12-14'
    });

  it('새로 쉬는 날이 되어 계획에서 빠진 날의 보내기 전 알림(선생님·사본)을 지운다', () => {
    const a = old(T('지도 1', 1, '2026-12-17'), 'a@x', '2026-12-16');
    const c = old(CC('m@x', 1, '2026-12-17'), 'm@x', '2026-12-16');
    const sent = old(T('지도 2', 1, '2026-12-17'), 'b@x', '2026-12-16', { sent: true });
    const r = run([a, c, sent], [f(T('지도 1', 1), 'a@x', '2026-12-15')], { off: (d) => d === '2026-12-17' });
    expect(r.offDay.map((x) => x.id)).toEqual([a.id, c.id]);
    expect(r.ids).toEqual([a.id, c.id]);
  });

  it("예전에 고른 다른 '며칠 전' 알림은 같은 자리를 다시 걸 때 지운다(사본도)", () => {
    const old2 = old(T('지도 1', 2), 'a@x', '2026-12-14');
    const oldCc = old(CC('M@x', 2), 'm@x', '2026-12-14');
    const same = old(T('지도 1', 1), 'a@x', '2026-12-15');
    const p = [f(T('지도 1', 1), 'a@x', '2026-12-15'), f(CC('m@x', 1), 'm@x', '2026-12-15')];
    const r = run([old2, oldCc, same], p);
    expect(r.replaced.map((x) => x.id)).toEqual([same.id]);
    expect(r.otherBefore.map((x) => x.id)).toEqual([old2.id, oldCc.id]);
  });

  it('이번에 다시 걸지 않는 자리(뺀 선생님·끈 사본)·다른 지도·기간 밖 날짜는 건드리지 않는다', () => {
    const other = old(T('지도 2', 2), 'b@x', '2026-12-14');
    const cc = old(CC('m@x', 2), 'm@x', '2026-12-14');
    const kind2 = old(remindTitle({ cc: false, kind: 'gate', date: '2026-12-16', before: 2, rest: '지도 1' }), 'a@x', '2026-12-14');
    const outside = old(T('지도 1', 2, '2026-12-23'), 'a@x', '2026-12-21');
    const r = run([other, cc, kind2, outside], [f(T('지도 1', 1), 'a@x', '2026-12-15')]);
    expect(r.ids).toEqual([]);
  });

  it('오늘 걸 수 있는 첫날보다 앞(저녁 늦게)인 옛 알림은 reconcile과 같이 남긴다. 이미 보낸 알림은 지우지 않는다', () => {
    const today = old(T('지도 1', 2), 'a@x', '2026-12-14');
    const sent = old(T('지도 1', 3), 'a@x', '2026-12-11', { sent: true });
    const r = run([today, sent], [f(T('지도 1', 1), 'a@x', '2026-12-15')], { firstDay: '2026-12-15' });
    expect(r.ids).toEqual([]);
  });

  it('하루 전 알림과 같은 날로 당겨졌던 주말 당번 당일 알림(예전 버전이 건 것)은 지워 한 통만 가게 한다', () => {
    const sat = '2026-12-19';
    const pulled = old(T('지도 1', 0, sat), 'a@x', '2026-12-18');
    const day1 = old(T('지도 1', 1, sat), 'a@x', '2026-12-18');
    const r = run([pulled, day1], [f(T('지도 1', 1, sat), 'a@x', '2026-12-18')], { dates: [sat] });
    expect(r.otherBefore.map((x) => x.id)).toEqual([pulled.id]);
    expect(r.replaced.map((x) => x.id)).toEqual([day1.id]);
  });
});

describe('[3회차] reconcile도 예전 버전이 건 당긴 당일 알림을 한 통으로 맞춘다', () => {
  it('당번표 저장(reconcile): 같은 금요일의 before=0·1 중 0은 지우고 1은 그대로 둔다(두 번 가지 않게, 사라지지 않게)', () => {
    const sat = '2026-12-19';
    const pulled = old(T('지도 1', 0, sat), 'a@x', '2026-12-18');
    const day1 = old(T('지도 1', 1, sat), 'a@x', '2026-12-18');
    const r = reconcileReminders([pulled, day1], [neu(T('지도 1', 1, sat), 'a@x', '2026-12-18')], '2026-12-14');
    expect(r).toEqual({ add: [], remove: [pulled.id], kept: 1 });
  });
});

describe('4회차: 글만 바뀐 알림 바꿔 끼우기(R3F-11)·뺀 선생님 알림(uncheckedReminders)·예전 주말 알림', () => {
  // eslint-disable-next-line @typescript-eslint/no-require-imports
  const m = require('./dutyRemind') as typeof import('./dutyRemind');
  const withMsg = (f: IRemindFields, Message: string): IRemindFields => ({ ...f, Message });

  it('내일 이후 알림은 제목·받는 분·날이 같아도 글이 다르면 새 글로 바꿔 끼운다(새로 걸고 옛 것 지움)', () => {
    const a = old(T('지도 1', 0, '2026-12-19'), 'a@x', '2026-12-18', { message: '<p>[점심 오늘 당번] 오늘</p>' });
    const f = withMsg(neu(T('지도 1', 0, '2026-12-19'), 'a@x', '2026-12-18'), '<p>[점심 당번 미리 알림] 내일(토)</p>');
    const r = reconcileReminders([a], [f], '2026-12-14', '2026-12-15');
    expect(r.add).toEqual([f]);
    expect(r.remove).toEqual([a.id]);
    expect(r.kept).toBe(0);
    expect(r.refreshed).toBe(1);
  });

  it('오늘 알림은 글이 달라도 그대로 둔다(흐름이 보내는 중일 수 있어 두 번 가지 않게)', () => {
    const a = old(T('지도 1'), 'a@x', '2026-12-14', { message: 'old' });
    const r = reconcileReminders([a], [withMsg(neu(T('지도 1'), 'a@x', '2026-12-14'), 'new')], '2026-12-14', '2026-12-15');
    expect(r).toEqual({ add: [], remove: [], kept: 1 });
  });

  it('refreshFrom이 없거나 옛 글을 읽지 못했으면(예전처럼) 그대로 둔다', () => {
    const a = old(T('지도 1'), 'a@x', '2026-12-16', { message: 'old' });
    const b = old(T('지도 2'), 'b@x', '2026-12-16');
    const plan = [withMsg(neu(T('지도 1'), 'a@x', '2026-12-16'), 'new'), withMsg(neu(T('지도 2'), 'b@x', '2026-12-16'), 'new')];
    expect(reconcileReminders([a, b], plan, '2026-12-14')).toEqual({ add: [], remove: [], kept: 2 });
    expect(reconcileReminders([a, b], plan, '2026-12-14', '2026-12-15').refreshed).toBe(1);
  });

  it('앱 링크 주소·띄어쓰기만 다르면 같은 글로 본다(기기마다 링크가 달라도 매번 바꿔 끼우지 않게)', () => {
    expect(m.messageKey('<p><a href="https://a/1">열기</a></p>  ')).toBe(m.messageKey('<p><a href="https://b/2">열기</a></p>'));
    const a = old(T('지도 1'), 'a@x', '2026-12-16', { message: '<a href="x">열기</a>' });
    const r = reconcileReminders([a], [withMsg(neu(T('지도 1'), 'a@x', '2026-12-16'), '<a href="y">열기</a>')], '2026-12-14', '2026-12-15');
    expect(r.kept).toBe(1);
    expect(r.add).toEqual([]);
  });

  it('이미 보낸 같은 알림은 글이 달라도 다시 걸지 않는다', () => {
    const a = old(T('지도 1'), 'a@x', '2026-12-16', { sent: true, message: 'old' });
    const r = reconcileReminders([a], [withMsg(neu(T('지도 1'), 'a@x', '2026-12-16'), 'new')], '2026-12-14', '2026-12-15');
    expect(r).toEqual({ add: [], remove: [], kept: 1 });
  });

  it('uncheckedReminders: 이번에 뺀 선생님 자리의 보내기 전 알림만(사본·보낸 것·지난 날·이미 지울 것·다른 지도 제외)', () => {
    const mine = old(T('지도 2', 1, '2026-12-21'), 'b@x', '2026-12-18');
    const sent = old(T('지도 2', 2, '2026-12-21'), 'b@x', '2026-12-17', { sent: true });
    const past = old(T('지도 2', 5, '2026-12-21'), 'b@x', '2026-12-11');
    const copy = old(CC('mgr@x', 1, '2026-12-21'), 'mgr@x', '2026-12-18');
    const other = old(T('지도 1', 1, '2026-12-21'), 'a@x', '2026-12-18');
    const skip = old(T('지도 2', 3, '2026-12-21'), 'b@x', '2026-12-16');
    const otherKind = { ...old(T('지도 2', 1, '2026-12-21'), 'b@x', '2026-12-18'), kind: 'gate' };
    const out = m.uncheckedReminders([mine, sent, past, copy, other, skip, otherKind], { kind: 'lunch', offSlots: ['2026-12-21|지도 2'], firstDay: '2026-12-14', skip: [skip.id] });
    expect(out.map((x) => x.id)).toEqual([mine.id]);
  });

  it('10회차 outdatedWeekendReminders: 앞 평일로 당겨 걸린 주말 당일 알림(글과 상관없이)을 모두 찾는다', () => {
    const wrong = old(T('지도 1', 0, '2026-12-19'), 'a@x', '2026-12-18', { message: '<p>🍱 <b>[점심 오늘 당번]</b> 가 선생님, 오늘 점심 당번입니다.</p>' });
    const twin0 = old(T('지도 2', 0, '2026-12-19'), 'b@x', '2026-12-18', { message: '<p><b>[점심 당번 미리 알림]</b> 내일(토)</p>' });
    const twin1 = old(T('지도 2', 1, '2026-12-19'), 'b@x', '2026-12-18');
    const ccWrong = old(CC('mgr@x', 0, '2026-12-19'), 'mgr@x', '2026-12-18', { message: '<p>🍱 <b>[담당자 사본]</b> 오늘 점심 당번 선생님들께</p>' });
    const fine = old(T('지도 1', 0, '2026-12-19'), 'c@x', '2026-12-18', { message: '<p><b>[점심 당번 미리 알림]</b> 내일(토)</p>' });
    const weekday = old(T('지도 1', 0, '2026-12-21'), 'a@x', '2026-12-21', { message: '[점심 오늘 당번]' });
    const sentPulled = old(T('지도 3', 0, '2026-12-19'), 'd@x', '2026-12-18', { sent: true });
    const out = m.outdatedWeekendReminders([wrong, twin0, twin1, ccWrong, fine, weekday, sentPulled]);
    expect(out.map((x) => x.id).sort()).toEqual([wrong.id, twin0.id, ccWrong.id, fine.id].sort());
  });

  it('지금 판이 만드는 주말 당일 알림(그날 아침)은 예전 알림으로 보지 않는다', () => {
    const kind = DUTY_KINDS[0];
    const html = noticeHtml({ kind, name: '가', duties: [{ date: '2026-12-19', slot: '지도 1' }], notice: '', by: '담당', appName: '앱', before: 0, notifyDate: '2026-12-19' });
    const x = old(T('지도 1', 0, '2026-12-19'), 'a@x', '2026-12-19', { message: html });
    expect(m.outdatedWeekendReminders([x])).toEqual([]);
    const cc = copyHtml({ kind, date: '2026-12-19', entries: [{ slot: '지도 1', name: '가' }], notice: '', before: 0, appName: '앱', notifyDate: '2026-12-19' });
    const y = old(CC('mgr@x', 0, '2026-12-19'), 'mgr@x', '2026-12-19', { message: cc });
    expect(m.outdatedWeekendReminders([y])).toEqual([]);
  });

  it('itemsOn은 메시지(Message)도 읽어 둔다(글 견주기용)', async () => {
    const calls: string[] = [];
    const graph = {
      getSiteId: async () => 's',
      getList: async () => ({ id: 'l', webUrl: 'u' }),
      call: async (_m: string, path: string) => {
        calls.push(path);
        return { value: [{ id: '1', fields: { Title: T('지도 1'), NotifyDate: '2026-12-16', ToEmail: 'a@x', Message: '<p>m</p>', Sent: false } }] };
      }
    } as unknown as Graph;
    const r = new DutyReminders(graph, { siteUrl: 'https://x' } as IAppConfig);
    const items = await r.itemsOn(['2026-12-16']);
    expect(items[0].message).toBe('<p>m</p>');
    expect(calls.some((p) => p.indexOf('Message') >= 0)).toBe(true);
  });
});

describe('5회차: 나눈 칸의 뺀 선생님 알림(R4C-6)·문의 줄(R4F-6)·두 기기 겹침(R4F-6)·오늘 알림 그대로(R4U-7)', () => {
  // eslint-disable-next-line @typescript-eslint/no-require-imports
  const m = require('./dutyRemind') as typeof import('./dutyRemind');
  const withMsg = (f: IRemindFields, Message: string): IRemindFields => ({ ...f, Message });
  const D = '2026-12-21';
  const N = '2026-12-18';

  it('한 칸을 A·B가 나눠 맡고 A만 체크를 끄면, A의 옛 알림은 바꿔 끼우기로 지우지 않고 물을 목록에 나온다', () => {
    const a = old(T('지도 1', 1, D), 'a@x', N, { message: 'old' });
    const b = old(T('지도 1', 1, D), 'b@x', N, { message: 'old' });
    const plan = [withMsg(neu(T('지도 1', 1, D), 'b@x', N), 'new')];
    const picked = m.scheduleAdds(plan, [a, b], '2026-12-15');
    expect(picked.adds).toEqual(plan);
    const st = m.staleReminders([a, b], { kind: 'lunch', dates: [D], plan, adds: picked.adds, off: () => false, firstDay: '2026-12-14', offSlots: [`${D}|지도 1`] });
    expect(st.replaced.map((x) => x.id)).toEqual([b.id]);
    expect(st.ids).toEqual([b.id]);
    const ask = m.uncheckedReminders([a, b], { kind: 'lunch', offSlots: [`${D}|지도 1`], firstDay: '2026-12-14', skip: st.ids, plan });
    expect(ask.map((x) => x.id)).toEqual([a.id]);
  });

  it('체크한 B의 알림이 그대로 둘 같은 알림이면 물을 목록에도 지울 목록에도 들지 않는다(받는 분으로 견줌)', () => {
    const a = old(T('지도 1', 1, D), 'a@x', N, { message: 'same' });
    const b = old(T('지도 1', 1, D), 'b@x', N, { message: 'same' });
    const plan = [withMsg(neu(T('지도 1', 1, D), 'b@x', N), 'same')];
    const picked = m.scheduleAdds(plan, [a, b], '2026-12-15');
    expect(picked).toEqual({ adds: [], same: 1 });
    const st = m.staleReminders([a, b], { kind: 'lunch', dates: [D], plan, adds: picked.adds, off: () => false, firstDay: '2026-12-14', offSlots: [`${D}|지도 1`] });
    expect(st.ids).toEqual([]);
    expect(m.uncheckedReminders([a, b], { kind: 'lunch', offSlots: [`${D}|지도 1`], firstDay: '2026-12-14', skip: st.ids, plan }).map((x) => x.id)).toEqual([a.id]);
  });

  it('뺀 선생님이 없는 칸에서 바뀐 예전 선생님 알림은 예전처럼 바꿔 끼우며 지운다', () => {
    const x = old(T('지도 2', 1, D), 'x@x', N, { message: 'old' });
    const plan = [withMsg(neu(T('지도 2', 1, D), 'y@x', N), 'new')];
    const picked = m.scheduleAdds(plan, [x], '2026-12-15');
    const st = m.staleReminders([x], { kind: 'lunch', dates: [D], plan, adds: picked.adds, off: () => false, firstDay: '2026-12-14', offSlots: [] });
    expect(st.replaced.map((r) => r.id)).toEqual([x.id]);
  });

  it('예약하기: 오늘 알림은 글이 달라도 그대로, 내일 이후는 글이 같으면 그대로·다르면 바꿔 끼움, 겹친 것·못 보낸 것은 다시 건다', () => {
    const today = '2026-12-14';
    const t0 = old(T('지도 1', 2, '2026-12-16'), 'a@x', today, { message: 'old' });
    const t1 = old(T('지도 1', 1, '2026-12-16'), 'a@x', '2026-12-15', { message: '<p>같음</p><p style="color:#666">문의: 가 선생님</p>' });
    const t2 = old(T('지도 2', 1, '2026-12-16'), 'b@x', '2026-12-15', { message: 'old' });
    const t3a = old(T('지도 3', 1, '2026-12-16'), 'c@x', '2026-12-15', { message: 'same' });
    const t3b = old(T('지도 3', 1, '2026-12-16'), 'c@x', '2026-12-15', { message: 'same' });
    const t4 = old(T('지도 4', 1, '2026-12-16'), 'd@x', '2026-12-15', { message: 'same', failed: '못 보냄' });
    const plan = [
      withMsg(neu(T('지도 1', 2, '2026-12-16'), 'a@x', today), 'new'),
      withMsg(neu(T('지도 1', 1, '2026-12-16'), 'A@x', '2026-12-15'), '<p>같음</p><p style="color:#666">문의: 나 선생님</p>'),
      withMsg(neu(T('지도 2', 1, '2026-12-16'), 'b@x', '2026-12-15'), 'new'),
      withMsg(neu(T('지도 3', 1, '2026-12-16'), 'c@x', '2026-12-15'), 'same'),
      withMsg(neu(T('지도 4', 1, '2026-12-16'), 'd@x', '2026-12-15'), 'same')
    ];
    const existing = [t0, t1, t2, t3a, t3b, t4];
    const picked = m.scheduleAdds(plan, existing, '2026-12-15');
    expect(picked.same).toBe(2);
    expect(picked.adds.map((f) => f.Title)).toEqual([plan[2].Title, plan[3].Title, plan[4].Title]);
    const st = m.staleReminders(existing, { kind: 'lunch', dates: ['2026-12-16'], plan, adds: picked.adds, off: () => false, firstDay: today });
    expect(st.ids.sort()).toEqual([t2.id, t3a.id, t3b.id, t4.id].sort());
  });

  it("messageKey는 '문의: ○○ 선생님' 줄(마지막으로 고친 분)을 보지 않아 이름만 바뀐 것으로 바꿔 끼우지 않는다", () => {
    const kind = DUTY_KINDS[0];
    const mk = (by: string): string =>
      noticeHtml({ kind, name: '가', duties: [{ date: '2026-12-21', slot: '지도 1' }], notice: '안내', by, appName: '앱', appLink: 'https://a/1', before: 1, notifyDate: '2026-12-18' });
    expect(m.messageKey(mk('담당'))).toBe(m.messageKey(mk('다른 분')));
    const a = old(T('지도 1', 1, '2026-12-21'), 'a@x', '2026-12-18', { message: mk('담당') });
    const r = reconcileReminders([a], [withMsg(neu(T('지도 1', 1, '2026-12-21'), 'a@x', '2026-12-18'), mk('다른 분'))], '2026-12-14', '2026-12-15');
    expect(r).toEqual({ add: [], remove: [], kept: 1 });
    // 안내 글이 바뀌면 여전히 바꿔 끼운다
    const changed = noticeHtml({ kind, name: '가', duties: [{ date: '2026-12-21', slot: '지도 1' }], notice: '새 안내', by: '담당', appName: '앱', before: 1, notifyDate: '2026-12-18' });
    expect(m.messageKey(mk('담당'))).not.toBe(m.messageKey(changed));
    // 서식 있는 텍스트 열이 감싼 모양·글자 참조 차이는 보지 않는다
    expect(m.messageKey('<div class="ExternalClassAB"><p>가&amp;나</p></div>')).toBe(m.messageKey('<p>가&amp;나</p>'));
  });

  it('duplicateReminders: 이번에 건 알림이 든 겹침 묶음에서 지우려던 것이 아닌 가장 작은 번호 하나만 남긴다(오늘 알림은 보지 않음)', () => {
    const item = (id: string, notify: string, extra: Partial<IRemindItem> = {}): IRemindItem => ({ ...old(T('지도 1', 1, D), 'a@x', notify), id, ...extra });
    // 두 기기가 같은 때 건 새 알림 12·15 → 12만 남김(두 기기가 같은 답)
    expect(m.duplicateReminders([item('12', N), item('15', N)], { mine: ['15'], from: '2026-12-15' })).toEqual(['15']);
    // 다른 기기가 건 15는 이 기기(12)가 지우지 않는다(R5C-2: 자기 것만 지움, 15를 건 기기가 스스로 지움)
    expect(m.duplicateReminders([item('12', N), item('15', N)], { mine: ['12'], from: '2026-12-15' })).toEqual([]);
    // 지우지 못한 옛 알림 3과 새 알림 20: 옛 알림을 지운다
    expect(m.duplicateReminders([item('3', N), item('20', N)], { mine: ['20'], removed: ['3'], from: '2026-12-15' })).toEqual(['3']);
    // 이번에 건 것이 없는 묶음·오늘 알림·보낸 알림·받는 분이 다른 알림은 건드리지 않는다
    expect(m.duplicateReminders([item('1', N), item('2', N)], { mine: ['9'], from: '2026-12-15' })).toEqual([]);
    expect(m.duplicateReminders([item('1', '2026-12-14'), item('2', '2026-12-14')], { mine: ['2'], from: '2026-12-15' })).toEqual([]);
    expect(m.duplicateReminders([item('1', N, { sent: true }), item('2', N)], { mine: ['2'], from: '2026-12-15' })).toEqual([]);
    expect(m.duplicateReminders([item('1', N, { to: 'b@x' }), item('2', N)], { mine: ['2'], from: '2026-12-15' })).toEqual([]);
  });

  it('replace(dedupeFrom): 바꿔 끼운 뒤 다시 읽어 다른 기기가 건 같은 알림을 하나로, 지우지 못한 옛 알림도 다시 지운다', async () => {
    const title = T('지도 1', 1, D);
    const rows: { [id: string]: { Title: string; NotifyDate: string; ToEmail: string; Sent: boolean; Message: string } } = {
      '3': { Title: title, NotifyDate: N, ToEmail: 'a@x', Sent: false, Message: 'old' },
      '7': { Title: title, NotifyDate: N, ToEmail: 'a@x', Sent: false, Message: 'new' } // 다른 기기가 막 건 것
    };
    let next = 10;
    let failOnce = true;
    const log: string[] = [];
    const g = {
      call: async (method: string, path: string, body?: { fields: { Title: string; NotifyDate: string; ToEmail: string; Message: string } }) => {
        if (method === 'POST') {
          const id = String(next++);
          rows[id] = { ...body!.fields, Sent: false };
          log.push(`add ${id}`);
          return { id };
        }
        if (method === 'DELETE') {
          const id = path.split('/').pop()!;
          if (id === '3' && failOnce) {
            failOnce = false;
            throw Object.assign(new Error('HTTP 503'), { status: 503 });
          }
          if (!rows[id]) throw Object.assign(new Error('HTTP 404'), { status: 404 });
          delete rows[id];
          log.push(`DELETE ${id}`);
          return {};
        }
        const d = /NotifyDate eq '([^']+)'/.exec(path)![1];
        return { value: Object.keys(rows).filter((id) => rows[id].NotifyDate === d).map((id) => ({ id, fields: rows[id] })) };
      }
    };
    const r = new DutyReminders(g as unknown as Graph, {} as IAppConfig);
    (r as unknown as { ref: Promise<unknown> }).ref = Promise.resolve({ siteId: 's', listId: 'l', webUrl: '' });
    const res = await r.replace([{ ...neu(title, 'a@x', N), Message: 'new' }], ['3'], { dedupeFrom: '2026-12-15' });
    // 옛 3은 처음엔 못 지웠지만 다시 지우고, 새 알림 7·10 가운데 작은 7만 남는다
    expect(Object.keys(rows)).toEqual(['7']);
    expect(res).toMatchObject({ added: 1, removed: 1, failedRemove: 0, deduped: 1 });
    expect(replaceText(res, '').level).toBe('ok');
    expect(log).toEqual(['add 10', 'DELETE 3', 'DELETE 10']);
  });

  it('replace(dedupeFrom): 오늘 알림만 건 경우는 다시 읽지도 지우지도 않는다', async () => {
    const calls: string[] = [];
    const g = {
      call: async (method: string) => {
        calls.push(method);
        return method === 'POST' ? { id: '1' } : { value: [] };
      }
    };
    const r = new DutyReminders(g as unknown as Graph, {} as IAppConfig);
    (r as unknown as { ref: Promise<unknown> }).ref = Promise.resolve({ siteId: 's', listId: 'l', webUrl: '' });
    await r.replace([neu(T('지도 1'), 'a@x', '2026-12-14')], [], { dedupeFrom: '2026-12-15' });
    expect(calls).toEqual(['POST']);
  });

  it('예약 알림 안내 문구 저장 글은 예약하기를 한 번 더 누르라고만 한다(취소하라고 하지 않음, R4U-7)', () => {
    expect(m.REMIND_NOTICE_SAVED).toContain("'예약하기'를 한 번 더");
    expect(m.REMIND_NOTICE_SAVED).toContain('오늘 갈 알림은 그대로');
    expect(m.REMIND_NOTICE_SAVED).not.toContain('취소하고');
  });
});

describe('6회차: 두 기기 겹침 정리는 자기 것만(R5C-2)·오늘 알림 겹침(R5F-6)', () => {
  // 5회차 블록과 같은 모양의 알림(제목·받는 분·알림 날)
  const D = '2026-12-21';
  const TODAY = '2026-12-15';
  const TOMORROW = '2026-12-16';
  const title = T('지도 1', 1, D);
  const item = (id: string, notify: string, extra: Partial<IRemindItem> = {}): IRemindItem => ({ ...old(title, 'a@x', notify), id, ...extra });

  it('리뷰의 교차 순서: A가 a1을 더하고 o를 지움, B는 o·a1을 지울 목록에 넣고 b1을 더함 → 둘 다 끝나도 1개 남는다', () => {
    const N = '2026-12-18';
    // A의 dedupe가 {a1(5), b1(6)}을 읽음: A는 자기 것 a1만 볼 수 있고, a1보다 작은 살아 있는 것이 없어 아무것도 지우지 않는다
    expect(duplicateReminders([item('5', N), item('6', N)], { mine: ['5'], removed: ['1'], from: TOMORROW })).toEqual([]);
    // 예전 규칙은 여기서 b1(6)을 지웠고, 이어 B가 a1을 지워 0개가 되었다. 이제 B가 a1을 지워도 b1이 남는다
    // B의 dedupe가 {b1(6)}만 읽음(a1은 B가 이미 지움): 묶음이 아니어서 그대로
    expect(duplicateReminders([item('6', N)], { mine: ['6'], removed: ['1', '5'], from: TOMORROW })).toEqual([]);
    // B가 a1을 지우기 전에 읽었어도 a1은 B의 removed라 '남길 것'이 아니다: B는 자기 것 b1을 남기고, 지우려던 a1만 마저 지운다
    expect(duplicateReminders([item('5', N), item('6', N)], { mine: ['6'], removed: ['1', '5'], from: TOMORROW })).toEqual(['5']);
  });

  /**
   * 두 기기(A·B)가 같은 알림을 바꿔 끼우는 모든 순서를 돌려 본다.
   * 한 기기의 단계: 읽기 → 새 알림 더하기 → 읽은 같은 알림 지우기 → 다시 읽기 → 겹침 정리(duplicateReminders 결과 지우기).
   * 어떤 순서에서도 보내기 전 알림이 최소 1개 남아야 한다.
   */
  const simulate = (notify: string, startWith: number): { min: number; max: number; runs: number } => {
    const steps = ['read', 'add', 'del', 'reread', 'dedupe'];
    const orders: string[][] = [];
    const walk = (a: number, b: number, acc: string[]): void => {
      if (a === steps.length && b === steps.length) {
        orders.push(acc);
        return;
      }
      if (a < steps.length) walk(a + 1, b, acc.concat('A'));
      if (b < steps.length) walk(a, b + 1, acc.concat('B'));
    };
    walk(0, 0, []);
    let min = Infinity;
    let max = 0;
    for (const order of orders) {
      const rows: { [id: string]: IRemindItem } = {};
      let next = 1;
      for (let i = 0; i < startWith; i++) {
        const id = String(next++);
        rows[id] = item(id, notify);
      }
      const st: { [d: string]: { i: number; seen: string[]; mine: string[]; again: IRemindItem[] } } = {
        A: { i: 0, seen: [], mine: [], again: [] },
        B: { i: 0, seen: [], mine: [], again: [] }
      };
      const snapshot = (): IRemindItem[] => Object.keys(rows).map((id) => rows[id]);
      for (const who of order) {
        const s = st[who];
        const step = steps[s.i++];
        if (step === 'read') s.seen = snapshot().map((x) => x.id);
        else if (step === 'add') {
          const id = String(next++);
          rows[id] = item(id, notify);
          s.mine.push(id);
        } else if (step === 'del') s.seen.forEach((id) => delete rows[id]);
        else if (step === 'reread') s.again = snapshot();
        else duplicateReminders(s.again, { mine: s.mine, removed: s.seen, from: TOMORROW, today: TODAY }).forEach((id) => delete rows[id]);
      }
      const left = Object.keys(rows).length;
      min = Math.min(min, left);
      max = Math.max(max, left);
    }
    return { min, max, runs: orders.length };
  };

  it('두 기기가 어떤 순서로 바꿔 끼워도 알림이 0개가 되지 않는다(내일 이후 알림 날)', () => {
    for (const startWith of [0, 1, 2]) {
      const r = simulate('2026-12-18', startWith);
      expect(r.runs).toBe(252);
      expect(r.min).toBeGreaterThanOrEqual(1);
      // 정리 뒤에는 늘 하나만 남는다(두 번 가지 않음)
      expect(r.max).toBe(1);
    }
  });

  it('두 기기가 어떤 순서로 오늘 알림을 바꿔 끼워도 0개가 되지 않고, 겹치면 하나만 남는다(R5F-6)', () => {
    for (const startWith of [0, 1]) {
      const r = simulate(TODAY, startWith);
      expect(r.min).toBeGreaterThanOrEqual(1);
      expect(r.max).toBe(1);
    }
  });

  it('오늘 알림: 이번에 건 것만 지우고, 예전부터 있던 오늘 알림은 지우려던 것이어도 지우지 않는다(R5F-6)', () => {
    // 다른 기기가 먼저 건 오늘 알림 7과 이 기기가 건 9 → 9만 지운다
    expect(duplicateReminders([item('7', TODAY), item('9', TODAY)], { mine: ['9'], from: TOMORROW, today: TODAY })).toEqual(['9']);
    // 이 기기가 건 것이 더 작은 번호면 지우지 않는다(다른 기기가 자기 것을 지움)
    expect(duplicateReminders([item('7', TODAY), item('9', TODAY)], { mine: ['7'], from: TOMORROW, today: TODAY })).toEqual([]);
    // 지우려다 못 지운 옛 오늘 알림 3은 오늘 것이라 다시 지우지 않는다(내일 이후라면 지움)
    expect(duplicateReminders([item('3', TODAY), item('9', TODAY)], { mine: ['9'], removed: ['3'], from: TOMORROW, today: TODAY })).toEqual([]);
    expect(duplicateReminders([item('3', '2026-12-18'), item('9', '2026-12-18')], { mine: ['9'], removed: ['3'], from: TOMORROW, today: TODAY })).toEqual(['3']);
    // 이미 보낸 오늘 알림은 겹침으로 보지 않는다
    expect(duplicateReminders([item('7', TODAY, { sent: true }), item('9', TODAY)], { mine: ['9'], from: TOMORROW, today: TODAY })).toEqual([]);
    // today를 주지 않으면 오늘 알림은 보지 않는다(예전과 같음)
    expect(duplicateReminders([item('7', TODAY), item('9', TODAY)], { mine: ['9'], from: TOMORROW })).toEqual([]);
  });

  it('replace(dedupeToday): 두 기기가 같은 날 당번을 바꿔 저장해도 오늘 알림은 하나만 남고, 다른 기기 것·옛 것은 지우지 않는다', async () => {
    const rows: { [id: string]: { Title: string; NotifyDate: string; ToEmail: string; Sent: boolean; Message: string } } = {
      '7': { Title: title, NotifyDate: TODAY, ToEmail: 'a@x', Sent: false, Message: 'new' } // 다른 기기가 막 건 오늘 알림
    };
    let next = 10;
    const log: string[] = [];
    const g = {
      call: async (method: string, path: string, body?: { fields: { Title: string; NotifyDate: string; ToEmail: string; Message: string } }) => {
        if (method === 'POST') {
          const id = String(next++);
          rows[id] = { ...body!.fields, Sent: false };
          log.push(`add ${id}`);
          return { id };
        }
        if (method === 'DELETE') {
          const id = path.split('/').pop()!;
          if (!rows[id]) throw Object.assign(new Error('HTTP 404'), { status: 404 });
          delete rows[id];
          log.push(`DELETE ${id}`);
          return {};
        }
        const d = /NotifyDate eq '([^']+)'/.exec(path)![1];
        return { value: Object.keys(rows).filter((id) => rows[id].NotifyDate === d).map((id) => ({ id, fields: rows[id] })) };
      }
    };
    const r = new DutyReminders(g as unknown as Graph, {} as IAppConfig);
    (r as unknown as { ref: Promise<unknown> }).ref = Promise.resolve({ siteId: 's', listId: 'l', webUrl: '' });
    const res = await r.replace([{ ...neu(title, 'a@x', TODAY), Message: 'new' }], [], { dedupeFrom: TOMORROW, dedupeToday: TODAY });
    expect(Object.keys(rows)).toEqual(['7']);
    expect(log).toEqual(['add 10', 'DELETE 10']);
    expect(res).toMatchObject({ added: 1, deduped: 1 });
    // 이 기기가 먼저 건 쪽(더 작은 번호)이면 그대로 둔다: 다른 기기가 자기 것을 지운다
    log.length = 0;
    const res2 = await r.replace([{ ...neu(T('지도 2', 1, D), 'b@x', TODAY), Message: 'new' }], [], { dedupeFrom: TOMORROW, dedupeToday: TODAY });
    expect(res2.deduped).toBeUndefined();
    expect(log).toEqual(['add 11']);
  });
});
