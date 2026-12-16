/**
 * @jest-environment jsdom
 */
/**
 * 11회차 g1 시험(예약 알림 자료를 잃거나 두 번 보내지 않게. 가짜 값만 씀. 실제 학교 시스템에는 보내지 않는다. 이름·메일은 지어낸 값)
 *  R11C-1  다시 보내기·취소는 확인 뒤 다시 읽고, 읽은 판(If-Match)을 걸어 그사이 바뀐 줄은 건드리지 않음
 *  R11C-3  21시 뒤 당번표 저장이 오늘 당일 알림(방금 다시 보낸 줄)을 지우지 않음, 다시 보내기도 21시 마감
 *  R11C-4  당번이 바뀌어 계획에 없는 멈춘 알림은 지움, 같은 알림이 '보내지 않음'으로 있으면 다시 보내지 않음
 *  R11C-5  관리 화면 '오늘 예약 알림' 건수(보내지 않음은 따로)
 *  R11C-6  시험 감독 '지금 바로 보내기' 뒤 멈춘 옛 예약은 보낸 것으로 적음
 *  R11C-9  TimePick: 10분 단위 아닌 옛 값 맞추기, 확인 사이 시각이 지나면 다시 계산
 *  R11C-10 글자 검사 대신 동작으로
 *  R11F-2  예약 시각이 한참 지났는데 안 간 줄은 '안 감(흐름 확인)'
 *  R11F-6  멈춘 알림은 '보낸 것'으로 세지 않아 '예약하기'로 다시 걸 수 있음(저장만으로는 다시 걸지 않음)
 *  R11F-8  SentAt 열이 없는 목록의 '보내지 않음' 줄은 SendError로 표시
 *  R11U-1  날짜를 다시 바꾸면 고른 시각으로 돌아감
 *  R11U-3·6 상태 글(1번째 시도·'실패' 두 번 없앰)
 */
import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import {
  IRawRemind,
  IRemindLogRow,
  MISSED_AFTER_MIN,
  QUIET_SENT_AT,
  RemindLogStore,
  isExamRow,
  logCounts,
  logStatus,
  recheckCancel,
  recheckResend,
  resendPlan,
  resendSkip,
  statusText,
  toLogRow,
  todayCountsText
} from '../services/remindLog';
import { IRemindFields, IRemindItem, alreadySent, reconcileReminders, remindTitle, scheduleAdds } from '../services/dutyRemind';
import { quietWithoutSentAt } from '../services/classChange';
import { IExamItem, stuckSentNow } from '../services/examSend';
import { noTimeLeftText } from '../services/timePick';
import { DUTY_KINDS } from '../services/duty';
import { RemindLog, resendSkipText } from './RemindLog';
import { TimePick } from './TimePick';
import { DutyViewParts } from './DutyView';

const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;

let seq = 0;
const raw = (f: IRawRemind['fields'], id?: string, eTag?: string): IRawRemind => ({
  id: id || String(++seq),
  eTag,
  fields: { NotifyDate: '2026-12-15', ToEmail: 'a@x', Message: '<p>안내</p>', ...f }
});
const row = (f: IRawRemind['fields'], id?: string, eTag?: string): IRemindLogRow => toLogRow(raw(f, id, eTag));
const failedRow = (f: IRawRemind['fields'], id?: string, eTag?: string): IRemindLogRow => row({ Sent: true, SendError: '실패 07:50', Tries: 3, ...f }, id, eTag);
const at = (h: number, m: number, d: number = 15): Date => new Date(2026, 11, d, h, m);

const flush = async (): Promise<void> => {
  for (let i = 0; i < 10; i++) {
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 0));
    });
  }
};
const buttons = (): HTMLButtonElement[] => Array.prototype.slice.call(document.body.querySelectorAll('button'));
const button = (text: string): HTMLButtonElement => {
  const b = buttons()
    .filter((x) => (x.textContent || '').indexOf(text) >= 0)
    .pop();
  if (!b) throw new Error(`단추 없음: ${text} / ${buttons().map((x) => x.textContent).join(' | ')}`);
  return b;
};
const click = async (b: HTMLElement): Promise<void> => {
  await act(async () => {
    b.click();
  });
  await flush();
};
const text = (): string => document.body.textContent || '';

describe('R11F-2·R11U-3·R11U-6 상태와 상태 글', () => {
  it('보내기 전 줄이 예약 시각 + 20분을 넘기면 안 감(흐름 확인), 그 전이면 예약 중, now를 안 주면 예전처럼 예약 중', () => {
    const r = row({ Title: '감독|2026-12-15|a@x', NotifyTime: '07:30', Sent: false });
    expect(MISSED_AFTER_MIN).toBe(20);
    expect(logStatus(r, at(7, 49)).state).toBe('waiting');
    expect(logStatus(r, at(7, 50)).state).toBe('missed');
    expect(logStatus(r).state).toBe('waiting');
    // 지난 날 줄은 시각과 관계없이 안 감
    expect(logStatus(row({ NotifyDate: '2026-12-14', NotifyTime: '23:50', Sent: false }), at(0, 5)).state).toBe('missed');
    // 내일 줄은 예약 중
    expect(logStatus(row({ NotifyDate: '2026-12-16', NotifyTime: '00:00', Sent: false }), at(23, 59)).state).toBe('waiting');
    // 12회차(R12U-14): 선생님 화면 글은 '흐름' 대신 '자동 보내기'
    expect(statusText(logStatus(r, at(9, 0)))).toBe('안 감(자동 보내기 확인)');
    expect(statusText(logStatus(row({ NotifyTime: '07:30', Sent: false, SendError: '실패 07:40', Tries: 2 }), at(9, 0)))).toBe('안 감(자동 보내기 확인) · 실패 2번');
  });

  it("보냄: 1번째 시도는 횟수를 적지 않고, 보낸 시각이 없으면 '보낸 시각 기록 없음', 못 보냄은 '실패'를 한 번만", () => {
    expect(statusText(logStatus(row({ Sent: true, SentAt: '2026-12-15 07:31' })))).toBe('보냄');
    expect(statusText(logStatus(row({ Sent: true, SentAt: '2026-12-15 07:51', SendError: '실패 07:40', Tries: 1 })))).toBe('보냄 · 2번째 시도');
    expect(statusText(logStatus(row({ Sent: true })))).toBe('보냄(보낸 시각 기록 없음)');
    expect(statusText(logStatus(failedRow({})))).toBe('못 보냄 · 3번 실패(마지막 07:50)');
  });

  it('R11C-5 관리 화면 한 줄: 보내지 않음은 보낼 알림 수에서 빼고, 안 감은 경고, 예약 중 안내는 있을 때만', () => {
    const rows = [
      row({ NotifyTime: '07:30', Sent: true, SentAt: '2026-12-15 07:31' }),
      failedRow({ NotifyTime: '07:30' }),
      row({ NotifyTime: '08:00', Sent: false }),
      row({ NotifyTime: '18:00', Sent: false }),
      row({ Sent: true, SentAt: QUIET_SENT_AT })
    ];
    const c = logCounts(rows, at(14, 3));
    expect(c).toMatchObject({ all: 5, sent: 1, failed: 1, missed: 1, waiting: 1, quiet: 1 });
    const t = todayCountsText(c);
    expect(t).toContain('오늘 보낼 알림 4건 중 1건 보냄');
    expect(t).toContain('1건 못 보냄');
    expect(t).toContain('예약 시각이 지났는데 보낸 기록이 없는 1건');
    expect(t).toContain('예약 중 1건(예약 시각 전이면 정상)');
    expect(t).toContain('오늘 한눈에만 적은 줄 1건');
    const none = todayCountsText(logCounts([rows[0]], at(14, 3)));
    expect(none).not.toContain('예약 중');
    expect(todayCountsText(logCounts([rows[4]], at(14, 3)))).toBe('오늘 보낼 알림이 없습니다(오늘 한눈에만 적은 줄 1건).');
  });
});

describe('R11F-8 SentAt 열이 없는 목록의 보내지 않음 줄', () => {
  it('quietWithoutSentAt: 보냄 = 예·SendError = 보내지 않음, SentAt은 뺌 → 기록에서 보내지 않음, 흐름은 보내지 않음', () => {
    const f = quietWithoutSentAt({ Title: '가나 2026-12-15', NotifyDate: '2026-12-15', ToEmail: 'a@x', Message: '<p>x</p>', Sent: true, SentAt: QUIET_SENT_AT });
    expect(f).not.toHaveProperty('SentAt');
    expect(f).toMatchObject({ Sent: true, SendError: QUIET_SENT_AT });
    const r = row(f as IRawRemind['fields']);
    expect(logStatus(r, at(14, 0)).state).toBe('quiet');
    expect(statusText(logStatus(r))).toBe('보내지 않음(오늘 한눈에만)');
  });
});

describe('R11F-2·R11C-3·R11C-4·R11F-6 다시 보내기에서 빼는 줄', () => {
  const lunch = DUTY_KINDS.find((k) => k.key === 'lunch')!;
  it('오늘 안 감 줄은 다시 보내기 대상, 지난 날 안 감 줄은 뺀다(past)', () => {
    const today = row({ Title: '감독|2026-12-15|a@x', NotifyTime: '07:30', Sent: false }, '1');
    const old = row({ Title: '감독|2026-12-14|a@x', NotifyDate: '2026-12-14', NotifyTime: '07:30', Sent: false }, '2');
    const plan = resendPlan([today, old], at(9, 0));
    expect(plan.targets.map((r) => r.id)).toEqual(['1']);
    expect(plan.skipped.past).toBe(1);
  });

  it('당번 알림: 알림 날이 지났어도 당번 날이 아직이면 pastAhead, 오늘 당일 알림은 저녁 9시 뒤 night', () => {
    const ahead = failedRow({ Title: remindTitle({ cc: false, kind: lunch.key, date: '2026-12-16', before: 1, rest: '지도 1' }), NotifyDate: '2026-12-14' });
    expect(resendSkip(ahead, [ahead], at(9, 0))).toBe('pastAhead');
    const sameDay = failedRow({ Title: remindTitle({ cc: false, kind: lunch.key, date: '2026-12-15', before: 0, rest: '지도 1' }), NotifyDate: '2026-12-15' });
    expect(resendSkip(sameDay, [sameDay], at(20, 59))).toBeUndefined();
    expect(resendSkip(sameDay, [sameDay], at(21, 0))).toBe('night');
    const t = resendSkipText({ pastAhead: 1, night: 1, late: 1 });
    expect(t).toContain("'지금 보내기'");
    expect(t).toContain('밤 11시 50분');
    expect(t).not.toContain('23시 50분');
  });

  it("같은 알림이 '보내지 않음'으로 따로 있으면 dup(두 번 가지 않게)", () => {
    const stuck = failedRow({ Title: '가나 2026-12-15' }, '5');
    const quiet = row({ Title: '가나 2026-12-15', Sent: true, SentAt: QUIET_SENT_AT }, '6');
    expect(resendSkip(stuck, [stuck, quiet], at(9, 0))).toBe('dup');
  });

  it('확인 뒤 다시 읽은 목록으로 다시 고른다: 그사이 보낸 줄·새로 걸린 같은 알림은 빼고 changed로 센다', () => {
    const a = failedRow({ Title: '감독|2026-12-15|a@x', ToEmail: 'a@x' }, '11');
    const b = failedRow({ Title: '감독|2026-12-15|b@x', ToEmail: 'b@x' }, '12');
    const c = failedRow({ Title: '감독|2026-12-15|c@x', ToEmail: 'c@x' }, '13');
    const fresh = [
      row({ Title: '감독|2026-12-15|a@x', ToEmail: 'a@x', Sent: true, SentAt: '2026-12-15 09:01' }, '11'),
      b,
      c,
      row({ Title: '감독|2026-12-15|c@x', ToEmail: 'c@x', NotifyTime: '18:00', Sent: false }, '14')
    ];
    const re = recheckResend([a.id, b.id, c.id], fresh, at(9, 5));
    expect(re.targets.map((r) => r.id)).toEqual(['12']);
    expect(re.changed).toBe(2);
    // 확인 창을 띄운 사이 밤 11시 50분이 지나면 그 줄도 뺀다
    expect(recheckResend([b.id], [b], at(23, 51)).targets).toEqual([]);
  });

  it('취소도 다시 읽는다: 그사이 보낸 줄은 지우지 않고(changed), 없는 줄은 gone, 보낸 기록은 시험 감독 화면에서만', () => {
    const w = row({ Sent: false }, '21');
    const w2 = row({ Sent: false }, '22');
    const s = row({ Sent: true, SentAt: '2026-12-15 07:31' }, '23');
    const fresh = [row({ Sent: true, SentAt: '2026-12-15 09:00' }, '21'), s];
    expect(recheckCancel([w, w2, s], fresh, false)).toMatchObject({ gone: 1, changed: 2, targets: [] });
    const bulk = recheckCancel([w, w2, s], fresh, true);
    expect(bulk.targets.map((r) => r.id)).toEqual(['23']);
    expect(bulk.changed).toBe(1);
  });
});

describe('R11C-1 RemindLogStore: If-Match로 그사이 바뀐 줄은 건드리지 않음(가짜 graph)', () => {
  const err = (status: number): Error => Object.assign(new Error(`HTTP ${status}`), { status });
  const make = (call: jest.Mock): RemindLogStore => {
    const s = new RemindLogStore({ call } as never, {} as never);
    // 목록 찾기는 건너뛴다(가짜 사이트·목록)
    (s as unknown as { ref: Promise<{ siteId: string; listId: string }> }).ref = Promise.resolve({ siteId: 's', listId: 'l' });
    return s;
  };
  it('지우기: 읽은 판을 If-Match로 걸고, 412면 지우지 않고 false, 404면 이미 없는 것으로 true', async () => {
    const call = jest.fn(async () => undefined);
    expect(await make(call).remove('7', '"e1,3"')).toBe(true);
    expect(call).toHaveBeenCalledWith('DELETE', '/sites/s/lists/l/items/7', undefined, { 'If-Match': '"e1,3"' }, undefined, undefined, { noRetry: true });
    const c412 = jest.fn(async () => {
      throw err(412);
    });
    expect(await make(c412).remove('7', '"e1,3"')).toBe(false);
    expect(c412).toHaveBeenCalledTimes(1);
    const c404 = jest.fn(async () => {
      throw err(404);
    });
    expect(await make(c404).remove('7', '"e1,3"')).toBe(true);
  });
  it('If-Match를 받지 않는 환경(400)이면 지금 판을 다시 읽어 같을 때만 걸지 않고 한 번 더(12회차 R12C-10)', async () => {
    const call = jest.fn(async (m: string, _u: string, _b: unknown, h?: Record<string, string>) => {
      if (m === 'GET') return { id: '7', eTag: '"e1,3"' };
      if (h && h['If-Match']) throw err(400);
      return undefined;
    });
    expect(await make(call as unknown as jest.Mock).remove('7', '"e1,3"')).toBe(true);
    expect(call.mock.calls.map((c) => c[0])).toEqual(['DELETE', 'GET', 'DELETE']);
  });
  it('다시 예약: 412면 고치지 않고 changed', async () => {
    const r = failedRow({ Title: '감독|2026-12-15|a@x' }, '8', '"e2,5"');
    expect(r.etag).toBe('"e2,5"');
    const ok = jest.fn(async () => undefined);
    const res = await make(ok).resend(r, at(9, 3));
    expect(res.changed).toBeUndefined();
    expect(ok).toHaveBeenCalledWith('PATCH', '/sites/s/lists/l/items/8/fields', expect.objectContaining({ Sent: false, NotifyTime: '09:10' }), { 'If-Match': '"e2,5"' }, undefined, undefined, { noRetry: true });
    const c412 = jest.fn(async () => {
      throw err(412);
    });
    expect((await make(c412).resend(r, at(9, 3))).changed).toBe(true);
  });
});

describe('R11C-1·R11F-2 기록 화면(동작)', () => {
  let root: Root | undefined;
  let host: HTMLElement;
  beforeEach(() => {
    (globalThis as unknown as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
    host = document.createElement('div');
    document.body.appendChild(host);
  });
  afterEach(() => {
    act(() => {
      if (root) root.unmount();
    });
    root = undefined;
    document.body.innerHTML = '';
  });
  type Store = { rowsOn: jest.Mock; remove: jest.Mock; resend: jest.Mock };
  const mount = async (store: Store, o: { bulk?: boolean; cancelNote?: string; level?: 3 | 4 | 5 } = {}): Promise<void> => {
    root = createRoot(host);
    await act(async () => {
      root!.render(
        <RemindLog
          graph={{} as never}
          config={{} as never}
          what="감독 예약"
          feature="exam"
          match={isExamRow}
          date="2026-12-15"
          setDate={() => undefined}
          teachers={[
            { name: '가나', email: 'a@x' },
            { name: '다라', email: 'b@x' }
          ]}
          canEdit
          bulk={o.bulk}
          cancelNote={o.cancelNote}
          level={o.level}
          store={store}
          now={() => at(14, 3)}
        />
      );
    });
    await flush();
  };
  const pick = async (label: string): Promise<void> => {
    const b = document.body.querySelector(`input[aria-label="${label}"]`) as HTMLInputElement;
    await click(b);
  };

  it('확인 창을 띄운 사이 흐름이 보낸 줄은 다시 보내지 않는다(다시 읽기)', async () => {
    const first = [failedRow({ Title: '감독|2026-12-15|b@x', ToEmail: 'b@x' }, '31', '"e"')];
    const after = [row({ Title: '감독|2026-12-15|b@x', ToEmail: 'b@x', Sent: true, SentAt: '2026-12-15 14:00' }, '31', '"f"')];
    let flowSent = false;
    const store = { rowsOn: jest.fn(async () => (flowSent ? after : first)), remove: jest.fn(), resend: jest.fn() };
    await mount(store);
    await click(button('못 보낸 분께 다시 보내기(1)'));
    // 확인 창을 보는 사이 흐름이 보냄
    flowSent = true;
    await click(button('다시 보내기'));
    expect(store.resend).not.toHaveBeenCalled();
    expect(text()).toContain('그사이 자동 보내기가 보냈거나 다른 화면에서 바뀐 1건은 다시 보내지 않았습니다');
  });

  it('다시 예약 때 읽은 판(etag)을 넘기고, 저장소가 changed(412)를 돌려주면 다시 보냈다고 하지 않는다', async () => {
    const rows = [failedRow({ Title: '감독|2026-12-15|b@x', ToEmail: 'b@x' }, '32', '"e32"')];
    const store = { rowsOn: jest.fn(async () => rows), remove: jest.fn(), resend: jest.fn(async () => ({ date: '2026-12-15', time: '14:10', moved: true, changed: true })) };
    await mount(store);
    await click(button('못 보낸 분께 다시 보내기(1)'));
    await click(button('다시 보내기'));
    expect(store.resend).toHaveBeenCalledTimes(1);
    expect((store.resend.mock.calls as unknown as [IRemindLogRow][])[0][0].etag).toBe('"e32"');
    expect(text()).toContain('못 보낸 0건을 다시 예약했습니다');
    expect(text()).toContain('1건은 다시 보내지 않았습니다');
  });

  it('골라 취소: 그사이 보낸 줄은 지우지 않고, 아직 보내기 전 줄은 읽은 판으로 지우며, 412(false)는 건드리지 않은 것으로 센다', async () => {
    const first = [
      row({ Title: '감독|2026-12-15|a@x', ToEmail: 'a@x', NotifyTime: '18:00', Sent: false }, '41', '"a1"'),
      row({ Title: '감독|2026-12-15|b@x', ToEmail: 'b@x', NotifyTime: '18:00', Sent: false }, '42', '"b1"')
    ];
    const after = [row({ Title: '감독|2026-12-15|a@x', ToEmail: 'a@x', NotifyTime: '18:00', Sent: true, SentAt: '2026-12-15 14:04' }, '41', '"a2"'), first[1]];
    let flowSent = false;
    const store = { rowsOn: jest.fn(async () => (flowSent ? after : first)), remove: jest.fn(async () => false), resend: jest.fn() };
    await mount(store, { cancelNote: '다시 저장하면 다시 걸립니다.' });
    await pick('가나 고르기');
    await pick('다라 고르기');
    await click(button('고른 2건 취소'));
    expect(text()).toContain('다시 저장하면 다시 걸립니다.');
    flowSent = true;
    await click(button('예약 취소하기'));
    expect(store.remove).toHaveBeenCalledTimes(1);
    expect(store.remove).toHaveBeenCalledWith('42', '"b1"');
    expect(text()).toContain('0건을 취소했습니다');
    expect(text()).toContain('2건은 건드리지 않았습니다');
  });

  it("예약 시각이 한참 지난 줄은 '안 감(흐름 확인)' 칸·경고 막대, 다시 보내기 대상. 머리글 단계는 level로", async () => {
    const rows = [row({ Title: '감독|2026-12-15|a@x', ToEmail: 'a@x', NotifyTime: '13:00', Sent: false }, '51')];
    const store = { rowsOn: jest.fn(async () => rows), remove: jest.fn(), resend: jest.fn(async () => ({ date: '2026-12-15', time: '14:10', moved: true })) };
    await mount(store, { level: 5 });
    expect(document.body.querySelector('h5')).not.toBeNull();
    expect(text()).toContain('안 감(자동 보내기 확인) 1');
    expect(text()).toContain('자동 보내기가 보낸 기록이 없습니다.');
    expect(text()).toContain('관리자에게');
    await click(button('못 보낸 분께 다시 보내기(1)'));
    await click(button('다시 보내기'));
    expect(store.resend).toHaveBeenCalledTimes(1);
  });
});

describe('R11C-3·R11C-4·R11F-6 지도 당번 저장·예약하기', () => {
  const kind = 'lunch';
  const mk = (o: Partial<IRemindItem> & { date: string; before: number; notifyDate: string; to: string }): IRemindItem => {
    const title = remindTitle({ cc: false, kind, date: o.date, before: o.before, rest: '지도 1' });
    return { cc: false, kind, rest: '지도 1', id: `i${++seq}`, title, sent: false, message: '<p>당번</p>', ...o };
  };
  const field = (x: IRemindItem): IRemindFields => ({ Title: x.title, NotifyDate: x.notifyDate, ToEmail: x.to, Message: x.message || '', Sent: false, Sender: '담당' });

  it('저녁 9시 뒤 저장(keepToday): 계획에서 빠진 오늘 당일 알림(방금 다시 보낸 줄)은 지우지 않는다', () => {
    const today0 = mk({ date: '2026-12-15', before: 0, notifyDate: '2026-12-15', to: 'a@x' });
    const res = reconcileReminders([today0], [], '2026-12-15', '2026-12-16', '2026-12-15');
    expect(res.remove).toEqual([]);
    // keepToday 없이(저녁 9시 전)는 계획에 없으면 지운다(예전 그대로)
    expect(reconcileReminders([today0], [], '2026-12-15', '2026-12-16').remove).toEqual([today0.id]);
  });

  it('멈춘 알림: 같은 계획이면 저장만으로는 다시 걸지 않고(kept), 당번이 바뀌어 계획에 없으면 지운다', () => {
    const stuck = mk({ date: '2026-12-17', before: 1, notifyDate: '2026-12-16', to: 'a@x', sent: true, failed: '실패 07:50', tries: 3 });
    const same = reconcileReminders([stuck], [field(stuck)], '2026-12-16');
    expect(same.add).toEqual([]);
    expect(same.remove).toEqual([]);
    const other: IRemindFields = { ...field(stuck), ToEmail: 'b@x' };
    const changed = reconcileReminders([stuck], [other], '2026-12-16');
    expect(changed.add.map((f) => f.ToEmail)).toEqual(['b@x']);
    expect(changed.remove).toEqual([stuck.id]);
  });

  it("멈춘 알림은 '이미 보낸 것'이 아니어서 '예약하기'로 다시 걸 수 있다. 정말 보낸 줄은 다시 걸지 않는다", () => {
    const stuck = mk({ date: '2026-12-17', before: 1, notifyDate: '2026-12-16', to: 'a@x', sent: true, failed: '실패 07:50', tries: 3 });
    const sent = { ...stuck, id: 'ok', failed: undefined, tries: undefined };
    expect(alreadySent(field(stuck), [stuck])).toBe(false);
    expect(alreadySent(field(stuck), [sent])).toBe(true);
    expect(scheduleAdds([field(stuck)], [stuck], '2026-12-16').adds).toHaveLength(1);
    expect(scheduleAdds([field(stuck)], [sent], '2026-12-16').adds).toHaveLength(0);
  });
});

describe('R11C-6 시험 감독 지금 바로 보내기 뒤 멈춘 예약', () => {
  it('방금 보낸 분·채널의 멈춘 줄만 고른다(보내기 전·정말 보낸 줄·다른 분은 그대로)', () => {
    const it = (o: Partial<IExamItem>): IExamItem => ({ id: `x${++seq}`, title: '감독|2026-12-15|a@x', notifyDate: '2026-12-15', to: 'a@x', sent: false, channel: false, message: '', ...o });
    const stuckA = it({ sent: true, failed: '실패 07:50', tries: 3 });
    const stuckB = it({ to: 'b@x', sent: true, failed: '실패 07:50', tries: 3 });
    const waitingA = it({});
    const okA = it({ sent: true });
    const stuckCh = it({ title: '감독채널|2026-12-15', to: 'channel|t|c', channel: true, sent: true, failed: '실패 07:50', tries: 3 });
    const items = [stuckA, stuckB, waitingA, okA, stuckCh];
    expect(stuckSentNow(items, ['A@x'], false).map((x) => x.id)).toEqual([stuckA.id]);
    expect(stuckSentNow(items, [], true).map((x) => x.id)).toEqual([stuckCh.id]);
  });
  it("R11U-4 오늘 시각이 없을 때 안내는 고른 칸의 선택지 이름대로", () => {
    expect(noTimeLeftText(true, false)).toContain("'지금 바로 보내기'");
    expect(noTimeLeftText(false, true)).toContain("'지금 바로 올리기'");
    expect(noTimeLeftText(true, true)).toContain("개인 채팅은 '지금 바로 보내기', 채널은 '지금 바로 올리기'");
  });
});

describe('R11U-1·R11C-9 TimePick(동작)', () => {
  let root: Root | undefined;
  let host: HTMLElement;
  beforeEach(() => {
    (globalThis as unknown as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
    host = document.createElement('div');
    document.body.appendChild(host);
  });
  afterEach(() => {
    act(() => {
      if (root) root.unmount();
    });
    root = undefined;
    document.body.innerHTML = '';
  });
  /** 부모처럼 값을 쥐고 있는 틀 */
  const Holder = (p: { start: string; min?: string; seen: string[] }): React.ReactElement => {
    const [v, setV] = React.useState(p.start);
    return (
      <TimePick
        label="예약 시각"
        value={v}
        min={p.min}
        onChange={(x) => {
          p.seen.push(x);
          setV(x);
        }}
      />
    );
  };
  const render = async (el: React.ReactElement): Promise<void> => {
    if (!root) root = createRoot(host);
    await act(async () => {
      root!.render(el);
    });
    await flush();
  };
  const sel = (): HTMLSelectElement[] => Array.from(host.querySelectorAll('select'));

  it('오늘을 골라 min 때문에 옮긴 값은, 다른 날을 고르면(min 없어짐) 사용자가 고른 값으로 돌아간다', async () => {
    const seen: string[] = [];
    await render(<Holder start="07:30" seen={seen} />);
    expect(seen).toEqual([]);
    await render(<Holder start="07:30" min="14:20" seen={seen} />);
    expect(seen[seen.length - 1]).toBe('14:20');
    expect(sel()[0].value).toBe('14');
    // 12회차(R12U-10): 시각은 말로, 조사는 '으로'
    expect(host.textContent).toContain('오늘은 14시 20분부터 예약할 수 있어 14시 20분으로 맞췄습니다(다른 날을 고르면 7시 30분으로 돌아갑니다)');
    await render(<Holder start="07:30" seen={seen} />);
    expect(seen[seen.length - 1]).toBe('07:30');
    expect(sel()[0].value).toBe('07');
    expect(host.textContent).not.toContain('맞췄습니다');
  });

  it('10분 단위가 아닌 옛 값(07:35)은 보이는 값(07:30)으로 맞춰 알린다(보이는 값과 저장 값이 같게)', async () => {
    const seen: string[] = [];
    await render(<Holder start="07:35" seen={seen} />);
    expect(seen).toEqual(['07:30']);
    expect(sel()[1].value).toBe('30');
  });

  it('시 칸에 이름표가 걸린다(Label htmlFor)', async () => {
    await render(<Holder start="07:30" seen={[]} />);
    const label = host.querySelector('label') as HTMLLabelElement;
    expect(label.htmlFor).toBe(sel()[0].id);
  });
});

describe('R11C-1·R11C-10 지도 당번 예약 현황 취소(동작)', () => {
  let root: Root | undefined;
  let host: HTMLElement;
  beforeEach(() => {
    (globalThis as unknown as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
    host = document.createElement('div');
    document.body.appendChild(host);
  });
  afterEach(() => {
    act(() => {
      if (root) root.unmount();
    });
    root = undefined;
    document.body.innerHTML = '';
  });
  const LUNCH = DUTY_KINDS.find((k) => k.key === 'lunch')!;

  it("'이 기간 예약 모두 취소'는 확인 뒤 다시 읽어, 그사이 흐름이 보낸 알림은 지우지 않는다. 확인 창에 다시 걸리는 경우를 알린다", async () => {
    const title = remindTitle({ cc: false, kind: LUNCH.key, date: '2026-12-21', before: 1, rest: '지도 1' });
    const waiting: IRemindItem = { cc: false, kind: LUNCH.key, date: '2026-12-21', before: 1, rest: '지도 1', id: 'w1', title, notifyDate: '2026-12-18', to: 'a@x', sent: false };
    const title2 = remindTitle({ cc: false, kind: LUNCH.key, date: '2026-12-22', before: 1, rest: '지도 1' });
    const waiting2: IRemindItem = { ...waiting, id: 'w2', title: title2, date: '2026-12-22', notifyDate: '2026-12-21', to: 'b@x' };
    let flowSent = false;
    const reminders = {
      // 확인 창을 보는 사이 w1을 흐름이 이미 보냄
      itemsOn: jest.fn(async () => (flowSent ? [{ ...waiting, sent: true }, waiting2] : [waiting, waiting2])),
      replace: jest.fn(),
      // 13회차(R13C-1): 취소는 412를 다시 읽어 가리는 cancel(결과 'removed'·'sent'·'kept')로
      cancel: jest.fn(async () => 'removed')
    };
    const teachers = [
      { id: 't1', name: '가나', email: 'a@x' },
      { id: 't2', name: '다라', email: 'b@x' }
    ];
    const ctx: Record<string, unknown> = {
      data: { me: { id: 'me', mail: 'mgr@x', userPrincipalName: 'mgr@x', displayName: '담당' }, settings: { duty: { remind: { lunch: { days: [1], cc: false } } } }, settingsLoc: {} },
      graph: {},
      config: {},
      appName: '앱',
      onSettings: jest.fn(),
      store: { load: jest.fn(async () => undefined), book: undefined },
      reminders,
      book: { days: [], requests: [], teachers: [], kindTeachers: {}, files: {} },
      teachers,
      myName: '담당',
      hom: [],
      who: { name: '담당', homonyms: [] },
      admin: true,
      myKinds: [LUNCH],
      today: '2026-12-14',
      refresh: jest.fn(),
      slots: () => [{ name: '지도 1' }],
      findTeacher: (name: string) => teachers.find((t) => t.name === name),
      sharedMails: () => ({ emails: [], names: [], missing: [] }),
      chat: jest.fn(async () => true),
      reschedule: jest.fn(),
      offDay: () => false
    };
    const Notice = DutyViewParts.NoticeTab as unknown as React.FC<Record<string, unknown>>;
    root = createRoot(host);
    await act(async () => {
      root!.render(<Notice {...ctx} />);
    });
    await flush();
    await click(button('이 기간 예약 모두 취소'));
    expect(text()).toContain("당번표를 다시 저장하거나 '예약하기'를 누르면 다시 걸립니다");
    flowSent = true;
    await click(button('예약 알림 취소하기'));
    expect(reminders.cancel).toHaveBeenCalledTimes(1);
    // 12회차(R12C-10): 다시 읽은 줄의 판(etag)을 넘긴다(가짜 줄은 판이 없어 undefined)
    // 14회차(R14C-2): 읽을 때의 줄(내용)도 넘긴다
    expect(reminders.cancel).toHaveBeenCalledWith('w2', undefined, expect.objectContaining({ id: 'w2' }));
    expect(text()).toContain('예약 알림 1건을 취소했습니다. 그사이 자동 보내기가 보냈거나 이미 없어진 1건은 건드리지 않았습니다.');
  });

  it("R11C-10(R10X-8 동작): 저녁 9시가 지나 '예약하기'를 누르면 오늘 당번의 '당일 아침' 알림은 걸지 않고, 내일 것은 건다", async () => {
    const run = async (h: number, m: number): Promise<string[]> => {
      jest.useFakeTimers({ now: new Date(2026, 11, 15, h, m), doNotFake: ['nextTick', 'setImmediate', 'queueMicrotask', 'setTimeout', 'clearTimeout', 'setInterval', 'clearInterval'] });
      try {
        const adds: IRemindFields[][] = [];
        const cell = (date: string): { date: string; cells: { [k: string]: string }; rows: object; note: string } => ({ date, cells: { [`${LUNCH.key}/지도 1`]: '가나' }, rows: {}, note: '' });
        const teachers = [{ id: 't1', name: '가나', email: 'a@x' }];
        const ctx: Record<string, unknown> = {
          data: { me: { id: 'me', mail: 'mgr@x', userPrincipalName: 'mgr@x', displayName: '담당' }, settings: { duty: { remind: { lunch: { days: [0], cc: false } } } }, settingsLoc: {} },
          graph: {},
          config: {},
          appName: '앱',
          onSettings: jest.fn(),
          store: { load: jest.fn(async () => undefined), book: undefined },
          reminders: {
            itemsOn: jest.fn(async () => []),
            replace: jest.fn(async (a: IRemindFields[], r: string[]) => {
              adds.push(a);
              return { added: a.length, removed: r.length, total: a.length, stopped: false, leftover: 0, failedRemove: 0 };
            }),
            remove: jest.fn()
          },
          book: { days: [cell('2026-12-15'), cell('2026-12-16')], requests: [], teachers: [], kindTeachers: {}, files: {} },
          teachers,
          myName: '담당',
          hom: [],
          who: { name: '담당', homonyms: [] },
          admin: true,
          myKinds: [LUNCH],
          today: '2026-12-15',
          refresh: jest.fn(),
          slots: () => [{ name: '지도 1' }],
          findTeacher: (name: string) => teachers.find((t) => t.name === name),
          sharedMails: () => ({ emails: [], names: [], missing: [] }),
          chat: jest.fn(async () => true),
          reschedule: jest.fn(),
          offDay: () => false
        };
        const Notice = DutyViewParts.NoticeTab as unknown as React.FC<Record<string, unknown>>;
        root = createRoot(host);
        await act(async () => {
          root!.render(<Notice {...ctx} />);
        });
        await flush();
        // 기간을 오늘~내일로
        const setDate = async (label: string, v: string): Promise<void> => {
          const el = document.body.querySelector(`input[aria-label="${label}"]`) as HTMLInputElement;
          const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!;
          await act(async () => {
            setter.call(el, v);
            el.dispatchEvent(new Event('input', { bubbles: true }));
          });
          await flush();
        };
        await setDate('시작 날짜', '2026-12-15');
        await setDate('끝 날짜', '2026-12-16');
        await click(button('예약하기'));
        const ok = buttons().filter((b) => (b.textContent || '').trim() === '예약하기');
        await click(ok[ok.length - 1]);
        return (adds[0] || []).map((f) => f.NotifyDate);
      } finally {
        act(() => {
          if (root) root.unmount();
        });
        root = undefined;
        // 확인 창 층 등 다른 것만 치우고 host는 그대로 둔다
        Array.from(document.body.children).forEach((c) => {
          if (c !== host) c.remove();
        });
        jest.useRealTimers();
      }
    };
    expect(await run(20, 50)).toEqual(['2026-12-15', '2026-12-16']);
    expect(await run(21, 5)).toEqual(['2026-12-16']);
  });
});
