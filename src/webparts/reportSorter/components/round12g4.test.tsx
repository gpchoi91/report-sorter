/**
 * @jest-environment jsdom
 */
/**
 * 12회차 g4 시험(예약 알림 자료를 잃거나 두 번 보내지 않게. 가짜 값만 씀. 실제 학교 시스템에는 보내지 않는다. 이름·메일은 지어낸 값)
 *  R12C-4  같은 알림의 안 감·못 보냄 줄이 여럿이면 서로 막지 않고 번호가 가장 뒤인 줄 하나만 다시 보냄
 *  R12C-5  시험 감독 바꿔 걸기·지금 바로 보내기: 옛 예약을 잡고(흐름이 못 집게) 새 일 뒤 마무리, 실패하면 되돌림
 *  R12C-6  저녁 9시 뒤에는 오늘 아침·낮 알림(수업 변경·시험 감독 등)을 다시 보내지 않음
 *  R12C-10 If-Match 400이면 판을 다시 읽어 같을 때만, 당번 예약 취소·시험 감독 '보냄' 적기에도 판을 건다
 *  R12F-5  방금 건 알림은 '안 감'이 아니라 '예약 중 · 곧 감'
 *  R12F-11 '보내지 않음'을 못 보냄 칸에 적는 줄은 실패 횟수 1(2.4.1로 되돌려도 '보냄'으로 읽혀 다시 가지 않음)
 *  R12U-10·13·14·17 화면 글
 */
import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { IRawRemind, IRemindLogRow, logStatus, overdue, resendPlan, resendSkip, statusText, toLogRow } from '../services/remindLog';
import { CLAIM_MARK, DutyReminders, ifMatchCall, sameEtag } from '../services/dutyRemind';
import { QUIET_SENT_AT, quietWithoutSentAt } from '../services/classChange';
import { ExamSender, IExamItem, IOldRows, dueSoon, replaceOldRows } from '../services/examSend';
import { RemindQueue } from '../services/remindQueue';
import { reserveBlockedText, spokenTime, spokenTimeRo } from '../services/timePick';
import { RemindLog, resendSkipText } from './RemindLog';

const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;

const at = (h: number, m: number, d: number = 15): Date => new Date(2026, 11, d, h, m);
const iso = (d: Date): string => d.toISOString();
const raw = (f: IRawRemind['fields'], id: string, more: Partial<IRawRemind> = {}): IRawRemind => ({
  id,
  fields: { NotifyDate: '2026-12-15', ToEmail: 'a@x', Message: '<p>안내</p>', ...f },
  ...more
});
const row = (f: IRawRemind['fields'], id: string, more: Partial<IRawRemind> = {}): IRemindLogRow => toLogRow(raw(f, id, more));
/** 흐름이 3번 실패해 멈춘 줄 */
const failed = (f: IRawRemind['fields'], id: string): IRemindLogRow => row({ Sent: true, SendError: '실패 07:50', Tries: 3, ...f }, id);
/** 보냄 = 아니요로 남은 줄(오래 전에 걸어 지금은 '안 감') */
const missed = (f: IRawRemind['fields'], id: string): IRemindLogRow => row({ Sent: false, ...f }, id, { createdDateTime: iso(at(6, 0)) });
const err = (status: number): Error => Object.assign(new Error(`HTTP ${status}`), { status });

const flush = async (): Promise<void> => {
  for (let i = 0; i < 10; i++) {
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 0));
    });
  }
};

describe('R12C-4 같은 알림의 다시 보낼 줄이 여럿이면 하나만(서로 막지 않음)', () => {
  const T = { Title: '감독|2026-12-15|a@x' };
  const cases: [string, IRemindLogRow, IRemindLogRow][] = [
    ['안 감 + 안 감', missed(T, '11'), missed(T, '12')],
    ['안 감 + 못 보냄', missed(T, '11'), failed(T, '12')],
    ['못 보냄 + 안 감', failed(T, '11'), missed(T, '12')],
    ['못 보냄 + 못 보냄', failed(T, '11'), failed(T, '12')]
  ];
  cases.forEach(([name, a, b]) => {
    it(`${name}: 번호가 뒤인 줄 하나만 다시 보낸다(읽은 순서와 상관없이)`, () => {
      const now = at(14, 0);
      expect(logStatus(a, now).state).not.toBe('waiting');
      expect(logStatus(b, now).state).not.toBe('waiting');
      expect(resendPlan([a, b], now).targets.map((x) => x.id)).toEqual(['12']);
      expect(resendPlan([b, a], now).targets.map((x) => x.id)).toEqual(['12']);
      expect(resendSkip(a, [a, b], now)).toBe('dup');
      expect(resendSkip(b, [a, b], now)).toBeUndefined();
    });
  });
  it('번호가 10을 넘어도 수로 견준다(9 < 10)', () => {
    const now = at(14, 0);
    const a = failed(T, '9');
    const b = failed(T, '10');
    expect(resendPlan([a, b], now).targets.map((x) => x.id)).toEqual(['10']);
  });
});

describe("R12F-5 방금 건 알림은 '안 감'이 아니다(걸어 둔 때와 흐름 주기를 함께 봄)", () => {
  it('toLogRow가 고친 때(없으면 만든 때)를 읽는다', () => {
    expect(row({}, '1', { createdDateTime: '2026-12-15T06:00:00Z' }).changedAt).toBe(Date.parse('2026-12-15T06:00:00Z'));
    expect(row({}, '1', { createdDateTime: '2026-12-15T06:00:00Z', lastModifiedDateTime: '2026-12-15T07:00:00Z' }).changedAt).toBe(Date.parse('2026-12-15T07:00:00Z'));
    expect(row({}, '1').changedAt).toBeUndefined();
  });
  it('15:00에 건 오늘 07:30 알림: 15:03은 예약 중 · 곧 감, 15:20(15:00 흐름부터 20분)부터 안 감', () => {
    const r = row({ Sent: false, NotifyTime: '07:30' }, '1', { createdDateTime: iso(at(15, 0)) });
    const s = logStatus(r, at(15, 3));
    expect(s.state).toBe('waiting');
    expect(statusText(s)).toBe('예약 중 · 곧 감');
    expect(logStatus(r, at(15, 19)).state).toBe('waiting');
    expect(logStatus(r, at(15, 20)).state).toBe('missed');
  });
  it('15:03에 건 줄은 15:10 흐름부터 센다(15:29까지 예약 중)', () => {
    const r = row({ Sent: false }, '1', { createdDateTime: iso(at(15, 3)) });
    expect(overdue(r, at(15, 29))).toBe(false);
    expect(overdue(r, at(15, 30))).toBe(true);
  });
  it('예약 시각 전에 걸어 둔 줄은 예약 시각으로 센다(예전과 같음), 고친 때를 모르면 예약 시각만', () => {
    const r = row({ Sent: false, NotifyTime: '09:00' }, '1', { createdDateTime: iso(at(6, 0)) });
    expect(logStatus(r, at(8, 59)).state).toBe('waiting');
    expect(statusText(logStatus(r, at(9, 5)))).toBe('예약 중 · 곧 감');
    expect(logStatus(r, at(9, 20)).state).toBe('missed');
    expect(logStatus(row({ Sent: false, NotifyTime: '09:00' }, '2'), at(9, 20)).state).toBe('missed');
  });
  it('지난 날 줄은 언제 걸었든 안 감', () => {
    const r = row({ Sent: false, NotifyDate: '2026-12-14' }, '1', { createdDateTime: iso(at(15, 0)) });
    expect(logStatus(r, at(15, 3)).state).toBe('missed');
  });
  it('방금 다시 보낸 줄(고친 때가 지금)도 다음 흐름까지 예약 중이라 다시 보내기 대상이 아니다', () => {
    const r = row({ Sent: false, NotifyTime: '14:10', SendError: '실패 07:50', Tries: 3 }, '1', { lastModifiedDateTime: iso(at(14, 2)) });
    expect(logStatus(r, at(14, 12)).state).toBe('waiting');
    expect(resendPlan([r], at(14, 12)).targets).toEqual([]);
  });
});

describe('R12C-6 저녁 9시 뒤 오늘 아침·낮 알림은 다시 보내지 않음(모든 종류)', () => {
  const night = at(21, 30);
  it('수업 변경·시험 감독·연수 독촉의 오늘 07:30 줄은 night', () => {
    expect(resendSkip(failed({ Title: '가나 2026-12-15' }, '1'), [], night)).toBe('night');
    expect(resendSkip(failed({ Title: '감독|2026-12-15|a@x' }, '2'), [], night)).toBe('night');
    expect(resendSkip(failed({ Title: '연수|t7|a@x' }, '3'), [], night)).toBe('night');
  });
  it('저녁 9시 전에는 그대로 다시 보낸다', () => {
    expect(resendSkip(failed({ Title: '가나 2026-12-15' }, '1'), [], at(20, 50))).toBeUndefined();
  });
  it('밤 시각(22:00)으로 건 오늘 줄, 며칠 전에 미리 알리는 당번 알림은 night가 아니다', () => {
    expect(resendSkip(failed({ Title: '감독|2026-12-15|a@x', NotifyTime: '22:00' }, '1'), [], night)).toBeUndefined();
    expect(resendSkip(failed({ Title: '당번|지도|2026-12-16|1|a@x' }, '2'), [], night)).toBeUndefined();
    expect(resendSkip(failed({ Title: '당번|지도|2026-12-15|0|a@x' }, '3'), [], night)).toBe('night');
  });
  it('확인 창 글', () => {
    expect(resendSkipText({ past: 0, pastAhead: 0, late: 0, night: 2, dup: 0, unsure: 0 })).toContain('저녁 9시가 지나 오늘 아침·낮에 갈 알림 2건은 다시 보내지 않습니다');
  });
});

describe('R12C-5 시험 감독 옛 예약 바꾸기(잡기 → 새 일 → 마무리)', () => {
  const ex = (o: Partial<IExamItem>): IExamItem => ({ id: 'o1', title: '감독|2026-12-15|a@x', notifyDate: '2026-12-15', to: 'a@x', sent: false, channel: false, message: '', ...o });
  type Fake = IOldRows & { log: string[] };
  const fake = (claim: (x: IExamItem) => Promise<'ok' | 'sent' | 'gone'> = async () => 'ok'): Fake => {
    const log: string[] = [];
    return {
      log,
      claim: jest.fn(async (x: IExamItem) => {
        log.push(`claim ${x.id}`);
        return claim(x);
      }),
      release: jest.fn(async (x: IExamItem) => {
        log.push(`release ${x.id}`);
      }),
      remove: jest.fn(async (id: string) => {
        log.push(`remove ${id}`);
        return true;
      }),
      markSentNow: jest.fn(async (id: string) => {
        log.push(`sent ${id}`);
        return true;
      })
    } as unknown as Fake;
  };
  const step = (log: string[], name: string): (() => Promise<void>) => async () => {
    log.push(name);
  };

  it('바꿔 걸기: 잡은 뒤 새 예약, 그다음 옛 예약 지우기(새 예약 전에 지우지 않음)', async () => {
    const s = fake();
    const r = await replaceOldRows(s, [ex({ id: 'o1' }), ex({ id: 'o2' })], step(s.log, 'add'), 'delete');
    expect(r.ok).toBe(true);
    expect(s.log).toEqual(['claim o1', 'claim o2', 'add', 'remove o1', 'remove o2']);
  });
  it("지금 보내기: 잡은 뒤 보내고, 옛 예약은 '보냄'으로", async () => {
    const s = fake();
    const r = await replaceOldRows(s, [ex({ id: 'o1' })], step(s.log, 'send'), 'sent');
    expect(r.ok).toBe(true);
    expect(s.log).toEqual(['claim o1', 'send', 'sent o1']);
  });
  it('새 일이 실패하면 잡은 옛 예약을 되돌린다(예약을 잃지 않음)', async () => {
    const s = fake();
    const r = await replaceOldRows(s, [ex({ id: 'o1' })], async () => {
      throw new Error('보내기 실패');
    }, 'delete');
    expect(r.ok).toBe(false);
    expect(s.log).toEqual(['claim o1', 'release o1']);
  });
  it('잡기 전에 흐름이 이미 보냈으면 새 일을 하지 않는다(두 번 가지 않음)', async () => {
    const s = fake(async (x) => (x.id === 'o2' ? 'sent' : 'ok'));
    const act = jest.fn(async () => undefined);
    const r = await replaceOldRows(s, [ex({ id: 'o1' }), ex({ id: 'o2' })], act, 'sent');
    expect(act).not.toHaveBeenCalled();
    expect(r.raced).toBe(1);
    expect(r.ok).toBe(false);
    expect(s.log).toEqual(['claim o1', 'claim o2', 'release o1']);
  });
  it('잡기가 실패하면 새 일을 하지 않고 잡은 줄을 되돌린다', async () => {
    const s = fake(async (x) => {
      if (x.id === 'o2') throw err(503);
      return 'ok';
    });
    const act = jest.fn(async () => undefined);
    const r = await replaceOldRows(s, [ex({ id: 'o1' }), ex({ id: 'o2' })], act, 'delete');
    expect(act).not.toHaveBeenCalled();
    expect(r.error).toBeDefined();
    expect(s.log).toEqual(['claim o1', 'claim o2', 'release o1']);
  });
  it('dueSoon: 예약 시각이 10분 안이거나 지난 줄만', () => {
    expect(dueSoon({ notifyDate: '2026-12-15', time: '07:30' }, at(7, 20))).toBe(true);
    expect(dueSoon({ notifyDate: '2026-12-15', time: '07:30' }, at(7, 19))).toBe(false);
    expect(dueSoon({ notifyDate: '2026-12-15' }, at(9, 0))).toBe(true);
    expect(dueSoon({ notifyDate: '2026-12-16', time: '07:30' }, at(23, 0))).toBe(false);
    expect(dueSoon({ notifyDate: '2026-12-14', time: '07:30' }, at(1, 0))).toBe(true);
  });

  const sender = (call: jest.Mock): ExamSender => {
    const s = new ExamSender({ call } as never, {} as never);
    (s as unknown as { list: { ref: unknown } }).list.ref = Promise.resolve({ siteId: 's', listId: 'l', webUrl: '' });
    return s;
  };
  const rawExam = (f: Record<string, unknown>, eTag: string): unknown => ({
    id: 'o1',
    eTag,
    fields: { Title: '감독|2026-12-15|a@x', NotifyDate: '2026-12-15', ToEmail: 'a@x', Message: '', ...f }
  });
  it('ExamSender.claim: 읽은 판을 걸어 보냄 = 예 + 잡음 표시', async () => {
    const call = jest.fn(async () => undefined);
    expect(await sender(call).claim(ex({ etag: '"e,1"' }))).toBe('ok');
    expect(call).toHaveBeenCalledWith('PATCH', '/sites/s/lists/l/items/o1/fields', { Sent: true, SendError: CLAIM_MARK }, { 'If-Match': '"e,1"' }, undefined, undefined, { noRetry: true });
  });
  it("ExamSender.claim: 412면 다시 읽어 흐름이 보냈으면 'sent'(잡지 않음)", async () => {
    const call = jest.fn(async (m: string) => {
      if (m === 'PATCH') throw err(412);
      return rawExam({ Sent: true, SentAt: '2026-12-15 07:30' }, '"e,2"');
    });
    expect(await sender(call as unknown as jest.Mock).claim(ex({ etag: '"e,1"' }))).toBe('sent');
    expect(call.mock.calls.filter((c) => c[0] === 'PATCH')).toHaveLength(1);
  });
  it('ExamSender.claim: 412인데 아직 안 보냄(실패 한 번 적힘)이면 새 판으로 다시 잡는다', async () => {
    let n = 0;
    const call = jest.fn(async (m: string, _u: string, _b: unknown, h?: Record<string, string>) => {
      if (m === 'PATCH' && n++ === 0) throw err(412);
      if (m === 'GET') return rawExam({ Sent: false, SendError: '실패 07:30', Tries: 1 }, '"e,2"');
      return h;
    });
    expect(await sender(call as unknown as jest.Mock).claim(ex({ etag: '"e,1"' }))).toBe('ok');
    const patches = call.mock.calls.filter((c) => c[0] === 'PATCH');
    expect(patches[1][3]).toEqual({ 'If-Match': '"e,2"' });
  });
  it("ExamSender.claim: 그사이 지워졌으면 'gone'", async () => {
    const call = jest.fn(async () => {
      throw err(404);
    });
    expect(await sender(call).claim(ex({ etag: '"e,1"' }))).toBe('gone');
  });
  it('ExamSender.release: 원래 실패 표시·횟수로 되돌린다(13회차: 다시 읽어 아직 잡힌 줄일 때만 그 판으로)', async () => {
    const call = jest.fn(async (m: string) => (m === 'GET' ? rawExam({ Sent: true, SendError: CLAIM_MARK, Tries: 3 }, '"e,5"') : undefined));
    await sender(call as unknown as jest.Mock).release(ex({ failed: '실패 07:50', tries: 3 }));
    expect(call).toHaveBeenCalledWith('PATCH', '/sites/s/lists/l/items/o1/fields', { Sent: false, SendError: '실패 07:50', Tries: 3 }, { 'If-Match': '"e,5"' }, undefined, undefined, { noRetry: true });
  });

  it("잡다 멈춘 줄은 '확인 필요(바꾸다 멈춤)', 다시 보내기에서 빠지고 같은 알림의 다른 줄도 막는다", () => {
    const now = at(14, 0);
    // 16회차(R16C-5): 고친 때를 모르면 '바꾸는 중'이라, 멈춘 줄은 15분 넘게 지난 고친 때를 준다
    const held = row({ Title: '감독|2026-12-15|a@x', Sent: true, SendError: CLAIM_MARK }, '21', { lastModifiedDateTime: at(13, 0).toISOString() });
    const s = logStatus(held, now);
    expect(s.state).toBe('failed');
    expect(statusText(s)).toBe('확인 필요(바꾸다 멈춤)');
    expect(resendSkip(held, [held], now)).toBe('unsure');
    const other = failed({ Title: '감독|2026-12-15|a@x' }, '22');
    expect(resendSkip(other, [held, other], now)).toBe('dup');
    expect(resendPlan([held, other], now).targets).toEqual([]);
    expect(resendSkipText({ past: 0, pastAhead: 0, late: 0, night: 0, dup: 0, unsure: 1 })).toContain('앱이 바꾸다 멈춰 갔는지 알 수 없는 1건은 다시 보내지 않습니다');
  });
});

describe('R12C-10 If-Match(판) 걸기', () => {
  const graphOf = (call: jest.Mock): never => ({ call } as never);
  it('sameEtag: 따옴표·W/ 모양 차이는 무시, 판 번호가 다르면 다름', () => {
    expect(sameEtag('"{AB12CD34-0000-4000-8000-000000000001},3"', 'W/"ab12cd34-0000-4000-8000-000000000001,3"')).toBe(true);
    expect(sameEtag('"{AB12CD34-0000-4000-8000-000000000001},3"', '"{AB12CD34-0000-4000-8000-000000000001},4"')).toBe(false);
    expect(sameEtag(undefined, '"e,1"')).toBe(false);
  });
  it('400이면 지금 판을 읽어 같을 때만 걸지 않고 한 번 더', async () => {
    const call = jest.fn(async () => ({ eTag: '"e,3"' }));
    const fn = jest.fn(async (h?: Record<string, string>) => {
      if (h) throw err(400);
      return 'done';
    });
    expect(await ifMatchCall(graphOf(call), '/p', '"e,3"', fn)).toBe('done');
    expect(fn).toHaveBeenCalledTimes(2);
    expect(call).toHaveBeenCalledWith('GET', '/p?$select=id,eTag');
  });
  it('400인데 판이 바뀌었으면 412로 던지고 걸지 않은 쓰기를 하지 않는다', async () => {
    const call = jest.fn(async () => ({ eTag: '"e,4"' }));
    const fn = jest.fn(async (h?: Record<string, string>) => {
      if (h) throw err(400);
      return 'done';
    });
    await expect(ifMatchCall(graphOf(call), '/p', '"e,3"', fn)).rejects.toMatchObject({ status: 412 });
    expect(fn).toHaveBeenCalledTimes(1);
  });
  it('판이 없으면 걸지 않고 한 번', async () => {
    const call = jest.fn();
    const fn = jest.fn(async () => 'done');
    expect(await ifMatchCall(graphOf(call), '/p', undefined, fn)).toBe('done');
    expect(fn).toHaveBeenCalledWith();
    expect(call).not.toHaveBeenCalled();
  });

  const duty = (call: jest.Mock): DutyReminders => {
    const s = new DutyReminders({ call } as never, {} as never);
    (s as unknown as { ref: unknown }).ref = Promise.resolve({ siteId: 's', listId: 'l', webUrl: '' });
    return s;
  };
  it('DutyReminders.remove: 판을 걸고, 412면 지우지 않고 false', async () => {
    const ok = jest.fn(async () => undefined);
    expect(await duty(ok).remove('7', '"e,1"')).toBe(true);
    expect(ok).toHaveBeenCalledWith('DELETE', '/sites/s/lists/l/items/7', undefined, { 'If-Match': '"e,1"' }, undefined, undefined, { noRetry: true });
    const c412 = jest.fn(async () => {
      throw err(412);
    });
    expect(await duty(c412).remove('7', '"e,1"')).toBe(false);
  });
  it('ExamSender.markSentNow: 판을 걸고, 412면 건드리지 않고 false', async () => {
    const s = (call: jest.Mock): ExamSender => {
      const x = new ExamSender({ call } as never, {} as never);
      (x as unknown as { list: { ref: unknown } }).list.ref = Promise.resolve({ siteId: 's', listId: 'l', webUrl: '' });
      return x;
    };
    const ok = jest.fn(async () => undefined);
    expect(await s(ok).markSentNow('7', at(9, 5), '"e,1"')).toBe(true);
    expect(ok).toHaveBeenCalledWith('PATCH', '/sites/s/lists/l/items/7/fields', { SentAt: '2026-12-15 09:05', SendError: '', Tries: 0, Sent: true }, { 'If-Match': '"e,1"' }, undefined, undefined, { noRetry: true });
    const c412 = jest.fn(async () => {
      throw err(412);
    });
    expect(await s(c412).markSentNow('7', at(9, 5), '"e,1"')).toBe(false);
  });

  const queue = (call: jest.Mock): RemindQueue => {
    const q = new RemindQueue({ call } as never, {} as never);
    (q as unknown as { ref: unknown }).ref = { siteId: 's', listId: 'l', webUrl: '' };
    return q;
  };
  it('수업 변경 RemindQueue.update: 판을 걸고, 412면 고치지 않고 알 수 있는 오류', async () => {
    const ok = jest.fn(async () => undefined);
    await queue(ok).update('7', { Message: '새' }, '"e,1"');
    expect(ok).toHaveBeenCalledWith('PATCH', '/sites/s/lists/l/items/7/fields', { Message: '새' }, { 'If-Match': '"e,1"' }, undefined, undefined, { noRetry: true });
    const c412 = jest.fn(async () => {
      throw err(412);
    });
    await expect(queue(c412).update('7', { Message: '새' }, '"e,1"')).rejects.toMatchObject({ status: 412 });
  });
  it("수업 변경 RemindQueue.remove: 412이고 다시 읽기도 못 하면 지우지 않고 'unread'(13회차: 성공으로 삼키지 않음, 15회차: 까닭 '확인하지 못함')", async () => {
    const c412 = jest.fn(async () => {
      throw err(412);
    });
    await expect(queue(c412).remove('7', '"e,1"')).resolves.toBe('unread');
    expect(c412.mock.calls.filter((c) => (c as unknown[])[0] === 'DELETE')).toHaveLength(1);
  });
});

describe("R12F-11 '보내지 않음'을 못 보냄 칸에 적는 줄(되돌리기 대비)", () => {
  /** 2.4.1 기록 화면의 상태 읽기(보내지 않음을 모름) 그대로 옮김 */
  const v241 = (r: { sent?: boolean; failed?: string; tries?: number; sentAt?: string }): string => {
    const tries = r.tries || 0;
    if (!r.sent) return 'waiting';
    if (r.sentAt) return 'sent';
    if (r.failed && (tries <= 0 || tries >= 3)) return 'failed';
    return 'sent';
  };
  it('실패 횟수 1을 함께 적어 2.4.1은 보냄으로, 이 버전은 보내지 않음으로 읽는다', () => {
    const f = quietWithoutSentAt({ Title: '가나 2026-12-15', Sent: true, SentAt: QUIET_SENT_AT });
    expect(f).toEqual({ Title: '가나 2026-12-15', Sent: true, SendError: QUIET_SENT_AT, Tries: 1 });
    const r = row(f as IRawRemind['fields'], '1');
    expect(v241(r)).toBe('sent');
    expect(logStatus(r, at(9, 0)).state).toBe('quiet');
    expect(resendPlan([r], at(9, 0)).targets).toEqual([]);
  });
  it('실패 횟수 열도 없는 목록이면 빼고 적는다', () => {
    expect(quietWithoutSentAt({ Sent: true, SentAt: QUIET_SENT_AT }, false)).toEqual({ Sent: true, SendError: QUIET_SENT_AT });
  });
});

describe('R12U-10·17 시각 글', () => {
  it('spokenTime·spokenTimeRo', () => {
    expect(spokenTime('14:20')).toBe('14시 20분');
    expect(spokenTime('07:00')).toBe('7시');
    expect(spokenTimeRo('14:20')).toBe('14시 20분으로');
    expect(spokenTimeRo('07:00')).toBe('7시로');
  });
  it('예약을 걸 수 없을 때 안내는 고른 칸의 선택지 이름대로', () => {
    expect(reserveBlockedText('오늘', true, false)).toContain("'지금 바로 보내기'를 고르거나");
    expect(reserveBlockedText('오늘', false, true)).toContain("'지금 바로 올리기'를 고르거나");
    expect(reserveBlockedText('오늘', true, true)).toContain("개인 채팅은 '지금 바로 보내기', 채널은 '지금 바로 올리기'");
    expect(reserveBlockedText('오늘', true, false)).toContain('오늘 예약은 걸 수 없습니다');
  });
});

describe('R12U-13·14 기록 화면 글(동작)', () => {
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
  const mount = async (rows: IRemindLogRow[], o: { subtitle?: string; now?: Date } = {}): Promise<void> => {
    const store = { rowsOn: jest.fn(async () => rows), remove: jest.fn(), resend: jest.fn() };
    root = createRoot(host);
    await act(async () => {
      root!.render(
        <RemindLog
          graph={{} as never}
          config={{} as never}
          what="감독 예약"
          feature="exam"
          match={() => true}
          date="2026-12-15"
          setDate={() => undefined}
          teachers={[{ name: '가나', email: 'a@x' }]}
          canEdit
          subtitle={o.subtitle}
          store={store}
          now={() => o.now || at(15, 3)}
        />
      );
    });
    await flush();
  };
  const text = (): string => document.body.textContent || '';

  it("방금 건 오늘 알림은 '안 감' 막대가 뜨지 않고 '곧 감'으로 보인다(R12F-5)", async () => {
    await mount([row({ Title: '감독|2026-12-15|a@x', Sent: false }, '1', { createdDateTime: iso(at(15, 0)) })]);
    expect(text()).toContain('예약 중 · 곧 감');
    expect(text()).not.toContain('보낸 기록이 없는');
    expect(text()).not.toContain('안 감(');
  });
  it("선생님 화면 글에 '흐름' 대신 '자동 보내기', 줄마다 '보낸 기록이라' 글은 없음", async () => {
    await mount([
      missed({ Title: '감독|2026-12-15|a@x' }, '1'),
      row({ Title: '감독|2026-12-15|b@x', ToEmail: 'b@x', Sent: true, SentAt: '2026-12-15 07:30' }, '2')
    ]);
    expect(text()).toContain('안 감(자동 보내기 확인)');
    expect(text()).toContain('자동 보내기가 보낸 기록이 없습니다.');
    expect(text()).not.toContain('보낸 기록이라 여기서 지우지 않습니다');
    expect(text()).not.toMatch(/안 감\(흐름|흐름이 보낸|흐름이 못/);
  });
  it('제목은 하나로(📋 예약 확인·보낸 기록), 덧말은 그 아래', async () => {
    await mount([], { subtitle: '알림 날로 봅니다.' });
    expect(text()).toContain('📋 예약 확인·보낸 기록');
    expect(text()).toContain('알림 날로 봅니다.');
  });
});
