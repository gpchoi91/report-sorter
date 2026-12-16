/**
 * @jest-environment jsdom
 */
/**
 * 13회차 g1 시험(예약 알림을 잃거나 두 번 보내지 않게. 가짜 목록만 씀. 실제 학교 시스템에는 보내지 않는다. 이름·메일은 지어낸 값)
 *  R13C-1  지우기에서 412가 나면 줄을 다시 읽어, 흐름이 보냈으면 그대로 두고(보낸 기록), 한 번 못 보내 실패 횟수만 올렸으면(아직 안 감)
 *          새 판으로 다시 지우며, 그래도 못 지우면 '취소 못 함'으로 센다. 당번·수업 변경·기록·시험 감독 모든 지우기 경로
 *  R13C-13 흐름은 보내다 실패해도 판을 바꾼다(Tries만 올림): 412의 두 뜻을 가짜 목록으로 만들어 가린다
 *  R13C-9  수업 변경 고치기의 412도 다시 읽어 보냄/바뀜을 나누고, 흐름이 실패 표시만 고쳤으면 다시 고친다
 *  R13C-3  시험 감독 잡은 옛 예약 되돌리기는 잡은 순간 값·지금 판으로, 결과를 모르는 실패(시간 초과)는 되돌리지 않음
 *  R13C-2  저녁 9시 뒤 칸으로 옮긴 다시 보내기도 밤 규칙에 계속 걸림
 *  R13C-10 잡기 표시 줄은 '3번 실패'가 아님
 *  R13U-3·4·8 화면 글·세기·펼침
 */
import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { CLAIM_MARK, DutyReminders, IRemindItem, alreadySent, cancelRow, remindTitle, rowNowState, stuckItem } from '../services/dutyRemind';
import { ExamSender, IExamItem, IOldRows, outcomeUnknown, replaceOldRows } from '../services/examSend';
import { GraphError } from '../services/graph';
import {
  IRawRemind,
  IRemindLogRow,
  LOG_TABS,
  RemindLogStore,
  filterLog,
  logCounts,
  logStatus,
  resendFields,
  resendSkip,
  setAfterTime,
  statusText,
  toLogRow,
  todayCountsText
} from '../services/remindLog';
import { RemindQueue, UPDATE_CHANGED_MSG, UPDATE_SENT_MSG } from '../services/remindQueue';
import { remindResultText } from '../services/classChange';
import { DUTY_KINDS } from '../services/duty';
import { DutyViewParts } from './DutyView';
import { RemindQueueView } from './RemindQueueView';
import { RemindLog } from './RemindLog';
import { isExamRow } from '../services/remindLog';

const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;

const at = (h: number, m: number, d: number = 15): Date => new Date(2026, 11, d, h, m);

/**
 * 가짜 '예약 알림' 목록. 줄마다 판(eTag)을 들고, 고치거나 지울 때 If-Match가 지금 판과 다르면 412.
 * beforeWrite로 앱이 쓰기 바로 전에 흐름이 한 일을 꾸민다(보냄·한 번 못 보냄)
 */
class FakeList {
  public items: { [id: string]: { v: number; fields: Record<string, unknown> } } = {};
  public calls: { m: string; url: string; body?: unknown; h?: Record<string, string> }[] = [];
  public beforeWrite?: (id: string, n: number) => void;
  private writes = 0;
  private seq = 100;

  public add(id: string, fields: Record<string, unknown>): void {
    this.items[id] = { v: 1, fields: { NotifyDate: '2026-12-15', ToEmail: 'a@x', Message: '<p>안내</p>', Sent: false, ...fields } };
  }
  public etag(id: string): string {
    return `"{ab12cd34-0000-4000-8000-0000000000${id.padStart(2, '0').slice(-2)}},${this.items[id].v}"`;
  }
  /** 흐름이 보냄(보냄 = 예, 판 바뀜) */
  public flowSend(id: string): void {
    const it = this.items[id];
    it.fields = { ...it.fields, Sent: true, SentAt: '2026-12-15 07:30' };
    it.v++;
  }
  /** 흐름이 한 번 못 보냄(보냄 = 아니요 그대로, 실패 횟수·표시만 올림, 판 바뀜) */
  public flowFail(id: string): void {
    const it = this.items[id];
    it.fields = { ...it.fields, Tries: (Number(it.fields.Tries) || 0) + 1, SendError: '실패 07:30' };
    it.v++;
  }
  private raw(id: string): unknown {
    return { id, eTag: this.etag(id), fields: { ...this.items[id].fields } };
  }
  public graph(): never {
    return {
      getSiteId: async () => 's',
      getList: async () => ({ id: 'l', webUrl: 'https://x/list' }),
      call: (m: string, url: string, body?: unknown, h?: Record<string, string>) => this.call(m, url, body, h)
    } as never;
  }
  private async call(m: string, url: string, body?: unknown, h?: Record<string, string>): Promise<unknown> {
    this.calls.push({ m, url, body, h });
    const one = /\/items\/(\w+)(\/fields)?(\?.*)?$/.exec(url);
    if (!one) {
      const day = /NotifyDate eq '([\d-]+)'/.exec(url);
      return { value: Object.keys(this.items).filter((id) => !day || this.items[id].fields.NotifyDate === day[1]).map((id) => this.raw(id)) };
    }
    const id = one[1];
    if (m === 'GET') {
      if (!this.items[id]) throw new GraphError(404, 'itemNotFound');
      return this.raw(id);
    }
    if (this.beforeWrite) this.beforeWrite(id, this.writes++);
    if (!this.items[id]) throw new GraphError(404, 'itemNotFound');
    if (h && h['If-Match'] && h['If-Match'] !== this.etag(id)) throw new GraphError(412, 'Precondition Failed');
    if (m === 'DELETE') {
      delete this.items[id];
      return undefined;
    }
    if (m === 'PATCH') {
      this.items[id].fields = { ...this.items[id].fields, ...(body as Record<string, unknown>) };
      this.items[id].v++;
      return undefined;
    }
    if (m === 'POST') {
      const nid = String(++this.seq);
      this.add(nid, (body as { fields: Record<string, unknown> }).fields);
      return { id: nid };
    }
    return undefined;
  }
  public deletes(): number {
    return this.calls.filter((c) => c.m === 'DELETE').length;
  }
}

const path = (id: string): string => `/sites/s/lists/l/items/${id}`;

describe('R13C-1·R13C-13 412의 두 뜻(흐름은 실패해도 판을 바꾼다)', () => {
  it('흐름이 한 번 못 보내 판만 바뀐 줄(보냄 = 아니요)은 다시 읽어 새 판으로 다시 지운다', async () => {
    const f = new FakeList();
    f.add('1', { Title: '당번|lunch|2026-12-16|1|지도 1' });
    const read = f.etag('1');
    f.flowFail('1');
    expect(await cancelRow(f.graph(), path('1'), read)).toBe('removed');
    expect(f.items['1']).toBeUndefined();
    expect(f.deletes()).toBe(2);
    const second = f.calls.filter((c) => c.m === 'DELETE')[1];
    expect(second.h!['If-Match']).not.toBe(read);
    expect(f.calls.filter((c) => c.m === 'GET')).toHaveLength(1);
  });
  it("흐름이 그사이 보낸 줄은 지우지 않고 'sent'(보낸 기록이 남아 다시 걸리지 않음)", async () => {
    const f = new FakeList();
    f.add('1', {});
    const read = f.etag('1');
    f.flowSend('1');
    expect(await cancelRow(f.graph(), path('1'), read)).toBe('sent');
    expect(f.items['1']).toBeDefined();
    expect(f.deletes()).toBe(1);
  });
  it("다른 화면이 바꾸는 중(잡기 표시)인 줄은 건드리지 않고 'busy'(취소 못 함, 15회차 R15U-5: 까닭을 나눔)", async () => {
    const f = new FakeList();
    f.add('1', {});
    const read = f.etag('1');
    f.items['1'].fields = { ...f.items['1'].fields, Sent: true, SendError: CLAIM_MARK };
    f.items['1'].v++;
    expect(await cancelRow(f.graph(), path('1'), read)).toBe('busy');
    expect(f.items['1']).toBeDefined();
  });
  it("흐름이 지울 때마다 또 바꾸면 세 번까지만 해 보고 'changed'(그사이 바뀜)", async () => {
    const f = new FakeList();
    f.add('1', {});
    f.beforeWrite = (id) => f.flowFail(id);
    expect(await cancelRow(f.graph(), path('1'), f.etag('1'))).toBe('changed');
    expect(f.items['1']).toBeDefined();
    expect(f.deletes()).toBe(3);
  });
  it('흐름이 3번 실패해 멈춘 줄(보냄 = 예지만 안 감)은 취소하면 지운다, 이미 없으면 지운 것으로', async () => {
    const f = new FakeList();
    f.add('1', {});
    const read = f.etag('1');
    f.items['1'].fields = { ...f.items['1'].fields, Sent: true, SendError: '실패 07:50', Tries: 3 };
    f.items['1'].v++;
    expect(await cancelRow(f.graph(), path('1'), read)).toBe('removed');
    expect(await cancelRow(f.graph(), path('9'), '"x,1"')).toBe('removed');
  });
  it("다시 읽기가 실패하면 지웠다고 하지 않는다('unread' 확인하지 못함, R15U-5)", async () => {
    const f = new FakeList();
    f.add('1', {});
    const read = f.etag('1');
    f.flowFail('1');
    const g = f.graph() as unknown as { call: (m: string, u: string) => Promise<unknown> };
    const orig = g.call;
    g.call = async (m: string, u: string, ...rest: unknown[]) => {
      if (m === 'GET') throw new GraphError(503, '잠시 오류');
      return (orig as (...a: unknown[]) => Promise<unknown>)(m, u, ...rest);
    };
    expect(await cancelRow(g as never, path('1'), read)).toBe('unread');
  });
  it('rowNowState: 잡기 표시 > 보냄 > 안 감', () => {
    expect(rowNowState({ sent: true, failed: CLAIM_MARK })).toBe('claimed');
    expect(rowNowState({ sent: true })).toBe('sent');
    expect(rowNowState({ sent: true, failed: '실패 07:50', tries: 1 })).toBe('sent');
    expect(rowNowState({ sent: true, failed: '실패 07:50', tries: 3 })).toBe('open');
    expect(rowNowState({ sent: false, failed: '실패 07:50', tries: 2 })).toBe('open');
  });

  it('DutyReminders.cancel·remove: 실패 횟수만 오른 줄은 지우고, 보낸 줄은 남긴다', async () => {
    const f = new FakeList();
    f.add('1', {});
    f.add('2', {});
    const r = new DutyReminders(f.graph(), { siteUrl: 'x' } as never);
    const t1 = f.etag('1');
    const t2 = f.etag('2');
    f.flowFail('1');
    f.flowSend('2');
    expect(await r.cancel('1', t1)).toBe('removed');
    expect(await r.remove('2', t2)).toBe(false);
    expect(f.items['2']).toBeDefined();
  });

  it("수업 변경 RemindQueue.remove: 412를 성공으로 삼키지 않고 결과('removed'·'sent'·'changed')를 돌려준다", async () => {
    const f = new FakeList();
    f.add('1', { Title: '가나 2026-12-15' });
    f.add('2', { Title: '다라 2026-12-15' });
    f.add('3', { Title: '마바 2026-12-15' });
    const q = new RemindQueue(f.graph(), { siteUrl: 'x' } as never);
    const [t1, t2, t3] = ['1', '2', '3'].map((id) => f.etag(id));
    f.flowFail('1');
    f.flowSend('2');
    f.beforeWrite = (id) => id === '3' && f.flowFail('3');
    expect(await q.remove('1', t1)).toBe('removed');
    expect(await q.remove('2', t2)).toBe('sent');
    expect(await q.remove('3', t3)).toBe('changed');
    expect(Object.keys(f.items).sort()).toEqual(['2', '3']);
  });

  it('RemindLogStore.cancel: 흐름이 한 번 못 보낸 줄도 취소된다', async () => {
    const f = new FakeList();
    f.add('1', { Title: '감독|2026-12-15|a@x' });
    const s = new RemindLogStore(f.graph(), { siteUrl: 'x' } as never);
    const t = f.etag('1');
    f.flowFail('1');
    expect(await s.cancel('1', t)).toBe('removed');
  });

  it('ExamSender.cancel: 보낸 옛 예약은 sent, 안 간 옛 예약은 지운다', async () => {
    const f = new FakeList();
    f.add('1', { Title: '감독|2026-12-15|a@x' });
    f.add('2', { Title: '감독|2026-12-15|b@x', ToEmail: 'b@x' });
    const e = new ExamSender(f.graph(), { siteUrl: 'x' } as never);
    const [t1, t2] = [f.etag('1'), f.etag('2')];
    f.flowSend('1');
    f.flowFail('2');
    expect(await e.cancel('1', t1)).toBe('sent');
    expect(await e.cancel('2', t2)).toBe('removed');
  });
});

describe('R13C-9 수업 변경 고치기 412', () => {
  it('흐름이 실패 표시만 고쳤으면(내용 그대로) 새 판으로 한 번 더 고친다', async () => {
    const f = new FakeList();
    f.add('1', { Title: '가나 2026-12-15', Message: '<p>옛</p>' });
    const q = new RemindQueue(f.graph(), { siteUrl: 'x' } as never);
    const t = f.etag('1');
    f.flowFail('1');
    await q.update('1', { Message: '<p>새</p>' }, t, '<p>옛</p>');
    expect(f.items['1'].fields.Message).toBe('<p>새</p>');
  });
  it('흐름이 보냈으면 고치지 않고 새 알림으로 걸라는 오류', async () => {
    const f = new FakeList();
    f.add('1', { Message: '<p>옛</p>' });
    const q = new RemindQueue(f.graph(), { siteUrl: 'x' } as never);
    const t = f.etag('1');
    f.flowSend('1');
    await expect(q.update('1', { Message: '<p>새</p>' }, t, '<p>옛</p>')).rejects.toMatchObject({ status: 412, message: UPDATE_SENT_MSG });
    expect(f.items['1'].fields.Message).toBe('<p>옛</p>');
  });
  it('다른 화면이 내용을 바꿨으면(아직 안 감) 덮지 않고 다시 시도하라는 오류', async () => {
    const f = new FakeList();
    f.add('1', { Message: '<p>옛</p>' });
    const q = new RemindQueue(f.graph(), { siteUrl: 'x' } as never);
    const t = f.etag('1');
    f.items['1'].fields.Message = '<p>다른 화면</p>';
    f.items['1'].v++;
    await expect(q.update('1', { Message: '<p>새</p>' }, t, '<p>옛</p>')).rejects.toMatchObject({ status: 412, message: UPDATE_CHANGED_MSG });
    expect(f.items['1'].fields.Message).toBe('<p>다른 화면</p>');
    expect(UPDATE_CHANGED_MSG).toContain('아직 가지 않았습니다');
    expect(UPDATE_CHANGED_MSG).not.toContain('새 알림으로');
  });
  it('결과 글: 지우려던 알림을 그사이 보냈으면 알린다', () => {
    expect(remindResultText({ ok: 0, removed: 1, sentBefore: 2 })).toContain('2건은 그사이 자동 보내기가 이미 보내 지우지 못했습니다');
  });
});

describe('R13C-3 시험 감독 되돌리기', () => {
  it('되돌릴 때 잡은 순간의 실패 횟수(그사이 흐름이 올린 것)를 쓰고, 지금 판으로 건다', async () => {
    const f = new FakeList();
    f.add('1', { Title: '감독|2026-12-15|a@x' });
    const e = new ExamSender(f.graph(), { siteUrl: 'x' } as never);
    const x = (await e.itemsOn('2026-12-15'))[0];
    f.flowFail('1');
    f.flowFail('1');
    expect(await e.claim(x)).toBe('ok');
    await e.release(x);
    expect(f.items['1'].fields).toMatchObject({ Sent: false, SendError: '실패 07:30', Tries: 2 });
    const last = f.calls.filter((c) => c.m === 'PATCH').pop()!;
    expect(last.h && last.h['If-Match']).toBeTruthy();
  });
  it('그사이 다른 화면이 마무리한 줄(잡기 표시가 아님)은 되돌리지 않는다', async () => {
    const f = new FakeList();
    f.add('1', { Title: '감독|2026-12-15|a@x' });
    const e = new ExamSender(f.graph(), { siteUrl: 'x' } as never);
    const x = (await e.itemsOn('2026-12-15'))[0];
    expect(await e.claim(x)).toBe('ok');
    f.items['1'].fields = { ...f.items['1'].fields, SendError: '', SentAt: '2026-12-15 09:00' };
    f.items['1'].v++;
    await e.release(x);
    expect(f.items['1'].fields.Sent).toBe(true);
  });

  const ex = (id: string): IExamItem => ({ id, title: `감독|2026-12-15|${id}@x`, notifyDate: '2026-12-15', to: `${id}@x`, sent: false, channel: false, message: '' });
  const fake = (): IOldRows & { log: string[] } => {
    const log: string[] = [];
    return {
      log,
      claim: jest.fn(async (x: IExamItem) => {
        log.push(`claim ${x.id}`);
        return 'ok' as const;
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
    } as unknown as IOldRows & { log: string[] };
  };
  const timeout = (): Promise<void> => Promise.reject(new GraphError(0, '시간이 넘었습니다', 'timeout'));
  it('outcomeUnknown: 시간 초과·연결 끊김·5xx만', () => {
    expect(outcomeUnknown(new GraphError(0, 't', 'timeout'))).toBe(true);
    expect(outcomeUnknown(new GraphError(0, 'n', 'network'))).toBe(true);
    expect(outcomeUnknown(new GraphError(504, 'g'))).toBe(true);
    expect(outcomeUnknown(new GraphError(403, 'f'))).toBe(false);
    expect(outcomeUnknown(new GraphError(429, 'r'))).toBe(false);
    expect(outcomeUnknown(new Error('목록 없음'))).toBe(false);
  });
  it('지금 보내기가 시간 초과로 끝나면(갔는지 모름) 옛 예약을 되돌리지 않고 확인 필요로 둔다', async () => {
    const s = fake();
    const r = await replaceOldRows(s, [ex('o1')], timeout, 'sent');
    expect(r).toMatchObject({ ok: false, unknownAct: true, unknown: 1 });
    expect(s.log).toEqual(['claim o1']);
  });
  it('새 예약 걸기가 시간 초과여도 다시 읽어 걸렸으면 마무리, 안 걸렸으면 되돌린다', async () => {
    const s1 = fake();
    const r1 = await replaceOldRows(s1, [ex('o1')], timeout, 'delete', new Date(), async () => true);
    expect(r1.ok).toBe(true);
    expect(s1.log).toEqual(['claim o1', 'remove o1']);
    const s2 = fake();
    const r2 = await replaceOldRows(s2, [ex('o1')], timeout, 'delete', new Date(), async () => false);
    expect(r2).toMatchObject({ ok: false, unknown: 0 });
    expect(r2.unknownAct).toBeUndefined();
    expect(s2.log).toEqual(['claim o1', 'release o1']);
  });
  it('알 수 있는 실패(권한 등)는 예전처럼 되돌린다', async () => {
    const s = fake();
    const r = await replaceOldRows(s, [ex('o1')], () => Promise.reject(new GraphError(403, '권한')), 'sent');
    expect(r.ok).toBe(false);
    expect(s.log).toEqual(['claim o1', 'release o1']);
  });
});

describe('R13C-10 잡기 표시 줄은 3번 실패가 아님', () => {
  it('stuckItem이 아니고, alreadySent에서는 보낸 것으로 본다(같은 예약을 또 걸지 않음)', () => {
    const title = remindTitle({ cc: false, kind: 'lunch', date: '2026-12-16', before: 1, rest: '지도 1' });
    const held: IRemindItem = { cc: false, kind: 'lunch', date: '2026-12-16', before: 1, rest: '지도 1', id: '1', title, notifyDate: '2026-12-15', to: 'a@x', sent: true, failed: CLAIM_MARK };
    expect(stuckItem(held)).toBe(false);
    expect(stuckItem({ sent: true, failed: '실패 07:50', tries: 3 })).toBe(true);
    expect(alreadySent({ Title: title, NotifyDate: '2026-12-15', ToEmail: 'a@x', Message: '', Sent: false, Sender: '' }, [held])).toBe(true);
  });
});

describe('R13C-2 다시 보내기가 저녁 9시 뒤 칸으로 옮겨도 밤 규칙이 계속 걸림', () => {
  const raw = (f: IRawRemind['fields'], id: string): IRawRemind => ({ id, fields: { NotifyDate: '2026-12-15', ToEmail: 'a@x', Message: '<p>안내</p>', ...f } });
  const row = (f: IRawRemind['fields'], id: string): IRemindLogRow => toLogRow(raw(f, id));
  it('20:55에 07:30 알림을 다시 보내면 21:00에 가되 목록에는 07:30을 그대로 두고, 22:00에 또 실패하면 밤 규칙으로 뺀다', () => {
    const r = row({ Title: '감독|2026-12-15|a@x', Sent: true, SendError: '실패 07:50', Tries: 3 }, '1');
    const x = resendFields(r, at(20, 55));
    expect(x).toMatchObject({ time: '21:00', moved: true });
    expect(x.fields.NotifyTime).toBe('07:30');
    const again = row({ Title: '감독|2026-12-15|a@x', Sent: true, SendError: '실패 21:00', Tries: 3, NotifyTime: String(x.fields.NotifyTime) }, '1');
    expect(resendSkip(again, [again], at(22, 0))).toBe('night');
  });
  it('저녁 9시 전 칸으로 옮길 때·밤 시각으로 건 줄은 예전처럼 새 칸을 적는다', () => {
    const day = row({ Title: '감독|2026-12-15|a@x', Sent: true, SendError: '실패 07:50', Tries: 3 }, '1');
    expect(resendFields(day, at(14, 3)).fields.NotifyTime).toBe('14:10');
    const night = row({ Title: '감독|2026-12-15|a@x', Sent: true, SendError: '실패 22:00', Tries: 3, NotifyTime: '22:00' }, '2');
    expect(resendSkip(night, [night], at(22, 30))).toBeUndefined();
    expect(resendFields(night, at(22, 30)).fields.NotifyTime).toBe('22:40');
  });
});

describe('R13U-3·R13U-4 기록 세기·글', () => {
  const raw = (f: IRawRemind['fields'], id: string, more: Partial<IRawRemind> = {}): IRawRemind => ({
    id,
    fields: { NotifyDate: '2026-12-15', ToEmail: 'a@x', Message: '<p>안내</p>', ...f },
    ...more
  });
  const row = (f: IRawRemind['fields'], id: string, more: Partial<IRawRemind> = {}): IRemindLogRow => toLogRow(raw(f, id, more));
  it("바꾸다 멈춘 줄은 '확인 필요' 칸에 따로 세고 '못 보냄'에 넣지 않는다. 관리 한 줄도 따로", () => {
    // 16회차(R16C-5): 고친 때를 모르는 잡힌 줄은 '바꾸는 중'이라, 멈춘 줄은 15분 넘게 지난 고친 때를 준다
    const stale = { lastModifiedDateTime: new Date(at(13, 0).getTime()).toISOString() };
    const rows = [row({ Sent: true, SendError: CLAIM_MARK }, '1', stale), row({ Sent: true, SendError: '실패 07:50', Tries: 3 }, '2'), row({ Sent: true, SentAt: '2026-12-15 07:30' }, '3')];
    const c = logCounts(rows, at(14, 0));
    expect(c).toMatchObject({ all: 3, failed: 1, unsure: 1, sent: 1 });
    expect(filterLog(rows, 'unsure').map((r) => r.id)).toEqual(['1']);
    expect(filterLog(rows, 'failed').map((r) => r.id)).toEqual(['2']);
    expect(LOG_TABS.find((t) => t.key === 'unsure')!.text).toBe('확인 필요');
    const t = todayCountsText(c);
    expect(t).toContain('⚠ 1건 못 보냄(3번 실패, 흐름 실행 기록 확인)');
    expect(t).toContain('⚠ 앱이 바꾸다 멈춘 1건(갔는지 모름, 받는 분께 확인)');
  });
  it("'곧 감'은 '(10분 안)'을 약속하지 않고, 설명은 예약 시각이 지난 뒤 건 줄에만", () => {
    const late = row({ Sent: false, NotifyTime: '07:30' }, '1', { createdDateTime: at(15, 0).toISOString() });
    const ontime = row({ Sent: false, NotifyTime: '09:00' }, '2', { createdDateTime: at(6, 0).toISOString() });
    expect(statusText(logStatus(late, at(15, 3)))).toBe('예약 중 · 곧 감');
    expect(setAfterTime(late)).toBe(true);
    expect(statusText(logStatus(ontime, at(9, 1)))).toBe('예약 중 · 곧 감');
    expect(setAfterTime(ontime)).toBe(false);
    expect(setAfterTime(row({ Sent: false }, '3'))).toBe(false);
  });
});

// ---------------------------------------------------------------- 화면(동작)

const flush = async (): Promise<void> => {
  for (let i = 0; i < 10; i++) {
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 0));
    });
  }
};
const buttons = (): HTMLButtonElement[] => Array.prototype.slice.call(document.body.querySelectorAll('button'));
const button = (t: string): HTMLButtonElement => {
  const b = buttons()
    .filter((x) => (x.textContent || '').indexOf(t) >= 0)
    .pop();
  if (!b) throw new Error(`단추 없음: ${t} / ${buttons().map((x) => x.textContent).join(' | ')}`);
  return b;
};
const click = async (b: HTMLElement): Promise<void> => {
  await act(async () => {
    b.click();
  });
  await flush();
};
const text = (): string => document.body.textContent || '';

describe('화면: 취소에서 412의 두 뜻', () => {
  let root: Root | undefined;
  let host: HTMLDivElement;
  beforeEach(() => {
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
  const noticeCtx = (reminders: DutyReminders): Record<string, unknown> => {
    const teachers = [
      { id: 't1', name: '가나', email: 'a@x' },
      { id: 't2', name: '다라', email: 'b@x' }
    ];
    return {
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
  };
  const dutyList = (): FakeList => {
    const f = new FakeList();
    f.add('1', { Title: remindTitle({ cc: false, kind: LUNCH.key, date: '2026-12-21', before: 1, rest: '지도 1' }), NotifyDate: '2026-12-18', ToEmail: 'a@x' });
    f.add('2', { Title: remindTitle({ cc: false, kind: LUNCH.key, date: '2026-12-22', before: 1, rest: '지도 1' }), NotifyDate: '2026-12-21', ToEmail: 'b@x' });
    return f;
  };
  const mountNotice = async (f: FakeList): Promise<void> => {
    const Notice = DutyViewParts.NoticeTab as unknown as React.FC<Record<string, unknown>>;
    root = createRoot(host);
    await act(async () => {
      root!.render(<Notice {...noticeCtx(new DutyReminders(f.graph(), { siteUrl: 'x' } as never))} />);
    });
    await flush();
  };

  it("지도 당번 '모두 취소': 다시 읽은 뒤 흐름이 한 번 못 보내 판이 바뀐 줄도 취소된다(예전에는 412로 남아 나중에 감)", async () => {
    const f = dutyList();
    f.beforeWrite = (id, n) => n === 0 && f.flowFail(id);
    await mountNotice(f);
    await click(button('이 기간 예약 모두 취소'));
    await click(button('예약 알림 취소하기'));
    expect(Object.keys(f.items)).toEqual([]);
    expect(text()).toContain('예약 알림 2건을 취소했습니다.');
    expect(text()).not.toContain('건드리지 않았습니다');
  });
  it("지도 당번 '모두 취소': 흐름이 보낸 줄은 '보냄'으로 세고, 바꾸는 중인 줄은 '취소하지 못함'으로 알린다", async () => {
    const f = dutyList();
    f.beforeWrite = (id, n) => {
      if (n === 0) f.flowSend(id);
      if (id === '2' && f.items['2'] && f.items['2'].fields.SendError !== CLAIM_MARK) {
        f.items['2'].fields = { ...f.items['2'].fields, Sent: true, SendError: CLAIM_MARK };
        f.items['2'].v++;
      }
    };
    await mountNotice(f);
    await click(button('이 기간 예약 모두 취소'));
    await click(button('예약 알림 취소하기'));
    expect(Object.keys(f.items).sort()).toEqual(['1', '2']);
    expect(text()).toContain('예약 알림 0건을 취소했습니다. 그사이 자동 보내기가 보냈거나 이미 없어진 1건은 건드리지 않았습니다.');
    // R15U-5: 잡힌 줄은 '다른 화면이 바꾸는 중'으로 따로 센다
    expect(text()).toContain('1건은 다른 화면이 바꾸는 중이라 취소하지 못했습니다(아직 갈 수 있음)');
  });
  it("R13U-8 '날마다 받는 분 보기'를 펼쳐 골라 취소해도 다시 읽은 뒤 펼친 채, 단추 설명은 펼치라고 말한다", async () => {
    const f = dutyList();
    await mountNotice(f);
    const details = (): HTMLDetailsElement => document.body.querySelector('details:not([class])') as HTMLDetailsElement;
    expect(details().open).toBe(false);
    expect(document.body.querySelector('[title*="날마다 받는 분 보기"]')).not.toBeNull();
    await act(async () => {
      details().open = true;
      details().dispatchEvent(new Event('toggle'));
    });
    await flush();
    const box = document.body.querySelector('input[aria-label$="1일 전 고르기"]') as HTMLInputElement;
    await click(box);
    await click(button('고른 1줄 취소'));
    await click(button('고른 알림 취소하기'));
    expect(Object.keys(f.items)).toHaveLength(1);
    expect(details().open).toBe(true);
  });
  it('흐름이 못 보낸 줄이 있으면 처음부터 펼친다', async () => {
    const f = dutyList();
    f.flowFail('2');
    await mountNotice(f);
    expect((document.body.querySelector('details:not([class])') as HTMLDetailsElement).open).toBe(true);
  });

  it('수업 변경 예약된 당일 알림 지우기: 흐름이 한 번 못 보낸 줄은 지우고, 보낸 줄·못 지운 줄은 따로 알린다', async () => {
    const f = new FakeList();
    const today = new Date();
    const d = `${today.getFullYear()}-${String(today.getMonth() + 1).padStart(2, '0')}-${String(today.getDate()).padStart(2, '0')}`;
    f.add('1', { Title: `가나 ${d}`, NotifyDate: d, ToEmail: 'a@x' });
    f.add('2', { Title: `다라 ${d}`, NotifyDate: d, ToEmail: 'b@x' });
    f.add('3', { Title: `마바 ${d}`, NotifyDate: d, ToEmail: 'c@x' });
    const once: string[] = [];
    f.beforeWrite = (id) => {
      if (once.indexOf(id) >= 0) return;
      once.push(id);
      if (id === '1') f.flowFail('1');
      if (id === '2') f.flowSend('2');
    };
    root = createRoot(host);
    await act(async () => {
      root!.render(<RemindQueueView graph={f.graph()} config={{ siteUrl: 'x' } as never} />);
    });
    await flush();
    for (const name of ['가나', '다라']) await click(document.body.querySelector(`input[aria-label="${name} ${d}"]`) as HTMLInputElement);
    await click(button('고른 2건 지우기'));
    await click(buttons().filter((b) => (b.textContent || '').trim() === '지우기').pop()!);
    expect(f.items['1']).toBeUndefined();
    expect(f.items['2']).toBeDefined();
    expect(text()).toContain('1건을 지웠습니다. 1건은 그사이 자동 보내기가 이미 보내 지우지 않았습니다.');
  });

  it('예약 확인·보낸 기록 골라 취소: 흐름이 한 번 못 보낸 줄도 취소, 못 지우면 아직 갈 수 있다고 알린다', async () => {
    const rows = [
      toLogRow({ id: '41', eTag: '"a1"', fields: { Title: '감독|2026-12-15|a@x', NotifyDate: '2026-12-15', ToEmail: 'a@x', NotifyTime: '18:00', Sent: false, Message: '' } }),
      toLogRow({ id: '42', eTag: '"b1"', fields: { Title: '감독|2026-12-15|b@x', NotifyDate: '2026-12-15', ToEmail: 'b@x', NotifyTime: '18:00', Sent: false, Message: '' } })
    ];
    const store = {
      rowsOn: jest.fn(async () => rows),
      remove: jest.fn(),
      cancel: jest.fn(async (id: string) => (id === '41' ? ('removed' as const) : ('changed' as const))),
      resend: jest.fn()
    };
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
          store={store}
          now={() => at(14, 3)}
        />
      );
    });
    await flush();
    for (const l of ['가나 고르기', '다라 고르기']) await click(document.body.querySelector(`input[aria-label="${l}"]`) as HTMLInputElement);
    await click(button('고른 2건 취소'));
    await click(button('예약 취소하기'));
    // 14회차(R14C-2): 읽을 때의 줄(내용)도 넘긴다
    expect(store.cancel).toHaveBeenCalledWith('41', '"a1"', expect.objectContaining({ id: '41' }));
    expect(store.remove).not.toHaveBeenCalled();
    expect(text()).toContain('1건을 취소했습니다.');
    expect(text()).toContain('1건은 그사이 바뀌어 취소하지 못했습니다(아직 갈 수 있음)');
  });
});
