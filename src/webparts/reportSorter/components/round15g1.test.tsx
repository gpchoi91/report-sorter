/**
 * @jest-environment jsdom
 */
/**
 * 15회차 g1 시험(예약 알림을 잃거나 두 번 보내지 않게. 가짜 목록·가짜 fetch만 씀. 실제 학교 시스템에는 보내지 않는다. 이름·메일은 지어낸 값)
 *  R15C-1  SharePoint가 쓰기를 늦게 적용(실패를 돌려준 뒤, 다시 읽은 다음·다음 쓰기 바로 전에 적용): '내가 썼을 수도 있음'을 다음 바퀴까지
 *          기억해 그 뒤의 412를 내용으로 판정(잡기·보냄 적기·고치기·다시 보내기·지우기·되돌리기). 진짜 Graph.call + 가짜 fetch
 *  R15C-2  Retry-After가 붙은 503(조절)은 판을 건 쓰기도 기다렸다 다시 보내고, 다 쓰면 '결과 모름'이 아닌 요청 과다로
 *  R15C-10 결과 모름만 이어지면 412('계속 바뀜')가 아니라 그 오류
 *  R15C-3  판 없는 지우기가 적용된 뒤 502 → 저절로 다시 보낸 지우기의 404는 지운 것
 *  R15C-4  회람·연수 저장(판 걸기)은 저절로 다시 보내지 않고, 결과를 모르면 다시 읽어 들어갔으면 한 번만
 *  R15C-5  다른 화면이 다시 보내기로 다시 건 줄(실패 표시 지움·횟수 0·시각 바꿈)은 오래된 화면이 지우지 않음
 *  R15F-1  두 화면이 거의 동시에 감독 안내를 보낼 때: 뒤 화면은 방금 잡힌 줄의 분·채널에 보내거나 걸지 않음
 *  R15U-4·5·9·10, R15F-3 화면 글
 */
import * as fs from 'fs';
import * as path from 'path';
import { TextDecoder as TD, TextEncoder as TE } from 'util';
import {
  CLAIM_FRESH_MIN,
  CLAIM_MARK,
  DutyReminders,
  IF_MATCH_OPTS,
  IRemindItem,
  KEPT_SHORT,
  cancelRow,
  countKept,
  freshClaim,
  ifMatchCall,
  keptSentence,
  keptTotal,
  sameContent
} from '../services/dutyRemind';
import { ExamSender, IExamItem, examBusy, replaceOldRows } from '../services/examSend';
import { Graph, GraphError, ICallOpts, friendlyError, outcomeUnknown } from '../services/graph';
import { IRemindLogRow, RemindLogStore, logStatus, statusText, toLogRow } from '../services/remindLog';
import { RemindQueue, notRemovedGroups } from '../services/remindQueue';
import { CircularStore, ICircular, ICircularState } from '../services/circular';
import { ITrainState, ITraining, TrainingStore } from '../services/training';
import { offDayCancelNote, offDayGone, offDayGoneNote } from './DutyView';
import { notRemovedText } from './ClassChangeView';
import { lockedTitle } from './RemindLog';

const g0 = globalThis as unknown as { TextEncoder?: unknown; TextDecoder?: unknown };
if (!g0.TextEncoder) g0.TextEncoder = TE;
if (!g0.TextDecoder) g0.TextDecoder = TD;

const ROOT = path.join(__dirname, '../../../..');
const readSrc = (rel: string): string => fs.readFileSync(path.join(ROOT, 'src/webparts/reportSorter', rel), 'utf8');

// ---------------------------------------------------------------- 가짜 SharePoint 목록(진짜 Graph.call이 부르는 fetch)

type Fields = Record<string, unknown>;
type How = 502 | 503 | 504 | 'network';
/**
 * 쓰기 하나를 어떻게 실패시킬지.
 *  before: 적용하기 전에 실패 / after: 적용한 뒤 실패 /
 *  late: 적용하지 않은 채 실패를 돌려주고, 그 줄에 다음 쓰기가 오기 바로 전에 적용(다시 읽기에는 보이지 않음, R15C-1의 '늦게 적용')
 */
interface IFault {
  when: 'before' | 'after' | 'late';
  how: How;
  id?: string;
  /** 응답에 붙일 Retry-After(없으면 붙이지 않음) */
  retryAfter?: string;
}

class LateList {
  public items: { [id: string]: { v: number; at: number; fields: Fields } } = {};
  public requests: { m: string; id?: string; ifMatch?: string }[] = [];
  /** 차례로 쓰일 실패들 */
  private faults: IFault[] = [];
  /** 늦게 적용될 쓰기 */
  private pending?: { id: string; m: string; body?: Fields; ifMatch?: string };
  private seq = 300;

  public add(id: string, fields: Fields, at: number = Date.now()): void {
    this.items[id] = { v: 1, at, fields: { NotifyDate: '2026-12-17', ToEmail: 'a@x', Message: '<p>안내</p>', Sent: false, ...fields } };
  }
  public etag(id: string): string {
    return `"{cd34ef56-0000-4000-8000-0000000000${id.padStart(2, '0').slice(-2)}},${this.items[id].v}"`;
  }
  public fault(...f: IFault[]): void {
    this.faults.push(...f);
  }
  public writes(m?: string, id?: string): number {
    return this.requests.filter((r) => (m ? r.m === m : r.m !== 'GET') && (!id || r.id === id)).length;
  }
  /** 다른 화면이 줄을 바꿈(판이 오름) */
  public touch(id: string, f: Fields): void {
    this.items[id].fields = { ...this.items[id].fields, ...f };
    this.items[id].v++;
    this.items[id].at = Date.now();
  }
  private raw(id: string): unknown {
    return { id, eTag: this.etag(id), lastModifiedDateTime: new Date(this.items[id].at).toISOString(), fields: { ...this.items[id].fields } };
  }
  private res(status: number, body?: unknown, retryAfter?: string): Response {
    return {
      ok: status >= 200 && status < 300,
      status,
      statusText: '',
      headers: {
        get: (k: string) => (k === 'Content-Type' && body !== undefined ? 'application/json' : k === 'Retry-After' ? (retryAfter === undefined ? null : retryAfter) : null)
      },
      json: async () => (body === undefined ? {} : body),
      arrayBuffer: async () => new ArrayBuffer(0)
    } as unknown as Response;
  }
  /** 쓰기 하나를 적용(If-Match가 다르면 412, 없으면 404) */
  private apply(id: string, m: string, body: Fields | undefined, ifMatch: string | undefined): number {
    if (!this.items[id]) return 404;
    if (ifMatch && ifMatch !== this.etag(id)) return 412;
    if (m === 'DELETE') delete this.items[id];
    else this.touch(id, body || {});
    return m === 'DELETE' ? 204 : 200;
  }
  public fetch = async (u: unknown, init: RequestInit): Promise<Response> => {
    const url = String(u);
    const m = (init.method || 'GET').toUpperCase();
    const h = (init.headers || {}) as Record<string, string>;
    const one = /\/items\/(\w+)(\/fields)?(\?.*)?$/.exec(url);
    const id = one ? one[1] : undefined;
    this.requests.push({ m, id, ifMatch: h['If-Match'] });
    if (!one) {
      if (m === 'POST') {
        const nid = String(++this.seq);
        this.add(nid, (JSON.parse(String(init.body)) as { fields: Fields }).fields);
        return this.res(201, { id: nid });
      }
      const day = /NotifyDate eq '([\d-]+)'/.exec(url);
      return this.res(200, { value: Object.keys(this.items).filter((k) => !day || this.items[k].fields.NotifyDate === day[1]).map((k) => this.raw(k)) });
    }
    if (m === 'GET') return this.items[id!] ? this.res(200, this.raw(id!)) : this.res(404, { error: { code: 'itemNotFound', message: 'nf' } });
    // 늦게 적용될 쓰기: 이 줄에 다음 쓰기가 오기 바로 전에 적용(그때의 판으로 If-Match를 본다)
    if (this.pending && this.pending.id === id) {
      const p = this.pending;
      this.pending = undefined;
      this.apply(p.id, p.m, p.body, p.ifMatch);
    }
    const body = init.body ? (JSON.parse(String(init.body)) as Fields) : undefined;
    const i = this.faults.findIndex((f) => !f.id || f.id === id);
    const fault = i >= 0 ? this.faults.splice(i, 1)[0] : undefined;
    const failOut = (): Response => {
      if (fault!.how === 'network') throw new TypeError('Failed to fetch');
      return this.res(fault!.how as number, { error: { message: 'Bad Gateway' } }, fault!.retryAfter);
    };
    if (fault && fault.when === 'before') return failOut();
    if (fault && fault.when === 'late') {
      this.pending = { id: id!, m, body, ifMatch: h['If-Match'] };
      return failOut();
    }
    const st = this.apply(id!, m, body, h['If-Match']);
    if (st === 404) return this.res(404, { error: { code: 'itemNotFound', message: 'nf' } });
    if (st === 412) return this.res(412, { error: { message: 'Precondition Failed' } });
    if (fault) return failOut();
    return this.res(st, st === 204 ? undefined : {});
  };
  /** 진짜 Graph(사이트·목록 찾기만 가짜) */
  public graph(limits?: Partial<Graph['limits']>): Graph {
    const g = new Graph({ getToken: async () => 't' }, limits);
    (g as unknown as { getSiteId: () => Promise<string> }).getSiteId = async () => 's';
    (g as unknown as { getList: () => Promise<unknown> }).getList = async () => ({ id: 'l', webUrl: 'https://x/l' });
    return g;
  }
}

const P = (id: string): string => `/sites/s/lists/l/items/${id}`;
const realFetch = global.fetch;
const useList = (): LateList => {
  const s = new LateList();
  global.fetch = s.fetch as unknown as typeof fetch;
  return s;
};
afterAll(() => {
  global.fetch = realFetch;
});

const EXAM = '감독|2026-12-17|a@x';
const examOld = async (s: LateList, extra: Fields = {}): Promise<{ e: ExamSender; x: IExamItem }> => {
  s.add('1', { Title: EXAM, ToEmail: 'a@x', ...extra });
  const e = new ExamSender(s.graph(), { siteUrl: 'x' } as never);
  const x = (await e.itemsOn('2026-12-17'))[0];
  return { e, x };
};

// ---------------------------------------------------------------- R15C-1

describe("R15C-1 늦게 적용된 내 쓰기를 '다른 화면'으로 잘못 읽지 않는다(진짜 Graph.call)", () => {
  it.each([504, 502, 'network'] as How[])('옛 예약 잡기가 %s 뒤 늦게 적용: 새 예약을 한 번 걸고 옛 예약을 지운다(알림이 사라지지 않음)', async (how) => {
    const s = useList();
    const { e, x } = await examOld(s);
    s.fault({ when: 'late', how, id: '1' });
    const act = jest.fn(async () => {
      await e.add({ Title: EXAM, NotifyDate: '2026-12-17', ToEmail: 'a@x', Message: '<p>새</p>', Sent: false, Sender: '담당' }, '08:00');
    });
    const r = await replaceOldRows(e, [x], act, 'delete');
    expect(r).toMatchObject({ ok: true, raced: 0 });
    expect(r.busy || 0).toBe(0);
    expect(act).toHaveBeenCalledTimes(1);
    expect(s.items['1']).toBeUndefined();
    const rows = Object.keys(s.items).map((k) => s.items[k].fields);
    expect(rows).toHaveLength(1);
    expect(rows[0]).toMatchObject({ Message: '<p>새</p>', Sent: false });
    // 두 번째 잡기는 412(늦게 들어간 첫 잡기 때문) — 그래도 내 잡기로 판정
    expect(s.writes('PATCH', '1')).toBe(2);
  });
  it("늦게 적용된 것이 아니라 정말 다른 화면이 잡은 줄(결과 모름 없음)은 그대로 'busy'", async () => {
    const s = useList();
    const { e, x } = await examOld(s);
    s.touch('1', { Sent: true, SendError: CLAIM_MARK });
    const act = jest.fn(async () => undefined);
    const r = await replaceOldRows(e, [x], act, 'delete');
    expect(r).toMatchObject({ ok: false, busy: 1 });
    expect(act).not.toHaveBeenCalled();
    expect(s.items['1'].fields.SendError).toBe(CLAIM_MARK);
  });
  it('결과 모름 뒤 판이 바뀌었는데 잡힌 줄이 아니면(흐름이 실패 한 번 적음) 기억을 지우고, 다음 412는 내 것으로 보지 않는다', async () => {
    const s = useList();
    const { e, x } = await examOld(s);
    // 첫 잡기는 닿지 않음(before). 다시 읽기 전에 흐름이 실패 한 번을 적고, 두 번째 잡기 직전에 다른 화면이 잡는다
    s.fault({ when: 'before', how: 504, id: '1' });
    let n = 0;
    const orig = s.fetch;
    global.fetch = (async (u: unknown, init: RequestInit) => {
      const m = (init.method || 'GET').toUpperCase();
      if (m === 'GET' && /items\/1\?/.test(String(u)) && n++ === 0) s.touch('1', { SendError: '실패 07:50', Tries: 1 });
      if (m === 'PATCH' && s.writes('PATCH', '1') === 1) s.touch('1', { Sent: true, SendError: CLAIM_MARK });
      return orig(u, init);
    }) as unknown as typeof fetch;
    expect(await e.claim(x)).toBe('busy');
  });
  it("'보냄'으로 적기(markSentNow)가 늦게 적용: true(실패로 세지 않음)", async () => {
    const s = useList();
    s.add('1', { Title: EXAM, Sent: true, SendError: '실패 07:50', Tries: 3 });
    const e = new ExamSender(s.graph(), { siteUrl: 'x' } as never);
    s.fault({ when: 'late', how: 502, id: '1' });
    expect(await e.markSentNow('1', new Date(2026, 11, 17, 9, 0), s.etag('1'))).toBe(true);
    expect(s.items['1'].fields).toMatchObject({ Sent: true, SendError: '', Tries: 0 });
  });
  it("markSentNow: 결과 모름 없이 412면 예전처럼 false(그사이 바뀐 줄은 건드리지 않음)", async () => {
    const s = useList();
    s.add('1', { Title: EXAM, Sent: true, SendError: '실패 07:50', Tries: 3 });
    const e = new ExamSender(s.graph(), { siteUrl: 'x' } as never);
    const tag = s.etag('1');
    s.touch('1', { Tries: 3 });
    expect(await e.markSentNow('1', new Date(2026, 11, 17, 9, 0), tag)).toBe(false);
  });
  it('수업 변경 알림 고치기(RemindQueue.update)가 늦게 적용: 고친 것으로 본다', async () => {
    const s = useList();
    s.add('1', { Title: '가나 2026-12-17', Message: '<p>옛</p>' });
    const q = new RemindQueue(s.graph(), { siteUrl: 'x' } as never);
    s.fault({ when: 'late', how: 504, id: '1' });
    await expect(q.update('1', { Message: '<p>새</p>' }, s.etag('1'), '<p>옛</p>')).resolves.toBeUndefined();
    expect(s.items['1'].fields.Message).toBe('<p>새</p>');
  });
  it("RemindQueue.update: 결과 모름 뒤 다른 화면이 다른 글로 고쳤으면 '바뀜' 오류(덮지 않음)", async () => {
    const s = useList();
    s.add('1', { Message: '<p>옛</p>' });
    const q = new RemindQueue(s.graph(), { siteUrl: 'x' } as never);
    s.fault({ when: 'before', how: 504, id: '1' });
    const orig = s.fetch;
    let once = true;
    global.fetch = (async (u: unknown, init: RequestInit) => {
      if ((init.method || 'GET') === 'GET' && once) {
        once = false;
        s.touch('1', { Message: '<p>남의 글</p>' });
      }
      return orig(u, init);
    }) as unknown as typeof fetch;
    await expect(q.update('1', { Message: '<p>새</p>' }, s.etag('1'), '<p>옛</p>')).rejects.toMatchObject({ status: 412 });
    expect(s.items['1'].fields.Message).toBe('<p>남의 글</p>');
  });
  it('보낸 기록 다시 보내기(resend)가 늦게 적용: changed가 아니다', async () => {
    const s = useList();
    s.add('1', { Title: EXAM, Sent: true, SendError: '실패 07:50', Tries: 3, NotifyTime: '07:30' });
    const st = new RemindLogStore(s.graph(), { siteUrl: 'x' } as never);
    const row = toLogRow({ id: '1', eTag: s.etag('1'), fields: s.items['1'].fields as never });
    s.fault({ when: 'late', how: 502, id: '1' });
    const r = await st.resend(row, new Date(2026, 11, 17, 14, 3));
    expect(r.changed).toBeUndefined();
    expect(s.items['1'].fields).toMatchObject({ Sent: false, SendError: '', Tries: 0 });
  });
  it('취소(cancelRow)가 늦게 적용: 지운 것(removed)', async () => {
    const s = useList();
    s.add('1', {});
    s.fault({ when: 'late', how: 'network', id: '1' });
    expect(await cancelRow(s.graph(), P('1'), s.etag('1'))).toBe('removed');
    expect(s.items['1']).toBeUndefined();
  });
  it('잡은 줄 되돌리기(release)가 늦게 적용: 던지지 않고 줄은 원래대로', async () => {
    const s = useList();
    const { e, x } = await examOld(s, { SendError: '실패 07:50', Tries: 1 });
    expect(await e.claim(x)).toBe('ok');
    s.fault({ when: 'late', how: 504, id: '1' });
    await expect(e.release(x)).resolves.toBeUndefined();
    expect(s.items['1'].fields).toMatchObject({ Sent: false, SendError: '실패 07:50', Tries: 1 });
  });
});

// ---------------------------------------------------------------- R15C-2·R15C-10

describe('R15C-2 요청 과다(503 + Retry-After)·R15C-10 결과 모름만 이어질 때', () => {
  it('판을 건 쓰기(noRetry)도 Retry-After가 붙은 503이면 기다렸다 다시 보내 한 번에 끝난다', async () => {
    const s = useList();
    const { e, x } = await examOld(s);
    s.fault({ when: 'before', how: 503, id: '1', retryAfter: '0' });
    expect(await e.claim(x)).toBe('ok');
    expect(s.writes('PATCH', '1')).toBe(2);
    expect(s.requests.filter((q) => q.m === 'GET' && q.id === '1')).toHaveLength(0);
  });
  it("조절이 끝나지 않으면 throttled 오류(결과 모름 아님): 쉬어 가라는 안내가 그대로 보이게", async () => {
    const s = useList();
    s.add('1', {});
    const g = s.graph({ throttleRetry: 2, maxRetry: 2 });
    s.fault(...[1, 2, 3].map(() => ({ when: 'before' as const, how: 503 as How, id: '1', retryAfter: '0' })));
    const err = await g.call('PATCH', `${P('1')}/fields`, { A: 1 }, { 'If-Match': s.etag('1') }, undefined, undefined, IF_MATCH_OPTS).catch((x) => x);
    expect(err).toBeInstanceOf(GraphError);
    expect(err).toMatchObject({ status: 503, throttled: true });
    expect(outcomeUnknown(err)).toBe(false);
    expect(s.writes('PATCH')).toBe(3);
  });
  it('Retry-After가 없는 503은 처리됐을 수도 있어 판을 건 쓰기는 다시 보내지 않고 결과 모름으로', async () => {
    const s = useList();
    s.add('1', {});
    s.fault({ when: 'after', how: 503, id: '1' });
    const err = (await s.graph().call('PATCH', `${P('1')}/fields`, { A: 1 }, { 'If-Match': s.etag('1') }, undefined, undefined, IF_MATCH_OPTS).catch((x: GraphError) => x)) as GraphError;
    expect(err).toMatchObject({ status: 503 });
    expect(err.throttled).toBeUndefined();
    expect(outcomeUnknown(err)).toBe(true);
    expect(s.writes('PATCH')).toBe(1);
  });
  it('잡기가 세 번 모두 결과 모름(닿지 않음)이면 412가 아니라 그 오류(504)를 던진다', async () => {
    const s = useList();
    const { e, x } = await examOld(s);
    s.fault(...[1, 2, 3].map(() => ({ when: 'before' as const, how: 504 as How, id: '1' })));
    const err = await e.claim(x).catch((y) => y);
    expect(err).toMatchObject({ status: 504 });
    expect(s.items['1'].fields.Sent).toBe(false);
  });
  it("잡기가 결과 모름만 이어지면 replaceOldRows는 새 예약을 걸지 않는다(두 번 가지 않게)", async () => {
    const s = useList();
    const { e, x } = await examOld(s);
    s.fault(...[1, 2, 3].map(() => ({ when: 'before' as const, how: 'network' as How, id: '1' })));
    const act = jest.fn(async () => undefined);
    const r = await replaceOldRows(e, [x], act, 'delete');
    expect(r.ok).toBe(false);
    expect(act).not.toHaveBeenCalled();
    expect(s.items['1'].fields.Sent).toBe(false);
  });
  it("취소가 세 번 모두 결과 모름이면 'unread'('그사이 바뀜'이 아님)", async () => {
    const s = useList();
    s.add('1', {});
    s.fault(...[1, 2, 3].map(() => ({ when: 'before' as const, how: 504 as How, id: '1' })));
    expect(await cancelRow(s.graph(), P('1'), s.etag('1'))).toBe('unread');
    expect(s.items['1']).toBeDefined();
  });
  it('취소: 다시 읽지 못하면 unread', async () => {
    const s = useList();
    s.add('1', {});
    s.fault({ when: 'before', how: 504, id: '1' });
    const orig = s.fetch;
    global.fetch = (async (u: unknown, init: RequestInit) => {
      if ((init.method || 'GET') === 'GET') throw new TypeError('Failed to fetch');
      return orig(u, init);
    }) as unknown as typeof fetch;
    const g = s.graph({ maxRetry: 0 });
    expect(await cancelRow(g, P('1'), s.etag('1'))).toBe('unread');
  });
  it('고치기(update)가 세 번 모두 결과 모름이면 그 오류(504)', async () => {
    const s = useList();
    s.add('1', { Message: '<p>옛</p>' });
    const q = new RemindQueue(s.graph(), { siteUrl: 'x' } as never);
    s.fault(...[1, 2, 3].map(() => ({ when: 'before' as const, how: 504 as How, id: '1' })));
    await expect(q.update('1', { Message: '<p>새</p>' }, s.etag('1'), '<p>옛</p>')).rejects.toMatchObject({ status: 504 });
  });
  it('If-Match가 400으로 거절돼 판 없이 다시 보낼 때도 저절로 다시 보내지 않는 옵션(noRetry)', async () => {
    const calls: (ICallOpts | undefined)[] = [];
    const graph = { call: jest.fn(async () => ({ eTag: '"e,1"' })) } as unknown as Graph;
    const fn = jest.fn(async (_h?: Record<string, string>, o?: ICallOpts) => {
      calls.push(o);
      if (calls.length === 1) throw new GraphError(400, 'bad if-match');
      return 'ok';
    });
    expect(await ifMatchCall(graph, P('1'), '"e,1"', fn)).toBe('ok');
    expect(fn.mock.calls[1][0]).toBeUndefined();
    expect(calls[1]).toMatchObject({ noRetry: true });
  });
  it("조절이 끝나지 않은 취소·잡기는 '그사이 바뀜'·'확인 못 함'이 아니라 쉬어 가라는 안내로 던진다", async () => {
    const s = useList();
    const { e, x } = await examOld(s);
    const g = s.graph({ throttleRetry: 1, maxRetry: 1 });
    const busy = (): void => s.fault(...[1, 2].map(() => ({ when: 'before' as const, how: 503 as How, id: '1', retryAfter: '0' })));
    busy();
    const err = (await cancelRow(g, P('1'), s.etag('1')).catch((y: GraphError) => y)) as GraphError;
    expect(friendlyError(err)).toContain('쉬어 가라고');
    const e2 = new ExamSender(g, { siteUrl: 'x' } as never);
    busy();
    const err2 = (await e2.claim(x).catch((y: GraphError) => y)) as GraphError;
    expect(err2).toMatchObject({ status: 503, throttled: true });
    expect(friendlyError(err2)).toContain('쉬어 가라고');
    expect(s.items['1'].fields.Sent).toBe(false);
    expect(e).toBeDefined();
  });
});

// ---------------------------------------------------------------- R15C-3

describe('R15C-3 판 없는 당번 알림 지우기가 적용된 뒤 502', () => {
  it('저절로 다시 보낸 지우기의 404는 지운 것(true)', async () => {
    const s = useList();
    s.add('1', {});
    s.fault({ when: 'after', how: 502, id: '1', retryAfter: '0' });
    expect(await new DutyReminders(s.graph(), { siteUrl: 'x' } as never).remove('1')).toBe(true);
    expect(s.items['1']).toBeUndefined();
    expect(s.writes('DELETE')).toBe(2);
  });
  it('그 밖의 오류는 그대로 던진다', async () => {
    const s = useList();
    s.add('1', {});
    s.fault({ when: 'before', how: 'network', id: '1' }, { when: 'before', how: 'network', id: '1' }, { when: 'before', how: 'network', id: '1' });
    const g = s.graph({ maxRetry: 0 });
    await expect(new DutyReminders(g, { siteUrl: 'x' } as never).remove('1')).rejects.toMatchObject({ code: 'network' });
  });
});

// ---------------------------------------------------------------- R15C-4

/** 회람·연수 저장 흉내: 판(eTag)이 있는 파일 하나. PUT을 어떻게 실패시킬지 정한다 */
class FileFake {
  public ver = 1;
  public data: string;
  public puts: { ifMatch?: string; opts?: ICallOpts }[] = [];
  public mode: ('ok' | 'after' | 'before' | 'late')[] = [];
  private pending?: { data: string; ifMatch?: string };
  constructor(init: unknown) {
    this.data = JSON.stringify(init);
  }
  public meta = async (): Promise<{ id: string; eTag: string }> => ({ id: 'm', eTag: `"v${this.ver}"` });
  public call = async (m: string, _p: string, body?: ArrayBuffer, h?: Record<string, string>, _s?: unknown, _r?: unknown, opts?: ICallOpts): Promise<void> => {
    if (m !== 'PUT') return;
    if (this.pending) {
      const p = this.pending;
      this.pending = undefined;
      if (p.ifMatch === `"v${this.ver}"`) {
        this.data = p.data;
        this.ver++;
      }
    }
    const ifMatch = h && h['If-Match'];
    this.puts.push({ ifMatch, opts });
    const mode = this.mode.shift() || 'ok';
    const text = new TextDecoder().decode(body);
    if (mode === 'before') throw new GraphError(504, 'Gateway Timeout');
    if (mode === 'late') {
      this.pending = { data: text, ifMatch };
      throw new GraphError(0, 'network', 'network');
    }
    if (ifMatch && ifMatch !== `"v${this.ver}"`) throw new GraphError(412, 'Precondition Failed');
    this.data = text;
    this.ver++;
    if (mode === 'after') throw new GraphError(502, 'Bad Gateway');
  };
}

describe('R15C-4 회람·연수 저장(판 걸기)이 결과를 모를 때 한 번만 들어간다', () => {
  const circ = (): ICircular =>
    ({ id: '20261217-090000-t001', title: '연수', body: '본문', by: '담당', byEmail: 't1@x', byId: 'u0', at: '2026-12-17T00:00:00Z', to: [], files: [], reminded: [] } as unknown as ICircular);
  const circStore = (f: FileFake): CircularStore => {
    const st = new CircularStore({ call: f.call } as unknown as Graph, { driveId: 'd', folderId: 'F' });
    const o = st as unknown as { item: unknown; reload: unknown };
    o.item = f.meta;
    o.reload = async (): Promise<ICircularState> => ({ c: JSON.parse(f.data) as ICircular, receipts: [] });
    return st;
  };
  const at = '2026-12-17T03:00:00.000Z';
  const remind = (c: ICircular): ICircular | undefined => ((c.reminded || []).indexOf(at) >= 0 ? undefined : { ...c, reminded: (c.reminded || []).concat(at) });

  it.each(['after', 'late'] as const)("회람 '다시 알린 때' 저장이 %s: 한 번만 붙고 던지지 않는다", async (mode) => {
    const f = new FileFake(circ());
    f.mode = [mode];
    const r = await circStore(f).patch(circ().id, remind);
    expect((JSON.parse(f.data) as ICircular).reminded).toEqual([at]);
    expect(r.c.reminded).toEqual([at]);
    expect(f.puts.every((p) => !!p.opts && p.opts.noRetry === true)).toBe(true);
  });
  it('닿기 전에 실패하면 같은 판으로 다시 저장', async () => {
    const f = new FileFake(circ());
    f.mode = ['before'];
    await circStore(f).patch(circ().id, remind);
    expect((JSON.parse(f.data) as ICircular).reminded).toEqual([at]);
    expect(f.puts).toHaveLength(2);
    expect(f.puts[0].ifMatch).toBe(f.puts[1].ifMatch);
  });
  it('결과 모름만 이어지면 그 오류(동시 수정 안내가 아님)', async () => {
    const f = new FileFake(circ());
    f.mode = ['before', 'before', 'before', 'before', 'before'];
    await expect(circStore(f).patch(circ().id, remind)).rejects.toMatchObject({ status: 504 });
  });
  it('화면의 회람 fn·연수 첨부 fn은 같은 것을 두 번 붙이지 않는다', () => {
    expect(readSrc('components/CircularView.tsx')).toContain('(c.reminded || []).indexOf(at) >= 0 ? undefined');
    expect(readSrc('components/TrainingEditor.tsx')).toContain('const more = up.filter((f) => have.indexOf(f.url) < 0);');
  });

  const train = (): ITraining => ({ id: 't1', year: 2026, title: '연수', files: [] } as unknown as ITraining);
  const trainStore = (f: FileFake): TrainingStore => {
    const st = new TrainingStore({ call: f.call } as unknown as Graph, { driveId: 'd', folderId: 'F' }, 'cd');
    const o = st as unknown as { item: unknown; reload: unknown };
    o.item = f.meta;
    o.reload = async (): Promise<ITrainState> => ({ t: JSON.parse(f.data) as ITraining, subs: [], oks: [], redos: [] });
    return st;
  };
  const addFile = (l: ITraining): ITraining | undefined => {
    const up = [{ name: '안내.pdf', url: 'https://x/a.pdf' }] as unknown as ITraining['files'];
    const have = (l.files || []).map((x) => x.url);
    const more = (up || []).filter((x) => have.indexOf(x.url) < 0);
    return more.length ? { ...l, files: (l.files || []).concat(more) } : undefined;
  };
  it.each(['after', 'late'] as const)('연수 첨부 저장이 %s: 첨부가 한 번만', async (mode) => {
    const f = new FileFake(train());
    f.mode = [mode];
    await trainStore(f).patch(train(), addFile);
    expect((JSON.parse(f.data) as ITraining).files).toHaveLength(1);
    expect(f.puts.every((p) => !!p.opts && p.opts.noRetry === true)).toBe(true);
  });
  it('연수: 결과 모름만 이어지면 그 오류', async () => {
    const f = new FileFake(train());
    f.mode = ['before', 'before', 'before', 'before', 'before'];
    await expect(trainStore(f).patch(train(), addFile)).rejects.toMatchObject({ status: 504 });
  });
});

// ---------------------------------------------------------------- R15C-5

describe('R15C-5 다른 화면이 다시 보내기로 다시 건 줄은 오래된 화면이 지우지 않는다', () => {
  const base = { title: EXAM, to: 'a@x', notifyDate: '2026-12-17', message: '<p>안내</p>' };
  it('sameContent: 시각이 바뀜·실패 표시가 지워짐(보내기 전)·횟수가 줄면 다른 내용', () => {
    expect(sameContent({ ...base, time: '09:00' }, { ...base, time: '07:30' })).toBe(false);
    expect(sameContent({ ...base, time: '07:30' }, { ...base, time: '07:30' })).toBe(true);
    expect(sameContent({ ...base, failed: undefined, sent: false }, { ...base, failed: '실패 07:50' })).toBe(false);
    expect(sameContent({ ...base, tries: 0 }, { ...base, tries: 2 })).toBe(false);
    expect(sameContent({ ...base, tries: 3 }, { ...base, tries: 2 })).toBe(true);
    // 시각을 읽지 못한 쪽(빈 시각은 Graph가 빼고 줌)은 비교하지 않는다
    expect(sameContent({ ...base }, { ...base, time: '07:30' })).toBe(true);
  });
  it("예약 기록 취소: 내가 읽은 뒤 다른 화면이 다시 보내기로 다시 걸었으면 'changed'이고 줄은 남는다", async () => {
    const s = useList();
    s.add('1', { Title: EXAM, Sent: true, SendError: '실패 07:50', Tries: 3, NotifyTime: '07:30' });
    const mine = toLogRow({ id: '1', eTag: s.etag('1'), fields: s.items['1'].fields as never }) as IRemindLogRow;
    const other = new RemindLogStore(s.graph(), { siteUrl: 'x' } as never);
    await other.resend({ ...mine }, new Date(2026, 11, 16, 14, 3));
    expect(s.items['1'].fields).toMatchObject({ Sent: false, SendError: '', Tries: 0 });
    // 오래된 화면(실패 줄로 읽음)이 지우기
    const r = await new RemindLogStore(s.graph(), { siteUrl: 'x' } as never).cancel('1', mine.etag, mine);
    expect(r).toBe('changed');
    expect(s.items['1']).toBeDefined();
  });
  it("수업 변경 알림 취소: 시각이 바뀐 줄은 'changed'", async () => {
    const s = useList();
    s.add('1', { Title: '가나 2026-12-17', NotifyTime: '07:30', Message: '<p>옛</p>' });
    const tag = s.etag('1');
    s.touch('1', { NotifyTime: '08:10' });
    const q = new RemindQueue(s.graph(), { siteUrl: 'x' } as never);
    expect(await q.remove('1', tag, { title: '가나 2026-12-17', to: 'a@x', notifyDate: '2026-12-17', message: '<p>옛</p>', time: '07:30' })).toBe('changed');
    expect(s.items['1']).toBeDefined();
  });
  it('화면이 취소할 때 실패 표시·횟수·시각을 함께 넘긴다', () => {
    // 17회차(R17C-3): 확인 뒤 일은 services/examRun.ts로 옮김
    expect(readSrc('services/examRun.ts')).toContain("sender.cancel(x.id, x.etag, { ...x, time: x.time || '07:30' })");
    expect(readSrc('components/RemindQueueView.tsx')).toMatch(/failed: [^,]+, tries: /);
    expect(readSrc('components/ClassChangeView.tsx')).toContain('failed: q && q.failed, tries: q && q.tries');
  });
});

// ---------------------------------------------------------------- R15F-1

describe('R15F-1 두 화면이 거의 동시에 감독 안내를 보낼 때', () => {
  it('A가 옛 예약을 잡은 뒤 B가 읽으면: B에게 그 분은 바꾸는 중(보내거나 걸지 않음), A는 마무리해 새 예약은 한 벌', async () => {
    const s = useList();
    s.add('1', { Title: EXAM, ToEmail: 'a@x' });
    s.add('2', { Title: '감독|2026-12-17|b@x', ToEmail: 'b@x' });
    const A = new ExamSender(s.graph(), { siteUrl: 'x' } as never);
    const B = new ExamSender(s.graph(), { siteUrl: 'x' } as never);
    const aOld = (await A.itemsOn('2026-12-17')).filter((x) => x.to === 'a@x');
    let bResult: { busyA: boolean; busyB: boolean; oldA: number } | undefined;
    // A: 잡은 뒤 새 예약을 거는 사이에 B가 목록을 읽고 판단한다
    const act = jest.fn(async () => {
      const day = await B.itemsOn('2026-12-17');
      const busy = examBusy(day);
      bResult = { busyA: busy.mail('A@X'), busyB: busy.mail('b@x'), oldA: day.filter((x) => !x.sent && x.to === 'a@x').length };
      // B는 바쁜 분께는 걸지 않는다(ExamView의 보내기 고리). b@x는 정상으로 진행
      if (!busy.mail('a@x')) await B.add({ Title: EXAM, NotifyDate: '2026-12-17', ToEmail: 'a@x', Message: '<p>B</p>', Sent: false, Sender: 'B' }, '08:00');
      await A.add({ Title: EXAM, NotifyDate: '2026-12-17', ToEmail: 'a@x', Message: '<p>A</p>', Sent: false, Sender: 'A' }, '08:00');
    });
    const r = await replaceOldRows(A, aOld, act, 'delete');
    expect(r.ok).toBe(true);
    expect(bResult).toEqual({ busyA: true, busyB: false, oldA: 0 });
    const toA = Object.keys(s.items).filter((k) => s.items[k].fields.ToEmail === 'a@x');
    expect(toA).toHaveLength(1);
    expect(s.items[toA[0]].fields.Message).toBe('<p>A</p>');
  });
  it('채널 옛 예약이 방금 잡혔으면 channel = true', () => {
    const now = new Date(2026, 11, 17, 9, 0);
    const ch = { id: '9', title: '감독|2026-12-17|채널', notifyDate: '2026-12-17', to: '', sent: true, channel: true, message: '', failed: CLAIM_MARK, changedAt: now.getTime() - 60000 } as IExamItem;
    expect(examBusy([ch], now).channel).toBe(true);
  });
  it(`${CLAIM_FRESH_MIN}분이 지난 잡힘(멈춘 화면)은 막지 않는다('확인 필요'로 남음). 고친 때를 모르면 막는다`, () => {
    const now = new Date(2026, 11, 17, 9, 0);
    const x = { sent: true, failed: CLAIM_MARK };
    expect(freshClaim({ ...x, changedAt: now.getTime() - (CLAIM_FRESH_MIN + 1) * 60000 }, now)).toBe(false);
    expect(freshClaim({ ...x, changedAt: now.getTime() - 60000 }, now)).toBe(true);
    expect(freshClaim(x, now)).toBe(true);
    expect(freshClaim({ sent: false, changedAt: now.getTime() }, now)).toBe(false);
    const old = { id: '1', title: EXAM, notifyDate: '2026-12-17', to: 'a@x', sent: true, channel: false, message: '', failed: CLAIM_MARK, changedAt: now.getTime() - 3600000 } as IExamItem;
    expect(examBusy([old], now).mail('a@x')).toBe(false);
  });
  it('ExamView: 읽은 줄로 examBusy를 구해 그 분·채널은 잡기·보내기 전에 건너뛰고 확인 창에 알린다', () => {
    const v = readSrc('components/ExamView.tsx');
    // 16회차(R16C-1·R16F-2): 확인 창 전에는 서버 시각으로, 누른 뒤에는 목록을 다시 읽은 recheckDay의 busy로
    expect(v).toContain('examBusy(dayItems, serverNowOf(graph), sender.ownClaims())');
    expect(v).toContain('다른 화면이 바꾸는 중인 예약 ${busyHere.length}건');
    // 17회차(R17C-3): 누른 뒤 일은 services/examRun.ts(동작 시험은 round17g1)
    const r = readSrc('services/examRun.ts');
    expect(r).toContain('const busy = re.busy;');
    const loop = r.slice(r.indexOf('if (bRows.length) {'), r.indexOf('const mine = personal ==='));
    expect(loop).toContain('busyNames.push(t.name);');
    expect(loop).toContain('continue;');
    expect(r).toContain('&& chBusy.length) {');
  });
});

// ---------------------------------------------------------------- R15U-4·5·9·10, R15F-3

describe('R15U-5 지우지 못한 까닭 세 가지를 같은 낱말로', () => {
  it('KEPT_SHORT·keptSentence·countKept', () => {
    expect(KEPT_SHORT).toEqual({ changed: '그사이 바뀜', busy: '다른 화면이 바꾸는 중', unread: '확인하지 못함' });
    const c = countKept(['removed', 'changed', 'changed', 'busy', 'unread', 'sent']);
    expect(c).toEqual({ changed: 2, busy: 1, unread: 1 });
    expect(keptTotal(c)).toBe(4);
    expect(keptSentence(c)).toBe(' 2건은 그사이 바뀌어, 1건은 다른 화면이 바꾸는 중이라 취소하지 못했습니다(아직 갈 수 있음). 1건은 취소됐는지 확인하지 못했습니다.');
    expect(keptSentence({ unread: 2 }, '지우기')).toBe(' 2건은 지워졌는지 확인하지 못했습니다.');
  });
  it('당번 없는 날 취소 글', () => {
    expect(offDayCancelNote({ removed: 0, sent: 0, kept: 1, why: { busy: 1 } })).toContain('1건은 다른 화면이 바꾸는 중이라 취소하지 못했습니다(아직 갈 수 있음)');
  });
  it("예약 기록: 방금 잡힌 줄은 '다른 화면이 바꾸는 중', 오래된 것은 '확인 필요'", () => {
    const now = new Date(2026, 11, 17, 9, 0);
    const r = { sent: true, failed: CLAIM_MARK, tries: 0, sentAt: '' };
    expect(statusText(logStatus({ ...r, changedAt: now.getTime() - 60000 }, now))).toBe('다른 화면이 바꾸는 중');
    expect(statusText(logStatus({ ...r, changedAt: now.getTime() - 3600000 }, now))).toBe('확인 필요(바꾸다 멈춤)');
  });
});

describe('R15U-4 수업 변경·예약 알림 지우기 결과 글', () => {
  it("'위' 예약 목록, 까닭별 묶음, 겹친 마침표 없음", () => {
    const t = notRemovedText([
      { who: '가나 12/17(목)', why: 'changed' },
      { who: '다라 12/17(목)', why: 'busy' },
      { who: '마바 12/17(목)', why: 'unread', err: '연결이 끊겼습니다.' },
      { who: '사아 12/17(목)', why: 'unread', err: '연결이 끊겼습니다.' }
    ]);
    expect(t).toBe(
      // 16회차(R16U-5): 날짜 괄호와 겹치지 않게 ' · 까닭', 확인 못 한 까닭은 수 바로 뒤에 한 번
      '이번 엑셀에서 빠졌지만 지우지 못한 알림 2건(아직 갈 수 있음): 가나 12/17(목) · 그사이 바뀜, 다라 12/17(목) · 다른 화면이 바꾸는 중. ' +
        '이번 엑셀에서 빠져 지우려 했지만 지웠는지 확인하지 못한 알림 2건(까닭: 연결이 끊겼습니다): 마바 12/17(목), 사아 12/17(목). ' +
        '남아 있으면 위 ‘📬 예약된 당일 알림’에서 지워 주세요.'
    );
    expect(t).not.toContain('.)');
    expect(t).not.toContain('..');
    expect(t).not.toContain('아래');
  });
  it('notRemovedGroups: 확인 못 함만', () => {
    expect(notRemovedGroups([{ who: '가', why: 'unread' }])).toEqual({ kept: 0, keptNames: '', unread: 1, unreadNames: '가', unreadCause: '' });
  });
  it('예약 알림 화면도 두 묶음으로 알린다', () => {
    const v = readSrc('components/RemindQueueView.tsx');
    expect(v).toContain('지우지 못한 알림 ${g.kept}건(아직 갈 수 있음)'); // 16회차(R16U-5): 수를 적는다
    expect(v).toContain('지웠는지 확인하지 못한 알림');
  });
});

describe('R15U-9 예약 기록 취소·지우기 글', () => {
  it("'지우기했습니다' 대신 '지웠습니다'", () => {
    // 주석 줄은 빼고 본다
    const v = readSrc('components/RemindLog.tsx')
      .split('\n')
      .filter((l) => !/^\s*\/\//.test(l))
      .join('\n');
    expect(v).not.toContain('지우기했습니다');
    expect(v).not.toMatch(/\$\{[^}]*\}했습니다/);
    expect(v).toContain("${o ? '취소했습니다' : '지웠습니다'}");
    expect(v).toContain("${o ? '취소하고' : '지우고'} 멈췄습니다");
  });
});

describe('R15U-10 당번 없는 날로 정할 때 이미 간 알림', () => {
  const item = (o: Partial<IRemindItem>): IRemindItem =>
    ({ id: '1', title: 't', notifyDate: '2026-12-17', to: 'a@x', sent: false, cc: false, kind: 'k', date: '2026-12-17', before: 0, rest: 'r', ...o } as IRemindItem);
  it('보냄인 당번 알림만(사본·멈춘 줄·잡힌 줄 빼고)', () => {
    const all = [
      item({ id: '1', sent: true }),
      item({ id: '2', sent: false }),
      item({ id: '3', sent: true, cc: true }),
      item({ id: '4', sent: true, failed: '실패 07:50', tries: 3 }),
      item({ id: '5', sent: true, failed: CLAIM_MARK })
    ];
    expect(offDayGone(all).map((x) => x.id)).toEqual(['1']);
  });
  it('안내 글(같은 분은 한 번)과 노란 막대', () => {
    expect(offDayGoneNote(['가나', '가나', '다라'])).toBe(' 이 날 당번 알림 3건(가나, 다라)은 이미 갔습니다. 당번이 없다고 따로 알려 주세요.');
    expect(offDayGoneNote([])).toBe('');
    expect(readSrc('components/DutyView.tsx')).toContain('ok: !remindKept && !goneNote && !remindSentMeanwhile &&');
  });
});

describe("R15F-3 '확인 필요' 줄을 어디서 정리하는지", () => {
  it('잠긴 칸 설명이 시험 감독 › 📋 예약 확인·보낸 기록을 가리킨다', () => {
    const r = toLogRow({ id: '1', eTag: '"e,1"', fields: { Title: EXAM, NotifyDate: '2026-12-17', ToEmail: 'a@x', Sent: true, SendError: CLAIM_MARK } as never });
    expect(lockedTitle(r)).toContain('시험 감독 › 📋 예약 확인·보낸 기록에서 골라 지웁니다');
    const now = new Date();
    // 16회차(R16U-1·R16U-3): '다른 화면이 이 예약을 바꾸는 중입니다(HH:MM까지)'
    expect(lockedTitle({ ...r, changedAt: now.getTime() - 60000 }, now)).toContain('다른 화면이 이 예약을 바꾸는 중입니다(');
  });
});
