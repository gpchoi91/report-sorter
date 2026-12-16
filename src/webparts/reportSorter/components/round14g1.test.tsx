/**
 * @jest-environment jsdom
 */
/**
 * 14회차 g1 시험(예약 알림을 잃거나 두 번 보내지 않게. 가짜 목록·가짜 fetch만 씀. 실제 학교 시스템에는 보내지 않는다. 이름·메일은 지어낸 값)
 *  R14C-1  판(If-Match)을 건 쓰기는 Graph가 저절로 다시 보내지 않는다(처리된 뒤 502·끊김이면 다시 보낸 쓰기가 자기 판 때문에 412를 받아
 *          '그사이 보냄'으로 잘못 읽혀 옛 예약·새 예약이 모두 사라졌음). 결과를 모르면 다시 읽어 판정: 잡기·되돌리기·고치기·다시 보내기·지우기
 *  R14C-9  위를 진짜 Graph.call + 가짜 fetch(적용한 뒤 502·연결 끊김)로 확인
 *  R14C-2  취소가 412 뒤 다시 읽은 줄의 내용(제목·받는 곳·알림 날·메시지)이 바뀌었으면 지우지 않음(오래된 화면이 더 새 알림을 지우지 않게)
 *  R14C-3  시험 감독 '결과 모름' 확인이 그사이 보낸 새 줄도 '걸림'으로 봄
 *  R14U-3·6·7·9, R14C-10 화면 글·세기·펼침
 */
import * as React from 'react';
import * as fs from 'fs';
import * as path from 'path';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { CLAIM_MARK, DutyReminders, IF_MATCH_OPTS, cancelRow, remindTitle, sameContent } from '../services/dutyRemind';
import { ExamSender, IExamItem, IOldRows, examRowWho, madeNewRow, replaceOldRows } from '../services/examSend';
import { Graph, GraphError } from '../services/graph';
import { IRemindLogRow, RemindLogStore, isExamRow, toLogRow } from '../services/remindLog';
import { REMOVE_KEPT_SHORT, RemindQueue } from '../services/remindQueue';
import { resultLine } from '../services/teamMembers';
import { DUTY_KINDS } from '../services/duty';
import { DutyViewParts, dutyNeedsLook, dutyRemindSummary, offDayCancelNote } from './DutyView';
import { RemindQueueView } from './RemindQueueView';
import { RemindLog, lockedTitle } from './RemindLog';
import { notRemovedText } from './ClassChangeView';

const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;

/** 저장소의 원본 파일(시험은 lib 아래에서 돌아도 같은 깊이) */
const ROOT = path.join(__dirname, '../../../..');
const readSrc = (rel: string): string => fs.readFileSync(path.join(ROOT, 'src/webparts/reportSorter', rel), 'utf8');

// ---------------------------------------------------------------- 가짜 SharePoint 목록(진짜 Graph.call이 부르는 fetch)

type Fields = Record<string, unknown>;
type Fail = 502 | 503 | 504 | 'network';

/**
 * '예약 알림' 목록을 흉내 내는 fetch. 줄마다 판(eTag)이 있고 If-Match가 다르면 412.
 * failNext: 다음 쓰기(PATCH·DELETE)를 적용한 뒤(after) 또는 적용하기 전에(before) 실패로 돌려준다(502·503·504·연결 끊김).
 * late(15회차 g3, R15C-9): 실패로 돌려주고 그때는 적용하지 않다가, 그다음 쓰기 요청이 오기 바로 전에 적용한다(SharePoint가 첫 쓰기를
 * 늦게 적용하는 경우: 그사이 다시 읽으면 옛 판이 보이고, 같은 판으로 다시 쓰면 412).
 * Graph.call이 다시 보내면 requests에 그대로 남는다
 */
class SpList {
  public items: { [id: string]: { v: number; fields: Fields } } = {};
  public requests: { m: string; id?: string; ifMatch?: string }[] = [];
  public failNext?: { when: 'after' | 'before' | 'late'; how: Fail; id?: string };
  /** late로 실패시킨 쓰기(다음 쓰기 요청 바로 전에 적용) */
  private pending?: { m: string; id: string; ifMatch?: string; body?: string };
  /** 쓰기 바로 전에 다른 화면·흐름이 한 일 */
  public beforeWrite?: (id: string) => void;
  private seq = 200;

  public add(id: string, fields: Fields): void {
    this.items[id] = { v: 1, fields: { NotifyDate: '2026-12-15', ToEmail: 'a@x', Message: '<p>안내</p>', Sent: false, ...fields } };
  }
  public etag(id: string): string {
    return `"{ab12cd34-0000-4000-8000-0000000000${id.padStart(2, '0').slice(-2)}},${this.items[id].v}"`;
  }
  /** 다음 쓰기를 실패로(속성 대신 함수로: 시험 코드의 await 뒤 대입 경고를 피함) */
  public fail(f: { when: 'after' | 'before' | 'late'; how: Fail; id?: string }): void {
    this.failNext = f;
  }
  public writes(m?: string): number {
    return this.requests.filter((r) => (m ? r.m === m : r.m !== 'GET')).length;
  }
  private raw(id: string): unknown {
    return { id, eTag: this.etag(id), fields: { ...this.items[id].fields } };
  }
  private res(status: number, body?: unknown): Response {
    return {
      ok: status >= 200 && status < 300,
      status,
      statusText: '',
      headers: { get: (k: string) => (k === 'Content-Type' && body !== undefined ? 'application/json' : k === 'Retry-After' ? '0' : null) },
      json: async () => (body === undefined ? {} : body),
      arrayBuffer: async () => new ArrayBuffer(0)
    } as unknown as Response;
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
    this.applyPending();
    const fail = this.failNext && (!this.failNext.id || this.failNext.id === id) ? this.failNext : undefined;
    if (fail) this.failNext = undefined;
    const failOut = (): Response => {
      if (fail!.how === 'network') throw new TypeError('Failed to fetch');
      return this.res(fail!.how, { error: { message: 'Bad Gateway' } });
    };
    if (fail && fail.when === 'before') return failOut();
    if (fail && fail.when === 'late') {
      this.pending = { m, id: id!, ifMatch: h['If-Match'], body: init.body === undefined ? undefined : String(init.body) };
      return failOut();
    }
    if (this.beforeWrite) this.beforeWrite(id!);
    if (!this.items[id!]) return this.res(404, { error: { code: 'itemNotFound', message: 'nf' } });
    if (h['If-Match'] && h['If-Match'] !== this.etag(id!)) return this.res(412, { error: { message: 'Precondition Failed' } });
    if (m === 'DELETE') delete this.items[id!];
    else if (m === 'PATCH') {
      this.items[id!].fields = { ...this.items[id!].fields, ...(JSON.parse(String(init.body)) as Fields) };
      this.items[id!].v++;
    }
    if (fail) return failOut();
    return this.res(m === 'DELETE' ? 204 : 200, m === 'DELETE' ? undefined : {});
  };
  /** late로 미뤄 둔 쓰기를 지금 적용(그 쓰기의 If-Match가 지금 판과 다르면 적용하지 않음) */
  private applyPending(): void {
    const p = this.pending;
    this.pending = undefined;
    if (!p || !this.items[p.id]) return;
    if (p.ifMatch && p.ifMatch !== this.etag(p.id)) return;
    if (p.m === 'DELETE') delete this.items[p.id];
    else if (p.m === 'PATCH') {
      this.items[p.id].fields = { ...this.items[p.id].fields, ...(JSON.parse(String(p.body)) as Fields) };
      this.items[p.id].v++;
    }
  }
  /** 진짜 Graph(사이트·목록 찾기만 가짜) */
  public graph(): Graph {
    const g = new Graph({ getToken: async () => 't' });
    (g as unknown as { getSiteId: () => Promise<string> }).getSiteId = async () => 's';
    (g as unknown as { getList: () => Promise<unknown> }).getList = async () => ({ id: 'l', webUrl: 'https://x/l' });
    return g;
  }
}

const P = (id: string): string => `/sites/s/lists/l/items/${id}`;
const realFetch = global.fetch;
let sp: SpList;
const useSp = (): SpList => {
  sp = new SpList();
  global.fetch = sp.fetch as unknown as typeof fetch;
  return sp;
};
afterAll(() => {
  global.fetch = realFetch;
});

describe('R15C-9 가짜 목록의 늦은 적용(late): 결과 모름 뒤 다시 읽으면 옛 판, 같은 판으로 다시 쓰면 412', () => {
  it('첫 PATCH는 504로 돌려주고 적용하지 않다가 다음 쓰기 바로 전에 적용', async () => {
    const s = new SpList();
    s.add('1', { Title: 't' });
    const v1 = s.etag('1');
    const req = (m: string, ifMatch?: string, body?: unknown): Promise<Response> =>
      s.fetch(`https://graph.microsoft.com/v1.0${P('1')}/fields`, { method: m, headers: ifMatch ? { 'If-Match': ifMatch } : {}, body: body === undefined ? undefined : JSON.stringify(body) });
    s.fail({ when: 'late', how: 504 });
    expect((await req('PATCH', v1, { SendError: '앱이 바꾸는 중' })).status).toBe(504);
    // 다시 읽으면 아직 옛 판·옛 내용
    expect((await req('GET')).status).toBe(200);
    expect([s.etag('1'), s.items['1'].fields.SendError]).toEqual([v1, undefined]);
    // 같은 판으로 다시 쓰면: 그 바로 전에 첫 쓰기가 적용되어 412, 내용은 첫 쓰기
    expect((await req('PATCH', v1, { SendError: '앱이 바꾸는 중' })).status).toBe(412);
    expect(s.items['1'].fields.SendError).toBe('앱이 바꾸는 중');
    expect(s.etag('1')).not.toBe(v1);
    expect(s.requests.map((r) => r.m)).toEqual(['PATCH', 'GET', 'PATCH']);
  });
  it('미룬 쓰기의 판이 그사이 바뀌었으면 적용하지 않음(늦게 와도 SharePoint가 판을 봄)', async () => {
    const s = new SpList();
    s.add('1', { Title: 't' });
    s.add('2', { Title: 'u' });
    const v1 = s.etag('1');
    s.fail({ when: 'late', how: 'network', id: '1' });
    await expect(s.fetch(`https://graph.microsoft.com/v1.0${P('1')}`, { method: 'DELETE', headers: { 'If-Match': v1 } })).rejects.toThrow('Failed to fetch');
    expect(s.items['1']).toBeDefined();
    s.items['1'].v++;
    expect((await s.fetch(`https://graph.microsoft.com/v1.0${P('2')}/fields`, { method: 'PATCH', headers: {}, body: JSON.stringify({ Sent: true }) })).status).toBe(200);
    expect(s.items['1']).toBeDefined();
  });
});

describe('R14C-1 판을 건 쓰기는 Graph가 저절로 다시 보내지 않는다', () => {
  const g = (): Graph => new Graph({ getToken: async () => 't' });
  const seq = (list: (number | 'network')[]): { n: () => number } => {
    let i = 0;
    global.fetch = jest.fn(async () => {
      const s = list[Math.min(i++, list.length - 1)];
      if (s === 'network') throw new TypeError('Failed to fetch');
      return {
        ok: s >= 200 && s < 300,
        status: s,
        statusText: '',
        // 15회차(R15C-2): Retry-After가 붙은 503은 조절(처리 안 됨)이라 noRetry여도 다시 보낸다. 여기 503은 Retry-After 없는 서버 오류
        headers: { get: (k: string) => (k === 'Retry-After' ? (s === 503 ? null : '0') : k === 'Content-Type' ? 'application/json' : null) },
        json: async () => ({}),
        arrayBuffer: async () => new ArrayBuffer(0)
      } as unknown as Response;
    }) as unknown as typeof fetch;
    return { n: () => i };
  };
  it('IF_MATCH_OPTS는 noRetry', () => {
    expect(IF_MATCH_OPTS.noRetry).toBe(true);
  });
  it.each([502, 503, 504])('noRetry PATCH가 %i을 받으면 한 번만 보내고 그 상태로 던진다', async (st) => {
    const s = seq([st, 200]);
    await expect(g().call('PATCH', '/x/fields', { a: 1 }, { 'If-Match': '"e,1"' }, undefined, undefined, { noRetry: true })).rejects.toMatchObject({ status: st });
    expect(s.n()).toBe(1);
  });
  it('noRetry DELETE가 연결이 끊기면 한 번만 보내고 연결 끊김(0, network)으로 던진다', async () => {
    const s = seq(['network', 204]);
    await expect(g().call('DELETE', '/x', undefined, { 'If-Match': '"e,1"' }, undefined, undefined, { noRetry: true })).rejects.toMatchObject({
      status: 0,
      code: 'network'
    });
    expect(s.n()).toBe(1);
  });
  it('처리 전에 거절된 요청 과다(429)·잠김(423)은 noRetry여도 다시 보낸다', async () => {
    const s = seq([429, 423, 200]);
    await expect(g().call('PATCH', '/x/fields', { a: 1 }, undefined, undefined, undefined, { noRetry: true })).resolves.toBeDefined();
    expect(s.n()).toBe(3);
  });
  it('noRetry가 아니면 예전처럼 502에 다시 보낸다(판 없는 PATCH)', async () => {
    const s = seq([502, 200]);
    await expect(g().call('PATCH', '/x/fields', { a: 1 })).resolves.toBeDefined();
    expect(s.n()).toBe(2);
  });
});

describe('R14C-1·R14C-9 시험 감독 옛 예약 잡기: 적용한 뒤 502·끊김(진짜 Graph.call)', () => {
  const oldRow = async (s: SpList): Promise<{ e: ExamSender; x: IExamItem }> => {
    s.add('1', { Title: '감독|2026-12-15|a@x', ToEmail: 'a@x' });
    const e = new ExamSender(s.graph(), { siteUrl: 'x' } as never);
    const x = (await e.itemsOn('2026-12-15'))[0];
    return { e, x };
  };
  it.each([502, 504, 'network'] as Fail[])('잡기가 적용된 뒤 %s: 다시 보내지 않고 다시 읽어 내가 잡은 것으로 이어 가 새 예약을 걸고 옛 예약을 지운다', async (how) => {
    const s = useSp();
    const { e, x } = await oldRow(s);
    s.fail({ when: 'after', how });
    const act1 = jest.fn(async () => {
      await e.add({ Title: '감독|2026-12-15|a@x', NotifyDate: '2026-12-15', ToEmail: 'a@x', Message: '<p>새</p>', Sent: false, Sender: '담당' }, '08:00');
    });
    const r = await replaceOldRows(e, [x], act1, 'delete');
    expect(r).toMatchObject({ ok: true, raced: 0, unknown: 0, unfinished: 0 });
    expect(act1).toHaveBeenCalledTimes(1);
    expect(s.items['1']).toBeUndefined();
    const rows = Object.keys(s.items).map((k) => s.items[k].fields);
    expect(rows).toHaveLength(1);
    expect(rows[0]).toMatchObject({ Message: '<p>새</p>', Sent: false });
    // 잡기 PATCH는 한 번만(저절로 다시 보내 412를 받지 않음)
    expect(s.requests.filter((q) => q.m === 'PATCH' && q.id === '1')).toHaveLength(1);
  });
  it('잡기가 닿기 전에 502: 판이 그대로라 같은 판으로 다시 잡는다', async () => {
    const s = useSp();
    const { e, x } = await oldRow(s);
    s.fail({ when: 'before', how: 502 });
    expect(await e.claim(x)).toBe('ok');
    expect(s.items['1'].fields).toMatchObject({ Sent: true, SendError: CLAIM_MARK });
    const p = s.requests.filter((q) => q.m === 'PATCH');
    expect(p).toHaveLength(2);
    expect(p[0].ifMatch).toBe(p[1].ifMatch);
  });
  it("결과를 모르는 실패 뒤 그사이 흐름이 보냈으면 'sent'(두 번 가지 않게 새 일을 하지 않음)", async () => {
    const s = useSp();
    const { e, x } = await oldRow(s);
    s.fail({ when: 'before', how: 'network' });
    const orig = s.fetch;
    let sent = false;
    s.fetch = async (u, init) => {
      const out = await orig(u, init).catch((err) => {
        if (!sent) {
          sent = true;
          s.items['1'].fields = { ...s.items['1'].fields, Sent: true, SentAt: '2026-12-15 07:30' };
          s.items['1'].v++;
        }
        throw err;
      });
      return out;
    };
    global.fetch = s.fetch as unknown as typeof fetch;
    expect(await e.claim(x)).toBe('sent');
  });
  it("다른 화면이 잡고 있는 줄(진짜 412)은 'busy': 새 일을 하지 않고 '그사이 보냄'으로 세지 않는다", async () => {
    const s = useSp();
    const { e, x } = await oldRow(s);
    s.items['1'].fields = { ...s.items['1'].fields, Sent: true, SendError: CLAIM_MARK };
    s.items['1'].v++;
    const act1 = jest.fn(async () => undefined);
    const r = await replaceOldRows(e, [x], act1, 'delete');
    expect(r).toMatchObject({ ok: false, raced: 0, busy: 1 });
    expect(act1).not.toHaveBeenCalled();
    expect(s.items['1'].fields.SendError).toBe(CLAIM_MARK);
  });
  it('되돌리기가 적용된 뒤 502: 던지지 않고(되돌림 못 함으로 세지 않음) 줄은 원래대로', async () => {
    const s = useSp();
    const { e, x } = await oldRow(s);
    expect(await e.claim(x)).toBe('ok');
    s.fail({ when: 'after', how: 502 });
    await expect(e.release(x)).resolves.toBeUndefined();
    expect(s.items['1'].fields).toMatchObject({ Sent: false, SendError: '' });
    expect(s.requests.filter((q) => q.m === 'PATCH')).toHaveLength(2);
  });
  it('act가 실패해 되돌릴 때 적용 뒤 끊겨도 unreleased 0', async () => {
    const s = useSp();
    const { e, x } = await oldRow(s);
    const r = await replaceOldRows(
      e,
      [x],
      async () => {
        s.fail({ when: 'after', how: 'network' });
        throw new GraphError(403, '권한');
      },
      'delete'
    );
    expect(r).toMatchObject({ ok: false, unreleased: 0 });
    expect(s.items['1'].fields.Sent).toBe(false);
  });
  it("'보냄'으로 적기(markSentNow, 판 걸기)가 적용된 뒤 502: 적은 것으로 본다", async () => {
    const s = useSp();
    s.add('1', { Title: '감독|2026-12-15|a@x', Sent: true, SendError: '실패 07:50', Tries: 3 });
    const e = new ExamSender(s.graph(), { siteUrl: 'x' } as never);
    s.fail({ when: 'after', how: 502 });
    expect(await e.markSentNow('1', new Date(2026, 11, 15, 9, 0), s.etag('1'))).toBe(true);
    expect(s.items['1'].fields).toMatchObject({ Sent: true, SendError: '', Tries: 0 });
  });
});

describe('R14C-1 수업 변경 고치기·기록 다시 보내기·지우기: 적용한 뒤 502·끊김', () => {
  it('RemindQueue.update: 적용된 뒤 502면 고친 것으로 본다(바뀜 오류 아님)', async () => {
    const s = useSp();
    s.add('1', { Title: '가나 2026-12-15', Message: '<p>옛</p>' });
    const q = new RemindQueue(s.graph(), { siteUrl: 'x' } as never);
    s.fail({ when: 'after', how: 502 });
    await expect(q.update('1', { Message: '<p>새</p>' }, s.etag('1'), '<p>옛</p>')).resolves.toBeUndefined();
    expect(s.items['1'].fields.Message).toBe('<p>새</p>');
    expect(s.writes('PATCH')).toBe(1);
  });
  it('RemindQueue.update: 닿기 전에 끊기면 같은 판으로 다시 고친다', async () => {
    const s = useSp();
    s.add('1', { Message: '<p>옛</p>' });
    const q = new RemindQueue(s.graph(), { siteUrl: 'x' } as never);
    s.fail({ when: 'before', how: 'network' });
    await q.update('1', { Message: '<p>새</p>' }, s.etag('1'), '<p>옛</p>');
    expect(s.items['1'].fields.Message).toBe('<p>새</p>');
    expect(s.writes('PATCH')).toBe(2);
  });
  it('RemindLogStore.resend: 적용된 뒤 502면 다시 건 것으로(changed 아님)', async () => {
    const s = useSp();
    s.add('1', { Title: '감독|2026-12-15|a@x', Sent: true, SendError: '실패 07:50', Tries: 3, NotifyTime: '07:30' });
    const st = new RemindLogStore(s.graph(), { siteUrl: 'x' } as never);
    const row = toLogRow({ id: '1', eTag: s.etag('1'), fields: s.items['1'].fields as never });
    s.fail({ when: 'after', how: 502, id: '1' });
    const r = await st.resend(row, new Date(2026, 11, 15, 14, 3));
    expect(r.changed).toBeUndefined();
    expect(s.items['1'].fields).toMatchObject({ Sent: false, SendError: '', Tries: 0 });
  });
  it('cancelRow: 지우기가 적용된 뒤 502·끊김이면 지운 것', async () => {
    for (const how of [502, 'network'] as Fail[]) {
      const s = useSp();
      s.add('1', {});
      s.fail({ when: 'after', how });
      expect(await cancelRow(s.graph(), P('1'), s.etag('1'))).toBe('removed');
      expect(s.writes('DELETE')).toBe(1);
    }
  });
  it('cancelRow: 지우기가 닿기 전에 502면 같은 판으로 한 번 더 지운다', async () => {
    const s = useSp();
    s.add('1', {});
    s.fail({ when: 'before', how: 502 });
    expect(await cancelRow(s.graph(), P('1'), s.etag('1'))).toBe('removed');
    expect(s.writes('DELETE')).toBe(2);
  });
  it('RemindLogStore.remove(보낸 기록 지우기): 적용된 뒤 끊겨도 지운 것', async () => {
    const s = useSp();
    s.add('1', { Sent: true, SentAt: '2026-12-15 07:30' });
    const st = new RemindLogStore(s.graph(), { siteUrl: 'x' } as never);
    s.fail({ when: 'after', how: 'network' });
    expect(await st.remove('1', s.etag('1'))).toBe(true);
  });
});

describe('R14C-2 취소: 다시 읽은 줄의 내용이 바뀌었으면 지우지 않는다', () => {
  it("다른 화면이 같은 줄을 새 내용으로 고쳤으면 'changed'(새 알림을 지우지 않음, 15회차 R15U-5: 까닭을 나눔)", async () => {
    const s = useSp();
    s.add('1', { Title: '가나 2026-12-16', NotifyDate: '2026-12-16', Message: '<p>옛</p>' });
    const read = { tag: s.etag('1'), message: '<p>옛</p>' };
    s.items['1'].fields.Message = '<p>새 엑셀</p>';
    s.items['1'].v++;
    const q = new RemindQueue(s.graph(), { siteUrl: 'x' } as never);
    expect(await q.remove('1', read.tag, { to: 'a@x', notifyDate: '2026-12-16', message: read.message })).toBe('changed');
    expect(s.items['1'].fields.Message).toBe('<p>새 엑셀</p>');
  });
  it('흐름이 실패 횟수·표시만 바꿨으면(내용 그대로) 예전처럼 다시 지운다', async () => {
    const s = useSp();
    s.add('1', { Message: '<p>옛</p>' });
    const tag = s.etag('1');
    s.items['1'].fields = { ...s.items['1'].fields, Tries: 1, SendError: '실패 07:30' };
    s.items['1'].v++;
    expect(await cancelRow(s.graph(), P('1'), tag, { to: 'A@X', notifyDate: '2026-12-15T00:00:00Z', message: '<p>옛</p>' })).toBe('removed');
  });
  it("받는 곳·알림 날·제목이 바뀌어도 'changed'", async () => {
    for (const change of [{ ToEmail: 'b@x' }, { NotifyDate: '2026-12-17' }, { Title: '당번|lunch|2026-12-18|1|지도 2' }]) {
      const s = useSp();
      s.add('1', { Title: '당번|lunch|2026-12-18|1|지도 1' });
      const x = { title: '당번|lunch|2026-12-18|1|지도 1', to: 'a@x', notifyDate: '2026-12-15', message: '<p>안내</p>' };
      const tag = s.etag('1');
      s.items['1'].fields = { ...s.items['1'].fields, ...change };
      s.items['1'].v++;
      expect(await cancelRow(s.graph(), P('1'), tag, x)).toBe('changed');
    }
  });
  it('sameContent: 준 칸만 견주고, 메시지를 못 읽은 줄은 메시지를 견주지 않는다', () => {
    expect(sameContent({ title: ' t ', to: 'A@x', notifyDate: '2026-12-15T00:00:00Z' }, { title: 't', to: 'a@X', notifyDate: '2026-12-15' })).toBe(true);
    expect(sameContent({ message: undefined }, { message: '<p>x</p>' })).toBe(true);
    expect(sameContent({ message: '<p>y</p>' }, { message: '<p>x</p>' })).toBe(false);
    expect(sameContent({}, undefined)).toBe(true);
  });
  it('당번 DutyReminders.cancel·시험 감독 ExamSender.cancel·기록 RemindLogStore.cancel도 내용을 받는다', async () => {
    const mk = (): SpList => {
      const s = useSp();
      s.add('1', { Title: '감독|2026-12-15|a@x', Message: '<p>옛</p>' });
      return s;
    };
    const change = (s: SpList): string => {
      const t = s.etag('1');
      s.items['1'].fields.Message = '<p>다른 화면</p>';
      s.items['1'].v++;
      return t;
    };
    const x = { title: '감독|2026-12-15|a@x', to: 'a@x', notifyDate: '2026-12-15', message: '<p>옛</p>' };
    let s = mk();
    expect(await new DutyReminders(s.graph(), { siteUrl: 'x' } as never).cancel('1', change(s), x)).toBe('changed');
    s = mk();
    expect(await new ExamSender(s.graph(), { siteUrl: 'x' } as never).cancel('1', change(s), x)).toBe('changed');
    s = mk();
    expect(await new RemindLogStore(s.graph(), { siteUrl: 'x' } as never).cancel('1', change(s), x)).toBe('changed');
  });
  it('화면이 읽을 때의 내용을 넘긴다(수업 변경 지우기·예약된 당일 알림·당번·기록·시험 감독)', () => {
    // 15회차(R15C-5): 실패 표시·횟수도 넘긴다
    expect(readSrc('components/ClassChangeView.tsx')).toContain(
      'queue.remove(x.id, etagOf(x.id), { to: x.email, notifyDate: x.date, message: msgOf(x.id), failed: q && q.failed, tries: q && q.tries })'
    );
    expect(readSrc('components/RemindQueueView.tsx')).toContain(
      'store.remove(t.id, t.etag, { to: t.email, notifyDate: t.date, message: t.message, failed: t.failed, tries: t.tries })'
    );
    expect(readSrc('components/DutyView.tsx')).toContain('store.cancel(x.id, x.etag, x)');
    expect(readSrc('components/RemindLog.tsx')).toContain('own.cancel(r.id, r.etag, r)');
    // 17회차(R17C-3): 확인 뒤 일은 services/examRun.ts로 옮김
    expect(readSrc('services/examRun.ts')).toContain("sender.cancel(x.id, x.etag, { ...x, time: x.time || '07:30' })");
  });
});

describe('R14C-3 시험 감독 결과 모름 확인', () => {
  const y = (id: string, more: Partial<IExamItem> = {}): IExamItem => ({
    id,
    title: '감독|2026-12-15|a@x',
    notifyDate: '2026-12-15',
    to: 'a@x',
    sent: false,
    channel: false,
    message: '',
    ...more
  });
  it('그사이 자동 보내기가 보낸 새 줄도 걸린 것으로 본다(처음 읽은 줄은 빼고)', () => {
    expect(madeNewRow([y('old'), y('new', { sent: true, time: '07:30' })], ['old'], '감독|2026-12-15|a@x', 'A@x')).toBe(true);
    expect(madeNewRow([y('old', { sent: true })], ['old'], '감독|2026-12-15|a@x', 'a@x')).toBe(false);
    expect(madeNewRow([y('new', { to: 'b@x' })], [], '감독|2026-12-15|a@x', 'a@x')).toBe(false);
  });
  it('걸린 것으로 보면 잡은 옛 예약은 되돌리지 않고 지운다(옛 예약이 다시 가지 않음)', async () => {
    const log: string[] = [];
    const s = {
      claim: async (x: IExamItem) => {
        log.push(`claim ${x.id}`);
        return 'ok' as const;
      },
      release: async (x: IExamItem) => {
        log.push(`release ${x.id}`);
      },
      remove: async (id: string) => {
        log.push(`remove ${id}`);
        return true;
      },
      markSentNow: async () => true
    } as unknown as IOldRows;
    const r = await replaceOldRows(s, [y('old')], () => Promise.reject(new GraphError(0, 't', 'timeout')), 'delete', new Date(), async () =>
      madeNewRow([y('old'), y('new', { sent: true })], ['old'], '감독|2026-12-15|a@x', 'a@x')
    );
    expect(r.ok).toBe(true);
    expect(log).toEqual(['claim old', 'remove old']);
  });
  it('ExamView가 madeNewRow를 쓴다', () => {
    const src = readSrc('services/examRun.ts');
    expect(src).toContain('madeNewRow(await sender.itemsOn(date), knownIds, title, to)');
    expect(src).not.toContain('!y.sent && y.title === title');
  });
});

describe('R14U-7·R14C-10 시험 감독 경고에 이름, 다른 화면이 바꾸는 중', () => {
  it('examRowWho: 이름, 모르면 이메일, 채널은 채널 게시', () => {
    const t = [{ name: '가나', email: 'a@x' }];
    expect(examRowWho({ channel: false, to: 'A@x' }, t)).toBe('가나');
    expect(examRowWho({ channel: false, to: 'z@x' }, t)).toBe('z@x');
    expect(examRowWho({ channel: true, to: 'channel|t|c' }, t)).toBe('채널 게시');
  });
  it('경고 글: 그사이 보낸·못 지운 이전 예약에 이름을 붙이고, 잡힌 줄(다른 화면)은 따로 알린다', () => {
    const src = readSrc('services/examRun.ts');
    // 15회차 R15U-11: 이름은 10개까지 + ' 외 n건'
    expect(src).toContain("이전 예약(${allNames(sentOld, '건', NAME_MAX)})은 그사이 자동 보내기가 먼저 보내 지우지 못했습니다");
    // 15회차(R15U-5): 취소가 까닭을 돌려줘 다시 읽지 않고 나눈다
    expect(src).toContain("이전 예약(${allNames(notRemoved, '건', NAME_MAX)})은 그사이 바뀌어 지우지 못했습니다(아직 갈 수 있음)");
    expect(src).toContain('다른 화면이 바꾸는 중이라 지우지 않았습니다');
    expect(src).toContain("else if (r === 'busy') busyOld.push(whoOf(x));");
    expect(src).toContain('if (res.busy) {');
  });
});

describe('R14U-7 글', () => {
  it("당번 없는 날 취소: 하나도 못 지웠으면 '0건도 취소했습니다'를 쓰지 않는다", () => {
    // 15회차(R15U-5): 까닭 낱말을 '그사이 바뀜'으로 맞춤
    expect(offDayCancelNote({ removed: 0, sent: 0, kept: 2 })).toBe(
      // 16회차(R16U-6): 그사이 지워졌을 수 있어 '남아 있으면'
      ' 이 날 예약 알림 2건은 그사이 바뀌어 취소하지 못했습니다(아직 갈 수 있음). 안내 보내기 탭의 예약 현황에서 남아 있으면 취소해 주세요.'
    );
    expect(offDayCancelNote({ removed: 0, sent: 1, kept: 0 })).toContain('이 날 예약 알림 1건은 그사이 자동 보내기가 보냈거나');
    expect(offDayCancelNote({ removed: 0, sent: 1, kept: 1 })).not.toContain('0건');
    expect(offDayCancelNote({ removed: 2, sent: 0, kept: 1 })).toContain(' 이 날 예약 알림 2건도 취소했습니다. 1건은 그사이');
  });
  it('팀 넣기 결과 줄: 마침표 뒤에 괄호만 따로 남지 않는다', () => {
    expect(resultLine({ ok: 0, already: 1, failed: [{ email: 'x', why: '권한 없음' }], stopped: true })).toBe(
      '넣지 못했어요(권한 없음). 이미 팀에 있던 학생 1명은 그대로예요.'
    );
    expect(resultLine({ ok: 0, already: 0, failed: [{ email: 'x', why: '권한 없음' }], stopped: true })).toBe('넣지 못했어요(권한 없음).');
  });
});

describe('R14U-3 수업 변경: 지우지 못한 옛 알림은 못 건 알림과 따로, 한 번만', () => {
  it('글', () => {
    // 15회차(R15U-4·5): 까닭을 붙이고, 예약된 당일 알림은 결과 막대보다 위
    const t = notRemovedText([{ who: '가나 12/16(수)', why: 'changed' }]);
    // 16회차(R16U-5): 날짜 괄호와 겹치지 않게 ' · 까닭'
    expect(t).toBe('이번 엑셀에서 빠졌지만 지우지 못한 알림 1건(아직 갈 수 있음): 가나 12/16(수) · 그사이 바뀜. 남아 있으면 위 ‘📬 예약된 당일 알림’에서 지워 주세요.');
    expect(t.split('지워 주세요').length).toBe(2);
    expect(REMOVE_KEPT_SHORT).toBe('그사이 바뀜');
  });
  it('ClassChangeView: 지우기 실패를 failed(못 건 알림)에 넣지 않고, 보기 링크를 늘 붙인다', () => {
    const src = readSrc('components/ClassChangeView.tsx');
    expect(src).toContain('else if (isKept(r)) notRemoved.push({ who, why: r });');
    expect(src).not.toContain("REMOVE_KEPT_MSG} — 아래 '예약된 당일 알림'에서 지워 주세요");
    expect(src).toContain('{notRemovedText(remindResult.notRemoved)}');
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

describe('화면', () => {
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

  it('R14U-3·R14C-2 예약된 당일 알림 지우기: 그사이 다른 화면이 새로 고친 알림은 지우지 않고, 같은 말을 두 번 하지 않는다', async () => {
    const s = useSp();
    const today = new Date();
    const d = `${today.getFullYear()}-${String(today.getMonth() + 1).padStart(2, '0')}-${String(today.getDate()).padStart(2, '0')}`;
    s.add('1', { Title: `가나 ${d}`, NotifyDate: d, ToEmail: 'a@x', Message: '<p>옛</p>' });
    let once = false;
    s.beforeWrite = (id) => {
      if (once || id !== '1') return;
      once = true;
      s.items['1'].fields.Message = '<p>새 엑셀</p>';
      s.items['1'].v++;
    };
    root = createRoot(host);
    await act(async () => {
      root!.render(<RemindQueueView graph={s.graph()} config={{ siteUrl: 'x' } as never} />);
    });
    await flush();
    await click(document.body.querySelector(`input[aria-label="가나 ${d}"]`) as HTMLInputElement);
    await click(button('고른 1건 지우기'));
    await click(buttons().filter((b) => (b.textContent || '').trim() === '지우기').pop()!);
    expect(s.items['1']).toBeDefined();
    // 16회차(R16U-5): 수를 적고 ' · 까닭'
    expect(text()).toContain('지우지 못한 알림 1건(아직 갈 수 있음): 가나 · 그사이 바뀜. 목록을 다시 읽었으니 남아 있으면 다시 골라 지워 주세요.');
    expect(text().split('지우지 못').length).toBe(2);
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
  const dutyList = (s: SpList): void => {
    s.add('1', { Title: remindTitle({ cc: false, kind: LUNCH.key, date: '2026-12-21', before: 1, rest: '지도 1' }), NotifyDate: '2026-12-18', ToEmail: 'a@x' });
    s.add('2', { Title: remindTitle({ cc: false, kind: LUNCH.key, date: '2026-12-22', before: 1, rest: '지도 1' }), NotifyDate: '2026-12-21', ToEmail: 'b@x' });
  };
  const mountNotice = async (s: SpList): Promise<void> => {
    const Notice = DutyViewParts.NoticeTab as unknown as React.FC<Record<string, unknown>>;
    root = createRoot(host);
    await act(async () => {
      root!.render(<Notice {...noticeCtx(new DutyReminders(s.graph(), { siteUrl: 'x' } as never))} />);
    });
    await flush();
  };
  const details = (): HTMLDetailsElement => document.body.querySelector('details:not([class])') as HTMLDetailsElement;

  it("R14U-9 한 번 실패한 뒤 보낸 줄('보냄')만 있으면 '날마다 받는 분 보기'를 펼치지 않는다", async () => {
    const s = useSp();
    dutyList(s);
    s.items['2'].fields = { ...s.items['2'].fields, Sent: true, SendError: '실패 07:30', Tries: 1, SentAt: '2026-12-14 07:40' };
    await mountNotice(s);
    expect(details().open).toBe(false);
  });
  it('R14U-9 판정은 요약 한 줄과 같다', () => {
    const base = { cc: false, kind: 'lunch', date: '2026-12-21', before: 1, rest: '지도 1', title: 't', to: 'a@x', id: '1' };
    const okAfterFail = { ...base, notifyDate: '2026-12-18', sent: true, failed: '실패 07:30', tries: 1 };
    expect(dutyNeedsLook([okAfterFail], '2026-12-14')).toBe(false);
    expect(dutyRemindSummary([okAfterFail], '2026-12-14')).not.toContain('⚠');
    for (const bad of [
      { ...base, notifyDate: '2026-12-18', sent: false, failed: '실패 07:30', tries: 1 },
      { ...base, notifyDate: '2026-12-18', sent: true, failed: '실패 07:50', tries: 3 },
      { ...base, notifyDate: '2026-12-18', sent: true, failed: CLAIM_MARK },
      { ...base, notifyDate: '2026-12-10', sent: false }
    ]) {
      expect(dutyNeedsLook([bad], '2026-12-14')).toBe(true);
      expect(dutyRemindSummary([bad], '2026-12-14')).toContain('⚠');
    }
  });
  it('R14C-10 처음에 저절로 펼친 것이 보내는 toggle은 기억하지 않아, 실패 줄이 없어지면 다시 접힌다', async () => {
    const s = useSp();
    dutyList(s);
    s.items['2'].fields = { ...s.items['2'].fields, SendError: '실패 07:30', Tries: 1 };
    s.items['2'].v++;
    await mountNotice(s);
    expect(details().open).toBe(true);
    // 브라우저는 open 속성으로 처음 펼칠 때도 toggle을 보낸다
    await act(async () => {
      details().dispatchEvent(new Event('toggle'));
    });
    await flush();
    const boxes = Array.prototype.slice.call(document.body.querySelectorAll('input[aria-label$="1일 전 고르기"]')) as HTMLInputElement[];
    // 실패한 줄(다라, 12/22 당번)만 골라 취소
    const box = boxes.filter((b) => (b.closest('tr') || b.parentElement!).textContent!.indexOf('다라') >= 0)[0] || boxes[boxes.length - 1];
    await click(box);
    await click(button('고른 1줄 취소'));
    await click(button('고른 알림 취소하기'));
    expect(s.items['2']).toBeUndefined();
    expect(details().open).toBe(false);
  });

  it('R14U-6 관리(bulk): 보낸 기록 모두 지우기는 정말 보낸 줄만 세고, 확인 필요 줄을 고르면 보낸 기록이라 하지 않는다', async () => {
    const mk = (id: string, f: Record<string, unknown>): IRemindLogRow =>
      toLogRow({ id, eTag: `"${id}"`, fields: { Title: `감독|2026-12-15|${id}@x`, NotifyDate: '2026-12-15', ToEmail: `${id}@x`, NotifyTime: '07:30', Message: '', ...f } as never });
    const rows = [
      mk('a', { Sent: true, SentAt: '2026-12-15 07:30' }),
      mk('b', { Sent: true, SendError: CLAIM_MARK }),
      mk('c', { Sent: true, SendError: '실패 07:50', Tries: 3 })
    ];
    // 16회차(R16C-5): 고친 때를 모르는 잡힌 줄은 '다른 화면이 바꾸는 중'(고를 수 없음)이라, 멈춘 줄은 15분 넘게 지난 고친 때를 준다
    rows[1].changedAt = new Date(2026, 11, 15, 13, 0).getTime();
    const store = { rowsOn: jest.fn(async () => rows), remove: jest.fn(async () => true), cancel: jest.fn(), resend: jest.fn() };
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
            { name: '다라', email: 'b@x' },
            { name: '마바', email: 'c@x' }
          ]}
          canEdit
          bulk
          store={store}
          now={() => new Date(2026, 11, 15, 14, 3)}
        />
      );
    });
    await flush();
    expect(button('보낸 기록 모두 지우기').textContent).toContain('보낸 기록 모두 지우기(1)');
    await click(document.body.querySelector('input[aria-label="다라 고르기"]') as HTMLInputElement);
    expect(text()).toContain('고른 기록 1건 지우기');
    expect(text()).not.toContain('고른 보낸 기록');
  });
  it('R14U-6 고를 수 없는 줄의 설명이 상태에 맞다', () => {
    const r = (f: Record<string, unknown>): IRemindLogRow =>
      toLogRow({ id: '1', fields: { Title: '감독|2026-12-15|a@x', NotifyDate: '2026-12-15', ToEmail: 'a@x', ...f } as never });
    expect(lockedTitle(r({ Sent: true, SendError: CLAIM_MARK }))).toContain('확인 필요');
    expect(lockedTitle(r({ Sent: true, SendError: '실패 07:50', Tries: 3 }))).toContain('다시 보내기');
    expect(lockedTitle(r({ Sent: true, SentAt: '2026-12-15 07:30' }))).toBe('보낸 기록이라 여기서 지우지 않습니다');
    expect(readSrc('components/RemindLog.tsx')).toContain('title={pickable(r) ? undefined : lockedTitle(r, at0, skew)}'); // 16회차(R16U-3): 시각을 PC 시계로
  });
});
