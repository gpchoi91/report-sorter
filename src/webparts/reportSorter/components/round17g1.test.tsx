/**
 * @jest-environment jsdom
 */
/**
 * 17회차 g1 시험(예약 알림을 잃거나 두 번 보내지 않게. 가짜 목록·가짜 fetch만 씀. 실제 학교 시스템에는 보내지 않는다. 이름·메일은 지어낸 값)
 *  R17C-1  같은 화면에서 '보냈는지 모름'·'보냈는데 기록 못 함' 뒤 다시 누르면 15분 동안 건너뜀(되돌리기만 실패한 줄은 그대로 보냄)
 *  R17C-2  이 화면이 남긴 잡힌 줄은 아래 기록에 '다른 화면이 바꾸는 중'이 아닌 '확인 필요'
 *  R17C-3  시험 감독 확인 뒤 일(services/examRun)을 두 화면·다시 누르기로 동작 시험(16회차 소스 글 시험을 바꿈)
 *  R17F-1  지금 보내기 + 지우고 새로 걸기에서 옛 예약 하나가 그사이 나가면 잡은 다른 옛 예약은 지움(지우고 새로 걸기를 고르지 않았으면 되돌림)
 *  R17F-2  '다른 화면이 바꾸는 중' 결과 글: '확인 필요'로 남아 있으면 받는 분께 먼저 확인
 *  R17U-1  못 건 알림 까닭: 앱이 쓴 한국어 안내는 그대로, 서버 원문만 있으면 '오류 n'
 *  R17U-4  못 보낸 분께 다시 보내기: 단추 수와 누른 뒤 계획이 같은 서버 시각, 그사이 없어지면 알림
 *  R17U-5  지금 보내기로 대신한 옛 예약('보냄')의 메시지 칸은 그때 간 새 안내
 */
import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { CLAIM_MARK } from '../services/dutyRemind';
import { ExamSender, IExamItem } from '../services/examSend';
import { ExamWhen, IExamChannelRun, IExamRunPerson, IExamRunResult, IExamRunSender, runExamSend } from '../services/examRun';
import { Graph, GraphError } from '../services/graph';
import { IRemindLogRow, logStatus, logTabOf } from '../services/remindLog';
import { UPDATE_CHANGED_MSG, UPDATE_SENT_MSG, shortCause } from '../services/remindQueue';
import { RemindLog } from './RemindLog';

const DAY = '2026-12-17';

// ---------------------------------------------------------------- 가짜 SharePoint 목록(진짜 Graph.call이 부르는 fetch, round16g1과 같은 틀)

type Fields = Record<string, unknown>;
interface IFault {
  when: 'before' | 'after';
  how: 502 | 504 | 'network';
  id?: string;
}

class FakeList {
  public items: { [id: string]: { v: number; at: number; fields: Fields } } = {};
  public requests: { m: string; id?: string }[] = [];
  private faults: IFault[] = [];
  /** 이 줄의 GET을 실패시킴(남은 횟수) */
  public failGet: { [id: string]: number } = {};
  /** 목록 읽기(이 날 줄) 실패 횟수 */
  public failList = 0;
  private seq = 300;

  public add(id: string, fields: Fields, at: number = Date.now()): void {
    this.items[id] = { v: 1, at, fields: { NotifyDate: DAY, ToEmail: 'a@x', Message: '<p>옛 안내</p>', Sent: false, ...fields } };
  }
  public etag(id: string): string {
    return `"{ab12cd34-0000-4000-8000-0000000000${id.padStart(2, '0').slice(-2)}},${this.items[id].v}"`;
  }
  public fault(...f: IFault[]): void {
    this.faults.push(...f);
  }
  /** 다른 곳(흐름·다른 화면)이 줄을 바꿈 */
  public touch(id: string, f: Fields): void {
    this.items[id].fields = { ...this.items[id].fields, ...f };
    this.items[id].v++;
    this.items[id].at = Date.now();
  }
  private raw(id: string): unknown {
    return { id, eTag: this.etag(id), lastModifiedDateTime: new Date(this.items[id].at).toISOString(), fields: { ...this.items[id].fields } };
  }
  private res(status: number, body?: unknown): Response {
    return {
      ok: status >= 200 && status < 300,
      status,
      statusText: '',
      headers: { get: (k: string) => (k === 'Content-Type' && body !== undefined ? 'application/json' : null) },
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
    this.requests.push({ m, id });
    if (!one) {
      if (m === 'POST') {
        const nid = String(++this.seq);
        this.add(nid, (JSON.parse(String(init.body)) as { fields: Fields }).fields);
        return this.res(201, { id: nid });
      }
      if (this.failList > 0) {
        this.failList--;
        throw new TypeError('Failed to fetch');
      }
      const day = /NotifyDate eq '([\d-]+)'/.exec(url);
      return this.res(200, { value: Object.keys(this.items).filter((k) => !day || this.items[k].fields.NotifyDate === day[1]).map((k) => this.raw(k)) });
    }
    if (m === 'GET') {
      if (this.failGet[id!] > 0) {
        this.failGet[id!]--;
        throw new TypeError('Failed to fetch');
      }
      return this.items[id!] ? this.res(200, this.raw(id!)) : this.res(404, { error: { code: 'itemNotFound', message: 'nf' } });
    }
    const i = this.faults.findIndex((f) => !f.id || f.id === id);
    const fault = i >= 0 ? this.faults.splice(i, 1)[0] : undefined;
    const failOut = (): Response => {
      if (fault!.how === 'network') throw new TypeError('Failed to fetch');
      return this.res(fault!.how as number, { error: { message: 'Bad Gateway' } });
    };
    if (fault && fault.when === 'before') return failOut();
    if (!this.items[id!]) return this.res(404, { error: { code: 'itemNotFound', message: 'nf' } });
    if (h['If-Match'] && h['If-Match'] !== this.etag(id!)) return this.res(412, { error: { message: 'Precondition Failed' } });
    if (m === 'DELETE') delete this.items[id!];
    else this.touch(id!, init.body ? (JSON.parse(String(init.body)) as Fields) : {});
    if (fault) return failOut();
    return this.res(m === 'DELETE' ? 204 : 200, m === 'DELETE' ? undefined : {});
  };
  public graph(): Graph {
    const g = new Graph({ getToken: async () => 't' }, { maxRetry: 0 } as never);
    (g as unknown as { getSiteId: () => Promise<string> }).getSiteId = async () => 's';
    (g as unknown as { getList: () => Promise<unknown> }).getList = async () => ({ id: 'l', webUrl: 'https://x/l' });
    return g;
  }
  public sender(): ExamSender {
    return new ExamSender(this.graph(), { siteUrl: 'x' } as never);
  }
}

const realFetch = global.fetch;
const useList = (): FakeList => {
  const s = new FakeList();
  global.fetch = s.fetch as unknown as typeof fetch;
  return s;
};
afterAll(() => {
  global.fetch = realFetch;
});

const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;
const EXAM = `감독|${DAY}|a@x`;
const CH = `감독채널|${DAY}`;
const CH_TO = 'channel|team|chan';
const GANA: IExamRunPerson = { name: '가나', id: 'id-a', email: 'a@x', html: '<p>가나 선생님 새 안내</p>' };
const unsentTo = (s: FakeList, to: string): Fields[] =>
  Object.keys(s.items)
    .map((k) => s.items[k].fields)
    .filter((f) => f.ToEmail === to && !f.Sent);

interface IRunOpt {
  personal?: ExamWhen;
  chWhen?: ExamWhen;
  replaceOld?: boolean;
  people?: IExamRunPerson[];
  /** 확인 창 전에 읽은 줄(두 화면: 먼저 읽어 둔 것). 없으면 지금 읽음 */
  first?: IExamItem[];
  channel?: IExamChannelRun;
  now?: () => Date;
  send?: (id: string, html: string) => Promise<void>;
}

/** 시험 감독 화면에서 확인 창의 '보내기'를 누른 뒤(ExamView가 부르는 그대로) */
const press = async (sender: IExamRunSender, chats: string[], o: IRunOpt = {}): Promise<IExamRunResult> => {
  const first = o.first || (await sender.itemsOn(DAY));
  return runExamSend(
    {
      sender,
      sendChat:
        o.send ||
        (async (id: string) => {
          chats.push(id);
        }),
      serverNow: o.now || (() => new Date()),
      skew: () => undefined,
      whoOf: (x) => (x.channel ? '채널 게시' : x.to)
    },
    {
      date: DAY,
      personal: o.personal || 'now',
      chWhen: o.chWhen || 'none',
      replaceOld: o.replaceOld !== false,
      personalTime: '08:00',
      senderName: '담당',
      meId: 'me',
      people: o.people || [GANA],
      first,
      firstOld: first.filter((x) => !x.sent),
      channel: o.channel,
      uploaded: !!o.channel,
      warn: [],
      noAccount: [],
      twins: []
    }
  );
};

/** 채널 게시: 지금 올리기는 posts에 하나, 아침 예약은 목록에 새 줄 */
const channelRun = (sender: ExamSender, posts: string[], when: ExamWhen, fail?: () => never): IExamChannelRun => ({
  title: CH,
  to: CH_TO,
  make: async () => ({
    html: '<p>채널 새 글</p>',
    act:
      when === 'now'
        ? async () => {
            if (fail) fail();
            posts.push('post');
          }
        : () => sender.add({ Title: CH, NotifyDate: DAY, ToEmail: CH_TO, Message: '<p>채널 새 예약</p>', Sent: false, Sender: '담당' } as never, '08:00')
  })
});

// ---------------------------------------------------------------- R17C-3 (R16C-1·R16F-1을 화면 일 그대로)

describe('R17C-3 시험 감독 확인 뒤 일: 두 화면이 확인 창을 함께 띄운 뒤 A가 먼저 끝내면 B는 같은 분·채널에 또 보내거나 걸지 않는다', () => {
  it('아침 예약 바꿔 걸기: 새 예약은 한 벌(B 것이 A 것을 바꿈)', async () => {
    const s = useList();
    s.add('1', { Title: EXAM });
    const A = s.sender();
    const B = s.sender();
    const firstB = await B.itemsOn(DAY);
    const ra = await press(A, [], { personal: 'morning' });
    expect(ra.ok).toBe(true);
    const rb = await press(B, [], { personal: 'morning', first: firstB });
    expect(rb.ok).toBe(true);
    expect(rb.n).toBe(1);
    expect(unsentTo(s, 'a@x')).toHaveLength(1);
  });

  it("지금 보내기 + 바꿔 걸기: A가 대신한 옛 예약은 '보냄'(메시지 칸은 A가 보낸 새 안내), B는 보내지 않음(채팅 한 번)", async () => {
    const s = useList();
    s.add('1', { Title: EXAM });
    const A = s.sender();
    const B = s.sender();
    const firstB = await B.itemsOn(DAY);
    const chats: string[] = [];
    await press(A, chats);
    const rb = await press(B, chats, { first: firstB });
    expect(chats).toEqual(['id-a']);
    expect(rb.text).toContain('먼저 보낸 분(가나)');
    // R17U-5: 기록의 '메시지 보기'가 가지 않은 옛 내용이 아니라 그때 간 새 안내
    expect(s.items['1'].fields).toMatchObject({ Sent: true, SendError: '', Message: GANA.html });
  });

  it('채널 지금 게시 + 바꿔 걸기도 같은 틀(게시 한 번)', async () => {
    const s = useList();
    s.add('1', { Title: CH, ToEmail: CH_TO });
    const A = s.sender();
    const B = s.sender();
    const firstB = await B.itemsOn(DAY);
    const posts: string[] = [];
    await press(A, [], { personal: 'none', chWhen: 'now', channel: channelRun(A, posts, 'now') });
    const rb = await press(B, [], { personal: 'none', chWhen: 'now', channel: channelRun(B, posts, 'now'), first: firstB });
    expect(posts).toHaveLength(1);
    expect(rb.text).toContain('채널 옛 예약을 먼저 올려');
    expect(s.items['1'].fields.Message).toBe('<p>채널 새 글</p>');
  });

  it('채널 아침 예약 바꿔 걸기: A가 끝낸 뒤 B → 채널 예약 한 벌', async () => {
    const s = useList();
    s.add('1', { Title: CH, ToEmail: CH_TO });
    const A = s.sender();
    const B = s.sender();
    const firstB = await B.itemsOn(DAY);
    await press(A, [], { personal: 'none', chWhen: 'morning', channel: channelRun(A, [], 'morning') });
    await press(B, [], { personal: 'none', chWhen: 'morning', channel: channelRun(B, [], 'morning'), first: firstB });
    expect(unsentTo(s, CH_TO)).toHaveLength(1);
  });

  it('B가 다시 읽은 뒤 잡기 전에 A가 끝내도: 그사이 생긴 새 줄을 보고 하지 않음(새 안내를 건 곳으로 알림)', async () => {
    const s = useList();
    s.add('1', { Title: EXAM });
    const A = s.sender();
    const B = s.sender();
    const firstB = await B.itemsOn(DAY);
    let aDone = false;
    // B의 잡기 바로 전에 A가 끝냄(B는 이미 다시 읽음)
    const bSender: IExamRunSender = {
      itemsOn: (d) => B.itemsOn(d),
      ownClaims: () => B.ownClaims(),
      actedClaims: () => B.actedClaims(),
      claim: async (x) => {
        if (!aDone) {
          aDone = true;
          await press(A, [], { personal: 'morning' });
        }
        return B.claim(x);
      },
      release: (x) => B.release(x),
      remove: (id, e) => B.remove(id, e),
      markSentNow: (id, n, e, m) => B.markSentNow(id, n, e, m),
      markActed: (id) => B.markActed(id),
      add: (f, t, b) => B.add(f, t, b),
      cancel: (id, e, x) => B.cancel(id, e, x),
      // 18회차(R18C-1): 결과를 모르게 끝난 받는 곳 기억
      markUnsure: (dt, to, at, how) => B.markUnsure(dt, to, at, how),
      unsureOn: (dt, at) => B.unsureOn(dt, at),
      // 합치기: 이미 지금 보냈고 옛 예약 정리만 못 한 받는 곳 기억
      markSentUntidy: (dt, to, at) => B.markSentUntidy(dt, to, at),
      sentUntidyOn: (dt) => B.sentUntidyOn(dt)
    };
    const rb = await press(bSender, [], { personal: 'morning', first: firstB });
    expect(rb.text).toContain('확인 창을 보는 사이 다른 화면이 새 안내를 건 곳(가나)');
    expect(rb.text).toContain('‘🔄 새로 고침’을 눌러 그 안내를 확인하고');
    expect(unsentTo(s, 'a@x')).toHaveLength(1);
  });

  it('누른 뒤 이 날 줄을 다시 읽지 못하면 아무것도 보내거나 걸지 않고 멈춤', async () => {
    const s = useList();
    s.add('1', { Title: EXAM });
    const B = s.sender();
    const firstB = await B.itemsOn(DAY);
    const before = s.requests.length;
    s.failList = 1;
    const chats: string[] = [];
    const rb = await press(B, chats, { first: firstB });
    expect(rb).toMatchObject({ ok: false, stopped: true, n: 0 });
    expect(rb.text).toContain('다시 읽지 못해 멈췄습니다');
    expect(chats).toHaveLength(0);
    expect(s.requests.slice(before).filter((r) => r.m !== 'GET')).toHaveLength(0);
  });

  it('채널 지금 게시가 실패하고 잡은 옛 예약을 되돌리지도 못하면 "그대로 두었습니다"라고 하지 않는다', async () => {
    const s = useList();
    s.add('1', { Title: CH, ToEmail: CH_TO });
    const B = s.sender();
    const rb = await press(B, [], {
      personal: 'none',
      chWhen: 'now',
      channel: channelRun(B, [], 'now', () => {
        // 게시는 실패(400, 결과가 분명함). 그 뒤 옛 예약을 다시 읽지 못해 되돌리지 못함
        s.failGet['1'] = 10;
        throw new GraphError(400, 'Bad Request');
      })
    });
    expect(rb.text).toContain("채널의 이전 예약은 되돌렸는지 확인하지 못했습니다(아래 '확인 필요' 안내).");
    expect(rb.text).not.toContain('채널의 이전 예약은 그대로 두었습니다');
    expect(rb.text).toContain("옛 예약 1건은 바꾸다 멈춰");
  });

  it('바꾸는 중 판정은 넘겨 준 서버 시각으로(PC 시계가 아님)', async () => {
    const s = useList();
    s.add('1', { Title: EXAM });
    const A = s.sender();
    await A.claim((await A.itemsOn(DAY))[0]);
    // 서버 시각이 20분 뒤면 그 잡힘은 오래된 것(멈춘 화면): 막지 않음
    const chats: string[] = [];
    await press(s.sender(), chats, { now: () => new Date(Date.now() + 20 * 60000) });
    expect(chats).toEqual(['id-a']);
    // 서버 시각이 지금이면 바꾸는 중: 건너뜀
    const chats2: string[] = [];
    const r = await press(s.sender(), chats2);
    expect(chats2).toHaveLength(0);
    expect(r.text).toContain('다른 화면이 같은 옛 예약을 바꾸는 중이라 이번에 보내거나 걸지 않은 곳(가나)');
  });
});

// ---------------------------------------------------------------- R17C-1

describe("R17C-1 같은 화면에서 다시 눌러도 '보냈는지 모름'이었던 분께 또 보내지 않는다", () => {
  it('지금 보내기가 들어간 뒤 504(보냈는지 모름) → 같은 화면에서 다시 보내기: 채팅 한 번, 따로 알림', async () => {
    const s = useList();
    s.add('1', { Title: EXAM });
    const A = s.sender();
    const chats: string[] = [];
    const r1 = await press(A, chats, {
      send: async (id) => {
        chats.push(id);
        throw new GraphError(504, 'Gateway Timeout');
      }
    });
    expect(r1.text).toContain('보냈는지 알 수 없는 분(가나)');
    expect(A.ownClaims()).toEqual([]);
    expect(A.actedClaims()).toEqual(['1']);
    const r2 = await press(A, chats);
    expect(chats).toEqual(['id-a']);
    // 18회차(R18U-3): 한 일마다 안내를 나눔(개인 지금 보내기는 받는 분께 확인)
    expect(r2.text).toContain('앞서 이 화면에서 보냈는지 확인하지 못한 분(가나)께는 두 번 가지 않게 이번에 보내거나 걸지 않았습니다');
    expect(r2.text).toContain('받는 분께 받았는지 먼저 확인하고');
    expect(r2.text).not.toContain('다른 화면이 같은 옛 예약을 바꾸는 중');
  });

  // 18회차(R18C-3)·합치기: 보낸 것은 확실하고 옛 예약 정리만 못 한 경우는 '보냈는지 모름'이 아니다(글을 따로). 다만 이미 보냈고
  // 남은 옛 예약은 잡힌 채라 막을 줄이 없으니, 같은 화면에서 다시 눌러도 그날은 다시 보내지 않는다(두 번 가지 않게)
  it("보냈는데 옛 예약을 '보냄'으로 못 적음 → '옛 예약 정리만 못 한 곳'으로 알리고, 같은 화면에서 다시 보내기: 채팅 한 번", async () => {
    const s = useList();
    s.add('1', { Title: EXAM });
    const A = s.sender();
    const chats: string[] = [];
    await press(A, chats, {
      send: async (id) => {
        chats.push(id);
        // 보낸 뒤 '보냄' 적기가 끊김
        s.fault({ when: 'before', how: 'network', id: '1' });
      }
    });
    expect(s.items['1'].fields.SendError).toBe(CLAIM_MARK);
    expect(A.actedClaims()).toEqual([]);
    const r2 = await press(A, chats);
    expect(chats).toEqual(['id-a']);
    expect(r2.text).not.toContain('확인하지 못한');
    expect(r2.text).toContain('앞서 이 화면에서 이미 보낸 분(가나)께는 두 번 가지 않게');
    // 남은 잡힌 줄은 그대로 '확인 필요'(자동으로 가지 않음)
    expect(s.items['1'].fields.SendError).toBe(CLAIM_MARK);
  });

  it('채널 지금 게시가 들어간 뒤 504 → 같은 화면에서 다시: 게시 한 번', async () => {
    const s = useList();
    s.add('1', { Title: CH, ToEmail: CH_TO });
    const A = s.sender();
    const posts: string[] = [];
    const ch = (): IExamChannelRun => ({
      title: CH,
      to: CH_TO,
      make: async () => ({
        html: '<p>채널 새 글</p>',
        act: async () => {
          posts.push('post');
          if (posts.length === 1) throw new GraphError(504, 'Gateway Timeout');
        }
      })
    });
    await press(A, [], { personal: 'none', chWhen: 'now', channel: ch() });
    const r2 = await press(A, [], { personal: 'none', chWhen: 'now', channel: ch() });
    expect(posts).toHaveLength(1);
    // 18회차(R18U-3): 채널은 채널과 기록을 확인
    expect(r2.text).toContain('앞서 이 화면에서 채널 게시가 올라갔는지 확인하지 못해 두 번 올라가지 않게 이번 채널 게시는 하지 않았습니다. 채널과 아래');
  });

  it('잡기 결과 모름 뒤 되돌리지 못했고 새 일은 하지 않음 → 같은 화면에서 다시 누르면 한 번 감(예전처럼 막지 않음)', async () => {
    const s = useList();
    s.add('1', { Title: EXAM });
    // 잡기는 들어간 뒤 504, 그 뒤 그 줄 다시 읽기가 계속 실패(되돌리기도 못 함)
    s.fault({ when: 'after', how: 504, id: '1' });
    const A = s.sender();
    const first = await A.itemsOn(DAY);
    const orig = s.fetch;
    let patched = false;
    global.fetch = (async (u: unknown, init: RequestInit) => {
      if ((init.method || 'GET').toUpperCase() === 'PATCH') patched = true;
      if (patched && (init.method || 'GET').toUpperCase() === 'GET' && /items\/1\?/.test(String(u))) throw new TypeError('Failed to fetch');
      return orig(u, init);
    }) as unknown as typeof fetch;
    const chats: string[] = [];
    const r1 = await press(A, chats, { first });
    expect(chats).toHaveLength(0);
    expect(r1.text).toContain("옛 예약 1건은 바꾸다 멈춰");
    expect(A.ownClaims()).toEqual(['1']);
    global.fetch = s.fetch as unknown as typeof fetch;
    await press(A, chats);
    expect(chats).toEqual(['id-a']);
  });
});

// ---------------------------------------------------------------- R17F-1

describe('R17F-1 지금 보내기 + 지우고 새로 걸기: 옛 예약 하나가 그사이 나가면 잡은 다른 옛 예약은 지운다', () => {
  const twoOld = (s: FakeList, title: string, to: string): void => {
    s.add('1', { Title: title, ToEmail: to });
    s.add('2', { Title: title, ToEmail: to, NotifyTime: '12:00' });
  };

  it('개인: 07:30 옛 예약이 막 나감 → 새 안내는 보내지 않고 12:00 옛 예약은 지움', async () => {
    const s = useList();
    twoOld(s, EXAM, 'a@x');
    const A = s.sender();
    const first = await A.itemsOn(DAY);
    s.touch('1', { Sent: true, SentAt: `${DAY} 07:30` });
    const chats: string[] = [];
    const r = await press(A, chats, { first });
    expect(chats).toHaveLength(0);
    expect(r.text).toContain('먼저 보낸 분(가나)');
    expect(s.items['2']).toBeUndefined();
    expect(unsentTo(s, 'a@x')).toHaveLength(0);
  });

  it('채널도 같음', async () => {
    const s = useList();
    twoOld(s, CH, CH_TO);
    const A = s.sender();
    const first = await A.itemsOn(DAY);
    s.touch('1', { Sent: true, SentAt: `${DAY} 07:30` });
    const posts: string[] = [];
    await press(A, [], { personal: 'none', chWhen: 'now', channel: channelRun(A, posts, 'now'), first });
    expect(posts).toHaveLength(0);
    expect(s.items['2']).toBeUndefined();
  });

  it('지우고 새로 걸기를 고르지 않았으면(곧 갈 옛 예약만 잡음) 남은 옛 예약은 원래대로', async () => {
    const s = useList();
    twoOld(s, EXAM, 'a@x');
    const A = s.sender();
    const first = await A.itemsOn(DAY);
    s.touch('1', { Sent: true, SentAt: `${DAY} 07:30` });
    const chats: string[] = [];
    await press(A, chats, { first, replaceOld: false, now: () => new Date(2026, 11, 17, 13, 0) });
    expect(chats).toHaveLength(0);
    expect(s.items['2'].fields).toMatchObject({ Sent: false, SendError: '' });
  });
});

// ---------------------------------------------------------------- R17F-2

describe("R17F-2 '다른 화면이 바꾸는 중' 결과 글", () => {
  it("다시 해도 되는 시각과 함께, '확인 필요'로 남아 있으면 받는 분께 먼저 확인하라고 알림", async () => {
    const s = useList();
    s.add('1', { Title: EXAM });
    const A = s.sender();
    await A.claim((await A.itemsOn(DAY))[0]);
    const chats: string[] = [];
    const r = await press(s.sender(), chats);
    expect(chats).toHaveLength(0);
    expect(r.text).toMatch(/그분·채널의 새 안내\(예약 중·보냄\)가 보입니다\. \d\d:\d\d이 지나도 새 안내가 없으면 다시 보내 주세요\(그때부터는 건너뛰지 않습니다\)\./);
    expect(r.text).toContain("다만 그분·채널의 옛 예약이 '확인 필요'로 남아 있으면 다른 화면의 안내가 갔을 수 있으니 받는 분께 먼저 확인해 주세요.");
  });
});

// ---------------------------------------------------------------- R17U-5

describe("R17U-5 지금 보내기가 대신한 옛 예약의 메시지 칸", () => {
  it("자동 보내기가 3번 실패해 멈춘 옛 예약도 '보냄'으로 바꿀 때 메시지 칸을 그때 간 새 안내로", async () => {
    const s = useList();
    s.add('3', { Title: EXAM, Sent: true, SendError: '실패 07:50', Tries: 3 });
    const chats: string[] = [];
    const r = await press(s.sender(), chats);
    expect(chats).toEqual(['id-a']);
    expect(r.text).toContain("옛 예약 1건은 '보냄'으로 바꿨습니다");
    expect(s.items['3'].fields).toMatchObject({ Sent: true, SendError: '', Message: GANA.html });
  });
});

// ---------------------------------------------------------------- R17U-1

describe('R17U-1 못 건 알림 까닭(shortCause)', () => {
  it("앱이 쓴 한국어 안내는 그대로(끝 마침표만 뗌): 앞 알림이 갔는지·안 갔는지 알 수 있게", () => {
    expect(shortCause(new GraphError(412, UPDATE_SENT_MSG))).toBe(UPDATE_SENT_MSG.replace(/\.$/, ''));
    expect(shortCause(new GraphError(412, UPDATE_CHANGED_MSG))).toBe(UPDATE_CHANGED_MSG.replace(/\.$/, ''));
    expect(shortCause(new GraphError(412, UPDATE_SENT_MSG))).toContain('앞 알림을 보내 고치지 않았습니다');
  });
  it("서버가 돌려준 원문만 있으면(한국어여도) '오류 n', 권한·요청 과다는 뜻을 붙임", async () => {
    const res = (status: number, message: string): Response =>
      ({
        ok: false,
        status,
        statusText: '',
        headers: { get: (k: string) => (k === 'Content-Type' ? 'application/json' : null) },
        json: async () => ({ error: { message } }),
        arrayBuffer: async () => new ArrayBuffer(0)
      } as unknown as Response);
    const g = new Graph({ getToken: async () => 't' }, { maxRetry: 0 } as never);
    global.fetch = (async () => res(412, '항목이 변경되었습니다.')) as unknown as typeof fetch;
    const e412 = await g.call('PATCH', '/sites/s/lists/l/items/1/fields', {}).catch((e) => e);
    expect(shortCause(e412)).toBe('오류 412');
    global.fetch = (async () => res(403, 'Access denied')) as unknown as typeof fetch;
    expect(shortCause(await g.call('GET', '/me').catch((e) => e))).toBe('권한 없음(오류 403)');
    expect(shortCause(new GraphError(504, 'x'))).toBe('오류 504');
    expect(shortCause(new GraphError(0, 'x', 'timeout'))).toBe('연결이 끊겼거나 응답이 늦음');
  });
});

// ---------------------------------------------------------------- R17C-2·R17U-4 (기록 화면)

describe('기록 화면(시험 감독, bulk)', () => {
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
  const flush = async (): Promise<void> => {
    for (let i = 0; i < 10; i++)
      await act(async () => {
        await new Promise((resolve) => setTimeout(resolve, 0));
      });
  };
  const show = async (graph: unknown, store: unknown, own?: string[]): Promise<void> => {
    root = createRoot(host);
    await act(async () => {
      root!.render(
        <RemindLog
          graph={graph as never}
          config={{} as never}
          what="감독 예약"
          feature="exam"
          match={() => true}
          date={DAY}
          setDate={() => undefined}
          teachers={[{ name: '가나', email: 'a@x' }]}
          canEdit
          bulk
          store={store as never}
          ownClaims={own}
        />
      );
    });
    await flush();
  };
  const button = (t: string): HTMLButtonElement =>
    Array.prototype.slice.call(document.body.querySelectorAll('button')).find((b: HTMLButtonElement) => (b.textContent || '').indexOf(t) === 0) as HTMLButtonElement;

  /** 서버 시각 08:30에 1분 전 잡힌 줄(PC 시계로는 오래된 잡힘) */
  const srv = new Date(2026, 11, 17, 8, 30);
  const claimed: IRemindLogRow = {
    id: '1',
    title: EXAM,
    kind: 'exam',
    notifyDate: DAY,
    time: '07:30',
    to: 'a@x',
    channel: false,
    sent: true,
    failed: CLAIM_MARK,
    tries: 0,
    message: '',
    etag: '"1"',
    changedAt: srv.getTime() - 60000
  };

  it("R17C-2 이 화면이 남긴 잡힌 줄은 15분 안이라도 '확인 필요'(결과 글과 같게), 남의 것은 '다른 화면이 바꾸는 중'", async () => {
    expect(logStatus(claimed, srv).busy).toBe(true);
    expect(logStatus({ ...claimed, mine: true }, srv).busy).toBeUndefined();
    expect(logTabOf({ ...claimed, mine: true }, srv)).toBe('unsure');
    const store = { rowsOn: jest.fn(async () => [claimed]), remove: jest.fn(), cancel: jest.fn(), resend: jest.fn() };
    // graph의 서버 시각으로 판정(p.now 없음)
    await show({ serverNow: () => srv }, store);
    expect(document.body.textContent).toContain('⏳ 다른 화면이 바꾸는 중');
    act(() => root!.unmount());
    root = undefined;
    await show({ serverNow: () => srv }, store, ['1']);
    const body = document.body.textContent || '';
    expect(body).not.toContain('다른 화면이 바꾸는 중');
    expect(body).toContain('⚠ 확인 필요(바꾸다 멈춤)');
    expect(body).toContain('받는 분께 확인해 주세요');
    expect((document.body.querySelector('input[aria-label="가나 고르기"]') as HTMLInputElement).disabled).toBe(false);
  });

  /** 3번 실패해 멈춘 07:30 줄 */
  const gaveUp: IRemindLogRow = { ...claimed, failed: '실패 07:50', tries: 3, changedAt: undefined };

  it('R17U-4 다시 보내기: 단추 수와 누른 뒤 계획이 같은 서버 시각(다시 예약 시각도 서버 시각으로)', async () => {
    const at = new Date(2026, 11, 17, 13, 0);
    const store = { rowsOn: jest.fn(async () => [gaveUp]), remove: jest.fn(), cancel: jest.fn(), resend: jest.fn(async () => ({})) };
    await show({ serverNow: () => at }, store);
    await act(async () => {
      button('못 보낸 분께 다시 보내기(1)').click();
    });
    await flush();
    await act(async () => {
      button('다시 보내기').click();
    });
    await flush();
    expect(store.resend).toHaveBeenCalledTimes(1);
    expect((store.resend.mock.calls[0] as unknown[])[1]).toEqual(at);
  });

  it('R17U-4 단추를 그린 뒤 서버 시각으로 밤 11시 50분이 지나 다시 보낼 줄이 없어지면 조용히 끝내지 않고 알림', async () => {
    let at = new Date(2026, 11, 17, 13, 0);
    const store = { rowsOn: jest.fn(async () => [gaveUp]), remove: jest.fn(), cancel: jest.fn(), resend: jest.fn(async () => ({})) };
    await show({ serverNow: () => at }, store);
    at = new Date(2026, 11, 17, 23, 55);
    await act(async () => {
      button('못 보낸 분께 다시 보내기(1)').click();
    });
    await flush();
    expect(store.resend).not.toHaveBeenCalled();
    expect(document.body.textContent).toContain('그사이 시각이 지나 다시 보낼 줄이 없어졌습니다');
  });
});
