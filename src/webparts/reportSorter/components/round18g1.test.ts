/**
 * 18회차 g1 시험(예약 알림을 잃거나 두 번 보내지 않게. 가짜 목록·가짜 fetch만 씀. 실제 학교 시스템에는 보내지 않는다. 이름·메일은 지어낸 값)
 *  R18C-1  결과를 모르는 받는 곳은 잡은 옛 예약이 없어도(그 날 처음 지금 보내기, 그대로 두고 새로 더 걸기, 채널 옛 예약 없음, 아침 예약)
 *          같은 화면에서 다시 누르면 15분 동안 건너뜀(서버 시각)
 *  R18C-2  확인 창을 보는 사이 옛 예약이 3번 실패로 멈추면 '먼저 보냄'으로 세지 않고 이번에 보냄(남은 옛 예약은 고른 대로)
 *  R18C-3  보낸 것은 확실하고 옛 예약 정리만 못 한 곳은 '보냈는지 모름'으로 막지 않고 따로 알림
 *  R18U-3  '앞서 이 화면에서 확인하지 못한 곳' 안내를 지금 보내기·아침 예약·채널로 나눔
 *  R18U-1  수업 변경 못 건 알림: 실제 단추 이름, 까닭별로 한 번만
 */
import * as fs from 'fs';
import * as path from 'path';
import { CLAIM_MARK } from '../services/dutyRemind';
import { EXAM_CHANNEL_KEY, ExamSender, IExamItem } from '../services/examSend';
import { ExamWhen, IExamChannelRun, IExamRunPerson, IExamRunResult, IExamRunSender, runExamSend, selfSkipText, sentSkipText } from '../services/examRun';
import { Graph, GraphError } from '../services/graph';
import { UPDATE_CHANGED_MSG, UPDATE_SENT_MSG, failedGroupText, shortCause } from '../services/remindQueue';

const DAY = '2026-12-17';

// ---------------------------------------------------------------- 가짜 SharePoint 목록(진짜 Graph.call이 부르는 fetch, round17g1과 같은 틀)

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
  /** 새 줄(POST)은 들어간 뒤 끊김(결과 모름) */
  public postLost = 0;
  /** 지우기(DELETE)를 실패시킴(남은 횟수, 닿지 않음) */
  public failDelete = 0;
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
        if (this.postLost > 0) {
          this.postLost--;
          // 새 줄은 들어갔는데 응답이 끊김, 그 뒤 다시 읽기(verify)도 실패
          this.failList = 1;
          throw new TypeError('Failed to fetch');
        }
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
    if (m === 'DELETE' && this.failDelete > 0) {
      this.failDelete--;
      return this.res(400, { error: { message: 'Bad Request' } });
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

/** 지금 보내기가 들어간 뒤 504(보냈는지 모름) */
const lostSend = (chats: string[]): ((id: string) => Promise<void>) => async (id: string): Promise<void> => {
  chats.push(id);
  throw new GraphError(504, 'Gateway Timeout');
};

/** 채널 지금 게시: 첫 게시는 들어간 뒤 504 */
const lostChannel = (posts: string[]): IExamChannelRun => ({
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

// ---------------------------------------------------------------- R18C-1

describe('R18C-1 결과를 모르는 받는 곳은 잡은 옛 예약이 없어도 같은 화면에서 15분 동안 건너뜀', () => {
  it('그 날 처음(옛 예약 없음) 지금 보내기 504 → 같은 화면에서 다시: 채팅 한 번, 결과에 따로 알림', async () => {
    const s = useList();
    const A = s.sender();
    const chats: string[] = [];
    const r1 = await press(A, chats, { send: lostSend(chats) });
    expect(r1.text).toContain('보냈는지 알 수 없는 분(가나)');
    expect(r1.text).toMatch(/같은 화면에서 다시 눌러도 \d\d:\d\d까지는 이분께 보내지 않습니다\./);
    expect(A.unsureOn(DAY, Date.now()).map((u) => u.to)).toEqual(['a@x']);
    const r2 = await press(A, chats);
    expect(chats).toEqual(['id-a']);
    expect(r2.ok).toBe(false);
    expect(r2.n).toBe(0);
    expect(r2.text).toContain('앞서 이 화면에서 보냈는지 확인하지 못한 분(가나)께는 두 번 가지 않게 이번에 보내거나 걸지 않았습니다');
    expect(r2.text).toMatch(/받지 못했으면 \d\d:\d\d이 지난 뒤 다시 보내 주세요\./);
  });

  it("'그대로 두고 새로 더 걸기' + 지금 보내기(옛 예약이 곧 갈 줄이 아님) 504 → 다시: 채팅 한 번, 옛 예약은 그대로", async () => {
    const s = useList();
    s.add('1', { Title: EXAM, NotifyTime: '23:59' });
    const A = s.sender();
    const chats: string[] = [];
    const now = (): Date => new Date(2026, 11, 17, 8, 0);
    await press(A, chats, { replaceOld: false, now, send: lostSend(chats) });
    await press(A, chats, { replaceOld: false, now });
    expect(chats).toEqual(['id-a']);
    expect(s.items['1'].fields).toMatchObject({ Sent: false });
  });

  it('채널 지금 게시(채널 옛 예약 없음) 504 → 다시: 게시 한 번, 채널 할 일 안내', async () => {
    const s = useList();
    const A = s.sender();
    const posts: string[] = [];
    const r1 = await press(A, [], { personal: 'none', chWhen: 'now', channel: lostChannel(posts) });
    expect(r1.text).toMatch(/같은 화면에서 다시 눌러도 \d\d:\d\d까지는 채널에 올리지 않습니다\./);
    const r2 = await press(A, [], { personal: 'none', chWhen: 'now', channel: lostChannel(posts) });
    expect(posts).toHaveLength(1);
    expect(r2.text).toContain('앞서 이 화면에서 채널 게시가 올라갔는지 확인하지 못해 두 번 올라가지 않게 이번 채널 게시는 하지 않았습니다. 채널과 아래');
    expect(r2.text).not.toContain('채널 게시(파일은');
  });

  it("아침 예약(옛 예약 없음): 새 줄 걸기와 다시 읽기가 함께 실패 → '그대로 두고 새로 더 걸기'로 다시 눌러도 새 예약은 한 벌, 예약 할 일 안내", async () => {
    const s = useList();
    const A = s.sender();
    s.postLost = 1;
    const r1 = await press(A, [], { personal: 'morning' });
    expect(r1.text).toContain('예약됐는지 알 수 없는 분(가나)');
    // 19회차: 볼 곳은 그분 '예약 중' 줄 가운데 이번 내용인 줄
    expect(r1.text).toContain('그분 ‘예약 중’ 줄 가운데 ‘메시지 보기’가 이번 내용인 줄이 있는지 확인해 주세요');
    expect(r1.text).not.toContain('받는 분께');
    expect(unsentTo(s, 'a@x')).toHaveLength(1);
    const r2 = await press(A, [], { personal: 'morning', replaceOld: false });
    expect(unsentTo(s, 'a@x')).toHaveLength(1);
    expect(r2.text).toContain('앞서 이 화면에서 시험 날 아침 예약이 걸렸는지 확인하지 못한 곳(가나)은 두 번 걸리지 않게 이번에 보내거나 걸지 않았습니다');
    expect(r2.text).toContain('‘메시지 보기’가 이번 내용인 줄이 있으면 다시 걸지 않아도 됩니다');
    expect(r2.text).toMatch(/\d\d:\d\d이 지난 뒤 ‘지우고 새로 걸기’로 다시 걸어 주세요/);
    expect(r2.text).not.toContain('받는 분께 받았는지');
  });

  it('15분(서버 시각)이 지나면 건너뛰지 않음', async () => {
    const s = useList();
    const A = s.sender();
    const chats: string[] = [];
    await press(A, chats, { send: lostSend(chats) });
    await press(A, chats, { now: () => new Date(Date.now() + 14 * 60000) });
    expect(chats).toHaveLength(1);
    await press(A, chats, { now: () => new Date(Date.now() + 16 * 60000) });
    expect(chats).toEqual(['id-a', 'id-a']);
  });

  it('다른 분·다른 날은 막지 않음(결과를 모른 분만)', async () => {
    const s = useList();
    const A = s.sender();
    const chats: string[] = [];
    const DANA: IExamRunPerson = { name: '다라', id: 'id-b', email: 'B@x', html: '<p>다라 새 안내</p>' };
    await press(A, chats, { people: [GANA], send: lostSend(chats) });
    const r = await press(A, chats, { people: [GANA, DANA] });
    expect(chats).toEqual(['id-a', 'id-b']);
    expect(r.n).toBe(1);
    expect(A.unsureOn('2026-12-18', Date.now())).toEqual([]);
  });

  it('결과를 모른 분은 옛 예약도 그대로 둠(나머지 지우기에서 빼고, 잡지 않음)', async () => {
    const s = useList();
    const A = s.sender();
    const chats: string[] = [];
    await press(A, chats, { send: lostSend(chats) });
    // 그 뒤 다른 곳에서 이 분 옛 예약이 걸림(예: 다른 화면의 아침 예약)
    s.add('5', { Title: EXAM, NotifyTime: '23:59' });
    await press(A, chats);
    expect(chats).toEqual(['id-a']);
    expect(s.items['5'].fields.Sent).toBe(false);
    expect(s.items['5'].fields.SendError).toBeUndefined();
  });

  it('화면을 다시 열면(새 ExamSender) 이 기억은 없다(문서에 적은 대로)', async () => {
    const s = useList();
    const chats: string[] = [];
    await press(s.sender(), chats, { send: lostSend(chats) });
    await press(s.sender(), chats);
    expect(chats).toEqual(['id-a', 'id-a']);
  });
});

// ---------------------------------------------------------------- R18C-2

describe("R18C-2 잡으려던 옛 예약이 그사이 3번 실패로 멈추면 '먼저 보냄'이 아님", () => {
  const stuckSetup = (s: FakeList): void => {
    s.add('1', { Title: EXAM, Tries: 2, SendError: '채팅 실패' });
    s.add('2', { Title: EXAM, NotifyTime: '12:00' });
  };
  const at0735 = (): Date => new Date(2026, 11, 17, 7, 35);

  it('claim은 멈춘 줄을 stuck으로 돌려준다(sent 아님)', async () => {
    const s = useList();
    stuckSetup(s);
    const A = s.sender();
    const [x] = (await A.itemsOn(DAY)).filter((y) => y.id === '1');
    s.touch('1', { Sent: true, Tries: 3 });
    expect(await A.claim(x)).toBe('stuck');
    expect(A.leftClaims()).toEqual([]);
  });

  for (const replaceOld of [true, false])
    it(`확인 창을 보는 사이 멈춤(다시 읽기 전), 지금 보내기 + ${replaceOld ? '지우고 새로 걸기' : '그대로 두고 새로 더 걸기'}: 채팅 한 번, 멈춘 줄은 '보냄'`, async () => {
      const s = useList();
      stuckSetup(s);
      const A = s.sender();
      const first = await A.itemsOn(DAY);
      s.touch('1', { Sent: true, Tries: 3 });
      const chats: string[] = [];
      const r = await press(A, chats, { first, replaceOld, now: at0735 });
      expect(chats).toEqual(['id-a']);
      expect(r.n).toBe(1);
      expect(r.text).not.toContain('먼저 보낸 분');
      expect(s.items['1'].fields).toMatchObject({ Sent: true, SendError: '', Message: GANA.html });
      // 12:00 옛 예약: 지우고 새로 걸기면 지금 보낸 것으로 '보냄', 그대로 두고 새로 더 걸기면 그대로
      if (replaceOld) expect(s.items['2'].fields).toMatchObject({ Sent: true, SendError: '' });
      else expect(s.items['2'].fields).toMatchObject({ Sent: false });
    });

  it("다시 읽은 뒤 잡기 바로 전에 멈춤: 그 줄도 다시 읽어 '보냄'으로(다시 보내기로 두 번 가지 않게)", async () => {
    const s = useList();
    stuckSetup(s);
    const A = s.sender();
    let hit = false;
    const wrap: IExamRunSender = {
      itemsOn: (d) => A.itemsOn(d),
      ownClaims: () => A.ownClaims(),
      actedClaims: () => A.actedClaims(),
      claim: async (x) => {
        if (x.id === '1' && !hit) {
          hit = true;
          s.touch('1', { Sent: true, Tries: 3 });
        }
        return A.claim(x);
      },
      release: (x) => A.release(x),
      remove: (id, e) => A.remove(id, e),
      markSentNow: (id, n, e, m) => A.markSentNow(id, n, e, m),
      markActed: (id) => A.markActed(id),
      add: (f, t, b) => A.add(f, t, b),
      cancel: (id, e, x) => A.cancel(id, e, x),
      markUnsure: (dt, to, at, how) => A.markUnsure(dt, to, at, how),
      unsureOn: (dt, at) => A.unsureOn(dt, at),
      // 합치기: 이미 지금 보냈고 옛 예약 정리만 못 한 받는 곳 기억
      markSentUntidy: (dt, to, at) => A.markSentUntidy(dt, to, at),
      sentUntidyOn: (dt) => A.sentUntidyOn(dt)
    };
    const chats: string[] = [];
    const r = await press(wrap, chats, { now: at0735 });
    expect(hit).toBe(true);
    expect(chats).toEqual(['id-a']);
    expect(r.text).not.toContain('먼저 보낸 분');
    expect(r.text).toContain("옛 예약 1건은 '보냄'으로 바꿨습니다");
    expect(s.items['1'].fields).toMatchObject({ Sent: true, SendError: '', Message: GANA.html });
    expect(s.items['2'].fields).toMatchObject({ Sent: true, SendError: '' });
  });

  it("아침 예약 바꿔 걸기: 새 예약은 걸고, 멈춘 줄은 '못 보냄' 그대로(지우지도 '보냄'으로 바꾸지도 않음)", async () => {
    const s = useList();
    stuckSetup(s);
    const A = s.sender();
    const first = await A.itemsOn(DAY);
    s.touch('1', { Sent: true, Tries: 3 });
    const r = await press(A, [], { first, personal: 'morning' });
    expect(r.ok).toBe(true);
    expect(r.text).not.toContain('먼저 보낸 분');
    expect(s.items['1'].fields).toMatchObject({ Sent: true, SendError: '채팅 실패', Tries: 3 });
    expect(s.items['2']).toBeUndefined();
    expect(unsentTo(s, 'a@x')).toHaveLength(1);
    expect(unsentTo(s, 'a@x')[0].Message).toBe(GANA.html);
  });

  it('흐름이 정말 보낸 줄(실패 표시 없음)은 예전처럼 먼저 보낸 분', async () => {
    const s = useList();
    stuckSetup(s);
    const A = s.sender();
    const first = await A.itemsOn(DAY);
    s.touch('1', { Sent: true, SendError: '', Tries: 0 });
    const chats: string[] = [];
    const r = await press(A, chats, { first, now: at0735 });
    expect(chats).toHaveLength(0);
    expect(r.text).toContain('먼저 보낸 분(가나)');
  });
});

// ---------------------------------------------------------------- R18C-3

describe("R18C-3 보낸 것은 확실하고 옛 예약 정리만 못 함: '보냈는지 모름'으로 막지 않고 따로 알림", () => {
  it('아침 예약 바꿔 걸기에서 옛 예약 지우기만 실패 → 정리만 못 한 곳으로 알림, 다시 누르면 새 내용으로 한 벌', async () => {
    const s = useList();
    s.add('1', { Title: EXAM });
    const A = s.sender();
    s.failDelete = 1;
    const r1 = await press(A, [], { personal: 'morning' });
    expect(r1.n).toBe(1);
    expect(r1.text).toContain('예약했습니다: 개인 1명');
    expect(r1.text).toContain("새 안내는 걸었지만 옛 예약 정리만 못 한 곳(가나): 옛 예약 1건을 지우거나 '보냄'으로 적지 못해");
    expect(r1.text).not.toContain('갔는지 알 수 없어');
    expect(r1.text).not.toContain('받는 분께');
    expect(A.actedClaims()).toEqual([]);
    expect(A.ownClaims()).toEqual(['1']);
    // 감독 표를 고쳐 다시: 건너뛰지 않고, 앞서 건 새 예약을 새 내용으로 바꿈(한 벌)
    const fixed = { ...GANA, html: '<p>고친 안내</p>' };
    const r2 = await press(A, [], { personal: 'morning', people: [fixed] });
    expect(r2.n).toBe(1);
    expect(r2.text).not.toContain('확인하지 못한');
    expect(unsentTo(s, 'a@x').map((f) => f.Message)).toEqual(['<p>고친 안내</p>']);
    // 지우지 못한 옛 줄은 잡힌 채('확인 필요') 자동으로 가지 않음
    expect(s.items['1'].fields).toMatchObject({ Sent: true, SendError: CLAIM_MARK });
  });

  it("지금 보내기에서 '보냄' 적기만 실패: 받은 수에 넣고 같은 글로", async () => {
    const s = useList();
    s.add('1', { Title: EXAM });
    const A = s.sender();
    const chats: string[] = [];
    const r = await press(A, chats, {
      send: async (id) => {
        chats.push(id);
        s.fault({ when: 'before', how: 'network', id: '1' });
      }
    });
    expect(r.text).toContain('보냈습니다: 개인 1명');
    expect(r.text).toContain('새 안내는 보냈지만 옛 예약 정리만 못 한 곳(가나)');
    // 합치기: 이미 보낸 곳은 같은 화면에서 그날 다시 보내지 않는다고 첫 결과에서 알림
    // 19회차: 건너뛰는 것은 다시 지금 보내기로 누를 때만(시험 날 예약은 걸림)
    expect(r.text).toContain('이미 보낸 곳(가나)은 두 번 가지 않게 이 화면에서는 그날 다시 지금 바로 보내기(올리기)로 눌러도 보내지 않습니다(‘시험 날 예약’은 걸 수 있음).');
    expect(A.sentUntidyOn(DAY).map((u) => u.to)).toEqual(['a@x']);
  });
});

// ---------------------------------------------------------------- 합치기: 이미 보냈고 정리만 못 한 곳은 다시 보내지 않음

/** 지금 보내기는 되고 옛 예약 1의 '보냄' 적기만 끊김 */
const sendThenTidyFails = (s: FakeList, chats: string[], row = '1'): ((id: string) => Promise<void>) => async (id: string): Promise<void> => {
  chats.push(id);
  s.fault({ when: 'before', how: 'network', id: row });
};

describe("이미 지금 보냈고 옛 예약 정리만 못 한 곳: 같은 화면에서 다시 눌러도 그날은 보내지 않음(두 번 가지 않게)", () => {
  for (const replaceOld of [true, false])
    it(`개인 지금 보내기(${replaceOld ? '지우고 새로 걸기' : '그대로 두고 새로 더 걸기, 곧 갈 옛 예약'}) → 바로 다시: 채팅 한 번, '이미 보낸' 글`, async () => {
      const s = useList();
      // 그대로 두고 새로 더 걸기는 곧 갈(예약 시각이 된) 옛 예약만 잡음
      s.add('1', { Title: EXAM, NotifyTime: '07:30' });
      const A = s.sender();
      const chats: string[] = [];
      const now = (): Date => new Date(2026, 11, 17, 7, 35);
      const r1 = await press(A, chats, { replaceOld, now, send: sendThenTidyFails(s, chats) });
      expect(r1.n).toBe(1);
      expect(s.items['1'].fields.SendError).toBe(CLAIM_MARK);
      const r2 = await press(A, chats, { replaceOld, now });
      expect(chats).toEqual(['id-a']);
      expect(r2.n).toBe(0);
      expect(r2.ok).toBe(false);
      expect(r2.text).toContain(
        "앞서 이 화면에서 이미 보낸 분(가나)께는 두 번 가지 않게 이번에 지금 보내지 않았습니다(이 화면에서는 그날 다시 ‘지금 바로 보내기’로 눌러도 건너뜀. ‘시험 날 예약’은 그대로 걸 수 있음). 옛 예약 정리(‘보냄’ 적기)만 못 했으니 아래 ‘📋 예약 확인·보낸 기록’에서 그분의 ‘확인 필요’ 줄을 확인해 지워 주세요(그 줄은 다시 보내지 마세요)."
      );
      // '보냈는지 모름'·'받는 분께 확인'으로 읽히지 않게
      expect(r2.text).not.toContain('확인하지 못한');
      expect(r2.text).not.toContain('알 수 없');
      expect(r2.text).not.toContain('받는 분께');
      expect(r2.text).not.toContain('받았는지');
      // 남은 옛 예약은 건드리지 않음('확인 필요' 그대로)
      expect(s.items['1'].fields).toMatchObject({ Sent: true, SendError: CLAIM_MARK });
    });

  it('15분이 지나도(서버 시각 +3시간) 그날 같은 화면에서는 건너뜀', async () => {
    const s = useList();
    s.add('1', { Title: EXAM });
    const A = s.sender();
    const chats: string[] = [];
    await press(A, chats, { send: sendThenTidyFails(s, chats) });
    const r2 = await press(A, chats, { now: () => new Date(Date.now() + 3 * 3600000) });
    expect(chats).toEqual(['id-a']);
    expect(r2.text).toContain('앞서 이 화면에서 이미 보낸 분(가나)께는');
  });

  // 19회차: 시험 날 아침 예약은 지금 보낸 것과 다른 안내라 막지 않음(잡힌 옛 줄은 건드리지 않아 새 예약 한 벌)
  it('시험 날 아침 예약으로 누르면 이미 보낸 분께도 새 예약 한 벌(지금 보내기만 건너뜀)', async () => {
    const s = useList();
    s.add('1', { Title: EXAM });
    const A = s.sender();
    const chats: string[] = [];
    await press(A, chats, { send: sendThenTidyFails(s, chats) });
    const before = Object.keys(s.items).length;
    const r2 = await press(A, chats, { personal: 'morning' });
    expect(r2.n).toBe(1);
    expect(Object.keys(s.items)).toHaveLength(before + 1);
    expect(unsentTo(s, 'a@x')).toHaveLength(1);
    expect(r2.text).not.toContain('앞서 이 화면에서 이미 보낸 분(가나)께는');
    expect(chats).toEqual(['id-a']);
  });

  it('다른 분·다른 날은 막지 않음, 화면을 다시 열면(새 ExamSender) 기억 없음', async () => {
    const s = useList();
    s.add('1', { Title: EXAM });
    const A = s.sender();
    const chats: string[] = [];
    await press(A, chats, { send: sendThenTidyFails(s, chats) });
    const DARA: IExamRunPerson = { name: '다라', id: 'id-b', email: 'b@x', html: '<p>다라 새 안내</p>' };
    await press(A, chats, { people: [GANA, DARA] });
    expect(chats).toEqual(['id-a', 'id-b']);
    expect(A.sentUntidyOn('2026-12-18')).toEqual([]);
    const B = s.sender();
    expect(B.sentUntidyOn(DAY)).toEqual([]);
  });

  it('채널 지금 게시 뒤 채널 옛 예약 정리만 실패 → 바로 다시: 게시 한 번, 채널 글', async () => {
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
          s.fault({ when: 'before', how: 'network', id: '1' });
        }
      })
    });
    const r1 = await press(A, [], { personal: 'none', chWhen: 'now', channel: ch() });
    expect(r1.text).toContain('새 안내는 보냈지만 옛 예약 정리만 못 한 곳(채널 게시)');
    expect(r1.text).toContain('이미 보낸 곳(채널 게시)은 두 번 가지 않게');
    const r2 = await press(A, [], { personal: 'none', chWhen: 'now', channel: ch() });
    expect(posts).toHaveLength(1);
    expect(r2.text).toContain('앞서 이 화면에서 이미 채널에 올렸으니 두 번 올라가지 않게 이번 채널 게시는 하지 않았습니다(이 화면에서는 그날 다시 ‘지금 바로 올리기’로 눌러도 건너뜀.');
    expect(r2.text).toContain('채널의 ‘확인 필요’ 줄을 확인해 지워 주세요');
    expect(r2.text).not.toContain('확인하지 못한');
    expect(r2.text).not.toContain('채널과 아래');
  });

  it('아침 예약 바꿔 걸기에서 정리만 못 한 곳은 기억하지 않음(다시 걸면 한 벌)', async () => {
    const s = useList();
    s.add('1', { Title: EXAM });
    const A = s.sender();
    s.failDelete = 1;
    const r1 = await press(A, [], { personal: 'morning' });
    expect(r1.text).not.toContain('이미 보낸 곳');
    expect(A.sentUntidyOn(DAY)).toEqual([]);
    await press(A, [], { personal: 'morning', people: [{ ...GANA, html: '<p>고친 안내</p>' }] });
    expect(unsentTo(s, 'a@x').map((f) => f.Message)).toEqual(['<p>고친 안내</p>']);
  });

  it('나 자신(지금 보내기는 나에게 보내지 않음)의 옛 예약 정리 실패는 기억하지 않음', async () => {
    const s = useList();
    s.add('1', { Title: EXAM });
    const A = s.sender();
    s.failDelete = 1;
    await press(A, [], { people: [{ ...GANA, id: 'me' }] });
    expect(A.sentUntidyOn(DAY)).toEqual([]);
  });

  it('글 함수: 확인 창(아직 하지 않음)·결과', () => {
    const t = sentSkipText(
      [
        { name: '가나', channel: false },
        { name: '채널 게시', channel: true }
      ],
      false
    );
    expect(t).toHaveLength(2);
    expect(t[0]).toContain('이미 보낸 분(가나)께는 두 번 가지 않게 이번에 지금 보내지 않습니다(');
    expect(t[1]).toContain('이번 채널 게시는 하지 않습니다(');
    for (const x of t) {
      expect(x).not.toMatch(/받는 분께|받았는지|알 수 없|확인하지 못한/);
      expect(x).toContain('다시 보내지 마세요');
    }
    expect(sentSkipText([], true)).toEqual([]);
  });

  it('확인 창(ExamView)도 이 기억을 읽어 같은 글 함수로 따로 알림', () => {
    const v = fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components/ExamView.tsx'), 'utf8');
    expect(v).toContain('.sentUntidyOn(date)');
    expect(v).toContain('sentSkipText(sentList, false)');
  });
});

// ---------------------------------------------------------------- R18U-3

describe('R18U-3 앞서 이 화면에서 확인하지 못한 곳: 한 일마다 할 일을 다르게', () => {
  it('지금 보내기·아침 예약·채널 지금 게시', () => {
    const t = selfSkipText(
      [
        { name: '가나', channel: false, how: 'now' },
        { name: '다라', channel: false, how: 'morning' },
        { name: '채널 게시', channel: true, how: 'morning' },
        { name: '채널 게시', channel: true, how: 'now' }
      ],
      '08:42',
      true
    );
    expect(t).toHaveLength(3);
    expect(t[0]).toContain('보냈는지 확인하지 못한 분(가나)께는');
    expect(t[0]).toContain('받는 분께 받았는지 먼저 확인하고, 받지 못했으면 08:42이 지난 뒤 다시 보내 주세요.');
    expect(t[1]).toContain('아침 예약이 걸렸는지 확인하지 못한 곳(다라, 채널 게시)');
    expect(t[1]).toContain('‘예약 중’ 줄 가운데 ‘메시지 보기’가 이번 내용인 줄이 있으면 다시 걸지 않아도 됩니다. 없거나 내용을 고치려면 08:42이 지난 뒤 ‘지우고 새로 걸기’로 다시 걸어 주세요');
    expect(t[1]).not.toContain('받는 분께');
    expect(t[2]).toContain('채널과 아래');
    expect(t[2]).toContain('올라가지 않았으면 08:42이 지난 뒤 다시 올려 주세요.');
  });
  it('확인 창 글(시각 없이, 아직 하지 않음)', () => {
    const t = selfSkipText([{ name: '가나', channel: false, how: 'morning' }], undefined, false);
    expect(t).toHaveLength(1);
    expect(t[0]).toContain('이번에 보내거나 걸지 않습니다.');
    expect(t[0]).toContain('이번 내용인 줄이 있으면 다시 걸지 않아도 됩니다.');
    expect(t[0]).not.toMatch(/\d\d:\d\d/);
  });
  it('확인 창(ExamView)은 결과 모름 기억도 함께 보고 같은 글 함수를 씀', () => {
    const v = fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components/ExamView.tsx'), 'utf8');
    expect(v).toContain('.unsureOn(date, serverNowOf(graph).getTime())');
    expect(v).toContain('selfSkipText(selfList, undefined, false)');
    expect(v).toContain(`u.to === EXAM_CHANNEL_KEY`);
    expect(EXAM_CHANNEL_KEY).toBe('channel');
  });
});

// ---------------------------------------------------------------- R18U-1

describe('R18U-1 수업 변경 못 건 알림', () => {
  it("앱 안내는 실제 단추 이름('못 건 알림 다시 걸기')을 가리킴", () => {
    for (const m of [UPDATE_SENT_MSG, UPDATE_CHANGED_MSG]) {
      expect(m).toContain("'못 건 알림 다시 걸기'");
      expect(m).not.toContain("'다시 시도'");
    }
    const v = fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components/ClassChangeView.tsx'), 'utf8');
    expect(v).toContain('>못 건 알림 다시 걸기</Link>');
  });
  it('까닭별로 묶어 한 번만: 앞 알림이 간 분과 아직 안 간 분을 가려 읽음', () => {
    const sent = shortCause(new GraphError(412, UPDATE_SENT_MSG));
    const changed = shortCause(new GraphError(412, UPDATE_CHANGED_MSG));
    const t = failedGroupText([
      { who: '학생1 12/17(목)', cause: sent },
      { who: '학생2 12/17(목)', cause: changed },
      { who: '학생3 12/18(금)', cause: sent },
      { who: '학생4 12/18(금)', cause: shortCause(new GraphError(502, 'x')) }
    ]);
    expect(t).toBe(
      `학생1 12/17(목), 학생3 12/18(금): ${UPDATE_SENT_MSG} 학생2 12/17(목): ${UPDATE_CHANGED_MSG} 학생4 12/18(금): 오류 502.`
    );
    expect(t.split('앞 알림을 보내')).toHaveLength(2);
    expect(t).not.toMatch(/\., /);
  });
  it('한 까닭에 이름이 많으면 10건까지', () => {
    const list = Array.from({ length: 12 }, (_, i) => ({ who: `학생${i + 1}`, cause: '오류 502' }));
    expect(failedGroupText(list, 10)).toBe(`${list.slice(0, 10).map((x) => x.who).join(', ')} 외 2건: 오류 502.`);
  });
});
