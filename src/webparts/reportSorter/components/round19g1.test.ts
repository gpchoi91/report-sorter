/**
 * 19회차 g1 시험(예약 알림을 잃거나 두 번 보내지 않게. 가짜 목록·가짜 fetch만 씀. 실제 학교 시스템에는 보내지 않는다. 이름·메일은 지어낸 값)
 *  R19C-1·R19F-2  '이미 지금 보냄(정리만 못 함)' 건너뛰기는 다시 지금 보내기(올리기)로 누를 때만. 시험 날 아침 예약은 걸림(한 벌)
 *  R19U-1  아침 예약 결과 모름: 할 일은 하나(기록의 이번 내용 '예약 중' 줄 확인), 받는 분께 묻지 않음. 바꾸다 멈춘 줄 글을 지금/아침/채널로 나눔
 *  R19U-2  아침 예약 안내가 고른 방법(지우고 새로 걸기 / 그대로 두고 새로 더 걸기)에 맞음
 *  R19U-3  확인 창의 '확인하지 못한 곳' 줄에도 '받지 못했으면'·'올라가지 않았으면' 조건
 *  R19C-2  수업 변경: 이번 엑셀에서 빠진 분의 알림 덜어 내기 실패를 '못 건 알림 다시 걸기'가 다시 함
 */
import * as fs from 'fs';
import * as path from 'path';
import { CLAIM_MARK } from '../services/dutyRemind';
import { ExamSender, IExamItem } from '../services/examSend';
import { ExamWhen, IExamChannelRun, IExamRunPerson, IExamRunResult, IExamRunSender, runExamSend, selfSkipText, sentSkipText } from '../services/examRun';
import { IChange, buildNotices, changeSources, planReminders, remindKey } from '../services/classChange';
import { Graph, GraphError } from '../services/graph';
import { PRUNE_CHANGED_SHORT, PRUNE_SENT_MSG, UPDATE_CHANGED_MSG, UPDATE_SENT_MSG, pruneFailCause, toQueued } from '../services/remindQueue';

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

// ---------------------------------------------------------------- R18C-1
const sendThenTidyFails = (s: FakeList, chats: string[], row = '1'): ((id: string) => Promise<void>) => async (id: string): Promise<void> => {
  chats.push(id);
  s.fault({ when: 'before', how: 'network', id: row });
};

const DARA: IExamRunPerson = { name: '다라', id: 'id-b', email: 'b@x', html: '<p>다라 선생님 새 안내</p>' };
const rowsOf = (s: FakeList): Fields[] => Object.keys(s.items).map((k) => s.items[k].fields);
const readSrc = (rel: string): string => fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter', rel), 'utf8');

/** 채널 게시: 지금 올리기는 게시 수를 세고(정리 실패는 fail로), 아침 예약은 목록에 새 줄을 건다 */
const channelOf = (sender: ExamSender, posts: string[], when: ExamWhen, after?: () => void): IExamChannelRun => ({
  title: CH,
  to: CH_TO,
  make: async () => ({
    html: '<p>채널 새 글</p>',
    act:
      when === 'now'
        ? async () => {
            posts.push('post');
            if (after) after();
          }
        : async () => {
            posts.push('morning');
            await sender.add({ Title: CH, NotifyDate: DAY, ToEmail: CH_TO, Message: '<p>채널 새 예약</p>', Sent: false, Sender: '담당' } as never, '07:30');
          }
  })
});

// ---------------------------------------------------------------- R5D-1(점검 5회차)

describe('R5D-1 채널과 개인을 따로 하면 하지 않는 쪽의 옛 예약은 지우지 않는다(지우고 새로 걸기)', () => {
  const start = (): { s: FakeList; A: ExamSender } => {
    const s = useList();
    s.add('1', { Title: EXAM, ToEmail: 'a@x' });
    s.add('2', { Title: `감독|${DAY}|b@x`, ToEmail: 'b@x' });
    s.add('3', { Title: CH, ToEmail: CH_TO });
    return { s, A: s.sender() };
  };
  for (const chWhen of ['now', 'morning'] as ExamWhen[])
    it(`개인은 보내지 않기, 채널만 ${chWhen === 'now' ? '지금 올리기' : '시험 날 예약'}: 걸어 둔 개인 예약이 그대로 남고 채널만 바뀐다`, async () => {
      const { s, A } = start();
      const chats: string[] = [];
      const posts: string[] = [];
      const r = await press(A, chats, { personal: 'none', chWhen, people: [GANA, DARA], channel: channelOf(A, posts, chWhen) });
      expect([r.ok, chats, posts.length]).toEqual([true, [], 1]);
      expect(unsentTo(s, 'a@x').concat(unsentTo(s, 'b@x')).map((f) => f.Message)).toEqual(['<p>옛 안내</p>', '<p>옛 안내</p>']);
      expect(unsentTo(s, CH_TO).map((f) => f.Message)).toEqual(chWhen === 'now' ? [] : ['<p>채널 새 예약</p>']);
    });
  it('개인만 다시 예약, 채널은 올리지 않기: 걸어 둔 채널 예약이 남고, 새 배정표에서 빠진 분의 옛 예약은 지금처럼 지운다', async () => {
    const { s, A } = start();
    const r = await press(A, [], { personal: 'morning', people: [GANA] });
    expect(r.ok).toBe(true);
    expect(unsentTo(s, 'a@x').map((f) => f.Message)).toEqual([GANA.html]);
    expect(unsentTo(s, 'b@x')).toEqual([]);
    expect(unsentTo(s, CH_TO).map((f) => f.Message)).toEqual(['<p>옛 안내</p>']);
  });
});

// ---------------------------------------------------------------- R19C-1·R19F-2

describe("R19C-1 '이미 지금 보냄(정리만 못 함)' 건너뛰기는 다시 지금 보내기로 누를 때만: 시험 날 아침 예약은 걸림", () => {
  it('두 분 지금 보내기(한 분만 옛 예약 보냄 적기 실패) → 같은 화면에서 시험 날 아침 예약: 두 분 모두 새 예약 한 벌, 채팅은 그대로', async () => {
    const s = useList();
    s.add('1', { Title: EXAM, ToEmail: 'a@x' });
    s.add('2', { Title: `감독|${DAY}|b@x`, ToEmail: 'b@x' });
    const A = s.sender();
    const chats: string[] = [];
    const send = async (id: string): Promise<void> => {
      if (id === 'id-a') return sendThenTidyFails(s, chats)(id);
      chats.push(id);
    };
    const r1 = await press(A, chats, { people: [GANA, DARA], send });
    expect(r1.n).toBe(2);
    expect(r1.text).toContain("‘시험 날 예약’은 걸 수 있음");
    expect(A.sentUntidyOn(DAY).map((u) => u.to)).toEqual(['a@x']);
    const r2 = await press(A, chats, { personal: 'morning', people: [GANA, DARA] });
    expect(r2.n).toBe(2);
    expect(r2.text).toBe('예약했습니다: 개인 2명.');
    expect(chats).toEqual(['id-a', 'id-b']);
    // 가나: 지금 보낸 옛 줄은 '확인 필요' 그대로(잡힌 채라 흐름이 보내지 않음) + 새 아침 예약 한 벌
    expect(s.items['1'].fields).toMatchObject({ Sent: true, SendError: CLAIM_MARK });
    expect(unsentTo(s, 'a@x').map((f) => f.Message)).toEqual([GANA.html]);
    expect(unsentTo(s, 'b@x').map((f) => f.Message)).toEqual([DARA.html]);
  });

  it('그 뒤 다시 지금 보내기는 여전히 건너뜀(두 번 가지 않음), 아침 예약을 지우고 새로 걸기로 다시 걸면 한 벌로 바뀜', async () => {
    const s = useList();
    s.add('1', { Title: EXAM });
    const A = s.sender();
    const chats: string[] = [];
    await press(A, chats, { send: sendThenTidyFails(s, chats) });
    await press(A, chats, { personal: 'morning' });
    const r3 = await press(A, chats);
    expect(chats).toEqual(['id-a']);
    expect(r3.text).toContain("앞서 이 화면에서 이미 보낸 분(가나)께는 두 번 가지 않게 이번에 지금 보내지 않았습니다(이 화면에서는 그날 다시 ‘지금 바로 보내기’로 눌러도 건너뜀. ‘시험 날 예약’은 그대로 걸 수 있음).");
    // 지금 보내기로 누른 이번에는 그분의 아침 예약도 건드리지 않음(지우거나 '보냄'으로 바꾸지 않음)
    expect(unsentTo(s, 'a@x')).toHaveLength(1);
    await press(A, chats, { personal: 'morning', people: [{ ...GANA, html: '<p>고친 안내</p>' }] });
    expect(unsentTo(s, 'a@x').map((f) => f.Message)).toEqual(['<p>고친 안내</p>']);
    expect(chats).toEqual(['id-a']);
  });

  it("'그대로 두고 새로 더 걸기'로 아침 예약을 걸어도 막지 않음(새 줄 하나, 잡힌 옛 줄은 그대로)", async () => {
    const s = useList();
    s.add('1', { Title: EXAM });
    const A = s.sender();
    const chats: string[] = [];
    await press(A, chats, { send: sendThenTidyFails(s, chats) });
    const r2 = await press(A, chats, { personal: 'morning', replaceOld: false });
    expect(r2.n).toBe(1);
    expect(unsentTo(s, 'a@x')).toHaveLength(1);
    expect(s.items['1'].fields).toMatchObject({ Sent: true, SendError: CLAIM_MARK });
  });

  it('채널: 지금 올리기 뒤 채널 옛 예약 정리만 실패 → 같은 화면에서 채널 아침 예약은 걸림(한 벌), 다시 지금 올리기는 건너뜀', async () => {
    const s = useList();
    s.add('1', { Title: CH, ToEmail: CH_TO });
    const A = s.sender();
    const posts: string[] = [];
    const r1 = await press(A, [], { personal: 'none', chWhen: 'now', channel: channelOf(A, posts, 'now', () => s.fault({ when: 'before', how: 'network', id: '1' })) });
    expect(r1.text).toContain('이미 보낸 곳(채널 게시)은 두 번 가지 않게');
    const r2 = await press(A, [], { personal: 'none', chWhen: 'morning', channel: channelOf(A, posts, 'morning') });
    expect(r2.text).toContain('채널 게시 예약');
    expect(r2.text).not.toContain('이미 채널에 올렸으니');
    expect(posts).toEqual(['post', 'morning']);
    expect(unsentTo(s, CH_TO)).toHaveLength(1);
    const r3 = await press(A, [], { personal: 'none', chWhen: 'now', channel: channelOf(A, posts, 'now') });
    expect(posts).toEqual(['post', 'morning']);
    expect(r3.text).toContain('이번 채널 게시는 하지 않았습니다(이 화면에서는 그날 다시 ‘지금 바로 올리기’로 눌러도 건너뜀. ‘시험 날 예약’은 그대로 걸 수 있음).');
    // 채널 아침 예약은 지금 올리기를 건너뛴 이번에 건드리지 않음
    expect(unsentTo(s, CH_TO)).toHaveLength(1);
  });

  it('확인 창(ExamView)도 같은 조건: 이미 보냄 기억은 이번이 지금 보내기(올리기)일 때만 따로 알림', () => {
    const v = readSrc('components/ExamView.tsx');
    expect(v).toContain(".filter((u) => forHere(u.to) && (u.to === EXAM_CHANNEL_KEY ? chWhen === 'now' : personal === 'now'));");
    const r = readSrc('services/examRun.ts');
    expect(r).toContain("if (personal === 'now' && sentBeforeOf(mail)) {");
    expect(r).toContain("if (chWhen === 'now' && o.channel && sentBeforeOf(EXAM_CHANNEL_KEY)) {");
  });

  it('글: 건너뛰는 것은 다시 지금 보내기일 때뿐이고, 고친 안내를 다시 보내려면 화면을 다시 열라고 알림', () => {
    const t = sentSkipText(
      [
        { name: '가나', channel: false },
        { name: '채널 게시', channel: true }
      ],
      false
    );
    expect(t[0]).toContain('이번에 지금 보내지 않습니다(이 화면에서는 그날 다시 ‘지금 바로 보내기’로 눌러도 건너뜀. ‘시험 날 예약’은 그대로 걸 수 있음).');
    expect(t[0]).toContain('고친 안내를 꼭 다시 보내야 하면 그 줄을 지운 뒤 화면을 다시 열어 보내 주세요.');
    expect(t[1]).toContain('(이 화면에서는 그날 다시 ‘지금 바로 올리기’로 눌러도 건너뜀. ‘시험 날 예약’은 그대로 걸 수 있음)');
    for (const x of t) expect(x).not.toMatch(/받는 분께|받았는지|알 수 없|확인하지 못한/);
  });
});

// ---------------------------------------------------------------- R19U-1

describe('R19U-1 아침 예약 결과 모름: 결과 막대의 할 일은 하나(기록 확인), 받는 분께 묻지 않음', () => {
  it("지우고 새로 걸기 + 아침 예약: 새 줄은 들어갔는데 응답·다시 읽기 실패 → '바꾸다 멈춤·받는 분께 확인' 글 없음, 남긴 옛 줄은 같은 글에", async () => {
    const s = useList();
    s.add('1', { Title: EXAM });
    const A = s.sender();
    s.postLost = 1;
    const r = await press(A, [], { personal: 'morning' });
    expect(r.text).toContain('예약됐는지 알 수 없는 분(가나)');
    expect(r.text).toContain('그분 ‘예약 중’ 줄 가운데 ‘메시지 보기’가 이번 내용인 줄이 있는지 확인해 주세요.');
    expect(r.text).toContain("이전 예약 1건은 '확인 필요'로 남아 자동으로 가지 않으니 확인한 뒤 지워 주세요.");
    expect(r.text).toMatch(/\d\d:\d\d까지는 이분께 걸지 않으니, 없으면 그 뒤 ‘지우고 새로 걸기’로 다시 걸어 주세요/);
    expect(r.text).not.toContain('받는 분께');
    expect(r.text).not.toContain('갔는지 알 수 없어');
    expect(r.text).not.toContain('바꾸다 멈춰');
    expect(s.items['1'].fields).toMatchObject({ Sent: true, SendError: CLAIM_MARK });
  });

  it("아침 예약으로 바꾸려다 새로 걸지 못하고 옛 줄도 되돌리지 못함 → 아침 글(다시 걸고 그 줄은 지우기), 받는 분께 묻지 않음", async () => {
    const s = useList();
    s.add('1', { Title: EXAM });
    const A = s.sender();
    const orig = s.fetch;
    global.fetch = (async (u: unknown, init: RequestInit) => {
      if ((init.method || 'GET').toUpperCase() === 'POST' && !/\/items\/\w+/.test(String(u))) {
        // 새 줄 걸기는 분명히 실패(400), 그 뒤 옛 줄을 다시 읽지 못해 되돌리지도 못함
        s.failGet['1'] = 10;
        return {
          ok: false,
          status: 400,
          statusText: '',
          headers: { get: (k: string) => (k === 'Content-Type' ? 'application/json' : null) },
          json: async () => ({ error: { message: 'Bad Request' } }),
          arrayBuffer: async () => new ArrayBuffer(0)
        } as unknown as Response;
      }
      return orig(u, init);
    }) as unknown as typeof fetch;
    const r = await press(A, [], { personal: 'morning' });
    global.fetch = s.fetch as unknown as typeof fetch;
    expect(r.text).toContain('실패: 가나.');
    expect(r.text).toContain("시험 날 예약으로 바꾸려던 옛 예약 1건은 되돌리지 못해 아래 ‘📋 예약 확인·보낸 기록’에 '확인 필요'로 남았습니다. 그 줄은 자동으로 가지 않으니 그분·채널께 다시 걸고, 그 ‘확인 필요’ 줄은 지워 주세요.");
    expect(r.text).not.toContain('받는 분께');
    expect(r.text).not.toContain('갔는지 알 수 없어');
  });

  it('채널 지금 게시 실패 + 채널 옛 예약 되돌리기 실패 → 채널 글(받는 분이 없음)', async () => {
    const s = useList();
    s.add('1', { Title: CH, ToEmail: CH_TO });
    const A = s.sender();
    const r = await press(A, [], {
      personal: 'none',
      chWhen: 'now',
      channel: {
        title: CH,
        to: CH_TO,
        make: async () => ({
          html: '<p>채널 새 글</p>',
          act: async () => {
            s.failGet['1'] = 10;
            throw new GraphError(400, 'Bad Request');
          }
        })
      }
    });
    expect(r.text).toContain("채널 옛 예약 1건은 바꾸다 멈춰 아래 ‘📋 예약 확인·보낸 기록’에 '확인 필요'로 남았습니다. 그 줄은 자동으로 올라가지 않으니");
    expect(r.text).not.toContain('받는 분께');
  });

  it('지금 보내기 결과 모름은 예전처럼 받는 분께 확인(남긴 옛 줄 수는 같은 글 괄호에, 바꾸다 멈춤 글은 따로 없음)', async () => {
    const s = useList();
    s.add('1', { Title: EXAM });
    const A = s.sender();
    const chats: string[] = [];
    const r = await press(A, chats, { send: lostSend(chats) });
    expect(r.text).toContain("두 번 가지 않게 다시 하지 않았습니다(이전 예약 1건은 '확인 필요'로 남김). 받는 분께 받았는지 확인해 주세요.");
    expect(r.text).not.toContain('바꾸다 멈춰');
  });

  it('채널 아침 예약 결과 모름(지우고 새로 걸기): 기록 확인 한 가지, 남긴 채널 옛 줄은 같은 글에', async () => {
    const s = useList();
    s.add('1', { Title: CH, ToEmail: CH_TO });
    const A = s.sender();
    s.postLost = 1;
    const r = await press(A, [], { personal: 'none', chWhen: 'morning', channel: channelOf(A, [], 'morning') });
    expect(r.text).toContain('채널 ‘예약 중’ 줄 가운데 ‘메시지 보기’가 이번 내용인 줄이 있는지 확인해 주세요.');
    expect(r.text).toContain("채널 이전 예약 1건은 '확인 필요'로 남아 자동으로 가지 않으니 확인한 뒤 지워 주세요.");
    expect(r.text).not.toContain('바꾸다 멈춰');
    expect(r.text).not.toContain('받는 분께');
  });
});

// ---------------------------------------------------------------- R19U-2

describe("R19U-2 아침 예약 안내가 고른 방법에 맞음('그대로 두고 새로 더 걸기'면 옛 줄도 '예약 중'으로 남고, 다시 걸 때도 같은 방법)", () => {
  it('그대로 두고 새로 더 걸기 + 새 줄이 닿지 않은 결과 모름: 이번 내용으로 가려 보라고, 다시 걸 때는 같은 방법으로', async () => {
    const s = useList();
    s.add('1', { Title: EXAM });
    const A = s.sender();
    // 새 줄 POST가 닿기 전에 끊기고 다시 읽기도 실패
    const orig = s.fetch;
    let cut = 1;
    global.fetch = (async (u: unknown, init: RequestInit) => {
      if (cut > 0 && (init.method || 'GET').toUpperCase() === 'POST' && !/\/items\/\w+/.test(String(u))) {
        cut--;
        s.failList = 1;
        throw new TypeError('Failed to fetch');
      }
      return orig(u, init);
    }) as unknown as typeof fetch;
    const r1 = await press(A, [], { personal: 'morning', replaceOld: false });
    expect(r1.text).toContain('(그대로 두고 새로 더 걸기라 이전 예약도 ‘예약 중’으로 남아 있으니 내용으로 가려 보세요)');
    expect(r1.text).toContain('없으면 그 뒤 같은 ‘그대로 두고 새로 더 걸기’로 다시 걸어 주세요(‘지우고 새로 걸기’는 남겨 둔 이전 예약까지 지움).');
    expect(r1.text).not.toContain("'확인 필요'로 남");
    expect(r1.text).not.toContain('새 예약(예약 중)이 있는지');
    // 옛 줄은 그대로 '예약 중'(잡지 않음)
    expect(rowsOf(s)).toEqual([expect.objectContaining({ Sent: false, Message: '<p>옛 안내</p>' })]);
    expect(A.unsureOn(DAY, Date.now())).toEqual([expect.objectContaining({ to: 'a@x', how: 'morning', keep: true })]);
    // 같은 화면에서 바로 다시(15분 안): 건너뛰고 같은 방법 안내
    global.fetch = s.fetch as unknown as typeof fetch;
    const r2 = await press(A, [], { personal: 'morning', replaceOld: false });
    expect(r2.text).toContain('이번 내용인 줄이 있으면 다시 걸지 않아도 됩니다(그대로 두고 새로 더 걸기라');
    expect(r2.text).toMatch(/없으면 \d\d:\d\d이 지난 뒤 같은 ‘그대로 두고 새로 더 걸기’로 다시 걸어 주세요/);
    expect(r2.text).not.toContain('없거나 내용을 고치려면');
    expect(rowsOf(s)).toHaveLength(1);
  });

  it('지우고 새로 걸기로 했던 곳은 예전처럼 지우고 새로 걸기로 안내(기억에 keep 없음)', async () => {
    const s = useList();
    s.add('1', { Title: EXAM });
    const A = s.sender();
    s.postLost = 1;
    await press(A, [], { personal: 'morning' });
    expect(A.unsureOn(DAY, Date.now())[0].keep).toBeUndefined();
    const r2 = await press(A, [], { personal: 'morning' });
    expect(r2.text).toMatch(/없거나 내용을 고치려면 \d\d:\d\d이 지난 뒤 ‘지우고 새로 걸기’로 다시 걸어 주세요\(그대로 두고 새로 더 걸기면 두 벌이 될 수 있음\)\./);
  });

  it('글 함수: 방법이 섞이면 두 문장으로, 확인 창은 시각 없이', () => {
    const t = selfSkipText(
      [
        { name: '가나', channel: false, how: 'morning' },
        { name: '다라', channel: false, how: 'morning', keep: true }
      ],
      '08:42',
      true
    );
    expect(t).toHaveLength(2);
    expect(t[0]).toContain('곳(가나)');
    expect(t[0]).toContain('‘지우고 새로 걸기’로 다시 걸어 주세요');
    expect(t[1]).toContain('곳(다라)');
    expect(t[1]).toContain('같은 ‘그대로 두고 새로 더 걸기’로 다시 걸어 주세요');
    const c = selfSkipText([{ name: '다라', channel: false, how: 'morning', keep: true }], undefined, false);
    expect(c[0]).toContain('내용으로 가려 보세요).');
    expect(c[0]).not.toMatch(/\d\d:\d\d/);
  });

  it('확인 창(ExamView)은 기억의 방법을 넘김', () => {
    expect(readSrc('components/ExamView.tsx')).toContain('...(u.keep ? { keep: true } : {})');
  });
});

// ---------------------------------------------------------------- R19U-3

describe("R19U-3 확인 창의 '확인하지 못한 곳' 줄에도 조건(받았어도 다시 보내라는 뜻이 아님)", () => {
  it('지금 보내기·채널 지금 게시', () => {
    const t = selfSkipText(
      [
        { name: '가나', channel: false, how: 'now' },
        { name: '채널 게시', channel: true, how: 'now' }
      ],
      undefined,
      false
    );
    expect(t[0]).toContain('받는 분께 받았는지 먼저 확인하고, 받지 못했으면 잠시 뒤 다시 보내 주세요.');
    expect(t[1]).toContain('채널과 아래 ‘📋 예약 확인·보낸 기록’을 확인하고, 올라가지 않았으면 잠시 뒤 다시 올려 주세요.');
    expect(t.join(' ')).not.toMatch(/확인하고 다시 (보내|올려) 주세요/);
  });
});

// ---------------------------------------------------------------- R19C-2

describe("R19C-2 수업 변경: 이번 엑셀에서 빠진 분의 알림 덜어 내기 실패도 '못 건 알림 다시 걸기'가 다시 함", () => {
  const D = '2026-12-10';
  const hr = (): string | undefined => undefined;
  const cov = (absent: string, sub: string, period: number): IChange[] => [
    { date: D, period, kind: 'cover', teacher: sub, other: absent, grade: 1, cls: 2 },
    { date: D, period, kind: 'out', teacher: absent, other: sub, grade: 1, cls: 2 }
  ];
  const mail: { [name: string]: string } = { 김철수: 'kim@x', 박하나: 'park@x', 임다상: 'lim@x', 이수진: 'lee@x' };
  const items = (changes: IChange[]): { notice: ReturnType<typeof buildNotices>[0]; email: string; dates: string[] }[] =>
    buildNotices(changes, hr)
      .filter((n) => n.roles.indexOf('changed') >= 0)
      .map((n) => ({ notice: n, email: mail[n.name], dates: Object.keys(n.byDate) }));
  const row = (id: string, f: Record<string, unknown>): ReturnType<typeof toQueued>[0] =>
    toQueued([{ id, fields: { Title: f.Title as string, NotifyDate: D, ToEmail: f.ToEmail as string, Message: f.Message as string, Sender: '최' } }])[0];
  /** 김철수 알림: 임다상 보강(이번 엑셀 출처) + 이수진 보강(다른 출처) 두 줄 */
  const kimRow = (): ReturnType<typeof toQueued>[0] => {
    const first = planReminders({ items: items(cov('이수진', '김철수', 5)), queued: [], sources: changeSources(cov('이수진', '김철수', 5)), sender: '최' });
    const kim0 = first.add.find((a) => a.email === 'kim@x')!;
    const merged = planReminders({
      items: items(cov('임다상', '김철수', 3)),
      queued: [row('1', { ...kim0.fields, ToEmail: 'kim@x' })],
      sources: changeSources(cov('임다상', '김철수', 3)),
      sender: '최'
    }).update.find((u) => u.email === 'kim@x')!;
    return row('1', { ...merged.fields, ToEmail: 'kim@x' });
  };
  const next = cov('임다상', '박하나', 3);

  it('처음 보내기: 빠진 분(김철수)의 알림은 덜어 내는 고치기(pruned)로 계획', () => {
    const p = planReminders({ items: items(next), queued: [kimRow()], sources: changeSources(next), sender: '최', prune: { dates: [D], protect: [] } });
    const kim = p.update.find((u) => u.email === 'kim@x')!;
    expect(kim.pruned).toBe(true);
    expect(String(kim.fields.Message)).not.toContain('임다상');
    expect(String(kim.fields.Message)).toContain('이수진');
  });

  it("그사이 다른 화면이 바꿔(UPDATE_CHANGED) 실패 → 다시 걸기 대상, 다시 걸기(only)가 새로 읽은 알림에서 다시 덜어 냄", () => {
    const f = pruneFailCause(new GraphError(412, UPDATE_CHANGED_MSG));
    // 20회차(R20U-1): 까닭은 짧게, 할 일('못 건 알림 다시 걸기')은 결과 글(pruneFailText)이 한 번만 붙임
    expect(f).toEqual({ cause: PRUNE_CHANGED_SHORT, retry: true });
    // 다른 화면이 내용을 바꾼 뒤(판이 바뀜)의 알림을 다시 읽음: 이번 엑셀 출처 줄은 아직 있음
    const again = kimRow();
    again.etag = '"{x},9"';
    const p = planReminders({ items: [], queued: [again], sources: changeSources(next), sender: '최', prune: { dates: [D], protect: [], only: [remindKey('KIM@x', D)] } });
    expect(p.update).toHaveLength(1);
    expect(p.update[0]).toMatchObject({ id: '1', email: 'kim@x', pruned: true });
    expect(String(p.update[0].fields.Message)).not.toContain('임다상');
  });

  it('다시 걸기의 덜어 내기는 실패한 알림만(다른 분 알림은 건드리지 않음)', () => {
    const lee = { ...kimRow(), id: '2', email: 'lee2@x' };
    const p = planReminders({ items: [], queued: [kimRow(), lee], sources: changeSources(next), sender: '최', prune: { dates: [D], protect: [], only: [remindKey('kim@x', D)] } });
    expect(p.update.map((u) => u.id)).toEqual(['1']);
    const all = planReminders({ items: [], queued: [kimRow(), lee], sources: changeSources(next), sender: '최', prune: { dates: [D], protect: [] } });
    expect(all.update.map((u) => u.id).sort()).toEqual(['1', '2']);
  });

  it('그사이 보낸 알림(UPDATE_SENT)은 다시 걸기 대상이 아니고, 단추가 아니라 직접 알리라고 함', () => {
    const f = pruneFailCause(new GraphError(412, UPDATE_SENT_MSG));
    expect(f.retry).toBe(false);
    expect(f.cause).toBe(PRUNE_SENT_MSG.replace(/\.$/, ''));
    expect(f.cause).not.toContain('못 건 알림 다시 걸기');
    expect(pruneFailCause(new GraphError(502, 'x'))).toEqual({ cause: '오류 502', retry: true });
  });

  it('화면: 덜어 내기 실패를 열쇠로 모아 다시 걸기 링크·다시 걸기에 넘김(받는 분 목록이 비어도)', () => {
    const v = readSrc('components/ClassChangeView.tsx');
    expect(v).toContain('const f = pruneFailCause(e);');
    expect(v).toContain('const key = remindKey(u.email, u.date);');
    expect(v).toContain('if (f.retry) pruneRetry.push(key);');
    expect(v).toContain('pruneRetry: pruneRetry.length ? pruneRetry : undefined');
    expect(v).toContain('{(remindResult.retry || remindResult.pruneRetry) && phase === \'done\' && (');
    expect(v).toContain('await saveReminders(list, new Date(), pruneAll, pruneAll ? undefined : pruneOnly, carry);');
    expect(v).toContain('...(prune ? {} : { only: pruneOnly })');
    // 덜어 내기 실패는 받는 분 다시 걸기 목록(badEmails)에 넣지 않음
    const i = v.indexOf('if (u.pruned) {');
    expect(i).toBeGreaterThan(0);
    expect(v.slice(i, v.indexOf('} else note(u.name, u.email, u.date, e);', i))).not.toContain('badEmails');
  });
});
