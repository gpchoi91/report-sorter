/**
 * @jest-environment jsdom
 */
/**
 * 16회차 g1 시험(예약 알림을 잃거나 두 번 보내지 않게, 우리 반·연수 저장이 자료를 잃지 않게. 가짜 목록·가짜 fetch·가짜 드라이브만 씀.
 * 실제 학교 시스템에는 보내지 않는다. 이름·메일은 지어낸 값)
 *  R16C-1·R16F-1  두 화면이 거의 같이 눌러 확인 창이 둘 다 떠 있을 때: 늦게 확인한 화면은 다시 읽어 다시 세고(recheckDay),
 *                 잡을 옛 예약이 없어졌으면 그사이 새 줄이 생겼는지 보고(gone), 지금 보내기가 대신한 옛 예약은 '보냄'으로 남겨 한 번만 간다
 *  R16C-2         결과 모르는 잡기 뒤 다시 읽기도 실패: 늦게 들어간 잡기도 되돌려 보고, 못 되돌리면 '확인 필요'(이 화면 것은 바쁨으로 안 셈)
 *  R16C-3         우리 반 학생 정보·동아리·연수 제출 기록·설정 JSON 저장: 저절로 다시 보내지 않고 결과 모름·412면 다시 읽어 내 것이면 성공
 *  R16C-5·R16F-2  15분 판정은 서버 시각으로, 모든 경로가 freshClaim 하나로
 *  R16C-8         결과 모름 뒤 다시 적용할 때 '이미 됨'은 '다른 화면에서 이미'로 알리지 않음
 *  R16U-1·2·3·5·6, R16F-7 화면 글
 */
// exceljs 가 쓰는 uuid 는 ESM 이라 jest 에서 못 읽는다 → 가짜로 대체(myClassEdge.test.ts와 같음)
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));

import * as fs from 'fs';
import * as path from 'path';
import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { TextDecoder as TD, TextEncoder as TE } from 'util';
import { CLAIM_FRESH_MIN, CLAIM_MARK, claimFreeAt, claimUntilLabel, freshClaim } from '../services/dutyRemind';
import { ExamSender, IExamItem, examBusy, madeNewRow, recheckDay, replaceOldRows } from '../services/examSend';
import { Graph, GraphError, ICallOpts, clockSkewOf, serverNowOf } from '../services/graph';
import { IRemindLogRow, logCounts, logStatus, logTabOf, recheckCancel, resendPlan, todayCountsText } from '../services/remindLog';
import { notRemovedGroups, shortCause } from '../services/remindQueue';
import { PUT_CONFLICT, putIfSame, sameJsonContent } from '../services/guardedPut';
import { saveDetail } from '../services/myClassStore';
import { writeJsonIf } from '../services/store';
import { CircularStore, ICircular, ICircularState } from '../services/circular';
import { TrainingStore } from '../services/training';
import { offDayCancelNote, offDayGoneNote } from './DutyView';
import { notRemovedText } from './ClassChangeView';
import { RemindLog, busyText, lockedTitle } from './RemindLog';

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

const realFetch = global.fetch;
const useList = (): LateList => {
  const s = new LateList();
  global.fetch = s.fetch as unknown as typeof fetch;
  return s;
};
afterAll(() => {
  global.fetch = realFetch;
});


const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;
const DAY = '2026-12-17';
const EXAM = `감독|${DAY}|a@x`;
const CH = `감독채널|${DAY}`;
const CH_TO = 'channel|team|chan';
const newRow = (title: string, to: string, msg: string): Record<string, unknown> => ({ Title: title, NotifyDate: DAY, ToEmail: to, Message: msg, Sent: false, Sender: '담당' });
const unsentTo = (s: LateList, to: string): Record<string, unknown>[] =>
  Object.keys(s.items)
    .map((k) => s.items[k].fields)
    .filter((f) => f.ToEmail === to && !f.Sent);

// ---------------------------------------------------------------- R16C-1·R16F-1

describe('R16C-1·R16F-1 두 화면이 확인 창을 함께 띄운 뒤 A가 먼저 끝내면 B는 같은 분·채널에 또 보내거나 걸지 않는다', () => {
  /** ExamView '보내기' 뒤 흐름: 다시 읽어 다시 세고(recheckDay), 그 분의 옛 예약을 바꾼다(gone 검사 포함) */
  const screenB = async (
    B: ExamSender,
    first: IExamItem[],
    to: string,
    actB: () => Promise<void>,
    done: 'delete' | 'sent'
  ): Promise<ReturnType<typeof replaceOldRows>> => {
    const firstOld = first.filter((x) => !x.sent);
    const re = await recheckDay(B, DAY, first, firstOld, new Date());
    expect(re.busy.mail(to)).toBe(false);
    const rows = re.old.filter((x) => x.to.toLowerCase() === to);
    const otherMade = async (x: IExamItem): Promise<boolean> => madeNewRow(await B.itemsOn(DAY), re.knownIds, x.title, x.to);
    return replaceOldRows(B, rows, actB, done, new Date(), undefined, otherMade);
  };

  it('바꿔 걸기(아침 예약): A가 옛 예약을 지우고 새로 건 뒤 B가 확인하면 새 예약은 한 벌(B 것이 A 것을 바꿈)', async () => {
    const s = useList();
    s.add('1', { Title: EXAM, ToEmail: 'a@x' });
    const A = new ExamSender(s.graph(), { siteUrl: 'x' } as never);
    const B = new ExamSender(s.graph(), { siteUrl: 'x' } as never);
    const firstA = await A.itemsOn(DAY);
    const firstB = await B.itemsOn(DAY);
    // A가 먼저 '보내기'를 눌러 끝냄
    const ra = await replaceOldRows(A, firstA, () => A.add(newRow(EXAM, 'a@x', '<p>A</p>') as never, '08:00'), 'delete');
    expect(ra.ok).toBe(true);
    // B가 그 뒤 확인 창에서 '보내기'
    const rb = await screenB(B, firstB, 'a@x', () => B.add(newRow(EXAM, 'a@x', '<p>B</p>') as never, '08:00'), 'delete');
    expect(rb.ok).toBe(true);
    expect(unsentTo(s, 'a@x')).toHaveLength(1);
  });

  it('고친 부분이 없으면(확인 창 전에 읽은 옛 예약만 쓰고 gone도 안 봄) 새 예약이 두 벌이 된다(이 시험이 고침을 잡는지 확인)', async () => {
    const s = useList();
    s.add('1', { Title: EXAM, ToEmail: 'a@x' });
    const A = new ExamSender(s.graph(), { siteUrl: 'x' } as never);
    const B = new ExamSender(s.graph(), { siteUrl: 'x' } as never);
    const firstA = await A.itemsOn(DAY);
    const firstB = await B.itemsOn(DAY);
    await replaceOldRows(A, firstA, () => A.add(newRow(EXAM, 'a@x', '<p>A</p>') as never, '08:00'), 'delete');
    await replaceOldRows(B, firstB, () => B.add(newRow(EXAM, 'a@x', '<p>B</p>') as never, '08:00'), 'delete');
    expect(unsentTo(s, 'a@x')).toHaveLength(2);
  });

  it('다시 읽지 않아도 gone 검사만으로: 잡을 옛 예약이 없어졌고 그사이 새 줄이 생겼으면 하지 않음(otherNew)', async () => {
    const s = useList();
    s.add('1', { Title: EXAM, ToEmail: 'a@x' });
    const A = new ExamSender(s.graph(), { siteUrl: 'x' } as never);
    const B = new ExamSender(s.graph(), { siteUrl: 'x' } as never);
    const firstA = await A.itemsOn(DAY);
    const firstB = await B.itemsOn(DAY);
    await replaceOldRows(A, firstA, () => A.add(newRow(EXAM, 'a@x', '<p>A</p>') as never, '08:00'), 'delete');
    const actB = jest.fn(async () => undefined);
    const known = firstB.map((x) => x.id);
    const rb = await replaceOldRows(B, firstB, actB, 'delete', new Date(), undefined, async (x) => madeNewRow(await B.itemsOn(DAY), known, x.title, x.to));
    expect(rb).toMatchObject({ ok: false, otherNew: 1 });
    expect(actB).not.toHaveBeenCalled();
    expect(unsentTo(s, 'a@x')).toHaveLength(1);
  });

  it('사용자가 기록에서 손으로 지운 경우(새 줄 없음)는 예전처럼 이어 간다', async () => {
    const s = useList();
    s.add('1', { Title: EXAM, ToEmail: 'a@x' });
    const B = new ExamSender(s.graph(), { siteUrl: 'x' } as never);
    const firstB = await B.itemsOn(DAY);
    delete s.items['1'];
    const actB = jest.fn(async () => B.add(newRow(EXAM, 'a@x', '<p>B</p>') as never, '08:00'));
    const rb = await screenB(B, firstB, 'a@x', actB, 'delete');
    expect(rb.ok).toBe(true);
    expect(actB).toHaveBeenCalledTimes(1);
    expect(unsentTo(s, 'a@x')).toHaveLength(1);
  });

  it("지금 보내기 + 바꿔 걸기: A가 대신한 옛 예약을 '보냄'으로 남기면 B는 보내지 않는다(채팅 한 번)", async () => {
    const s = useList();
    s.add('1', { Title: EXAM, ToEmail: 'a@x' });
    const A = new ExamSender(s.graph(), { siteUrl: 'x' } as never);
    const B = new ExamSender(s.graph(), { siteUrl: 'x' } as never);
    const firstA = await A.itemsOn(DAY);
    const firstB = await B.itemsOn(DAY);
    let chats = 0;
    // ExamView: 바꿔 걸기라도 지금 보낸 분의 옛 예약은 'sent'(R16F-1)
    await replaceOldRows(A, firstA, async () => {
      chats++;
    }, 'sent');
    const rb = await screenB(B, firstB, 'a@x', async () => {
      chats++;
    }, 'sent');
    expect(rb.raced).toBe(1);
    expect(chats).toBe(1);
    expect(s.items['1'].fields).toMatchObject({ Sent: true, SendError: '' });
  });

  it("고친 부분이 없으면(지금 보내기도 옛 예약을 지움) B가 한 번 더 보낸다(이 시험이 고침을 잡는지 확인)", async () => {
    const s = useList();
    s.add('1', { Title: EXAM, ToEmail: 'a@x' });
    const A = new ExamSender(s.graph(), { siteUrl: 'x' } as never);
    const B = new ExamSender(s.graph(), { siteUrl: 'x' } as never);
    const firstA = await A.itemsOn(DAY);
    const firstB = await B.itemsOn(DAY);
    let chats = 0;
    await replaceOldRows(A, firstA, async () => {
      chats++;
    }, 'delete');
    await screenB(B, firstB, 'a@x', async () => {
      chats++;
    }, 'sent');
    expect(chats).toBe(2);
  });

  it('채널: 지금 게시 + 바꿔 걸기도 같은 틀(게시 한 번)', async () => {
    const s = useList();
    s.add('1', { Title: CH, ToEmail: CH_TO });
    const A = new ExamSender(s.graph(), { siteUrl: 'x' } as never);
    const B = new ExamSender(s.graph(), { siteUrl: 'x' } as never);
    const firstA = await A.itemsOn(DAY);
    const firstB = await B.itemsOn(DAY);
    let posts = 0;
    await replaceOldRows(A, firstA.filter((x) => x.channel), async () => {
      posts++;
    }, 'sent');
    const re = await recheckDay(B, DAY, firstB, firstB.filter((x) => !x.sent), new Date());
    const rb = await replaceOldRows(B, re.old.filter((x) => x.channel), async () => {
      posts++;
    }, 'sent', new Date(), undefined, async (x) =>
      madeNewRow(await B.itemsOn(DAY), re.knownIds, x.title, x.to)
    );
    expect(rb.raced).toBe(1);
    expect(posts).toBe(1);
  });

  it('채널 아침 예약 바꿔 걸기: A가 끝낸 뒤 B → 채널 예약 한 벌', async () => {
    const s = useList();
    s.add('1', { Title: CH, ToEmail: CH_TO });
    const A = new ExamSender(s.graph(), { siteUrl: 'x' } as never);
    const B = new ExamSender(s.graph(), { siteUrl: 'x' } as never);
    const firstA = await A.itemsOn(DAY);
    const firstB = await B.itemsOn(DAY);
    await replaceOldRows(A, firstA, () => A.add(newRow(CH, CH_TO, '<p>A</p>') as never, '08:00'), 'delete');
    const re = await recheckDay(B, DAY, firstB, firstB.filter((x) => !x.sent), new Date());
    await replaceOldRows(B, re.old.filter((x) => x.channel), () => B.add(newRow(CH, CH_TO, '<p>B</p>') as never, '08:00'), 'delete', new Date(), undefined, async (x) =>
      madeNewRow(await B.itemsOn(DAY), re.knownIds, x.title, x.to)
    );
    expect(unsentTo(s, CH_TO)).toHaveLength(1);
  });

  it('B가 다시 읽은 뒤, 잡기 전에 A가 끝내도: 잡을 줄이 없고 그 뒤 생긴 새 줄이 있어 하지 않음', async () => {
    const s = useList();
    s.add('1', { Title: EXAM, ToEmail: 'a@x' });
    const A = new ExamSender(s.graph(), { siteUrl: 'x' } as never);
    const B = new ExamSender(s.graph(), { siteUrl: 'x' } as never);
    const firstA = await A.itemsOn(DAY);
    const firstB = await B.itemsOn(DAY);
    const re = await recheckDay(B, DAY, firstB, firstB.filter((x) => !x.sent), new Date());
    await replaceOldRows(A, firstA, () => A.add(newRow(EXAM, 'a@x', '<p>A</p>') as never, '08:00'), 'delete');
    const actB = jest.fn(async () => B.add(newRow(EXAM, 'a@x', '<p>B</p>') as never, '08:00'));
    const rb = await replaceOldRows(B, re.old, actB, 'delete', new Date(), undefined, async (x) => madeNewRow(await B.itemsOn(DAY), re.knownIds, x.title, x.to));
    expect(rb.otherNew).toBe(1);
    expect(actB).not.toHaveBeenCalled();
    expect(unsentTo(s, 'a@x')).toHaveLength(1);
  });

  it('gone 검사가 목록을 읽지 못하면 새 일을 하지 않는다(두 번 가지 않게)', async () => {
    const s = useList();
    s.add('1', { Title: EXAM, ToEmail: 'a@x' });
    const B = new ExamSender(s.graph(), { siteUrl: 'x' } as never);
    const firstB = await B.itemsOn(DAY);
    delete s.items['1'];
    const actB = jest.fn(async () => undefined);
    const rb = await replaceOldRows(B, firstB, actB, 'delete', new Date(), undefined, async () => {
      throw new GraphError(0, 'network', 'network');
    });
    expect(rb.ok).toBe(false);
    expect(rb.error).toBeDefined();
    expect(actB).not.toHaveBeenCalled();
  });

  it('ExamView: 보내기 뒤 recheckDay로 다시 세고, 사람·채널 모두 gone 검사를 넘기며, 지금 보내기가 대신한 옛 예약은 sent', () => {
    const v = readSrc('components/ExamView.tsx');
    expect(v).toContain('re = await recheckDay(sender, date, dayItems, old, serverNowOf(graph));');
    expect(v).toContain("replaceOld && (personal === 'morning' || mine) ? 'delete' : 'sent'");
    expect(v).toContain("replaceOld && chWhen === 'morning' ? 'delete' : 'sent', new Date(), chVerify, otherMade");
    expect((v.match(/otherMade\n?\s*\)/g) || []).length + (v.match(/, otherMade\)/g) || []).length).toBeGreaterThanOrEqual(2);
    // 다시 읽기에 실패하면 아무것도 보내거나 걸지 않는다
    const i = v.indexOf('re = await recheckDay(');
    expect(v.slice(i, i + 600)).toContain('return;');
  });
});

// ---------------------------------------------------------------- R16C-2

describe('R16C-2 결과 모르는 잡기 뒤 다시 읽기도 실패: 늦게 들어간 잡기도 되돌려 보고 사실대로 센다', () => {
  /** 잡기 PATCH는 들어간 뒤 504, 그 줄의 다음 GET 하나는 연결 끊김(fails번) */
  const setup = (fails: number): { s: LateList; e: ExamSender } => {
    const s = useList();
    s.add('1', { Title: EXAM, ToEmail: 'a@x' });
    s.fault({ when: 'after', how: 504, id: '1' });
    const e = new ExamSender(s.graph({ maxRetry: 0 } as never), { siteUrl: 'x' } as never);
    let left = fails;
    let patched = false;
    const orig = s.fetch;
    global.fetch = (async (u: unknown, init: RequestInit) => {
      const m = (init.method || 'GET').toUpperCase();
      if (m === 'PATCH') patched = true;
      if (m === 'GET' && patched && /items\/1\?/.test(String(u)) && left > 0) {
        left--;
        throw new TypeError('Failed to fetch');
      }
      return orig(u, init);
    }) as unknown as typeof fetch;
    return { s, e };
  };

  it('되돌리기로 옛 예약이 원래대로(흐름이 그대로 보냄), 새 일은 하지 않음', async () => {
    const { s, e } = setup(1);
    const x = (await e.itemsOn(DAY))[0];
    const act = jest.fn(async () => undefined);
    const r = await replaceOldRows(e, [x], act, 'delete');
    expect(r.ok).toBe(false);
    expect(r.error).toBeDefined();
    expect(r.unreleased).toBe(0);
    expect(act).not.toHaveBeenCalled();
    expect(s.items['1'].fields).toMatchObject({ Sent: false, SendError: '' });
    expect(e.ownClaims()).toEqual([]);
  });

  it("되돌리기도 못 하면 unreleased(화면은 '확인 필요'), 이 화면이 잡은 줄은 다음 보내기에서 '다른 화면'으로 세지 않는다", async () => {
    const { s, e } = setup(10);
    const x = (await e.itemsOn(DAY))[0];
    const r = await replaceOldRows(e, [x], async () => undefined, 'delete');
    expect(r.unreleased).toBe(1);
    expect(s.items['1'].fields.SendError).toBe(CLAIM_MARK);
    expect(e.ownClaims()).toEqual(['1']);
    global.fetch = s.fetch as unknown as typeof fetch;
    const day = await e.itemsOn(DAY);
    expect(examBusy(day, new Date()).mail('a@x')).toBe(true);
    expect(examBusy(day, new Date(), e.ownClaims()).mail('a@x')).toBe(false);
  });

  it('화면 글: 채널 게시를 못 했을 때 되돌리지 못한 옛 예약을 "그대로 두었습니다"라고 하지 않는다', () => {
    const v = readSrc('components/ExamView.tsx');
    expect(v).toContain("res.unreleased ? \"채널의 이전 예약은 되돌렸는지 확인하지 못했습니다(아래 '확인 필요' 안내).\"");
    expect(v).toContain('keptOld += rows.length - res.unreleased;');
  });
});

// ---------------------------------------------------------------- R16C-3

/** 파일 하나(판 eTag)인 가짜 드라이브. replaceContent를 어떻게 실패시킬지 정한다 */
class DriveFake {
  public ver = 1;
  public data: ArrayBuffer;
  public mode: ('ok' | 'after' | 'before' | 'other')[] = [];
  public puts: { ifMatch?: string; opts?: ICallOpts }[] = [];
  public failGet = 0;
  public other: ArrayBuffer;
  constructor(init: ArrayBuffer, other?: ArrayBuffer) {
    this.data = init;
    this.other = other || new TextEncoder().encode('{"other":true}').buffer;
  }
  public etag = (): string => `"{aa11bb22-0000-4000-8000-000000000001},${this.ver}"`;
  public meta = (): { id: string; eTag: string; name: string } => ({ id: 'f1', eTag: this.etag(), name: 'x' });
  private get = (): void => {
    if (this.failGet > 0) {
      this.failGet--;
      throw new GraphError(0, 'network', 'network');
    }
  };
  public call = async (m: string, p: string, body?: ArrayBuffer, h?: Record<string, string>, _s?: unknown, _r?: unknown, opts?: ICallOpts): Promise<unknown> => {
    if (m === 'PUT') return this.put(body!, h && h['If-Match'], opts);
    this.get();
    if (m !== 'GET') return undefined;
    return /\/content$/.test(p) ? this.copy() : this.meta();
  };
  /** writeJsonIf는 replaceContent로 쓴다(저절로 다시 보내기는 진짜 Graph 안의 일이라 여기서는 마지막 결과만) */
  public replaceContent = async (_d: string, _i: string, data: ArrayBuffer, ifMatch?: string, opts?: ICallOpts): Promise<unknown> => this.put(data, ifMatch, opts);
  private put(data: ArrayBuffer, ifMatch?: string, opts?: ICallOpts): unknown {
    this.puts.push({ ifMatch, opts });
    const mode = this.mode.shift() || 'ok';
    if (mode === 'before') throw new GraphError(504, 'Gateway Timeout');
    if (mode === 'other') {
      this.data = this.other;
      this.ver++;
    }
    if (ifMatch && ifMatch !== this.etag()) throw new GraphError(412, 'Precondition Failed');
    this.data = data;
    this.ver++;
    if (mode === 'after') throw new GraphError(502, 'Bad Gateway');
    return this.meta();
  }
  /** 이 시험 창(realm)의 ArrayBuffer로 돌려준다(util TextEncoder가 만든 것은 instanceof ArrayBuffer가 거짓) */
  private copy(): ArrayBuffer {
    const out = new ArrayBuffer(this.data.byteLength);
    new Uint8Array(out).set(new Uint8Array(this.data));
    return out;
  }
  public childAt = async (): Promise<unknown> => this.meta();
  public graph(): Graph {
    return this as unknown as Graph;
  }
}
const jbuf = (o: unknown): ArrayBuffer => new TextEncoder().encode(JSON.stringify(o)).buffer;

describe('R16C-3 판을 건 파일 저장(putIfSame): 들어간 내 저장을 "그사이 다른 곳이 고침"으로 보지 않고, 남의 저장은 덮지 않는다', () => {
  const mine = { a: 1 };
  const same = (b: ArrayBuffer): boolean => sameJsonContent(b, mine);
  it('들어간 뒤 502: 다시 읽어 내 내용이면 성공(다시 보내지 않음, noRetry)', async () => {
    const f = new DriveFake(jbuf({ a: 0 }));
    f.mode = ['after'];
    const r = await putIfSame(f.graph(), 'd', 'f1', jbuf(mine), f.etag(), same);
    expect(r).toMatchObject({ id: 'f1' });
    expect(f.puts).toHaveLength(1);
    expect(f.puts[0].opts).toMatchObject({ noRetry: true });
  });
  it('닿기 전 504: 판이 그대로라 같은 판으로 한 번 더', async () => {
    const f = new DriveFake(jbuf({ a: 0 }));
    const tag = f.etag();
    f.mode = ['before'];
    const r = await putIfSame(f.graph(), 'd', 'f1', jbuf(mine), tag, same);
    expect(r).not.toBe(PUT_CONFLICT);
    expect(f.puts.map((x) => x.ifMatch)).toEqual([tag, tag]);
    expect(sameJsonContent(f.data, mine)).toBe(true);
  });
  it('412이고 내용이 남의 것: PUT_CONFLICT(덮지 않음)', async () => {
    const f = new DriveFake(jbuf({ a: 0 }));
    f.mode = ['other'];
    expect(await putIfSame(f.graph(), 'd', 'f1', jbuf(mine), f.etag(), same)).toBe(PUT_CONFLICT);
    expect(sameJsonContent(f.data, { other: true })).toBe(true);
  });
  it('결과 모름 뒤 다시 읽기도 실패: 그 오류를 그대로(충돌로 단정하지 않음)', async () => {
    const f = new DriveFake(jbuf({ a: 0 }));
    f.mode = ['after'];
    f.failGet = 5;
    await expect(putIfSame(f.graph(), 'd', 'f1', jbuf(mine), f.etag(), same)).rejects.toMatchObject({ status: 502 });
  });
  it('결과 모름 뒤 다시 읽은 항목에 판이 없으면 판정하지 않고 그 오류(충돌로 단정하지 않음)', async () => {
    const f = new DriveFake(jbuf({ a: 0 }));
    f.mode = ['before'];
    const tag = f.etag();
    f.meta = (): { id: string; eTag: string; name: string } => ({ id: 'f1', name: 'x' } as never);
    await expect(putIfSame(f.graph(), 'd', 'f1', jbuf(mine), tag, same)).rejects.toMatchObject({ status: 504 });
    expect(f.puts).toHaveLength(1);
  });
  it('결과 모름만 이어지면 그 오류', async () => {
    const f = new DriveFake(jbuf({ a: 0 }));
    f.mode = ['before', 'before', 'before'];
    await expect(putIfSame(f.graph(), 'd', 'f1', jbuf(mine), f.etag(), same)).rejects.toMatchObject({ status: 504 });
  });

  it("우리 반 학생 정보 저장(saveDetail): 들어간 뒤 502여도 '그사이 다른 곳에서 고쳤습니다'가 아님", async () => {
    const f = new DriveFake(new ArrayBuffer(4));
    f.mode = ['after'];
    const base = f.meta();
    const out = await saveDetail(f.graph(), { driveId: 'd', folderId: 'F' }, 2026, 1, 1, [], [], base as never);
    expect(out).toMatchObject({ id: 'f1' });
    expect(f.puts[0].opts).toMatchObject({ noRetry: true });
  });
  it('saveDetail: 정말 다른 곳이 고쳤으면 예전 안내', async () => {
    const f = new DriveFake(new ArrayBuffer(4));
    f.mode = ['other'];
    await expect(saveDetail(f.graph(), { driveId: 'd', folderId: 'F' }, 2026, 1, 1, [], [], f.meta() as never)).rejects.toThrow('그사이 다른 곳에서 학생 정보 파일을 고쳤습니다');
  });
  it('동아리 파일(writeGuarded)도 같은 틀', () => {
    const v = readSrc('services/myClassStore.ts');
    const i = v.indexOf('async function writeGuarded(');
    expect(v.slice(i, i + 700)).toContain('putIfSame(graph, loc.driveId, base.id, buf, base.eTag, (now) => sameBookContent(now, buf))');
  });

  it('연수 제출 기록(putJsonIfSame): 들어간 뒤 502여도 true(확인·다시 판정 파일을 이어서 씀), 남의 저장이면 false', async () => {
    const sub = { email: 't1@x', files: [{ id: 'a', name: '새.pdf' }] };
    const f = new DriveFake(jbuf({ email: 't1@x', files: [{ id: 'a', name: '옛.pdf' }] }));
    f.mode = ['after'];
    const st = new TrainingStore(f.graph(), { driveId: 'd', folderId: 'F' }, 'cd') as unknown as {
      putJsonIfSame: (it: unknown, rel: string, obj: unknown) => Promise<boolean>;
    };
    expect(await st.putJsonIfSame(f.meta(), 'x/제출.json', sub)).toBe(true);
    const g = new DriveFake(jbuf({ email: 't1@x', files: [] }));
    g.mode = ['other'];
    const st2 = new TrainingStore(g.graph(), { driveId: 'd', folderId: 'F' }, 'cd') as unknown as typeof st;
    expect(await st2.putJsonIfSame(g.meta(), 'x/제출.json', sub)).toBe(false);
  });

  it('설정 JSON(writeJsonIf): 저절로 다시 보내기까지 모두 결과 모름이어도 들어갔으면 성공, 안 들어갔으면 그 오류', async () => {
    const f = new DriveFake(jbuf({ v: 1 }));
    f.mode = ['after'];
    const t = await writeJsonIf(f.graph(), { driveId: 'd', folderId: 'F' }, 'x.json', { v: 2 }, { itemId: 'f1', eTag: f.etag() });
    expect(t.itemId).toBe('f1');
    const g = new DriveFake(jbuf({ v: 1 }));
    g.mode = ['before'];
    await expect(writeJsonIf(g.graph(), { driveId: 'd', folderId: 'F' }, 'x.json', { v: 2 }, { itemId: 'f1', eTag: g.etag() })).rejects.toMatchObject({ status: 504 });
  });
});

// ---------------------------------------------------------------- R16C-5·R16F-2

describe('R16C-5·R16F-2 15분 판정은 서버 시각, 모든 경로가 freshClaim 하나', () => {
  const MIN = 60000;
  const fakeRes = (headers: Record<string, string>, body: unknown): Response =>
    ({
      ok: true,
      status: 200,
      statusText: '',
      headers: { get: (k: string) => (k === 'Content-Type' ? 'application/json' : headers[k] === undefined ? null : headers[k]) },
      json: async () => body,
      arrayBuffer: async () => new ArrayBuffer(0)
    } as unknown as Response);
  it('응답 Date 머리글로 서버 − PC 차이를 잰다', async () => {
    const g = new Graph({ getToken: async () => 't' });
    global.fetch = (async () => fakeRes({ Date: new Date(Date.now() + 20 * MIN).toUTCString() }, { value: [] })) as unknown as typeof fetch;
    await g.call('GET', '/me');
    expect(Math.abs((clockSkewOf(g) || 0) - 20 * MIN)).toBeLessThan(5000);
    expect(Math.abs(serverNowOf(g).getTime() - (Date.now() + 20 * MIN))).toBeLessThan(5000);
  });
  it('Date 머리글을 읽지 못해도 만든 줄의 고친 시각으로 잰다(GET 응답의 옛 시각으로는 재지 않음)', async () => {
    const g = new Graph({ getToken: async () => 't' });
    global.fetch = (async () => fakeRes({}, { id: '1', lastModifiedDateTime: new Date(Date.now() - 3 * 60 * MIN).toISOString() })) as unknown as typeof fetch;
    await g.call('GET', '/sites/s/lists/l/items/1');
    expect(clockSkewOf(g)).toBeUndefined();
    global.fetch = (async () => fakeRes({}, { id: '2', lastModifiedDateTime: new Date(Date.now() - 18 * MIN).toISOString() })) as unknown as typeof fetch;
    await g.call('POST', '/sites/s/lists/l/items', { fields: {} });
    expect(Math.abs((clockSkewOf(g) || 0) + 18 * MIN)).toBeLessThan(5000);
  });
  it('엉뚱한 값(반나절 넘게 차이)은 버리고, 차이를 모르면 PC 시계', () => {
    expect(serverNowOf({}).getTime()).toBeLessThanOrEqual(Date.now());
    expect(clockSkewOf({ clockSkewMs: NaN })).toBeUndefined();
  });

  const claimed = (changedAt?: number): IRemindLogRow =>
    ({ id: '1', title: EXAM, kind: 'exam', notifyDate: DAY, time: '07:30', to: 'a@x', channel: false, sent: true, failed: CLAIM_MARK, tries: 0, message: '', changedAt } as IRemindLogRow);
  it('PC 시계가 20분 빨라도 서버 시각으로 보면 방금 잡힌 줄은 바꾸는 중(감독 보내기·기록 모두)', () => {
    const server = new Date(2026, 11, 17, 8, 0);
    const pc = new Date(server.getTime() + 20 * MIN);
    const row = claimed(server.getTime() - MIN);
    expect(freshClaim(row, pc)).toBe(false);
    const g = { serverNow: (p: Date = new Date()) => new Date(p.getTime() - 20 * MIN) };
    expect(freshClaim(row, serverNowOf(g, pc))).toBe(true);
    expect(logStatus(row, serverNowOf(g, pc)).busy).toBe(true);
    expect(examBusy([{ ...row, etag: '"x"' } as unknown as IExamItem], serverNowOf(g, pc)).mail('a@x')).toBe(true);
  });
  it('고친 때를 모르는 잡힌 줄: 감독 보내기와 기록이 같게(바꾸는 중)', () => {
    const now = new Date(2026, 11, 17, 8, 0);
    const row = claimed(undefined);
    expect(examBusy([row as unknown as IExamItem], now).mail('a@x')).toBe(true);
    expect(logStatus(row, now).busy).toBe(true);
    expect(logTabOf(row, now)).toBe('busy');
  });
  it('RemindLog·관리 오늘 예약 알림·감독 확인 창이 서버 시각을 쓴다', () => {
    expect(readSrc('components/RemindLog.tsx')).toContain('const at0 = p.now ? p.now() : serverNowOf(graph);');
    expect(readSrc('services/remindLog.ts')).toContain('serverNowOf(this.graph)');
    const v = readSrc('components/ExamView.tsx');
    expect(v).toContain('examBusy(dayItems, serverNowOf(graph), sender.ownClaims())');
    expect(v).toContain('이 컴퓨터 시계가 Microsoft 서버 시각과 약');
  });
  it('freeAt·시각 글: 잡힌 때 + 15분, PC 시계로, 분은 올림', () => {
    const at = new Date(2026, 11, 17, 8, 27, 10).getTime();
    expect(claimFreeAt({ changedAt: at })).toBe(at + CLAIM_FRESH_MIN * MIN);
    expect(claimUntilLabel(at + CLAIM_FRESH_MIN * MIN)).toBe('08:43');
    expect(claimUntilLabel(at + CLAIM_FRESH_MIN * MIN, -2 * MIN)).toBe('08:45');
    const now = new Date(2026, 11, 17, 8, 30);
    expect(examBusy([claimed(at) as unknown as IExamItem], now).freeAt).toBe(at + CLAIM_FRESH_MIN * MIN);
  });
});

// ---------------------------------------------------------------- R16C-8

describe("R16C-8 결과 모름 뒤 다시 적용할 때 '이미 됨'을 '다른 화면에서 이미'로 알리지 않는다", () => {
  /** 판(eTag) 하나인 회람 파일: 첫 PUT은 들어간 뒤 502, 그 뒤 다른 화면이 다른 칸(다시 알림)을 바꿈 */
  it('patch는 다시 적용할 때 afterUnknown = true를 넘긴다', async () => {
    let ver = 1;
    let data = JSON.stringify({ id: 'c1', title: '회람', closed: false, reminded: [] });
    let n = 0;
    const call = async (m: string, _p: string, body?: ArrayBuffer, h?: Record<string, string>): Promise<void> => {
      if (m !== 'PUT') return;
      if (h && h['If-Match'] !== `"v${ver}"`) throw new GraphError(412, 'Precondition Failed');
      data = new TextDecoder().decode(body);
      ver++;
      if (n++ === 0) {
        // 들어간 뒤 응답이 끊김. 그사이 다른 화면이 다른 칸을 바꿈
        const c = JSON.parse(data) as ICircular;
        data = JSON.stringify({ ...c, reminded: ['2026-12-17T00:00:00Z'] });
        ver++;
        throw new GraphError(502, 'Bad Gateway');
      }
    };
    const st = new CircularStore({ call } as unknown as Graph, { driveId: 'd', folderId: 'F' });
    const o = st as unknown as { item: unknown; reload: unknown };
    o.item = async () => ({ id: 'm', eTag: `"v${ver}"` });
    o.reload = async (): Promise<ICircularState> => ({ c: JSON.parse(data) as ICircular, receipts: [] });
    const seen: boolean[] = [];
    let already = false;
    await st.patch('c1', (c, again) => {
      seen.push(again);
      if (c.closed) {
        already = !again;
        return undefined;
      }
      return { ...c, closed: true };
    });
    expect(seen).toEqual([false, true]);
    expect(already).toBe(false);
    expect((JSON.parse(data) as ICircular).closed).toBe(true);
  });
  it('회람 마감·대상 제외 화면은 다시 적용일 때 already를 세우지 않는다', () => {
    const v = readSrc('components/CircularView.tsx');
    expect(v).toContain('already = !again;');
    expect(v).toContain('if (!next) already = !again;');
  });
});

// ---------------------------------------------------------------- R16U-1·2·3, R16F-7

describe("R16U-1·2·3 '다른 화면이 바꾸는 중' 줄", () => {
  const now = new Date(2026, 11, 17, 8, 30);
  const busyRow = (id: string, changedAt: number | undefined = now.getTime() - 60000): IRemindLogRow =>
    ({ id, title: `감독|${DAY}|${id}@x`, kind: 'exam', notifyDate: DAY, time: '07:30', to: `${id}@x`, channel: false, sent: true, failed: CLAIM_MARK, tries: 0, message: '', etag: `"${id}"`, changedAt } as IRemindLogRow);
  const stale = (id: string): IRemindLogRow => busyRow(id, now.getTime() - 3600000);

  it("거르기 칸: 바꾸는 중은 '확인 필요'와 따로 세고, '오늘 예약 알림'은 멈춤·⚠로 세지 않는다", () => {
    const c = logCounts([busyRow('a'), stale('b')], now);
    expect(c).toMatchObject({ busy: 1, unsure: 1, failed: 0 });
    const t = todayCountsText(c);
    expect(t).toContain('⚠ 앱이 바꾸다 멈춘 1건');
    expect(t).toContain('다른 화면이 바꾸는 중 1건(몇 분 뒤 다시 보기)');
    expect(todayCountsText(logCounts([busyRow('a')], now))).not.toContain('⚠');
  });
  it('다시 보내기 계획에서 바꾸는 중은 대상도 아니고 "멈춰 갔는지 모름" 수에도 없다', () => {
    const p = resendPlan([busyRow('a'), stale('b')], now);
    expect(p.targets).toHaveLength(0);
    expect(p.skipped.unsure).toBe(1);
  });
  it('설명 글: 언제까지인지 적고, 끝을 단정하지 않는다(보냄·지워짐·원래대로·확인 필요)', () => {
    const t = busyText({ changedAt: new Date(2026, 11, 17, 8, 27, 10).getTime() });
    expect(t).toBe("다른 화면이 이 예약을 바꾸는 중입니다(08:43까지). 끝나면 지워지거나 '보냄'으로 바뀌거나 원래대로 돌아오고, 그때까지 남아 있으면 '확인 필요'로 바뀝니다.");
    expect(busyText({})).not.toContain('까지)');
    expect(lockedTitle(busyRow('a'), now)).toContain('그동안은 고를 수 없습니다.');
    expect(lockedTitle(stale('b'), now)).toContain("'확인 필요' 줄은");
  });
  it('취소 직전 다시 읽었더니 그사이 잡힌 줄은 지우지 않는다', () => {
    const picked = [{ ...busyRow('a'), sent: true, failed: '실패 07:50' } as IRemindLogRow];
    const re = recheckCancel(picked, [busyRow('a')], true, now);
    expect(re).toMatchObject({ changed: 1, targets: [] });
    expect(recheckCancel(picked, [busyRow('a')], true).targets).toHaveLength(1);
  });

  describe('화면(시험 감독 기록, bulk)', () => {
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
    it("바꾸는 중 줄은 체크칸이 잠기고(잠긴 까닭 글), 빨간 ⚠ 대신 ⏳, '다른 화면이 바꾸는 중' 칸이 보인다. 15분 지난 줄은 고를 수 있다", async () => {
      const rows = [busyRow('a'), stale('b')];
      const store = { rowsOn: jest.fn(async () => rows), remove: jest.fn(), cancel: jest.fn(), resend: jest.fn() };
      root = createRoot(host);
      await act(async () => {
        root!.render(
          <RemindLog
            graph={{} as never}
            config={{} as never}
            what="감독 예약"
            feature="exam"
            match={() => true}
            date={DAY}
            setDate={() => undefined}
            teachers={[
              { name: '가나', email: 'a@x' },
              { name: '다라', email: 'b@x' }
            ]}
            canEdit
            bulk
            store={store}
            now={() => now}
          />
        );
      });
      await flush();
      const box = (l: string): HTMLInputElement => document.body.querySelector(`input[aria-label="${l}"]`) as HTMLInputElement;
      expect(box('가나 고르기').disabled).toBe(true);
      expect(box('다라 고르기').disabled).toBe(false);
      const body = document.body.textContent || '';
      expect(body).toContain('⏳ 다른 화면이 바꾸는 중');
      expect(body).not.toContain('⚠ 다른 화면이 바꾸는 중');
      expect(body).toContain('⚠ 확인 필요(바꾸다 멈춤)');
      expect(body).toContain("끝나면 지워지거나 '보냄'으로 바뀌거나 원래대로 돌아오고");
      const tabs = Array.prototype.slice.call(document.body.querySelectorAll('[role="group"] button')).map((b: HTMLElement) => b.textContent || '');
      expect(tabs.some((t: string) => t.indexOf('다른 화면이 바꾸는 중') >= 0)).toBe(true);
    });
  });

  it('감독 결과 글: 다시 해도 되는 시각, 그분·채널, 다른 화면이 새 안내를 건 곳', () => {
    const v = readSrc('components/ExamView.tsx');
    expect(v).toContain('그분·채널의 새 안내(예약 중·보냄)가 보입니다. ${busyUntilLabel(freeAt, clockSkewOf(graph))}이 지나도 없으면 다시 보내 주세요(그때부터는 건너뛰지 않습니다).');
    expect(v).toContain('확인 창을 보는 사이 다른 화면이 새 안내를 건 곳');
    expect(v).toContain('‘🔄 새로 고침’을 누른 뒤 남아 있으면 지워 주세요');
  });
});

// ---------------------------------------------------------------- R16U-5·6, R16F-7

describe('R16U-5 지우지 못한 알림 묶음 글', () => {
  const at = (n: string): string => `${n} 12월 16일(화)`;
  it('까닭은 가운뎃점으로(날짜 괄호와 겹치지 않음), 확인 못 한 까닭은 수 뒤에 한 번', () => {
    const t = notRemovedText([
      { who: at('가나'), why: 'changed' },
      { who: at('다라'), why: 'unread', err: shortCause(new GraphError(502, 'Bad Gateway')) },
      { who: at('마바'), why: 'unread', err: shortCause(new GraphError(502, 'Bad Gateway')) }
    ]);
    expect(t).toBe(
      '이번 엑셀에서 빠졌지만 지우지 못한 알림 1건(아직 갈 수 있음): 가나 12월 16일(화) · 그사이 바뀜. ' +
        '이번 엑셀에서 빠져 지우려 했지만 지웠는지 확인하지 못한 알림 2건(까닭: 오류 502): 다라 12월 16일(화), 마바 12월 16일(화). ' +
        '남아 있으면 위 ‘📬 예약된 당일 알림’에서 지워 주세요.'
    );
    expect(t).not.toContain(')(');
    expect(t).not.toContain('))');
  });
  it('shortCause: 상태 번호·연결 끊김·그 밖', () => {
    expect(shortCause(new GraphError(504, 'x'))).toBe('오류 504');
    expect(shortCause(new GraphError(0, 'x', 'timeout'))).toBe('연결이 끊겼거나 응답이 늦음');
    expect(shortCause(new Error('알 수 없는 문제입니다.'))).not.toMatch(/[.)]$/);
  });
  it('notRemovedGroups: 까닭은 따로', () => {
    expect(notRemovedGroups([{ who: '가', why: 'unread', err: '오류 502' }])).toEqual({ kept: 0, keptNames: '', unread: 1, unreadNames: '가', unreadCause: '오류 502' });
  });
  it('예약된 당일 알림 화면도 수와 까닭을 같은 모양으로', () => {
    const v = readSrc('components/RemindQueueView.tsx');
    expect(v).toContain('지우지 못한 알림 ${g.kept}건(아직 갈 수 있음)');
    expect(v).toContain('${unreadCauseText(g.unreadCause)}');
    expect(v).toContain("err: shortCause(e)");
  });
});

describe('R16U-6·R16F-7 당번 없는 날·수업 변경 글', () => {
  it('이미 간 당번 알림 이름은 10명까지', () => {
    const names = Array.from({ length: 13 }, (_, i) => `선생${i}`);
    const t = offDayGoneNote(names);
    expect(t).toContain('선생9 외 3명');
    expect(t).not.toContain('선생10');
  });
  it("확인하지 못한 취소는 '남아 있으면'", () => {
    expect(offDayCancelNote({ removed: 0, sent: 0, kept: 1, why: { unread: 1 } })).toContain('예약 현황에서 남아 있으면 취소해 주세요.');
  });
  it('확인 창을 보는 사이 보낸 알림도 이름과 함께 "이미 갔습니다… 따로 알려 주세요"로(다시 읽어서)', () => {
    const v = readSrc('components/DutyView.tsx');
    const i = v.indexOf('remindSentMeanwhile = r.sent;');
    expect(v.slice(i, i + 700)).toContain('goneNote = offDayGoneNote(offDayGone(await dayItems()).map(who));');
  });
  it('수업 변경 못 건 알림도 10건까지, 까닭은 짧게', () => {
    const v = readSrc('components/ClassChangeView.tsx');
    expect(v).toContain("못 건 알림 ${remindResult.failed.length}건: ${allNames(remindResult.failed, '건', 10)}");
    expect(v).toContain('failed.push(`${name} ${dateLabel(d)} · ${shortCause(e)}`);');
  });
});
