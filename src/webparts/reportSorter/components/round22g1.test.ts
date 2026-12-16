/**
 * 22회차 g1 시험(수업 변경 당일 알림, 7:20 뒤 고친 엑셀·다시 걸기의 이미 간 오늘 알림. 실제 학교 시스템에는 보내지 않는다. 이름·메일은 지어낸 값)
 *  R22C-1·R22U-1  확인 창 줄이 이번 채팅을 받는 분(다른 날 수업이 남음)에게도 맞는 글
 *  R22U-2         흐름이 보낸 오늘 알림과 앱이 조용히 적은 줄(앞 채팅으로 받음) 모두에 맞는 글(결과·확인 창·PRUNE_TODAY_SENT_MSG)
 *  R22F-1         7:20 뒤 고친 엑셀에 오늘 날짜가 아예 없으면 그날 이미 안내받은 분도 알림(표시는 하지 않음)
 *  R22C-2         이미 간 줄은 지우지 않고 빠진 줄에만 (취소) 표시(메시지 한 칸만 고침, 보냄 = 예 그대로라 흐름이 다시 보내지 않음)
 *  (참고)         목록을 읽은 뒤 멈춘 오류 막대에도 직접 알림 줄
 */
import * as fs from 'fs';
import * as path from 'path';
import {
  CANCEL_NOTE,
  IChange,
  buildNotices,
  cancelMarkedHtml,
  changeSources,
  dateLabel,
  planReminders,
  remindKey,
  sendConfirmText,
  staleReminders,
  QUIET_SENT_AT
} from '../services/classChange';
import { GraphError } from '../services/graph';
import { CLAIM_MARK } from '../services/dutyRemind';
import { htmlToText, isCancelledLine, noticeLines, uncancelled } from '../services/today';
import { IRemindCarry, PRUNE_TODAY_GONE_MSG, PRUNE_TODAY_SENT_MSG, RemindQueue, pruneFailText, remindCarry, sentTodayFail, toQueued, withCarry } from '../services/remindQueue';

const readSrc = (rel: string): string => fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter', rel), 'utf8');

const D = '2026-12-10';
const D2 = '2026-12-11';
const hr = (): string | undefined => undefined;
/** absent 결강 period교시를 sub가 보강(date 날) */
const cov = (absent: string, sub: string, period: number, date: string = D): IChange[] => [
  { date, period, kind: 'cover', teacher: sub, other: absent, grade: 1, cls: 2 },
  { date, period, kind: 'out', teacher: absent, other: sub, grade: 1, cls: 2 }
];
const mail: { [name: string]: string } = { 선생A: 'a@x', 선생B: 'b@x', 선생C: 'c@x', 선생D: 'd@x', 선생E: 'e@x' };
type Items = { notice: ReturnType<typeof buildNotices>[0]; email: string; dates: string[] }[];
/** 화면과 같이 당일 알림은 바뀐 분(보강)만, today부터 */
const items = (changes: IChange[], from: string = D): Items =>
  buildNotices(changes, hr)
    .filter((n) => n.roles.indexOf('changed') >= 0)
    .map((n) => ({ notice: n, email: mail[n.name], dates: Object.keys(n.byDate).filter((d) => d >= from) }));
type Q = ReturnType<typeof toQueued>[0];
type Raw = Parameters<typeof toQueued>[0][0];

/** who의 date 알림 줄(첫 엑셀 changes로 만든 내용)의 목록 모습. sent = 보냄 = 예, quietMark = 앱이 조용히 적은 줄 */
const rawRow = (id: string, who: string, changes: IChange[], date: string, sent: boolean, quietMark?: 'SentAt' | 'SendError'): Raw => {
  const p = planReminders({ items: items(changes), queued: [], sources: changeSources(changes), sender: '담당' });
  const a = p.add.find((x) => x.email === mail[who] && x.date === date)!;
  const f = a.fields as { Title: string; Message: string };
  return {
    id,
    eTag: `"{ab12cd34-0000-4000-8000-0000000000${id.padStart(2, '0')}},1"`,
    fields: {
      Title: f.Title,
      NotifyDate: date,
      ToEmail: mail[who],
      Message: f.Message,
      Sender: '담당',
      Sent: sent,
      ...(quietMark === 'SendError' ? { SendError: QUIET_SENT_AT, Tries: 1 } : {})
    }
  };
};
/** 7:20 뒤 화면이 읽는 모습(오늘 보낸 줄도 sent로) */
const read = (rows: Raw[]): Q[] => toQueued(rows, D, D);

/** 7:40 고친 엑셀로 화면과 같은 계획(quiet = 오늘, 덜어 내기 날짜 = 엑셀의 오늘부터, sentDates = 엑셀에 없는 quiet 날짜) */
const planAt740 = (changes: IChange[], queued: Q[], o: { noSentDates?: boolean } = {}): ReturnType<typeof planReminders> => {
  const dates = Array.from(new Set(changes.map((c) => c.date))).sort();
  return planReminders({
    items: items(changes),
    queued,
    sources: changeSources(changes),
    sender: '담당',
    quiet: [D],
    prune: { dates: dates.filter((d) => d >= D), protect: [], ...(o.noSentDates ? {} : { sentDates: [D].filter((d) => dates.indexOf(d) < 0) }) }
  });
};

// ---------------------------------------------------------------- R22C-1 / R22U-1 / R22U-2

describe('R22C-1·R22U-1 확인 창: 이번 채팅을 받는 분에게도 맞는 글', () => {
  it('오늘·내일 엑셀에서 선생A가 오늘은 빠지고 내일은 남음: 채팅 받는 분이어도 "이 채팅은 그분께 가지 않습니다"가 없고 사실대로', () => {
    const first = [...cov('선생C', '선생A', 3), ...cov('선생D', '선생A', 5, D2)];
    const fixed = [...cov('선생C', '선생B', 3), ...cov('선생D', '선생A', 5, D2)];
    const p = planAt740(fixed, read([rawRow('1', '선생A', first, D, true)]));
    expect(p.sentPruned.map((x) => [x.email, x.date])).toEqual([['a@x', D]]);
    // 선생A는 내일 변경 때문에 이번 채팅을 받음
    expect(items(fixed).map((x) => x.email)).toContain('a@x');
    const t = sendConfirmText({ n: 4, attach: false, remindCount: 1, already: 0, sentPruned: p.sentPruned, todaySkipped: true });
    expect(t).not.toContain('이 채팅은 그분께 가지 않습니다');
    expect(t).not.toContain('• 이번 엑셀에서 빠진');
    expect(t).toContain('• 오늘 수업이 이번 엑셀에서 빠진 1명(선생A)은 오늘 알림이나 앞서 보낸 채팅으로 그 수업을 이미 안내받아 직접 알려야 합니다(이번 채팅에는 빠진 수업이 적히지 않습니다).');
  });
});

describe('R22U-2 흐름이 보낸 줄과 앱이 조용히 적은 줄 모두에 맞는 글', () => {
  it("조용히 적은 줄(앞 채팅으로 받음)이 빠져도 결과·확인 창·까닭 글에 '오늘 아침 알림이 이미 간'이 없음", () => {
    const first = cov('선생C', '선생B', 3);
    const next = cov('선생C', '선생E', 3);
    for (const mark of ['SentAt', 'SendError'] as const) {
      const p = planAt740(next, read([rawRow('1', '선생B', first, D, true, mark)]));
      expect(p.sentPruned.map((x) => x.email)).toEqual(['b@x']);
      const f = p.sentPruned.map((x) => sentTodayFail(`${x.name} ${dateLabel(x.date)}`, remindKey(x.email, x.date), x.dayGone));
      const r = pruneFailText(f);
      const c = sendConfirmText({ n: 1, attach: false, remindCount: 0, already: 0, sentPruned: p.sentPruned, todaySkipped: true });
      for (const t of [r, c, f[0].cause, PRUNE_TODAY_SENT_MSG]) {
        expect(t).not.toContain('오늘 아침 알림이 이미 간');
        expect(t).not.toContain('오늘 아침 알림이 이미 가');
        expect(t).toContain('오늘 알림이나 앞서 보낸 채팅으로');
      }
      expect(r.indexOf('오늘 알림이나 앞서 보낸 채팅으로 빠진 수업을 이미 안내받은 1명(선생B 12월 10일(목)): 그분께 직접 알려 주세요.')).toBe(0);
    }
  });
});

// ---------------------------------------------------------------- R22F-1

describe('R22F-1 7:20 뒤 고친 엑셀에 오늘 날짜가 아예 없음', () => {
  /** 07:00: 오늘 선생C 결강 3교시를 선생A가, 내일 선생C 결강 4교시를 선생D가 보강 */
  const first = [...cov('선생C', '선생A', 3), ...cov('선생C', '선생D', 4, D2)];
  /** 07:40: 오늘 결강이 취소돼 내일 줄만 남음 */
  const fixed = cov('선생C', '선생D', 4, D2);

  /** 07:00 첫 엑셀이 함께 건 내일 선생D 알림(아직 안 감): 앞 엑셀이 오늘·내일을 함께 담은 '고친 엑셀' 모양의 근거(23회차 R23C-1) */
  const tomorrowD = (): Q => read([rawRow('2', '선생D', first, D2, false)])[0];

  it('그날 이미 안내받은 선생A를 sentPruned(dayGone)로 모음: 지우거나 고치지 않고 (취소) 표시도 하지 않음', () => {
    const q = [...read([rawRow('1', '선생A', first, D, true)]), tomorrowD()];
    const p = planAt740(fixed, q);
    expect(p.sentPruned).toEqual([{ id: '1', name: '선생A', email: 'a@x', date: D, dayGone: true }]);
    expect(p.remove).toEqual([]);
    expect(p.update).toEqual([]);
    // 고치기 전 동작(오늘이 덜어 내기 날짜에 없음): 아무 데도 나오지 않던 길
    expect(planAt740(fixed, q, { noSentDates: true }).sentPruned).toEqual([]);
    // '남은 예전 알림'(아직 안 간 줄만)과 겹치지 않음
    expect(staleReminders(q, fixed)).toEqual([]);
  });

  it('확인 창·결과 글: 취소인지 알 수 없어 "취소됐으면 직접 알려 주세요"', () => {
    const p = planAt740(fixed, [...read([rawRow('1', '선생A', first, D, true)]), tomorrowD()]);
    const c = sendConfirmText({ n: 2, attach: false, remindCount: 1, already: 0, sentPruned: p.sentPruned, todaySkipped: false });
    expect(c).toContain('• 이번 엑셀에 오늘 날짜가 없습니다. 오늘 알림이나 앞서 보낸 채팅으로 오늘 수업 변경을 이미 안내받은 1명(선생A)께는 오늘 것이 취소됐으면 직접 알려야 합니다.');
    expect(c).not.toContain('오늘 수업이 이번 엑셀에서 빠진');
    const f = p.sentPruned.map((x) => sentTodayFail(`${x.name} ${dateLabel(x.date)}`, remindKey(x.email, x.date), x.dayGone));
    expect(f[0]).toMatchObject({ cause: PRUNE_TODAY_GONE_MSG, retry: false, sentToday: true, dayGone: true });
    expect(pruneFailText(f)).toBe('이번 엑셀에 없는 오늘 수업 변경을 오늘 알림이나 앞서 보낸 채팅으로 이미 안내받은 1명(선생A 12월 10일(목)): 오늘 것이 취소됐으면 그분께 직접 알려 주세요.');
    // 다시 하지 않는 줄이라 다시 걸기 결과에도 이어 붙음
    expect(withCarry<IRemindCarry>({}, remindCarry({ pruneFailed: f })).pruneFailed).toEqual(f);
  });

  it('아직 안 간 오늘 줄(7:20~7:30)은 예전처럼 남은 예전 알림으로만, 다른 출처 줄·7:20 전은 건드리지 않음', () => {
    const unsent = read([rawRow('1', '선생A', first, D, false)]);
    expect(planAt740(fixed, unsent).sentPruned).toEqual([]);
    expect(staleReminders(unsent, fixed).map((x) => x.email)).toEqual(['a@x']);
    // 다른 결강 선생님(선생E)에서 온 줄은 이번 엑셀 출처가 아님
    const other = read([rawRow('1', '선생A', cov('선생E', '선생A', 2), D, true)]);
    expect(planAt740(fixed, other).sentPruned).toEqual([]);
  });

  it('화면: 덜어 내기에 엑셀에 없는 quiet 날짜(sentDates)를 넘기고 dayGone을 결과 줄로 넘김', () => {
    const v = readSrc('components/ClassChangeView.tsx');
    expect(v).toContain('sentDates: weeks ? [] : quietDates(at).filter((d) => changeDates(changes).indexOf(d) < 0),');
    // 23회차: sentPruned 항목을 그대로 넘김(dayGone·otherDay·srcGone)
    expect(v).toContain('sentTodayFail(`${x.name} ${dateLabel(x.date)}`, remindKey(x.email, x.date), x)');
  });
});

// ---------------------------------------------------------------- R22C-2

/** 가짜 '예약 알림' 목록 + 흐름. 흐름은 '오늘·안 보냄'(Sent eq 0) 줄만 집는다(관리 안내의 필터 쿼리와 같음) */
class FakeList {
  public items: { [id: string]: { v: number; fields: Record<string, unknown> } } = {};
  public calls: { m: string; url: string; body?: unknown; h?: Record<string, string> }[] = [];
  /** 흐름이 실제로 보낸 메시지 */
  public sentLog: { id: string; message: string }[] = [];
  public beforeWrite?: (id: string) => void;

  public put(r: Raw): void {
    this.items[r.id] = { v: 1, fields: { ...r.fields } };
  }
  public etag(id: string): string {
    return `"{ab12cd34-0000-4000-8000-0000000000${id.padStart(2, '0')}},${this.items[id].v}"`;
  }
  /** 흐름 한 바퀴: NotifyDate eq 오늘 and Sent eq 0 */
  public flowTick(today: string): void {
    Object.keys(this.items).forEach((id) => {
      const it = this.items[id];
      if (it.fields.NotifyDate !== today || it.fields.Sent) return;
      this.sentLog.push({ id, message: String(it.fields.Message) });
      it.fields = { ...it.fields, Sent: true, SentAt: `${today} 07:30` };
      it.v++;
    });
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
    if (!one) throw new Error('목록 읽기는 이 시험에서 쓰지 않음');
    const id = one[1];
    if (m === 'GET') {
      if (!this.items[id]) throw new GraphError(404, 'itemNotFound');
      return { id, eTag: this.etag(id), fields: { ...this.items[id].fields } };
    }
    if (this.beforeWrite) this.beforeWrite(id);
    if (!this.items[id]) throw new GraphError(404, 'itemNotFound');
    if (h && h['If-Match'] && h['If-Match'] !== this.etag(id)) throw new GraphError(412, 'Precondition Failed');
    if (m === 'PATCH') {
      this.items[id].fields = { ...this.items[id].fields, ...(body as Record<string, unknown>) };
      this.items[id].v++;
    }
    return undefined;
  }
  public patches(): { body?: unknown; h?: Record<string, string> }[] {
    return this.calls.filter((c) => c.m === 'PATCH');
  }
}

describe('R22C-2 이미 간 줄은 지우지 않고 빠진 줄에만 (취소) 표시', () => {
  const first = cov('선생C', '선생A', 3);
  const next = cov('선생C', '선생B', 3);
  const LINE = '3교시 · 1학년 2반 · 선생C 선생님 수업 보강';

  it("계획: 빠진 줄에만 (취소)를 붙인 새 메시지, '오늘 한눈에' 줄에는 원래 보강 글이 그대로 남지 않음", () => {
    const q = read([rawRow('1', '선생A', first, D, true)]);
    const p = planAt740(next, q);
    expect(p.remove).toEqual([]);
    expect(p.update).toEqual([]);
    const x = p.sentPruned[0];
    expect(x).toMatchObject({ id: '1', email: 'a@x', date: D });
    expect(x.message).toContain(`· (취소) ${LINE}<br>`);
    expect(x.message).toContain(CANCEL_NOTE);
    const lines = noticeLines(htmlToText(x.message!));
    expect(lines).toEqual([`(취소) ${LINE}`]);
    expect(lines).not.toContain(LINE);
    // 머리줄·꼬리말은 받은 메시지 그대로(표시와 그 뜻만 더함)
    expect(x.message!.replace(`(취소) ${LINE}`, LINE).replace(`<br><i style="color:#888">${CANCEL_NOTE}</i>`, '')).toBe(q[0].message);
  });

  it('다른 결강 줄도 있던 알림이면 빠진 줄만 표시하고 나머지 줄은 그대로', () => {
    const q = read([rawRow('1', '선생A', [...first, ...cov('선생D', '선생A', 5)], D, true)]);
    const x = planAt740(next, q).sentPruned[0];
    expect(noticeLines(htmlToText(x.message!))).toEqual([`(취소) ${LINE}`, '5교시 · 1학년 2반 · 선생D 선생님 수업 보강']);
  });

  it('같은 고친 엑셀을 다시 올리면: 같은 분을 다시 알리되 다시 쓰지 않음(표시는 한 번)', () => {
    const q = read([rawRow('1', '선생A', first, D, true)]);
    const marked = planAt740(next, q).sentPruned[0].message!;
    const again = read([{ ...rawRow('1', '선생A', first, D, true), fields: { ...rawRow('1', '선생A', first, D, true).fields, Message: marked } }]);
    const p = planAt740(next, again);
    expect(p.sentPruned.map((x) => x.email)).toEqual(['a@x']);
    expect(p.sentPruned[0].message).toBeUndefined();
    expect(cancelMarkedHtml(marked, [LINE])).toBeUndefined();
    expect(marked.split(CANCEL_NOTE).length - 1).toBe(1);
  });

  it('그 뒤 선생A가 같은 수업을 다시 맡으면 (취소) 줄은 빠지고 새 줄만(보낸 줄 내용만 고침)', () => {
    const q = read([rawRow('1', '선생A', first, D, true)]);
    const marked = planAt740(next, q).sentPruned[0].message!;
    const back = read([{ ...rawRow('1', '선생A', first, D, true), fields: { ...rawRow('1', '선생A', first, D, true).fields, Message: marked } }]);
    const p = planAt740(first, back);
    expect(p.sentPruned).toEqual([]);
    const u = p.update.find((x) => x.email === 'a@x')!;
    expect(Object.keys(u.fields).sort()).toEqual(['Message', 'Sender', 'Title']);
    expect(noticeLines(htmlToText(String(u.fields.Message)))).toEqual([LINE]);
  });

  it('줄 모양을 찾지 못하는 옛 메시지는 고치지 않음(알리기만)', () => {
    expect(cancelMarkedHtml('<p>옛 모양</p>', [LINE])).toBeUndefined();
    const q = read([{ ...rawRow('1', '선생A', first, D, true), fields: { ...rawRow('1', '선생A', first, D, true).fields, Message: `<p>${LINE}</p>` } }]);
    // 줄('· …')이 없는 메시지는 noticeLines가 전체를 줄로 봄. 출처가 같아 알리기는 하되 표시는 없음
    const p = planAt740(next, q);
    expect(p.sentPruned.map((x) => [x.email, x.message])).toEqual([['a@x', undefined]]);
  });

  it('RemindQueue.markSent: 메시지 한 칸만 판을 걸어 고치고, 보냄 = 예 그대로라 흐름이 다시 보내지 않음', async () => {
    const f = new FakeList();
    const raw = rawRow('1', '선생A', first, D, false);
    f.put(raw);
    f.flowTick(D);
    expect(f.sentLog).toHaveLength(1);
    const q = toQueued([{ id: '1', eTag: f.etag('1'), fields: f.items['1'].fields as Raw['fields'] }], D, D);
    const x = planAt740(next, q).sentPruned[0];
    const queue = new RemindQueue(f.graph(), { siteUrl: 'x' } as never);
    expect(await queue.markSent('1', x.message!, q[0].etag, q[0].message, q[0].failed)).toBe(true);
    const p = f.patches();
    expect(p).toHaveLength(1);
    expect(Object.keys(p[0].body as object)).toEqual(['Message']);
    expect(p[0].h!['If-Match']).toBe(q[0].etag);
    expect(f.items['1'].fields).toMatchObject({ Sent: true, SentAt: `${D} 07:30`, Message: x.message });
    // 흐름이 몇 바퀴 더 돌아도 이 줄은 다시 가지 않음
    f.flowTick(D);
    f.flowTick(D);
    expect(f.sentLog).toHaveLength(1);
    expect(noticeLines(htmlToText(String(f.items['1'].fields.Message)))).toEqual([`(취소) ${LINE}`]);
  });

  it('412: 흐름이 그사이 보낸 시각만 적었으면(여전히 보냄·내용 그대로) 새 판으로 다시 고침', async () => {
    const f = new FakeList();
    f.put(rawRow('1', '선생A', first, D, true));
    const q = toQueued([{ id: '1', eTag: f.etag('1'), fields: f.items['1'].fields as Raw['fields'] }], D, D);
    const x = planAt740(next, q).sentPruned[0];
    let once = false;
    f.beforeWrite = (id) => {
      if (once) return;
      once = true;
      f.items[id].fields = { ...f.items[id].fields, SentAt: `${D} 07:31` };
      f.items[id].v++;
    };
    expect(await new RemindQueue(f.graph(), { siteUrl: 'x' } as never).markSent('1', x.message!, q[0].etag, q[0].message)).toBe(true);
    expect(f.patches()).toHaveLength(2);
    expect(f.items['1'].fields).toMatchObject({ Sent: true, Message: x.message });
  });

  it('412: 그사이 다시 보내기로 다시 걸렸으면(보냄 = 아니요) 고치지 않음: 흐름은 원래 글을 보내고 (취소) 글은 나가지 않음', async () => {
    const f = new FakeList();
    f.put(rawRow('1', '선생A', first, D, true));
    const q = toQueued([{ id: '1', eTag: f.etag('1'), fields: f.items['1'].fields as Raw['fields'] }], D, D);
    const x = planAt740(next, q).sentPruned[0];
    f.items['1'].fields = { ...f.items['1'].fields, Sent: false };
    f.items['1'].v++;
    expect(await new RemindQueue(f.graph(), { siteUrl: 'x' } as never).markSent('1', x.message!, q[0].etag, q[0].message)).toBe(false);
    expect(f.items['1'].fields.Message).toBe(q[0].message);
    f.flowTick(D);
    expect(f.sentLog.map((s) => s.message)).toEqual([q[0].message]);
    expect(f.sentLog[0].message).not.toContain('(취소)');
  });

  it('판이 없거나·앱이 바꾸는 중이거나·그사이 내용이 바뀌었거나·없어졌으면 쓰지 않음', async () => {
    const mk = (): { f: FakeList; q: Q; msg: string } => {
      const f = new FakeList();
      f.put(rawRow('1', '선생A', first, D, true));
      const q = toQueued([{ id: '1', eTag: f.etag('1'), fields: f.items['1'].fields as Raw['fields'] }], D, D)[0];
      return { f, q, msg: planAt740(next, [q]).sentPruned[0].message! };
    };
    let t = mk();
    expect(await new RemindQueue(t.f.graph(), { siteUrl: 'x' } as never).markSent('1', t.msg, undefined, t.q.message)).toBe(false);
    expect(t.f.patches()).toHaveLength(0);
    t = mk();
    expect(await new RemindQueue(t.f.graph(), { siteUrl: 'x' } as never).markSent('1', t.msg, t.q.etag, t.q.message, CLAIM_MARK)).toBe(false);
    expect(t.f.patches()).toHaveLength(0);
    t = mk();
    t.f.items['1'].fields.Message = '<p>다른 화면</p>';
    t.f.items['1'].v++;
    expect(await new RemindQueue(t.f.graph(), { siteUrl: 'x' } as never).markSent('1', t.msg, t.q.etag, t.q.message)).toBe(false);
    expect(t.f.items['1'].fields.Message).toBe('<p>다른 화면</p>');
    t = mk();
    delete t.f.items['1'];
    expect(await new RemindQueue(t.f.graph(), { siteUrl: 'x' } as never).markSent('1', t.msg, t.q.etag, t.q.message)).toBe(false);
  });

  it("결과 글: 표시했으면 '오늘 한눈에'에는 (취소)로 표시했다고 덧붙이고, 직접 알려 주세요는 그대로", () => {
    const a = { ...sentTodayFail('선생A 12월 10일(목)', 'a@x|2026-12-10'), marked: true };
    const b = sentTodayFail('선생D 12월 10일(목)', 'd@x|2026-12-10');
    expect(pruneFailText([a])).toBe("오늘 알림이나 앞서 보낸 채팅으로 빠진 수업을 이미 안내받은 1명(선생A 12월 10일(목)): 그분께 직접 알려 주세요. '오늘 한눈에'에는 그 수업을 (취소)로 표시했습니다.");
    expect(pruneFailText([a, b])).toContain("그분께 직접 알려 주세요. 그 가운데 1명의 '오늘 한눈에'에는 그 수업을 (취소)로 표시했습니다.");
    expect(pruneFailText([b])).not.toContain('(취소)');
  });

  it("'오늘 한눈에'는 (취소) 줄을 흐리게·줄을 그어 보이고, 보낸 기록 메시지에는 표시의 뜻이 남음", () => {
    expect(isCancelledLine(`(취소) ${LINE}`)).toBe(true);
    expect(isCancelledLine(LINE)).toBe(false);
    expect(uncancelled(`(취소) ${LINE}`)).toBe(LINE);
    const card = readSrc('components/TodayCard.tsx');
    expect(card).toContain('isCancelledLine(l) ? (');
    expect(card).toContain('(취소) <s>{uncancelled(l)}</s>');
    expect(CANCEL_NOTE).toContain('앱이 붙인 것');
  });

  it('화면: 이미 간 줄은 markSent로 메시지만 고치고, 실패해도 직접 알림 줄은 남으며, 표시한 분의 아침 채팅을 맞춤', () => {
    const v = readSrc('components/ClassChangeView.tsx');
    expect(v).toContain('const marks = plan.sentPruned.filter((x) => !!x.message);');
    expect(v).toContain('!plan.same && !marks.length) {');
    expect(v).toContain('if (await queue.markSent(x.id, x.message!, etagOf(x.id), msgOf(x.id), q && q.failed)) {');
    // 23회차: 표시는 늘 7:20 뒤 오늘 줄이고 아침 채팅 맞추기는 7:20 뒤 내일부터라 대상에 넣지 않음(하는 일이 없어 뺌)
    expect(v).toContain('[...plan.update, ...plan.remove].forEach(');
    expect(v).not.toContain('...marked]');
    // 직접 알림 줄은 쓰기 전에 넣어 둠(표시 실패와 상관없음)
    expect(v.indexOf('leftFailed.push(...sentToday);')).toBeLessThan(v.indexOf('queue.markSent('));
    // 보낸 줄을 지우는 길은 없음: remove 대상은 plan.remove뿐
    expect(v).not.toMatch(/plan\.sentPruned[^\n]*remove\(/);
  });
});

describe('(참고) 목록을 읽은 뒤 멈춘 오류 막대에도 직접 알림 줄', () => {
  it('화면: catch가 leftFailed를 pruneFailed로 넘김(try 밖에서 만듦)', () => {
    const v = readSrc('components/ClassChangeView.tsx');
    expect(v).toContain('...(leftFailed.length ? { pruneFailed: leftFailed } : {}),');
    expect(v.indexOf('const leftFailed: IPruneFail[] = [];')).toBeLessThan(v.indexOf('const queued = await readQueued(at, true);'));
  });
});
