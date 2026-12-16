/**
 * 21회차 g1 시험(수업 변경 당일 알림. 실제 학교 시스템에는 보내지 않는다. 이름·메일은 지어낸 값)
 *  R21C-1·R21U-1  7:20 뒤(오늘이 quiet) 고친 엑셀·'못 건 알림 다시 걸기'가 이번 엑셀에서 빠진 분의 이미 간 오늘 알림을
 *                 지우거나 고치지 않고(보낸 기록을 남김) '그분께 직접 알려 주세요'로 알림. 확인 창에도 한 줄
 *  R21U-2         결과 막대 첫 문장 '예약할 당일 알림이 없습니다.'는 실패·할 일 줄이 하나도 없을 때만
 *  (참고)         자정이 지나 다시 걸 날이 모두 지났어도 앞 결과의 할 일은 남김
 */
import * as fs from 'fs';
import * as path from 'path';
import {
  IChange,
  buildNotices,
  changeSources,
  dateLabel,
  lateToday,
  planReminders,
  pruneRetryLeft,
  remindKey,
  remindResultText,
  sendConfirmText,
  QUIET_SENT_AT
} from '../services/classChange';
import { GraphError } from '../services/graph';
import {
  IPruneFail,
  IRemindCarry,
  PRUNE_AGAIN_LATE_MSG,
  PRUNE_AGAIN_MSG,
  PRUNE_TODAY_SENT_MSG,
  pruneFailCause,
  pruneFailText,
  remindCarry,
  remindHasNews,
  sentTodayFail,
  toQueued,
  withCarry
} from '../services/remindQueue';

type R = IRemindCarry & { ok: number; updated?: number; error?: string; pruneRetry?: string[] };
const wc = (n: R, c: IRemindCarry | undefined): R => withCarry<R>(n, c);
const readSrc = (rel: string): string => fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter', rel), 'utf8');
const count = (s: string, sub: string): number => s.split(sub).length - 1;

const D = '2026-12-10';
const hr = (): string | undefined => undefined;
/** absent 결강 period교시를 sub가 보강 */
const cov = (absent: string, sub: string, period: number): IChange[] => [
  { date: D, period, kind: 'cover', teacher: sub, other: absent, grade: 1, cls: 2 },
  { date: D, period, kind: 'out', teacher: absent, other: sub, grade: 1, cls: 2 }
];
const mail: { [name: string]: string } = { 선생A: 'a@x', 선생B: 'b@x', 선생C: 'c@x', 선생D: 'd@x' };
const items = (changes: IChange[]): { notice: ReturnType<typeof buildNotices>[0]; email: string; dates: string[] }[] =>
  buildNotices(changes, hr)
    .filter((n) => n.roles.indexOf('changed') >= 0)
    .map((n) => ({ notice: n, email: mail[n.name], dates: Object.keys(n.byDate) }));
type Q = ReturnType<typeof toQueued>[0];
/**
 * 선생A의 알림 줄(첫 엑셀 changes로 만든 내용). sent = 보냄 = 예(7:30 흐름이 보냄), quietMark = 앱이 조용히 적은 줄(보낸 시각·못 보냄 칸 '보내지 않음').
 * keepSentOn = 오늘(7:20 뒤 읽기)
 */
const aRow = (changes: IChange[], sent: boolean, quietMark?: 'SentAt' | 'SendError'): Q => {
  const p = planReminders({ items: items(changes), queued: [], sources: changeSources(changes), sender: '담당' });
  const a = p.add.find((x) => x.email === 'a@x')!;
  const f = a.fields as { Title: string; Message: string };
  return toQueued(
    [
      {
        id: '1',
        fields: {
          Title: f.Title,
          NotifyDate: D,
          ToEmail: 'a@x',
          Message: f.Message,
          Sender: '담당',
          Sent: sent,
          ...(quietMark === 'SendError' ? { SendError: QUIET_SENT_AT, Tries: 1 } : {})
        }
      }
    ],
    D,
    sent ? D : undefined
  )[0];
};
/** 07:00 첫 엑셀: 선생C 결강 3교시를 선생A가 보강 */
const first = cov('선생C', '선생A', 3);
/** 08:00 고친 엑셀: 그 3교시는 선생B가 보강(선생A는 빠짐) */
const next = cov('선생C', '선생B', 3);
const plan7 = (queued: Q[], quiet?: string[], only?: string[]): ReturnType<typeof planReminders> =>
  planReminders({
    items: only ? [] : items(next),
    queued,
    sources: changeSources(next),
    sender: '담당',
    quiet,
    prune: { dates: [D], protect: [], ...(only ? { only } : {}) }
  });

// ---------------------------------------------------------------- R21C-1 / R21U-1

describe('R21C-1 7:20 뒤 고친 엑셀: 이번 엑셀에서 빠진 분의 이미 간 오늘 알림은 지우거나 고치지 않고 직접 알리라고 함', () => {
  it('선생A 알림에 그 줄만 있었으면: 지우지 않고(remove 없음) sentPruned로 모음, 새로 맡은 선생B는 조용히 적음', () => {
    const sent = aRow(first, true);
    expect(sent.sent).toBe(true);
    const p = plan7([sent], [D]);
    expect(p.remove).toEqual([]);
    expect(p.update.find((u) => u.email === 'a@x')).toBeUndefined();
    // 22회차(R22C-2): 지우지 않고 빠진 줄에만 (취소) 표시를 붙인 메시지를 함께 넘긴다(보냄 상태는 그대로)
    expect(p.sentPruned).toEqual([{ id: '1', name: '선생A', email: 'a@x', date: D, message: expect.stringContaining('· (취소) 3교시') }]);
    expect(p.add.map((a) => [a.email, a.quiet])).toEqual([['b@x', true]]);
    // 고칠 것이 없으니 확인 창의 '바꿉니다' 줄 수에도 들지 않음
    expect(p.replaced).toBe(0);
  });

  it('다른 결강 줄도 있던 알림이면: 보낸 줄 내용을 고치지 않음(update 없음)', () => {
    const sent = aRow([...first, ...cov('선생D', '선생A', 5)], true);
    expect(sent.lines.length).toBe(2);
    const p = plan7([sent], [D]);
    expect(p.update.find((u) => u.email === 'a@x')).toBeUndefined();
    expect(p.remove).toEqual([]);
    expect(p.sentPruned.map((x) => x.email)).toEqual(['a@x']);
  });

  it('앱이 조용히 적은 줄(보낸 시각이나 못 보냄 칸이 보내지 않음)도 같은 묶음: 그분은 앞 채팅으로 옛 내용을 받았다', () => {
    for (const mark of ['SentAt', 'SendError'] as const) {
      const q = aRow(first, true, mark);
      expect(q.sent).toBe(true);
      const p = plan7([q], [D]);
      expect(p.remove).toEqual([]);
      expect(p.sentPruned.map((x) => x.email)).toEqual(['a@x']);
    }
  });

  it('7:20 전(quiet 없음)은 예전과 같음: 아직 안 간 줄은 지우고, 이미 간 줄은 건드리지 않으며 sentPruned도 없음', () => {
    const p = plan7([aRow(first, false)]);
    expect(p.remove.map((x) => x.email)).toEqual(['a@x']);
    expect(p.sentPruned).toEqual([]);
    const p2 = plan7([aRow(first, true)]);
    expect(p2.remove).toEqual([]);
    expect(p2.update).toEqual([]);
    expect(p2.sentPruned).toEqual([]);
    // 아직 안 간 줄에 다른 결강 줄도 있으면 예전처럼 덜어 냄
    const p3 = plan7([aRow([...first, ...cov('선생D', '선생A', 5)], false)]);
    expect(p3.update.map((u) => [u.email, u.pruned])).toEqual([['a@x', true]]);
  });

  it("결과 글: '오늘 알림이나 앞서 보낸 채팅으로 빠진 수업을 이미 안내받은 n명(이름 날짜): 그분께 직접 알려 주세요'(22회차 R22U-2 글), 다시 걸기 할 일과 섞지 않음", () => {
    const f = sentTodayFail(`선생A ${dateLabel(D)}`, remindKey('a@x', D));
    expect(f).toEqual({ who: '선생A 12월 10일(목)', cause: PRUNE_TODAY_SENT_MSG, retry: false, key: 'a@x|2026-12-10', sentToday: true });
    const t = pruneFailText([f]);
    expect(t).toBe('오늘 알림이나 앞서 보낸 채팅으로 빠진 수업을 이미 안내받은 1명(선생A 12월 10일(목)): 그분께 직접 알려 주세요.');
    expect(t).not.toContain('다시 걸기');
    const both = pruneFailText([f, sentTodayFail('선생D 12월 10일(목)', 'd@x|2026-12-10'), { who: '선생B 12월 10일(목)', cause: '오류 502', retry: true, key: 'b@x|2026-12-10' }]);
    expect(both.indexOf('이번 엑셀에서 빠진 수업을 덜어 내지 못한 알림 1건. 선생B')).toBe(0);
    expect(both).toContain('오늘 알림이나 앞서 보낸 채팅으로 빠진 수업을 이미 안내받은 2명(선생A 12월 10일(목), 선생D 12월 10일(목)): 그분께 직접 알려 주세요.');
    expect(count(both, '못 건 알림 다시 걸기')).toBe(1);
    // 다시 하지 않는 줄이라 다시 걸기 결과에도 이어 붙음
    const r = wc({ ok: 0, updated: 1 }, remindCarry({ pruneFailed: [f] }));
    expect(r.pruneFailed).toEqual([f]);
    expect(remindHasNews(r)).toBe(true);
  });

  it("다시 걸기: 7:20 전에 덜어 내기가 실패했고 7:20 뒤 누르면 그 줄을 '해결됨'으로 빼지 않고 직접 알리라는 글로 바꿈", () => {
    const key = remindKey('a@x', D);
    const before = pruneFailCause(new GraphError(502, 'Bad Gateway'));
    const firstResult = { ok: 1, pruneFailed: [{ who: '선생A 12월 10일(목)', cause: before.cause, retry: before.retry, key }], pruneRetry: [key] };
    // 7:30에 흐름이 보냄 → 7:40 다시 걸기(오늘이 quiet, 보낸 줄도 읽음)
    const q = [aRow([...first, ...cov('선생D', '선생A', 5)], true)];
    const p = plan7(q, [D], [key]);
    expect(p.update).toEqual([]);
    expect(p.remove).toEqual([]);
    expect(p.sentPruned.map((x) => remindKey(x.email, x.date))).toEqual([key]);
    // '목록에 없음'(gone)이나 '이미 덜어 내져 있음'으로 잘못 세지 않음
    expect(pruneRetryLeft([key], q, p)).toEqual({ already: [], gone: [] });
    // 화면이 하는 것처럼 sentPruned → 직접 알림 줄. 같은 열쇠의 앞 '덜어 내지 못함' 줄을 대신함
    const mine = p.sentPruned.map((x) => sentTodayFail(`${x.name} ${dateLabel(x.date)}`, remindKey(x.email, x.date)));
    const r = wc({ ok: 0, pruneFailed: mine }, remindCarry(firstResult));
    expect(r.pruneFailed).toHaveLength(1);
    const t = pruneFailText(r.pruneFailed!);
    expect(t).toContain('이미 안내받은 1명(선생A 12월 10일(목))');
    expect(t).not.toContain('덜어 내지 못한');
    expect(remindResultText(r)).toBe('');
  });

  it("다시 할 덜어 내기에 오늘 알림이 있고 7:20이 지났으면 '이미 갔을 수 있으니 직접 알려 주세요'를 붙임", () => {
    expect(lateToday(new Date(2026, 11, 10, 7, 19))).toBeUndefined();
    expect(lateToday(new Date(2026, 11, 10, 7, 20))).toBe(D);
    const today: IPruneFail = { who: '선생A 12월 10일(목)', cause: '오류 502', retry: true, key: remindKey('a@x', D) };
    const later: IPruneFail = { who: '선생B 12월 11일(금)', cause: '오류 502', retry: true, key: remindKey('b@x', '2026-12-11') };
    const late = pruneFailText([today], 10, D);
    expect(late).toContain(`${PRUNE_AGAIN_MSG} ${PRUNE_AGAIN_LATE_MSG}`);
    expect(late).toContain('이미 갔을 수 있으니 그분께 직접 알려 주세요');
    // 7:20 전이거나 다시 할 것이 다른 날뿐이면 그대로
    expect(pruneFailText([today], 10, undefined)).not.toContain(PRUNE_AGAIN_LATE_MSG);
    expect(pruneFailText([later], 10, D)).not.toContain(PRUNE_AGAIN_LATE_MSG);
    expect(pruneFailText([later, today], 10, D)).toContain(PRUNE_AGAIN_LATE_MSG);
  });

  it('확인 창: 7:20 뒤 이 경우가 있으면 빠진 분은 직접 알려야 한다는 한 줄, 없으면 줄 없음', () => {
    const p = plan7([aRow(first, true)], [D]);
    const t = sendConfirmText({ n: 2, attach: false, remindCount: 0, already: p.update.length + p.remove.length, replaced: p.replaced, same: p.same, sentPruned: p.sentPruned, todaySkipped: true });
    // 22회차(R22C-1): 채팅을 받는 분·안 받는 분 모두에 맞는 글
    expect(t).toContain('• 오늘 수업이 이번 엑셀에서 빠진 1명(선생A)은 오늘 알림이나 앞서 보낸 채팅으로 그 수업을 이미 안내받아 직접 알려야 합니다(이번 채팅에는 빠진 수업이 적히지 않습니다).');
    expect(t).not.toContain('바꿉니다');
    const t2 = sendConfirmText({ n: 2, attach: false, remindCount: 1, already: 0, sentPruned: [], todaySkipped: false });
    expect(t2).not.toContain('직접 알려야');
  });

  it('화면: sentPruned를 직접 알림 줄로 바꿔 덜어 내기 결과에 넣고, 확인 창에 넘기며, 결과 글에 7:20 뒤 오늘 날짜를 넘김', () => {
    const v = readSrc('components/ClassChangeView.tsx');
    // 23회차(R23C-1·R23F-1): sentPruned 항목(dayGone·otherDay·srcGone)을 그대로 넘김
    expect(v).toContain('const sentToday = plan.sentPruned.map((x) => sentTodayFail(`${x.name} ${dateLabel(x.date)}`, remindKey(x.email, x.date), x));');
    expect(v).toContain('leftFailed.push(...sentToday);');
    expect(v).toContain('const pruneFailed: IPruneFail[] = [...leftFailed];');
    expect(v).toContain('sentPruned = plan.sentPruned;');
    expect(v).toMatch(/stale,\s+sentPruned,\s+todaySkipped/);
    expect(count(v, 'pruneFailText(remindResult.pruneFailed, 10, lateToday(new Date()))')).toBe(2);
  });
});

// ---------------------------------------------------------------- R21U-2

describe("R21U-2 '예약할 당일 알림이 없습니다'는 실패·할 일 줄이 하나도 없을 때만", () => {
  const pfail: IPruneFail = { who: '선생A 12/18(금)', cause: '오류 503', retry: true, key: 'a@x|2026-12-18' };
  it('된 것은 없고 할 일만 있으면 첫 문장을 뺌(빈 글)', () => {
    expect(remindResultText({ ok: 0, pruneFailed: [pfail] })).toBe('');
    expect(remindResultText({ ok: 0, failed: [{ who: '선생B 12/18(금)', cause: '오류 502' }] })).toBe('');
    expect(remindResultText({ ok: 0, notRemoved: [{ who: '선생C', why: 'changed' }] })).toBe('');
    expect(remindResultText({ ok: 0, stale: [{ name: '선생D', date: '2026-12-21' }] })).toBe('');
  });
  it('정말 아무것도 없을 때와 된 것이 있을 때는 예전과 같음', () => {
    expect(remindResultText({ ok: 0 })).toBe('예약할 당일 알림이 없습니다.');
    expect(remindResultText({ ok: 0, failed: [], pruneFailed: [] })).toBe('예약할 당일 알림이 없습니다.');
    expect(remindResultText({ ok: 1, pruneFailed: [pfail] })).toBe('당일 알림 1건을 예약했습니다.');
    expect(remindResultText({ ok: 0, pruneAlready: 1 })).toBe('이번 엑셀에서 빠진 수업은 이미 덜어 내져 있습니다 1건.');
  });
  it('화면: 막대 첫 줄은 빈 글을 빼고 이어 붙여 할 일 글로 바로 시작', () => {
    const v = readSrc('components/ClassChangeView.tsx');
    const i = v.indexOf('remindResultText(remindResult),');
    expect(i).toBeGreaterThan(0);
    const block = v.slice(i, v.indexOf(".join(' ')", i));
    expect(block).toContain('.filter((t) => !!t)');
    expect(block).toContain('failedGroupText(remindResult.failed, 10)');
  });
});

// ---------------------------------------------------------------- (참고) 자정 뒤 다시 걸기

describe('자정이 지나 다시 걸 날이 모두 지났어도 앞 결과의 할 일은 남김', () => {
  it('이어 갈 할 일이 있으면 보일 것이 있음, 없으면 없음', () => {
    expect(remindHasNews(remindCarry({ pruneFailed: [sentTodayFail('선생A 12월 10일(목)', 'a@x|2026-12-10')] }))).toBe(true);
    expect(remindHasNews(remindCarry({ sentBefore: 1 }))).toBe(true);
    expect(remindHasNews(remindCarry({ notRemoved: [{ who: '선생C', why: 'changed' }] }))).toBe(true);
    expect(remindHasNews(remindCarry(undefined))).toBe(false);
    expect(remindHasNews(remindCarry({}))).toBe(false);
  });
  it('화면: 다시 걸 것이 없어 바로 끝나는 길도 carry가 있으면 결과를 보임(막대가 통째로 사라지지 않게)', () => {
    const v = readSrc('components/ClassChangeView.tsx');
    const i = v.indexOf('if (!items.length && !prune && !(pruneOnly && pruneOnly.length)) {');
    expect(i).toBeGreaterThan(0);
    const branch = v.slice(i, v.indexOf('return;', i));
    expect(branch).toContain('if (carry && remindHasNews(carry)) show({ ok: 0 });');
    // show는 그 앞에 있어야 함(쓰기 전에 정의)
    expect(v.indexOf('const show = (r: NonNullable<typeof remindResult>)')).toBeLessThan(i);
  });
});
