/**
 * 20회차 g1 시험(수업 변경 당일 알림 결과 글. 실제 학교 시스템에는 보내지 않는다. 이름·메일은 지어낸 값)
 *  R20U-1  이번 엑셀에서 빠진 수업을 덜어 내지 못한 알림을 '못 건 알림'과 따로 세고, 무엇이 남았는지와 할 일을 적음
 *  R20U-2  '못 건 알림 다시 걸기' 결과가 앞 결과의 다시 하지 않는 할 일(직접 알릴 분·지우지 못함·남은 예전 알림)을 잃지 않음
 *  (참고)  덜어 내기만 다시 걸었는데 이미 고쳐져 있거나 목록에 없으면 말없이 끝나지 않음
 */
import * as fs from 'fs';
import * as path from 'path';
import { IChange, buildNotices, changeSources, planReminders, pruneRetryLeft, remindKey, remindResultText, sentBeforeText } from '../services/classChange';
import { GraphError } from '../services/graph';
import {
  INotRemoved,
  IPruneFail,
  IRemindCarry,
  PRUNE_AGAIN_MSG,
  PRUNE_CHANGED_SHORT,
  PRUNE_GONE_MSG,
  PRUNE_SENT_MSG,
  UPDATE_CHANGED_MSG,
  UPDATE_SENT_MSG,
  pruneFailCause,
  pruneFailText,
  remindCarry,
  toQueued,
  withCarry
} from '../services/remindQueue';

/** 화면의 결과 모양(필요한 칸만) */
type R = IRemindCarry & { ok: number; updated?: number; error?: string; pruneRetry?: string[] };
const wc = (n: R, c: IRemindCarry | undefined): R => withCarry<R>(n, c);

const readSrc = (rel: string): string => fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter', rel), 'utf8');
const count = (s: string, sub: string): number => s.split(sub).length - 1;

/** 화면이 하는 것처럼 실패 하나를 덜어 내기 실패 줄로 */
const pf = (who: string, e: unknown, key: string): IPruneFail => {
  const f = pruneFailCause(e);
  return { who, cause: f.cause, retry: f.retry, key };
};

// ---------------------------------------------------------------- R20U-1

describe("R20U-1 덜어 내기 실패는 '못 건 알림'과 따로, 빠진 수업이 남았다는 것과 할 일을 적음", () => {
  it('서버 오류(502)로 실패: 빠진 수업을 덜어 내지 못했고 그대로 두면 간다, 다시 걸기를 누르라고 함', () => {
    const t = pruneFailText([pf('선생A 12/18(금)', new GraphError(502, 'Bad Gateway'), 'a@x|2026-12-18')]);
    expect(t).toBe(`이번 엑셀에서 빠진 수업을 덜어 내지 못한 알림 1건. 선생A 12/18(금): 오류 502. ${PRUNE_AGAIN_MSG}`);
    expect(t).toContain('빠진 수업');
    expect(t).toContain("'못 건 알림 다시 걸기'를 눌러 주세요");
    expect(t).not.toMatch(/^못 건 알림/);
  });

  it('연결 끊김·권한·다른 화면이 바꿈도 같은 앞말, 할 일은 까닭이 여럿이어도 한 번만', () => {
    const t = pruneFailText([
      pf('선생A 12/18(금)', new GraphError(0, 'x'), 'a@x|2026-12-18'),
      pf('선생B 12/18(금)', new GraphError(412, UPDATE_CHANGED_MSG), 'b@x|2026-12-18'),
      pf('선생C 12/18(금)', new GraphError(403, 'Forbidden'), 'c@x|2026-12-18')
    ]);
    expect(t.indexOf('이번 엑셀에서 빠진 수업을 덜어 내지 못한 알림 3건.')).toBe(0);
    expect(t).toContain('선생B 12/18(금): 그사이 다른 화면에서 바뀜.');
    expect(t).toContain('권한 없음(오류 403)');
    expect(count(t, '못 건 알림 다시 걸기')).toBe(1);
    expect(pruneFailCause(new GraphError(412, UPDATE_CHANGED_MSG))).toEqual({ cause: PRUNE_CHANGED_SHORT, retry: true });
  });

  it('그사이 보낸 알림은 다시 걸기가 아니라 직접 알리라고만(다시 걸기 할 일과 섞지 않음)', () => {
    const t = pruneFailText([pf('선생A 12/18(금)', new GraphError(412, UPDATE_SENT_MSG), 'a@x|2026-12-18')]);
    expect(t).toBe(`선생A 12/18(금): ${PRUNE_SENT_MSG}`);
    expect(t).not.toContain('다시 걸기');
    const both = pruneFailText([
      pf('선생A 12/18(금)', new GraphError(412, UPDATE_SENT_MSG), 'a@x|2026-12-18'),
      pf('선생B 12/18(금)', new GraphError(502, 'x'), 'b@x|2026-12-18')
    ]);
    expect(both.indexOf('이번 엑셀에서 빠진 수업을 덜어 내지 못한 알림 1건. 선생B')).toBe(0);
    expect(both).toContain('선생A 12/18(금): 그사이 자동 보내기가');
    expect(count(both, '못 건 알림 다시 걸기')).toBe(1);
  });

  it("화면: 덜어 내기 실패는 '못 건 알림'(failed)에 넣지 않고 pruneFailed로 모아 pruneFailText로 보임", () => {
    const v = readSrc('components/ClassChangeView.tsx');
    const i = v.indexOf('if (u.pruned) {');
    expect(i).toBeGreaterThan(0);
    const branch = v.slice(i, v.indexOf('} else note(u.name, u.email, u.date, e);', i));
    expect(branch).not.toContain('failed.push(');
    expect(branch).toContain('pruneFailed.push(');
    expect(count(v, 'pruneFailText(remindResult.pruneFailed, 10, lateToday(new Date()))')).toBe(2); // 보통 결과·다시 걸기가 멈춘 결과
    // 23회차(R23C-1): 참고 줄(note)만이면 경고로 올리지 않음(pruneWarns)
    expect(v).toContain('remindResult.failed || pruneWarns(remindResult.pruneFailed) || remindResult.notRemoved');
  });
});

// ---------------------------------------------------------------- R20U-2

describe("R20U-2 '못 건 알림 다시 걸기' 결과가 앞 결과의 다시 하지 않는 할 일을 이어 붙임", () => {
  const sentA = pf('선생A 12/18(금)', new GraphError(412, UPDATE_SENT_MSG), 'a@x|2026-12-18');
  const retryB = pf('선생B 12/18(금)', new GraphError(502, 'x'), 'b@x|2026-12-18');
  const notRemoved: INotRemoved[] = [{ who: '선생C 12/18(금)', why: 'changed' }];
  const stale = [{ name: '선생D', date: '2026-12-21' }];
  /** 처음 보낸 결과: 직접 알릴 분(그사이 감) + 지우려다 이미 보냄 + 지우지 못함 + 남은 예전 알림 + 다시 걸 덜어 내기 */
  const first = {
    ok: 1,
    sentBefore: 1,
    notRemoved,
    stale,
    pruneFailed: [sentA, retryB],
    pruneRetry: [retryB.key]
  };

  it('다시 걸기가 모두 되면: 다시 한 줄(선생B)만 빠지고 나머지 할 일은 남음', () => {
    const r = wc({ ok: 0, updated: 1 }, remindCarry(first));
    expect(r.updated).toBe(1);
    expect(r.sentBefore).toBe(1);
    expect(r.notRemoved).toEqual(notRemoved);
    expect(r.stale).toEqual(stale);
    expect(r.pruneFailed).toEqual([sentA]);
    // 결과 막대 글에 그대로 나옴
    expect(remindResultText(r)).toContain(sentBeforeText(1));
    expect(pruneFailText(r.pruneFailed!)).toContain('그분께 직접 알려 주세요');
    expect(pruneFailText(r.pruneFailed!)).not.toContain('선생B');
  });

  it('또 실패하면 새 실패로 바뀌고(두 번 세지 않음), 다시 걸기를 거듭해도 할 일 수가 늘지 않음', () => {
    const again = pf('선생B 12/18(금)', new GraphError(412, UPDATE_CHANGED_MSG), retryB.key);
    const r1 = wc({ ok: 0, pruneFailed: [again], pruneRetry: [again.key] }, remindCarry(first));
    expect(r1.pruneFailed).toEqual([sentA, again]);
    const r2 = wc({ ok: 0, updated: 1 }, remindCarry(r1));
    expect(r2.sentBefore).toBe(1);
    expect(r2.notRemoved).toHaveLength(1);
    expect(r2.pruneFailed).toEqual([sentA]);
  });

  it('다시 걸기가 쓰기 전에 멈추면(목록 못 읽음) 다시 할 줄까지 모두 남음', () => {
    const r = wc({ ok: 0, error: '연결이 끊겼습니다.', pruneRetry: [retryB.key] }, remindCarry(first));
    expect(r.pruneFailed).toEqual([sentA, retryB]);
    expect(r.notRemoved).toEqual(notRemoved);
    expect(r.sentBefore).toBe(1);
    expect(r.stale).toEqual(stale);
  });

  it('다시 걸기가 처음처럼 새로 센 예전 알림이 있으면 그것을(겹치지 않음), 이번에 새로 지우지 못한 알림은 더함', () => {
    const fresh = [{ name: '선생E', date: '2026-12-22' }];
    const nr2: INotRemoved[] = [{ who: '선생F 12/18(금)', why: 'unread', err: '오류 502' }];
    const r = wc({ ok: 0, stale: fresh, notRemoved: nr2, sentBefore: 1 }, remindCarry(first));
    expect(r.stale).toEqual(fresh);
    expect(r.notRemoved).toEqual([...notRemoved, ...nr2]);
    expect(r.sentBefore).toBe(2);
  });

  it('앞 결과가 없으면(처음 보내기) 그대로', () => {
    const n = { ok: 2 };
    expect(wc(n, undefined)).toBe(n);
    expect(wc(n, remindCarry(undefined))).toEqual(n);
  });

  it('화면: 다시 걸기가 앞 결과를 carry로 넘기고, 결과는 모두 withCarry를 거쳐 보임', () => {
    const v = readSrc('components/ClassChangeView.tsx');
    expect(v).toContain('const carry = remindCarry(remindResult);');
    expect(v).toContain('await saveReminders(list, new Date(), pruneAll, pruneAll ? undefined : pruneOnly, carry);');
    expect(v).toContain('setRemindResult(withCarry(r, carry));');
    const i = v.indexOf('const saveReminders = async');
    const body = v.slice(i, v.indexOf('const retryReminders = async', i));
    // saveReminders 안에서 결과는 show(withCarry)로만 둔다(앞 할 일을 건너뛰는 길이 없게)
    expect(count(body, 'setRemindResult(')).toBe(1);
  });
});

// ---------------------------------------------------------------- (참고) 덜어 내기만 다시 걸었는데 할 것이 없음

describe('다시 걸기의 덜어 내기 열쇠가 계획에 들지 않으면: 이미 고쳐짐 / 목록에 없음(직접 알림)', () => {
  const D = '2026-12-10';
  const hr = (): string | undefined => undefined;
  const cov = (absent: string, sub: string, period: number): IChange[] => [
    { date: D, period, kind: 'cover', teacher: sub, other: absent, grade: 1, cls: 2 },
    { date: D, period, kind: 'out', teacher: absent, other: sub, grade: 1, cls: 2 }
  ];
  const mail: { [name: string]: string } = { 선생A: 'a@x', 선생B: 'b@x', 선생C: 'c@x' };
  const items = (changes: IChange[]): { notice: ReturnType<typeof buildNotices>[0]; email: string; dates: string[] }[] =>
    buildNotices(changes, hr)
      .filter((n) => n.roles.indexOf('changed') >= 0)
      .map((n) => ({ notice: n, email: mail[n.name], dates: Object.keys(n.byDate) }));
  const row = (id: string, f: Record<string, unknown>, sent?: boolean): ReturnType<typeof toQueued>[0] =>
    toQueued([{ id, fields: { Title: f.Title as string, NotifyDate: D, ToEmail: f.ToEmail as string, Message: f.Message as string, Sender: '담당', Sent: sent } }], undefined, sent ? D : undefined)[0];
  /** 선생A 알림: 선생C 결강 보강(이번 엑셀 출처) 한 줄 */
  const aRow = (): ReturnType<typeof toQueued>[0] => {
    const first = planReminders({ items: items(cov('선생C', '선생A', 3)), queued: [], sources: changeSources(cov('선생C', '선생A', 3)), sender: '담당' });
    const a = first.add.find((x) => x.email === 'a@x')!;
    return row('1', { ...a.fields, ToEmail: 'a@x' });
  };
  /** 다른 출처(선생B 결강)만 남은 선생A 알림: 이번 엑셀 출처 줄은 이미 빠짐 */
  const aFixed = (): ReturnType<typeof toQueued>[0] => {
    const first = planReminders({ items: items(cov('선생B', '선생A', 5)), queued: [], sources: changeSources(cov('선생B', '선생A', 5)), sender: '담당' });
    const a = first.add.find((x) => x.email === 'a@x')!;
    return row('1', { ...a.fields, ToEmail: 'a@x' });
  };
  const next = cov('선생C', '선생B', 3);
  const only = [remindKey('a@x', D)];
  const plan = (queued: ReturnType<typeof toQueued>): ReturnType<typeof planReminders> =>
    planReminders({ items: [], queued, sources: changeSources(next), sender: '담당', prune: { dates: [D], protect: [], only } });

  it('아직 덜어 낼 것이 있으면 계획에 들어 남는 열쇠가 없음', () => {
    const q = [aRow()];
    const p = plan(q);
    expect(p.update.length + p.remove.length).toBe(1);
    expect(pruneRetryLeft(only, q, p)).toEqual({ already: [], gone: [] });
  });

  it('그사이 이미 고쳐져 있으면 already → 결과 글 한 줄', () => {
    const q = [aFixed()];
    const p = plan(q);
    expect(p.update.length + p.remove.length + p.add.length + p.same).toBe(0);
    const left = pruneRetryLeft(only, q, p);
    expect(left).toEqual({ already: only, gone: [] });
    expect(remindResultText({ ok: 0, pruneAlready: left.already.length })).toBe('이번 엑셀에서 빠진 수업은 이미 덜어 내져 있습니다 1건.');
  });

  it('목록에 없거나 이미 갔으면 gone → 직접 알리라는 줄(다시 걸기 할 일이 아님)', () => {
    expect(pruneRetryLeft(only, [], plan([]))).toEqual({ already: [], gone: only });
    const sent = [row('1', { Title: '선생A', ToEmail: 'a@x', Message: aRow().message }, true)];
    expect(sent[0].sent).toBe(true);
    expect(pruneRetryLeft(only, sent, plan([]))).toEqual({ already: [], gone: only });
    const t = pruneFailText([{ who: '선생A 12/10(목)', cause: PRUNE_GONE_MSG, retry: false, key: only[0] }]);
    expect(t).toContain('그분께 직접 알려 주세요');
    expect(t).not.toContain('다시 걸기');
  });

  it('화면: 빈 계획이어도 남은 열쇠·이어 갈 할 일이 있으면 결과를 보임', () => {
    const v = readSrc('components/ClassChangeView.tsx');
    expect(v).toContain('pruneRetryLeft(pruneOnly, queued, plan)');
    expect(v).toContain('if (remindHasNews(withCarry(r, carry))) show(r);');
    // 이어 붙이기는 show 안에서 한 번만(두 번 더하면 '이미 보냄' 수·지우지 못한 줄이 겹침)
    const i = v.indexOf('const saveReminders = async');
    const body = v.slice(i, v.indexOf('const retryReminders = async', i));
    expect(count(body, 'withCarry(')).toBe(2);
    expect(body).not.toMatch(/show\(withCarry|show\(empty\)/);
  });
});
