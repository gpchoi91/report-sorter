/**
 * 23회차 g1 시험(수업 변경 당일 알림의 확인 창·결과 막대 글과 막대 색. 실제 학교 시스템에는 보내지 않는다. 이름·메일은 지어낸 값)
 *  R23C-1·R23U-1  여러 날 결강 중 7:20 뒤 다음 날 엑셀만 올리는 평소 작업: 오늘 날짜가 없는 엑셀(dayGone)이라도 고친 엑셀이라는 근거가
 *                 없으면 경고가 아닌 참고 줄("다른 날 엑셀만 올린 것이면 그대로 두셔도 됩니다"). 고친 엑셀 모양은 지금처럼 경고
 *  R23F-1         오늘 날짜는 남았는데 한 선생님의 바뀐 수업이 통째로 빠진 고친 수업변경 시간표: 7:20 뒤 이미 안내받은 분을 참고로 알림(표시·지우기 없음),
 *                 7:20 전 아직 안 간 그 알림은 '그대로 갑니다, 취소됐으면 지워 주세요' 참고 줄(지우지 않음).
 *                 (24회차: 보강수업 현황은 결강 선생님 한 분에 파일 하나라 이 안내는 수업변경 시간표에만. 입력은 실제 파서로 읽은 주간 시간표)
 *  (참고)         표시한 분을 아침 채팅 맞추기에 넣지 않음(7:20 뒤에는 오늘 날짜를 거르므로 하는 일이 없었음), 보낸 기록 끝 안내에 '받은 채팅에는 없음'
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
  parseChangeWorkbook,
  goneSourceKeys,
  goneSourceReminders,
  goneSourceRemindText,
  goneSourceText,
  planReminders,
  remindKey,
  remindResultText,
  sendConfirmText,
  staleReminders,
  QUIET_SENT_AT
} from '../services/classChange';
import { digestDates } from '../services/todayDigest';
import {
  IPruneFail,
  IRemindCarry,
  OTHER_DAY_OK_MSG,
  PRUNE_SRC_GONE_MSG,
  PRUNE_TODAY_GONE_MSG,
  SPLIT_OK_MSG,
  pruneFailText,
  pruneWarns,
  remindCarry,
  remindHasNews,
  sentTodayFail,
  toQueued,
  withCarry
} from '../services/remindQueue';
import { IScheduleGrid } from '../services/schedule';

const readSrc = (rel: string): string => fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter', rel), 'utf8');

/** 오늘(목), 내일(금) */
const D = '2026-12-10';
const D2 = '2026-12-11';
const hr = (): string | undefined => undefined;
/** absent 결강 period교시를 sub가 보강(date 날) */
const cov = (absent: string, sub: string, period: number, date: string = D): IChange[] => [
  { date, period, kind: 'cover', teacher: sub, other: absent, grade: 1, cls: 2 },
  { date, period, kind: 'out', teacher: absent, other: sub, grade: 1, cls: 2 }
];
const mail: { [name: string]: string } = { 선생A: 'a@x', 선생B: 'b@x', 선생C: 'c@x', 선생D: 'd@x', 선생E: 'e@x', 선생F: 'f@x', 담임J: 'j@x' };
type Hr = (g: number, c: number) => string | undefined;
type Items = { notice: ReturnType<typeof buildNotices>[0]; email: string; dates: string[] }[];
/** 화면과 같이 당일 알림은 바뀐 분·담임만(원래 선생님은 빼고), from부터. h = 담임 찾기(기본은 담임 없음) */
const items = (changes: IChange[], from: string = D, h: Hr = hr): Items =>
  buildNotices(changes, h)
    .filter((n) => n.roles.indexOf('changed') >= 0 || n.roles.indexOf('homeroom') >= 0)
    .map((n) => ({ notice: n, email: mail[n.name], dates: Object.keys(n.byDate).filter((d) => d >= from) }));
type Q = ReturnType<typeof toQueued>[0];
type Raw = Parameters<typeof toQueued>[0][0];

/** who의 date 알림 줄(changes로 만든 내용)의 목록 모습. sent = 보냄 = 예 */
const rawRow = (id: string, who: string, changes: IChange[], date: string, sent: boolean, h: Hr = hr): Raw => {
  const p = planReminders({ items: items(changes, date, h), queued: [], sources: changeSources(changes), sender: '담당' });
  const a = p.add.find((x) => x.email === mail[who] && x.date === date)!;
  const f = a.fields as { Title: string; Message: string };
  return {
    id,
    eTag: `"{ab12cd34-0000-4000-8000-0000000000${id.padStart(2, '0')}},1"`,
    fields: { Title: f.Title, NotifyDate: date, ToEmail: mail[who], Message: f.Message, Sender: '담당', Sent: sent }
  };
};
/** 7:20 뒤 화면이 읽는 모습(오늘 보낸 줄도 sent로) */
const read = (rows: Raw[]): Q[] => toQueued(rows, D, D);
/** 7:20 전 화면이 읽는 모습(보낸 줄은 읽지 않음) */
const readEarly = (rows: Raw[]): Q[] => toQueued(rows, D);

/** 화면과 같은 계획. late = 7:20 뒤(quiet = 오늘, sentDates = 엑셀에 없는 quiet 날짜). only = 다시 걸기 */
const plan = (changes: IChange[], queued: Q[], o: { late?: boolean; protect?: string[]; only?: string[]; hr?: Hr } = {}): ReturnType<typeof planReminders> => {
  const dates = Array.from(new Set(changes.map((c) => c.date))).sort();
  const quiet = o.late === false ? [] : [D];
  return planReminders({
    items: items(changes, D, o.hr),
    queued,
    sources: changeSources(changes),
    sender: '담당',
    quiet,
    prune: {
      dates: dates.filter((d) => d >= D),
      protect: o.protect || [],
      sentDates: quiet.filter((d) => dates.indexOf(d) < 0),
      ...(o.only ? { only: o.only } : {})
    }
  });
};
/** 화면과 같이 sentPruned → 결과 줄 */
const fails = (p: ReturnType<typeof planReminders>): IPruneFail[] =>
  p.sentPruned.map((x) => sentTodayFail(`${x.name} ${dateLabel(x.date)}`, remindKey(x.email, x.date), x));

// ---------------------------------------------------------------- R23C-1 / R23U-1

describe('R23C-1·R23U-1 7:20 뒤 다음 날 엑셀만 올리는 평소 작업은 경고가 아닌 참고', () => {
  /** 어제 올린 오늘 엑셀: 선생C 결강 3교시 선생A, 5교시 선생B(7:30 알림 감) */
  const today = [...cov('선생C', '선생A', 3), ...cov('선생C', '선생B', 5)];
  /** 오늘 15:00 내일 엑셀: 선생C 둘째 날 3교시 선생A, 5교시 선생D */
  const tomorrow = [...cov('선생C', '선생A', 3, D2), ...cov('선생C', '선생D', 5, D2)];
  const sentRows = (): Q[] => read([rawRow('1', '선생A', today, D, true), rawRow('2', '선생B', today, D, true)]);

  it('올리기 전 목록에 선생C의 내일 알림이 없으면(처음 올리는 내일 엑셀) dayGone은 otherDay(참고): 지우기·고치기·표시 없음', () => {
    const p = plan(tomorrow, sentRows());
    expect(p.sentPruned).toEqual([
      { id: '1', name: '선생A', email: 'a@x', date: D, dayGone: true, otherDay: true },
      { id: '2', name: '선생B', email: 'b@x', date: D, dayGone: true, otherDay: true }
    ]);
    expect(p.remove).toEqual([]);
    expect(p.update).toEqual([]);
    expect(p.sentPruned.some((x) => !!x.message)).toBe(false);
  });

  it('결과 줄은 참고(note)라 결과 막대를 경고로 올리지 않고, 글에 "다른 날 엑셀만 올린 것이면 그대로 두셔도 됩니다"', () => {
    const f = fails(plan(tomorrow, sentRows()));
    expect(f.every((x) => x.note && x.otherDay && x.dayGone && x.cause === PRUNE_TODAY_GONE_MSG)).toBe(true);
    expect(pruneWarns(f)).toBe(false);
    expect(pruneFailText(f)).toBe(
      `이번 엑셀에 없는 오늘 수업 변경을 오늘 알림이나 앞서 보낸 채팅으로 이미 안내받은 2명(선생A 12월 10일(목), 선생B 12월 10일(목)): 오늘 것이 취소됐으면 그분께 직접 알려 주세요. ${OTHER_DAY_OK_MSG}`
    );
    // 막대에는 그대로 보임(참고 줄)
    expect(remindHasNews({ pruneFailed: f })).toBe(true);
    // 다시 걸기 결과에도 이어 붙음
    expect(withCarry<IRemindCarry>({}, remindCarry({ pruneFailed: f })).pruneFailed).toEqual(f);
  });

  it('확인 창도 같은 참고 글', () => {
    const p = plan(tomorrow, sentRows());
    const c = sendConfirmText({ n: 2, attach: false, remindCount: 2, already: 0, sentPruned: p.sentPruned, todaySkipped: false });
    expect(c).toContain(
      `• 이번 엑셀에 오늘 날짜가 없습니다. 오늘 알림이나 앞서 보낸 채팅으로 오늘 수업 변경을 이미 안내받은 2명(선생A, 선생B)께는 오늘 것이 취소됐으면 직접 알려야 합니다. ${OTHER_DAY_OK_MSG}`
    );
    expect(c.split('이번 엑셀에 오늘 날짜가 없습니다').length - 1).toBe(1);
  });

  it('어제 엑셀을 다시 올림(지난 날짜만): 참고', () => {
    const yesterday = cov('선생C', '선생A', 3, '2026-12-09');
    const p = plan(yesterday, read([rawRow('1', '선생A', [...yesterday, ...cov('선생C', '선생A', 3)], D, true)]));
    expect(p.sentPruned.map((x) => [x.email, !!x.dayGone, !!x.otherDay])).toEqual([['a@x', true, true]]);
    expect(pruneWarns(fails(p))).toBe(false);
  });

  it('고친 엑셀 모양(07:00 오늘·내일 엑셀을 07:40에 내일만으로 고침: 선생C의 내일 알림이 이미 있음)은 지금처럼 경고', () => {
    const first = [...today, ...tomorrow];
    const q = [...sentRows(), ...read([rawRow('3', '선생D', first, D2, false)])];
    const p = plan(tomorrow, q);
    expect(p.sentPruned.map((x) => [x.email, !!x.dayGone, !!x.otherDay])).toEqual([
      ['a@x', true, false],
      ['b@x', true, false]
    ]);
    const f = fails(p);
    expect(pruneWarns(f)).toBe(true);
    expect(pruneFailText(f)).not.toContain(OTHER_DAY_OK_MSG);
    const c = sendConfirmText({ n: 2, attach: false, remindCount: 2, already: 0, sentPruned: p.sentPruned, todaySkipped: false });
    expect(c).not.toContain(OTHER_DAY_OK_MSG);
  });

  it('근거는 빠질 줄과 같은 출처만 셈: 다른 결강(선생E)의 내일 알림이 있어도 참고', () => {
    const q = [...sentRows(), ...read([rawRow('3', '선생F', cov('선생E', '선생F', 2, D2), D2, false)])];
    expect(plan(tomorrow, q).sentPruned.every((x) => x.otherDay)).toBe(true);
  });

  it('오늘 수업이 실제로 빠진 엑셀(오늘 날짜 있음, dayGone 아님)은 여전히 경고', () => {
    const fixed = cov('선생C', '선생E', 3); // 선생A의 3교시를 선생E가
    const p = plan(fixed, read([rawRow('1', '선생A', today, D, true)]));
    expect(p.sentPruned.map((x) => [x.email, !!x.dayGone, !!x.otherDay, !!x.srcGone])).toEqual([['a@x', false, false, false]]);
    expect(pruneWarns(fails(p))).toBe(true);
  });

  it('pruneWarns: 다시 할 줄·이미 안내받은 줄·빈 목록', () => {
    expect(pruneWarns(undefined)).toBe(false);
    expect(pruneWarns([])).toBe(false);
    expect(pruneWarns([{ who: 'x', cause: 'c', retry: true, key: 'k' }])).toBe(true);
    expect(pruneWarns([sentTodayFail('x', 'k')])).toBe(true);
    expect(pruneWarns([sentTodayFail('x', 'k', true)])).toBe(true); // 예전 모양(불린)은 경고 그대로
    expect(pruneWarns([sentTodayFail('x', 'k', { dayGone: true, otherDay: true })])).toBe(false);
  });

  it('화면: 막대 색은 pruneWarns로, 결과 줄에는 sentPruned 항목을 그대로 넘김', () => {
    const v = readSrc('components/ClassChangeView.tsx');
    expect(v).toContain('remindResult.failed || pruneWarns(remindResult.pruneFailed) || remindResult.notRemoved || remindResult.sentBefore');
    expect(v).not.toContain('remindResult.failed || remindResult.pruneFailed ||');
    expect(v).toContain('sentTodayFail(`${x.name} ${dateLabel(x.date)}`, remindKey(x.email, x.date), x)');
  });
});

// ---------------------------------------------------------------- R23F-1

/** 수업변경 시간표(주간)의 요일 머리(12/7 월 ~ 12/11 금: 목 = 오늘 D, 금 = 내일 D2) */
const WEEK = ['월(7)', '화(8)', '수(9)', '목(10)', '금(11)'];
/** 학기 시간표(비교 기준): 지어낸 선생님 모두 빈 시간 */
const BASE: IScheduleGrid = { sheet: '교사', title: '', kind: 'teacher', periods: 7, rows: ['선생A', '선생B', '선생E'].map((name) => ({ name, slots: [] })) };
/** 한 선생님 블록. cells = { 교시: [월, 화, 수, 목, 금] } */
const blk = (name: string, cells: { [p: number]: string[] }): string[][] => {
  const out = [[name, ...WEEK]];
  for (let p = 1; p <= 7; p++) out.push([`${p}교시`, ...(cells[p] || ['', '', '', '', ''])]);
  return out;
};
const thu = (t: string): string[] => ['', '', '', t, ''];
const fri = (t: string): string[] => ['', '', '', '', t];
/** 실제 파서(parseChangeWorkbook)로 읽은 수업변경 시간표의 바뀐 수업 */
const diffBook = (...blocks: string[][][]): IChange[] => {
  const r = parseChangeWorkbook([{ name: '교사', rows: ([] as string[][]).concat(...blocks) }], BASE, new Date(2026, 11, 9));
  if (r.format !== 'diff' || !r.changes.length) throw new Error(`수업변경 시간표로 읽지 못함: ${r.warnings.join(' ')}`);
  return r.changes;
};
/** 1학년 4반 담임 = 담임J */
const hrJ: Hr = (g, c) => (g === 1 && c === 4 ? '담임J' : undefined);

describe('R23F-1 오늘 날짜는 남았는데 한 선생님의 바뀐 수업이 통째로 빠진 고친 수업변경 시간표', () => {
  /** 07:00: 오늘 선생A 3교시 102 국어 들어감, 선생B 5교시 104 수학 들어감 */
  const first = diffBook(blk('선생A', { 3: thu('102 국어') }), blk('선생B', { 5: thu('104 수학') }));
  /** 선생A의 변경 취소: 선생B 블록만 */
  const fixed = diffBook(blk('선생B', { 5: thu('104 수학') }));

  it('실제 파서 입력 모양: 출처는 선생님마다 "변경"', () => {
    expect(changeSources(first)).toEqual([`${D}|변경|선생A`, `${D}|변경|선생B`]);
    expect(changeSources(fixed)).toEqual([`${D}|변경|선생B`]);
  });

  it('7:20 뒤: 이미 안내받은 선생A를 sentPruned(srcGone)로, 지우기·고치기·(취소) 표시 없음', () => {
    const q = read([rawRow('1', '선생A', first, D, true), rawRow('2', '선생B', first, D, true)]);
    const p = plan(fixed, q);
    expect(p.sentPruned).toEqual([{ id: '1', name: '선생A', email: 'a@x', date: D, srcGone: ['변경|선생A'] }]);
    expect(p.remove).toEqual([]);
    expect(p.update).toEqual([]);
    expect(p.add).toEqual([]);
    expect(p.same).toBe(1); // 선생B 그대로
  });

  it('7:20 뒤 결과·확인 창: "그 수업 변경이 취소됐으면 직접 알려 주세요" 참고(경고로 올리지 않음)', () => {
    const p = plan(fixed, read([rawRow('1', '선생A', first, D, true), rawRow('2', '선생B', first, D, true)]));
    const f = fails(p);
    expect(f[0]).toMatchObject({ cause: PRUNE_SRC_GONE_MSG, retry: false, sentToday: true, srcGone: ['변경|선생A'], note: true });
    expect(pruneWarns(f)).toBe(false);
    expect(pruneFailText(f)).toBe(
      `이번 엑셀에 없는 수업 변경(선생A 선생님)의 오늘 수업 변경을 오늘 알림이나 앞서 보낸 채팅으로 이미 안내받은 1명(선생A 12월 10일(목)): 그 수업 변경이 취소됐으면 그분께 직접 알려 주세요. ${SPLIT_OK_MSG}`
    );
    const c = sendConfirmText({ n: 1, attach: false, remindCount: 0, already: 0, same: 1, sentPruned: p.sentPruned, todaySkipped: true });
    expect(c).toContain(
      `• 이번 엑셀에 없는 수업 변경(선생A 선생님)의 오늘 수업 변경을 오늘 알림이나 앞서 보낸 채팅으로 이미 안내받은 1명(선생A)께는 그 수업 변경이 취소됐으면 직접 알려야 합니다. ${SPLIT_OK_MSG}`
    );
    expect(c).not.toContain('오늘 수업이 이번 엑셀에서 빠진');
    expect(withCarry<IRemindCarry>({}, remindCarry({ pruneFailed: f })).pruneFailed).toEqual(f);
  });

  it('이번 채팅을 받는 분(담임J가 선생B 변경으로 다시 받음)도 선생A 변경은 이번 채팅에 적히지 않아 알림', () => {
    const a = diffBook(blk('선생A', { 3: thu('104 국어') }), blk('선생B', { 5: thu('104 수학') }));
    const q = read([rawRow('1', '선생A', a, D, true, hrJ), rawRow('3', '담임J', a, D, true, hrJ)]);
    expect(q.find((x) => x.email === 'j@x')!.lines.length).toBe(2); // 담임J의 한 알림에 선생A·선생B 줄
    // 고친 시간표: 선생A를 빼고 선생B가 4반 6교시도 들어감(담임J는 이번 채팅으로 선생B 줄을 다시 받음)
    const p = plan(diffBook(blk('선생B', { 5: thu('104 수학'), 6: thu('104 수학') })), q, { hr: hrJ });
    expect(p.sentPruned.map((x) => [x.email, x.srcGone]).sort()).toEqual([
      ['a@x', ['변경|선생A']],
      ['j@x', ['변경|선생A']]
    ]);
    // 받는 분 갈래의 내용 고치기(보냄 그대로)는 지금처럼: 선생A 줄은 출처가 이번 엑셀에 없어 그대로 남음
    const u = p.update.find((x) => x.email === 'j@x')!;
    expect(String(u.fields.Message)).toContain('선생A 선생님 국어 들어옴');
  });

  it('위에서 이미 알린 분(오늘 수업이 빠짐)은 한 번만, 받는 분에서 끈 분(protect)·다시 걸기(only)는 셈하지 않음', () => {
    // 담임J의 알림에 선생A(빠짐)와 선생B(남음) 줄. 고친 시간표는 선생A를 빼고 선생B의 4반 수업도 1반으로 옮김(담임J는 이번에 받지 않음)
    const a = diffBook(blk('선생A', { 3: thu('104 국어') }), blk('선생B', { 5: thu('104 수학') }));
    const moved = diffBook(blk('선생B', { 5: thu('101 수학') }));
    const p = plan(moved, read([rawRow('3', '담임J', a, D, true, hrJ)]), { hr: hrJ });
    const j = p.sentPruned.filter((x) => x.email === 'j@x');
    expect(j.length).toBe(1);
    expect(j[0].srcGone).toBeUndefined();
    const q = read([rawRow('1', '선생A', first, D, true)]);
    expect(plan(fixed, q, { protect: ['A@x'] }).sentPruned).toEqual([]);
    expect(plan(fixed, q, { only: ['a@x|' + D] }).sentPruned).toEqual([]);
  });

  it('선생A가 이번 엑셀 다른 날에 있거나(지금 동작 그대로), 오늘 날짜가 없거나(dayGone 쪽), 이미 (취소) 표시된 줄이면 srcGone 아님', () => {
    const q = read([rawRow('1', '선생A', first, D, true)]);
    expect(plan(diffBook(blk('선생A', { 2: fri('101 국어') }), blk('선생B', { 5: thu('104 수학') })), q).sentPruned).toEqual([]);
    expect(plan(diffBook(blk('선생B', { 5: fri('104 수학') })), q).sentPruned).toEqual([]);
    const marked = cancelMarkedHtml(q[0].message, q[0].lines)!;
    const q2 = read([{ ...rawRow('1', '선생A', first, D, true), fields: { ...rawRow('1', '선생A', first, D, true).fields, Message: marked } }]);
    expect(plan(fixed, q2).sentPruned).toEqual([]);
  });

  it('보강 엑셀을 올렸다고 수업변경 시간표에서 온 줄(다른 종류)을, 수업변경 시간표를 올렸다고 보강 줄을 없다고 세지 않음', () => {
    const coverBook = parseChangeWorkbook(
      [{ name: '보강', rows: [['가가T 보강수업 현황'], ['날짜', '교시', '학반', '과목', '보강수업선생님'], ['2026-12-10', '2', '103', '국어', '선생E']] }],
      undefined,
      new Date(2026, 11, 9)
    ).changes;
    const changed = read([rawRow('1', '선생A', first, D, true)])[0];
    expect(goneSourceKeys(changed.lines, '선생A', changeSources(coverBook))).toEqual([]);
    expect(plan(coverBook, [changed]).sentPruned).toEqual([]);
    expect(goneSourceReminders([{ ...changed, sent: false }], coverBook, D)).toEqual([]);
    // 같은 종류(변경)의 출처가 이번 엑셀에 있으면 셈
    expect(goneSourceKeys(changed.lines, '선생A', changeSources(fixed))).toEqual(['변경|선생A']);
    // 보강 줄(결강 가가)만 있는 알림은 수업변경 시간표를 올려도 세지 않음
    const covered = read([rawRow('5', '선생E', coverBook, D, true)])[0];
    expect(goneSourceKeys(covered.lines, '선생E', changeSources(fixed))).toEqual([]);
    expect(plan(fixed, [covered]).sentPruned).toEqual([]);
    expect(goneSourceReminders([{ ...covered, sent: false }], fixed, D)).toEqual([]);
  });

  it('7:20 전: 아직 안 간 선생A 알림은 지우지 않고 "그대로 갑니다, 취소됐으면 지워 주세요" 참고 줄', () => {
    const q = readEarly([rawRow('1', '선생A', first, D, false), rawRow('2', '선생B', first, D, false)]);
    const p = plan(fixed, q, { late: false });
    expect(p.remove).toEqual([]);
    expect(p.update).toEqual([]);
    expect(p.sentPruned).toEqual([]);
    // 이 엑셀에 없는 날의 예전 알림이 아님(날짜는 엑셀에 있음)
    expect(staleReminders(q, fixed)).toEqual([]);
    const g = goneSourceReminders(q, fixed, D);
    expect(g).toEqual([{ id: '1', name: '선생A', email: 'a@x', date: D, from: ['변경|선생A'] }]);
    const t = goneSourceRemindText(g);
    expect(t).toBe(
      `이번 엑셀에 없는 수업 변경(선생A 선생님)이 적힌 예약 알림 1건(12/10 선생A)은 그날 아침 그대로 갑니다. 그 수업 변경이 취소됐으면 '📬 예약된 당일 알림'에서 지워 주세요. ${SPLIT_OK_MSG}`
    );
    const c = sendConfirmText({ n: 1, attach: false, remindCount: 1, already: 0, same: 1, goneSrc: g, todaySkipped: false });
    expect(c).toContain(`• ${t}`);
    // 결과 막대: 이것만 있어도 막대가 뜨고 '예약할 당일 알림이 없습니다'로 시작하지 않음, 다시 걸기에도 이어 붙음
    expect(remindHasNews({ goneSrc: g })).toBe(true);
    expect(remindResultText({ ok: 0, goneSrc: g })).toBe('');
    expect(withCarry<IRemindCarry>({}, remindCarry({ goneSrc: g })).goneSrc).toEqual(g);
    expect(withCarry<IRemindCarry>({ goneSrc: [] }, { goneSrc: g }).goneSrc).toEqual(g);
  });

  it('7:20 전 참고 줄은 이번 엑셀 날짜의 안 간 알림만(보낸 줄·멈춘 줄·지난 날 아님), 내일 것도 셈', () => {
    const tomorrowA = diffBook(blk('선생A', { 4: fri('102 국어') }));
    const eOnly = diffBook(blk('선생E', { 2: thu('103 영어') }));
    const q: Q[] = [
      ...readEarly([rawRow('1', '선생A', first, D, false)]),
      { ...readEarly([rawRow('3', '선생A', tomorrowA, D2, false)])[0], id: '3' },
      { ...readEarly([rawRow('4', '선생E', eOnly, D, false)])[0], gaveUp: true }
    ];
    const both = diffBook(blk('선생B', { 5: ['', '', '', '104 수학', '104 수학'] }));
    expect(goneSourceReminders(q, both, D).map((x) => [x.id, x.date])).toEqual([
      ['1', D],
      ['3', D2]
    ]);
    expect(goneSourceReminders(q, both, D2).map((x) => x.id)).toEqual(['3']);
    expect(goneSourceReminders(q, [], D)).toEqual([]);
  });

  it('출처 글: 종류·이름 묶기', () => {
    expect(goneSourceText(['보강|선생C'])).toBe('결강(선생C 선생님)');
    expect(goneSourceText(['변경|선생E', '보강|선생C'])).toBe('결강·수업 변경(선생E, 선생C 선생님)');
    expect(goneSourceText(['보강|가', '보강|나', '보강|다', '보강|라'])).toBe('결강(가, 나, 다 등 선생님)');
  });

  it('화면: 확인 창·결과에 goneSourceReminders를 넘기고 결과 막대에 예약 목록 링크와 함께 보임', () => {
    const v = readSrc('components/ClassChangeView.tsx');
    expect(v).toContain('const goneSrc = prune ? goneSourceReminders(queued, changes, dateKey(at), { weeks, update: plan.update }) : [];');
    expect(v).toContain('goneSrc = goneSourceReminders(queued, changes, dateKey(at), { weeks, update: plan.update });');
    expect(v).toMatch(/goneSrc,\s+stale,\s+sentPruned,\s+todaySkipped/);
    expect((v.match(/goneSrc: goneSrc\.length \? goneSrc : undefined,/g) || []).length).toBe(2);
    expect(v).toContain('{goneSourceRemindText(remindResult.goneSrc)}');
  });
});

// ---------------------------------------------------------------- (참고)

describe('(참고) 아침 채팅 맞추기·보낸 기록 끝 안내', () => {
  it('(취소) 표시는 7:20 뒤 오늘 줄뿐이고, 아침 채팅 맞추기는 7:20 뒤 오늘을 거름 → 표시한 분을 대상에 넣지 않음', () => {
    // refreshDigests의 cut = digestDates(now, 1)[0]: 7:40이면 내일(평일)부터
    expect(digestDates(new Date(2026, 11, 10, 7, 40), 1)[0]).toBe(D2);
    expect(digestDates(new Date(2026, 11, 10, 7, 10), 1)[0]).toBe(D);
    const v = readSrc('components/ClassChangeView.tsx');
    expect(v).toContain('[...plan.update, ...plan.remove].forEach((x: { email: string; date: string }) => {');
    expect(v).not.toContain('...marked]');
    expect(v).not.toContain('!f.marked');
  });

  it("보낸 기록 끝 안내: 받은 채팅에는 (취소) 표시가 없음을 밝히고, 한 번만 붙음", () => {
    expect(CANCEL_NOTE).toContain('그분이 받은 채팅에는 없습니다');
    expect(CANCEL_NOTE).toContain('앱이 붙인 것');
    const q = read([rawRow('1', '선생A', cov('선생C', '선생A', 3), D, true)]);
    const once = cancelMarkedHtml(q[0].message, q[0].lines)!;
    expect(once.split(CANCEL_NOTE).length - 1).toBe(1);
    expect(QUIET_SENT_AT).toBe('보내지 않음');
  });
});
