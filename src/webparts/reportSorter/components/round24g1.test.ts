/**
 * 24회차 g1 시험(수업 변경 당일 알림의 '이번 엑셀에 없는 …' 안내. 실제 학교 시스템에는 보내지 않는다. 이름·메일은 지어낸 값).
 * 입력은 모두 실제 파서(parseChangeWorkbook)로 읽은 실제 모양: 보강수업 현황은 결강 선생님 한 분에 파일 하나, 수업변경은 주간 시간표.
 *  R24C-1  결강 선생님마다 보강수업 현황을 따로 올리는 평소 작업에서 둘째 파일부터 앞서 올린 결강의 알림이 '이번 엑셀에 없는 결강'으로
 *          나오지 않음(7:20 전·뒤·여러 날). 이 안내는 수업변경 시간표에만 남고, 7:20 전 글에도 '나눠 올린 것이면 그대로'
 *  R24U-2  7:20 전 안내에서 다른 수업 안내도 함께 적힌 알림은 '지워 주세요'가 아니라 '지우지 말고 그분께 직접 알려 주세요'(쓰기 없음)
 */
import * as fs from 'fs';
import * as path from 'path';
import {
  IChange,
  buildNotices,
  changeSources,
  dateLabel,
  goneSourceKeys,
  goneSourceReminders,
  goneSourceRemindText,
  parseChangeWorkbook,
  planReminders,
  remindKey,
  sendConfirmText,
  staleReminders
} from '../services/classChange';
import { IRemindCarry, PRUNE_SRC_GONE_MSG, SPLIT_OK_MSG, pruneFailText, pruneWarns, remindCarry, remindHasNews, sentTodayFail, toQueued, withCarry } from '../services/remindQueue';
import { IScheduleGrid } from '../services/schedule';

const readSrc = (rel: string): string => fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter', rel), 'utf8');

/** 오늘(목), 내일(금). 엑셀을 읽는 날은 그 전날(수) */
const D = '2026-12-10';
const D2 = '2026-12-11';
const READ_ON = new Date(2026, 11, 9);
const mail: { [name: string]: string } = { 선생A: 'a@x', 선생B: 'b@x', 선생E: 'e@x', 담임J: 'j@x', 담임K: 'k@x' };
/** 1학년 2반 담임 = 담임J, 4반 = 담임K */
const hr = (g: number, c: number): string | undefined => (g === 1 && c === 2 ? '담임J' : g === 1 && c === 4 ? '담임K' : undefined);

/** 실제 파서로 읽은 보강수업 현황(결강 선생님 한 분에 파일 하나). rows = [날짜, 교시, 학반, 과목, 보강수업선생님] */
const coverBook = (absent: string, rows: string[][]): IChange[] => {
  const r = parseChangeWorkbook([{ name: '보강', rows: [[`${absent}T 보강수업 현황`], ['날짜', '교시', '학반', '과목', '보강수업선생님'], ...rows] }], undefined, READ_ON);
  if (r.format !== 'cover' || r.absent !== absent || !r.changes.length) throw new Error(`보강수업 현황으로 읽지 못함: ${r.warnings.join(' ')}`);
  return r.changes;
};

const WEEK = ['월(7)', '화(8)', '수(9)', '목(10)', '금(11)'];
const BASE: IScheduleGrid = { sheet: '교사', title: '', kind: 'teacher', periods: 7, rows: ['선생A', '선생B', '선생E'].map((name) => ({ name, slots: [] })) };
/** 수업변경 시간표 한 선생님 블록. cells = { 교시: [월, 화, 수, 목, 금] } */
const blk = (name: string, cells: { [p: number]: string[] }): string[][] => {
  const out = [[name, ...WEEK]];
  for (let p = 1; p <= 7; p++) out.push([`${p}교시`, ...(cells[p] || ['', '', '', '', ''])]);
  return out;
};
const thu = (t: string): string[] => ['', '', '', t, ''];
/** 실제 파서로 읽은 수업변경 시간표(주간) */
const diffBook = (...blocks: string[][][]): IChange[] => {
  const r = parseChangeWorkbook([{ name: '교사', rows: ([] as string[][]).concat(...blocks) }], BASE, READ_ON);
  if (r.format !== 'diff' || !r.changes.length) throw new Error(`수업변경 시간표로 읽지 못함: ${r.warnings.join(' ')}`);
  return r.changes;
};

type Items = { notice: ReturnType<typeof buildNotices>[0]; email: string; dates: string[] }[];
/** 화면과 같이 당일 알림은 바뀐 분·담임(원래 선생님은 빼고), from부터 */
const items = (changes: IChange[], from: string = D): Items =>
  buildNotices(changes, hr)
    .filter((n) => n.roles.indexOf('changed') >= 0 || n.roles.indexOf('homeroom') >= 0)
    .map((n) => ({ notice: n, email: mail[n.name], dates: Object.keys(n.byDate).filter((d) => d >= from) }));
type Q = ReturnType<typeof toQueued>[0];
type Raw = Parameters<typeof toQueued>[0][0];
let seq = 0;
/** 그 엑셀을 올려 생긴 who의 date 알림(목록 모습). sent = 보냄 = 예 */
const rawRow = (who: string, changes: IChange[], date: string, sent: boolean): Raw => {
  const p = planReminders({ items: items(changes, date), queued: [], sources: changeSources(changes), sender: '담당' });
  const a = p.add.find((x) => x.email === mail[who] && x.date === date);
  if (!a) throw new Error(`${who} ${date} 알림 없음`);
  const f = a.fields as { Title: string; Message: string };
  const id = String(++seq);
  return { id, eTag: `"{ab12cd34-0000-4000-8000-0000000000${id.padStart(2, '0')}},1"`, fields: { Title: f.Title, NotifyDate: date, ToEmail: mail[who], Message: f.Message, Sender: '담당', Sent: sent } };
};
/** 그 엑셀로 걸린 알림 모두(바뀐 분·담임) */
const rowsOf = (changes: IChange[], sent: boolean): Raw[] =>
  items(changes, '0000').reduce<Raw[]>((all, it) => all.concat(it.dates.map((d) => rawRow(it.notice.name, changes, d, sent && d === D))), []);
/** 7:20 뒤 화면이 읽는 모습(오늘 보낸 줄도) / 7:20 전 */
const read = (rows: Raw[]): Q[] => toQueued(rows, D, D);
const readEarly = (rows: Raw[]): Q[] => toQueued(rows, D);

/** 화면과 같은 계획(처음 보낼 때). late = 7:20 뒤 */
const plan = (changes: IChange[], queued: Q[], late: boolean): ReturnType<typeof planReminders> => {
  const dates = Array.from(new Set(changes.map((c) => c.date))).sort();
  const quiet = late ? [D] : [];
  return planReminders({
    items: items(changes),
    queued,
    sources: changeSources(changes),
    sender: '담당',
    quiet,
    prune: { dates: dates.filter((d) => d >= D), protect: [], sentDates: quiet.filter((d) => dates.indexOf(d) < 0) }
  });
};
const fails = (p: ReturnType<typeof planReminders>): ReturnType<typeof sentTodayFail>[] =>
  p.sentPruned.map((x) => sentTodayFail(`${x.name} ${dateLabel(x.date)}`, remindKey(x.email, x.date), x));
/** 화면과 같은 확인 창(7:20 전 참고 줄은 goneSourceReminders, 날짜는 올린 날부터) */
const confirm = (changes: IChange[], queued: Q[], late: boolean, from: string = D): string => {
  const p = plan(changes, queued, late);
  const g = goneSourceReminders(queued, changes, from);
  return sendConfirmText({ n: 1, attach: false, remindCount: p.add.length, already: 0, same: p.same, goneSrc: g, sentPruned: p.sentPruned, todaySkipped: late });
};

// ---------------------------------------------------------------- R24C-1

describe('R24C-1 보강수업 현황을 결강 선생님마다 따로 올리는 평소 작업', () => {
  /** 가가 결강: 3교시 1학년 2반 선생A, 4교시 1학년 4반 선생E */
  const gaga = coverBook('가가', [['2026-12-10', '3', '102', '국어', '선생A'], ['2026-12-10', '4', '104', '국어', '선생E']]);
  /** 나나 결강: 5교시 1학년 4반 선생B */
  const nana = coverBook('나나', [['2026-12-10', '5', '104', '수학', '선생B']]);
  /** 늦은 병가 다다: 6교시 1학년 2반 선생E */
  const dada = coverBook('다다', [['2026-12-10', '6', '102', '과학', '선생E']]);

  it('실제 파서: 보강수업 현황 한 파일은 결강 선생님 한 분(출처 하나)', () => {
    expect(changeSources(gaga)).toEqual([`${D}|보강|가가`]);
    expect(changeSources(nana)).toEqual([`${D}|보강|나나`]);
    // 시트를 둘 넣으면 둘 다 읽고 출처는 결강 선생님마다 따로(DUT-2: 둘째 시트를 말없이 버리지 않음)
    const two = parseChangeWorkbook(
      [
        { name: '가가', rows: [['가가T 보강수업 현황'], ['날짜', '교시', '학반', '과목', '보강수업선생님'], ['2026-12-10', '3', '102', '국어', '선생A']] },
        { name: '나나', rows: [['나나T 보강수업 현황'], ['날짜', '교시', '학반', '과목', '보강수업선생님'], ['2026-12-10', '5', '104', '수학', '선생B']] }
      ],
      undefined,
      READ_ON
    );
    expect(changeSources(two.changes)).toEqual([`${D}|보강|가가`, `${D}|보강|나나`]);
  });

  it('7:20 전(전날 오후·아침 일찍): 나나 파일을 올려도 가가 결강 알림을 "이번 엑셀에 없는 결강"으로 세지 않음', () => {
    const q = readEarly(rowsOf(gaga, false));
    expect(q.map((x) => x.email).sort()).toEqual(['a@x', 'e@x', 'j@x', 'k@x']);
    expect(goneSourceReminders(q, nana, D)).toEqual([]);
    const c = confirm(nana, q, false);
    expect(c).not.toContain('이번 엑셀에 없는');
    expect(c).not.toContain('지워 주세요');
    // 지우기·고치기도 없음(다른 결강의 줄은 그대로: 담임K는 나나 줄을 더 받음)
    const p = plan(nana, q, false);
    expect(p.remove).toEqual([]);
    expect(p.update.map((x) => x.email)).toEqual(['k@x']);
    expect(String(p.update[0].fields.Message)).toContain('가가 선생님 → 선생E 선생님 보강');
    // 결과 막대에도 참고 줄이 없음
    expect(remindHasNews({ goneSrc: goneSourceReminders(q, nana, D) })).toBe(false);
  });

  it('세 번째 파일(다다)도 앞의 두 결강 알림을 세지 않음', () => {
    const q = readEarly([...rowsOf(gaga, false), ...rowsOf(nana, false)]);
    expect(goneSourceReminders(q, dada, D)).toEqual([]);
    expect(confirm(dada, q, false)).not.toContain('이번 엑셀에 없는');
  });

  it('7:20 뒤 늦은 병가 파일 하나만: 오늘 이미 안내받은 다른 결강의 분들을 "직접 알려 주세요"로 늘어놓지 않음', () => {
    const q = read([...rowsOf(gaga, true), ...rowsOf(nana, true)]);
    expect(q.every((x) => x.sent)).toBe(true);
    const p = plan(dada, q, true);
    expect(p.sentPruned).toEqual([]);
    expect(p.remove).toEqual([]);
    expect(fails(p)).toEqual([]);
    expect(pruneFailText(fails(p))).toBe('');
    const c = confirm(dada, q, true);
    expect(c).not.toContain('이번 엑셀에 없는');
    expect(c).not.toContain('직접 알려');
  });

  it('여러 날 결강(가가 목·금 한 파일) 뒤 금요일 나나 파일만: 가가의 금요일 알림을 세지 않음', () => {
    const gaga2 = coverBook('가가', [['2026-12-10', '3', '102', '국어', '선생A'], ['2026-12-11', '2', '102', '국어', '선생A']]);
    const nanaFri = coverBook('나나', [['2026-12-11', '5', '104', '수학', '선생B']]);
    const q = read(rowsOf(gaga2, true));
    expect(q.some((x) => x.date === D2 && !x.sent)).toBe(true);
    expect(goneSourceReminders(q, nanaFri, D)).toEqual([]);
    expect(plan(nanaFri, q, true).sentPruned).toEqual([]);
  });

  it('같은 결강 선생님의 고친 파일은 지금처럼 잡음(7:20 뒤 빠진 분은 경고, 7:20 전 빠진 알림은 지움)', () => {
    const fixed = coverBook('가가', [['2026-12-10', '3', '102', '국어', '선생A']]);
    const late = plan(fixed, read(rowsOf(gaga, true)), true);
    expect(late.sentPruned.map((x) => [x.email, !!x.srcGone]).sort()).toEqual([
      ['e@x', false],
      ['k@x', false]
    ]);
    expect(pruneWarns(fails(late))).toBe(true);
    const early = plan(fixed, readEarly(rowsOf(gaga, false)), false);
    expect(early.remove.map((x) => x.email).sort()).toEqual(['e@x', 'k@x']);
  });

  it('수업변경 시간표에서는 지금처럼 알림(종류만 거름): 7:20 전 글 끝에 "나눠 올린 것이면 그대로"', () => {
    const first = diffBook(blk('선생A', { 3: thu('103 국어') }), blk('선생B', { 5: thu('105 수학') }));
    const fixed = diffBook(blk('선생B', { 5: thu('105 수학') }));
    const q = readEarly(rowsOf(first, false));
    const g = goneSourceReminders(q, fixed, D);
    expect(g.map((x) => [x.email, x.from, !!x.mixed])).toEqual([['a@x', ['변경|선생A'], false]]);
    const t = goneSourceRemindText(g);
    expect(t).toBe(
      `이번 엑셀에 없는 수업 변경(선생A 선생님)이 적힌 예약 알림 1건(12/10 선생A)은 그날 아침 그대로 갑니다. 그 수업 변경이 취소됐으면 '📬 예약된 당일 알림'에서 지워 주세요. ${SPLIT_OK_MSG}`
    );
    expect(confirm(fixed, q, false)).toContain(`• ${t}`);
    expect(plan(fixed, read(rowsOf(first, true)), true).sentPruned.map((x) => x.srcGone)).toEqual([['변경|선생A']]);
    // 7:20 뒤 결과 줄의 까닭도 '결강'이 아닌 수업 변경
    expect(PRUNE_SRC_GONE_MSG).not.toContain('결강');
    expect(PRUNE_SRC_GONE_MSG).toContain('그 수업 변경이 취소됐으면');
  });

  it('goneSourceKeys: 보강 줄은 어느 엑셀을 올려도 세지 않고, 수업변경 엑셀일 때 변경 줄만', () => {
    const a = read(rowsOf(gaga, true)).find((x) => x.email === 'a@x')!;
    expect(goneSourceKeys(a.lines, '선생A', changeSources(nana))).toEqual([]);
    expect(goneSourceKeys(a.lines, '선생A', [`${D}|변경|선생E`])).toEqual([]);
    expect(goneSourceKeys(['3교시 · 103 국어 수업 들어감'], '선생A', changeSources(nana))).toEqual([]);
    expect(goneSourceKeys(['3교시 · 103 국어 수업 들어감'], '선생A', [`${D}|변경|선생E`])).toEqual(['변경|선생A']);
  });
});

// ---------------------------------------------------------------- R24U-2

describe('R24U-2 다른 수업 안내도 함께 적힌 알림은 "지우지 말고 직접 알려 주세요"', () => {
  /** 07:00 시간표: 선생A 3교시 104 국어, 선생B 5교시 104 수학 → 담임K의 한 알림에 두 줄 */
  const first = diffBook(blk('선생A', { 3: thu('104 국어') }), blk('선생B', { 5: thu('104 수학') }));
  /** 선생A 변경 취소: 선생B 블록만 */
  const fixed = diffBook(blk('선생B', { 5: thu('104 수학') }));

  it('7:20 전: 선생A 줄만 있는 알림은 "지워 주세요", 선생B 줄도 함께인 담임K 알림은 따로 "지우지 말고 직접 알려 주세요"', () => {
    const q = readEarly(rowsOf(first, false));
    expect(q.find((x) => x.email === 'k@x')!.lines.length).toBe(2);
    const g = goneSourceReminders(q, fixed, D);
    expect(g.map((x) => [x.email, x.from, !!x.mixed]).sort()).toEqual([
      ['a@x', ['변경|선생A'], false],
      ['k@x', ['변경|선생A'], true]
    ]);
    const t = goneSourceRemindText(g);
    expect(t).toBe(
      "이번 엑셀에 없는 수업 변경(선생A 선생님)이 적힌 예약 알림 1건(12/10 선생A)은 그날 아침 그대로 갑니다. 그 수업 변경이 취소됐으면 '📬 예약된 당일 알림'에서 지워 주세요. " +
        '이번 엑셀에 없는 수업 변경(선생A 선생님)이 다른 수업 안내와 함께 적힌 예약 알림 1건(12/10 담임K)도 그날 아침 그대로 갑니다. 지우면 그 알림의 다른 수업 안내도 가지 않으니, 그 수업 변경이 취소됐으면 지우지 말고 그분께 직접 알려 주세요. ' +
        SPLIT_OK_MSG
    );
    expect(confirm(fixed, q, false)).toContain(`• ${t}`);
  });

  it('함께 적힌 알림뿐이면 "지워 주세요"가 없음', () => {
    const q = readEarly(rowsOf(first, false)).filter((x) => x.email === 'k@x');
    const t = goneSourceRemindText(goneSourceReminders(q, fixed, D));
    expect(t).not.toContain('지워 주세요');
    expect(t).toBe(
      `이번 엑셀에 없는 수업 변경(선생A 선생님)이 다른 수업 안내와 함께 적힌 예약 알림 1건(12/10 담임K)은 그날 아침 그대로 갑니다. 지우면 그 알림의 다른 수업 안내도 가지 않으니, 그 수업 변경이 취소됐으면 지우지 말고 그분께 직접 알려 주세요. ${SPLIT_OK_MSG}`
    );
  });

  it('보강 줄과 수업변경 줄이 한 알림에 있는 분(선생A)도 함께 적힌 알림으로 셈', () => {
    const both = [...coverBook('가가', [['2026-12-10', '2', '103', '국어', '선생A']]), ...first];
    const a = readEarly([rawRow('선생A', both, D, false)]);
    expect(a[0].lines.length).toBe(2);
    const g = goneSourceReminders(a, fixed, D);
    expect(g.map((x) => [x.from, !!x.mixed])).toEqual([[['변경|선생A'], true]]);
    expect(goneSourceRemindText(g)).toContain('지우지 말고 그분께 직접 알려 주세요');
  });

  it('출처를 알 수 없는 줄(제목에 결강 선생님이 없는 보강 엑셀)이 함께 있어도 함께 적힌 알림으로 셈', () => {
    const untitled = parseChangeWorkbook([{ name: '보강', rows: [['날짜', '교시', '학반', '과목', '보강수업선생님'], ['2026-12-10', '2', '103', '국어', '선생A']] }], undefined, READ_ON);
    expect(untitled.absent).toBeUndefined();
    expect(changeSources(untitled.changes)).toEqual([]);
    const a = readEarly([rawRow('선생A', [...untitled.changes, ...first], D, false)]);
    expect(a[0].lines.length).toBe(2);
    expect(goneSourceReminders(a, fixed, D).map((x) => [x.from, !!x.mixed])).toEqual([[['변경|선생A'], true]]);
  });

  it('알림을 지우거나 고치지 않음(쓰기 없음), 이 엑셀에 없는 날 예전 알림과 겹치지 않음, 결과 막대·다시 걸기에 그대로', () => {
    const q = readEarly(rowsOf(first, false));
    const p = plan(fixed, q, false);
    expect(p.remove).toEqual([]);
    expect(p.update).toEqual([]);
    expect(p.sentPruned).toEqual([]);
    expect(staleReminders(q, fixed)).toEqual([]);
    const g = goneSourceReminders(q, fixed, D);
    expect(remindHasNews({ goneSrc: g })).toBe(true);
    const carried = withCarry<IRemindCarry>({}, remindCarry({ goneSrc: g })).goneSrc!;
    expect(carried).toEqual(g);
    expect(goneSourceRemindText(carried)).toBe(goneSourceRemindText(g));
  });

  it('화면: 확인 창·결과 막대의 goneSrc가 mixed를 그대로 지님', () => {
    const v = readSrc('components/ClassChangeView.tsx');
    expect((v.match(/goneSrc\??: \{ name: string; date: string; from: string\[\]; mixed\?: boolean \}\[\]/g) || []).length).toBe(2);
    expect(readSrc('services/remindQueue.ts')).toContain('goneSrc?: { name: string; date: string; from: string[]; mixed?: boolean }[];');
  });
});
