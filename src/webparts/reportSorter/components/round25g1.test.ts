/**
 * 25회차 g1 시험(수업변경 주간 시간표의 '그 주' 날짜. 실제 학교 시스템에는 보내지 않는다. 이름·메일은 지어낸 값).
 * 입력은 모두 실제 파서(parseChangeWorkbook)로 읽은 실제 모양: 수업변경은 학기 시간표 칸을 채운 주간 시간표(학교 전체 블록, 또는 바뀐
 * 선생님 블록만), 보강수업 현황은 결강 선생님 한 분에 파일 하나. 화면처럼 계획을 가짜 목록에 그대로 적용하고 7:30 흐름은 그날 안 간 줄을 보냄.
 *  (가) 고친 시간표에서 그 선생님 블록의 하루가 학기 시간표로 돌아가면(그날 다른 변경이 없어도) 그날 알림을 덜어 내기 길로(7:20 전 지움·고침,
 *       7:20 뒤 (취소) 표시 + 직접 알림). 블록이 통째로 없는 선생님은 그 주 어느 날이든 '이번 엑셀에 없는 수업 변경' 안내
 *  (나) '함께 적힌 알림(mixed)'은 이번 계획을 쓴 뒤의 줄로 가림
 *  (다) 7:20 뒤 다음 주 시간표는 오늘 것을 말하지 않음
 *  (참고) '다른 엑셀로 나눠 올린 것이면 그대로'는 확인 창·결과 막대에 한 번
 */
import * as fs from 'fs';
import * as path from 'path';
import {
  IChangeSet,
  SPLIT_OK_TEXT,
  buildNotices,
  changeDates,
  changeSources,
  coveredDates,
  dateKey,
  dateLabel,
  goneSourceReminders,
  goneSourceRemindText,
  parseChangeWorkbook,
  planReminders,
  remindKey,
  remindResultText,
  sendConfirmText,
  staleReminders,
  todayTooLate
} from '../services/classChange';
import { pruneFailText, pruneWarns, sentTodayFail, toQueued } from '../services/remindQueue';
import { noticeLines, htmlToText } from '../services/today';
import { IScheduleGrid } from '../services/schedule';

const readSrc = (rel: string): string => fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter', rel), 'utf8');

/** 이번 주: 월 12/7 … 목 12/10(오늘) … 금 12/11. 다음 주: 월 12/14 … */
const THU = '2026-12-10';
const FRI = '2026-12-11';
const NEXT_MON = '2026-12-14';
const at = (d: string, hm: string): Date => {
  const [y, m, dd] = d.split('-').map(Number);
  const [h, mi] = hm.split(':').map(Number);
  return new Date(y, m - 1, dd, h, mi);
};
const WED_1500 = at('2026-12-09', '15:00');
const WED_1600 = at('2026-12-09', '16:00');
const THU_0750 = at(THU, '07:50');

/** 학기 시간표 칸: 이름 → 요일(0=월) → 교시 → 칸 */
type Slots = { [name: string]: { [day: number]: { [p: number]: string } } };
const SEM: Slots = {
  선생A: { 3: { 3: '102 국어' }, 4: { 2: '104 국어' }, 0: { 1: '102 국어' } },
  선생B: { 3: { 5: '102 수학' }, 4: { 3: '102 수학' } },
  선생C: { 3: { 6: '104 영어' } },
  선생D: { 3: { 1: '104 과학' }, 4: { 2: '104 과학' } },
  선생E: { 4: { 5: '104 체육' }, 0: { 2: '104 체육' } }
};
const BASE: IScheduleGrid = {
  sheet: '교사',
  title: '',
  kind: 'teacher',
  periods: 7,
  rows: Object.keys(SEM).map((name) => ({
    name,
    slots: ([] as { day: number; period: number; text: string }[]).concat(
      ...Object.keys(SEM[name]).map((d) => Object.keys(SEM[name][Number(d)]).map((p) => ({ day: Number(d), period: Number(p), text: SEM[name][Number(d)][Number(p)] })))
    )
  }))
};
const mail: { [name: string]: string } = { 선생A: 'a@x', 선생B: 'b@x', 선생C: 'c@x', 선생D: 'd@x', 선생E: 'e@x', 담임J: 'j@x', 담임K: 'k@x' };
/** 1학년 2반 담임J, 4반 담임K */
const hr = (g: number, c: number): string | undefined => (g === 1 && c === 2 ? '담임J' : g === 1 && c === 4 ? '담임K' : undefined);

/**
 * 실제 파서로 읽은 주간 수업변경 시간표. 블록 칸은 학기 시간표 그대로에 patch(이름 → 요일 → 교시 → 칸, ''는 비움)를 덮어씀.
 * who = 넣을 선생님 블록(없으면 학교 전체). head = 블록 머리(이번 주 / 다음 주). readOn = 파일을 읽는 날
 */
const WEEK = ['월(7)', '화(8)', '수(9)', '목(10)', '금(11)'];
const WEEK_NEXT = ['월(14)', '화(15)', '수(16)', '목(17)', '금(18)'];
const book = (patch: Slots, who?: string[], head: string[] = WEEK, readOn: Date = WED_1500): IChangeSet => {
  const rows: string[][] = [];
  (who || Object.keys(SEM)).forEach((name) => {
    rows.push([name, ...head]);
    for (let p = 1; p <= 7; p++) {
      rows.push([
        `${p}교시`,
        ...[0, 1, 2, 3, 4].map((d) => {
          const over = (patch[name] || {})[d];
          if (over && over[p] !== undefined) return over[p];
          return (SEM[name][d] || {})[p] || '';
        })
      ]);
    }
  });
  const r = parseChangeWorkbook([{ name: '교사시간표', rows }], BASE, readOn);
  if (r.format !== 'diff' || !r.changes.length) throw new Error(`수업변경 시간표로 읽지 못함: ${r.warnings.join(' ')}`);
  return r;
};
/** 실제 파서로 읽은 보강수업 현황(결강 선생님 한 분에 파일 하나) */
const coverBook = (absent: string, rows: string[][]): IChangeSet => {
  const r = parseChangeWorkbook([{ name: '보강', rows: [[`${absent}T 보강수업 현황`], ['날짜', '교시', '학반', '과목', '보강수업선생님'], ...rows] }], BASE, WED_1500);
  if (r.format !== 'cover' || !r.changes.length) throw new Error('보강수업 현황으로 읽지 못함');
  return r;
};

// ---------------------------------------------------------------- 가짜 예약 목록 + 화면과 같은 계산

type Raw = Parameters<typeof toQueued>[0][0];
type Plan = ReturnType<typeof planReminders>;
interface IUpload {
  plan: Plan;
  goneSrc: ReturnType<typeof goneSourceReminders>;
  stale: ReturnType<typeof staleReminders>;
  confirm: string;
  /** 결과 막대 글(remindResultText + 덜어 내기 줄 + 아직 안 간 알림 줄, 화면 순서) */
  bar: string;
}
class FakeList {
  public rows: Raw[] = [];
  private seq = 0;
  /**
   * 화면(ClassChangeView remindPlan·saveReminders·send)과 같은 인자로 계획을 세우고 목록에 그대로 적용.
   * weeks = 화면이 넘기는 블록(날짜를 고치지 않았으면 set.weeks)
   */
  public upload(set: IChangeSet, when: Date, o: { useWeeks?: boolean; mixedFromPlan?: boolean } = {}): IUpload {
    const useWeeks = o.useWeeks !== false;
    const weeks = useWeeks ? set.weeks : undefined;
    const changes = set.changes;
    const day = dateKey(when);
    const quiet = todayTooLate(when) ? [day] : [];
    const queued = toQueued(this.rows.filter((r) => String(r.fields.NotifyDate) >= day), day, quiet[0]);
    const items = buildNotices(changes, hr)
      .filter((n) => n.roles.indexOf('changed') >= 0 || n.roles.indexOf('homeroom') >= 0)
      .map((n) => ({ notice: n, email: mail[n.name], dates: Object.keys(n.byDate).filter((d) => d >= day) }))
      .filter((x) => x.dates.length);
    const plan = planReminders({
      items,
      queued,
      sources: changeSources(changes, weeks),
      sender: '담당',
      quiet,
      prune: {
        dates: coveredDates(changes, weeks).filter((d) => d >= day),
        protect: [],
        sentDates: weeks ? [] : quiet.filter((d) => changeDates(changes).indexOf(d) < 0)
      }
    });
    const stale = staleReminders(queued, changes, undefined, weeks);
    const goneSrc = goneSourceReminders(queued, changes, day, o.mixedFromPlan === false ? { weeks } : { weeks, update: plan.update });
    const confirm = sendConfirmText({
      n: items.length,
      attach: false,
      remindCount: plan.add.filter((a) => !a.quiet).length,
      already: plan.update.length + plan.remove.length,
      replaced: plan.replaced,
      same: plan.same,
      goneSrc,
      stale,
      sentPruned: plan.sentPruned,
      todaySkipped: false
    });
    const fails = plan.sentPruned.map((x) => sentTodayFail(`${x.name} ${dateLabel(x.date)}`, remindKey(x.email, x.date), x));
    const bar = [
      remindResultText({ ok: plan.add.length, removed: plan.remove.length, updated: plan.update.length }),
      fails.length ? pruneFailText(fails, 10, quiet[0], !goneSrc.length) : '',
      goneSrc.length ? goneSourceRemindText(goneSrc) : ''
    ]
      .filter((t) => !!t)
      .join(' ');
    // 목록에 적용(화면의 쓰기: 더하기·고치기·지우기·이미 간 줄 메시지 표시)
    plan.add.forEach((a) => {
      const id = String(++this.seq);
      this.rows.push({ id, eTag: `"{ab12cd34-0000-4000-8000-0000000000${id.padStart(2, '0')}},1"`, fields: { ...a.fields, NotifyDate: a.date, ToEmail: a.email, Sent: !!a.quiet } });
    });
    plan.update.forEach((u) => Object.assign(this.find(u.id).fields, u.fields));
    plan.remove.forEach((x) => (this.rows = this.rows.filter((r) => r.id !== x.id)));
    plan.sentPruned.forEach((x) => x.message && (this.find(x.id).fields.Message = x.message));
    return { plan, goneSrc, stale, confirm, bar };
  }
  /** 7:30 흐름: 그날 안 간 줄을 보냄(보낸 것을 돌려줌) */
  public flow(date: string): string[] {
    const sent: string[] = [];
    this.rows.forEach((r) => {
      if (r.fields.NotifyDate === date && !r.fields.Sent) {
        r.fields.Sent = true;
        sent.push(this.label(r));
      }
    });
    return sent.sort();
  }
  public find(id: string): Raw {
    const r = this.rows.find((x) => x.id === id);
    if (!r) throw new Error(`없는 줄 ${id}`);
    return r;
  }
  /** 'a@x|2026-12-10' 꼴 */
  public label(r: Raw): string {
    return `${r.fields.ToEmail}|${r.fields.NotifyDate}`;
  }
  public on(date: string): string[] {
    return this.rows.filter((r) => r.fields.NotifyDate === date).map((r) => this.label(r)).sort();
  }
  public lines(email: string, date: string): string[] {
    const r = this.rows.find((x) => x.fields.ToEmail === email && x.fields.NotifyDate === date);
    return r ? noticeLines(htmlToText(String(r.fields.Message || ''))) : [];
  }
}
const k = (who: string, d: string): string => `${mail[who]}|${d}`;
const ids = (list: { email: string; date: string }[]): string[] => list.map((x) => `${x.email}|${x.date}`).sort();
const count = (s: string, sub: string): number => s.split(sub).length - 1;

// ---------------------------------------------------------------- 파서

describe('실제 파서: 수업변경 시간표는 블록이 다루는 그 주 날짜를 함께 돌려줌', () => {
  it('학교 전체 블록: 학기 시간표와 견준 선생님마다 그 주 월~금', () => {
    const r = book({ 선생A: { 3: { 3: '', 5: '102 국어' } } });
    expect(r.changes.map((c) => c.teacher)).toEqual(['선생A', '선생A']);
    expect(r.weeks).toEqual(Object.keys(SEM).map((teacher) => ({ teacher, dates: ['2026-12-07', '2026-12-08', '2026-12-09', THU, FRI] })));
    expect(coveredDates(r.changes, r.weeks)).toEqual(['2026-12-07', '2026-12-08', '2026-12-09', THU, FRI]);
    expect(changeDates(r.changes)).toEqual([THU]);
    // 블록이 있는 선생님은 그 주 모든 날이 출처(바뀐 칸이 없는 날도)
    expect(changeSources(r.changes, r.weeks)).toContain(`${FRI}|변경|선생C`);
    expect(changeSources(r.changes)).toEqual([`${THU}|변경|선생A`]);
  });
  it('학기 시간표에 없는 선생님 블록은 넣지 않음, 보강수업 현황에는 없음', () => {
    const rows = [['선생Z', ...WEEK], ['1교시', '', '', '', '102 국어', ''], ['선생A', ...WEEK], ['3교시', '', '', '', '', ''], ['5교시', '', '', '', '102 국어', '']];
    const r = parseChangeWorkbook([{ name: '교사', rows }], BASE, WED_1500);
    expect(r.format).toBe('diff');
    expect(r.weeks).toEqual([{ teacher: '선생A', dates: ['2026-12-07', '2026-12-08', '2026-12-09', THU, FRI] }]);
    expect(r.warnings.join(' ')).toContain('선생Z: 학기 시간표에 없는 선생님');
    // 머리에 수~금만 적힌 블록은 그 세 날만
    const part = [['선생A', '', '', '수(9)', '목(10)', '금(11)'], ['3교시', '', '', '', '', ''], ['5교시', '', '', '', '102 국어', '']];
    const r2 = parseChangeWorkbook([{ name: '교사', rows: part }], BASE, WED_1500);
    expect(r2.weeks).toEqual([{ teacher: '선생A', dates: ['2026-12-09', THU, FRI] }]);
    const c = coverBook('가가', [['2026-12-10', '3', '102', '국어', '선생A']]);
    expect(c.weeks).toBeUndefined();
    expect(coveredDates(c.changes, c.weeks)).toEqual(changeDates(c.changes));
    expect(changeSources(c.changes, c.weeks)).toEqual(changeSources(c.changes));
  });
});

// ---------------------------------------------------------------- (가)

describe('(가) 고친 시간표에서 한 선생님의 하루가 학기 시간표로 돌아감(블록은 있음)', () => {
  /** v1: 선생A 목 3→5교시·금 2→4교시, 선생C 목 6→7교시 */
  const v1 = (): IChangeSet => book({ 선생A: { 3: { 3: '', 5: '102 국어' }, 4: { 2: '', 4: '104 국어' } }, 선생C: { 3: { 6: '', 7: '104 영어' } } });
  /** v2: 선생A 목은 원래대로(금만 남음), 선생C 그대로 */
  const v2 = (): IChangeSet => book({ 선생A: { 4: { 2: '', 4: '104 국어' } }, 선생C: { 3: { 6: '', 7: '104 영어' } } });

  it('7:20 전: 선생A·담임J의 목요일 알림을 덜어 냄(지움), 금요일·선생C·담임K는 그대로, 참고 줄 없음', () => {
    const l = new FakeList();
    l.upload(v1(), WED_1500);
    expect(l.on(THU)).toEqual([k('선생A', THU), k('선생C', THU), k('담임J', THU), k('담임K', THU)].sort());
    const u = l.upload(v2(), WED_1600);
    expect(ids(u.plan.remove)).toEqual([k('선생A', THU), k('담임J', THU)].sort());
    expect(u.plan.update).toEqual([]);
    expect(u.plan.add).toEqual([]);
    expect(u.goneSrc).toEqual([]);
    expect(u.stale).toEqual([]);
    expect(u.confirm).not.toContain('이미 같은 내용으로 예약돼 있는 알림');
    expect(l.flow(THU)).toEqual([k('선생C', THU), k('담임K', THU)].sort());
    expect(l.on(FRI)).toEqual([k('선생A', FRI), k('담임K', FRI)].sort());
  });

  it('7:20 뒤(목 07:50, 목 알림은 이미 감): 지우지 않고 빠진 줄에 (취소) 표시 + 직접 알림(경고)', () => {
    const l = new FakeList();
    l.upload(v1(), WED_1500);
    l.flow(THU);
    const u = l.upload(v2(), THU_0750);
    expect(u.plan.remove).toEqual([]);
    expect(ids(u.plan.sentPruned)).toEqual([k('선생A', THU), k('담임J', THU)].sort());
    u.plan.sentPruned.forEach((x) => {
      expect(x.message).toContain('(취소)');
      expect(x.dayGone).toBeUndefined();
      expect(x.srcGone).toBeUndefined();
    });
    expect(l.lines(mail.선생A, THU).every((x) => x.indexOf('(취소) ') === 0)).toBe(true);
    expect(u.confirm).toContain('오늘 수업이 이번 엑셀에서 빠진 2명(담임J, 선생A)');
    const f = u.plan.sentPruned.map((x) => sentTodayFail(x.name, remindKey(x.email, x.date), x));
    expect(pruneWarns(f)).toBe(true);
    // 흐름이 다시 보내지 않음(보냄 = 예 그대로)
    expect(l.flow(THU)).toEqual([]);
  });

  it('그날 유일한 변경이 취소되고 그 선생님은 다른 변경이 하나도 없음(블록만 있음): 7:20 전 지움, 7:20 뒤 (취소) 표시', () => {
    const w1 = (): IChangeSet => book({ 선생A: { 3: { 3: '', 7: '102 국어' } }, 선생B: { 4: { 3: '', 6: '102 수학' } } });
    const w2 = (): IChangeSet => book({ 선생B: { 4: { 3: '', 6: '102 수학' } } });
    expect(changeDates(w2().changes)).toEqual([FRI]);
    const l = new FakeList();
    l.upload(w1(), WED_1500);
    const u = l.upload(w2(), WED_1600);
    expect(ids(u.plan.remove)).toEqual([k('선생A', THU), k('담임J', THU)].sort());
    expect(u.goneSrc).toEqual([]);
    expect(l.flow(THU)).toEqual([]);

    const l2 = new FakeList();
    l2.upload(w1(), WED_1500);
    l2.flow(THU);
    const u2 = l2.upload(w2(), THU_0750);
    expect(ids(u2.plan.sentPruned)).toEqual([k('선생A', THU), k('담임J', THU)].sort());
    expect(u2.plan.sentPruned.every((x) => !!x.message)).toBe(true);
  });

  it('선생A 목·금 중 목만 취소, 그날 다른 변경 없음: 예전처럼 이 엑셀에 없는 날 예전 알림이 아니라 덜어 내기(겹치지 않음)', () => {
    const l = new FakeList();
    l.upload(book({ 선생A: { 3: { 3: '', 5: '102 국어' }, 4: { 2: '', 4: '104 국어' } } }), WED_1500);
    const u = l.upload(book({ 선생A: { 4: { 2: '', 4: '104 국어' } } }), WED_1600);
    expect(ids(u.plan.remove)).toEqual([k('선생A', THU), k('담임J', THU)].sort());
    expect(u.stale).toEqual([]);
    expect(u.goneSrc).toEqual([]);
    expect(u.confirm).not.toContain('이 엑셀에 없는 날 예전 알림');
  });

  it('7:20 뒤 이번 채팅을 받는 분(담임J가 선생B 변경도 받음): 오늘 한눈에 내용은 고치고 그 분도 직접 알림 줄에(쓰기는 고치기 하나뿐)', () => {
    const w1 = (): IChangeSet => book({ 선생A: { 3: { 3: '', 7: '102 국어' } }, 선생B: { 3: { 5: '', 6: '102 수학' } } });
    const w2 = (): IChangeSet => book({ 선생B: { 3: { 5: '', 6: '102 수학' } } });
    const l = new FakeList();
    l.upload(w1(), WED_1500);
    l.flow(THU);
    expect(l.lines(mail.담임J, THU).some((x) => x.indexOf('선생A') >= 0)).toBe(true);
    const u = l.upload(w2(), THU_0750);
    // 담임J는 이번 엑셀에도 있어(선생B) 받는 분 갈래로 내용만 고침(선생A 줄 빠짐), 표시 메시지 없음
    expect(u.plan.update.map((x) => `${x.email}|${x.date}`)).toEqual([k('담임J', THU)]);
    expect(l.lines(mail.담임J, THU).some((x) => x.indexOf('선생A') >= 0)).toBe(false);
    const j = u.plan.sentPruned.find((x) => x.email === mail.담임J)!;
    expect(j).toEqual({ id: j.id, name: '담임J', email: mail.담임J, date: THU });
    expect(ids(u.plan.sentPruned)).toEqual([k('선생A', THU), k('담임J', THU)].sort());
    expect(u.confirm).toContain('오늘 수업이 이번 엑셀에서 빠진 2명(선생A, 담임J)');
    // 같은 엑셀을 다시 올리면 담임J는 다시 세지 않음(이미 고침)
    const again = l.upload(w2(), at(THU, '08:30'));
    expect(again.plan.sentPruned.some((x) => x.email === mail.담임J)).toBe(false);
  });

  it('다시 걸기(only)는 받는 분 직접 알림을 새로 세지 않음(앞 결과를 이어 붙임)', () => {
    const w1 = book({ 선생A: { 3: { 3: '', 7: '102 국어' } }, 선생B: { 3: { 5: '', 6: '102 수학' } } });
    const w2 = book({ 선생B: { 3: { 5: '', 6: '102 수학' } } });
    const l = new FakeList();
    l.upload(w1, WED_1500);
    l.flow(THU);
    const items = buildNotices(w2.changes, hr)
      .filter((n) => n.roles.indexOf('changed') >= 0 || n.roles.indexOf('homeroom') >= 0)
      .map((n) => ({ notice: n, email: mail[n.name], dates: Object.keys(n.byDate).filter((d) => d >= THU) }));
    const base = { items, queued: toQueued(l.rows, THU, THU), sources: changeSources(w2.changes, w2.weeks), sender: '담당', quiet: [THU] };
    const dates = coveredDates(w2.changes, w2.weeks).filter((d) => d >= THU);
    const first = planReminders({ ...base, prune: { dates, protect: [] } });
    expect(first.sentPruned.some((x) => x.email === mail.담임J)).toBe(true);
    const retry = planReminders({ ...base, prune: { dates, protect: [], only: [k('선생A', THU)] } });
    expect(retry.sentPruned.some((x) => x.email === mail.담임J)).toBe(false);
    const none = planReminders(base);
    expect(none.sentPruned).toEqual([]);
  });

  it('고친 판의 줄 내용만 바뀜(같은 선생님이 그날 다른 교시로): 받는 분 직접 알림 없음', () => {
    const w1 = (): IChangeSet => book({ 선생A: { 3: { 3: '', 7: '102 국어' } }, 선생B: { 3: { 5: '', 6: '102 수학' } } });
    const w2 = (): IChangeSet => book({ 선생A: { 3: { 3: '', 4: '102 국어' } }, 선생B: { 3: { 5: '', 6: '102 수학' } } });
    const l = new FakeList();
    l.upload(w1(), WED_1500);
    l.flow(THU);
    const u = l.upload(w2(), THU_0750);
    expect(u.plan.sentPruned).toEqual([]);
    expect(l.lines(mail.담임J, THU).some((x) => x.indexOf('4교시') >= 0)).toBe(true);
  });

  it('블록이 통째로 없는 선생님(바뀐 선생님 블록만 담은 파일): 그날 다른 변경이 없어도 7:20 전 참고 안내(쓰기 없음), 7:20 뒤 srcGone', () => {
    /** v1: 선생C↔선생D 목(104), 선생D 금 2→3교시, 선생A 금 2→4교시 */
    const f1 = (): IChangeSet =>
      book({ 선생C: { 3: { 6: '', 1: '104 영어' } }, 선생D: { 3: { 1: '', 6: '104 과학' }, 4: { 2: '', 3: '104 과학' } }, 선생A: { 4: { 2: '', 4: '104 국어' } } }, ['선생A', '선생C', '선생D']);
    /** v2: 선생C·선생D 블록 없음(취소 또는 나눠 올림), 선생A 그대로, 선생E 금 5→6교시 */
    const f2 = (): IChangeSet => book({ 선생A: { 4: { 2: '', 4: '104 국어' } }, 선생E: { 4: { 5: '', 6: '104 체육' } } }, ['선생A', '선생E']);
    expect(changeDates(f2().changes)).toEqual([FRI]);
    const l = new FakeList();
    l.upload(f1(), WED_1500);
    const u = l.upload(f2(), WED_1600);
    expect(u.goneSrc.filter((x) => x.date === THU).map((x) => `${x.email}|${x.date}`).sort()).toEqual([k('선생C', THU), k('선생D', THU), k('담임K', THU)].sort());
    const kThu = u.goneSrc.find((x) => x.email === mail.담임K && x.date === THU)!;
    expect(kThu.from.sort()).toEqual(['변경|선생C', '변경|선생D']);
    expect(kThu.mixed).toBeUndefined();
    // 쓰기 없음(목요일 알림은 지우거나 고치지 않음)
    const touchedThu = [...u.plan.update, ...u.plan.remove].filter((x) => x.date === THU);
    expect(touchedThu).toEqual([]);
    expect(u.confirm).toContain('이번 엑셀에 없는 수업 변경(');
    expect(u.stale).toEqual([]);

    const l2 = new FakeList();
    l2.upload(f1(), WED_1500);
    l2.flow(THU);
    const u2 = l2.upload(f2(), THU_0750);
    const src = u2.plan.sentPruned.filter((x) => x.date === THU);
    expect(ids(src)).toEqual([k('선생C', THU), k('선생D', THU), k('담임K', THU)].sort());
    expect(src.every((x) => !!x.srcGone && !x.message)).toBe(true);
    expect([...u2.plan.update, ...u2.plan.remove].filter((x) => x.date === THU)).toEqual([]);
  });

  it('이 주 밖의 날(다른 주 파일이 건 맞는 알림)은 이 엑셀에 없는 날 예전 알림으로 세지 않음, 그 주 날짜와도 겹치지 않음', () => {
    const l = new FakeList();
    // 다음 주 시간표를 먼저 올림(선생A 다음 주 월 1→2교시, 선생E 다음 주 월 2→3교시)
    l.upload(book({ 선생A: { 0: { 1: '', 2: '102 국어' } }, 선생E: { 0: { 2: '', 3: '104 체육' } } }, undefined, WEEK_NEXT, WED_1500), WED_1500);
    expect(l.on(NEXT_MON)).toEqual([k('선생A', NEXT_MON), k('선생E', NEXT_MON), k('담임J', NEXT_MON), k('담임K', NEXT_MON)].sort());
    // 이번 주 시간표(선생A 목 변경): 다음 주 월 알림은 이 파일이 말하지 않는 주라 세지 않음(지우라고 하지 않음)
    const u = l.upload(book({ 선생A: { 3: { 3: '', 5: '102 국어' } } }), WED_1600);
    expect(u.stale).toEqual([]);
    expect(u.confirm).not.toContain('이 엑셀에 없는 날 예전 알림');
    expect(u.plan.remove).toEqual([]);
    expect(u.goneSrc).toEqual([]);
    expect(l.on(NEXT_MON)).toEqual([k('선생A', NEXT_MON), k('선생E', NEXT_MON), k('담임J', NEXT_MON), k('담임K', NEXT_MON)].sort());
  });

  it('보강수업 현황 동작은 그대로(그 주 날짜 없음, 덜어 내기 날짜는 바뀐 날만)', () => {
    const c = coverBook('가가', [['2026-12-10', '3', '102', '국어', '선생A']]);
    const l = new FakeList();
    l.upload(book({ 선생B: { 4: { 3: '', 6: '102 수학' } } }), WED_1500);
    const u = l.upload(c, WED_1600);
    expect(u.plan.remove).toEqual([]);
    expect(u.goneSrc).toEqual([]);
    expect(l.on(FRI)).toEqual([k('선생B', FRI), k('담임J', FRI)].sort());
  });
});

// ---------------------------------------------------------------- (나)

describe("(나) '함께 적힌 알림'은 이번 계획을 쓴 뒤의 줄로", () => {
  /** 바뀐 선생님 블록만 담은 파일: v1 선생A 목 3→7교시(102), v2 선생B 목 5→7교시(102)만 */
  const m1 = (): IChangeSet => book({ 선생A: { 3: { 3: '', 7: '102 국어' } } }, ['선생A']);
  const m2 = (): IChangeSet => book({ 선생B: { 3: { 5: '', 7: '102 수학' } } }, ['선생B']);

  it('담임J 알림에 이번 엑셀 줄(선생B)이 더해지면 지우지 말고 직접 알림 묶음, 선생A 본인만 지워 주세요', () => {
    const l = new FakeList();
    l.upload(m1(), WED_1500);
    const u = l.upload(m2(), WED_1600);
    expect(u.plan.update.map((x) => `${x.email}|${x.date}|${!!x.pruned}`)).toEqual([`${k('담임J', THU)}|false`]);
    const j = u.goneSrc.find((x) => x.email === mail.담임J)!;
    const a = u.goneSrc.find((x) => x.email === mail.선생A)!;
    expect(j.mixed).toBe(true);
    expect(a.mixed).toBeUndefined();
    const text = goneSourceRemindText(u.goneSrc);
    expect(text).toContain("예약 알림 1건(12/10 선생A)은 그날 아침 그대로 갑니다. 그 수업 변경이 취소됐으면 '📬 예약된 당일 알림'에서 지워 주세요.");
    expect(text).toContain('다른 수업 안내와 함께 적힌 예약 알림 1건(12/10 담임J)도');
    // 같은 확인 창에 '덧붙입니다'와 담임J를 '지워 주세요'가 함께 나오지 않음
    const del = /• 이번 엑셀에 없는[^\n]*지워 주세요\./.exec(u.confirm);
    expect(del && del[0].split('지워 주세요.')[0]).not.toContain('담임J');
    // 안내대로 '지워 주세요' 묶음만 지우면 담임J는 선생B 변경 알림을 받음
    l.rows = l.rows.filter((r) => !u.goneSrc.some((x) => !x.mixed && x.id === r.id));
    expect(l.flow(THU)).toEqual([k('선생B', THU), k('담임J', THU)].sort());
    expect(l.lines(mail.담임J, THU).some((x) => x.indexOf('선생B') >= 0)).toBe(true);
  });

  it('이번 계획이 다른 출처 줄을 덜어 내 사라질 줄만 남는 알림은 지워 주세요 묶음(덜어 내기 뒤 줄)', () => {
    /** v1: 선생A 목 3→7(102), 선생B 목 5→6(102) — 담임J 알림에 두 분 줄. v2: 선생B 블록은 있는데 목은 원래대로, 금 변경만(선생A 블록 없음) */
    const l = new FakeList();
    l.upload(book({ 선생A: { 3: { 3: '', 7: '102 국어' } }, 선생B: { 3: { 5: '', 6: '102 수학' } } }, ['선생A', '선생B']), WED_1500);
    const u = l.upload(book({ 선생B: { 4: { 3: '', 6: '102 수학' } } }, ['선생B']), WED_1600);
    expect(u.plan.update.filter((x) => x.date === THU).map((x) => `${x.email}|${!!x.pruned}`)).toEqual([`${mail.담임J}|true`]);
    const j = u.goneSrc.find((x) => x.email === mail.담임J && x.date === THU)!;
    expect(j.from).toEqual(['변경|선생A']);
    expect(j.mixed).toBeUndefined();
    expect(l.lines(mail.담임J, THU).every((x) => x.indexOf('선생A') >= 0)).toBe(true);
  });

  it('처음부터 다른 출처 줄이 있는 알림은 지금처럼 함께 적힌 알림', () => {
    const l = new FakeList();
    l.upload(book({ 선생A: { 3: { 3: '', 7: '102 국어' } }, 선생B: { 3: { 5: '', 6: '102 수학' } } }, ['선생A', '선생B']), WED_1500);
    const u = l.upload(book({ 선생B: { 3: { 5: '', 6: '102 수학' } } }, ['선생B']), WED_1600);
    expect(u.goneSrc.find((x) => x.email === mail.담임J)!.mixed).toBe(true);
  });
});

// ---------------------------------------------------------------- (다)

describe('(다) 7:20 뒤 다음 주 수업변경 시간표는 오늘 것을 말하지 않음', () => {
  it('오늘(금) 바뀐 분이 다음 주에도 바뀜: 첫 판·같은 날 고친 판 모두 직접 알림 줄 없음', () => {
    const l = new FakeList();
    l.upload(book({ 선생E: { 4: { 5: '', 6: '104 체육' } } }), WED_1500);
    l.flow(FRI);
    const fri0900 = at(FRI, '09:00');
    const n1 = book({ 선생E: { 0: { 2: '', 3: '104 체육' } } }, undefined, WEEK_NEXT, fri0900);
    expect(changeDates(n1.changes)).toEqual([NEXT_MON]);
    const u1 = l.upload(n1, fri0900);
    expect(u1.plan.sentPruned).toEqual([]);
    expect(u1.confirm).not.toContain('직접 알려');
    const n2 = book({ 선생E: { 0: { 2: '', 3: '104 체육' } }, 선생A: { 1: { 3: '102 국어' } } }, undefined, WEEK_NEXT, at(FRI, '13:00'));
    const u2 = l.upload(n2, at(FRI, '13:00'));
    expect(u2.plan.sentPruned).toEqual([]);
    expect(u2.bar).not.toContain('직접 알려');
    // 예전 동작(그 주를 모름)이면 오늘 것을 거짓으로 알렸음
    const old = new FakeList();
    old.upload(book({ 선생E: { 4: { 5: '', 6: '104 체육' } } }), WED_1500);
    old.flow(FRI);
    expect(old.upload(n1, fri0900, { useWeeks: false }).plan.sentPruned.length).toBeGreaterThan(0);
  });
  it('이번 주 고친 시간표에서 오늘 것이 모두 원래대로: 덜어 내기 길로(오늘 날짜는 그 주 안)', () => {
    const l = new FakeList();
    l.upload(book({ 선생E: { 4: { 5: '', 6: '104 체육' } }, 선생A: { 3: { 3: '', 7: '102 국어' } } }), WED_1500);
    l.flow(FRI);
    const u = l.upload(book({ 선생A: { 3: { 3: '', 7: '102 국어' } } }), at(FRI, '09:00'));
    expect(ids(u.plan.sentPruned)).toEqual([k('선생E', FRI), k('담임K', FRI)].sort());
    expect(u.plan.sentPruned.every((x) => !x.dayGone && !!x.message)).toBe(true);
  });
});

// ---------------------------------------------------------------- (참고)

describe("(참고) '다른 엑셀로 나눠 올린 것이면 그대로'는 한 번", () => {
  it('7:20 뒤 오늘 간 줄(srcGone)과 내일 안 간 줄(goneSrc)이 함께: 확인 창·결과 막대에 한 번', () => {
    const f1 = (): IChangeSet =>
      book({ 선생C: { 3: { 6: '', 1: '104 영어' } }, 선생D: { 3: { 1: '', 6: '104 과학' }, 4: { 2: '', 3: '104 과학' } } }, ['선생C', '선생D']);
    const f2 = (): IChangeSet => book({ 선생E: { 4: { 5: '', 6: '104 체육' } } }, ['선생E']);
    const l = new FakeList();
    l.upload(f1(), WED_1500);
    l.flow(THU);
    const u = l.upload(f2(), THU_0750);
    expect(u.plan.sentPruned.some((x) => !!x.srcGone)).toBe(true);
    expect(u.goneSrc.some((x) => x.date === FRI)).toBe(true);
    expect(count(u.confirm, SPLIT_OK_TEXT)).toBe(1);
    expect(u.confirm.trim().endsWith(SPLIT_OK_TEXT)).toBe(true);
    expect(count(u.bar, SPLIT_OK_TEXT)).toBe(1);
    // 하나만 있으면 그 끝에 그대로
    expect(count(goneSourceRemindText(u.goneSrc), SPLIT_OK_TEXT)).toBe(1);
    const f = u.plan.sentPruned.map((x) => sentTodayFail(x.name, remindKey(x.email, x.date), x));
    expect(count(pruneFailText(f, 10, THU), SPLIT_OK_TEXT)).toBe(1);
  });
});

// ---------------------------------------------------------------- 화면 연결

describe('화면 연결', () => {
  const v = readSrc('components/ClassChangeView.tsx');
  it('블록의 그 주 날짜(날짜를 손으로 고치면 쓰지 않음)로 출처·덜어 내기 날짜·참고 줄, 다음 주 파일은 오늘 것을 말하지 않음', () => {
    expect(v).toContain('set && set.weeks && !Object.keys(dateMap).some((d) => dateMap[d] !== d) ? set.weeks : undefined');
    expect(v).toContain('sources: changeSources(changes, weeks),');
    expect(v).toContain('dates: coveredDates(changes, weeks).filter((d) => d >= day),');
    expect(v).toContain('sentDates: weeks ? [] : quietDates(at).filter((d) => changeDates(changes).indexOf(d) < 0),');
    expect(count(v, 'staleReminders(queued, changes, undefined, weeks)')).toBe(2);
    expect(count(v, 'goneSourceReminders(queued, changes, dateKey(at), { weeks, update: plan.update })')).toBe(2);
    expect(count(v, 'lateToday(new Date()), !(remindResult.goneSrc && remindResult.goneSrc.length))')).toBe(2);
  });
});
