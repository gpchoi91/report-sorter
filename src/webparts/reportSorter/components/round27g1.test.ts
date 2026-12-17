/**
 * 27회차 g1 시험(수업변경 주간 시간표 알림 안내. 실제 학교 시스템에는 보내지 않는다. 이름·메일은 지어낸 값).
 * 입력은 모두 실제 파서(parseChangeWorkbook)로 읽은 실제 모양: 학기 시간표 칸을 채운 주간 수업변경 시간표(학교 전체 누적 블록).
 * 화면과 같은 인자(받는 분 전원 present·끈 분 protect·planConfirmCounts)로 계획을 세워 가짜 목록에 그대로 적용하고 7:30 흐름은 그날 안 간 줄을 보냄.
 *  (가) 고친 판에서 '빠짐'만 남은 선생님의 그날 맞는 줄은 덜어 내지도 (취소)로 표시하지도 않음
 *  (나) 7:20 전 받는 분 알림에서 한 수업 변경이 통째로 빠지면 덜어 낸 알림처럼 이름·날짜 + 직접 알릴 할 일
 *  (다) '가장 최근 판이 아니면 취소' 줄은 예전 줄을 지우거나 바꾸거나 (취소)로 표시하는 모든 경우에 끝에 한 번
 *  (라) 받는 사람에서 끈 분께 바뀌거나 새로 더해진 변경은 이름·날짜로 알림(쓰기 없음)
 *  (마) 끈 분의 취소된 수업 안내는 '그 줄만 있는 알림'과 '다른 안내도 적힌 알림'을 나눠 쓰고, 막대는 경고
 *  (바) 블록 머리에 없는 요일은 견주지 않음
 */
import * as fs from 'fs';
import * as path from 'path';
import {
  IChangeSet,
  PRUNE_LATEST_TEXT,
  PRUNED_TELL_TEXT,
  buildNotices,
  changeDates,
  changeSources,
  coveredDates,
  dateKey,
  dateLabel,
  goneSourceReminders,
  goneSourceRemindText,
  parseChangeWorkbook,
  planConfirmCounts,
  planReminders,
  protectedGoneReminders,
  protectGoneText,
  prunedRemindText,
  remindKey,
  remindResultText,
  sendConfirmText,
  staleReminders,
  todayTooLate
} from '../services/classChange';
import { IRemindCarry, pruneFailText, remindCarry, remindHasNews, sentTodayFail, tellWarns, toQueued, withCarry } from '../services/remindQueue';
import { noticeLines, htmlToText } from '../services/today';
import { IScheduleGrid } from '../services/schedule';

const readSrc = (rel: string): string => fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter', rel), 'utf8');

/** 이번 주: 월 12/7 … 목 12/10(오늘) … 금 12/11 */
const THU = '2026-12-10';
const FRI = '2026-12-11';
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
 * who = 넣을 선생님 블록(없으면 학교 전체). head = 블록 머리. readOn = 파일을 읽는 날
 */
const WEEK = ['월(7)', '화(8)', '수(9)', '목(10)', '금(11)'];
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
// ---------------------------------------------------------------- 가짜 예약 목록 + 화면과 같은 계산

const MON_0900 = at('2026-12-07', '09:00');

type Raw = Parameters<typeof toQueued>[0][0];
type Plan = ReturnType<typeof planReminders>;
interface IUpload {
  plan: Plan;
  goneSrc: ReturnType<typeof goneSourceReminders>;
  stale: ReturnType<typeof staleReminders>;
  protectGone: ReturnType<typeof protectedGoneReminders>;
  pruned: { name: string; date: string; removed?: boolean }[];
  confirm: string;
  /** 결과 막대 글(쓰기가 모두 됨: remindResultText + 덜어 내기 줄 + 아직 안 간 알림 줄 + 끈 분 줄, 화면 순서) */
  bar: string;
  /** 결과 막대 값(경고 판단·이어 붙이기) */
  result: { pruned?: { name: string; date: string; removed?: boolean }[]; protectGone?: ReturnType<typeof protectedGoneReminders> };
}
class FakeList {
  public rows: Raw[] = [];
  private seq = 0;
  /**
   * 화면(ClassChangeView remindPlan·saveReminders·send)과 같은 인자로 계획을 세우고 목록에 그대로 적용.
   * off = 받는 사람에서 끈 분(이름): 그분께는 걸지 않고(protect) 남은 취소된 수업만 알림
   */
  public upload(set: IChangeSet, when: Date, o: { off?: string[] } = {}): IUpload {
    const off = o.off || [];
    const weeks = set.weeks;
    const changes = set.changes;
    const day = dateKey(when);
    const quiet = todayTooLate(when) ? [day] : [];
    const queued = toQueued(this.rows.filter((r) => String(r.fields.NotifyDate) >= day), day, quiet[0]);
    const notices = buildNotices(changes, hr).filter((n) => n.roles.indexOf('changed') >= 0 || n.roles.indexOf('homeroom') >= 0);
    const items = notices
      .filter((n) => off.indexOf(n.name) < 0)
      .map((n) => ({ notice: n, email: mail[n.name], dates: Object.keys(n.byDate).filter((d) => d >= day) }))
      .filter((x) => x.dates.length);
    const protect = buildNotices(changes, hr)
      .filter((n) => off.indexOf(n.name) >= 0)
      .map((n) => ({ notice: n, email: mail[n.name] }));
    const sources = changeSources(changes, weeks);
    const dates = coveredDates(changes, weeks).filter((d) => d >= day);
    const plan = planReminders({
      items,
      queued,
      sources,
      sender: '담당',
      quiet,
      prune: {
        dates,
        protect: protect.map((x) => x.email),
        sentDates: weeks ? [] : quiet.filter((d) => changeDates(changes).indexOf(d) < 0),
        present: buildNotices(changes, hr).map((n) => ({ notice: n, email: mail[n.name] }))
      }
    });
    const stale = staleReminders(queued, changes, undefined, weeks);
    const goneSrc = goneSourceReminders(queued, changes, day, { weeks, update: plan.update });
    const protectGone = protectedGoneReminders(queued, protect, sources, dates, quiet);
    const { already, replaced, pruned } = planConfirmCounts(plan);
    const confirm = sendConfirmText({
      n: items.length,
      attach: false,
      remindCount: plan.add.filter((a) => !a.quiet).length,
      already,
      replaced,
      same: plan.same,
      pruned,
      protectGone,
      goneSrc,
      stale,
      sentPruned: plan.sentPruned,
      todaySkipped: false
    });
    const fails = plan.sentPruned.map((x) => sentTodayFail(`${x.name} ${dateLabel(x.date)}`, remindKey(x.email, x.date), x));
    const touched = plan.update.filter((u) => !u.pruned && u.dropped !== 'only');
    const bar = [
      remindResultText({
        ok: plan.add.filter((a) => !a.quiet).length,
        updated: touched.filter((u) => quiet.indexOf(u.date) < 0).length,
        today: touched.filter((u) => quiet.indexOf(u.date) >= 0).length + plan.add.filter((a) => a.quiet).length,
        removed: plan.remove.length,
        pruned,
        stale,
        goneSrc,
        protectGone
      }),
      fails.length ? pruneFailText(fails, 10, quiet[0], !goneSrc.length) : '',
      stale.length ? '이 엑셀에 없는 날 예전 알림' : '',
      goneSrc.length ? goneSourceRemindText(goneSrc) : '',
      protectGone.length ? protectGoneText(protectGone, false) : ''
    ]
      .filter((t) => !!t)
      .join(' ');
    plan.add.forEach((a) => {
      const id = String(++this.seq);
      this.rows.push({ id, eTag: `"{ab12cd34-0000-4000-8000-0000000000${id.padStart(2, '0')}},1"`, fields: { ...a.fields, NotifyDate: a.date, ToEmail: a.email, Sent: !!a.quiet } });
    });
    plan.update.forEach((u) => Object.assign(this.find(u.id).fields, u.fields));
    plan.remove.forEach((x) => (this.rows = this.rows.filter((r) => r.id !== x.id)));
    plan.sentPruned.forEach((x) => x.message && (this.find(x.id).fields.Message = x.message));
    return {
      plan,
      goneSrc,
      stale,
      protectGone,
      pruned,
      confirm,
      bar,
      result: { ...(pruned.length ? { pruned } : {}), ...(protectGone.length ? { protectGone } : {}) }
    };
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
  /** 목록 전체의 모양(받는 분|날짜|보냄|줄) — 쓰기가 없었는지 견줄 때 */
  public snapshot(): string[] {
    return this.rows.map((r) => `${this.label(r)}|${!!r.fields.Sent}|${this.lines(String(r.fields.ToEmail), String(r.fields.NotifyDate)).join('/')}`).sort();
  }
}
const k = (who: string, d: string): string => `${mail[who]}|${d}`;
const ids = (list: { email: string; date: string }[]): string[] => list.map((x) => `${x.email}|${x.date}`).sort();
const count = (s: string, sub: string): number => s.split(sub).length - 1;
/** 쓰기가 하나도 없는 계획(더하기·고치기·지우기·이미 간 줄 표시) */
const noWrites = (p: Plan): boolean => !p.add.length && !p.update.length && !p.remove.length && !p.sentPruned.length;

const WED_1700 = at('2026-12-09', '17:00');
const lastLine = (s: string): string => s.split('\n').pop() || '';

// ---------------------------------------------------------------- (가) '빠짐'만 남은 선생님의 맞는 줄

describe("(가) 고친 판에서 '빠짐'만 남은 선생님의 그날 맞는 줄은 덜어 내지도 (취소)로 표시하지도 않음", () => {
  /** v1: 선생A 목 3교시 출장(빠짐) + 금 5교시 보충(들어감), 선생B 목 3교시 102반 들어감 */
  const v1 = (): IChangeSet => book({ 선생A: { 3: { 3: '' }, 4: { 5: '102 국어' } }, 선생B: { 3: { 3: '102 수학' } } }, undefined, WEEK, MON_0900);
  /** v2: 금 보충만 취소(목 출장은 그대로) → 선생A는 목 '빠짐'만(당일 알림 대상 아님) */
  const v2 = (on: Date = WED_1600): IChangeSet => book({ 선생A: { 3: { 3: '' } }, 선생B: { 3: { 3: '102 수학' } } }, undefined, WEEK, on);

  it('7:20 전: 선생A 목 알림(그대로 맞음)은 두고 금 보충 알림만 지우며 이름도 금 것만', () => {
    const l = new FakeList();
    l.upload(v1(), MON_0900);
    const thuA = l.lines(mail.선생A, THU);
    expect(thuA).toEqual(['3교시 · 102 국어 수업 빠짐']);
    const u = l.upload(v2(), WED_1600);
    expect(u.plan.remove.map((x) => `${x.email}|${x.date}`).sort()).toEqual([k('선생A', FRI), k('담임J', FRI)].sort());
    expect([...u.plan.update, ...u.plan.remove].some((x) => x.email === mail.선생A && x.date === THU)).toBe(false);
    expect(u.pruned.some((x) => x.name === '선생A' && x.date === THU)).toBe(false);
    expect(u.confirm).not.toContain('12/10 선생A');
    expect(u.confirm).toMatch(/예약 알림 2건\(12\/11 (선생A|담임J), 12\/11 (선생A|담임J)\)을 지웁니다\./);
    expect(u.bar).not.toContain('12/10 선생A');
    expect(l.lines(mail.선생A, THU)).toEqual(thuA);
    expect(l.flow(THU)).toContain(k('선생A', THU));
  });

  it("7:20 뒤: 이미 간 선생A 목 알림에 (취소)를 쓰지 않고 '오늘 수업이 빠진' 분으로 세지 않음", () => {
    const l = new FakeList();
    l.upload(v1(), MON_0900);
    l.flow(THU);
    const u = l.upload(v2(THU_0750), THU_0750);
    expect(u.plan.sentPruned.some((x) => x.email === mail.선생A)).toBe(false);
    expect(l.lines(mail.선생A, THU)).toEqual(['3교시 · 102 국어 수업 빠짐']);
    expect(u.confirm).not.toContain('오늘 수업이 이번 엑셀에서 빠진');
    expect(u.bar).not.toContain('직접 알려야');
    // 금 보충(진짜 취소)은 지금처럼 지우고 이름
    expect(ids(u.plan.remove)).toEqual([k('선생A', FRI), k('담임J', FRI)].sort());
    expect(u.confirm).toContain('12/11 선생A');
  });

  it("같은 날 옮김(빠짐+들어감)이 고친 판에서 '빠짐'만 남음: 들어감 줄만 빼고(이름·날짜), 맞는 빠짐 줄은 남김", () => {
    const l = new FakeList();
    l.upload(book({ 선생A: { 3: { 3: '', 5: '102 국어' } } }), WED_1500);
    const u = l.upload(book({ 선생A: { 3: { 3: '' } }, 선생D: { 3: { 3: '102 국어' } } }), WED_1600);
    expect(u.plan.update.filter((x) => x.pruned).map((x) => `${x.email}|${x.date}`)).toEqual([k('선생A', THU)]);
    expect(u.plan.remove.some((x) => x.email === mail.선생A)).toBe(false);
    expect(u.pruned).toContainEqual({ name: '선생A', date: THU });
    expect(u.confirm).toMatch(/12\/10 선생A\)에서는? 그 수업 줄만 뺍니다/);
    expect(l.lines(mail.선생A, THU)).toEqual(['3교시 · 102 국어 수업 빠짐']);
  });

  it('같은 모양 7:20 뒤: 취소된 들어감 줄에만 (취소), 맞는 빠짐 줄은 그대로', () => {
    const l = new FakeList();
    l.upload(book({ 선생A: { 3: { 3: '', 5: '102 국어' } } }), WED_1500);
    l.flow(THU);
    const u = l.upload(book({ 선생A: { 3: { 3: '' } }, 선생D: { 3: { 3: '102 국어' } } }, undefined, WEEK, THU_0750), THU_0750);
    expect(u.plan.sentPruned.filter((x) => x.email === mail.선생A).length).toBe(1);
    expect(l.lines(mail.선생A, THU)).toEqual(['3교시 · 102 국어 수업 빠짐', '(취소) 5교시 · 102 국어 수업 들어감']);
  });
});

// ---------------------------------------------------------------- (나) 받는 분 알림에서 통째로 빠지는 변경

describe('(나) 7:20 전 받는 분 알림에서 한 수업 변경이 통째로 빠지면 이름·날짜 + 직접 알릴 할 일', () => {
  /** v1: 선생A 목 3→5교시(102) */
  const v1 = (): IChangeSet => book({ 선생A: { 3: { 3: '', 5: '102 국어' } } }, undefined, WEEK, MON_0900);
  /** v2 = v1 + 선생B 목 5→6교시(102): 담임J 목 알림에 두 분 줄 */
  const v2 = (): IChangeSet => book({ 선생A: { 3: { 3: '', 5: '102 국어' } }, 선생B: { 3: { 5: '', 6: '102 수학' } } });

  it('선생B 것만 취소한 판: 담임J 알림은 줄만 빼는 알림으로 이름·날짜, 바꿉니다에 세지 않음', () => {
    const l = new FakeList();
    l.upload(v1(), MON_0900);
    l.upload(v2(), WED_1500);
    expect(l.lines(mail.담임J, THU).length).toBe(4);
    const u = l.upload(book({ 선생A: { 3: { 3: '', 5: '102 국어' } } }, undefined, WEEK, WED_1700), WED_1700);
    expect(ids(u.plan.remove)).toEqual([k('선생B', THU)]);
    expect(u.plan.update.map((x) => `${x.email}|${x.date}|${x.dropped}`)).toEqual([`${k('담임J', THU)}|only`]);
    expect(planConfirmCounts(u.plan).already).toBe(0);
    expect(u.confirm).toContain('예약 알림 1건(12/10 선생B)을 지우고, 1건(12/10 담임J)에서는 그 수업 줄만 뺍니다.');
    expect(count(u.confirm, PRUNED_TELL_TEXT)).toBe(1);
    expect(u.confirm).not.toContain('새 내용으로 바꿉니다');
    expect(lastLine(u.confirm)).toBe(`• ${PRUNE_LATEST_TEXT}`);
    expect(u.bar).toContain('예약 알림 1건(12/10 선생B)을 지웠고, 1건(12/10 담임J)에서는 그 수업 줄만 뺐습니다.');
    expect(u.bar).not.toContain('고쳤습니다');
    expect(tellWarns(u.result)).toBe(true);
    expect(l.lines(mail.담임J, THU).every((x) => x.indexOf('선생A') >= 0)).toBe(true);
    expect(l.lines(mail.담임J, THU).length).toBe(2);
  });

  it("선생B 취소 + 선생A 교시 바뀜: 담임J는 이름·날짜에도, '바꿉니다'에는 선생A 줄만", () => {
    const l = new FakeList();
    l.upload(v1(), MON_0900);
    l.upload(v2(), WED_1500);
    const u = l.upload(book({ 선생A: { 3: { 3: '', 6: '102 국어' } } }, undefined, WEEK, WED_1700), WED_1700);
    expect(u.plan.update.find((x) => x.email === mail.담임J)!.dropped).toBe('more');
    expect(u.plan.update.find((x) => x.email === mail.선생A)!.dropped).toBeUndefined();
    expect(u.confirm).toContain('• 예전 줄 2개를 새 내용으로 바꿉니다. 다른 변경 줄은 그대로 둡니다.');
    expect(u.confirm).toContain('1건(12/10 담임J)에서는 그 수업 줄만 뺍니다.');
    expect(u.bar).toContain('이미 걸린 알림 2건을 새 내용으로 고쳤습니다.');
    expect(count(u.confirm, '12/10 담임J')).toBe(1);
  });

  it('교시만 바뀐 같은 선생님 줄은 예전처럼 바꿉니다(이름 없음)', () => {
    const l = new FakeList();
    l.upload(v1(), MON_0900);
    const u = l.upload(book({ 선생A: { 3: { 3: '', 6: '102 국어' } } }), WED_1500);
    expect(u.plan.update.every((x) => !x.dropped)).toBe(true);
    expect(u.pruned).toEqual([]);
    expect(u.confirm).toContain('• 예전 줄 2개를 새 내용으로 바꿉니다.');
  });

  it('같은 판을 7:20 뒤(이미 감)에 올리면 예전처럼 직접 알릴 분으로만(덜어 낸 이름 목록과 겹치지 않음)', () => {
    const l = new FakeList();
    l.upload(v1(), MON_0900);
    l.upload(v2(), WED_1500);
    l.flow(THU);
    const u = l.upload(book({ 선생A: { 3: { 3: '', 5: '102 국어' } } }, undefined, WEEK, THU_0750), THU_0750);
    expect(u.plan.sentPruned.map((x) => x.email).sort()).toEqual([mail.선생B, mail.담임J].sort());
    expect(u.pruned).toEqual([]);
    expect(u.plan.update.every((x) => !x.dropped)).toBe(true);
  });
});

// ---------------------------------------------------------------- (다) '가장 최근 판' 줄

describe("(다) '가장 최근 판이 아니면 취소'는 예전 줄을 지우거나 바꾸거나 (취소)로 표시할 때 끝에 한 번", () => {
  const v1 = (on: Date = WED_1500): IChangeSet => book({ 선생A: { 3: { 3: '', 5: '102 국어' } } }, undefined, WEEK, on);
  const v2 = (on: Date = WED_1600): IChangeSet => book({ 선생A: { 3: { 3: '', 5: '102 국어' } }, 선생C: { 3: { 6: '', 7: '104 영어' } } }, undefined, WEEK, on);

  it('7:20 뒤 앞 판을 올림(더해진 것이 오늘뿐): (취소) 표시와 함께 끝에 한 번', () => {
    const l = new FakeList();
    l.upload(v1(), WED_1500);
    l.upload(v2(), WED_1600);
    l.flow(THU);
    const u = l.upload(v1(THU_0750), THU_0750);
    expect(u.pruned).toEqual([]);
    expect(u.plan.sentPruned.filter((x) => !!x.message).map((x) => x.email).sort()).toEqual([mail.선생C, mail.담임K].sort());
    expect(count(u.confirm, PRUNE_LATEST_TEXT)).toBe(1);
    expect(lastLine(u.confirm)).toBe(`• ${PRUNE_LATEST_TEXT}`);
  });

  it('7:20 전 앞 판이 받는 분 알림의 새 줄만 지움: 빠지는 보충 줄은 이름·날짜로, 끝에 한 번', () => {
    const l = new FakeList();
    l.upload(book({ 선생B: { 3: { 5: '', 6: '102 수학' } } }), WED_1500);
    l.upload(book({ 선생B: { 3: { 5: '', 6: '102 수학', 7: '102 수학' } } }), WED_1600);
    const u = l.upload(book({ 선생B: { 3: { 5: '', 6: '102 수학' } } }, undefined, WEEK, WED_1700), WED_1700);
    // 같은 선생님 변경의 줄 일부(7교시 보충)만 빠져도 그 줄을 안내받은 분께 직접 알리게 이름·날짜로
    expect(u.pruned.map((x) => x.name).sort()).toEqual(['담임J', '선생B']);
    expect(ids(u.plan.update)).toEqual([k('선생B', THU), k('담임J', THU)].sort());
    expect(count(u.confirm, PRUNE_LATEST_TEXT)).toBe(1);
    expect(lastLine(u.confirm)).toBe(`• ${PRUNE_LATEST_TEXT}`);
  });

  it('새 알림만 더하거나 같은 판을 다시 올리면 나오지 않음', () => {
    const l = new FakeList();
    l.upload(v1(), WED_1500);
    const add = l.upload(v2(), WED_1600);
    expect(add.plan.update).toEqual([]);
    expect(add.confirm).not.toContain(PRUNE_LATEST_TEXT);
    const again = l.upload(v2(WED_1700), WED_1700);
    expect(noWrites(again.plan)).toBe(true);
    expect(again.confirm).not.toContain(PRUNE_LATEST_TEXT);
  });
});

// ---------------------------------------------------------------- (라) 끈 분께 바뀌거나 새로 더해진 변경

describe('(라) 받는 사람에서 끈 분께 바뀌거나 새로 더해진 수업 변경은 이름·날짜로 알림(쓰기 없음)', () => {
  const v1 = (): IChangeSet => book({ 선생A: { 3: { 3: '', 5: '102 국어' } }, 선생B: { 3: { 5: '', 6: '102 수학' } } });
  /** v2: 선생A 목 3→7교시로 바뀜(선생B 그대로) */
  const v2 = (on: Date = WED_1600): IChangeSet => book({ 선생A: { 3: { 3: '', 7: '102 국어' } }, 선생B: { 3: { 5: '', 6: '102 수학' } } }, undefined, WEEK, on);

  it('담임J를 끈 채 교시가 바뀐 판: 담임J 알림은 쓰지 않고 이름·날짜로 켜고 보내거나 직접 알려 달라고(경고)', () => {
    const l = new FakeList();
    l.upload(v1(), WED_1500);
    const before = l.lines(mail.담임J, THU);
    const u = l.upload(v2(), WED_1600, { off: ['담임J', '선생B'] });
    expect([...u.plan.update, ...u.plan.remove].some((x) => x.email === mail.담임J)).toBe(false);
    expect(u.protectGone.map((x) => `${x.email}|${x.date}|${!!x.changed}|${x.from.length}`)).toEqual([`${k('담임J', THU)}|true|0`]);
    expect(u.confirm).toContain(
      // 담임J 알림에는 그대로 맞는 선생B 줄도 있어 지우라고 하지 않음
      '• 받는 사람에서 끈 선생님의 예약 알림 1건(12/10 담임J)에는 이번 엑셀과 맞는 줄과 달라진 줄이 함께 적혀 예전 내용 그대로 그날 아침 7시 30분에 갑니다. 지우면 맞는 안내도 가지 않으니 알림은 두고, 바뀐 수업은 알림과 다르다고 그분께 직접 알려 주세요. 직접 하는 대신 받는 사람에서 켜고 보내면 그분 알림을 이번 엑셀대로 맞춥니다(그분께 채팅도 갑니다).'
    );
    expect(u.bar).toContain('1건(12/10 담임J)에는 이번 엑셀과 맞는 줄과 달라진 줄이 함께 적혀 예전 내용 그대로');
    expect(u.bar).not.toContain('켜고 보내');
    expect(count(u.confirm, '받는 사람에서 끈')).toBe(1);
    expect(tellWarns(u.result)).toBe(true);
    expect(l.lines(mail.담임J, THU)).toEqual(before);
  });

  it('맞춰진 뒤 같은 판을 끄고 다시 올리면 아무 말 없음, 처음 끈 분도 알림이 없는 날은 직접 알리라고(놓치지 않음)', () => {
    const l = new FakeList();
    l.upload(v1(), WED_1500);
    l.upload(v2(), WED_1600);
    const again = l.upload(v2(WED_1700), WED_1700, { off: ['담임J', '선생A', '선생B'] });
    expect(noWrites(again.plan)).toBe(true);
    expect(again.protectGone).toEqual([]);
    // 새로 더해진 선생C·담임K를 끔: 그날 채팅도 알림도 가지 않으니 앞서 안내받았는지와 상관없이 이름·날짜로(이미 알렸으면 그대로)
    const fresh = l.upload(book({ 선생A: { 3: { 3: '', 7: '102 국어' } }, 선생B: { 3: { 5: '', 6: '102 수학' } }, 선생C: { 3: { 6: '', 7: '104 영어' } } }, undefined, WEEK, WED_1700), WED_1700, {
      off: ['선생C', '담임K']
    });
    expect(fresh.protectGone.map((x) => `${x.email}|${x.date}|${!!x.added}`).sort()).toEqual([`${k('선생C', THU)}|true`, `${k('담임K', THU)}|true`]);
    expect(fresh.confirm).toContain('앞서 채팅으로 수업 변경을 안내한 분이면 바뀐 내용을 그분께 직접 알려 주세요.');
  });

  it('앞서 안내받아 끈 선생A께 금 변경이 새로 더해짐: 그 날을 이름·날짜로(담임K는 켜 둬 새로 걸림)', () => {
    const l = new FakeList();
    l.upload(book({ 선생A: { 3: { 3: '', 5: '102 국어' } } }, undefined, WEEK, MON_0900), MON_0900);
    const u = l.upload(book({ 선생A: { 3: { 3: '', 5: '102 국어' }, 4: { 2: '', 4: '104 국어' } } }), WED_1500, { off: ['선생A', '담임J'] });
    // 월요일에 걸린 선생A 목 알림이 목록에 있어 앞서 안내된 분(told): 무조건 직접 알리라고
    expect(u.protectGone.map((x) => `${x.email}|${x.date}|${!!x.added}|${!!x.told}`)).toEqual([`${k('선생A', FRI)}|true|true`]);
    expect(ids(u.plan.add)).toEqual([k('담임K', FRI)]);
    expect(u.confirm).toContain(
      '받는 사람에서 끈 선생님 1명(12/11 선생A)은 앞서 이 앱으로 수업 변경이 안내된 분인데, 적힌 날의 이번 엑셀 수업 변경은 채팅으로도 당일 알림으로도 받지 않습니다. 그분께 직접 알려 주세요.'
    );
    expect(l.on(FRI)).toEqual([k('담임K', FRI)]);
  });

  it("끈 '원래 선생님'의 알림에 취소된 들어감 줄이 남음: 바뀐 것으로 알림", () => {
    const l = new FakeList();
    l.upload(book({ 선생A: { 3: { 3: '', 5: '102 국어' } } }), WED_1500);
    const u = l.upload(book({ 선생A: { 3: { 3: '' } }, 선생D: { 3: { 3: '102 국어' } } }), WED_1600, { off: ['선생A'] });
    expect([...u.plan.update, ...u.plan.remove].some((x) => x.email === mail.선생A)).toBe(false);
    expect(u.protectGone.map((x) => `${x.email}|${!!x.changed}`)).toEqual([`${mail.선생A}|true`]);
  });
});

// ---------------------------------------------------------------- (마) 끈 분 취소 안내 나눠 쓰기

describe("(마) 끈 분의 취소된 수업 안내: '그 줄만 있는 알림'과 '다른 안내도 적힌 알림'을 나눔, 막대는 경고", () => {
  it('선생A(그 줄만)와 담임J(선생B 줄도)를 끈 채 선생A 목 취소', () => {
    const l = new FakeList();
    l.upload(book({ 선생A: { 3: { 3: '', 4: '102 국어' }, 4: { 2: '', 4: '104 국어' } }, 선생B: { 3: { 5: '', 6: '102 수학' } } }), WED_1500);
    const u = l.upload(book({ 선생A: { 4: { 2: '', 4: '104 국어' } }, 선생B: { 3: { 5: '', 6: '102 수학' } } }), WED_1600, { off: ['선생A', '담임J'] });
    expect(u.protectGone.map((x) => `${x.email}|${x.date}|${!!x.only}|${!!x.changed}`).sort()).toEqual([`${k('선생A', THU)}|true|false`, `${k('담임J', THU)}|false|false`].sort());
    const text = protectGoneText(u.protectGone, false);
    expect(text).toContain(
      "그 줄만 있는 1건(12/10 선생A)은 '📬 예약된 당일 알림'에서 지우고 앞서 채팅으로 안내받은 분이면 취소됐다고 직접 알려 주시고, 다른 수업 안내도 적힌 1건(12/10 담임J)은 지우면 그 안내도 가지 않으니 그분께 직접 알려 주세요."
    );
    expect(count(u.confirm, '받는 사람에서 켜고 보내면')).toBe(1);
    expect(tellWarns({ protectGone: u.protectGone })).toBe(true);
    expect(noWrites(u.plan)).toBe(true);
    expect([...u.plan.update, ...u.plan.remove].some((x) => x.email === mail.선생A || x.email === mail.담임J)).toBe(false);
  });

  it('다시 걸기 이어 붙이기·결과 글: 바뀐 변경 줄도 남음', () => {
    const pg = [{ id: '+a@x|2026-12-11', name: '선생A', email: mail.선생A, date: FRI, from: [], added: true }];
    const c = remindCarry({ protectGone: pg });
    expect(withCarry<IRemindCarry & { ok: number }>({ ok: 0 }, c).protectGone).toEqual(pg);
    expect(remindHasNews(c)).toBe(true);
    expect(remindResultText({ ok: 0, protectGone: pg })).toBe('');
    // 알림 없는 날(added)만이면 사실 안내라 막대를 노랑으로 올리지 않음(줄은 보임)
    expect(tellWarns({ protectGone: pg })).toBe(false);
  });
});

// ---------------------------------------------------------------- (바) 블록 머리에 없는 요일

describe('(바) 블록 머리에 없는 요일은 견주지 않음', () => {
  /** 선생A 블록 하나: head 머리, cell(요일, 교시) 칸 */
  const one = (head: string[], cell: (d: number, p: number) => string): IChangeSet => {
    const rows: string[][] = [['선생A', ...head]];
    for (let p = 1; p <= 7; p++) rows.push([`${p}교시`, ...[0, 1, 2, 3, 4].map((d) => cell(d, p))]);
    return parseChangeWorkbook([{ name: '교사시간표', rows }], BASE, WED_1500);
  };
  const sem = (d: number, p: number): string => (SEM.선생A[d] || {})[p] || '';

  it('금요일 휴업으로 월~목만 찍힌 판: 금 학기 수업을 빠짐으로 읽지 않음', () => {
    const r = one(['월(7)', '화(8)', '수(9)', '목(10)', ''], (d, p) => (d === 4 ? '' : d === 3 && p === 3 ? '' : sem(d, p)));
    expect(r.changes.map((c) => `${c.date}|${c.period}|${c.kind}`)).toEqual([`${THU}|3|out`]);
    expect(r.weeks).toEqual([{ teacher: '선생A', dates: ['2026-12-07', '2026-12-08', '2026-12-09', THU] }]);
  });

  it('머리가 수~금인 판: 월·화 빈칸을 빠짐으로 읽지 않음', () => {
    const r = one(['', '', '수(9)', '목(10)', '금(11)'], (d, p) => (d < 2 ? '' : d === 3 && p === 3 ? '' : sem(d, p)));
    expect(r.changes.map((c) => `${c.date}|${c.period}|${c.kind}`)).toEqual([`${THU}|3|out`]);
  });
});

// ---------------------------------------------------------------- 화면 연결·글

describe('화면 연결·글', () => {
  const v = readSrc('components/ClassChangeView.tsx');
  it('받는 분 전원을 덜어 내기에 넘기고, 확인 창 수는 공용 계산, 결과 막대는 통째로 빠진 받는 분 알림도 이름으로', () => {
    expect(v).toContain('present: recipients.filter((r) => r.teacher).map((r) => ({ notice: r.notice, email: r.teacher!.email })),');
    expect(v).toContain('({ already, replaced, pruned } = planConfirmCounts(plan));');
    expect(v).toContain('if (u.dropped) prunedDone.push({ name: u.name, date: u.date });');
    expect(v).toContain("if (u.dropped !== 'only') {");
    expect(v).toContain('protectGoneLines(remindResult.protectGone, false)');
  });
  it('화면 글에 내부 번호 없음', () => {
    const texts = [
      PRUNE_LATEST_TEXT,
      protectGoneText(
        [
          { name: '담임J', date: THU, from: [], changed: true },
          { name: '선생A', date: FRI, from: [], added: true },
          { name: '선생A', date: THU, from: ['변경|선생A'], only: true },
          { name: '담임J', date: FRI, from: ['변경|선생A'] }
        ],
        true
      ),
      prunedRemindText([{ name: '담임J', date: THU }], false)
    ];
    texts.forEach((t) => expect(t).not.toMatch(/R\d{2}|round/i));
  });
});
