/**
 * 26회차 g1 시험(수업변경 주간 시간표·덜어 내기 안내. 실제 학교 시스템에는 보내지 않는다. 이름·메일은 지어낸 값).
 * 입력은 모두 실제 파서(parseChangeWorkbook)로 읽은 실제 모양: 수업변경은 학기 시간표 칸을 채운 주간 시간표(학교 전체 블록), 보강수업 현황은
 * 결강 선생님 한 분에 파일 하나. 화면처럼 계획을 가짜 목록에 그대로 적용하고 7:30 흐름은 그날 안 간 줄을 보냄.
 *  (가) 주간 시간표의 '이 엑셀에 없는 날 예전 알림'은 그 파일의 주 안만(다른 주 파일이 건 맞는 알림을 지우라고 하지 않음)
 *  (나) 7:20 전 덜어 내기로 지우거나 줄을 뺄 알림은 확인 창·결과 막대에 이름·날짜로('바꿉니다'와 나눔) + 직접 알릴 할 일 + 최신 판이 아니면 취소
 *  (다) 받는 사람에서 끈 분의 알림에 남은 취소된 수업은 쓰지 않고 확인 창·결과 막대에 알림(7:20 뒤 이미 갔으면 직접 알려 주세요)
 *  (라) 누적 시간표를 그대로·더해서 다시 올리면 7:20 앞뒤 모두 지우거나 고치는 것이 없음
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

const MON_0900 = at('2026-12-07', '09:00');
const MON = '2026-12-07';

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

// ---------------------------------------------------------------- (가) 이 엑셀에 없는 날 예전 알림은 그 주 안만

describe("(가) 주간 시간표의 '이 엑셀에 없는 날 예전 알림'은 그 파일의 주 안만", () => {
  /** 이번 주: 선생A 목 3→5교시, 선생B 금 3→4교시 */
  const thisWeek = (): IChangeSet => book({ 선생A: { 3: { 3: '', 5: '102 국어' } }, 선생B: { 4: { 3: '', 4: '102 수학' } } }, undefined, WEEK, MON_0900);
  /** 다음 주: 선생A 월 1→2교시, 선생B 목 5→6교시 */
  const nextWeek = (on: Date): IChangeSet => book({ 선생A: { 0: { 1: '', 2: '102 국어' } }, 선생B: { 3: { 5: '', 6: '102 수학' } } }, undefined, WEEK_NEXT, on);

  it('이번 주 파일 뒤 다음 주 파일: 이번 주 남은 맞는 알림을 지우라고 하지 않고 지우지도 않음', () => {
    const l = new FakeList();
    l.upload(thisWeek(), MON_0900);
    const before = l.snapshot();
    const wed = at('2026-12-09', '15:00');
    const u = l.upload(nextWeek(wed), wed);
    expect(u.stale).toEqual([]);
    expect(u.confirm).not.toContain('이 엑셀에 없는 날 예전 알림');
    expect(u.bar).not.toContain('이 엑셀에 없는 날 예전 알림');
    expect(u.plan.update).toEqual([]);
    expect(u.plan.remove).toEqual([]);
    expect(u.pruned).toEqual([]);
    // 이번 주 알림은 그대로, 다음 주 알림만 더해짐
    const added = l.snapshot().filter((x) => before.indexOf(x) < 0);
    expect(added.length).toBe(4);
    expect(added.every((x) => x.indexOf(`|${NEXT_MON}|`) >= 0 || x.indexOf('|2026-12-17|') >= 0)).toBe(true);
    before.forEach((x) => expect(l.snapshot()).toContain(x));
    expect(l.flow(THU)).toEqual([k('선생A', THU), k('담임J', THU)].sort());
    expect(l.flow(FRI)).toEqual([k('선생B', FRI), k('담임J', FRI)].sort());
  });

  it('다음 주 파일 뒤 이번 주 고친 누적 파일: 다음 주 맞는 알림을 지우라고 하지 않음(고칠 것만 고침)', () => {
    const l = new FakeList();
    l.upload(thisWeek(), MON_0900);
    const thu = at(THU, '15:00');
    const n = l.upload(nextWeek(thu), thu);
    expect(n.stale).toEqual([]);
    const nextRows = l.snapshot().filter((x) => x.indexOf(NEXT_MON) >= 0 || x.indexOf('2026-12-17') >= 0);
    expect(nextRows.length).toBe(4);
    // 금 07:00 이번 주 고친 누적 파일: 선생B 금 4→5교시로 고침
    const fri = at(FRI, '07:00');
    const u = l.upload(book({ 선생A: { 3: { 3: '', 5: '102 국어' } }, 선생B: { 4: { 3: '', 5: '102 수학' } } }, undefined, WEEK, fri), fri);
    expect(ids(u.plan.update)).toEqual([k('선생B', FRI), k('담임J', FRI)].sort());
    expect(u.plan.update.every((x) => !x.pruned)).toBe(true);
    expect(u.stale).toEqual([]);
    expect(u.confirm).not.toContain('이 엑셀에 없는 날 예전 알림');
    expect(u.confirm).toContain('새 내용으로 바꿉니다');
    nextRows.forEach((x) => expect(l.snapshot()).toContain(x));
  });

  it('금 7:20 전 다음 주 파일: 30분 뒤 갈 오늘 알림을 지우라고 하지 않음, 7:30 흐름이 그대로 보냄', () => {
    const l = new FakeList();
    l.upload(thisWeek(), MON_0900);
    const fri = at(FRI, '07:00');
    const u = l.upload(nextWeek(fri), fri);
    expect(u.stale).toEqual([]);
    expect(noWrites({ ...u.plan, add: [] })).toBe(true);
    expect(l.flow(FRI)).toEqual([k('선생B', FRI), k('담임J', FRI)].sort());
  });

  it('머리에 수~금만 적힌 블록: 그 범위 밖 날(월)은 세지 않음, 날짜를 손으로 고쳐 주를 쓰지 않으면 예전처럼 셈', () => {
    const l = new FakeList();
    l.upload(book({ 선생A: { 0: { 1: '', 3: '102 국어' } } }, undefined, WEEK, at(MON, '06:00')), at(MON, '06:00'));
    // 월 알림이 걸린 뒤, 같은 주 수~금만 담은 블록(선생A 목 변경)
    const rows = [['선생A', '', '', '수(9)', '목(10)', '금(11)'], ['3교시', '', '', '', '', ''], ['5교시', '', '', '', '102 국어', '']];
    const part = parseChangeWorkbook([{ name: '교사', rows }], BASE, at(MON, '06:30'));
    expect(part.weeks).toEqual([{ teacher: '선생A', dates: ['2026-12-09', THU, FRI] }]);
    const queued = toQueued(l.rows, MON);
    expect(ids(staleReminders(queued, part.changes, undefined, part.weeks))).toEqual([]);
    // 범위는 머리 날짜의 처음~끝. 화면이 weeks를 넘기지 않으면(날짜를 손으로 고침) 예전처럼 월 알림을 셈
    expect(staleReminders(queued, part.changes, undefined, undefined).length).toBe(2);
  });

  it('보강수업 현황(주 없음)은 예전 그대로: 여러 날 결강 중 하루를 뺀 판이면 그날 알림을 알림', () => {
    const l = new FakeList();
    const c1 = coverBook('가가', [['2026-12-10', '3', '102', '국어', '선생A'], ['2026-12-11', '2', '104', '과학', '선생D']]);
    l.upload(c1, WED_1500);
    expect(l.on(FRI)).toEqual([k('선생D', FRI), k('담임K', FRI)].sort());
    const u = l.upload(coverBook('가가', [['2026-12-10', '3', '102', '국어', '선생A']]), WED_1600);
    expect(ids(u.stale)).toEqual([k('선생D', FRI), k('담임K', FRI)].sort());
    expect(u.confirm).toContain('이 엑셀에 없는 날 예전 알림 2건');
  });
});

// ---------------------------------------------------------------- (나) 덜어 내기는 이름·날짜로

describe('(나) 7:20 전 덜어 내기로 지우거나 줄을 뺄 알림은 이름·날짜로', () => {
  /** v1: 선생A 목 3→5·금 2→4교시, 선생C 목 6→7교시 */
  const v1 = (): IChangeSet => book({ 선생A: { 3: { 3: '', 5: '102 국어' }, 4: { 2: '', 4: '104 국어' } }, 선생C: { 3: { 6: '', 7: '104 영어' } } });
  /** v2: 선생A 목은 원래대로 */
  const v2 = (): IChangeSet => book({ 선생A: { 4: { 2: '', 4: '104 국어' } }, 선생C: { 3: { 6: '', 7: '104 영어' } } });

  it("확인 창: '바꿉니다' 대신 지울 알림 이름·날짜 + 직접 알릴 할 일 + 최신 판이 아니면 취소, 결과 막대도 이름", () => {
    const l = new FakeList();
    l.upload(v1(), WED_1500);
    const u = l.upload(v2(), WED_1600);
    expect(ids(u.plan.remove)).toEqual([k('선생A', THU), k('담임J', THU)].sort());
    expect(u.confirm).not.toContain('새 내용으로 바꿉니다');
    const line = u.confirm.split('\n').find((x) => x.indexOf('빠진 수업 변경이 적힌 예약 알림') >= 0)!;
    expect(line).toMatch(/예약 알림 2건\((12\/10 선생A, 12\/10 담임J|12\/10 담임J, 12\/10 선생A)\)을 지웁니다\./);
    expect(line).toContain(PRUNED_TELL_TEXT);
    expect(u.confirm).toContain(`• ${PRUNE_LATEST_TEXT}`);
    expect(count(u.confirm, PRUNED_TELL_TEXT)).toBe(1);
    expect(u.bar).toMatch(/예약 알림 2건\(12\/10 (선생A|담임J), 12\/10 (선생A|담임J)\)을 지웠습니다\./);
    expect(u.bar).toContain(PRUNED_TELL_TEXT);
    expect(u.bar).not.toContain('이번 엑셀에서 빠진 알림 2건을 지웠습니다');
    expect(tellWarns(u.result)).toBe(true);
    expect(l.flow(THU)).toEqual([k('선생C', THU), k('담임K', THU)].sort());
  });

  it('앞 판을 다시 올림: 지워질 알림(맞는 알림)이 확인 창에 이름으로 나와 취소할 수 있음', () => {
    const full = (): IChangeSet =>
      book({ 선생A: { 3: { 3: '', 5: '102 국어' } }, 선생B: { 4: { 3: '', 6: '102 수학' } }, 선생C: { 3: { 6: '', 7: '104 영어' } } });
    const old = (): IChangeSet => book({ 선생A: { 3: { 3: '', 5: '102 국어' } } });
    const l = new FakeList();
    l.upload(full(), WED_1600);
    const u = l.upload(old(), at('2026-12-09', '17:00'));
    expect(ids(u.plan.remove)).toEqual([k('선생B', FRI), k('선생C', THU), k('담임J', FRI), k('담임K', THU)].sort());
    const line = u.confirm.split('\n').find((x) => x.indexOf('빠진 수업 변경이 적힌 예약 알림') >= 0)!;
    expect(line).toContain('예약 알림 4건(');
    expect(line).toContain(' 등)을 지웁니다.');
    expect(u.confirm).toContain("가장 최근에 받은 것이 아니면 '취소'를 누르세요");
    expect(u.confirm).not.toContain('새 내용으로 바꿉니다');
  });

  it('다른 줄이 남는 알림은 그 수업 줄만 뺀다고 따로(보강 줄과 함께 적힌 담임 알림)', () => {
    const l = new FakeList();
    l.upload(coverBook('가가', [['2026-12-10', '2', '102', '과학', '선생D']]), at('2026-12-09', '14:00'));
    l.upload(book({ 선생A: { 3: { 3: '', 5: '102 국어' } }, 선생C: { 3: { 6: '', 7: '104 영어' } } }), WED_1500);
    expect(l.lines(mail.담임J, THU).length).toBe(3);
    const u = l.upload(book({ 선생C: { 3: { 6: '', 7: '104 영어' } } }), WED_1600);
    expect(ids(u.plan.remove)).toEqual([k('선생A', THU)]);
    expect(u.plan.update.map((x) => `${x.email}|${x.date}|${!!x.pruned}`)).toEqual([`${k('담임J', THU)}|true`]);
    expect(u.pruned).toEqual([{ name: '선생A', date: THU, removed: true }, { name: '담임J', date: THU }]);
    expect(u.confirm).toContain('예약 알림 1건(12/10 선생A)을 지우고, 1건(12/10 담임J)에서는 그 수업 줄만 뺍니다.');
    expect(u.bar).toContain('예약 알림 1건(12/10 선생A)을 지웠고, 1건(12/10 담임J)에서는 그 수업 줄만 뺐습니다.');
    // '고쳤습니다'에 덜어 내기를 다시 세지 않음
    expect(u.bar).not.toContain('새 내용으로 고쳤습니다');
    expect(l.lines(mail.담임J, THU).some((x) => x.indexOf('가가') >= 0)).toBe(true);
    expect(l.lines(mail.담임J, THU).some((x) => x.indexOf('선생A') >= 0)).toBe(false);
  });

  it("받는 분 고치기만 있으면 예전 글 그대로(바꿉니다), 덜어 내기 줄 없음, 예전 줄을 바꾸므로 '가장 최근 판' 줄은 끝에 한 번", () => {
    const l = new FakeList();
    l.upload(book({ 선생A: { 3: { 3: '', 5: '102 국어' } } }), WED_1500);
    const u = l.upload(book({ 선생A: { 3: { 3: '', 6: '102 국어' } } }), WED_1600);
    expect(u.pruned).toEqual([]);
    expect(u.confirm).toContain('• 예전 줄 2개를 새 내용으로 바꿉니다. 다른 변경 줄은 그대로 둡니다.');
    expect(count(u.confirm, PRUNE_LATEST_TEXT)).toBe(1);
    expect(u.confirm.split('\n').pop()).toBe(`• ${PRUNE_LATEST_TEXT}`);
    expect(u.confirm).not.toContain(PRUNED_TELL_TEXT);
    expect(tellWarns(u.result)).toBe(false);
  });

  it("받는 분 고치기와 덜어 내기가 함께: '바꿉니다'는 받는 분 고치기 줄만 세고, 지울 알림은 따로 이름으로", () => {
    const l = new FakeList();
    l.upload(book({ 선생A: { 3: { 3: '', 5: '102 국어' } }, 선생C: { 3: { 6: '', 7: '104 영어' } } }), WED_1500);
    const u = l.upload(book({ 선생A: { 3: { 3: '', 6: '102 국어' } } }), WED_1600);
    expect(ids(u.plan.remove)).toEqual([k('선생C', THU), k('담임K', THU)].sort());
    expect(u.plan.update.filter((x) => !x.pruned).length).toBe(2);
    expect(u.plan.pruneReplaced).toBeGreaterThan(0);
    expect(u.confirm).toContain('• 예전 줄 2개를 새 내용으로 바꿉니다. 다른 변경 줄은 그대로 둡니다.');
    expect(u.confirm).toMatch(/예약 알림 2건\(12\/10 (선생C|담임K), 12\/10 (선생C|담임K)\)을 지웁니다\./);
    expect(u.bar).toContain('이미 걸린 알림 2건을 새 내용으로 고쳤습니다.');
  });

  it("7:20 뒤(이미 간 오늘 알림)는 예전처럼 (취소) 표시·직접 알림이고 덜어 내기 줄은 나오지 않음, (취소) 표시를 쓰므로 '가장 최근 판' 줄은 끝에 한 번", () => {
    const l = new FakeList();
    l.upload(v1(), WED_1500);
    l.flow(THU);
    const u = l.upload(v2(), THU_0750);
    expect(u.pruned).toEqual([]);
    expect(count(u.confirm, PRUNE_LATEST_TEXT)).toBe(1);
    expect(u.confirm.split('\n').pop()).toBe(`• ${PRUNE_LATEST_TEXT}`);
    expect(u.confirm).toContain('오늘 수업이 이번 엑셀에서 빠진 2명');
  });

  it('다시 걸기 이어 붙이기: 덜어 낸 알림 줄이 남음(같은 알림은 한 번), 그것만 있어도 막대를 띄움', () => {
    const first = { pruned: [{ name: '선생A', date: THU, removed: true }] };
    const carry = remindCarry(first);
    expect(carry.pruned).toEqual(first.pruned);
    const next = withCarry({ ok: 1, pruned: [{ name: '담임J', date: FRI }] }, carry);
    expect(next.pruned).toEqual([{ name: '선생A', date: THU, removed: true }, { name: '담임J', date: FRI }]);
    expect(withCarry({ ok: 1, pruned: [{ name: '선생A', date: THU, removed: true }] }, carry).pruned).toEqual(first.pruned);
    expect(remindHasNews(carry)).toBe(true);
    expect(remindResultText({ ok: 0, pruned: first.pruned })).toBe(prunedRemindText(first.pruned, true));
    // 화면이 pruned를 주지 않으면 예전 건수 글
    expect(remindResultText({ ok: 0, removed: 2 })).toBe('이번 엑셀에서 빠진 알림 2건을 지웠습니다.');
  });
});

// ---------------------------------------------------------------- (다) 받는 사람에서 끈 분

describe('(다) 받는 사람에서 끈 분의 알림에 남은 취소된 수업은 알리기만', () => {
  /** v1: 선생A 목 3→4교시(102), 선생B 목 5→6교시(102) — 담임J 목 알림에 두 분 줄 */
  const v1 = (): IChangeSet => book({ 선생A: { 3: { 3: '', 4: '102 국어' } }, 선생B: { 3: { 5: '', 6: '102 수학' } } });
  /** v2: 선생A 목 원래대로, 선생B 그대로 */
  const v2 = (): IChangeSet => book({ 선생B: { 3: { 5: '', 6: '102 수학' } } });

  it('7:20 전 담임J를 끄고 고친 판: 담임J 알림은 쓰지 않고, 취소된 선생A 수업이 남아 간다고 이름·날짜로(지우면 다른 안내도 가지 않음)', () => {
    const l = new FakeList();
    l.upload(v1(), WED_1500);
    const u = l.upload(v2(), WED_1600, { off: ['담임J'] });
    expect(ids(u.plan.remove)).toEqual([k('선생A', THU)]);
    expect([...u.plan.update, ...u.plan.remove].some((x) => x.email === mail.담임J)).toBe(false);
    expect(u.protectGone.map((x) => `${x.email}|${x.date}|${x.from.join(',')}|${!!x.only}|${!!x.sent}`)).toEqual([`${k('담임J', THU)}|변경|선생A|false|false`]);
    expect(u.confirm).toContain(
      '• 받는 사람에서 끈 선생님의 예약 알림 1건(12/10 담임J)에는 이번 엑셀에서 취소된 수업 변경(선생A 선생님)이 남아 그날 아침 그대로 갑니다. 그 알림에는 다른 수업 안내도 적혀 있어 지우면 함께 가지 않으니, 필요하면 그분께 직접 알려 주세요. 직접 하는 대신 받는 사람에서 켜고 보내면 그분 알림을 이번 엑셀대로 맞춥니다(그분께 채팅도 갑니다).'
    );
    expect(count(u.confirm, '받는 사람에서 끈')).toBe(1);
    expect(count(u.bar, '받는 사람에서 끈')).toBe(1);
    expect(u.bar).not.toContain('켜고 보내면');
    // 쓰기를 늘리지 않음: 담임J 알림은 그대로 감. 그대로 두면 취소된 수업이 가므로 막대는 경고
    expect(tellWarns({ protectGone: u.protectGone })).toBe(true);
    expect(l.flow(THU)).toEqual([k('선생B', THU), k('담임J', THU)].sort());
    expect(l.lines(mail.담임J, THU).some((x) => x.indexOf('선생A') >= 0)).toBe(true);
    // 다른 알림 줄과 겹치지 않음
    expect(u.goneSrc).toEqual([]);
    expect(u.stale).toEqual([]);
    expect(u.plan.sentPruned).toEqual([]);
  });

  it('켜 두면 예전처럼 고쳐지고 끈 분 줄은 없음', () => {
    const l = new FakeList();
    l.upload(v1(), WED_1500);
    const u = l.upload(v2(), WED_1600);
    expect(u.protectGone).toEqual([]);
    expect(u.plan.update.map((x) => `${x.email}|${x.date}`)).toEqual([k('담임J', THU)]);
    expect(l.lines(mail.담임J, THU).some((x) => x.indexOf('선생A') >= 0)).toBe(false);
  });

  it('7:20 뒤(오늘 알림이 이미 감) 담임J를 끔: 이미 갔으니 그분께 직접 알려 주세요(경고), 쓰기 없음', () => {
    const l = new FakeList();
    l.upload(v1(), WED_1500);
    l.flow(THU);
    const before = l.snapshot();
    const u = l.upload(v2(), THU_0750, { off: ['담임J'] });
    expect(u.protectGone.map((x) => `${x.email}|${!!x.sent}`)).toEqual([`${mail.담임J}|true`]);
    expect(u.plan.sentPruned.some((x) => x.email === mail.담임J)).toBe(false);
    expect(u.confirm).toContain(
      '• 받는 사람에서 끈 선생님의 오늘 알림 1건(12/10 담임J)은 이번 엑셀에서 취소된 수업 변경(선생A 선생님)이 적힌 채 이미 갔습니다. 그분께 직접 알려 주세요.'
    );
    expect(tellWarns({ protectGone: u.protectGone })).toBe(true);
    expect(l.snapshot().filter((x) => x.indexOf(mail.담임J) === 0)).toEqual(before.filter((x) => x.indexOf(mail.담임J) === 0));
  });

  it('그 줄만 있는 알림(다른 날 변경으로 받는 사람에 남은 담임J)은 지워 주세요, 그날 바뀐 칸이 남은 다른 날 알림은 말하지 않음', () => {
    const l = new FakeList();
    l.upload(book({ 선생A: { 3: { 3: '', 4: '102 국어' } }, 선생B: { 4: { 3: '', 4: '102 수학' } } }), WED_1500);
    const u = l.upload(book({ 선생B: { 4: { 3: '', 4: '102 수학' } } }), WED_1600, { off: ['담임J'] });
    expect(u.protectGone.map((x) => `${x.email}|${x.date}|${!!x.only}`)).toEqual([`${k('담임J', THU)}|true`]);
    expect(u.confirm).toContain("그 알림은 '📬 예약된 당일 알림'에서 지우고, 앞서 채팅으로 이 변경을 안내받은 분이면 취소됐다고 그분께 직접 알려 주세요(이미 알렸으면 지우기만 하시면 됩니다).");
    expect(protectGoneText(u.protectGone, false)).toBe(
      "받는 사람에서 끈 선생님의 예약 알림 1건(12/10 담임J)에는 이번 엑셀에서 취소된 수업 변경(선생A 선생님)이 남아 그날 아침 그대로 갑니다. 그 알림은 '📬 예약된 당일 알림'에서 지우고, 앞서 채팅으로 이 변경을 안내받은 분이면 취소됐다고 그분께 직접 알려 주세요(이미 알렸으면 지우기만 하시면 됩니다)."
    );
  });

  it('다시 걸기 이어 붙이기에도 끈 분 줄이 남음', () => {
    const pg = [{ id: '1', name: '담임J', email: mail.담임J, date: THU, from: ['변경|선생A'] }];
    const c = remindCarry({ protectGone: pg });
    expect(withCarry<IRemindCarry & { ok: number }>({ ok: 0 }, c).protectGone).toEqual(pg);
    expect(remindHasNews(c)).toBe(true);
    expect(remindResultText({ ok: 0, protectGone: pg })).toBe('');
  });
});

// ---------------------------------------------------------------- (라) 불변식

describe('(라) 누적 시간표를 그대로·더해서 다시 올리면 지우거나 고치는 것이 없음', () => {
  const v1 = (): IChangeSet => book({ 선생A: { 3: { 3: '', 5: '102 국어' } }, 선생C: { 3: { 6: '', 7: '104 영어' } } }, undefined, WEEK, MON_0900);
  /** v2 = v1 + 선생B·선생E 금 */
  const v2 = (on: Date): IChangeSet =>
    book({ 선생A: { 3: { 3: '', 5: '102 국어' } }, 선생C: { 3: { 6: '', 7: '104 영어' } }, 선생B: { 4: { 3: '', 6: '102 수학' } }, 선생E: { 4: { 5: '', 7: '104 체육' } } }, undefined, WEEK, on);

  it('더해서 올림: 새 날 알림만 더함', () => {
    const l = new FakeList();
    l.upload(v1(), MON_0900);
    const before = l.snapshot();
    const u = l.upload(v2(WED_1500), WED_1500);
    expect(u.plan.update).toEqual([]);
    expect(u.plan.remove).toEqual([]);
    expect(u.plan.sentPruned).toEqual([]);
    expect(ids(u.plan.add)).toEqual([k('선생B', FRI), k('선생E', FRI), k('담임J', FRI), k('담임K', FRI)].sort());
    expect([u.goneSrc, u.stale, u.protectGone, u.pruned]).toEqual([[], [], [], []]);
    before.forEach((x) => expect(l.snapshot()).toContain(x));
  });

  it('같은 누적 판을 7:20 전·뒤에 다시 올림(받는 사람을 끄고도): 쓰기·참고 줄 모두 없음', () => {
    const l = new FakeList();
    l.upload(v1(), MON_0900);
    l.upload(v2(WED_1500), WED_1500);
    const s0 = l.snapshot();
    const again = l.upload(v2(WED_1600), WED_1600);
    expect(noWrites(again.plan)).toBe(true);
    expect([again.goneSrc, again.stale, again.protectGone, again.pruned]).toEqual([[], [], [], []]);
    expect(again.confirm).not.toContain(PRUNE_LATEST_TEXT);
    const off = l.upload(v2(WED_1600), WED_1600, { off: ['담임J', '선생A'] });
    expect(noWrites(off.plan)).toBe(true);
    expect(off.protectGone).toEqual([]);
    expect(l.flow(THU)).toEqual([k('선생A', THU), k('선생C', THU), k('담임J', THU), k('담임K', THU)].sort());
    const late = l.upload(v2(THU_0750), THU_0750);
    expect(noWrites(late.plan)).toBe(true);
    expect([late.goneSrc, late.stale, late.protectGone, late.pruned]).toEqual([[], [], [], []]);
    expect(late.bar).not.toContain('직접 알려');
    expect(l.snapshot().map((x) => x.replace(/\|(true|false)\|/, '|'))).toEqual(s0.map((x) => x.replace(/\|(true|false)\|/, '|')));
    expect(l.flow(FRI)).toEqual([k('선생B', FRI), k('선생E', FRI), k('담임J', FRI), k('담임K', FRI)].sort());
  });
});

// ---------------------------------------------------------------- 화면 연결·글

describe('화면 연결·글', () => {
  const v = readSrc('components/ClassChangeView.tsx');
  it("확인 창은 '바꿉니다'와 덜어 내기를 나누고 끈 분 줄을 넘김, 결과 막대는 덜어 낸 알림 이름·끈 분 줄", () => {
    expect(v).toContain('({ already, replaced, pruned } = planConfirmCounts(plan));');
    expect(v).toContain('protect = confirmProtect(unread, protectItems().length, () => protectGoneOf(queued, at));');
    expect(v).toContain('const protectGone = prune ? protectGoneOf(queued, at) : [];');
    expect(v).toContain('protect: protectItems().map((x) => x.email),');
    expect(v).toContain('if (u.pruned) prunedDone.push({ name: u.name, date: u.date });');
    expect(v).toContain("prunedDone.push({ name: x.name, date: x.date, removed: true });");
    expect(v).toContain('pruned: prunedDone.length ? prunedDone : undefined,');
    expect(v).toContain('remindResult.sentBefore || tellWarns(remindResult)');
    expect(v).toContain('protectGoneLines(remindResult.protectGone, false)');
    expect(v).toMatch(/pruned,\s+\.\.\.protect,\s+goneSrc,\s+stale,\s+sentPruned,\s+todaySkipped/);
  });
  it('화면 글에 내부 번호 없음', () => {
    const texts = [
      PRUNED_TELL_TEXT,
      PRUNE_LATEST_TEXT,
      prunedRemindText([{ name: '선생A', date: THU, removed: true }, { name: '담임J', date: FRI }], false),
      protectGoneText([{ name: '담임J', date: THU, from: ['변경|선생A'] }, { name: '담임K', date: THU, from: ['변경|선생C'], sent: true }], true)
    ];
    texts.forEach((t) => expect(t).not.toMatch(/R\d{2}|round/i));
  });
});
