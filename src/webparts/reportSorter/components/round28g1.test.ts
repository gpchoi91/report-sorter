/**
 * 28회차 g1 시험(수업변경 시간표·보강 엑셀 당일 알림 안내. 실제 학교 시스템에는 보내지 않는다. 이름·메일은 지어낸 값).
 * 입력은 모두 실제 파서(parseChangeWorkbook)로 읽은 실제 모양: 학기 시간표 칸을 채운 주간 수업변경 시간표(학교 전체 그 주 누적 블록),
 * 보강수업 현황(결강 선생님 한 분에 파일 하나). 화면과 같은 인자(받는 분 전원 present·끈 분 protect·그 주 알림 읽기 told·planConfirmCounts)로
 * 계획을 세워 가짜 목록에 그대로 적용하고 7:30 흐름은 그날 안 간 줄을 보냄.
 *  (가) 한 선생님 변경의 줄 일부만 취소돼도(보충 둘 중 하나, 같은 날 옮김의 '들어감'만) 그 줄을 안내받은 받는 분을 이름·날짜로
 *  (나) 받는 사람에서 끈 분의 예약 알림이 이번 엑셀과 다르면 예전 내용이 그날 아침 간다고, 지우고 직접 알리라고
 *  (다) 끈 분이 앞서 안내받았는지는 그 주 지난날·이미 보낸 알림까지 보고 판단(읽기만), 못 읽으면 안내를 띄움
 *  (라) 끈 분 글은 갈래마다 줄을 나누고, '켜고 보내면'은 한 번, 한 줄에 같은 분을 두 번 적지 않음
 *  (마) 보강 엑셀의 '가장 최근 판' 줄은 같은 결강 선생님 파일끼리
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
  coverLatestText,
  protectedGoneReminders,
  protectGoneLines,
  protectGoneText,
  remindKey,
  remindResultText,
  sendConfirmText,
  staleReminders,
  todayTooLate
} from '../services/classChange';
import { notifiedEmails, pruneFailText, sentTodayFail, tellWarns, toQueued } from '../services/remindQueue';
import { mondayOf } from '../services/rooms';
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
const TUE = '2026-12-08';
const THU_0710 = at(THU, '07:10');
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
  public upload(set: IChangeSet, when: Date, o: { off?: string[]; toldFails?: boolean } = {}): IUpload {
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
        // 화면은 선생님 명단에 있는 분만(r.teacher): 보강 결강 선생님처럼 메일이 없는 분은 빠짐
        present: buildNotices(changes, hr)
          .filter((n) => !!mail[n.name])
          .map((n) => ({ notice: n, email: mail[n.name] }))
      }
    });
    const stale = staleReminders(queued, changes, undefined, weeks);
    const goneSrc = goneSourceReminders(queued, changes, day, { weeks, update: plan.update });
    // 화면 readTold: 그 주(첫 날의 월요일 ~ 끝 날) 알림을 받았거나 걸린 분(보낸 줄 포함). 끈 분이 없으면 읽지 않음, 못 읽으면 'unknown'
    const all = coveredDates(changes, weeks);
    const told = !protect.length ? [] : o.toldFails ? 'unknown' : notifiedEmails(this.rows, mondayOf(all[0]), all[all.length - 1]);
    const protectGone = protectedGoneReminders(queued, protect, sources, dates, quiet, told);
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
      todaySkipped: false,
      coverOf: set.format === 'cover' ? set.absent : undefined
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
      protectGone.length ? protectGoneLines(protectGone, false).join(' ') : ''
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
const lastLine = (s: string): string => s.split('\n').pop() || '';

// ---------------------------------------------------------------- (가) 줄 일부만 취소

describe('(가) 한 선생님 변경의 줄 일부만 취소돼도 그 줄을 안내받은 받는 분을 이름·날짜로', () => {
  /** 선생A 목 보충 두 개(5교시 104반, 6교시 102반) → 고친 판에서 104반 보충만 취소 */
  const two = (): IChangeSet => book({ 선생A: { 3: { 5: '104 국어', 6: '102 국어' } } }, undefined, WEEK, MON_0900);
  const one = (on: Date): IChangeSet => book({ 선생A: { 3: { 6: '102 국어' } } }, undefined, WEEK, on);

  it('7:20 전: 보충 하나가 빠진 선생A 본인도 담임K와 함께 이름·날짜, 직접 알릴 할 일은 한 번, 바꿉니다 없음', () => {
    const l = new FakeList();
    l.upload(two(), MON_0900);
    const u = l.upload(one(WED_1600), WED_1600);
    expect(u.plan.update.map((x) => `${x.email}|${x.date}|${x.dropped || ''}`)).toEqual([`${k('선생A', THU)}|only`]);
    expect(ids(u.plan.remove)).toEqual([k('담임K', THU)]);
    expect(u.pruned.map((x) => x.name).sort()).toEqual(['담임K', '선생A']);
    expect(u.confirm).toContain('1건(12/10 담임K)을 지우고, 1건(12/10 선생A)에서는 그 수업 줄만 뺍니다.');
    expect(count(u.confirm, PRUNED_TELL_TEXT)).toBe(1);
    expect(u.confirm).not.toContain('새 내용으로 바꿉니다');
    expect(u.bar).toContain('1건(12/10 선생A)에서는 그 수업 줄만 뺐습니다.');
    expect(u.bar).not.toContain('새 내용으로 고쳤습니다');
    expect(tellWarns(u.result)).toBe(true);
    // 쓰기는 내용 고치기 그대로: 남은 6교시만 7:30에 감
    expect(l.lines(mail.선생A, THU)).toEqual(['6교시 · 102 국어 수업 들어감']);
    expect(l.flow(THU)).toEqual([k('선생A', THU), k('담임J', THU)].sort());
  });

  it('7:20 뒤(7:30 알림이 이미 감): 선생A도 오늘 수업이 빠진 분으로', () => {
    const l = new FakeList();
    l.upload(two(), MON_0900);
    l.flow(THU);
    const u = l.upload(one(THU_0750), THU_0750);
    expect(u.plan.sentPruned.map((x) => x.email).sort()).toEqual([mail.선생A, mail.담임K].sort());
    expect(u.confirm).toContain('오늘 수업이 이번 엑셀에서 빠진 2명(');
    expect(u.confirm).toMatch(/빠진 2명\([^)]*선생A/);
    expect(u.bar).toContain('선생A 12월 10일(목)');
  });

  it('보충 둘 가운데 하나는 취소되고 남은 하나는 교시만 바뀜: 이름·날짜와 바꿉니다 둘 다', () => {
    const l = new FakeList();
    l.upload(two(), MON_0900);
    const u = l.upload(book({ 선생A: { 3: { 7: '102 국어' } } }, undefined, WEEK, WED_1600), WED_1600);
    const a = u.plan.update.find((x) => x.email === mail.선생A);
    expect(a && a.dropped).toBe('more');
    expect(u.pruned.map((x) => x.name).sort()).toEqual(['담임K', '선생A']);
    expect(u.confirm).toContain('새 내용으로 바꿉니다');
    expect(l.lines(mail.선생A, THU)).toEqual(['7교시 · 102 국어 수업 들어감']);
  });

  /** 같은 날 옮김(선생A 목 3교시 → 5교시) → 고친 판: 5교시 들어감만 취소, 3교시는 선생D가 들어감 */
  const moved = (): IChangeSet => book({ 선생A: { 3: { 3: '', 5: '102 국어' } } }, undefined, WEEK, MON_0900);
  const fixed = (on: Date): IChangeSet => book({ 선생A: { 3: { 3: '' } }, 선생D: { 3: { 3: '102 국어' } } }, undefined, WEEK, on);

  it("7:20 전 같은 날 옮김의 '들어감'만 취소: 그 줄을 안내받은 담임J도 이름·날짜(선생A와 함께, 한 번씩)", () => {
    const l = new FakeList();
    l.upload(moved(), MON_0900);
    const u = l.upload(fixed(WED_1600), WED_1600);
    const j = u.plan.update.find((x) => x.email === mail.담임J);
    expect(j && j.dropped).toBe('more');
    expect(u.pruned.map((x) => x.name).sort()).toEqual(['담임J', '선생A']);
    expect(u.confirm).toContain('2건(12/10 담임J, 12/10 선생A)에서 그 수업 줄만 뺍니다.');
    // 빠진 줄은 '바꿉니다'로 세지 않음(담임J 알림에는 선생D 줄이 더해짐)
    expect(u.confirm).not.toContain('예전 줄 1개를 새 내용으로 바꿉니다');
    expect(l.lines(mail.담임J, THU).some((x) => x.indexOf('5교시') >= 0)).toBe(false);
  });

  it("7:20 뒤 같은 날 옮김의 '들어감'만 취소: 담임J도 오늘 수업이 빠진 분으로", () => {
    const l = new FakeList();
    l.upload(moved(), MON_0900);
    l.flow(THU);
    const u = l.upload(fixed(THU_0750), THU_0750);
    expect(u.plan.sentPruned.map((x) => x.email).sort()).toEqual([mail.선생A, mail.담임J].sort());
    expect(u.confirm).toMatch(/빠진 2명\([^)]*담임J/);
  });

  it('교시만 바뀐 같은 선생님 줄(5교시 → 7교시)은 지금처럼 바꿉니다만, 이름 없음', () => {
    const l = new FakeList();
    l.upload(moved(), MON_0900);
    const u = l.upload(book({ 선생A: { 3: { 3: '', 7: '102 국어' } } }, undefined, WEEK, WED_1600), WED_1600);
    expect(u.plan.update.every((x) => !x.dropped && !x.pruned)).toBe(true);
    expect(u.pruned).toEqual([]);
    expect(u.confirm).toContain('예전 줄 2개를 새 내용으로 바꿉니다.');
    expect(u.confirm).not.toContain(PRUNED_TELL_TEXT);
  });
});

// ---------------------------------------------------------------- (나) 끈 분의 바뀐 알림

describe('(나) 끈 분의 예약 알림이 이번 엑셀과 다르면 예전 내용이 그날 아침 간다고, 지우고 직접 알리라고', () => {
  const v1 = (): IChangeSet => book({ 선생A: { 3: { 3: '', 5: '102 국어' } }, 선생B: { 3: { 5: '', 6: '102 수학' } } });
  const v2 = (on: Date = WED_1600): IChangeSet => book({ 선생A: { 3: { 3: '', 7: '102 국어' } }, 선생B: { 3: { 5: '', 6: '102 수학' } } }, undefined, WEEK, on);

  it('담임J를 끈 채 교시가 바뀐 판: 확인 창·결과 막대 모두 예전 내용이 7:30에 간다, 지우고 직접 알리라고(쓰기 없음)', () => {
    const l = new FakeList();
    l.upload(v1(), WED_1500);
    const before = l.lines(mail.담임J, THU);
    const u = l.upload(v2(), WED_1600, { off: ['담임J', '선생B'] });
    expect(u.protectGone.map((x) => `${x.email}|${!!x.changed}`)).toEqual([`${mail.담임J}|true`]);
    const line = "받는 사람에서 끈 선생님의 예약 알림 1건(12/10 담임J)은 이번 엑셀과 달라 예전 내용 그대로 그날 아침 7시 30분에 갑니다. 그 알림을 '📬 예약된 당일 알림'에서 지우고 그분께 직접 알려 주세요.";
    expect(u.confirm).toContain(`• ${line} 받는 사람에서 켜고 보내면 그분 알림을 이번 엑셀대로 맞춥니다(그분께 채팅도 갑니다).`);
    expect(u.bar).toContain(line);
    expect(u.bar).not.toContain('켜고 보내');
    // 실제 판단('예약된 알림과 다름')대로: '이번 엑셀에서 바뀌거나'라고 하지 않음
    expect(u.confirm).not.toContain('이번 엑셀에서 바뀌거나');
    expect(l.lines(mail.담임J, THU)).toEqual(before);
    expect(l.flow(THU)).toContain(k('담임J', THU));
  });

  it("알림이 아직 없는 날(added)에는 '예전 내용 그대로'가 나오지 않고, 이미 알렸으면 그대로 둬도 된다고", () => {
    const l = new FakeList();
    l.upload(book({ 선생A: { 3: { 3: '', 5: '102 국어' } } }, undefined, WEEK, MON_0900), MON_0900);
    const u = l.upload(book({ 선생A: { 3: { 3: '', 5: '102 국어' }, 4: { 2: '', 4: '104 국어' } } }), WED_1500, { off: ['선생A', '담임J'] });
    expect(u.protectGone.map((x) => `${x.email}|${x.date}|${!!x.added}`)).toEqual([`${k('선생A', FRI)}|true`]);
    expect(u.confirm).toContain('받는 사람에서 끈 선생님께 수업 변경이 있는데 아직 당일 알림이 없는 날 1건(12/11 선생A)이 있습니다.');
    expect(u.confirm).toContain('(이미 알렸으면 그대로 두셔도 됩니다)');
    expect(u.confirm).not.toContain('예전 내용 그대로');
  });
});

// ---------------------------------------------------------------- (다) 그 주 지난날 알림까지 보고 '앞서 안내받음'

describe("(다) 끈 분이 앞서 안내받았는지는 그 주 지난날·이미 보낸 알림까지 보고 판단(읽기만)", () => {
  /** 월: 선생A 화 4교시 102반 보충, 선생D 목 1교시 104반 → 3교시 */
  const v1 = (): IChangeSet => book({ 선생A: { 1: { 4: '102 국어' } }, 선생D: { 3: { 1: '', 3: '104 과학' } } }, undefined, WEEK, MON_0900);
  /** 목 누적 판: + 선생B 금 3→4교시(102반), + 선생A 금 2→5교시(104반) */
  const v2 = (): IChangeSet =>
    book({ 선생A: { 1: { 4: '102 국어' }, 4: { 2: '', 5: '104 국어' } }, 선생B: { 4: { 3: '', 4: '102 수학' } }, 선생D: { 3: { 1: '', 3: '104 과학' } } }, undefined, WEEK, THU_0710);
  const off = ['선생A', '선생D', '담임J', '담임K'];

  it('목 07:10 월요일에 안내한 분을 모두 끔: 화요일 알림만 받은 선생A·담임J께 새로 더해진 금 변경도 이름·날짜로(쓰기는 그대로)', () => {
    const l = new FakeList();
    l.upload(v1(), MON_0900);
    expect(l.flow(TUE)).toEqual([k('선생A', TUE), k('담임J', TUE)].sort());
    const u = l.upload(v2(), THU_0710, { off });
    expect(u.protectGone.filter((x) => x.added).map((x) => `${x.email}|${x.date}`).sort()).toEqual([k('선생A', FRI), k('담임J', FRI), k('담임K', FRI)].sort());
    expect(u.confirm).toContain('아직 당일 알림이 없는 날 3건(');
    expect(tellWarns(u.result)).toBe(true);
    // 쓰기는 켠 선생B 금 알림 하나뿐(끈 분 알림은 건드리지 않음)
    expect(ids(u.plan.add)).toEqual([k('선생B', FRI)]);
    expect(u.plan.update).toEqual([]);
    expect(u.plan.remove).toEqual([]);
  });

  it('그 주에 알림이 하나도 없던 분(처음부터 안내하지 않음)은 세지 않음, 목록을 못 읽으면 놓치지 않게 띄움', () => {
    const l = new FakeList();
    l.upload(v1(), MON_0900);
    l.flow(TUE);
    // 선생B는 월요일에 안내받지 않음
    const ok = l.upload(v2(), THU_0710, { off: ['선생B'] });
    expect(ok.protectGone).toEqual([]);
    const l2 = new FakeList();
    l2.upload(v1(), MON_0900);
    l2.flow(TUE);
    const failed = l2.upload(v2(), THU_0710, { off: ['선생B'], toldFails: true });
    expect(failed.protectGone.map((x) => `${x.email}|${x.date}|${!!x.added}`)).toEqual([`${k('선생B', FRI)}|true`]);
  });

  it('그 주 읽기는 보낸 줄·지난날 줄도 세고, 다른 알림(당번 등)·그 주 밖 날짜는 세지 않음', () => {
    const raw = (id: string, title: string, d: string, to: string, sent: boolean): Parameters<typeof notifiedEmails>[0][0] => ({
      id,
      fields: { Title: title, NotifyDate: `${d}T00:00:00Z`, ToEmail: to, Sent: sent }
    });
    const got = notifiedEmails(
      [
        raw('1', `선생A ${TUE}`, TUE, 'A@x', true),
        raw('2', `당번|선생C ${TUE}`, TUE, 'c@x', false),
        raw('3', `선생D ${THU}`, THU, 'd@x', false),
        raw('4', '선생E 2026-12-14', '2026-12-14', 'e@x', false),
        raw('5', `선생A ${THU}`, THU, 'a@x', false)
      ],
      '2026-12-07',
      FRI
    );
    expect(got).toEqual(['a@x', 'd@x']);
  });
});

// ---------------------------------------------------------------- (라) 끈 분 글 줄 나눔

describe("(라) 끈 분 글은 갈래마다 줄을 나누고 '켜고 보내면'은 한 번", () => {
  it('선생A 목 취소(담임J 알림에 남음) + 선생C 교시 바뀜(담임K·선생C 끔): 갈래마다 다른 줄, 켜고 보내면 한 번', () => {
    const l = new FakeList();
    const b = { 5: '', 6: '102 수학' };
    l.upload(book({ 선생A: { 3: { 3: '', 4: '102 국어' }, 4: { 2: '', 4: '104 국어' } }, 선생B: { 3: b }, 선생C: { 3: { 6: '', 7: '104 영어' } } }, undefined, WEEK, MON_0900), MON_0900);
    const u = l.upload(book({ 선생A: { 4: { 2: '', 4: '104 국어' } }, 선생B: { 3: b }, 선생C: { 3: { 6: '', 5: '104 영어' } } }), WED_1500, { off: ['담임J', '담임K', '선생C'] });
    const mine = u.confirm.split('\n').filter((x) => x.indexOf('• 받는 사람에서 끈') === 0);
    expect(mine.length).toBe(2);
    expect(mine[0]).toContain('예약 알림 2건(12/10 담임K, 12/10 선생C)은 이번 엑셀과 달라 예전 내용 그대로');
    expect(mine[1]).toContain('예약 알림 1건(12/10 담임J)에는 이번 엑셀에서 취소된 수업 변경(선생A 선생님)이 남아 그날 아침 그대로 갑니다. 그 알림에는 다른 수업 안내도 적혀 있어');
    expect(count(u.confirm, '받는 사람에서 켜고 보내면')).toBe(1);
    expect(protectGoneLines(u.protectGone, false).length).toBe(2);
    // 끈 분 알림은 쓰지 않음
    expect([...u.plan.update, ...u.plan.remove].some((x) => [mail.담임J, mail.담임K, mail.선생C].indexOf(x.email) >= 0)).toBe(false);
  });

  it("'그 줄만'과 '다른 안내도'를 나눠 쓸 때 앞 목록에 이름을 적지 않아 한 줄에 같은 분이 한 번", () => {
    const lines = protectGoneLines(
      [
        { name: '선생A', date: THU, from: ['변경|선생A'], only: true },
        { name: '담임J', date: THU, from: ['변경|선생A'] }
      ],
      false
    );
    expect(lines.length).toBe(1);
    expect(count(lines[0], '12/10 담임J')).toBe(1);
    expect(count(lines[0], '12/10 선생A')).toBe(1);
    expect(lines[0].indexOf('받는 사람에서 끈 선생님의 예약 알림 2건에는')).toBe(0);
  });

  it('7:20 뒤 이미 간 오늘 알림이 이번 엑셀과 다름(취소 아님): 다른 내용으로 이미 갔다고 직접 알리라고', () => {
    const lines = protectGoneLines([{ name: '담임J', date: THU, from: [], changed: true, sent: true }], true);
    expect(lines).toEqual(['받는 사람에서 끈 선생님의 오늘 알림 1건(12/10 담임J)은 이번 엑셀과 다른 내용으로 이미 갔습니다. 그분께 직접 알려 주세요.']);
  });
});

// ---------------------------------------------------------------- (마) 보강 엑셀의 '가장 최근 판'

describe("(마) 보강 엑셀의 '가장 최근 판' 줄은 같은 결강 선생님 파일끼리", () => {
  /** 보강수업 현황: 결강 선생님 한 분에 파일 하나 */
  const cover = (absent: string, rows: string[][], on: Date): IChangeSet => {
    const r = parseChangeWorkbook([{ name: '보강', rows: [[`${absent}T 보강수업 현황`], ['날짜', '교시', '학반', '과목', '보강수업선생님'], ...rows] }], BASE, on);
    if (r.format !== 'cover') throw new Error('보강수업 현황으로 읽지 못함');
    return r;
  };

  it('가나다 선생님 결강 고친 판(보강 선생님 바뀜)을 다른 결강 파일 뒤에 올림: 끝 줄은 같은 결강 선생님 파일끼리 견주라고, 학교 전체 판 글은 없음', () => {
    const l = new FakeList();
    l.upload(cover('가나다', [['12.10', '4', '102', '국어', '선생A']], MON_0900), MON_0900);
    l.upload(cover('라마바', [['12.10', '6', '104', '영어', '선생B']], at(TUE, '15:00')), at(TUE, '15:00'));
    const u = l.upload(cover('가나다', [['12.10', '4', '102', '국어', '선생D']], WED_1500), WED_1500);
    expect(u.pruned.map((x) => x.name)).toEqual(['선생A']);
    expect(lastLine(u.confirm)).toBe(`• ${coverLatestText('가나다')}`);
    expect(lastLine(u.confirm)).toContain("같은 결강 선생님(가나다 선생님)의 보강 엑셀을 이것보다 나중에 받았으면 '취소'를 누르세요");
    expect(u.confirm).not.toContain(PRUNE_LATEST_TEXT);
    // 다른 결강(라마바 선생님) 알림은 그대로
    expect(l.lines(mail.선생B, THU).length).toBe(1);
  });

  it('수업변경 시간표는 지금 글 그대로', () => {
    const l = new FakeList();
    l.upload(book({ 선생A: { 3: { 3: '', 5: '102 국어' } } }, undefined, WEEK, MON_0900), MON_0900);
    const u = l.upload(book({ 선생A: { 3: { 3: '', 7: '102 국어' } } }, undefined, WEEK, WED_1600), WED_1600);
    expect(lastLine(u.confirm)).toBe(`• ${PRUNE_LATEST_TEXT}`);
  });
});

// ---------------------------------------------------------------- 화면 연결·글

describe('화면 연결·글', () => {
  const v = readSrc('components/ClassChangeView.tsx');
  it('그 주 알림 읽기를 끈 분 판단에 넘기고, 결과 막대는 끈 분 갈래마다 줄, 보강이면 결강 선생님을 확인 창에', () => {
    expect(v).toContain('return await new RemindQueue(graph, config).notifiedIn(mondayOf(days[0]), days[days.length - 1]);');
    expect(v).toContain('if (!days.length || !protectItems().length) return [];');
    expect(v).toContain('const protectGone = prune ? protectGoneOf(queued, at, await readTold()) : [];');
    expect(v).toContain('protectGone = protectGoneOf(queued, at, await readTold());');
    expect(v).toContain('protectGoneLines(remindResult.protectGone, false).map((t, i, all) => (');
    expect(v).toContain("coverOf: set && set.format === 'cover' ? set.absent : undefined");
    // 덜어 내기·고치기 판단에 쓰는 예약 목록 읽기는 그대로(오늘부터)
    expect(v).toContain('return await new RemindQueue(graph, config).pending(dateKey(at), 0, quietDates(at)[0]);');
  });
  it('화면 글에 내부 번호 없음', () => {
    const texts = [
      coverLatestText('가나다'),
      protectGoneText(
        [
          { name: '담임J', date: THU, from: [], changed: true },
          { name: '선생A', date: FRI, from: [], added: true },
          { name: '선생A', date: THU, from: ['변경|선생A'], only: true },
          { name: '담임K', date: FRI, from: ['변경|선생A'] },
          { name: '담임K', date: THU, from: [], changed: true, sent: true }
        ],
        true
      )
    ];
    texts.forEach((t) => expect(t).not.toMatch(/R\d{2}|round/i));
  });
});
