/**
 * 29회차 g1 시험(수업변경 시간표·보강 엑셀 당일 알림 안내. 실제 학교 시스템에는 보내지 않는다. 이름·메일은 지어낸 값).
 * 입력은 모두 실제 파서(parseChangeWorkbook)로 읽은 실제 모양: 학기 시간표 칸을 채운 주간 수업변경 시간표(학교 전체 그 주 누적 블록),
 * 보강수업 현황(결강 선생님 한 분에 파일 하나). 화면과 같은 인자(받는 분 전원 present·끈 분 protect·planConfirmCounts)로 계획을 세워
 * 가짜 목록에 그대로 적용하고 7:30 흐름은 그날 안 간 줄을 보냄.
 *  (가) 보강 엑셀 고친 판에서 보강 선생님의 두 시간 가운데 하나만 빠져도 그분을 이름·날짜로(7:20 앞뒤)
 *  (나) 끈 분께 이번 엑셀 변경이 있는데 그날 알림이 없으면 늘 직접 알리라고: 알림을 지운 분, 채팅만 받은 원래 선생님도 놓치지 않음
 *  (다) 끈 분의 바뀐 알림은 세 갈래(맞는 줄 없음 = 지우기, 섞임 = 두고 바뀐 수업만, 더해지기만 = 두고 더해진 수업만), '켜고 보내면'은 둘 중 하나
 *  (라) 예약 목록을 읽지 못하면 끈 분 이름을 늘어놓지 않고 한 줄
 *  (마) 진짜 RemindQueue.pending을 가짜 Graph로: 날짜 거르기·쪽 넘김·거르기 실패 때 모두 읽기·둘 다 실패면 던짐
 *  (바) 결과 막대가 끈 분 줄만 있을 때 빈 줄로 시작하지 않음
 */
import * as fs from 'fs';
import * as path from 'path';
import {
  IChangeSet,
  PROTECT_UNREAD_TEXT,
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
  protectGoneLines,
  protectGoneText,
  remindKey,
  remindResultText,
  sendConfirmText,
  staleReminders,
  todayTooLate
} from '../services/classChange';
import { RemindQueue, pruneFailText, sentTodayFail, tellWarns, toQueued } from '../services/remindQueue';
import { Graph } from '../services/graph';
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
        // 화면은 선생님 명단에 있는 분만(r.teacher): 보강 결강 선생님처럼 메일이 없는 분은 빠짐
        present: buildNotices(changes, hr)
          .filter((n) => !!mail[n.name])
          .map((n) => ({ notice: n, email: mail[n.name] }))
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

/** 보강수업 현황: 결강 선생님 한 분에 파일 하나 */
const cover = (absent: string, rows: string[][], on: Date): IChangeSet => {
  const r = parseChangeWorkbook([{ name: '보강', rows: [[`${absent}T 보강수업 현황`], ['날짜', '교시', '학반', '과목', '보강수업선생님'], ...rows] }], BASE, on);
  if (r.format !== 'cover') throw new Error('보강수업 현황으로 읽지 못함');
  return r;
};

// ---------------------------------------------------------------- (가) 보강 엑셀 고친 판의 줄 일부 취소

describe('(가) 보강 엑셀 고친 판에서 보강 선생님의 두 시간 가운데 하나만 빠져도 그분을 이름·날짜로', () => {
  /** 가나다 선생님 목 결강: 선생A가 4교시 102반·6교시 104반 보강 → 고친 판에서 6교시는 선생B */
  const v1 = (): IChangeSet =>
    cover(
      '가나다',
      [
        ['12.10', '4', '102', '국어', '선생A'],
        ['12.10', '6', '104', '국어', '선생A']
      ],
      MON_0900
    );
  const v2 = (on: Date): IChangeSet =>
    cover(
      '가나다',
      [
        ['12.10', '4', '102', '국어', '선생A'],
        ['12.10', '6', '104', '국어', '선생B']
      ],
      on
    );

  it('7:20 전: 선생A는 그 보강 줄만 빼는 분으로 이름·날짜, 직접 알릴 할 일은 한 번, 보강 선생님만 바뀐 담임K는 바꿉니다', () => {
    const l = new FakeList();
    l.upload(v1(), MON_0900);
    const u = l.upload(v2(WED_1500), WED_1500);
    const a = u.plan.update.find((x) => x.email === mail.선생A);
    expect(a && a.dropped).toBe('only');
    const kk = u.plan.update.find((x) => x.email === mail.담임K);
    expect(kk && kk.dropped).toBeUndefined();
    expect(ids(u.plan.add)).toEqual([k('선생B', THU)]);
    expect(u.pruned.map((x) => x.name)).toEqual(['선생A']);
    expect(u.confirm).toContain('1건(12/10 선생A)에서 그 수업 줄만 뺍니다.');
    expect(count(u.confirm, PRUNED_TELL_TEXT)).toBe(1);
    expect(u.confirm).toContain('예전 줄 1개를 새 내용으로 바꿉니다.');
    expect(tellWarns(u.result)).toBe(true);
    // 쓰기는 내용 고치기 그대로: 선생A 목 알림에는 4교시만 남음
    expect(l.lines(mail.선생A, THU).length).toBe(1);
    expect(l.lines(mail.선생A, THU)[0]).toContain('4교시');
  });

  it('7:20 뒤(7:30 알림이 이미 감): 선생A를 오늘 수업이 빠진 분으로', () => {
    const l = new FakeList();
    l.upload(v1(), MON_0900);
    l.flow(THU);
    const u = l.upload(v2(THU_0750), THU_0750);
    expect(u.plan.sentPruned.map((x) => x.email)).toEqual([mail.선생A]);
    expect(u.confirm).toContain('오늘 수업이 이번 엑셀에서 빠진 1명(선생A)');
    expect(u.bar).toContain('선생A 12월 10일(목)');
  });

  it('6교시 보강을 없앤 판: 담임K와 함께 선생A도 이름·날짜(바꿉니다 아님)', () => {
    const l = new FakeList();
    l.upload(v1(), MON_0900);
    const u = l.upload(cover('가나다', [['12.10', '4', '102', '국어', '선생A']], WED_1500), WED_1500);
    expect(u.pruned.map((x) => x.name).sort()).toEqual(['담임K', '선생A']);
    expect(u.confirm).not.toContain('새 내용으로 바꿉니다');
  });

  it('다른 결강 선생님 파일의 보강 줄은 세지 않음(그 결강 알림은 그대로)', () => {
    const l = new FakeList();
    l.upload(cover('라마바', [['12.10', '2', '102', '영어', '선생A']], MON_0900), MON_0900);
    l.upload(v1(), MON_0900);
    const u = l.upload(v2(WED_1500), WED_1500);
    expect(u.pruned.map((x) => x.name)).toEqual(['선생A']);
    expect(l.lines(mail.선생A, THU).some((x) => x.indexOf('2교시') >= 0)).toBe(true);
    expect(l.lines(mail.선생A, THU).some((x) => x.indexOf('6교시') >= 0)).toBe(false);
  });
});

// ---------------------------------------------------------------- (나) 끈 분 알림 없는 날은 늘 안내

describe('(나) 끈 분께 이번 엑셀 변경이 있는데 그날 알림이 없으면 늘 직접 알리라고', () => {
  it('글대로 끈 분 예약 알림을 지운 뒤 다음 누적 판에서 같은 분을 끔: 새 금요일 변경도 이름·날짜로', () => {
    const l = new FakeList();
    l.upload(book({ 선생A: { 3: { 3: '', 5: '102 국어' } } }, undefined, WEEK, MON_0900), MON_0900);
    const off = ['선생A', '담임J'];
    const mid = l.upload(book({ 선생A: { 3: { 3: '', 7: '102 국어' } } }), WED_1500, { off });
    expect(mid.protectGone.filter((x) => x.changed).map((x) => x.email).sort()).toEqual([mail.선생A, mail.담임J].sort());
    // 담당자가 두 분의 목 알림을 지우고 직접 알림
    l.rows = l.rows.filter((r) => [mail.선생A, mail.담임J].indexOf(String(r.fields.ToEmail)) < 0);
    const u = l.upload(book({ 선생A: { 3: { 3: '', 7: '102 국어' }, 4: { 2: '', 4: '104 국어' } } }, undefined, WEEK, THU_0710), THU_0710, { off });
    expect(u.protectGone.filter((x) => x.added).map((x) => `${x.email}|${x.date}`).sort()).toEqual([k('선생A', THU), k('선생A', FRI), k('담임J', THU)].sort());
    expect(u.confirm).toContain('받는 사람에서 끈 선생님 2명(12/10 담임J, 12/10·12/11 선생A)은 이번 엑셀의 수업 변경을 채팅으로도 당일 알림으로도 받지 않습니다.');
    // 알림 없는 날만이라 막대는 파랑(줄은 보임)
    expect(tellWarns(u.result)).toBe(false);
  });

  it('월요일에 채팅만 받은 원래 선생님을 끔: 그분 본인의 새 수업(금)도 이름·날짜로', () => {
    const l = new FakeList();
    // 월: 선생D 목 1교시 빠짐(원래 선생님만), 선생C가 들어감
    l.upload(book({ 선생D: { 3: { 1: '' } }, 선생C: { 3: { 1: '104 과학' } } }, undefined, WEEK, MON_0900), MON_0900);
    expect(l.rows.some((r) => r.fields.ToEmail === mail.선생D)).toBe(false);
    // 수 누적 판: + 선생D 금 4교시 102반 들어감. 월요일에 안내한 세 분을 끔
    const u = l.upload(book({ 선생D: { 3: { 1: '' }, 4: { 4: '102 과학' } }, 선생C: { 3: { 1: '104 과학' } } }), WED_1500, { off: ['선생D', '선생C', '담임K'] });
    // 이제 변경된 선생님이기도 해 목(월요일 채팅으로 안내받음)도 함께: 글이 '이미 알렸으면 그대로'라 함
    expect(u.protectGone.filter((x) => x.added).map((x) => `${x.email}|${x.date}`)).toEqual([k('선생D', THU), k('선생D', FRI)]);
    // 32회차에 기대값 바꿈: 예전에는 파랑 조건부 글('앞서 채팅으로 … 안내한 분이면')을 기대했으나, 월요일 판에서 선생D 빠짐이 담임 알림에
    // 그분 이름 줄(이번 엑셀과 같은 출처)로 실려 앱이 '앞서 안내된 분'임을 가릴 수 있다. 끄고 올리면 금 새 수업이 비므로 조건 없이 직접
    // 알리라는 앞줄(노랑)이 맞다
    expect(u.protectGone.every((x) => !!x.told)).toBe(true);
    expect(u.confirm).toContain(
      '받는 사람에서 끈 선생님 1명(12/10·12/11 선생D)은 앞서 이 앱으로 수업 변경이 안내된 분인데, 적힌 날의 이번 엑셀 수업 변경은 채팅으로도 당일 알림으로도 받지 않습니다. 그분께 직접 알려 주세요.'
    );
    expect(u.confirm).not.toContain('앞서 채팅으로 수업 변경을 안내한 분이면');
    expect(tellWarns(u.result)).toBe(true);
    // 쓰기는 켠 담임J 금 알림 하나뿐
    expect(ids(u.plan.add)).toEqual([k('담임J', FRI)]);
  });

  it('맞춰진 같은 판을 모두 끄고 다시 올리면 아무 말 없음', () => {
    const l = new FakeList();
    const v = (on: Date): IChangeSet => book({ 선생A: { 3: { 3: '', 5: '102 국어' }, 4: { 2: '', 4: '104 국어' } } }, undefined, WEEK, on);
    l.upload(v(MON_0900), MON_0900);
    const u = l.upload(v(WED_1500), WED_1500, { off: ['선생A', '담임J', '담임K'] });
    expect(u.protectGone).toEqual([]);
  });
});

// ---------------------------------------------------------------- (다) 바뀐 알림 세 갈래

describe('(다) 끈 분의 바뀐 알림은 맞는 줄이 남는지에 따라 할 일이 다름', () => {
  const KEEP = '지우면 맞는 안내도 가지 않으니 알림은 두고, 바뀐 수업은 알림과 다르다고 그분께 직접 알려 주세요.';
  const DEL = "그 알림을 '📬 예약된 당일 알림'에서 지우고 그분께 직접 알려 주세요.";
  const ADD = '알림은 그대로 두고 더해진 수업만 그분께 직접 알려 주세요.';
  const ON = '직접 하는 대신 받는 사람에서 켜고 보내면 그분 알림을 이번 엑셀대로 맞춥니다(그분께 채팅도 갑니다).';

  it('맞는 줄이 하나도 안 남음(선생E 목 4교시 보충 → 6교시): 지우고 직접 알리라고', () => {
    const l = new FakeList();
    l.upload(book({ 선생E: { 3: { 4: '102 체육' } } }, undefined, WEEK, MON_0900), MON_0900);
    const u = l.upload(book({ 선생E: { 3: { 6: '102 체육' } } }), WED_1500, { off: ['선생E', '담임J'] });
    expect(u.protectGone.map((x) => `${x.email}|${!!x.changed}|${!!x.keep}|${!!x.addOnly}`).sort()).toEqual([`${mail.선생E}|true|false|false`, `${mail.담임J}|true|false|false`].sort());
    expect(u.confirm).toContain(`2건(12/10 담임J, 12/10 선생E)은 이번 엑셀과 달라 예전 내용 그대로 그날 아침 7시 30분에 갑니다. ${DEL} ${ON}`);
    expect(u.confirm).not.toContain(KEEP);
  });

  it('맞는 줄이 섞임(담임J 알림에 선생B 줄은 그대로): 지우지 말고 바뀐 수업만 직접 알리라고', () => {
    const l = new FakeList();
    l.upload(book({ 선생A: { 3: { 3: '', 5: '102 국어' } }, 선생B: { 3: { 5: '', 6: '102 수학' } } }, undefined, WEEK, MON_0900), MON_0900);
    const u = l.upload(book({ 선생A: { 3: { 3: '', 7: '102 국어' } }, 선생B: { 3: { 5: '', 6: '102 수학' } } }), WED_1500, { off: ['담임J', '선생B'] });
    expect(u.protectGone.map((x) => `${x.email}|${!!x.keep}`)).toEqual([`${mail.담임J}|true`]);
    expect(u.confirm).toContain(`1건(12/10 담임J)에는 이번 엑셀과 맞는 줄과 달라진 줄이 함께 적혀 예전 내용 그대로 그날 아침 7시 30분에 갑니다. ${KEEP} ${ON}`);
    expect(u.confirm).not.toContain('에서 지우고');
    // 쓰기 없음: 담임J 알림은 그대로 7:30에 감
    expect(l.flow(THU)).toContain(k('담임J', THU));
  });

  it("끈 원래 선생님의 알림에서 '들어감'만 취소(빠짐 줄은 맞음): 지우지 말라고", () => {
    const l = new FakeList();
    l.upload(book({ 선생A: { 3: { 3: '', 5: '102 국어' } } }, undefined, WEEK, MON_0900), MON_0900);
    const u = l.upload(book({ 선생A: { 3: { 3: '' } }, 선생D: { 3: { 3: '102 국어' } } }), WED_1500, { off: ['선생A'] });
    const a = u.protectGone.find((x) => x.email === mail.선생A);
    expect(a && `${!!a.changed}|${!!a.keep}`).toBe('true|true');
    expect(u.confirm).toContain(`1건(12/10 선생A)에는 이번 엑셀과 맞는 줄과 달라진 줄이 함께 적혀`);
    expect(u.confirm).not.toContain('에서 지우고');
  });

  it('새 줄만 더해짐(담임J 알림의 선생A 줄은 맞고 선생B 변경이 새로 생김): 알림은 그대로 두고 더해진 수업만', () => {
    const l = new FakeList();
    l.upload(book({ 선생A: { 3: { 3: '', 5: '102 국어' } } }, undefined, WEEK, MON_0900), MON_0900);
    const before = l.lines(mail.담임J, THU);
    const u = l.upload(book({ 선생A: { 3: { 3: '', 5: '102 국어' } }, 선생B: { 3: { 5: '', 6: '102 수학' } } }), WED_1500, { off: ['선생A', '담임J'] });
    expect(u.protectGone.map((x) => `${x.email}|${!!x.addOnly}`)).toEqual([`${mail.담임J}|true`]);
    expect(u.confirm).toContain(`1건(12/10 담임J)은 맞지만 이번 엑셀에서 더해진 수업 변경이 빠진 채 갑니다. ${ADD} ${ON}`);
    expect(u.bar).toContain(ADD);
    expect(u.bar).not.toContain('켜고 보내');
    expect(u.confirm).not.toContain('예전 내용 그대로');
    expect(l.lines(mail.담임J, THU)).toEqual(before);
  });

  it("세 갈래가 함께여도 같은 분은 한 줄에만, '켜고 보내면'은 한 번", () => {
    const lines = protectGoneLines(
      [
        { name: '선생E', date: THU, from: [], changed: true },
        { name: '담임J', date: THU, from: [], changed: true, keep: true },
        { name: '담임K', date: THU, from: [], changed: true, addOnly: true },
        { name: '선생A', date: FRI, from: [], added: true }
      ],
      true
    );
    expect(lines.length).toBe(4);
    expect(count(lines.join('\n'), '켜고 보내면')).toBe(1);
    // '켜고 보내면'은 아직 안 간 갈래 끝(더해지기만 줄)에, 알림 없는 날 줄은 맨 끝에 사실만
    expect(lines[2]).toContain(ON);
    expect(lines[3]).not.toContain('켜고 보내면');
    ['선생E', '담임J', '담임K', '선생A'].forEach((n) => expect(count(lines.join('\n'), n)).toBe(1));
  });
});

// ---------------------------------------------------------------- (라) 예약 목록 읽기 실패

describe('(라) 확인 창에서 예약 목록을 읽지 못하면 끈 분은 한 줄', () => {
  it('끈 분 이름을 늘어놓지 않고 직접 알리라는 한 줄만', () => {
    const t = sendConfirmText({
      n: 2,
      attach: false,
      remindCount: 2,
      already: 0,
      protectUnread: true,
      protectGone: [{ name: '선생A', date: FRI, from: [], added: true }],
      todaySkipped: false
    });
    expect(t).toContain(`• ${PROTECT_UNREAD_TEXT}`);
    expect(t).not.toContain('아직 당일 알림이 없는 날');
    expect(t).not.toContain('선생A');
  });
  it('화면: 확인 창은 읽기 실패를 받아 끈 분이 있을 때만 한 줄, 저장은 그대로 멈춤', () => {
    const v = readSrc('components/ClassChangeView.tsx');
    expect(v).toContain('const queued = await readQueued(at).catch(() => {');
    expect(v).toContain('protect = confirmProtect(unread, protectItems().length, () => protectGoneOf(queued, at));');
    expect(v).toMatch(/pruned,\s+\.\.\.protect,\s+goneSrc,/);
    expect(v).toContain('const readQueued = async (at: Date): Promise<IQueued[]> => new RemindQueue(graph, config).pending(');
    // 저장(saveReminders)은 못 읽으면 던져 오류 막대로
    expect(v).toMatch(/const leftFailed: IPruneFail\[\] = \[\];\s+try \{\s+const queued = await readQueued\(at\);/);
  });
});

// ---------------------------------------------------------------- (마) 진짜 RemindQueue.pending

describe('(마) 진짜 RemindQueue.pending을 가짜 Graph로', () => {
  const row = (id: string, d: string, to: string, sent = false): unknown => ({ id, fields: { Title: `선생 ${d}`, NotifyDate: `${d}T00:00:00Z`, ToEmail: to, Message: '<p>1교시</p>', Sent: sent } });
  const fake = (pages: { [url: string]: unknown }, failFilter = false, failAll = false): { g: Graph; urls: string[] } => {
    const urls: string[] = [];
    const g = {
      getSiteId: async () => 's',
      getList: async () => ({ id: 'l', webUrl: 'u' }),
      call: async (_m: string, p: string): Promise<unknown> => {
        urls.push(p);
        const filtered = p.indexOf('$filter=') >= 0;
        if ((filtered && failFilter) || (!filtered && failAll)) throw Object.assign(new Error('400'), { status: 400 });
        return pages[p] || pages[filtered ? 'filtered' : 'all'];
      }
    } as unknown as Graph;
    return { g, urls };
  };

  it("날짜로 거르고(오늘부터) 다음 쪽까지 읽음, 7:20 뒤 오늘 보낸 줄도", async () => {
    const { g, urls } = fake({
      filtered: { value: [row('1', THU, 'a@x', true), row('2', FRI, 'b@x')], '@odata.nextLink': 'next-page' },
      'next-page': { value: [row('3', FRI, 'c@x')] }
    });
    const q = new RemindQueue(g, { siteUrl: 'x' } as never);
    const got = await q.pending(THU, 0, THU);
    expect(urls[0]).toContain(`$filter=fields/NotifyDate ge '${THU}'`);
    expect(urls[1]).toBe('next-page');
    expect(got.map((x) => `${x.email}|${x.date}|${!!x.sent}`)).toEqual([`a@x|${THU}|true`, `b@x|${FRI}|false`, `c@x|${FRI}|false`]);
    expect(q.readAll).toBe(false);
  });

  it('거르기가 안 되는 목록이면 모두 읽어 앱에서 거름, 둘 다 실패면 던짐(확인 창은 한 줄, 저장은 멈춤)', async () => {
    const a = fake({ all: { value: [row('1', TUE, 'a@x'), row('2', FRI, 'b@x')] } }, true);
    const q = new RemindQueue(a.g, { siteUrl: 'x' } as never);
    expect((await q.pending(THU)).map((x) => x.email)).toEqual(['b@x']);
    expect(q.readAll).toBe(true);
    const b = fake({}, true, true);
    await expect(new RemindQueue(b.g, { siteUrl: 'x' } as never).pending(THU)).rejects.toThrow();
  });
});

// ---------------------------------------------------------------- (바) 결과 막대 첫 줄

describe('(바) 결과 막대가 끈 분 줄만 있을 때 빈 줄로 시작하지 않음', () => {
  it('끈 분 줄만 있으면 첫 줄 글이 비고, 화면은 그때 첫 줄을 두지 않음', () => {
    expect(remindResultText({ ok: 0, protectGone: [{ name: '선생A', date: FRI, from: [], added: true }] } as never)).toBe('');
    const v = readSrc('components/ClassChangeView.tsx');
    expect(v).toContain('if (!head && !remindResult.url) return undefined;');
  });
});

// ---------------------------------------------------------------- 화면 글

describe('화면 글', () => {
  it('내부 번호 없음', () => {
    const texts = [
      PROTECT_UNREAD_TEXT,
      protectGoneText(
        [
          { name: '선생E', date: THU, from: [], changed: true },
          { name: '담임J', date: THU, from: [], changed: true, keep: true },
          { name: '담임K', date: THU, from: [], changed: true, addOnly: true },
          { name: '선생A', date: FRI, from: [], added: true },
          { name: '선생A', date: THU, from: ['변경|선생A'], only: true },
          { name: '담임K', date: THU, from: [], changed: true, sent: true }
        ],
        true
      )
    ];
    texts.forEach((t) => expect(t).not.toMatch(/R\d{2}|round/i));
  });
});
