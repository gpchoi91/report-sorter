/**
 * 34회차 g1 시험(수업 변경 당일 알림: 받는 사람에서 끈 선생님을 '앞서 이 앱으로 안내된 분'(told)으로 볼 근거. 실제 학교 시스템에는 보내지
 * 않는다. 이름·메일은 지어낸 값).
 * 입력은 모두 실제 파서(parseChangeWorkbook)로 읽은 실제 모양: 학기 시간표 칸을 채운 주간 수업변경 시간표(학교 전체 그 주 누적 블록),
 * 보강수업 현황(결강 선생님 한 분에 파일 하나). 화면과 같은 인자로 계획을 세워 가짜 목록에 그대로 적용(쓰기·예약 목록 읽기는 33회차와 같음,
 * 글·색만 바뀜).
 *  (가) 처음부터 끈 교환 선생님이 수업을 받는 줄이 목록에 남을 수 없을 때(받는 날이 이미 지남, 선택과목 블록, 그 반 담임도 처음부터 끔)도
 *       다시 올리면 근거 없음(파랑). 대조: 앞 판 빠짐만이던 분이 새 수업을 맡으면 노랑, 앞 판에서 켠 담임을 이번에 끈 것은 노랑 그대로
 *  (나) 오늘 결강이 다른 날로 미뤄진 보강 고친 판을 7:30 알림이 간 뒤 올려도, 앞서 안내받고 끈 분은 노랑(7:30 앞과 같음)
 *  (다) 보강 고친 판에서 결강 날이 주를 넘어(금 → 다음 주 월)·일주일 뒤로 옮겨져도 노랑, 이번 엑셀 날짜 앞뒤 14일이 경계(13·14일 노랑, 15일 파랑)
 *  (라) 큰 학교 주간 판(교사 90명, 끈 분 30명, 예약 수백 건)에서도 끈 분 판단이 화면을 굳히지 않음(넉넉한 한계)
 */
import * as fs from 'fs';
import * as path from 'path';
import {
  IChangeSet,
  buildNotices,
  changeDates,
  changeSources,
  coveredDates,
  dateKey,
  parseChangeWorkbook,
  planReminders,
  protectedGoneReminders,
  protectGoneLines,
  protectGoneLinkAt,
  sendConfirmText,
  planConfirmCounts,
  goneSourceReminders,
  staleReminders,
  todayTooLate
} from '../services/classChange';
import { tellWarns, toQueued } from '../services/remindQueue';
import { noticeLines, htmlToText } from '../services/today';
import { IScheduleGrid } from '../services/schedule';

const readSrc = (rel: string): string => fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter', rel), 'utf8');

/** 이번 주: 월 12/7 … 금 12/11 */
const MON = '2026-12-07';
const TUE = '2026-12-08';
const WED = '2026-12-09';
const THU = '2026-12-10';
const FRI = '2026-12-11';
const at = (d: string, hm: string): Date => {
  const [y, m, dd] = d.split('-').map(Number);
  const [h, mi] = hm.split(':').map(Number);
  return new Date(y, m - 1, dd, h, mi);
};
const MON_0900 = at(MON, '09:00');
const MON_1000 = at(MON, '10:00');
const MON_1500 = at(MON, '15:00');
const TUE_1500 = at(TUE, '15:00');
const WED_1500 = at(WED, '15:00');
const THU_1500 = at(THU, '15:00');

/** 학기 시간표 칸: 이름 → 요일(0=월) → 교시 → 칸 */
type Slots = { [name: string]: { [day: number]: { [p: number]: string } } };
const gridOf = (sem: Slots): IScheduleGrid => ({
  sheet: '교사',
  title: '',
  kind: 'teacher',
  periods: 7,
  rows: Object.keys(sem).map((name) => ({
    name,
    slots: ([] as { day: number; period: number; text: string }[]).concat(
      ...Object.keys(sem[name]).map((d) => Object.keys(sem[name][Number(d)]).map((p) => ({ day: Number(d), period: Number(p), text: sem[name][Number(d)][Number(p)] })))
    )
  }))
});
const SEM: Slots = {
  선생A: { 0: { 1: '102 국어' }, 1: { 2: '102 국어' }, 3: { 3: '102 국어' }, 4: { 2: '104 국어' } },
  선생B: { 1: { 4: '102 수학' }, 3: { 5: '102 수학' }, 4: { 3: '102 수학' } },
  선생C: { 3: { 6: '104 영어' }, 4: { 6: '104 영어' } },
  선생D: { 3: { 1: '104 과학' }, 4: { 2: '104 과학' } },
  선생E: { 0: { 2: '104 체육' }, 4: { 5: '104 체육' } }
};
const BASE = gridOf(SEM);
const MAIL: { [name: string]: string } = { 선생A: 'a@x', 선생B: 'b@x', 선생C: 'c@x', 선생D: 'd@x', 선생E: 'e@x', 담임J: 'j@x', 담임K: 'k@x', 아자차: 'o@x' };
type HrOf = (g: number, c: number) => string | undefined;
/** 1학년 2반 담임J, 4반 담임K */
const HR: HrOf = (g, c) => (g !== 1 ? undefined : c === 2 ? '담임J' : c === 4 ? '담임K' : undefined);
/** 1학년 4반 담임이 교과 선생님인 선생D(교환 상대가 그 반 담임) */
const HR_D: HrOf = (g, c) => (g !== 1 ? undefined : c === 2 ? '담임J' : c === 4 ? '선생D' : undefined);

/** 실제 파서로 읽은 주간 수업변경 시간표(학교 전체 블록, 칸은 학기 시간표에 patch를 덮어씀, ''는 비움) */
const WEEK = ['월(7)', '화(8)', '수(9)', '목(10)', '금(11)'];
const book = (patch: Slots, readOn: Date, sem: Slots = SEM, base: IScheduleGrid = BASE): IChangeSet => {
  const rows: string[][] = [];
  Object.keys(sem).forEach((name) => {
    rows.push([name, ...WEEK]);
    for (let p = 1; p <= 7; p++) {
      rows.push([
        `${p}교시`,
        ...[0, 1, 2, 3, 4].map((d) => {
          const over = (patch[name] || {})[d];
          if (over && over[p] !== undefined) return over[p];
          return (sem[name][d] || {})[p] || '';
        })
      ]);
    }
  });
  const r = parseChangeWorkbook([{ name: '교사시간표', rows }], base, readOn);
  if (r.format !== 'diff' || !r.changes.length) throw new Error(`수업변경 시간표로 읽지 못함: ${r.warnings.join(' ')}`);
  return r;
};
/** 실제 파서로 읽은 보강수업 현황(결강 선생님 한 분에 파일 하나). rows = [날짜, 교시, 학반, 과목, 보강수업선생님] */
const cover = (absent: string, rows: string[][], on: Date): IChangeSet => {
  const r = parseChangeWorkbook([{ name: '보강', rows: [[`${absent}T 보강수업 현황`], ['날짜', '교시', '학반', '과목', '보강수업선생님'], ...rows] }], BASE, on);
  if (r.format !== 'cover') throw new Error('보강수업 현황으로 읽지 못함');
  return r;
};

// ---------------------------------------------------------------- 가짜 예약 목록 + 화면과 같은 계산

type Raw = Parameters<typeof toQueued>[0][0];
type Protect = ReturnType<typeof protectedGoneReminders>;
interface IUpload {
  plan: ReturnType<typeof planReminders>;
  protectGone: Protect;
  confirm: string;
  result: { protectGone?: Protect };
  /** 화면과 같은 protectedGoneReminders 인자(성능 시험에서 다시 부름) */
  args: Parameters<typeof protectedGoneReminders>;
}
class FakeList {
  public rows: Raw[] = [];
  private seq = 0;
  public constructor(private hr: HrOf = HR, private mail: { [name: string]: string } = MAIL) {}
  /** 화면(ClassChangeView remindPlan·saveReminders·send)과 같은 인자로 계획을 세우고 목록에 그대로 적용. off = 받는 사람에서 끈 분(이름) */
  public upload(set: IChangeSet, when: Date, o: { off?: string[] } = {}): IUpload {
    const off = o.off || [];
    const { weeks, changes } = set;
    const mail = this.mail;
    const day = dateKey(when);
    const quiet = todayTooLate(when) ? [day] : [];
    const queued = toQueued(this.rows.filter((r) => String(r.fields.NotifyDate) >= day), day, quiet[0]);
    const all = buildNotices(changes, this.hr);
    const items = all
      .filter((n) => n.roles.indexOf('changed') >= 0 || n.roles.indexOf('homeroom') >= 0)
      .filter((n) => off.indexOf(n.name) < 0)
      .map((n) => ({ notice: n, email: mail[n.name], dates: Object.keys(n.byDate).filter((d) => d >= day) }))
      .filter((x) => x.dates.length);
    const protect = all.filter((n) => off.indexOf(n.name) >= 0).map((n) => ({ notice: n, email: mail[n.name] }));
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
        present: all.filter((n) => !!mail[n.name]).map((n) => ({ notice: n, email: mail[n.name] }))
      }
    });
    const args: Parameters<typeof protectedGoneReminders> = [queued, protect, sources, dates, quiet];
    const protectGone = protectedGoneReminders(...args);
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
      goneSrc: goneSourceReminders(queued, changes, day, { weeks, update: plan.update }),
      stale: staleReminders(queued, changes, undefined, weeks),
      sentPruned: plan.sentPruned,
      todaySkipped: false,
      coverOf: set.format === 'cover' ? set.absent : undefined
    });
    plan.add.forEach((a) => {
      const id = String(++this.seq);
      this.rows.push({ id, eTag: `"{ab12cd34-0000-4000-8000-${id.padStart(12, '0')}},1"`, fields: { ...a.fields, NotifyDate: a.date, ToEmail: a.email, Sent: !!a.quiet } });
    });
    plan.update.forEach((u) => Object.assign(this.find(u.id).fields, u.fields));
    plan.remove.forEach((x) => (this.rows = this.rows.filter((r) => r.id !== x.id)));
    plan.sentPruned.forEach((x) => x.message && (this.find(x.id).fields.Message = x.message));
    return { plan, protectGone, confirm, result: protectGone.length ? { protectGone } : {}, args };
  }
  /** 7:30 흐름: 그날 안 간 줄을 보냄(보낸 것을 돌려줌) */
  public flow(date: string): string[] {
    const sent: string[] = [];
    this.rows.forEach((r) => {
      if (r.fields.NotifyDate === date && !r.fields.Sent) {
        r.fields.Sent = true;
        sent.push(`${r.fields.ToEmail}|${r.fields.NotifyDate}`);
      }
    });
    return sent.sort();
  }
  public find(id: string): Raw {
    const r = this.rows.find((x) => x.id === id);
    if (!r) throw new Error(`없는 줄 ${id}`);
    return r;
  }
  public on(date: string): string[] {
    return this.rows
      .filter((r) => r.fields.NotifyDate === date)
      .map((r) => `${r.fields.ToEmail}|${r.fields.NotifyDate}`)
      .sort();
  }
  public lines(email: string, date: string): string[] {
    const r = this.rows.find((x) => x.fields.ToEmail === email && x.fields.NotifyDate === date);
    return r ? noticeLines(htmlToText(String(r.fields.Message || ''))) : [];
  }
}
const k = (who: string, d: string): string => `${MAIL[who]}|${d}`;
/** 끈 분 줄만(화면은 '• ' 줄마다) */
const offLines = (confirm: string): string[] => confirm.split('\n').filter((t) => t.indexOf('• 받는 사람에서 끈 선생님') === 0);
const tags = (u: IUpload): string[] =>
  u.protectGone.map((x) => `${x.email}|${x.date}|${x.added ? (x.told ? 'told' : 'added') : x.changed ? 'changed' : 'gone'}`).sort();

/** 근거 없는 알림 없는 날 줄(이름 괄호 뒤) */
const ADDED = '은 이번 엑셀의 수업 변경을 채팅으로도 당일 알림으로도 받지 않습니다. 앞서 채팅으로 수업 변경을 안내한 분이면 바뀐 내용을 그분께 직접 알려 주세요.';
/** 앞서 안내된 분 줄(이름 괄호 뒤) */
const TOLD = '은 앞서 이 앱으로 수업 변경이 안내된 분인데, 적힌 날의 이번 엑셀 수업 변경은 채팅으로도 당일 알림으로도 받지 않습니다. 그분께 직접 알려 주세요.';

// ---------------------------------------------------------------- (가) 처음부터 끈 교환 선생님: 수업을 받는 줄이 목록에 남을 수 없을 때

describe('(가) 처음부터 끈 교환 선생님은 수업을 받는 줄이 목록에 남을 수 없어도 다시 올릴 때 앞서 안내된 분이 아님(파랑)', () => {
  /** 화 2교시 선생A 1학년 2반 국어 → 선생D가 과학으로 들어감, 갚기 목 1교시 선생D 1학년 4반 과학 → 선생A가 국어로 들어감 */
  const ex = { 선생A: { 1: { 2: '' }, 3: { 1: '104 국어' } }, 선생D: { 1: { 2: '102 과학' }, 3: { 1: '' } } };

  it('X1: 받는 날(화)이 먼저 지나감 — 화 7:30에 화 담임 알림이 간 뒤 수에 누적 판을 다시 올림, 둘 다 그대로 끔 → 두 분 모두 파랑, 쓰기 그대로', () => {
    const l = new FakeList();
    const mon = l.upload(book(ex, MON_1500), MON_1500, { off: ['선생A', '선생D'] });
    expect(tags(mon)).toEqual([`${k('선생A', TUE)}|added`, `${k('선생A', THU)}|added`, `${k('선생D', TUE)}|added`, `${k('선생D', THU)}|added`].sort());
    expect(l.lines(MAIL.담임J, TUE).join('\n')).toContain('선생D 선생님 과학 들어옴');
    expect(l.lines(MAIL.담임K, THU).join('\n')).toContain('선생D 선생님 과학 빠짐');
    expect(l.flow(TUE)).toEqual([k('담임J', TUE)]);
    // 수: 누적 판(선생E 금 5교시 빠짐 더함). 화 담임 알림은 이미 가서 목록에 없고, 목 담임K 알림에는 선생D '빠짐' 줄만 남음
    const u = l.upload(book({ ...ex, 선생E: { 4: { 5: '' } } }, WED_1500), WED_1500, { off: ['선생A', '선생D'] });
    expect(tags(u)).toEqual([`${k('선생A', THU)}|added`, `${k('선생D', THU)}|added`]);
    expect(offLines(u.confirm)).toEqual([`• 받는 사람에서 끈 선생님 2명(12/10 선생A, 12/10 선생D)${ADDED}`]);
    expect(u.confirm).not.toContain('앞서 이 앱으로');
    expect(tellWarns(u.result)).toBe(false);
    expect(u.plan.add.map((a) => `${a.email}|${a.date}`)).toEqual([k('담임K', FRI)]);
    expect(u.plan.update).toEqual([]);
    expect(u.plan.remove).toEqual([]);
    expect(l.flow(THU)).toEqual([k('담임K', THU)]);
  });

  it('X1 대조: 화 15:00(그날 담임 알림이 오늘 이미 간 알림으로 목록에 남음)에 같은 판 다시 → 파랑', () => {
    const l = new FakeList();
    l.upload(book(ex, MON_1500), MON_1500, { off: ['선생A', '선생D'] });
    l.flow(TUE);
    const u = l.upload(book(ex, TUE_1500), TUE_1500, { off: ['선생A', '선생D'] });
    expect(u.protectGone.some((x) => !!x.told)).toBe(false);
    expect(tellWarns(u.result)).toBe(false);
  });

  it('X2: 선택과목 블록에 들어감(담임 줄이 생기지 않음) — 같은 판을 그대로 다시 올림, 둘 다 끔 → 파랑', () => {
    const l = new FakeList();
    const el = { 선생A: { 3: { 3: '' }, 4: { 5: '2 B_국어' } }, 선생D: { 3: { 3: '102 과학' } } };
    const mon = l.upload(book(el, MON_1500), MON_1500, { off: ['선생A', '선생D'] });
    const a = buildNotices(book(el, MON_1500).changes, HR).find((n) => n.name === '선생A')!;
    expect(a.byDate[FRI]).toEqual(['5교시 · 2 B_국어 수업 들어감']);
    expect(tellWarns(mon.result)).toBe(false);
    const u = l.upload(book(el, WED_1500), WED_1500, { off: ['선생A', '선생D'] });
    expect(tags(u)).toEqual([`${k('선생A', THU)}|added`, `${k('선생A', FRI)}|added`, `${k('선생D', THU)}|added`].sort());
    expect(u.confirm).not.toContain('앞서 이 앱으로');
    expect(tellWarns(u.result)).toBe(false);
  });

  it('HD: 교환 상대가 그 반 담임(1학년 4반 담임 = 선생D), 둘 다 처음부터 끔 — 같은 판 다시 → 파랑(4반 담임 알림은 처음부터 없음)', () => {
    const l = new FakeList(HR_D);
    const hd = { 선생A: { 3: { 3: '', 1: '104 국어' } }, 선생D: { 3: { 3: '102 과학', 1: '' } } };
    l.upload(book(hd, MON_1500), MON_1500, { off: ['선생A', '선생D'] });
    expect(l.on(THU)).toEqual([k('담임J', THU)]);
    expect(l.lines(MAIL.담임J, THU).join('\n')).toContain('선생A 선생님 국어 빠짐');
    const u = l.upload(book(hd, WED_1500), WED_1500, { off: ['선생A', '선생D'] });
    expect(tags(u)).toEqual([`${k('선생A', THU)}|added`, `${k('선생D', THU)}|added`]);
    expect(offLines(u.confirm)).toEqual([`• 받는 사람에서 끈 선생님 2명(12/10 선생A, 12/10 선생D)${ADDED}`]);
    expect(tellWarns(u.result)).toBe(false);
  });

  const v1 = { 선생A: { 3: { 3: '' } }, 선생D: { 3: { 3: '102 국어' } } };
  const v2 = { 선생A: { 3: { 3: '' }, 4: { 4: '102 과학' } }, 선생D: { 3: { 3: '102 국어' }, 4: { 2: '' } } };

  it('대조(SW2): 앞 판 빠짐만이던 선생A(채팅을 받음)가 갚기로 금 수업을 맡음, 선생A만 끔 → 노랑', () => {
    const l = new FakeList();
    l.upload(book(v1, MON_1500), MON_1500);
    const u = l.upload(book(v2, WED_1500), WED_1500, { off: ['선생A'] });
    expect(tags(u)).toEqual([`${k('선생A', THU)}|told`, `${k('선생A', FRI)}|told`]);
    expect(offLines(u.confirm)[0]).toContain(TOLD);
    expect(tellWarns(u.result)).toBe(true);
  });

  it('대조(o1): 월에 모두 켜서 안내한 뒤 수에 선생A·선생D·담임J를 함께 끔 → 담임J 금 알림이 이번 판에서 새로 생길 줄이라도 선생A는 노랑', () => {
    const l = new FakeList();
    l.upload(book(v1, MON_1500), MON_1500);
    expect(l.on(THU)).toEqual([k('선생D', THU), k('담임J', THU)].sort());
    const u = l.upload(book(v2, WED_1500), WED_1500, { off: ['선생A', '선생D', '담임J'] });
    expect(tags(u)).toEqual([`${k('선생A', THU)}|told`, `${k('선생A', FRI)}|told`, `${k('선생D', FRI)}|told`, `${k('담임J', FRI)}|told`].sort());
    expect(offLines(u.confirm).length).toBe(1);
    expect(tellWarns(u.result)).toBe(true);
  });
});

// ---------------------------------------------------------------- (나) 오늘 결강이 미뤄진 보강 고친 판을 7:30 뒤 올림

describe('(나) 오늘 결강을 다른 날로 미룬 보강 고친 판은 7:30 알림이 간 뒤 올려도 앞서 안내받고 끈 분이 노랑', () => {
  /** 아자차 선생님 결강: 3교시 1학년 2반 국어를 선생C가 보강(날짜만 바꿈) */
  const v = (day: string, on: Date): IChangeSet => cover('아자차', [[day, '3', '102', '국어', '선생C']], on);
  const setup = (): FakeList => {
    const l = new FakeList();
    l.upload(v('12.09', MON_1000), MON_1000);
    expect(l.on(WED)).toEqual([k('선생C', WED), k('담임J', WED)].sort());
    return l;
  };

  it('수 7:30 알림이 간 뒤(7:31) 목으로 미룬 고친 판, 보강 선생님·담임 끔 → 노랑 앞줄, 쓰기 0', () => {
    const l = setup();
    expect(l.flow(WED)).toEqual([k('선생C', WED), k('담임J', WED)].sort());
    const u = l.upload(v('12.10', at(WED, '07:31')), at(WED, '07:31'), { off: ['선생C', '담임J'] });
    expect(tags(u)).toEqual([`${k('선생C', THU)}|told`, `${k('담임J', THU)}|told`].sort());
    expect(offLines(u.confirm)).toEqual([expect.stringContaining(TOLD)]);
    expect(offLines(u.confirm)[0]).toContain('(12/10 담임J, 12/10 선생C)');
    expect(tellWarns(u.result)).toBe(true);
    expect(u.plan.add).toEqual([]);
    expect(l.flow(THU)).toEqual([]);
  });

  it('같은 고친 판을 9:00에 올려도 노랑', () => {
    const l = setup();
    l.flow(WED);
    const u = l.upload(v('12.10', at(WED, '09:00')), at(WED, '09:00'), { off: ['선생C', '담임J'] });
    expect(tags(u)).toEqual([`${k('선생C', THU)}|told`, `${k('담임J', THU)}|told`].sort());
    expect(tellWarns(u.result)).toBe(true);
  });

  it('대조: 7:30 앞(7:25)에 올려도 노랑(7:30을 사이에 두고 색이 뒤집히지 않음)', () => {
    const l = setup();
    const u = l.upload(v('12.10', at(WED, '07:25')), at(WED, '07:25'), { off: ['선생C', '담임J'] });
    expect(tags(u)).toEqual([`${k('선생C', THU)}|told`, `${k('담임J', THU)}|told`].sort());
    expect(tellWarns(u.result)).toBe(true);
  });

  it('대조: 다른 결강 파일(타파하)을 7:31에 올리고 같은 분들을 끔 → 파랑(오늘 간 알림은 다른 결강 출처)', () => {
    const l = setup();
    l.flow(WED);
    const u = l.upload(cover('타파하', [['12.10', '3', '102', '국어', '선생C']], at(WED, '07:31')), at(WED, '07:31'), { off: ['선생C', '담임J'] });
    expect(tags(u)).toEqual([`${k('선생C', THU)}|added`, `${k('담임J', THU)}|added`].sort());
    expect(tellWarns(u.result)).toBe(false);
  });

  it('지난날 이미 간 알림(오늘이 아님)은 그대로 근거가 아님', () => {
    const l = setup();
    l.flow(WED);
    // 목 15:00: 수 알림은 어제 간 것이라 목록 읽기에도 없음(toQueued) → 근거 없음(파랑)
    const u = l.upload(v('12.11', THU_1500), THU_1500, { off: ['선생C', '담임J'] });
    expect(tags(u)).toEqual([`${k('선생C', FRI)}|added`, `${k('담임J', FRI)}|added`].sort());
    expect(tellWarns(u.result)).toBe(false);
  });
});

// ---------------------------------------------------------------- (다) 결강 날 옮김: 주를 넘음·일주일·14일 경계

describe('(다) 보강 고친 판에서 결강 날이 주를 넘어·일주일 뒤로 옮겨져도 노랑, 14일이 경계', () => {
  const v = (day: string, on: Date): IChangeSet => cover('아자차', [[day, '3', '102', '국어', '선생C']], on);
  const OFF = ['선생C', '담임J', '아자차'];
  const moved = (from: string, fromOn: Date, to: string, toOn: Date): IUpload => {
    const l = new FakeList();
    l.upload(v(from, fromOn), fromOn);
    expect(l.rows.length).toBe(2);
    return l.upload(v(to, toOn), toOn, { off: OFF });
  };
  const all = (d: string, tag: string): string[] => [`${k('선생C', d)}|${tag}`, `${k('담임J', d)}|${tag}`, `${k('아자차', d)}|${tag}`].sort();

  it('금(12/11) → 다음 주 월(12/14)로 옮긴 판(목에 올림) → 세 분 모두 노랑, 쓰기 0', () => {
    const u = moved('12.11', MON_0900, '12.14', THU_1500);
    expect(tags(u)).toEqual(all('2026-12-14', 'told'));
    expect(offLines(u.confirm).length).toBe(1);
    expect(offLines(u.confirm)[0]).toContain(TOLD);
    expect(tellWarns(u.result)).toBe(true);
    expect(protectGoneLinkAt(protectGoneLines(u.protectGone, false))).toBe(-1);
    expect(u.plan.add).toEqual([]);
    expect(u.plan.update).toEqual([]);
    expect(u.plan.remove).toEqual([]);
  });

  it('목(12/10) → 다음 주 목(12/17, 7일 뒤)로 옮긴 판 → 노랑', () => {
    const u = moved('12.10', MON_0900, '12.17', TUE_1500);
    expect(tags(u)).toEqual(all('2026-12-17', 'told'));
    expect(tellWarns(u.result)).toBe(true);
  });

  it('14일 경계: 목(12/10)에서 13일(12/23)·14일(12/24) 옮김은 노랑, 15일(12/25)은 파랑', () => {
    expect(tags(moved('12.10', MON_0900, '12.23', TUE_1500))).toEqual(all('2026-12-23', 'told'));
    expect(tags(moved('12.10', MON_0900, '12.24', TUE_1500))).toEqual(all('2026-12-24', 'told'));
    const far = moved('12.10', MON_0900, '12.25', TUE_1500);
    expect(tags(far)).toEqual(all('2026-12-25', 'added'));
    expect(tellWarns(far.result)).toBe(false);
  });
});

// ---------------------------------------------------------------- (라) 큰 학교 주간 판 성능

describe('(라) 큰 학교 주간 판(교사 90명·끈 분 30명·예약 수백 건)에서 끈 분 판단이 빠름', () => {
  /** 교사00~교사89, 1~3학년 10반(30반), 반 담임 = 교사00~교사29. 날마다 1~4교시 수업 */
  const T = 90;
  const nameOf = (i: number): string => `교사${String(i).padStart(2, '0')}`;
  const room = (n: number): string => `${Math.floor(n / 10) + 1}${String((n % 10) + 1).padStart(2, '0')}`;
  const sem: Slots = {};
  const mail: { [name: string]: string } = {};
  for (let i = 0; i < T; i++) {
    sem[nameOf(i)] = {};
    mail[nameOf(i)] = `t${i}@x`;
    for (let d = 0; d < 5; d++) {
      sem[nameOf(i)][d] = {};
      for (let p = 1; p <= 4; p++) sem[nameOf(i)][d][p] = `${room((i + d * 3 + p * 7) % 30)} 국어`;
    }
  }
  const base = gridOf(sem);
  const hr: HrOf = (g, c) => (g >= 1 && g <= 3 && c >= 1 && c <= 10 ? nameOf((g - 1) * 10 + c - 1) : undefined);
  /** 교사마다 사흘 6교시 수업을 더 맡음(누적 판은 그 위에 7교시 하루 더) */
  const patch = (extra: boolean): Slots => {
    const out: Slots = {};
    for (let i = 0; i < T; i++) {
      out[nameOf(i)] = {
        [i % 5]: { 6: `${room(i % 30)} 국어` },
        [(i + 2) % 5]: { 6: `${room((i + 11) % 30)} 국어` },
        [(i + 3) % 5]: { 6: `${room((i + 17) % 30)} 국어` }
      };
      if (extra) out[nameOf(i)][(i + 4) % 5] = { 7: `${room((i + 5) % 30)} 국어` };
    }
    return out;
  };

  it('월 아침에 모두 켜고 올린 뒤 오후에 누적 판을 30명 끄고 올림 → 결과는 같은 인자로 다시 불러도 같고, 한 번에 넉넉히 1초 안', () => {
    const l = new FakeList(hr, mail);
    l.upload(book(patch(false), MON_0900, sem, base), MON_0900);
    expect(l.rows.length).toBeGreaterThan(250);
    // 담임 묶음 20명과 바뀐 선생님 10명을 끔
    const off = Array.from({ length: 30 }, (_, j) => nameOf(j < 20 ? j : 40 + j));
    const u = l.upload(book(patch(true), MON_1500, sem, base), MON_1500, { off });
    expect(u.args[0].length).toBeGreaterThan(250);
    expect(u.args[2].length).toBe(T * 5);
    expect(u.protectGone.length).toBeGreaterThan(0);
    // 앞 판에서 켜서 자기 알림을 받은 분들이라 모두 앞서 안내된 분
    expect(u.protectGone.filter((x) => x.added).every((x) => !!x.told)).toBe(true);
    const runs: number[] = [];
    for (let n = 0; n < 3; n++) {
      const t0 = Date.now();
      const again = protectedGoneReminders(...u.args);
      runs.push(Date.now() - t0);
      expect(again).toEqual(u.protectGone);
    }
    expect(Math.min(...runs)).toBeLessThan(1000);
  });
});

describe('소스: 쓰기·예약 목록 읽기는 그대로', () => {
  it('근거 판단은 이미 읽은 목록만 씀(protectedGoneReminders 안에서 새로 읽지 않음), 출처 키는 주마다 한 번만 만듦, 버전 그대로', () => {
    const svc = readSrc('services/classChange.ts');
    const body = svc.slice(svc.indexOf('export function protectedGoneReminders('), svc.indexOf('const NO_REMIND'));
    expect(body).not.toMatch(/graph|fetch\(|await /);
    expect(body).toContain('weekKeys');
    expect(JSON.parse(readSrc('../../../package.json')).version).toBe('2.4.17');
  });
});
