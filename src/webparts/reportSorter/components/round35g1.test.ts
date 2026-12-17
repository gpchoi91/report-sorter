/**
 * 35회차 g1 시험(수업 변경 당일 알림: 받는 사람에서 끈 선생님을 '앞서 이 앱으로 안내된 분'(told)으로 볼 근거. 실제 학교 시스템에는 보내지
 * 않는다. 이름·메일은 지어낸 값).
 * 입력은 모두 실제 파서(parseChangeWorkbook)로 읽은 실제 모양: 학기 시간표 칸을 채운 주간 수업변경 시간표(학교 전체 그 주 누적 블록),
 * 보강수업 현황(결강 선생님 한 분에 파일 하나). 화면과 같은 인자로 계획을 세워 가짜 목록에 그대로 적용(쓰기·예약 목록 읽기는 34회차와 같음,
 * 글·색만 바뀜).
 *  (가) 담임 선생님이 자기 반에 들어가는 교환을 처음부터 끄면 같은 판을 다시 올려도 근거 없음(파랑). 대조: 앞 판에서 켜서 자기 알림을 받은 분은 노랑
 *  (나) 34회차에 넣은 '수업을 받는 분' 조건(지난날 줄은 수업을 받는 줄만, 덜어 내기 첫날 기준, 선택과목 블록으로 바뀐 줄, 끈 담임 반은 들어오는
 *       줄만, 결강 본인 줄은 받음 아님)을 실제 주간 판·보강 판으로 묶음: 앞서 안내받은 분은 노랑 그대로, 블록으로 바뀐 교환은 파랑
 */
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
  sendConfirmText,
  planConfirmCounts,
  goneSourceReminders,
  staleReminders,
  todayTooLate
} from '../services/classChange';
import { tellWarns, toQueued } from '../services/remindQueue';
import { noticeLines, htmlToText } from '../services/today';
import { IScheduleGrid } from '../services/schedule';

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
const WED_1500 = at(WED, '15:00');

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
const MAIL: { [name: string]: string } = { 선생A: 'a@x', 선생B: 'b@x', 선생C: 'c@x', 선생D: 'd@x', 선생E: 'e@x', 담임J: 'j@x', 담임K: 'k@x', 오미순: 'o@x' };
type HrOf = (g: number, c: number) => string | undefined;
/** 1학년 2반 담임J, 4반 담임K */
const HR: HrOf = (g, c) => (g !== 1 ? undefined : c === 2 ? '담임J' : c === 4 ? '담임K' : undefined);
/** 1학년 4반 담임이 교과 선생님인 선생A(담임이 자기 반 수업을 가져오는 교환) */
const HR_A: HrOf = (g, c) => (g !== 1 ? undefined : c === 2 ? '담임J' : c === 4 ? '선생A' : undefined);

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


// ---------------------------------------------------------------- (가) 담임이 자기 반에 들어가는 교환을 처음부터 끔

describe('(가) 담임 선생님이 자기 반에 들어가는 교환을 처음부터 끄면 다시 올려도 앞서 안내된 분이 아님(파랑)', () => {
  /** 목 3교시 선생A 1학년 2반 국어 → 선생D가 과학으로 들어감, 목 1교시 선생D 1학년 4반 과학 → 선생A가 자기 반(4반)에 국어로 들어감 */
  const ha = { 선생A: { 3: { 3: '', 1: '104 국어' } }, 선생D: { 3: { 3: '102 과학', 1: '' } } };

  it('HA: 선생A·선생D 처음부터 끔 — 같은 판을 그대로 다시 올림 → 두 분 모두 파랑 한 줄, 쓰기 그대로', () => {
    const l = new FakeList(HR_A);
    const mon = l.upload(book(ha, MON_1500), MON_1500, { off: ['선생A', '선생D'] });
    // 4반 '들어옴' 줄은 선생A 자기 담임 알림에 들어갈 줄이고, 선생A는 꺼져 목록에는 담임J 알림만 있음
    const a = buildNotices(book(ha, MON_1500).changes, HR_A).find((n) => n.name === '선생A')!;
    expect(a.roles).toContain('homeroom');
    expect(a.byDate[THU]).toContain('1학년 4반 1교시 · 선생A 선생님 국어 들어옴');
    expect(tellWarns(mon.result)).toBe(false);
    expect(l.on(THU)).toEqual([k('담임J', THU)]);
    expect(l.lines(MAIL.담임J, THU).join('\n')).toContain('선생A 선생님 국어 빠짐');
    const u = l.upload(book(ha, WED_1500), WED_1500, { off: ['선생A', '선생D'] });
    expect(tags(u)).toEqual([`${k('선생A', THU)}|added`, `${k('선생D', THU)}|added`]);
    expect(offLines(u.confirm)).toEqual([`• 받는 사람에서 끈 선생님 2명(12/10 선생A, 12/10 선생D)${ADDED}`]);
    expect(u.confirm).not.toContain('앞서 이 앱으로');
    expect(tellWarns(u.result)).toBe(false);
    expect(u.plan.add).toEqual([]);
    expect(u.plan.update).toEqual([]);
    expect(u.plan.remove).toEqual([]);
    expect(l.flow(THU)).toEqual([k('담임J', THU)]);
  });

  it('HA2: 선생A만 처음부터 끔(선생D 켬) — 같은 판 다시 → 선생A 파랑', () => {
    const l = new FakeList(HR_A);
    l.upload(book(ha, MON_1500), MON_1500, { off: ['선생A'] });
    expect(l.on(THU)).toEqual([k('선생D', THU), k('담임J', THU)].sort());
    const u = l.upload(book(ha, WED_1500), WED_1500, { off: ['선생A'] });
    expect(tags(u)).toEqual([`${k('선생A', THU)}|added`]);
    expect(offLines(u.confirm)).toEqual([`• 받는 사람에서 끈 선생님 1명(12/10 선생A)${ADDED}`]);
    expect(tellWarns(u.result)).toBe(false);
    expect(u.plan.add).toEqual([]);
    expect(u.plan.remove).toEqual([]);
  });

  it('대조: 월에 모두 켜서 선생A가 자기 담임 알림(목)을 받은 뒤, 수 누적 판(금 4반에 선생E 빠짐 더함)에서 선생A·선생D를 끔 → 선생A 노랑', () => {
    const l = new FakeList(HR_A);
    l.upload(book(ha, MON_1500), MON_1500);
    expect(l.lines(MAIL.선생A, THU).join('\n')).toContain('1학년 4반 1교시 · 선생A 선생님 국어 들어옴');
    const u = l.upload(book({ ...ha, 선생E: { 4: { 5: '' } } }, WED_1500), WED_1500, { off: ['선생A', '선생D'] });
    expect(tags(u)).toEqual([`${k('선생A', FRI)}|told`]);
    expect(offLines(u.confirm)[0]).toContain(TOLD);
    expect(tellWarns(u.result)).toBe(true);
  });
});

// ---------------------------------------------------------------- (나) 34회차 '수업을 받는 분' 조건 묶기

describe('(나) 수업을 받는 줄이 목록에 남을 수 없는 경우만 넓힘: 앞서 안내받은 분은 노랑 그대로, 블록으로 바뀐 교환은 파랑', () => {
  it('S3: 교환 줄이 선택과목 블록으로 바뀜(금 2교시 104 국어 → 2 B_국어), 선생A·선생D 처음부터 끔, 같은 판 다시 → 파랑', () => {
    const l = new FakeList();
    const el = { 선생A: { 3: { 3: '' }, 4: { 2: '2 B_국어' } }, 선생D: { 3: { 3: '102 과학' }, 4: { 2: '104 과학' } } };
    const a = buildNotices(book(el, MON_1500).changes, HR).find((n) => n.name === '선생A')!;
    expect(a.byDate[FRI]).toEqual(['2교시 · 104 국어 → 2 B_국어']);
    l.upload(book(el, MON_1500), MON_1500, { off: ['선생A', '선생D'] });
    const u = l.upload(book(el, WED_1500), WED_1500, { off: ['선생A', '선생D'] });
    expect(tags(u)).toEqual([`${k('선생A', THU)}|added`, `${k('선생A', FRI)}|added`, `${k('선생D', THU)}|added`].sort());
    expect(u.confirm).not.toContain('앞서 이 앱으로');
    expect(tellWarns(u.result)).toBe(false);
  });

  it('S4: 앞 판(월 1교시·목 3교시 빠짐)으로 채팅을 받은 선생A가 수 누적 판에서 금 갚기를 맡음, 선생A만 끔 → 노랑(지난날 빠짐 줄은 수업을 받는 줄이 아님)', () => {
    const l = new FakeList();
    const v1 = { 선생A: { 0: { 1: '' }, 3: { 3: '' } }, 선생D: { 0: { 1: '102 과학' }, 3: { 3: '102 국어' } } };
    const v2 = { 선생A: { 0: { 1: '' }, 3: { 3: '' }, 4: { 4: '102 과학' } }, 선생D: { 0: { 1: '102 과학' }, 3: { 3: '102 국어' }, 4: { 2: '' } } };
    l.upload(book(v1, MON_0900), MON_0900);
    const u = l.upload(book(v2, WED_1500), WED_1500, { off: ['선생A'] });
    const a = buildNotices(book(v2, WED_1500).changes, HR).find((n) => n.name === '선생A')!;
    expect(a.byDate[MON]).toEqual(['1교시 · 102 국어 수업 빠짐']);
    expect(tags(u)).toEqual([`${k('선생A', THU)}|told`, `${k('선생A', FRI)}|told`]);
    expect(offLines(u.confirm)[0]).toContain(TOLD);
    expect(tellWarns(u.result)).toBe(true);
  });

  it('S7: 앞 판 빠짐만이던 선생A의 갚기(목)가 덜어 내기 마지막 날(금, 다른 분 변경)보다 앞섬, 선생A만 끔 → 노랑(지난날 기준은 덜어 내기 첫날)', () => {
    const l = new FakeList();
    const v1 = { 선생A: { 3: { 3: '' } }, 선생D: { 3: { 3: '102 국어' } } };
    const v2 = { 선생A: { 3: { 3: '', 4: '102 과학' } }, 선생D: { 3: { 3: '102 국어', 1: '' } }, 선생E: { 4: { 5: '' } } };
    l.upload(book(v1, MON_0900), MON_0900);
    const u = l.upload(book(v2, WED_1500), WED_1500, { off: ['선생A'] });
    expect(u.args[3]).toEqual([WED, THU, FRI]);
    expect(tags(u)).toEqual([`${k('선생A', THU)}|told`]);
    expect(offLines(u.confirm)[0]).toContain(TOLD);
    expect(tellWarns(u.result)).toBe(true);
  });

  it('S7b: 앞 판 빠짐만이던 선생A의 갚기가 덜어 내기 첫날(오늘 수, 7:30 뒤)에 있음, 선생A만 끔 → 노랑(첫날은 지난날이 아님: 오늘 간 담임 알림은 목록에 남음)', () => {
    const l = new FakeList();
    const v1 = { 선생A: { 3: { 3: '' } }, 선생D: { 3: { 3: '102 국어' } } };
    const v2 = { 선생A: { 2: { 4: '102 과학' }, 3: { 3: '' } }, 선생D: { 3: { 3: '102 국어' } } };
    l.upload(book(v1, MON_0900), MON_0900);
    const u = l.upload(book(v2, WED_1500), WED_1500, { off: ['선생A'] });
    expect(u.args[3][0]).toBe(WED);
    expect(tags(u)).toEqual([`${k('선생A', WED)}|told`, `${k('선생A', THU)}|told`]);
    expect(offLines(u.confirm)[0]).toContain(TOLD);
    expect(tellWarns(u.result)).toBe(true);
  });

  it('S8: 앞 판 빠짐만이던 선생A(담임J 켬, 채팅 받음)에게 처음부터 끈 담임K 반의 빠짐과 갚기가 더해짐, 선생A·담임K 끔 → 선생A 노랑(끈 담임 반의 빠짐 줄은 수업을 받는 줄이 아님)', () => {
    const l = new FakeList();
    const v1 = { 선생A: { 3: { 3: '' } }, 선생D: { 3: { 3: '102 국어' } } };
    const v2 = { 선생A: { 3: { 3: '' }, 4: { 2: '', 4: '102 과학' } }, 선생D: { 3: { 3: '102 국어' }, 4: { 2: '104 국어' } } };
    l.upload(book(v1, MON_0900), MON_0900, { off: ['담임K'] });
    const u = l.upload(book(v2, WED_1500), WED_1500, { off: ['선생A', '담임K'] });
    expect(tags(u)).toEqual([`${k('선생A', THU)}|told`, `${k('선생A', FRI)}|told`, `${k('담임K', FRI)}|added`].sort());
    expect(offLines(u.confirm)[0]).toContain('(12/10·12/11 선생A)' + TOLD);
    expect(tellWarns(u.result)).toBe(true);
  });

  it('SW3: 앞 판 빠짐만이던 선생A(채팅 받음)가 앞 판과 상관없던 4반(담임K 켬, 앞 판 알림 없음)에서 갚기를 맡음, 선생A만 끔 → 노랑', () => {
    const l = new FakeList();
    const v1 = { 선생A: { 3: { 3: '' } }, 선생D: { 3: { 3: '102 국어' } } };
    const v2 = { 선생A: { 3: { 3: '' }, 4: { 6: '104 국어' } }, 선생C: { 4: { 6: '' } }, 선생D: { 3: { 3: '102 국어' } } };
    l.upload(book(v1, MON_0900), MON_0900);
    expect(l.rows.some((r) => r.fields.ToEmail === MAIL.담임K)).toBe(false);
    const u = l.upload(book(v2, WED_1500), WED_1500, { off: ['선생A'] });
    expect(u.plan.add.map((a) => `${a.email}|${a.date}`)).toContain(k('담임K', FRI));
    expect(tags(u)).toEqual([`${k('선생A', THU)}|told`, `${k('선생A', FRI)}|told`]);
    expect(tellWarns(u.result)).toBe(true);
  });

  it('CV: 결강 본인(오미순, 채팅 받음)의 지난날 줄(화 수업 → 선생C 선생님이 보강)은 수업을 받는 줄이 아님 — 고친 판에 목 보강 줄이 더해지고 오미순만 끔 → 노랑', () => {
    const l = new FakeList();
    const c1 = cover('오미순', [['12.08', '3', '102', '국어', '선생C'], ['12.10', '3', '102', '국어', '선생C']], MON_1000);
    l.upload(c1, MON_1000);
    expect(l.lines(MAIL.담임J, THU)).toEqual(['1학년 2반 3교시 · 오미순 선생님 → 선생C 선생님 보강']);
    const c2 = cover('오미순', [['12.08', '3', '102', '국어', '선생C'], ['12.10', '3', '102', '국어', '선생C'], ['12.10', '5', '102', '국어', '선생B']], WED_1500);
    const o = buildNotices(c2.changes, HR).find((n) => n.name === '오미순')!;
    expect(o.byDate[TUE]).toEqual(['3교시 · 1학년 2반 수업 → 선생C 선생님이 보강']);
    const u = l.upload(c2, WED_1500, { off: ['오미순'] });
    expect(tags(u)).toEqual([`${k('오미순', THU)}|told`]);
    expect(offLines(u.confirm)[0]).toContain('(12/10 오미순)');
    expect(tellWarns(u.result)).toBe(true);
  });
});
