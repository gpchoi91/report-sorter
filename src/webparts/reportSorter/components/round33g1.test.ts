/**
 * 33회차 g1 시험(수업 변경 당일 알림: 받는 사람에서 끈 선생님을 '앞서 이 앱으로 안내된 분'(told)으로 볼 근거. 실제 학교 시스템에는 보내지
 * 않는다. 이름·메일은 지어낸 값).
 * 입력은 모두 실제 파서(parseChangeWorkbook)로 읽은 실제 모양: 학기 시간표 칸을 채운 주간 수업변경 시간표(학교 전체 그 주 누적 블록),
 * 보강수업 현황(결강 선생님 한 분에 파일 하나). 화면과 같은 인자로 계획을 세워 가짜 목록에 그대로 적용(쓰기·예약 목록 읽기는 32회차와 같음,
 * 글·색만 바뀜). 근거 출처는 날짜를 떼고 견줌: 보강은 같은 결강 선생님이면 날짜와 상관없이(이번 엑셀 날짜 앞뒤 14일 안, 아직 안 간 알림),
 * 수업변경 주간 판은 같은 주의 같은 선생님. 다른 분 알림 속 그분 이름 줄은 그분이 수업을 받는 줄이 하나도 없을 때만 근거
 *  (가) 같은 결강 파일의 고친 판에서 결강 날이 옮겨져도, 앞 판으로 안내받고 끈 분(보강 선생님·담임·결강 본인)은 앞서 안내된 분(노랑)
 *  (나) 처음부터 일부러 끈 바뀐 선생님(앱이 그분께 보낸 것 없음)은 같은 주 판을 다시 올려도 근거 없음(파랑), 교환 둘 다 끔도 파랑
 *  (다) 32회차 장면 그대로: 다른 결강 파일·다른 주 판·다른 출처만이면 파랑, 앞 판 빠짐만이던 분이 새 수업을 맡으면 노랑
 *  (라) 흐름이 멈춘 알림과 같은 날 다른 출처 새 알림만 있는 끈 분도 알림 없는 날 줄이 나옴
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
  dateLabel,
  goneSourceReminders,
  goneSourceRemindText,
  parseChangeWorkbook,
  planConfirmCounts,
  planReminders,
  protectedGoneReminders,
  protectGoneLines,
  protectGoneLinkAt,
  remindKey,
  remindResultText,
  sendConfirmText,
  staleReminders,
  todayTooLate
} from '../services/classChange';
import { pruneFailText, sentTodayFail, tellWarns, toQueued } from '../services/remindQueue';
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

/** 학기 시간표 칸: 이름 → 요일(0=월) → 교시 → 칸 */
type Slots = { [name: string]: { [day: number]: { [p: number]: string } } };
const SEM: Slots = {
  선생A: { 0: { 1: '102 국어' }, 3: { 3: '102 국어' }, 4: { 2: '104 국어', 4: '104 국어' } },
  선생B: { 3: { 5: '102 수학' }, 4: { 3: '102 수학' } },
  선생C: { 3: { 6: '104 영어' } },
  선생D: { 3: { 1: '103 과학' }, 4: { 2: '102 과학' } },
  선생E: { 0: { 2: '104 체육' }, 4: { 5: '104 체육' } }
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
/** 1학년 2반 담임J, 4반 담임K, 3반은 교과 선생님인 선생C가 담임(담임 묶음에 들기도 하고 자기 수업이 바뀌기도 함) */
const hr = (g: number, c: number): string | undefined => (g !== 1 ? undefined : c === 2 ? '담임J' : c === 3 ? '선생C' : c === 4 ? '담임K' : undefined);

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
const MON_1500 = at('2026-12-07', '15:00');
const TUE_1500 = at('2026-12-08', '15:00');
const THU_0710 = at(THU, '07:10');

/** 실제 파서로 읽은 보강수업 현황(결강 선생님 한 분에 파일 하나). rows = [날짜, 교시, 학반, 과목, 보강수업선생님] */
const cover = (absent: string, rows: string[][], on: Date): IChangeSet => {
  const r = parseChangeWorkbook([{ name: '보강', rows: [[`${absent}T 보강수업 현황`], ['날짜', '교시', '학반', '과목', '보강수업선생님'], ...rows] }], BASE, on);
  if (r.format !== 'cover') throw new Error('보강수업 현황으로 읽지 못함');
  return r;
};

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
}
const k = (who: string, d: string): string => `${mail[who]}|${d}`;
const ids = (list: { email: string; date: string }[]): string[] => list.map((x) => `${x.email}|${x.date}`).sort();

/** 끈 분 줄만(화면은 '• ' 줄마다) */
const offLines = (confirm: string): string[] => confirm.split('\n').filter((t) => t.indexOf('• 받는 사람에서 끈 선생님') === 0);
const tags = (u: IUpload): string[] =>
  u.protectGone.map((x) => `${x.email}|${x.date}|${x.added ? (x.told ? 'told' : 'added') : x.changed ? 'changed' : 'gone'}`).sort();

const NEXT_MON = '2026-12-14';
const NEXT_WEEK = ['월(14)', '화(15)', '수(16)', '목(17)', '금(18)'];
/** 학교 방침으로 늘 끄는 담임 묶음(담임만인 분) */
const HR_OFF = ['담임J', '담임K'];
/** '켜고 보내면' 끝 문장 */
const ON = '직접 하는 대신 받는 사람에서 켜고 보내면 그분 알림을 이번 엑셀대로 맞춥니다(그분께 채팅도 갑니다).';
/** 근거 없는 알림 없는 날 줄(이름 괄호 뒤) */
const ADDED = '은 이번 엑셀의 수업 변경을 채팅으로도 당일 알림으로도 받지 않습니다. 앞서 채팅으로 수업 변경을 안내한 분이면 바뀐 내용을 그분께 직접 알려 주세요.';
/** 앞서 안내된 분 줄(이름 괄호 뒤) */
const TOLD = '은 앞서 이 앱으로 수업 변경이 안내된 분인데, 적힌 날의 이번 엑셀 수업 변경은 채팅으로도 당일 알림으로도 받지 않습니다. 그분께 직접 알려 주세요.';

/** 화: 12/8 */
const TUE = '2026-12-08';
/** 수: 12/9 */
const WED = '2026-12-09';

// ---------------------------------------------------------------- (가) 같은 결강 파일 고친 판에서 결강 날이 옮겨짐

/** 결강 선생님 본인도 선생님 명단에 있는 분(메일 있음). 결강 본인은 원래 선생님만이라 당일 알림이 없고 채팅만 받음 */
mail.아자차 = 'o@x';

describe('(가) 같은 결강 파일의 고친 판에서 결강 날이 옮겨져도 앞 판으로 안내받고 끈 분은 앞서 안내된 분(노랑)', () => {
  /** 아자차 선생님 결강 보강 파일: 3교시 1학년 2반 국어를 선생C가 보강. 날짜만 바꿔 씀 */
  const v = (day: string, on: Date): IChangeSet => cover('아자차', [[day, '3', '102', '국어', '선생C']], on);

  it('목 → 금으로 옮긴 고친 판, 월에 안내한 보강 선생님·담임·결강 본인을 끔 → 세 분 모두 노랑 앞줄, 링크 없음. 쓰기 그대로(목 알림은 이 엑셀에 없는 날로 남고 금에는 없음)', () => {
    const l = new FakeList();
    l.upload(v('12.10', MON_0900), MON_0900);
    expect(l.on(THU)).toEqual([k('선생C', THU), k('담임J', THU)].sort());
    const v2 = v('12.11', TUE_1500);
    // 목 줄이 이번 판에 하나도 없어도(목은 이번 엑셀 날짜가 아님) 같은 결강 선생님의 목 알림이 근거. 결강 본인은 보강 선생님 알림 속 이름 줄이 근거
    expect(coveredDates(v2.changes, v2.weeks)).toEqual([FRI]);
    const u = l.upload(v2, TUE_1500, { off: ['선생C', '담임J', '아자차'] });
    expect(tags(u)).toEqual([`${k('선생C', FRI)}|told`, `${k('아자차', FRI)}|told`, `${k('담임J', FRI)}|told`].sort());
    const mine = offLines(u.confirm);
    expect(mine.length).toBe(1);
    expect(mine[0]).toContain(TOLD);
    ['12/11 선생C', '12/11 아자차', '12/11 담임J'].forEach((x) => expect(mine[0]).toContain(x));
    expect(u.confirm).not.toContain('앞서 채팅으로 수업 변경을 안내한 분이면');
    expect(tellWarns(u.result)).toBe(true);
    expect(protectGoneLinkAt(protectGoneLines(u.protectGone, false))).toBe(-1);
    // 쓰기 그대로: 끈 분 알림은 건드리지 않고, 목 알림은 '이 엑셀에 없는 날' 줄로
    expect(u.plan.add).toEqual([]);
    expect(u.plan.update).toEqual([]);
    expect(u.plan.remove).toEqual([]);
    expect(ids(u.stale)).toEqual([k('선생C', THU), k('담임J', THU)].sort());
    expect(l.flow(THU)).toEqual([k('선생C', THU), k('담임J', THU)].sort());
    expect(l.flow(FRI)).toEqual([]);
  });

  it('수 → 목으로 바로잡은 고친 판, 담임만 끔 → 담임J 노랑 앞줄(켠 보강 선생님은 목 알림이 새로 걸림)', () => {
    const l = new FakeList();
    l.upload(v('12.09', at('2026-12-07', '10:00')), at('2026-12-07', '10:00'));
    expect(l.on(WED)).toEqual([k('선생C', WED), k('담임J', WED)].sort());
    const u = l.upload(v('12.10', TUE_1500), TUE_1500, { off: ['담임J'] });
    expect(tags(u)).toEqual([`${k('담임J', THU)}|told`]);
    expect(offLines(u.confirm)).toEqual([`• 받는 사람에서 끈 선생님 1명(12/10 담임J)${TOLD} ${ON}`]);
    expect(tellWarns(u.result)).toBe(true);
    expect(ids(u.plan.add)).toEqual([k('선생C', THU)]);
    expect(l.flow(THU)).toEqual([k('선생C', THU)]);
  });

  it('대조: 다른 결강 파일로만 목 알림이 걸린 분을 새 결강 파일(금)에서 끔 → 근거 없음(파랑)', () => {
    const l = new FakeList();
    l.upload(cover('타파하', [['12.10', '3', '102', '국어', '선생C']], MON_0900), MON_0900);
    const u = l.upload(v('12.11', TUE_1500), TUE_1500, { off: ['선생C', '담임J'] });
    expect(tags(u)).toEqual([`${k('선생C', FRI)}|added`, `${k('담임J', FRI)}|added`].sort());
    expect(offLines(u.confirm)).toEqual([`• 받는 사람에서 끈 선생님 2명(12/11 담임J, 12/11 선생C)${ADDED}`]);
    expect(tellWarns(u.result)).toBe(false);
  });

  it('대조: 옮긴 날이 앞 판 날에서 14일 넘게 떨어지면(이 엑셀에 없는 날 알림과 같은 범위 밖) 근거로 보지 않음(파랑)', () => {
    const l = new FakeList();
    l.upload(v('12.10', MON_0900), MON_0900);
    const u = l.upload(v('12.28', TUE_1500), TUE_1500, { off: ['선생C', '담임J'] });
    expect(tags(u)).toEqual([`${k('선생C', '2026-12-28')}|added`, `${k('담임J', '2026-12-28')}|added`].sort());
    expect(tellWarns(u.result)).toBe(false);
  });

  it('근거 알림(옮겨지기 전 날)이 흐름이 멈춘 것이거나 이미 간 것이면 근거로 치지 않음', () => {
    const l = new FakeList();
    l.upload(v('12.10', MON_0900), MON_0900);
    const set = v('12.11', TUE_1500);
    const protect = buildNotices(set.changes, hr)
      .filter((n) => n.name === '선생C')
      .map((n) => ({ notice: n, email: mail[n.name] }));
    const queued = toQueued(l.rows, TUE);
    const args = [changeSources(set.changes, set.weeks), coveredDates(set.changes, set.weeks).filter((d) => d >= TUE)] as const;
    expect(protectedGoneReminders(queued, protect, ...args).map((x) => !!x.told)).toEqual([true]);
    expect(protectedGoneReminders(queued.map((q) => ({ ...q, gaveUp: true })), protect, ...args).map((x) => !!x.told)).toEqual([false]);
    expect(protectedGoneReminders(queued.map((q) => ({ ...q, sent: true })), protect, ...args).map((x) => !!x.told)).toEqual([false]);
  });
});

// ---------------------------------------------------------------- (나) 처음부터 일부러 끈 바뀐 선생님

describe('(나) 처음부터 일부러 끈 바뀐 선생님은 같은 주 판을 다시 올려도 앞서 안내된 분이 아님(파랑)', () => {
  /** 월 판: 선생A 목 3교시 1학년 2반 국어 빠짐, 선생D가 들어옴(담임J 알림에 '선생D 선생님 국어 들어옴') */
  const v1 = { 선생A: { 3: { 3: '' } }, 선생D: { 3: { 3: '102 국어' } } };

  it('같은 판을 그대로 다시 올림(선생D 그대로 끔) → 두 번 모두 파랑 사실 줄, 쓰기 그대로', () => {
    const l = new FakeList();
    const mon = l.upload(book(v1, undefined, WEEK, MON_1500), MON_1500, { off: ['선생D'] });
    expect(tags(mon)).toEqual([`${k('선생D', THU)}|added`]);
    expect(l.rows.some((r) => r.fields.ToEmail === mail.선생D)).toBe(false);
    expect(l.lines(mail.담임J, THU).join('\n')).toContain('선생D 선생님 국어 들어옴');
    const wed = l.upload(book(v1), WED_1500, { off: ['선생D'] });
    expect(tags(wed)).toEqual([`${k('선생D', THU)}|added`]);
    expect(offLines(wed.confirm)).toEqual([`• 받는 사람에서 끈 선생님 1명(12/10 선생D)${ADDED}`]);
    expect(wed.confirm).not.toContain('앞서 이 앱으로');
    expect(tellWarns(wed.result)).toBe(false);
    expect(wed.plan.add).toEqual([]);
    expect(wed.plan.update).toEqual([]);
  });

  it('누적 판(선생D 금 5교시 1학년 4반도 맡음, 선생E 빠짐), 선생D 그대로 끔 → 파랑', () => {
    const l = new FakeList();
    l.upload(book(v1, undefined, WEEK, MON_1500), MON_1500, { off: ['선생D'] });
    const u = l.upload(book({ ...v1, 선생D: { 3: { 3: '102 국어' }, 4: { 5: '104 과학' } }, 선생E: { 4: { 5: '' } } }), WED_1500, { off: ['선생D'] });
    expect(tags(u)).toEqual([`${k('선생D', THU)}|added`, `${k('선생D', FRI)}|added`]);
    expect(offLines(u.confirm)).toEqual([`• 받는 사람에서 끈 선생님 1명(12/10·12/11 선생D)${ADDED}`]);
    expect(tellWarns(u.result)).toBe(false);
    expect(ids(u.plan.add)).toEqual([k('담임K', FRI)]);
  });

  it('교환(선생A 목 3교시 ↔ 선생D 금 2교시) 두 분 모두 처음부터 끔, 같은 판 다시 → 파랑(교환은 빠짐 줄도 함께 있어도)', () => {
    const l = new FakeList();
    const ex = { 선생A: { 3: { 3: '' }, 4: { 3: '102 과학' } }, 선생D: { 3: { 3: '102 국어' }, 4: { 2: '' } } };
    l.upload(book(ex, undefined, WEEK, MON_1500), MON_1500, { off: ['선생A', '선생D'] });
    const both = l.lines(mail.담임J, THU).concat(l.lines(mail.담임J, FRI)).join('\n');
    expect(both).toContain('선생A 선생님 국어 빠짐');
    expect(both).toContain('선생A 선생님 과학 들어옴');
    const u = l.upload(book(ex), WED_1500, { off: ['선생A', '선생D'] });
    expect(tags(u)).toEqual([`${k('선생A', THU)}|added`, `${k('선생A', FRI)}|added`, `${k('선생D', THU)}|added`, `${k('선생D', FRI)}|added`].sort());
    expect(u.confirm).not.toContain('앞서 이 앱으로');
    expect(tellWarns(u.result)).toBe(false);
  });

  it('같은 반 안에서 과목만 바뀐 줄(… 국어 → 과학)도 그분이 수업을 받는 줄이라 근거가 아님', () => {
    const l = new FakeList();
    // 선생D 목 1교시 1학년 3반(선생C 반) 과학을 같은 반 국어로
    const sw = { 선생D: { 3: { 1: '103 국어' } } };
    l.upload(book(sw, undefined, WEEK, MON_1500), MON_1500, { off: ['선생D'] });
    expect(l.lines(mail.선생C, THU).join('\n')).toContain('선생D 선생님 과학 → 국어');
    const u = l.upload(book(sw), WED_1500, { off: ['선생D'] });
    expect(tags(u)).toEqual([`${k('선생D', THU)}|added`]);
    expect(tellWarns(u.result)).toBe(false);
  });

  it('대조: 앞 판에서 켜서 자기 알림을 받은 바뀐 선생님이 누적 판에서 새 수업을 맡고 끔 → 노랑(자기 알림이 근거)', () => {
    const l = new FakeList();
    l.upload(book(v1, undefined, WEEK, MON_1500), MON_1500);
    expect(l.on(THU)).toContain(k('선생D', THU));
    const u = l.upload(book({ ...v1, 선생D: { 3: { 3: '102 국어' }, 4: { 5: '104 과학' } }, 선생E: { 4: { 5: '' } } }), WED_1500, { off: ['선생D'] });
    expect(tags(u)).toEqual([`${k('선생D', FRI)}|told`]);
    expect(tellWarns(u.result)).toBe(true);
  });
  it('대조: 앞 판에서 켜서 자기 알림을 받은 바뀐 선생님이 고친 판에서 원래 선생님만(금 빠짐)이 되고 끔 → 노랑(담임 알림에 그분 들어옴 줄이 있어도 자기 알림이 근거)', () => {
    const l = new FakeList();
    l.upload(book(v1, undefined, WEEK, MON_1500), MON_1500);
    expect(l.on(THU)).toEqual([k('선생D', THU), k('담임J', THU)].sort());
    // 수 고친 판: 목 교환은 없던 일로, 대신 선생D 금 2교시 1학년 2반 과학 빠짐(선생D는 원래 선생님만)
    const u = l.upload(book({ 선생D: { 4: { 2: '' } } }), WED_1500, { off: ['선생D'] });
    expect(u.protectGone.filter((x) => x.date === FRI).map((x) => `${x.email}|${!!x.added}|${!!x.told}|${!!x.chatOnly}`)).toEqual([`${mail.선생D}|true|true|true`]);
    expect(tellWarns(u.result)).toBe(true);
  });
});

// ---------------------------------------------------------------- (다) 32회차 장면 그대로

describe('(다) 32회차 장면 그대로: 다른 결강 파일·다른 주 판·다른 출처만이면 파랑, 앞 판 빠짐만이던 분이 새 수업을 맡으면 노랑', () => {
  it('HR1: 다른 결강 파일로 목 보강 알림이 걸린 담임J를 다른 결강 파일에서 끔 → 파랑', () => {
    const l = new FakeList();
    l.upload(cover('타파하', [['12.10', '3', '104', '국어', '담임J']], MON_0900), MON_0900, { off: ['담임K'] });
    const u = l.upload(cover('자차카', [['12.11', '6', '102', '영어', '선생B']], TUE_1500), TUE_1500, { off: ['담임J'] });
    expect(tags(u)).toEqual([`${k('담임J', FRI)}|added`]);
    expect(tellWarns(u.result)).toBe(false);
  });

  it('b1: 보강 파일 알림이 있는 담임J, 수업변경 주간 판을 담임 묶음 끄고 두 번 → 두 번 모두 파랑', () => {
    const l = new FakeList();
    l.upload(cover('타파하', [['12.10', '3', '104', '국어', '담임J']], MON_0900), MON_0900, { off: ['담임K'] });
    const v = (on: Date): IChangeSet => book({ 선생B: { 4: { 3: '', 7: '102 수학' } }, 선생C: { 3: { 6: '', 7: '104 영어' } } }, undefined, WEEK, on);
    [MON_1500, TUE_1500].forEach((on) => {
      const u = l.upload(v(on), on, { off: HR_OFF });
      expect(tags(u)).toEqual([`${k('담임J', FRI)}|added`, `${k('담임K', THU)}|added`].sort());
      expect(tellWarns(u.result)).toBe(false);
    });
  });

  it('b2: 같은 날 다른 결강 파일 보강 알림이 있는 담임J, 주간 판에서 끔 → 알림 없는 날 파랑 줄', () => {
    const l = new FakeList();
    l.upload(cover('타파하', [['12.11', '4', '104', '국어', '담임J']], MON_0900), MON_0900, { off: ['담임K'] });
    const u = l.upload(book({ 선생B: { 4: { 3: '', 7: '102 수학' } } }, undefined, WEEK, MON_1500), MON_1500, { off: HR_OFF });
    expect(tags(u)).toEqual([`${k('담임J', FRI)}|added`]);
    expect(tellWarns(u.result)).toBe(false);
  });

  it('n1: 이번 주 판 알림만 있는 선생C를 다음 주 판에서 끔 → 파랑(같은 주가 아님)', () => {
    const l = new FakeList();
    l.upload(book({ 선생C: { 3: { 6: '', 7: '104 영어' } } }, undefined, WEEK, MON_1500), MON_1500, { off: HR_OFF });
    const u = l.upload(book({ 선생D: { 0: { 1: '103 과학' } } }, undefined, NEXT_WEEK, THU_0710), THU_0710, { off: [...HR_OFF, '선생C'] });
    expect(tags(u)).toEqual([`${k('선생C', NEXT_MON)}|added`]);
    expect(tellWarns(u.result)).toBe(false);
  });

  const v1 = { 선생A: { 3: { 3: '' } }, 선생D: { 3: { 3: '102 국어' } } };
  const v2 = { 선생A: { 3: { 3: '' }, 4: { 3: '102 과학' } }, 선생D: { 3: { 3: '102 국어' }, 4: { 2: '' } } };

  it('SW2: 앞 판 빠짐만이던 선생A가 갚기로 새 수업을 맡음, 선생A만 끔 → 노랑', () => {
    const l = new FakeList();
    l.upload(book(v1, undefined, WEEK, MON_1500), MON_1500);
    const u = l.upload(book(v2), WED_1500, { off: ['선생A'] });
    expect(tags(u)).toEqual([`${k('선생A', THU)}|told`, `${k('선생A', FRI)}|told`]);
    expect(offLines(u.confirm)).toEqual([`• 받는 사람에서 끈 선생님 1명(12/10·12/11 선생A)${TOLD} ${ON}`]);
    expect(tellWarns(u.result)).toBe(true);
  });

  it('o1: 같은 교환에서 월요일에 안내한 선생A·선생D·담임J를 모두 끔 → 한 노랑 앞줄', () => {
    const l = new FakeList();
    l.upload(book(v1, undefined, WEEK, MON_1500), MON_1500);
    const u = l.upload(book(v2), WED_1500, { off: ['선생A', '선생D', '담임J'] });
    expect(tags(u)).toEqual([`${k('선생A', THU)}|told`, `${k('선생A', FRI)}|told`, `${k('선생D', FRI)}|told`, `${k('담임J', FRI)}|told`].sort());
    expect(offLines(u.confirm).length).toBe(1);
    expect(tellWarns(u.result)).toBe(true);
  });

  it('TR: 출장 뒤 보강 — 월 판 빠짐만이던 선생A가 선생E 금 5교시를 맡음, 선생A 끔 → 노랑, 금 7:30에 선생A 알림 없음', () => {
    const l = new FakeList();
    const t1 = { 선생A: { 3: { 3: '' } }, 선생B: { 3: { 3: '102 국어' } } };
    l.upload(book(t1, undefined, WEEK, MON_1500), MON_1500);
    const u = l.upload(book({ ...t1, 선생A: { 3: { 3: '' }, 4: { 5: '104 체육' } }, 선생E: { 4: { 5: '' } } }), WED_1500, { off: ['선생A'] });
    expect(tags(u)).toEqual([`${k('선생A', THU)}|told`, `${k('선생A', FRI)}|told`]);
    expect(tellWarns(u.result)).toBe(true);
    expect(l.flow(FRI)).not.toContain(k('선생A', FRI));
  });
});

// ---------------------------------------------------------------- (라) 흐름이 멈춘 알림 + 같은 날 다른 출처 새 알림

describe('(라) 흐름이 멈춘 알림과 같은 날 다른 출처 새 알림만 있는 끈 분', () => {
  it('멈춘 알림(이번 출처 줄)은 그날 알림으로 치지 않아 알림 없는 날 파랑 줄이 나옴, 쓰기 그대로', () => {
    const l = new FakeList();
    // 월: 아자차 결강 파일(목 3교시 1학년 2반 → 선생C) 모두 켬 → 담임J 목 알림. 흐름이 3번 실패해 멈춤
    l.upload(cover('아자차', [['12.10', '3', '102', '국어', '선생C']], MON_0900), MON_0900);
    const stuck = l.rows.find((r) => r.fields.ToEmail === mail.담임J && r.fields.NotifyDate === THU)!;
    Object.assign(stuck.fields, { Sent: true, SendError: '보내지 못함', Tries: 3 });
    // 화: 타파하 결강 파일(목 5교시 1학년 2반 → 선생B) 모두 켬 → 멈춘 알림과 합치지 않고 담임J 목 알림을 새로 걺
    const tue = l.upload(cover('타파하', [['12.10', '5', '102', '수학', '선생B']], TUE_1500), TUE_1500);
    expect(ids(tue.plan.add)).toEqual([k('선생B', THU), k('담임J', THU)].sort());
    expect(l.rows.filter((r) => r.fields.ToEmail === mail.담임J && r.fields.NotifyDate === THU).length).toBe(2);
    // 수: 아자차 결강 고친 판(목 4교시로), 담임J 끔
    const u = l.upload(cover('아자차', [['12.10', '4', '102', '국어', '선생C']], WED_1500), WED_1500, { off: ['담임J'] });
    expect(tags(u)).toEqual([`${k('담임J', THU)}|added`]);
    expect(offLines(u.confirm)).toEqual([`• 받는 사람에서 끈 선생님 1명(12/10 담임J)${ADDED}`]);
    expect(tellWarns(u.result)).toBe(false);
    expect(u.plan.update.map((x) => x.id)).not.toContain(stuck.id);
  });
});

describe('소스: 쓰기·예약 목록 읽기는 그대로', () => {
  it('근거 판단은 이미 읽은 목록만 씀(protectedGoneReminders 안에서 새로 읽지 않음), 버전 그대로', () => {
    const svc = readSrc('services/classChange.ts');
    const body = svc.slice(svc.indexOf('export function protectedGoneReminders('), svc.indexOf('const NO_REMIND'));
    expect(body).not.toMatch(/graph|fetch\(|await /);
    expect(JSON.parse(readSrc('../../../package.json')).version).toBe('2.4.13');
  });
});
