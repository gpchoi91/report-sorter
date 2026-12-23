/**
 * 32회차 g1 시험(수업 변경 당일 알림: 받는 사람에서 끈 선생님을 '앞서 이 앱으로 안내된 분'(told)으로 볼 근거. 실제 학교 시스템에는 보내지
 * 않는다. 이름·메일은 지어낸 값).
 * 입력은 모두 실제 파서(parseChangeWorkbook)로 읽은 실제 모양: 학기 시간표 칸을 채운 주간 수업변경 시간표(학교 전체 그 주 누적 블록),
 * 보강수업 현황(결강 선생님 한 분에 파일 하나). 화면과 같은 인자로 계획을 세워 가짜 목록에 그대로 적용(쓰기·예약 목록 읽기는 31회차와 같음,
 * 글·색만 바뀜). 근거 = 이번 엑셀 날짜·출처의 줄이 그분 알림에 있거나, 그분 이름이 출처인 줄이 어느 알림에 있음(역할과 상관없이 같은 식)
 *  (가) 다른 결강 파일·다른 주 판으로만 알림이 걸린 일부러 끈 담임은 근거가 아님(파랑), 그날 알림이 이번 엑셀과 상관없으면 '알림 없는 날'로
 *  (나) 앞 판에서 원래 선생님만(빠짐)으로 안내받은 분이 누적 판에서 새 수업을 맡으면 근거가 있음(노랑 앞줄)
 *  (다) 알림 없는 날 줄만 있으면 '예약된 당일 알림 보기'를 붙이지 않음, 원래 선생님만인 분뿐이면 '켜고 보내면 채팅이 갑니다'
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
const THU_1500 = at(THU, '15:00');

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
/** '켜고 보내면' 끝 문장 두 가지 */
const ON = '직접 하는 대신 받는 사람에서 켜고 보내면 그분 알림을 이번 엑셀대로 맞춥니다(그분께 채팅도 갑니다).';
const ON_CHAT = '직접 하는 대신 받는 사람에서 켜고 보내면 그분께 이번 엑셀대로 채팅이 갑니다.';
/** 근거 없는 알림 없는 날 줄(이름 괄호 뒤) */
const ADDED = '은 이번 엑셀의 수업 변경을 채팅으로도 당일 알림으로도 받지 않습니다. 앞서 채팅으로 수업 변경을 안내한 분이면 바뀐 내용을 그분께 직접 알려 주세요.';
/** 앞서 안내된 분 줄(이름 괄호 뒤) */
const TOLD = '은 앞서 이 앱으로 수업 변경이 안내된 분인데, 적힌 날의 이번 엑셀 수업 변경은 채팅으로도 당일 알림으로도 받지 않습니다. 그분께 직접 알려 주세요.';

// ---------------------------------------------------------------- (가) 다른 출처로만 걸린 알림은 근거가 아님

describe('(가) 다른 결강 파일·다른 주 판으로만 알림이 걸린 일부러 끈 담임은 근거가 아님(파랑)', () => {
  it('담임 묶음을 늘 끄는 학교: 다른 결강 파일로 보강 알림이 걸린 담임J를 자기 반 변경이 담긴 결강 파일에서 끔 → 파랑 사실 줄, 링크 없음', () => {
    const l = new FakeList();
    // 월: 타파하 선생님 결강 파일(목 3교시 1학년 4반 → 담임J 보강). 담임 묶음(담임K) 끔
    l.upload(cover('타파하', [['12.10', '3', '104', '국어', '담임J']], MON_0900), MON_0900, { off: ['담임K'] });
    expect(l.on(THU)).toEqual([k('담임J', THU)]);
    // 화: 자차카 선생님 결강 파일(금 6교시 1학년 2반 → 선생B 보강). 담임 묶음(담임J) 끔
    const u = l.upload(cover('자차카', [['12.11', '6', '102', '영어', '선생B']], TUE_1500), TUE_1500, { off: ['담임J'] });
    expect(tags(u)).toEqual([`${k('담임J', FRI)}|added`]);
    expect(offLines(u.confirm)).toEqual([`• 받는 사람에서 끈 선생님 1명(12/11 담임J)${ADDED}`]);
    expect(u.confirm).not.toContain('앞서 이 앱으로');
    expect(tellWarns(u.result)).toBe(false);
    // 알림 없는 날 줄뿐이라 목록에서 할 일이 없어 '예약된 당일 알림 보기'를 붙이지 않음
    expect(protectGoneLinkAt(protectGoneLines(u.protectGone, false))).toBe(-1);
    // 쓰기 그대로: 켠 선생B 금 알림만
    expect(ids(u.plan.add)).toEqual([k('선생B', FRI)]);
    expect(u.plan.update).toEqual([]);
  });

  it('대조: 같은 결강 파일을 앞서 켜서 보낸 담임J를 고친 판에서 끔 → 앞서 안내된 분(노랑 앞줄). 그날 다른 결강 파일 보강 알림은 이번 엑셀과 상관없어 알림 없는 날로', () => {
    const l = new FakeList();
    l.upload(cover('타파하', [['12.10', '3', '104', '국어', '담임J']], MON_0900), MON_0900, { off: ['담임K'] });
    // 화: 자차카 결강 파일 모두 켬 → 담임J 금 알림(담임 줄)
    l.upload(cover('자차카', [['12.11', '6', '102', '영어', '선생B']], TUE_1500), TUE_1500);
    expect(l.on(FRI)).toEqual([k('선생B', FRI), k('담임J', FRI)].sort());
    // 수: 자차카 고친 판(+ 목 5교시 1학년 2반 → 선생C 보강). 화요일에 안내한 담임J 끔
    const thuBefore = l.lines(mail.담임J, THU);
    const u = l.upload(
      cover(
        '자차카',
        [
          ['12.10', '5', '102', '수학', '선생C'],
          ['12.11', '6', '102', '영어', '선생B']
        ],
        WED_1500
      ),
      WED_1500,
      { off: ['담임J'] }
    );
    // 목 알림(타파하 보강)은 이번 엑셀 출처 줄이 없어 '더해진 수업만 알리라'가 아니라 알림 없는 날, 금 알림(자차카 출처)이 근거
    expect(tags(u)).toEqual([`${k('담임J', THU)}|told`]);
    expect(offLines(u.confirm)).toEqual([`• 받는 사람에서 끈 선생님 1명(12/10 담임J)${TOLD} ${ON}`]);
    expect(u.confirm).not.toContain('더해진 수업');
    expect(tellWarns(u.result)).toBe(true);
    // 쓰기 그대로: 끈 담임J 목 알림은 건드리지 않음
    expect(l.lines(mail.담임J, THU)).toEqual(thuBefore);
    expect(ids(u.plan.add)).toEqual([k('선생C', THU)]);
  });

  it('보강 파일로 담임J 목 보강 알림이 있는 주에 수업변경 주간 판을 담임 묶음 끄고 올림: 담임J도 다른 담임과 한 파랑 줄, 같은 판 다시·목 7:30 뒤 다시도 파랑', () => {
    const l = new FakeList();
    l.upload(cover('타파하', [['12.10', '3', '104', '국어', '담임J']], MON_0900), MON_0900, { off: ['담임K'] });
    // 월 15:00 주간 판: 선생B 금 3→7교시(1학년 2반), 선생C 목 6→7교시(1학년 4반). 담임 묶음 끔
    const v = (on: Date): IChangeSet => book({ 선생B: { 4: { 3: '', 7: '102 수학' } }, 선생C: { 3: { 6: '', 7: '104 영어' } } }, undefined, WEEK, on);
    const mon = l.upload(v(MON_1500), MON_1500, { off: HR_OFF });
    expect(tags(mon)).toEqual([`${k('담임J', FRI)}|added`, `${k('담임K', THU)}|added`].sort());
    expect(offLines(mon.confirm)).toEqual([`• 받는 사람에서 끈 선생님 2명(12/11 담임J, 12/10 담임K)${ADDED}`]);
    expect(tellWarns(mon.result)).toBe(false);
    expect(ids(mon.plan.add)).toEqual([k('선생B', FRI), k('선생C', THU)].sort());
    // 화: 같은 판 다시
    const tue = l.upload(v(TUE_1500), TUE_1500, { off: HR_OFF });
    expect(tags(tue)).toEqual(tags(mon));
    expect(tellWarns(tue.result)).toBe(false);
    // 목 7:30 흐름 뒤 15:00 같은 판 다시(오늘 간 담임J 보강 알림도 읽음)
    expect(l.flow(THU)).toEqual([k('선생C', THU), k('담임J', THU)].sort());
    const thu = l.upload(v(THU_1500), THU_1500, { off: HR_OFF });
    expect(thu.protectGone.some((x) => !!x.told)).toBe(false);
    expect(tellWarns(thu.result)).toBe(false);
  });

  it('같은 날 다른 결강 파일 보강 알림이 있는 담임J: 그 알림은 이번 엑셀과 상관없어 알림 없는 날과 같은 파랑 줄(더해진 수업만 알리라는 노랑 아님), 쓰기 그대로', () => {
    const l = new FakeList();
    // 월: 타파하 결강 파일(금 4교시 1학년 4반 → 담임J 보강)
    l.upload(cover('타파하', [['12.11', '4', '104', '국어', '담임J']], MON_0900), MON_0900, { off: ['담임K'] });
    const before = l.lines(mail.담임J, FRI);
    expect(before.length).toBe(1);
    // 월 15:00 주간 판: 선생B 금 3→7교시(1학년 2반). 담임 묶음 끔
    const u = l.upload(book({ 선생B: { 4: { 3: '', 7: '102 수학' } } }, undefined, WEEK, MON_1500), MON_1500, { off: HR_OFF });
    expect(tags(u)).toEqual([`${k('담임J', FRI)}|added`]);
    expect(u.protectGone.some((x) => x.changed || x.addOnly)).toBe(false);
    expect(offLines(u.confirm)).toEqual([`• 받는 사람에서 끈 선생님 1명(12/11 담임J)${ADDED}`]);
    expect(u.confirm).not.toContain('더해진 수업');
    expect(tellWarns(u.result)).toBe(false);
    // 쓰기 그대로: 담임J 금 알림(보강 한 줄)은 그대로 7:30에 감
    expect(l.lines(mail.담임J, FRI)).toEqual(before);
    expect(l.flow(FRI)).toEqual([k('선생B', FRI), k('담임J', FRI)].sort());
  });

  it('교과 선생님이자 담임인 선생C: 이번 주 판 알림만 있는데 다음 주 판(담임으로만)에서 담임 묶음과 함께 끔 → 파랑, 7:10과 15:00이 같음', () => {
    const l = new FakeList();
    // 월: 이번 주 판, 선생C 목 6→7교시(1학년 4반). 선생C는 변경된 선생님이라 켬, 담임 묶음 끔
    l.upload(book({ 선생C: { 3: { 6: '', 7: '104 영어' } } }, undefined, WEEK, MON_1500), MON_1500, { off: HR_OFF });
    expect(l.on(THU)).toEqual([k('선생C', THU)]);
    // 목 7:10 다음 주 판: 선생D 월(14) 1교시 1학년 3반 들어감(선생C 반, 선생C는 이 판에서 담임만). 담임 묶음(선생C 포함) 끔
    const nv = (on: Date): IChangeSet => book({ 선생D: { 0: { 1: '103 과학' } } }, undefined, NEXT_WEEK, on);
    const early = l.upload(nv(THU_0710), THU_0710, { off: [...HR_OFF, '선생C'] });
    expect(tags(early)).toEqual([`${k('선생C', NEXT_MON)}|added`]);
    expect(tellWarns(early.result)).toBe(false);
    // 목 7:30 흐름(선생C 이번 주 알림 감) 뒤 15:00 같은 판 다시: 오늘 간 알림을 읽어도 같은 파랑
    expect(l.flow(THU)).toEqual([k('선생C', THU)]);
    const late = l.upload(nv(THU_1500), THU_1500, { off: [...HR_OFF, '선생C'] });
    expect(tags(late)).toEqual(tags(early));
    expect(offLines(late.confirm)).toEqual(offLines(early.confirm));
    expect(tellWarns(late.result)).toBe(false);
  });
});

// ---------------------------------------------------------------- (나) 원래 선생님만이던 분이 새 수업을 맡음

describe('(나) 앞 판에서 원래 선생님만(빠짐)으로 안내받은 분이 누적 판에서 새 수업을 맡으면 앞서 안내된 분(노랑 앞줄)', () => {
  /** 월 판: 선생A 목 3교시 1학년 2반 국어를 선생D가 맡음(선생A 빠짐만 = 채팅만) */
  const v1 = { 선생A: { 3: { 3: '' } }, 선생D: { 3: { 3: '102 국어' } } };
  /** 수 누적 판: 갚기로 선생A가 금 3교시에 선생D의 1학년 2반 과학(금 2교시)을 맡음 */
  const v2 = { 선생A: { 3: { 3: '' }, 4: { 3: '102 과학' } }, 선생D: { 3: { 3: '102 국어' }, 4: { 2: '' } } };

  it('교환의 갚기: 선생A만 끔 → 목·금 모두 앞줄에 이름·날짜, 조건 없이 직접 알리라고, 막대 노랑. 쓰기 그대로(금 7:30에 선생A 알림 없음)', () => {
    const l = new FakeList();
    l.upload(book(v1, undefined, WEEK, MON_1500), MON_1500);
    expect(l.rows.some((r) => r.fields.ToEmail === mail.선생A)).toBe(false);
    expect(l.lines(mail.담임J, THU).join('\n')).toContain('선생A 선생님');
    const u = l.upload(book(v2), WED_1500, { off: ['선생A'] });
    expect(tags(u)).toEqual([`${k('선생A', THU)}|told`, `${k('선생A', FRI)}|told`]);
    expect(offLines(u.confirm)).toEqual([`• 받는 사람에서 끈 선생님 1명(12/10·12/11 선생A)${TOLD} ${ON}`]);
    expect(u.confirm).not.toContain('앞서 채팅으로 수업 변경을 안내한 분이면');
    expect(tellWarns(u.result)).toBe(true);
    expect(u.bar).toContain(`받는 사람에서 끈 선생님 1명(12/10·12/11 선생A)${TOLD}`);
    expect(ids(u.plan.add)).toEqual([k('선생D', FRI), k('담임J', FRI)].sort());
    expect(l.flow(FRI)).toEqual([k('선생D', FRI), k('담임J', FRI)].sort());
  });

  it('같은 교환에서 월요일에 안내한 선생A·선생D·담임J를 모두 끔 → 세 분이 한 노랑 앞줄(근거 없는 파랑 줄 없음)', () => {
    const l = new FakeList();
    l.upload(book(v1, undefined, WEEK, MON_1500), MON_1500);
    const u = l.upload(book(v2), WED_1500, { off: ['선생A', '선생D', '담임J'] });
    expect(tags(u)).toEqual([`${k('선생A', THU)}|told`, `${k('선생A', FRI)}|told`, `${k('선생D', FRI)}|told`, `${k('담임J', FRI)}|told`].sort());
    const mine = offLines(u.confirm);
    expect(mine.length).toBe(1);
    expect(mine[0]).toContain('끈 선생님 3명(');
    ['12/10·12/11 선생A', '12/11 선생D', '12/11 담임J'].forEach((x) => expect(mine[0]).toContain(x));
    expect(tellWarns(u.result)).toBe(true);
    expect(u.plan.add).toEqual([]);
  });

  it('출장 뒤 보강: 월 판에서 빠짐만이던 선생A가 수 누적 판에서 선생E 금 5교시를 맡음, 선생A 끔 → 노랑 앞줄, 금 7:30에 선생A 알림 없음', () => {
    const l = new FakeList();
    const t1 = { 선생A: { 3: { 3: '' } }, 선생B: { 3: { 3: '102 국어' } } };
    l.upload(book(t1, undefined, WEEK, MON_1500), MON_1500);
    const u = l.upload(book({ ...t1, 선생A: { 3: { 3: '' }, 4: { 5: '104 체육' } }, 선생E: { 4: { 5: '' } } }), WED_1500, { off: ['선생A'] });
    expect(tags(u)).toEqual([`${k('선생A', THU)}|told`, `${k('선생A', FRI)}|told`]);
    expect(tellWarns(u.result)).toBe(true);
    expect(l.flow(FRI)).not.toContain(k('선생A', FRI));
  });

  it('대조: 앞 판에 그분 이름 줄이 없는 분(처음 나옴)이 새 수업을 맡고 끔 → 근거 없음이라 파랑 사실 줄', () => {
    const l = new FakeList();
    l.upload(book(v1, undefined, WEEK, MON_1500), MON_1500);
    const u = l.upload(book({ ...v1, 선생E: { 4: { 6: '102 체육' } } }), WED_1500, { off: ['선생E'] });
    expect(tags(u)).toEqual([`${k('선생E', FRI)}|added`]);
    expect(offLines(u.confirm)).toEqual([`• 받는 사람에서 끈 선생님 1명(12/11 선생E)${ADDED}`]);
    expect(tellWarns(u.result)).toBe(false);
  });

  it('근거 알림이 흐름이 멈춘 것(못 보냄)뿐이면 근거로 치지 않음', () => {
    const l = new FakeList();
    l.upload(book(v1, undefined, WEEK, MON_1500), MON_1500);
    const set = book(v2);
    const protect = buildNotices(set.changes, hr)
      .filter((n) => n.name === '선생A')
      .map((n) => ({ notice: n, email: mail[n.name] }));
    const queued = toQueued(l.rows, '2026-12-09');
    const args = [changeSources(set.changes, set.weeks), coveredDates(set.changes, set.weeks).filter((d) => d >= '2026-12-09')] as const;
    expect(protectedGoneReminders(queued, protect, ...args).map((x) => !!x.told)).toEqual([true, true]);
    const stuck = queued.map((q) => ({ ...q, gaveUp: true }));
    expect(protectedGoneReminders(stuck, protect, ...args).map((x) => !!x.told)).toEqual([false, false]);
  });
});

// ---------------------------------------------------------------- (다) 링크 자리·끝 문장

describe("(다) 알림 없는 날 줄만이면 링크 없음, 원래 선생님만인 분뿐이면 '채팅이 갑니다'", () => {
  it('앞서 안내된 분 줄 + 근거 없는 줄만: 링크 없음. 알림이 있는 갈래 줄(이미 간 오늘 알림)이 끼면 그 줄', () => {
    const told = { name: '선생A', date: FRI, from: [], added: true, told: true };
    const added = { name: '선생E', date: FRI, from: [], added: true };
    expect(protectGoneLinkAt(protectGoneLines([told, added], false))).toBe(-1);
    const lines = protectGoneLines([told, { name: '담임J', date: THU, from: ['변경|선생A'], sent: true }, added], false);
    expect(lines.length).toBe(3);
    expect(lines[1]).toContain('이미 갔습니다');
    expect(protectGoneLinkAt(lines)).toBe(1);
    // 📬에서 지우라는 줄이 있으면 그 줄(31회차와 같음)
    const del = protectGoneLines([told, { name: '담임J', date: FRI, from: ['변경|선생A'], only: true }, added], false);
    expect(protectGoneLinkAt(del)).toBe(1);
    expect(del[1]).toContain("'📬 예약된 당일 알림'");
    // 화면은 protectGoneLinkAt 자리에만 링크(-1이면 붙지 않음)
    expect(readSrc('components/ClassChangeView.tsx')).toContain('{i === protectGoneLinkAt(all) && canManage && (');
  });

  it('원래 선생님만인 앞서 안내된 분뿐이면 채팅이 간다고, 당일 알림 대상이나 다른 갈래와 섞이면 알림을 맞춘다고(실제 판)', () => {
    const l = new FakeList();
    // 월 판: 선생A 금 2교시 1학년 4반 빠짐(원래 선생님만), 선생E 들어감. 모두 켬
    l.upload(book({ 선생A: { 4: { 2: '' } }, 선생E: { 4: { 2: '104 국어' } } }, undefined, WEEK, MON_1500), MON_1500);
    // 수 고친 판: 같은 반 4교시로 옮김. 선생A 끔
    const u = l.upload(book({ 선생A: { 4: { 4: '' } }, 선생E: { 4: { 4: '104 국어' } } }), WED_1500, { off: ['선생A'] });
    expect(u.protectGone.map((x) => `${x.email}|${!!x.told}|${!!x.chatOnly}`)).toEqual([`${mail.선생A}|true|true`]);
    expect(offLines(u.confirm)).toEqual([`• 받는 사람에서 끈 선생님 1명(12/11 선생A)${TOLD} ${ON_CHAT}`]);
    // 섞이면 예전 문장
    const chat = { name: '선생A', date: FRI, from: [], added: true, told: true, chatOnly: true };
    const mixed = protectGoneLines([chat, { name: '선생D', date: FRI, from: [], added: true, told: true }], true);
    expect(mixed[mixed.length - 1].endsWith(ON)).toBe(true);
    const withWait = protectGoneLines([chat, { name: '담임J', date: FRI, from: ['변경|선생B'], only: true }], true);
    expect(withWait[withWait.length - 1].endsWith(ON)).toBe(true);
    expect(protectGoneLines([chat], true)[0].endsWith(ON_CHAT)).toBe(true);
    // 결과 막대에는 켜고 보내면 없음
    expect(protectGoneLines([chat], false)[0]).not.toContain('켜고 보내면');
  });

  it('내부 번호 없음, 버전 그대로', () => {
    const texts = protectGoneLines(
      [
        { name: '선생A', date: FRI, from: [], added: true, told: true, chatOnly: true },
        { name: '선생E', date: FRI, from: [], added: true }
      ],
      true
    ).join('\n');
    expect(texts).not.toMatch(/R\d{2}[A-Z]?-?\d?|round\d/i);
    expect(JSON.parse(readSrc('../../../package.json')).version).toBe('2.4.14');
  });
});
