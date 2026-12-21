/**
 * 31회차 g1 시험(수업 변경 당일 알림: 받는 사람에서 끈 선생님의 '알림 없는 날'. 실제 학교 시스템에는 보내지 않는다. 이름·메일은 지어낸 값).
 * 입력은 모두 실제 파서(parseChangeWorkbook)로 읽은 실제 모양: 학기 시간표 칸을 채운 주간 수업변경 시간표(학교 전체 그 주 누적 블록).
 * 화면과 같은 인자로 계획을 세워 가짜 목록에 그대로 적용(쓰기·예약 목록 읽기는 30회차와 같음, 글·색만 바뀜).
 *  (가) 앞서 이 앱으로 안내된 근거가 이미 읽은 목록에 있는 끈 분(told)의 알림 없는 날: 따로 맨 앞 줄, 이름·날짜를 다 적고 조건 없이 직접
 *       알리라고, 결과 막대 노랑. 근거가 없는 분(처음부터 끈 담임 묶음)은 그대로 파랑 사실 안내
 *  (나) 원래 선생님만인 끈 분 판단: 같은 날 교시만 옮긴 빠짐, 그날 줄 가운데 하나만 새 빠짐, 같은 분·같은 날은 한 줄
 *  (다) 결과 막대의 '예약된 당일 알림 보기'는 📬에서 지우라는 줄에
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
const mail: { [name: string]: string } = { 선생A: 'a@x', 선생B: 'b@x', 선생C: 'c@x', 선생D: 'd@x', 선생E: 'e@x', 담임J: 'j@x', 담임K: 'k@x', 담임L: 'l@x' };
/** 1학년 2반 담임J, 3반 담임L, 4반 담임K */
const hr = (g: number, c: number): string | undefined => (g !== 1 ? undefined : c === 2 ? '담임J' : c === 3 ? '담임L' : c === 4 ? '담임K' : undefined);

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
}
const k = (who: string, d: string): string => `${mail[who]}|${d}`;
const ids = (list: { email: string; date: string }[]): string[] => list.map((x) => `${x.email}|${x.date}`).sort();

/** '켜고 보내면' 끝 문장(확인 창, 아직 안 간 갈래 끝에 한 번) */
const ON = '직접 하는 대신 받는 사람에서 켜고 보내면 그분 알림을 이번 엑셀대로 맞춥니다(그분께 채팅도 갑니다).';
/** 근거 없는 알림 없는 날 줄의 할 일(앞서 안내한 분일 때만) */
const ADDED_TODO = '앞서 채팅으로 수업 변경을 안내한 분이면 바뀐 내용을 그분께 직접 알려 주세요.';
/** 앞서 안내된 분 줄(이름 괄호 뒤) */
const TOLD = '은 앞서 이 앱으로 수업 변경이 안내된 분인데, 적힌 날의 이번 엑셀 수업 변경은 채팅으로도 당일 알림으로도 받지 않습니다. 그분께 직접 알려 주세요.';
/** 끈 분 줄만(화면은 '• ' 줄마다) */
const offLines = (confirm: string): string[] => confirm.split('\n').filter((t) => t.indexOf('• 받는 사람에서 끈 선생님') === 0);
const tags = (u: IUpload): string[] =>
  u.protectGone.map((x) => `${x.email}|${x.date}|${x.added ? (x.told ? 'told' : 'added') : x.changed ? 'changed' : 'gone'}`).sort();

// ---------------------------------------------------------------- (가) 앞서 안내된 끈 분의 알림 없는 날

describe('(가) 앞서 이 앱으로 안내된 끈 분의 알림 없는 날은 따로 앞줄·노랑, 근거 없는 분은 파랑 그대로', () => {
  it('월요일에 안내한 선생A를 끄고 금 변경이 더해진 수 누적 판: 선생A 금이 앞줄, 조건 없이 직접 알리라고, 막대 노랑', () => {
    const l = new FakeList();
    // 월 판: 선생A 목 3→7교시(102반). 모두 켬 → 선생A·담임J 목 알림
    l.upload(book({ 선생A: { 3: { 3: '', 7: '102 국어' } } }, undefined, WEEK, MON_0900), MON_0900);
    expect(l.on(THU)).toEqual([k('선생A', THU), k('담임J', THU)].sort());
    // 수 누적 판: + 선생A 금 2→6교시(104반). 월요일에 안내한 선생A·담임J 끔
    const u = l.upload(book({ 선생A: { 3: { 3: '', 7: '102 국어' }, 4: { 2: '', 6: '104 국어' } } }), WED_1500, { off: ['선생A', '담임J'] });
    expect(tags(u)).toEqual([`${k('선생A', FRI)}|told`]);
    const mine = offLines(u.confirm);
    expect(mine).toEqual([`• 받는 사람에서 끈 선생님 1명(12/11 선생A)${TOLD} ${ON}`]);
    expect(u.confirm).not.toContain(ADDED_TODO);
    expect(tellWarns(u.result)).toBe(true);
    expect(u.bar).toContain(`받는 사람에서 끈 선생님 1명(12/11 선생A)${TOLD}`);
    expect(u.bar).not.toContain('켜고 보내면');
    // 쓰기는 그대로: 켠 담임K 금 알림만 새로, 끈 분 알림은 건드리지 않음
    expect(ids(u.plan.add)).toEqual([k('담임K', FRI)]);
    expect(u.plan.update).toEqual([]);
    expect(u.plan.remove).toEqual([]);
    expect(l.flow(FRI)).toEqual([k('담임K', FRI)]);
  });

  it('담임 묶음을 월요일부터 늘 끔: 월 판은 파랑(근거 없음), 수 판에서 월요일에 안내한 선생A의 새 금 변경은 따로 앞줄에 이름(외 n명에 묻히지 않음)', () => {
    const l = new FakeList();
    const hrOff = ['담임J', '담임K', '담임L'];
    const mon = l.upload(book({ 선생A: { 3: { 3: '', 7: '102 국어' } } }, undefined, WEEK, MON_0900), MON_0900, { off: hrOff });
    expect(tags(mon)).toEqual([`${k('담임J', THU)}|added`]);
    expect(tellWarns(mon.result)).toBe(false);
    expect(offLines(mon.confirm)).toEqual([`• 받는 사람에서 끈 선생님 1명(12/10 담임J)은 이번 엑셀의 수업 변경을 채팅으로도 당일 알림으로도 받지 않습니다. ${ADDED_TODO}`]);
    // 수 누적 판: + 선생A 금 2→6교시(104반), 선생B 금 3→7교시(102반), 선생C 목 6→7교시(104반), 선생D 목 1→2교시(103반), 선생E 금 5→3교시(104반).
    // 선생E만 켬(선생B·C·D는 받지 않게 끔, 선생A는 월요일에 안내해서 끔)
    const v2 = book({
      선생A: { 3: { 3: '', 7: '102 국어' }, 4: { 2: '', 6: '104 국어' } },
      선생B: { 4: { 3: '', 7: '102 수학' } },
      선생C: { 3: { 6: '', 7: '104 영어' } },
      선생D: { 3: { 1: '', 2: '103 과학' } },
      선생E: { 4: { 5: '', 3: '104 체육' } }
    });
    const u = l.upload(v2, WED_1500, { off: [...hrOff, '선생A', '선생B', '선생C', '선생D'] });
    expect(u.protectGone.filter((x) => x.told).map((x) => `${x.email}|${x.date}`)).toEqual([k('선생A', FRI)]);
    expect(tellWarns(u.result)).toBe(true);
    const mine = offLines(u.confirm);
    expect(mine[0]).toBe(`• 받는 사람에서 끈 선생님 1명(12/11 선생A)${TOLD} ${ON}`);
    // 근거 없는 여섯 분은 맨 끝 파랑 사실 줄(다섯 분 + 외 1명), 선생A는 그 줄에 없음
    const last = mine[mine.length - 1];
    expect(last).toContain('받는 사람에서 끈 선생님 6명(');
    expect(last).toContain(' 외 1명)은 이번 엑셀의 수업 변경을 채팅으로도 당일 알림으로도 받지 않습니다.');
    expect(last).not.toContain('선생A');
    expect(mine.length).toBe(2);
    // 쓰기는 켠 선생E 금 알림뿐
    expect(ids(u.plan.add)).toEqual([k('선생E', FRI)]);
  });

  it('흐름이 멈춘(그날 알림이 실패로 남은) 것만 있는 분은 근거로 치지 않음', () => {
    const l = new FakeList();
    l.upload(book({ 선생A: { 3: { 3: '', 7: '102 국어' } } }, undefined, WEEK, MON_0900), MON_0900);
    const set = book({ 선생A: { 3: { 3: '', 7: '102 국어' }, 4: { 2: '', 6: '104 국어' } } });
    const notices = buildNotices(set.changes, hr);
    const protect = notices.filter((n) => n.name === '선생A').map((n) => ({ notice: n, email: mail[n.name] }));
    const queued = toQueued(l.rows, '2026-12-09').filter((q) => q.email === mail.선생A);
    expect(queued.length).toBe(1);
    const args = [changeSources(set.changes, set.weeks), coveredDates(set.changes, set.weeks).filter((d) => d >= '2026-12-09')] as const;
    expect(protectedGoneReminders(queued, protect, ...args).map((x) => !!x.told)).toEqual([true]);
    const stuck = queued.map((q) => ({ ...q, gaveUp: true }));
    // 33회차: 흐름이 멈춘 알림은 그날 알림으로도 치지 않아(그날 이 앱으로 아무것도 가지 않음) 목에도 근거 없는 알림 없는 날 줄
    expect(protectedGoneReminders(stuck, protect, ...args).map((x) => `${x.date}|${!!x.added}|${!!x.told}`)).toEqual([`${THU}|true|false`, `${FRI}|true|false`]);
  });

  it('같은 누적 판을 다시(모두 켬 뒤 같은 분 끔): 그 날 알림이 이미 있어 아무 말 없음', () => {
    const l = new FakeList();
    l.upload(book({ 선생A: { 3: { 3: '', 7: '102 국어' } } }, undefined, WEEK, MON_0900), MON_0900);
    const v2 = (): IChangeSet => book({ 선생A: { 3: { 3: '', 7: '102 국어' }, 4: { 2: '', 6: '104 국어' } } });
    l.upload(v2(), WED_1500);
    const u = l.upload(v2(), WED_1500, { off: ['선생A', '담임J'] });
    expect(u.protectGone).toEqual([]);
    expect(tellWarns(u.result)).toBe(false);
  });
});

// ---------------------------------------------------------------- (나) 원래 선생님만인 끈 분 판단

describe('(나) 원래 선생님만인 끈 분: 이름·교시·반을 견주고, 그날 줄이 모두 알려져야 말이 없고, 같은 분·같은 날은 한 줄', () => {
  /** 월 판: 선생A 금 2교시 104반 빠짐, 선생E가 들어감 */
  const v1 = (): IChangeSet => book({ 선생A: { 4: { 2: '' } }, 선생E: { 4: { 2: '104 국어' } } }, undefined, WEEK, MON_0900);

  it('같은 날·같은 반에서 교시만 옮긴 고친 판(금 2교시 → 4교시): 선생A 금이 앞줄에 이름(담임 알림의 2교시 줄이 근거), 막대 노랑', () => {
    const l = new FakeList();
    l.upload(v1(), MON_0900);
    expect(l.lines(mail.담임K, FRI).join('\n')).toContain('2교시 · 선생A 선생님');
    const v2 = (): IChangeSet => book({ 선생A: { 4: { 4: '' } }, 선생E: { 4: { 4: '104 국어' } } });
    const u = l.upload(v2(), WED_1500, { off: ['선생A'] });
    expect(tags(u)).toEqual([`${k('선생A', FRI)}|told`]);
    // 32회차에 끝 문장 바꿈: 원래 선생님만인 분은 켜도 당일 알림이 없고 채팅만 가므로 '그분 알림을 맞춥니다'가 아니라 '채팅이 갑니다'
    expect(offLines(u.confirm)).toEqual([`• 받는 사람에서 끈 선생님 1명(12/11 선생A)${TOLD} 직접 하는 대신 받는 사람에서 켜고 보내면 그분께 이번 엑셀대로 채팅이 갑니다.`]);
    expect(tellWarns(u.result)).toBe(true);
    // 켠 담임K·선생E 알림은 4교시로 고쳐짐(쓰기 그대로)
    expect(ids(u.plan.update)).toEqual([k('선생E', FRI), k('담임K', FRI)].sort());
    // 같은 판을 다시(같은 끔): 담임K 알림에 4교시 줄이 있어 아무 말 없음
    const again = l.upload(v2(), WED_1500, { off: ['선생A'] });
    expect(again.protectGone).toEqual([]);
  });

  it('그날 빠짐 줄 가운데 하나만 새것(금 2교시는 알려짐, 4교시 새로): 선생A 금이 이름으로', () => {
    const l = new FakeList();
    l.upload(v1(), MON_0900);
    const u = l.upload(book({ 선생A: { 4: { 2: '', 4: '' } }, 선생E: { 4: { 2: '104 국어' } }, 선생C: { 4: { 4: '104 영어' } } }), WED_1500, { off: ['선생A'] });
    expect(tags(u)).toEqual([`${k('선생A', FRI)}|told`]);
    expect(offLines(u.confirm).join('\n')).toContain('1명(12/11 선생A)');
  });

  it('처음부터 끈 원래 선생님만인 분의 빠짐(목록에 그분 이름 줄이 없음, 다른 분 이름 줄만 있음): 근거 없음이라 파랑 사실 줄', () => {
    const l = new FakeList();
    l.upload(v1(), MON_0900);
    // 수 누적 판: + 선생D 목 1교시 103반 빠짐(선생C 들어감). 선생D는 처음부터 끔
    const u = l.upload(book({ 선생A: { 4: { 2: '' } }, 선생E: { 4: { 2: '104 국어' } }, 선생D: { 3: { 1: '' } }, 선생C: { 3: { 1: '103 과학' } } }), WED_1500, {
      off: ['선생D']
    });
    expect(tags(u)).toEqual([`${k('선생D', THU)}|added`]);
    expect(offLines(u.confirm)).toEqual([`• 받는 사람에서 끈 선생님 1명(12/10 선생D)은 이번 엑셀의 수업 변경을 채팅으로도 당일 알림으로도 받지 않습니다. ${ADDED_TODO}`]);
    expect(tellWarns(u.result)).toBe(false);
  });

  it("예전 '들어감' 알림이 있던 날 새 빠짐이 생긴 끈 분: 그날은 바뀐 알림 한 줄만(같은 분·같은 날 두 번 없음)", () => {
    const l = new FakeList();
    // 월 판: 선생A 금 7교시 104반 보충(들어감) → 선생A·담임K 금 알림
    l.upload(book({ 선생A: { 4: { 7: '104 국어' } } }, undefined, WEEK, MON_0900), MON_0900);
    expect(l.on(FRI)).toEqual([k('선생A', FRI), k('담임K', FRI)].sort());
    // 고친 판: 보충은 없고 선생A 금 2교시 빠짐(선생E 들어감)
    const u = l.upload(book({ 선생A: { 4: { 2: '' } }, 선생E: { 4: { 2: '104 국어' } } }), WED_1500, { off: ['선생A'] });
    const mineA = u.protectGone.filter((x) => x.email === mail.선생A && x.date === FRI);
    expect(mineA.length).toBe(1);
    expect(!!mineA[0].added).toBe(false);
    const all = offLines(u.confirm).join('\n');
    expect(all.split('선생A').length - 1).toBe(1);
  });
});

// ---------------------------------------------------------------- (다) 결과 막대 링크 자리

describe("(다) 결과 막대의 '예약된 당일 알림 보기'는 📬에서 지우라는 줄에", () => {
  it('앞서 안내된 분 줄 + 취소만 남은 끈 분 알림 + 근거 없는 분 줄: 링크는 가운데 지우라는 줄', () => {
    const l = new FakeList();
    // 월 판: 선생A 목 3→4교시(102반), 금 2→5교시(104반). 모두 켬
    l.upload(book({ 선생A: { 3: { 3: '', 4: '102 국어' }, 4: { 2: '', 5: '104 국어' } } }, undefined, WEEK, MON_0900), MON_0900);
    // 수 누적 판: 금 옮김 취소, + 선생B 금 3→7교시(102반), + 선생C 목 6→7교시(104반). 선생A·담임J·선생C 끔
    const u = l.upload(book({ 선생A: { 3: { 3: '', 4: '102 국어' } }, 선생B: { 4: { 3: '', 7: '102 수학' } }, 선생C: { 3: { 6: '', 7: '104 영어' } } }), WED_1500, {
      off: ['선생A', '담임J', '선생C']
    });
    expect(tags(u)).toEqual([`${k('선생A', FRI)}|gone`, `${k('선생C', THU)}|added`, `${k('담임J', FRI)}|told`].sort());
    const lines = protectGoneLines(u.protectGone, false);
    expect(lines.length).toBe(3);
    expect(lines[0]).toBe(`받는 사람에서 끈 선생님 1명(12/11 담임J)${TOLD}`);
    expect(lines[1]).toContain("'📬 예약된 당일 알림'에서 지우고");
    expect(lines[2]).toContain('1명(12/10 선생C)은 이번 엑셀의 수업 변경을');
    expect(protectGoneLinkAt(lines)).toBe(1);
    expect(tellWarns(u.result)).toBe(true);
    // 확인 창: 켜고 보내면은 아직 안 간 갈래 끝(지우라는 줄)에 한 번, 근거 없는 줄은 맨 끝
    const mine = offLines(u.confirm);
    expect(mine[1].endsWith(ON)).toBe(true);
    expect(u.confirm.split('켜고 보내면').length - 1).toBe(1);
  });

  it('지우라는 줄이 없으면 마지막 줄, 화면은 protectGoneLinkAt 자리에 링크', () => {
    expect(protectGoneLinkAt(['가', '나'])).toBe(1);
    expect(protectGoneLinkAt(["'📬 예약된 당일 알림'에서 지우고", '나', "'📬 예약된 당일 알림'에서 지우고 다시", '라'])).toBe(2);
    const v = readSrc('components/ClassChangeView.tsx');
    expect(v).toContain('{i === protectGoneLinkAt(all) && canManage && (');
  });
});

// ---------------------------------------------------------------- 화면 글

describe('화면 글', () => {
  it('내부 번호 없음, 버전 그대로', () => {
    const texts = protectGoneLines(
      [
        { name: '선생E', date: THU, from: [], added: true, told: true },
        { name: '담임J', date: THU, from: ['변경|선생A'], only: true },
        { name: '선생A', date: FRI, from: [], added: true }
      ],
      true
    ).join('\n');
    expect(texts).not.toMatch(/R\d{2}[A-Z]?-?\d?|round\d/i);
    // 앞서 안내된 분 줄은 여섯 분이어도 줄이지 않고 다 적음
    const six = ['선생A', '선생B', '선생C', '선생D', '선생E', '담임J'].map((name) => ({ name, date: FRI, from: [], added: true, told: true }));
    const line = protectGoneLines(six, false)[0];
    expect(line).toContain('끈 선생님 6명(');
    expect(line).not.toContain(' 외 ');
    six.forEach((x) => expect(line).toContain(`12/11 ${x.name}`));
    expect(JSON.parse(readSrc('../../../package.json')).version).toBe('2.4.10');
  });
});
