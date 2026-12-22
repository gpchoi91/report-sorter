/**
 * 30회차 g1 시험(수업 변경 당일 알림: 받는 사람에서 끈 선생님 안내. 실제 학교 시스템에는 보내지 않는다. 이름·메일은 지어낸 값).
 * 입력은 모두 실제 파서(parseChangeWorkbook)로 읽은 실제 모양: 학기 시간표 칸을 채운 주간 수업변경 시간표(학교 전체 그 주 누적 블록),
 * 보강수업 현황(결강 선생님 한 분에 파일 하나). 화면과 같은 인자로 계획을 세워 가짜 목록에 그대로 적용.
 *  (가) 받지 않게 일부러 끈 분(담임 묶음 등)의 '알림 없는 날'은 사실 안내만: 결과 막대 파랑, 할 일은 앞서 안내한 분일 때만, '켜고 보내면' 없음.
 *       바뀐 알림·취소 남음·이미 간 오늘 알림은 그대로 노랑
 *  (나) 끈 분 줄은 사람으로 묶어 분마다 한 번(한 분이 여러 날이어도 다른 분이 숨지 않음), 많으면 '외 n명'
 *  (다) 끈 분 알림에 취소된 줄만 남으면 지우고, 앞서 채팅으로 안내받은 분께 취소를 직접 알리라고. '직접 하는 대신 …'과 말이 맞음
 *  (라) 원래 선생님만인 끈 분은 그날 예약 목록 어느 알림에도 없는 새 빠짐만 이름·날짜로(같은 판 다시는 아무 말 없음)
 *  (마) 확인 창의 끈 분 몫(목록 못 읽음 한 줄·견준 결과)을 정하는 confirmProtect를 동작으로, 화면은 그 결과를 통째로 넘김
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
  confirmProtect,
  coveredDates,
  dateKey,
  dateLabel,
  goneSourceReminders,
  goneSourceRemindText,
  parseChangeWorkbook,
  personExamples,
  planConfirmCounts,
  planReminders,
  protectedGoneReminders,
  protectGoneLines,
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
const TUE = '2026-12-08';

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

/** '켜고 보내면' 끝 문장(확인 창, 아직 안 간 갈래 끝에 한 번) */
const ON = '직접 하는 대신 받는 사람에서 켜고 보내면 그분 알림을 이번 엑셀대로 맞춥니다(그분께 채팅도 갑니다).';
/** 알림 없는 날 줄의 할 일(앞서 안내한 분일 때만) */
const ADDED_TODO = '앞서 채팅으로 수업 변경을 안내한 분이면 바뀐 내용을 그분께 직접 알려 주세요.';
/** 끈 분 줄만(화면은 '• ' 줄마다) */
const offLines = (confirm: string): string[] => confirm.split('\n').filter((t) => t.indexOf('• 받는 사람에서 끈 선생님') === 0);

// ---------------------------------------------------------------- (가) 받지 않게 끈 분의 알림 없는 날은 파랑

describe("(가) 받지 않게 일부러 끈 분의 '알림 없는 날'은 사실 안내만, 결과 막대는 파랑", () => {
  /** 월 09:00 판: 선생A 목 3→5교시(102반, 담임J), 금 2→4교시(104반, 담임K) */
  const v1 = (): IChangeSet => book({ 선생A: { 3: { 3: '', 5: '102 국어' }, 4: { 2: '', 4: '104 국어' } } }, undefined, WEEK, MON_0900);
  /** 수 누적 판: + 선생B 목 5→6교시(102반) */
  const v2 = (): IChangeSet => book({ 선생A: { 3: { 3: '', 5: '102 국어' }, 4: { 2: '', 4: '104 국어' } }, 선생B: { 3: { 5: '', 6: '102 수학' } } });
  const hrOff = ['담임J', '담임K'];

  it('담임 묶음을 처음부터 끔(월 판): 두 담임 이름·날짜는 보이되 막대는 파랑, 할 일은 앞서 안내한 분일 때만, 켜고 보내면 없음', () => {
    const l = new FakeList();
    const u = l.upload(v1(), MON_0900, { off: hrOff });
    expect(u.protectGone.map((x) => `${x.email}|${x.date}|${!!x.added}`).sort()).toEqual([`${k('담임J', THU)}|true`, `${k('담임K', FRI)}|true`]);
    const mine = offLines(u.confirm);
    expect(mine).toEqual([
      `• 받는 사람에서 끈 선생님 2명(12/10 담임J, 12/11 담임K)은 이번 엑셀의 수업 변경을 채팅으로도 당일 알림으로도 받지 않습니다. ${ADDED_TODO}`
    ]);
    expect(u.confirm).not.toContain('켜고 보내면');
    expect(u.confirm).not.toContain('아직 당일 알림이 없는 날');
    expect(tellWarns(u.result)).toBe(false);
    // 결과 막대에도 같은 줄(파랑 막대여도 보임)
    expect(u.bar).toContain('받는 사람에서 끈 선생님 2명(12/10 담임J, 12/11 담임K)은 이번 엑셀의 수업 변경을');
    // 쓰기는 켠 선생A 두 날 알림뿐
    expect(ids(u.plan.add)).toEqual([k('선생A', THU), k('선생A', FRI)].sort());
  });

  it('같은 끔으로 수 누적 판: 여전히 파랑, 같은 두 담임 한 번씩', () => {
    const l = new FakeList();
    l.upload(v1(), MON_0900, { off: hrOff });
    const u = l.upload(v2(), WED_1500, { off: hrOff });
    expect(u.protectGone.every((x) => !!x.added)).toBe(true);
    expect(tellWarns(u.result)).toBe(false);
    const all = offLines(u.confirm).join('\n');
    expect(count(all, '담임J')).toBe(1);
    expect(count(all, '담임K')).toBe(1);
  });

  it('바뀐 알림(앞서 받은 분의 알림이 이번 엑셀과 다름)이 함께면 노랑, 켜고 보내면은 아직 안 간 갈래 끝에 한 번', () => {
    const l = new FakeList();
    l.upload(v1(), MON_0900);
    // 수 판: 선생A 목 3→7교시로 고침(담임J·선생A 알림이 달라짐) + 선생D 목 1→3교시(104반: 끈 담임K는 목 알림이 없음)
    const u = l.upload(book({ 선생A: { 3: { 3: '', 7: '102 국어' }, 4: { 2: '', 4: '104 국어' } }, 선생D: { 3: { 1: '', 3: '104 과학' } } }), WED_1500, {
      off: ['선생A', '담임J', '담임K']
    });
    expect(u.protectGone.some((x) => x.changed)).toBe(true);
    expect(u.protectGone.filter((x) => x.added).map((x) => `${x.email}|${x.date}`)).toEqual([k('담임K', THU)]);
    expect(tellWarns(u.result)).toBe(true);
    expect(count(u.confirm, '켜고 보내면')).toBe(1);
    const mine = offLines(u.confirm);
    // 담임K는 월요일 판의 금 알림이 목록에 있어 앞서 안내된 분: 따로 맨 앞 줄(조건 없는 할 일)
    expect(mine[0]).toBe(
      '• 받는 사람에서 끈 선생님 1명(12/10 담임K)은 앞서 이 앱으로 수업 변경이 안내된 분인데, 적힌 날의 이번 엑셀 수업 변경은 채팅으로도 당일 알림으로도 받지 않습니다. 그분께 직접 알려 주세요.'
    );
    expect(u.confirm).not.toContain(ADDED_TODO);
    expect(mine.filter((t) => t.indexOf(ON) >= 0).length).toBe(1);
    expect(mine[mine.length - 1]).toContain(ON);
  });

  it('이미 간 오늘 알림이 이번 엑셀과 다르면 여전히 노랑(알림 없는 날이 함께여도)', () => {
    type Gone = { name: string; date: string; from: string[]; changed?: boolean; sent?: boolean; added?: boolean };
    const sentDiff: Gone = { name: '담임J', date: THU, from: [], changed: true, sent: true };
    const noRemind: Gone = { name: '담임K', date: FRI, from: [], added: true };
    expect(tellWarns({ protectGone: [sentDiff, noRemind] })).toBe(true);
    expect(tellWarns({ protectGone: [noRemind] })).toBe(false);
    // 덜어 낸 알림(취소를 직접 알림)은 그대로 노랑
    expect(tellWarns({ pruned: [{ name: '선생A', date: THU }], protectGone: [noRemind] })).toBe(true);
  });

  it('화면: 막대 색은 tellWarns 그대로, 끈 분 줄은 색과 상관없이 줄마다 보임', () => {
    const v = readSrc('components/ClassChangeView.tsx');
    expect(v).toContain('remindResult.sentBefore || tellWarns(remindResult)');
    expect(v).toContain('protectGoneLines(remindResult.protectGone, false).map((t, i, all) => (');
  });
});

// ---------------------------------------------------------------- (나) 사람으로 묶은 이름

describe('(나) 끈 분 줄은 사람으로 묶어 분마다 한 번', () => {
  it('담임J 화·목·금, 담임K 목·금을 끔: 담임K 이름도 줄에 나오고 같은 이름은 한 번', () => {
    const l = new FakeList();
    // 선생A 화 4교시 102반 보충, 목 3→5교시(102반), 선생B 금 3→4교시(102반), 선생D 목 1→3교시(104반), 선생E 금 5→6교시(104반)
    const set = book(
      {
        선생A: { 1: { 4: '102 국어' }, 3: { 3: '', 5: '102 국어' } },
        선생B: { 4: { 3: '', 4: '102 수학' } },
        선생D: { 3: { 1: '', 3: '104 과학' } },
        선생E: { 4: { 5: '', 6: '104 체육' } }
      },
      undefined,
      WEEK,
      MON_0900
    );
    const u = l.upload(set, MON_0900, { off: ['담임J', '담임K'] });
    expect(u.protectGone.length).toBe(5);
    const line = offLines(u.confirm)[0];
    expect(line).toContain('받는 사람에서 끈 선생님 2명(12/8·12/10·12/11 담임J, 12/10·12/11 담임K)은');
    expect(count(line, '담임J')).toBe(1);
    expect(count(line, '담임K')).toBe(1);
    expect(line).not.toContain(' 등');
  });

  it('끈 분이 여섯 분 이상이면 앞 다섯 분 + 외 n명(한 분도 두 번 적지 않음)', () => {
    const l = new FakeList();
    // 다섯 선생님 모두 변경(선생C·D는 104반, 나머지 102·104반) → 담임 둘까지 일곱 분
    const set = book(
      {
        선생A: { 3: { 3: '', 5: '102 국어' } },
        선생B: { 4: { 3: '', 4: '102 수학' } },
        선생C: { 3: { 6: '', 7: '104 영어' } },
        선생D: { 3: { 1: '', 3: '104 과학' } },
        선생E: { 4: { 5: '', 6: '104 체육' } }
      },
      undefined,
      WEEK,
      MON_0900
    );
    const off = Object.keys(mail);
    const u = l.upload(set, MON_0900, { off });
    const line = offLines(u.confirm)[0];
    expect(line).toContain('받는 사람에서 끈 선생님 7명(');
    expect(line).toContain(' 외 2명)은');
    const named = off.filter((n) => line.indexOf(n) >= 0);
    expect(named.length).toBe(5);
    named.forEach((n) => expect(count(line, n)).toBe(1));
  });

  it('personExamples: 날짜는 그분 이름 앞에 모으고 한 날짜면 예전 모양 그대로', () => {
    expect(personExamples([{ name: '선생A', date: THU }])).toBe('12/10 선생A');
    expect(
      personExamples([
        { name: '담임J', date: FRI },
        { name: '담임K', date: THU },
        { name: '담임J', date: TUE },
        { name: '담임J', date: FRI }
      ])
    ).toBe('12/8·12/11 담임J, 12/10 담임K');
  });
});

// ---------------------------------------------------------------- (다) 취소된 줄만 남은 끈 분 알림

describe('(다) 끈 분 알림에 취소된 줄만 남으면 지우고, 앞서 채팅으로 안내받은 분께 취소를 직접 알리라고', () => {
  /** 월 15:00 판: 선생A 목 3→4교시(102반, 담임J), 금 2→5교시(104반, 담임K) */
  const v1 = (): IChangeSet => book({ 선생A: { 3: { 3: '', 4: '102 국어' }, 4: { 2: '', 5: '104 국어' } } }, undefined, WEEK, MON_0900);
  /** 수 누적 판: 금 옮김 취소(목 변경은 남음) */
  const v2 = (): IChangeSet => book({ 선생A: { 3: { 3: '', 4: '102 국어' } } });

  it('월요일에 안내한 선생A를 끄고 올림: 지우고 취소를 직접 알리라고, 켜고 보내면은 그 뒤 한 번, 막대 노랑, 선생A 알림은 그대로', () => {
    const l = new FakeList();
    l.upload(v1(), MON_0900);
    const before = l.lines(mail.선생A, FRI);
    const u = l.upload(v2(), WED_1500, { off: ['선생A'] });
    expect(u.protectGone.map((x) => `${x.email}|${x.date}|${!!x.only}`)).toEqual([`${k('선생A', FRI)}|true`]);
    const mine = offLines(u.confirm);
    expect(mine.length).toBe(1);
    expect(mine[0]).toContain('받는 사람에서 끈 선생님의 예약 알림 1건(12/11 선생A)에는 이번 엑셀에서 취소된 수업 변경(선생A 선생님)이 남아 그날 아침 그대로 갑니다.');
    expect(mine[0]).toContain(
      `그 알림은 '📬 예약된 당일 알림'에서 지우고, 앞서 채팅으로 이 변경을 안내받은 분이면 취소됐다고 그분께 직접 알려 주세요(이미 알렸으면 지우기만 하시면 됩니다). ${ON}`
    );
    expect(count(u.confirm, '켜고 보내면')).toBe(1);
    expect(tellWarns(u.result)).toBe(true);
    // 결과 막대도 같은 할 일(끝 문장 없음)
    expect(u.bar).toContain('취소됐다고 그분께 직접 알려 주세요(이미 알렸으면 지우기만 하시면 됩니다).');
    expect(u.bar).not.toContain('켜고 보내면');
    // 끈 분 알림은 건드리지 않음(이번 엑셀에 없는 담임K의 금 알림만 앱이 덜어 냄)
    expect(u.plan.add).toEqual([]);
    expect(u.plan.update).toEqual([]);
    expect(ids(u.plan.remove)).toEqual([k('담임K', FRI)]);
    expect(l.lines(mail.선생A, FRI)).toEqual(before);
    expect(l.flow(FRI)).toEqual([k('선생A', FRI)]);
  });

  it('같은 판을 모두 켜고 보내면 그 알림을 지우며 같은 할 일(취소됐다고 직접 알림)', () => {
    const l = new FakeList();
    l.upload(v1(), MON_0900);
    const u = l.upload(v2(), WED_1500);
    expect(ids(u.plan.remove)).toEqual([k('선생A', FRI), k('담임K', FRI)].sort());
    expect(u.confirm).toContain(PRUNED_TELL_TEXT);
    expect(u.confirm).not.toContain('받는 사람에서 끈 선생님');
  });

  it('같은 판을 다시(같은 분 끔) 올려도 같은 한 줄(되풀이는 그대로, 같은 분 두 번 없음)', () => {
    const l = new FakeList();
    l.upload(v1(), MON_0900);
    const a = l.upload(v2(), WED_1500, { off: ['선생A'] });
    const b = l.upload(v2(), WED_1500, { off: ['선생A'] });
    expect(offLines(b.confirm)).toEqual(offLines(a.confirm));
    expect(count(offLines(b.confirm).join('\n'), '선생A')).toBe(2);
  });
});

// ---------------------------------------------------------------- (라) 원래 선생님만인 끈 분의 새 빠짐

describe('(라) 원래 선생님만인 끈 분은 그날 예약 목록 어느 알림에도 없는 새 빠짐만 이름·날짜로', () => {
  /** 월 판: 선생D 목 1교시 104반 빠짐(원래 선생님만), 선생C가 들어감 */
  const v1 = (): IChangeSet => book({ 선생D: { 3: { 1: '' } }, 선생C: { 3: { 1: '104 과학' } } }, undefined, WEEK, MON_0900);
  /** 수 누적 판: + 선생D 금 2교시 104반 빠짐, 선생E가 들어감 */
  const v2 = (): IChangeSet => book({ 선생D: { 3: { 1: '' }, 4: { 2: '' } }, 선생C: { 3: { 1: '104 과학' } }, 선생E: { 4: { 2: '104 과학' } } });

  it('월요일에 안내한 선생D·선생C·담임K를 끄고 새 금 빠짐이 더해진 판: 선생D 금이 이름·날짜로, 목(이미 담임 알림에 있음)은 없음', () => {
    const l = new FakeList();
    l.upload(v1(), MON_0900);
    expect(l.rows.some((r) => r.fields.ToEmail === mail.선생D)).toBe(false);
    const u = l.upload(v2(), WED_1500, { off: ['선생D', '선생C', '담임K'] });
    const added = u.protectGone.filter((x) => x.added).map((x) => `${x.email}|${x.date}`);
    expect(added).toContain(k('선생D', FRI));
    expect(added).not.toContain(k('선생D', THU));
    expect(offLines(u.confirm).join('\n')).toContain('12/11 선생D');
  });

  it('같은 월 판을 수요일에 다시 올리며 선생D만 끔: 아무 말 없음(빠짐이 담임 알림에 그대로 있음)', () => {
    const l = new FakeList();
    l.upload(v1(), MON_0900);
    const u = l.upload(v1(), WED_1500, { off: ['선생D'] });
    expect(u.protectGone).toEqual([]);
    expect(u.confirm).not.toContain('받는 사람에서 끈 선생님');
  });

  it('빠짐을 목 1교시 → 금 2교시로 옮긴 고친 판: 선생D 금이 이름·날짜로', () => {
    const l = new FakeList();
    l.upload(v1(), MON_0900);
    const u = l.upload(book({ 선생D: { 4: { 2: '' } }, 선생E: { 4: { 2: '104 과학' } } }), WED_1500, { off: ['선생D', '선생C', '담임K'] });
    expect(u.protectGone.filter((x) => x.added).map((x) => `${x.email}|${x.date}`)).toContain(k('선생D', FRI));
  });

  it('보강 엑셀(결강 선생D, 원래 선생님만)을 다시 올리며 선생D를 끔: 보강 선생님 알림에 있어 아무 말 없음', () => {
    const l = new FakeList();
    const c = (): IChangeSet => cover('선생D', [['12.10', '1', '104', '과학', '선생C']], MON_0900);
    l.upload(c(), MON_0900);
    const u = l.upload(c(), MON_0900, { off: ['선생D'] });
    expect(u.protectGone).toEqual([]);
  });
});

// ---------------------------------------------------------------- (마) 확인 창의 끈 분 몫

describe('(마) 확인 창의 끈 분 몫은 confirmProtect로 정하고 화면은 통째로 넘김', () => {
  const base = { n: 1, attach: false, remindCount: 0, already: 0, todaySkipped: false };
  const gone = [{ id: '+j@x|x', name: '담임J', email: 'j@x', date: FRI, from: [], added: true }];

  it('목록을 못 읽음 + 끈 분 있음: 견주지 않고(gone을 부르지 않음) 한 줄, 이름 없음', () => {
    let called = 0;
    const p = confirmProtect(true, 2, () => {
      called++;
      return gone;
    });
    expect(p).toEqual({ protectUnread: true, protectGone: [] });
    expect(called).toBe(0);
    const t = sendConfirmText({ ...base, ...p });
    expect(t).toContain(`• ${PROTECT_UNREAD_TEXT}`);
    expect(t).not.toContain('담임J');
  });

  it('목록을 못 읽음 + 끈 분 없음: 줄 없음. 읽었으면 견준 결과를 그대로', () => {
    expect(sendConfirmText({ ...base, ...confirmProtect(true, 0, () => gone) })).not.toContain(PROTECT_UNREAD_TEXT);
    const p = confirmProtect(false, 1, () => gone);
    expect(p).toEqual({ protectUnread: false, protectGone: gone });
    expect(sendConfirmText({ ...base, ...p })).toContain('받는 사람에서 끈 선생님 1명(12/11 담임J)은');
  });

  it('화면: 읽기 실패를 받아 confirmProtect로 정하고, 확인 창에 그 결과를 통째로 넘김', () => {
    const v = readSrc('components/ClassChangeView.tsx');
    expect(v).toContain('protect = confirmProtect(unread, protectItems().length, () => protectGoneOf(queued, at));');
    expect(v).toMatch(/pruned,\s+\.\.\.protect,\s+goneSrc,/);
    expect(v).not.toContain('protectUnread = unread');
  });
});

// ---------------------------------------------------------------- 화면 글

describe('화면 글', () => {
  it('내부 번호 없음, 버전 그대로', () => {
    const texts = protectGoneLines(
      [
        { name: '선생E', date: THU, from: [], changed: true },
        { name: '담임J', date: THU, from: ['변경|선생A'], only: true },
        { name: '선생A', date: FRI, from: [], added: true },
        { name: '담임K', date: THU, from: [], changed: true, sent: true }
      ],
      true
    ).join('\n');
    expect(texts).not.toMatch(/R\d{2}[A-Z]?-?\d?|round\d/i);
    expect(JSON.parse(readSrc('../../../package.json')).version).toBe('2.4.11');
  });
});
