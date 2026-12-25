/**
 * @jest-environment jsdom
 */
/**
 * 10회차 g6 시험(마무리·인수인계. 가짜 값만 씀. 실제 학교 시스템에는 보내지 않는다. 이름·메일은 지어낸 값)
 *  R10X-1  배포 순서 맨 앞 ⓪(흐름 월~일·0~23·SentAt), 인수인계 문서 네 곳
 *  R10X-2·7·11  다시 보내기: 지난 날·23:50 뒤·같은 알림이 따로 있는 줄은 빼고, 알림 날은 옮기지 않음
 *  R10X-3  시험 감독이 아닌 화면에서는 보낸 기록을 고를 수 없음
 *  R10X-4  7:20 뒤 올린 오늘 수업 변경은 '보내지 않음'으로 보임
 *  R10X-5  상담 기록·학생 저장 멈춤 뒤 '파일 다시 읽기'
 *  R10X-6  앞 평일로 당겨 건 주말 당번 알림이 오늘이거나 이미 갔으면 다시 걸지 않음(두 통 방지)
 *  R10X-8  '오늘 당번' 당일 알림은 저녁 9시 뒤에 걸지 않음
 *  R10X-9  예약 시각이 고를 수 없는 시각이면 저절로 옮김, 오늘 더 고를 시각이 없으면 안내
 *  R10X-12 말 맞추기('못 보냄'), 예전 실행기 막대 한마디
 *  R10X-13 관리 기록에 선생님 이름, SentAt 열이 없을 때 안내, 상담 기록 지우기 중복 저장 안내
 */
import * as React from 'react';
import * as fs from 'fs';
import * as path from 'path';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import {
  IRawRemind,
  IRemindLogRow,
  QUIET_SENT_AT,
  canResend,
  isExamRow,
  isClassChangeRow,
  logCounts,
  logStatus,
  resendFields,
  resendPlan,
  resendSkip,
  resendTargets,
  sentAtLabel,
  statusText,
  toLogRow,
  LOG_TABS
} from '../services/remindLog';
import { IChange, buildNotices, changeDates, changeSources, planReminders as planChangeReminders } from '../services/classChange';
import { DUTY_KINDS } from '../services/dutyBase';
import {
  IRemindFields,
  IRemindItem,
  SAME_DAY_LAST_MIN,
  keptPulled,
  planReminders,
  reconcileReminders,
  remindTitle,
  sameDayClosed,
  scheduleAdds
} from '../services/dutyRemind';
import { NO_TIME_LEFT_TEXT, earliestReserve } from '../services/timePick';
import { COUNSEL_GONE_STOP, DETAIL_BEHIND_STOP, DETAIL_RELOAD_TAIL, needsDetailReload } from '../services/myClassStore';
import { GRAPH_RUNBOOK_VERSION } from '../services/graphRunbook';
import { cleanTaskConfig, oldRunnerText } from '../services/graphRunner';
import { CHANGES_241_NOTE, DEPLOY_ORDER, FLOW_FIRST_NOTE, REMIND_LOG_NOTE, YEAR_STEPS } from '../services/yearChecklist';
import { handoverFacts } from '../services/handoverDoc';
import { APP_VERSION } from '../services/version';
import { RemindLog, resendSkipText } from './RemindLog';
import { TimePick } from './TimePick';

const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;
const ROOT = path.join(__dirname, '../../../..');
const SRC = path.join(ROOT, 'src/webparts/reportSorter');
const read = (rel: string): string => fs.readFileSync(path.join(SRC, rel), 'utf8');
const readRoot = (rel: string): string => fs.readFileSync(path.join(ROOT, rel), 'utf8');

let seq = 0;
const raw = (f: IRawRemind['fields'], id?: string): IRawRemind => ({
  id: id || String(++seq),
  fields: { NotifyDate: '2026-12-15', ToEmail: 'a@x', Message: '<p>안내</p>', ...f }
});
const row = (f: IRawRemind['fields'], id?: string): IRemindLogRow => toLogRow(raw(f, id));
const failedRow = (f: IRawRemind['fields'], id?: string): IRemindLogRow => row({ Sent: true, SendError: '실패 07:50', Tries: 3, ...f }, id);

describe('R10X-2·7·11 다시 보내기에서 빼는 줄', () => {
  const at9 = new Date(2026, 11, 15, 9, 0);
  it('알림 날이 지난 못 보냄 줄은 past로 빼고, 날을 옮기지 않는다', () => {
    const past = failedRow({ Title: '감독|2026-12-12|a@x', NotifyDate: '2026-12-12', NotifyTime: '08:00' });
    expect(resendSkip(past, [past], at9)).toBe('past');
    expect(canResend(past, [past], at9)).toBe(false);
    expect(resendFields(past, at9).fields.NotifyDate).toBe('2026-12-12');
  });
  it('밤 11시 50분이 지나 다음 10분이 내일이면 오늘 줄은 late로 뺀다(오늘 글이 내일 가지 않게)', () => {
    // 12회차(R12C-6): 저녁 9시 전 예약 시각의 오늘 줄은 밤에 night로 빠지므로, 밤 시각(22:00)으로 건 줄로 late를 본다
    const r = failedRow({ Title: '연수|t7|a@x', NotifyTime: '22:00' });
    expect(resendSkip(r, [r], new Date(2026, 11, 15, 23, 55))).toBe('late');
    expect(resendSkip(r, [r], new Date(2026, 11, 15, 23, 45))).toBeUndefined();
    const x = resendFields(r, new Date(2026, 11, 15, 23, 45));
    expect(x.fields).toMatchObject({ NotifyDate: '2026-12-15', NotifyTime: '23:50' });
    expect(x.moved).toBe(true);
  });
  it('같은 분께 같은 알림이 따로 예약 중이거나 이미 갔으면 dup으로 뺀다(수업 변경 다시 올림 등)', () => {
    const gone = failedRow({ Title: '가나 2026-12-15', ToEmail: 'A@x' }, '10');
    const again = row({ Title: '가나 2026-12-15', ToEmail: 'a@x', Sent: false }, '11');
    expect(resendSkip(gone, [gone, again], at9)).toBe('dup');
    const sent = row({ Title: '가나 2026-12-15', ToEmail: 'a@x', Sent: true, SentAt: '2026-12-15 07:31' }, '12');
    expect(resendSkip(gone, [gone, sent], at9)).toBe('dup');
    // 받는 곳이 다르면 다른 알림
    const other = row({ Title: '가나 2026-12-15', ToEmail: 'b@x', Sent: false }, '13');
    expect(resendSkip(gone, [gone, other], at9)).toBeUndefined();
  });
  it('못 보냄 줄끼리 겹치면 번호가 뒤인 줄 하나만 다시 보낸다', () => {
    const a = failedRow({ Title: '감독|2026-12-15|a@x' }, '20');
    const b = failedRow({ Title: '감독|2026-12-15|a@x' }, '21');
    const plan = resendPlan([a, b], at9);
    expect(plan.targets.map((r) => r.id)).toEqual(['21']);
    expect(plan.skipped).toEqual({ past: 0, pastAhead: 0, late: 0, night: 0, dup: 1, unsure: 0 });
  });
  it('빼는 수를 확인 창 줄로 알린다', () => {
    const t = resendSkipText({ past: 1, late: 2, dup: 3 });
    expect(t).toContain('알림 날이 지난 1건은 지난 일이라 다시 보내지 않습니다');
    expect(t).toContain('오늘 마지막 자동 보내기(밤 11시 50분)가 지나 2건은');
    expect(t).toContain('이미 간 3건은 두 번 가지 않게');
    expect(resendSkipText({ past: 0, late: 0, dup: 0 })).toBe('');
  });
  it('대상만: 예약 중·보냄은 대상이 아니다', () => {
    // 보내기 전 줄은 예약 시각 전(18:00)이면 대상이 아니다(한참 지나면 11회차부터 '안 감'으로 대상)
    const rows = [failedRow({ Title: '감독|2026-12-15|a@x' }), row({ Title: '감독|2026-12-15|b@x', NotifyTime: '18:00', Sent: false }), row({ Title: '감독|2026-12-15|c@x', Sent: true })];
    expect(resendTargets(rows, at9).map((r) => r.to)).toEqual(['a@x']);
  });
});

describe("R10X-4 7:20 뒤 올린 오늘 수업 변경 = '보내지 않음'", () => {
  it('SentAt이 보내지 않음 표시면 quiet: 칸·건수·보낸 시각 —', () => {
    const r = row({ Title: '가나 2026-12-15', Sent: true, SentAt: QUIET_SENT_AT });
    expect(logStatus(r).state).toBe('quiet');
    expect(statusText(logStatus(r))).toBe('보내지 않음(오늘 한눈에만)');
    expect(sentAtLabel(r)).toBe('—');
    expect(logCounts([r, row({ Sent: false })])).toEqual({ all: 2, waiting: 1, sent: 0, failed: 0, quiet: 1, missed: 0, unsure: 0, busy: 0 }); // 16회차 busy 칸
    expect(LOG_TABS.map((t) => t.key)).toContain('quiet');
    // quiet 줄은 다시 보내기 대상이 아니다
    expect(resendTargets([r], new Date(2026, 11, 15, 9, 0))).toEqual([]);
  });
  it('수업 변경 계획: quiet 날 새 항목은 보냄 = 예와 SentAt = 보내지 않음으로 적는다', () => {
    const D = '2026-12-15';
    const changes: IChange[] = [
      { date: D, period: 3, kind: 'cover', teacher: '김가', other: '이나', grade: 1, cls: 2 },
      { date: D, period: 3, kind: 'out', teacher: '이나', other: '김가', grade: 1, cls: 2 }
    ];
    const mail: { [n: string]: string } = { 김가: 'kim@x', 이나: 'lee@x' };
    const items = buildNotices(changes, () => undefined)
      .filter((n) => n.roles.indexOf('changed') >= 0)
      .map((n) => ({ notice: n, email: mail[n.name], dates: Object.keys(n.byDate) }));
    const p = planChangeReminders({ items, queued: [], sources: changeSources(changes), sender: '최', prune: { dates: changeDates(changes), protect: [] }, quiet: [D] });
    expect(p.add.length).toBeGreaterThan(0);
    p.add.forEach((a) => {
      expect(a.quiet).toBe(true);
      expect(a.fields).toMatchObject({ Sent: true, SentAt: QUIET_SENT_AT });
    });
    // 화면: SentAt 열이 없어 넣기가 실패하면 SentAt을 빼고 다시 넣는다(보냄 = 예는 그대로)
    const ui = read('components/ClassChangeView.tsx');
    expect(ui).toContain('ensureRemindColumns');
    expect(ui).toContain('SentAt');
  });
});

describe('R10X-3·R10X-13 예약 확인·보낸 기록 화면', () => {
  let root: Root | undefined;
  let host: HTMLDivElement;
  const flush = async (): Promise<void> => {
    for (let i = 0; i < 8; i++) {
      await act(async () => {
        await new Promise((resolve) => setTimeout(resolve, 0));
      });
    }
  };
  const box = (label: string): HTMLInputElement => {
    const b = document.body.querySelector(`input[aria-label="${label}"]`) as HTMLInputElement | null;
    if (!b) throw new Error(`고르기 칸 없음: ${label}`);
    return b;
  };
  const buttons = (): HTMLButtonElement[] => Array.prototype.slice.call(document.body.querySelectorAll('button'));
  const button = (text: string): HTMLButtonElement => {
    const b = buttons()
      .filter((x) => (x.textContent || '').indexOf(text) >= 0)
      .pop();
    if (!b) throw new Error(`단추 없음: ${text}`);
    return b;
  };
  beforeEach(() => {
    (globalThis as unknown as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
    host = document.createElement('div');
    document.body.appendChild(host);
  });
  afterEach(() => {
    act(() => {
      if (root) root.unmount();
    });
    root = undefined;
    document.body.innerHTML = '';
  });
  const teachers = [
    { name: '가나', email: 'a@x' },
    { name: '다라', email: 'b@x' },
    { name: '마바', email: 'c@x' }
  ];
  const mount = async (o: { bulk?: boolean; showKind?: boolean; rows: IRemindLogRow[]; noSentAt?: boolean; match: (r: IRemindLogRow) => boolean }): Promise<{ resend: jest.Mock }> => {
    const store = { rowsOn: jest.fn(async () => o.rows), remove: jest.fn(), resend: jest.fn(async () => ({ date: '2026-12-15', time: '14:10', moved: true })), noSentAt: o.noSentAt };
    root = createRoot(host);
    await act(async () => {
      root!.render(
        <RemindLog
          graph={{} as never}
          config={{} as never}
          what="예약"
          feature="exam"
          match={o.match}
          date="2026-12-15"
          setDate={() => undefined}
          teachers={teachers}
          canEdit
          bulk={o.bulk}
          showKind={o.showKind}
          store={store}
          now={() => new Date(2026, 11, 15, 14, 3)}
        />
      );
    });
    await flush();
    return store;
  };
  const changeRows = (): IRemindLogRow[] => [
    row({ Title: '가나 2026-12-15', ToEmail: 'a@x', Sent: true, SentAt: '2026-12-15 07:31' }),
    row({ Title: '다라 2026-12-15', ToEmail: 'b@x', Sent: false }),
    row({ Title: '마바 2026-12-15', ToEmail: 'c@x', Sent: true, SentAt: QUIET_SENT_AT })
  ];

  it('시험 감독이 아닌 화면: 보낸 기록·보내지 않음 줄은 고를 수 없고, 보내기 전 줄만 고른다', async () => {
    await mount({ rows: changeRows(), match: isClassChangeRow });
    expect(box('가나 고르기').disabled).toBe(true);
    expect(box('마바 고르기').disabled).toBe(true);
    expect(box('다라 고르기').disabled).toBe(false);
    expect(document.body.textContent).toContain('보낸 기록은 여기서 지우지 않습니다');
    // 보내지 않음 칸은 건수가 있을 때 보이고 설명이 붙는다
    expect(document.body.textContent).toContain('보내지 않음 1');
    expect(document.body.textContent).toContain("'보내지 않음'은 아침 알림 시각이 지난 뒤 올린 오늘 수업 변경이라");
  });

  it('시험 감독(bulk) 화면은 보낸 기록도 골라 지울 수 있다', async () => {
    await mount({ bulk: true, match: isExamRow, rows: [row({ Title: '감독|2026-12-15|a@x', ToEmail: 'a@x', Sent: true, SentAt: '2026-12-15 07:31' })] });
    expect(box('가나 고르기').disabled).toBe(false);
    expect(document.body.textContent).not.toContain('보낸 기록은 여기서 지우지 않습니다');
    // 보내지 않음이 없으면 그 칸은 숨긴다
    expect(document.body.textContent).not.toContain('보내지 않음 0');
  });

  it('SentAt 열이 없는 목록이면 관리 화면은 안내 막대(관리 › 알림·자동화를 열고 흐름에 SentAt), 선생님 화면은 한 줄(13회차 R13U-7)', async () => {
    await mount({ rows: changeRows(), match: isClassChangeRow, noSentAt: true, showKind: true });
    const t = document.body.textContent || '';
    expect(t).toContain('보낸 시각(SentAt) 열이 없어');
    expect(t).toContain('관리 › 알림·자동화를 한 번 열어');
    act(() => root!.unmount());
    document.body.innerHTML = '';
    host = document.createElement('div');
    document.body.appendChild(host);
    await mount({ rows: changeRows(), match: isClassChangeRow, noSentAt: true });
    const u = document.body.textContent || '';
    expect(u).toContain('실제 보낸 시각은 관리자가 설정을 마치면 보입니다');
    expect(u).not.toContain('보낸 시각(SentAt) 열이 없어');
  });

  it('다시 보내기 확인 창: 뺀 줄 수와 같은 줄을 다시 예약한다는 말, 뺀 줄은 다시 예약하지 않음', async () => {
    const rows = [
      failedRow({ Title: '감독|2026-12-15|a@x', ToEmail: 'a@x', NotifyTime: '07:30' }, '31'),
      failedRow({ Title: '감독|2026-12-15|b@x', ToEmail: 'b@x', NotifyTime: '07:30' }, '32'),
      row({ Title: '감독|2026-12-15|b@x', ToEmail: 'b@x', NotifyTime: '18:00', Sent: false }, '33')
    ];
    const store = await mount({ bulk: true, match: isExamRow, rows });
    expect(document.body.textContent).toContain('못 보냄·안 감 가운데 1건은 다시 보내지 않습니다');
    await act(async () => {
      button('못 보낸 분께 다시 보내기(1)').click();
    });
    await flush();
    const t = document.body.textContent || '';
    expect(t).toContain('같은 분께 같은 알림이 따로 걸려 있거나 이미 간 1건은');
    expect(t).toContain('새 줄을 더하지 않고 같은 줄을 다시 예약하며');
    await act(async () => {
      button('다시 보내기').click();
    });
    await flush();
    expect(store.resend).toHaveBeenCalledTimes(1);
    expect((store.resend.mock.calls as unknown as [IRemindLogRow][])[0][0].id).toBe('31');
  });

  // '관리 › 알림·자동화 기록도 받는 분을 이름으로 보이게 선생님 명단을 넘긴다'는 소스 글자 비교 대신 그려 보는 시험으로 옮김(round12g5, R12C-13)
});

describe('R10X-6 앞 평일로 당겨 건 주말 당번 알림(두 통 방지)', () => {
  const kind = 'lunch';
  // 2026-12-19(토) 당번, 예전 판이 2026-12-18(금)로 당겨 건 당일 알림
  const title = remindTitle({ cc: false, kind, date: '2026-12-19', before: 0, rest: '자리 1' });
  const plan: IRemindFields[] = [{ Title: title, NotifyDate: '2026-12-19', ToEmail: 'a@x', Message: '<p>오늘 당번</p>', Sent: false, Sender: '담당' }];
  const pulled = (o: Partial<IRemindItem> = {}): IRemindItem => ({
    cc: false,
    kind,
    date: '2026-12-19',
    before: 0,
    rest: '자리 1',
    id: 'p1',
    title,
    notifyDate: '2026-12-18',
    to: 'A@x',
    sent: false,
    message: '<p>내일 당번</p>',
    ...o
  });
  it('오늘(금) 갈 차례인 당겨 건 알림은 그대로 두고 토요일 알림을 더하지 않는다', () => {
    const r = reconcileReminders([pulled()], plan, '2026-12-18', '2026-12-19');
    expect(r.add).toEqual([]);
    expect(r.remove).toEqual([]);
    expect(r.kept).toBe(1);
  });
  it('이미 간(보냄) 당겨 건 알림이 있으면 토요일 알림을 더하지 않는다', () => {
    const r = reconcileReminders([pulled({ sent: true })], plan, '2026-12-19', '2026-12-20');
    expect(r.add).toEqual([]);
    expect(keptPulled(plan[0], [pulled({ sent: true })], '2026-12-20')!.id).toBe('p1');
  });
  it('아직 앞날(내일 이후)이면 예전처럼 토요일 알림으로 바꿔 끼운다', () => {
    const r = reconcileReminders([pulled()], plan, '2026-12-16', '2026-12-17');
    expect(r.add.map((f) => f.NotifyDate)).toEqual(['2026-12-19']);
    expect(r.remove).toEqual(['p1']);
  });
  it("같은 기간 '예약하기'(scheduleAdds)도 오늘 갈 당겨 건 알림이 있으면 더하지 않는다", () => {
    expect(scheduleAdds(plan, [pulled()], '2026-12-19')).toEqual({ adds: [], same: 1 });
    expect(scheduleAdds(plan, [pulled()], '2026-12-17').adds.length).toBe(1);
  });
});

describe("R10X-8 '오늘 당번' 당일 알림은 저녁 9시까지", () => {
  const kind = DUTY_KINDS[0];
  const entry = { name: '가나', slot: '자리 1', email: 'a@x', desc: '' };
  const run = (now: Date, befores: number[] = [0]): ReturnType<typeof planReminders> =>
    planReminders({
      kind,
      befores,
      cc: [],
      today: '2026-12-15',
      sender: '담당',
      off: () => false,
      html: () => 'h',
      ccHtml: () => 'c',
      days: [
        { date: '2026-12-15', entries: [entry] },
        { date: '2026-12-16', entries: [entry] }
      ],
      sameDay: { today: '2026-12-15', now }
    });
  it('마감은 21:00', () => {
    expect(SAME_DAY_LAST_MIN).toBe(21 * 60);
    expect(sameDayClosed(new Date(2026, 11, 15, 20, 59))).toBe(false);
    expect(sameDayClosed(new Date(2026, 11, 15, 21, 0))).toBe(true);
  });
  it('저녁 9시 전에는 오늘 당일 알림을 걸고, 뒤에는 걸지 않는다(내일 것은 그대로)', () => {
    expect(run(new Date(2026, 11, 15, 20, 50)).items.map((x) => x.NotifyDate)).toEqual(['2026-12-15', '2026-12-16']);
    const late = run(new Date(2026, 11, 15, 21, 5));
    expect(late.items.map((x) => x.NotifyDate)).toEqual(['2026-12-16']);
    expect(late.past).toBe(1);
  });
  it("'며칠 전' 알림은 저녁 9시와 상관없다", () => {
    expect(run(new Date(2026, 11, 15, 22, 0), [1]).items.map((x) => x.NotifyDate)).toEqual(['2026-12-15']);
  });
  // 지도 당번 화면이 지금 시각을 넘기는지는 11회차(R11C-10)부터 글자 대신 화면 동작으로 본다(round11g1.test.tsx '저녁 9시가 지나 예약하기')
});

describe('R10X-9 예약 시각 칸', () => {
  let root: Root | undefined;
  let host: HTMLDivElement;
  beforeEach(() => {
    (globalThis as unknown as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
    host = document.createElement('div');
    document.body.appendChild(host);
  });
  afterEach(() => {
    act(() => {
      if (root) root.unmount();
    });
    root = undefined;
    document.body.innerHTML = '';
  });
  const mount = async (p: { value: string; min?: string; disabled?: boolean }): Promise<jest.Mock> => {
    const onChange = jest.fn();
    root = createRoot(host);
    await act(async () => {
      root!.render(<TimePick value={p.value} min={p.min} disabled={p.disabled} onChange={onChange} />);
    });
    return onChange;
  };
  it('고를 수 없는 시각(지난 시각)이면 고를 수 있는 첫 시각으로 저절로 옮긴다', async () => {
    const onChange = await mount({ value: '07:30', min: '14:20' });
    expect(onChange).toHaveBeenCalledWith('14:20');
  });
  it('고를 수 있는 시각이거나 칸이 꺼져 있으면 그대로', async () => {
    expect(await mount({ value: '15:00', min: '14:20' })).not.toHaveBeenCalled();
    act(() => root!.unmount());
    root = undefined;
    expect(await mount({ value: '07:30', min: '14:20', disabled: true })).not.toHaveBeenCalled();
  });
  it('밤 11시 40분 뒤 오늘은 고를 시각이 없어 칸을 끄고 안내한다', () => {
    expect(earliestReserve(new Date(2026, 11, 15, 23, 45))).toBeUndefined();
    expect(NO_TIME_LEFT_TEXT).toContain('지금 바로 보내기');
    // 시험 감독 화면의 안내는 11회차(R11U-4)부터 noTimeLeftText로 한 번만(round11g1 시험)
    const ui = read('components/ExamView.tsx');
    expect(ui).toContain('disabled={noTimeLeft}');
    expect(ui).toContain('noTimeLeftText(');
  });
});

describe('R10X-5·R10X-12·R10X-13 막대·멈춤 글', () => {
  it('예전 실행기(v23) + 학생 명단 맞추기 켬: 켠 그대로 다시 준비 + 되도록 오늘', () => {
    const cfg = cleanTaskConfig({ admins: ['a@x'], driveId: 'D', adminFolderId: 'A', savedBy: '관리자A', runbookVersion: 23, features: { roster: { on: true } } });
    const t = oldRunnerText(cfg, GRAPH_RUNBOOK_VERSION, false)!;
    expect(t).toContain('학생 명단 맞추기는 끄지 않아도 됩니다');
    expect(t).toContain('정식 이름으로 적힌 전입생 줄을 하나 더 넣을 수 있으니 되도록 오늘 다시 준비해 주세요');
  });
  it("상담 기록 저장 멈춤 글은 '파일 다시 읽기'로 끝나고, 화면이 그 링크를 보인다", () => {
    expect(needsDetailReload(DETAIL_BEHIND_STOP({ counsels: 1, students: 0 }))).toBe(true);
    expect(needsDetailReload(COUNSEL_GONE_STOP)).toBe(true);
    expect(needsDetailReload('저장하지 못했습니다')).toBe(false);
    expect(needsDetailReload(undefined)).toBe(false);
    expect(DETAIL_RELOAD_TAIL).toContain("'파일 다시 읽기'");
    const ui = read('components/MyClassView.tsx');
    expect(ui).toContain('function ReloadNote');
    expect(ui).toContain('🔄 파일 다시 읽기');
    expect(ui).toContain('refreshDetail');
    expect(ui).toContain('앞의 저장이 끝나지 않았습니다. 잠시 뒤 다시 해 주세요.');
  });
  it("화면 말 맞춤: 흐름이 멈춘 줄은 '못 보냄'(예전 '안 감'을 쓰지 않음)", () => {
    // 12회차: '안 감'은 지난 날인데 보내기 전인 줄(g4 기록과 같은 뜻)에만 쓴다. 멈춘 줄은 여전히 '못 보냄'
    const missedOnly = (t: string): string => t.split(['⚠ 안 감 $', '{missed}건'].join('')).join('');
    for (const f of ['components/DutyView.tsx', 'components/RemindQueueView.tsx', 'components/AdminView.tsx']) expect(missedOnly(read(f))).not.toContain('⚠ 안 감');
    expect(read('components/RemindQueueView.tsx')).toContain('⚠ 못 보냄');
  });
});

describe('R10X-1 인수인계: 배포 순서 맨 앞 ⓪, 네 곳에 맞게', () => {
  it('배포 순서는 ⓪ 흐름(월~일·0~23·SentAt)으로 시작한다', () => {
    expect(DEPLOY_ORDER.indexOf('운영 배포 순서: ⓪')).toBe(0);
    expect(DEPLOY_ORDER.indexOf('⓪')).toBeLessThan(DEPLOY_ORDER.indexOf('① 버전 숫자 맞추기'));
    expect(FLOW_FIRST_NOTE).toContain('월~일');
    expect(FLOW_FIRST_NOTE).toContain('0~23');
    expect(FLOW_FIRST_NOTE).toContain('SentAt');
  });
  it('2.4.1에서 바뀐 것: 체크리스트 배포 항목과 인수인계 문서에 같은 글', () => {
    const deploy = YEAR_STEPS.find((s) => s.id === 'deploy')!;
    expect(JSON.stringify(deploy)).toContain(JSON.stringify(CHANGES_241_NOTE).slice(1, -1));
    const facts = handoverFacts({ rootFolder: '보고서', dataFolder: 'D', appRootFolder: 'R' });
    expect(facts.find((f) => f.label === '2.4.1에서 바뀐 것')!.value).toBe(CHANGES_241_NOTE);
    for (const w of ['정식 이름', '커넥터 키', 'v24', '켠 그대로', '상담 기록', '날짜', '0~23', '보낸 기록', 'SentAt', '저녁 9시'])
      expect(CHANGES_241_NOTE).toContain(w);
    expect(REMIND_LOG_NOTE).toContain('알림 날은 옮기지 않음');
  });
  it('README·관리 안내·release.yml에도 ⓪이 있다', () => {
    const readme = readRoot('README.md');
    // 11회차 R11F-3: 운영 배포 뒤라 '처음 올릴 때'가 아니라 '2.4.1부터 필요한 확인'
    expect(readme).toContain('0. **예약 알림 흐름 확인**(2.4.1부터 필요');
    expect(readme).toContain('### 2.4.1에서 바뀐 것(짧게');
    expect(readme.indexOf('예약 알림 흐름 확인')).toBeLessThan(readme.indexOf('1. **버전 숫자 맞추기**'));
    const yml = readRoot('.github/workflows/release.yml');
    expect(yml).toContain("#  ⓪ (흐름 확인: 2.4.1부터 필요, 2.4.1은 2026-12-15 운영 반영. 배포 전마다·흐름을 새로 만들었을 때) Power Automate 흐름 '예약 알림 보내기'");
    expect(yml).toContain('운영 배포 순서: ⓪');
    const guide = read('components/AdminGuide.tsx');
    expect(guide).toContain('운영 배포 순서 ⓪');
    expect(guide).toContain('저녁 9시까지');
  });
});

describe('버전 2.4.3', () => {
  it('네 곳이 같은 2.4.3', () => {
    expect(APP_VERSION).toBe('2.4.26');
    const pkg = JSON.parse(readRoot('package.json'));
    const lock = JSON.parse(readRoot('package-lock.json'));
    const sol = JSON.parse(readRoot('config/package-solution.json'));
    expect(pkg.version).toBe('2.4.26');
    expect(lock.version).toBe('2.4.26');
    expect(lock.packages[''].version).toBe('2.4.26');
    expect(sol.solution.version).toBe('2.4.26.0');
    expect(sol.solution.features.map((f: { version: string }) => f.version)).toEqual(['2.4.26.0']);
  });
});
