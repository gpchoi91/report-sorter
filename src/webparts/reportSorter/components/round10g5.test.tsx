/**
 * @jest-environment jsdom
 */
/**
 * 10회차 g5 시험(가짜 값만 씀. 실제 학교 시스템에는 보내지 않는다. 이름·메일은 지어낸 값)
 *  A. 흐름 '예약 알림 보내기'가 매일(토·일 포함) 도는 것에 맞춤: 주말 당번 당일 알림은 그날, 주말 예약 허용, 안내 문구
 *  B. 예약 확인·보낸 기록: 상태 나누기(예약 중/보냄/못 보냄), 건수, 다시 보내기 대상·시각, 보낸 시각 없는 예전 줄, 종류별 거르기
 */
import * as React from 'react';
import * as fs from 'fs';
import * as path from 'path';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import {
  IRawRemind,
  IRemindLogRow,
  SENT_AT_EXPR,
  canResend,
  dutyRowMatch,
  filterLog,
  isClassChangeRow,
  isExamRow,
  logCounts,
  logStartDate,
  logStatus,
  nextSlot,
  recipientLabel,
  remindKindOf,
  resendFields,
  resendTargets,
  sentAtLabel,
  statusText,
  toLogRow,
  trainingRowMatch
} from '../services/remindLog';
import { REMIND_COLUMNS, offDayWarnings } from '../services/classChange';
import { toQueued } from '../services/remindQueue';
import { DUTY_KINDS } from '../services/dutyBase';
import { planReminders, outdatedWeekendReminders, firstNotifyDay, IRemindItem } from '../services/dutyRemind';
import { canReserve } from '../services/timePick';
import { RemindLog } from './RemindLog';

const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;
const SRC = path.join(__dirname, '../../../../src/webparts/reportSorter');
const read = (rel: string): string => fs.readFileSync(path.join(SRC, rel), 'utf8');

let seq = 0;
const raw = (f: IRawRemind['fields']): IRawRemind => ({ id: String(++seq), fields: { NotifyDate: '2026-12-15', ToEmail: 'a@x', Message: '<p>안내</p>', ...f } });
const row = (f: IRawRemind['fields']): IRemindLogRow => toLogRow(raw(f));

describe('B. 상태 나누기(예약 중 / 보냄 / 못 보냄)', () => {
  it('보냄 = 아니요면 예약 중, 실패한 적 있으면 다시 시도 중(n/3)', () => {
    expect(logStatus(row({ Title: '감독|2026-12-15|a@x', Sent: false })).state).toBe('waiting');
    const r = row({ Title: '감독|2026-12-15|a@x', Sent: false, SendError: '실패 07:30', Tries: 1 });
    expect(logStatus(r)).toEqual({ state: 'waiting', failures: 1, reason: '실패 07:30' });
    expect(statusText(logStatus(r))).toBe('예약 중 · 다시 시도 중(1/3)');
  });
  it('보낸 시각이 있으면 보냄 · 몇 번째 시도(실패 횟수 + 1)', () => {
    const r = row({ Title: '감독|2026-12-15|a@x', Sent: true, SentAt: '2026-12-15 07:31' });
    expect(logStatus(r)).toEqual({ state: 'sent', attempt: 1 });
    // 11회차 R11U-3: 1번째 시도는 횟수를 적지 않는다
    expect(statusText(logStatus(r))).toBe('보냄');
    const r2 = row({ Title: '감독|2026-12-15|a@x', Sent: true, SendError: '실패 07:30', Tries: 2, SentAt: '2026-12-15 07:51' });
    expect(statusText(logStatus(r2))).toBe('보냄 · 3번째 시도');
  });
  it('보낸 시각이 없는 예전 줄: 실패 1~2번 뒤 보냄 = 예면 보냄(실패 쪽은 3번째에만 보냄 = 예), 3번이면 못 보냄', () => {
    expect(logStatus(row({ Sent: true, SendError: '실패 07:30', Tries: 1 }))).toEqual({ state: 'sent', attempt: 2, noTime: true });
    const gone = row({ Sent: true, SendError: '실패 07:50', Tries: 3 });
    expect(logStatus(gone)).toEqual({ state: 'failed', failures: 3, reason: '실패 07:50' });
    // 11회차 R11U-6: '실패'가 두 번 나오지 않게
    expect(statusText(logStatus(gone))).toBe('못 보냄 · 3번 실패(마지막 07:50)');
    // 실패 횟수 열이 없던 예전 줄은 못 보냄으로(예전 화면과 같음)
    expect(logStatus(row({ Sent: true, SendError: '실패 07:50' })).state).toBe('failed');
    expect(logStatus(row({ Sent: true })).state).toBe('sent');
  });
  it('보낸 시각 칸: 없으면 —, 같은 날이면 HH:mm, 다른 날이면 M/D HH:mm', () => {
    expect(sentAtLabel(row({ Sent: true }))).toBe('—');
    expect(sentAtLabel(row({ Sent: true, SentAt: '2026-12-15 07:31' }))).toBe('07:31');
    expect(sentAtLabel(row({ Sent: true, SentAt: '2026-12-16 00:01' }))).toBe('12/16 00:01');
  });
  it('건수와 거르기', () => {
    const rows = [
      row({ Sent: false }),
      row({ Sent: false, SendError: '실패 07:30', Tries: 1 }),
      row({ Sent: true, SentAt: '2026-12-15 07:31' }),
      row({ Sent: true, SendError: '실패 07:30', Tries: 1 }),
      row({ Sent: true, SendError: '실패 07:50', Tries: 3 })
    ];
    expect(logCounts(rows)).toEqual({ all: 5, waiting: 2, sent: 2, failed: 1, quiet: 0, missed: 0, unsure: 0, busy: 0 }); // 16회차(R16U-2): busy 칸 더함
    expect(filterLog(rows, 'failed').map((r) => r.id)).toEqual([rows[4].id]);
    expect(filterLog(rows, 'all').length).toBe(5);
  });
  it('예약 시간이 비면 07:30, 받는 분: 채널이면 채널 게시, 명단 이름, 수업 변경은 제목 이름, 모르면 메일', () => {
    expect(row({ Title: '감독채널|2026-12-15', ToEmail: 'channel|t|c' }).time).toBe('07:30');
    expect(row({ NotifyTime: '9:10' }).time).toBe('09:10');
    expect(recipientLabel(row({ Title: '감독채널|2026-12-15', ToEmail: 'channel|t|c' }))).toBe('📢 채널 게시');
    expect(recipientLabel(row({ Title: '감독|2026-12-15|a@x' }), [{ name: '가나', email: 'A@x' }])).toBe('가나');
    expect(recipientLabel(row({ Title: '가나다 2026-12-15', ToEmail: 'z@x' }))).toBe('가나다');
    expect(recipientLabel(row({ Title: '연수|7|z@x', ToEmail: 'z@x' }))).toBe('z@x');
  });
});

describe('B. 다시 보내기 대상·시각', () => {
  const today = '2026-12-15';
  it('못 보냄 줄만(예약 중·보냄은 아님), 지난 날 오늘 한눈에는 그날 내용이라 빼기', () => {
    const failed = row({ Title: '감독|2026-12-15|a@x', Sent: true, SendError: '실패', Tries: 3 });
    // 예약 시각 전(18:00)인 다시 시도 중 줄은 대상이 아니다(시각이 한참 지난 줄은 11회차부터 '안 감'으로 대상)
    const waiting = row({ Title: '감독|2026-12-15|b@x', NotifyTime: '18:00', Sent: false, SendError: '실패', Tries: 1 });
    const sent = row({ Title: '감독|2026-12-15|c@x', Sent: true });
    const oldDigest = row({ Title: '한눈에|a@x|2026-12-14', NotifyDate: '2026-12-14', Sent: true, SendError: '실패', Tries: 3 });
    const todayDigest = row({ Title: '한눈에|a@x|2026-12-15', Sent: true, SendError: '실패', Tries: 3 });
    const all = [failed, waiting, sent, oldDigest, todayDigest];
    const now = new Date(2026, 11, 15, 9, 0);
    expect(today).toBe('2026-12-15');
    expect(resendTargets(all, now).map((r) => r.id)).toEqual([failed.id, todayDigest.id]);
    expect(canResend(oldDigest, all, now)).toBe(false);
  });
  it('지난 시각이면 가까운 다음 10분, 실패 표시·횟수 지우고 보내기 전으로', () => {
    const r = row({ Title: '감독|2026-12-15|a@x', NotifyTime: '07:30', Sent: true, SendError: '실패 07:50', Tries: 3 });
    const x = resendFields(r, new Date(2026, 11, 15, 14, 3));
    expect(x.moved).toBe(true);
    expect(x.fields).toEqual({ Sent: false, SendError: '', Tries: 0, NotifyDate: '2026-12-15', NotifyTime: '14:10' });
    // 10분 단위 바로 그 시각이면 다음 10분
    expect(nextSlot(new Date(2026, 11, 15, 14, 10))).toEqual({ date: '2026-12-15', time: '14:20' });
    // 자정 넘기면 다음 날 00:00
    expect(nextSlot(new Date(2026, 11, 15, 23, 55))).toEqual({ date: '2026-12-16', time: '00:00' });
  });
  it('알림 날은 옮기지 않는다(지난 날 줄은 다시 보내기에서 빠짐, 10회차 g6 R10X-7), 아직 안 온 시각은 그대로', () => {
    const past = row({ NotifyDate: '2026-12-12', NotifyTime: '08:00', Sent: true, SendError: '실패', Tries: 3 });
    expect(resendFields(past, new Date(2026, 11, 15, 9, 0)).fields).toMatchObject({ NotifyDate: '2026-12-12', NotifyTime: '08:00' });
    expect(resendTargets([past], new Date(2026, 11, 15, 9, 0))).toEqual([]);
    const later = row({ NotifyDate: '2026-12-15', NotifyTime: '18:00', Sent: true, SendError: '실패', Tries: 3 });
    const y = resendFields(later, new Date(2026, 11, 15, 9, 0));
    expect(y.moved).toBe(false);
    expect(y.fields).toMatchObject({ NotifyDate: '2026-12-15', NotifyTime: '18:00' });
  });
  it('수업 변경 대기열도 같은 규칙: 한두 번 실패 뒤 간 알림은 멈춘 알림(gaveUp)이 아니다', () => {
    const items = [
      { id: '1', fields: { Title: '가나 2026-12-15', NotifyDate: '2026-12-15', ToEmail: 'a@x', Message: '· 1교시', Sent: true, SendError: '실패 07:30', Tries: 1 } },
      { id: '2', fields: { Title: '다라 2026-12-15', NotifyDate: '2026-12-15', ToEmail: 'b@x', Message: '· 2교시', Sent: true, SendError: '실패 07:50', Tries: 3 } }
    ];
    const q = toQueued(items, '2026-12-15');
    expect(q.map((x) => x.id)).toEqual(['2']);
    expect(q[0].gaveUp).toBe(true);
  });
});

describe('B. 종류별 거르기', () => {
  it('제목으로 종류를 나눈다', () => {
    expect(remindKindOf('감독|2026-12-15|a@x')).toBe('exam');
    expect(remindKindOf('감독채널|2026-12-15')).toBe('examChannel');
    expect(remindKindOf('당번|lunch|2026-12-19|0|지도 1')).toBe('duty');
    expect(remindKindOf('당번사본|lunch|2026-12-19|0|m@x')).toBe('dutyCc');
    expect(remindKindOf('한눈에|a@x|2026-12-15')).toBe('digest');
    expect(remindKindOf('연수|t7|a@x')).toBe('training');
    expect(remindKindOf('가나 2026-12-15')).toBe('classChange');
    expect(remindKindOf('무엇')).toBe('other');
  });
  it('화면마다 자기 종류만: 시험 감독·수업 변경·지도별 당번·연수 하나', () => {
    const rows = [
      row({ Title: '감독|2026-12-15|a@x' }),
      row({ Title: '감독채널|2026-12-15', ToEmail: 'channel|t|c' }),
      row({ Title: '가나 2026-12-15' }),
      row({ Title: '당번|lunch|2026-12-19|0|지도 1' }),
      row({ Title: '당번사본|lunch|2026-12-19|0|m@x' }),
      row({ Title: '당번|gate|2026-12-19|0|정문' }),
      row({ Title: '연수|t7|a@x' }),
      row({ Title: '연수|t8|a@x' }),
      row({ Title: '한눈에|a@x|2026-12-15' })
    ];
    const titles = (f: (r: IRemindLogRow) => boolean): string[] => rows.filter(f).map((r) => r.title);
    expect(titles(isExamRow)).toEqual(['감독|2026-12-15|a@x', '감독채널|2026-12-15']);
    expect(titles(isClassChangeRow)).toEqual(['가나 2026-12-15']);
    expect(titles(dutyRowMatch('lunch'))).toEqual(['당번|lunch|2026-12-19|0|지도 1', '당번사본|lunch|2026-12-19|0|m@x']);
    expect(titles(trainingRowMatch('t7'))).toEqual(['연수|t7|a@x']);
  });
  it('연수 기록을 처음 열 날: 오늘까지 가장 최근 독촉 날, 없으면 다음 날', () => {
    expect(logStartDate(['2026-12-10', '2026-12-14', '2026-12-18'], '2026-12-15')).toBe('2026-12-14');
    expect(logStartDate(['2026-12-18', '2026-12-17'], '2026-12-15')).toBe('2026-12-17');
    expect(logStartDate([], '2026-12-15')).toBe('2026-12-15');
  });
  it('예약 알림 넣는 모든 화면에 공용 기록을 넣었다', () => {
    expect(read('components/ExamView.tsx')).toContain('<RemindLog');
    expect(read('components/ExamView.tsx')).not.toContain('function ReservedList');
    expect(read('components/ClassChangeView.tsx')).toContain('match={isClassChangeRow}');
    expect(read('components/DutyView.tsx')).toContain('match={dutyRowMatch(kind.key)}');
    expect(read('components/TrainingManage.tsx')).toContain('match={trainingRowMatch(t.id)}');
    // 화면이 따로 없는 오늘 한눈에 아침 채팅은 관리 › 알림·자동화의 모든 종류 기록에서
    expect(read('components/AdminView.tsx')).toContain('match={anyRow} showKind canEdit');
  });
});

describe('B. 보낸 시각(SentAt) 열·흐름 안내', () => {
  it('예약 알림 목록 열에 SentAt(보낸 시각)이 있고 ensureRemindColumns가 더한다', () => {
    expect(REMIND_COLUMNS.map((c) => c.name)).toContain('SentAt');
  });
  it('관리 안내: 보냄 단계에서 SentAt = 지금 한국 시각, 흐름은 매일(월~일)', () => {
    const g = read('components/AdminGuide.tsx');
    expect(SENT_AT_EXPR).toBe("formatDateTime(convertFromUtc(utcNow(),'Korea Standard Time'),'yyyy-MM-dd HH:mm')");
    // 11회차 R11F-1: 보낸 시각은 '보냄 = 예' 업데이트 뒤 따로 적는 업데이트에서(그 업데이트가 실패해도 보냄 = 예는 적히게)
    expect(g).toContain("{ k: '보낸 시각(SentAt)', where: '항목 업데이트(보낸 시각)', v: SENT_AT_EXPR }");
    // 12회차 R12F-4: 둘째 업데이트에 제목(필수 칸)·보냄도 함께
    expect(g).toContain('항목 업데이트: 보낸 시각 = 지금(제목·보냄도 함께)   ← 실행 후: 앞 업데이트 성공');
    expect(g).toContain("{ k: '제목(Title)', where: '항목 업데이트(보낸 시각)', v: \"item()?['Title']\" }");
    expect(g).not.toContain('보냄 = 예, 보낸 시각 = 지금');
    expect(g).toContain('매일(월~일 모두)');
    expect(g).not.toContain('월~금, 서울');
    expect(g).toContain('월~금만 두면 주말 예약은 흐름이 돌지 않아');
    expect(g).toContain('SentAt·Sender');
  });
});

describe('A. 흐름이 매일 도는 것에 맞춤', () => {
  const kind = DUTY_KINDS[0];
  const entry = { name: '가나', slot: '자리 1', email: 'a@x', desc: '' };
  it('주말 당번 당일 알림은 그날(토) 아침, 일요일 당번도 그날', () => {
    const p = planReminders({
      kind,
      befores: [0],
      cc: [],
      today: '2026-12-14',
      sender: '담당',
      off: () => false,
      html: () => 'h',
      ccHtml: () => 'c',
      days: [
        { date: '2026-12-19', entries: [entry] },
        { date: '2026-12-20', entries: [entry] }
      ]
    });
    expect(p.items.map((x) => x.NotifyDate)).toEqual(['2026-12-19', '2026-12-20']);
  });
  it("'며칠 전'은 그대로 학교 오는 날로 센다(월요일 당번 1일 전 = 금요일)", () => {
    const p = planReminders({ kind, befores: [1], cc: [], today: '2026-12-14', sender: '담당', off: () => false, html: () => 'h', ccHtml: () => 'c', days: [{ date: '2026-12-21', entries: [entry] }] });
    expect(p.items.map((x) => x.NotifyDate)).toEqual(['2026-12-18']);
  });
  it('예전 버전이 앞 평일로 당겨 건 주말 당일 알림은 바꿔 끼울 대상', () => {
    const base = { cc: false, kind: 'lunch', rest: '자리 1', to: 'a@x', title: 't', sent: false };
    const pulled: IRemindItem = { ...base, id: '1', date: '2026-12-19', before: 0, notifyDate: '2026-12-18' };
    const now: IRemindItem = { ...base, id: '2', date: '2026-12-19', before: 0, notifyDate: '2026-12-19' };
    expect(outdatedWeekendReminders([pulled, now]).map((x) => x.id)).toEqual(['1']);
  });
  it('주말 예약 허용: 시험 감독 예약 시각 검사는 요일을 보지 않고, 주말·쉬는 날 안내는 "그대로 갑니다"', () => {
    expect(canReserve('2026-12-19', '07:30', '2026-12-15', new Date(2026, 11, 15, 9, 0))).toBe(true);
    expect(canReserve('2026-12-20', '00:00', '2026-12-15', new Date(2026, 11, 15, 9, 0))).toBe(true);
    const w = offDayWarnings(['2026-12-19']);
    expect(w[0]).toContain('이 날에도 당일 알림이 그대로 갑니다');
    expect(w[0]).not.toContain('가지 않습니다');
    const ex = read('components/ExamView.tsx');
    expect(ex).toContain('예약 알림은 이 날에도 그대로 가니');
    expect(ex).not.toContain('주말에 돌지 않아');
    expect(read('components/ClassChangeView.tsx')).not.toContain('주말·공휴일로 표시된 날은 당일 알림이 가지 않습니다');
  });
  it('오늘 알림 첫날은 요일과 상관없이 23:40까지 오늘(토요일 밤도)', () => {
    expect(firstNotifyDay('2026-12-19', new Date(2026, 11, 19, 23, 30))).toBe('2026-12-19');
    expect(firstNotifyDay('2026-12-19', new Date(2026, 11, 19, 23, 45))).toBe('2026-12-20');
  });
  it('평일이 기능 뜻인 것은 그대로: 오늘 한눈에 아침 채팅은 평일만, 연수 독촉은 주말이면 앞 금요일', () => {
    expect(read('services/todayDigest.ts')).toContain("if (w === 0 || w === 6 || offDayOf(d)) continue;");
    expect(read('services/training.ts')).toContain('while (d.getDay() === 0 || d.getDay() === 6) d.setDate(d.getDate() - 1);');
  });
  it('안내 문서: 평일만 돈다는 말을 매일로', () => {
    const guide = read('components/AdminGuide.tsx');
    expect(guide).toContain('매일(토·일 포함) 10분마다');
    expect(guide).not.toContain('평일 10분마다');
    expect(read('services/handoverDoc.ts')).toContain('매일(반복 요일 월~일 모두)');
    expect(read('services/yearChecklist.ts')).not.toContain('흐름은 평일 하루 종일');
    expect(read('services/dutyRemind.ts')).not.toContain('흐름이 주말에 돌지 않아');
  });
});

describe('B. 예약 확인·보낸 기록 화면(가짜 목록)', () => {
  let root: Root | undefined;
  let host: HTMLDivElement;
  const flush = async (): Promise<void> => {
    for (let i = 0; i < 8; i++) {
      await act(async () => {
        await new Promise((resolve) => setTimeout(resolve, 0));
      });
    }
  };
  const buttons = (): HTMLButtonElement[] => Array.prototype.slice.call(document.body.querySelectorAll('button'));
  const button = (text: string): HTMLButtonElement => {
    const b = buttons()
      .filter((x) => (x.textContent || '').indexOf(text) >= 0)
      .pop();
    if (!b) throw new Error(`단추 없음: ${text} / ${buttons().map((x) => x.textContent).join(' | ')}`);
    return b;
  };
  const click = async (b: HTMLElement): Promise<void> => {
    await act(async () => {
      b.click();
    });
    await flush();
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

  const rows = (): IRemindLogRow[] => [
    row({ Title: '감독|2026-12-15|a@x', ToEmail: 'a@x', NotifyTime: '07:30', Sent: true, SentAt: '2026-12-15 07:31' }),
    row({ Title: '감독|2026-12-15|b@x', ToEmail: 'b@x', NotifyTime: '07:30', Sent: true, SendError: '실패 07:50', Tries: 3 }),
    row({ Title: '감독|2026-12-15|c@x', ToEmail: 'c@x', NotifyTime: '18:00', Sent: false }),
    row({ Title: '감독채널|2026-12-15', ToEmail: 'channel|t|c', NotifyTime: '07:30', Sent: true }),
    row({ Title: '가나 2026-12-15', ToEmail: 'z@x', Sent: true })
  ];
  const mount = async (store: { rowsOn: jest.Mock; remove: jest.Mock; resend: jest.Mock }, canEdit = true): Promise<void> => {
    root = createRoot(host);
    await act(async () => {
      root!.render(
        <RemindLog
          graph={{} as never}
          config={{} as never}
          what="감독 예약"
          feature="exam"
          match={isExamRow}
          date="2026-12-15"
          setDate={() => undefined}
          teachers={[
            { name: '가나', email: 'a@x' },
            { name: '다라', email: 'b@x' },
            { name: '마바', email: 'c@x' }
          ]}
          canEdit={canEdit}
          store={store}
          now={() => new Date(2026, 11, 15, 14, 3)}
        />
      );
    });
    await flush();
  };

  it('칸마다 건수, 자기 종류만, 보낸 시각 없는 줄은 —, 못 보냄 칸으로 거르기', async () => {
    const store = { rowsOn: jest.fn(async () => rows()), remove: jest.fn(), resend: jest.fn() };
    await mount(store);
    const text = (): string => document.body.textContent || '';
    expect(text()).toContain('전체 4');
    expect(text()).toContain('예약 중 1');
    expect(text()).toContain('보냄 2');
    expect(text()).toContain('못 보냄 1');
    expect(text()).not.toContain('가나다');
    expect(text()).toContain('📢 채널 게시');
    expect(text()).toContain('보냄(보낸 시각 기록 없음)');
    expect(text()).toContain('못 보냄 · 3번 실패(마지막 07:50)');
    const cells = Array.prototype.slice.call(document.body.querySelectorAll('td[data-label="실제 보낸 시각"]')).map((x: HTMLElement) => x.textContent);
    expect(cells).toContain('07:31');
    expect(cells).toContain('—');
    await click(button('못 보냄 1'));
    const names = Array.prototype.slice.call(document.body.querySelectorAll('td[data-label="받는 분"]')).map((x: HTMLElement) => x.textContent);
    expect(names).toEqual(['다라']);
  });

  it("'못 보낸 분께 다시 보내기'는 확인 창을 거쳐 못 보냄 줄만 다시 예약(지난 시각이면 다음 10분)", async () => {
    // 같은 목록은 다시 읽어도 같은 번호(11회차: 확인 뒤 다시 읽어 번호로 다시 고름)
    const data = rows();
    const store = { rowsOn: jest.fn(async () => data), remove: jest.fn(), resend: jest.fn(async () => ({ date: '2026-12-15', time: '14:10', moved: true })) };
    await mount(store);
    await click(button('못 보낸 분께 다시 보내기(1)'));
    expect(document.body.textContent).toContain('가까운 다음 10분(오늘 14:10)');
    expect(store.resend).not.toHaveBeenCalled();
    await click(button('다시 보내기'));
    expect(store.resend).toHaveBeenCalledTimes(1);
    const calls = store.resend.mock.calls as unknown as [IRemindLogRow][];
    expect(calls[0][0].to).toBe('b@x');
  });

  it('담당자가 아니면(canEdit 없음) 보기만: 고르기·취소·다시 보내기 단추 없음', async () => {
    const store = { rowsOn: jest.fn(async () => rows()), remove: jest.fn(), resend: jest.fn() };
    await mount(store, false);
    expect(buttons().some((b) => (b.textContent || '').indexOf('다시 보내기') >= 0)).toBe(false);
    expect(buttons().some((b) => (b.textContent || '').indexOf('고른 것 취소') >= 0)).toBe(false);
  });

  it('좁은 화면용: 칸마다 이름표(data-label)가 있고 화면 글은 받는 분 이름·메일을 콘솔에 찍지 않는다', async () => {
    const log = jest.spyOn(console, 'log').mockImplementation(() => undefined);
    const store = { rowsOn: jest.fn(async () => rows()), remove: jest.fn(), resend: jest.fn() };
    await mount(store);
    expect(document.body.querySelectorAll('td[data-label="상태"]').length).toBe(4);
    expect(log).not.toHaveBeenCalled();
    log.mockRestore();
    expect(read('components/ReportSorter.module.scss')).toContain('.logTable td[data-label]::before');
    expect(read('components/RemindLog.tsx')).not.toMatch(/console\./);
    expect(read('services/remindLog.ts')).not.toMatch(/console\./);
  });
});
