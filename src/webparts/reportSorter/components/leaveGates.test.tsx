/**
 * @jest-environment jsdom
 */
/* eslint-disable @typescript-eslint/no-explicit-any */
/**
 * 보내거나 저장하는 중에 화면을 옮길 때(점검 2회차 R2D-1·2, R2B-1·2, R2I-1, R2F-3): 문 하나로 창 닫기·처음 화면·탭을 함께 막고, 끝나면 반드시 풀린다.
 * 아래 '규칙' 시험은 새 화면이 이 문을 빠뜨리면 실패한다. 이름·주소는 모두 지어낸 것이다.
 */
// 새 학년도 바꾸기는 무거워 '바꾸는 중' 단추만 있는 가짜로(갈래 단추가 묻는지만 본다)
let mockSwap: (on: boolean) => void = () => undefined;
jest.mock('./AdminNewYear', () => ({
  ...jest.requireActual('./AdminNewYear'),
  NewYearTab: () => {
    const [on, setOn] = jest.requireActual('react').useState(false);
    mockSwap = setOn;
    jest.requireActual('./useLeaveGuard').useLeaveGuard(on);
    return '바꾸기 화면';
  }
}));
jest.mock('./AdminStudentAccounts', () => ({ ...jest.requireActual('./AdminStudentAccounts'), AdminStudentAccounts: () => '학생 계정 화면' }));

import * as React from 'react';
import * as fs from 'fs';
import * as path from 'path';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { TextEncoder as TE, TextDecoder as TD } from 'util';
import { FeaturePivot } from './Guide';
import { STUCK_MS, askStay, stayWhy, useLeaveGuard } from './useLeaveGuard';
import { SendChatView } from './SendChatView';
import { CircularView } from './CircularView';
import { AdminViewParts } from './AdminView';
import { PollStore } from '../services/poll';
import { CircularStore } from '../services/circular';
import * as teachersSvc from '../services/teachers';
import * as scheduleSource from '../services/scheduleSource';

Object.assign(global, { TextEncoder: (global as any).TextEncoder || TE, TextDecoder: (global as any).TextDecoder || TD });
const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;
const pause = async (ms: number): Promise<void> => {
  await act(async () => {
    await new Promise((resolve) => setTimeout(resolve, ms));
  });
};
const flush = async (n = 10): Promise<void> => {
  for (let i = 0; i < n; i++) await pause(0);
};

let root: Root | undefined;
let host: HTMLElement;
beforeEach(() => {
  (globalThis as any).IS_REACT_ACT_ENVIRONMENT = true;
  host = document.createElement('div');
  document.body.appendChild(host);
  root = createRoot(host);
  jest.spyOn(scheduleSource, 'loadSchedule').mockRejectedValue(new Error('시간표 없음'));
});
afterEach(() => {
  act(() => root!.unmount());
  document.body.innerHTML = '';
  jest.restoreAllMocks();
  // 화면이 사라지면 문도 남지 않는다(갇히지 않게)
  expect(stayWhy()).toBeUndefined();
});
const show = async (el: React.ReactElement): Promise<void> => {
  await act(async () => root!.render(el));
  await flush();
};
const text = (): string => document.body.textContent || '';
const buttons = (): HTMLButtonElement[] => Array.prototype.slice.call(document.querySelectorAll('button'));
const nameOf = (b: HTMLElement): string => (b.textContent || '').trim();
const click = async (t: string | RegExp): Promise<void> => {
  const b = buttons().filter((x) => (typeof t === 'string' ? nameOf(x) === t : t.test(nameOf(x)))).pop();
  if (!b) throw new Error(`단추 없음: ${String(t)} / ${buttons().map(nameOf).join('|')}`);
  const inDialog = !!b.closest('.ms-Dialog-main');
  await act(async () => {
    b.dispatchEvent(new MouseEvent('click', { bubbles: true }));
  });
  // 확인창이 사라질 때까지(그동안은 바깥 누르기가 막힘)
  if (inDialog) await pause(350);
  await flush();
};
const closing = (): boolean => {
  const e = new Event('beforeunload', { cancelable: true });
  window.dispatchEvent(e);
  return e.defaultPrevented;
};
const WAIT = '저장하거나 보내는 중입니다. 끝날 때까지 잠시 기다려 주세요.';

describe('문 하나로 창 닫기와 앱 안 옮기기를 함께', () => {
  function Work(p: { on: boolean | 'busy' | 'dirty' | undefined; note?: string }): React.ReactElement {
    useLeaveGuard(p.on, 'work', p.note);
    return <i />;
  }
  it('useLeaveGuard 한 줄이면 둘 다 막히고, 끝나거나 화면이 사라지면 둘 다 풀린다', async () => {
    await show(<Work on={true} />);
    expect([closing(), stayWhy()]).toEqual([true, 'busy']);
    await show(<Work on={false} />);
    expect([closing(), stayWhy()]).toEqual([false, undefined]);
    await show(<Work on="dirty" />);
    expect([closing(), stayWhy()]).toEqual([true, 'dirty']);
    await show(<Work on="busy" />);
    await show(<i />);
    expect([closing(), stayWhy()]).toEqual([false, undefined]);
  });
  it('10분이 넘도록 안 끝난 일은 그래도 나갈 수 있어 갇히지 않는다', async () => {
    const said: string[] = [];
    const ask = async (m: string): Promise<boolean> => {
      said.push(m);
      return true;
    };
    await show(<Work on />);
    expect(await askStay(ask)).toBe(false);
    const real = Date.now();
    jest.spyOn(Date, 'now').mockReturnValue(real + STUCK_MS + 1000);
    expect(await askStay(ask)).toBe(true);
    expect(said[0]).toBe(WAIT);
    expect(said[1]).toContain('10분이 넘도록');
  });
  it('화면이 정한 말로 묻고, 탭을 옮겨도 남는 문은 빼고 본다', async () => {
    const ask = jest.fn(async () => false);
    await show(<Work on="dirty" note="아직 알리지 않은 학생이 있습니다." />);
    expect(await askStay(ask)).toBe(false);
    expect((ask.mock.calls as any)[0][0]).toBe('아직 알리지 않은 학생이 있습니다.');
    expect(await askStay(ask, undefined, ['work'])).toBe(true);
    expect(await askStay(ask, undefined, 'all')).toBe(true);
    expect(stayWhy(undefined, ['work'])).toBeUndefined();
  });
});

describe('탭 줄(FeaturePivot)은 스스로 묻는다', () => {
  function Screen(p: { busy: boolean; keeps?: string[] }): React.ReactElement {
    const [tab, setTab] = React.useState('book');
    useLeaveGuard(p.busy, 'here');
    return (
      <div>
        <FeaturePivot feature="rooms" selected={tab} onSelect={setTab} keeps={p.keeps} headersOnly />
        <p>지금 {tab}</p>
      </div>
    );
  }
  const other = async (): Promise<void> => click(/내 예약/);
  it('보내는 중이면 옮기지 않고 까닭을 보이고, 끝나면 바로 옮긴다', async () => {
    await show(<Screen busy />);
    await other();
    expect(text()).toContain(WAIT);
    expect(text()).toContain('지금 book');
    await click('확인');
    await show(<Screen busy={false} />);
    await other();
    expect(text()).toContain('지금 mine');
  });
  it('결과가 남는 화면(keeps)은 보내는 중에도 탭을 막지 않는다', async () => {
    await show(<Screen busy keeps={['here']} />);
    await other();
    expect(text()).toContain('지금 mine');
    expect(text()).not.toContain(WAIT);
  });
});

const teacher = (id: string, name: string): any => ({ id, name, displayName: name, email: `${id}@s.kr`, upn: `${id}@s.kr`, dept: '과학', title: '' });
const T = [teacher('a', '가선생'), teacher('b', '나선생')];
const data = { me: { id: 'ME', displayName: '다선생', mail: 'me@s.kr', userPrincipalName: 'me@s.kr' }, homerooms: [], students: [], settings: {}, settingsLoc: { driveId: 'd', path: 'p' } } as any;

describe('R2D-1·2 투표·회람 다시 알리기', () => {
  const poll = (id: string, question: string): any => ({
    p: { id, question, options: ['화', '목'], multi: false, anonymous: false, showResults: false, by: '다선생', byEmail: 'me@s.kr', byId: 'ME', at: '2026-12-01T00:00:00.000Z', to: T.map((t) => ({ name: t.name, email: t.email, id: t.id })) },
    votes: [],
    full: true
  });
  it('투표를 다시 알리는 중에는 다른 투표로도, 채팅의 다른 탭으로도 옮기지 않고, 끝나면 못 보낸 분이 보인다', async () => {
    const all = [poll('20261202-0900-cd', '연수 날짜'), poll('20261201-0900-ab', '회식 장소')];
    jest.spyOn(teachersSvc, 'loadTeacherList').mockResolvedValue(T);
    jest.spyOn(PollStore.prototype, 'list').mockResolvedValue({ items: all, more: false, failed: 0 } as any);
    jest.spyOn(PollStore.prototype, 'reload').mockImplementation(async (id: string) => all.filter((x) => x.p.id === id)[0]);
    jest.spyOn(PollStore.prototype, 'update').mockImplementation(async (x: any, fn: any) => ({ ...x, ...fn(x) }));
    let release: () => void = () => undefined;
    const held = new Promise<void>((resolve) => (release = resolve));
    const graph = {
      oneOnOneChat: async (_me: string, o: string) => `chat-${o}`,
      call: async (_m: string, url: string) => {
        if (/chat-a/.test(url)) await held;
        if (/chat-b/.test(url)) throw Object.assign(new Error('x'), { status: 403 });
        return { id: 'm' };
      }
    } as any;
    await show(<SendChatView graph={graph} data={data} config={{} as any} circular={{ state: 'on' } as any} openPoll="20261202-0900-cd" />);
    await click(/안 한 분께 다시 알리기/);
    await click('보내기');
    expect(stayWhy()).toBe('busy');
    await click(/회식 장소/);
    expect(text()).toContain(WAIT);
    await click('확인');
    await click(/여러 선생님께/);
    expect(text()).toContain(WAIT);
    await click('확인');
    expect(text()).toContain('다시 알리는 중');
    await act(async () => release());
    await flush();
    expect(text()).toContain('못 보낸 분: 나선생');
    expect(stayWhy()).toBeUndefined();
    await click(/회식 장소/);
    expect(text()).not.toContain('못 보낸 분: 나선생');
  });
  it('회람을 다시 알리는 중에는 받은 회람 탭으로 옮기지 않는다. 새 회람에 적던 글은 옮겨도 남아 묻지 않는다', async () => {
    const c = { id: '20261201-0900-ab', title: '연수 안내', body: '내용', by: '다선생', byEmail: 'me@s.kr', byId: 'ME', at: '2026-12-01T00:00:00.000Z', to: T.map((t) => ({ name: t.name, email: t.email, id: t.id })), files: [] };
    const st = { c, receipts: [] } as any;
    jest.spyOn(teachersSvc, 'loadTeacherList').mockResolvedValue(T);
    jest.spyOn(CircularStore.prototype, 'list').mockResolvedValue({ items: [st], more: false, failed: 0 } as any);
    jest.spyOn(CircularStore.prototype, 'reload').mockResolvedValue(st);
    jest.spyOn(CircularStore.prototype, 'patch').mockImplementation(async (_id: string, fn: any) => ({ ...st, c: fn(c) }));
    let release: () => void = () => undefined;
    const held = new Promise<void>((resolve) => (release = resolve));
    const graph = {
      oneOnOneChat: async (_m: string, o: string) => `chat-${o}`,
      sendOneOnOne: async () => held,
      call: async () => {
        await held;
        return { id: 'm' };
      }
    } as any;
    await show(<CircularView graph={graph} data={data} config={{} as any} appName="앱" />);
    await click(/^✏️ 새 회람$/);
    const input = document.querySelector('input[maxlength]') as HTMLInputElement;
    await act(async () => {
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(input, '적던 회람');
      input.dispatchEvent(new Event('input', { bubbles: true }));
    });
    expect(stayWhy()).toBe('dirty');
    await click(/보낸 회람/);
    expect(text()).not.toContain('적던 내용이 있습니다');
    await click(/다시 알리기/);
    await click(/^2명께 다시 알리기$/);
    expect(stayWhy()).toBe('busy');
    await click(/받은 회람/);
    expect(text()).toContain(WAIT);
    await click('확인');
    await act(async () => release());
    await flush();
    expect(stayWhy()).toBe('dirty');
  });
});

describe('R2F-3 새 학년도 바꾸기', () => {
  it('바꾸는 중에는 다른 갈래로 옮기지 않고, 끝나면 옮긴다', async () => {
    const { NewYearArea } = AdminViewParts;
    await show(<NewYearArea {...({ data: { ...data, settings: {} }, graph: {}, config: {}, onSettings: () => undefined } as any)} />);
    expect(text()).toContain('바꾸기 화면');
    await act(async () => mockSwap(true));
    await click(/학생 계정/);
    expect(text()).toContain(WAIT);
    expect(text()).toContain('바꾸기 화면');
    await click('확인');
    await act(async () => mockSwap(false));
    await click(/학생 계정/);
    expect(text()).toContain('학생 계정 화면');
  });
});

// ---------------------------------------------------------------- 규칙(새 화면이 빠지지 않게)

const DIR = path.join(__dirname, '../../../../src/webparts/reportSorter/components');
const FILES = fs.readdirSync(DIR).filter((f) => /\.tsx?$/.test(f) && !/\.test\./.test(f));
const src = (f: string): string => fs.readFileSync(path.join(DIR, f), 'utf8');
/** 파일을 맨 바깥 함수·부품마다 나눈다 */
const parts = (s: string): { name: string; body: string }[] => {
  const re = /^(?:export )?(?:default )?(?:(?:async )?function (\w+)|(?:const|class) ([A-Z]\w+))/gm;
  const at: { i: number; name: string }[] = [];
  for (let m = re.exec(s); m; m = re.exec(s)) at.push({ i: m.index, name: m[1] || m[2] });
  return at.map((x, n) => ({ name: x.name, body: s.slice(x.i, n + 1 < at.length ? at[n + 1].i : s.length) }));
};
/** 오래 걸리는 일을 나타내는 상태 이름 */
const BUSY = /const \[(\w*(?:[bB]usy(?:Id)?|[sS]ending|[sS]aving|[pP]hase|[pP]rogress|[rR]etrying|[rR]emoving|[aA]pplying|[wW]orking|[rR]unning|[dD]eleting|[uU]ploading|[rR]echecking|[mM]aking|[cC]ancelling)), \w+\] = React\.useState/g;
const GUARD = /\b(?:useLeaveGuard|useLeaveWarning|useStayGate)\(/;

/** 문이 없어도 되는 곳과 까닭 */
const READS = '읽거나 내려받기만 해, 떠나도 잃는 결과가 없음';
const CHILD = '실제 일을 하는 자식 화면이 스스로 문을 겸';
const NO_GATE: { [part: string]: string } = {
  'CaSaved.CaSaved': READS,
  'CaJob.CaJob': READS,
  'CaStudents.CaStudents': READS,
  'HomeroomView.HomeroomView': READS,
  'LookupView.RollbookButton': READS,
  'M365GroupMembers.GroupMembersTab': READS,
  'M365Parts.SkuChecks': READS,
  'M365Parts.TargetPicker': READS,
  'MyClassView.ReloadNote': READS,
  'MyClassVolunteer.RegisterSheet': READS,
  'StudentExport.StudentExportButton': READS,
  'TeamsWork.WorkPick': READS,
  'TrainingManage.DeptMatrix': READS,
  'TtFix.TtFix': READS,
  'TtHours.TtHours': READS,
  'useCaAi.useCaAi': '이 값을 쓰는 ClassAssignView가 ai.busy로 문을 검',
  'useTtAi.useTtAi': '이 값을 쓰는 TtMakeView가 dirty(읽는 중 포함)로 문을 검',
  'AdminMyClass.AdminMyClass': CHILD,
  'M365Create.NewUserTab': CHILD,
  'M365GroupDelete.GroupMakeDeleteTab': CHILD,
  'Feedback.FeedbackButton': '머리글에 있어 화면을 옮겨도 창과 결과가 남음',
  'ReportSorter.ReportSorter': '처음 화면 자신(결과가 처음 화면에 남음)',
  'SetukAskBox.SetukAskBox': "처음 화면의 '썼어요' 한 건 저장(실패하면 목록에 그대로 남아 다시 보임)"
};

describe('규칙: 새 화면도 떠나기 전에 묻게', () => {
  it('창 닫기 물음(beforeunload)은 useLeaveGuard.ts에서만 건다', () => {
    expect(FILES.filter((f) => /addEventListener\(\s*['"]beforeunload|onbeforeunload/.test(src(f)))).toEqual(['useLeaveGuard.ts']);
  });
  it('창 닫기만 묻는 useCloseGuard는 앱 안 물음을 따로 갖춘 화면만 쓴다', () => {
    const uses = FILES.filter((f) => f !== 'useLeaveGuard.ts' && /\buseCloseGuard\(/.test(src(f))).sort();
    // 부서 관리·주간 계획: ReportSorter의 leaveOk가 저장할지 묻음 / 당번 정하기: 적던 칸이 옮겨도 남음 / 시간표 짜기·반 배정: 저절로 저장
    expect(uses).toEqual(['CircularView.tsx', 'ClassAssignView.tsx', 'DeptSpaceView.tsx', 'DirectChatView.tsx', 'DutyView.tsx', 'SendChatView.tsx', 'TtMakeView.tsx', 'WeeklyPlanView.tsx']);
    for (const f of uses) expect([f, GUARD.test(src(f))]).toEqual([f, true]);
  });
  it('오래 걸리는 일 상태(busy·sending·saving…)가 있는 부품은 문을 걸거나, 까닭을 적은 예외여야 한다', () => {
    const missing: string[] = [];
    const seen: string[] = [];
    for (const f of FILES)
      for (const p of parts(src(f))) {
        const names: string[] = [];
        BUSY.lastIndex = 0;
        for (let m = BUSY.exec(p.body); m; m = BUSY.exec(p.body)) names.push(m[1]);
        if (!names.length || GUARD.test(p.body)) continue;
        const key = `${f.replace(/\.tsx?$/, '')}.${p.name}`;
        if (NO_GATE[key]) seen.push(key);
        else missing.push(`${key}(${names.join(', ')})`);
      }
    // 여기에 나오면 그 부품에 useLeaveGuard(!!busy) 한 줄을 넣는다(읽기만 하는 곳이면 NO_GATE에 까닭을 적음)
    expect(missing).toEqual([]);
    // 없어진 예외가 남아 있지 않게
    expect(seen.sort()).toEqual(Object.keys(NO_GATE).sort());
  });
  it('묻는 확인창(useConfirm·useStay)은 만든 부품이 꼭 그린다(안 그리면 눌러도 아무 일이 없음)', () => {
    const lost: string[] = [];
    for (const f of FILES)
      for (const p of parts(src(f))) {
        const re = /const \[\w+, (\w+)\] = (?:useConfirm|useStay|useCopyFallback|useSheetClose)\(/g;
        for (let m = re.exec(p.body); m; m = re.exec(p.body)) if (p.body.split(new RegExp(`\\b${m[1]}\\b`)).length < 3) lost.push(`${f}.${p.name}.${m[1]}`);
      }
    expect(lost).toEqual([]);
  });
  it('탭을 옮겨도 묻지 않는 문(keeps)은 정해진 화면만', () => {
    const list: string[] = [];
    for (const f of FILES) {
      const m = src(f).match(/\bkeeps=(?:\{[^}]*\}|"[^"]*")/g);
      if (m) list.push(`${f} ${m.join(' ')}`);
    }
    expect(list.sort()).toEqual([
      'CircularView.tsx keeps={KEEPS}',
      "ClassChangeView.tsx keeps={['classChange']}",
      "DutyView.tsx keeps={['dutyPlan']}",
      "EnrollmentView.tsx keeps={['enrollTop']}",
      'SendChatView.tsx keeps={KEEPS}',
      'UploadView.tsx keeps={UP_KEEPS}',
      'VolunteerView.tsx keeps="all"'
    ]);
  });
  it('처음 화면·부서·다른 기능으로 나가는 단추는 모두 같은 물음(leaveOk)을 거친다', () => {
    const s = src('ReportSorter.tsx');
    const from = s.indexOf('<AdminView');
    const admin = s.slice(from, s.indexOf('/>\n        )}', from));
    expect(admin).toContain('leaveTo(key as Role)');
    expect(admin).toContain('leaveTo(`dept:${id}` as Role)');
    expect(admin).not.toMatch(/\bchoose\(/);
    const d = s.indexOf('<DeptSpaceView');
    expect(s.slice(d, s.indexOf('</ViewBoundary>', d))).not.toMatch(/\bchoose\(/);
    // 막 저장한 주간 계획·부서 관리는 한 번 더 묻지 않는다
    expect(s).toMatch(/const stuck = stayWhy\(\) === 'busy';\s+if \(stuck && !\(await askStay\(askLeave\)\)\) return false;/);
  });
  it('자주 놓치던 화면: 보내거나 바꾸는 상태마다 문이 걸려 있다', () => {
    const want: [string, string, RegExp][] = [
      ['TeamsWork', 'WorkMore', /useLeaveGuard\(sending, 'workMore'\)/],
      ['SurveyView', 'SurveyView', /useLeaveGuard\(!!busy, \w+ \? 'upload' : 'sending'\)/],
      ['ExamView', 'ExamView', /useLeaveGuard\(busy\)/],
      ['ClassChangeView', 'ClassChangeView', /useLeaveGuard\(phase === 'sending', 'classChange'\)/],
      ['AdminNewYear', 'NewYearTab', /useLeaveGuard\(!!busy\)/],
      ['RoomsView', 'BookTab', /useLeaveGuard\(cancelling\)/]
    ];
    for (const [f, name, re] of want) {
      const p = parts(src(`${f}.tsx`)).filter((x) => x.name === name)[0];
      expect([f, !!p && re.test(p.body)]).toEqual([f, true]);
    }
  });
});
