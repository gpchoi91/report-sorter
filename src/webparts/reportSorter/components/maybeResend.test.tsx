/**
 * @jest-environment jsdom
 */
/* eslint-disable @typescript-eslint/no-explicit-any */
/**
 * 응답만 끊겨 이미 갔을 수 있는 분을 '못 보낸 분'과 따로 다루는지(R3G-1), 저절로 열린 투표(R3G-4), 예약 기록 날짜(R3G-3),
 * 연수 마감 때 독촉 지우기(R3G-2). 화면을 실제로 그려서 본다. 그래프는 가짜이고 이름·주소는 모두 지어낸 것이다.
 */
jest.setTimeout(60000);
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));
jest.mock('../services/excelSplit', () => ({
  ...jest.requireActual('../services/excelSplit'),
  loadWorkbook: async () => ({ worksheets: [{ name: 'Sheet1', state: 'visible' }] }),
  sheetToRows: () => [['12월 24일 보강수업 현황'], [], ['', '교시', '학반', '보강수업선생님'], ['가람', '4', '205', '나루'], ['', '6', '203', '다온']]
}));

import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act } from 'react-dom/test-utils';
import { TextDecoder as TD, TextEncoder as TE } from 'util';
import { DEFAULT_CONFIG } from '../services/config';
import { remindTitle } from '../services/training';
import { TrainingReminders } from '../services/trainingRemind';
import { PollStore } from '../services/poll';
import * as teachersSvc from '../services/teachers';
import * as scheduleSource from '../services/scheduleSource';
import { ManageTab } from './TrainingManage';
import { MyClassNotify } from './MyClassNotify';
import { ChatTab } from './MyClassView';
import { ClassChangeView } from './ClassChangeView';
import { PollView } from './PollView';
import { RemindLog } from './RemindLog';
import { FeedbackButton } from './Feedback';

const g0 = globalThis as any;
g0.TextEncoder = g0.TextEncoder || TE;
g0.TextDecoder = g0.TextDecoder || TD;
g0.IS_REACT_ACT_ENVIRONMENT = true;

let root: Root;
let box: HTMLElement;
beforeEach(() => {
  box = document.createElement('div');
  document.body.appendChild(box);
  root = createRoot(box);
});
afterEach(() => {
  act(() => root.unmount());
  document.body.innerHTML = '';
  jest.restoreAllMocks();
  jest.useRealTimers();
});

const wait = async (ms: number = 30): Promise<void> => {
  await act(async () => {
    await new Promise((resolve) => setTimeout(resolve, ms));
  });
};
const show = async (el: React.ReactElement): Promise<void> => {
  await act(async () => root.render(el));
  await wait(80);
};
const nameOf = (b: Element): string => (b.textContent || '').trim();
const text = (): string => document.body.textContent || '';
const buttons = (): HTMLButtonElement[] => Array.prototype.slice.call(document.querySelectorAll('button'));
const find = (re: RegExp): HTMLButtonElement | undefined => buttons().filter((b) => re.test(nameOf(b)) && !b.disabled).pop();
const click = async (re: RegExp): Promise<void> => {
  const b = find(re);
  if (!b) throw new Error(`단추 없음: ${String(re)} / ${buttons().map(nameOf).join('|')}`);
  await act(async () => b.click());
  await wait(60);
};
/** 확인창 글(없으면 빈 글) */
const dialog = (): string => (Array.prototype.slice.call(document.querySelectorAll('.ms-Dialog-main')) as Element[]).map(nameOf).join(' ');
const answer = async (t: string): Promise<void> => {
  const b = (Array.prototype.slice.call(document.querySelectorAll('.ms-Dialog-main button')) as HTMLButtonElement[]).filter((x) => nameOf(x) === t).pop();
  if (!b) throw new Error(`확인창 단추 없음: ${t} / ${dialog()}`);
  await act(async () => b.click());
  for (let i = 0; i < 40 && document.querySelector('.ms-Dialog-main'); i++) await wait(30);
  await wait(60);
};
const typeIn = async (el: HTMLInputElement | HTMLTextAreaElement, v: string): Promise<void> => {
  const proto = el instanceof HTMLTextAreaElement ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype;
  await act(async () => {
    Object.getOwnPropertyDescriptor(proto, 'value')!.set!.call(el, v);
    el.dispatchEvent(new Event('input', { bubbles: true }));
  });
  await wait();
};
const err = (status: number, m: string = 'x'): Error => Object.assign(new Error(m), { status });

const people = [['a', '가람'], ['b', '나루'], ['c', '다온']].map(([id, name]) => ({ id, name, displayName: name, email: `${id}@s.kr`, upn: `${id}@s.kr`, dept: '과학', title: '' }));
const me = { id: 'me', displayName: '라온', mail: 'me@s.kr', userPrincipalName: 'me@s.kr' };
/** 보낸 수를 세는 가짜 채팅. fail[id]의 오류를 차례로 던지고, 504면 받은 뒤 답만 끊긴 것으로 센다 */
const fakeChat = (fail: { [id: string]: number[] }): { got: { [id: string]: number }; sendOneOnOne: (m: string, to: string) => Promise<string> } => {
  const got: { [id: string]: number } = {};
  return {
    got,
    sendOneOnOne: async (_m: string, to: string) => {
      const st = (fail[to] || []).shift();
      if (!st || st === 504) got[to] = (got[to] || 0) + 1;
      if (st) throw err(st);
      return 'normal';
    }
  };
};
const MAYBE = /이미 받았을 수 있습니다/;

// ---------------------------------------------------------------- 연수
const trainingSetup = (over: any, state: any = {}): { items: any[]; render: () => React.ReactElement } => {
  const items: any[] = people.map((p, i) => ({ id: `i${i}`, fields: { Title: remindTitle('t1', p.email), NotifyDate: '2027-05-10', Sent: false } }));
  const graph: any = {
    getSiteId: async () => 'site',
    getList: async () => ({ id: 'L', webUrl: 'https://x.test/l' }),
    call: async (m: string, p: string) => {
      if (m === 'DELETE') {
        if (/i1$/.test(p)) throw err(429);
        items.splice(items.findIndex((x) => x.id === p.split('/').pop()), 1);
        return undefined;
      }
      if (/\/items\?/.test(p)) return { value: items.slice() };
      if (/\/lists/.test(p)) return { value: [{ id: 'L', displayName: '예약 알림', name: '예약 알림', list: {} }], id: 'L', displayName: '예약 알림', columns: [] };
      return { value: [] };
    },
    ...over
  };
  const t: any = { id: 't1', year: 2027, deptId: 'd1', deptName: '새솔부', no: 1, title: '새솔 연수', required: true, end: '2027-05-11', target: 'all', remindDates: ['2027-05-10'], by: '라온', byEmail: 'me@s.kr', at: '2027-04-01T00:00:00Z', ...state.t };
  let s: any = { subs: [], oks: [], redos: [], ...state, t };
  const settings: any = { training: { depts: { d1: { id: 'd1', name: '새솔부' } }, managers: { d1: [{ name: '라온', email: 'me@s.kr' }] } } };
  const reminders = new TrainingReminders(graph, DEFAULT_CONFIG as any);
  const render = (): React.ReactElement => {
    const ctx: any = {
      data: { me, settings, settingsLoc: {}, homerooms: [] }, graph, config: DEFAULT_CONFIG, appName: '앱', onSettings: () => 0,
      store: {
        reload: async () => s,
        patch: async (_: any, f: any) => (s = { ...s, t: f(s.t) || s.t }),
        review: async (_: any, email: string) => (s = { ...s, redos: [{ email, at: '2027-04-19T00:00:00Z', by: 'me@s.kr' }] })
      },
      reminders, list: [s], year: 2027, thisYear: true, myEmail: 'me@s.kr', myName: '라온', admin: true, settings, teachers: people, reloadTeachers: () => 0, today: '2027-04-19',
      update: (x: any) => {
        s = x;
        root.render(render());
      },
      remove: () => 0, reload: () => 0, link: () => undefined, setSettings: () => 0
    };
    return <ManageTab ctx={ctx} />;
  };
  return { items, render };
};

it('연수 독촉: 응답이 끊긴 분은 따로 두고, 확인하라고 물은 뒤에만 다시 간다(R3G-1)', async () => {
  const chat = fakeChat({ b: [504], c: [403] });
  await show(trainingSetup(chat).render());
  await click(/새솔 연수/);
  await click(/독촉/);
  await click(/3명께 보내기/);
  await wait(100);
  expect(chat.got).toEqual({ a: 1, b: 1 });
  expect(text()).toContain('못 보낸 분: 다온(보낼 권한이 없습니다)');
  expect(text()).toContain('나루 선생님은 응답이 끊겨 이미 받았을 수 있습니다');
  // 확실히 못 받은 분께만 묻지 않고 다시 간다
  await click(/못 보낸 1명께 다시/);
  expect(chat.got).toEqual({ a: 1, b: 1, c: 1 });
  expect(find(/못 보낸/)).toBeUndefined();
  // 받았을 수 있는 분은 묻고, 취소하면 가지 않는다
  await click(/확인이 필요한 1명께 보내기/);
  expect(dialog()).toMatch(MAYBE);
  await answer('취소');
  expect(chat.got.b).toBe(1);
  await click(/확인이 필요한 1명께 보내기/);
  await answer('그래도 보내기');
  expect(chat.got.b).toBe(2);
  expect(text()).toContain('3명께 보냈습니다.');
});

it("연수 마감: 예약 독촉을 한 줄이라도 못 지우면 '다 지우지 못했습니다'라고 알린다(R3G-2)", async () => {
  const s = trainingSetup(fakeChat({}));
  await show(s.render());
  await click(/새솔 연수/);
  await click(/마감하기|제출 마감/);
  await answer('마감하기');
  await wait(200);
  expect(s.items.map((x) => x.id)).toEqual(['i1']);
  expect(text()).toContain('마감했습니다. 예약 독촉은 다 지우지 못했습니다.');
});

it("연수: '다시 대상으로'·'다시 제출 요청' 뒤 예약 독촉을 다시 걸지 못하면 알리고, 걸리면 더 말하지 않는다(R4C)", async () => {
  const on = jest.spyOn(TrainingReminders.prototype, 'itemsOn').mockRejectedValue(err(503));
  const add = jest.spyOn(TrainingReminders.prototype, 'add').mockResolvedValue(undefined as never);
  const NOTE = '예약 독촉은 다시 걸지 못해 마감 전 알림이 가지 않을 수 있습니다.';
  const exempt = [{ email: 'a@s.kr', name: '가람', reason: '휴직', by: '라온', at: '' }, { email: 'b@s.kr', name: '나루', reason: '휴직', by: '라온', at: '' }];
  const chat = fakeChat({});
  await show(trainingSetup(chat, { t: { exempt }, subs: [{ email: 'c@s.kr', at: '2027-04-18T00:00:00Z' }] }).render());
  await click(/새솔 연수/);
  await click(/^다시 대상으로$/);
  await wait(100);
  expect(text()).toContain(`선생님을 다시 대상으로 돌렸습니다. ${NOTE}`);
  await click(/다시 제출 요청$/);
  await click(/다시 요청하고 채팅 보내기/);
  await wait(100);
  expect(chat.got).toEqual({ c: 1 });
  expect(text()).toContain(`다온 선생님께 다시 내 달라고 채팅으로 알렸습니다. ${NOTE}`);
  expect(add).not.toHaveBeenCalled();
  // 읽히면 걸고, 못 걸었다는 말은 없다
  on.mockResolvedValue([]);
  await click(/^다시 대상으로$/);
  await wait(100);
  expect(add).toHaveBeenCalledTimes(1);
  expect(text()).not.toContain(NOTE);
});

// ---------------------------------------------------------------- 우리 반
const classCtx = (graph: any): any => {
  const st = { id: '10101', num: 1, name: '한별', email: 'st1@s.kr' };
  const cl = [
    { name: '가람', email: 'a@s.kr', duties: [{ kind: 'course', subject: '물리', students: ['10101'] }] },
    { name: '나루', email: 'b@s.kr', duties: [{ kind: 'course', subject: '화학', students: ['10101'] }] },
    { name: '다온', email: 'c@s.kr', duties: [{ kind: 'course', subject: '국어', students: ['10101'] }] }
  ];
  return {
    data: { me, homerooms: [], students: [], settings: {}, settingsLoc: { driveId: 'd', path: 'p' } }, graph, config: DEFAULT_CONFIG, hr: { grade: 1, cls: 1, teacherName: '라온' }, year: 2027, clubs: [],
    teacherNames: ['가람', '나루', '다온'], students: [st], notifyStudents: [st], allStudents: [st], classList: cl, classListAll: cl, teachers: people, needTeachers: () => 0, acctNote: () => '', myName: '라온', appName: '앱',
    sched: { cls: { periods: 7, rows: [] } }, retry: () => 0
  };
};

it('우리 반 전출 알림: 못 보낸 분과 확인이 필요한 분을 나눠 다시 보낸다(R3G-1)', async () => {
  const chat = fakeChat({ b: [504], c: [403] });
  await show(<MyClassNotify ctx={classCtx({ ...chat, call: async () => ({ value: [] }) })} />);
  await click(/전출/);
  await click(/한별/);
  await act(async () => (box.querySelector('input[type=checkbox]') as HTMLInputElement).click());
  await click(/3분께 알림 보내기/);
  expect(dialog()).not.toMatch(MAYBE);
  await answer('알림 보내기');
  expect(chat.got).toEqual({ a: 1, b: 1 });
  expect(text()).toContain('나루(응답이 끊겼습니다. 이미 갔을 수 있습니다)');
  await click(/못 보낸 분께 다시 보내기\(1분/);
  expect(dialog()).toContain('다온');
  expect(dialog()).not.toMatch(MAYBE);
  await answer('다시 보내기');
  expect(chat.got).toEqual({ a: 1, b: 1, c: 1 });
  expect(find(/못 보낸 분께/)).toBeUndefined();
  // 위의 보내기 단추로 눌러도 묻는다
  await click(/1분께 알림 보내기/);
  expect(dialog()).toMatch(MAYBE);
  await answer('취소');
  await click(/확인이 필요한 1분께 보내기/);
  expect(dialog()).toMatch(MAYBE);
  await answer('그래도 보내기');
  expect(chat.got.b).toBe(2);
  expect(find(/확인이 필요한/)).toBeUndefined();
});

it('우리 반 출결 알림: 앞 학생에 적은 사유·덧붙일 말은 다음 학생 선생님들께 따라가지 않는다(5회차)', async () => {
  const html: string[] = [];
  const chat = { ...fakeChat({}), sendOneOnOne: async (_m: string, _t: string, h: string) => html.push(h) };
  await show(<MyClassNotify ctx={classCtx({ ...chat, call: async () => ({ value: [] }) })} />);
  await click(/전출/);
  await click(/한별/);
  const box1 = (l: string): HTMLInputElement => {
    const el = (Array.prototype.slice.call(document.querySelectorAll('label')) as HTMLLabelElement[]).filter((x) => nameOf(x).indexOf(l) === 0)[0];
    return document.getElementById(el.htmlFor) as HTMLInputElement;
  };
  await act(async () => (box.querySelector('input[type=checkbox]') as HTMLInputElement).click());
  await typeIn(box1('사유') as any, '집안 사정');
  await typeIn(box1('덧붙일 말') as any, '비밀로 해 주세요');
  await click(/3분께 알림 보내기/);
  await answer('알림 보내기');
  expect(html.length).toBe(3);
  expect(html[0]).toContain('집안 사정');
  // 같은 학생을 보는 동안은 그대로, 다른 학생으로 바꾸면 비운다
  expect([box1('사유').value, box1('덧붙일 말').value]).toEqual(['집안 사정', '비밀로 해 주세요']);
  await click(/한별/);
  expect([box1('사유').value, box1('덧붙일 말').value]).toEqual(['', '']);
  // 보내기 전에 적은 말은 학생을 바꿔도 남는다
  await typeIn(box1('덧붙일 말') as any, '새 말');
  await click(/한별/);
  expect(box1('덧붙일 말').value).toBe('새 말');
});

it('우리 반 채팅: 다시 누르면 이미 받았을 수 있는 분을 묻고, 체크를 빼면 묻지 않는다(R3G-1)', async () => {
  const chat = fakeChat({ b: [504], c: [403] });
  await show(<ChatTab ctx={classCtx(chat)} />);
  await typeIn(box.querySelector('textarea') as HTMLTextAreaElement, '상담 안내드립니다');
  await click(/3명에게 채팅 보내기/);
  await answer('채팅 보내기');
  expect(chat.got).toEqual({ a: 1, b: 1 });
  expect(text()).toContain('받았으면 체크를 빼고 눌러 주세요');
  await click(/2명에게 채팅 보내기/);
  expect(dialog()).toContain('나루 선생님은 지난번에 응답이 끊겨');
  await answer('취소');
  const cb = (Array.prototype.slice.call(box.querySelectorAll('label')) as Element[]).filter((l) => /^\s*나루/.test(l.textContent || ''))[0].querySelector('input') as HTMLInputElement;
  await act(async () => cb.click());
  await click(/1명에게 채팅 보내기/);
  expect(dialog()).not.toMatch(MAYBE);
  await answer('채팅 보내기');
  expect(chat.got).toEqual({ a: 1, b: 1, c: 1 });
});

// ---------------------------------------------------------------- 수업 변경 안내
it('수업 변경 안내: 확인이 필요한 분은 따로, 다시 보내다 엑셀을 못 올려도 이미 받은 분께 또 가지 않는다(R3G-1)', async () => {
  const chat = fakeChat({ a: [504], b: [403] });
  jest.spyOn(teachersSvc, 'loadTeacherList').mockResolvedValue(people as any);
  jest.spyOn(scheduleSource, 'loadSchedule').mockResolvedValue({ teacher: { periods: 7, rows: [] } } as any);
  const share: number[] = [];
  const graph: any = {
    ...chat,
    myDriveId: async () => 'od',
    upload: async () => ({ id: 'i', eTag: '"{11111111-1111-1111-1111-111111111111},1"', webUrl: 'https://x/y', name: 'f.xlsx' }),
    shareWith: async () => {
      const st = share.shift();
      if (st) throw err(st);
    },
    getSiteId: async () => Promise.reject(err(403)),
    call: async () => Promise.reject(err(404))
  };
  const data: any = { me, homerooms: [], students: [], settings: { admins: [{ name: '라온', email: 'me@s.kr' }], classChangeManagers: [{ name: '라온', email: 'me@s.kr' }], classChangeTexts: { head: '안녕하세요', foot: '끝' } }, settingsLoc: { driveId: 'd', path: 'p' } };
  await show(<ClassChangeView data={data} graph={graph} config={{ ...DEFAULT_CONFIG, admins: ['me@s.kr'] } as any} appName="앱" onSettings={() => undefined} />);
  await wait(200);
  const input = document.querySelector('input[type=file]') as HTMLInputElement;
  const f = new File([new Uint8Array([1])], '보강.xlsx');
  (f as any).arrayBuffer = async () => new ArrayBuffer(1);
  Object.defineProperty(input, 'files', { value: [f], configurable: true });
  await act(async () => {
    input.dispatchEvent(new Event('change', { bubbles: true }));
  });
  await wait(200);
  await click(/^3명께 보내기$/);
  await answer('3명께 보내기');
  await wait(200);
  expect(chat.got).toEqual({ a: 1, c: 1 });
  expect(text()).toContain('1명은 보내지 못했습니다: 나루(보낼 권한이 없습니다)');
  expect(text()).toContain('가람 선생님은 응답이 끊겨 이미 받았을 수 있습니다');
  // 다시 보내다 엑셀 공유가 막히면 앞 결과가 그대로 남는다(전에는 처음 상태로 돌아가 '3명께 보내기'가 다시 나왔음)
  share.push(503);
  await click(/실패한 1명께 다시 보내기/);
  await answer('1명께 보내기');
  await wait(100);
  expect(text()).toContain('다시 보내지 않았습니다');
  expect(find(/^3명께 보내기$/)).toBeUndefined();
  await click(/실패한 1명께 다시 보내기/);
  await answer('1명께 보내기');
  await wait(100);
  expect(chat.got).toEqual({ a: 1, b: 1, c: 1 });
  await click(/확인이 필요한 1명께 보내기/);
  expect(dialog()).toMatch(MAYBE);
  await answer('그래도 보내기');
  await wait(100);
  expect(chat.got.a).toBe(2);
});

// ---------------------------------------------------------------- 오류·개선 요청
it('오류·개선 요청: 한 관리자께만 갔으면 다시 눌러도 받은 분께 또 가지 않고, 응답이 끊기면 확인하라고 한다(R3G-1)', async () => {
  const chat = fakeChat({ b: [403, 504] });
  const graph: any = { ...chat, findUser: async (m: string) => people.filter((p) => p.email === m)[0] };
  const settings = { admins: people.slice(0, 2).map((p) => ({ name: p.name, email: p.email })) };
  await show(<FeedbackButton graph={graph} config={{ ...DEFAULT_CONFIG, admins: [] } as any} data={{ me, settings } as any} appName="앱" feature="처음 화면" />);
  await click(/오류·개선 요청/);
  await typeIn(document.querySelector('textarea') as HTMLTextAreaElement, '화면이 이상합니다');
  await click(/^보내기$/);
  expect(chat.got).toEqual({ a: 1 });
  expect(text()).toContain('일부 관리자께는 보내지 못했습니다');
  await click(/^보내기$/);
  expect(chat.got).toEqual({ a: 1, b: 1 });
  expect(text()).toContain('응답이 끊겨 갔는지 알 수 없습니다');
});

// ---------------------------------------------------------------- 투표 탭
describe('투표 탭에서 저절로 열린 투표에 투표하면 그 투표가 그대로 열려 있다(R3G-4)', () => {
  const mk = (id: string, q: string, mine: boolean = false): any => ({
    p: { id, question: q, options: ['월', '화'], multi: false, anonymous: false, showResults: true, by: mine ? '라온' : '가람', byEmail: mine ? 'me@s.kr' : 'a@s.kr', byId: 'x', at: '2026-12-20T00:00:00Z', to: mine ? people : [{ id: 'me', name: '라온', email: 'me@s.kr' }] },
    votes: [], full: true
  });
  const run = async (l: any[]): Promise<void> => {
    jest.spyOn(PollStore.prototype, 'list').mockImplementation(async () => ({ items: l.slice(), more: false, failed: 0 }) as any);
    jest.spyOn(PollStore.prototype, 'reload').mockImplementation(async (id: string) => l.filter((x) => x.p.id === id)[0]);
    jest.spyOn(PollStore.prototype, 'vote').mockImplementation(async (p: any, _m: any, choices: any) => {
      const i = l.findIndex((x) => x.p.id === p.id);
      l[i] = { ...l[i], votes: [{ email: 'me@s.kr', name: '라온', choices, at: '2026-12-21T00:00:00Z' }] };
      return l[i];
    });
    await show(<PollView graph={{ call: async () => ({}) } as any} data={{ me, homerooms: [], students: [], settings: {}, settingsLoc: { driveId: 'd', path: 'p' } } as any} config={DEFAULT_CONFIG} />);
    await act(async () => (box.querySelector('input[type=radio],input[type=checkbox]') as HTMLInputElement).click());
    await click(/투표하기|^투표$/);
    await wait(100);
  };
  const openNow = (): string => box.querySelector('h3,h2')!.textContent || '';

  it('받은 투표가 두 개일 때', async () => {
    await run([mk('p2', '투표 둘'), mk('p1', '투표 하나')]);
    expect(openNow()).toContain('투표 둘');
    expect(text()).toContain('투표했습니다. 고맙습니다.');
  });
  it('받은 투표를 다 해도 내가 만든 투표 탭으로 넘어가지 않는다', async () => {
    await run([mk('p2', '투표 둘'), mk('p1', '내가 만든 투표', true)]);
    expect(openNow()).toContain('투표 둘');
    expect(text()).toContain('투표했습니다. 고맙습니다.');
    // 탭을 바꾸면 그 탭의 투표가 열린다
    await click(/내가 만든 투표/);
    expect(openNow()).toContain('내가 만든 투표');
  });
});

// ---------------------------------------------------------------- 예약 확인·보낸 기록
it('예약 기록: 취소하는 동안 날짜와 새로 고침을 잠근다(R3G-3)', async () => {
  let left = [1, 2];
  let go: () => void = () => undefined;
  const store: any = {
    rowsOn: async (d: string) => (d === '2027-04-20' ? left : [5]).map((i) => ({ id: `r${i}`, etag: 'e', kind: 'exam', title: `t${i}`, date: d, time: '07:30', email: `t${i}@s.kr`, name: '', message: 'm', sent: false, sentAt: '', failed: '', tries: 0 })),
    remove: async () => true,
    cancel: async (id: string) => {
      await new Promise<void>((resolve) => (go = resolve));
      left = left.filter((i) => `r${i}` !== id);
      return 'removed';
    },
    resend: async () => undefined
  };
  await show(<RemindLog graph={{} as any} config={DEFAULT_CONFIG} what="감독 예약" match={() => true} canEdit bulk feature="exam" initialDate="2027-04-20" store={store} now={() => new Date('2027-04-19T10:00:00+09:00')} />);
  const date = (): HTMLInputElement => box.querySelector('input[type=date]') as HTMLInputElement;
  expect(date().disabled).toBe(false);
  await click(/이 날 예약 모두 취소/);
  await answer('예약 취소하기');
  expect(date().disabled).toBe(true);
  expect(find(/새로 고침/)).toBeUndefined();
  go();
  await wait();
  go();
  await wait(100);
  expect(date().disabled).toBe(false);
  expect(left).toEqual([]);
});
