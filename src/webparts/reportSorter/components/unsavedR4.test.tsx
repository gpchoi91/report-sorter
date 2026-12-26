/**
 * @jest-environment jsdom
 */
/* eslint-disable @typescript-eslint/no-explicit-any */
/**
 * 점검 4회차: 떠날 때 묻는 문이 '적던 것이 사라짐'과 '다 했는데 계속 물음' 두 쪽 모두 맞는지, 같은 글을 다시 보내면 정말 가는지.
 * 이름·주소는 모두 지어낸 것이고 학교 시스템에는 닿지 않는다.
 */
jest.setTimeout(60000);
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));
let mockLastWeek: () => Promise<any> = async () => undefined;
jest.mock('../services/weeklyPlan', () => ({
  ...jest.requireActual('../services/weeklyPlan'),
  loadWeek: async () => ({}),
  wordFolder: async () => {
    throw new Error('폴더 없음');
  },
  readEntryTagged: async () => ({ entry: undefined, tag: undefined }),
  readEntry: () => mockLastWeek()
}));
let mockSaved: any;
jest.mock('../services/config', () => ({
  ...jest.requireActual('../services/config'),
  saveSettingsAs: async (_g: unknown, _d: unknown, s: object) => (mockSaved = JSON.parse(JSON.stringify(s)))
}));

import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act } from 'react-dom/test-utils';
import { TextDecoder as TD, TextEncoder as TE } from 'util';
import { AdminYearChecklist } from './AdminYearChecklist';
import { ClassChangeView } from './ClassChangeView';
import { ExamView } from './ExamView';
import { FeedbackButton } from './Feedback';
import { WeeklyPlanView } from './WeeklyPlanView';
import { stayWhy } from './useLeaveGuard';
import { DEFAULT_CONFIG } from '../services/config';
import { ExamSender } from '../services/examSend';
import * as classChange from '../services/classChange';
import * as examProctor from '../services/examProctor';
import * as excelSplit from '../services/excelSplit';
import * as scheduleSource from '../services/scheduleSource';
import * as plainXlsx from '../services/plainXlsx';
import * as store from '../services/store';
import { SurveyView } from './SurveyView';
import * as teachersSvc from '../services/teachers';

const g0 = globalThis as any;
g0.TextEncoder = g0.TextEncoder || TE;
g0.TextDecoder = g0.TextDecoder || TD;
g0.IS_REACT_ACT_ENVIRONMENT = true;

let root: Root;
beforeEach(() => {
  const box = document.createElement('div');
  document.body.appendChild(box);
  root = createRoot(box);
});
afterEach(() => {
  act(() => root.unmount());
  document.body.innerHTML = '';
  jest.restoreAllMocks();
  expect(stayWhy()).toBeUndefined();
});
const wait = async (ms: number = 40): Promise<void> => {
  await act(async () => {
    await new Promise((resolve) => setTimeout(resolve, ms));
  });
};
const show = async (el: React.ReactElement): Promise<void> => {
  await act(async () => root.render(el));
  await wait(100);
};
const all = <T extends Element>(q: string): T[] => Array.prototype.slice.call(document.querySelectorAll(q));
const nameOf = (b: Element): string => (b.textContent || '').trim();
const text = (): string => document.body.textContent || '';
const click = async (re: RegExp, nth?: number): Promise<void> => {
  const l = all<HTMLButtonElement>('button').filter((b) => re.test(nameOf(b)) && !b.disabled);
  const b = nth === undefined ? l[l.length - 1] : l[nth];
  if (!b) throw new Error(`단추 없음: ${String(re)} / ${all('button').map(nameOf).join('|')}`);
  const inDialog = !!b.closest('.ms-Dialog-main');
  await act(async () => b.click());
  await wait(inDialog ? 400 : 60);
};
const typeIn = async (el: Element, v: string): Promise<void> => {
  const P = el.tagName === 'TEXTAREA' ? HTMLTextAreaElement : HTMLInputElement;
  await act(async () => {
    Object.getOwnPropertyDescriptor(P.prototype, 'value')!.set!.call(el, v);
    el.dispatchEvent(new Event('input', { bubbles: true }));
  });
  await wait();
};
const field = (label: RegExp): HTMLInputElement | undefined => {
  const l = all<HTMLLabelElement>('label').filter((x) => label.test(nameOf(x)))[0];
  return l && (document.getElementById(l.htmlFor) as HTMLInputElement);
};
const upload = async (): Promise<void> => {
  const input = document.querySelector('input[type=file]') as HTMLInputElement;
  Object.defineProperty(input, 'files', { value: [{ name: '가상.xlsx', arrayBuffer: async () => new ArrayBuffer(1) }], configurable: true });
  await act(async () => {
    input.dispatchEvent(new Event('change', { bubbles: true }));
  });
  await wait(150);
};
const T = (id: string, name: string): any => ({ id, name, displayName: name, email: `${id}@s.kr`, upn: `${id}@s.kr`, dept: '과학', title: '' });
const me = { id: 'me', displayName: '라온', mail: 'me@s.kr', userPrincipalName: 'me@s.kr' };
const LOC = { driveId: 'd', path: 'p' };
const mgr = [{ name: '라온', email: 'me@s.kr' }];

it('R4C-1 오류·개선 요청: 모두 간 뒤 같은 글을 새로 보내면 또 가고, 일부만 갔으면 못 받은 분께만 간다', async () => {
  const got: string[] = [];
  const fail: number[] = [];
  const graph: any = {
    findUser: async (m: string) => ({ id: m.split('@')[0], displayName: m }),
    sendOneOnOne: async (_m: string, to: string, html: string) => {
      if (to === 'b' && fail.length) throw Object.assign(new Error('x'), { status: fail.shift() });
      got.push(`${to} ${/보던 화면: ([^<]*)/.exec(html)![1]}`);
    }
  };
  const data: any = { me, settings: { admins: [T('a', '가람'), T('b', '나루')] } };
  const again = async (feature: string): Promise<void> => {
    await show(<FeedbackButton graph={graph} config={{ ...DEFAULT_CONFIG, admins: [] } as any} data={data} appName="앱" feature={feature} />);
    await click(/오류·개선 요청/);
    await typeIn(document.querySelector('textarea')!, '화면이 안 열려요');
    await click(/^보내기$/);
  };
  await again('특별실 예약');
  expect(got).toEqual(['a 특별실 예약', 'b 특별실 예약']);
  await click(/^닫기$/);
  got.splice(0);
  fail.push(403);
  await again('자리 배치');
  expect(got).toEqual(['a 자리 배치']);
  await click(/^보내기$/);
  expect(got).toEqual(['a 자리 배치', 'b 자리 배치']);
});

describe('R4B-4 시험 감독 알림', () => {
  const EXTRA = /^개인 채팅에 덧붙일 말/;
  const fail: number[] = [];
  const got: string[] = [];
  const open = async (people: string[]): Promise<void> => {
    got.splice(0);
    fail.splice(0);
    jest.spyOn(teachersSvc, 'loadTeacherList').mockResolvedValue([T('a', '가람'), T('b', '나루')]);
    jest.spyOn(excelSplit, 'loadWorkbook').mockResolvedValue({ worksheets: [{ name: '배정' }, { name: '넘버' }] } as any);
    jest.spyOn(excelSplit, 'sheetToRows').mockReturnValue([]);
    jest.spyOn(examProctor, 'parseExamSheets').mockImplementation(
      () => ({ date: '2099-12-10', examName: '기말고사', people: people.map((name) => ({ name, duties: [] })), counts: { room: 1, hall: 0, wait: 0, day: 0 }, unknownNumbers: [], warnings: [] }) as any
    );
    jest.spyOn(ExamSender.prototype, 'itemsOn').mockResolvedValue([]);
    const graph: any = {
      call: async () => ({ value: [] }),
      get: async () => ({ value: [] }),
      sendOneOnOne: async (_m: string, to: string) => {
        if (fail.length) throw Object.assign(new Error('x'), { status: fail.shift() });
        got.push(to);
      }
    };
    await show(<ExamView data={{ me, settings: {}, homerooms: [], students: [] } as any} graph={graph} config={DEFAULT_CONFIG as any} appName="앱" onSettings={() => undefined} />);
    await upload();
  };
  const choose = async (group: RegExp, option: RegExp): Promise<void> => {
    const g = all('.ms-ChoiceFieldGroup').filter((x) => group.test(nameOf(x)))[0];
    const l = (Array.prototype.slice.call(g.querySelectorAll('label')) as HTMLLabelElement[]).filter((x) => option.test(nameOf(x)))[0];
    await act(async () => (document.getElementById(l.htmlFor) as HTMLInputElement).click());
    await wait();
  };
  const onlyChat = async (): Promise<void> => {
    await choose(/^선생님 개인 채팅/, /지금 바로 보내기/);
    await choose(/^채널에 감독배정표/, /올리지 않기/);
    await act(async () => all<HTMLInputElement>('input[type=checkbox]').filter((x) => /파일 붙이기/.test(nameOf(x.closest('.ms-Checkbox')!)))[0].click());
    await wait();
  };
  const closeBar = async (): Promise<void> => {
    const bar = all('.ms-MessageBar').filter((b) => /보냈습니다/.test(nameOf(b)))[0];
    await act(async () => (bar.querySelector('button') as HTMLButtonElement).click());
    await wait();
  };
  it('다 보낸 뒤에는 막대를 닫거나 파일을 빼도 묻지 않고, 보낸 뒤 새로 적은 말은 묻는다', async () => {
    await open(['가람']);
    expect(stayWhy()).toBeUndefined();
    await typeIn(field(EXTRA)!, '8시까지 오세요');
    expect(stayWhy()).toBe('dirty');
    await onlyChat();
    await click(/^보내기$/);
    await click(/^보내기$/);
    await wait(200);
    expect(got).toEqual(['a']);
    expect(stayWhy()).toBeUndefined();
    await closeBar();
    expect(stayWhy()).toBeUndefined();
    await typeIn(field(EXTRA)!, '8시 10분까지 오세요');
    expect(stayWhy()).toBe('dirty');
    await click(/✕ 빼기/);
    expect(stayWhy()).toBeUndefined();
    // 다음 파일을 올리면 적어 둔 말이 그대로 있고 다시 묻는다
    await upload();
    expect(field(EXTRA)!.value).toBe('8시 10분까지 오세요');
    expect(stayWhy()).toBe('dirty');
  });
  it('앞 시험에 이미 보낸 덧붙일 말은 다음 파일을 올리면 비운다(5회차)', async () => {
    await open(['가람']);
    await typeIn(field(EXTRA)!, '1학년 감독은 7시 50분까지');
    await onlyChat();
    await click(/^보내기$/);
    await click(/^보내기$/);
    await wait(200);
    expect(field(EXTRA)!.value).toBe('1학년 감독은 7시 50분까지');
    await click(/✕ 빼기/);
    await upload();
    expect(field(EXTRA)!.value).toBe('');
    expect(stayWhy()).toBeUndefined();
  });
  it('확인 창: 이번에 하는 쪽의 옛 예약만 세고, 하지 않는 쪽은 그대로 둔다고 알린다(R5D-1)', async () => {
    await open(['가람']);
    const row = (id: string, to: string, channel: boolean): any => ({ id, title: 't', notifyDate: '2099-12-10', to, channel, sent: false, time: '07:30' });
    (ExamSender.prototype.itemsOn as jest.Mock).mockResolvedValue([row('1', 'a@s.kr', false), row('2', 'c@s.kr', false), row('3', 'channel|t|c', true)]);
    await onlyChat();
    await click(/^보내기$/);
    expect(text()).toContain("이미 걸어 둔 감독 예약 2건(보내기 전)은 새로 건 뒤에 지웁니다. 그 가운데 지금 보내는 분·채널의 1건은 지우지 않고 '보냄'으로 바꿉니다");
    expect(text()).toContain('이미 걸어 둔 채널 게시 예약 1건은 이번에 올리지 않으니 그대로 둡니다.');
    await click(/^취소$/);
  });
  it('계정을 못 찾은 분만 남았으면 묻지 않고, 못 보낸 분이 있으면 묻는다', async () => {
    await open(['가람', '없는이']);
    await typeIn(field(EXTRA)!, '8시까지 오세요');
    await onlyChat();
    fail.push(403);
    await click(/^보내기$/);
    await click(/^그래도 보내기$/);
    await wait(200);
    expect(text()).toContain('실패: 가람');
    expect(stayWhy()).toBe('dirty');
    await click(/^보내기$/);
    await click(/^그래도 보내기$/);
    await wait(200);
    expect(got).toEqual(['a']);
    expect(text()).toContain('계정을 못 찾은 분: 없는이');
    expect(stayWhy()).toBeUndefined();
  });
  it('직접 고친 채널 알림 제목도 묻고, 채널에 올리지 않기로 두면 묻지 않는다', async () => {
    await open(['가람']);
    await typeIn(field(/^알림 제목/)!, '감독 꼭 확인');
    expect(stayWhy()).toBe('dirty');
    await choose(/^채널에 감독배정표/, /올리지 않기/);
    expect(stayWhy()).toBeUndefined();
  });
});

describe('R4B-5 수업 변경 안내', () => {
  const open = async (): Promise<void> => {
    jest.spyOn(teachersSvc, 'loadTeacherList').mockResolvedValue([T('a', '가람'), T('a2', '가람'), T('b', '나루'), T('c', '다온')]);
    jest.spyOn(scheduleSource, 'loadSchedule').mockResolvedValue({ teacher: { periods: 7, rows: [] } } as any);
    jest.spyOn(excelSplit, 'loadWorkbook').mockResolvedValue({ worksheets: [{ name: 'S', state: 'visible' }] } as any);
    jest.spyOn(excelSplit, 'sheetToRows').mockReturnValue([]);
    jest.spyOn(classChange, 'parseChangeWorkbook').mockReturnValue({
      format: 'cover',
      absent: '나루',
      changes: [
        { date: '2099-03-16', period: 3, kind: 'cover', teacher: '가람', other: '나루', grade: 1, cls: 5, after: '105 과학' },
        { date: '2099-03-16', period: 4, kind: 'cover', teacher: '다온', other: '나루', grade: 1, cls: 5, after: '105 과학' }
      ],
      warnings: []
    } as any);
    const graph: any = { call: async () => Promise.reject(Object.assign(new Error('x'), { status: 404 })) };
    const data: any = { me, homerooms: [], students: [], settings: { admins: mgr, classChangeManagers: mgr, classChangeTexts: { head: '안녕하세요', foot: '끝' } }, settingsLoc: LOC };
    await show(<ClassChangeView data={data} graph={graph} config={{ ...DEFAULT_CONFIG, admins: ['me@s.kr'] } as any} appName="앱" onSettings={() => undefined} />);
    await wait(200);
  };
  const box = (n: string): HTMLInputElement => all<HTMLInputElement>('input[type=checkbox]').filter((x) => x.getAttribute('aria-label') === `${n} 선생님 받기`)[0];
  const tick = async (n: string): Promise<void> => {
    await act(async () => box(n).click());
    await wait();
  };
  it('앱이 꺼 둔 같은 이름 선생님은 세지 않고, 직접 켜거나 끈 것은 묻는다', async () => {
    await open();
    await upload();
    expect(box('가람').checked).toBe(false);
    expect(stayWhy()).toBeUndefined();
    await tick('가람');
    expect(stayWhy()).toBe('dirty');
    await tick('가람');
    expect(stayWhy()).toBeUndefined();
    await tick('다온');
    expect(stayWhy()).toBe('dirty');
  });
  it('고친 머리말도 묻고, 되돌리면 묻지 않는다', async () => {
    await open();
    expect(stayWhy()).toBeUndefined();
    await typeIn(field(/^머리말/)!, '급히 알립니다');
    expect(stayWhy()).toBe('dirty');
    await typeIn(field(/^머리말/)!, '안녕하세요');
    expect(stayWhy()).toBeUndefined();
  });
});

it('R4B-6 새 학년도 체크리스트: 다른 항목 메모·학년도를 열 때 적던 메모를 묻고, 저장하는 사이 이어 적은 것은 남는다', async () => {
  let raw = '';
  let slow = 0;
  jest.spyOn(store, 'readText').mockImplementation(async () => {
    if (slow) await new Promise((resolve) => setTimeout(resolve, slow));
    return raw;
  });
  jest.spyOn(store, 'writeJson').mockImplementation((async (_g: any, _l: any, _f: any, v: any) => {
    raw = JSON.stringify(v);
  }) as any);
  await show(<AdminYearChecklist data={{ me, homerooms: [], students: [], settings: {}, settingsLoc: LOC } as any} graph={{} as any} config={DEFAULT_CONFIG as any} appName="앱" tabs={[]} parts={[]} onGo={() => undefined} {...({} as any)} />);
  const doneBoxes = (): HTMLInputElement[] => all<HTMLInputElement>('input[type=checkbox]').filter((x) => / 끝남$/.test(x.getAttribute('aria-label') || ''));
  for (const i of [0, 1]) {
    await act(async () => doneBoxes()[i].click());
    await wait(80);
  }
  const area = (): HTMLTextAreaElement => document.querySelector('textarea') as HTMLTextAreaElement;
  await click(/^메모 남기기$/, 0);
  await typeIn(area(), '첫 항목 메모');
  expect(stayWhy()).toBe('dirty');
  await click(/^메모 남기기$/, 0);
  expect(text()).toContain('적던 내용이 있습니다');
  await click(/^계속 적기$/);
  expect(area().value).toBe('첫 항목 메모');
  await click(/학년도$/, 0);
  await click(/^계속 적기$/);
  expect(area().value).toBe('첫 항목 메모');
  // 저장하는 사이 이어 적기
  slow = 60;
  await act(async () => all<HTMLButtonElement>('button').filter((b) => nameOf(b) === '메모 저장')[0].click());
  await typeIn(area(), '첫 항목 메모 그리고 더');
  await wait(300);
  expect(raw).toContain('첫 항목 메모"');
  expect(area().value).toBe('첫 항목 메모 그리고 더');
  expect(stayWhy()).toBe('dirty');
  slow = 0;
  await click(/^메모 저장$/);
  await wait(100);
  expect(raw).toContain('그리고 더');
  expect(document.querySelector('textarea')).toBeNull();
  expect(stayWhy()).toBeUndefined();
  // 고치지 않았으면 묻지 않고 바로 다른 항목으로
  await click(/^메모 고치기$/);
  await click(/^메모 남기기$/, 0);
  expect(text()).not.toContain('적던 내용이 있습니다');
  expect(area().value).toBe('');
});

describe('주간 업무 계획', () => {
  let settings: any;
  let dirty = false;
  const saveRef: any = { current: undefined };
  function Host(): React.ReactElement {
    const [s, setS] = React.useState<any>(settings);
    return (
      <WeeklyPlanView
        graph={{ call: async () => Promise.reject(new Error('x')) } as any}
        data={{ me, homerooms: [], students: [], settings: s, settingsLoc: LOC } as any}
        config={{ ...DEFAULT_CONFIG, admins: ['me@s.kr'] } as any}
        admin
        appName="앱"
        onSettings={setS}
        onDirty={(d) => (dirty = d)}
        saveRef={saveRef}
      />
    );
  }
  beforeEach(() => {
    dirty = false;
    settings = { admins: mgr, deptGroups: [{ id: 'dept1', name: '가상부', members: [], managers: mgr }], weeklyPlan: { deadline: { dow: 4, time: '15:00' } } };
  });
  const cell = (t: string): any => ({ html: t ? `<p>${t}</p>` : '', text: t });
  const last = { v: 1, monday: 'x', deptId: 'dept1', deptName: '가상부', days: [cell('지난주 회의'), cell(''), cell(''), cell(''), cell('')], note: cell('') };

  it("R4B-2 지난주 내용을 읽는 사이 나가면 '저장 안 함'으로 남지 않고, 머물렀으면 채운다", async () => {
    let done: (v: any) => void = () => undefined;
    mockLastWeek = () => new Promise((resolve) => (done = resolve));
    await show(<Host />);
    await click(/이번 주 작성하기/);
    await click(/지난주 내용 불러오기/);
    await act(async () => root.render(<i />));
    await act(async () => done(last));
    await wait();
    expect(dirty).toBe(false);
    await show(<Host />);
    await click(/이번 주 작성하기/);
    await click(/지난주 내용 불러오기/);
    await act(async () => done(last));
    await wait();
    expect(dirty).toBe(true);
    expect(text()).toContain('지난주 회의');
  });

  it('R4F-2 마감 시각을 비우고 저장하면 16:00으로 보이고 더 묻지 않는다', async () => {
    await show(<Host />);
    await click(/⚙️ 설정/);
    const time = (): HTMLInputElement => document.querySelector('input[type=time]') as HTMLInputElement;
    expect([time().value, stayWhy()]).toEqual(['15:00', undefined]);
    await typeIn(time(), '');
    expect(stayWhy()).toBe('dirty');
    await click(/설정 저장/);
    expect(mockSaved.weeklyPlan.deadline).toEqual({ dow: 4, time: '16:00' });
    expect(text()).toContain('설정을 저장했습니다.');
    expect([time().value, stayWhy()]).toEqual(['16:00', undefined]);
  });
});

it('R5E-2 설문: 앞 설문에 보낸 덧붙일 말은 다음 설문에 남지 않고, 다 보냈으면 묻지 않는다', async () => {
  const got: string[] = [];
  jest.spyOn(plainXlsx, 'readSheets').mockResolvedValue([{ name: 'Sheet1', rows: [['ID', '시작 시간', '완료 시간', '전자 메일', '이름', '질문'], ['1', '', '', 'a1@s.kr', '가람', '예']] }] as any);
  const graph: any = {
    call: async () => ({ value: [] }),
    ensureFolder: async () => ({ id: 'f', webUrl: 'https://x/f' }),
    upload: async () => ({ webUrl: 'https://x/u' }),
    findUser: async () => ({ id: 'T1' }),
    sendOneOnOne: async (_a: string, _b: string, html: string) => got.push(html),
    listChildren: async () => [],
    getItemByPath: async () => undefined
  };
  const data: any = {
    me,
    driveId: 'd',
    homerooms: [{ grade: 1, cls: 1, teacherName: '나래', teacherEmail: 't1@s.kr' }],
    students: [{ id: '10101', grade: 1, cls: 1, num: 1, name: '가람', email: 'a1@s.kr' }],
    settings: {},
    settingsLoc: LOC
  };
  await show(<SurveyView graph={graph} data={data} config={DEFAULT_CONFIG as any} appName="앱" appLink="" />);
  const ta = (): HTMLTextAreaElement => document.querySelector('textarea') as HTMLTextAreaElement;
  await upload();
  await typeIn(ta(), '금요일까지 급식 설문을 내게 해 주세요.');
  // 보내기 전에 파일만 다시 고르면 적은 말은 남는다
  await click(/다른 파일 올리기/);
  expect(stayWhy()).toBe('dirty');
  await upload();
  expect(ta().value).toBe('금요일까지 급식 설문을 내게 해 주세요.');
  await click(/개 반 저장하고 보내기/);
  await click(/^저장하고 보내기$/);
  await wait(300);
  expect(got.map((h) => /급식 설문을 내게/.test(h))).toEqual([true]);
  await click(/다른 파일 올리기/);
  expect(stayWhy()).toBeUndefined();
  await upload();
  expect(ta().value).toBe('');
});
