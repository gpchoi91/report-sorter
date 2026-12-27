/**
 * @jest-environment jsdom
 */
/* eslint-disable @typescript-eslint/no-explicit-any */
/**
 * 점검 3회차: 저장하지 않은 고침이 말없이 사라지거나, 늦게 온 옛 결과가 새 것을 덮거나, 창이 '저장 중'에 멈추지 않는지.
 * 이름·주소는 모두 지어낸 것이고 학교 시스템에는 닿지 않는다.
 */
let mockFile: any = {};
let mockBase: any = {};
jest.mock('../services/config', () => ({
  ...jest.requireActual('../services/config'),
  // 진짜 저장과 같은 합치기: 파일(mockFile) + 기준(mockBase) + 내 것
  saveSettingsAs: async (_g: unknown, _d: unknown, mine: object) => {
    mockFile = jest.requireActual('../services/store').mergeChanged(mine, mockBase, mockFile);
    mockBase = mockFile;
    return JSON.parse(JSON.stringify(mockFile));
  }
}));

import * as React from 'react';
import * as fs from 'fs';
import * as path from 'path';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { TextEncoder as TE, TextDecoder as TD } from 'util';
import { AdminViewParts } from './AdminView';
import { HomonymsTab } from './AdminHomonyms';
import { DutyPoolPanel } from './DutyPool';
import { DutyViewParts } from './DutyView';
import { ChannelPicker } from './EnrollmentView';
import { MyClassViewParts } from './MyClassView';
import { UploadView } from './UploadView';
import { follow, followKeys } from './follow';
import { stayWhy } from './useLeaveGuard';
import { DEFAULT_CONFIG } from '../services/config';
import { DUTY_KINDS, DutyStore } from '../services/duty';

Object.assign(global, { TextEncoder: (global as any).TextEncoder || TE, TextDecoder: (global as any).TextDecoder || TD });
const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;
const pause = async (ms: number = 20): Promise<void> => {
  await act(async () => {
    await new Promise((resolve) => setTimeout(resolve, ms));
  });
};
let root: Root;
beforeEach(() => {
  (globalThis as any).IS_REACT_ACT_ENVIRONMENT = true;
  mockFile = {};
  mockBase = {};
  const host = document.createElement('div');
  document.body.appendChild(host);
  root = createRoot(host);
});
afterEach(() => {
  act(() => root.unmount());
  document.body.innerHTML = '';
  jest.restoreAllMocks();
  expect(stayWhy()).toBeUndefined();
});
const show = async (el: React.ReactElement): Promise<void> => {
  await act(async () => root.render(el));
  await pause();
};
const text = (): string => document.body.textContent || '';
const buttons = (): HTMLButtonElement[] => Array.prototype.slice.call(document.querySelectorAll('button'));
const nameOf = (b: HTMLElement): string => (b.textContent || '').trim();
const find = (t: string | RegExp): HTMLButtonElement => {
  const b = buttons().filter((x) => (typeof t === 'string' ? nameOf(x) === t : t.test(nameOf(x)))).pop();
  if (!b) throw new Error(`단추 없음: ${String(t)} / ${buttons().map(nameOf).join('|')}`);
  return b;
};
const click = async (t: string | RegExp): Promise<void> => {
  const b = find(t);
  if (b.disabled) throw new Error(`꺼진 단추: ${String(t)}`);
  const inDialog = !!b.closest('.ms-Dialog-main');
  await act(async () => {
    b.dispatchEvent(new MouseEvent('click', { bubbles: true }));
  });
  await pause(inDialog ? 400 : 20);
};
const type = async (el: Element, v: string): Promise<void> => {
  const P = el.tagName === 'TEXTAREA' ? HTMLTextAreaElement : HTMLInputElement;
  await act(async () => {
    Object.getOwnPropertyDescriptor(P.prototype, 'value')!.set!.call(el, v);
    el.dispatchEvent(new Event('input', { bubbles: true }));
  });
  await pause();
};
const boxOf = (v: string): Element => {
  const l = (Array.prototype.slice.call(document.querySelectorAll('input,textarea')) as HTMLInputElement[]).filter((x) => x.value === v);
  if (!l.length) throw new Error(`칸 없음: ${v}`);
  return l[0];
};
const me = { id: 'ME', displayName: '다선생', mail: 'me@s.kr', userPrincipalName: 'me@s.kr' };
const LOC = { driveId: 'd', path: 'p' };

describe('R3H-1 다른 관리자가 그사이 고친 글을 되돌리지 않는다', () => {
  const FEATURES = [
    { key: 'rooms', icon: '1', title: '특별실' },
    { key: 'polls', icon: '2', title: '투표' }
  ];
  const TILES = { rooms: { who: '모두', desc: '특별실 기본' }, polls: { who: '모두', desc: '투표 기본' } };
  function Host(p: { tab: 'TextsTab' | 'TabOrderTab' | 'HomeTab' | 'FeaturesTab' }): React.ReactElement {
    const [s, setS] = React.useState<any>({});
    const C = AdminViewParts[p.tab] as any;
    return <C data={{ settings: s, me, homerooms: [], students: [] }} graph={{}} config={{}} features={FEATURES} tileDefaults={TILES} onSettings={setS} />;
  }
  it('손대지 않은 칸만 새 값을 따라가고, 적던 칸은 그대로 둔다', () => {
    expect(follow('가', '가', '나')).toBe('나');
    expect(follow('내 글', '가', '나')).toBe('내 글');
    expect(followKeys({ a: 1, b: 9 }, { a: 1, b: 2 }, { a: 5, b: 3, c: 7 })).toEqual({ a: 5, b: 9, c: 7 });
  });
  it('설명 고치기: 두 번째 저장에도 다른 분의 투표 설명이 남고, 저장 뒤에는 묻지 않는다', async () => {
    await show(<Host tab="TextsTab" />);
    expect(stayWhy()).toBeUndefined();
    await click(/^1특별실/);
    await type(boxOf('특별실 기본'), '가가 고친 특별실');
    expect(stayWhy()).toBe('dirty');
    mockFile = { texts: { tiles: { polls: { desc: '나나가 고친 투표' } } } };
    await click('설명 저장');
    expect(stayWhy()).toBeUndefined();
    expect(text()).not.toContain('● 저장 전');
    await type(boxOf('가가 고친 특별실'), '또 고친 특별실');
    await click('설명 저장');
    expect(mockFile.texts.tiles).toEqual({ polls: { desc: '나나가 고친 투표' }, rooms: { desc: '또 고친 특별실' } });
    expect(mockFile.texts.tabs).toBeUndefined();
  });
  it('처음 화면 공지: 카드 문구를 저장하는 사이 바뀐 공지를 따라가고, 고친 것이 없으면 묻지 않는다', async () => {
    await show(<Host tab="HomeTab" />);
    expect(stayWhy()).toBeUndefined();
    await type(boxOf('필요한 기능이 있으면 교육정보부에 알려주세요.'), '교무실로 알려 주세요.');
    expect(stayWhy()).toBe('dirty');
    mockFile = { notice: { text: '내일 점검합니다', tone: 'info' } };
    await click('카드 문구 저장');
    expect(stayWhy()).toBeUndefined();
    expect(boxOf('내일 점검합니다')).toBeTruthy();
  });
  it('탭 순서·이름과 기능 켜기·끄기: 열기만 하면 묻지 않고, 고치면 묻는다', async () => {
    await show(<Host tab="TabOrderTab" />);
    await click(/관리/);
    expect(text()).not.toContain('기본으로 되돌리기');
    expect(stayWhy()).toBeUndefined();
    await type(boxOf('사용 기록'), '기록');
    expect(stayWhy()).toBe('dirty');
    await click('기본으로 되돌리기');
    expect(stayWhy()).toBeUndefined();
    await show(<i />);
    await show(<Host tab="FeaturesTab" />);
    expect(stayWhy()).toBeUndefined();
    await type(boxOf('투표'), '의견 모으기');
    expect(stayWhy()).toBe('dirty');
    await click('저장');
    expect(stayWhy()).toBeUndefined();
  });
});

const user = (id: string, name: string): any => ({ id, displayName: name, mail: `${id}@s.kr`, userPrincipalName: `${id}@s.kr`, department: '과학', accountEnabled: true });

describe('R3A-4 저장하다 물음에서 취소하면 다시 고르거나 닫을 수 있다', () => {
  it('계정 연결: 취소 뒤 창이 저장 중에 멈추지 않는다', async () => {
    const two = [user('t001', '홍가온'), user('t002', '홍가온')];
    const graph: any = {
      canAskScopes: false,
      listGroupUsers: async () => two,
      listUsers: async () => two,
      call: async () => ({ value: two }),
      download: async () => {
        throw Object.assign(new Error('x'), { status: 404 });
      }
    };
    const data: any = {
      me,
      students: [],
      homerooms: [
        { grade: 1, cls: 1, teacherName: '홍가온(국)' },
        { grade: 1, cls: 2, teacherName: '홍가온(국어)' }
      ],
      settings: { homonyms: [{ name: '홍가온(국어)', email: 't001@s.kr', account: '홍가온' }] },
      settingsLoc: LOC
    };
    await show(<HomonymsTab graph={graph} data={data} config={DEFAULT_CONFIG} onSettings={() => undefined} />);
    for (let i = 0; i < 40 && !buttons().some((b) => nameOf(b) === '계정 연결'); i++) await pause(50);
    await act(async () => buttons().filter((b) => nameOf(b) === '계정 연결')[0].click());
    await pause(100);
    await type(document.querySelector('.ms-SearchBox-field')!, '홍가온');
    await pause(300);
    const row = buttons().filter((b) => /^＋/.test(nameOf(b)))[0];
    await act(async () => row.click());
    await pause();
    await click('저장');
    expect(text()).toContain('이 계정은 이미');
    await click('취소');
    expect(stayWhy()).toBeUndefined();
    expect(find('저장').disabled).toBe(false);
    expect(find('취소').disabled).toBe(false);
  });
});

describe('늦게 온 옛 결과가 새 것을 덮지 않는다', () => {
  it('R3D-1 당번 선생님: 더하고 바로 뺀 그룹의 선생님이 다시 나타나지 않는다', async () => {
    const k = DUTY_KINDS[0];
    const members: any = { 'a@s.kr': [user('t001', '가나다'), user('t002', '라마바')], 'b@s.kr': [user('t003', '사아자'), user('t004', '차카타')] };
    const graph: any = {
      listGroupUsers: async (m: string) => {
        await new Promise((resolve) => setTimeout(resolve, m === 'b@s.kr' ? 500 : 5));
        return members[m];
      },
      searchGroups: async () => [{ id: 'gb', displayName: '나그룹', mail: 'b@s.kr' }],
      findUser: async () => undefined
    };
    jest.spyOn(DutyStore.prototype, 'load').mockResolvedValue(undefined as any);
    const data: any = { me, homerooms: [], students: [], settings: { duty: { pool: { [k.key]: { groups: [{ mail: 'a@s.kr', name: '가그룹' }], include: [], exclude: [] } } } }, settingsLoc: LOC };
    await show(<DutyPoolPanel graph={graph} data={data} kinds={[k]} onSettings={() => undefined} hideOpen />);
    await pause(100);
    const count = (): string => (/합친 명단\s*(\d+명)?/.exec(text()) || [])[1] || '';
    expect([count(), stayWhy()]).toEqual(['2명', undefined]);
    const inp = (Array.prototype.slice.call(document.querySelectorAll('input')) as HTMLInputElement[]).filter((x) => /그룹 이름/.test(x.placeholder))[0];
    await type(inp, '나');
    await act(async () => buttons().filter((b) => nameOf(b) === '찾기')[0].click());
    await pause(30);
    await click(/＋ 나그룹/);
    expect(stayWhy()).toBe('dirty');
    await click(/✕ 빼기/);
    await pause(800);
    expect([count(), stayWhy()]).toEqual(['2명', undefined]);
    expect(find(/저장하고/).disabled).toBe(false);
  });
  it('알림 채널: 팀을 바로 다시 고르면 앞 팀의 채널이 나오지 않는다', async () => {
    const late: { [id: string]: (v: any) => void } = {};
    const graph: any = {
      call: async (_m: string, u: string) => {
        const t = /\/teams\/(\w+)\/channels/.exec(u);
        if (t) return new Promise((resolve) => (late[t[1]] = resolve));
        return { value: [{ id: 'T1', displayName: '가팀' }, { id: 'T2', displayName: '나팀' }] };
      },
      askScopes: async () => undefined
    };
    await show(<ChannelPicker graph={graph} initial={{ teamId: 'T1', teamName: '가팀', channelId: 'c1', channelName: '일반' }} onSave={async () => undefined} onDismiss={() => undefined} />);
    await pause(50);
    await act(async () => (document.querySelector('[role="combobox"]') as HTMLElement).click());
    await pause(50);
    const opt = (Array.prototype.slice.call(document.querySelectorAll('[role="option"]')) as HTMLElement[]).filter((x) => x.textContent === '나팀')[0];
    await act(async () => opt.click());
    await pause(50);
    await act(async () => late.T2({ value: [{ id: 'c2', displayName: '나채널' }] }));
    await act(async () => late.T1({ value: [{ id: 'c1', displayName: '가채널' }] }));
    await pause(50);
    await act(async () => (Array.prototype.slice.call(document.querySelectorAll('[role="combobox"]')) as HTMLElement[]).pop()!.click());
    await pause(50);
    expect(text()).toContain('나채널');
    expect(text()).not.toContain('가채널');
  });
});

describe('저장하지 않은 고침이 말없이 사라지지 않는다', () => {
  it('R3I-1 보고서 올리기: 넣은 것이 있을 때만 묻고, 처음부터도 묻는다', async () => {
    const graph = new Proxy({}, { get: (_t, k) => (k === 'then' ? undefined : async () => ({ value: [] })) }) as any;
    const data: any = { driveId: 'd', me, homerooms: [{ grade: 1, cls: 1, teacherName: '가담임', teacherEmail: 'h@s.kr' }], students: [{ grade: 1, cls: 1, num: 1, name: '강가온', email: '26_10101@s.kr' }], settings: {}, settingsLoc: LOC };
    await show(<UploadView data={data} graph={graph} config={DEFAULT_CONFIG} appLink="" appName="앱" />);
    expect(stayWhy()).toBeUndefined();
    const nameBox = document.querySelector('input[role="combobox"]') || document.querySelector('input[type="text"]');
    await type(nameBox!, '독서 활동');
    await act(async () => {
      nameBox!.dispatchEvent(new FocusEvent('focusout', { bubbles: true }));
    });
    await pause();
    expect(stayWhy()).toBe('dirty');
    await click('분류 미리보기');
    await click('처음부터');
    expect(text()).toContain('지금 넣은 활동과 파일을 비우고');
    await click('취소');
    expect(stayWhy()).toBe('dirty');
    await click('처음부터');
    await click('비우기');
    expect(stayWhy()).toBeUndefined();
    expect(buttons().some((b) => nameOf(b) === '처음부터')).toBe(false);
  });
  it('R3I-2 우리 반 채팅: 적던 글이 있으면 떠날 때 묻고, 받는 분 종류를 바꾸는 것은 글이 남아 묻지 않는다', async () => {
    const ctx: any = {
      data: { me, homerooms: [], students: [], settings: {}, settingsLoc: LOC },
      graph: {},
      students: [{ id: '10101', num: 1, name: '강가온', email: '26_10101@s.kr' }],
      hr: { grade: 1, cls: 1, teacherName: '다선생' },
      needTeachers: () => undefined,
      classList: [],
      teacherNames: [],
      teachers: [],
      myName: '다선생',
      appName: '앱',
      sched: {},
      acctNote: () => ''
    };
    await show(<MyClassViewParts.ChatTab ctx={ctx} />);
    expect(stayWhy()).toBeUndefined();
    await type(document.querySelector('textarea')!, '내일 준비물 안내');
    expect(stayWhy()).toBe('dirty');
    await click(/우리 반 학생/);
    expect(text()).not.toContain('적던 내용이 있습니다');
    expect((document.querySelector('textarea') as HTMLTextAreaElement).value).toBe('내일 준비물 안내');
  });
  it('당번 자리: 당번 없는 날 등 다른 당번 설정이 바뀌어도 적던 자리가 남는다', async () => {
    const k = DUTY_KINDS[0];
    const { SlotEditor } = DutyViewParts;
    const ctx = (duty: any): any => ({ slots: () => [{ name: '정문' }], book: { days: [] }, today: '2026-12-01', data: { settings: { duty } } });
    await show(<SlotEditor ctx={ctx({})} kind={k} onSaved={() => undefined} />);
    expect(stayWhy()).toBeUndefined();
    await type(boxOf('정문'), '정문 앞');
    expect(stayWhy()).toBe('dirty');
    await show(<SlotEditor ctx={ctx({ offDays: { '2026-12-24': '행사' } })} kind={k} onSaved={() => undefined} />);
    expect(boxOf('정문 앞')).toBeTruthy();
  });
});

describe('코드 규칙', () => {
  const src = (f: string): string => fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components', f), 'utf8');
  it('R3A-1 실행기: 명단·주소만 달라진 것은 떠날 때 묻지 않는다', () => {
    expect(src('AdminGraphRunner.tsx')).toContain("useLeaveGuard(busy || keepBusy ? 'busy' : typed && 'dirty');");
  });
  it('R3A-2 읽기만 하는 일은 처음 화면으로 나가는 것을 막지 않는다', () => {
    expect(src('WeeklyPlanView.tsx')).toContain("useLeaveGuard(!!busy && busy !== LAST_WEEK && busy !== AI_WEEK, 'weekly');");
    expect(src('M365CenterView.tsx')).toContain('useLeaveGuard(!!busy && busy !== PREVIEWING);');
  });
  it("R3I-3 작성·설정 탭에서는 '통합 표' 탭으로 가라고 한다", () => {
    const s = src('WeeklyPlanView.tsx');
    expect(s).toMatch(/tab === 'write' \|\| tab === 'settings' \? "잠시 뒤 '통합 표' 탭으로/);
    expect((s.match(/아래 [‘']다시 불러오기[’']/g) || []).length).toBe(2);
  });
  it('취소하는 일을 묻는 창은 닫는 단추가 또 취소가 아니다', () => {
    const bad: string[] = [];
    fs.readdirSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components'))
      .filter((f) => /\.tsx$/.test(f) && !/\.test\./.test(f))
      .forEach((f) => {
        // 확인 단추 이름이 '… 취소' 또는 '… 취소하기'로 끝나는데 다음에 cancelText가 없음
        const re = /(?:'[^'\n]*취소(?:하기)?'(?: : '[^'\n]*')?)\s*(\)|,\s*\{[^}]*\})/g;
        const s = src(f);
        const asks = s.split(/\b(?:ask|askWith|confirm)\(/).slice(1);
        asks.forEach((a) => {
          const body = a.slice(0, 900);
          const m = re.exec(body);
          re.lastIndex = 0;
          if (m && m[1] === ')' && body.slice(0, m.index).indexOf(';') < 0) bad.push(`${f}: ${m[0].slice(0, 60)}`);
        });
      });
    expect(bad).toEqual([]);
  });
  it('특별실 겹침 미리 보기는 예약할 때와 같이 계정 번호로도 본인 예약을 알아본다', () => {
    expect(src('RoomsView.tsx')).toContain('.findClashes(room.id, list, me.email, me.id)');
  });
});
