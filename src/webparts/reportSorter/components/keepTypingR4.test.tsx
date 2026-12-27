/**
 * @jest-environment jsdom
 */
/* eslint-disable @typescript-eslint/no-explicit-any */
/**
 * 점검 4회차: 저장이 끝날 때 그사이 적은 글이 사라지지 않고, 다른 관리자가 고친 것을 되돌리지 않는지.
 * 이름·주소는 모두 지어낸 것이고 학교 시스템에는 닿지 않는다.
 */
let mockFile: any = {};
let mockBase: any = {};
/** 있으면 저장이 이것이 끝날 때까지 기다린다(저장하는 몇 초) */
let mockHold: Promise<void> | undefined;
let mockUrl: () => Promise<string | undefined> = async () => undefined;
jest.mock('../services/config', () => ({
  ...jest.requireActual('../services/config'),
  // 진짜 저장과 같은 합치기: 파일(mockFile) + 기준(mockBase) + 내 것
  saveSettingsAs: async (_g: unknown, _d: unknown, mine: object) => {
    if (mockHold) await mockHold;
    const next = jest.requireActual('../services/store').mergeChanged(mine, mockBase, mockFile);
    mockFile = JSON.parse(JSON.stringify(jest.requireActual('../services/settingsLists').withListMerge(next, mine, mockBase, mockFile)));
    mockBase = mockFile;
    return JSON.parse(JSON.stringify(mockFile));
  },
  configuredFileUrl: async () => mockUrl()
}));
let mockTeachers: (src: any) => any[] = () => [];
jest.mock('../services/teachers', () => ({ ...jest.requireActual('../services/teachers'), loadTeacherList: async (_g: unknown, src: unknown) => mockTeachers(src) }));
jest.mock('../services/myClassStore', () => ({
  ...jest.requireActual('../services/myClassStore'),
  readDetailForSave: async () => ({ state: 'ok', students: [], counsels: [] })
}));

import * as React from 'react';
import * as fs from 'fs';
import * as path from 'path';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { TextEncoder as TE, TextDecoder as TD } from 'util';
import { DeptSpacesTab } from './AdminDeptSpaces';
import { laterTaskConfig } from './AdminGraphRunner';
import { AdminFilesHelp } from './AdminGuide';
import { SubjectsTab } from './AdminSubjects';
import { AdminViewParts } from './AdminView';
import { DeptSpaceParts } from './DeptSpaceView';
import { DutyPoolPanel } from './DutyPool';
import { KindTeachersButton, mergeNames } from './DutyPlanTools';
import { DutyViewParts } from './DutyView';
import { MyClassViewParts } from './MyClassView';
import { RoomsView } from './RoomsView';
import { follow, restText } from './follow';
import { stayWhy } from './useLeaveGuard';
import { DEFAULT_CONFIG } from '../services/config';
import { cleanTaskConfig } from '../services/graphRunner';
import { DUTY_KINDS, DutyStore, slotsOf } from '../services/duty';

Object.assign(global, { TextEncoder: (global as any).TextEncoder || TE, TextDecoder: (global as any).TextDecoder || TD });
const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;
const copy = <T,>(x: T): T => JSON.parse(JSON.stringify(x));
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
  mockHold = undefined;
  mockUrl = async () => undefined;
  mockTeachers = () => [];
  const host = document.createElement('div');
  document.body.appendChild(host);
  root = createRoot(host);
});
afterEach(() => {
  act(() => root.unmount());
  document.body.innerHTML = '';
  expect(stayWhy()).toBeUndefined();
});
const show = async (el: React.ReactElement): Promise<void> => {
  await act(async () => root.render(el));
  await pause(50);
};
const text = (): string => document.body.textContent || '';
const buttons = (): HTMLButtonElement[] => Array.prototype.slice.call(document.querySelectorAll('button'));
const find = (t: RegExp): HTMLButtonElement => {
  const b = buttons().filter((x) => t.test((x.textContent || '').trim())).pop();
  if (!b) throw new Error(`단추 없음: ${String(t)}`);
  return b;
};
const click = async (t: RegExp): Promise<void> => {
  const b = find(t);
  if (b.disabled) throw new Error(`꺼진 단추: ${String(t)}`);
  await act(async () => b.click());
  await pause();
};
const type = async (el: Element, v: string): Promise<void> => {
  const P = el.tagName === 'TEXTAREA' ? HTMLTextAreaElement : HTMLInputElement;
  await act(async () => {
    Object.getOwnPropertyDescriptor(P.prototype, 'value')!.set!.call(el, v);
    el.dispatchEvent(new Event('input', { bubbles: true }));
  });
  await pause();
};
const boxes = (label: string): HTMLInputElement[] => Array.prototype.slice.call(document.querySelectorAll(`input[aria-label="${label}"]`));
const boxOf = (v: string): HTMLInputElement => {
  const b = (Array.prototype.slice.call(document.querySelectorAll('input,textarea')) as HTMLInputElement[]).filter((x) => x.value === v)[0];
  if (!b) throw new Error(`칸 없음: ${v}`);
  return b;
};
const hold = (): (() => Promise<void>) => {
  let go: () => void = () => undefined;
  mockHold = new Promise((resolve) => (go = resolve));
  return async () => {
    go();
    mockHold = undefined;
    await pause(50);
  };
};
const me = { id: 'ME', displayName: '다선생', mail: 'me@s.kr', userPrincipalName: 'me@s.kr' };
const LOC = { driveId: 'd', path: 'p' };
const P1 = { name: '강가온', email: 'a@s.kr' };
const P2 = { name: '노다온', email: 'b@s.kr' };

function Host(p: { C: any; start?: any; more?: any }): React.ReactElement {
  const [s, setS] = React.useState<any>(p.start || {});
  return <p.C data={{ settings: s, me, homerooms: [], students: [], settingsLoc: LOC }} graph={{ call: async () => ({ value: [] }) }} config={DEFAULT_CONFIG} onSettings={setS} {...p.more} />;
}
const start = (s: any): any => {
  mockFile = copy(s);
  mockBase = copy(s);
  return s;
};

describe('R4H-1·R4B-3 교과·부서 묶음', () => {
  it('교과 묶음: 저장하는 동안 고친 이름은 저장 전으로 남고, 다른 관리자의 고침은 두 번째 저장에도 남는다', async () => {
    await show(<Host C={SubjectsTab} start={start({ subjectGroups: ['국어', '수학'].map((name) => ({ name, courses: [], direct: true, people: [] })) })} />);
    const names = (): string[] => boxes('교과 이름').map((x) => x.value);
    await type(boxes('교과 이름')[0], '국어과');
    const go = hold();
    await click(/^교과 묶음 저장/);
    await type(boxes('교과 이름')[1], '수학과');
    mockFile = { ...copy(mockFile), subjectGroups: copy(mockFile.subjectGroups).concat({ name: '영어', courses: [], direct: true, people: [P1] }) };
    await go();
    expect(mockFile.subjectGroups.map((x: any) => x.name)).toEqual(['국어과', '수학', '영어']);
    expect(names()).toEqual(['국어과', '수학과', '영어']);
    expect(stayWhy()).toBe('dirty');
    await click(/^교과 묶음 저장/);
    expect(mockFile.subjectGroups.map((x: any) => x.name)).toEqual(['국어과', '수학과', '영어']);
    expect(mockFile.subjectGroups[2].people).toEqual([P1]);
    expect(stayWhy()).toBeUndefined();
    expect(find(/^교과 묶음 저장/).disabled).toBe(true);
  });
  it('R4H-2 부서 묶음: 새 부서를 저장한 화면에서 한 번 더 저장해도 부서 번호가 그대로다', async () => {
    await show(<Host C={SubjectsTab} start={start({ deptGroups: [{ id: 'daa', name: '가부', people: [P1] }] })} />);
    await click(/^부서 묶음$/);
    await click(/부서 더하기/);
    await type(boxes('부서 이름')[1], '나부');
    const go = hold();
    await click(/^부서 묶음 저장/);
    await type(boxes('부서 이름')[0], '가나부');
    mockFile = { deptGroups: [{ id: 'daa', name: '가부', people: [P1, P2] }] };
    await go();
    const first = mockFile.deptGroups;
    expect(first.map((x: any) => x.name)).toEqual(['가부', '나부']);
    expect(first[1].id).toBeTruthy();
    expect(boxes('부서 이름').map((x) => x.value)).toEqual(['가나부', '나부']);
    expect(stayWhy()).toBe('dirty');
    await click(/^부서 묶음 저장/);
    expect(mockFile.deptGroups).toEqual([{ id: 'daa', name: '가나부', people: [P1, P2] }, first[1]]);
    expect(stayWhy()).toBeUndefined();
  });
  it('부서 묶음을 처음 저장할 때도 번호가 이어진다', async () => {
    await show(<Host C={SubjectsTab} />);
    await click(/^부서 묶음$/);
    await click(/부서 더하기/);
    await type(boxes('부서 이름')[0], '가부');
    await click(/^부서 묶음 저장/);
    const id = mockFile.deptGroups[0].id;
    await click(/부서 더하기/);
    await type(boxes('부서 이름')[1], '나부');
    await click(/^부서 묶음 저장/);
    expect(mockFile.deptGroups.map((x: any) => x.name)).toEqual(['가부', '나부']);
    expect(mockFile.deptGroups[0].id).toBe(id);
  });
  it('부서 공간: 저장하는 동안 켠 다른 부서는 저장 전으로 남는다', async () => {
    await show(<Host C={DeptSpacesTab} start={start({ deptGroups: [{ id: 'daa', name: '가부', people: [P1] }, { id: 'dbb', name: '나부', people: [] }], deptSpaces: {} })} />);
    const sw = (i: number): HTMLButtonElement => buttons().filter((b) => b.getAttribute('role') === 'switch')[i];
    await act(async () => sw(0).click());
    const go = hold();
    await click(/^부서 공간 저장/);
    await act(async () => sw(1).click());
    mockFile = { ...copy(mockFile), deptGroups: [{ id: 'daa', name: '가부', people: [P1] }, { id: 'dbb', name: '나부', people: [P2] }] };
    await go();
    expect(Object.keys(mockFile.deptSpaces)).toEqual(['daa']);
    expect([sw(0), sw(1)].map((b) => b.getAttribute('aria-checked'))).toEqual(['true', 'true']);
    expect(stayWhy()).toBe('dirty');
    await click(/^부서 공간 저장/);
    expect(Object.keys(mockFile.deptSpaces).sort()).toEqual(['daa', 'dbb']);
    expect(mockFile.deptGroups[1].people).toEqual([P2]);
    expect(stayWhy()).toBeUndefined();
  });
});

describe('R4H-4 다듬어 저장된 칸', () => {
  const FEATURES = [
    { key: 'rooms', icon: '1', title: '특별실' },
    { key: 'polls', icon: '2', title: '투표' }
  ];
  const TILES = { rooms: { who: '모두', desc: '특별실 기본' }, polls: { who: '모두', desc: '투표 기본' } };
  const more = { features: FEATURES, tileDefaults: TILES };
  it("탭 이름을 비워 저장하면 기본 이름으로 돌아가고 '저장 전'이 남지 않는다", async () => {
    await show(<Host C={AdminViewParts.TabOrderTab} more={more} start={start({ texts: { tabs: { rooms: { names: { mine: '나의 예약' } } } } })} />);
    await type(boxOf('나의 예약'), '');
    expect(text()).toContain('● 저장 전');
    const go = hold();
    await click(/^탭 저장/);
    await go();
    expect(mockFile.texts).toBeUndefined();
    expect(text()).not.toContain('● 저장 전');
    expect(boxOf('내 예약')).toBeTruthy();
    expect(stayWhy()).toBeUndefined();
  });
  it("설명 끝의 줄바꿈은 '저장 전'이 아니고, 저장하는 동안 고친 다른 설명은 남는다", async () => {
    await show(<Host C={AdminViewParts.TextsTab} more={more} />);
    await click(/^1특별실/);
    await type(boxOf('특별실 기본'), '고친 설명\n');
    const go = hold();
    await click(/^설명 저장/);
    await click(/^2투표/);
    await type(boxOf('투표 기본'), '이어 고친 투표');
    await go();
    expect(mockFile.texts.tiles).toEqual({ rooms: { desc: '고친 설명' } });
    expect(boxOf('이어 고친 투표')).toBeTruthy();
    expect(stayWhy()).toBe('dirty');
    expect(find(/^1특별실/).textContent).not.toContain('저장 전');
    expect(find(/^2투표/).textContent).toContain('● 저장 전');
    await click(/^설명 저장/);
    expect(mockFile.texts.tiles).toEqual({ rooms: { desc: '고친 설명' }, polls: { desc: '이어 고친 투표' } });
    expect(text()).not.toContain('● 저장 전');
  });
});

describe('R4H-3 파일을 찾지 못하면', () => {
  const data: any = { settings: {}, me, homerooms: [], students: [], rosterDriveId: 'd', settingsLoc: LOC };
  it("'찾는 중'에 멈추지 않고 찾지 못했다고 한다", async () => {
    let go: (u?: string) => void = () => undefined;
    mockUrl = () => new Promise((resolve) => (go = resolve as () => void));
    await show(<AdminFilesHelp data={data} graph={{} as any} config={DEFAULT_CONFIG} />);
    expect(text()).toContain('(링크를 찾는 중…)');
    mockUrl = async () => undefined;
    await show(<i />);
    await show(<AdminFilesHelp data={data} graph={{} as any} config={DEFAULT_CONFIG} />);
    go('https://x.sharepoint.com/old');
    await pause();
    expect(text()).not.toContain('찾는 중');
    expect(text()).toContain('(파일을 찾지 못함)');
  });
});

describe('R4F-1 부서 관리: 처음 화면 설정', () => {
  it('다른 부서 관리자가 바꾼 소개·기능을 표 저장이나 한 칸 저장이 되돌리지 않는다', async () => {
    let file: any = { v: 1, intro: '옛 소개', links: ['rooms'], hidden: {}, notices: [], duties: [{ id: '1', name: '강가온', email: 'a@s.kr', work: '옛 업무' }] };
    let dirty = false;
    let held: Promise<void> | undefined;
    const M = DeptSpaceParts.ManagePage as any;
    const H = (): React.ReactElement => {
      const [doc, setDoc] = React.useState<any>(copy(file));
      const save = async (op: any): Promise<boolean> => {
        if (held) await held;
        file = copy(op(copy(file)));
        setDoc(copy(file));
        return true;
      };
      return <M doc={doc} dept={{ id: 'd', name: '가상부', managers: [], people: [P1] }} features={[{ key: 'rooms', icon: '', title: '특별실' }, { key: 'polls', icon: '', title: '투표' }]} opens={[]} admin={false} saveOpens={async () => 'same'} busy={false} save={save} onDirty={(d: boolean) => (dirty = d)} />;
    };
    await show(<H />);
    const check = async (label: string): Promise<void> => {
      const l = (Array.prototype.slice.call(document.querySelectorAll('label')) as HTMLElement[]).filter((x) => (x.textContent || '').indexOf(label) >= 0 && x.querySelector('input'))[0];
      await act(async () => l.querySelector('input')!.click());
    };
    file = { ...file, intro: '나나가 고친 소개', links: ['rooms', 'polls'] };
    await type(boxOf('옛 업무'), '새 업무');
    await click(/^업무 분장 표 저장/);
    expect(dirty).toBe(false);
    expect(boxOf('나나가 고친 소개')).toBeTruthy();
    // 이번에는 내가 보일 기능만 바꾸는 사이 다른 분이 소개를 또 고침. 저장하는 동안 이어 적은 소개는 남는다
    file = { ...file, intro: '또 고친 소개', links: ['polls'] };
    await check('부서 공지');
    let go: () => void = () => undefined;
    held = new Promise((resolve) => (go = resolve));
    await click(/^처음 화면 설정 저장/);
    await check('자주 쓰는 기능');
    go();
    held = undefined;
    await pause();
    expect([file.intro, file.links, file.hidden]).toEqual(['또 고친 소개', ['polls'], { notice: true }]);
    expect(boxOf('또 고친 소개')).toBeTruthy();
    expect(dirty).toBe(true);
    await click(/^처음 화면 설정 저장/);
    expect(file.hidden).toEqual({ notice: true, links: true });
    expect(dirty).toBe(false);
    await show(<i />);
  });
});

describe('R4B-3 우리 반', () => {
  it('상담 기록: 저장하는 동안 이어 적은 글은 지우지 않는다', async () => {
    let go: () => void = () => undefined;
    const saved: string[] = [];
    const ctx: any = {
      detail: { state: 'ok', students: [], counsels: [], item: {} },
      graph: {},
      data: { settingsLoc: LOC },
      year: 2026,
      hr: { grade: 1, cls: 1 },
      myName: '다선생',
      saveStudents: async (_s: unknown, c: any[]) => {
        await new Promise<void>((resolve) => (go = resolve));
        c.forEach((x) => saved.push(x.text));
      }
    };
    const C = MyClassViewParts.CounselSheet as any;
    await show(<C ctx={ctx} s={{ id: '10101', num: 1, name: '강가온' }} onClose={() => undefined} />);
    const ta = (): HTMLTextAreaElement => document.querySelector('textarea') as HTMLTextAreaElement;
    await type(ta(), '첫 기록');
    await click(/^기록 더하기/);
    await type(ta(), '둘째 기록');
    await act(async () => go());
    await pause();
    expect(saved).toEqual(['첫 기록']);
    expect(ta().value).toBe('둘째 기록');
    await click(/^기록 더하기/);
    await act(async () => go());
    await pause();
    expect(saved).toEqual(['첫 기록', '둘째 기록']);
    expect(ta().value).toBe('');
    await show(<i />);
  });
});

describe('5회차: 저장하는 동안 이어 적은 글', () => {
  it('상담 기록: 저장된 앞부분은 칸에서 빼고 이어 적은 것만 남긴다(두 번 적히지 않게)', async () => {
    expect([restText('가나', '가나'), restText('가나\n다라', '가나'), restText('나다', '가나')]).toEqual(['', '다라', '나다']);
    let go: () => void = () => undefined;
    const saved: string[] = [];
    const ctx: any = {
      detail: { state: 'ok', students: [], counsels: [], item: {} },
      graph: {},
      data: { settingsLoc: LOC },
      year: 2026,
      hr: { grade: 1, cls: 1 },
      myName: '다선생',
      saveStudents: async (_s: unknown, c: any[]) => {
        await new Promise<void>((resolve) => (go = resolve));
        c.forEach((x) => saved.push(x.text));
      }
    };
    const C = MyClassViewParts.CounselSheet as any;
    await show(<C ctx={ctx} s={{ id: '10101', num: 1, name: '강가온' }} onClose={() => undefined} />);
    const ta = (): HTMLTextAreaElement => document.querySelector('textarea') as HTMLTextAreaElement;
    await type(ta(), '진로를 이야기함.');
    await click(/^기록 더하기/);
    await type(ta(), '진로를 이야기함.\n다음 주에 다시 만나기로 함.');
    await act(async () => go());
    await pause();
    expect(ta().value).toBe('다음 주에 다시 만나기로 함.');
    await click(/^기록 더하기/);
    await act(async () => go());
    await pause();
    expect(saved).toEqual(['진로를 이야기함.', '다음 주에 다시 만나기로 함.']);
    await show(<i />);
  });
  it('특별실 설정: 저장하는 동안 적은 설명과 더한 특별실이 남고, 다음 저장에 들어간다(R5E-1)', async () => {
    const admins = [{ name: '다선생', email: 'me@s.kr' }];
    await show(<Host C={RoomsView} start={start({ admins, rooms: { list: [], periods: 7 } })} />);
    if (!buttons().some((b) => /특별실 더하기/.test(b.textContent || ''))) await click(/특별실 설정/);
    await click(/＋ 특별실 더하기/);
    const names = (): HTMLTextAreaElement[] => Array.prototype.slice.call(document.querySelectorAll('tbody textarea'));
    await type(names()[0], '과학실');
    const go = hold();
    await click(/^저장$/);
    await type(boxes('설명(위치·안내)')[0], '본관 3층');
    await click(/＋ 특별실 더하기/);
    await type(names()[1], '음악실');
    await go();
    expect(mockFile.rooms.list.map((r: any) => r.name)).toEqual(['과학실']);
    expect(names().map((x) => x.value)).toEqual(['과학실', '음악실']);
    expect(boxes('설명(위치·안내)')[0].value).toBe('본관 3층');
    expect(stayWhy()).toBe('dirty');
    await click(/^저장$/);
    expect(mockFile.rooms.list.map((r: any) => [r.name, r.desc])).toEqual([['과학실', '본관 3층'], ['음악실', undefined]]);
    expect(stayWhy()).toBeUndefined();
  });
});

describe('R5D-2 지도 당번: 오래 열어 둔 화면에서 저장해도 다른 담당자가 저장한 것이 남는다', () => {
  const LUNCH = DUTY_KINDS.filter((k) => k.key === 'lunch')[0];
  const Slots = (p: any): React.ReactElement => {
    const S = DutyViewParts.SlotEditor as any;
    const ctx = {
      data: p.data,
      graph: {},
      store: { renameSlots: async () => 0 },
      book: { days: [] },
      today: '2026-12-14',
      myName: '다선생',
      slots: (k: any) => slotsOf(p.data.settings, k),
      onSettings: p.onSettings,
      refresh: () => undefined
    };
    return <S ctx={ctx} kind={LUNCH} onSaved={p.onSlots || (() => undefined)} />;
  };
  it('자리 설정: 다른 담당자가 더한 자리·바꾼 이름이 남고 화면도 따라간다', async () => {
    const got: string[][] = [];
    const more = { onSlots: (_r: unknown, l: { name: string }[]) => got.push(l.map((x) => x.name)) };
    await show(<Host C={Slots} start={start({ duty: { slots: { lunch: [{ name: '지도 1' }, { name: '지도 2' }] } } })} more={more} />);
    mockFile = { duty: { slots: { lunch: [{ name: '급식실 앞' }, { name: '지도 2' }, { name: '지도 3' }] } } };
    const desc = (): HTMLInputElement[] => Array.prototype.slice.call(document.querySelectorAll('input[placeholder^="예: 본관"]'));
    await type(desc()[1], '2층 복도');
    await click(/^자리 저장$/);
    const want = [{ name: '급식실 앞' }, { name: '지도 2', desc: '2층 복도' }, { name: '지도 3' }];
    expect(mockFile.duty.slots.lunch).toEqual(want);
    expect(desc().map((x) => x.value)).toEqual(['', '2층 복도', '']);
    expect(got).toEqual([['급식실 앞', '지도 2', '지도 3']]);
    expect(text()).toContain('자리를 3개로 저장했습니다');
    expect(stayWhy()).toBeUndefined();
  });
  it('자리 설정: 적는 중에 다른 담당자의 자리가 들어와도 적던 글이 남는다', async () => {
    let put: (s: any) => void = () => undefined;
    const Outer = (p: any): React.ReactElement => {
      put = p.onSettings;
      return <Slots {...p} />;
    };
    await show(<Host C={Outer} start={start({ duty: { slots: { lunch: [{ name: '지도 1' }, { name: '지도 2' }] } } })} />);
    await type(boxOf('지도 2'), '2층');
    await act(async () => put({ duty: { slots: { lunch: [{ name: '지도 1', desc: '문 앞' }, { name: '지도 2' }, { name: '지도 3' }] } } }));
    await pause();
    expect(['2층', '문 앞', '지도 3'].map((v) => boxOf(v).value)).toEqual(['2층', '문 앞', '지도 3']);
    expect(text()).toContain('원래 ‘지도 2’');
    await show(<i />);
  });
  it('지도별 선생님: 다른 담당자가 뺀 분이 설정과 엑셀에 다시 들어오지 않는다', async () => {
    const ALL = ['가람', '나래', '다온', '라온'].map((name, i) => ({ id: name, name, displayName: name, email: `t00${i + 1}@s.kr` }));
    mockTeachers = (src) => ALL.filter((t) => src.exclude.indexOf(t.email) < 0);
    const wrote: string[][] = [];
    jest.spyOn(DutyStore.prototype, 'load').mockImplementation(async function (this: any) {
      this.parts.lunch.book = { teachers: [] };
      return undefined;
    });
    jest.spyOn(DutyStore.prototype, 'writeKindTeachers').mockImplementation(async (_k, l) => {
      wrote.push(l.map((x) => x.name));
    });
    const pool = (exclude: string[]): any => ({ duty: { pool: { lunch: { groups: [{ mail: 'g@s.kr' }], include: [], exclude } } } });
    await show(<Host C={DutyPoolPanel} start={start(pool(['t001@s.kr']))} more={{ kinds: [LUNCH], hideOpen: true, graph: { listGroupUsers: async () => [], findUser: async () => undefined } }} />);
    // 그사이 다른 담당자가 나래 선생님을 뺐다
    mockFile = pool(['t001@s.kr', 't002@s.kr']);
    await act(async () => (document.querySelectorAll('button[title="명단에서 빼기"]')[1] as HTMLButtonElement).click());
    await pause();
    await click(/저장하고 .* 엑셀에 반영/);
    await pause(50);
    expect(mockFile.duty.pool.lunch.exclude).toEqual(['t001@s.kr', 't002@s.kr', 't003@s.kr']);
    expect(wrote).toEqual([['라온']]);
    expect(stayWhy()).toBeUndefined();
    jest.restoreAllMocks();
  });
  it('이 지도 선생님: 저장할 때 내가 더하고 뺀 분만 지금 시트에 얹는다', async () => {
    expect(mergeNames(['가', '다'], ['가', '나'], ['가', '나', '라'])).toEqual(['가', '라', '다']);
    const t = (n: string): any => ({ name: n, email: `${n}@s.kr` });
    const calls: any[] = [];
    const onSave = async (l: any[], before: string[]): Promise<any[]> => {
      calls.push([l.map((x) => x.name), before]);
      return ['가', '라'].map(t);
    };
    await show(<KindTeachersButton kind={LUNCH} pool={['가', '나', '다'].map(t)} current={['가', '나'].map(t)} onSave={onSave} />);
    await click(/선생님 2명/);
    const box = (Array.prototype.slice.call(document.querySelectorAll('label')) as HTMLElement[]).filter((l) => (l.textContent || '').trim() === '나')[0].querySelector('input') as HTMLInputElement;
    await act(async () => box.click());
    await click(/^저장$/);
    expect(calls).toEqual([[['가'], ['가', '나']]]);
    expect(text()).toContain('선생님 2명을 저장했습니다');
    expect(stayWhy()).toBeUndefined();
  });
});

describe('같은 종류', () => {
  it('특별실·선생님 명단: 저장한 뒤 다른 관리자가 더한 줄이 화면에도 와서, 다음 저장이 지우지 않는다', () => {
    const was = [{ id: 'r1', name: '과학실' }];
    const mine = [{ id: 'r1', name: '과학실1' }];
    const now = [{ id: 'r1', name: '과학실1' }, { id: 'r2', name: '음악실' }];
    expect(follow(mine, was, now)).toEqual(now);
    expect(follow([{ id: 'r1', name: '과학실1' }, { id: 'r9', name: '' }], was, now)).toEqual([now[0], { id: 'r9', name: '' }, now[1]].sort((a, b) => (a.id < b.id ? -1 : 1)));
    expect(follow(['x@s.kr'], [] as string[], ['x@s.kr', 'y@s.kr'])).toEqual(['x@s.kr', 'y@s.kr']);
    // 자리로 뜻이 정해지는 목록은 예전처럼 통째로
    expect(follow(['09:40', '10:30'], ['09:40', ''], ['09:45', ''])).toEqual(['09:40', '10:30']);
  });
  it('실행기 자동 작업: 다른 분이 그사이 저장했으면 그 값에 내가 고친 것만 얹는다', () => {
    const at = (savedAt: string, fn: (f: any) => void = () => undefined): any => {
      const c = cleanTaskConfig({ savedAt });
      fn(c.features);
      return c;
    };
    const open = at('1', (f) => (f.duty.on = false));
    const mine = copy(open);
    mine.features.roster.time = '05:00';
    const now = at('2', (f) => (f.duty.on = true));
    expect(laterTaskConfig(mine, open, open)).toBeUndefined();
    const r = laterTaskConfig(mine, open, now)!;
    expect([r.features.duty.on, r.features.roster.time, r.savedAt]).toEqual([true, '05:00', '2']);
  });
  it('저장하면 닫히거나 비는 창은 저장하는 동안 칸을 잠근다', () => {
    const src = (f: string): string => fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components', f), 'utf8');
    const my = src('MyClassView.tsx');
    expect(my).toContain('const fixed = locked || busy;');
    expect((my.match(/readOnly=\{fixed\}/g) || []).length).toBe(3);
    expect((my.slice(my.indexOf('function AddStudent('), my.indexOf('function withStudent(')).match(/<TextField label="[^"]+" disabled=\{busy\}/g) || []).length).toBe(3);
    expect(src('EnrollmentView.tsx')).toContain('<fieldset disabled={saving}');
    expect((src('DeptSpaceView.tsx').match(/value=\{(?:title|body)\} disabled=\{p\.busy\}/g) || []).length).toBe(2);
  });
});
