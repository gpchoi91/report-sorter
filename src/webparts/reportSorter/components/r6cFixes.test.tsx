/**
 * @jest-environment jsdom
 */
/* eslint-disable @typescript-eslint/no-explicit-any */
/**
 * 6회차: 선생님 명단을 못 읽었을 때 당번 예약 알림(R6C-1), 그룹 없이 더한 당번 선생님(R6C-2), 못 간 메시지의 입력 칸(R6E-2).
 * 이름·주소는 모두 지어낸 것이고 학교 시스템에는 닿지 않는다.
 */
import * as React from 'react';
import * as fs from 'fs';
import * as path from 'path';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { TextEncoder as TE, TextDecoder as TD } from 'util';
import { DutyPoolPanel } from './DutyPool';
import { DutyView, DutyViewParts } from './DutyView';
import { SendChatView } from './SendChatView';
import * as config from '../services/config';
import * as teachersSvc from '../services/teachers';
import * as scheduleSource from '../services/scheduleSource';
import * as todayDigest from '../services/todayDigest';
import { DUTY_KINDS, DutyStore, addDays, schoolDaysBefore } from '../services/duty';
import { DutyReminders, remindTitle } from '../services/dutyRemind';
import { isoDate } from '../services/dates';
import { offDayOf } from '../services/holidays';
import { PollStore } from '../services/poll';

Object.assign(global, { TextEncoder: (global as any).TextEncoder || TE, TextDecoder: (global as any).TextDecoder || TD });
const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;
const pause = async (ms: number = 20): Promise<void> => {
  await act(async () => {
    await new Promise((resolve) => setTimeout(resolve, ms));
  });
};
if (Object.getOwnPropertyDescriptor(HTMLElement.prototype, 'innerText') === undefined)
  Object.defineProperty(HTMLElement.prototype, 'innerText', {
    configurable: true,
    get(this: HTMLElement) {
      return this.textContent || '';
    }
  });
let root: Root;
beforeEach(() => {
  (globalThis as any).IS_REACT_ACT_ENVIRONMENT = true;
  window.sessionStorage.clear();
  const host = document.createElement('div');
  document.body.appendChild(host);
  root = createRoot(host);
});
afterEach(() => {
  act(() => root.unmount());
  document.body.innerHTML = '';
  jest.restoreAllMocks();
});
const show = async (el: React.ReactElement): Promise<void> => {
  await act(async () => root.render(el));
  await pause(50);
};
const text = (): string => document.body.textContent || '';
const buttons = (): HTMLButtonElement[] => Array.prototype.slice.call(document.querySelectorAll('button'));
const nameOf = (b: HTMLElement): string => (b.textContent || '').trim();
const find = (t: string | RegExp): HTMLButtonElement | undefined => buttons().filter((x) => (typeof t === 'string' ? nameOf(x) === t : t.test(nameOf(x)))).pop();
const click = async (t: string | RegExp, ms?: number): Promise<void> => {
  const b = find(t);
  if (!b || b.disabled) throw new Error(`누를 단추 없음: ${String(t)} / ${buttons().map(nameOf).join('|')}`);
  await act(async () => {
    b.dispatchEvent(new MouseEvent('click', { bubbles: true }));
  });
  await pause(ms);
};
const type = async (el: HTMLInputElement, v: string): Promise<void> => {
  await act(async () => {
    (Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value') as PropertyDescriptor).set!.call(el, v);
    el.dispatchEvent(new Event('input', { bubbles: true }));
  });
  await pause();
};
const inputs = (): HTMLInputElement[] => Array.prototype.slice.call(document.querySelectorAll('input'));
const LUNCH = DUTY_KINDS.filter((k) => k.key === 'lunch')[0];
const LOC = { driveId: 'd', path: 'p' };
const T = ['가나', '다라', '마바'].map((name, i): any => ({ id: `u${i}`, name, displayName: name, email: `t00${i + 1}@s.kr`, upn: `t00${i + 1}@s.kr`, dept: '과학', title: '' }));

describe('당번을 저장할 때 선생님 명단을 못 읽었으면 걸린 예약 알림을 건드리지 않는다(R6C-1)', () => {
  const run = async (list: () => Promise<any[]>): Promise<{ adds: string[]; removes: string[] }[]> => {
    const today = isoDate();
    let day = addDays(today, 3);
    while ([0, 6].indexOf(new Date(`${day}T00:00:00`).getDay()) >= 0 || offDayOf(day)) day = addDays(day, 1);
    const cells: { [k: string]: string } = { 'lunch/자리1': '가나', 'lunch/자리2': '다라' };
    const book = (): any => ({ days: [{ date: day, cells: { ...cells }, rows: {}, note: '' }], requests: [], teachers: T.map((t) => ({ name: t.name, email: t.email })), kindTeachers: {}, files: {} });
    jest.spyOn(DutyStore.prototype, 'loadSome').mockImplementation(async function (this: any) {
      return (this.book = book());
    });
    jest.spyOn(DutyStore.prototype, 'setCells').mockImplementation(async function (this: any, ch: any) {
      Object.assign(cells, ch[day]);
      this.book = book();
      return { n: 1, warnings: [] };
    });
    jest.spyOn(DutyStore.prototype, 'missing').mockReturnValue([]);
    jest.spyOn(todayDigest, 'refreshDigests').mockResolvedValue({ added: 0, updated: 0, removed: 0 });
    jest.spyOn(teachersSvc, 'loadTeacherList').mockImplementation(list);
    const kept = ['자리1', '자리2'].map((rest, i): any => {
      const x = { cc: false, kind: 'lunch', date: day, before: 1, rest };
      return { ...x, id: `old${i + 1}`, title: remindTitle(x), notifyDate: schoolDaysBefore(day, 1), to: T[i].email, sent: false };
    });
    const calls: { adds: string[]; removes: string[] }[] = [];
    jest.spyOn(DutyReminders.prototype, 'itemsOn').mockResolvedValue(kept);
    jest.spyOn(DutyReminders.prototype, 'replace').mockImplementation(async (adds: any[], removes: string[]) => {
      calls.push({ adds: adds.map((x) => x.ToEmail), removes });
      return { added: adds.length, removed: removes.length, total: adds.length, stopped: false, leftover: 0, failedRemove: 0 } as any;
    });
    const me = { id: 'me', displayName: '라온', mail: 'me@s.kr', userPrincipalName: 'me@s.kr' };
    const admins = [{ name: '라온', email: 'me@s.kr' }];
    const data: any = { me, homerooms: [], students: [], settings: { admins, duty: { slots: { lunch: [{ name: '자리1' }, { name: '자리2' }] } } }, settingsLoc: LOC };
    const graph: any = { call: async () => ({ value: [] }), getSiteId: async () => 's', getList: async () => ({ id: 'l' }) };
    await show(<DutyView {...({ graph, data, config: { ...config.DEFAULT_CONFIG, admins }, appName: '앱', onSettings: () => undefined } as any)} />);
    await click(/당번 정하기/, 50);
    await click(/^🍱 중식지도$/, 50);
    const cell = (): HTMLInputElement => inputs().filter((x) => x.value === '가나')[0];
    if (!cell()) {
      await act(async () => (document.querySelector('button[aria-label="다음 달"]') as HTMLButtonElement).click());
      await pause(50);
    }
    await type(cell(), '마바');
    await click(/^저장 \(1칸\)/, 100);
    expect(text()).toContain('1칸을 당번표 엑셀에 저장했습니다');
    return calls;
  };

  it('계속 못 읽으면 알림은 그대로 두고, 까닭을 알린다', async () => {
    expect(
      await run(async () => {
        throw new Error('끊김');
      })
    ).toEqual([]);
    expect(text()).toContain('예약 알림은 다시 걸지 못했습니다(선생님 명단을 읽지 못함');
    expect(text()).toContain('옛 알림은 그대로이니');
    expect(text()).not.toContain('계정을 찾지 못해');
  }, 30000);
  it('저장할 때 다시 읽히면 바뀐 선생님 몫만 바꿔 끼운다', async () => {
    let n = 0;
    const calls = await run(async () => {
      if (!n++) throw new Error('끊김');
      return T;
    });
    expect(calls).toHaveLength(1);
    expect(calls[0].removes.indexOf('old1')).toBeGreaterThanOrEqual(0);
    expect(calls[0].adds.indexOf('t003@s.kr')).toBeGreaterThanOrEqual(0);
    // 바뀌지 않은 분(다라)은 알림이 남는다: 지웠으면 새로 건 것이 있어야 한다
    expect(calls[0].removes.indexOf('old2') < 0 || calls[0].adds.indexOf('t002@s.kr') >= 0).toBe(true);
  }, 30000);
});

describe('지도 당번 선생님: 그룹 없이 더한 분만(R6C-2)', () => {
  const sheet = (n: number): any[] => T.slice(0, n).map((t) => ({ name: t.name, email: t.email }));
  const open = async (now: any[], include: any[]): Promise<{ saved: any[]; wrote: string[][] }> => {
    const out = { saved: [] as any[], wrote: [] as string[][] };
    jest.spyOn(teachersSvc, 'loadTeacherList').mockImplementation(async (_g, src) => (src.addedOnly && !src.groups.length ? T.filter((t) => src.include.some((x) => x.email === t.email)) : T));
    jest.spyOn(DutyStore.prototype, 'load').mockImplementation(async function (this: any) {
      this.parts.lunch.book = { teachers: now, days: [], requests: [], webUrl: '' };
      return this.merge();
    });
    jest.spyOn(DutyStore.prototype, 'writeKindTeachers').mockImplementation(async (_k, l) => {
      out.wrote.push(l.map((x) => x.name));
    });
    jest.spyOn(config, 'saveSettingsAs').mockImplementation(async (_g, _d, s) => {
      out.saved.push((s as any).duty.pool.lunch);
      return s;
    });
    const data: any = { me: { id: 'me', displayName: '라온', mail: 'me@s.kr' }, homerooms: [], students: [], settings: { duty: { pool: include.length ? { lunch: { groups: [], include, exclude: [] } } : {} } }, settingsLoc: LOC };
    await show(<DutyPoolPanel graph={{ findUser: async () => undefined } as any} data={data} kinds={[LUNCH]} onSettings={() => undefined} hideOpen />);
    return out;
  };

  it('더한 분만 들어가고, 지금 엑셀에서 빠지는 분이 있으면 먼저 묻는다', async () => {
    const out = await open(sheet(3), sheet(1));
    expect(text()).toContain('그룹 없음 → 아래에 더한 선생님만');
    await click(/^저장하고 .* 엑셀에 반영$/);
    expect(text()).toContain('더한 선생님 1명만 들어갑니다');
    expect(text()).toContain("'선생님' 명단에서 2명이 빠집니다");
    expect(text()).toContain('빠지는 분: 다라, 마바');
    await click('취소', 400);
    expect(out).toEqual({ saved: [], wrote: [] });
    await click(/^저장하고 .* 엑셀에 반영$/);
    await click('저장하기', 400);
    expect(out.saved).toHaveLength(1);
    expect(out.wrote).toEqual([['가나']]);
  });
  it('빠지는 분이 없으면 묻지 않고, 아무도 고르지 않았으면 저장할 수 없다', async () => {
    const out = await open(sheet(1), sheet(2));
    await click(/^저장하고 .* 엑셀에 반영$/, 50);
    expect(out.wrote).toEqual([['가나', '다라']]);
    act(() => root.unmount());
    root = createRoot(document.body.appendChild(document.createElement('div')));
    await open(sheet(1), []);
    expect(find(/^저장하고 .* 엑셀에 반영$/)!.disabled).toBe(true);
    expect(text()).toContain('그룹이 없으면 더한 선생님만 들어갑니다');
  });
  it("예전에 모두 들어가 있던 지도: '이 지도 선생님' 창에서 저장해도 말없이 빠지지 않는다", async () => {
    jest.spyOn(teachersSvc, 'loadTeacherList').mockResolvedValue([T[0]]);
    const wrote: string[][] = [];
    const store: any = {
      load: async () => {
        throw new Error('다른 지도 양식이 바뀌었습니다');
      },
      loadFor: async () => ({ kindTeachers: { lunch: sheet(3) } }),
      writeKindTeachers: async (_k: unknown, l: any[]) => wrote.push(l.map((x) => x.name))
    };
    const ctx: any = {
      data: { me: { id: 'me', mail: 'me@s.kr' }, settings: { duty: { pool: { lunch: { groups: [], include: sheet(1), exclude: [] } } } }, settingsLoc: LOC },
      graph: {}, config: {}, appName: '앱', onSettings: () => undefined, store, reminders: {}, teachers: T, myName: '라온', hom: [], who: { name: '라온', homonyms: [] }, admin: true,
      book: { days: [], requests: [], teachers: sheet(3), kindTeachers: { lunch: sheet(3) }, files: {} },
      myKinds: [LUNCH], today: '2026-12-14', refresh: () => undefined, slots: () => [{ name: '지도 1' }], findTeacher: () => undefined, sharedMails: () => ({ emails: [], names: [], missing: [] }), offDay: () => false
    };
    const Plan = DutyViewParts.PlanTab as unknown as React.FC<Record<string, unknown>>;
    await show(<Plan {...ctx} />);
    await click(/^👥 .* 선생님 3명/);
    expect(text()).toContain('들어가는 선생님 (3명)');
    await click('저장', 50);
    // 다른 지도 파일을 못 읽는 동안에도 저장된다(R6C-3)
    expect(wrote.map((l) => l.slice().sort())).toEqual([['가나', '다라', '마바']]);
    // 관리에 명단이 정해진 지도: 자동 맞추기 때 돌아간다고 창과 저장 결과에 알린다(R7A-1)
    expect((text().match(/자동 맞추기가 켜져 있으면 관리에서 정한 명단으로 돌아갑니다/g) || []).length).toBe(2);
    expect(text()).toContain('계속 빼거나 넣으려면 관리 › 지도 당번 선생님에서 바꿔 주세요');
    const again = async (more: any): Promise<void> => {
      act(() => root.unmount());
      root = createRoot(document.body.appendChild(document.createElement('div')));
      await show(<Plan {...ctx} {...more} />);
      await click(/^👥 .* 선생님 3명/);
    };
    await again({ admin: false });
    expect(text()).toContain("관리자에게 '관리 › 지도 당번 선생님'에서 바꿔 달라고 해 주세요");
    // 관리에서 정하지 않은 지도에는 안 나온다
    await again({ data: { ...ctx.data, settings: {} } });
    expect(text()).toContain('들어가는 선생님 (3명)');
    expect(text()).not.toContain('자동 맞추기가 켜져 있으면');
  });
});

it('수강에서 찾지 못한 까닭은 번호와 이름 둘 다로 안내한다(R6B-3: 개명 등 이름만 다른 학생)', () => {
  const src = path.resolve(__dirname, '../../../../src/webparts/reportSorter/components');
  for (const f of ['MyClassNotify', 'MyClassView', 'EnrollmentView']) {
    const s = fs.readFileSync(path.join(src, `${f}.tsx`), 'utf8');
    expect(s).toMatch(/수강 명단[^\n]*번호나 이름이 다[름릅]/);
    expect(s).not.toMatch(/번호가 다(름\)|릅니다)/);
  }
});

describe('투표와 함께 보낸 메시지(R6E-2)', () => {
  const start = async (failing: () => string[]): Promise<void> => {
    jest.spyOn(scheduleSource, 'loadSchedule').mockRejectedValue(new Error('시간표 없음'));
    jest.spyOn(teachersSvc, 'loadTeacherList').mockResolvedValue(T);
    jest.spyOn(PollStore.prototype, 'save').mockResolvedValue(undefined as any);
    const graph: any = {
      oneOnOneChat: async (_me: string, o: string) => {
        if (failing().indexOf(o) >= 0) throw Object.assign(new Error('x'), { status: 503 });
        return o;
      },
      call: async () => ({})
    };
    const data: any = { me: { id: 'me', displayName: '라온', mail: 'me@s.kr', userPrincipalName: 'me@s.kr' }, homerooms: [], students: [], settings: {}, settingsLoc: LOC };
    await show(<SendChatView graph={graph} data={data} config={{} as any} circular={{ state: 'on' } as any} />);
    await click(/전체 선생님/);
    const box = document.querySelector('[role="textbox"]') as HTMLElement;
    await act(async () => {
      box.innerHTML = '길게 쓴 안내';
      box.dispatchEvent(new Event('input', { bubbles: true }));
    });
    await act(async () => (document.querySelector('button[aria-label="투표 만들기"]') as HTMLButtonElement).click());
    await pause(50);
    const ins = (Array.prototype.slice.call(document.querySelectorAll('[role=dialog] input')) as HTMLInputElement[]).filter((x) => x.type === 'text');
    await type(ins[0], '언제가 좋을까요');
    await type(ins[1], '월');
    await type(ins[2], '화');
    await click(/3명께 보내기/, 50);
  };
  const kept = (): string => (document.querySelector('[role="textbox"]') as HTMLElement).textContent || '';

  it('한 분께도 못 갔으면 쓴 글이 남고, 다시 보내 가면 그때 비운다', async () => {
    let down = ['u0', 'u1', 'u2'];
    await start(() => down);
    expect(text()).toContain('0명께 보냈습니다');
    expect(kept()).toBe('길게 쓴 안내');
    down = [];
    await click(/다시 보내기/, 50);
    expect(text()).toContain('3명께 보냈습니다');
    expect(kept()).toBe('');
  });
  it('한 분께라도 갔으면 비운다', async () => {
    await start(() => ['u1']);
    expect(text()).toContain('2명께 보냈습니다');
    expect(kept()).toBe('');
  });
});
