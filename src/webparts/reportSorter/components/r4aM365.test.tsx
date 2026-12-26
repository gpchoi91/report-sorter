/**
 * @jest-environment jsdom
 */
/* eslint-disable @typescript-eslint/no-explicit-any */
/**
 * 4회차 점검에서 고친 간편 관리센터·학생 계정 화면(R4G-1·2·3, R4B-1·7). 가짜 Graph만 쓰고 학교 시스템에는 닿지 않는다. 이름·계정은 지어낸 값.
 */
jest.mock('../services/audit', () => ({ ...jest.requireActual('../services/audit'), audit: () => undefined }));
// exceljs 가 쓰는 uuid 는 ESM 이라 jest 에서 못 읽는다 → 가짜로 대체
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));
// 고르는 칸은 누르기 쉬운 목록으로(고른 값이 화면에 전해지는지만 본다)
jest.mock('./Combo', () => ({
  ...jest.requireActual('./Combo'),
  AppComboBox: (p: any) =>
    jest.requireActual('react').createElement(
      'select',
      { 'aria-label': p.ariaLabel, value: String(p.selectedKey || ''), onChange: (e: any) => p.onChange(e, (p.options || []).filter((o: any) => String(o.key) === e.target.value)[0]) },
      (p.options || []).map((o: any) => jest.requireActual('react').createElement('option', { key: o.key, value: o.key }, o.text))
    )
}));

import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { TextDecoder as TD, TextEncoder as TE } from 'util';
import { ChangeTab } from './M365CenterView';
import { NewUserTab } from './M365Create';
import { GroupMakeDeleteTab } from './M365GroupDelete';
import { AdminStudentAccounts } from './AdminStudentAccounts';
import { stayWhy } from './useLeaveGuard';
import { textWorkbook } from '../services/myClassStore';

jest.setTimeout(60000);
Object.assign(global, { TextEncoder: (global as any).TextEncoder || TE, TextDecoder: (global as any).TextDecoder || TD });
const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;
let root: Root | undefined;
const pause = async (ms: number): Promise<void> => {
  await act(async () => {
    await new Promise((resolve) => setTimeout(resolve, ms));
  });
};
const until = async (ok: () => boolean, what: string): Promise<void> => {
  for (let i = 0; i < 400; i++) {
    if (ok()) return;
    await pause(10);
  }
  throw new Error(`안 됨: ${what}\n${document.body.textContent}`);
};
const mount = async (el: React.ReactElement): Promise<void> => {
  (globalThis as any).IS_REACT_ACT_ENVIRONMENT = true;
  const host = document.createElement('div');
  document.body.appendChild(host);
  root = createRoot(host);
  await act(async () => {
    root!.render(el);
  });
  await pause(30);
};
afterEach(() => {
  act(() => root && root.unmount());
  root = undefined;
  document.body.innerHTML = '';
});
const all = <T extends HTMLElement>(sel: string): T[] => Array.prototype.slice.call(document.body.querySelectorAll(sel)) as T[];
const body = (): string => document.body.textContent || '';
const btn = (t: string): HTMLButtonElement | undefined => all<HTMLButtonElement>('button').filter((b) => (b.textContent || '').trim() === t && !b.disabled).pop();
const press = async (t: string): Promise<void> => {
  await until(() => !!btn(t), `${t} 단추`);
  await act(async () => btn(t)!.click());
  await pause(60);
};
const type = async (label: string, v: string): Promise<void> => {
  const el = all<HTMLInputElement>('input').filter((x) => {
    const l = x.id && document.querySelector(`label[for="${x.id}"]`);
    return x.getAttribute('aria-label') === label || (!!l && (l.textContent || '').indexOf(label) === 0);
  })[0];
  await act(async () => {
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(el, v);
    el.dispatchEvent(new Event('input', { bubbles: true }));
  });
  await pause(20);
};
const valueOf = (label: string): string => (all<HTMLInputElement>('input').filter((x) => x.getAttribute('aria-label') === label)[0] || { value: '' }).value;
/** 갈래 고르기(동그라미) */
const radio = async (t: string): Promise<void> => {
  const el = all<HTMLInputElement>('input[type=radio]').filter((x) => ((document.querySelector(`label[for="${x.id}"]`) || { textContent: '' }).textContent || '').trim() === t)[0];
  await act(async () => el.click());
  await pause(60);
};
const picked = (): string[] => all<HTMLInputElement>('input[type=radio]').filter((x) => x.checked).map((x) => ((document.querySelector(`label[for="${x.id}"]`) || { textContent: '' }).textContent || '').trim());

const ME = { id: 'me', name: '나', mail: 'me@school.example' };
/** 가짜 학교: 만든 계정·그룹을 기억한다. lockAfter번째 만들기 뒤에는 기록 파일이 잠긴다 */
function school(o: { users?: any[]; groups?: any[]; lockAfter?: number } = {}): { props: any; made: string[]; members: { [g: string]: string[] }; unlock: () => void } {
  const users = o.users || [];
  const groups = o.groups || [];
  const members: { [g: string]: string[] } = {};
  const made: string[] = [];
  let locked = o.lockAfter;
  const call = async (m: string, p: string, b?: any): Promise<any> => {
    const add = /^\/groups\/([^/]+)\/members\/\$ref/.exec(p);
    if (m === 'POST' && add) {
      members[add[1]] = (members[add[1]] || []).concat([b['@odata.id'].split('/').pop()]);
      return {};
    }
    if (m === 'POST' && p === '/users') {
      made.push(b.userPrincipalName);
      return { id: `n${made.length}` };
    }
    if (m === 'POST' && p === '/groups') return { id: 'g-new' };
    const g = /^\/groups\/([^/]+)\/members/.exec(p);
    if (g) return { value: (members[g[1]] || []).map((id) => ({ id })) };
    if (p.indexOf('/users?') === 0) return { value: users };
    if (p.indexOf('/directoryRoles?') === 0) return { value: [{ id: 'r', displayName: 'User Administrator' }] };
    if (p.indexOf('/directoryRoles/r/members') === 0) return { value: [{ id: 'me', '@odata.type': '#microsoft.graph.user' }] };
    return { value: [] };
  };
  let hist: any;
  const deps = (onProgress: unknown): unknown => ({
    call,
    loadHistory: async () => hist,
    saveHistory: async (h: any) => {
      if (locked !== undefined && made.length >= locked && h.runs[0].status === 'running' && !h.runs[0].rows.some((r: any) => r.steps[0].result)) throw Object.assign(new Error('잠김'), { status: 423 });
      hist = JSON.parse(JSON.stringify(h));
    },
    me: ME,
    test: false,
    onProgress,
    sleep: async () => undefined
  });
  const graph = {
    canAskScopes: true,
    call: async () => {
      throw Object.assign(new Error('없음'), { status: 404 });
    },
    getItemByPath: async () => undefined
  };
  const app = { settingsLoc: { driveId: 'd', path: 'p' }, settings: {}, me: { displayName: '나', mail: ME.mail, userPrincipalName: ME.mail }, students: [], homerooms: [] };
  const groupMap: any = {};
  groups.forEach((g) => (groupMap[g.id] = g));
  const props = { data: { users, groups, groupMap, skus: [], me: ME, call, test: false, canWrite: true, noStudentTeams: [] }, deps, onBusy: () => undefined, onDone: async () => undefined, runner: { graph, app, allowed: [ME.mail] } };
  return { props, made, members, unlock: () => (locked = undefined) };
}

describe('R4G-1 한 명 먼저 해 본 사람도 메일 그룹에 들어간다', () => {
  const users = [1, 2, 3].map((i) => ({ id: `u${i}`, displayName: `가상${i}`, userPrincipalName: `t10${i}@school.example`, mail: `t10${i}@school.example`, accountEnabled: true, assignedLicenses: [] }));
  const groups = [
    { id: 'gs', displayName: '보안모임', securityEnabled: true, mailEnabled: false, groupTypes: [] },
    { id: 'gm', displayName: '학년부메일', mail: 'grade@school.example', securityEnabled: false, mailEnabled: true, groupTypes: [] }
  ];
  const mailTo = (): string[] => users.map((u) => u.userPrincipalName).filter((m) => all('textarea,pre').concat(all('table')).some((e) => `${(e as HTMLTextAreaElement).value || ''}${e.textContent}`.indexOf(`Member '${m}'`) >= 0));
  const start = async (): Promise<ReturnType<typeof school>> => {
    const s = school({ users, groups });
    await mount(<ChangeTab {...{ ...s.props, preset: { n: 1, targets: users, on: { group: true }, t: { groupAdd: ['gs', 'gm'] } } }} />);
    await press('③ 미리 보기 만들기');
    return s;
  };
  it('모두 바꿀 때 메일 그룹 건에 먼저 해 본 사람도 들어 있고, 보안 그룹은 두 번 넣지 않는다', async () => {
    const s = await start();
    await press('한 명 먼저 해 보기');
    await press('한 명 먼저 하기');
    expect(s.members.gs).toEqual(['u1']);
    // 나머지가 남아 있으니 떠나기 전에 묻는다
    expect(stayWhy()).toBe('dirty');
    await press('2명 바꾸기');
    await press('바꾸기');
    await pause(300);
    expect(s.members.gs).toEqual(['u1', 'u2', 'u3']);
    expect(mailTo()).toEqual(users.map((u) => u.userPrincipalName));
    // 다 바꾼 뒤에는 묻지 않고, 할 일을 다시 고르면 묻는다
    expect(stayWhy()).toBeUndefined();
    await act(async () => all<HTMLInputElement>('input[type=checkbox]').filter((x) => /로그인/.test((document.querySelector(`label[for="${x.id}"]`) || { textContent: '' }).textContent || ''))[0].click());
    await pause(20);
    expect(stayWhy()).toBe('dirty');
  });
  it('직접 체크를 푼 사람은 메일 그룹에서도 뺀다', async () => {
    const s = await start();
    await act(async () => all<HTMLInputElement>('input[type=checkbox]').filter((x) => x.getAttribute('aria-label') === '가상2 포함')[0].click());
    await press('한 명 먼저 해 보기');
    await press('한 명 먼저 하기');
    await press('1명 바꾸기');
    await press('바꾸기');
    await pause(300);
    expect(s.members.gs).toEqual(['u1', 'u3']);
    expect(mailTo()).toEqual(['t101@school.example', 't103@school.example']);
  });
});

describe('계정·그룹 만들기에서 적던 것', () => {
  const STUDENT = [{ id: 's0', displayName: '가학생', userPrincipalName: '26_10101@school.example', accountEnabled: true, assignedLicenses: [], department: '1학년 1반' }];
  const CLASSES = ['101', '201'].map((c) => ({ id: `c${c}`, displayName: `2026학년도 ${c.charAt(0)}학년 ${Number(c.slice(1))}반`, mailNickname: c, securityEnabled: true, mailEnabled: false, groupTypes: [] }));
  const row = async (n: number, id: string, name: string): Promise<void> => {
    await type(`${n}번째 학번`, id);
    await type(`${n}번째 이름`, name);
  };
  const makeStudents = async (n: number): Promise<void> => {
    await press(`학생 계정 ${n}개 만들기`);
    await press('만들기');
    await pause(100);
  };
  const students = async (s: ReturnType<typeof school>): Promise<void> => {
    await mount(<NewUserTab {...s.props} />);
    await radio('학생');
    await radio('학생마다 다른 임시 비밀번호');
  };

  it('R4G-2 뒤 반에서 기록 저장이 막혀도 앞 반에서 만든 계정의 임시 비밀번호를 보이고, 못 만든 줄만 남긴다', async () => {
    const s = school({ users: STUDENT, groups: CLASSES, lockAfter: 1 });
    await students(s);
    await row(1, '10199', '가상일');
    await press('+ 줄 더하기');
    await row(2, '20199', '가상이');
    await makeStudents(2);
    expect(s.made).toHaveLength(1);
    const pw = all('[role=dialog],[role=alertdialog]').map((x) => x.textContent || '').join(' ');
    expect(pw).toContain(s.made[0]);
    expect(body()).toContain('학생 2명 가운데 1명은 만들었고, 나머지는 만들지 못해');
    const left = s.made[0].indexOf('10199') >= 0 ? '20199' : '10199';
    expect([valueOf('1번째 학번'), valueOf('2번째 학번')]).toEqual([left, '']);
    // 못 만든 줄이 남아 있으니 떠나기 전에 묻는다(R4B-1)
    expect(stayWhy()).toBe('dirty');
  });

  it('R4B-1 학생을 만든 뒤에는 묻지 않고, 다음 학생을 적으면 묻는다', async () => {
    const s = school({ users: STUDENT, groups: CLASSES });
    await students(s);
    await row(1, '10199', '가상일');
    expect(stayWhy()).toBe('dirty');
    await makeStudents(1);
    expect(s.made).toHaveLength(1);
    expect(stayWhy()).toBeUndefined();
    await row(1, '10198', '가상이');
    expect(stayWhy()).toBe('dirty');
  });

  it('R4B-1 선생님 계정을 만든 뒤에는 묻지 않고, 다음 선생님을 적으면 묻는다', async () => {
    const s = school({ users: [{ id: 't0', displayName: '가교사', userPrincipalName: 't001@school.example', accountEnabled: true, assignedLicenses: [] }] });
    await mount(<NewUserTab {...s.props} />);
    await type('1번째 성', '가');
    await type('1번째 이름(성 빼고)', '상');
    await type('1번째 계정 주소', 't900');
    await press('계정 1개 만들기');
    await press('만들기');
    await until(() => s.made.length === 1 && !stayWhy(), '만든 뒤 문이 풀림');
    await type('1번째 성', '나');
    expect(stayWhy()).toBe('dirty');
  });

  it('R4B-1 그룹을 만든 뒤에는 묻지 않고, 다음 그룹을 적으면 묻는다. R4G-3 만들기/지우기를 바꿀 때도 묻는다', async () => {
    const s = school();
    await mount(<GroupMakeDeleteTab {...s.props} />);
    await type('그룹 이름', '가상 동아리 1');
    await press('그룹 만들기');
    await press('만들기');
    await until(() => !stayWhy(), '만든 뒤 문이 풀림');
    // 적은 것이 없으면 묻지 않고 바뀐다
    await radio('그룹 지우기');
    expect(picked()).toContain('그룹 지우기');
    await radio('그룹 만들기');
    await type('그룹 이름', '가상 동아리 2');
    expect(stayWhy()).toBe('dirty');
    await radio('그룹 지우기');
    expect(body()).toContain('적던 내용이 있습니다');
    expect(picked()).toContain('그룹 만들기');
  });

  it('R4G-3 교사·직원/학생을 바꿀 때 적던 명단이 있으면 묻는다', async () => {
    const s = school({ users: STUDENT, groups: CLASSES });
    await mount(<NewUserTab {...s.props} />);
    await type('1번째 성', '가');
    await radio('학생');
    expect(body()).toContain('적던 내용이 있습니다');
    expect(picked()).toContain('교사·직원');
    expect(valueOf('1번째 성')).toBe('가');
  });
});

describe('R4B-7 학생 계정 전환에서 직접 고른 계정', () => {
  it('고르면 떠나기 전에 묻고, 자동으로 되돌리거나 그대로 바꾸기를 끝내면 묻지 않는다', async () => {
    const buf = (await textWorkbook([{ name: '학생', rows: [['학년', '반', '번호', '이름'], ['2', '1', '1', '가상일']] }])) as ArrayBuffer;
    const from = new Uint8Array(buf);
    const plain = new Uint8Array(new ArrayBuffer(from.length));
    plain.set(from);
    let hist: any;
    const graph = {
      call: async (m: string, p: string) => {
        if (m === 'POST' && p === '/users') return { id: 'n1' };
        if (/\/content$/.test(p)) return hist;
        return /^\/me/.test(p) ? { id: 'me' } : { value: [] };
      },
      getItemByPath: async (_d: string, p: string) => (hist && /계정/.test(p) ? { id: 'h', name: 'h', eTag: '1' } : undefined),
      download: async () => hist,
      upload: async (_d: string, p: string, b: any) => {
        hist = b;
        return { id: 'h', name: p, eTag: '1' };
      }
    };
    const data = { settings: {}, settingsLoc: { driveId: 'd', path: 'p' }, students: [], homerooms: [], me: { displayName: '나', mail: ME.mail, userPrincipalName: ME.mail } };
    await mount(<AdminStudentAccounts {...({ data, graph, config: {} } as any)} />);
    const input = all<HTMLInputElement>('input[type=file]')[0];
    Object.defineProperty(input, 'files', { value: [{ name: '학생.xlsx', size: plain.length, arrayBuffer: async () => plain.buffer }], configurable: true });
    await act(async () => {
      input.dispatchEvent(new Event('change', { bubbles: true }));
    });
    await pause(200);
    await act(async () => all<HTMLButtonElement>('button').filter((b) => /학교 계정 읽고 미리 보기/.test(b.textContent || '') && !b.disabled)[0].click());
    const pick = (): HTMLSelectElement | undefined => all<HTMLSelectElement>('select').filter((x) => x.getAttribute('aria-label') === '가상일 학생 계정 직접 고르기')[0];
    await until(() => !!pick(), '고르는 칸');
    const choose = async (v: string): Promise<void> => {
      await act(async () => {
        const el = pick()!;
        Object.getOwnPropertyDescriptor(HTMLSelectElement.prototype, 'value')!.set!.call(el, v);
        el.dispatchEvent(new Event('change', { bubbles: true }));
      });
      await pause(20);
    };
    expect(stayWhy()).toBeUndefined();
    await choose('new');
    expect(stayWhy()).toBe('dirty');
    await choose('');
    expect(stayWhy()).toBeUndefined();
    // 새 계정으로 고르고 모두 바꾸기를 끝내면 더 묻지 않는다
    await choose('new');
    await type('학교 대표 비밀번호', 'Gasang!2027');
    await act(async () => all<HTMLInputElement>('input[type=checkbox]').filter((x) => /바로 하기/.test((document.querySelector(`label[for="${x.id}"]`) || { textContent: '' }).textContent || ''))[0].click());
    await press('모두 바꾸기 (1명)');
    await press('1명 바꾸기');
    await until(() => /완료 1 · 실패 0/.test(body()), '바꾸기 끝');
    await until(() => !stayWhy(), '문이 풀림');
  });
});
