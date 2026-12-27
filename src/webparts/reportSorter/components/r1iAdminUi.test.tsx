/**
 * @jest-environment jsdom
 */
/**
 * 1회차 점검에서 고친 관리 화면(M3T-1~3). 가짜 저장·가짜 Graph만 쓰고 학교 시스템에는 닿지 않는다. 이름·계정은 지어낸 값.
 */
const saveMock = jest.fn();
jest.mock('../services/config', () => ({ ...jest.requireActual('../services/config'), saveSettingsAs: (...a: unknown[]) => saveMock(...a) }));
jest.mock('../services/audit', () => ({ ...jest.requireActual('../services/audit'), audit: () => undefined }));

import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { AdminViewParts, IFeatureInfo } from './AdminView';
import { ChangeTab } from './M365CenterView';
import type { IAppSettings } from '../services/config';

const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;
let root: Root | undefined;
const flush = async (n: number = 8): Promise<void> => {
  for (let i = 0; i < n; i++)
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 2));
    });
};
const mount = async (el: React.ReactElement): Promise<void> => {
  (globalThis as unknown as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
  const host = document.createElement('div');
  document.body.appendChild(host);
  root = createRoot(host);
  await act(async () => {
    root!.render(el);
  });
  await flush();
};
beforeEach(() => saveMock.mockReset());
afterEach(() => {
  act(() => {
    if (root) root.unmount();
  });
  root = undefined;
  document.body.innerHTML = '';
});
const all = <T extends HTMLElement>(sel: string): T[] => Array.prototype.slice.call(document.body.querySelectorAll(sel)) as T[];
const body = (): string => document.body.textContent || '';
const btn = (t: string): HTMLButtonElement | undefined => all<HTMLButtonElement>('button').filter((b) => (b.textContent || '').trim() === t)[0];
const press = async (b: HTMLButtonElement | undefined): Promise<void> => {
  if (!b || b.disabled) throw new Error(`누를 수 없음\n${body()}`);
  await act(async () => {
    b.click();
  });
  await flush(20);
};
const type = async (el: HTMLInputElement, v: string): Promise<void> => {
  await act(async () => {
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(el, v);
    el.dispatchEvent(new Event('input', { bubbles: true }));
  });
  await flush();
};

describe('M3T-1 계정 여러 개 지우기', () => {
  /** 지운 계정이 목록에 lag번 더 보이는 서버 */
  const run = async (lag: number): Promise<string[]> => {
    const users = [1, 2, 3, 4].map((i) => ({ id: `u${i}`, displayName: `가상${i}`, userPrincipalName: `26_1010${i}@school.example`, accountEnabled: true, assignedLicenses: [] }));
    const gone: { [id: string]: number } = {};
    const deleted: string[] = [];
    const call = async (m: string, p: string): Promise<unknown> => {
      if (m === 'DELETE') {
        const id = /users\/([^/?]+)/.exec(p)![1];
        gone[id] = lag;
        deleted.push(id);
        return {};
      }
      if (p.indexOf('/users?') === 0) return { value: users.filter((u) => gone[u.id] === undefined || gone[u.id]-- > 0) };
      if (p.indexOf('/directoryRoles?') === 0) return { value: [{ id: 'r', displayName: 'User Administrator' }] };
      if (p.indexOf('/directoryRoles/r/members') === 0) return { value: [{ id: 'me', '@odata.type': '#microsoft.graph.user' }] };
      return { value: [] };
    };
    let hist: unknown;
    const me = { id: 'me', name: '나', mail: 'me@school.example' };
    const deps = (on: unknown): unknown => ({ call, loadHistory: async () => hist, saveHistory: async (h: unknown) => { hist = h; }, me, test: false, onProgress: on, sleep: async () => undefined });
    const props = { data: { users, groups: [], groupMap: {}, skus: [], me, call, test: false, canWrite: true }, deps, onBusy: () => undefined, onDone: async () => undefined, preset: { n: 1, targets: users, on: { del: true } } };
    await mount(<ChangeTab {...(props as unknown as React.ComponentProps<typeof ChangeTab>)} />);
    await press(btn('③ 미리 보기 만들기'));
    await press(btn('한 명 먼저 해 보기'));
    await press(btn('한 명 먼저 하기'));
    expect(deleted).toEqual(['u1']);
    // 미리 보기가 남아 있고 나머지를 한 번에 지울 수 있다
    expect(body()).toContain('④ 미리 보기');
    await press(btn('3개 계정 지우기'));
    await type(all<HTMLInputElement>('[role=dialog] input,[role=alertdialog] input').pop()!, '3');
    await press(btn('지우기'));
    return deleted;
  };
  it('한 명 먼저 지운 뒤 나머지를 한 번에 지운다', async () => {
    expect(await run(0)).toEqual(['u1', 'u2', 'u3', 'u4']);
  });
  it('지운 계정이 목록에 잠깐 더 보여도 이어진다', async () => {
    expect(await run(1)).toEqual(['u1', 'u2', 'u3', 'u4']);
  });
});

describe('M3T-2 기능 켜기·끄기: 다른 관리자가 그사이 바꾼 것', () => {
  const FEATURES = [{ key: 'rooms', icon: '1', title: '특별실' }, { key: 'polls', icon: '2', title: '투표' }, { key: 'meeting', icon: '3', title: '회의' }] as IFeatureInfo[];
  let saved: IAppSettings;
  function Host(): React.ReactElement {
    const [settings, setSettings] = React.useState<IAppSettings>({});
    const props = { data: { settings, me: { displayName: '가상' } }, graph: {}, config: {}, features: FEATURES, onSettings: (s: IAppSettings) => { saved = s; setSettings(s); } };
    return <AdminViewParts.FeaturesTab {...(props as unknown as React.ComponentProps<typeof AdminViewParts.FeaturesTab>)} />;
  }
  const pick = async (title: string, t: string): Promise<void> => {
    const tr = all('tbody tr').filter((r) => (r.innerHTML || '').indexOf(title) >= 0)[0];
    await press((Array.prototype.slice.call(tr.querySelectorAll('button')) as HTMLButtonElement[]).filter((b) => (b.textContent || '').trim() === t)[0]);
  };
  it('첫 저장에서 합쳐진 값으로 화면을 맞춰, 두 번째 저장이 되돌리지 않는다', async () => {
    // 저장하는 사이 다른 관리자가 투표를 숨기고 이름을 바꿈
    saveMock.mockImplementationOnce(async (_g: unknown, _d: unknown, s: IAppSettings) => ({ ...s, features: { ...s.features, polls: { mode: 'admin', hide: true } }, texts: { names: { polls: '의견 모으기' } } }));
    saveMock.mockImplementation(async (_g: unknown, _d: unknown, s: IAppSettings) => s);
    await mount(<Host />);
    await pick('특별실', '점검 중');
    await press(btn('저장'));
    expect(saved.features!.polls).toEqual({ mode: 'admin', hide: true });
    // 바꾼 것이 없으니 저장 단추는 꺼져 있다
    expect(btn('저장')!.disabled).toBe(true);
    await pick('회의', '숨김');
    await press(btn('저장'));
    expect(saved.features!.polls).toEqual({ mode: 'admin', hide: true });
    expect(saved.features!.rooms.mode).toBe('admin');
    expect(saved.features!.meeting).toEqual({ mode: 'admin', hide: true });
    expect(saved.texts!.names).toEqual({ polls: '의견 모으기' });
  });
  it('저장이 실패하면 고르던 것이 그대로 남는다', async () => {
    saveMock.mockRejectedValue(new Error('서버 오류'));
    await mount(<Host />);
    await pick('특별실', '점검 중');
    await press(btn('저장'));
    expect(body()).toContain('저장하지 못했습니다');
    expect(btn('저장')!.disabled).toBe(false);
  });
});

describe('M3T-3 설정 저장이 실패했을 때', () => {
  const props = (): never =>
    ({
      data: { settings: {}, settingsLoc: { driveId: 'd', path: '설정' }, me: { displayName: '가상' } },
      graph: { upload: async () => ({}), download: async () => ({ at: 'x', events: [{ start: '2026-12-01', end: '2026-12-01', title: '시험' }] }) },
      config: {},
      onSettings: () => undefined
    }) as never;
  beforeEach(() => saveMock.mockRejectedValue(new Error('서버 오류')));
  it('적은 NEIS 인증키가 지워지지 않는다', async () => {
    const el = React.createElement(AdminViewParts.NeisBox, props());
    await mount(el);
    const input = all<HTMLInputElement>('input')[0];
    await type(input, 'abcd1234');
    const save = all<HTMLButtonElement>('button').filter((b) => /저장|바꾸기|넣기/.test(b.textContent || '') && !b.disabled)[0];
    await press(save);
    expect(saveMock).toHaveBeenCalledTimes(1);
    expect(body()).toContain('저장하지 못했습니다');
    expect(all<HTMLInputElement>('input')[0].value).toBe('abcd1234');
  });
  it('학사력 파일은 됐다고 하지 않는다', async () => {
    await mount(React.createElement(AdminViewParts.SchoolCalBox, props()));
    await press(btn('🔄 흐름이 저장한 파일 확인·쓰기'));
    expect(saveMock).toHaveBeenCalledTimes(1);
    expect(body()).toContain('저장하지 못했습니다');
    expect(body()).not.toContain('흐름이 저장한 학사력을 씁니다');
    saveMock.mockResolvedValue({});
    await press(btn('🔄 흐름이 저장한 파일 확인·쓰기'));
    expect(body()).toContain('흐름이 저장한 학사력을 씁니다');
  });
});
