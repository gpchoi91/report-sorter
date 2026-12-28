/**
 * @jest-environment jsdom
 */
/** 부서 공간의 '자주 쓰는 기능': 넣은 기능은 부서 처음 화면에 바로 보이고, 담당자용 기능을 넣으면 그 부서 선생님께 열린다. 이름은 지어낸 값 */
jest.setTimeout(60000);
let file: { [k: string]: unknown } = {};
let writes = 0;
const saved: { deptSpaces?: { [id: string]: { opens?: string[] } } }[] = [];
let failSettings = false;
let dropOpens = false;
let elsewhere: string[] | undefined;
let failDoc = false;
jest.mock('../services/store', () => ({
  ...jest.requireActual('../services/store'),
  readText: jest.fn(async () => JSON.stringify(file)),
  readJsonTagged: jest.fn(async () => ({ value: JSON.parse(JSON.stringify(file)), tag: { itemId: 'i', eTag: 'e' } })),
  writeJsonIf: jest.fn(async (_g: unknown, _l: unknown, _r: string, v: { [k: string]: unknown }) => {
    if (failDoc) throw new Error('부서 파일 못 씀');
    writes++;
    file = JSON.parse(JSON.stringify(v));
    return { itemId: 'i', eTag: 'e' };
  })
}));
jest.mock('../services/config', () => ({
  ...jest.requireActual('../services/config'),
  deptOpensNow: jest.fn(async () => elsewhere),
  saveSettingsAs: jest.fn(async (_g: unknown, _d: unknown, s: { deptSpaces: { [id: string]: object } }) => {
    if (failSettings) throw new Error('못 씀');
    saved.push(JSON.parse(JSON.stringify(s)));
    return dropOpens ? { ...s, deptSpaces: { d1: { ...s.deptSpaces.d1, opens: [] } } } : s;
  })
}));
jest.mock('../services/audit', () => ({ audit: jest.fn() }));

import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act } from 'react-dom/test-utils';
import type { FeatureMode, IAppData, IAppSettings } from '../services/config';
import type { Graph } from '../services/graph';
import { deptSpaces, openedByDept } from '../services/deptSpace';
import { DeptSpaceView } from './DeptSpaceView';

(globalThis as unknown as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;

const FEATURES: { key: string; title: string; mode: FeatureMode }[] = [
  { key: 'lookup', title: '수업·분반 조회', mode: 'all' },
  { key: 'ttMake', title: '시간표 짜기', mode: 'managers' },
  { key: 'm365', title: 'M365 간편 관리센터', mode: 'managers' },
  { key: 'training', title: '연수증 제출', mode: 'admin' }
];
const base = (opens?: string[]): IAppSettings =>
  ({
    deptGroups: [{ id: 'd1', name: '가상기획부', people: [{ name: '봄가람', email: 'member@x' }] }],
    deptSpaces: { d1: { on: true, managers: [{ name: '하늘빛', email: 'head@x' }], ...(opens ? { opens } : {}) } }
  }) as unknown as IAppSettings;

/** 앱처럼 다시 그려도 같은 것(바뀌면 부서 자료를 다시 읽는다) */
const LOC = { driveId: 'd', path: 'p' };
const GRAPH = {} as Graph;

let root: Root | undefined;
let now: IAppSettings;
const opened: string[] = [];
const rest = async (): Promise<void> => {
  for (let i = 0; i < 4; i++) await act(async () => new Promise<void>((resolve) => setTimeout(resolve, 10)));
};
const show = async (mail: string, s: IAppSettings, admin: boolean): Promise<void> => {
  now = s;
  const H = (): React.ReactElement => {
    const [settings, setSettings] = React.useState(s);
    now = settings;
    const data = { settings, settingsLoc: LOC, me: { id: 'i', displayName: '봄가람', mail, userPrincipalName: mail } } as unknown as IAppData;
    const can = (k: string): boolean => {
      const f = FEATURES.find((x) => x.key === k)!;
      return f.mode === 'all' || admin || (f.mode === 'managers' && openedByDept(settings, k, { mail }));
    };
    return (
      <DeptSpaceView
        graph={GRAPH}
        data={data}
        dept={deptSpaces(settings)[0]}
        admin={admin}
        features={FEATURES.map((f) => ({ ...f, icon: '', color: '#000', desc: `${f.title} 설명` }))}
        canOpen={can}
        onOpenFeature={(k) => opened.push(k)}
        onSettings={setSettings}
      />
    );
  };
  const box = document.createElement('div');
  document.body.appendChild(box);
  root = createRoot(box);
  await act(async () => root!.render(<H />));
  await rest();
};
const click = async (re: RegExp): Promise<void> => {
  const b = (Array.prototype.slice.call(document.querySelectorAll('button')) as HTMLButtonElement[]).filter((x) => re.test((x.textContent || '').trim()))[0];
  expect(b).toBeTruthy();
  await act(async () => b.click());
  await rest();
};
const tick = (title: string): HTMLInputElement =>
  (Array.prototype.slice.call(document.querySelectorAll('label')) as HTMLElement[]).filter((x) => (x.textContent || '').indexOf(title) >= 0 && x.querySelector('input'))[0].querySelector('input') as HTMLInputElement;
const toggle = async (title: string): Promise<void> => {
  await act(async () => tick(title).click());
};
/** 부서 처음 화면의 타일 이름(순서대로) */
const tiles = (): string[] => (Array.prototype.slice.call(document.querySelectorAll('button h2')) as HTMLElement[]).map((x) => x.textContent || '');
const SAVE = /^처음 화면 설정 저장/;
const text = (): string => document.body.textContent || '';

describe('부서의 자주 쓰는 기능과 담당자용 기능', () => {
  beforeEach(() => {
    file = {};
    writes = 0;
    saved.length = 0;
    opened.length = 0;
    failSettings = false;
    dropOpens = false;
    elsewhere = undefined;
    failDoc = false;
  });
  afterEach(() => {
    act(() => root!.unmount());
    document.body.innerHTML = '';
  });
  it('학교 관리자가 체크해 저장하면 열리고, 체크를 빼면 닫힌다', async () => {
    await show('admin@x', base(), true);
    await click(/가상기획부 관리/);
    await toggle('시간표 짜기');
    await toggle('수업·분반 조회');
    await click(SAVE);
    expect(now.deptSpaces!.d1.opens).toEqual(['ttMake']);
    expect(now.deptSpaces!.d1.managers).toEqual([{ name: '하늘빛', email: 'head@x' }]);
    expect(file.links).toEqual(['ttMake', 'lookup']);
    expect(['member@x', 'head@x', 'other@x'].map((mail) => openedByDept(now, 'ttMake', { mail }))).toEqual([true, true, false]);
    expect(text()).toContain('부서 처음 화면 설정을 저장했습니다.');
    await toggle('시간표 짜기');
    await click(SAVE);
    expect([now.deptSpaces!.d1.opens, file.links]).toEqual([[], ['lookup']]);
  });
  it('담당자용이 아닌 기능만 바꾸면 학교 설정은 건드리지 않는다', async () => {
    await show('admin@x', base(['ttMake']), true);
    await click(/가상기획부 관리/);
    expect(tick('시간표 짜기').checked).toBe(true);
    await toggle('수업·분반 조회');
    await click(SAVE);
    expect([saved.length, writes]).toEqual([0, 1]);
    expect(now.deptSpaces!.d1.opens).toEqual(['ttMake']);
  });
  it('M365 간편 관리센터와 관리자만 쓰는 기능은 체크해도 부서에 열리지 않는다', async () => {
    await show('admin@x', base(), true);
    await click(/가상기획부 관리/);
    expect(text()).toContain('담당자에게만 보임');
    expect(text()).toContain('지금은 관리자만');
    await toggle('M365 간편 관리센터');
    await toggle('연수증 제출');
    await click(SAVE);
    expect(saved.length).toBe(0);
    expect(file.links).toEqual(['m365', 'training']);
  });
  it('부서 관리자는 담당자용 기능을 넣거나 뺄 수 없다', async () => {
    await show('head@x', base(['ttMake']), false);
    await click(/가상기획부 관리/);
    expect([tick('시간표 짜기').checked, tick('시간표 짜기').disabled, tick('수업·분반 조회').disabled]).toEqual([true, true, false]);
    await toggle('수업·분반 조회');
    await click(SAVE);
    expect([saved.length, writes]).toEqual([0, 1]);
    expect(now.deptSpaces!.d1.opens).toEqual(['ttMake']);
  });
  it('그사이 다른 관리자가 연 기능을 바꿨으면 알리고 저장하지 않는다', async () => {
    file = { links: ['ttMake'] };
    elsewhere = ['ttMake'];
    await show('admin@x', base(), true);
    await click(/가상기획부 관리/);
    await toggle('시간표 짜기');
    await click(SAVE);
    await act(async () => new Promise<void>((resolve) => setTimeout(resolve, 1700)));
    await rest();
    expect([saved.length, writes]).toEqual([0, 0]);
    expect(text()).toContain('앱을 새로 고친 뒤');
    // 담당자용 기능을 건드리지 않고 다른 것만 바꾸면 막지 않는다
    await toggle('시간표 짜기');
    await toggle('수업·분반 조회');
    await click(SAVE);
    await act(async () => new Promise<void>((resolve) => setTimeout(resolve, 1700)));
    await rest();
    expect([saved.length, writes]).toEqual([0, 1]);
    expect(text()).toContain('저장했습니다');
    // 아직 안 열린 체크가 있으면 열지 않았다고 함께 알린다
    expect(text()).toContain('담당자용 기능은 열지 않았습니다');
    expect(text()).not.toContain('아래 저장을 누르면 열립니다');
  });
  it('여는 것은 저장되고 부서 파일만 못 쓰면 그렇게 알린다', async () => {
    await show('admin@x', base(), true);
    await click(/가상기획부 관리/);
    await toggle('시간표 짜기');
    failDoc = true;
    await click(SAVE);
    expect(now.deptSpaces!.d1.opens).toEqual(['ttMake']);
    expect(text()).toContain('저장하지 못했습니다');
    expect(text()).toContain('열고 닫은 것은 이미 저장됐습니다');
    failDoc = false;
    await toggle('수업·분반 조회');
    await click(SAVE);
    expect(text()).not.toContain('열고 닫은 것은 이미 저장됐습니다');
  });
  it('연 기능이 나중에 모두 사용이 돼도 부서 관리자에게는 잠겨 있다(빼도 안 빠지는 체크를 보이지 않게)', async () => {
    await show('head@x', base(['ttMake', 'training']), false);
    await click(/가상기획부 관리/);
    expect([tick('연수증 제출').checked, tick('연수증 제출').disabled]).toEqual([true, true]);
    expect(text()).toContain('학교 관리자가 정함');
  });
  it('부서 파일에만 적힌 담당자용 기능은 선생님께 안 보이고, 관리자에게는 저장하면 열린다고 알린다', async () => {
    file = { links: ['ttMake'] };
    await show('member@x', base(), false);
    expect(text()).not.toContain('시간표 짜기');
    act(() => root!.unmount());
    document.body.innerHTML = '';
    await show('admin@x', base(), true);
    await click(/가상기획부 관리/);
    expect(text()).toContain('아직 부서 선생님께 열리지 않았습니다');
    await click(SAVE);
    expect(now.deptSpaces!.d1.opens).toEqual(['ttMake']);
    expect(text()).not.toContain('아직 부서 선생님께 열리지 않았습니다');
  });
  it('넣은 기능은 부서 처음 화면에 바로 보이고 한 번 눌러 열린다', async () => {
    file = { links: ['lookup'] };
    await show('member@x', base(['ttMake']), false);
    expect(tiles()).toEqual(['부서 공지', '업무 분장', '수업·분반 조회', '시간표 짜기']);
    expect(text()).toContain('시간표 짜기 설명');
    expect(text()).not.toContain('자주 쓰는 기능');
    await click(/^시간표 짜기/);
    expect(opened).toEqual(['ttMake']);
  });
  it('부서 관리자에게도 바로 보이고 부서 관리는 늘 맨 끝이다', async () => {
    file = { links: ['lookup'] };
    await show('head@x', base(['ttMake']), false);
    expect(tiles()).toEqual(['부서 공지', '업무 분장', '수업·분반 조회', '시간표 짜기', '가상기획부 관리']);
  });
  it('관리에서 저장하면 부서 처음 화면에 바로 보이고, 빼면 바로 사라진다', async () => {
    await show('head@x', base(), false);
    await click(/가상기획부 관리/);
    await toggle('수업·분반 조회');
    await click(SAVE);
    await click(/^← 가상기획부 처음/);
    expect(tiles()).toContain('수업·분반 조회');
    await click(/가상기획부 관리/);
    await toggle('수업·분반 조회');
    await click(SAVE);
    await click(/^← 가상기획부 처음/);
    expect(tiles()).toEqual(['부서 공지', '업무 분장', '가상기획부 관리']);
  });
  it('열 수 없는 기능은 넣어 두어도 부서 처음 화면에 보이지 않는다', async () => {
    file = { links: ['m365', 'training', 'ttMake', 'noSuch', 'lookup'] };
    await show('member@x', base(), false);
    expect(tiles()).toEqual(['부서 공지', '업무 분장', '수업·분반 조회']);
  });
  it('보일 기능에서 자주 쓰는 기능을 꺼 둔 부서는 그대로 안 보이고, 관리 화면에서 까닭을 알린다', async () => {
    file = { links: ['lookup'], hidden: { links: true } };
    await show('member@x', base(['ttMake']), false);
    expect(tiles()).toEqual(['부서 공지', '업무 분장']);
    act(() => root!.unmount());
    document.body.innerHTML = '';
    await show('head@x', base(['ttMake']), false);
    await click(/가상기획부 관리/);
    expect(text()).toContain('꺼 두어 보이지 않습니다');
    await toggle('🔗 자주 쓰는 기능');
    expect(text()).not.toContain('꺼 두어 보이지 않습니다');
    await click(SAVE);
    await click(/^← 가상기획부 처음/);
    expect(tiles()).toEqual(['부서 공지', '업무 분장', '수업·분반 조회', '시간표 짜기', '가상기획부 관리']);
  });
  it('공지와 업무 분장을 꺼도 넣은 기능이 있으면 ‘보일 기능이 없습니다’라고 하지 않는다', async () => {
    file = { links: ['lookup'], hidden: { notice: true, duties: true } };
    await show('member@x', base(), false);
    expect(tiles()).toEqual(['수업·분반 조회']);
    expect(text()).not.toContain('보일 기능이 없습니다');
    act(() => root!.unmount());
    document.body.innerHTML = '';
    file = { hidden: { notice: true, duties: true } };
    await show('member@x', base(), false);
    expect(text()).toContain('보일 기능이 없습니다');
  });
  it('학교 설정을 저장하지 못하면 알리고 부서 파일도 바꾸지 않는다', async () => {
    await show('admin@x', base(), true);
    await click(/가상기획부 관리/);
    await toggle('시간표 짜기');
    failSettings = true;
    await click(SAVE);
    expect(text()).toContain('저장하지 못했습니다');
    expect(writes).toBe(0);
    failSettings = false;
    dropOpens = true;
    await click(SAVE);
    expect(text()).toContain('설정에 반영되지 않았습니다');
    expect([writes, tick('시간표 짜기').checked]).toEqual([0, true]);
  });
});
