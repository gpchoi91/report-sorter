/**
 * @jest-environment jsdom
 */
/** 시간표 짜기는 운영에서도 관리자와 담당자만: 앱 처음 화면과 바로가기 주소로 열어 본다. 이름은 지어낸 값 */
jest.setTimeout(60000);
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));
jest.mock('./TtMakeView', () => ({ __esModule: true, default: () => '시간표 짜기 화면' }));
jest.mock('../services/config', () => ({ ...jest.requireActual('../services/config'), loadAppData: jest.fn() }));

import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act } from 'react-dom/test-utils';
import { DEFAULT_CONFIG, IAppSettings, loadAppData } from '../services/config';
import { setAppEnv } from '../services/env';
import type { Graph } from '../services/graph';
import ReportSorter from './ReportSorter';

(globalThis as unknown as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;

let root: Root | undefined;
/** 모든 요청이 '못 읽음'인 가짜 연결 */
const graph = new Proxy({}, { get: (_t, k) => (k === 'then' ? undefined : k === 'canAskScopes' ? false : async () => Promise.reject(new Error('시험'))) }) as unknown as Graph;
const open = async (mail: string, settings: object, feature?: string): Promise<string> => {
  (loadAppData as jest.Mock).mockResolvedValue({
    driveId: 'd', rosterDriveId: 'd', homerooms: [], students: [], settingsLoc: { driveId: 'd', path: 'p' },
    me: { id: mail, displayName: '봄가람', mail, userPrincipalName: mail }, settings
  });
  const box = document.createElement('div');
  document.body.appendChild(box);
  root = createRoot(box);
  await act(async () => {
    root!.render(React.createElement(ReportSorter, { graph, config: DEFAULT_CONFIG, isDarkTheme: false, initialFeature: feature }));
  });
  for (let i = 0; i < 5; i++) await act(async () => new Promise<void>((resolve) => setTimeout(resolve, 30)));
  return box.textContent || '';
};
const settings = (tt?: object): IAppSettings => ({ admins: [{ name: '하늘빛', email: 'admin@x' }], features: tt ? { ttMake: tt } : {} }) as unknown as IAppSettings;

describe('시간표 짜기: 운영에서도 관리자와 담당자만', () => {
  beforeEach(() => {
    sessionStorage.clear();
    setAppEnv('production');
  });
  afterEach(() => {
    act(() => root!.unmount());
    document.body.innerHTML = '';
  });
  it('관리자는 바로가기로 열린다', async () => {
    expect(await open('admin@x', settings(), 'ttMake')).toContain('시간표 짜기 화면');
  });
  it('담당자로 넣은 선생님께는 타일이 보이고 바로가기로도 열린다', async () => {
    const s = { ...settings(), ttMake: { managers: [{ name: '봄가람', email: 'Teacher@x' }] } };
    expect(await open('teacher@x', s, 'ttMake')).toContain('시간표 짜기 화면');
    act(() => root!.unmount());
    const home = await open('teacher@x', s);
    expect(home).toContain('시간표 짜기');
    expect(home).not.toContain('담당자·권한');
  });
  it('시간표 짜기를 넣은 부서: 그 부서 선생님·부서 관리자는 바로가기로 열리고 처음 화면에는 부서 타일만, 다른 부서 선생님은 안 열린다', async () => {
    const dept = (opens: string[], people: string[], tt?: object): IAppSettings =>
      ({
        ...settings(tt),
        deptGroups: [
          { id: 'dplan', name: '가상기획부', people: people.map((m) => ({ name: '봄가람', email: m })) },
          { id: 'dinfo', name: '가상정보부', people: [{ name: '봄가람', email: 'other@x' }] }
        ],
        deptSpaces: { dplan: { on: true, managers: [{ name: '봄가람', email: 'head@x' }], opens }, dinfo: { on: true } }
      }) as unknown as IAppSettings;
    const tries: [string, IAppSettings, boolean][] = [
      ['teacher@x', dept(['ttMake'], ['teacher@x']), true],
      ['head@x', dept(['ttMake'], ['teacher@x']), true],
      ['other@x', dept(['ttMake'], ['teacher@x']), false],
      ['teacher@x', dept(['ttMake'], []), false],
      ['teacher@x', dept([], ['teacher@x']), false],
      // '관리자만'으로 닫은 기능은 부서가 이기지 않는다
      ['teacher@x', dept(['ttMake'], ['teacher@x'], { mode: 'admin', hide: true }), false]
    ];
    for (const [mail, s, ok] of tries) {
      expect([mail, (await open(mail, s, 'ttMake')).indexOf('시간표 짜기 화면') >= 0]).toEqual([mail, ok]);
      act(() => root!.unmount());
      document.body.innerHTML = '';
    }
    const home = await open('teacher@x', dept(['ttMake'], ['teacher@x']));
    expect(home).toContain('가상기획부');
    expect(home).not.toContain('시간표 짜기');
  });
  it('다른 선생님은 바로가기로도, 설정이 모두 사용으로 저장돼 있어도 열리지 않고 처음 화면에 타일도 없다', async () => {
    const text = await open('teacher@x', settings({ mode: 'all' }), 'ttMake');
    expect(text).not.toContain('시간표 짜기 화면');
    act(() => root!.unmount());
    const home = await open('teacher@x', settings());
    expect(home).toContain('시간표 확인');
    expect(home).not.toContain('시간표 짜기');
  });
});
