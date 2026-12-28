/**
 * @jest-environment jsdom
 */
/** 반 배정은 관리자와 담당자만: 앱 처음 화면과 바로가기 주소로 열어 본다. 이름은 지어낸 값 */
jest.setTimeout(60000);
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));
jest.mock('./ClassAssignView', () => ({ __esModule: true, default: () => '반 배정 화면' }));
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
/** 부서 파일만 읽히고 나머지 요청은 '못 읽음'인 가짜 연결 */
const DEPT_DOC = JSON.stringify({ v: 1, notices: [], duties: [], links: ['classAssign', 'schedule'] });
const graph = new Proxy({}, { get: (_t, k) => (k === 'then' ? undefined : k === 'canAskScopes' ? false : async (_d: string, p?: string) => k === 'download' && String(p).indexOf('부서 공간/dplan.json') >= 0 ? DEPT_DOC : Promise.reject(new Error('시험'))) }) as unknown as Graph;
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
const settings = (tt?: object): IAppSettings => ({ admins: [{ name: '하늘빛', email: 'admin@x' }], features: tt ? { classAssign: tt } : {} }) as unknown as IAppSettings;

describe.each(['production', 'test'] as const)('반 배정: 관리자와 담당자만(%s)', (env) => {
  beforeEach(() => {
    sessionStorage.clear();
    setAppEnv(env);
  });
  afterEach(() => {
    act(() => root!.unmount());
    document.body.innerHTML = '';
  });
  it('관리자는 바로가기로 열리고 처음 화면에 타일이 있다', async () => {
    expect(await open('admin@x', settings(), 'classAssign')).toContain('반 배정 화면');
    act(() => root!.unmount());
    expect(await open('admin@x', settings())).toContain('반 배정');
  });
  it('담당자로 넣은 선생님께는 타일이 보이고 바로가기로도 열린다', async () => {
    const s = { ...settings(), classAssign: { managers: [{ name: '봄가람', email: 'Teacher@x' }] } };
    expect(await open('teacher@x', s, 'classAssign')).toContain('반 배정 화면');
    act(() => root!.unmount());
    const home = await open('teacher@x', s);
    expect(home).toContain('반 배정');
    expect(home).not.toContain('담당자·권한');
  });
  it('부서의 자주 쓰는 기능에 넣어도 담당자가 아니면 열리지 않는다(성적과 떼기 목록이 들어 있음)', async () => {
    const s = {
      ...settings(),
      deptGroups: [{ id: 'dplan', name: '가상기획부', people: [{ name: '봄가람', email: 'teacher@x' }] }],
      deptSpaces: { dplan: { on: true, managers: [{ name: '봄가람', email: 'head@x' }], opens: ['classAssign'] } }
    } as unknown as IAppSettings;
    for (const mail of ['teacher@x', 'head@x']) {
      expect(await open(mail, s, 'classAssign')).not.toContain('반 배정 화면');
      act(() => root!.unmount());
      document.body.innerHTML = '';
    }
    // 부서 공간 처음 화면: 함께 등록한 다른 기능은 바로 보이고, 반 배정은 담당자에게만 보인다
    const spot = await open('teacher@x', s, 'dept:dplan');
    expect(spot).toContain('업무 분장');
    expect(spot).toContain('시간표 확인');
    expect(spot).not.toContain('반 배정');
    act(() => root!.unmount());
    document.body.innerHTML = '';
    sessionStorage.clear();
    expect(await open('teacher@x', { ...s, classAssign: { managers: [{ name: '봄가람', email: 'teacher@x' }] } }, 'dept:dplan')).toContain('반 배정');
  });
  it('다른 선생님은 바로가기로도, 설정이 모두 사용으로 저장돼 있어도 열리지 않고 처음 화면에 타일도 없다', async () => {
    const text = await open('teacher@x', settings({ mode: 'all' }), 'classAssign');
    expect(text).not.toContain('반 배정 화면');
    act(() => root!.unmount());
    const home = await open('teacher@x', settings());
    expect(home).toContain('시간표 확인');
    expect(home).not.toContain('반 배정');
  });
});
