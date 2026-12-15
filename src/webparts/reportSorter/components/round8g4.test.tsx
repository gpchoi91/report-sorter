/**
 * @jest-environment jsdom
 */
/**
 * 8회차 더하기 g4 시험: 대화상자 단추 줄(B), 내 설정 버전 글(C), 버전 다름 안내(D).
 * 학교 시스템·깃허브 페이지에는 요청하지 않는다(가짜 fetch).
 */
import * as React from 'react';
import * as fs from 'fs';
import * as path from 'path';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { InjectionMode, Stylesheet } from '@fluentui/react';
import { useSaveConfirm } from './Confirm';
import { NARROW_DIALOG_MEDIA, dialogFooterStyles } from './dialogStyles';
import { VersionNotice } from './VersionNotice';
import { APP_VERSION } from '../services/version';
import { VERSION_NOTICE_DISMISS_KEY, resetVersionCheck, setAppHost } from '../services/versionCheck';

const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;
const SRC = path.join(__dirname, '../../../../src/webparts/reportSorter');
const read = (rel: string): string => fs.readFileSync(path.join(SRC, rel), 'utf8');

let root: Root | undefined;
const mount = async (el: React.ReactElement): Promise<void> => {
  (globalThis as unknown as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
  const host = document.createElement('div');
  document.body.appendChild(host);
  root = createRoot(host);
  await act(async () => {
    root!.render(el);
  });
};
afterEach(() => {
  act(() => {
    if (root) root.unmount();
  });
  root = undefined;
  document.body.innerHTML = '';
});

describe('대화상자 단추 글자가 끊기지 않는다(B)', () => {
  it('단추 줄 모양: 한 줄 글자, 줄어들지 않음, 넘치면 다음 줄, 좁은 화면에서 세로로', () => {
    const right = JSON.stringify(dialogFooterStyles.actionsRight);
    const action = JSON.stringify(dialogFooterStyles.action);
    expect(right).toContain('"flexWrap":"wrap"');
    expect(right).toContain(NARROW_DIALOG_MEDIA);
    expect(right).toContain('"flexDirection":"column"');
    expect(action).toContain('"flex":"0 0 auto"');
    expect(action).toContain('"whiteSpace":"nowrap"');
    expect(action).toContain('"width":"100%"');
  });

  it("'저장하고 나가기' 확인 창 단추에 nowrap 규칙이 실제로 붙는다", async () => {
    // 규칙을 문서에 넣지 않고 모아 두게 해서 읽는다
    Stylesheet.getInstance().setConfig({ injectionMode: InjectionMode.none });
    let ask: ((m: string, v: string) => Promise<unknown>) | undefined;
    const Probe = (): React.ReactElement => {
      const [a, el] = useSaveConfirm();
      ask = a;
      return el;
    };
    await mount(<Probe />);
    await act(async () => {
      ask!('저장하지 않은 내용이 있습니다. 작성 화면에서 나갈까요?', '나가기').catch(() => undefined);
    });
    const btn = (Array.prototype.slice.call(document.querySelectorAll('button')) as HTMLButtonElement[]).find(
      (b) => (b.textContent || '').trim() === '저장하지 않고 나가기'
    );
    expect(btn).toBeTruthy();
    const action = btn!.closest('.ms-Dialog-action') as HTMLElement;
    expect(action).toBeTruthy();
    const css = Stylesheet.getInstance().getRules(true);
    // 단추를 감싼 칸의 클래스 규칙에 nowrap·좁은 화면 규칙이 있다
    const cls = action.className.split(/\s+/).filter((c) => c && c !== 'ms-Dialog-action');
    const hasNowrap = (c: string): boolean => {
      const at = css.indexOf(`.${c} .ms-Button{`);
      return at >= 0 && css.slice(at, css.indexOf('}', at)).indexOf('white-space:nowrap') >= 0;
    };
    expect(cls.some(hasNowrap)).toBe(true);
    expect(css).toContain('max-width: 479px');
    expect(css).toMatch(/flex-direction:column/);
  });

  it('앱 테마로 모든 DialogFooter에 들어가고, 공통 확인 창은 직접도 쓴다', () => {
    const rs = read('components/ReportSorter.tsx');
    expect(rs).toMatch(/APP_COMPONENT_STYLES = \{ DialogFooter: \{ styles: dialogFooterStyles \} \}/);
    expect((rs.match(/components: APP_COMPONENT_STYLES/g) || []).length).toBe(2);
    const cf = read('components/Confirm.tsx');
    expect((cf.match(/<DialogFooter styles=\{dialogFooterStyles\}>/g) || []).length).toBe(3);
    expect(cf).not.toMatch(/<DialogFooter>/);
    const scss = read('components/ReportSorter.module.scss');
    expect(scss).toMatch(/\.sheetFoot :global\(\.ms-Button\) \{ white-space: nowrap;/);
  });
});

describe('내 설정 맨 아래 버전 글(C)', () => {
  it("'⚙️ 내 설정' 창 안 맨 아래에 appVersionLabel()", () => {
    const rs = read('components/ReportSorter.tsx');
    const start = rs.indexOf('<Sheet title="⚙️ 내 설정"');
    const end = rs.indexOf('</Sheet>', start);
    expect(start).toBeGreaterThan(0);
    const body = rs.slice(start, end);
    expect(body).toContain('{appVersionLabel()}');
    // 로그인 칸(웹 앱에서만) 밖, 창 맨 끝
    expect(body.lastIndexOf('{appVersionLabel()}')).toBeGreaterThan(body.lastIndexOf('🚪 이 컴퓨터에서 로그아웃'));
  });
});

describe('버전 다름 안내(D)', () => {
  const realFetch = (globalThis as { fetch?: unknown }).fetch;
  let calls: string[] = [];
  const fakeFetch = (body: string): jest.Mock =>
    jest.fn((url: string) => {
      calls.push(url);
      return Promise.resolve({ ok: true, text: () => Promise.resolve(body) });
    });
  beforeEach(() => {
    calls = [];
    resetVersionCheck();
    localStorage.clear();
  });
  afterEach(() => {
    (globalThis as { fetch?: unknown }).fetch = realFetch;
    resetVersionCheck();
  });

  it('웹 앱(깃허브 페이지)으로 돌 때는 읽지도 않는다', async () => {
    setAppHost('web');
    (globalThis as { fetch?: unknown }).fetch = fakeFetch('{"version":"9.9.9","env":"production"}');
    await mount(<VersionNotice admin={true} />);
    await act(async () => {
      await Promise.resolve();
    });
    expect(calls.length).toBe(0);
    expect(document.body.textContent).toBe('');
  });

  it('웹 파트: 운영 버전이 다르면 관리자에게 두 버전과 할 일', async () => {
    setAppHost('sharepoint');
    (globalThis as { fetch?: unknown }).fetch = fakeFetch('{"version":"99.0.0","env":"production"}');
    await mount(<VersionNotice admin={true} />);
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 0));
    });
    expect(calls[0]).toBe('https://gpchoi91.github.io/report-sorter/version.json');
    const t = document.body.textContent || '';
    expect(t).toContain(`웹 파트(sppkg): ${APP_VERSION}`);
    expect(t).toContain('99.0.0');
    expect(t).toContain('report-sorter.sppkg');
  });

  it('웹 파트: 선생님은 짧게, 닫으면 같은 조합에서 다시 안 보임', async () => {
    setAppHost('sharepoint');
    (globalThis as { fetch?: unknown }).fetch = fakeFetch('{"version":"99.0.0","env":"production"}');
    await mount(<VersionNotice admin={false} />);
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 0));
    });
    expect(document.body.textContent).toContain('버전이 달라');
    expect(document.body.textContent).not.toContain('sppkg');
    const close = document.querySelector('button[aria-label="이 안내 닫기"]') as HTMLButtonElement;
    expect(close).toBeTruthy();
    await act(async () => {
      close.click();
    });
    expect(document.body.textContent).not.toContain('버전이 달라');
    expect(localStorage.getItem(VERSION_NOTICE_DISMISS_KEY)).toBe(`${APP_VERSION}>99.0.0`);
  });

  it('같은 버전이거나 읽기가 막히면 아무것도 보이지 않는다', async () => {
    setAppHost('sharepoint');
    (globalThis as { fetch?: unknown }).fetch = fakeFetch(`{"version":"${APP_VERSION}","env":"production"}`);
    await mount(<VersionNotice admin={true} />);
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 0));
    });
    expect(document.body.textContent).toBe('');
    act(() => {
      if (root) root.unmount();
    });
    root = undefined;
    resetVersionCheck();
    setAppHost('sharepoint');
    (globalThis as { fetch?: unknown }).fetch = jest.fn(() => Promise.reject(new TypeError('Failed to fetch')));
    await mount(<VersionNotice admin={true} />);
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 0));
    });
    expect(document.body.textContent).toBe('');
  });
});
