/**
 * @jest-environment jsdom
 */
/**
 * 8회차 더하기 g4 시험: 대화상자 단추 줄(B), 내 설정 버전 글(C).
 * (버전 다름 안내 D는 사용자 결정으로 뺐다: 팀즈 탭은 운영 웹 주소를 열어 웹 배포로 늘 같은 버전)
 */
import * as React from 'react';
import * as fs from 'fs';
import * as path from 'path';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { InjectionMode, Stylesheet } from '@fluentui/react';
import { useSaveConfirm } from './Confirm';
import { NARROW_DIALOG_MEDIA, dialogFooterStyles } from './dialogStyles';
import { APP_VERSION, appVersionLabel } from '../services/version';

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
    expect(scss).toMatch(/\.sheetFoot :global\(\.ms-Button\), \.sheetFoot > button \{ white-space: nowrap;/);
  });
});

describe('내 설정 맨 아래 버전 글(C)', () => {
  it("글은 '편의 기능 {APP_VERSION}'", () => {
    expect(appVersionLabel()).toBe(`편의 기능 ${APP_VERSION}`);
    expect(appVersionLabel('2.4.0')).toBe('편의 기능 2.4.0');
  });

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

describe('버전 다름 안내(D)는 넣지 않는다', () => {
  it('VersionNotice·versionCheck·version.json 내보내기가 없다', () => {
    expect(fs.existsSync(path.join(SRC, 'components/VersionNotice.tsx'))).toBe(false);
    expect(fs.existsSync(path.join(SRC, 'services/versionCheck.ts'))).toBe(false);
    expect(read('components/ReportSorter.tsx')).not.toMatch(/VersionNotice|versionCheck/);
    expect(read('ReportSorterWebPart.ts')).not.toMatch(/setAppHost|versionCheck/);
    const vite = fs.readFileSync(path.join(SRC, '../../../web/vite.config.ts'), 'utf8');
    expect(vite).not.toMatch(/version\.json/);
  });
});
