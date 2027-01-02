/**
 * @jest-environment jsdom
 */
/**
 * 10회차 g7 시험: 상단 '🤖 도우미에게 묻기'(Microsoft 365 Copilot 학교 도우미 열기)
 *  - '설명 보기' 바로 왼쪽, 주소는 상수 한 곳(&는 그대로), 새 탭(target=_blank, rel=noopener noreferrer)
 *  - 처음 화면 안내·관리 안내·인수인계(체크리스트·문서·2.4.1에서 바뀐 것 ⑨)
 * 실제 링크는 열지 않는다
 */
import * as React from 'react';
import * as fs from 'fs';
import * as path from 'path';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { AskHelperLink, HelpToggle } from './Guide';
import { HELPER_AGENT_HANDOVER_NOTE, HELPER_AGENT_NOTE, HELPER_AGENT_TITLE, HELPER_AGENT_URL } from '../services/helperAgent';
import { CHANGES_241_NOTE, YEAR_STEPS } from '../services/yearChecklist';
import { handoverFacts } from '../services/handoverDoc';
import { GUIDES } from '../services/guides';

const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;
const ROOT = path.join(__dirname, '../../../..');
const SRC = path.join(ROOT, 'src/webparts/reportSorter');
const read = (rel: string): string => fs.readFileSync(path.join(SRC, rel), 'utf8');

let root: Root | undefined;
let host: HTMLElement;
const mount = async (el: React.ReactElement): Promise<void> => {
  (globalThis as unknown as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
  host = document.createElement('div');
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

const URL_GIVEN = 'https://m365.cloud.microsoft/chat/?titleId=T_7c182d7a-546f-6e7c-515c-f3de7a84a953&source=embedded-builder';

describe('🤖 도우미에게 묻기 단추', () => {
  it('주소는 받은 링크 그대로(&가 &amp;로 바뀌지 않음)', () => {
    expect(HELPER_AGENT_URL).toBe(URL_GIVEN);
    expect(HELPER_AGENT_URL).not.toContain('&amp;');
  });

  it('새 탭으로 여는 링크, 상단 단추 모양, 좁은 화면 글 숨김', async () => {
    await mount(<AskHelperLink />);
    const a = host.querySelector('a')!;
    expect(a.getAttribute('href')).toBe(URL_GIVEN);
    expect(a.getAttribute('target')).toBe('_blank');
    expect(a.getAttribute('rel')).toBe('noopener noreferrer');
    expect(a.getAttribute('title')).toBe(HELPER_AGENT_TITLE);
    expect(HELPER_AGENT_TITLE).toContain('Microsoft 365 Copilot의 학교 도우미를 엽니다');
    // 11회차 R11U-11: 좁은 화면에서도 '도우미'와 바깥 링크 표시(↗)는 남는다
    expect(a.textContent).toBe('🤖 도우미에게 묻기 ↗');
    expect(a.getAttribute('aria-label')).toContain('도우미에게 묻기');
    expect(a.className).toContain('navBtn');
    const spans = Array.from(a.querySelectorAll('span'));
    // 앞 '도우미'는 좁은 화면에도 남고(navWide 없음), 뒤 '에게 묻기'만 좁은 화면에서 숨김
    expect(spans[0].textContent).toBe('도우미');
    expect(spans[0].className).toContain('navText');
    expect(spans[0].className).not.toContain('navWide');
    expect(spans[1].textContent).toBe('에게 묻기');
    expect(spans[1].className).toContain('navText');
    expect(spans[1].className).toContain('navWide');
    expect(spans[2].getAttribute('aria-hidden')).toBe('true');
    expect(spans[2].textContent).toBe('↗');
    const scss = read('components/ReportSorter.module.scss');
    expect(scss).toMatch(/@media \(max-width: 600px\) \{\s*\.navWide \{ display: none; \}/);
    // 좁은 화면 navText를 다시 보이는 규칙보다 뒤에 있어야 이긴다(2.4.41의 더 보기 안에서는 둘 다 늘 보여서 뺌)
    const bar = scss.slice(0, scss.indexOf('// ---------- 더 보기 ----------'));
    expect(bar.length).toBeGreaterThan(0);
    expect(bar.lastIndexOf('.navWide { display: none; }')).toBeGreaterThan(bar.lastIndexOf('.navText { display: inline;'));
    expect(scss).toContain('a.navBtn { display: inline-block; text-decoration: none;');
  });

  it("더 보기에서 '한 줄 안내 보기'보다 먼저(같은 조건, 웹·SPFx 웹 파트가 같은 화면을 씀)", async () => {
    const src = read('components/ReportSorter.tsx');
    // 2.4.41: 둘 다 상단의 '더 보기' 안으로 들어갔다
    const more = src.slice(src.indexOf('<MoreMenu'), src.indexOf('</MoreMenu>'));
    expect(more.indexOf('<AskHelperLink />')).toBeGreaterThan(0);
    expect(more.indexOf('<HelpToggle />')).toBeGreaterThan(more.indexOf('<AskHelperLink />'));
    // 실제로 둘을 그 순서로 그리면 도우미 단추가 앞(왼쪽)
    await mount(
      <nav>
        <AskHelperLink />
        <HelpToggle />
      </nav>
    );
    const items = Array.from(host.querySelectorAll('nav > *'));
    expect(items[0].tagName).toBe('A');
    expect(items[1].textContent).toMatch(/한 줄 안내 (보기|숨기기)/);
    // SPFx 웹 파트도 같은 ReportSorter 화면을 그린다
    expect(read('ReportSorterWebPart.ts')).toContain("import ReportSorter from './components/ReportSorter';");
    // 웹 앱도 같은 화면
    expect(fs.readFileSync(path.join(ROOT, 'web/main.tsx'), 'utf8')).toContain("from '../src/webparts/reportSorter/components/ReportSorter'");
  });

  it('주소 문자열은 상수 한 곳에만', () => {
    const files = ['components/ReportSorter.tsx', 'components/Guide.tsx', 'components/AdminGuide.tsx', 'services/guides.ts', 'services/yearChecklist.ts', 'services/handoverDoc.ts'];
    for (const f of files) expect(read(f)).not.toContain('m365.cloud.microsoft');
    expect(read('services/helperAgent.ts').split('m365.cloud.microsoft').length - 1).toBe(1);
  });
});

describe('도우미 단추 안내·인수인계', () => {
  it('처음 화면 안내와 관리 안내에 한 줄', () => {
    expect(HELPER_AGENT_NOTE).toContain('학교 계정으로 Microsoft 365 Copilot의 학교 도우미를 엽니다');
    const home = GUIDES.find((g) => g.id === 'home')!;
    expect(home.lines.some((l) => l.text === HELPER_AGENT_NOTE && !l.who)).toBe(true);
    const admin = read('components/AdminGuide.tsx');
    expect(admin).toContain('<Rich text={HELPER_AGENT_NOTE} />');
    expect(admin).toContain('HELPER_AGENT_URL');
  });

  it('체크리스트·인수인계 문서·2.4.1에서 바뀐 것 ⑨', () => {
    expect(HELPER_AGENT_HANDOVER_NOTE).toContain('학교 계정으로 공유한');
    expect(HELPER_AGENT_HANDOVER_NOTE).toContain('HELPER_AGENT_URL');
    expect(HELPER_AGENT_HANDOVER_NOTE).toContain('고쳐 다시 배포');
    expect(CHANGES_241_NOTE).toContain(`⑨ ${HELPER_AGENT_HANDOVER_NOTE}`);
    expect(CHANGES_241_NOTE.indexOf('⑧')).toBeLessThan(CHANGES_241_NOTE.indexOf('⑨'));
    const handover = YEAR_STEPS.find((s) => s.id === 'handover')!;
    expect(handover.cautions).toContain(HELPER_AGENT_HANDOVER_NOTE);
    const facts = handoverFacts({ rootFolder: '보고서', dataFolder: 'D', appRootFolder: 'R' });
    expect(facts.find((f) => f.label === '학교 도우미(Copilot 에이전트)')!.value).toBe(HELPER_AGENT_HANDOVER_NOTE);
    expect(facts.find((f) => f.label === '2.4.1에서 바뀐 것')!.value).toContain('⑨');
  });
});
