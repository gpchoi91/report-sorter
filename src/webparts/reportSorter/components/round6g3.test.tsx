/**
 * @jest-environment jsdom
 */
/**
 * 6회차 g3 고침 시험: 원문 오류 접기(R5U-12 ViewBoundary·Copilot·메일 실행기 설정·ARM 실행기), 'Word만 다시 만들기' 안내(R5U-4),
 * '판' 남은 곳(R5U-11), 지난 버전 지우기 설명이 실제 화면 글을 인용(R5U-3), 채널 권한은 누른 직후·진단은 조용히(R5U-7·R5C-4),
 * 웹 시작 오류 '새로 고쳐'(R5U-12). 학교 시스템에는 요청하지 않는다.
 */
import * as React from 'react';
import * as fs from 'fs';
import * as path from 'path';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { DetailText, ViewBoundary } from './ViewBoundary';
import { DETAIL_SPLIT, hasKorean, splitDetail, withDetail } from '../services/errorDetail';
import { WORD_RETRY_RELOAD_TEXT } from '../services/weeklyPlan';
import { USER_VERSIONS_BUTTON, USER_VERSIONS_TEACHER_ASK, USER_VERSIONS_WHEN } from '../services/savedMsgs';

const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;
const SRC = path.join(__dirname, '../../../../src/webparts/reportSorter');
const read = (rel: string): string => fs.readFileSync(path.join(SRC, rel), 'utf8');
const readRoot = (rel: string): string => fs.readFileSync(path.join(__dirname, '../../../..', rel), 'utf8');

describe('원문 오류는 한국어 첫 줄 + 접은 관리자용 자세히(R5U-12)', () => {
  let root: Root | undefined;
  let host: HTMLDivElement | undefined;
  beforeEach(() => {
    host = document.createElement('div');
    document.body.appendChild(host);
  });
  afterEach(() => {
    act(() => {
      if (root) root.unmount();
    });
    root = undefined;
    if (host) host.remove();
  });

  it('withDetail·splitDetail: 원문이 없으면 첫 줄만, 길면 자름', () => {
    expect(withDetail('못 했습니다.', '')).toBe('못 했습니다.');
    const t = withDetail('못 했습니다.', 'Bad thing happened');
    expect(t).toBe(`못 했습니다.${DETAIL_SPLIT}Bad thing happened`);
    expect(splitDetail(t)).toEqual({ text: '못 했습니다.', detail: 'Bad thing happened' });
    expect(splitDetail('그냥 글')).toEqual({ text: '그냥 글' });
    expect(withDetail('a', 'x'.repeat(500), 10)).toBe(`a${DETAIL_SPLIT}${'x'.repeat(10)}…`);
    expect(hasKorean('오류')).toBe(true);
    expect(hasKorean('TypeError: x is undefined')).toBe(false);
  });

  it('ViewBoundary: 한국어 안내가 먼저, 영어 원문은 접힌 관리자용 자세히 안에', () => {
    const Boom = (): React.ReactElement => {
      throw new Error("TypeError: Cannot read properties of undefined (reading 'x')");
    };
    const spy = jest.spyOn(console, 'error').mockImplementation(() => undefined);
    act(() => {
      root = createRoot(host!);
      root.render(
        <ViewBoundary>
          <Boom />
        </ViewBoundary>
      );
    });
    spy.mockRestore();
    const h3 = host!.querySelector('h3');
    expect(h3 && h3.textContent).toBe('이 화면에서 예상하지 못한 문제가 생겼습니다');
    const det = host!.querySelector('details');
    expect(det).toBeTruthy();
    expect(det!.open).toBe(false);
    expect(det!.querySelector('summary')!.textContent).toBe('관리자용 자세히');
    expect(det!.textContent).toContain('Cannot read properties');
    // 접힌 곳 밖에는 영어 원문이 없음
    const outside = Array.prototype.filter
      .call(host!.querySelectorAll('p,h3'), (x: Element) => !x.closest('details'))
      .map((x: Element) => x.textContent)
      .join(' ');
    expect(outside).not.toMatch(/Cannot read|오류 내용/);
    expect(read('components/ReportSorter.tsx')).toMatch(/import \{ ViewBoundary \} from '\.\/ViewBoundary'/);
    expect(read('components/ReportSorter.tsx')).not.toMatch(/오류 내용:/);
  });

  it('DetailText: 첫 줄은 그대로, 원문은 접어서', () => {
    act(() => {
      root = createRoot(host!);
      root.render(<DetailText text={withDetail('Copilot 요청에 실패했습니다. 잠시 뒤 다시 해 보세요.', 'Request failed')} />);
    });
    expect(host!.textContent!.indexOf('Copilot 요청에 실패했습니다.')).toBe(0);
    expect(host!.querySelector('details')!.textContent).toContain('Request failed');
  });

  it('Copilot·메일 실행기 설정·ARM 실행기: 영어 원문을 첫 줄에 두지 않음', () => {
    const up = read('components/UploadView.tsx');
    expect(up).not.toMatch(/\? ` \(\$\{m\}\)` : ''/);
    expect(up).toMatch(/withDetail\('Copilot 요청에 실패했습니다/);
    expect(up).toMatch(/<DetailText text=\{err\} \/>/);
    const mr = read('components/AdminMailRunner.tsx');
    expect(mr).toMatch(/!hasKorean\(t\)\) return withDetail\(/);
    expect(mr).toMatch(/<DetailText text=\{test\.text\} \/>/);
    const gr = read('services/graphRunner.ts');
    expect(gr).not.toMatch(/return String\(\(e as Error\)\.message \|\| e\)\.slice\(0, 200\)/);
    expect(gr).toMatch(/withDetail\('Azure 실행기에서 예상하지 못한 오류가 났습니다/);
  });

  it("웹 시작 오류는 '새로 고쳐' 대신 '앱을 닫았다 다시 열어'", () => {
    const a = readRoot('web/auth.ts');
    expect(a).not.toMatch(/새로 고쳐/);
    expect(a).toMatch(/잠시 뒤 앱을 닫았다 다시 열어 보고/);
  });
});

describe("주간 계획 글(R5U-4·R5U-11)", () => {
  it("Word 다시 만들기 안내는 탭 이름 '✏️ 이번 주 작성하기'와 이 기기에만 남는다는 것을 말함", () => {
    expect(WORD_RETRY_RELOAD_TEXT).toContain('‘✏️ 이번 주 작성하기’');
    expect(WORD_RETRY_RELOAD_TEXT).toContain('이 기기에서');
    expect(WORD_RETRY_RELOAD_TEXT).toMatch(/다른 기기.*다시 저장/);
    const v = read('components/WeeklyPlanView.tsx');
    expect(v).toContain("{ k: 'write' as Tab, t: '✏️ 이번 주 작성하기' }");
    expect(v).not.toContain('이 주 계획 쓰기 화면');
    expect(v).toContain('${kept}${WORD_RETRY_RELOAD_TEXT}');
  });
  it("바쁨 글에 파일 버전 뜻의 '판'이 없음", () => {
    const v = read('components/WeeklyPlanView.tsx');
    expect(v).not.toMatch(/setBusy\('[^']*판[^']*'\)/);
    expect(v).toContain("setBusy('최신 내용을 확인하는 중...')");
  });
});

describe('지난 버전 지우기 설명은 화면에 실제로 있는 글을 인용(R5U-3)', () => {
  it("'버전 기록 정리를 부탁해 주세요'처럼 화면에 없는 글을 인용하지 않음", () => {
    expect(USER_VERSIONS_WHEN).not.toContain('버전 기록 정리를 부탁해 주세요');
    expect(USER_VERSIONS_WHEN).toContain(USER_VERSIONS_BUTTON);
    expect(read('services/guides.ts')).not.toContain('버전 기록 정리를 부탁해 주세요');
    // 선생님 화면(1:1 대화) 글에 인용한 부탁 글이 그대로 있음
    const dc = read('components/DirectChatView.tsx')
      .replace(/\{USER_VERSIONS_BUTTON\}/g, USER_VERSIONS_BUTTON)
      .replace(/\s+/g, ' ');
    expect(dc).toContain(USER_VERSIONS_TEACHER_ASK);
    expect(read('services/guides.ts').replace(/\s+/g, ' ')).toContain('관리자에게 ⚙️ 관리 › 파일·연결의 선생님 설정 파일 지난 버전 지우기를 부탁해 주세요');
  });
});

describe('채널 권한: 누른 직후 받고, 실패 진단은 창 없이(R5U-7·R5C-4)', () => {
  it('학적변동 채널 알림: 진단은 silentScopes, 올리기 전에 askChannelConsent', () => {
    const ev = read('components/EnrollmentView.tsx');
    expect(ev).toMatch(/graph\.grantedScopes\(silentScopes\(CHANNEL_SCOPES\)\)\.catch\(/);
    expect(ev).not.toMatch(/graph\.grantedScopes\(CHANNEL_SCOPES\)/);
    const post = ev.slice(ev.indexOf('const post = async'));
    expect(post.indexOf('await askChannelConsent(graph)')).toBeGreaterThan(0);
    expect(post.indexOf('await askChannelConsent(graph)')).toBeLessThan(post.indexOf('await postToChannel('));
  });
  it('시험 안내: 지금 채널에 올릴 때 확인 직후, 다른 await 전에 askChannelConsent', () => {
    const ex = read('components/ExamView.tsx');
    const from = ex.indexOf('if (!ok) return;\n    setBusy(true);');
    expect(from).toBeGreaterThan(0);
    const body = ex.slice(from);
    const consent = body.indexOf('await askChannelConsent(graph)');
    expect(consent).toBeGreaterThan(0);
    // 확인 뒤 첫 await가 권한 받기
    expect(body.indexOf('await ')).toBe(consent);
    expect(consent).toBeLessThan(body.indexOf('await sender.ensureTimeColumn()'));
    expect(consent).toBeLessThan(body.indexOf('await sender.uploadToChannel('));
    expect(body.slice(0, consent)).toContain("chWhen === 'now' && channel");
  });
});
