/**
 * @jest-environment jsdom
 */
/**
 * 9회차 g2 고침 시험(가짜 이름·가짜 값만 씀. 실제 학교 시스템에는 보내지 않는다)
 *  - R9U-1~4 확인 창 단추: 단추 하나가 칸 하나, 세 단추 창 폭, 좁은 화면에서 주 단추 위로(ConfirmRun은 그대로)
 *  - R9U-5·R9F-12 실행기 막대 하나·할 일 순서, 준비 기록을 적지 못하면 알림
 *  - R9U-6·R9C-4 앞 기본 관리자 막대 하나로
 *  - R9U-7 예전 학생 파일 막대: 파일 이름은 링크
 *  - R9U-11 학생 정보 파일 알림에 이름
 *  - R9F-1·R9F-9·R9F-10·R9F-11·R9F-13·R9U-9·R9U-12 배포·되돌리기 안내
 */
import * as React from 'react';
import * as fs from 'fs';
import * as path from 'path';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { InjectionMode, Stylesheet } from '@fluentui/react';
import { useConfirm, useSaveConfirm } from './Confirm';
import { KEEP_ORDER_CLASS } from './dialogStyles';
import { handoverUnknownText } from './AdminRoles';
import {
  OLD_PAGE_RUNBOOK_VERSION,
  ROLE_SAFE_RUNBOOK_VERSION,
  RUNNER_DOWNGRADE_HEAD,
  RUNNER_MARK_FAIL_LINE,
  cleanTaskConfig,
  oldRunnerText,
  roAfter,
  runnerDowngrade
} from '../services/graphRunner';
import { GRAPH_RUNBOOK_VERSION } from '../services/graphRunbook';
import { LEGACY_EDIT_HEAD, legacyEditParts } from '../services/legacyWatch';
import { classLockNote } from '../services/classFileLock';
import { DEPLOY_ORDER, LEGACY_PAGE_NOTE, ROLLBACK_24_NOTE, TEAMS_TAB_NOTE, YEAR_STEPS } from '../services/yearChecklist';
import { DOWNLOAD_HINT } from '../services/download';

const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;
const ROOT = path.join(__dirname, '../../../..');
const SRC = path.join(ROOT, 'src/webparts/reportSorter');
const read = (rel: string): string => fs.readFileSync(path.join(SRC, rel), 'utf8');
const readRoot = (rel: string): string => fs.readFileSync(path.join(ROOT, rel), 'utf8');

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

describe('R9U-1~4 확인 창 단추', () => {
  // 규칙을 문서에 넣지 않고 모아 두게 해서 읽는다(첫 창을 열기 전에: 한 번 만든 규칙은 다시 만들지 않음)
  beforeAll(() => Stylesheet.getInstance().setConfig({ injectionMode: InjectionMode.none }));
  const openConfirm = async (safe: boolean): Promise<void> => {
    let ask: ReturnType<typeof useConfirm>[0] | undefined;
    const Probe = (): React.ReactElement => {
      const [a, el] = useConfirm();
      ask = a;
      return el;
    };
    await mount(<Probe />);
    await act(async () => {
      ask!('지울까요?', '지우기', safe ? { safe: true, cancelText: '그대로 두기' } : undefined).catch(() => undefined);
    });
  };

  it('공통 확인 창: 단추 하나가 칸 하나(둘이면 칸 둘), 안전한 단추가 먼저인 창도 같음', async () => {
    await openConfirm(false);
    expect(document.querySelectorAll('.ms-Dialog-action').length).toBe(2);
    act(() => root!.unmount());
    root = undefined;
    document.body.innerHTML = '';
    await openConfirm(true);
    const acts = Array.prototype.slice.call(document.querySelectorAll('.ms-Dialog-action')) as HTMLElement[];
    expect(acts.length).toBe(2);
    // 안전한 단추(그대로 두기)가 먼저
    expect((acts[0].textContent || '').trim()).toBe('그대로 두기');
  });

  it('저장 확인 창: 세 단추가 각자 칸에, 창 최대 폭 520, 좁은 화면에서 주 단추를 위로', async () => {
    let ask: ReturnType<typeof useSaveConfirm>[0] | undefined;
    const Probe = (): React.ReactElement => {
      const [a, el] = useSaveConfirm();
      ask = a;
      return el;
    };
    await mount(<Probe />);
    await act(async () => {
      ask!('저장하지 않은 내용이 있습니다.', '나가기').catch(() => undefined);
    });
    expect(document.querySelectorAll('.ms-Dialog-action').length).toBe(3);
    const css = Stylesheet.getInstance().getRules(true);
    // 10회차 R10U-11: 화면 양 끝 여백을 남기는 min()
    expect(css).toMatch(/max-width:min\(520px, ?calc\(100% - 32px\)\)/);
    expect(css).toMatch(/:has\(> \.ms-Button--primary:not\(\.rsKeepOrder\)\)\{order:-1;?\}/);
  });

  it('좁은 화면: 주 단추를 위로 올리되 ConfirmRun(취소가 먼저)은 KEEP_ORDER_CLASS로 뺀다', () => {
    expect(KEEP_ORDER_CLASS).toBe('rsKeepOrder');
    expect(read('components/dialogStyles.ts')).toContain("whiteSpace: 'normal'");
    expect(read('components/M365Parts.tsx')).toContain('<PrimaryButton className={KEEP_ORDER_CLASS}');
    const scss = read('components/ReportSorter.module.scss');
    expect(scss).toContain('.sheetFoot > :global(.ms-Button--primary), .sheetFoot > .wpPrimary, .sheetFoot > .sheetMain { order: -1; }');
    expect(read('components/WpPostSheet.tsx')).toContain('`${styles.folderBtn} ${styles.sheetMain}`');
  });
});

describe('R9U-5·R9F-12 실행기 막대', () => {
  const NEW = GRAPH_RUNBOOK_VERSION;
  const cfg = (o: Record<string, unknown>): ReturnType<typeof cleanTaskConfig> =>
    cleanTaskConfig({ admins: ['a@x'], driveId: 'D', adminFolderId: 'A', savedBy: '관리자A', ...o });
  const mark = { runbookVersion: NEW, savedAt: '2026-12-16T01:00:00Z' };

  it('로/으로: 숫자 끝소리대로', () => {
    expect([11, 13, 20, 22, 23, 26, 9].map((n) => `v${n}${roAfter(n)}`)).toEqual(['v11로', 'v13으로', 'v20으로', 'v22로', 'v23으로', 'v26으로', 'v9로']);
  });

  it('실행 프로그램이 내려감(version) vs 저장만 다른 곳(save), 버전 모름', () => {
    const v = runnerDowngrade(cfg({ runbookVersion: OLD_PAGE_RUNBOOK_VERSION, savedAt: 'X' }), mark)!;
    expect(v.kind).toBe('version');
    expect(v.text.startsWith(RUNNER_DOWNGRADE_HEAD)).toBe(true);
    // 11회차 R11U-17: 'v11로,' 대신 '실행 프로그램(v11)이 … 낮습니다' 한 문장
    expect(v.text).toContain(`실행 프로그램(v${OLD_PAGE_RUNBOOK_VERSION})이`);
    expect(v.text).toContain("'자동 작업 다시 준비하기'");
    // 10회차 R10U-3: 끝 문장을 쉬운 말로
    expect(v.text).toContain('예전 화면에서는 실행기 화면을 열지 마세요');
    const s = runnerDowngrade(cfg({ runbookVersion: NEW, savedAt: '2026-12-16T03:00:00Z' }), mark)!;
    expect(s.kind).toBe('save');
    expect(s.text).toContain("'켜기/끄기·요일·시각 저장'을 한 번 더 눌러 주세요");
    expect(s.text).toContain('예전 방식으로');
    const u = runnerDowngrade(cfg({ runbookVersion: undefined, savedAt: 'X' }), mark)!;
    // 10회차 R10U-3: 같은 말이 두 번 나오지 않게
    expect(u.text).toContain('실행기 설정에 실행 프로그램 버전이 적혀 있지 않습니다(이 앱이 마지막으로 준비한 것은 v');
    // v22 이상으로 내려가면 '관리자를 뺀다'는 위험 글 대신 새 기능이 없다는 말
    const mid = runnerDowngrade(cfg({ runbookVersion: ROLE_SAFE_RUNBOOK_VERSION, savedAt: 'X' }), { runbookVersion: ROLE_SAFE_RUNBOOK_VERSION + 1 })!;
    expect(mid.text).toContain('새 기능·보호 장치가 없습니다');
    expect(mid.text).not.toContain('관리자·담당자를 빼고');
  });

  it('할 일 순서: 권한 명단을 아직 믿지 못하면 명단 옮기기 확인 먼저, 읽지 못하면 다시 열기, 명단 맞추기가 켜져 있으면 설정 확인', () => {
    const old = cfg({ runbookVersion: OLD_PAGE_RUNBOOK_VERSION, savedAt: 'X' });
    const first = runnerDowngrade(old, mark, undefined, 'a@x', NEW, { roles: 'untrusted' })!.text;
    expect(first.indexOf("'명단 옮기기 확인'")).toBeGreaterThan(0);
    expect(first.indexOf("'명단 옮기기 확인'")).toBeLessThan(first.indexOf("'자동 작업 다시 준비하기'"));
    expect(runnerDowngrade(old, mark, undefined, 'a@x', NEW, { roles: 'error' })!.text).toContain('권한 명단을 지금 읽지 못했습니다');
    expect(runnerDowngrade(old, mark, undefined, 'a@x', NEW, { roles: 'record' })!.text).not.toContain('명단 옮기기 확인');
    expect(runnerDowngrade(old, mark, undefined, 'a@x', NEW, { roles: 'record', rosterOn: true })!.text).toContain('학생 명단 맞추기 설정(학생 파일·시트)을 확인');
  });

  it('예전 버전 알림: v22보다 낮으면 막힌 "끄고 저장"을 시키지 않음', () => {
    const roster = { roster: { on: true } };
    expect(oldRunnerText(cfg({ runbookVersion: 20, features: roster }), NEW, false)).toContain('다시 준비한 뒤 학생 명단 맞추기 설정');
    expect(oldRunnerText(cfg({ runbookVersion: 20, features: roster }), NEW, false)).not.toContain('먼저 끄고 저장');
    // 10회차 R10F-1: v22 이상은 '먼저 끄고 저장'(v17 이전용)을 시키지 않고, 켠 그대로 다시 준비
    expect(oldRunnerText(cfg({ runbookVersion: ROLE_SAFE_RUNBOOK_VERSION, features: roster }), NEW, false)).not.toContain('끄고 저장');
    expect(oldRunnerText(cfg({ runbookVersion: ROLE_SAFE_RUNBOOK_VERSION, features: roster }), NEW, false)).toContain('학생 명단 맞추기는 끄지 않아도 됩니다');
  });

  it('실행기 탭: 빨간 막대가 뜨면 다른 막대는 숨기고, 저장만 다른 곳이면 저장 단추를 켬. 준비 기록을 못 적으면 알림', () => {
    const ui = read('components/AdminGraphRunner.tsx');
    // 10회차 R10C-6: 막대 고르기는 runnerBars로 빼서 동작 시험(r10g2Fixes)
    expect(ui).toContain('runnerBars({ downText, oldText, saveBlock, rolesOk: rolesTrusted() })');
    expect(ui).toContain("const resave = !!down && down.kind === 'save';");
    expect(ui).toContain('!(dirty || resave)');
    expect(ui).toContain('` ${RUNNER_MARK_FAIL_LINE}`');
    expect(RUNNER_MARK_FAIL_LINE).toContain("'켜기/끄기·요일·시각 저장'을 한 번 더 눌러 주세요");
    expect(read('components/AdminView.tsx')).toContain('roles: roleStatus().kind');
  });
});

describe('R9U-6·R9C-4 앞 기본 관리자 막대 하나', () => {
  it('짐작한 분이 있으면 한 글로, 지우기를 누르면 사라진다는 경고, "판"이라는 말 없음', () => {
    const t = handoverUnknownText('새 관리자', '앞 관리자(prev@x)');
    expect(t).toContain('지금 기본 관리자: 새 관리자');
    expect(t).toContain('짐작한 분이 있습니다: 앞 관리자(prev@x)');
    expect(t).toContain("'앞 기본 관리자로 적기'");
    expect(t).toContain("'넘기기 기록 지우기'를 누르면 이 안내와 짐작한 분이 함께 사라져");
    expect(t).not.toContain('판');
    expect(handoverUnknownText('새 관리자')).not.toContain('짐작');
    const roles = read('components/AdminRoles.tsx');
    expect(roles).toContain('guess && !guessShown');
  });
});

describe('R9U-7 예전 학생 파일 막대', () => {
  it('머리말·꼬리말로 나눠 파일 이름마다 링크(https만, 새 창)', () => {
    expect(legacyEditParts([])).toBeUndefined();
    const p = legacyEditParts([{ name: 'a.xlsx', at: '2026-12-16T01:00:00Z', by: '선생님B', webUrl: 'https://x/a' }])!;
    expect(p.head.startsWith(`${LEGACY_EDIT_HEAD}(`)).toBe(true);
    expect(p.head.endsWith('고쳐졌습니다: ')).toBe(true);
    expect(p.tail).toContain('학생 통합 자료에 다시 반영해 주세요');
    const bar = read('components/LegacyFileBar.tsx');
    expect(bar).toContain('/^https:\\/\\//i.test(e.webUrl)');
    // 12회차 g3: 새 창 링크는 ExternalFluentLink(Teams 안은 app.openLink, 밖은 target=_blank rel=noopener noreferrer)
    expect(bar).toContain('<ExternalFluentLink href={e.webUrl}>');
  });
});

describe('R9U-11 학생 정보 파일 알림은 이름으로', () => {
  it('보류한 분·남은 분 목록을 이름으로', () => {
    const who = (m: string): string => (m === 'co@x' ? '부담임' : m === 'old@x' ? '예전 담임' : m);
    const n = classLockNote({ ok: true, locked: 0, fixed: 0, same: 1, skipped: [], unknown: [], held: ['old@x'], heldFiles: 1, foreign: 1, keptPeople: ['co@x'] }, who)!;
    expect(n.text).toContain('(예전 담임)');
    expect(n.text).toContain('사람 1명(부담임)');
    expect(n.text).not.toContain('co@x');
  });
});

describe('배포·되돌리기 안내(R9F-1·R9F-9·R9F-10·R9F-11·R9F-13·R9U-9·R9U-12)', () => {
  const deploy = (): string => JSON.stringify(YEAR_STEPS.find((s) => s.id === 'deploy'));

  it('네 파일(package-lock.json 포함)·API 승인·Teams 다시 열기·같은 버전 이름', () => {
    ['package-lock.json', 'npm version', 'rs-api 환경 승인', '두 실행이 모두 성공', 'Teams를 완전히 닫았다 다시 연 뒤', '몇 분', '이미 쓴 버전 이름이라 멈춥니다'].forEach((w) =>
      expect(DEPLOY_ORDER).toContain(w)
    );
    expect(DEPLOY_ORDER).toContain(TEAMS_TAB_NOTE);
    expect(TEAMS_TAB_NOTE).not.toMatch(/팀즈|쉐어포인트/);
    // 12회차 합치기: 화면 단추 이름 그대로 적은 ‘팀즈 단체 채팅 열기’·‘팀즈에서 열기’만 빼고 본다(R12U-9)
    expect(deploy().split('‘팀즈 단체 채팅 열기’').join('').split('‘팀즈에서 열기’').join('')).not.toMatch(/팀즈|쉐어포인트/);
  });

  it('release.yml: 버전 칸이 비면 네 파일을 견주고, 이미 쓴 버전 이름에 다른 코드면 멈춤', () => {
    const rel = readRoot('.github/workflows/release.yml');
    expect(rel).toContain('- name: 버전 확인');
    expect(rel).toContain('package-lock.json');
    expect(rel).toContain('이미 다른 코드');
    expect(rel).toContain("':(exclude)deploy'");
    expect(rel).toContain('gh run list --workflow pages.yml');
  });

  it('2.4.x → 2.4.0 되돌리기 주의(파일 권한 기록·실행기 막대), SharePoint 웹 파트는 2.4.0', () => {
    expect(deploy()).toContain(JSON.stringify(ROLLBACK_24_NOTE).slice(1, -1));
    expect(ROLLBACK_24_NOTE).toContain('‘모두 맞춤’');
    expect(ROLLBACK_24_NOTE).toContain('빨간 실행기 막대');
    expect(LEGACY_PAGE_NOTE).toContain('2026-12-15에 올려 둔 앱 2.4.0 그대로');
    expect(LEGACY_PAGE_NOTE).toContain(RUNNER_DOWNGRADE_HEAD);
  });

  it('README: 운영 배포 순서에 package-lock, 테스트 매니페스트 줄은 환경 목록 안', () => {
    const md = readRoot('README.md');
    expect(md).toContain('`package-lock.json`의 맨 위 `version`');
    expect(md).toMatch(/- \*\*되돌리기\*\*:[^\n]*\n[^\n]*\n- 테스트용 Teams 앱 매니페스트: `teams\/test-app\/manifest.json`\n\n### 운영 배포 순서/);
    expect(md).not.toContain('앱 2.3.6 그대로');
  });

  it('내려받기·권한 안내는 SharePoint 대신 운영 웹 주소, 점검 화면은 앱 등록 위치를 그대로', () => {
    expect(DOWNLOAD_HINT).toContain('https://gpchoi91.github.io/report-sorter/');
    expect(DOWNLOAD_HINT).not.toContain('SharePoint');
    expect(read('services/guides.ts')).not.toContain('웹 Teams나 SharePoint)');
    // 13회차 g2: 점검 화면 '🔑 앱 권한' 표는 AdminScopeTable로 옮김
    const av = read('components/AdminScopeTable.tsx');
    expect(read('components/AdminView.tsx')).toContain('<AdminScopeTable graph={graph} />');
    // 15회차 R15U-7: Entra 경로를 한 번만 쓰고 '여기서'로 가리킴
    expect(av).toContain('위치: {entraAppWhere()}. ❌ 없음이나 ⚠️ 관리자 동의 없음이 있으면 여기서 위임 권한을 추가하고'); // R16U-6
    expect(av).toContain('(예전 SharePoint 웹 파트를 쓰는 경우에만');
  });
});
