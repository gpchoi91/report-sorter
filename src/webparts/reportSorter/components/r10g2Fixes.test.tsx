/**
 * @jest-environment jsdom
 */
/**
 * 10회차 g2 고침 시험(가짜 이름·가짜 값만 씀. 실제 학교 시스템에는 보내지 않는다)
 *  - R10F-1 실행기 v24 다시 준비: '먼저 끄고 저장' 대신 켠 그대로, 켜 둔 채 다른 저장 막지 않음, 꺼져 있음 알림
 *  - R10U-3 빨간 실행기 막대: 할 일 먼저, 버전 모름 글, 단추 이름, 저장한 분 이름, 끝 문장
 *  - R10C-6 막대 고르기 동작(runnerBars)
 *  - R10U-2 내려받기 안내: 지금 연 앱 웹 주소, 주소 복사, 마우스가 올라가면 저절로 닫지 않음
 *  - R10U-10 예전 학생 파일 막대 꼬리, R10U-11 좁은 화면 빈 칸, R10F-4·R10U-6 배포 순서 ③, R10C-3 옛 커넥터 키 글
 */
import * as fs from 'fs';
import * as path from 'path';
import {
  ROLE_SAFE_RUNBOOK_VERSION,
  ROSTER_OFF_NOTE,
  ROSTER_RUNBOOK_VERSION,
  RUNNER_DOWNGRADE_HEAD,
  RUNNER_MARK_FAIL_LINE,
  RUNNER_OLD_SCREEN_LINE,
  cleanTaskConfig,
  oldRunnerText,
  personWho,
  runnerDowngrade,
  taskConfigProblems
} from '../services/graphRunner';
import { GRAPH_RUNBOOK_VERSION } from '../services/graphRunbook';
import { runnerBars } from './AdminGraphRunner';
import { APP_WEB_URL, DOWNLOAD_HINT, DOWNLOAD_NOTE_ID, appWebUrl, downloadHint, hideDownloadNote, resetDownloadNote, showDownloadNote } from '../services/download';
import { legacyEditParts } from '../services/legacyWatch';
import { DEPLOY_ORDER, LEGACY_PAGE_NOTE, OLD_CONNECTOR_KEY_NOTE, RUNNER_REPREPARE_NOTE, YEAR_STEPS } from '../services/yearChecklist';

const ROOT = path.join(__dirname, '../../../..');
const read = (rel: string): string => fs.readFileSync(path.join(ROOT, rel), 'utf8');
const NEW = GRAPH_RUNBOOK_VERSION;
const cfg = (o: Record<string, unknown>): ReturnType<typeof cleanTaskConfig> =>
  cleanTaskConfig({ admins: ['a@x'], driveId: 'D', adminFolderId: 'A', settingsFolderId: 'S', ...o });
const rosterOn = { roster: { on: true, days: [1], time: '05:00' } };
const files = { rosterFile: { driveId: 'b', itemId: 'i', sheet: '학생' }, enrollFile: { driveId: 'b', itemId: 'j' } };
const rosterProblem = (p: string[]): boolean => p.some((x) => x.indexOf('학생 명단 맞추기: 실행기에 올라간 실행 프로그램이 옛 버전') === 0);

describe('R10F-1 실행기 v24 다시 준비: 학생 명단 맞추기를 끄지 않음', () => {
  it('예전 실행기 알림: v22 이상(배포 날 v23)은 끄지 말고 켠 그대로 다시 준비', () => {
    const t = oldRunnerText(cfg({ runbookVersion: 23, features: rosterOn }), NEW, false)!;
    expect(t).toContain('학생 명단 맞추기는 끄지 않아도 됩니다');
    expect(t).not.toMatch(/끄고 저장/);
    // 끈 학교에는 학생 명단 맞추기 말이 붙지 않음
    expect(oldRunnerText(cfg({ runbookVersion: 23, features: { au: { on: true, days: [1], time: '05:00' } } }), NEW, false)).not.toContain('학생 명단');
  });

  it('켜 둔 채(같은 실행 프로그램 v23) 다른 기능 저장은 막지 않고, 새로 켜기·예전 v21 이하는 막음', () => {
    const prevOn = cfg({ runbookVersion: 23, features: rosterOn, ...files });
    const prevOff = cfg({ runbookVersion: 23, features: {}, ...files });
    const now = cfg({ runbookVersion: 23, features: { ...rosterOn, au: { on: true, days: [2], time: '06:00' } }, ...files });
    expect(rosterProblem(taskConfigProblems(now, prevOn))).toBe(false);
    expect(rosterProblem(taskConfigProblems(now, prevOff))).toBe(true);
    expect(rosterProblem(taskConfigProblems(now))).toBe(true);
    // 예전 실행 프로그램(v22 앞)은 켜 둔 것이어도 막음
    const old = cfg({ runbookVersion: ROLE_SAFE_RUNBOOK_VERSION - 1, features: rosterOn, ...files });
    expect(rosterProblem(taskConfigProblems(old, old))).toBe(true);
    // 저장된 실행 프로그램 버전과 다르면(다른 곳에서 준비) 켜 둔 것으로 보지 않음
    expect(rosterProblem(taskConfigProblems(now, cfg({ runbookVersion: 22, features: rosterOn, ...files })))).toBe(true);
    // 새 실행 프로그램이면 막지 않음
    const v24 = cfg({ runbookVersion: ROSTER_RUNBOOK_VERSION, features: rosterOn, ...files });
    expect(taskConfigProblems(v24)).toEqual([]);
  });

  it('꺼져 있음 알림과 다시 준비 안내 글', () => {
    expect(ROSTER_OFF_NOTE).toContain('학생 명단 맞추기가 꺼져 있습니다');
    expect(ROSTER_OFF_NOTE).toContain("'켜기/끄기·요일·시각 저장'");
    const ui = read('src/webparts/reportSorter/components/AdminGraphRunner.tsx');
    // 11회차 R11F-11: 조건은 rosterOffNoteShown으로 모음(꺼짐·학적변동 연결·'일부러 끈 채로 씀'을 누른 저장이 아님)
    expect(ui).toContain("rosterOffNoteShown({ saved, on: !!on, enrollLinked: !!fileLink(config, curSettings, 'enroll'), kept: curSettings.rosterOffKept })");
    expect(ui).toContain('taskConfigProblems(tc, saved)');
    expect(RUNNER_REPREPARE_NOTE).toContain('학생 명단 맞추기는 끄지 않아도 됩니다');
    expect(RUNNER_REPREPARE_NOTE).not.toContain('켠 채 저장하기가 막히');
    expect(read('README.md')).toContain('학생 명단 맞추기는 끄지 않고 켠 그대로 다시 준비합니다');
    const runner = YEAR_STEPS.map((s) => (s.cautions || []).join(' ')).join(' ');
    expect(runner).not.toContain('켠 채 저장하기가 막힙니다');
  });
});

describe('R10U-3 빨간 실행기 막대 글', () => {
  const mark = { runbookVersion: NEW, savedAt: '2026-12-16T01:00:00Z' };
  it('할 일이 머리·까닭 바로 뒤, 저장한 분은 이름(메일), 끝 문장은 쉬운 말', () => {
    const t = runnerDowngrade(cfg({ runbookVersion: 23, savedAt: 'X', savedBy: 'a@x' }), mark, undefined, undefined, NEW, {
      roles: 'record',
      whoOf: (m) => personWho([{ name: '가상관리', email: 'A@x' }], m)
    })!.text;
    expect(t.startsWith(`${RUNNER_DOWNGRADE_HEAD}: `)).toBe(true);
    const todo = t.indexOf("'자동 작업 다시 준비하기'");
    expect(todo).toBeGreaterThan(0);
    expect(todo).toBeLessThan(t.indexOf('실행기 설정을 마지막으로 저장한 분'));
    expect(todo).toBeLessThan(t.indexOf('예전 실행 프로그램에는'));
    expect(t).toContain('마지막으로 저장한 분: 가상관리(a@x).');
    expect(t.endsWith(RUNNER_OLD_SCREEN_LINE)).toBe(true);
    expect(t).not.toMatch(/화면의 실행기 화면|그 버전의 예전 것/);
  });
  it('버전 모름·명단 먼저(실제 단추 이름)·준비 기록 실패 글', () => {
    const u = runnerDowngrade(cfg({ savedAt: 'X' }), mark)!.text;
    expect(u).toContain(`실행기 설정에 실행 프로그램 버전이 적혀 있지 않습니다(이 앱이 마지막으로 준비한 것은 v${NEW})`);
    expect(u).not.toContain('버전을 알 수 없는 실행 프로그램으로');
    const r = runnerDowngrade(cfg({ runbookVersion: 23, savedAt: 'X' }), mark, undefined, undefined, NEW, { roles: 'untrusted' })!.text;
    expect(r).toContain("'이 내용으로 다시 만들기' 또는 '이 명단으로 다시 만들기'");
    // 준비 기록 실패 글이 가리키는 막대 글이 실제 머리에 있음
    const quoted = /\('…(.+?)'\)/.exec(RUNNER_MARK_FAIL_LINE)![1];
    expect(RUNNER_DOWNGRADE_HEAD.endsWith(quoted)).toBe(true);
    expect(LEGACY_PAGE_NOTE).not.toContain('그 버전의 예전 것');
  });
  it('personWho: 이름을 모르면 메일 그대로', () => {
    expect(personWho([{ name: '가상', email: 'b@x' }], 'a@x')).toBe('a@x');
    expect(personWho([{ name: '', email: 'a@x' }], 'a@x')).toBe('a@x');
    expect(personWho([{ name: '가상', email: 'a@x' }], 'A@X')).toBe('가상(A@X)');
  });
});

describe('R10C-6 실행기 탭 막대 고르기(runnerBars)', () => {
  it('빨간 막대가 있으면 그것 하나, 명단을 믿으면 예전 버전 막대, 못 믿고 막혔으면 저장 막기 막대 하나', () => {
    expect(runnerBars({ downText: 'd', oldText: 'o', saveBlock: 's', rolesOk: true })).toEqual({ showOldBar: false, showSaveBlockBar: false });
    expect(runnerBars({ oldText: 'o', rolesOk: true })).toEqual({ showOldBar: true, showSaveBlockBar: false });
    expect(runnerBars({ oldText: 'o', saveBlock: 's', rolesOk: true })).toEqual({ showOldBar: true, showSaveBlockBar: false });
    expect(runnerBars({ oldText: 'o', saveBlock: 's', rolesOk: false })).toEqual({ showOldBar: false, showSaveBlockBar: true });
    expect(runnerBars({ saveBlock: 's', rolesOk: false })).toEqual({ showOldBar: false, showSaveBlockBar: true });
    expect(runnerBars({ rolesOk: true })).toEqual({ showOldBar: false, showSaveBlockBar: false });
  });
});

describe('R10U-2 내려받기 안내', () => {
  const loc = (href: string): { protocol: string; host: string; pathname: string; search: string } => {
    const u = new URL(href);
    return { protocol: u.protocol, host: u.host, pathname: u.pathname, search: u.search };
  };
  it('지금 연 앱 웹 주소: 운영·테스트·채팅 전용 앱, 웹 앱이 아니면 운영 주소', () => {
    expect(appWebUrl(loc('https://gpchoi91.github.io/report-sorter/'))).toBe(APP_WEB_URL);
    expect(appWebUrl(loc('https://gpchoi91.github.io/report-sorter/staging/index.html?x=1'))).toBe('https://gpchoi91.github.io/report-sorter/staging/');
    expect(appWebUrl(loc('https://gpchoi91.github.io/report-sorter/staging/?app=chat'))).toBe('https://gpchoi91.github.io/report-sorter/staging/?app=chat');
    expect(appWebUrl(loc('https://gpchoi91.github.io/report-sorter/?app=nope'))).toBe(APP_WEB_URL);
    expect(appWebUrl(loc('https://school.sharepoint.com/sites/x/SitePages/a.aspx'))).toBe(APP_WEB_URL);
    expect(appWebUrl(loc('https://gpchoi91.github.io/other/'))).toBe(APP_WEB_URL);
    expect(appWebUrl(loc('http://localhost/'))).toBe(APP_WEB_URL);
    expect(downloadHint('https://gpchoi91.github.io/report-sorter/staging/')).toContain('앱 웹 주소(https://gpchoi91.github.io/report-sorter/staging/)');
    expect(DOWNLOAD_HINT).toContain(`앱 웹 주소(${APP_WEB_URL})`);
  });

  it('안내 상자에 주소 복사 단추, 마우스가 올라가면 저절로 닫지 않음', async () => {
    jest.useFakeTimers();
    try {
      resetDownloadNote();
      const writes: string[] = [];
      Object.defineProperty(navigator, 'clipboard', { configurable: true, value: { writeText: (t: string) => { writes.push(t); return Promise.resolve(); } } });
      showDownloadNote(downloadHint('https://gpchoi91.github.io/report-sorter/staging/?app=chat'));
      const box = document.getElementById(DOWNLOAD_NOTE_ID)!;
      const copy = Array.from(box.querySelectorAll('button')).find((b) => b.textContent === '주소 복사')!;
      expect(copy).toBeTruthy();
      copy.click();
      await Promise.resolve();
      expect(writes).toEqual(['https://gpchoi91.github.io/report-sorter/staging/?app=chat']);
      expect(copy.textContent).toBe('복사했습니다');
      box.dispatchEvent(new MouseEvent('mouseenter'));
      jest.advanceTimersByTime(60000);
      expect(document.getElementById(DOWNLOAD_NOTE_ID)).not.toBeNull();
      hideDownloadNote();
      // 마우스가 오지 않으면 20초 뒤 닫힘(예전 그대로)
      resetDownloadNote();
      showDownloadNote();
      jest.advanceTimersByTime(21000);
      expect(document.getElementById(DOWNLOAD_NOTE_ID)).toBeNull();
    } finally {
      hideDownloadNote();
      jest.useRealTimers();
    }
  });

  it('체크리스트·도움말: 옛 내용·쉐어포인트 없이 한 이름(앱 웹 주소)', () => {
    const smoke = YEAR_STEPS.find((s) => s.id === 'smoke')!.cautions!.join(' ');
    expect(smoke).not.toMatch(/쉐어포인트|앱 2\.3\.6|안내 글의 ‘SharePoint’/);
    expect(smoke).toContain('앱 웹 주소');
    expect(smoke).toContain('앱 2.4.0에 머문 예전 웹 파트');
    const g = read('src/webparts/reportSorter/services/guides.ts');
    // 11회차 R11U-15: 테스트 앱 선생님을 운영으로 보내지 않게 주소를 박지 않고, 내려받기 안내 상자의 주소를 가리킴
    expect(g).toContain('앱 웹 주소(내려받기 안내 상자에 나오는 주소');
    expect(g).not.toContain('앱 주소(https://');
    expect(g).not.toContain('앱 웹 주소(https://');
  });
});

describe('R10U-10·R10U-11·R10F-4·R10C-3 글과 화면 모양', () => {
  it('예전 학생 파일 막대 꼬리: = 표기 없이, 이름·고친 때·고친 분', () => {
    const p = legacyEditParts([{ name: 'a.xlsx', at: '2026-12-16T01:00:00Z' } as never])!;
    expect(p.tail).not.toContain(' = ');
    expect(p.tail).toContain('학생 통합 자료는 ');
    expect(p.tail).toContain('이름·고친 때·고친 분만');
    expect(LEGACY_PAGE_NOTE).toContain('학생 통합 자료로 바꾼 뒤(앱 2.4.0 운영 배포 뒤)에 예전 학생 파일이 고쳐지면');
  });
  it('좁은 화면 시트: 빈 칸(spacer)은 쌓을 때 숨김', () => {
    expect(read('src/webparts/reportSorter/components/ReportSorter.module.scss')).toMatch(/@media \(max-width: 479px\) \{[^}]*\}[\s\S]*?\.sheetFoot > \.spacer \{ display: none; \}/);
  });
  it('배포 순서 ③: 몇 분 뒤에도 옛 버전이면 웹 배포 실행 결과를 봄(README·체크리스트·관리 안내)', () => {
    expect(DEPLOY_ORDER).toContain('그래도 옛 버전이면 Actions › ‘Deploy web version to GitHub Pages’ 실행이 실패했는지 봅니다');
    expect(read('README.md')).toContain('그래도 옛 버전이면 Actions › `Deploy web version to GitHub Pages` 실행이 실패했는지 봅니다');
    expect(read('src/webparts/reportSorter/components/AdminGuide.tsx')).toContain('옛 버전이 보이면 다시 배포하지 말고');
    expect(read('README.md')).not.toContain('저장 표 ');
  });
  it('옛 커넥터 키: 표시만, 지금 쓰고 있을 수 있다는 경고, 한 이름', () => {
    expect(OLD_CONNECTOR_KEY_NOTE).toContain('앱 2.3.6 때 만든 Claude 커넥터 키로 보임');
    expect(OLD_CONNECTOR_KEY_NOTE).toContain('저절로 지워지지 않습니다');
    expect(OLD_CONNECTOR_KEY_NOTE).toContain('쓰지 않는 것이 확실할 때');
    expect(read('api/README.md')).toContain('**다시 연결해도 지우지 않습니다**');
    expect(read('api/src/server.ts')).not.toMatch(/isOldConnectorKey\(k\) && \(!k\.clientId/);
  });
});
