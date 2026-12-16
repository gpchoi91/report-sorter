/**
 * @jest-environment jsdom
 */
/**
 * 17회차 g2 시험(팀 넣기 '권한 확인 다시'·실행기 설정 저장·배포 안내 글). 가짜 Graph만 쓰고 실제 팀즈·Graph·학교 시스템에는 보내지 않는다.
 * 계정·팀 id·이름은 지어낸 값.
 *  R17U-2  '권한 확인 다시'가 또 실패해도 끊기기 전 계획·켜진 'N명 넣기'가 남지 않음, 문서 넷은 "계획을 보여 주고 'N명 넣기'를 한 번 더"
 *  R17U-3  실행기 설정 저장·준비가 누를 때 파일의 studentPattern을 다시 읽음, 고칠 곳 글의 마침표·'같은 단추를 다시'
 *  R17F-3  웹 실행이 테스트에서 멈추면 먼저 Re-run jobs, 그다음 되돌리기(요약 ②·README ②·체크리스트 ②)
 *  참고    release.yml 요약 ⓪-2 ❔ 할 일 앞말, README '되돌린 것 다시 올리기' 괄호
 */
import * as React from 'react';
import * as fs from 'fs';
import * as path from 'path';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { TeamAddButton } from './CourseTeamTools';
import { friendlyError } from '../services/graph';
import { TEAM_CONSENT_RETRY_LABEL, interruptResumeText, teamPopupBlockedText } from '../services/teamMembers';
import { setNoStudentReader } from '../services/noStudentGroups';
import { DEFAULT_STUDENT_PATTERN, ITaskConfig, STUDENT_PATTERN_FIX, TASK_FILE, cleanTaskConfig, taskConfigProblems, withFileStudentPattern } from '../services/graphRunner';
import { DEPLOY_ORDER, TEAM_CONSENT_RETRY_NOTE } from '../services/yearChecklist';

const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;
const ROOT = path.join(__dirname, '../../../..');
const readRoot = (rel: string): string => fs.readFileSync(path.join(ROOT, rel), 'utf8');
const SRC = 'src/webparts/reportSorter/';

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
const flush = async (): Promise<void> => {
  for (let i = 0; i < 8; i++)
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 0));
    });
};
const unmount = (): void => {
  act(() => {
    if (root) root.unmount();
  });
  root = undefined;
  document.body.innerHTML = '';
};
afterEach(() => {
  unmount();
  setNoStudentReader(undefined);
  jest.restoreAllMocks();
});

const body = (): string => document.body.textContent || '';
const btn = (text: string): HTMLButtonElement | undefined =>
  Array.from(document.body.querySelectorAll('button')).find((b) => (b.textContent || '').trim() === text) as HTMLButtonElement | undefined;
const click = async (el: HTMLElement): Promise<void> => {
  await act(async () => {
    el.focus();
    el.click();
  });
  await flush();
};
const mail = (n: number): string => `26_${String(10100 + n)}@school.example`;
const T1 = '11111111-1111-4111-8111-111111111111';
const many = Array.from({ length: 25 }, (_, i) => mail(i + 1));

const popupBlocked = (): unknown => Object.assign(new Error(teamPopupBlockedText(false)), { consentGroup: 'teamMember', consentKind: 'blocked', plain: true });

/** 수업 팀 하나를 가진 가짜 Graph. failPost: 이 번째(0부터) POST에서 팝업 차단. askFail(): 지금 권한 받기를 막을지 */
function teamGraph(failPost: number, askFail: () => boolean): { call: jest.Mock; askScopes: jest.Mock; members: Set<string> } {
  const members = new Set<string>();
  let posts = 0;
  const askScopes = jest.fn(async () => {
    if (askFail()) throw popupBlocked();
  });
  const call = jest.fn(async (method: string, p: string, b?: unknown): Promise<unknown> => {
    if (p.indexOf('/me/joinedTeams') === 0) return { value: [{ id: T1, displayName: '수업 팀 1' }] };
    if (p.indexOf('/me/ownedObjects') === 0) return { value: [{ id: T1 }] };
    if (/^\/teams\/[^/?]+\?\$select=id,displayName,specialization,isArchived$/.test(p)) return { id: T1, specialization: 'educationClass' };
    if (method === 'GET' && /^\/teams\/[^/]+\/members$/.test(p)) return { value: Array.from(members).map((email) => ({ email })) };
    if (method === 'POST') {
      if (posts++ === failPost) throw popupBlocked();
      const vals = p.endsWith('/members/add') ? (b as { values: { 'user@odata.bind': string }[] }).values : [b as { 'user@odata.bind': string }];
      vals.forEach((v) => members.add(/users\('(.+)'\)/.exec(v['user@odata.bind'])![1].toLowerCase()));
      return p.endsWith('/members/add') ? { value: vals.map(() => ({ userId: 'u', error: null })) } : {};
    }
    throw new Error(`예상하지 못한 요청 ${method} ${p}`);
  });
  return { call, askScopes, members };
}
const openTeamAdd = async (g: { call: jest.Mock; askScopes: jest.Mock }, emails: string[]): Promise<void> => {
  await mount(<TeamAddButton graph={g as never} emails={emails} myId="me" title="물리 (2-3)" blocked={[]} feature="lookup" />);
  await click(btn('팀에 구성원 넣기')!);
};
const pickFirstTeam = async (): Promise<void> => {
  const dd = document.body.querySelector('.ms-Dropdown') as HTMLElement;
  await act(async () => {
    dd.click();
  });
  await click(document.body.querySelector('[role="option"]') as HTMLElement);
};
const planLine = (): HTMLElement | undefined => (document.body.querySelector('[data-plan-line]') as HTMLElement) || undefined;
/** 창 아래 넣기 단추('N명 넣기' 또는 계획이 없을 때 '넣기') */
const addBtn = (): HTMLButtonElement | undefined =>
  Array.from(document.body.querySelectorAll('button')).find((b) => /^(\d+명 )?넣기$/.test((b.textContent || '').trim())) as HTMLButtonElement | undefined;

// ---------------------------------------------------------------- R17U-2

describe("R17U-2 '권한 확인 다시' 뒤 계획·단추", () => {
  beforeEach(() => setNoStudentReader(async () => ({ noStudentTeams: [] })));

  it('넣는 도중 끊긴 뒤 권한 확인이 또 실패하면 끊기기 전 계획(모두 새로 넣음)과 켜진 25명 넣기가 남지 않음', async () => {
    let blockAsk = false;
    const g = teamGraph(1, () => blockAsk);
    await openTeamAdd(g, many);
    await pickFirstTeam();
    await click(btn('25명 넣기')!);
    expect(body()).toContain('성공 20명 · 실패 5명 (권한 확인이 끊김 5명)');
    expect(g.members.size).toBe(20);
    // 다시 눌렀는데 팝업이 또 막힘
    blockAsk = true;
    await click(btn(TEAM_CONSENT_RETRY_LABEL)!);
    expect(body()).toContain(teamPopupBlockedText(false));
    expect(planLine()).toBeUndefined();
    expect(body()).not.toContain('25명 중 25명 새로 넣음');
    expect(btn('25명 넣기')).toBeUndefined();
    expect(addBtn()!.textContent!.trim()).toBe('넣기');
    expect(addBtn()!.disabled).toBe(true);
    // 고른 팀은 그대로 두고, 오류 막대의 같은 단추로 다시 하면 남은 5명 계획 → 넣기
    expect(body()).toContain('수업 팀 1');
    blockAsk = false;
    await click(btn(TEAM_CONSENT_RETRY_LABEL)!);
    expect(planLine()!.textContent).toContain('25명 중 5명 새로 넣음 · 20명은 이미 있음');
    expect(btn('5명 넣기')!.disabled).toBe(false);
    await click(btn('5명 넣기')!);
    expect(body()).toContain('성공 5명');
    expect(g.members.size).toBe(25);
  });

  it('넣기 전에 끊긴 오류 막대에서 다시 눌러 또 실패해도 앞 계획과 켜진 넣기 단추가 남지 않음', async () => {
    let blockAsk = false;
    const g = teamGraph(0, () => blockAsk);
    await openTeamAdd(g, many);
    await pickFirstTeam();
    await click(btn('25명 넣기')!);
    expect(body()).toContain(teamPopupBlockedText(false));
    blockAsk = true;
    await click(btn(TEAM_CONSENT_RETRY_LABEL)!);
    expect(planLine()).toBeUndefined();
    expect(addBtn()!.disabled).toBe(true);
    blockAsk = false;
    await click(btn(TEAM_CONSENT_RETRY_LABEL)!);
    expect(planLine()!.textContent).toContain('25명 중 25명 새로 넣음');
    expect(btn('25명 넣기')!.disabled).toBe(false);
  });

  it('권한 확인이 되면 예전처럼 같은 팀을 다시 읽어 남은 학생 계획만 보여 주고, 넣기는 한 번 더 눌러야 함(저절로 넣지 않음)', async () => {
    const g = teamGraph(1, () => false);
    await openTeamAdd(g, many);
    await pickFirstTeam();
    await click(btn('25명 넣기')!);
    const posts = g.call.mock.calls.filter((c) => c[0] === 'POST').length;
    await click(btn(TEAM_CONSENT_RETRY_LABEL)!);
    expect(g.call.mock.calls.filter((c) => c[0] === 'POST').length).toBe(posts);
    expect(g.members.size).toBe(20);
    expect(planLine()!.textContent).toContain('25명 중 5명 새로 넣음');
  });

  it("문서 넷(도움말·체크리스트·README·release.yml 주석)이 '계획을 보여 주고 N명 넣기를 한 번 더 누름'으로 같음, 화면 글과도 맞음", () => {
    const guides = readRoot(`${SRC}services/guides.ts`);
    const readme = readRoot('README.md');
    const rel = readRoot('.github/workflows/release.yml');
    const docs: [string, string][] = [
      [guides, '남은 학생만 넣을 계획을 보여 주고, **N명 넣기**를 한 번 더 누르면 이어서 넣습니다'],
      [TEAM_CONSENT_RETRY_NOTE, '남은 학생만 넣을 계획을 보여 주고, ‘N명 넣기’를 한 번 더 누르면 이어서 넣습니다'],
      [readme, '남은 학생만 넣을 계획을 보여 주고, `N명 넣기`를 한 번 더 누르면 이어서 넣습니다'],
      [rel, "남은 학생만 넣을 계획을 보이고, 'N명 넣기'를 한 번 더 눌러 이어서 넣음"]
    ];
    for (const [text, want] of docs) {
      expect(text).toContain(want);
      // 누르기만 하면 넣는다는 옛 글이 없음
      expect(text).not.toContain('남은 학생만 이어서 넣습니다');
      expect(text).not.toContain('남은 학생만 이어서 넣음');
    }
    // 화면 글은 원래 '넣을 수 있어요'(넣는다고 하지 않음)
    expect(interruptResumeText('popup')).toContain('이어서 넣을 수 있어요');
  });
});

// ---------------------------------------------------------------- R17U-3

const goodBase = (pattern: string): ITaskConfig =>
  cleanTaskConfig({ studentPattern: pattern, driveId: 'd', adminFolderId: 'a', settingsFolderId: 's', admins: ['admin@school.example'] });

describe('R17U-3 실행기 설정 저장·준비가 파일의 studentPattern을 다시 읽음', () => {
  const BAD = '(?i)^s\\d+@'; // 인라인 옵션: 실행기(.NET)만 읽음 → 저장이 막힘
  const FIXED = '^s\\d+@';

  it('화면을 연 뒤 파일을 고쳤으면 고친 값으로 저장(옛 값으로 계속 막히지 않음)', async () => {
    const drafted = goodBase(BAD);
    expect(taskConfigProblems(drafted).join(' ')).toContain(STUDENT_PATTERN_FIX);
    const read = jest.fn(async () => ({ ...drafted, studentPattern: FIXED }));
    const tc = await withFileStudentPattern(drafted, read);
    expect(read).toHaveBeenCalledTimes(1);
    expect(tc.studentPattern).toBe(FIXED);
    expect(taskConfigProblems(tc)).toEqual([]);
    // 나머지 값은 화면 값 그대로(파일의 다른 칸으로 덮지 않음)
    expect(tc.features).toBe(drafted.features);
  });

  it('파일에서 지웠으면 기본값(앱 모양), 파일을 못 읽거나 없으면 화면 값 그대로', async () => {
    const drafted = goodBase(BAD);
    const rest: Partial<ITaskConfig> = { ...drafted };
    delete rest.studentPattern;
    expect((await withFileStudentPattern(drafted, async () => rest)).studentPattern).toBe(DEFAULT_STUDENT_PATTERN);
    expect((await withFileStudentPattern(drafted, async () => undefined)).studentPattern).toBe(BAD);
    expect(
      (
        await withFileStudentPattern(drafted, async () => {
          throw new Error('읽지 못함');
        })
      ).studentPattern
    ).toBe(BAD);
    // 파일 값도 나쁘면 그대로 막힘(고친 곳 안내 그대로)
    expect(taskConfigProblems(await withFileStudentPattern(goodBase(FIXED), async () => ({ studentPattern: BAD }))).join(' ')).toContain(STUDENT_PATTERN_FIX);
  });

  it('저장·준비 둘 다 build에서 파일을 다시 읽음(build 첫 줄, 실행기 설정 파일)', () => {
    const ui = readRoot(`${SRC}components/AdminGraphRunner.tsx`);
    const b = ui.indexOf('const build = async (drafted: ITaskConfig');
    expect(b).toBeGreaterThan(0);
    const head = ui.slice(b, ui.indexOf('let protect', b));
    expect(head).toContain('withFileStudentPattern(drafted, () => readJson<ITaskConfig>(graph, data.settingsLoc, TASK_FILE))');
    expect(ui).toContain('await build(draft, GRAPH_RUNBOOK_VERSION)');
    expect(ui).toContain('await build(draft, saved ? saved.runbookVersion : undefined)');
    expect(TASK_FILE).toContain('실행기 자동 작업.json');
  });

  it("고칠 곳 글: 마침표로 끝나고 '같은 단추를 다시', 준비 실패 글과 이어도 문장이 끊기지 않음", () => {
    expect(STUDENT_PATTERN_FIX.endsWith('.')).toBe(true);
    expect(STUDENT_PATTERN_FIX).toContain('같은 단추를 다시 눌러 주세요');
    expect(STUDENT_PATTERN_FIX).toContain('누를 때 파일을 다시 읽음');
    expect(STUDENT_PATTERN_FIX).toContain('지우면 앱 모양만 씁니다');
    expect(STUDENT_PATTERN_FIX).toContain('실행기 자동 작업.json');
    const probs = taskConfigProblems(goodBase(BAD));
    // AdminGraphRunner setup의 실패 글 모양 그대로
    const setupText = `'설정 저장' 단계에서 멈췄습니다. ${friendlyError(new Error(probs.join(' ')))} 다시 누르면 된 단계는 건너뛰고 이어서 합니다.`;
    expect(setupText).toContain('씁니다). 다시 누르면');
    expect(setupText).not.toMatch(/[^.] 다시 누르면/);
    expect(setupText).not.toContain('..');
  });
});

// ---------------------------------------------------------------- R17F-3·참고

describe('R17F-3 웹 실행이 테스트에서 멈추면 먼저 Re-run jobs', () => {
  const order = (text: string, a: string, b: string): void => {
    const i = text.indexOf(a);
    expect(i).toBeGreaterThan(-1);
    expect(text.indexOf(b, i)).toBeGreaterThan(i);
  };
  it('README ②·체크리스트 ②·release.yml 요약 ②가 Re-run jobs → 그래도 같은 시험에서 멈추면 되돌리기 순서', () => {
    const readme = readRoot('README.md');
    const rel = readRoot('.github/workflows/release.yml');
    order(readme, '`Re-run jobs`로 한 번 다시 돌립니다', '다시 돌려도 같은 시험에서 멈추면 바로 직전 운영 버전으로 되돌리고(버전 칸)');
    order(DEPLOY_ORDER, '② GitHub', '‘Re-run jobs’로 한 번 다시 돌립니다');
    order(DEPLOY_ORDER, '‘Re-run jobs’로 한 번 다시 돌립니다', '다시 돌려도 같은 시험에서 멈추면 바로 직전 운영 버전으로 되돌리고(버전 칸)');
    order(DEPLOY_ORDER, '‘Re-run jobs’', '③ Teams를');
    order(rel, '먼저 그 실행을 열어 Re-run jobs로 한 번 다시 돌리고', '다시 돌려도 같은 시험에서 멈추면 바로 직전 운영 버전으로 되돌리고(버전 칸) main을 고친 뒤 버전 숫자를 올려 다시 올림');
    for (const t of [readme, DEPLOY_ORDER, rel]) expect(t).toContain('테스트 주소에서 같은 코드가 초록이었으면');
  });
});

describe('참고: ❔ 할 일 앞말·되돌린 것 다시 올리기 괄호', () => {
  it("release.yml 요약 ⓪-2 ❔ 할 일에 '수업이나 담임 반이 있으면 내 수업 분반·우리 반의'", () => {
    const rel = readRoot('.github/workflows/release.yml');
    const echo = rel.split('\n').find((l) => l.indexOf('echo "- 운영 배포 순서:') >= 0)!;
    expect(echo).toContain("앱을 다시 열거나 수업이나 담임 반이 있으면 내 수업 분반·우리 반의 '팀에 구성원 넣기' 창을 한 번 연 뒤");
    expect(echo).not.toContain("앱을 다시 열거나 '팀에 구성원 넣기' 창을");
  });
  it("README: '되돌린 것 다시 올리기'는 main 버전 숫자를 이미 올려 둔 때, 그대로면 '다시 올리기'", () => {
    const readme = readRoot('README.md');
    expect(readme).not.toContain('(main 버전 숫자를 이미 올려 둔 때도)');
    expect(readme).toContain('다시 올리면(main 버전 숫자를 이미 올려 둔 때) `되돌린 것 다시 올리기`');
    expect(readme).toContain('main 버전 숫자가 아직 그 버전이면 위 `다시 올리기`로 보고 운영 배포 순서와 되돌린 뒤 다시 올림 줄을 찍음');
  });
});
