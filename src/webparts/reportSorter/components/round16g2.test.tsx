/**
 * @jest-environment jsdom
 */
/**
 * 16회차 g2 시험(팀 넣기·점검 표·학생 판정). 가짜 Graph만 쓰고 실제 팀즈·Graph·학교 시스템에는 보내지 않는다. 계정·팀 id·이름은 지어낸 값.
 *  R16U-4  넣는 도중 권한 확인이 끊긴 결과 글(가운뎃점 없이), 팝업 허용·연결 확인 할 일, 결과 막대의 '권한 확인 다시'로 같은 팀에 이어 넣기,
 *          넣기 전에 끊겨도 '권한 확인 다시'가 고른 팀을 지우지 않음
 *  R16U-6  점검 표 문단('⚠️ 관리자 동의 없음'·앱의 권한 확인 창), ❔ 칸은 짧게·할 일은 표 아래 한 번, 구성원 읽기 401·404 안내
 *  R16C-6  앱의 학생 판정 한 곳(studentUpnRe·isStudentUpn), studentPattern은 앱·실행기가 같은 뜻으로 읽는 모양만 받음,
 *          M365 관리 센터의 학생을 넣을 수 없는 팀 막기도 실행기와 같은 판정, 메일 그룹 넣기는 그대로
 */
import * as React from 'react';
import * as fs from 'fs';
import * as path from 'path';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { TeamAddButton } from './CourseTeamTools';
import { ADMIN_UNKNOWN_CELL, ADMIN_UNKNOWN_NOTE, AdminScopeTable } from './AdminScopeTable';
import { GraphError, friendlyError } from '../services/graph';
import {
  INTERRUPT_REASON,
  TEAM_CONSENT_RETRY_LABEL,
  TEAM_GONE_TEXT,
  TEAM_REREAD_LABEL,
  addTeamMembers,
  interruptKind,
  interruptResumeText,
  resultLine,
  teamPickError,
  teamPickErrorText,
  teamPopupBlockedText
} from '../services/teamMembers';
import {
  ALWAYS_BLOCKED_TEAMS,
  STUDENT_UPN_RE,
  isStudentUpn,
  setNoStudentReader,
  studentPatternProblem,
  studentUpnRe
} from '../services/noStudentGroups';
import { DEFAULT_AU_STUDENT_RE, auStudentRe } from '../services/auWant';
import { STUDENT_PATTERN_FIX, cleanTaskConfig, taskConfigProblems } from '../services/graphRunner';
import { ICContext, ICDeps, ICGroup, ICTasks, ICUser, applyCenterPlan, buildCenterPlan, emptyTasks, rollbackCenterRun, ICHistory } from '../services/m365Center';
import { graphRunbookScript } from '../services/graphRunbook';
import { PsMini, psSlice } from '../services/psMiniRun';

const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;
const SRC = path.join(__dirname, '../../../..', 'src/webparts/reportSorter');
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

// ---------------------------------------------------------------- 가짜 팀 Graph

const popupBlocked = (inTeams = false): unknown =>
  Object.assign(new Error(teamPopupBlockedText(inTeams)), { consentGroup: 'teamMember', consentKind: 'blocked', plain: true });
const netCut = (): unknown => Object.assign(new Error('인터넷 연결이 끊겨'), { consentNetwork: true, consentKind: 'network' });

/**
 * 팀 하나(수업 팀)와 구성원 목록을 가진 가짜 Graph. posts: POST마다 차례로 던질 오류(undefined면 넣음).
 * memberFails: 구성원 읽기마다 차례로 던질 오류. askFails: 권한 받기(askScopes)마다 차례로 던질 오류
 */
function teamGraph(o: { posts?: (undefined | (() => unknown))[]; memberFails?: (undefined | (() => unknown))[]; askFails?: (undefined | (() => unknown))[] } = {}): {
  call: jest.Mock;
  askScopes: jest.Mock;
  members: Set<string>;
} {
  const members = new Set<string>();
  let posts = 0;
  let reads = 0;
  let asks = 0;
  const askScopes = jest.fn(async () => {
    const f = o.askFails && o.askFails[asks++];
    if (f) throw f();
  });
  const call = jest.fn(async (method: string, p: string, b?: unknown): Promise<unknown> => {
    if (p.indexOf('/me/joinedTeams') === 0) return { value: [{ id: T1, displayName: '수업 팀 1' }] };
    if (p.indexOf('/me/ownedObjects') === 0) return { value: [{ id: T1 }] };
    if (/^\/teams\/[^/?]+\?\$select=id,displayName,specialization,isArchived$/.test(p)) return { id: T1, specialization: 'educationClass' };
    if (method === 'GET' && /^\/teams\/[^/]+\/members$/.test(p)) {
      const f = o.memberFails && o.memberFails[reads++];
      if (f) throw f();
      return { value: Array.from(members).map((email) => ({ email })) };
    }
    if (method === 'POST') {
      const f = o.posts && o.posts[posts++];
      if (f) throw f();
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
const planText = (): string => ((document.body.querySelector('[data-plan-line]') as HTMLElement | null) || { textContent: '' }).textContent || '';
const many = Array.from({ length: 25 }, (_, i) => mail(i + 1));

// ---------------------------------------------------------------- R16U-4

describe('R16U-4 넣는 도중 권한 확인이 끊긴 결과', () => {
  beforeEach(() => setNoStudentReader(async () => ({ noStudentTeams: [] })));
  it("까닭 낱말에 가운뎃점이 없어 결과 줄이 '다시 25명'처럼 읽히지 않음", async () => {
    expect(INTERRUPT_REASON).toBe('권한 확인이 끊김');
    expect(INTERRUPT_REASON).not.toContain('·');
    const g = teamGraph({ posts: [undefined, () => popupBlocked()] });
    const r = await addTeamMembers(g as never, T1, many, []);
    expect(resultLine(r)).toBe('성공 20명 · 실패 5명 (권한 확인이 끊김 5명)');
    expect(resultLine(r)).not.toContain('잠시 뒤 다시');
  });
  it('끊긴 까닭을 결과에 남김: 브라우저 팝업 차단 / 팀즈 / 연결 끊김. 권한 없음 멈춤으로 세지 않음', async () => {
    const cases: [() => unknown, string][] = [
      [() => popupBlocked(false), 'popup'],
      [() => popupBlocked(true), 'teams'],
      [netCut, 'network']
    ];
    for (const [err, kind] of cases) {
      const r = await addTeamMembers(teamGraph({ posts: [undefined, err] }) as never, T1, many, []);
      expect(r.interrupted).toBe(kind);
      expect(r.stopped).toBe(false);
      expect(interruptKind(err())).toBe(kind);
    }
    // 끊기지 않은 결과에는 없음
    expect((await addTeamMembers(teamGraph() as never, T1, many, [])).interrupted).toBeUndefined();
  });
  it('할 일 한 줄: 팝업 허용 / 연결 확인 / 팀즈 다시 열기 + 결과 막대의 권한 확인 다시로 같은 팀에 이어서(해요체, Teams 표기 없음)', () => {
    const popup = interruptResumeText('popup');
    const teams = interruptResumeText('teams');
    const net = interruptResumeText('network');
    expect(popup).toContain('팝업을 허용한 뒤');
    expect(net).toContain('연결을 확인한 뒤');
    expect(teams).toContain('팀즈를 완전히 닫았다 다시 열어 주세요');
    expect(teams).not.toContain('팝업');
    for (const t of [popup, teams, net]) {
      expect(t).toContain(`아래 '${TEAM_CONSENT_RETRY_LABEL}'를 누르면 같은 팀에 이어서 넣을 수 있어요`);
      expect(t).toContain('이미 넣은 학생은 ‘이미 있음’으로 세요');
      expect(t).not.toMatch(/니다[.)]/);
      expect(t).not.toContain('Teams');
      expect(t).not.toContain('잠시 뒤 다시');
    }
  });
  it("창: 20명 넣은 뒤 팝업이 막히면 할 일 한 줄과 결과 막대의 '권한 확인 다시', 해 보지 못한 학생은 '실패한 계정'으로 늘어놓지 않음", async () => {
    const g = teamGraph({ posts: [undefined, () => popupBlocked()] });
    await openTeamAdd(g, many);
    await pickFirstTeam();
    await click(btn('25명 넣기')!);
    expect(body()).toContain('성공 20명 · 실패 5명 (권한 확인이 끊김 5명)');
    expect((document.body.querySelector('[data-resume="interrupt"]') as HTMLElement).textContent).toBe(interruptResumeText('popup'));
    expect(body()).not.toContain('실패한 계정');
    expect(btn(TEAM_CONSENT_RETRY_LABEL)).toBeTruthy();
    // 이어 넣기: 권한을 다시 받고, 같은 팀 구성원을 다시 읽어 남은 5명만 넣을 계획(팀을 다시 고르지 않음)
    const asks = g.askScopes.mock.calls.length;
    await click(btn(TEAM_CONSENT_RETRY_LABEL)!);
    expect(g.askScopes.mock.calls.length).toBe(asks + 1);
    expect(body()).not.toContain('권한 확인이 끊김');
    expect(planText()).toContain('25명 중 5명 새로 넣음 · 20명은 이미 있음');
    expect(btn('5명 넣기')!.disabled).toBe(false);
    await click(btn('5명 넣기')!);
    expect(body()).toContain('성공 5명');
    expect(g.members.size).toBe(25);
  });
  it('창: 연결 끊김이면 연결 확인 할 일, 문제없이 끝난 결과에는 이어 넣기 단추가 없음', async () => {
    const g = teamGraph({ posts: [undefined, netCut] });
    await openTeamAdd(g, many);
    await pickFirstTeam();
    await click(btn('25명 넣기')!);
    expect(body()).toContain(interruptResumeText('network'));
    unmount();
    const ok = teamGraph();
    await openTeamAdd(ok, many);
    await pickFirstTeam();
    await click(btn('25명 넣기')!);
    expect(body()).toContain('성공 25명');
    expect(btn(TEAM_CONSENT_RETRY_LABEL)).toBeUndefined();
    expect(document.body.querySelector('[data-resume="interrupt"]')).toBeNull();
  });
  it("넣기 전에 끊기면 오류 막대의 '권한 확인 다시'가 고른 팀을 지우지 않고 그 팀 구성원을 다시 읽음(넣기만 다시 누르면 됨)", async () => {
    const g = teamGraph({ posts: [() => popupBlocked()] });
    await openTeamAdd(g, many);
    await pickFirstTeam();
    await click(btn('25명 넣기')!);
    expect(body()).toContain(teamPopupBlockedText(false));
    await click(btn(TEAM_CONSENT_RETRY_LABEL)!);
    expect(body()).not.toContain(teamPopupBlockedText(false));
    expect(body()).toContain('수업 팀 1');
    expect(planText()).toContain('25명 중 25명 새로 넣음');
    expect(btn('25명 넣기')!.disabled).toBe(false);
    await click(btn('25명 넣기')!);
    expect(body()).toContain('성공 25명');
  });
  it("팀 목록을 읽기 전에 끊긴 경우의 '권한 확인 다시'는 예전처럼 팀 목록을 읽음", async () => {
    const g = teamGraph({ askFails: [() => popupBlocked()] });
    await openTeamAdd(g, [mail(1)]);
    expect(body()).toContain(teamPopupBlockedText(false));
    await click(btn(TEAM_CONSENT_RETRY_LABEL)!);
    expect(document.body.querySelector('.ms-Dropdown')).toBeTruthy();
    expect(body()).not.toContain(teamPopupBlockedText(false));
  });
});

// ---------------------------------------------------------------- R16U-6

describe('R16U-6 구성원 읽기 401·404', () => {
  it("401은 로그인 만료 안내 그대로(다시 읽기 없음), 404는 창을 다시 열어 목록부터, 502는 예전처럼 다시 읽기", () => {
    const e401 = new GraphError(401, 'Unauthorized');
    expect(teamPickErrorText(e401)).toBe(friendlyError(e401));
    expect(teamPickError(e401).actions).toEqual({ retry: false, copy: false, reread: false });
    expect(teamPickError(e401).text).not.toContain(TEAM_REREAD_LABEL);
    const e404 = new GraphError(404, 'Not Found');
    expect(teamPickErrorText(e404)).toBe(TEAM_GONE_TEXT);
    expect(TEAM_GONE_TEXT).toBe('이 팀을 찾지 못했어요. 창을 닫았다 다시 열어 팀 목록을 새로 읽어 주세요.');
    expect(teamPickError(e404).actions.reread).toBe(false);
    expect(teamPickError(new GraphError(502, 'x')).actions.reread).toBe(true);
  });
  it("창: 고른 팀이 404면 '다시 읽기' 단추 없이 다시 여는 안내", async () => {
    await openTeamAdd(teamGraph({ memberFails: [() => new GraphError(404, 'Not Found')] }), [mail(1)]);
    await pickFirstTeam();
    expect(body()).toContain(TEAM_GONE_TEXT);
    expect(btn(TEAM_REREAD_LABEL)).toBeUndefined();
  });
});

describe('R16U-6 점검 표', () => {
  const draw = async (team: () => Promise<string[]>): Promise<void> => {
    const grantedScopes = jest.fn(async (s?: string[]) => {
      if (s && s.some((x) => /TeamMember\.ReadWrite\.All$/.test(x))) return team();
      return s ? [] : ['User.Read', 'Team.ReadBasic.All'];
    });
    await mount(<AdminScopeTable graph={{ grantedScopes, canAskScopes: true } as never} />);
    await flush();
  };
  it("표 아래 문단: '❌ 없음이나 ⚠️ 관리자 동의 없음이 있으면', 어느 창인지('앱의 권한 확인 창이')", async () => {
    await draw(async () => {
      throw Object.assign(new Error('AADSTS65001'), { subError: 'consent_required' });
    });
    expect(body()).toContain('⚠️ 관리자 동의 없음');
    const note = document.body.querySelector('[data-entra-status]') as HTMLElement;
    expect(note.textContent).toContain('❌ 없음이나 ⚠️ 관리자 동의 없음이 있으면 여기서 위임 권한을 추가하고');
    expect(note.textContent).toContain('팀에 구성원 넣기는 앱의 권한 확인 창이 두 권한');
    expect(note.textContent).not.toContain('같은 창이');
    // 동의 오류일 때는 ❔ 할 일 문단이 없음
    expect(document.body.querySelector('[data-admin-unknown-note]')).toBeNull();
  });
  it('❔ 칸은 짧게, 할 일(앱 다시 열기·수업이 있으면 팀 넣기 창·Entra 상태 칸)은 표 아래 한 번', async () => {
    await draw(async () => {
      throw Object.assign(new Error('AADSTS50076'), { errorCode: 'interaction_required' });
    });
    const cell = document.body.querySelector('[data-admin-unknown]') as HTMLElement;
    expect(cell.textContent).toBe(ADMIN_UNKNOWN_CELL);
    expect(ADMIN_UNKNOWN_CELL).toBe('❔ 확인하지 못함(추가 로그인·연결 문제일 수 있음, 아래 안내)');
    expect(ADMIN_UNKNOWN_CELL.length).toBeLessThan(50);
    const todo = document.body.querySelectorAll('[data-admin-unknown-note]');
    expect(todo).toHaveLength(1);
    expect(todo[0].textContent).toBe(ADMIN_UNKNOWN_NOTE);
    expect(ADMIN_UNKNOWN_NOTE).toContain('앱을 닫았다 다시 열어 로그인');
    // 팀 넣기 창은 수업·담임이 있어야 열 수 있음을 말함
    expect(ADMIN_UNKNOWN_NOTE).toContain('수업이나 담임 반이 있으면');
    expect(ADMIN_UNKNOWN_NOTE).toContain('Entra ‘상태’ 칸');
    expect(body().split('앱을 닫았다 다시 열어 로그인').length - 1).toBe(1);
  });
  it('받았으면 ❔ 할 일 문단이 없음', async () => {
    await draw(async () => ['TeamMember.ReadWrite.All']);
    expect(document.body.querySelector('[data-admin-unknown-note]')).toBeNull();
  });
});

// ---------------------------------------------------------------- R16C-6

describe('R16C-6 studentPattern은 앱(JavaScript)과 실행기(.NET)가 같은 뜻으로 읽는 모양만', () => {
  it('받는 모양: 빈 값·앱 모양·흔한 모양(^s\\d+@, 이름 있는 그룹, 미리보기, 이스케이프한 기호)', () => {
    for (const p of ['', '   ', STUDENT_UPN_RE.source, '^s\\d+@', '^(?:st|s)\\d{4}@', '^(?<id>\\d{5})@', '^(?!t)\\d+@', '^[a-z]\\.\\d+@', '\\bstu\\w*@', '^[^@]+@stu\\.']) {
      expect([p, studentPatternProblem(p)]).toEqual([p, undefined]);
    }
  });
  it('거절: 잘못된 정규식, 인라인 옵션·원자 그룹·조건 그룹·주석, 문자 묶음 빼기, 빈 묶음, 뜻이 다른 이스케이프', () => {
    expect(studentPatternProblem('a)(b')).toBe('올바른 정규식이 아닙니다');
    for (const p of ['(?i)^S\\d+@', '(?>\\d+)@', '(?(x)a|b)', '(?#note)^s', "(?'id'\\d+)@", '(?-i:a)'])
      expect([p, studentPatternProblem(p)]).toEqual([p, expect.stringContaining("'(?'")]);
    expect(studentPatternProblem('^[a-z-[aeiou]]\\d+@')).toContain('문자 묶음 빼기');
    expect(studentPatternProblem('^[]a]\\d+@')).toContain("'[]'");
    expect(studentPatternProblem('^[^]\\d+@')).toContain("'[]'");
    for (const e of ['A', 'z', 'Z', 'G', 'p', 'P', 'k', 'e', 'a', 'h', 'q'])
      expect(studentPatternProblem(`\\${e}x`)).toContain(`'\\${e}'`);
    // 묶음 안의 이스케이프·기호는 괜찮음
    expect(studentPatternProblem('^[\\d_-]+@')).toBeUndefined();
  });
  it('판정 한 곳: 앱 모양은 늘 학생, 받은 모양은 더하기만, 거절한 모양은 무시(앱 모양만), 대소문자 무시', () => {
    expect(studentUpnRe()).toBe(studentUpnRe(STUDENT_UPN_RE.source));
    expect(isStudentUpn('26_10101@school.kr')).toBe(true);
    expect(isStudentUpn('S123@school.kr')).toBe(false);
    expect(isStudentUpn('S123@school.kr', '^s\\d+@')).toBe(true);
    expect(isStudentUpn('26_10101@school.kr', '^s\\d+@')).toBe(true); // 좁히지 않음
    expect(isStudentUpn('teacher@school.kr', '^s\\d+@')).toBe(false);
    expect(isStudentUpn('S123@school.kr', '(?i)^s\\d+@')).toBe(false); // 거절한 모양
    expect(isStudentUpn('26_10101@school.kr', '(?i)^s\\d+@')).toBe(true);
    expect(isStudentUpn('1234@school.kr', '^[]')).toBe(true);
    // 숫자로 시작하는 교직원 별칭은 예전처럼 학생 아님
    expect(isStudentUpn('2024teacher@school.kr')).toBe(false);
  });
  it('담임 비밀번호 AU·M365 가입은 같은 함수를 씀(앱 안 판정이 갈리지 않음)', () => {
    expect(DEFAULT_AU_STUDENT_RE).toBe(studentUpnRe());
    for (const p of [undefined, '^s\\d+@', '(?i)^s', 'a)(b']) expect(auStudentRe(p).source).toBe(studentUpnRe(p).source);
    const enroll = read('components/M365Enroll.tsx');
    expect(enroll).toContain('studentUpnRe(studentPattern)');
    expect(enroll).not.toContain('auStudentRe');
    expect(read('services/auWant.ts')).toContain('return studentUpnRe(pattern);');
    // 앱 안에서 studentPattern으로 정규식을 직접 만드는 곳이 noStudentGroups 한 곳뿐
    const dirs = ['components', 'services'];
    const offenders: string[] = [];
    dirs.forEach((d) =>
      fs.readdirSync(path.join(SRC, d)).forEach((f) => {
        if (!/\.tsx?$/.test(f) || /\.test\./.test(f) || f === 'noStudentGroups.ts' || f === 'graphRunbook.ts') return;
        const t = read(`${d}/${f}`);
        if (/new RegExp\([^)]*[pP]attern/.test(t) || /RegExp\(c\.studentPattern\)/.test(t)) offenders.push(`${d}/${f}`);
      })
    );
    expect(offenders).toEqual([]);
  });
  it('실행기 저장 확인: 한쪽만 맞는 모양이면 고칠 곳을 알리고 막음, 잘못된 정규식은 예전 글', () => {
    const base = { driveId: 'd', adminFolderId: 'a', settingsFolderId: 's', admins: ['adm@school.kr'] };
    expect(taskConfigProblems(cleanTaskConfig({ ...base, studentPattern: '^s\\d+@' }))).toEqual([]);
    expect(taskConfigProblems(cleanTaskConfig({ ...base }))).toEqual([]);
    const bad = taskConfigProblems(cleanTaskConfig({ ...base, studentPattern: '(?i)^s\\d+@' }));
    expect(bad).toHaveLength(1);
    expect(bad[0]).toContain('학생 계정 주소 모양(studentPattern)');
    expect(bad[0]).toContain(STUDENT_PATTERN_FIX);
    expect(STUDENT_PATTERN_FIX).toContain('실행기 자동 작업.json');
    // 18회차: 깨진 정규식 글에도 고칠 곳(STUDENT_PATTERN_FIX)을 붙임(앞말은 그대로)
    expect(taskConfigProblems(cleanTaskConfig({ ...base, studentPattern: 'a)(b' }))).toEqual([`학생 계정 주소 모양이 올바른 정규식이 아닙니다. ${STUDENT_PATTERN_FIX}`]);
  });
  it('받은 모양이면 앱 판정과 실행기 Is-Student-Upn(runbook 글 그대로)이 같음', () => {
    const SCRIPT = graphRunbookScript();
    const upns = ['26_10101@school.kr', '10101@school.kr', 'S123@school.kr', 's9@school.kr', 'teacher@school.kr', 'st1234@school.kr', '2024teacher@school.kr', 'x12345@stu.school.kr'];
    for (const p of ['', '^s\\d+@', '^(?:st|s)\\d{4}@', '^[a-z]\\d+@stu\\.', '^(?<id>s\\d{3})@']) {
      expect(studentPatternProblem(p)).toBeUndefined();
      const ps = new PsMini()
        .load(psSlice(SCRIPT, 'function Low(', 'function Kst('))
        .load(psSlice(SCRIPT, '$NO_STUDENT_RE = ', 'function No-Student-Rule('))
        .set('cfg', { studentPattern: p });
      for (const u of upns) expect([p, u, isStudentUpn(u, p)]).toEqual([p, u, ps.call('Is-Student-Upn', u) === true]);
    }
  });
});

// ---------------------------------------------------------------- R16C-6 M365 관리 센터 막기

const D = 'school.kr';
const SCHOOL = ALWAYS_BLOCKED_TEAMS[0];
const MAILG = '44444444-4444-4444-8444-444444444444';
const cu = (id: string, upn: string): ICUser =>
  ({
    id,
    displayName: `이름${id}`,
    userPrincipalName: upn,
    accountEnabled: true,
    usageLocation: 'KR',
    assignedLicenses: [],
    licenseAssignmentStates: [],
    businessPhones: []
  }) as unknown as ICUser;
const cgroups: { [id: string]: ICGroup } = {
  [SCHOOL]: { id: SCHOOL, displayName: '학교 전체 팀', groupTypes: ['Unified'], mailEnabled: true, securityEnabled: false, resourceProvisioningOptions: ['Team'] } as ICGroup,
  // 학생 메일 그룹(Microsoft 365 그룹, 팀 아님): 학생도 그대로 넣음(사용자 결정)
  [MAILG]: { id: MAILG, displayName: '학생 메일 그룹', groupTypes: ['Unified'], mailEnabled: true, securityEnabled: false, resourceProvisioningOptions: [] } as ICGroup
};
const cctx = (): ICContext => ({ me: { id: 'me' }, groups: cgroups, members: {}, owners: {}, skus: [], roles: {} }) as unknown as ICContext;
const tasks = (extra: Partial<ICTasks>): ICTasks => ({ ...emptyTasks(), ...extra });
function cDeps(pattern?: string | Error): ICDeps & { log: string[] } {
  const log: string[] = [];
  let hist: ICHistory | undefined;
  return {
    log,
    me: { id: 'me', name: '관리자', mail: 'me@school.kr' },
    test: false,
    now: () => new Date('2026-12-16T01:00:00Z'),
    sleep: async () => undefined,
    loadHistory: async () => (hist ? JSON.parse(JSON.stringify(hist)) : undefined),
    saveHistory: async (h: ICHistory) => {
      hist = JSON.parse(JSON.stringify(h));
    },
    studentPattern:
      pattern === undefined
        ? undefined
        : async () => {
            if (pattern instanceof Error) throw pattern;
            return pattern;
          },
    call: async <T,>(m: string, p: string): Promise<T> => {
      log.push(`${m} ${p}`);
      if (m === 'GET') return {} as T;
      return undefined as unknown as T;
    }
  } as ICDeps & { log: string[] };
}

describe('R16C-6 M365 관리 센터: 학생을 넣을 수 없는 팀 막기도 실행기와 같은 학생 판정', () => {
  const pupil = cu('p1', `s123@${D}`); // studentPattern으로만 학생
  const teacher = cu('t1', `teacher@${D}`);
  it('studentPattern으로만 학생인 계정도 학교 전체 팀에 넣지 않음, 메일 그룹에는 그대로 넣음, 선생님은 그대로', async () => {
    const t = tasks({ groupAdd: [SCHOOL, MAILG] });
    const d = cDeps('^s\\d+@');
    const r = await applyCenterPlan(d, buildCenterPlan([pupil, teacher], t, cctx()), t, { summary: 's' });
    const row = r.run.rows.find((x) => x.userId === 'p1')!;
    const school = row.steps.find((s) => s.ref === SCHOOL)!;
    expect(school.result).toBe('fail');
    expect(school.error).toContain('학생을 넣을 수 없는');
    expect(row.steps.find((s) => s.ref === MAILG)!.result).toBe('ok');
    expect(d.log).toContain(`POST /groups/${MAILG}/members/$ref`);
    expect(d.log.filter((x) => x === `POST /groups/${SCHOOL}/members/$ref`)).toHaveLength(1); // 선생님만
  });
  it('앱 모양 학생도 메일 그룹(팀 아닌 Microsoft 365 그룹)에는 그대로 넣음(studentPattern이 있어도)', async () => {
    const t = tasks({ groupAdd: [MAILG] });
    const d = cDeps('^s\\d+@');
    const real = cu('s1', `26_10101@${D}`);
    const r = await applyCenterPlan(d, buildCenterPlan([real, pupil], t, cctx()), t, { summary: 's' });
    expect(r.run.rows.map((x) => x.steps[0].result)).toEqual(['ok', 'ok']);
    expect(d.log.filter((x) => x === `POST /groups/${MAILG}/members/$ref`)).toHaveLength(2);
  });
  it('studentPattern이 없거나 못 읽거나 거절한 모양이면 앱 모양만(앱 모양 학생은 늘 막음)', async () => {
    for (const pat of [undefined, new Error('읽기 실패'), '(?i)^s\\d+@']) {
      const t = tasks({ groupAdd: [SCHOOL] });
      const d = cDeps(pat);
      const real = cu('s1', `26_10101@${D}`);
      const r = await applyCenterPlan(d, buildCenterPlan([pupil, real], t, cctx()), t, { summary: 's' });
      // 앱 모양 학생은 미리 보기에서 막혀 실행 줄이 없거나, 있으면 실패. 넣은 것은 p1 하나
      const s1 = r.run.rows.find((x) => x.userId === 's1');
      if (s1) expect(s1.steps[0].result).toBe('fail');
      expect(r.run.rows.find((x) => x.userId === 'p1')!.steps[0].result).toBe('ok');
      expect(d.log.filter((x) => x === `POST /groups/${SCHOOL}/members/$ref`)).toHaveLength(1);
    }
  });
  it('되돌리기: studentPattern으로만 학생인 계정도 학교 전체 팀에 다시 넣지 않음', async () => {
    const t = tasks({ groupRemove: [SCHOOL] });
    const d = cDeps('^s\\d+@');
    const ctx = { ...cctx(), members: { [SCHOOL]: ['p1', 't1'] } } as unknown as ICContext;
    const r = await applyCenterPlan(d, buildCenterPlan([pupil, teacher], t, ctx), t, { summary: 's' });
    d.log.length = 0;
    const rb = await rollbackCenterRun(d, r.run.at);
    expect(d.log.filter((x) => x === `POST /groups/${SCHOOL}/members/$ref`)).toHaveLength(1); // 선생님만
    const step = rb.run.rows.find((x) => x.userId === 'p1')!.steps[0];
    expect(step.undo).toBe('none');
    expect(step.undoNote).toContain('다시 넣지 않음');
  });
  it('관리 센터 화면이 실행기 설정의 studentPattern을 넘김', () => {
    const v = read('components/M365CenterView.tsx');
    expect(v).toContain('studentPattern: () => readJson<ITaskConfig>(graph, loc, TASK_FILE)');
  });
});
