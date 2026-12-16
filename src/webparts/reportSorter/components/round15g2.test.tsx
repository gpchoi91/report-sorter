/**
 * @jest-environment jsdom
 */
/**
 * 15회차 g2 시험(팀 권한·분반·관리 칸). 가짜 Graph·가짜 MSAL 창만 쓰고 실제 팀즈·Graph·학교 시스템에는 보내지 않는다. 계정·팀 id·이름은 지어낸 값.
 *  R15U-1  팀 넣기 창에서 팝업 차단도 묶음 오류(해요체 글·창 안 '권한 확인 다시'), 넣는 도중 끊겨도 넣은 수를 잃지 않음
 *  R15U-2  팀을 고른 뒤 구성원 읽기가 잠시 실패하면 '다시 읽기'
 *  R15U-3  다시 하기 뒤 포커스, 복사 단추는 오류 막대 밖·오류가 바뀌면 새로
 *  R15U-6  '괄호가 달라' 글의 과/와
 *  R15U-7  점검 표 '❔ 확인하지 못함' 할 일, Entra 경로 한 번, 따옴표 한 가지
 *  R15U-11 안내 글·관리자용 글·잠긴 칸 흐리게·이름 목록 10개까지
 *  R15F-4  '학생을 넣을 수 없는 팀' 칸이 Teams 관리 센터 주소를 받음
 *  R15C-8  Error 하위 클래스 setPrototypeOf(instanceof 함정)
 */
import * as React from 'react';
import * as fs from 'fs';
import * as path from 'path';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { createTheme } from '@fluentui/react';
import { TeamAddButton } from './CourseTeamTools';
import { courseDenyText } from './LookupView';
import { AdminScopeTable } from './AdminScopeTable';
import { teamIdError, teamIdFromText } from './AdminNoStudentTeams';
import { lockedFieldStyles } from './MyClassView';
import { notRemovedText } from './ClassChangeView';
import { notRemovedGroups } from '../services/remindQueue';
import { CHANNEL_SCOPES } from '../services/enrollment';
import { GraphError } from '../services/graph';
import { entraAppWhere } from '../services/env';
import { ConsentGate, IConsentRules, getTokenWithConsent, teamMemberConsentRules } from '../services/scopeConsent';
import {
  ArchivedTeamError,
  INTERRUPT_REASON,
  NotClassTeamError,
  TEAM_ADMIN_COPY_LABEL,
  TEAM_CONSENT_RETRY_LABEL,
  TEAM_MEMBER_SCOPES,
  TEAM_REREAD_LABEL,
  TeamReadError,
  addTeamMembers,
  isConsentInterrupt,
  isTeamPermError,
  teamAdminRequest,
  teamAdminText,
  teamDeclinedText,
  teamErrorActions,
  teamErrorText,
  teamPickError,
  teamPickErrorText,
  teamPopupBlockedText,
  teamStoppedText
} from '../services/teamMembers';
import { IMyName, cellPermission, denyMessage, gwaWa } from '../services/names';
import { PsError } from '../services/psMiniRun';
import { setNoStudentReader } from '../services/noStudentGroups';

const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;
const ROOT = path.join(__dirname, '../../../..');
const SRC = path.join(ROOT, 'src/webparts/reportSorter');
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
const flush = async (): Promise<void> => {
  for (let i = 0; i < 6; i++)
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
  delete (navigator as unknown as { clipboard?: unknown }).clipboard;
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
const T2 = '22222222-2222-4222-8222-222222222222';
const TENANT = '33333333-3333-4333-8333-333333333333';

// ---------------------------------------------------------------- 가짜 MSAL 창

const channelRules: IConsentRules = { admin: () => 'CH-ADMIN', stopped: () => 'CH-STOPPED', declined: 'CH-DECLINED', notice: 'CH-NOTICE', declineStops: 2 };
const newGate = (inTeams = false): ConsentGate => new ConsentGate({ channel: channelRules, teamMember: teamMemberConsentRules(inTeams) });
const cancelled = (): unknown => Object.assign(new Error('User cancelled the flow.'), { errorCode: 'user_cancelled' });
const blockedPopup = (): unknown => Object.assign(new Error('Error opening popup window.'), { errorCode: 'popup_window_error' });
/** popupErrs: 창을 띄울 때마다 차례로 던질 오류(undefined면 받음) */
function msal(gate: ConsentGate, popupErrs: (undefined | (() => unknown))[]): { ask: (s: readonly string[]) => Promise<string>; popups: number[] } {
  const popups: number[] = [];
  const ask = (scopes: readonly string[]): Promise<string> =>
    getTokenWithConsent(scopes, {
      gate,
      channelScopes: CHANNEL_SCOPES,
      silent: async () => {
        throw Object.assign(new Error('interaction_required'), { errorCode: 'interaction_required' });
      },
      popup: async () => {
        const f = popupErrs[popups.length];
        popups.push(1);
        if (f) throw f();
        return 'token';
      },
      notify: () => undefined,
      popupBlockedText: 'POPUP-BLOCKED',
      scopeDeclinedText: 'SCOPE-DECLINED',
      authError: (e) => Object.assign(new Error('AUTH'), { cause: e })
    });
  return { ask, popups };
}
const caught = async (p: Promise<unknown>): Promise<Error & { consentGroup?: string; consentKind?: string }> => {
  try {
    await p;
  } catch (e) {
    return e as Error & { consentGroup?: string; consentKind?: string };
  }
  throw new Error('오류가 나야 함');
};

/** memberFails: 팀 구성원 읽기(GET /teams/{id}/members)에서 차례로 던질 오류 */
function fakeGraph(ask: (s: string[]) => Promise<string>, o: { memberFails?: (() => unknown)[] } = {}): { call: jest.Mock; askScopes: jest.Mock } {
  const askScopes = jest.fn((s: string[]) => ask(s).then(() => undefined));
  let memberReads = 0;
  const call = jest.fn(async (method: string, p: string, b?: unknown): Promise<unknown> => {
    if (p.indexOf('/me/joinedTeams') === 0) return { value: [{ id: T1, displayName: '수업 팀 1' }] };
    if (p.indexOf('/me/ownedObjects') === 0) return { value: [{ id: T1 }] };
    if (/^\/teams\/[^/?]+\?\$select=id,displayName,specialization,isArchived$/.test(p)) return { id: T1, specialization: 'educationClass' };
    if (method === 'GET' && /^\/teams\/[^/]+\/members$/.test(p)) {
      const f = o.memberFails && o.memberFails[memberReads++];
      if (f) throw f();
      return { value: [] };
    }
    if (method === 'POST') return { value: (b as { values: unknown[] }).values.map(() => ({ userId: 'u', error: null })) };
    throw new Error(`예상하지 못한 요청 ${method} ${p}`);
  });
  return { call, askScopes };
}
const openTeamAdd = async (g: { call: jest.Mock; askScopes: jest.Mock }): Promise<void> => {
  await mount(<TeamAddButton graph={g as never} emails={[mail(1)]} myId="me" title="물리 (2-3)" blocked={[]} feature="lookup" />);
  await click(btn('팀에 구성원 넣기')!);
};
const pickFirstTeam = async (): Promise<void> => {
  const dd = document.body.querySelector('.ms-Dropdown') as HTMLElement;
  await act(async () => {
    dd.click();
  });
  await click(document.body.querySelector('[role="option"]') as HTMLElement);
};

// ---------------------------------------------------------------- R15U-1 팝업 차단

describe('R15U-1 팀 넣기 창의 팝업 차단', () => {
  it("팀 넣기 묶음: 묶음·종류 'blocked'를 붙이고 해요체 브라우저 판 글, 멈춤으로 세지 않음", async () => {
    const gate = newGate();
    const m = msal(gate, [blockedPopup, cancelled]);
    const e = await caught(m.ask(TEAM_MEMBER_SCOPES));
    expect(e.consentGroup).toBe('teamMember');
    expect(e.consentKind).toBe('blocked');
    expect(e.message).toBe(teamPopupBlockedText(false));
    expect(gate.stopOf('teamMember')).toBeUndefined();
    // 팝업을 허용한 뒤 다시 → 창이 뜨고, 그때 닫아도 '처음 닫음'(차단이 닫기로 세지 않음)
    const second = await caught(m.ask(TEAM_MEMBER_SCOPES));
    expect(second.consentKind).toBe('declined');
    expect(m.popups).toHaveLength(2);
  });
  it('글: 해요체, 창 안 단추 이름, 같은 단추·Teams 표기 없음. 팀즈 판은 팝업 이야기 없이', () => {
    const web = teamPopupBlockedText(false);
    const teams = teamPopupBlockedText(true);
    for (const t of [web, teams]) {
      expect(t).toContain(`아래 '${TEAM_CONSENT_RETRY_LABEL}'`);
      expect(t).not.toContain('같은 단추');
      expect(t).not.toMatch(/니다[.)]/);
      expect(t).not.toContain('Teams');
    }
    expect(web).toContain('팝업을 허용한 뒤');
    expect(teams).toContain('팀즈가 권한 확인 창을 띄우지 못했어요');
    expect(teams).not.toContain('팝업');
    expect(teamMemberConsentRules(true).blocked).toBe(teams);
    expect(teamMemberConsentRules(false).blocked).toBe(web);
  });
  it('채널 묶음·그 밖 권한의 팝업 차단은 예전 그대로(묶음 없이 부르는 쪽 글)', async () => {
    const e = await caught(msal(newGate(), [blockedPopup]).ask(CHANNEL_SCOPES));
    expect(e.message).toBe('POPUP-BLOCKED');
    expect(e.consentGroup).toBeUndefined();
    expect(e.consentKind).toBeUndefined();
  });
  it("단추: '권한 확인 다시'만(복사 없음), 권한 문제로 보지 않음, 글은 그대로", async () => {
    const e = await caught(msal(newGate(), [blockedPopup]).ask(TEAM_MEMBER_SCOPES));
    expect(teamErrorActions(e)).toEqual({ retry: true, copy: false });
    expect(teamErrorText(e)).toBe(teamPopupBlockedText(false));
    expect(isTeamPermError(e)).toBe(false);
    expect(isConsentInterrupt(e)).toBe(true);
    expect(teamPickError(e)).toEqual({ text: teamPopupBlockedText(false), actions: { retry: true, copy: false, reread: false } });
  });
  it("창: 팝업이 막히면 해요체 글과 '권한 확인 다시', 누르면 창을 다시 띄우고 팀 목록", async () => {
    const m = msal(newGate(), [blockedPopup]);
    await openTeamAdd(fakeGraph(m.ask));
    expect(body()).toContain(teamPopupBlockedText(false));
    expect(btn(TEAM_ADMIN_COPY_LABEL)).toBeUndefined();
    await click(btn(TEAM_CONSENT_RETRY_LABEL)!);
    expect(m.popups).toHaveLength(2);
    expect(body()).not.toContain(teamPopupBlockedText(false));
    expect(document.body.querySelector('.ms-Dropdown')).toBeTruthy();
  });
  it('넣는 도중 권한 확인이 끊기면: 아무것도 안 했으면 그 오류 그대로, 몇 명 넣은 뒤면 남은 학생을 실패로(넣은 수를 잃지 않음, 권한 없음으로 세지 않음)', async () => {
    const blocked = (): unknown => Object.assign(new Error(teamPopupBlockedText(false)), { consentGroup: 'teamMember', consentKind: 'blocked', plain: true });
    const graphFor = (posts: (undefined | (() => unknown))[]): { call: jest.Mock } => {
      let n = 0;
      return {
        call: jest.fn(async (method: string, p: string, b?: unknown): Promise<unknown> => {
          if (method === 'GET') return { id: T1, specialization: 'educationClass' };
          const f = posts[n++];
          if (f) throw f();
          return p.endsWith('/members/add') ? { value: (b as { values: unknown[] }).values.map(() => ({ userId: 'u', error: null })) } : {};
        })
      };
    };
    setNoStudentReader(async () => ({ noStudentTeams: [] }));
    const many = Array.from({ length: 25 }, (_, i) => mail(i + 1));
    await expect(addTeamMembers(graphFor([blocked]) as never, T1, many, [])).rejects.toMatchObject({ consentKind: 'blocked' });
    const r = await addTeamMembers(graphFor([undefined, blocked]) as never, T1, many, []);
    expect(r.ok).toBe(20);
    expect(r.stopped).toBe(false);
    expect(r.failed).toHaveLength(5);
    expect(r.failed.every((f) => f.why === INTERRUPT_REASON)).toBe(true);
    // 연결 끊김도 같음
    const net = (): unknown => Object.assign(new Error('x'), { consentNetwork: true, consentKind: 'network' });
    const r2 = await addTeamMembers(graphFor([undefined, net]) as never, T1, many, []);
    expect(r2.failed.map((f) => f.why)).toEqual(Array(5).fill(INTERRUPT_REASON));
  });
});

// ---------------------------------------------------------------- R15U-2 다시 읽기

describe("R15U-2 고른 팀 구성원 읽기가 실패하면 '다시 읽기'", () => {
  it('잠시 오류: 해요체 짧은 글(합니다체 문장을 겹치지 않음)과 다시 읽기, 권한 문제는 예전 글·단추', () => {
    const e502 = new GraphError(502, 'Bad Gateway');
    const v = teamPickError(e502);
    expect(v.actions).toEqual({ retry: false, copy: false, reread: true });
    expect(v.text).toBe(`팀 구성원을 읽지 못했어요. 잠시 뒤 아래 '${TEAM_REREAD_LABEL}'를 눌러 주세요. (오류 502)`);
    expect(teamPickErrorText(new GraphError(429, 'x'))).toContain('1~2분 뒤');
    expect(teamPickErrorText(new GraphError(0, 'timeout', 'timeout'))).toContain('(연결이 끊겼거나 응답이 늦음)');
    for (const t of [v.text, teamPickErrorText(new GraphError(429, 'x')), teamPickErrorText(new GraphError(0, 'x', 'timeout'))]) {
      expect(t).not.toMatch(/니다[.)]/);
      expect(t).not.toContain('))');
    }
    const forbidden = teamPickError(new GraphError(403, 'Forbidden'));
    expect(forbidden.text).toBe(teamAdminText());
    expect(forbidden.actions).toEqual({ retry: false, copy: true, reread: false });
  });
  it('창: 처음 읽기가 502로 실패하면 다시 읽기, 누르면 같은 팀을 다시 읽어 계획 줄이 나옴', async () => {
    const g = fakeGraph(msal(newGate(), []).ask, { memberFails: [() => new GraphError(502, 'Bad Gateway')] });
    await openTeamAdd(g);
    await pickFirstTeam();
    expect(body()).toContain('팀 구성원을 읽지 못했어요');
    expect(btn(TEAM_CONSENT_RETRY_LABEL)).toBeUndefined();
    await click(btn(TEAM_REREAD_LABEL)!);
    expect(body()).not.toContain('팀 구성원을 읽지 못했어요');
    expect((document.body.querySelector('[data-plan-line]') as HTMLElement).textContent).toContain('1명 중 1명 새로 넣음');
    expect(btn('1명 넣기')!.disabled).toBe(false);
    const memberGets = g.call.mock.calls.filter((c) => c[0] === 'GET' && /\/members$/.test(String(c[1])));
    expect(memberGets).toHaveLength(2);
  });
});

// ---------------------------------------------------------------- R15U-3 포커스·복사 알림

describe('R15U-3 다시 하기 뒤 포커스, 복사 알림 자리', () => {
  it("'권한 확인 다시'를 누르고 팀 목록이 나오면 포커스가 body로 빠지지 않고 팀 고르기 칸으로", async () => {
    const m = msal(newGate(), [cancelled]);
    await openTeamAdd(fakeGraph(m.ask));
    await click(btn(TEAM_CONSENT_RETRY_LABEL)!);
    const dd = document.body.querySelector('.ms-Dropdown') as HTMLElement;
    expect(document.activeElement).not.toBe(document.body);
    expect(dd.contains(document.activeElement)).toBe(true);
  });
  it('다시 눌러 또 닫으면 새 오류 막대의 첫 단추(관리자에게 보낼 글 복사)로', async () => {
    const m = msal(newGate(), [cancelled, cancelled]);
    await openTeamAdd(fakeGraph(m.ask));
    await click(btn(TEAM_CONSENT_RETRY_LABEL)!);
    expect(body()).toContain(teamStoppedText());
    expect(document.activeElement).toBe(btn(TEAM_ADMIN_COPY_LABEL));
  });
  it("'다시 읽기' 뒤에도 포커스를 잃지 않음", async () => {
    await openTeamAdd(fakeGraph(msal(newGate(), []).ask, { memberFails: [() => new GraphError(503, 'x')] }));
    await pickFirstTeam();
    await click(btn(TEAM_REREAD_LABEL)!);
    expect(document.activeElement).not.toBe(document.body);
  });
  it('복사 단추와 결과 알림은 오류 막대(role=alert) 밖, 오류가 바뀌면 앞 복사 결과가 지워짐', async () => {
    Object.defineProperty(navigator, 'clipboard', { value: { writeText: async () => undefined }, configurable: true });
    const m = msal(newGate(), [cancelled, cancelled]);
    await openTeamAdd(fakeGraph(m.ask));
    expect(body()).toContain(teamDeclinedText());
    expect(document.body.querySelector('[role="alert"] [data-admin-request]')).toBeNull();
    expect(document.body.querySelector('[data-err-box] [data-admin-request]')).toBeTruthy();
    await click(btn(TEAM_ADMIN_COPY_LABEL)!);
    const status = (): string => (document.body.querySelector('[data-admin-request] [role="status"]') as HTMLElement).textContent || '';
    expect(status()).toBe('복사했어요. 관리자에게 보내 주세요.');
    await click(btn(TEAM_CONSENT_RETRY_LABEL)!);
    expect(body()).toContain(teamStoppedText());
    expect(status()).toBe('');
  });
  it('소스: 결과 막대의 복사 단추도 막대 밖', () => {
    const src = readRoot('src/webparts/reportSorter/components/CourseTeamTools.tsx');
    expect(src).toContain('<AdminRequestCopy key={err} />');
    expect(src).toContain('<AdminRequestCopy key="result" />');
  });
});

// ---------------------------------------------------------------- R15U-6 과/와

const meName = (o: Partial<IMyName> = {}): IMyName => ({ name: '가선생', base: '가선생', unknown: false, homonyms: [], ...o });

describe('R15U-6 괄호 이름 뒤 과/와', () => {
  it('괄호 앞 이름 끝 받침으로 정함', () => {
    expect(gwaWa('박민준(물리)')).toBe('과');
    expect(gwaWa('김영수(물리)')).toBe('와');
    expect(gwaWa('가선생님(물리)')).toBe('과');
    expect(gwaWa('이하나（화학）')).toBe('와');
    expect(gwaWa('Kim(물리)')).toBe('와');
  });
  it('분반 명단 열지 않음 글과 담당자·담임 글이 함께 따름', () => {
    const p = cellPermission('박민준(화학)', meName({ name: '박민준', base: '박민준', confirmed: ['박민준(물리)'], homonyms: ['박민준'] }));
    expect(p.why).toBe('paren');
    expect(courseDenyText(p)).toContain('‘박민준(화학)’과 내 계정에');
    const q = cellPermission('김영수(화학)', meName({ name: '김영수', base: '김영수', confirmed: ['김영수(물리)'], homonyms: ['김영수'] }));
    expect(courseDenyText(q)).toContain('‘김영수(화학)’와 내 계정에');
    expect(denyMessage(p, '박민준(화학)', 'manager')).toContain("'박민준(화학)'과 내 계정에");
    expect(denyMessage(q, '김영수(화학)', 'homeroom')).toContain("'김영수(화학)'와 내 계정에");
  });
});

// ---------------------------------------------------------------- R15U-7 점검 표

describe("R15U-7 점검 표 '❔ 확인하지 못함'·Entra 경로 한 번", () => {
  const draw = async (team: () => Promise<string[]>): Promise<void> => {
    const grantedScopes = jest.fn(async (s?: string[]) => {
      if (s && s.some((x) => /TeamMember\.ReadWrite\.All$/.test(x))) return team();
      return s ? [] : ['User.Read', 'Team.ReadBasic.All'];
    });
    await mount(<AdminScopeTable graph={{ grantedScopes, canAskScopes: true } as never} />);
    await flush();
  };
  it('추가 로그인 까닭이면 관리 화면을 다시 여는 대신 창을 띄우는 길(앱 다시 열어 로그인·팀에 구성원 넣기 창)', async () => {
    await draw(async () => {
      throw Object.assign(new Error('AADSTS50076'), { errorCode: 'interaction_required' });
    });
    const cell = document.body.querySelector('[data-admin-unknown]') as HTMLElement;
    expect(cell.textContent).toContain('❔ 확인하지 못함');
    // 16회차 R16U-6: 할 일은 칸 안이 아니라 표 아래 문단에 한 번
    const todo = document.body.querySelector('[data-admin-unknown-note]') as HTMLElement;
    expect(todo.textContent).toContain('앱을 닫았다 다시 열어 로그인');
    expect(todo.textContent).toContain('‘팀에 구성원 넣기’ 창을 한 번 연 뒤');
    expect(todo.textContent).toContain('Entra ‘상태’ 칸');
    expect(body()).not.toContain('관리 화면을 다시 열어');
  });
  it('Entra 경로는 화면에 한 번, 따옴표는 ‘ ’ 한 가지, 두 문단을 하나로', async () => {
    await draw(async () => ['TeamMember.ReadWrite.All']);
    const where = entraAppWhere();
    expect(body().split(where).length - 1).toBe(1);
    const note = document.body.querySelector('[data-entra-status]') as HTMLElement;
    expect(note.textContent).toContain('❌ 없음이나 ⚠️ 관리자 동의 없음이 있으면 여기서 위임 권한을 추가하고');
    expect(note.textContent).toContain('같은 화면 ‘상태’ 칸이 ‘…에 대해 부여됨’');
    expect(note.textContent).toContain('지금 로그인한 계정');
    expect(note.textContent).not.toMatch(/'상태'|'관리자 동의 허용'/);
  });
});

// ---------------------------------------------------------------- R15U-11 작은 것들

describe('R15U-11 글·모양 작은 것들', () => {
  it("안내서: '그 창 안의' 대신 '팀에 구성원 넣기' 창 안, 다시 읽기도 안내", () => {
    const guides = readRoot('src/webparts/reportSorter/services/guides.ts');
    expect(guides).toContain('‘팀에 구성원 넣기’ 창 안의 **권한 확인 다시**');
    expect(guides).not.toContain('그 창 안의 **권한 확인 다시**');
    expect(guides).toContain(`**${TEAM_REREAD_LABEL}**`);
  });
  it("관리자에게 보낼 글: '앱의 권한 확인 창이 두 권한을 함께'", () => {
    expect(teamAdminRequest()).toContain('앱의 권한 확인 창이 두 권한을 함께 받으므로');
  });
  it('학생을 못 찾아 잠긴 칸은 테마 회색(고정 색 없음), 전화 칸 placeholder는 감춤', () => {
    const theme = createTheme({});
    const st = lockedFieldStyles({ theme } as never) as { fieldGroup: { background: string; borderColor: string }; field: { color: string } };
    expect(st.fieldGroup.background).toBe(theme.semanticColors.disabledBackground);
    expect(st.fieldGroup.borderColor).toBe(theme.semanticColors.disabledBorder);
    expect(st.field.color).toBe(theme.semanticColors.disabledText);
    const src = readRoot('src/webparts/reportSorter/components/MyClassView.tsx');
    expect(src.split("placeholder={locked ? undefined : '010-0000-0000'}").length - 1).toBe(2);
    expect(src.split('styles={locked ? lockedFieldStyles : undefined}').length - 1).toBe(3);
    expect(src).toContain('styles={props.gone ? lockedFieldStyles : undefined}');
    expect(src).toContain('styles={props.gone ? (p) => ({ ...lockedFieldStyles(p), root: { width: 160 } }) : { root: { width: 160 } }}');
  });
  it("이름 목록은 10개까지 + ' 외 n건'(수업 변경 지우지 못한 알림, 시험 감독 경고, 예약된 당일 알림 지우기)", () => {
    // 합칠 때(15회차): g1이 notRemovedText를 까닭별(INotRemoved)로 바꿔, 이름 줄이기는 두 화면이 함께 쓰는 notRemovedGroups에 둠
    const names = Array.from({ length: 15 }, (_, i) => `교사${i + 1}`);
    const t = notRemovedText(names.map((who) => ({ who, why: 'changed' as const })));
    expect(t).toContain('15건');
    // 16회차(R16U-5): 이름 뒤 까닭은 ' · 그사이 바뀜'으로, 확인 못 한 까닭은 묶음 앞에 한 번만
    expect(t).toContain('교사10 · 그사이 바뀜 외 5건');
    expect(t).not.toContain('교사11');
    const u = notRemovedGroups(names.map((who) => ({ who, why: 'unread' as const, err: '연결이 끊겼습니다.' })));
    expect(u.unread).toBe(15);
    expect(u.unreadNames).toBe(`${names.slice(0, 10).join(', ')} 외 5건`);
    expect(u.unreadCause).toBe('연결이 끊겼습니다');
    // 17회차(R17C-3): 감독 확인 뒤 일은 services/examRun.ts로 옮김
    const exam = readRoot('src/webparts/reportSorter/services/examRun.ts');
    for (const v of ['sentOld', 'notRemoved', 'unreadOld', 'busyOld']) expect(exam).toContain(`allNames(${v}, '건', NAME_MAX)`);
    expect(exam).toContain("allNames(busyNames, '곳', NAME_MAX)");
    expect(exam).toContain('export const NAME_MAX = 10;');
    expect(readRoot('src/webparts/reportSorter/components/RemindQueueView.tsx')).toContain('const g = notRemovedGroups(failed);');
    expect(readRoot('src/webparts/reportSorter/services/remindQueue.ts')).toContain("allNames(unread.map((x) => x.who), '건', max)");
  });
});

// ---------------------------------------------------------------- R15F-4 관리 센터 주소

describe('R15F-4 학생을 넣을 수 없는 팀 칸: Teams 관리 센터 주소', () => {
  it('관리 센터 팀 주소를 통째로 붙이면 끝의 팀 id', () => {
    expect(teamIdFromText(`https://admin.teams.microsoft.com/teams/manage/${T1}`)).toBe(T1);
    expect(teamIdFromText(`https://admin.teams.microsoft.com/teams/manage/${T1}/members`)).toBe(T1);
    expect(teamIdFromText(`  https://admin.teams.microsoft.com/teams/manage/${T1.toUpperCase()}  `)).toBe(T1.toUpperCase());
    expect(teamIdError(teamIdFromText(`https://admin.teams.microsoft.com/teams/manage/${T1}`), true)).toBeUndefined();
  });
  it('팀 링크(groupId=)는 예전 그대로, tenantId= 값은 팀 id로 쓰지 않음, id가 둘이면 고르지 않음', () => {
    expect(teamIdFromText(`https://teams.microsoft.com/l/team/19%3Ax/conversations?groupId=${T1}&tenantId=${TENANT}`)).toBe(T1);
    expect(teamIdFromText(`https://teams.microsoft.com/l/team/x?tenantId=${TENANT}`)).toBe(`https://teams.microsoft.com/l/team/x?tenantId=${TENANT}`);
    expect(teamIdFromText(`https://x/?tenantId=${TENANT}&id=${T2}`)).toBe(T2);
    const two = `https://x/${T1}/y/${T2}`;
    expect(teamIdFromText(two)).toBe(two);
    expect(teamIdError(two, true)).toContain('Teams 관리 센터의 팀 주소');
    // 같은 id가 두 번이면 하나로 봄
    expect(teamIdFromText(`https://x/${T1}?back=${T1}`)).toBe(T1);
    expect(teamIdFromText(`  ${T2}  `)).toBe(T2);
  });
  it('관리 화면 안내에도 관리 센터 주소', () => {
    expect(readRoot('src/webparts/reportSorter/components/AdminNoStudentTeams.tsx')).toContain('Teams 관리 센터 › 팀 › 팀 관리에서 그 팀을 연 주소를 통째로 붙여 넣어도 됩니다');
  });
});

// ---------------------------------------------------------------- R15C-8 instanceof

describe('R15C-8 Error 하위 클래스 instanceof(es5)', () => {
  it('팀 넣기 오류 셋과 PsError: instanceof가 맞고 표시도 있음', () => {
    const a = new NotClassTeamError();
    const b = new ArchivedTeamError();
    const c = new TeamReadError(new GraphError(502, 'x'));
    expect(a).toBeInstanceOf(NotClassTeamError);
    expect(b).toBeInstanceOf(ArchivedTeamError);
    expect(c).toBeInstanceOf(TeamReadError);
    expect(a).toBeInstanceOf(Error);
    expect(new PsError('x')).toBeInstanceOf(PsError);
    expect(new PsError('x').message).toBe('x');
    // 글·단추는 표시로 판정해 웹(ES2020)과 시험(es5)이 같은 갈래
    expect(teamErrorText(c)).toBe(c.message);
    expect(teamErrorText(b)).toBe(b.message);
    expect(teamErrorText({ message: '수업 팀 아님', notClassTeam: true })).toBe('수업 팀 아님');
    expect(teamErrorText({ message: '잠시 못 읽음', teamRead: true })).toBe('잠시 못 읽음');
    expect(teamErrorActions(c)).toEqual({ retry: false, copy: false });
  });
  it('src·web의 모든 Error 하위 클래스가 setPrototypeOf로 프로토타입을 바로잡음(새로 만든 클래스도 이 시험이 잡음)', () => {
    const files: string[] = [];
    const walk = (dir: string): void => {
      for (const f of fs.readdirSync(dir)) {
        const p = path.join(dir, f);
        if (fs.statSync(p).isDirectory()) {
          if (f !== 'node_modules' && f !== 'lib' && f !== 'lib-commonjs') walk(p);
        } else if (/\.tsx?$/.test(f) && !/\.test\.tsx?$/.test(f)) files.push(p);
      }
    };
    walk(SRC);
    walk(path.join(ROOT, 'web'));
    const missing: string[] = [];
    let seen = 0;
    for (const f of files) {
      const s = fs.readFileSync(f, 'utf8');
      const re = /class (\w+) extends (\w*Error)\b/g;
      let m: RegExpExecArray | null;
      while ((m = re.exec(s))) {
        seen++;
        if (s.indexOf(`Object.setPrototypeOf(this, ${m[1]}.prototype)`) < 0) missing.push(`${path.relative(ROOT, f)} ${m[1]}`);
      }
    }
    expect(seen).toBeGreaterThan(15);
    expect(missing).toEqual([]);
  });
  it('팀 넣기 쪽에 instanceof 판정이 남지 않음', () => {
    expect(readRoot('src/webparts/reportSorter/services/teamMembers.ts')).not.toMatch(/instanceof (TeamReadError|NotClassTeamError|ArchivedTeamError)/);
    expect(readRoot('src/webparts/reportSorter/components/CourseTeamTools.tsx')).not.toMatch(/\binstanceof \w/);
  });
});
