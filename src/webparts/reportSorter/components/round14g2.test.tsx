/**
 * @jest-environment jsdom
 */
/**
 * 14회차 g2 시험(팀 권한·동의·분반). 가짜 Graph·가짜 MSAL 창만 쓰고 실제 팀즈·Graph·학교 시스템에는 보내지 않는다. 계정·팀 id는 지어낸 값.
 *  R14U-1·R14C-8  점검 표 '✅ 이 계정에 있음', 동의 아닌 실패는 '확인하지 못함', 표 아래 Entra '상태' 칸 확인 한 줄
 *  R14U-2  팀 넣기 창 글: 짧게(해요체), 관리자용 경로는 '관리자에게 보낼 글 복사', Team.ReadBasic.All 설명 바로, 두 번 닫아 멈춤 글 따로, 화면 위 막대 둘(브라우저·팀즈)
 *  R14U-5  처음 닫은 뒤 창 안 '권한 확인 다시'
 *  R14U-4·R14C-7  분반 명단 '열지 않음' 글을 까닭별로
 *  R14C-4  학생을 못 찾은 창의 글 칸은 readOnly(복사 가능)
 *  R14U-8  aria-label에 보이는 글, 오류 화면 복사 결과 알림·주소만 고르기
 *  R14U-7  yearChecklist 'All(…)을', 결과 줄 괄호, 보관한 팀 안내
 */
import * as React from 'react';
import * as fs from 'fs';
import * as path from 'path';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { AdminRequestCopy, TeamAddButton } from './CourseTeamTools';
import { COURSE_ACCOUNTS_FAILED_DENY_MSG, COURSE_HOMONYM_DENY_MSG, COURSE_NOT_MINE_MSG, CourseDetail, courseDenyText } from './LookupView';
import { AdminScopeTable } from './AdminScopeTable';
import { CHANNEL_SCOPES } from '../services/enrollment';
import { Graph, silentScopes } from '../services/graph';
import { entraAppWhere } from '../services/env';
import { ConsentGate, IConsentRules, getTokenWithConsent, teamMemberConsentRules } from '../services/scopeConsent';
import {
  ArchivedTeamError,
  TEAM_ADMIN_COPY_LABEL,
  TEAM_CONSENT_NETWORK_TEXT,
  TEAM_CONSENT_NOTICE,
  TEAM_CONSENT_NOTICE_TEAMS,
  TEAM_CONSENT_RETRY_LABEL,
  TEAM_MEMBER_PERMS,
  TEAM_MEMBER_SCOPES,
  resultLine,
  teamAdminRequest,
  teamAdminText,
  teamConsentText,
  teamDeclinedText,
  teamErrorActions,
  teamErrorText,
  teamStoppedText
} from '../services/teamMembers';
import { ADMIN_CONSENT_SCOPES } from '../services/version';
import { ACCOUNTS_LOADING_MSG, IMyName, cellPermission } from '../services/names';
import { TEAM_CONSENT_NOTE, TEAM_CONSENT_RETRY_NOTE } from '../services/yearChecklist';
import { setNoStudentReader } from '../services/noStudentGroups';
import { ICourse, ITTStudent } from '../services/timetable';

const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;
const ROOT = path.join(__dirname, '../../../..');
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
    el.click();
  });
  await flush();
};
const mail = (n: number): string => `26_${String(10100 + n)}@school.example`;
const T1 = '11111111-1111-4111-8111-111111111111';

// ---------------------------------------------------------------- 가짜 MSAL 창

const channelRules: IConsentRules = { admin: () => 'CH-ADMIN', stopped: () => 'CH-STOPPED', declined: 'CH-DECLINED', notice: 'CH-NOTICE', declineStops: 2 };
const newGate = (): ConsentGate => new ConsentGate({ channel: channelRules, teamMember: teamMemberConsentRules() });
const cancelled = (): unknown => Object.assign(new Error('User cancelled the flow.'), { errorCode: 'user_cancelled' });
const needAdmin = (): unknown => Object.assign(new Error('AADSTS90094: The grant requires admin permission.'), { errorCode: 'consent_required' });
/** popupErrs: 창을 띄울 때마다 차례로 던질 오류(undefined면 받음) */
function msal(gate: ConsentGate, popupErrs: (undefined | (() => unknown))[], silentErr?: () => unknown): { ask: (s: string[]) => Promise<string>; popups: number[] } {
  const popups: number[] = [];
  const ask = (scopes: string[]): Promise<string> =>
    getTokenWithConsent(scopes, {
      gate,
      channelScopes: CHANNEL_SCOPES,
      silent: async () => {
        throw (silentErr || (() => Object.assign(new Error('interaction_required'), { errorCode: 'interaction_required' })))();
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

function fakeGraph(ask: (s: string[]) => Promise<string>, o: { addFail?: () => unknown; archived?: boolean } = {}): { call: jest.Mock; askScopes: jest.Mock } {
  const askScopes = jest.fn((s: string[]) => ask(s).then(() => undefined));
  let specReads = 0;
  const call = jest.fn(async (method: string, p: string, b?: unknown): Promise<unknown> => {
    if (p.indexOf('/me/joinedTeams') === 0) return { value: [{ id: T1, displayName: '수업 팀 1' }] };
    if (p.indexOf('/me/ownedObjects') === 0) return { value: [{ id: T1 }] };
    // archived: 목록을 읽을 때는 보통 수업 팀, 넣기 직전 다시 읽을 때 보관됨
    if (/^\/teams\/[^/?]+\?\$select=id,displayName,specialization,isArchived$/.test(p))
      return { id: T1, specialization: 'educationClass', ...(o.archived && ++specReads > 1 ? { isArchived: true } : {}) };
    if (method === 'GET' && /^\/teams\/[^/]+\/members$/.test(p)) return { value: [] };
    if (method === 'POST') {
      if (o.addFail) throw o.addFail();
      return { value: (b as { values: unknown[] }).values.map(() => ({ userId: 'u', error: null })) };
    }
    throw new Error(`예상하지 못한 요청 ${method} ${p}`);
  });
  return { call, askScopes };
}
const openTeamAdd = async (g: { call: jest.Mock; askScopes: jest.Mock }): Promise<void> => {
  await mount(<TeamAddButton graph={g as never} emails={[mail(1)]} myId="me" title="물리 (2-3)" blocked={[]} feature="lookup" />);
  await click(btn('팀에 구성원 넣기')!);
};

// ---------------------------------------------------------------- R14U-1·R14C-8 점검 표

describe('R14U-1·R14C-8 점검 표: 이 계정 기준, 동의 아닌 실패는 따로, Entra 상태 칸', () => {
  const draw = async (team: (s?: string[]) => Promise<string[]>): Promise<HTMLElement> => {
    const grantedScopes = jest.fn(async (s?: string[], strict?: boolean) => {
      if (s && s.some((x) => /TeamMember\.ReadWrite\.All$/.test(x))) {
        expect(strict).toBe(true);
        return team(s);
      }
      return s ? [] : ['User.Read', 'Team.ReadBasic.All'];
    });
    await mount(<AdminScopeTable graph={{ grantedScopes, canAskScopes: true } as never} />);
    await flush();
    return document.body.querySelector('[data-admin-consent="TeamMember.ReadWrite.All"]') as HTMLElement;
  };
  it("받으면 '✅ 이 계정에 있음'(학교 전체 동의라고 하지 않음), 표 아래 Entra '상태' 칸 확인 한 줄", async () => {
    const row = await draw(async () => ['TeamMember.ReadWrite.All']);
    expect(row.textContent).toContain('✅ 이 계정에 있음');
    expect(body()).not.toContain('관리자 동의됨');
    expect(body()).not.toContain('✅ 있음');
    const note = document.body.querySelector('[data-entra-status]') as HTMLElement;
    expect(note.textContent).toContain('지금 로그인한 계정 기준');
    expect(note.textContent).toContain('‘상태’ 칸이 ‘…에 대해 부여됨’');
    expect(note.textContent).toContain('자기만 동의했으면');
    expect(note.textContent).toContain('API 사용 권한');
  });
  it("동의 오류(consent_required)면 '⚠️ 관리자 동의 없음', missing에 '관리자 동의'가 두 번 나오지 않음", async () => {
    const row = await draw(async () => {
      throw Object.assign(new Error('AADSTS65001: consent'), { errorCode: 'invalid_grant', subError: 'consent_required' });
    });
    expect(row.textContent).toContain('⚠️ 관리자 동의 없음 · 팀에 구성원 넣기만 안 됨(다른 기능은 그대로)');
    expect(row.textContent!.split('관리자 동의').length - 1).toBe(1);
    expect(row.textContent).not.toContain('확인하지 못함');
  });
  it("조건부 액세스·MFA(interaction_required)·연결 끊김은 '❔ 확인하지 못함'(관리자 동의 없음이라고 하지 않음)", async () => {
    for (const err of [
      Object.assign(new Error('AADSTS50076: MFA required'), { errorCode: 'interaction_required' }),
      Object.assign(new Error('network'), { errorCode: 'no_network_connectivity' })
    ]) {
      const row = await draw(async () => {
        throw err;
      });
      expect(row.textContent).toContain('❔ 확인하지 못함');
      expect(row.textContent).not.toContain('관리자 동의 없음');
      unmount();
    }
  });
  it('Graph.grantedScopes(strict)는 토큰 오류를 던지고, 보통은 빈 목록', async () => {
    const err = Object.assign(new Error('AADSTS50076'), { errorCode: 'interaction_required' });
    const g = new Graph({ getToken: async () => 'x', getTokenSilentFor: async () => Promise.reject(err) });
    await expect(g.grantedScopes(silentScopes(['https://graph.microsoft.com/TeamMember.ReadWrite.All']))).resolves.toEqual([]);
    await expect(g.grantedScopes(silentScopes(['https://graph.microsoft.com/TeamMember.ReadWrite.All']), true)).rejects.toBe(err);
    // 토큰은 받았는데 풀 수 없으면 strict여도 빈 목록
    const g2 = new Graph({ getToken: async () => 'x', getTokenSilentFor: async () => 'not-a-jwt' });
    await expect(g2.grantedScopes(silentScopes(['a']), true)).resolves.toEqual([]);
  });
  it('관리자 동의 표의 missing 글', () => {
    expect(ADMIN_CONSENT_SCOPES[0].missing).toBe('팀에 구성원 넣기만 안 됨(다른 기능은 그대로)');
  });
});

// ---------------------------------------------------------------- R14U-2 창 글

describe('R14U-2 팀 넣기 권한 글: 짧게·해요체·관리자용은 복사 글로', () => {
  const inWindow = [teamConsentText(), teamDeclinedText(), teamStoppedText(), teamAdminText(), TEAM_CONSENT_NETWORK_TEXT];
  it('창 안 글은 짧고(200자 미만) 해요체, 선생님이 할 수 없는 Entra 경로·클라이언트 ID를 넣지 않음', () => {
    for (const t of inWindow) {
      expect(t.length).toBeLessThan(200);
      expect(t).not.toMatch(/니다[.)]/);
      expect(t).not.toContain('Entra');
      expect(t).not.toContain('app-config.json');
    }
  });
  it("멈춤 글은 '관리자에게 보낼 글 복사'를 가리키고, 두 번 닫아 멈춘 글은 승인 필요 글과 다름", () => {
    expect(teamConsentText()).toContain(`'${TEAM_ADMIN_COPY_LABEL}'`);
    expect(teamConsentText()).toContain('앱을 다시 열기 전까지는 권한 확인 창을 다시 띄우지 않아요');
    expect(teamStoppedText()).not.toBe(teamConsentText());
    expect(teamStoppedText()).toContain('두 번 닫아');
    expect(teamStoppedText()).not.toContain('승인해야 쓸 수 있어요');
    expect(teamDeclinedText()).toContain(`'${TEAM_CONSENT_RETRY_LABEL}'`);
    expect(teamDeclinedText()).not.toContain('같은 단추');
  });
  it("관리자에게 보낼 글: Entra 위치·클라이언트 ID·두 권한·'권한 추가'·'부여됨', 직접 동의 못 하는 것은 TeamMember.ReadWrite.All만, 해요체", () => {
    const t = teamAdminRequest('client-xyz');
    expect(t).toContain(entraAppWhere('client-xyz', true));
    expect(t).toContain('client-xyz');
    TEAM_MEMBER_PERMS.forEach((p) => expect(t).toContain(p));
    expect(t).toContain("'권한 추가'");
    expect(t).toContain('부여됨');
    expect(t).toContain('TeamMember.ReadWrite.All은 선생님이 직접 동의할 수 없는 권한');
    expect(t).not.toMatch(/Team\.ReadBasic\.All[^.]*직접 동의할 수 없는/);
    expect(t).not.toMatch(/니다[.)]/);
  });
  it('entraAppWhere 해요체 판(괄호 안도 해요체), 기본은 예전 그대로', () => {
    expect(entraAppWhere('abc', true)).toContain('(앱 이름은 학교마다 달라요)');
    expect(entraAppWhere('', true)).toContain('app-config.json에 있어요)');
    expect(entraAppWhere('abc')).toContain('(앱 이름은 학교마다 다릅니다)');
  });
  it('화면 위 막대: 채널 안내처럼 합니다체, 브라우저 판은 팝업 허용, 팀즈 판은 팀즈가 띄움. web/auth가 팀즈 여부를 넘김', () => {
    expect(TEAM_CONSENT_NOTICE).toContain('뜰 수 있습니다');
    expect(TEAM_CONSENT_NOTICE).toContain('팝업을 허용해 주세요');
    expect(TEAM_CONSENT_NOTICE_TEAMS).toContain('팀즈가 Microsoft 권한 확인 창을 띄울 수 있습니다');
    expect(TEAM_CONSENT_NOTICE_TEAMS).not.toContain('팝업');
    expect(teamMemberConsentRules(true).notice).toBe(TEAM_CONSENT_NOTICE_TEAMS);
    expect(teamMemberConsentRules(false).notice).toBe(TEAM_CONSENT_NOTICE);
    expect(readRoot('web/auth.ts')).toContain('teamMember: teamMemberConsentRules(inTeams)');
  });
  it('동의 오류에 종류(consentKind): 첫 닫기 declined, 두 번째 stopped, 승인 필요 admin, 연결 끊김은 해요체 글과 다시 단추', async () => {
    const gate = newGate();
    const m = msal(gate, [cancelled, cancelled]);
    expect((await caught(m.ask(TEAM_MEMBER_SCOPES))).consentKind).toBe('declined');
    const second = await caught(m.ask(TEAM_MEMBER_SCOPES));
    expect(second.consentKind).toBe('stopped');
    expect(second.message).toBe(teamStoppedText());
    expect((await caught(m.ask(TEAM_MEMBER_SCOPES))).consentKind).toBe('stopped');
    const a = msal(newGate(), [needAdmin]);
    const admin = await caught(a.ask(TEAM_MEMBER_SCOPES));
    expect(admin.consentKind).toBe('admin');
    expect(admin.message).toBe(teamConsentText());
    expect(teamErrorActions(admin)).toEqual({ retry: false, copy: true });
    expect(teamErrorActions(second)).toEqual({ retry: false, copy: true });
    const net = await caught(msal(newGate(), [], () => Object.assign(new Error('x'), { errorCode: 'no_network_connectivity' })).ask(TEAM_MEMBER_SCOPES));
    expect(teamErrorText(net)).toBe(TEAM_CONSENT_NETWORK_TEXT);
    expect(teamErrorActions(net)).toEqual({ retry: true, copy: false });
    // 403(관리자 동의 없음·소유자 아님)도 복사 단추
    expect(teamErrorActions(Object.assign(new Error('Forbidden'), { status: 403 }))).toEqual({ retry: false, copy: true });
  });

  it("승인 필요로 멈추면 창 안에 '관리자에게 보낼 글 복사': 누르면 관리자용 글을 복사하고 role=status로 알림", async () => {
    const writes: string[] = [];
    Object.defineProperty(navigator, 'clipboard', {
      value: {
        writeText: async (t: string) => {
          writes.push(t);
        }
      },
      configurable: true
    });
    const m = msal(newGate(), [needAdmin]);
    await openTeamAdd(fakeGraph(m.ask));
    expect(body()).toContain(teamConsentText());
    expect(btn(TEAM_CONSENT_RETRY_LABEL)).toBeUndefined();
    await click(btn(TEAM_ADMIN_COPY_LABEL)!);
    expect(writes).toEqual([teamAdminRequest()]);
    expect((document.body.querySelector('[data-admin-request] [role="status"]') as HTMLElement).textContent).toBe('복사했어요. 관리자에게 보내 주세요.');
  });
  it('복사가 막히면 글을 보여 직접 골라 복사하게 함', async () => {
    Object.defineProperty(navigator, 'clipboard', { value: { writeText: async () => Promise.reject(new Error('denied')) }, configurable: true });
    await mount(<AdminRequestCopy />);
    await click(btn(TEAM_ADMIN_COPY_LABEL)!);
    expect(body()).toContain('복사하지 못했어요. 아래 글을 골라 복사해 주세요.');
    const ta = document.body.querySelector('textarea[aria-label="관리자에게 보낼 글"]') as HTMLTextAreaElement;
    expect(ta.value).toBe(teamAdminRequest());
    expect(ta.readOnly).toBe(true);
  });
  it('권한이 없어 아무도 못 넣고 멈춘 결과에도 복사 단추', async () => {
    const m = msal(newGate(), []);
    await openTeamAdd(fakeGraph(m.ask, { addFail: () => Object.assign(new Error('Forbidden'), { status: 403 }) }));
    const dd = document.body.querySelector('.ms-Dropdown') as HTMLElement;
    await act(async () => {
      dd.click();
    });
    await click(document.body.querySelector('[role="option"]') as HTMLElement);
    await click(btn('1명 넣기')!);
    expect(body()).toContain('넣지 못했어요(권한 없음).');
    expect(body()).toContain(teamAdminText());
    expect(btn(TEAM_ADMIN_COPY_LABEL)).toBeTruthy();
  });
});

// ---------------------------------------------------------------- R14U-5 권한 확인 다시

describe("R14U-5 처음 닫은 뒤 창 안 '권한 확인 다시'", () => {
  it('누르면 창을 한 번 더 띄우고, 동의하면 팀 목록이 나옴', async () => {
    const m = msal(newGate(), [cancelled]);
    await openTeamAdd(fakeGraph(m.ask));
    expect(body()).toContain(teamDeclinedText());
    expect(btn(TEAM_ADMIN_COPY_LABEL)).toBeTruthy();
    await click(btn(TEAM_CONSENT_RETRY_LABEL)!);
    expect(m.popups).toHaveLength(2);
    expect(body()).not.toContain(teamDeclinedText());
    expect(document.body.querySelector('.ms-Dropdown')).toBeTruthy();
  });
  it('다시 눌러 또 닫으면 멈춤: 단추를 감추고 두 번 닫음 글', async () => {
    const m = msal(newGate(), [cancelled, cancelled]);
    await openTeamAdd(fakeGraph(m.ask));
    await click(btn(TEAM_CONSENT_RETRY_LABEL)!);
    expect(m.popups).toHaveLength(2);
    expect(body()).toContain(teamStoppedText());
    expect(btn(TEAM_CONSENT_RETRY_LABEL)).toBeUndefined();
    expect(btn(TEAM_ADMIN_COPY_LABEL)).toBeTruthy();
  });
  it('연결 끊김도 창 안에서 다시(창은 띄우지 않음)', async () => {
    const m = msal(newGate(), [], () => Object.assign(new Error('x'), { errorCode: 'no_network_connectivity' }));
    await openTeamAdd(fakeGraph(m.ask));
    expect(body()).toContain(TEAM_CONSENT_NETWORK_TEXT);
    expect(btn(TEAM_CONSENT_RETRY_LABEL)).toBeTruthy();
    expect(btn(TEAM_ADMIN_COPY_LABEL)).toBeUndefined();
    expect(m.popups).toHaveLength(0);
  });
  it('문서·안내서도 창 안 단추 이름으로', () => {
    expect(TEAM_CONSENT_RETRY_NOTE).toContain('‘권한 확인 다시’');
    expect(TEAM_CONSENT_RETRY_NOTE).toContain('‘관리자에게 보낼 글 복사’');
    expect(TEAM_CONSENT_RETRY_NOTE).not.toContain('같은 단추를 한 번 더');
    const guides = readRoot('src/webparts/reportSorter/services/guides.ts');
    expect(guides).toContain('**권한 확인 다시**');
    expect(guides).toContain('**관리자에게 보낼 글 복사**');
  });
});

// ---------------------------------------------------------------- R14U-4·R14C-7 열지 않음 까닭

const meName = (o: Partial<IMyName> = {}): IMyName => ({ name: '가선생', base: '가선생', unknown: false, homonyms: [], ...o });

describe('R14U-4·R14C-7 분반 명단 열지 않음 글을 까닭별로', () => {
  it('계정 목록을 못 읽음(failed)은 같은 이름 글이 아니라 다시 열기', () => {
    const p = cellPermission('가선생(물리)', meName({ acct: 'failed' }));
    expect(p.why).toBe('failed');
    expect(courseDenyText(p)).toBe(COURSE_ACCOUNTS_FAILED_DENY_MSG);
    expect(COURSE_ACCOUNTS_FAILED_DENY_MSG).toContain('앱을 다시 연 뒤');
    expect(COURSE_ACCOUNTS_FAILED_DENY_MSG).not.toContain('괄호');
  });
  it('괄호가 다름(paren): 교사 칸 이름과 내 계정 괄호를 적고 연결을 부탁', () => {
    const p = cellPermission('나선생, 가선생(화학)', meName({ confirmed: ['가선생(물리)'], homonyms: ['가선생'] }));
    expect(p.why).toBe('paren');
    expect(p.name).toBe('가선생(화학)');
    const t = courseDenyText(p);
    expect(t).toContain('수업 편성표 교사 칸의 ‘가선생(화학)’');
    expect(t).toContain('‘가선생(물리)’');
    expect(t).not.toContain('괄호로 과목을 적거나');
  });
  it('예전 연결(linkOnly)은 연결 지우기, 같은 이름(homonym)은 지금 글, 읽는 중은 확인 중, 그 밖은 내 수업에서만', () => {
    expect(courseDenyText(cellPermission('가선생', meName({ homonyms: ['가선생'], linkOnly: ['가선생'] })))).toContain('예전 연결');
    expect(courseDenyText(cellPermission('가선생', meName({ homonyms: ['가선생'], unknown: true })))).toBe(COURSE_HOMONYM_DENY_MSG);
    expect(courseDenyText(cellPermission('가선생', meName({ acct: 'loading' })))).toBe(ACCOUNTS_LOADING_MSG);
    expect(courseDenyText({ ok: false })).toBe(COURSE_NOT_MINE_MSG);
    expect(courseDenyText({ ok: false, why: 'other' })).toBe(COURSE_NOT_MINE_MSG);
  });
  it('화면: 계정 목록을 못 읽은 내 수업은 그 글로 보임', async () => {
    const st = (n: number): ITTStudent => ({ id: `203${n}`, grade: 2, cls: 3, num: n, name: `학생${n}`, email: mail(n), courses: [] });
    const course: ICourse = { key: 'k', grade: 2, block: 'A', section: 3, subject: '물리학Ⅰ', short: '물리', teacher: '가선생(물리)', room: '201', course: '물리학Ⅰ(3)', remark: '', students: [st(1)] };
    await mount(
      <CourseDetail
        c={course}
        mine
        perm={cellPermission(course.teacher, meName({ acct: 'failed' }))}
        openStudent={() => undefined}
        openClass={() => undefined}
        copy={async () => undefined}
        graph={{ call: jest.fn(), askScopes: jest.fn() } as never}
        me={{ id: 'me-id', displayName: '가선생', mail: 'me@school.example', userPrincipalName: 'me@school.example' } as never}
        blocked={[]}
      />
    );
    expect((document.body.querySelector('[data-homonym-deny]') as HTMLElement).textContent).toBe(COURSE_ACCOUNTS_FAILED_DENY_MSG);
    expect(btn('팀에 구성원 넣기')).toBeUndefined();
  });
});

// ---------------------------------------------------------------- R14C-4·R14U-8·R14U-7

describe('R14C-4 학생을 못 찾은 상담 창의 글 칸은 복사할 수 있게', () => {
  it('상담 날짜·내용은 disabled가 아니라 readOnly + aria-disabled, 기록 더하기만 막음', () => {
    const src = readRoot('src/webparts/reportSorter/components/MyClassView.tsx');
    expect(src).toContain('<TextField label="내용" multiline rows={4} value={text} readOnly={!!props.gone} aria-disabled={!!props.gone || undefined}');
    expect(src).toContain('<TextField label="날짜" type="date" value={date} readOnly={!!props.gone}');
    expect(src).not.toMatch(/<TextField label="(내용|날짜|학생 전화|보호자 전화|비고)"[^>]*disabled=\{(locked|!!props\.gone)\}/);
    expect(src).toContain('쓰던 내용은 닫기 전에 칸에서 골라 복사해 두세요.');
  });
});

describe('R14U-8 접근성', () => {
  it("ChatMsgMenu: 보이는 글 'Teams'가 화면 읽기 이름 앞에", () => {
    const src = readRoot('src/webparts/reportSorter/components/ChatMsgMenu.tsx');
    expect(src).toContain('ariaLabel="Teams에서 보기(새 창)">');
    expect(src).not.toContain('ariaLabel="팀즈에서 보기(새 창)"');
  });
  it('웹 오류 화면: 주소 조각만 userSelect all, 복사 결과(성공·실패)는 따로 둔 role=status 문단', () => {
    const src = readRoot('web/main.tsx');
    expect(src).toContain("앱 주소: <span style={{ userSelect: 'all' }}>{WEB_URL}</span>");
    expect(src).toContain("{copied === true ? '주소를 복사했습니다.' : copied === false ? '복사하지 못했습니다. 위 주소를 직접 골라 복사해 주세요.' : ''}");
    const status = src.slice(src.indexOf('role="status" data-copy-result="1"'));
    expect(status.slice(0, status.indexOf('</p>'))).not.toContain('앱 주소');
    expect(src).not.toMatch(/wordBreak: 'break-all', userSelect: 'all'/);
  });
});

describe('R14U-7 글 작은 것(팀·체크리스트)', () => {
  it("yearChecklist ⓪-2: 'All(이미 있으면 그대로)을 더하고'", () => {
    expect(TEAM_CONSENT_NOTE).toContain('Team.ReadBasic.All(이미 있으면 그대로)을 더하고');
    expect(TEAM_CONSENT_NOTE).not.toContain('그대로)를 더하고');
  });
  it('권한으로 멈춘 결과 줄: 이미 있던 학생은 마침표 뒤 괄호가 아니라 문장으로', () => {
    expect(resultLine({ ok: 0, already: 1, failed: [{ email: mail(1), why: 'x' }], stopped: true })).toBe('넣지 못했어요(권한 없음). 이미 팀에 있던 학생 1명은 그대로예요.');
    expect(resultLine({ ok: 0, already: 0, failed: [{ email: mail(1), why: 'x' }], stopped: true })).toBe('넣지 못했어요(권한 없음).');
  });
  it('보관한 팀: 목록에서 뺐다는 말 뒤에 다시 여는 법', async () => {
    expect(new ArchivedTeamError().archivedTeam).toBe(true);
    const m = msal(newGate(), []);
    await openTeamAdd(fakeGraph(m.ask, { archived: true }));
    const dd = document.body.querySelector('.ms-Dropdown') as HTMLElement;
    await act(async () => {
      dd.click();
    });
    await click(document.body.querySelector('[role="option"]') as HTMLElement);
    await click(btn('1명 넣기')!);
    expect(body()).toContain('그 팀은 목록에서 뺐어요(보관을 풀었다면 이 창을 닫았다 다시 열어 주세요).');
  });
});
