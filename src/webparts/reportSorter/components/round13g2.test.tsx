/**
 * @jest-environment jsdom
 */
/**
 * 13회차 g2 시험(팀·권한). 가짜 Graph·가짜 MSAL 창만 쓰고 실제 Teams·Graph·학교 시스템에는 보내지 않는다. 계정·팀 id는 지어낸 값.
 *  R13C-7  동의 창을 한 번 닫아도 멈추지 않음(한 번 더 물음), 두 번째 닫기에 멈춤, 연결 끊김은 창 없이 다시 시도
 *  R13F-1·R13C-6  안내·점검 표가 실제로 받는 두 권한(TeamMember.ReadWrite.All, Team.ReadBasic.All)과 같음
 *  R13C-11 팀 읽기 잠시 오류(TeamReadError), R13U-2 일부만 넣고 멈춤, R13U-10 수업 팀이 아닌 팀은 목록에서 뺌, R13F-5 창을 열 때 최신 금지 목록
 *  R12U-8·R12U-12·R13U-5·R13F-7 학생을 넣을 수 없는 팀 관리 화면
 *  R13C-4  분반 명단 단체 채팅·팀 넣기는 엄격 판정(같은 이름 선생님이면 안내)
 *  R13C-5  학생 판정 하나, 계정 동기화 미리 보기도 실행과 같게 막음
 *  R13F-6  실행기가 설정 파일 금지 목록도 읽음(버전 그대로)
 */
const saveMock = jest.fn(async (_g: unknown, _d: unknown, s: unknown, _k?: unknown) => s);
jest.mock('../services/config', () => ({ ...jest.requireActual('../services/config'), saveSettingsAs: (...a: unknown[]) => (saveMock as (...x: unknown[]) => unknown)(...a) }));

import * as React from 'react';
import * as fs from 'fs';
import * as path from 'path';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { TeamAddButton } from './CourseTeamTools';
import { COURSE_HOMONYM_DENY_MSG, CourseDetail } from './LookupView';
import { AdminScopeTable } from './AdminScopeTable';
import { AdminNoStudentTeams, checkTeamId, teamIdError, teamIdFromText, tenantIdFromText } from './AdminNoStudentTeams';
import { CHANNEL_SCOPES } from '../services/enrollment';
import { GraphError, isStudentAccount } from '../services/graph';
import { CONSENT_NETWORK_TEXT, ConsentGate, IConsentRules, getTokenWithConsent, teamMemberConsentRules } from '../services/scopeConsent';
import {
  TEAM_CONSENT_NOTICE,
  TEAM_MEMBER_PERMS,
  TEAM_MEMBER_PERM_NAMES,
  TEAM_MEMBER_SCOPES,
  TeamReadError,
  assertClassTeam,
  resultLine,
  teamAdminRequest,
  teamConsentText,
  teamDeclinedText,
  teamErrorText
} from '../services/teamMembers';
import { ADMIN_CONSENT_SCOPES, REQUIRED_SCOPES } from '../services/version';
import { isStudentUpn as upnFromGroups, setNoStudentReader } from '../services/noStudentGroups';
import { isStudentUpn as upnFromAccounts } from '../services/studentAccounts';
import { ACCOUNTS_LOADING_MSG, IMyName, cellPermission } from '../services/names';
import { ACCT_SHEET, IAcctUser, buildAcctPlan, parseAcctSheets } from '../services/accountSync';
import { GRAPH_RUNBOOK_VERSION, graphRunbookScript } from '../services/graphRunbook';

const GRAPH_RUNBOOK_SCRIPT = graphRunbookScript();
import { ICourse, ITTStudent } from '../services/timetable';

const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;
const ROOT = path.join(__dirname, '../../../..');
const readRoot = (rel: string): string => fs.readFileSync(path.join(ROOT, rel), 'utf8');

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
const flush = async (): Promise<void> => {
  for (let i = 0; i < 6; i++)
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 0));
    });
};
afterEach(() => {
  act(() => {
    if (root) root.unmount();
  });
  root = undefined;
  document.body.innerHTML = '';
  setNoStudentReader(undefined);
  saveMock.mockClear();
  jest.restoreAllMocks();
});

const mail = (n: number): string => `26_${String(10100 + n)}@school.example`;
const body = (): string => document.body.textContent || '';
const buttons = (): HTMLButtonElement[] => Array.from(document.body.querySelectorAll('button'));
const btn = (text: string): HTMLButtonElement | undefined => buttons().find((b) => (b.textContent || '').trim() === text);
const click = async (el: HTMLElement): Promise<void> => {
  await act(async () => {
    el.click();
  });
  await flush();
};
const type = async (el: HTMLInputElement, v: string): Promise<void> => {
  await act(async () => {
    const set = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!;
    set.call(el, v);
    el.dispatchEvent(new Event('input', { bubbles: true }));
  });
  await flush();
};
const options = async (): Promise<string[]> => {
  const dd = document.body.querySelector('.ms-Dropdown') as HTMLElement;
  await act(async () => {
    dd.click();
  });
  const out = Array.from(document.body.querySelectorAll('[role="option"]')).map((o) => (o.textContent || '').trim());
  await act(async () => {
    dd.click();
  });
  return out;
};
const pickTeam = async (text: string): Promise<void> => {
  const dd = document.body.querySelector('.ms-Dropdown') as HTMLElement;
  await act(async () => {
    dd.click();
  });
  const opt = Array.from(document.body.querySelectorAll('[role="option"]')).find((b) => (b.textContent || '').indexOf(text) >= 0) as HTMLElement;
  await click(opt);
};

// ---------------------------------------------------------------- R13C-7 동의 창

const channelRules: IConsentRules = { admin: () => 'CH-ADMIN', stopped: () => 'CH-STOPPED', declined: 'CH-DECLINED', notice: 'CH-NOTICE', declineStops: 2 };
const newGate = (): ConsentGate => new ConsentGate({ channel: channelRules, teamMember: teamMemberConsentRules() });
function msal(gate: ConsentGate, o: { popupErr?: () => unknown; silentErr?: () => unknown } = {}): { ask: (s: string[]) => Promise<string>; popups: number[] } {
  const popups: number[] = [];
  const ask = (scopes: string[]): Promise<string> =>
    getTokenWithConsent(scopes, {
      gate,
      channelScopes: CHANNEL_SCOPES,
      silent: async () => {
        throw (o.silentErr || (() => Object.assign(new Error('interaction_required'), { errorCode: 'interaction_required' })))();
      },
      popup: async () => {
        popups.push(1);
        if (o.popupErr) throw o.popupErr();
        return 'token';
      },
      notify: () => undefined,
      popupBlockedText: 'POPUP-BLOCKED',
      scopeDeclinedText: 'SCOPE-DECLINED',
      authError: (e) => Object.assign(new Error('AUTH'), { cause: e })
    });
  return { ask, popups };
}
const cancelled = (): unknown => Object.assign(new Error('User cancelled the flow.'), { errorCode: 'user_cancelled' });
const caught = async (p: Promise<unknown>): Promise<Error & { consentGroup?: string }> => {
  try {
    await p;
  } catch (e) {
    return e as Error & { consentGroup?: string };
  }
  throw new Error('오류가 나야 함');
};

describe('R13C-7 동의 창을 한 번 닫아도 앱을 다시 열 때까지 멈추지 않음', () => {
  it('처음 닫기: 멈추지 않고 다시 누르면 창을 한 번 더 띄움(실수로 닫았을 때). 안내에 두 권한·다시 누르기', async () => {
    const gate = newGate();
    const m = msal(gate, { popupErr: cancelled });
    const first = await caught(m.ask(TEAM_MEMBER_SCOPES));
    expect(gate.stopOf('teamMember')).toBeUndefined();
    expect(first.message).toBe(teamDeclinedText());
    // 14회차 R14U-5: 창 뒤 페이지 단추가 아니라 창 안 '권한 확인 다시'
    expect(first.message).toContain("'권한 확인 다시'를 눌러 주세요");
    await caught(m.ask(TEAM_MEMBER_SCOPES));
    expect(m.popups).toHaveLength(2);
    expect(gate.stopOf('teamMember')).toBe('declined');
    // 같은 창이 연달아 뜨지 않음: 멈춘 뒤에는 창 없이 안내만
    const third = await caught(m.ask(TEAM_MEMBER_SCOPES));
    expect(m.popups).toHaveLength(2);
    expect(third.message).toContain('다시 열 때까지 창을 띄우지 않아요');
  });

  it('처음 닫은 뒤 동의하면 그대로 받음', async () => {
    const gate = newGate();
    const m = msal(gate, { popupErr: cancelled });
    await caught(m.ask(TEAM_MEMBER_SCOPES));
    const ok = msal(gate);
    await expect(ok.ask(TEAM_MEMBER_SCOPES)).resolves.toBe('token');
    expect(gate.stopOf('teamMember')).toBeUndefined();
  });

  it('연결 끊김(조용히 받기 실패)은 동의 창을 띄우지 않고 멈추지도 않음', async () => {
    const gate = newGate();
    const m = msal(gate, { silentErr: () => Object.assign(new Error('network'), { errorCode: 'no_network_connectivity' }) });
    for (let i = 0; i < 3; i++) expect((await caught(m.ask(TEAM_MEMBER_SCOPES))).message).toBe(CONSENT_NETWORK_TEXT);
    expect(m.popups).toHaveLength(0);
    expect(gate.stopOf('teamMember')).toBeUndefined();
    const f = msal(gate, { silentErr: () => new TypeError('Failed to fetch') });
    expect((await caught(f.ask(CHANNEL_SCOPES))).message).toBe(CONSENT_NETWORK_TEXT);
    expect(f.popups).toHaveLength(0);
  });

  it('창 앞 안내: 동의 단추가 보이면 누르고, 관리자 승인 필요면 닫기(14회차: 권한 이름은 관리자에게 보낼 글로)', () => {
    expect(TEAM_CONSENT_NOTICE).toContain("'동의'(Accept) 단추가 보이면 누르고");
    expect(TEAM_CONSENT_NOTICE).toContain('관리자 승인 필요');
  });
});

// ---------------------------------------------------------------- R13F-1·R13C-6 권한 이름과 점검 표

describe('R13F-1·R13C-6 실제로 받는 권한 = 안내 = 점검 표', () => {
  it('받는 권한(TEAM_MEMBER_SCOPES)과 안내 글의 권한 이름이 같다', () => {
    expect(TEAM_MEMBER_PERMS).toEqual(['TeamMember.ReadWrite.All', 'Team.ReadBasic.All']);
    expect(TEAM_MEMBER_SCOPES.map((s) => s.split('/').pop())).toEqual(TEAM_MEMBER_PERMS);
    // 14회차 R14U-2: 권한 이름·Entra 위치는 창 안 글이 아니라 관리자에게 보낼 글(teamAdminRequest)에
    TEAM_MEMBER_PERMS.forEach((p) => expect(teamAdminRequest('c')).toContain(p));
    expect(teamConsentText()).toContain('관리자에게 보낼 글 복사');
    const listed = REQUIRED_SCOPES.map((x) => x.scope).concat(ADMIN_CONSENT_SCOPES.map((x) => x.scope));
    TEAM_MEMBER_PERMS.forEach((p) => expect(listed).toContain(p));
    // 같은 권한이 두 표에 함께 나오지 않음
    ADMIN_CONSENT_SCOPES.forEach((a) => expect(REQUIRED_SCOPES.map((x) => x.scope)).not.toContain(a.scope));
  });

  const base = REQUIRED_SCOPES.map((x) => x.scope);
  const drawTable = async (granted: string[]): Promise<jest.Mock> => {
    const grantedScopes = jest.fn(async (s?: string[]) => (s ? granted.filter((g) => s.some((x) => x.endsWith(`/${g}`))) : base.filter((b) => granted.indexOf(b) >= 0 || b !== 'Team.ReadBasic.All')));
    await mount(<AdminScopeTable graph={{ grantedScopes, canAskScopes: true } as never} />);
    await flush();
    return grantedScopes;
  };
  it('관리자 동의가 없으면 TeamMember.ReadWrite.All 줄에 ⚠️ 관리자 동의 없음, 있으면 ✅ 이 계정에 있음(14회차). 창은 띄우지 않음(조용히만)', async () => {
    const gs = await drawTable([]);
    const row = document.body.querySelector('[data-admin-consent="TeamMember.ReadWrite.All"]') as HTMLElement;
    expect(row.textContent).toContain('⚠️ 관리자 동의 없음');
    expect(row.textContent).toContain('팀에 구성원 넣기만 안 됨');
    expect(body()).toContain(`두 권한(${TEAM_MEMBER_PERM_NAMES})`);
    expect(body()).toContain('채널 기능이나 팀에 구성원 넣기를 처음 쓸 때 묻습니다');
    expect(gs.mock.calls.some((c) => (c[0] || []).some((s: string) => /TeamMember\.ReadWrite\.All$/.test(s)))).toBe(true);
    act(() => root!.unmount());
    root = undefined;
    await drawTable(['TeamMember.ReadWrite.All', 'Team.ReadBasic.All']);
    expect((document.body.querySelector('[data-admin-consent="TeamMember.ReadWrite.All"]') as HTMLElement).textContent).toContain('✅ 이 계정에 있음');
  });
  it('AdminView 점검 탭이 이 표를 쓴다', () => {
    const src = readRoot('src/webparts/reportSorter/components/AdminView.tsx');
    expect(src).toContain('<AdminScopeTable graph={graph} />');
  });
});

// ---------------------------------------------------------------- 팀 넣기 창(R13C-11·R13U-2·R13U-10·R13F-5)

const T1 = '11111111-1111-4111-8111-111111111111';
const T2 = '22222222-2222-4222-8222-222222222222';
function fakeGraph(specs: { [id: string]: unknown }, o: { addFail?: (p: string) => unknown } = {}): { call: jest.Mock; askScopes: jest.Mock } {
  const askScopes = jest.fn(async () => undefined);
  const call = jest.fn(async (method: string, p: string, b?: unknown) => {
    if (p.indexOf('/me/joinedTeams') === 0) return { value: Object.keys(specs).map((id) => ({ id, displayName: `수업 팀 ${id.slice(0, 1)}` })) };
    if (p.indexOf('/me/ownedObjects') === 0) return { value: Object.keys(specs).map((id) => ({ id })) };
    const sp = /^\/teams\/([^/?]+)\?\$select=id,displayName,specialization,isArchived$/.exec(p);
    if (sp) {
      const v = specs[decodeURIComponent(sp[1])];
      if (v instanceof Error) throw v;
      return v;
    }
    if (method === 'GET' && /^\/teams\/[^/]+\/members$/.test(p)) return { value: [] };
    if (method === 'POST') {
      if (o.addFail) return o.addFail(p);
      return { value: (b as { values: unknown[] }).values.map(() => ({ userId: 'u', error: null })) };
    }
    throw new Error(`예상하지 못한 요청 ${method} ${p}`);
  });
  return { call, askScopes };
}
const cls = (id: string): unknown => ({ id, specialization: 'educationClass' });

describe('팀 넣기 창', () => {
  it('R13F-5 창을 열 때 설정 파일을 다시 읽어 새로 막은 팀은 고르기 목록에서 뺌', async () => {
    setNoStudentReader(async () => ({ noStudentTeams: [{ id: T2 }] }));
    const g = fakeGraph({ [T1]: cls(T1), [T2]: cls(T2) });
    await mount(<TeamAddButton graph={g as never} emails={[mail(1)]} myId="me" title="물리 (2-3)" blocked={[]} feature="lookup" />);
    await click(btn('팀에 구성원 넣기')!);
    expect(await options()).toEqual(['수업 팀 1']);
  });

  it("R13U-10 넣으려는데 수업 팀이 아니면(그사이 바뀜) 그 팀을 목록에서 빼고 알림", async () => {
    const specs: { [id: string]: unknown } = { [T1]: cls(T1), [T2]: cls(T2) };
    const g = fakeGraph(specs);
    await mount(<TeamAddButton graph={g as never} emails={[mail(1)]} myId="me" title="물리 (2-3)" blocked={[]} feature="lookup" />);
    await click(btn('팀에 구성원 넣기')!);
    await pickTeam('수업 팀 1');
    specs[T1] = { id: T1, specialization: 'none' };
    await click(btn('1명 넣기')!);
    expect(body()).toContain('그 팀은 목록에서 뺐어요.');
    expect(await options()).toEqual(['수업 팀 2']);
  });

  it("R13C-11 종류를 잠시 못 읽은 팀이 있으면 '다시 확인': 고른 팀은 그대로", async () => {
    const specs: { [id: string]: unknown } = { [T1]: cls(T1), [T2]: new GraphError(503, 'busy') };
    const g = fakeGraph(specs);
    await mount(<TeamAddButton graph={g as never} emails={[mail(1)]} myId="me" title="물리 (2-3)" blocked={[]} feature="lookup" />);
    await click(btn('팀에 구성원 넣기')!);
    await pickTeam('수업 팀 1');
    expect(btn('1명 넣기')!.disabled).toBe(false);
    specs[T2] = cls(T2);
    await click(btn('다시 확인')!);
    expect(await options()).toEqual(['수업 팀 1', '수업 팀 2']);
    expect(btn('1명 넣기')!.disabled).toBe(false);
    expect(btn('다시 확인')).toBeUndefined();
  });

  it('R13C-11 팀 종류 읽기 잠시 오류는 수업 팀 아님이 아니라 TeamReadError(다시 누르기 안내). 404는 수업 팀 아님', async () => {
    const g = fakeGraph({ [T1]: new GraphError(503, 'busy'), [T2]: new GraphError(404, 'nf') });
    const e1 = await caught(assertClassTeam(g as never, T1, []));
    expect((e1 as unknown as TeamReadError).teamRead).toBe(true);
    expect(teamErrorText(e1)).toContain('잠시 뒤 다시 눌러 주세요');
    const e2 = await caught(assertClassTeam(g as never, T2, []));
    expect((e2 as unknown as { notClassTeam?: boolean }).notClassTeam).toBe(true);
  });

  it('R13U-2 일부만 넣고 권한으로 멈춤: 넣은 수와 남은 수, 이어서 넣는 법', async () => {
    expect(resultLine({ ok: 0, already: 0, failed: [{ email: mail(1), why: '권한 없음' }], stopped: true })).toBe('넣지 못했어요(권한 없음).');
    expect(resultLine({ ok: 20, already: 2, failed: [{ email: mail(1), why: '권한 없음' }, { email: mail(2), why: '권한 없음' }], stopped: true })).toBe(
      '20명은 넣었고, 남은 2명은 권한이 없어 넣지 못했어요. 이미 팀에 있던 학생 2명은 그대로예요.'
    );
    const src = readRoot('src/webparts/reportSorter/components/CourseTeamTools.tsx');
    expect(src).toContain('data-resume="1"');
    expect(src).toContain('이어서 넣을 수 있어요');
  });
});

// ---------------------------------------------------------------- 학생을 넣을 수 없는 팀 관리 화면

const LINK = `https://teams.microsoft.com/l/team/19%3Aabc%40thread.tacv2/conversations?groupId=${T1}&tenantId=${T2}`;

describe('R12U-12·R13U-5·R13F-7 관리 화면 팀 id 칸', () => {
  it('팀 링크를 통째로 붙여도 groupId만 씀(tenantId 아님), 그냥 id는 그대로', () => {
    expect(teamIdFromText(LINK)).toBe(T1);
    expect(teamIdFromText(LINK.replace('%3A', ':'))).toBe(T1);
    expect(tenantIdFromText(LINK)).toBe(T2);
    expect(teamIdFromText(`  ${T2}  `)).toBe(T2);
    expect(teamIdFromText('https://x/?a=1')).toBe('https://x/?a=1');
  });
  it('오류는 칸을 떠났거나 36자를 넘었을 때만(치는 중에는 빨갛게 하지 않음)', () => {
    expect(teamIdError('1111', false)).toBeUndefined();
    expect(teamIdError('1111', true)).toContain('팀 id 모양');
    expect(teamIdError(`${T1}x`, false)).toContain('팀 id 모양');
    expect(teamIdError(T1, true)).toBeUndefined();
    expect(teamIdError('', true)).toBeUndefined();
  });
  it('더하기 전 실제 팀인지 읽음: 못 찾으면 막음, 테넌트 id면 막고 알림, 팀이 아닌 그룹은 알림, 읽기 오류는 막는 쪽이라 더함', async () => {
    const g = (r: () => unknown): { call: jest.Mock } => ({ call: jest.fn(async () => r()) });
    const nf = g(() => {
      throw new GraphError(404, 'nf');
    });
    const a = await checkTeamId(nf as never, T1);
    expect(a.ok).toBe(false);
    expect(a.note).toContain('찾지 못했습니다');
    expect(nf.call.mock.calls[0][1]).toBe(`/groups/${T1}?$select=id,displayName,resourceProvisioningOptions`);
    const t = g(() => ({}));
    const b = await checkTeamId(t as never, T2, LINK);
    expect(b.ok).toBe(false);
    expect(b.note).toContain('tenantId');
    expect(t.call).not.toHaveBeenCalled();
    const team = await checkTeamId(g(() => ({ id: T1, displayName: '교직원 팀', resourceProvisioningOptions: ['Team'] })) as never, T1);
    expect(team).toEqual({ ok: true, name: '교직원 팀', note: undefined });
    const grp = await checkTeamId(g(() => ({ id: T1, displayName: '메일 그룹', resourceProvisioningOptions: [] })) as never, T1);
    expect(grp.ok).toBe(true);
    expect(grp.note).toContain('팀이 아닌 그룹');
    const err = await checkTeamId(
      g(() => {
        throw new GraphError(503, 'busy');
      }) as never,
      T1
    );
    expect(err.ok).toBe(true);
    expect(err.note).toContain('확인하지 못했지만');
  });
});

describe('R12U-8·R12U-12·R13U-5 관리 화면', () => {
  const data = (list: { id: string; name?: string }[], changes?: unknown): unknown => ({
    settings: { noStudentTeams: list, changes },
    me: { displayName: '관리자' },
    settingsLoc: {}
  });
  it('최근 변경 보임, 빼기 머리 칸은 화면 읽기용 이름, 빼기는 확인창(취소하면 그대로), 뺀 뒤 글은 앱을 다시 연 뒤 풀림', async () => {
    await mount(
      <AdminNoStudentTeams
        graph={{} as never}
        data={data([{ id: T1, name: '교직원 팀' }], { noStudentTeams: { by: '관리자', at: '2026-03-02T01:00:00Z' } }) as never}
        onSettings={() => undefined}
      />
    );
    expect((document.body.querySelector('[data-last-change]') as HTMLElement).textContent).toContain('최근 변경: 관리자');
    const ths = Array.from(document.body.querySelectorAll('thead th'));
    expect(ths[2].textContent).toBe('빼기');
    const rowBtn = btn('빼기')!;
    expect(rowBtn.getAttribute('aria-label')).toBe('교직원 팀 빼기');
    await click(rowBtn);
    expect(body()).toContain("'교직원 팀' 팀을 목록에서 뺄까요?");
    expect(body()).toContain('선생님이 학생을 넣을 수 있습니다');
    await click(btn('취소')!);
    expect(saveMock).not.toHaveBeenCalled();
    // 닫히는 동안(사라지는 효과)이 끝난 뒤 다시 연다
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 500));
    });
    await click(host.querySelector('tbody button') as HTMLElement);
    const ok = buttons().filter((b) => (b.textContent || '').trim() === '빼기' && !host.contains(b));
    expect(ok.length).toBeGreaterThan(0);
    await click(ok[ok.length - 1]);
    expect(saveMock).toHaveBeenCalledTimes(1);
    expect(body()).toContain('앱을 닫았다 다시 연 뒤부터');
  });

  it('팀 링크를 붙이면 id 칸에 groupId, 더하기는 실제 팀을 읽고 이름 메모를 채워 저장, 더한 팀은 바로 막는다는 글', async () => {
    const call = jest.fn(async () => ({ id: T1, displayName: '교직원 팀', resourceProvisioningOptions: ['Team'] }));
    const onSettings = jest.fn();
    await mount(<AdminNoStudentTeams graph={{ call } as never} data={data([]) as never} onSettings={onSettings} />);
    const input = document.body.querySelector('input') as HTMLInputElement;
    await type(input, LINK);
    expect(input.value).toBe(T1);
    expect(body()).not.toContain('팀 id 모양');
    await click(btn('더하기')!);
    expect(call).toHaveBeenCalledTimes(1);
    expect((saveMock.mock.calls[0][2] as { noStudentTeams: unknown }).noStudentTeams).toEqual([{ id: T1, name: '교직원 팀' }]);
    expect(body()).toContain('넣기 직전에 이 목록을 다시 읽어 바로 막고');
    expect(onSettings).toHaveBeenCalled();
  });

  it('테넌트 id를 넣으면 저장하지 않고 알림', async () => {
    const call = jest.fn(async () => {
      throw new GraphError(404, 'nf');
    });
    await mount(<AdminNoStudentTeams graph={{ call } as never} data={data([]) as never} onSettings={() => undefined} />);
    await type(document.body.querySelector('input') as HTMLInputElement, T2);
    await click(btn('더하기')!);
    expect(saveMock).not.toHaveBeenCalled();
    expect(body()).toContain('tenantId= 뒤 값이 아님');
  });
});

// ---------------------------------------------------------------- R13C-4 엄격 판정

const meName = (o: Partial<IMyName> = {}): IMyName => ({ name: '가선생', base: '가선생', unknown: false, homonyms: [], ...o });

describe('R13C-4 분반 명단의 단체 채팅·팀 넣기는 엄격 판정', () => {
  it('cellPermission: 이름마다 엄격 판정, 한 명이라도 나면 됨. 같은 이름이면 막고 까닭, 읽는 중이면 loading', () => {
    expect(cellPermission('가선생', meName()).ok).toBe(true);
    expect(cellPermission('나선생, 가선생', meName()).ok).toBe(true);
    expect(cellPermission('나선생', meName())).toEqual({ ok: false });
    expect(cellPermission('가선생', meName({ homonyms: ['가선생'], unknown: true }))).toEqual({ ok: false, why: 'homonym', name: '가선생' });
    expect(cellPermission('가선생', meName({ acct: 'loading' }))).toEqual({ ok: false, why: 'loading', name: '가선생' });
    expect(cellPermission('가선생(물리)', meName({ confirmed: ['가선생(물리)'], homonyms: ['가선생'] })).ok).toBe(true);
    expect(cellPermission('가선생(화학)', meName({ confirmed: ['가선생(물리)'], homonyms: ['가선생'] })).why).toBe('paren');
  });

  const st = (n: number): ITTStudent => ({ id: `203${String(n).padStart(2, '0')}`, grade: 2, cls: 3, num: n, name: `학생${n}`, email: mail(n), courses: [] });
  const course: ICourse = {
    key: 'k1',
    grade: 2,
    block: 'A',
    section: 3,
    subject: '물리학Ⅰ',
    short: '물리',
    teacher: '가선생',
    room: '201',
    course: '물리학Ⅰ(3)',
    remark: '',
    students: [st(1), st(2)]
  };
  const draw = async (perm?: { ok: boolean; why?: 'homonym' | 'loading' }): Promise<void> => {
    await mount(
      <CourseDetail
        c={course}
        mine
        perm={perm}
        openStudent={() => undefined}
        openClass={() => undefined}
        copy={async () => undefined}
        graph={{ call: jest.fn(), askScopes: jest.fn() } as never}
        me={{ id: 'me-id', displayName: '가선생', mail: 'me@school.example', userPrincipalName: 'me@school.example' } as never}
        blocked={[]}
      />
    );
  };
  it("내 수업으로 보여도(같은 이름 'shared') 엄격 판정이 아니면 두 단추 대신 안내", async () => {
    await draw({ ok: false, why: 'homonym' });
    expect(btn('팀에 구성원 넣기')).toBeUndefined();
    expect(body()).not.toContain('팀즈 단체 채팅 열기');
    expect((document.body.querySelector('[data-homonym-deny]') as HTMLElement).textContent).toBe(COURSE_HOMONYM_DENY_MSG);
  });
  it('계정 목록을 읽는 중이면 확인 중 안내', async () => {
    await draw({ ok: false, why: 'loading' });
    expect(body()).toContain(ACCOUNTS_LOADING_MSG);
    expect(btn('팀에 구성원 넣기')).toBeUndefined();
  });
  it('엄격 판정이 나면 두 단추', async () => {
    await draw({ ok: true });
    expect(btn('팀에 구성원 넣기')).toBeTruthy();
    expect(document.body.querySelector('[data-homonym-deny]')).toBeNull();
  });
  it('LookupView가 학교 계정 목록까지 본 엄격 판정을 넘긴다', () => {
    const src = readRoot('src/webparts/reportSorter/components/LookupView.tsx');
    expect(src).toContain('const who = React.useMemo(() => permissionWho(data, { school }), [data, school]);');
    expect(src).toContain('perm={(c) => cellPermission(c.teacher, who)}');
    expect(src).toContain('perm={props.perm ? props.perm(sel) : undefined}');
  });
});

// ---------------------------------------------------------------- R13C-5 학생 판정 하나

describe('R13C-5 학생 판정 하나 · 동기화 미리 보기도 막음', () => {
  it('isStudentAccount = isStudentUpn(한 함수): 학번 모양만 학생, 숫자로 시작하는 교직원 별칭은 아님', () => {
    expect(upnFromAccounts).toBe(upnFromGroups);
    for (const [u, want] of [
      ['26_10415@school.kr', true],
      ['10415@school.kr', true],
      [' 315@school.kr ', true],
      ['2026office@school.kr', false],
      ['123456@school.kr', false],
      ['teacher@school.kr', false],
      ['', false]
    ] as [string, boolean][]) {
      expect(isStudentAccount(u)).toBe(want);
      expect(upnFromGroups(u)).toBe(want);
    }
    expect(isStudentAccount(undefined)).toBe(false);
  });

  const H = ['이름', '메일', '부서', '직책', '내선', '사무실', '성', '이름(성 빼고)', '표시 이름'];
  const user = (o: Partial<IAcctUser>): IAcctUser => ({
    id: 'u1',
    displayName: '선생1',
    mail: 'tch1@school.kr',
    userPrincipalName: 'tch1@school.kr',
    department: '교무부',
    jobTitle: '교사',
    businessPhones: ['100'],
    officeLocation: '본관',
    accountEnabled: true,
    onPremisesSyncEnabled: null,
    ...o
  });
  it('로그인 주소는 교직원 모양이어도 메일이 학생 모양이면 미리 보기에서 막음(실행 때 실패로 나오지 않게)', () => {
    const plan = (u: IAcctUser, rowMail: string): string[] =>
      buildAcctPlan(parseAcctSheets([{ name: ACCT_SHEET, rows: [H, ['선생1', rowMail, '행정실', '교사', '100', '본관', '', '', '']] }]), [u])
        .issues.filter((x) => x.level === 'error')
        .map((x) => x.text);
    expect(plan(user({ mail: '10415@school.kr' }), '10415@school.kr').join(' ')).toContain('학생 계정이라 바꾸지 않습니다');
    expect(plan(user({ mail: '10415@school.kr' }), 'tch1@school.kr').join(' ')).toContain('학생 계정이라 바꾸지 않습니다');
    expect(plan(user({}), 'tch1@school.kr').join(' ')).not.toContain('학생 계정');
  });
});

// ---------------------------------------------------------------- R13F-6 실행기

describe('R13F-6 실행기가 설정 파일의 금지 목록도 읽음', () => {
  it('No-Student-Rule이 설정 파일 noStudentTeams(id 또는 {id})를 읽어 합침(실제 흐름은 r14g3Runner 시험)', () => {
    expect(GRAPH_RUNBOOK_VERSION).toBe(27);
    expect(GRAPH_RUNBOOK_SCRIPT).toContain('function Settings-NoStudent()');
    expect(GRAPH_RUNBOOK_SCRIPT).toContain('$st = Read-JsonFile $script:cfg.settingsFolderId $FILE_SETTINGS');
    expect(GRAPH_RUNBOOK_SCRIPT).toContain("Has-Key $st.body 'noStudentTeams'");
    expect(GRAPH_RUNBOOK_SCRIPT).toContain("elseif ($null -ne $x -and (Has-Key $x 'id')) { $v = [string]$x.id }");
    // 15회차 R15C-6: 못 읽은 까닭을 글로 돌려줌(설정 파일·보호값)
    expect(GRAPH_RUNBOOK_SCRIPT).toContain("try { $ids += @(Settings-NoStudent) } catch { $unread = 'no-student team list unreadable' }");
    const rule = GRAPH_RUNBOOK_SCRIPT.slice(GRAPH_RUNBOOK_SCRIPT.indexOf('function No-Student-Rule('));
    expect(rule.indexOf('$ids += @(Settings-NoStudent)')).toBeLessThan(rule.indexOf('$listed = ($ids -contains (Low $gid))'));
  });
});
