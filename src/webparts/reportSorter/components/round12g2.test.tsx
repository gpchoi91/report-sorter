/**
 * @jest-environment jsdom
 */
/**
 * 12회차 g2 시험(팀에 구성원 넣기 창·권한). 가짜 Graph·가짜 MSAL 창만 쓰고 실제 Teams·Graph·학교 시스템에는 보내지 않는다. 계정은 지어낸 값.
 *  R12C-1·R12F-3  권한: 팀 넣기 묶음은 채널 동의 처리로 가지 않고, 관리자 동의 안내(TeamMember.ReadWrite.All) 뒤 창을 다시 띄우지 않음.
 *                 실제 판정 함수(scopeConsent.getTokenWithConsent·ConsentGate, web/auth가 쓰는 것)를 부른다
 *  R12U-1·R12F-8·R12C-8  분반 명단의 단체 채팅·팀 넣기는 내 수업 분반에만
 *  R12U-2  창 폭·팀 이름 다 보이기·고른 팀 이름 한 줄
 *  R12U-6  '0명 넣기' 대신 '넣기', 모두 이미 있으면 '닫기'만
 *  R12C-7  사용 기록(팀 이름과 수만, 학생 계정 없음)
 *  R12C-9  결과를 순서로 맞추지 않음, '이미 있음'은 실패 아님, 종류를 못 읽은 팀은 따로 알리고 다시 확인
 *  R12F-10 학생 명단에 없는 학생(전출 등)은 'MS 계정 없음'과 따로
 *  낮음: R12U-7 결과 줄, R12U-8 포커스·읽힘, R12U-9 말투, R12U-11 나눈 까닭, R12U-15 보관한 팀, R12U-16 꺼진 단추 모양
 */
import * as React from 'react';
import * as fs from 'fs';
import * as path from 'path';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { TeamAddButton, teamAddAuditDetail } from './CourseTeamTools';
import { CourseDetail } from './LookupView';
import * as auditMod from '../services/audit';
import { CHANNEL_SCOPES } from '../services/enrollment';
import { GraphError } from '../services/graph';
import { ConsentGate, IConsentRules, consentGroupOf, getTokenWithConsent, teamMemberConsentRules } from '../services/scopeConsent';
import {
  CLASS_TEAM_NOTE,
  IAddResult,
  TEAM_CONSENT_NOTICE,
  TEAM_MEMBER_SCOPES,
  addTeamMembers,
  isTeamPermError,
  listClassTeams,
  planAdd,
  planLine,
  resultLine,
  teamConsentText,
  teamErrorText,
  teamStoppedText
} from '../services/teamMembers';
import { GROUP_CHAT_MAX_OTHERS, groupChatLinks, groupChatNote } from '../services/teamsChat';
import { buildTimetable, ICourse, ITTStudent } from '../services/timetable';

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

// ---------------------------------------------------------------- 권한(R12C-1·R12F-3)

/** 채널 묶음 규칙(글은 web/auth의 채널 글 대신 알아보기 쉬운 표시. 멈춤 규칙은 web/auth와 같게 2번) */
const channelRules: IConsentRules = {
  admin: () => 'CHANNEL-ADMIN',
  stopped: () => 'CHANNEL-STOPPED',
  declined: 'CHANNEL-DECLINED',
  notice: 'CHANNEL-NOTICE',
  declineStops: 2
};
const newGate = (): ConsentGate => new ConsentGate({ channel: channelRules, teamMember: teamMemberConsentRules() });

/** 가짜 MSAL: 조용히 받기는 늘 실패(아직 동의 없음), 창은 popupErr를 던짐(없으면 토큰) */
function msal(gate: ConsentGate, popupErr?: () => unknown): { ask: (scopes: string[]) => Promise<string>; popups: string[][]; notes: (string | undefined)[] } {
  const popups: string[][] = [];
  const notes: (string | undefined)[] = [];
  const ask = (scopes: string[]): Promise<string> =>
    getTokenWithConsent(scopes, {
      gate,
      channelScopes: CHANNEL_SCOPES,
      silent: async () => {
        throw Object.assign(new Error('interaction_required'), { errorCode: 'interaction_required' });
      },
      popup: async () => {
        popups.push(scopes);
        if (popupErr) throw popupErr();
        return 'token';
      },
      notify: (t) => notes.push(t),
      popupBlockedText: 'POPUP-BLOCKED',
      scopeDeclinedText: 'SCOPE-DECLINED',
      authError: (e) => Object.assign(new Error('AUTH'), { cause: e })
    });
  return { ask, popups, notes };
}
const cancelled = (): unknown => Object.assign(new Error('User cancelled the flow.'), { errorCode: 'user_cancelled' });
const needAdmin = (): unknown => Object.assign(new Error('AADSTS90094: The grant requires admin permission.'), { errorCode: 'consent_required' });
const caught = async (p: Promise<unknown>): Promise<Error & { consentGroup?: string; plain?: boolean }> => {
  try {
    await p;
  } catch (e) {
    return e as Error & { consentGroup?: string };
  }
  throw new Error('오류가 나야 함');
};

describe('R12C-1·R12F-3 팀 넣기 권한은 채널 동의 처리와 따로', () => {
  it('묶음 판정: 팀 넣기(Team.ReadBasic.All이 함께 있어도) / 채널 / 그 밖', () => {
    expect(consentGroupOf(TEAM_MEMBER_SCOPES, CHANNEL_SCOPES)).toBe('teamMember');
    expect(consentGroupOf(CHANNEL_SCOPES, CHANNEL_SCOPES)).toBe('channel');
    expect(consentGroupOf(['https://graph.microsoft.com/Team.ReadBasic.All'], CHANNEL_SCOPES)).toBe('channel');
    expect(consentGroupOf(['https://graph.microsoft.com/Sites.Manage.All'], CHANNEL_SCOPES)).toBe('other');
    expect(consentGroupOf(['TeamMember.ReadWrite.All'], CHANNEL_SCOPES)).toBe('teamMember');
  });

  it("창을 두 번 닫으면 멈춤: 두 번 닫음 글(14회차: 승인 필요 글과 다름, Entra 경로는 복사 글로), 채널은 그대로(13회차: 처음 닫기는 한 번 더 물음)", async () => {
    const gate = newGate();
    const m = msal(gate, cancelled);
    await caught(m.ask(TEAM_MEMBER_SCOPES));
    expect(gate.stopOf('teamMember')).toBeUndefined();
    const e = await caught(m.ask(TEAM_MEMBER_SCOPES));
    expect(e.consentGroup).toBe('teamMember');
    expect(e.plain).toBe(true);
    // 14회차 R14U-2: 두 번 닫음은 승인 필요(teamConsentText)와 다른 글. 관리자 위치·권한 이름은 창 안 글에 넣지 않음
    expect(e.message).toBe(teamStoppedText());
    expect(e.message).not.toBe(teamConsentText());
    expect(e.message).toContain('두 번 닫아');
    expect(e.message).toContain('앱을 닫았다 다시 열 때까지');
    expect(e.message).not.toContain('client-123');
    expect((e as { consentKind?: string }).consentKind).toBe('stopped');
    expect(e.message).not.toContain('CHANNEL');
    // 창 앞 안내 막대: 승인 필요면 창을 닫으라고 하고, 끝나면 닫힘
    expect(m.notes).toEqual([TEAM_CONSENT_NOTICE, undefined, TEAM_CONSENT_NOTICE, undefined]);
    expect(TEAM_CONSENT_NOTICE).toContain('관리자 승인 필요');
    expect(gate.stopOf('teamMember')).toBe('declined');
    expect(gate.stopOf('channel')).toBeUndefined();
    // 화면 글: 동의 처리가 만든 글 그대로(관리자 위치·권한 이름), 권한 오류로 봄(팀 목록에서 삼키지 않음)
    expect(isTeamPermError(e)).toBe(true);
    expect(teamErrorText(e)).toBe(e.message);
  });

  it('멈춘 뒤에는 같은 단추를 눌러도 창을 다시 띄우지 않음. 채널 보내기는 창을 그대로 띄움', async () => {
    const gate = newGate();
    const m = msal(gate, cancelled);
    await caught(m.ask(TEAM_MEMBER_SCOPES));
    await caught(m.ask(TEAM_MEMBER_SCOPES));
    const again = await caught(m.ask(TEAM_MEMBER_SCOPES));
    expect(m.popups).toHaveLength(2);
    expect(again.message).toBe(teamStoppedText());
    // 채널: 팀 넣기 멈춤과 상관없이 창을 띄우고, 채널 규칙(첫 거절은 다시 해 볼 수 있음)대로
    const ch = await caught(m.ask(CHANNEL_SCOPES));
    expect(m.popups).toHaveLength(3);
    expect(ch.message).toBe('CHANNEL-DECLINED');
    expect(ch.consentGroup).toBe('channel');
    expect(gate.stopOf('channel')).toBeUndefined();
  });

  it('승인 필요 오류(AADSTS90094)도 같은 안내로 멈춤', async () => {
    const gate = newGate();
    const m = msal(gate, needAdmin);
    const e = await caught(m.ask(TEAM_MEMBER_SCOPES));
    expect(e.message).toBe(teamConsentText());
    expect(gate.stopOf('teamMember')).toBe('admin');
    await caught(m.ask(TEAM_MEMBER_SCOPES));
    expect(m.popups).toHaveLength(1);
  });

  it('반대로 채널에서 관리자 승인 필요가 와도 팀 넣기 창은 막지 않음(관리자 동의 뒤에는 조용히)', async () => {
    const gate = newGate();
    const bad = msal(gate, needAdmin);
    expect((await caught(bad.ask(CHANNEL_SCOPES))).message).toBe('CHANNEL-ADMIN');
    expect(gate.stopOf('channel')).toBe('admin');
    const good = msal(gate);
    await expect(good.ask(TEAM_MEMBER_SCOPES)).resolves.toBe('token');
    expect(good.popups).toHaveLength(1);
    expect(gate.stopOf('teamMember')).toBeUndefined();
  });

  it('채널 규칙은 예전 그대로: 두 번 거절이면 멈춤, 팝업 차단은 멈추지 않음', async () => {
    const gate = newGate();
    const m = msal(gate, cancelled);
    expect((await caught(m.ask(CHANNEL_SCOPES))).message).toBe('CHANNEL-DECLINED');
    expect((await caught(m.ask(CHANNEL_SCOPES))).message).toBe('CHANNEL-STOPPED');
    expect((await caught(m.ask(CHANNEL_SCOPES))).message).toBe('CHANNEL-STOPPED');
    expect(m.popups).toHaveLength(2);
    const g2 = newGate();
    const blocked = msal(g2, () => Object.assign(new Error('popup_window_error'), { errorCode: 'popup_window_error' }));
    // 15회차 R15U-1: 팀 넣기 묶음의 팝업 차단은 창 안 해요체 글('권한 확인 다시'), 멈춤으로 세지 않음은 그대로
    expect((await caught(blocked.ask(TEAM_MEMBER_SCOPES))).message).toBe(teamMemberConsentRules().blocked);
    expect((await caught(blocked.ask(TEAM_MEMBER_SCOPES))).message).toBe(teamMemberConsentRules().blocked);
    expect((await caught(blocked.ask(CHANNEL_SCOPES))).message).toBe('POPUP-BLOCKED');
    expect(blocked.popups).toHaveLength(3);
    expect(g2.stopOf('teamMember')).toBeUndefined();
  });

  it('web/auth.ts가 이 판정을 쓴다(묶음 판정·팀 넣기 규칙·멈춤 상태를 묶음마다)', () => {
    const a = readRoot('web/auth.ts');
    expect(a).toContain('return getTokenWithConsent(scopes, {');
    expect(a).toContain('teamMember: teamMemberConsentRules(inTeams)');
    expect(a).toContain("return consentGroupOf(scopes, CHANNEL_GRAPH_SCOPES) === 'channel';");
    expect(a).not.toContain('this.channelStop');
    expect(a).not.toContain('channelDeclines');
  });

  it("창: 관리자 동의 전에는 안내만, 세 번째 누름에 승인 창이 다시 뜨지 않음(13회차: 처음 닫기는 한 번 더 물음)", async () => {
    const gate = newGate();
    const m = msal(gate, cancelled);
    const g = { askScopes: (s: string[]) => m.ask(s).then(() => undefined), call: jest.fn() };
    await mount(<TeamAddButton graph={g as never} emails={[mail(1)]} myId="me-id" title="물리학 (2-3)" blocked={[]} feature="lookup" />);
    await click(btn('팀에 구성원 넣기')!);
    // 14회차 R14U-5: 첫 닫기는 창 안 '권한 확인 다시'로
    expect(body()).toContain('Microsoft 권한 확인 창이 닫혔어요');
    expect(btn('권한 확인 다시')).toBeDefined();
    expect(g.call).not.toHaveBeenCalled();
    await click(btn('취소')!);
    await click(btn('팀에 구성원 넣기')!);
    expect(m.popups).toHaveLength(2);
    expect(body()).toContain('다시 열 때까지 창을 띄우지 않아요');
    await click(btn('취소')!);
    await click(btn('팀에 구성원 넣기')!);
    expect(m.popups).toHaveLength(2);
    expect(body()).toContain('다시 열 때까지 창을 띄우지 않아요');
  });
});

// ---------------------------------------------------------------- 가짜 Graph(팀 넣기 창·서비스)

interface IFake {
  specs?: { [id: string]: unknown };
  members?: string[];
  addFail?: (body: unknown, p: string) => unknown;
}
function fakeGraph(o: IFake = {}): { g: { call: jest.Mock; askScopes: jest.Mock }; calls: { method: string; path: string; body?: unknown }[] } {
  const calls: { method: string; path: string; body?: unknown }[] = [];
  const specs: { [id: string]: unknown } = o.specs || { t1: { id: 't1', specialization: 'educationClass' } };
  const askScopes = jest.fn(async () => undefined);
  const call = jest.fn(async (method: string, p: string, b?: unknown) => {
    calls.push({ method, path: p, body: b });
    if (p.indexOf('/me/joinedTeams') === 0)
      return { value: Object.keys(specs).map((id) => ({ id, displayName: `2026 물리학Ⅰ 2학년 ${id === 't1' ? '3' : id}반 수업 팀(아주 긴 이름이라 끝이 잘리기 쉬움)` })) };
    if (p.indexOf('/me/ownedObjects') === 0) return { value: Object.keys(specs).map((id) => ({ id })) };
    const sp = /^\/teams\/([^/?]+)\?\$select=id,displayName,specialization,isArchived$/.exec(p);
    if (sp) {
      const v = specs[sp[1]];
      if (v instanceof Error) throw v;
      return v;
    }
    if (method === 'GET' && /^\/teams\/[^/]+\/members$/.test(p)) return { value: (o.members || []).map((email) => ({ email })) };
    if (method === 'POST') {
      if (o.addFail) return o.addFail(b, p);
      if (/\/members\/add$/.test(p)) return { value: (b as { values: unknown[] }).values.map(() => ({ userId: 'u', error: null })) };
      return {};
    }
    throw new Error(`예상하지 못한 요청 ${method} ${p}`);
  });
  return { g: { call, askScopes }, calls };
}
const pickTeam = async (text: string): Promise<void> => {
  const dd = document.body.querySelector('.ms-Dropdown') as HTMLElement;
  await act(async () => {
    dd.click();
  });
  const opt = Array.from(document.body.querySelectorAll('[role="option"]')).find((b) => (b.textContent || '').indexOf(text) >= 0) as HTMLElement;
  await click(opt);
};

// ---------------------------------------------------------------- R12C-9 결과 맞추기

describe('R12C-9 결과를 순서로 맞추지 않음, 이미 있음은 실패 아님', () => {
  it('members/add 결과에 오류가 있으면(순서 보장 없음) 그 묶음을 한 명씩 다시: 실제로 실패한 학생만 실패, 앞 요청으로 들어간 학생은 성공', async () => {
    // 결과는 [mail2 오류, mail1 성공, mail3 성공] 순서로 옴(학생 순서와 다름). 순서로 맞추면 mail1이 실패로 보임
    const { g, calls } = fakeGraph({
      addFail: (b, p) => {
        if (/\/add$/.test(p)) return { value: [{ userId: 'id2', error: { code: 'NotFound' } }, { userId: 'id1', error: null }, { userId: 'id3', error: null }] };
        const who = (b as Record<string, string>)['user@odata.bind'];
        if (who.indexOf(mail(2)) >= 0) throw new GraphError(404, 'Not found', 'Request_ResourceNotFound');
        throw new GraphError(409, 'Member already exists', 'Conflict');
      }
    });
    const r = await addTeamMembers(g as never, 't1', [mail(1), mail(2), mail(3)], []);
    expect(calls.filter((c) => c.path === '/teams/t1/members')).toHaveLength(3);
    expect(r).toEqual({ ok: 2, already: 0, failed: [{ email: mail(2), why: '학교 계정을 찾지 못함' }], stopped: false });
    expect(resultLine(r)).toBe('성공 2명 · 실패 1명 (학교 계정을 찾지 못함 1명)');
  });

  it('시간 초과·502로 묶음이 실패한 뒤 다시 넣을 때 이미 있음 = 앞 요청으로 들어감 → 성공', async () => {
    for (const err of [new GraphError(0, '시간 초과', 'timeout'), new GraphError(502, 'Bad Gateway')]) {
      const { g } = fakeGraph({
        addFail: (_b, p) => {
          if (/\/add$/.test(p)) throw err;
          throw new GraphError(400, 'One or more members are already in the team', 'BadRequest');
        }
      });
      const r = await addTeamMembers(g as never, 't1', [mail(1), mail(2)], []);
      expect(r).toEqual({ ok: 2, already: 0, failed: [], stopped: false });
    }
  });

  it('아무도 안 들어간 400 뒤 이미 있음 = 원래 팀에 있던 학생 → 실패가 아니라 이미 있음(초록 결과)', async () => {
    const { g } = fakeGraph({
      addFail: (b, p) => {
        if (/\/add$/.test(p)) throw new GraphError(400, 'Bad Request', 'BadRequest');
        if ((b as Record<string, string>)['user@odata.bind'].indexOf(mail(1)) >= 0) throw new GraphError(409, 'exists', 'Conflict');
        return {};
      }
    });
    const r = await addTeamMembers(g as never, 't1', [mail(1), mail(2)], []);
    expect(r).toEqual({ ok: 1, already: 1, failed: [], stopped: false });
    expect(resultLine(r)).toBe('성공 1명 · 이미 있음 1명');
  });

  it("'없는 사용자'(does not exist)는 이미 있음으로 보지 않음", async () => {
    const { g } = fakeGraph({
      addFail: (_b, p) => {
        if (/\/add$/.test(p)) throw new GraphError(400, 'Bad Request');
        throw new GraphError(400, 'User does not exist', 'Request_BadRequest');
      }
    });
    const r = await addTeamMembers(g as never, 't1', [mail(1)], []);
    expect(r.ok).toBe(0);
    expect(r.failed).toHaveLength(1);
  });

  it('종류를 읽다가 잠시 오류가 난 팀은 빼되 따로 알리고(수업 팀이 없다고 하지 않음) 다시 확인', async () => {
    const specs: { [id: string]: unknown } = { t1: new GraphError(504, 'Gateway Timeout'), t2: { id: 't2', specialization: 'educationStaff' } };
    const { g } = fakeGraph({ specs });
    const l = await listClassTeams(g as never, 'me-id', []);
    expect(l.teams).toEqual([]);
    expect(l.unknown.map((t) => t.id)).toEqual(['t1']);
    expect(l.skipped).toBe(1);
    await mount(<TeamAddButton graph={g as never} emails={[mail(1)]} myId="me-id" title="물리학 (2-3)" blocked={[]} feature="lookup" />);
    await click(btn('팀에 구성원 넣기')!);
    expect(body()).toContain('잠시 오류로 수업 팀인지 확인하지 못한 팀이 1개 있어요');
    // 다시 확인: 이번에는 읽힘 → 고를 수 있음
    specs.t1 = { id: 't1', specialization: 'educationClass' };
    await click(btn('다시 확인')!);
    expect(body()).not.toContain('확인하지 못한 팀');
    expect(document.body.querySelector('.ms-Dropdown')).toBeTruthy();
    expect(g.askScopes).toHaveBeenCalledTimes(2);
  });

  it('R12U-15 보관한 수업 팀은 목록에서 빼고, 넣기 직전 보관이면 넣지 않음', async () => {
    const { g, calls } = fakeGraph({ specs: { t1: { id: 't1', specialization: 'educationClass', isArchived: true }, t2: { id: 't2', specialization: 'educationClass' } } });
    const l = await listClassTeams(g as never, 'me-id', []);
    expect(l.teams.map((t) => t.id)).toEqual(['t2']);
    expect(l.skipped).toBe(1);
    await expect(addTeamMembers(g as never, 't1', [mail(1)], [])).rejects.toThrow('보관한 팀');
    expect(calls.some((c) => c.method === 'POST')).toBe(false);
  });
});

// ---------------------------------------------------------------- 창(R12U-2·R12U-6·R12U-7·R12U-8·R12U-9·R12C-7)

describe('팀 넣기 창', () => {
  it('R12U-6 팀을 고르기 전에는 \'넣기\'(0명 아님), R12U-2 넓은 창·고른 팀 이름 한 줄·줄바꿈, R12U-8 읽히는 계획 줄', async () => {
    const { g } = fakeGraph({ members: [mail(1)] });
    await mount(<TeamAddButton graph={g as never} emails={[mail(1), mail(2), mail(3)]} myId="me-id" title="물리학 (2-3)" blocked={[]} feature="lookup" />);
    await click(btn('팀에 구성원 넣기')!);
    expect(btn('넣기')!.disabled).toBe(true);
    expect(btn('0명 넣기')).toBeUndefined();
    // 사용자가 고른 모양: 제목·고르기 칸 이름·결정한 문장
    expect(body()).toContain('팀에 구성원 넣기');
    expect(body()).toContain('내가 소유자인 수업 팀');
    expect(body()).toContain(CLASS_TEAM_NOTE);
    const main = document.body.querySelector('.ms-Dialog-main') as HTMLElement;
    expect(main.className + (main.getAttribute('style') || '')).toBeTruthy();
    await pickTeam('3반 수업 팀');
    const line = document.body.querySelector('[data-plan-line]') as HTMLElement;
    expect(line.getAttribute('role')).toBe('status');
    expect(line.querySelector('b')!.textContent).toBe('2026 물리학Ⅰ 2학년 3반 수업 팀(아주 긴 이름이라 끝이 잘리기 쉬움)');
    expect(line.textContent).toContain('3명 중 2명 새로 넣음 · 1명은 이미 있음');
    expect(btn('2명 넣기')!.disabled).toBe(false);
    expect(btn('취소')).toBeTruthy();
    // 고른 값 칸도 줄을 바꿔 다 보임(말줄임 없음)
    const title = document.body.querySelector('.ms-Dropdown-title span') as HTMLElement;
    expect(title.style.whiteSpace).toBe('normal');
    expect(title.textContent).toContain('끝이 잘리기 쉬움');
  });

  it('팀 고르기 칸·펼친 목록의 줄 높이는 글자의 1.4배(1.4px가 되면 팀 이름이 가려짐)', async () => {
    const { g } = fakeGraph({ members: [mail(1)] });
    await mount(<TeamAddButton graph={g as never} emails={[mail(1), mail(2)]} myId="me-id" title="물리학 (2-3)" blocked={[]} feature="lookup" />);
    await click(btn('팀에 구성원 넣기')!);
    // Fluent가 문서에 실제로 넣은 규칙에서, 그 요소의 class에 걸린 줄 높이를 모은다
    const lineHeights = (el: HTMLElement): string[] =>
      Array.from(document.styleSheets)
        .reduce<CSSRule[]>((all, s) => all.concat(Array.from(s.cssRules)), [])
        .filter((r) => Array.from(el.classList).some((c) => (r as CSSStyleRule).selectorText === `.${c}`))
        .map((r) => (r as CSSStyleRule).style.getPropertyValue('line-height'))
        .filter((v) => !!v);
    const dd = document.body.querySelector('.ms-Dropdown') as HTMLElement;
    expect(lineHeights(dd.querySelector('.ms-Dropdown-title') as HTMLElement)).toEqual(['1.4']);
    await act(async () => {
      dd.click();
    });
    const names = Array.from(document.body.querySelectorAll<HTMLElement>('.ms-Dropdown-optionText'));
    expect(names.length).toBeGreaterThan(0);
    names.forEach((n) => expect(lineHeights(n)).toEqual(['1.4']));
  });

  it('창 폭은 Confirm 창과 같은 min(520px, …)', () => {
    const src = readRoot('src/webparts/reportSorter/components/CourseTeamTools.tsx');
    expect(src).toContain('maxWidth="min(520px, calc(100% - 32px))"');
  });

  it('R12U-6 모두 이미 팀에 있으면 안내와 \'닫기\'만(꺼진 \'0명 넣기\' 없음)', async () => {
    const { g } = fakeGraph({ members: [mail(1), mail(2)] });
    await mount(<TeamAddButton graph={g as never} emails={[mail(1), mail(2)]} myId="me-id" title="2학년 3반" blocked={[]} feature="myclass" folder />);
    await click(btn('👥 팀에 구성원 넣기')!);
    await pickTeam('3반 수업 팀');
    expect(body()).toContain('2명 중 0명 새로 넣음 · 2명은 이미 있음');
    expect(body()).toContain('모두 이미 이 팀에 있어요. 넣을 학생이 없어요.');
    expect(buttons().some((b) => /명 넣기|^넣기$/.test((b.textContent || '').trim()))).toBe(false);
    expect(btn('닫기')).toBeTruthy();
    expect(btn('취소')).toBeUndefined();
  });

  it('R12C-7 넣은 뒤 사용 기록(기능 key·팀 이름·수만, 학생 계정·이름 없음), R12U-8 닫기에 포커스, 초록 결과', async () => {
    const spy = jest.spyOn(auditMod, 'audit').mockImplementation(() => undefined);
    const { g } = fakeGraph({ members: [] });
    await mount(<TeamAddButton graph={g as never} emails={[mail(1), mail(2)]} myId="me-id" title="물리학 (2-3)" blocked={[]} feature="lookup" />);
    await click(btn('팀에 구성원 넣기')!);
    await pickTeam('3반 수업 팀');
    await click(btn('2명 넣기')!);
    expect(body()).toContain('성공 2명');
    expect(body()).not.toContain('실패 0명');
    expect(document.body.querySelector('.ms-MessageBar--success')).toBeTruthy();
    expect(spy).toHaveBeenCalledTimes(1);
    const [feature, action, count, detail] = spy.mock.calls[0];
    expect([feature, action, count]).toEqual(['lookup', '팀에 구성원 넣기', 2]);
    expect(detail).toContain('2026 물리학Ⅰ 2학년 3반');
    expect(detail).toContain('물리학 (2-3)');
    expect(detail).toContain('성공 2');
    expect(JSON.stringify(spy.mock.calls)).not.toContain('school.example');
    expect(document.activeElement && (document.activeElement.textContent || '').trim()).toBe('닫기');
  });

  it('우리 반은 기능 key myclass로 남김, 기록 글에 계정 없음', () => {
    const r: IAddResult = { ok: 3, already: 1, failed: [{ email: mail(9), why: '학교 계정을 찾지 못함' }], stopped: false };
    const d = teamAddAuditDetail('수업 팀', '2학년 3반', r);
    expect(d).toBe('수업 팀 ← 2학년 3반 · 성공 3, 이미 있음 1, 실패 1');
    expect(d).not.toContain('school.example');
    expect(readRoot('src/webparts/reportSorter/components/MyClassView.tsx')).toContain('feature="myclass" folder');
  });

  it('R12U-7 권한 때문에 멈추면 결과 줄은 짧게, 까닭은 아래 한 번, 괄호 안 괄호 없음', async () => {
    const r: IAddResult = { ok: 0, already: 0, failed: [{ email: mail(1), why: '권한 없음 · 관리자 동의가 필요하거나 팀 소유자가 아님' }], stopped: true };
    expect(resultLine(r)).toBe('넣지 못했어요(권한 없음).');
    const f = resultLine({ ok: 1, already: 0, failed: [{ email: mail(1), why: '권한 없음 · 관리자 동의가 필요하거나 팀 소유자가 아님' }], stopped: false });
    expect(f).toBe('성공 1명 · 실패 1명 (권한 없음 · 관리자 동의가 필요하거나 팀 소유자가 아님 1명)');
    expect(f).not.toMatch(/\([^)]*\(/);
    const { g } = fakeGraph({
      members: [],
      addFail: () => {
        throw new GraphError(403, 'Forbidden');
      }
    });
    await mount(<TeamAddButton graph={g as never} emails={[mail(1)]} myId="me-id" title="물리학 (2-3)" blocked={[]} feature="lookup" />);
    await click(btn('팀에 구성원 넣기')!);
    await pickTeam('3반 수업 팀');
    await click(btn('1명 넣기')!);
    expect(body()).toContain('넣지 못했어요(권한 없음).');
    // 14회차 R14U-2: 안내는 짧은 글 하나, 권한 이름·Entra 위치는 '관리자에게 보낼 글 복사'로
    expect(body().split('팀 구성원을 넣을 권한이 없어요').length - 1).toBe(1);
    expect(body()).not.toContain('TeamMember.ReadWrite.All');
    expect(btn('관리자에게 보낼 글 복사')).toBeTruthy();
    expect(body()).not.toContain('실패한 계정');
  });

  it('R12U-9 창 안 새 글은 해요체 한 가지, 팀즈 표기', () => {
    const src = readRoot('src/webparts/reportSorter/components/CourseTeamTools.tsx');
    expect(src).toContain('<b>고를 수 있는 수업 팀이 없어요.</b>');
    expect(src).toContain('학생을 내가 소유자인 수업 팀에 구성원으로 넣어요.');
    expect(src).not.toContain('Teams에서 수업 팀을 만든 뒤');
    expect(src).not.toContain("'Teams 팀 만들기 › 수업'");
  });
});

// ---------------------------------------------------------------- R12U-1·R12F-8·R12C-8 내 수업만, R12F-10 전출

const st = (n: number, extra: Partial<ITTStudent> = {}): ITTStudent => ({ id: `203${String(n).padStart(2, '0')}`, grade: 2, cls: 3, num: n, name: `학생${n}`, email: mail(n), courses: [], ...extra });
const course = (students: ITTStudent[]): ICourse => ({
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
  students
});
const me = { id: 'me-id', displayName: '나', mail: 'me@school.example', userPrincipalName: 'me@school.example' };

describe('R12U-1·R12F-8·R12C-8 분반 명단의 단체 채팅·팀 넣기는 내 수업 분반에만', () => {
  const draw = async (mine: boolean, students: ITTStudent[] = [st(1), st(2)]): Promise<void> => {
    const { g } = fakeGraph();
    await mount(
      <CourseDetail
        c={course(students)}
        mine={mine}
        openStudent={() => undefined}
        openClass={() => undefined}
        copy={async () => undefined}
        graph={g as never}
        me={me}
        blocked={[]}
      />
    );
  };
  it('내 수업이 아닌 분반: 두 단추 없음, 까닭 한 줄. 이름·계정 복사는 그대로', async () => {
    await draw(false);
    expect(btn('팀에 구성원 넣기')).toBeUndefined();
    expect(body()).not.toContain('팀즈 단체 채팅 열기');
    expect(body()).toContain('팀즈 단체 채팅·팀에 구성원 넣기는 선생님 수업 분반에서만 쓸 수 있습니다.');
    expect(btn('MS 계정 복사')).toBeTruthy();
  });
  it('내 수업 분반: 두 단추 있음', async () => {
    await draw(true);
    expect(btn('팀에 구성원 넣기')).toBeTruthy();
    expect(body()).toContain('팀즈 단체 채팅 열기');
    expect(document.body.querySelector('[data-not-mine]')).toBeNull();
  });
  it('내 수업 판정은 myCourses(mineOf)와 같은 목록', () => {
    const src = readRoot('src/webparts/reportSorter/components/LookupView.tsx');
    expect(src).toContain('mine={props.myCourses.some((x) => x.key === sel.key)}');
    expect(src).toContain('const myCourses = React.useMemo(() => (tt ? tt.courses.filter((c) => !!mineOf(c.teacher, me)) : []), [tt, me]);');
  });
  it('R12F-10 학생 명단에 없는 학생(전출 등)은 MS 계정 없음과 따로 세고 채팅·팀 넣기 대상에서 뺌', async () => {
    await draw(true, [st(1), st(2, { email: undefined }), st(3, { email: undefined, noRoster: true })]);
    expect(body()).toContain('MS 계정이 없는 학생 1명, 학생 명단에 없는 학생(전출 등) 1명은 빼고 엽니다.');
  });
});

describe('R12F-10·R12U-11 서비스 글', () => {
  it('수강 시트에만 있고 학생 시트에 없는 학번 = noRoster(학생 시트가 비면 붙이지 않음)', () => {
    const course = [
      ['학년', '블록', '이동반', '과목명', '교사', '개설강의실', '개설과목'],
      [2, 'A', 3, '물리학Ⅰ', '가선생', '201', '물리학Ⅰ(3)']
    ];
    const enroll = [
      ['학년', '반', '번호', '성명', '개설과목', '개설강의실'],
      [2, 3, 1, '학생1', '물리학Ⅰ(3)', '201'],
      [2, 3, 2, '학생2', '물리학Ⅰ(3)', '201']
    ];
    const roster = [{ grade: 2, cls: 3, num: 1, name: '학생1', email: mail(1) }] as never;
    const tt = buildTimetable(course as never, enroll as never, roster);
    const s1 = tt.byId['20301'];
    const s2 = tt.byId['20302'];
    expect(s1.email).toBe(mail(1));
    expect(s1.noRoster).toBeUndefined();
    expect(s2.noRoster).toBe(true);
    const none = buildTimetable(course as never, enroll as never, []);
    expect(none.students.some((s) => s.noRoster)).toBe(false);
  });
  it('계획 줄: MS 계정 없음·명단에 없음 따로', () => {
    const p = planAdd([mail(1), undefined], new Set<string>(), 2);
    expect(planLine(p)).toBe('1명 중 1명 새로 넣음 · 0명은 이미 있음 · MS 계정이 없는 학생 1명, 학생 명단에 없는 학생(전출 등) 2명 제외');
    expect(planLine(planAdd([mail(1)], new Set<string>()))).toBe('1명 중 1명 새로 넣음 · 0명은 이미 있음');
  });
  it('R12U-11 나눈 까닭은 실제 까닭 하나만', () => {
    const many = Array.from({ length: 150 }, (_, i) => mail(i + 1));
    const byLen = groupChatLinks(many);
    expect(byLen.why).toBe('length');
    expect(groupChatNote(byLen)).toBe(`학생이 많아 한 번에 열 수 없어 단체 채팅을 ${byLen.parts.length}개로 나눠 엽니다.`);
    const huge = Array.from({ length: GROUP_CHAT_MAX_OTHERS + 5 }, (_, i) => `u${i}@s.example`);
    const byMembers = groupChatLinks(huge, { maxChars: 1e9 });
    expect(byMembers.why).toBe('members');
    expect(groupChatNote(byMembers)).toContain('한 채팅에 250명(나 포함)까지만 들어가서');
    expect(groupChatNote(groupChatLinks([mail(1), mail(2)]))).toBe('');
    expect(groupChatNote(groupChatLinks([mail(1), undefined]))).toBe('MS 계정이 없는 학생 1명은 빼고 엽니다.');
  });
  it('R12U-16 앱 자체 단추가 꺼지면 꺼진 모양', () => {
    const scss = readRoot('src/webparts/reportSorter/components/ReportSorter.module.scss');
    expect(scss).toContain("&:disabled, &[aria-disabled='true'] { opacity: .5; cursor: default; box-shadow: none; }");
  });
});
