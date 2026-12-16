/**
 * @jest-environment jsdom
 */
/**
 * 11회차 g3 시험(가짜 Graph·가짜 창만 씀. 실제 Teams·Graph·학교 시스템에는 보내지 않는다. 계정은 지어낸 값)
 *  A  '🤖 도우미에게 묻기': Teams 안(웹 앱이 넣어 준 app.openLink)에서는 Teams에게 열게, 실패하면 window.open, 그래도 안 되면 주소 복사 창
 *  B  분반 명단 계정 복사: MS 계정·센스쿨 계정 모두 '; ' 구분, 완료 안내도 같은 모양
 *  C1 '팀즈 단체 채팅 열기': 딥링크, 빈 계정·나 빼기, 250명·주소 길이 넘으면 1/2·2/2로 나눠 열기
 *  C2 '팀에 구성원 넣기': 소유자인 팀만, 이미 있는 학생 빼기, 20명씩 넣기, 실패 까닭, 권한 없음 안내
 */
import * as React from 'react';
import * as fs from 'fs';
import * as path from 'path';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { AskHelperLink } from './Guide';
import { GroupChatButtons, TeamAddButton } from './CourseTeamTools';
import { CourseDetail } from './LookupView';
import { HELPER_AGENT_URL } from '../services/helperAgent';
import { OPEN_FAILED_TITLE, hasHostLinkOpener, isOpenableUrl, openExternal, setHostLinkOpener } from '../services/externalLink';
import { ACCOUNT_SEP, msCopyDone, senCopy } from '../services/accountCells';
import { DEEP_LINK_MAX_CHARS, GROUP_CHAT_MAX_OTHERS, groupChatLinks, groupChatNote } from '../services/teamsChat';
import {
  ADD_CHUNK,
  TEAM_MEMBER_SCOPES,
  addTeamMembers,
  isTeamPermError,
  listOwnedTeams,
  planAdd,
  planLine,
  resultLine,
  teamAdminRequest,
  teamErrorText,
  teamMemberMails
} from '../services/teamMembers';
import { EXTRA_SCOPES } from '../services/yearChecklist';
import { GraphError } from '../services/graph';
import { TestGuard } from '../services/testGuard';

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
const flush = async (): Promise<void> => {
  // 약속 사슬이 길어도(권한 받기 → 팀 목록 → 오류) 끝나게 매크로 작업까지 몇 번 기다린다
  for (let i = 0; i < 5; i++)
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
  setHostLinkOpener(undefined);
  jest.restoreAllMocks();
});

const mail = (n: number): string => `26_${String(10100 + n)}@school.example`;

// ---------------------------------------------------------------- A

describe('A 바깥 링크 열기(도우미 단추)', () => {
  it('Teams 안(넣어 준 함수): 그 함수로 열고 window.open은 부르지 않는다', async () => {
    const seen: string[] = [];
    setHostLinkOpener(async (u) => {
      seen.push(u);
    });
    const win = { open: jest.fn() };
    expect(await openExternal(HELPER_AGENT_URL, win)).toBe('host');
    expect(seen).toEqual([HELPER_AGENT_URL]);
    expect(win.open).not.toHaveBeenCalled();
  });

  it('넣어 준 함수가 실패하면 window.open, 그것도 막히면 failed', async () => {
    setHostLinkOpener(() => Promise.reject(new Error('not supported')));
    const tab = { opener: {} as unknown };
    const win = { open: jest.fn(() => tab as unknown as Window) };
    expect(await openExternal(HELPER_AGENT_URL, win)).toBe('window');
    expect(win.open).toHaveBeenCalledWith(HELPER_AGENT_URL, '_blank');
    expect(tab.opener).toBeNull();
    expect(await openExternal(HELPER_AGENT_URL, { open: () => null })).toBe('failed');
    expect(
      await openExternal(HELPER_AGENT_URL, {
        open: () => {
          throw new Error('blocked');
        }
      })
    ).toBe('failed');
  });

  it('https 주소만 연다', async () => {
    expect(isOpenableUrl(HELPER_AGENT_URL)).toBe(true);
    expect(isOpenableUrl(['javascript', 'alert(1)'].join(':'))).toBe(false);
    const win = { open: jest.fn() };
    expect(await openExternal('http://x.example', win)).toBe('failed');
    expect(win.open).not.toHaveBeenCalled();
  });

  it('Teams 밖(함수 없음): 보통 링크 그대로(기본 동작을 막지 않음, target=_blank)', async () => {
    expect(hasHostLinkOpener()).toBe(false);
    await mount(<AskHelperLink />);
    const a = host.querySelector('a')!;
    expect(a.getAttribute('target')).toBe('_blank');
    expect(a.getAttribute('rel')).toBe('noopener noreferrer');
    const ev = new MouseEvent('click', { bubbles: true, cancelable: true });
    // jsdom은 링크 이동을 하지 않는다. 막혔는지만 본다
    await act(async () => {
      a.dispatchEvent(ev);
    });
    expect(ev.defaultPrevented).toBe(false);
  });

  it('Teams 안: 누르면 기본 동작을 막고 Teams(가짜 openLink)에게 도우미 주소를 넘긴다', async () => {
    const seen: string[] = [];
    setHostLinkOpener(async (u) => {
      seen.push(u);
    });
    await mount(<AskHelperLink />);
    const a = host.querySelector('a')!;
    const ev = new MouseEvent('click', { bubbles: true, cancelable: true });
    await act(async () => {
      a.dispatchEvent(ev);
    });
    await flush();
    expect(ev.defaultPrevented).toBe(true);
    expect(seen).toEqual([HELPER_AGENT_URL]);
    expect(document.body.textContent).not.toContain(OPEN_FAILED_TITLE);
  });

  it('Teams 안에서 openLink도 window.open도 안 되면 주소 복사 창', async () => {
    setHostLinkOpener(() => Promise.reject(new Error('x')));
    jest.spyOn(window, 'open').mockImplementation(() => null);
    await mount(<AskHelperLink />);
    await act(async () => {
      host.querySelector('a')!.dispatchEvent(new MouseEvent('click', { bubbles: true, cancelable: true }));
    });
    await flush();
    expect(document.body.textContent).toContain(OPEN_FAILED_TITLE);
    expect(document.body.textContent).toContain('브라우저 주소창에 붙여 넣어');
    const ta = document.body.querySelector('textarea') as HTMLTextAreaElement;
    expect(ta.value).toBe(HELPER_AGENT_URL);
  });

  it('웹 앱은 Teams 안에서만 app.openLink를 넣는다(공용 화면은 Teams JS를 직접 쓰지 않음)', () => {
    const main = fs.readFileSync(path.join(ROOT, 'web/main.tsx'), 'utf8');
    // 12회차 g3: 웹 Teams(브라우저)인지도 함께 넘김
    const at = main.indexOf("setHostLinkOpener((url) => app.openLink(url), { inBrowser: String(teams.app.host.clientType) === 'web' });");
    expect(at).toBeGreaterThan(main.indexOf('if (teams) {'));
    expect(at).toBeLessThan(main.indexOf('const p = await MsalTokenProvider.create'));
    for (const f of ['components/Guide.tsx', 'components/ExternalLink.tsx', 'components/CourseTeamTools.tsx', 'services/externalLink.ts'])
      expect(read(f)).not.toContain('@microsoft/teams-js');
  });
});

// ---------------------------------------------------------------- B

describe('B 분반 명단 계정 복사: 세미콜론으로 통일', () => {
  it('센스쿨 계정도 "; " 구분, 완료 안내가 MS 계정과 같은 모양', () => {
    expect(ACCOUNT_SEP).toBe('; ');
    const c = senCopy([{ senAccount: 'sena01' }, { senAccount: '' }, { senAccount: 'senb02' }])!;
    expect(c.text).toBe('sena01; senb02');
    expect(c.text).not.toContain('\n');
    expect(c.done).toBe('2명 센스쿨 계정을 복사했습니다(세미콜론(;)으로 구분, 센스쿨 계정 없는 학생 1명 제외).');
    expect(msCopyDone(2, 1)).toBe('2명 MS 계정을 복사했습니다(세미콜론(;)으로 구분, Teams·Outlook 받는 사람 칸에 붙여 넣기, MS 계정 없는 학생 1명 제외).');
  });
  it('분반 명단 MS 계정 복사도 같은 구분자(LookupView), 줄바꿈 계정 복사는 남지 않음', () => {
    const src = read('components/LookupView.tsx');
    expect(src).toContain('emails.join(ACCOUNT_SEP)');
    expect(src).not.toMatch(/senAccount[^\n]*join\('\\n'\)/);
  });
});

// ---------------------------------------------------------------- C1

describe('C1 팀즈 단체 채팅 열기', () => {
  it('딥링크: 계정은 encodeURIComponent, 쉼표로 잇고, 이름(topicName)', () => {
    const l = groupChatLinks([mail(1), mail(2)], { topic: '물리학 (2-3)' });
    expect(l.parts).toHaveLength(1);
    expect(l.parts[0].url).toBe(
      `https://teams.microsoft.com/l/chat/0/0?users=${encodeURIComponent(mail(1))},${encodeURIComponent(mail(2))}&topicName=${encodeURIComponent('물리학 (2-3)')}`
    );
    expect(l.parts[0].url).toContain('26_10101%40school.example');
  });
  it('빈 계정은 빼고 수를 알리고, 나·겹친 계정(대소문자 무시)은 뺀다', () => {
    const l = groupChatLinks([mail(1), '', undefined, ' ', mail(1).toUpperCase(), 'Teacher@School.example', mail(2)], { me: 'teacher@school.example' });
    expect(l.total).toBe(2);
    expect(l.blank).toBe(3);
    expect(l.parts[0].url).not.toContain('teacher');
    expect(groupChatNote(l)).toBe('MS 계정이 없는 학생 3명은 빼고 엽니다.');
    expect(groupChatLinks(['', undefined]).parts).toHaveLength(0);
  });
  it('주소 길이 안전선(2,000자)을 넘으면 고르게 나눠 열고 각 주소는 안전선 안', () => {
    const list = Array.from({ length: 150 }, (_, i) => mail(i + 1));
    const l = groupChatLinks(list, { topic: '수학 (1-1)' });
    expect(l.parts.length).toBeGreaterThan(1);
    l.parts.forEach((p) => expect(p.url.length).toBeLessThanOrEqual(DEEP_LINK_MAX_CHARS));
    expect(l.parts.reduce((s, p) => s + p.count, 0)).toBe(150);
    const counts = l.parts.map((p) => p.count);
    expect(Math.max(...counts) - Math.min(...counts)).toBeLessThanOrEqual(1);
    expect(groupChatNote(l)).toContain(`단체 채팅을 ${l.parts.length}개로 나눠 엽니다`);
  });
  it('채팅 인원 250명(나 포함)을 넘지 않는다', () => {
    const list = Array.from({ length: 300 }, (_, i) => `s${i}@x.kr`);
    const l = groupChatLinks(list, { maxChars: 100000 });
    expect(l.parts).toHaveLength(2);
    l.parts.forEach((p) => expect(p.count).toBeLessThanOrEqual(GROUP_CHAT_MAX_OTHERS));
  });
  it('단추: 하나면 "팀즈 단체 채팅 열기", 나누면 1/2·2/2. Teams 안에서는 가짜 openLink로 딥링크를 연다', async () => {
    await mount(<GroupChatButtons emails={[mail(1), mail(2)]} />);
    const btns = Array.from(host.querySelectorAll('a'));
    // 12회차 g2(R12U-9): 바깥(팀즈 채팅 화면)으로 가는 단추라 끝에 ↗
    expect(btns.map((b) => b.textContent)).toEqual(['팀즈 단체 채팅 열기 ↗']);
    expect(btns[0].getAttribute('target')).toBe('_blank');
    const seen: string[] = [];
    setHostLinkOpener(async (u) => {
      seen.push(u);
    });
    await act(async () => {
      btns[0].dispatchEvent(new MouseEvent('click', { bubbles: true, cancelable: true }));
    });
    await flush();
    expect(seen[0]).toMatch(/^https:\/\/teams\.microsoft\.com\/l\/chat\/0\/0\?users=/);
    act(() => root!.unmount());
    root = undefined;
    await mount(<GroupChatButtons emails={Array.from({ length: 150 }, (_, i) => mail(i + 1))} />);
    const parts = Array.from(host.querySelectorAll('a'));
    expect(parts.length).toBeGreaterThan(1);
    expect(parts[0].textContent).toMatch(/^단체 채팅 1\/\d+ \(\d+명\) ↗$/);
  });
  it('분반 명단(CourseDetail)에 두 단추: 내 수업 분반에만, 넘긴 막힌 팀은 고를 수 없음', async () => {
    // 12회차 합치기: 소스 글자 대신 실제로 그려 본다
    const { g } = fakeGraph();
    const c = {
      key: 'k1', grade: 2, block: 'A', section: 3, subject: '물리학Ⅰ', short: '물리', teacher: '가선생', room: '201', course: '물리학Ⅰ(3)', remark: '',
      students: [1, 2].map((n) => ({ id: `2030${n}`, grade: 2, cls: 3, num: n, name: `학생${n}`, email: mail(n), courses: [] }))
    };
    const me = { id: 'me-id', displayName: '나', mail: 'me@school.example', userPrincipalName: 'me@school.example' };
    const draw = async (mine: boolean): Promise<void> => {
      if (root) act(() => root!.unmount());
      await mount(
        <CourseDetail c={c as never} mine={mine} openStudent={() => undefined} openClass={() => undefined} copy={async () => undefined} graph={g as never} me={me as never} blocked={['t3']} />
      );
    };
    const find = (t: string): HTMLElement | undefined => Array.from(host.querySelectorAll('button,a')).find((b) => (b.textContent || '').indexOf(t) >= 0) as HTMLElement | undefined;
    await draw(false);
    expect(find('팀즈 단체 채팅 열기')).toBeUndefined();
    expect(find('팀에 구성원 넣기')).toBeUndefined();
    await draw(true);
    expect(find('팀즈 단체 채팅 열기')!.tagName).toBe('A');
    await act(async () => {
      find('팀에 구성원 넣기')!.click();
    });
    for (let i = 0; i < 6; i++)
      await act(async () => {
        await new Promise((resolve) => setTimeout(resolve, 0));
      });
    const dd = document.body.querySelector('.ms-Dropdown') as HTMLElement;
    await act(async () => {
      dd.click();
    });
    expect(Array.from(document.body.querySelectorAll('[role="option"]')).map((x) => x.textContent)).toEqual(['가 수업 팀']);
  });
});

// ---------------------------------------------------------------- C2

interface ICall {
  method: string;
  path: string;
  body?: unknown;
  scopes?: string[];
}

/** 가짜 Graph: 팀 t1(소유자)·t2(구성원)·t3(소유자), t1에는 학생 1번이 이미 있음 */
function fakeGraph(o: { ownedFails?: boolean; addFail?: (body: unknown, path: string) => unknown; deny?: boolean } = {}): {
  g: { call: jest.Mock; askScopes: jest.Mock };
  calls: ICall[];
  order: string[];
} {
  const calls: ICall[] = [];
  const order: string[] = [];
  const askScopes = jest.fn(async () => {
    order.push('askScopes');
  });
  const call = jest.fn(async (method: string, p: string, body?: unknown, _h?: unknown, scopes?: string[]) => {
    calls.push({ method, path: p, body, scopes });
    order.push(`${method} ${p.split('?')[0]}`);
    if (o.deny) throw new GraphError(403, 'Forbidden');
    if (p.indexOf('/me/joinedTeams') === 0)
      return {
        value: [
          { id: 't2', displayName: '나 구성원 팀' },
          { id: 't1', displayName: '가 수업 팀' },
          { id: 't3', displayName: '다 수업 팀' }
        ]
      };
    if (p.indexOf('/me/ownedObjects') === 0) {
      if (o.ownedFails) throw new GraphError(403, 'Forbidden');
      return { value: [{ id: 'T1' }, { id: 't3' }, { id: 'other-group' }] };
    }
    // 11회차 g4: 팀 종류(수업 팀) 확인
    const sp = /^\/teams\/(t\d)\?\$select=id,displayName,specialization,isArchived$/.exec(p);
    if (sp) return { id: sp[1], specialization: 'educationClass' };
    const f = /^\/teams\/(t\d)\/members\?\$filter=/.exec(p);
    if (f) return { value: [{ roles: f[1] === 't2' ? [] : ['owner'] }] };
    if (method === 'GET' && /^\/teams\/t\d\/members$/.test(p)) return { value: [{ email: mail(1).toUpperCase() }, { email: 'teacher@school.example' }, { email: null }] };
    if (method === 'POST' && /\/members\/add$/.test(p)) {
      if (o.addFail) return o.addFail(body, p);
      return { value: (body as { values: unknown[] }).values.map(() => ({ userId: 'u', error: null })) };
    }
    if (method === 'POST' && /\/members$/.test(p)) {
      if (o.addFail) return o.addFail(body, p);
      return {};
    }
    throw new Error(`예상하지 못한 요청 ${method} ${p}`);
  });
  return { g: { call, askScopes }, calls, order };
}

describe('C2 팀에 구성원 넣기: 서비스', () => {
  it('소유자인 팀만(ownedObjects로 한 번에, id 대소문자 무시), 이름 순, 팀 권한으로', async () => {
    const { g, calls } = fakeGraph();
    const t = await listOwnedTeams(g as never, 'me-id');
    expect(t.map((x) => x.id)).toEqual(['t1', 't3']);
    expect(calls.every((c) => c.scopes === TEAM_MEMBER_SCOPES)).toBe(true);
    expect(calls.some((c) => /\$filter/.test(c.path))).toBe(false);
  });
  it('ownedObjects가 안 되면 팀마다 내 역할(owner)을 본다', async () => {
    const { g, calls } = fakeGraph({ ownedFails: true });
    const t = await listOwnedTeams(g as never, 'me-id');
    expect(t.map((x) => x.id)).toEqual(['t1', 't3']);
    const f = calls.filter((c) => /\$filter=/.test(c.path));
    expect(f).toHaveLength(3);
    expect(decodeURIComponent(f[0].path)).toContain("(microsoft.graph.aadUserConversationMember/userId eq 'me-id')");
  });
  it('이미 있는 학생(메일 대소문자 무시)·빈 계정·겹친 계정을 빼고 한 줄로', async () => {
    const { g } = fakeGraph();
    const m = await teamMemberMails(g as never, 't1');
    const p = planAdd([mail(1), mail(2), '', mail(2), mail(3)], m);
    expect(p).toEqual({ total: 3, toAdd: [mail(2), mail(3)], already: 1, blank: 1 });
    expect(planLine(p)).toBe('3명 중 2명 새로 넣음 · 1명은 이미 있음 · MS 계정이 없는 학생 1명 제외');
    expect(planLine({ total: 2, toAdd: [mail(2)], already: 1, blank: 0 })).toBe('2명 중 1명 새로 넣음 · 1명은 이미 있음');
  });
  it('20명씩 members/add, users(UPN) 바인딩', async () => {
    const { g, calls } = fakeGraph();
    const list = Array.from({ length: 45 }, (_, i) => mail(i + 1));
    const prog: number[] = [];
    const r = await addTeamMembers(g as never, 't1', list, [], (d) => prog.push(d));
    expect(ADD_CHUNK).toBe(20);
    const adds = calls.filter((c) => c.method === 'POST');
    expect(adds.map((c) => (c.body as { values: unknown[] }).values.length)).toEqual([20, 20, 5]);
    expect(adds[0].path).toBe('/teams/t1/members/add');
    expect((adds[0].body as { values: Record<string, unknown>[] }).values[0]).toEqual({
      '@odata.type': 'microsoft.graph.aadUserConversationMember',
      roles: [],
      'user@odata.bind': `https://graph.microsoft.com/v1.0/users('${mail(1)}')`
    });
    expect(adds.every((c) => c.scopes === TEAM_MEMBER_SCOPES)).toBe(true);
    expect(r).toEqual({ ok: 45, already: 0, failed: [], stopped: false });
    expect(prog).toEqual([20, 40, 45]);
    expect(resultLine(r)).toBe('성공 45명');
  });
  it('한 명씩 오류가 오면 그 학생만 실패와 까닭', async () => {
    // 12회차 g2(R12C-9): 결과는 순서로 맞추지 않고, 오류가 있으면 그 묶음을 한 명씩 다시(앞 요청으로 들어간 학생은 '이미 있음' → 성공)
    const { g } = fakeGraph({
      addFail: (body, p) => {
        if (/\/add$/.test(p))
          return { value: (body as { values: unknown[] }).values.map((_, i) => ({ error: i === 1 ? { code: 'NotFound', message: 'x' } : null })) };
        if ((body as Record<string, string>)['user@odata.bind'].indexOf(mail(2)) >= 0) throw new GraphError(404, 'Not found', 'NotFound');
        throw new GraphError(409, 'already a member', 'Conflict');
      }
    });
    const r = await addTeamMembers(g as never, 't1', [mail(1), mail(2), mail(3)], []);
    expect(r.ok).toBe(2);
    expect(r.failed).toEqual([{ email: mail(2), why: '학교 계정을 찾지 못함' }]);
    expect(resultLine(r)).toBe('성공 2명 · 실패 1명 (학교 계정을 찾지 못함 1명)');
  });
  it('묶음이 통째로 실패(400)하면 한 명씩 다시 해서 누가 실패했는지 가린다', async () => {
    const { g, calls } = fakeGraph({
      addFail: (body, p) => {
        if (/\/add$/.test(p)) throw new GraphError(400, 'Bad Request', 'BadRequest');
        const b = body as Record<string, string>;
        expect(b['@odata.type']).toBe('#microsoft.graph.aadUserConversationMember');
        if (b['user@odata.bind'].indexOf(mail(2)) >= 0) throw new GraphError(404, 'Not found', 'Request_ResourceNotFound');
        return {};
      }
    });
    const r = await addTeamMembers(g as never, 't1', [mail(1), mail(2), mail(3)], []);
    expect(calls.filter((c) => c.path === '/teams/t1/members')).toHaveLength(3);
    expect(r.ok).toBe(2);
    expect(r.failed).toEqual([{ email: mail(2), why: '학교 계정을 찾지 못함' }]);
  });
  it('권한 없음(403)이면 바로 멈추고 남은 학생은 넣지 않음', async () => {
    const { g, calls } = fakeGraph({
      addFail: () => {
        throw new GraphError(403, 'Forbidden');
      }
    });
    const list = Array.from({ length: 30 }, (_, i) => mail(i + 1));
    const r = await addTeamMembers(g as never, 't1', list, []);
    expect(r.stopped).toBe(true);
    expect(r.ok).toBe(0);
    expect(r.failed).toHaveLength(30);
    expect(calls.filter((c) => c.method === 'POST')).toHaveLength(1);
  });
  it('권한 오류는 쉬운 말(관리자 동의, 권한 이름)', () => {
    expect(isTeamPermError(new GraphError(403, 'Forbidden'))).toBe(true);
    expect(isTeamPermError({ errorCode: 'consent_required' })).toBe(true);
    expect(isTeamPermError({ message: '관리자 동의가 필요한 권한이 있습니다. 관리자에게 알려 주세요.' })).toBe(true);
    expect(isTeamPermError(new GraphError(404, 'x'))).toBe(false);
    const t = teamErrorText(new GraphError(403, 'Forbidden'));
    // 14회차 R14U-2: 창 안 글은 짧게, 권한 이름·'관리자 동의 허용'은 관리자에게 보낼 글(teamAdminRequest)로
    expect(t).toContain('권한을 승인하지 않았거나');
    expect(t).toContain("'관리자에게 보낼 글 복사'");
    expect(teamAdminRequest()).toContain('TeamMember.ReadWrite.All');
    expect(teamAdminRequest()).toContain("'관리자 동의 허용'");
  });
  it('권한 표(인수인계)에 TeamMember.ReadWrite.All', () => {
    expect(EXTRA_SCOPES.some((x) => x.scope === 'TeamMember.ReadWrite.All' && /관리자 동의/.test(x.why))).toBe(true);
  });
  it('테스트 주소: 이름에 (테스트)가 없는 실제 팀에는 구성원을 넣지 않는다', async () => {
    const names: { [id: string]: string } = { real: '2학년 수업 팀', tst: '시험 팀(테스트)' };
    const guard = new TestGuard((async (p: string) => {
      const m = /^\/teams\/([^?]+)\?/.exec(p);
      if (m) return { displayName: names[m[1]] };
      throw new Error('no');
    }) as never);
    await expect(guard.check('POST', 'https://graph.microsoft.com/v1.0/teams/real/members/add', {})).rejects.toBeTruthy();
    const ok = await guard.check('POST', 'https://graph.microsoft.com/v1.0/teams/tst/members/add', {});
    expect(ok.kind).toBe('pass');
  });
});

describe('C2 팀에 구성원 넣기: 창', () => {
  const pickTeam = async (text: string): Promise<void> => {
    const dd = document.body.querySelector('.ms-Dropdown') as HTMLElement;
    await act(async () => {
      dd.click();
    });
    const opt = Array.from(document.body.querySelectorAll('[role="option"]')).find((b) => (b.textContent || '').indexOf(text) >= 0) as HTMLElement;
    await act(async () => {
      opt.click();
    });
    await flush();
  };

  it('누르자마자 권한부터 받고, 소유자인 팀만 고르게, 한 줄·M명 넣기, 결과', async () => {
    const { g, order } = fakeGraph();
    const logs = [jest.spyOn(console, 'log'), jest.spyOn(console, 'info'), jest.spyOn(console, 'warn'), jest.spyOn(console, 'error')];
    const emails = [mail(1), mail(2), undefined, mail(3)];
    await mount(<TeamAddButton graph={g as never} emails={emails} myId="me-id" title="물리학 (2-3)" blocked={[]} feature="lookup" />);
    const btn = Array.from(host.querySelectorAll('button')).find((b) => b.textContent === '팀에 구성원 넣기')!;
    await act(async () => {
      btn.click();
    });
    await flush();
    expect(order[0]).toBe('askScopes');
    const body = (): string => document.body.textContent || '';
    expect(body()).toContain('팀에 구성원 넣기');
    expect(body()).toContain('내가 소유자인 수업 팀');
    await pickTeam('가 수업 팀');
    expect(body()).toContain('3명 중 2명 새로 넣음 · 1명은 이미 있음 · MS 계정이 없는 학생 1명 제외');
    const addBtn = Array.from(document.body.querySelectorAll('button')).find((b) => b.textContent === '2명 넣기') as HTMLButtonElement;
    expect(addBtn.disabled).toBe(false);
    expect(Array.from(document.body.querySelectorAll('button')).some((b) => b.textContent === '취소')).toBe(true);
    await act(async () => {
      addBtn.click();
    });
    await flush();
    expect(body()).toContain('성공 2명');
    // 학생 계정은 콘솔에 남기지 않는다
    for (const s of logs) for (const c of s.mock.calls) expect(JSON.stringify(c)).not.toContain('school.example');
  });

  it('권한이 없으면 창에 관리자 동의 안내', async () => {
    const { g } = fakeGraph({ deny: true });
    await mount(<TeamAddButton graph={g as never} emails={[mail(1)]} myId="me-id" title="물리학 (2-3)" blocked={[]} feature="lookup" />);
    await act(async () => {
      Array.from(host.querySelectorAll('button'))
        .find((b) => b.textContent === '팀에 구성원 넣기')!
        .click();
    });
    await flush();
    expect(document.body.textContent).toContain('권한을 승인하지 않았거나');
    expect(document.body.textContent).toContain('관리자에게 보낼 글 복사');
  });
});
