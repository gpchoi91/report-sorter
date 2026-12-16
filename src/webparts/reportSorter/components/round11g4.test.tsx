/**
 * @jest-environment jsdom
 */
const saveMock = jest.fn(async (_g: unknown, _d: unknown, s: unknown, _k?: unknown) => s);
jest.mock('../services/config', () => ({ ...jest.requireActual('../services/config'), saveSettingsAs: (...a: unknown[]) => (saveMock as (...x: unknown[]) => unknown)(...a) }));
/**
 * 11회차 g4 시험(가짜 Graph·가짜 클립보드만 씀. 실제 Teams·Graph·학교 시스템에는 보내지 않는다. 계정·팀 id는 지어낸 값)
 *  1 우리 반 › 학생: MS 계정·센스쿨 계정 복사('; '), 팀즈 단체 채팅 열기, 팀에 구성원 넣기(빠진 학생 제외)
 *  2 팀에 구성원 넣기: 수업 팀(educationClass)만, 막힌 팀(관리자 목록 + 늘 막는 학교 전체 팀) 빼기, 넣기 직전 다시 확인
 *  3 안내: 팀 고르기 칸 바로 위, 고를 팀이 없을 때 빈 목록 자리
 */
import * as React from 'react';
import * as fs from 'fs';
import * as path from 'path';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { TeamAddButton } from './CourseTeamTools';
import { MyClassAccountTools } from './MyClassView';
import { AdminNoStudentTeams, addNoStudentTeam, removeNoStudentTeam } from './AdminNoStudentTeams';
import {
  ALWAYS_BLOCKED_TEAMS,
  CLASS_TEAM_NOTE,
  NotClassTeamError,
  addTeamMembers,
  assertClassTeam,
  classTeamOk,
  cleanNoStudentTeams,
  isBlockedTeam,
  listClassTeams,
  noStudentTeamIds,
  teamErrorText
} from '../services/teamMembers';
import { GraphError } from '../services/graph';
import { IClassStudent } from '../services/myClass';

const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;
const SRC = path.join(__dirname, '../../../../src/webparts/reportSorter');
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
  saveMock.mockClear();
});

const mail = (n: number): string => `26_${10100 + n}@school.example`;
const gid = (d: string): string => `${d.repeat(8)}-${d.repeat(4)}-4${d.repeat(3)}-8${d.repeat(3)}-${d.repeat(12)}`;
const DEF = ALWAYS_BLOCKED_TEAMS[0];
const T = {
  cls: gid('1'),
  std: gid('2'),
  adminBlocked: gid('3'),
  noSpec: gid('4'),
  none: gid('5'),
  staff: gid('6'),
  plc: gid('7'),
  odd: gid('8'),
  cls2: gid('9')
};
/** 팀 id → [이름, specialization(undefined면 값 없음)] */
const TEAMS: { [id: string]: [string, string | undefined] } = {
  [T.cls]: ['가 물리 수업', 'educationClass'],
  [T.cls2]: ['나 화학 수업', 'educationClass'],
  [T.std]: ['학교 전체(지어낸 이름)', 'educationStandard'],
  [T.adminBlocked]: ['관리자가 막은 수업', 'educationClass'],
  [T.noSpec]: ['값 없는 팀', undefined],
  [T.none]: ['일반 팀', 'none'],
  [T.staff]: ['교직원 팀', 'educationStaff'],
  [T.plc]: ['PLC 팀', 'educationProfessionalLearningCommunity'],
  [T.odd]: ['모르는 종류', 'unknownFutureValue'],
  // 늘 막는 학교 전체 팀(이름이 바뀌고 수업 팀으로 보여도 막힌다)
  [DEF]: ['이름이 바뀐 팀', 'educationClass']
};

interface ICall {
  method: string;
  path: string;
  body?: unknown;
}
function fakeGraph(o: { only?: string[]; specFail?: boolean; wrongId?: boolean } = {}): { g: { call: jest.Mock; askScopes: jest.Mock }; calls: ICall[] } {
  const calls: ICall[] = [];
  const ids = o.only || Object.keys(TEAMS);
  const call = jest.fn(async (method: string, p: string, body?: unknown) => {
    calls.push({ method, path: p, body });
    if (p.indexOf('/me/joinedTeams') === 0) return { value: ids.map((id) => ({ id, displayName: TEAMS[id][0] })) };
    if (p.indexOf('/me/ownedObjects') === 0) return { value: ids.map((id) => ({ id })) };
    const sp = /^\/teams\/([^/?]+)\?\$select=id,displayName,specialization,isArchived$/.exec(p);
    if (sp) {
      if (o.specFail) throw new GraphError(500, 'Server error');
      const id = decodeURIComponent(sp[1]);
      const t = TEAMS[id];
      const out: { id: string; displayName: string; specialization?: string } = { id: o.wrongId ? T.cls2 : id, displayName: t[0] };
      if (t[1] !== undefined) out.specialization = t[1];
      return out;
    }
    if (method === 'GET' && /^\/teams\/[^/]+\/members$/.test(p)) return { value: [] };
    if (method === 'POST' && /\/members\/add$/.test(p)) return { value: (body as { values: unknown[] }).values.map(() => ({ error: null })) };
    throw new Error(`예상하지 못한 요청 ${method} ${p}`);
  });
  return { g: { call, askScopes: jest.fn(async () => undefined) }, calls };
}
const posts = (calls: ICall[]): ICall[] => calls.filter((c) => c.method === 'POST');

describe('2 수업 팀만: 목록', () => {
  it('educationStandard·교직원·PLC·none·값 없음·모르는 값·관리자가 막은 팀·늘 막는 팀은 빠지고 수업 팀만(이름 순)', async () => {
    const { g, calls } = fakeGraph();
    const r = await listClassTeams(g as never, 'me-id', noStudentTeamIds({ noStudentTeams: [{ id: T.adminBlocked }] }));
    expect(r.teams.map((t) => t.id)).toEqual([T.cls, T.cls2]);
    expect(r.skipped).toBe(Object.keys(TEAMS).length - 2);
    // joinedTeams에는 specialization이 오지 않을 수 있어 팀마다 GET /teams/{id}?$select=id,displayName,specialization
    expect(calls.filter((c) => /\?\$select=id,displayName,specialization,isArchived$/.test(c.path)).length).toBeGreaterThanOrEqual(2);
    // 막힌 팀은 종류를 읽지도 않는다
    expect(calls.some((c) => c.path.indexOf(`/teams/${T.adminBlocked}?`) === 0 || c.path.indexOf(`/teams/${DEF}?`) === 0)).toBe(false);
  });
  it('관리자 목록이 비어도(늘 막는 팀을 설정에서 빼도) 학교 전체 팀 id는 막힌다', async () => {
    const { g } = fakeGraph();
    const r = await listClassTeams(g as never, 'me-id', []);
    expect(r.teams.map((t) => t.id)).not.toContain(DEF);
    expect(noStudentTeamIds({})).toEqual([DEF]);
    expect(noStudentTeamIds({ noStudentTeams: removeNoStudentTeam([{ id: DEF }], DEF) })).toContain(DEF);
    expect(isBlockedTeam(DEF.toUpperCase(), [])).toBe(true);
  });
  it('종류를 읽지 못한 팀은 뺀다(안전 쪽), 권한 문제는 그대로 알린다', async () => {
    const { g } = fakeGraph({ specFail: true });
    expect((await listClassTeams(g as never, 'me-id', [])).teams).toEqual([]);
    const deny = fakeGraph();
    deny.g.call.mockImplementation(async (_m: string, p: string) => {
      if (p.indexOf('/me/joinedTeams') === 0) return { value: [{ id: T.cls, displayName: 'x' }] };
      if (p.indexOf('/me/ownedObjects') === 0) return { value: [{ id: T.cls }] };
      throw new GraphError(403, 'Forbidden');
    });
    await expect(listClassTeams(deny.g as never, 'me-id', [])).rejects.toBeInstanceOf(GraphError);
  });
  it('classTeamOk: 읽은 팀 id가 다르면 막음, 금지 팀은 수업 팀이어도 막음', () => {
    expect(classTeamOk(T.cls, { id: T.cls, specialization: 'educationClass' }, [])).toBe(true);
    expect(classTeamOk(T.cls, { id: T.cls2, specialization: 'educationClass' }, [])).toBe(false);
    expect(classTeamOk(T.cls, { id: T.cls, specialization: 'educationClass' }, [T.cls.toUpperCase()])).toBe(false);
    expect(classTeamOk(T.cls, { id: T.cls, specialization: JSON.parse('null') }, [])).toBe(false);
    expect(classTeamOk(T.cls, undefined, [])).toBe(false);
  });
  it('설정 목록 다듬기: 깨진 줄 버림, 겹친 id 한 번, 더하기는 id 모양만', () => {
    expect(cleanNoStudentTeams([{ id: T.cls, name: ' 가 ' }, null, 3, { id: T.cls.toUpperCase() }, { name: 'x' }, T.std])).toEqual([{ id: T.cls, name: '가' }, { id: T.std }]);
    expect(cleanNoStudentTeams('x')).toEqual([]);
    expect(addNoStudentTeam([], 'not-an-id')).toBeUndefined();
    expect(addNoStudentTeam([{ id: T.cls }], ` ${T.std} `, '메모')).toEqual([{ id: T.cls }, { id: T.std, name: '메모' }]);
  });
});

describe('2 넣기 직전 다시 확인(서비스 층)', () => {
  const list = [mail(1), mail(2)];
  it('수업 팀이면 팀을 다시 읽은 뒤 넣는다', async () => {
    const { g, calls } = fakeGraph();
    const r = await addTeamMembers(g as never, T.cls, list, []);
    expect(r.ok).toBe(2);
    const i = calls.findIndex((c) => c.path === `/teams/${T.cls}?$select=id,displayName,specialization,isArchived`);
    expect(i).toBeGreaterThanOrEqual(0);
    expect(calls.findIndex((c) => c.method === 'POST')).toBeGreaterThan(i);
  });
  it.each([
    ['educationStandard', T.std, [] as string[]],
    ['교직원', T.staff, []],
    ['값 없음', T.noSpec, []],
    ['none', T.none, []],
    ['모르는 값', T.odd, []],
    ['관리자가 막은 수업 팀', T.adminBlocked, [T.adminBlocked]],
    ['늘 막는 학교 전체 팀(설정 목록이 비어도)', DEF, []]
  ])('%s 팀이면 아무것도 넣지 않고 멈춘다', async (_n, id, blocked) => {
    const { g, calls } = fakeGraph();
    await expect(addTeamMembers(g as never, id, list, blocked)).rejects.toMatchObject({ notClassTeam: true });
    expect(posts(calls)).toHaveLength(0);
  });
  it('팀을 읽지 못하거나 다른 팀이 돌아오면 넣지 않는다', async () => {
    for (const o of [{ specFail: true }, { wrongId: true }]) {
      const { g, calls } = fakeGraph(o);
      // 13회차 R13C-11: 잠시 읽기 오류(500)는 '수업 팀 아님'이 아니라 '잠시 확인하지 못함'(teamRead)으로 알림. 넣지 않는 것은 같다
      await expect(assertClassTeam(g as never, T.cls, [])).rejects.toMatchObject(o.specFail ? { teamRead: true } : { notClassTeam: true });
      await expect(addTeamMembers(g as never, T.cls, list, [])).rejects.toBeTruthy();
      expect(posts(calls)).toHaveLength(0);
    }
  });
  it('막힌 까닭은 쉬운 말(안내 문장 포함)', () => {
    const t = teamErrorText(new NotClassTeamError());
    expect(t).toContain(CLASS_TEAM_NOTE);
    expect(t).toContain('학생을 넣지 않았어요');
  });
});

describe('3 안내 문장 두 자리', () => {
  const open = async (g: unknown, blocked: string[] = []): Promise<void> => {
    await mount(<TeamAddButton graph={g as never} emails={[mail(1), mail(2)]} myId="me-id" title="2학년 3반" blocked={blocked} feature="myclass" />);
    await act(async () => {
      Array.from(host.querySelectorAll('button'))
        .find((b) => (b.textContent || '').indexOf('팀에 구성원 넣기') >= 0)!
        .click();
    });
    await flush();
  };
  it('팀 고르기 칸 바로 위에 안내, 목록에는 수업 팀만(관리자가 막은 수업 팀도 빠짐)', async () => {
    const { g } = fakeGraph();
    await open(g, [T.adminBlocked]);
    const note = document.body.querySelector('[data-class-note="above"]') as HTMLElement;
    expect(note.textContent).toBe(CLASS_TEAM_NOTE);
    expect(CLASS_TEAM_NOTE).toBe("학생은 팀즈 '팀 만들기'에서 '수업'으로 만든 팀에만 넣을 수 있어요.");
    // 바로 다음 요소가 팀 고르기 칸
    expect((note.nextElementSibling as HTMLElement).querySelector('.ms-Dropdown')).not.toBeNull();
    const dd = document.body.querySelector('.ms-Dropdown') as HTMLElement;
    await act(async () => {
      dd.click();
    });
    const opts = Array.from(document.body.querySelectorAll('[role="option"]')).map((x) => x.textContent);
    expect(opts).toEqual(['가 물리 수업', '나 화학 수업']);
    expect(document.body.textContent).toContain('목록에서 뺐어요');
  });
  it('고를 수업 팀이 없으면 빈 목록 자리에 같은 안내', async () => {
    const { g } = fakeGraph({ only: [T.std, T.staff, DEF] });
    await open(g);
    const empty = document.body.querySelector('[data-class-note="empty"]') as HTMLElement;
    expect(empty).not.toBeNull();
    expect(empty.textContent).toContain(CLASS_TEAM_NOTE);
    expect(document.body.querySelector('.ms-Dropdown')).toBeNull();
    // 12회차 g2(R12U-6): 팀을 고르기 전에는 '0명 넣기'가 아니라 꺼진 '넣기'
    expect(Array.from(document.body.querySelectorAll('button')).find((b) => b.textContent === '넣기')!.hasAttribute('disabled')).toBe(true);
  });
});

describe('1 우리 반 › 학생 단추', () => {
  const st = (n: number, extra: Partial<IClassStudent> = {}): IClassStudent =>
    ({ id: `2030${n}`, grade: 2, cls: 3, num: n, name: `학생${n}`, email: mail(n), senAccount: `sen${n}`, ...extra }) as IClassStudent;
  const all: IClassStudent[] = [
    st(1),
    st(2, { senAccount: undefined }),
    st(3, { email: undefined }),
    st(4, { left: { kind: '전출', date: '2026-11-01', src: '학적변동' } }),
    st(5, { coming: { kind: '전입', date: '2026-12-30', src: '학적변동' } }),
    st(6, { staleOf: '다른이름' })
  ];
  it('빠진 학생은 빼고 "; "로 복사, 완료 안내는 분반 명단과 같은 모양, 단체 채팅 주소, 팀 넣기 단추', async () => {
    const writes: string[] = [];
    Object.defineProperty(navigator, 'clipboard', { value: { writeText: async (t: string) => {
          writes.push(t);
        } }, configurable: true });
    const logs = [jest.spyOn(console, 'log'), jest.spyOn(console, 'info'), jest.spyOn(console, 'warn'), jest.spyOn(console, 'error')];
    const done: string[] = [];
    const { g } = fakeGraph();
    await mount(
      <MyClassAccountTools all={all} title="2학년 3반" graph={g as never} me={{ id: 'me-id', mail: 'teacher@school.example', userPrincipalName: 'teacher@school.example' }} settings={{}} onDone={(t) => done.push(t)} />
    );
    const btn = (t: string): HTMLElement => Array.from(host.querySelectorAll('button,a')).find((b) => (b.textContent || '').indexOf(t) >= 0) as HTMLElement;
    await act(async () => {
      btn('MS 계정 복사').click();
    });
    await flush();
    expect(writes[0]).toBe(`${mail(1)}; ${mail(2)}`);
    expect(done[0]).toBe('2명 MS 계정을 복사했습니다(세미콜론(;)으로 구분, Teams·Outlook 받는 사람 칸에 붙여 넣기, MS 계정 없는 학생 1명 제외).');
    await act(async () => {
      btn('센스쿨 계정 복사').click();
    });
    await flush();
    expect(writes[1]).toBe('sen1; sen3');
    expect(done[1]).toBe('2명 센스쿨 계정을 복사했습니다(세미콜론(;)으로 구분, 센스쿨 계정 없는 학생 1명 제외).');
    const chat = btn('팀즈 단체 채팅 열기') as HTMLAnchorElement;
    expect(chat.tagName).toBe('A');
    expect(chat.getAttribute('href')).toBe(
      `https://teams.microsoft.com/l/chat/0/0?users=${encodeURIComponent(mail(1))},${encodeURIComponent(mail(2))}&topicName=${encodeURIComponent('2학년 3반')}`
    );
    for (const n of [4, 5, 6]) expect(chat.getAttribute('href')).not.toContain(encodeURIComponent(mail(n)));
    expect(host.textContent).toContain('MS 계정이 없는 학생 1명은 빼고 엽니다.');
    expect(btn('팀에 구성원 넣기')).toBeTruthy();
    for (const s of logs) for (const c of s.mock.calls) expect(JSON.stringify(c)).not.toMatch(/school\.example|학생\d/);
  });
  it('반 학생이 모두 빠졌으면 단추 줄이 없다, 나만 소유자 id가 없으면 팀 넣기 단추 없음', async () => {
    const { g } = fakeGraph();
    await mount(<MyClassAccountTools all={[all[3]]} title="2학년 3반" graph={g as never} me={{ id: '', mail: 'x', userPrincipalName: 'x' }} settings={{}} onDone={() => undefined} />);
    expect(host.querySelector('[data-class-tools]')).toBeNull();
  });
  // 12회차 합치기: 소스 글자 대신 실제로 그려 본다(설정의 막힌 팀이 팀 고르기 목록에서 빠지는지)
  const optionsAfterOpen = async (): Promise<(string | null)[]> => {
    await act(async () => {
      Array.from(host.querySelectorAll('button'))
        .find((b) => (b.textContent || '').indexOf('팀에 구성원 넣기') >= 0)!
        .click();
    });
    await flush();
    const dd = document.body.querySelector('.ms-Dropdown') as HTMLElement;
    await act(async () => {
      dd.click();
    });
    return Array.from(document.body.querySelectorAll('[role="option"]')).map((x) => x.textContent);
  };
  it('우리 반 단추 줄은 설정의 학생을 넣을 수 없는 팀(noStudentTeams)을 넘겨 그 팀을 고를 수 없다', async () => {
    const { g } = fakeGraph();
    await mount(
      <MyClassAccountTools
        all={all}
        title="2학년 3반"
        graph={g as never}
        me={{ id: 'me-id', mail: 'teacher@school.example', userPrincipalName: 'teacher@school.example' }}
        settings={{ noStudentTeams: [{ id: T.adminBlocked, name: '관리자가 막은 수업' }] } as never}
        onDone={() => undefined}
      />
    );
    expect(host.querySelector('[data-class-tools]')).not.toBeNull();
    expect(await optionsAfterOpen()).toEqual(['가 물리 수업', '나 화학 수업']);
  });
});

describe('2 관리 › 파일·연결 학생을 넣을 수 없는 팀', () => {
  const data = (list?: { id: string; name?: string }[]): unknown => ({ settings: list ? { noStudentTeams: list } : {}, me: { displayName: '관리자' }, settingsLoc: {} });
  it('기본 팀은 늘 보이고 뺄 수 없음, 더한 팀은 빼기로 저장', async () => {
    const onSettings = jest.fn();
    await mount(<AdminNoStudentTeams graph={{} as never} data={data([{ id: T.adminBlocked, name: '막은 팀' }]) as never} onSettings={onSettings} />);
    const rows = Array.from(host.querySelectorAll('tbody tr'));
    expect(rows).toHaveLength(2);
    expect(rows[0].textContent).toContain(DEF);
    expect(rows[0].textContent).toContain('기본 · 늘 막음');
    expect(rows[0].querySelector('button')).toBeNull();
    await act(async () => {
      (rows[1].querySelector('button') as HTMLElement).click();
    });
    await flush();
    // 13회차 g2(R12U-8): 빼기는 확인창을 거친다
    expect(saveMock).not.toHaveBeenCalled();
    const okBtn = Array.from(document.body.querySelectorAll('button')).filter((b) => b.textContent === '빼기' && !host.contains(b));
    expect(okBtn).toHaveLength(1);
    await act(async () => {
      okBtn[0].click();
    });
    await flush();
    expect(saveMock).toHaveBeenCalledTimes(1);
    expect((saveMock.mock.calls[0][2] as { noStudentTeams: unknown }).noStudentTeams).toEqual([]);
    expect(saveMock.mock.calls[0][3]).toBe('noStudentTeams');
    expect(onSettings).toHaveBeenCalled();
  });
  it('관리 › 파일·연결 탭에 있다', () => {
    const src = read('components/AdminView.tsx');
    const at = src.indexOf('function FilesTab');
    expect(src.indexOf('<AdminNoStudentTeams', at)).toBeGreaterThan(at);
    expect(read('services/config.ts')).toContain('noStudentTeams?: { id: string; name?: string }[];');
  });
});
