/**
 * @jest-environment jsdom
 */
/**
 * 44회차 g1 시험(가짜 Graph·가짜 창만 씀. 실제 Teams·Graph에는 보내지 않는다. 계정은 지어낸 값)
 * 사용자 제보: 분반 명단·우리 반 '팀즈 단체 채팅 열기'로 대화한 뒤 다시 누르면 기존 방이 아니라 새 단체 채팅방이 생김.
 * 까닭: 단추가 '새 채팅 시작' 딥링크(l/chat/0/0?users=…&topicName=…)만 열어서 Teams가 새 방을 만듦.
 * 고침: 누르면 내 채팅 목록에서 나와 같은 학생들만 든 단체 채팅을 찾아 그 방을 열고, 없거나 못 찾으면 새 채팅 주소.
 */
import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { GroupChatButtons } from './CourseTeamTools';
import {
  FIND_CHAT_MAX_PAGES,
  chatMatch,
  existingChatUrl,
  findGroupChat,
  groupChatLinks,
  groupChatOpenUrl,
  resetFoundChats,
  sameGroupChat
} from '../services/teamsChat';
import { setHostLinkOpener } from '../services/externalLink';

const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;
const ME = 'teacher@school.example';
const mail = (n: number): string => `26_${10100 + n}@school.example`;
const TOPIC = '통합과학2 (1-1)';
const CHAT_URL = 'https://teams.microsoft.com/l/chat/19%3Aabc%40thread.v2/0?tenantId=t1';

interface IChat {
  id: string;
  chatType: string;
  topic?: string;
  webUrl?: string;
  lastMessagePreview?: { createdDateTime?: string };
  members: { email?: string; userId?: string }[];
}
const chat = (id: string, users: string[], extra: Partial<IChat> = {}): IChat => ({
  id,
  chatType: 'group',
  members: [{ email: ME }, ...users.map((u) => ({ email: u }))],
  ...extra
});

/** 가짜 Graph: topic 거르기 요청과 최근 채팅(쪽 나눔)을 돌려준다. 부른 주소·권한을 남긴다 */
interface IFake {
  g: { call: (method: string, path: string, b?: unknown, h?: unknown, scopes?: string[] & { silent?: boolean }) => Promise<unknown> };
  calls: { path: string; scopes?: string[] & { silent?: boolean } }[];
}
function fakeGraph(
  opts: { byTopic?: IChat[]; pages?: IChat[][]; fail?: boolean; topicFail?: boolean; slow?: number; members?: { [id: string]: { email?: string }[] } } = {}
): IFake {
  const calls: { path: string; scopes?: string[] & { silent?: boolean } }[] = [];
  const g = {
    call: async (method: string, path: string, _b?: unknown, _h?: unknown, scopes?: string[] & { silent?: boolean }) => {
      calls.push({ path, scopes });
      if (opts.slow) await new Promise((resolve) => setTimeout(resolve, opts.slow));
      if (method !== 'GET') throw new Error('GET만');
      if (opts.fail) throw new Error('403');
      const mm = /^\/chats\/([^/]+)\/members$/.exec(path);
      if (mm) return { value: (opts.members || {})[decodeURIComponent(mm[1])] || [] };
      if (path.indexOf('$filter=') >= 0) {
        if (opts.topicFail) throw new Error('400');
        return { value: opts.byTopic || [] };
      }
      const pages = opts.pages || [[]];
      const m = /page=(\d+)/.exec(path);
      const i = m ? Number(m[1]) : 0;
      return { value: pages[i] || [], '@odata.nextLink': i + 1 < pages.length ? `https://graph.microsoft.com/v1.0/me/chats?page=${i + 1}` : undefined };
    }
  };
  return { g, calls };
}

beforeEach(() => resetFoundChats());

describe('같은 학생들만 든 단체 채팅인지(sameGroupChat)', () => {
  it('나 빼고 계정이 같으면(대소문자·순서 무시) 같은 방', () => {
    expect(sameGroupChat(chat('a', [mail(2), mail(1).toUpperCase()]), [mail(1), mail(2)], ME)).toBe(true);
  });
  it('학생이 더 있거나 모자라면, 1:1·회의 채팅이면, 계정 없는 구성원이 있으면 다른 방', () => {
    expect(sameGroupChat(chat('a', [mail(1), mail(2), mail(3)]), [mail(1), mail(2)], ME)).toBe(false);
    expect(sameGroupChat(chat('a', [mail(1)]), [mail(1), mail(2)], ME)).toBe(false);
    expect(sameGroupChat(chat('a', [mail(1), mail(2)], { chatType: 'meeting' }), [mail(1), mail(2)], ME)).toBe(false);
    expect(sameGroupChat({ id: 'a', chatType: 'group', members: [{ email: ME }, { email: mail(1) }, { email: mail(2) }, {}] }, [mail(1), mail(2)], ME)).toBe(false);
  });
});

describe('기존 단체 채팅 찾기(findGroupChat)', () => {
  it('방 이름이 같은 채팅에서 먼저 찾고, 동의 창 없이(silent) 채팅 읽기 권한만 쓴다', async () => {
    const { g, calls } = fakeGraph({ byTopic: [chat('x', [mail(1), mail(2), mail(3)]), chat('c1', [mail(1), mail(2)], { webUrl: CHAT_URL })] });
    const f = await findGroupChat(g as never, [mail(1), mail(2)], { me: ME, topic: TOPIC });
    expect(f).toEqual({ id: 'c1', url: CHAT_URL });
    expect(calls).toHaveLength(1);
    expect(decodeURIComponent(calls[0].path)).toContain(`topic eq '${TOPIC}'`);
    expect(calls[0].path).toContain('$expand=members');
    expect(calls[0].path).not.toMatch(/messages/);
    expect(Array.from(calls[0].scopes || [])).toEqual(['https://graph.microsoft.com/Chat.Read']);
    expect(calls[0].scopes!.silent).toBe(true);
  });
  it("방 이름의 작은따옴표는 두 번 써서 거르기 글이 깨지지 않는다", async () => {
    const { g, calls } = fakeGraph({});
    await findGroupChat(g as never, [mail(1), mail(2)], { me: ME, topic: "물리 'A'" });
    expect(decodeURIComponent(calls[0].path)).toContain("topic eq '물리 ''A'''");
  });
  it('방 이름을 바꿨으면 최근 채팅에서 같은 사람들 방을 찾는다(여러 쪽)', async () => {
    const { g, calls } = fakeGraph({ pages: [[chat('o', [mail(9), mail(8)])], [chat('c2', [mail(1), mail(2)], { topic: '바꾼 이름' })]] });
    const f = await findGroupChat(g as never, [mail(2), mail(1)], { me: ME, topic: TOPIC });
    expect(f && f.id).toBe('c2');
    expect(calls).toHaveLength(3);
  });
  it(`최근 채팅은 ${FIND_CHAT_MAX_PAGES}쪽까지만 본다`, async () => {
    const pages = Array.from({ length: FIND_CHAT_MAX_PAGES + 2 }, () => [chat('o', [mail(9), mail(8)])]);
    pages[FIND_CHAT_MAX_PAGES + 1] = [chat('late', [mail(1), mail(2)])];
    const { g, calls } = fakeGraph({ pages });
    expect(await findGroupChat(g as never, [mail(1), mail(2)], { me: ME })).toBeUndefined();
    expect(calls).toHaveLength(FIND_CHAT_MAX_PAGES);
  });
  it('찾은 방은 기억해 다시 누르면 Graph를 다시 부르지 않는다. 못 찾은 것은 기억하지 않는다', async () => {
    const none = fakeGraph({});
    expect(await findGroupChat(none.g as never, [mail(1), mail(2)], { me: ME, topic: TOPIC })).toBeUndefined();
    const { g, calls } = fakeGraph({ byTopic: [chat('c1', [mail(1), mail(2)])] });
    await findGroupChat(g as never, [mail(1), mail(2)], { me: ME, topic: TOPIC });
    await findGroupChat(g as never, [mail(2), mail(1)], { me: ME, topic: TOPIC });
    expect(calls).toHaveLength(1);
  });
  it('방 이름 거르기를 받지 않아도 최근 채팅에서 찾는다', async () => {
    const { g } = fakeGraph({ topicFail: true, pages: [[chat('c3', [mail(1), mail(2)])]] });
    expect((await findGroupChat(g as never, [mail(1), mail(2)], { me: ME, topic: TOPIC }))!.id).toBe('c3');
  });
});


describe('44회차 1차 검토 반영', () => {
  it('예전 버그로 같은 방이 여러 개면 가장 최근에 대화한 방', async () => {
    const at = (d: string): Partial<IChat> => ({ lastMessagePreview: { createdDateTime: d } });
    const { g } = fakeGraph({
      byTopic: [chat('old', [mail(1), mail(2)], at('2026-12-01T00:00:00Z')), chat('new', [mail(1), mail(2)], at('2026-12-20T00:00:00Z')), chat('mid', [mail(1), mail(2)], at('2026-12-10T00:00:00Z'))]
    });
    expect((await findGroupChat(g as never, [mail(1), mail(2)], { me: ME, topic: TOPIC }))!.id).toBe('new');
  });
  it('방 이름이 같고 학생이 모두 있으면 다른 선생님을 더 넣은 방도 연다. 이름이 다르면 열지 않는다', () => {
    const c = chat('t', [mail(1), mail(2), 'co@school.example'], { topic: TOPIC });
    expect(chatMatch(c, [mail(1), mail(2)], { mail: ME }, TOPIC)).toBe('topic');
    expect(chatMatch({ ...c, topic: '다른 방' }, [mail(1), mail(2)], { mail: ME }, TOPIC)).toBeUndefined();
    // 학생이 빠진 방(수강 학생이 늘어남)은 열지 않는다
    expect(chatMatch(chat('t', [mail(1)], { topic: TOPIC }), [mail(1), mail(2)], { mail: ME }, TOPIC)).not.toBe('same');
  });
  it('나는 계정 id로도 가려 뺀다(채팅에 적힌 내 계정이 로그인 계정과 달라도)', () => {
    const c: IChat = { id: 'a', chatType: 'group', members: [{ userId: 'me-id', email: 'alias@school.example' }, { email: mail(1) }, { email: mail(2) }] };
    expect(chatMatch(c, [mail(1), mail(2)], { id: 'me-id', mail: ME })).toBe('same');
    expect(chatMatch(c, [mail(1), mail(2)], { mail: ME })).toBeUndefined();
  });
  it('채팅 목록의 구성원이 덜 왔으면 구성원 목록으로 다시 확인해 맞으면 연다', async () => {
    const { g, calls } = fakeGraph({
      pages: [[chat('cut', [mail(1)])]],
      members: { cut: [{ email: ME }, { email: mail(1) }, { email: mail(2) }] }
    });
    expect((await findGroupChat(g as never, [mail(1), mail(2)], { me: ME }))!.id).toBe('cut');
    expect(calls.some((c) => c.path === '/chats/cut/members')).toBe(true);
  });
  it('메일 칸이 빈 학생이 있어도 방 이름이 같고 못 찾은 학생 수가 그 이하면 연다. 이름이 다르면 열지 않는다', () => {
    const c: IChat = { id: 'a', chatType: 'group', topic: TOPIC, members: [{ email: ME }, { email: mail(1) }, { userId: 'u2' }] };
    expect(chatMatch(c, [mail(1), mail(2)], { mail: ME }, TOPIC)).toBe('topic');
    expect(chatMatch({ ...c, topic: '다른 방' }, [mail(1), mail(2)], { mail: ME }, TOPIC)).toBeUndefined();
    expect(chatMatch(c, [mail(1), mail(2), mail(3)], { mail: ME }, TOPIC)).toBe('short');
  });
  it('CHT-4 이름만 같은 지난 학년도 방(계정이 빈 구성원)은 열지 않는다: 확인된 학생이 절반보다 적거나 지난 학년도에 만든 방', () => {
    const now = new Date();
    const y = now.getMonth() < 2 ? now.getFullYear() - 1 : now.getFullYear();
    const old = new Date(y, 1, 20).toISOString();
    const recent = new Date(y, 2, 2).toISOString();
    const me = { mail: ME };
    const users = [mail(1), mail(2), mail(3), mail(4)];
    const room = (known: number[], blank: number, createdDateTime?: string): Parameters<typeof chatMatch>[0] => ({
      id: 'r',
      chatType: 'group',
      topic: TOPIC,
      createdDateTime,
      members: [{ email: ME }, ...known.map((n) => ({ email: mail(n) })), ...Array.from({ length: blank }, (_, i) => ({ userId: `u${i}` }))]
    });
    // 작년 방: 올해 학생이 한 명도 확인되지 않음
    expect(chatMatch(room([], 5), users, me, TOPIC)).toBeUndefined();
    expect(chatMatch(room([91, 92], 4), users, me, TOPIC)).toBeUndefined();
    expect(chatMatch(room([1], 3), users, me, TOPIC)).toBeUndefined();
    // 절반 이상 확인되면 이번 학년도에 만든 방만
    expect(chatMatch(room([1, 2], 2, old), users, me, TOPIC)).toBeUndefined();
    expect(chatMatch(room([1, 2], 2, recent), users, me, TOPIC)).toBe('topic');
    // 학생이 모두 확인된 방은 언제 만들었든 연다
    expect(chatMatch(room([1, 2, 3, 4], 1, old), users, me, TOPIC)).toBe('topic');
  });
  it('최근 채팅 정렬에는 lastMessagePreview도 펼친다', async () => {
    const { g, calls } = fakeGraph({});
    await findGroupChat(g as never, [mail(1), mail(2)], { me: ME });
    expect(calls[0].path).toContain('$expand=members,lastMessagePreview&$orderby=lastMessagePreview/createdDateTime desc');
  });
});

describe('열 주소(groupChatOpenUrl)', () => {
  const part = groupChatLinks([mail(1), mail(2)], { me: ME, topic: TOPIC }).parts[0];
  it('기존 방이 있으면 그 방 주소', async () => {
    const { g } = fakeGraph({ byTopic: [chat('c1', [mail(1), mail(2)], { webUrl: CHAT_URL })] });
    expect(await groupChatOpenUrl(g as never, part, { me: ME, topic: TOPIC })).toBe(CHAT_URL);
  });
  it('없거나, 권한이 없어 못 읽거나, 너무 늦으면 새 채팅 주소(예전처럼)', async () => {
    expect(await groupChatOpenUrl(fakeGraph({}).g as never, part, { me: ME, topic: TOPIC })).toBe(part.url);
    expect(await groupChatOpenUrl(fakeGraph({ fail: true }).g as never, part, { me: ME, topic: TOPIC })).toBe(part.url);
    expect(await groupChatOpenUrl(fakeGraph({ slow: 200, byTopic: [chat('c1', [mail(1), mail(2)])] }).g as never, part, { me: ME, topic: TOPIC, timeoutMs: 20 })).toBe(part.url);
    // 늦은 찾기는 시간 초과 뒤에도 돌아 방(c1)을 기억하므로, 뒤 시험의 '기존 방 없음'을 깨지 않게 끝날 때까지 기다린다
    await new Promise((resolve) => setTimeout(resolve, 250));
    expect(await groupChatOpenUrl(undefined, part, { me: ME })).toBe(part.url);
  });
  it('Graph webUrl이 Teams 주소가 아니면 채팅 id로 연다', () => {
    expect(existingChatUrl({ id: '19:abc@thread.v2', webUrl: 'http://evil.example/x' })).toBe(
      `https://teams.microsoft.com/l/chat/${encodeURIComponent('19:abc@thread.v2')}/conversations`
    );
    expect(existingChatUrl({ id: 'x', webUrl: CHAT_URL })).toBe(CHAT_URL);
  });
});

describe('단추를 누르면 기존 방을 연다(분반 명단·우리 반 같은 단추)', () => {
  let root: Root | undefined;
  let host: HTMLElement;
  afterEach(() => {
    if (root) act(() => root!.unmount());
    root = undefined;
    setHostLinkOpener(undefined);
    if (host) host.remove();
  });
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
    for (let i = 0; i < 5; i++)
      await act(async () => {
        await new Promise((resolve) => setTimeout(resolve, 0));
      });
  };
  for (const folder of [false, true])
    it(`${folder ? '우리 반' : '분반 명단'}: 두 번 눌러도 같은 기존 방, 링크 주소는 새 채팅 주소 그대로`, async () => {
      const opened: string[] = [];
      setHostLinkOpener(async (u) => {
        opened.push(u);
      });
      const { g } = fakeGraph({ byTopic: [chat('c1', [mail(1), mail(2)], { webUrl: CHAT_URL })] });
      await mount(<GroupChatButtons emails={[mail(1), mail(2), ME]} me={ME} topic={TOPIC} folder={folder} graph={g as never} />);
      const a = Array.from(host.querySelectorAll('a')).find((x) => (x.textContent || '').indexOf('팀즈 단체 채팅 열기') >= 0) as HTMLAnchorElement;
      expect(a.getAttribute('href')).toContain('/l/chat/0/0?users=');
      expect(a.title).toContain('전에 같은 학생들과 만든 채팅이 있으면 그 채팅으로 들어갑니다');
      for (let i = 0; i < 2; i++) {
        await act(async () => {
          a.click();
        });
        await flush();
      }
      expect(opened).toEqual([CHAT_URL, CHAT_URL]);
    });
  it('웹 Teams(브라우저)도 새 탭을 미리 열지 않고 Teams에게 연다', async () => {
    const opened: string[] = [];
    setHostLinkOpener(async (u) => {
      opened.push(u);
    }, { inBrowser: true });
    const spy = jest.spyOn(window, 'open').mockImplementation(() => null);
    const { g } = fakeGraph({ byTopic: [chat('c1', [mail(1), mail(2)], { webUrl: CHAT_URL })] });
    await mount(<GroupChatButtons emails={[mail(1), mail(2)]} me={ME} topic={TOPIC} graph={g as never} />);
    await act(async () => {
      (host.querySelector('a') as HTMLAnchorElement).click();
    });
    await flush();
    expect(spy).not.toHaveBeenCalled();
    expect(opened).toEqual([CHAT_URL]);
    spy.mockRestore();
  });
  it('Teams 밖은 누른 그때 빈 창을 열고 찾은 방으로 보낸다', async () => {
    const win = { location: { href: '' }, opener: {} as unknown, close: jest.fn() };
    const spy = jest.spyOn(window, 'open').mockImplementation(() => win as never);
    const { g } = fakeGraph({ byTopic: [chat('c1', [mail(1), mail(2)], { webUrl: CHAT_URL })] });
    await mount(<GroupChatButtons emails={[mail(1), mail(2)]} me={ME} topic={TOPIC} graph={g as never} />);
    await act(async () => {
      (host.querySelector('a') as HTMLAnchorElement).click();
    });
    await flush();
    expect(spy).toHaveBeenCalledTimes(1);
    expect(spy.mock.calls[0][0]).toBe('');
    expect(win.location.href).toBe(CHAT_URL);
    spy.mockRestore();
  });
  it('기존 방이 없으면 새 채팅 주소를 연다', async () => {
    const opened: string[] = [];
    setHostLinkOpener(async (u) => {
      opened.push(u);
    });
    const { g } = fakeGraph({});
    await mount(<GroupChatButtons emails={[mail(1), mail(2)]} me={ME} topic={TOPIC} graph={g as never} />);
    const a = host.querySelector('a') as HTMLAnchorElement;
    await act(async () => {
      a.click();
    });
    await flush();
    expect(opened).toEqual([a.getAttribute('href')]);
  });
});
