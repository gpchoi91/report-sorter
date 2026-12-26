/**
 * @jest-environment jsdom
 */
/* eslint-disable @typescript-eslint/no-explicit-any */
/**
 * 채팅·회람·투표·모임 보내기 점검(2026-12-26 CHT-1~9): 이미 받은 분께 두 번 가지 않는지, 쓰던 글이 사라지지 않는지
 * 화면을 실제로 그려서 확인한다. 그래프는 가짜이고 이름·주소는 모두 지어낸 것이다.
 */
import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { TextEncoder as TE, TextDecoder as TD } from 'util';
import { SendChatView } from './SendChatView';
import { DirectChatView } from './DirectChatView';
import { CircularView } from './CircularView';
import { PollView } from './PollView';
import { MeetingSheet } from './MeetingSheet';
import { stayWhy } from './useLeaveGuard';
import { CircularStore } from '../services/circular';
import { IPoll, PollStore, pollRemindTargets } from '../services/poll';
import { DirectChat } from '../services/directChat';
import * as savedMsgs from '../services/savedMsgs';
import * as teachersSvc from '../services/teachers';
import * as scheduleSource from '../services/scheduleSource';
import * as meetingSvc from '../services/meeting';
import { mayHaveArrived } from '../services/limits';

Object.assign(global, { TextEncoder: (global as any).TextEncoder || TE, TextDecoder: (global as any).TextDecoder || TD });
const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;
const flush = async (n = 10): Promise<void> => {
  for (let i = 0; i < n; i++)
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 0));
    });
};
if (Object.getOwnPropertyDescriptor(HTMLElement.prototype, 'innerText') === undefined)
  Object.defineProperty(HTMLElement.prototype, 'innerText', {
    configurable: true,
    get(this: HTMLElement) {
      return this.textContent || '';
    },
    set(this: HTMLElement, v: string) {
      this.textContent = v;
    }
  });

let root: Root | undefined;
let host: HTMLElement;
beforeEach(() => {
  (globalThis as any).IS_REACT_ACT_ENVIRONMENT = true;
  host = document.createElement('div');
  document.body.appendChild(host);
  jest.spyOn(scheduleSource, 'loadSchedule').mockRejectedValue(new Error('시간표 없음'));
});
afterEach(() => {
  act(() => {
    if (root) root.unmount();
  });
  root = undefined;
  document.body.innerHTML = '';
  jest.useRealTimers();
  jest.restoreAllMocks();
  // 화면을 닫으면 '떠나기 전에 묻기'도 남지 않는다
  expect(stayWhy()).toBeUndefined();
});

const render = async (el: React.ReactElement): Promise<void> => {
  root = createRoot(host);
  await act(async () => (root as Root).render(el));
  await flush();
};
const text = (): string => document.body.textContent || '';
const buttons = (): HTMLButtonElement[] => Array.prototype.slice.call(document.querySelectorAll('button')) as HTMLButtonElement[];
/** 확인창에 답한 뒤 창이 사라질 때까지(0.2초쯤, 그동안은 바깥 누르기가 막힘) */
const settle = async (): Promise<void> => {
  await act(async () => {
    await new Promise((resolve) => setTimeout(resolve, 350));
  });
};
const nameOf = (b: HTMLElement): string => (b.textContent || '').trim();
/** 맨 나중에 뜬 것(확인창)이 먼저 */
const find = (t: string | RegExp): HTMLButtonElement | undefined => buttons().filter((x) => (typeof t === 'string' ? nameOf(x) === t : t.test(nameOf(x)))).pop();
const click = async (t: string | RegExp, n?: number): Promise<void> => {
  const b = find(t);
  if (!b) throw new Error(`단추 없음: ${String(t)} / ${buttons().map(nameOf).join('|')}`);
  const inDialog = !!b.closest('.ms-Dialog-main');
  await act(async () => {
    b.dispatchEvent(new MouseEvent('click', { bubbles: true }));
  });
  if (inDialog) await settle();
  await flush(n);
};
const box = (): HTMLElement => document.querySelector('[role="textbox"]') as HTMLElement;
const write = async (html: string): Promise<void> => {
  await act(async () => {
    box().innerHTML = html;
    box().dispatchEvent(new Event('input', { bubbles: true }));
  });
};
const setInput = async (el: HTMLInputElement | HTMLTextAreaElement, v: string): Promise<void> => {
  const proto = el instanceof HTMLTextAreaElement ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype;
  await act(async () => {
    (Object.getOwnPropertyDescriptor(proto, 'value') as PropertyDescriptor).set!.call(el, v);
    el.dispatchEvent(new Event('input', { bubbles: true }));
  });
};
const attach = async (name: string): Promise<void> => {
  const input = document.querySelector('input[type=file]') as HTMLInputElement;
  const f = new File([new Uint8Array([1, 2])], name);
  (f as any).arrayBuffer = async () => new ArrayBuffer(2);
  Object.defineProperty(input, 'files', { value: [f], configurable: true });
  await act(async () => {
    input.dispatchEvent(new Event('change', { bubbles: true }));
  });
  await flush();
};
const err = (status: number): Error => Object.assign(new Error('x'), { status });

const teacher = (id: string, name: string): any => ({ id, name, displayName: name, email: `${id}@s.kr`, upn: `${id}@s.kr`, dept: '과학', title: '' });
const T = [teacher('a', '가선생'), teacher('b', '나선생'), teacher('c', '다선생')];
const data = {
  me: { id: 'me', displayName: '라선생', mail: 'me@s.kr', userPrincipalName: 'me@s.kr' },
  homerooms: [],
  students: [],
  settings: {},
  settingsLoc: { driveId: 'd', path: 'p' }
} as any;

/** 가짜 그래프: 받은 횟수를 세고, fail[id]에 넣은 오류를 차례로 던진다. arrive면 받은 뒤 답만 끊김 */
const fakeGraph = (): { g: any; got: { [id: string]: number }; fail: { [id: string]: (Error | undefined)[] }; share: (Error | undefined)[]; hold: { on?: Promise<void> } } => {
  const got: { [id: string]: number } = {};
  const fail: { [id: string]: (Error | undefined)[] } = {};
  const share: (Error | undefined)[] = [];
  const hold: { on?: Promise<void> } = {};
  const post = async (id: string): Promise<void> => {
    if (hold.on) await hold.on;
    const e = (fail[id] || []).shift();
    if (!e || mayHaveArrived(e)) got[id] = (got[id] || 0) + 1;
    if (e) throw e;
  };
  const g = {
    myDriveId: async () => 'dr',
    upload: async () => ({ id: 'i', eTag: '"{11111111-1111-1111-1111-111111111111},1"', webUrl: 'https://x/y', name: 'f' }),
    shareWith: async () => {
      const e = share.shift();
      if (e) throw e;
    },
    oneOnOneChat: async (_me: string, o: string) => o,
    sendOneOnOne: async (_me: string, o: string) => post(o),
    call: async (m: string, p: string) => {
      const x = /\/chats\/(\w+)\/messages$/.exec(p);
      if (m === 'POST' && x) {
        await post(x[1]);
        return {};
      }
      throw err(404);
    }
  };
  return { g, got, fail, share, hold };
};

describe('여러 선생님께 보내기(CHT-1·8): 이미 받은 분은 어느 갈래에서도 다시 보내기 대상이 아니다', () => {
  const open = async (g: any, file = true): Promise<void> => {
    jest.spyOn(teachersSvc, 'loadTeacherList').mockResolvedValue(T);
    await render(<SendChatView graph={g} data={data} config={{} as any} circular={{ state: 'on' } as any} />);
    await click(/전체 선생님/);
    await write('안내드립니다');
    if (file) await attach('a.pdf');
    await click('3명께 보내기');
  };

  it('다시 보내다 파일 공유가 실패해도 못 받은 분만 대상으로 남고, 첨부가 지워졌으면(404) 새로 올린다', async () => {
    const f = fakeGraph();
    f.fail.b = [err(403)];
    const up = jest.spyOn(f.g, 'upload');
    await open(f.g);
    await click('보내기');
    expect(f.got).toEqual({ a: 1, c: 1 });
    f.share.push(err(503), err(404));
    await click('못 받은 1명께 다시 보내기');
    await click('보내기');
    expect(text()).toContain('파일을 공유하지 못해 다시 보내지 않았습니다');
    expect(text()).toContain('2명께 보냈습니다.');
    expect(find(/3명께 보내기/)).toBeUndefined();
    await click('못 받은 1명께 다시 보내기');
    await click('보내기');
    expect(up).toHaveBeenCalledTimes(1);
    await click('못 받은 1명께 다시 보내기');
    await click('보내기');
    expect(up).toHaveBeenCalledTimes(2);
    expect(f.got).toEqual({ a: 1, b: 1, c: 1 });
    expect(text()).toContain('3명께 보냈습니다.');
    // CHT-8: 모두 간 뒤에는 못 보냈다는 막대가 없다
    expect(text()).not.toContain('보내지 않았습니다');
  });

  it('처음 보내기에서 파일 공유가 실패하면 아무도 받지 않았으니 쓰기 상태로 돌아간다', async () => {
    const f = fakeGraph();
    f.share.push(err(503));
    await open(f.g);
    await click('보내기');
    expect(f.got).toEqual({});
    expect(text()).toContain('파일을 올리지 못해 보내지 않았습니다');
    expect(find('3명께 보내기')).toBeDefined();
  });

  it('응답이 끊긴 분(이미 받았을 수 있음)은 다시 보내다 파일 공유 실패·권한 오류가 나도 표시와 물음이 남는다', async () => {
    const f = fakeGraph();
    f.fail.b = [err(504), err(403)];
    await open(f.g);
    await click('보내기');
    expect(find('확인이 필요한 1명께 보내기')).toBeDefined();
    f.share.push(err(503));
    await click('확인이 필요한 1명께 보내기');
    await click('그래도 보내기');
    expect(find('확인이 필요한 1명께 보내기')).toBeDefined();
    expect(find(/못 받은/)).toBeUndefined();
    // 이번에는 403: 이번 것은 안 갔지만 지난번 것이 갔을 수 있다
    await click('확인이 필요한 1명께 보내기');
    await click('그래도 보내기');
    expect(find('확인이 필요한 1명께 보내기')).toBeDefined();
    expect(find(/못 받은/)).toBeUndefined();
    expect(f.got).toEqual({ a: 1, b: 1, c: 1 });
  });

  it('응답이 끊긴 분께 다시 보내다 그만 보내기를 눌러도 표시가 남는다', async () => {
    const f = fakeGraph();
    f.fail.b = [err(504)];
    f.fail.c = [err(504)];
    await open(f.g, false);
    await click('보내기');
    let release: () => void = () => undefined;
    f.hold.on = new Promise<void>((resolve) => (release = resolve));
    await click('확인이 필요한 2명께 보내기');
    await click('그래도 보내기');
    await click('그만 보내기');
    f.hold.on = undefined;
    await act(async () => release());
    await flush();
    // b는 이번에 갔고, c는 보내지 않았지만 지난번에 받았을 수 있다
    expect(f.got).toEqual({ a: 1, b: 2, c: 1 });
    expect(find('확인이 필요한 1명께 보내기')).toBeDefined();
    expect(find(/못 받은/)).toBeUndefined();
  });

  it('그림을 못 받는 분(413)·로그인 만료(401)로 실패한 분만 다시 간다', async () => {
    const f = fakeGraph();
    f.fail.b = [err(413)];
    f.fail.c = [err(401), err(401)];
    await open(f.g, false);
    await click('보내기');
    await click('못 받은 2명께 다시 보내기');
    await click('보내기');
    await click('못 받은 1명께 다시 보내기');
    await click('보내기');
    expect(f.got).toEqual({ a: 1, b: 1, c: 1 });
  });

  it('CHT-8 새 메시지 쓰기를 누르면 앞 메시지의 오류 막대가 없어진다', async () => {
    const f = fakeGraph();
    f.fail.a = [err(503)];
    f.fail.b = [err(503)];
    f.fail.c = [err(503)];
    f.share.push(undefined, err(503));
    await open(f.g);
    await click('보내기');
    await click('못 받은 3명께 다시 보내기');
    await click('보내기');
    expect(text()).toContain('파일을 공유하지 못해');
    await click('새 메시지 쓰기');
    expect(text()).not.toContain('파일을 공유하지 못해');
  });

  it('보낸 뒤 받던 응답이 잘린 것도 이미 갔을 수 있는 실패로 본다', () => {
    expect(mayHaveArrived(new TypeError('network error'))).toBe(true);
    expect(mayHaveArrived(new TypeError('The network connection was lost.'))).toBe(true);
    expect(mayHaveArrived(new SyntaxError('Unexpected end of JSON input'))).toBe(true);
    expect(mayHaveArrived(new Error('첨부 정보를 만들지 못했습니다.'))).toBe(false);
  });
});

describe('1:1 대화(CHT-2)', () => {
  const setup = (): { send: jest.SpyInstance; done: () => Promise<void>; fail: (e: Error) => Promise<void> } => {
    jest.spyOn(savedMsgs.SavedMsgStore.prototype, 'load').mockResolvedValue({ items: [], migrated: false });
    jest.spyOn(savedMsgs, 'cleanLegacyVersions').mockResolvedValue(undefined);
    jest.spyOn(DirectChat.prototype, 'recents').mockResolvedValue([]);
    jest.spyOn(DirectChat.prototype, 'chatWith').mockImplementation(async (uid: string) => `chat-${uid}`);
    jest.spyOn(DirectChat.prototype, 'markRead').mockResolvedValue(true);
    jest.spyOn(DirectChat.prototype, 'attach').mockResolvedValue([]);
    jest.spyOn(DirectChat.prototype, 'messages').mockResolvedValue({ items: [] } as any);
    let ok: (v: any) => void = () => undefined;
    let no: (e: Error) => void = () => undefined;
    const send = jest.spyOn(DirectChat.prototype, 'send').mockImplementation(
      () =>
        new Promise((resolve, reject) => {
          ok = resolve;
          no = reject;
        })
    );
    const finish = async (f: () => void): Promise<void> => {
      await act(async () => f());
      await flush();
    };
    return { send, done: () => finish(() => ok('normal')), fail: (e) => finish(() => no(e)) };
  };
  const view = <DirectChatView graph={{} as any} data={data} config={{} as any} teachers={T} />;

  it("보내고 바로 '← 목록'을 눌러도, 간 글·첨부는 다시 열었을 때 입력 칸에 남지 않는다", async () => {
    const s = setup();
    await render(view);
    await click(/가선생/);
    await write('내일 회의 10시');
    await attach('안건.pdf');
    await click('보내기');
    await click('← 목록');
    await s.done();
    await click(/가선생/);
    expect(s.send).toHaveBeenCalledTimes(1);
    expect(box().textContent).toBe('');
    expect(text()).not.toContain('안건.pdf');
    expect(stayWhy('direct')).toBeUndefined();
  });

  it('보내는 사이 나갔다가 바로 되돌아와도(대화를 읽는 중) 간 글은 비워진다', async () => {
    const s = setup();
    await render(view);
    await click(/가선생/);
    await write('내일 회의 10시');
    await click('보내기');
    await click('← 목록');
    jest.spyOn(DirectChat.prototype, 'chatWith').mockImplementation(() => new Promise(() => undefined));
    await click(/가선생/);
    expect(box().textContent).toBe('내일 회의 10시');
    await s.done();
    expect(box().textContent).toBe('');
  });

  it('실패하면 글은 남고, 까닭은 보낸 선생님 화면에만 보인다', async () => {
    const s = setup();
    await render(view);
    await click(/가선생/);
    await write('내일 회의 10시');
    await click('보내기');
    await click(/나선생/);
    await s.fail(err(403));
    expect(text()).not.toContain('보내지 못했습니다');
    expect(text()).toContain('가선생 선생님께 보낸 메시지가 가지 않았을 수 있습니다');
    await click(/^가가선생/);
    expect(text()).toContain('보내지 못했습니다');
    expect(box().textContent).toBe('내일 회의 10시');
    await click(/^나나선생/);
    expect(text()).not.toContain('보내지 못했습니다');
  });
});

describe('회람(CHT-6·7·8)', () => {
  const open = async (g: any, chat = false): Promise<void> => {
    jest.spyOn(teachersSvc, 'loadTeacherList').mockResolvedValue(T);
    jest.spyOn(CircularStore.prototype, 'list').mockResolvedValue({ items: [], more: false, failed: 0 } as any);
    jest.spyOn(CircularStore.prototype, 'create').mockResolvedValue(undefined as any);
    await render(
      chat ? (
        <SendChatView graph={g} data={data} config={{} as any} circular={{ state: 'on' } as any} openTab={{ n: 1 } as any} />
      ) : (
        <CircularView graph={g} data={data} config={{} as any} appName="앱" />
      )
    );
    await click(/^✏️ 새 회람$/);
    await click(/전체 선생님/);
    await setInput(document.querySelector('input[maxlength]') as HTMLInputElement, '연수 안내');
    await setInput(Array.prototype.slice.call(document.querySelectorAll('textarea')).filter((x: HTMLTextAreaElement) => !!x.placeholder)[0], '내용입니다');
  };
  const title = (): string => (document.querySelector('input[maxlength]') as HTMLInputElement).value;

  it('CHT-6 쓰다가 보낸 회람을 보고 와도, 새로 고침이 실패해도 제목·내용이 남는다', async () => {
    await open(fakeGraph().g);
    await click(/보낸 회람/);
    expect(text()).toContain('보낸 회람이 없습니다');
    await click(/^✏️ 새 회람$/);
    expect(title()).toBe('연수 안내');
    jest.spyOn(CircularStore.prototype, 'list').mockRejectedValue(err(503));
    await click(/새로 고침/);
    expect(text()).toContain('회람을 읽지 못했습니다');
    expect(title()).toBe('연수 안내');
    expect(find('3명께 회람 보내기')).toBeDefined();
  });

  it('CHT-6 채팅 보내기의 다른 탭으로 옮기려 하면 묻고, 계속 적기를 누르면 그대로다. 보내는 중이면 옮기지 않는다', async () => {
    const f = fakeGraph();
    await open(f.g, true);
    await click(/여러 선생님께/);
    expect(text()).toContain('적던 내용이 있습니다');
    await click('계속 적기');
    expect(title()).toBe('연수 안내');
    let release: () => void = () => undefined;
    f.hold.on = new Promise<void>((resolve) => (release = resolve));
    await click('3명께 회람 보내기');
    await click('3명께 보내기');
    await click(/여러 선생님께/);
    expect(text()).toContain('보내는 중입니다');
    await click('확인');
    await act(async () => release());
    await flush();
    expect(text()).toContain('채팅 알림 3명');
    await click(/여러 선생님께/);
    expect(document.querySelector('input[maxlength="100"]')).toBeNull();
    expect(text()).toContain('받는 선생님 고르기');
    expect(text()).not.toContain('회람 내용');
  });

  it('CHT-7·8 응답이 끊긴 분은 따로 알리고 묻고 보낸다. 못 보낸 분만 바로 다시 간다', async () => {
    const f = fakeGraph();
    f.fail.a = [err(504), err(403)];
    f.fail.b = [err(403)];
    await open(f.g);
    await click('3명께 회람 보내기');
    await click('3명께 보내기');
    expect(text()).toContain('채팅을 못 보낸 분: 나선생 (');
    expect(text()).toContain('⚠ 가선생 선생님은 응답이 끊겨 이미 받았을 수 있습니다');
    await click('채팅 못 보낸 1명께 다시 보내기');
    expect(f.got).toEqual({ a: 1, b: 1, c: 1 });
    // 다른 탭을 보고 와도 다시 보내기가 남아 있다
    await click(/보낸 회람/);
    await click(/^✏️ 새 회람$/);
    await click('확인이 필요한 1명께 보내기');
    expect(f.got.a).toBe(1);
    await click('그래도 보내기');
    // 다시 보내기가 403이어도 지난번에 받았을 수 있다는 표시는 남는다
    expect(find('확인이 필요한 1명께 보내기')).toBeDefined();
    expect(find(/채팅 못 보낸/)).toBeUndefined();
  });

  it('CHT-8 요청이 많아 멈춘 뒤 다시 보내 모두 가면 막대가 없어지고, 다른 탭을 보고 오면 빈 칸이다', async () => {
    const f = fakeGraph();
    const many = [teacher('d', '마선생'), teacher('e', '바선생')];
    T.push(...many);
    try {
      ['a', 'b', 'c', 'd', 'e'].forEach((k, i) => (f.fail[k] = i < 3 ? [err(503)] : []));
      await open(f.g);
      await click('5명께 회람 보내기');
      await click('5명께 보내기');
      expect(text()).toContain('남은 분께는 보내지 않았습니다');
      await click('채팅 못 보낸 5명께 다시 보내기');
      expect(text()).toContain('채팅 알림 5명');
      expect(text()).not.toContain('남은 분께는 보내지 않았습니다');
      expect(f.got).toEqual({ a: 1, b: 1, c: 1, d: 1, e: 1 });
      await click(/보낸 회람/);
      await click(/^✏️ 새 회람$/);
      expect(title()).toBe('');
      expect(find('회람 보내기')).toBeDefined();
    } finally {
      T.splice(3);
    }
  });
});

describe('투표 다시 알리기(CHT-3)', () => {
  const p = {
    id: '20261201-0900-ab',
    question: '연수 날짜',
    options: ['화', '목'],
    by: '라선생',
    byEmail: 'me@s.kr',
    byId: 'me',
    at: '2026-12-01T00:00:00.000Z',
    to: T.slice(0, 3).map((t) => ({ id: t.id, name: t.name, email: t.email }))
  } as unknown as IPoll;
  const vote = (id: string, extra: object = {}): any => ({ email: `${id}@s.kr`, at: '', choices: [0], ...extra });
  const open = async (g: any, fresh: any): Promise<void> => {
    const st = { p, votes: [], full: true } as any;
    jest.spyOn(PollStore.prototype, 'list').mockResolvedValue({ items: [st], more: false, failed: 0 } as any);
    const reload = jest.spyOn(PollStore.prototype, 'reload').mockResolvedValue(st);
    jest.spyOn(PollStore.prototype, 'update').mockImplementation(async (x: any, fn: any) => ({ ...x, ...fn(x) }));
    await render(<PollView graph={g} data={data} config={{} as any} />);
    reload.mockResolvedValue(fresh);
    await click(/안 한 분께 다시 알리기/);
    await click('보내기');
  };

  it('화면을 연 뒤 투표한 분과 응답을 읽지 못한 분께는 보내지 않는다', async () => {
    const f = fakeGraph();
    await open(f.g, { p, votes: [vote('a'), vote('b', { choices: undefined, unread: true })], full: true });
    expect(f.got).toEqual({ c: 1 });
    expect(text()).toContain('응답을 읽지 못한 1명께는 보내지 않았습니다');
  });
  it('그사이 마감되거나 지워졌거나 모두 투표했으면 보내지 않는다', async () => {
    for (const [fresh, msg] of [
      [{ p: { ...p, closed: true }, votes: [], full: true }, '그사이 마감된 투표'],
      [undefined, '그 투표는 지워졌습니다'],
      [{ p, votes: ['a', 'b', 'c'].map((x) => vote(x)), full: true }, '그사이 모두 투표해']
    ] as [any, string][]) {
      const f = fakeGraph();
      await open(f.g, fresh);
      expect(f.got).toEqual({});
      expect(text()).toContain(msg);
      act(() => (root as Root).unmount());
      root = undefined;
    }
  });
  it('나는 빼고, 번호(id) 없는 분도 뺀다', () => {
    const s = { p: { ...p, to: p.to.concat({ id: 'me', name: '라선생', email: 'ME@s.kr' }, { id: '', name: '마선생', email: 'e@s.kr' }) }, votes: [], full: true } as any;
    expect(pollRemindTargets(s, 'me@s.kr').map((x) => x.id)).toEqual(['a', 'b', 'c']);
  });
});

describe('모임 예약(CHT-9)', () => {
  it('응답이 끊기면 이미 만들어졌을 수 있다고 알린다. 다른 오류는 그대로', async () => {
    const make = jest.spyOn(meetingSvc, 'createMeeting').mockRejectedValueOnce(Object.assign(new Error('늦음'), { status: 0, code: 'timeout' })).mockRejectedValueOnce(new Error('그냥 안 됨'));
    // 토요일 낮: 처음 고르는 때가 다음 월요일이라 '지난 시각'이 아니다
    jest.useFakeTimers({
      now: new Date('2026-12-19T03:00:00.000Z'),
      doNotFake: ['nextTick', 'setImmediate', 'clearImmediate', 'setTimeout', 'clearTimeout', 'setInterval', 'clearInterval', 'queueMicrotask', 'requestAnimationFrame', 'cancelAnimationFrame', 'requestIdleCallback', 'cancelIdleCallback', 'hrtime', 'performance']
    });
    await render(<MeetingSheet graph={{} as any} data={data} config={{} as any} attendees={[T[0]]} notify={jest.fn()} onClose={() => undefined} />);
    await click(/모임 만들기/);
    expect(text()).toContain('모임이 이미 만들어졌을 수 있습니다');
    await click(/모임 만들기/);
    expect(text()).toContain('그냥 안 됨');
    expect(make).toHaveBeenCalledTimes(2);
  });
});
