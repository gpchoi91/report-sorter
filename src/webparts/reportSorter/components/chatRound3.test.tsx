/**
 * @jest-environment jsdom
 */
/* eslint-disable @typescript-eslint/no-explicit-any */
/**
 * 3회차: 채팅·투표 화면을 실제로 그려서 확인한다(R2C-18: 소스 글자 대신 동작).
 * 그래프는 지어낸 가짜이고, 이름·주소는 모두 지어낸 것이다.
 */
import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { MessageBarType } from '@fluentui/react';
import { ChatEditor, IChatEditorHandle } from './ChatEditor';
import { useLeaveWarning } from './useLeaveWarning';
import { BAD_LINK_NOTE, BlockedLink } from './BlockedLink';
import { barType } from './barMsg';
import { DirectChatView } from './DirectChatView';
import { PollView } from './PollView';
import { DirectChat, IChatMsg } from '../services/directChat';
import * as savedMsgs from '../services/savedMsgs';
import { ANON_NOTE, IPoll, IPollState, POLL_GONE_MSG, PollStore } from '../services/poll';
import { CircularView } from './CircularView';
import { CircularStore, ICircularState } from '../services/circular';
import * as teachersSvc from '../services/teachers';
import * as scheduleSource from '../services/scheduleSource';
import * as meetingSvc from '../services/meeting';
import * as auditSvc from '../services/audit';
import { MeetingSheet } from './MeetingSheet';
import { TextEncoder as TE, TextDecoder as TD } from 'util';

// 크기 확인(chatSizeProblem)이 TextEncoder를 쓴다. jsdom에는 없어 node 것을 쓴다
Object.assign(global, { TextEncoder: (global as any).TextEncoder || TE, TextDecoder: (global as any).TextDecoder || TD });

// React 18.3은 React.act를 쓴다(타입에는 아직 없어 test-utils 것으로 대신)
const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;

const flush = async (n = 10): Promise<void> => {
  for (let i = 0; i < n; i++) {
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 0));
    });
  }
};

// jsdom에는 innerText가 없어 글자(textContent)로 대신한다
if (!('innerText' in HTMLElement.prototype) || Object.getOwnPropertyDescriptor(HTMLElement.prototype, 'innerText') === undefined)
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
const g = globalThis as unknown as { IS_REACT_ACT_ENVIRONMENT?: boolean };

beforeEach(() => {
  g.IS_REACT_ACT_ENVIRONMENT = true;
  host = document.createElement('div');
  document.body.appendChild(host);
});
afterEach(() => {
  jest.useRealTimers();
  act(() => {
    if (root) root.unmount();
  });
  root = undefined;
  host.remove();
  document.body.innerHTML = '';
  jest.restoreAllMocks();
});

const render = async (el: React.ReactElement): Promise<void> => {
  root = createRoot(host);
  await act(async () => {
    (root as Root).render(el);
  });
  await flush();
};
const text = (): string => document.body.textContent || '';
const buttonByText = (t: string | RegExp): HTMLButtonElement => {
  const all = Array.prototype.slice.call(document.querySelectorAll('button')) as HTMLButtonElement[];
  const b = all.find((x) => (typeof t === 'string' ? (x.textContent || '').trim() === t : t.test(x.textContent || '')));
  if (!b) throw new Error(`단추 없음: ${String(t)}`);
  return b;
};
const linkByText = (t: string): HTMLElement => {
  const all = Array.prototype.slice.call(document.querySelectorAll('button, a')) as HTMLElement[];
  const b = all.find((x) => (x.textContent || '').trim() === t);
  if (!b) throw new Error(`링크 없음: ${t}`);
  return b;
};
const click = async (el: HTMLElement): Promise<void> => {
  await act(async () => {
    el.dispatchEvent(new MouseEvent('click', { bubbles: true }));
  });
  await flush();
};
const key = async (el: HTMLElement, init: KeyboardEventInit & { keyCode?: number }): Promise<void> => {
  await act(async () => {
    const e = new KeyboardEvent('keydown', { bubbles: true, cancelable: true, ...init });
    if (init.keyCode !== undefined) Object.defineProperty(e, 'keyCode', { get: () => init.keyCode });
    el.dispatchEvent(e);
  });
};
const typeInto = async (box: HTMLElement, html: string): Promise<void> => {
  await act(async () => {
    box.innerHTML = html;
    box.dispatchEvent(new Event('input', { bubbles: true }));
  });
};

// ---------------------------------------------------------------- 공용 조각

describe('결과 막대 색·막힌 주소·창 닫기 경고', () => {
  it('R2U-25 초록은 다 됐을 때만, 노랑은 일부만·확인 필요, 빨강은 안 됐을 때', () => {
    expect(barType({ ok: true })).toBe(MessageBarType.success);
    expect(barType({ ok: false, warn: true })).toBe(MessageBarType.warning);
    expect(barType({ ok: false })).toBe(MessageBarType.error);
  });

  it('R2U-19 막힌 주소는 단추·링크가 아니라 흐린 글이고, 까닭과 할 일이 마우스 없이도 보인다', async () => {
    await render(<BlockedLink icon="📎" name="안내문.pdf" extra="12KB" />);
    expect(host.querySelector('a')).toBeNull();
    expect(host.querySelector('button')).toBeNull();
    expect(host.textContent).toBe(`📎 안내문.pdf 12KB (${BAD_LINK_NOTE})`);
    expect(host.textContent).not.toMatch(/막았습니다/);
  });

  it('M-29 보내는 동안에만 창 닫기를 한 번 묻는다', async () => {
    function Probe(p: { on: boolean }): React.ReactElement {
      useLeaveWarning(p.on);
      return <span />;
    }
    const fire = (): Event => {
      const e = new Event('beforeunload', { cancelable: true });
      window.dispatchEvent(e);
      return e;
    };
    await render(<Probe on={false} />);
    expect(fire().defaultPrevented).toBe(false);
    await act(async () => (root as Root).render(<Probe on={true} />));
    expect(fire().defaultPrevented).toBe(true);
    await act(async () => (root as Root).render(<Probe on={false} />));
    expect(fire().defaultPrevented).toBe(false);
  });
});

// ---------------------------------------------------------------- 입력 칸

describe('ChatEditor(M-32·M-33)', () => {
  const mount = async (onSend: () => void, onFiles?: (f: File[]) => void): Promise<HTMLElement> => {
    const ref = React.createRef<IChatEditorHandle>();
    await render(<ChatEditor ref={ref} enterToSend onSend={onSend} importance="normal" onImportance={() => undefined} onFiles={onFiles} />);
    return host.querySelector('[role="textbox"]') as HTMLElement;
  };

  it('Enter는 보내고, 한글 조합 중(isComposing·keyCode 229)과 Shift+Enter는 보내지 않는다', async () => {
    const onSend = jest.fn();
    const box = await mount(onSend);
    await typeInto(box, '안녕하세요');
    await key(box, { key: 'Enter', isComposing: true });
    await key(box, { key: 'Enter', keyCode: 229 });
    await key(box, { key: 'Enter', shiftKey: true });
    expect(onSend).not.toHaveBeenCalled();
    await key(box, { key: 'Enter' });
    expect(onSend).toHaveBeenCalledTimes(1);
  });

  it('그림이 아닌 파일을 끌어 놓으면 버리지 않고 첨부로 넘긴다', async () => {
    const onFiles = jest.fn();
    const box = await mount(() => undefined, onFiles);
    const file = new File(['x'], '계획.hwp', { type: 'application/octet-stream' });
    await act(async () => {
      const e = new Event('drop', { bubbles: true, cancelable: true });
      Object.defineProperty(e, 'dataTransfer', { value: { files: [file] } });
      box.dispatchEvent(e);
    });
    expect(onFiles).toHaveBeenCalledWith([file]);
  });

  it('이모지 창은 열리면 첫 이모지에 초점이 가고 Esc로 닫힌다(M-34)', async () => {
    await mount(() => undefined);
    await click(host.querySelector('[aria-label="이모지"]') as HTMLElement);
    const box = host.querySelector('[role="listbox"]') as HTMLElement;
    expect(box).not.toBeNull();
    expect(document.activeElement && box.contains(document.activeElement)).toBe(true);
    await key(box, { key: 'Escape' });
    expect(host.querySelector('[role="listbox"]')).toBeNull();
  });
});

// ---------------------------------------------------------------- 1:1 대화

describe('DirectChatView(M-13·M-14·M-34, R2U-19)', () => {
  const teachers = [
    { id: 'A', name: '가선생', displayName: '가선생', email: 'a@s.kr', dept: '과학', title: '' },
    { id: 'B', name: '나선생', displayName: '나선생', email: 'b@s.kr', dept: '수학', title: '' }
  ] as any[];
  const data = { me: { id: 'ME', displayName: '다선생', mail: 'me@s.kr', userPrincipalName: 'me@s.kr' }, settings: {}, settingsLoc: { driveId: 'd', path: 'cfg' } } as any;
  const msg = (id: string, html: string, extra: Partial<IChatMsg> = {}): IChatMsg =>
    ({ id, at: `2026-12-09T0${id.length}:00:00.000Z`, html, fromId: 'A', fromName: '가선생', files: [], ...extra }) as any;

  const setup = (): { send: jest.Mock; messages: jest.SpyInstance } => {
    jest.spyOn(savedMsgs.SavedMsgStore.prototype, 'load').mockResolvedValue({ items: [], migrated: false });
    jest.spyOn(savedMsgs, 'cleanLegacyVersions').mockResolvedValue(undefined);
    jest.spyOn(DirectChat.prototype, 'recents').mockResolvedValue([]);
    jest.spyOn(DirectChat.prototype, 'chatWith').mockImplementation(async (uid: string) => `chat-${uid}`);
    jest.spyOn(DirectChat.prototype, 'markRead').mockResolvedValue(true);
    jest.spyOn(DirectChat.prototype, 'attach').mockResolvedValue([]);
    const messages = jest.spyOn(DirectChat.prototype, 'messages').mockImplementation(async (cid: string) => ({
      items:
        cid === 'chat-A'
          ? [msg('m1', '<p>A와 나눈 말</p>', { files: [{ name: '나쁜 파일.pdf', url: ['javascript', 'alert(1)'].join(':') }] as any })]
          : [msg('m22', '<p>B와 나눈 말</p>', { fromId: 'B', fromName: '나선생' })]
    }));
    const send = jest.fn();
    jest.spyOn(DirectChat.prototype, 'send').mockImplementation((...a: any[]) => send(...a));
    return { send, messages };
  };
  const view = (): React.ReactElement => <DirectChatView graph={{} as any} data={data} config={{} as any} teachers={teachers} />;
  const editorBox = (): HTMLElement => document.querySelector('[role="textbox"]') as HTMLElement;

  it('Enter를 빠르게 두 번 눌러도 한 번만 보내고, 보내는 동안 더 쓴 글은 지우지 않는다', async () => {
    const { send } = setup();
    let finish: (v: string) => void = () => undefined;
    send.mockImplementation(() => new Promise((resolve) => (finish = resolve)));
    await render(view());
    await click(buttonByText(/가선생/));
    await typeInto(editorBox(), '회의 자료 보냈습니다');
    await key(editorBox(), { key: 'Enter' });
    await key(editorBox(), { key: 'Enter' });
    await flush();
    expect(send).toHaveBeenCalledTimes(1);
    expect(send.mock.calls[0][0]).toBe('chat-A');
    // 보내는 사이 더 씀
    await typeInto(editorBox(), '회의 자료 보냈습니다 그리고 하나 더');
    await act(async () => finish('normal'));
    await flush();
    expect(editorBox().textContent).toBe('회의 자료 보냈습니다 그리고 하나 더');
  });

  it('다른 선생님을 골랐다 돌아오면 쓰던 글이 되살아난다', async () => {
    setup();
    await render(view());
    await click(buttonByText(/가선생/));
    await typeInto(editorBox(), '가선생께 쓰던 글');
    await click(buttonByText(/나선생/));
    expect(editorBox().textContent).toBe('');
    await click(buttonByText(/가선생/));
    expect(editorBox().textContent).toBe('가선생께 쓰던 글');
  });

  it('늦게 온 새로 고침 응답은 바꾼 대화에 섞이지 않는다', async () => {
    const { messages } = setup();
    Object.defineProperty(document, 'visibilityState', { configurable: true, get: () => 'visible' });
    jest.useFakeTimers({ doNotFake: ['nextTick', 'setImmediate', 'queueMicrotask', 'setTimeout', 'clearTimeout'] });
    try {
      await render(view());
      await click(buttonByText(/가선생/));
      // A 대화의 주기 새로 고침 응답을 붙잡아 둔다
      let late: (v: { items: IChatMsg[] }) => void = () => undefined;
      messages.mockImplementationOnce(() => new Promise((resolve) => (late = resolve)));
      await act(async () => {
        jest.advanceTimersByTime(15000);
      });
      // 붙잡아 둔 것은 A 대화의 주기 새로 고침이다
      expect(messages.mock.calls.map((c) => c[0])).toEqual(['chat-A', 'chat-A']);
      await click(buttonByText(/나선생/));
      expect(text()).toMatch(/B와 나눈 말/);
      await act(async () => late({ items: [msg('m333', '<p>A 대화의 늦은 메시지</p>')] }));
      await flush();
      expect(text()).not.toMatch(/A 대화의 늦은 메시지/);
      expect(text()).toMatch(/B와 나눈 말/);
    } finally {
      jest.useRealTimers();
    }
  });

  it('막힌 파일 주소는 링크가 아닌 흐린 글로, 까닭이 보인다', async () => {
    setup();
    await render(view());
    await click(buttonByText(/가선생/));
    expect(text()).toMatch(/A와 나눈 말/);
    expect(text()).toContain(`📄 나쁜 파일.pdf (${BAD_LINK_NOTE})`);
    const links = Array.prototype.slice.call(document.querySelectorAll('a')) as HTMLAnchorElement[];
    expect(links.some((a) => /javascript:/i.test(a.getAttribute('href') || ''))).toBe(false);
  });
});

// ---------------------------------------------------------------- 투표

describe('PollView(M-36, R2U-9, R2U-25)', () => {
  const me = { id: 'ME', displayName: '다선생', mail: 'me@s.kr', userPrincipalName: 'me@s.kr' };
  const data = { me, settings: { admins: [{ name: '관리', email: 'boss@s.kr' }] }, settingsLoc: { driveId: 'd', path: 'cfg' } } as any;
  const poll = (o: Partial<IPoll> = {}): IPoll =>
    ({
      id: '20261201-0900-ab',
      question: '회식 장소',
      options: ['한식', '중식'],
      multi: false,
      anonymous: false,
      showResults: false,
      by: '가선생',
      byEmail: 'a@s.kr',
      byId: 'A',
      at: '2026-12-01T00:00:00.000Z',
      to: [{ name: '다선생', email: 'me@s.kr', id: 'ME' }],
      ...o
    }) as any;
  const state = (p: IPoll): IPollState => ({ p, votes: [], full: true }) as any;
  const mount = async (s: IPollState, failed = 0): Promise<{ update: jest.SpyInstance; list: jest.SpyInstance; reload: jest.SpyInstance }> => {
    const list = jest.spyOn(PollStore.prototype, 'list').mockResolvedValue({ items: [s], more: false, failed } as any);
    const reload = jest.spyOn(PollStore.prototype, 'reload').mockResolvedValue(s);
    const update = jest.spyOn(PollStore.prototype, 'update').mockImplementation(async (p: IPoll, fn: (c: IPoll) => Partial<IPoll>) => ({ ...p, ...fn(p) }));
    await render(<PollView graph={{} as any} data={data} config={{} as any} />);
    return { update, list, reload };
  };

  it('익명 투표를 받은 분께도 관리자는 볼 수 있다고 알린다(기명이면 없음)', async () => {
    await mount(state(poll({ anonymous: true })));
    expect(text()).toContain(ANON_NOTE);
    act(() => (root as Root).unmount());
    root = undefined;
    jest.restoreAllMocks();
    await mount(state(poll({ anonymous: false })));
    expect(text()).not.toContain(ANON_NOTE);
  });

  it('결과를 못 보는 분께: 만든 분과 관리자만 본다는 안내', async () => {
    await mount(state(poll()));
    expect(text()).toMatch(/결과는 만든 분과 관리자만 봅니다/);
  });

  it('읽지 못한 투표가 있으면 막대에 다시 시도 링크가 있고, 누르면 다시 읽는다', async () => {
    const { list } = await mount(state(poll()), 2);
    expect(text()).toMatch(/투표 2개를 읽지 못해 목록에서 뺐습니다/);
    expect(text()).not.toMatch(/새로 고쳐/);
    const before = list.mock.calls.length;
    await click(linkByText('다시 시도'));
    expect(list.mock.calls.length).toBe(before + 1);
  });

  it('마감일이 지난 내 투표를 다시 열면 마감일도 지운다', async () => {
    const { update } = await mount(state(poll({ byEmail: 'me@s.kr', by: '다선생', due: '2026-01-02', to: [{ name: '가선생', email: 'a@s.kr', id: 'A' }] as any })));
    await click(buttonByText(/다시 열기/));
    // 확인창의 '다시 열기'
    const confirmBtns = (Array.prototype.slice.call(document.querySelectorAll('button')) as HTMLButtonElement[]).filter((b) => (b.textContent || '').trim() === '다시 열기');
    await click(confirmBtns[confirmBtns.length - 1]);
    expect(update).toHaveBeenCalled();
    const patch = update.mock.calls[0][1] as (c: IPoll) => Partial<IPoll>;
    expect(patch(poll())).toEqual({ closed: false, due: undefined });
    expect(text()).toMatch(/마감일을 지우고 다시 열었습니다/);
  });

  it('그사이 지워진 투표는 오류(빨강)가 아닌 안내로 보인다', async () => {
    const s = state(poll());
    await mount(s);
    jest.spyOn(PollStore.prototype, 'reload').mockResolvedValue(undefined);
    await click(buttonByText(/새로 고침/));
    const bar = (Array.prototype.slice.call(document.querySelectorAll('.ms-MessageBar')) as HTMLElement[]).find((x) => (x.textContent || '').indexOf(POLL_GONE_MSG) >= 0);
    expect(bar).toBeDefined();
    expect((bar as HTMLElement).className).toMatch(/ms-MessageBar--warning/);
    expect((bar as HTMLElement).className).not.toMatch(/ms-MessageBar--error/);
  });
});

// ---------------------------------------------------------------- 투표 다시 알리기

describe('PollView 다시 알리기(M-29·M-30, R2U-25)', () => {
  it('보내는 동안 창 닫기 경고, 일부만 가면 노랑 막대(빨강 아님)', async () => {
    const me = { id: 'ME', displayName: '다선생', mail: 'me@s.kr', userPrincipalName: 'me@s.kr' };
    const data = { me, settings: {}, settingsLoc: { driveId: 'd', path: 'cfg' } } as any;
    const p = {
      id: '20261201-0900-cd',
      question: '연수 날짜',
      options: ['화', '목'],
      multi: false,
      anonymous: false,
      showResults: false,
      by: '다선생',
      byEmail: 'me@s.kr',
      byId: 'ME',
      at: '2026-12-01T00:00:00.000Z',
      to: [
        { name: '가선생', email: 'a@s.kr', id: 'A' },
        { name: '나선생', email: 'b@s.kr', id: 'B' }
      ]
    } as any;
    const st = { p, votes: [], full: true } as any;
    jest.spyOn(PollStore.prototype, 'list').mockResolvedValue({ items: [st], more: false, failed: 0 } as any);
    jest.spyOn(PollStore.prototype, 'reload').mockResolvedValue(st);
    jest.spyOn(PollStore.prototype, 'update').mockImplementation(async (x: any, fn: any) => ({ ...x, ...fn(x) }));
    let release: () => void = () => undefined;
    const held = new Promise<void>((resolve) => (release = resolve));
    const graph = {
      oneOnOneChat: async (_me: string, other: string) => `chat-${other}`,
      call: async (_m: string, url: string) => {
        if (/chat-A/.test(url)) await held;
        if (/chat-B/.test(url)) throw Object.assign(new Error('Forbidden'), { status: 403 });
        return { id: 'm' };
      }
    } as any;
    await render(<PollView graph={graph} data={data} config={{} as any} />);
    await click(buttonByText(/안 한 분께 다시 알리기/));
    await click(buttonByText('보내기'));
    const leave = new Event('beforeunload', { cancelable: true });
    window.dispatchEvent(leave);
    expect(leave.defaultPrevented).toBe(true);
    await act(async () => release());
    await flush();
    const after = new Event('beforeunload', { cancelable: true });
    window.dispatchEvent(after);
    expect(after.defaultPrevented).toBe(false);
    const bar = (Array.prototype.slice.call(document.querySelectorAll('.ms-MessageBar')) as HTMLElement[]).find((x) => /명께 알렸습니다/.test(x.textContent || ''));
    expect(bar).toBeDefined();
    expect((bar as HTMLElement).textContent).toMatch(/못 보낸 분: 나선생/);
    expect((bar as HTMLElement).className).toMatch(/ms-MessageBar--warning/);
  });
});

// ---------------------------------------------------------------- 회람

describe('CircularView(M-42, R2U-19)', () => {
  const me = { id: 'ME', displayName: '다선생', mail: 'me@s.kr', userPrincipalName: 'me@s.kr' };
  const data = { me, settings: {}, settingsLoc: { driveId: 'd', path: 'cfg' } } as any;
  const circ = (): ICircularState =>
    ({
      c: {
        id: '20261201-0900-ef',
        title: '연수 안내',
        body: '첨부를 봐 주세요.',
        by: '가선생',
        byEmail: 'a@s.kr',
        byId: 'A',
        at: '2026-12-01T00:00:00.000Z',
        to: [{ name: '다선생', email: 'me@s.kr', id: 'ME' }],
        files: [
          { name: '안내.pdf', url: 'https://x.sharepoint.com/a.pdf', size: 2048 },
          { name: '이상한.pdf', url: ['javascript', 'void(0)'].join(':'), size: 1024 }
        ]
      },
      receipts: []
    }) as any;

  it('막힌 첨부는 흐린 글(까닭 보임), 열 수 있는 첨부만 링크', async () => {
    jest.spyOn(CircularStore.prototype, 'list').mockResolvedValue({ items: [circ()], more: false, failed: 0 } as any);
    jest.spyOn(teachersSvc, 'loadTeacherList').mockResolvedValue([]);
    await render(<CircularView graph={{} as any} data={data} config={{} as any} appName="앱" />);
    expect(text()).toContain(`📎 이상한.pdf 1KB (${BAD_LINK_NOTE})`);
    const hrefs = (Array.prototype.slice.call(document.querySelectorAll('a')) as HTMLAnchorElement[]).map((a) => a.getAttribute('href') || '');
    expect(hrefs).toContain('https://x.sharepoint.com/a.pdf');
    expect(hrefs.some((h) => /^javascript:/i.test(h))).toBe(false);
  });

  it('선생님 명단을 못 읽으면 빈 명단이 아니라 오류와 다시 시도를 보인다', async () => {
    jest.spyOn(CircularStore.prototype, 'list').mockResolvedValue({ items: [], more: false, failed: 0 } as any);
    jest.spyOn(scheduleSource, 'loadSchedule').mockRejectedValue(new Error('시간표 없음'));
    const load = jest.spyOn(teachersSvc, 'loadTeacherList').mockRejectedValueOnce(Object.assign(new Error('Service Unavailable'), { status: 503 })).mockResolvedValue([]);
    await render(<CircularView graph={{} as any} data={data} config={{} as any} appName="앱" />);
    await click(buttonByText(/새 회람/));
    expect(text()).toMatch(/선생님 명단을 읽지 못했습니다/);
    expect(text()).not.toMatch(/선생님 명단이 비어 있습니다/);
    await click(linkByText('다시 시도'));
    expect(load).toHaveBeenCalledTimes(2);
    expect(text()).not.toMatch(/선생님 명단을 읽지 못했습니다/);
    expect(text()).toMatch(/선생님 명단이 비어 있습니다/);
  });
});

// ---------------------------------------------------------------- 모임 예약

describe('MeetingSheet(M-29, M-38)', () => {
  it('만드는 동안 창 닫기 경고, 관리자 기록에는 모임 제목을 남기지 않는다', async () => {
    // 토요일 낮: 처음 고르는 때가 다음 월요일 15:00이라 기기 시간대와 상관없이 '지난 시각'이 아니다
    jest.useFakeTimers({
      now: new Date('2026-12-19T03:00:00.000Z'),
      doNotFake: ['nextTick', 'setImmediate', 'clearImmediate', 'setTimeout', 'clearTimeout', 'setInterval', 'clearInterval', 'queueMicrotask', 'requestAnimationFrame', 'cancelAnimationFrame', 'requestIdleCallback', 'cancelIdleCallback', 'hrtime', 'performance']
    });
    const me = { id: 'ME', displayName: '다선생', mail: 'me@s.kr', userPrincipalName: 'me@s.kr' };
    const data = { me, settings: {}, settingsLoc: { driveId: 'd', path: 'cfg' } } as any;
    jest.spyOn(scheduleSource, 'loadSchedule').mockRejectedValue(new Error('시간표 없음'));
    let release: () => void = () => undefined;
    const held = new Promise<void>((resolve) => (release = resolve));
    const made = jest.spyOn(meetingSvc, 'createMeeting').mockImplementation(async () => {
      await held;
      return { joinUrl: 'https://teams.example/join', webLink: 'https://outlook.example/e' } as any;
    });
    const log = jest.spyOn(auditSvc, 'audit').mockImplementation(() => undefined);
    const notify = jest.fn().mockResolvedValue({ ok: 1, fail: [] });
    await render(
      <MeetingSheet graph={{} as any} data={data} config={{} as any} attendees={[{ name: '가선생', email: 'a@s.kr' } as any]} notify={notify} onClose={() => undefined} />
    );
    await click(buttonByText(/모임 만들기/));
    expect(made).toHaveBeenCalledTimes(1);
    const leave = new Event('beforeunload', { cancelable: true });
    window.dispatchEvent(leave);
    expect(leave.defaultPrevented).toBe(true);
    await act(async () => release());
    await flush();
    expect(notify).toHaveBeenCalledTimes(1);
    const call = log.mock.calls.find((c) => c[1] === '모임 예약');
    expect(call).toBeDefined();
    expect(String((call as unknown[])[3])).not.toMatch(/협의/);
    const after = new Event('beforeunload', { cancelable: true });
    window.dispatchEvent(after);
    expect(after.defaultPrevented).toBe(false);
    jest.useRealTimers();
  });
});
