/**
 * @jest-environment jsdom
 */
/* eslint-disable @typescript-eslint/no-explicit-any */
/**
 * 3회차: 특별실 화면을 실제로 그려서 확인한다(R2C-18: 소스 글자 대신 동작).
 * 그래프·이름·주소는 모두 지어낸 것이다.
 */
import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { RoomsView } from './RoomsView';
import { TextEncoder as TE, TextDecoder as TD } from 'util';

Object.assign(global, { TextEncoder: (global as any).TextEncoder || TE, TextDecoder: (global as any).TextDecoder || TD });

const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;
const flush = async (n = 12): Promise<void> => {
  for (let i = 0; i < n; i++) {
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 0));
    });
  }
};

/** 메모리 속 앱 설정 폴더(경로 = id)와 채팅 보내기 */
class RoomGraph {
  public files: { [p: string]: { body: string; etag: number } } = {};
  public sent: { to: string; html: string }[] = [];
  public sendFails = false;
  /** 이 경로 아래 목록 읽기를 실패시킨다 */
  public failList?: (id: string) => boolean;
  public put(p: string, v: unknown): void {
    this.files[p] = { body: JSON.stringify(v), etag: 1 };
  }
  public json(p: string): any {
    return JSON.parse(this.files[p].body);
  }
  public async getItemByPath(_d: string, p: string): Promise<any> {
    if (this.files[p]) return { id: p, name: p.split('/').pop(), eTag: String(this.files[p].etag) };
    return Object.keys(this.files).some((k) => k.indexOf(`${p}/`) === 0) ? { id: p, name: p.split('/').pop(), folder: {} } : undefined;
  }
  public async listChildren(_d: string, id: string): Promise<any[]> {
    if (this.failList && this.failList(id)) throw Object.assign(new Error('목록 실패'), { status: 503 });
    const seen: { [n: string]: boolean } = {};
    const out: any[] = [];
    Object.keys(this.files).forEach((k) => {
      if (k.indexOf(`${id}/`) !== 0) return;
      const nm = k.slice(id.length + 1).split('/')[0];
      if (seen[nm]) return;
      seen[nm] = true;
      out.push({ id: `${id}/${nm}`, name: nm });
    });
    return out;
  }
  public async downloadItem(it: any): Promise<ArrayBuffer> {
    return Uint8Array.from(new TextEncoder().encode(this.files[it.id].body)).buffer as ArrayBuffer;
  }
  public async upload(_d: string, p: string, data: ArrayBuffer): Promise<any> {
    this.files[p] = { body: new TextDecoder().decode(data), etag: 1 };
    return { id: p, eTag: '1' };
  }
  public async call(method: string, url: string, body?: ArrayBuffer, headers?: { [k: string]: string }): Promise<any> {
    const m = /^\/drives\/[^/]+\/items\/(.+?)\/content$/.exec(url);
    if (method === 'PUT' && m) {
      const f = this.files[m[1]];
      if (headers && headers['If-Match'] && headers['If-Match'] !== String(f.etag)) throw Object.assign(new Error('precondition'), { status: 412 });
      f.body = new TextDecoder().decode(body as ArrayBuffer);
      f.etag++;
      return { id: m[1], eTag: String(f.etag) };
    }
    return {};
  }
  public async findUser(email?: string): Promise<any> {
    return email === 'a@s.kr' ? { id: 'UA' } : undefined;
  }
  public async sendOneOnOne(_me: string, other: string, html: string): Promise<string> {
    if (this.sendFails) throw Object.assign(new Error('Forbidden'), { status: 403 });
    this.sent.push({ to: other, html });
    return 'normal';
  }
}

const WEEK = 'cfg/특별실 예약/r1/2026-12-07.json';
const HIDDEN_WEEK = 'cfg/특별실 예약/r2/2026-12-07.json';
const booking = (by: string, email: string, id?: string): any => ({ by, byEmail: email, ...(id ? { byId: id } : {}), what: '실험', at: '2026-12-01T00:00:00.000Z' });

const seed = (): RoomGraph => {
  const g = new RoomGraph();
  g.put(WEEK, { room: 'r1', week: '2026-12-07', slots: { '2026-12-10|2': booking('가선생', 'a@s.kr'), '2026-12-11|3': booking('다선생', 'me@s.kr', 'ME') } });
  g.put(HIDDEN_WEEK, { room: 'r2', week: '2026-12-07', slots: { '2026-12-10|1': booking('다선생', 'me@s.kr', 'ME') } });
  return g;
};
const dataOf = (admin: boolean): any => ({
  me: { id: 'ME', displayName: '다선생', mail: 'me@s.kr', userPrincipalName: 'me@s.kr' },
  settingsLoc: { driveId: 'd', path: 'cfg' },
  settings: {
    admins: [{ name: admin ? '다선생' : '관리', email: admin ? 'me@s.kr' : 'boss@s.kr' }],
    rooms: { list: [{ id: 'r1', name: '과학실' }, { id: 'r2', name: '음악실', hidden: true }], periods: 7 }
  }
});

let root: Root | undefined;
let host: HTMLElement;
beforeEach(() => {
  (globalThis as any).IS_REACT_ACT_ENVIRONMENT = true;
  // 날짜만 2026-12-09(수)로 고정(타이머는 진짜)
  jest.useFakeTimers({ now: new Date('2026-12-09T01:00:00.000Z'), doNotFake: ['nextTick', 'setImmediate', 'queueMicrotask', 'setTimeout', 'clearTimeout', 'setInterval', 'clearInterval'] });
  host = document.createElement('div');
  document.body.appendChild(host);
});
afterEach(() => {
  act(() => {
    if (root) root.unmount();
  });
  root = undefined;
  host.remove();
  document.body.innerHTML = '';
  jest.useRealTimers();
  jest.restoreAllMocks();
});

const render = async (g: RoomGraph, admin: boolean, data: any = dataOf(admin)): Promise<void> => {
  root = createRoot(host);
  await act(async () => {
    (root as Root).render(<RoomsView graph={g as any} data={data} config={{} as any} onSettings={() => undefined} />);
  });
  await flush();
};
const text = (): string => document.body.textContent || '';
const all = (sel: string): HTMLElement[] => Array.prototype.slice.call(document.querySelectorAll(sel)) as HTMLElement[];
const byText = (sel: string, t: string | RegExp): HTMLElement => {
  const el = all(sel).filter((x) => (typeof t === 'string' ? (x.textContent || '').trim() === t : t.test(x.textContent || ''))).pop();
  if (!el) throw new Error(`없음: ${String(t)}`);
  return el;
};
const click = async (el: HTMLElement): Promise<void> => {
  await act(async () => {
    el.dispatchEvent(new MouseEvent('click', { bubbles: true }));
  });
  await flush();
};
/** 표에서 '이 선생님 예약' 칸의 취소 단추 */
const cancelIn = (who: string): HTMLElement => {
  const td = all('td').find((x) => (x.textContent || '').indexOf(who) >= 0 && !!x.querySelector('button'));
  if (!td) throw new Error(`예약 칸 없음: ${who}`);
  return td.querySelector('button') as HTMLElement;
};
const barOf = (t: RegExp): HTMLElement => {
  const bar = all('.ms-MessageBar').find((x) => t.test(x.textContent || ''));
  if (!bar) throw new Error(`막대 없음: ${String(t)} / ${text().slice(0, 300)}`);
  return bar;
};
const setValue = async (el: HTMLInputElement | HTMLTextAreaElement, v: string): Promise<void> => {
  await act(async () => {
    const proto = el instanceof HTMLTextAreaElement ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype;
    (Object.getOwnPropertyDescriptor(proto, 'value') as PropertyDescriptor).set!.call(el, v);
    el.dispatchEvent(new Event('input', { bubbles: true }));
  });
};

describe('특별실 예약 표: 관리자가 남의 예약을 취소', () => {
  it('사유(선택)를 받는 확인창을 거쳐 취소하고, 예약한 분께 사유를 담아 알린다(초록)', async () => {
    const g = seed();
    await render(g, true);
    await click(cancelIn('가선생'));
    const reason = all('textarea, input').find((x) => (x.getAttribute('aria-label') || '') === '사유(선택)' || !!(x.id && document.querySelector(`label[for="${x.id}"]`)?.textContent === '사유(선택)'));
    expect(reason).toBeDefined();
    await setValue(reason as HTMLInputElement, '학교 행사');
    await click(byText('button', '예약 취소하기'));
    expect(g.json(WEEK).slots['2026-12-10|2']).toBeUndefined();
    expect(g.sent.map((x) => x.to)).toEqual(['UA']);
    expect(g.sent[0].html).toMatch(/학교 행사/);
    expect(barOf(/채팅으로 알렸습니다/).className).toMatch(/ms-MessageBar--success/);
  });

  it('알림을 못 보내도 취소는 그대로이고, 노랑 안내로 직접 알려 달라고 한다', async () => {
    const g = seed();
    g.sendFails = true;
    await render(g, true);
    await click(cancelIn('가선생'));
    await click(byText('button', '예약 취소하기'));
    expect(g.json(WEEK).slots['2026-12-10|2']).toBeUndefined();
    const bar = barOf(/예약은 취소했습니다\. 다만/);
    expect(bar.className).toMatch(/ms-MessageBar--warning/);
    expect(bar.textContent).toMatch(/직접 알려 주세요/);
  });

  it('예약에 메일이 없고 앱에 같은 이름 선생님이 있으면 알림은 보내지 않고 직접 알려 달라고 한다(I5)', async () => {
    const g = seed();
    const w = g.json(WEEK);
    w.slots['2026-12-10|4'] = booking('김영수', '');
    g.put(WEEK, w);
    const data = dataOf(true);
    data.homerooms = [{ grade: 1, cls: 1, teacherName: '김영수(국어)' }, { grade: 1, cls: 2, teacherName: '김영수(수학)' }];
    await render(g, true, data);
    await click(cancelIn('김영수'));
    await click(byText('button', '예약 취소하기'));
    expect(g.json(WEEK).slots['2026-12-10|4']).toBeUndefined();
    expect(g.sent).toEqual([]);
    const bar = barOf(/같은 이름 선생님이 있어 알림을 보내지 못했습니다/);
    expect(bar.className).toMatch(/ms-MessageBar--warning/);
    expect(bar.textContent).toMatch(/김영수 선생님께 직접 알려 주세요/);
  });

  it('관리자가 아니면 남의 예약에는 취소 단추가 없고, 내 예약은 확인 뒤 취소된다', async () => {
    const g = seed();
    await render(g, false);
    const other = all('td').find((x) => (x.textContent || '').indexOf('가선생') >= 0);
    expect(other && other.querySelector('button')).toBeNull();
    await click(cancelIn('다선생'));
    await click(byText('button', '예약 취소하기'));
    expect(g.json(WEEK).slots['2026-12-11|3']).toBeUndefined();
    expect(g.sent).toEqual([]);
    expect(barOf(/예약을 취소했습니다/).className).toMatch(/ms-MessageBar--success/);
  });

  it('취소하는 사이 다른 특별실로 옮겨도 그 특별실 표가 그대로 보인다(R4D-4)', async () => {
    const g = seed();
    const data = dataOf(false);
    data.settings.rooms.list.push({ id: 'r3', name: '미술실' });
    await render(g, false, data);
    // 취소 저장이 끝나기 전에 옮긴다
    let go: () => void = () => undefined;
    const call = g.call.bind(g);
    g.call = async (m: string, u: string, b?: any, h?: any) => {
      if (m === 'PUT') await new Promise<void>((resolve) => (go = resolve));
      return call(m, u, b, h);
    };
    await click(cancelIn('다선생'));
    await click(byText('button', '예약 취소하기'));
    // 확인창이 다 닫혀야 뒤 단추가 눌린다
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 400));
    });
    await click(byText('button', '미술실'));
    expect(byText('button', '미술실').getAttribute('aria-selected')).toBe('true');
    expect(text()).not.toContain('다선생');
    expect(all('table').length).toBe(1);
    expect(g.json(WEEK).slots['2026-12-11|3']).toBeDefined();
    await act(async () => go());
    await flush();
    expect(barOf(/예약을 취소했습니다/)).toBeTruthy();
    expect(g.json(WEEK).slots['2026-12-11|3']).toBeUndefined();
    expect(all('table').length).toBe(1);
    expect(text()).not.toContain('예약을 불러오는 중');
  });

  it('숨긴 특별실은 예약 표의 특별실 목록에 없다', async () => {
    await render(seed(), false);
    const tabs = all('[role="tablist"][aria-label="특별실"] button').map((b) => b.textContent);
    expect(tabs).toEqual(['과학실']);
  });
});

describe('내 예약 탭', () => {
  it('숨긴 특별실에 남은 내 예약도 보이고 취소할 수 있다', async () => {
    const g = seed();
    await render(g, false);
    await click(byText('button, [role="tab"]', /내 예약/));
    expect(text()).toMatch(/음악실/);
    const btn = all('button').find((b) => /음악실 예약 취소$/.test(b.getAttribute('aria-label') || ''));
    expect(btn).toBeDefined();
    await click(btn as HTMLElement);
    await click(byText('button', '예약 취소하기'));
    expect(g.json(HIDDEN_WEEK).slots['2026-12-10|1']).toBeUndefined();
  });
});

describe('특별실 설정 탭(관리자)', () => {
  it('저장된 특별실은 지우지 않고 숨기며, 숨긴 특별실 묶음에 다시 보이기가 있다. 안내는 차분하게(R2U-24)', async () => {
    const g = seed();
    await render(g, true);
    await click(byText('button, [role="tab"]', /설정/));
    expect(text()).toMatch(/숨긴 특별실 1곳/);
    expect(byText('button', '다시 보이기').getAttribute('aria-label')).toBe('음악실 다시 보이기');
    expect(text()).not.toMatch(/완전히 막을 수 없습니다/);
    expect(text()).toMatch(/예약은 이 화면에서만 다뤄 달라고 안내해 주세요/);
    expect(all('button').some((b) => (b.textContent || '').trim() === '지우기')).toBe(false);
    await click(byText('button', '숨기기'));
    expect(text()).toMatch(/'과학실' 특별실을 숨길까요\?/);
    expect(text()).toMatch(/앞으로 잡힌 예약 2건/);
  });

  it('숨긴 특별실의 예약을 읽지 못하면 다시 시도 링크가 있고, 누르면 다시 센다', async () => {
    const g = seed();
    g.failList = (id) => /\/r2$/.test(id);
    await render(g, true);
    await click(byText('button, [role="tab"]', /설정/));
    expect(text()).toMatch(/예약을 읽지 못했습니다/);
    g.failList = undefined;
    await click(byText('button, a', '다시 시도'));
    expect(text()).not.toMatch(/예약을 읽지 못했습니다/);
    expect(text()).toMatch(/예약 1건 보기/);
  });

  it('특별실 이름 칸: Enter로 줄을 바꾸지 않고, 붙여 넣은 줄바꿈은 빈칸으로(D1)', async () => {
    await render(seed(), true);
    await click(byText('button, [role="tab"]', /설정/));
    const box = all('textarea').find((x) => x.getAttribute('aria-label') === '특별실 이름') as HTMLTextAreaElement;
    expect(box).toBeDefined();
    let prevented = false;
    await act(async () => {
      const e = new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true });
      box.dispatchEvent(e);
      prevented = e.defaultPrevented;
    });
    expect(prevented).toBe(true);
    await setValue(box, '과학실\n1');
    expect(box.value).toBe('과학실 1');
  });

  it('숨긴 특별실과 이름이 겹치면 숨긴 특별실 포함이라고 알리고 저장하지 않는다(C13)', async () => {
    const g = seed();
    g.put('cfg/settings.json', {});
    await render(g, true);
    await click(byText('button, [role="tab"]', /설정/));
    const box = all('textarea').find((x) => x.getAttribute('aria-label') === '특별실 이름') as HTMLTextAreaElement;
    await setValue(box, '음악실');
    await click(byText('button', '저장'));
    expect(text()).toMatch(/'음악실' 이름의 특별실이 이미 있습니다\(숨긴 특별실 포함\)/);
    expect(text()).not.toMatch(/같은 이름의 특별실이 있습니다\./);
  });
});
