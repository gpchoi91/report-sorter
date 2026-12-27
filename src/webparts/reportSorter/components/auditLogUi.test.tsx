/**
 * @jest-environment jsdom
 */
/**
 * 관리 › 사용 기록 화면: 쪽 번호·옆으로 미는 표·1년 지난 달 지우기. 이름·기록은 지어낸 값, 학교 시스템에는 닿지 않는다.
 */
const readMock = jest.fn();
const purgeMock = jest.fn();
const auditMock = jest.fn();
jest.mock('../services/audit', () => ({
  ...jest.requireActual('../services/audit'),
  readAuditMonth: (...a: unknown[]) => readMock(...a),
  purgeOldAudit: (...a: unknown[]) => purgeMock(...a),
  audit: (...a: unknown[]) => auditMock(...a)
}));
import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { AdminViewParts } from './AdminView';
import { PAGE_NUMS, Pager, pageCount, pageGroup, pageRows } from './Pager';
import { IAuditEntry, auditMonths } from '../services/audit';

const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;
let root: Root | undefined;
let host: HTMLElement;
const flush = async (): Promise<void> => {
  for (let i = 0; i < 5; i++) {
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 0));
    });
  }
};
const mount = async (el: React.ReactElement): Promise<void> => {
  (globalThis as unknown as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
  host = document.createElement('div');
  document.body.appendChild(host);
  root = createRoot(host);
  await act(async () => {
    root!.render(el);
  });
  await flush();
};
afterEach(() => {
  act(() => {
    if (root) root.unmount();
  });
  root = undefined;
  document.body.innerHTML = '';
});

const list = (sel: string): HTMLElement[] => Array.prototype.slice.call(host.querySelectorAll(sel));
const rows = (): string[][] => list('tbody tr').map((tr) => Array.prototype.slice.call(tr.children).map((td: HTMLElement) => td.textContent || ''));
const pager = (): string => list('nav button').map((b) => b.textContent).join(' ');
const now = (): string => list('nav [aria-current="page"]').map((b) => b.textContent).join(',');
const click = async (label: string): Promise<void> => {
  await act(async () => {
    (host.querySelector(`nav button[aria-label="${label}"]`) as HTMLButtonElement).click();
  });
  await flush();
};
const search = async (v: string): Promise<void> => {
  const el = host.querySelector('input[type="search"], input[role="searchbox"]') as HTMLInputElement;
  await act(async () => {
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(el, v);
    el.dispatchEvent(new Event('input', { bubbles: true }));
  });
  await flush();
};
const pick = async (label: string, text: string): Promise<void> => {
  const lab = list('label').filter((l) => l.textContent === label)[0];
  await act(async () => {
    (lab.parentElement!.querySelector('[role="combobox"]') as HTMLElement).click();
  });
  await flush();
  const o = (Array.prototype.slice.call(document.querySelectorAll('[role="option"]')) as HTMLElement[]).filter((x) => x.textContent === text)[0];
  await act(async () => {
    o.click();
  });
  await flush();
};

// 908건: 새것부터 1번. 스무 건에 한 건은 ㄴ교사의 회람
const many: IAuditEntry[] = [];
for (let i = 1; i <= 908; i++) many.push({ at: '2026-12-20T00:00:00Z', by: i % 20 ? '가상ㄱ' : '가상ㄴ', feature: i % 20 ? 'chat' : 'circular', action: '채팅 보냄', count: 27, detail: `기록${i}` });

const LOC = { driveId: 'D', folderId: 'F' };
const G = {};
const view = (who: string = 'admin@example.org'): React.ReactElement => {
  const props = {
    data: { settings: { admins: [{ name: '가상관리자', email: 'admin@example.org' }] }, settingsLoc: LOC, me: { id: 'u1', displayName: '가상', userPrincipalName: who } },
    graph: G,
    config: { siteUrl: 'https://example.org' },
    onSettings: () => undefined
  } as unknown as React.ComponentProps<typeof AdminViewParts.LogTab>;
  return <AdminViewParts.LogTab {...props} />;
};
beforeEach(() => {
  readMock.mockReset().mockResolvedValue(many);
  purgeMock.mockReset().mockResolvedValue([]);
  auditMock.mockReset();
});

describe('쪽 나누기', () => {
  it('쪽 수·그 쪽의 줄·번호 묶음', () => {
    expect([0, 1, 20, 21, 908].map((n) => pageCount(n))).toEqual([1, 1, 1, 2, 46]);
    const a = Array.from({ length: 45 }).map((_, i) => i);
    expect(pageRows(a, 1)).toEqual(a.slice(0, 20));
    expect(pageRows(a, 3)).toEqual([40, 41, 42, 43, 44]);
    // 줄이 줄어 없어진 쪽은 마지막 쪽
    expect(pageRows(a, 9)).toEqual([40, 41, 42, 43, 44]);
    expect(pageGroup(1, 46)).toEqual([1, 2, 3, 4, 5, 6, 7, 8]);
    expect(pageGroup(8, 46)).toEqual([1, 2, 3, 4, 5, 6, 7, 8]);
    expect(pageGroup(9, 46)[0]).toBe(9);
    expect(pageGroup(46, 46)).toEqual([41, 42, 43, 44, 45, 46]);
    expect(PAGE_NUMS).toBe(8);
  });

  it('한 쪽뿐이면 번호를 보이지 않는다', async () => {
    await mount(<Pager page={1} pages={1} onPage={() => undefined} label="쪽" />);
    expect(host.querySelector('nav')).toBeNull();
  });
});

describe('사용 기록 화면', () => {
  it('20건만 보이고 전체 건수는 908건, 번호와 ‹ ›로 넘긴다', async () => {
    await mount(view());
    expect(rows()).toHaveLength(20);
    expect(rows()[0][5]).toBe('기록1');
    expect(host.textContent).toContain('908건');
    expect(pager()).toBe('‹ 1 2 3 4 5 6 7 8 ›');
    expect(now()).toBe('1');
    expect((host.querySelector('nav button') as HTMLButtonElement).disabled).toBe(true);
    await click('3쪽');
    expect(rows()[0][5]).toBe('기록41');
    expect(now()).toBe('3');
    await click('뒤 번호 보기');
    expect(pager()).toBe('‹ 9 10 11 12 13 14 15 16 ›');
    expect(now()).toBe('9');
    await click('앞 번호 보기');
    expect(now()).toBe('8');
    // 읽기는 처음 한 번(쪽을 넘길 때 다시 읽지 않음)
    expect(readMock).toHaveBeenCalledTimes(1);
  });

  it('검색·기능·달을 바꾸면 1쪽으로, 건수는 모든 기록에서 센다', async () => {
    await mount(view());
    await click('5쪽');
    await search('가상ㄴ');
    expect(host.textContent).toContain('45건');
    expect(now()).toBe('1');
    expect(pager()).toBe('‹ 1 2 3 ›');
    expect(rows()[0][5]).toBe('기록20');
    await click('2쪽');
    await search('');
    expect(now()).toBe('1');
    await click('4쪽');
    await pick('기능', '전체');
    expect(now()).toBe('1');
    await click('4쪽');
    await pick('달', auditMonths()[12]);
    expect(now()).toBe('1');
    expect(readMock).toHaveBeenLastCalledWith(G, LOC, auditMonths()[12], expect.any(Function));
  });

  it('쪽을 넘겼을 때 표 머리가 화면 위로 지나가 있으면 머리를 보인다(보이면 그대로)', async () => {
    await mount(view());
    const box = host.querySelector('[role="region"]') as HTMLElement;
    expect(box.getAttribute('aria-label')).toContain('옆으로 밀어 보기');
    const move = jest.fn();
    box.scrollIntoView = move;
    await click('2쪽');
    expect(move).not.toHaveBeenCalled();
    box.getBoundingClientRect = () => ({ top: -500 } as DOMRect);
    await click('3쪽');
    expect(move).toHaveBeenCalledWith({ block: 'start' });
  });

  it('달을 바로 다시 바꾸면 늦게 온 앞 달 기록이 덮지 않는다', async () => {
    let late: (r: IAuditEntry[]) => void = () => undefined;
    readMock.mockReset().mockImplementationOnce(() => new Promise((resolve) => (late = resolve))).mockResolvedValue(many.slice(0, 1));
    await mount(view());
    await pick('달', auditMonths()[1]);
    await act(async () => late(many));
    expect(host.textContent).toContain('1건');
    expect(rows()).toHaveLength(1);
  });
});

describe('R3H-3 읽지 못한 기록', () => {
  type Fail = (f: { folder?: unknown; files?: number }) => void;
  const button = (t: string): HTMLButtonElement => (list('button') as HTMLButtonElement[]).filter((b) => (b.textContent || '').trim() === t)[0];
  it("폴더를 읽지 못하면 '기록이 없습니다'가 아니라 까닭을 말하고 다시 읽을 수 있다", async () => {
    readMock.mockImplementationOnce(async (_g: unknown, _l: unknown, _m: string, onFail: Fail) => {
      onFail({ folder: Object.assign(new Error('x'), { status: 503 }) });
      return [];
    });
    await mount(view());
    expect(host.textContent).toContain('기록을 읽지 못했습니다');
    expect(host.textContent).not.toContain('이 달의 기록이 없습니다');
    expect(host.textContent).not.toContain('0건');
    await act(async () => button('다시 시도').click());
    await flush();
    expect(host.textContent).not.toContain('읽지 못했습니다');
    expect(host.textContent).toContain('908건');
  });

  it('일부 선생님 파일만 못 읽으면 읽은 것을 보이고 몇 분이 빠졌는지 알린다', async () => {
    readMock.mockImplementation(async (_g: unknown, _l: unknown, _m: string, onFail: Fail) => {
      onFail({ files: 2 });
      return many;
    });
    await mount(view());
    expect(host.textContent).toContain('선생님 2분의 기록을 읽지 못해');
    expect(rows()).toHaveLength(20);
  });

  it('정말 기록이 없는 달은 그대로 없다고 한다', async () => {
    readMock.mockResolvedValue([]);
    await mount(view());
    expect(host.textContent).toContain('이 달의 기록이 없습니다');
    expect(host.textContent).not.toContain('읽지 못');
  });
});

describe('1년 지난 달 지우기', () => {
  it('관리자가 열면 한 번 지우고, 짧게 알리고, 기록에 한 줄 남긴다', async () => {
    purgeMock.mockResolvedValue(['2025-10', '2025-11']);
    await mount(view());
    await click('2쪽');
    expect(purgeMock).toHaveBeenCalledTimes(1);
    expect(purgeMock).toHaveBeenCalledWith(G, LOC);
    expect(host.textContent).toContain('1년이 지난 사용 기록(2025-10, 2025-11)을 지웠습니다.');
    expect(auditMock).toHaveBeenCalledTimes(1);
    expect(auditMock).toHaveBeenCalledWith('admin', '1년 지난 사용 기록 지움', 2, '2025-10, 2025-11');
  });

  it('지울 것이 없으면 알리지도 남기지도 않는다', async () => {
    await mount(view());
    expect(auditMock).not.toHaveBeenCalled();
    expect(host.textContent).not.toContain('지웠습니다');
  });

  it('관리자가 아니면 지우지 않는다', async () => {
    await mount(view('teacher@example.org'));
    expect(purgeMock).not.toHaveBeenCalled();
    expect(rows()).toHaveLength(20);
  });

  it('지우기가 실패해도 기록은 그대로 보인다', async () => {
    purgeMock.mockRejectedValue(new Error('403'));
    await mount(view());
    expect(rows()).toHaveLength(20);
    expect(host.textContent).toContain('908건');
    expect(auditMock).not.toHaveBeenCalled();
  });
});
