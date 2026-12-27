/**
 * @jest-environment jsdom
 */
/** 코파일럿 라이선스가 없을 때: 짧은 한 줄, 보낼 글을 먼저 보여 주고 누를 때만 보내기. 이름은 지어낸 값 */
jest.mock('../services/audit', () => ({ audit: jest.fn() }));

import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act } from 'react-dom/test-utils';
import { DEFAULT_CONFIG, IAppData } from '../services/config';
import { Graph, GraphError } from '../services/graph';
import { ttAiError } from '../services/ttAi';
import { TtAiFill } from './TtAi';
import { ITtAi } from './useTtAi';

(globalThis as unknown as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
const RAW = '{"error":{"code":"Forbidden","message":"Copilot license required for request-id 0000"}}';

let root: Root;
const sent = jest.fn();
let fail: string[] = [];
const graph = { call: async (_m: string, u: string) => ({ id: decodeURIComponent(u.split('/')[2].split('?')[0]) }), sendOneOnOne: async (a: string, b: string, h: string) => (fail.indexOf(b) >= 0 ? Promise.reject(new Error('x')) : sent(a, b, h)) } as unknown as Graph;
const data = (admins: object[]): IAppData => ({ me: { id: 'me', mail: 'bom@x', userPrincipalName: 'bom@x', displayName: '봄가람' }, settings: { admins } }) as unknown as IAppData;
const show = (err: unknown, admins: object[], admin: boolean = false): void => {
  const ai = { files: [], hidden: [], wish: '', on: {}, answers: {}, admin, who: { can: false, by: 'copilot', ready: true }, name: '코파일럿', err: ttAiError(err), clearErr: () => undefined } as unknown as ITtAi;
  const box = document.createElement('div');
  document.body.appendChild(box);
  root = createRoot(box);
  act(() => root.render(React.createElement(TtAiFill, { ai, graph, config: DEFAULT_CONFIG, data: data(admins), empty: true, byHand: () => undefined, ask: async () => true })));
};
const btn = (t: string): HTMLButtonElement | undefined => Array.from(document.querySelectorAll('button')).find((b) => (b.textContent || '').trim() === t) as HTMLButtonElement | undefined;
const press = async (t: string): Promise<void> => {
  await act(async () => {
    btn(t)!.click();
    await new Promise((resolve) => setTimeout(resolve, 20));
  });
};
const two = [{ name: '하늘빛', email: 'admin@x' }, { name: '솔바람', email: 'admin2@x' }];

describe('코파일럿 라이선스가 없는 선생님', () => {
  beforeEach(() => (sent.mockClear(), (fail = [])));
  afterEach(() => {
    act(() => root.unmount());
    document.body.innerHTML = '';
  });
  it('긴 원문은 보이지 않고, 요청 글을 먼저 보여 준 뒤 보내기를 눌러야 간다', async () => {
    show(new GraphError(403, RAW), two);
    const t = document.body.textContent || '';
    expect(t).toContain('코파일럿 라이선스가 없어 쓸 수 없습니다. 관리자에게 라이선스를 요청해 주세요.');
    expect(t).not.toMatch(/request-id|Forbidden|자세히/);
    await press('관리자에게 요청하기');
    expect(sent).not.toHaveBeenCalled();
    expect(document.body.textContent).toContain('하늘빛, 솔바람 선생님께 1:1 채팅으로 보냅니다.');
    expect((document.querySelector('textarea[aria-label="보낼 글"]') as HTMLTextAreaElement).value).toContain('라이선스를 넣어 주실 수 있을까요?');
    await press('보내기');
    expect(sent.mock.calls.map((c) => [c[0], c[1]])).toEqual([['me', 'admin@x'], ['me', 'admin2@x']]);
    expect(document.body.textContent).toContain('하늘빛, 솔바람 선생님께 요청을 보냈습니다.');
    expect(btn('관리자에게 요청하기')).toBeUndefined();
  });
  it('취소하면 보내지 않고, 다 실패하면 짧게 알린다', async () => {
    show(new GraphError(403, RAW), two);
    await press('관리자에게 요청하기');
    await press('취소');
    // 창이 닫히는 움직임이 끝난 뒤
    await act(async () => new Promise<void>((resolve) => setTimeout(resolve, 500)));
    expect(sent).not.toHaveBeenCalled();
    fail = ['admin@x', 'admin2@x'];
    await press('관리자에게 요청하기');
    await press('보내기');
    expect(sent).not.toHaveBeenCalled();
    expect((document.querySelector('[role="dialog"] [role="alert"]') || document.body).textContent).toContain('보내지 못했습니다.');
  });
  it('라이선스 말고 다른 까닭이면 요청 단추가 없다', () => {
    show(new GraphError(429, RAW.replace('license', '')), two);
    expect(btn('관리자에게 요청하기')).toBeUndefined();
    expect(document.body.textContent).toContain('바쁩니다');
  });
});
