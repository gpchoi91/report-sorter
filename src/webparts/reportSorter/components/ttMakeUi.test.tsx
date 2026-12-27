/**
 * @jest-environment jsdom
 */
/** 시간표 짜기의 시수·조건 화면: 이름 바꾸기와 반 수 줄이기. 이름은 지어낸 값 */
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));
import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act } from 'react-dom/test-utils';
import { DEFAULT_CONFIG, IAppData } from '../services/config';
import type { Graph } from '../services/graph';
import { ITtDraft, emptyDraft } from '../services/ttMake';
import { TtHours } from './TtHours';
import { TtRules } from './TtRules';
import { useClaude } from './useClaude';
import { useTtAi } from './useTtAi';

(globalThis as unknown as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;

let root: Root;
let box: HTMLElement;
let now: ITtDraft;
const ask = jest.fn();
const data = { me: { id: 'u', mail: 't@x.kr', userPrincipalName: 't@x.kr' }, settings: {}, students: [], homerooms: [] } as unknown as IAppData;
const base = (): ITtDraft => ({ ...emptyDraft(), jobs: [{ id: 'a', t: '나노을', sub: '국어', g: 1, cls: [9, 10], blk: [], h: 3 }], no: { 나노을: ['0-1'] } });
function Host(p: { screen: 'hours' | 'rules' }): React.ReactElement {
  const [d, setD] = React.useState(now);
  now = d;
  const ai = useTtAi({ draft: d, graph: {} as Graph, config: DEFAULT_CONFIG, data, who: useClaude({} as Graph) });
  return p.screen === 'rules' ? <TtRules draft={d} change={setD} ask={ask} /> : <TtHours draft={d} change={setD} ask={ask} tell={() => undefined} graph={{} as Graph} config={DEFAULT_CONFIG} data={data} ai={ai} applyAi={() => undefined} era={() => 0} />;
}
const show = (screen: 'hours' | 'rules'): void => {
  now = base();
  box = document.createElement('div');
  document.body.appendChild(box);
  root = createRoot(box);
  act(() => root.render(<Host screen={screen} />));
};
const press = async (name: string): Promise<void> => {
  const b = Array.from(box.querySelectorAll('button')).filter((x) => (x.getAttribute('aria-label') || x.textContent || '').trim() === name)[0];
  if (!b) throw new Error(`단추 없음: ${name}`);
  await act(async () => b.click());
};
const type = (label: string, text: string): void => {
  const el = box.querySelector(`input[aria-label="${label}"]`) as HTMLInputElement;
  act(() => {
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(el, text);
    el.dispatchEvent(new Event('input', { bubbles: true }));
  });
};
const names = (): string[] => Array.from(box.querySelectorAll('tbody tr td:first-child')).filter((x) => !x.getAttribute('colspan')).map((x) => x.textContent || '');

afterEach(() => {
  act(() => root.unmount());
  document.body.innerHTML = '';
});

describe('시간표 짜기 화면', () => {
  it('이름을 안 바꾸고 눌러도 못 하는 시간이 지워지지 않고, 바꾸면 함께 옮겨 간다', async () => {
    show('hours');
    await press('나노을 선생님 시수 고치기');
    await press('다른 선생님 이름으로 바꾸기');
    await press('이름 바꾸기');
    expect(now.no).toEqual({ 나노을: ['0-1'] });
    await press('다른 선생님 이름으로 바꾸기');
    type('선생님 이름', '다온별');
    await press('이름 바꾸기');
    expect([now.no, now.jobs[0].t]).toEqual([{ 다온별: ['0-1'] }, '다온별']);
  });
  it('방금 더한 선생님의 이름을 고쳐도 표에 남는다', async () => {
    show('hours');
    await press('+ 선생님 더하기');
    type('선생님 이름', '김하니');
    await press('더하기');
    await press('다른 선생님 이름으로 바꾸기');
    type('선생님 이름', '김하나');
    await press('이름 바꾸기');
    expect(names()).toEqual(['김하나']);
    type('선생님 이름이나 과목 찾기', '');
    expect(names().sort()).toEqual(['김하나', '나노을']);
    // 수업이 없어도 초안에 남아 나갔다 와도 있다
    expect(now.names).toEqual(['김하나']);
    await press('김하나 선생님 시수 접기');
    await press('김하나 선생님 시수 고치기');
    await press('이 선생님 빼기');
    expect(now.names).toEqual([]);
  });
  it('반 수를 줄여 배정이 지워지면 먼저 묻고, 아니라고 하면 그대로 둔다', async () => {
    show('rules');
    ask.mockResolvedValue(false);
    await press('1학년 반 수 줄이기');
    expect(ask.mock.calls[0][0]).toContain('그 반에 적은 수업 1개');
    expect([now.classes[1], now.jobs[0].cls]).toEqual([10, [9, 10]]);
    ask.mockResolvedValue(true);
    await press('1학년 반 수 줄이기');
    expect([now.classes[1], now.jobs[0].cls]).toEqual([9, [9]]);
    // 지워질 것이 없으면 묻지 않는다
    ask.mockClear();
    await press('2학년 반 수 줄이기');
    expect([ask.mock.calls.length, now.classes[2]]).toEqual([0, 9]);
  });
});
