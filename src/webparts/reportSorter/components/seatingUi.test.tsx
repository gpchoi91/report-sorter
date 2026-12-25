/**
 * @jest-environment jsdom
 */
/** 우리 반 › 자리 배치 화면 시험. 가짜 원드라이브만 쓴다. 이름은 지어낸 값 */
jest.setTimeout(30000);
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));

import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act } from 'react-dom/test-utils';
import { TextDecoder as TD, TextEncoder as TE } from 'util';
import { Graph, GraphError } from '../services/graph';
import { ISeatPlan } from '../services/seating';
import { MyClassSeating } from './MyClassSeating';
import { stayWhy } from './useLeaveGuard';
import type { IMyClassCtx } from './MyClassView';

const g0 = globalThis as unknown as { TextEncoder?: unknown; TextDecoder?: unknown; IS_REACT_ACT_ENVIRONMENT?: boolean };
if (!g0.TextEncoder) g0.TextEncoder = TE;
if (!g0.TextDecoder) g0.TextDecoder = TD;
g0.IS_REACT_ACT_ENVIRONMENT = true;

let file: { value: { items: ISeatPlan[] }; n: number } | undefined;
let fail: GraphError | undefined;
const graph = {
  myDriveId: async () => 'od',
  getItemByPath: async () => {
    if (fail) throw fail;
    return file && { id: 'i1', eTag: `e${file.n}` };
  },
  call: async () => file!.value,
  replaceContent: async (_d: string, _i: string, data: ArrayBuffer) => (file = { value: JSON.parse(new TD().decode(new Uint8Array(data))), n: file!.n + 1 }) && { id: 'i1' },
  upload: async (_d: string, _p: string, data: ArrayBuffer) => (file = { value: JSON.parse(new TD().decode(new Uint8Array(data))), n: 1 }) && { id: 'i1' }
} as unknown as Graph;
const kids = (names: string[]): { id: string; name: string; grade: number; cls: number; num: number }[] => names.map((name, i) => ({ id: `1040${i + 1}`, name, grade: 1, cls: 4, num: i + 1 }));
const ctxOf = (names: string[], over: object = {}): IMyClassCtx =>
  ({ graph, data: { students: [], settings: {} }, config: {}, hr: { grade: 1, cls: 4 }, year: 2026, students: kids(names), allStudents: kids(names), detail: { state: 'none' }, enrollState: 'ok', ...over }) as unknown as IMyClassCtx;

let root: Root;
let box: HTMLDivElement;
beforeEach(() => {
  file = undefined;
  fail = undefined;
  box = document.createElement('div');
  document.body.appendChild(box);
  root = createRoot(box);
});
afterEach(() => {
  act(() => root.unmount());
  document.body.innerHTML = '';
});
// 안내 막대(MessageBar) 글은 그려진 뒤 한 박자 늦게 나오므로 여러 번 나눠 기다린다
const wait = async (): Promise<void> => {
  for (let i = 0; i < 4; i++) await act(async () => { for (let k = 0; k < 4; k++) await new Promise((resolve) => setTimeout(resolve, 1)); });
};
const draw = async (ctx: IMyClassCtx): Promise<void> => {
  act(() => root.render(<MyClassSeating ctx={ctx} />));
  await wait();
};
const btn = (t: string): HTMLButtonElement => {
  const b = Array.from(document.querySelectorAll('button')).filter((x) => (x.getAttribute('aria-label') || x.textContent || '').indexOf(t) >= 0)[0] as HTMLButtonElement;
  if (!b) throw new Error(`단추 없음: ${t}`);
  return b;
};
const press = async (t: string): Promise<void> => {
  act(() => btn(t).click());
  await wait();
};

it('미리 정하기 → 채우기 → 바꾸기 → 저장 → 다시 열기', async () => {
  await draw(ctxOf(['한별', '두별', '세별']));
  expect(box.textContent).toContain('학생 3명');
  expect(stayWhy('seating')).toBeUndefined();
  await press('1줄 1칸 자리');
  await press('2. 두별');
  expect(btn('1줄 1칸').getAttribute('aria-label')).toBe('1줄 1칸 두별, 미리 정함');
  await press('학번순');
  await press('자리 채우기');
  expect(['1칸', '2칸', '4칸'].map((c) => btn(`1줄 ${c}`).getAttribute('aria-label'))).toEqual(['1줄 1칸 두별, 미리 정함', '1줄 2칸 한별', '1줄 4칸 세별']);
  await press('1줄 2칸');
  await press('1줄 5칸');
  expect(box.textContent).toContain('한별, 빈자리');
  await press('서로 바꾸기');
  expect(btn('1줄 5칸').getAttribute('aria-label')).toContain('한별');
  await press('되돌리기');
  expect(btn('1줄 2칸').getAttribute('aria-label')).toContain('한별');
  await press('다음: 보기와 저장');
  expect(stayWhy('seating')).toBe('dirty');
  await press('내 원드라이브에 저장');
  expect(box.textContent).toContain('저장했습니다');
  expect(stayWhy('seating')).toBeUndefined();
  expect(btn('저장됨').disabled).toBe(true);
  expect(file!.value.items[0].seats).toEqual({ '0-0': { id: '10402', name: '두별' }, '0-1': { id: '10401', name: '한별' }, '0-3': { id: '10403', name: '세별' } });
  // 새로 열면 저장한 자리표가 먼저 보인다
  act(() => root.unmount());
  root = createRoot(box);
  await draw(ctxOf(['한별', '두별', '네별']));
  expect(box.textContent).toContain('저장한 자리표');
  expect(box.textContent).toContain('명단에 없는 학생: 세별. 자리가 없는 학생: 네별.');
  act(() => (Array.from(document.querySelectorAll('button, a')).filter((x) => x.textContent === '명단에 맞추기')[0] as HTMLElement).click());
  await wait();
  expect(box.textContent).not.toContain('명단과 자리표가 다릅니다');
  expect(box.textContent).toContain('네별');
});

it('자리가 모자라면 채울 수 없고 몇 개 모자란지 보인다', async () => {
  await draw(ctxOf(['가', '나', '다', '라', '마', '바']));
  await press('8칸 통로로 바꾸기');
  expect(box.textContent).toContain('자리 5개, 1개 모자랍니다');
  expect(btn('자리 채우기').disabled).toBe(true);
  await press('8칸 통로, 누르면 다시 자리로');
  expect(btn('자리 채우기').disabled).toBe(false);
});

it('저장한 자리표를 못 읽어도 새로 만들 수 있고, 저장에 실패하면 자리표를 잃지 않는다', async () => {
  fail = new GraphError(503, 'x', '서버 오류');
  await draw(ctxOf(['한별']));
  expect(box.textContent).toContain('저장한 자리표를 읽지 못했습니다');
  await press('자리 채우기');
  await press('다음: 보기와 저장');
  await press('내 원드라이브에 저장');
  expect(box.textContent).toContain('저장하지 못했습니다');
  expect(box.textContent).toContain('한별');
  expect(stayWhy('seating')).toBe('dirty');
});

it('명단(학적변동)을 읽는 동안에는 기다린다', async () => {
  await draw(ctxOf(['한별'], { enrollState: undefined }));
  expect(box.textContent).toContain('불러오는 중');
  await draw(ctxOf(['한별', '두별']));
  expect(box.textContent).toContain('학생 2명');
});

it('지난 학년도 자리표는 보기만', async () => {
  const p = { key: 'k', year: 2025, grade: 2, cls: 1, title: '작년', date: '2025-03-02', rows: 1, cols: 1, offRows: [], offCols: [], off: [], seats: { '0-0': { id: '20101', name: '옛별' } }, pins: [], view: { flip: false, photo: 'large', name: 'name' } } as ISeatPlan;
  file = { value: { items: [p] }, n: 1 };
  await draw(ctxOf(['한별']));
  act(() => (Array.from(document.querySelectorAll('button, a')).filter((x) => /지난 학년도·다른 반 자리표 1개 보기/.test(x.textContent || ''))[0] as HTMLElement).click());
  await press('열기');
  expect(box.textContent).toContain('옛별');
  expect(box.textContent).not.toMatch(/원드라이브에 저장|이 자리표 고치기|명단과 자리표가 다릅니다/);
});
