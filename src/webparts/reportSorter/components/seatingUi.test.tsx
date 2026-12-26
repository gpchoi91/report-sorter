/**
 * @jest-environment jsdom
 */
/** 우리 반 › 자리 배치 화면 시험. 가짜 원드라이브만 쓴다. 이름은 지어낸 값 */
jest.setTimeout(30000);
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));

let mockPhoto: unknown;
jest.mock('./StudentPhoto', () => ({ ...jest.requireActual('./StudentPhoto'), usePhotoCtx: () => mockPhoto }));
const mockDrawn: string[] = [];
jest.mock('../services/seatSheet', () => ({
  ...jest.requireActual('../services/seatSheet'),
  drawSheet: (p: { view: { photo: string } }) => {
    mockDrawn.push(p.view.photo);
    throw new Error('그림은 시험하지 않음');
  }
}));

import * as fs from 'fs';
import * as path from 'path';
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
/** 다음 저장을 붙잡아 둠(저장하는 동안 고치는 시험) */
let hold: Promise<void> | undefined;
const graph = {
  myDriveId: async () => 'od',
  getItemByPath: async () => {
    if (fail) throw fail;
    if (hold) await hold;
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
  hold = undefined;
  mockPhoto = undefined;
  mockDrawn.length = 0;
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

const seatsNow = (): string[] => Array.from(document.querySelectorAll('button[aria-label*="줄 "]')).map((b) => String(b.getAttribute('aria-label')));
const titleBox = (): HTMLInputElement => document.querySelector('input[maxlength="60"]') as HTMLInputElement;
const typeTitle = async (v: string): Promise<void> => {
  act(() => {
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(titleBox(), v);
    titleBox().dispatchEvent(new Event('input', { bubbles: true }));
  });
  await wait();
};
/** 학번순으로 채워 보기·저장 단계까지 */
const toView = async (): Promise<void> => {
  await press('학번순');
  await press('자리 채우기');
  await press('다음: 보기와 저장');
};

it('되돌리기는 자리만 되돌리고 그사이 고친 제목·보기는 그대로 둔다', async () => {
  await draw(ctxOf(['한별', '두별']));
  await press('학번순');
  await press('자리 채우기');
  await press('1줄 1칸');
  await press('1줄 2칸');
  await press('서로 바꾸기');
  await press('다음: 보기와 저장');
  await typeTitle('3월 자리');
  await press('번호와 이름');
  await press('내 원드라이브에 저장');
  await press('이 자리표 고치기');
  await press('되돌리기');
  expect(btn('1줄 1칸').getAttribute('aria-label')).toContain('한별');
  await press('다음: 보기와 저장');
  expect(titleBox().value).toBe('3월 자리');
  await press('내 원드라이브에 저장');
  expect([file!.value.items.length, file!.value.items[0].title, file!.value.items[0].view.name]).toEqual([1, '3월 자리', 'num']);
});

it('교실 모양을 잘못 눌러 학생이 빠져도 되돌릴 수 있다', async () => {
  await draw(ctxOf(['한별', '두별', '세별']));
  await press('학번순');
  await press('자리 채우기');
  await press('← 교실 모양 고치기');
  const before = seatsNow();
  expect(before.join()).toContain('두별');
  await press('2칸 통로로 바꾸기');
  expect(seatsNow().join()).not.toContain('두별');
  await press('되돌리기');
  expect(seatsNow()).toEqual(before);
  await press('처음 모양으로');
  expect(seatsNow().join()).not.toContain('한별');
  await press('되돌리기');
  expect(seatsNow()).toEqual(before);
});

it('저장하는 동안 고친 제목은 저장이 끝나도 남고, 다시 저장할 수 있다', async () => {
  await draw(ctxOf(['한별']));
  await toView();
  let go: () => void = () => undefined;
  hold = new Promise((resolve) => (go = resolve));
  await press('내 원드라이브에 저장');
  await typeTitle('이어 적은 제목');
  go();
  hold = undefined;
  await wait();
  expect(box.textContent).toContain('저장했습니다');
  expect(titleBox().value).toBe('이어 적은 제목');
  await press('내 원드라이브에 저장');
  expect(file!.value.items.map((x) => x.title)).toEqual(['이어 적은 제목']);
  expect(btn('저장됨').disabled).toBe(true);
});

it('다른 기기에서 고쳐 저장한 자리표면 묻고, 그만두면 덮지 않는다', async () => {
  await draw(ctxOf(['한별', '두별']));
  await toView();
  await press('내 원드라이브에 저장');
  const phone = { ...file!.value.items[0], title: '휴대폰에서', savedAt: '2099-01-01T00:00:00.000Z' };
  file = { value: { items: [phone] }, n: file!.n + 1 };
  await typeTitle('PC에서');
  await press('내 원드라이브에 저장');
  expect(document.body.textContent).toContain('다른 기기나 다른 창에서 고쳐 저장한 것이 있습니다');
  await press('저장하지 않기');
  // 확인창이 닫히는 움직임이 끝난 뒤 다시 누른다
  await act(async () => new Promise((resolve) => setTimeout(resolve, 400)));
  expect(file!.value.items[0].title).toBe('휴대폰에서');
  expect(box.textContent).toContain('저장하지 않았습니다.');
  expect(titleBox().value).toBe('PC에서');
  await press('내 원드라이브에 저장');
  await press('덮어쓰기');
  expect(file!.value.items.map((x) => x.title)).toEqual(['PC에서']);
  expect(box.textContent).toContain('저장했습니다');
});

it('학적변동을 못 읽었으면 자리 배치에서도 알리고 다시 읽게 한다', async () => {
  const again = jest.fn();
  await draw(ctxOf(['한별'], { enrollState: '파일이 잠겨 있습니다', retryEnroll: again }));
  expect(box.textContent).toContain('전입·전출이 반영되지 않았습니다');
  act(() => (Array.from(document.querySelectorAll('button, a')).filter((x) => x.textContent === '다시 시도')[0] as HTMLElement).click());
  expect(again).toHaveBeenCalled();
});

it('앉은 학생 사진이 한 장도 없으면 이름만, 한 명이라도 있으면 사진 자리와 함께 그린다', async () => {
  const people = [{ id: '10401', name: '한별' }];
  const set = (key: string): unknown => ({ graph: { call: async () => { throw new Error('x'); } }, set: { driveId: 'D', year: 2026, index: { [key]: { id: 'p1', name: `${key}.jpg`, type: 'image/jpeg' } } }, ok: (id: string, name: string) => people.some((p) => p.id === id && p.name === name) });
  mockPhoto = set('30101_다른별');
  await draw(ctxOf(['한별']));
  await toView();
  expect(box.textContent).not.toContain('👤');
  await press('PDF로 받기');
  mockPhoto = set('10401_한별');
  await draw(ctxOf(['한별']));
  expect(box.textContent).toContain('👤');
  await press('PDF로 받기');
  expect(mockDrawn).toEqual(['none', 'large']);
});

it("자리가 꽉 찬 반에 전입생이 오면, 보기 화면에서는 '이 자리표 고치기'부터 누르라고 한다(R3I-4)", async () => {
  const seats = { '0-0': { id: '10401', name: '한별' } };
  const p = { key: 'k', year: 2026, grade: 1, cls: 4, title: '자리', date: '2026-03-02', rows: 1, cols: 1, offRows: [], offCols: [], off: [], seats, pins: [], view: { flip: false, photo: 'none', name: 'name' } } as unknown as ISeatPlan;
  file = { value: { items: [p] }, n: 1 };
  const match = async (): Promise<void> => {
    act(() => (Array.from(document.querySelectorAll('button, a')).filter((x) => x.textContent === '명단에 맞추기')[0] as HTMLElement).click());
    await wait();
  };
  await draw(ctxOf(['한별', '두별']));
  await match();
  expect(box.textContent).toContain("맨 아래 '이 자리표 고치기'를 누른 뒤 '교실 모양 고치기'에서 자리를 늘린 뒤");
  await press('이 자리표 고치기');
  await match();
  expect(box.textContent).not.toContain('맨 아래');
  expect(btn('교실 모양 고치기')).toBeTruthy();
});

it("좁은 화면에서는 '서로 바꾸기' 칸이 화면 아래에 붙어 보인다(R3I-5)", () => {
  const css = fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components/ReportSorter.module.scss'), 'utf8');
  const narrow = css.slice(css.indexOf('// 좁은 화면 차례: 줄과 칸'), css.indexOf('.seatMapBox { min-width'));
  expect(narrow).toMatch(/max-width: 860px/);
  expect(narrow).toMatch(/\.seatPair \{[^}]*position: sticky; bottom: 12px/);
});
