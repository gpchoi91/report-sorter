/**
 * @jest-environment jsdom
 */
/** R2I-4 시험 감독: 시험 날·시험 이름을 고치면 채널 알림 제목(배너)도 함께 바뀐다(직접 고친 제목은 그대로) */
import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { ExamView } from './ExamView';
import * as excelSplit from '../services/excelSplit';
import * as teachers from '../services/teachers';
import * as examProctor from '../services/examProctor';
import { DEFAULT_CONFIG } from '../services/config';

const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;
let root: Root;
let host: HTMLElement;
const flush = async (): Promise<void> => {
  for (let i = 0; i < 6; i++)
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 0));
    });
};
const field = (label: string): HTMLInputElement => {
  const l = (Array.prototype.slice.call(host.querySelectorAll('label')) as HTMLLabelElement[]).filter((x) => x.textContent === label)[0];
  if (!l) throw new Error(`${label} 칸이 없음`);
  return document.getElementById(l.htmlFor) as HTMLInputElement;
};
const type = async (label: string, v: string): Promise<void> => {
  const el = field(label);
  await act(async () => {
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(el, v);
    el.dispatchEvent(new Event('input', { bubbles: true }));
  });
};

beforeEach(async () => {
  (globalThis as unknown as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
  jest.spyOn(teachers, 'loadTeacherList').mockResolvedValue([]);
  jest.spyOn(excelSplit, 'loadWorkbook').mockResolvedValue({ worksheets: [{ name: '배정' }, { name: '넘버' }] } as never);
  jest.spyOn(excelSplit, 'sheetToRows').mockReturnValue([]);
  jest.spyOn(examProctor, 'parseExamSheets').mockReturnValue({ date: '2026-12-10', examName: '기말고사', people: [{ name: '가나다', duties: [] }], counts: { room: 1, hall: 0, wait: 0, day: 0 }, unknownNumbers: [], warnings: [] } as never);
  host = document.createElement('div');
  document.body.appendChild(host);
  root = createRoot(host);
  const data = { me: { id: 'me', displayName: '바사아', userPrincipalName: 'me@x' }, settings: {}, homerooms: [], students: [], teachers: [] };
  const graph = { get: jest.fn(async () => ({ value: [] })) };
  await act(async () => root.render(<ExamView data={data as never} graph={graph as never} config={DEFAULT_CONFIG as never} appName="앱" onSettings={() => undefined} />));
  await flush();
  const input = host.querySelector('input[type="file"]') as HTMLInputElement;
  const f = { name: '감독.xlsx', arrayBuffer: async () => new ArrayBuffer(1) };
  Object.defineProperty(input, 'files', { value: [f], configurable: true });
  await act(async () => {
    input.dispatchEvent(new Event('change', { bubbles: true }));
  });
  await flush();
});
afterEach(() => {
  act(() => root.unmount());
  document.body.innerHTML = '';
  jest.restoreAllMocks();
});

const TITLE = '알림 제목(배너)';
it('시험 날·시험 이름을 고치면 제목도 바뀐다', async () => {
  expect(field(TITLE).value).toBe('12/10(목) 기말고사 감독배정표 (바사아 선생님)');
  await type('시험 날', '2026-12-11');
  await type('시험 이름', '2차 지필');
  expect(field(TITLE).value).toBe('12/11(금) 2차 지필 감독배정표 (바사아 선생님)');
});
it('직접 고친 제목은 그대로 둔다', async () => {
  await type(TITLE, '감독 안내');
  await type('시험 날', '2026-12-11');
  expect(field(TITLE).value).toBe('감독 안내');
});
