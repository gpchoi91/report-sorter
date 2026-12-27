/**
 * @jest-environment jsdom
 */
/** 시간표 짜기: 빈 상태로 시작, 명단에서 고르기, 모두 비우기, 클로드 고르기. 이름과 키는 지어낸 값, 클로드는 흉내 */
import type { ITtDraft } from '../services/ttMake';

const mockFile: { draft?: ITtDraft; down?: boolean; set: { by: string; key?: string; model?: string; line?: string; effort?: string } } = { set: { by: 'copilot' } };
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));
jest.mock('../services/teachers', () => ({ ...jest.requireActual('../services/teachers'), loadTeacherList: jest.fn() }));
jest.mock('../services/scheduleSource', () => ({ loadSchedule: jest.fn() }));
jest.mock('../services/ttStore', () => ({ ttWhere: () => '', TtStore: class { load = async (): Promise<unknown> => mockFile.draft; save = async (d: ITtDraft): Promise<void> => void (mockFile.draft = d); } }));
jest.mock('../services/ttClaude', () => ({ ...jest.requireActual('../services/ttClaude'), ClaudeStore: class { load = async (): Promise<unknown> => mockFile.set; save = async (p: object): Promise<unknown> => { if (mockFile.down) throw new Error('x'); return (mockFile.set = JSON.parse(JSON.stringify({ ...mockFile.set, ...p }))); }; } }));

import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act } from 'react-dom/test-utils';
import { DEFAULT_CONFIG, IAppData } from '../services/config';
import { IClaudeEngine, setClaude } from '../services/claudeEngine';
import type { Graph } from '../services/graph';
import { loadSchedule } from '../services/scheduleSource';
import { loadTeacherList } from '../services/teachers';
import { emptyDraft } from '../services/ttMake';
import TtMakeView from './TtMakeView';

(globalThis as unknown as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
const KEY = 'sk-ant-api03-made-up-key-1234';
const dataOf = (students: object[]): IAppData => ({ me: { id: 'u', mail: 't@x.kr', userPrincipalName: 't@x.kr' }, settings: {}, students, homerooms: [] }) as unknown as IAppData;
let root: Root;
const wait = async (ms: number = 20): Promise<void> => act(async () => new Promise<void>((resolve) => setTimeout(resolve, ms)));
const buttons = (t: string): HTMLButtonElement[] => Array.from(document.querySelectorAll('button')).filter((b) => (b.textContent || '').trim() === t);
const press = async (t: string): Promise<void> => {
  if (!buttons(t).length) throw new Error(`단추 없음: ${t}`);
  await act(async () => buttons(t)[0].click());
  await wait();
};
const type = async (el: HTMLInputElement | HTMLTextAreaElement, text: string): Promise<void> => {
  await act(async () => {
    Object.getOwnPropertyDescriptor(Object.getPrototypeOf(el), 'value')!.set!.call(el, text);
    el.dispatchEvent(new Event('input', { bubbles: true }));
  });
};
const page = (): string => document.body.textContent || '';
const show = async (students: object[] = [{ name: '학생하나' }]): Promise<void> => {
  const box = document.createElement('div');
  document.body.appendChild(box);
  root = createRoot(box);
  act(() => root.render(<TtMakeView data={dataOf(students)} graph={{ askCopilot: async () => '끝', hasCopilotLicense: async () => true } as unknown as Graph} config={DEFAULT_CONFIG} />));
  await wait();
};
const engine = { models: jest.fn(), ask: jest.fn() };

beforeEach(() => {
  mockFile.draft = undefined;
  mockFile.down = false;
  mockFile.set = { by: 'copilot' };
  setClaude(async () => engine as unknown as IClaudeEngine);
  engine.models.mockReset().mockResolvedValue([{ id: 'o', name: 'Claude Opus 5', line: 'opus', efforts: ['low', 'medium', 'high'] }, { id: 's', name: 'Claude Sonnet 5', line: 'sonnet', efforts: ['low', 'medium'] }]);
  engine.ask.mockReset().mockResolvedValue({ text: '못함|김하늘|화 오후|빼 줘\n끝', sent: 1200, got: 34 });
  (loadSchedule as jest.Mock).mockReset().mockResolvedValue({ teacher: { rows: [{ name: '김하늘', slots: [{ day: 0, period: 1, text: '101 국어' }] }, { name: '한바람', slots: [{ day: 0, period: 1, text: '102 수학' }] }] } });
  (loadTeacherList as jest.Mock).mockReset().mockResolvedValue(['김하늘', '한바람', '새로미'].map((name) => ({ id: name, name, displayName: name, email: `${name}@x`, dept: '', title: '' })));
});
afterEach(() => {
  act(() => root.unmount());
  setClaude(undefined);
  document.body.innerHTML = '';
});

describe('빈 상태로 시작', () => {
  it('처음에는 비어 있고 비우기 단추가 없다. 명단에서 골라 넣으면 저장되고 비우기가 나온다', async () => {
    await show();
    expect(page()).toContain('아직 넣은 시수가 없습니다');
    expect(buttons('🗑️ 모두 비우고 새로 시작하기').length).toBe(0);
    await press('👥 명단에서 선생님 고르기');
    await press('김하늘');
    await press('전체 고르기');
    await press('✓ 한바람');
    await press('2명 넣기');
    expect(page()).toContain('선생님 2명을 넣었습니다');
    expect(page()).toContain('2명, 0시간');
    await wait(1700);
    expect(mockFile.draft!.names!.slice().sort()).toEqual(['김하늘', '새로미']);
    // 이미 넣은 분은 다시 고를 수 없다
    await press('👥 명단에서 선생님 고르기');
    expect(buttons('김하늘 넣음')[0].disabled).toBe(true);
    await press('전체 고르기');
    expect(buttons('1명 넣기').length).toBe(1);
    await press('취소');
  });
  it('명단에 없는 분은 적어서 고르고, 명단을 못 읽으면 까닭과 함께 적을 수 있게 둔다', async () => {
    (loadTeacherList as jest.Mock).mockRejectedValue(new Error('x'));
    (loadSchedule as jest.Mock).mockRejectedValue(new Error('x'));
    await show();
    await press('👥 명단에서 선생님 고르기');
    expect(page()).toContain('학교 명단을 읽지 못했습니다');
    await press('직접 적기');
    await type(document.querySelector('input[aria-label="선생님 이름"]') as HTMLInputElement, '새봄빛 선생님');
    await press('고르기');
    await press('1명 넣기');
    expect(page()).toContain('새봄빛');
  });
  it('모두 비우기는 한 번 묻고, 취소하면 그대로, 비우면 되돌릴 수 있다', async () => {
    mockFile.draft = { ...emptyDraft(), jobs: [{ id: 'a', t: '김하늘', sub: '국어', g: 1, cls: [1], blk: [], h: 3 }], no: { 김하늘: ['0-1'] } };
    await show();
    await press('🗑️ 모두 비우고 새로 시작하기');
    expect(page()).toContain('선생님 1명의 시수와 조건');
    await press('취소');
    await wait(400);
    expect(page()).toContain('1명, 3시간');
    await press('🗑️ 모두 비우고 새로 시작하기');
    await press('모두 비우기');
    expect(page()).toContain('아직 넣은 시수가 없습니다');
    await wait(400);
    await press('바로 앞으로 되돌리기');
    expect(page()).toContain('1명, 3시간');
  });
});

/** 읽어 온 시간표(선생님 한 분) */
const YEAR = { cls: { days: 5, periods: 7, rows: [{ name: '1-1', slots: [{ day: 0, period: 1, text: '국어 김하늘' }] }] }, teacher: { rows: [{ name: '김하늘', slots: [{ day: 0, period: 1, text: '101 국어' }] }] } };
describe('비운 뒤', () => {
  it('지금 시간표를 읽는 동안 비우면, 늦게 온 시수를 넣지 않는다', async () => {
    let done: (v: unknown) => void = () => undefined;
    (loadSchedule as jest.Mock).mockReturnValue(new Promise((resolve) => (done = resolve)));
    mockFile.draft = { ...emptyDraft(), names: ['새로미'] };
    await show();
    await press('🗓️ 지금 시간표 가져오기');
    await press('🗑️ 모두 비우고 새로 시작하기');
    await press('모두 비우기');
    await act(async () => done(YEAR));
    await wait(100);
    expect(page()).toContain('아직 넣은 시수가 없습니다');
    expect(page()).not.toContain('시수를 가져왔습니다');
  });
  it('비운 뒤 읽던 것이 되돌린 뒤에 와도, 되살린 초안을 덮지 않는다', async () => {
    let done: (v: unknown) => void = () => undefined;
    (loadSchedule as jest.Mock).mockReturnValue(new Promise((resolve) => (done = resolve)));
    mockFile.draft = { ...emptyDraft(), names: ['새로미'] };
    await show();
    await press('🗑️ 모두 비우고 새로 시작하기');
    await press('모두 비우기');
    await wait(400);
    await press('🗓️ 지금 시간표 가져오기');
    await press('바로 앞으로 되돌리기');
    await act(async () => done(YEAR));
    await wait(100);
    expect(page()).toContain('새로미');
    expect(page()).not.toContain('시수를 가져왔습니다');
  });
  it('막히지 않으면 가져온 시수를 넣는다', async () => {
    (loadSchedule as jest.Mock).mockResolvedValue(YEAR);
    await show();
    await press('🗓️ 지금 시간표 가져오기');
    expect(page()).toContain('선생님 1명의 시수를 가져왔습니다');
  });
  it('비운 뒤 새로 적은 것이 있어도, 한 번 묻고 비우기 전의 글까지 되돌린다', async () => {
    mockFile.draft = { ...emptyDraft(), names: ['새로미'] };
    await show();
    const wish = (): HTMLTextAreaElement => document.getElementById('tt-ai-wish') as HTMLTextAreaElement;
    await type(wish(), '앞에 적은 말');
    await press('🗑️ 모두 비우고 새로 시작하기');
    await press('모두 비우기');
    await wait(400);
    await type(wish(), '새로');
    await press('바로 앞으로 되돌리기');
    expect(page()).toContain('그 뒤에 고친 것도 함께 사라집니다');
    await press('되돌리기');
    await wait(400);
    expect(wish().value).toBe('앞에 적은 말');
    expect(page()).toContain('새로미');
  });
});

describe('클로드 고르기', () => {
  const radio = async (i: number): Promise<void> => {
    await act(async () => (document.querySelectorAll('input[type=radio]')[i] as HTMLInputElement).click());
    await wait();
  };
  const field = (): HTMLInputElement => document.querySelector('input[type=password]') as HTMLInputElement;
  it('키를 확인해야 저장할 수 있고, 그동안 자료 칸은 감춘다. 저장하면 그 키·모델·노력으로 묻는다', async () => {
    await show();
    await radio(1);
    expect(page()).toContain('클로드를 처음 쓸 때 한 번만 정합니다');
    expect(document.getElementById('tt-ai-wish')).toBeNull();
    expect(mockFile.set).toEqual({ by: 'copilot' });
    await type(field(), 'mypassword');
    await press('키 확인하기');
    expect([engine.models.mock.calls.length, page().indexOf('키 모양이 아닙니다') > 0, buttons('저장하고 쓰기')[0].disabled]).toEqual([0, true, true]);
    await type(field(), KEY);
    await press('키 확인하기');
    await press('높음');
    await press('저장하고 쓰기');
    expect(mockFile.set).toEqual({ by: 'claude', key: KEY, model: 'o', line: 'opus', effort: 'high' });
    expect(page()).toContain('내 키 저장됨');
    expect(page()).not.toContain('made-up');
    await type(document.getElementById('tt-ai-wish') as HTMLTextAreaElement, '김하늘 선생님은 화요일 오후를 빼 줘.');
    await press('✨ 클로드로 정리하기');
    expect(engine.ask.mock.calls[0][0]).toMatchObject({ key: KEY, model: 'o', effort: 'high' });
    expect(page()).toContain('클로드가 이렇게 읽었습니다');
  });
  it('취소하면 코파일럿으로 돌아가고, 저장한 키를 지우면 파일에서도 없어진다', async () => {
    await show();
    await radio(1);
    await press('취소');
    expect((document.querySelectorAll('input[type=radio]')[0] as HTMLInputElement).checked).toBe(true);
    act(() => root.unmount());
    mockFile.set = { by: 'claude', key: KEY, model: 's', effort: 'low' };
    await show();
    expect(page()).toContain('소넷 5');
    await press('설정 바꾸기');
    expect(page()).toContain('••••1234');
    await press('키 지우기');
    // 창 안의 '키 지우기'
    await act(async () => buttons('키 지우기').slice(-1)[0].click());
    await wait();
    expect(mockFile.set).toEqual({ by: 'copilot', model: 's', line: 'sonnet', effort: 'low' });
  });
  it('키를 못 저장했으면 저장됐다고 하지 않고, 다음 저장에 함께 넣는다', async () => {
    await show();
    await radio(1);
    await type(field(), KEY);
    await press('키 확인하기');
    mockFile.down = true;
    await press('저장하고 쓰기');
    expect(page()).toContain('이 화면에서만');
    expect(page()).not.toContain('내 키 저장됨');
    // 지우기도 안 되면 앞의 안내를 그대로 둔다
    await press('설정 바꾸기');
    await press('키 지우기');
    await act(async () => buttons('키 지우기').slice(-1)[0].click());
    // 확인창이 다 닫힐 때까지는 바깥을 누를 수 없다
    await wait(400);
    expect(page()).toContain('키를 지우지 못했습니다');
    await press('취소');
    expect(page()).not.toContain('내 키 저장됨');
    mockFile.down = false;
    await radio(0);
    await radio(1);
    expect(mockFile.set).toMatchObject({ by: 'claude', key: KEY, model: 'o' });
    expect(page()).toContain('내 키 저장됨');
  });
  it('고른 갈래의 새 모델이 나오면 저절로 바꿔 쓰고 저장한다. 노력이 없으면 바로 아래 단계', async () => {
    mockFile.set = { by: 'claude', key: KEY, model: 'old', line: 'sonnet', effort: 'high' };
    await show();
    expect(page()).toContain('소넷 5');
    expect(page()).toContain('노력 중간');
    expect(mockFile.set).toMatchObject({ model: 's', line: 'sonnet', effort: 'high' });
  });
  it('설정 칸에서 키를 다시 확인해도 고른 갈래를 지킨다. 갈래 없이 저장된 것도 채워 둔다', async () => {
    mockFile.set = { by: 'claude', key: KEY, model: 'old', line: 'sonnet', effort: 'low' };
    engine.models.mockRejectedValueOnce({ claude: true, why: 'network', message: 'x' });
    await show();
    await press('설정 바꾸기');
    await press('키 확인하기');
    expect((document.querySelector('select') as HTMLSelectElement).value).toBe('s');
    await press('저장하고 쓰기');
    expect(mockFile.set).toMatchObject({ model: 's', line: 'sonnet', effort: 'low' });
    act(() => root.unmount());
    mockFile.set = { by: 'claude', key: KEY, model: 's', effort: 'low' };
    await show();
    expect(mockFile.set).toMatchObject({ model: 's', line: 'sonnet' });
  });
  it('모델 목록이 오지 않아도 코파일럿으로 바꿀 수 있다', async () => {
    mockFile.set = { by: 'claude', key: KEY, model: 's', effort: 'low' };
    engine.models.mockReturnValue(new Promise(() => undefined));
    await show();
    expect(page()).toContain('모델을 확인하는 중');
    await radio(0);
    expect(buttons('✨ 코파일럿으로 정리하기').length).toBe(1);
    expect(mockFile.set.by).toBe('copilot');
  });
  it('학생 명단을 못 읽었으면 올린 자료를 클로드로 보내지 않는다', async () => {
    mockFile.set = { by: 'claude', key: KEY, model: 's', effort: 'low' };
    await show([]);
    const file = Object.assign(new File(['선생님,과목\n김하늘,국어'], 'a.csv'), { arrayBuffer: async () => new TextEncoder().encode('선생님,과목\n김하늘,국어').buffer });
    const input = document.querySelector('input[type=file][multiple]') as HTMLInputElement;
    Object.defineProperty(input, 'files', { value: [file] });
    await act(async () => void input.dispatchEvent(new Event('change', { bubbles: true })));
    await wait(200);
    await press('✨ 클로드로 정리하기');
    expect(page()).toContain('학생 명단을 읽지 못해');
    expect(engine.ask).not.toHaveBeenCalled();
  });
});
