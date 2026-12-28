/**
 * @jest-environment jsdom
 */
/** 반 배정을 처음부터 끝까지 눌러 본다. 학생은 모두 지어낸 값, 원드라이브와 AI는 흉내 */
import type { ICaFile } from '../services/caStore';

const mockBox: { file?: ICaFile; down?: boolean; hold?: Promise<void>; wiped: number; books: unknown[][]; asks: string[] } = { wiped: 0, books: [], asks: [] };
jest.setTimeout(60000);
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));
jest.mock('../services/caStore', () => ({
  ...jest.requireActual('../services/caStore'),
  CaStore: class {
    load = async (): Promise<unknown> => mockBox.file;
    save = async (f: ICaFile): Promise<void> => {
      if (mockBox.down) throw new Error('x');
      mockBox.file = JSON.parse(JSON.stringify(f));
    };
    wipe = async (f: ICaFile): Promise<string> => {
      await mockBox.hold;
      Object.assign(mockBox, { file: JSON.parse(JSON.stringify(f)), wiped: mockBox.wiped + 1 });
      return 'gone';
    };
  }
}));
jest.mock('../services/caBook', () => ({ ...jest.requireActual('../services/caBook'), buildCaBook: async (...a: unknown[]) => (mockBox.books.push(a), new ArrayBuffer(8)) }));
jest.mock('../services/download', () => ({ ...jest.requireActual('../services/download'), saveBlob: jest.fn() }));
jest.mock('../services/audit', () => ({ ...jest.requireActual('../services/audit'), audit: jest.fn() }));

import { TextDecoder as TD, TextEncoder as TE } from 'util';
import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act } from 'react-dom/test-utils';
import { audit } from '../services/audit';
import { demoCsv, demoDraft, demoRows, fakeCaAi } from '../services/caDemo';
import { ICaDraft, addGroup, broken, emptyDraft, pairsOf, putStudents, setFrom, sideOf } from '../services/classAssign';
import { DEFAULT_CONFIG, IAppData } from '../services/config';
import type { Graph } from '../services/graph';
import ClassAssignView from './ClassAssignView';

(globalThis as unknown as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
Object.assign(globalThis, { TextEncoder: TE, TextDecoder: TD });
let root: Root;
const setDown = (v: boolean): void => {
  mockBox.down = v;
};
const page = (): string => document.body.textContent || '';
const wait = async (ms = 20): Promise<void> => act(async () => new Promise<void>((resolve) => setTimeout(resolve, ms)));
const until = async (ok: () => boolean, ms = 30000): Promise<void> => {
  const end = Date.now() + ms;
  while (!ok()) {
    if (Date.now() > end) throw new Error('기다려도 나오지 않음');
    await wait(50);
  }
};
const buttons = (t: string | RegExp): HTMLButtonElement[] =>
  Array.from(document.querySelectorAll('button')).filter((b) => {
    const x = (b.textContent || '').replace(/\s+/g, ' ').trim();
    return typeof t === 'string' ? x === t : t.test(x);
  });
const press = async (t: string | RegExp, i = 0): Promise<void> => {
  const b = buttons(t)[i];
  if (!b) throw new Error(`단추 없음: ${t}`);
  if (b.disabled) throw new Error(`꺼진 단추: ${t}`);
  await act(async () => b.click());
  await wait();
};
const pick = async (label: string, value: string | number): Promise<void> => {
  const el = document.querySelector(`select[aria-label="${label}"]`) as HTMLSelectElement;
  if (!el) throw new Error(`고르는 칸 없음: ${label}`);
  await act(async () => {
    Object.getOwnPropertyDescriptor(HTMLSelectElement.prototype, 'value')!.set!.call(el, String(value));
    el.dispatchEvent(new Event('change', { bubbles: true }));
  });
};
const type = async (el: HTMLInputElement | HTMLTextAreaElement, text: string): Promise<void> => {
  await act(async () => {
    Object.getOwnPropertyDescriptor(Object.getPrototypeOf(el), 'value')!.set!.call(el, text);
    el.dispatchEvent(new Event('input', { bubbles: true }));
  });
};
const upload = async (text: string, name = '지어낸 성적.csv', at = 'input[type="file"]'): Promise<void> => {
  const el = document.querySelector(at) as HTMLInputElement;
  const f = { name, size: 1000, arrayBuffer: async () => new TextEncoder().encode(text).buffer };
  Object.defineProperty(el, 'files', { value: [f], configurable: true });
  await act(async () => void el.dispatchEvent(new Event('change', { bubbles: true })));
  await wait(200);
};
const pupils = (rows = demoRows()): object[] => rows.map((r) => ({ grade: Number(r.id![0]), cls: Number(r.id!.slice(1, 3)), num: Number(r.id!.slice(3)), name: r.name }));
const show = async (students: object[] = [], ask: (t: string) => Promise<string> = async (t) => (mockBox.asks.push(t), fakeCaAi(t) || '끝')): Promise<void> => {
  const box = document.createElement('div');
  document.body.appendChild(box);
  root = createRoot(box);
  const data = { me: { id: 'u', mail: 't@x.kr', userPrincipalName: 't@x.kr' }, settings: {}, students, homerooms: [] } as unknown as IAppData;
  const graph = new Proxy({ askCopilot: ask, hasCopilotLicense: async () => true }, { get: (o, k) => (k === 'then' ? undefined : (o as Record<string | symbol, unknown>)[k] || (async () => Promise.reject(new Error('시험')))) }) as unknown as Graph;
  act(() => root.render(<ClassAssignView data={data} graph={graph} config={DEFAULT_CONFIG} />));
  await wait(50);
};
const file = (now: ICaDraft): ICaFile => ({ v: 1, now, saved: [] });
const draft = (): ICaDraft => mockBox.file!.now;
const ranges = async (): Promise<void> => {
  await pick('일반반 지금 반 첫 반', 1);
  await pick('일반반 지금 반 끝 반', 8);
  await pick('과중반 지금 반 첫 반', 9);
  await pick('과중반 지금 반 끝 반', 10);
};
const solve = async (): Promise<void> => {
  await press(/^\d?✓?자동으로 나누기$/);
  await press(/^(자동으로|다시) 나누기$/, buttons(/^(자동으로|다시) 나누기$/).length - 1);
  await until(() => page().indexOf('세 가지 방법으로 나눠 봤습니다') >= 0);
};

beforeEach(() => {
  mockBox.file = undefined;
  mockBox.wiped = 0;
  mockBox.down = false;
  mockBox.hold = undefined;
  mockBox.books = [];
  mockBox.asks = [];
  (audit as jest.Mock).mockClear();
});
afterEach(() => {
  act(() => root.unmount());
  document.body.innerHTML = '';
});

describe('학생과 성적', () => {
  it('일반반과 과중반이 함께 든 엑셀 하나를 넣고 반 범위를 고르면 학번으로 나뉘고, 안 고른 반은 그대로 보인다', async () => {
    await show(pupils());
    await press('새 2학년 (지금 1학년)');
    await upload(demoCsv(demoRows()));
    expect(page()).toContain('262명을 넣었습니다');
    expect(page()).toContain('아직 일반반도 과중반도 아닌 학생 262명');
    await pick('일반반 지금 반 첫 반', 1);
    await pick('일반반 지금 반 끝 반', 7);
    await pick('과중반 지금 반 첫 반', 9);
    await pick('과중반 지금 반 끝 반', 10);
    expect(page()).toContain('8반(26명)은 어느 쪽에도 고르지 않은 반입니다');
    await pick('일반반 지금 반 끝 반', 8);
    expect(page()).not.toContain('아직 일반반도');
    // 신입생은 모두 손으로 보내므로 학생마다 표시하지 않는다
    expect(page()).not.toContain('따로 정함');
    expect(page()).toMatch(/지금 학번 10101부터 108\d\d까지/);
    expect(page()).toMatch(/지금 학번 10901부터 110\d\d까지/);
    expect(page()).toContain('✓ 앱에 있는 지금 1학년 262명과 모두 맞습니다');
    // 학생 명단에서 고르는 단추는 뺐다(사용자 요청)
    expect(page()).not.toContain('학생 명단에서 고르기');
  });
  it('빠진 학생, 더 들어온 학생, 이름이나 학번이 다른 학생을 따로 알려 준다', async () => {
    const rows = demoRows();
    const now = pupils(rows) as { name: string; num: number; cls: number }[];
    now[0].name = '가온누리';
    now[5].num = 88;
    now.splice(10, 1);
    now.push({ grade: 1, cls: 3, num: 77, name: '새별하늘' } as never, { grade: 2, cls: 3, num: 1, name: '윗학년' } as never);
    mockBox.file = file(putStudents(emptyDraft(2027, 2), rows, ['평균', '국어']));
    await show(now);
    expect(page()).toContain('다른 점이 있습니다');
    expect(page()).toContain('앱에는 있는데 엑셀에 없는 학생 1명');
    expect(page()).toContain('엑셀에는 있는데 앱에 없는 학생 1명');
    expect(page()).toContain('학번은 같은데 이름이 다른 학생 1명');
    expect(page()).toContain('이름은 같은데 학번이 다른 학생 1명');
    expect(page()).not.toContain('새별하늘');
    await press('누구인지 보기');
    expect(page()).toContain('10377 새별하늘');
    expect(page()).not.toContain('윗학년');
  });
  it('앱에서 학생 정보를 못 읽었으면 맞다고 하지 않고, 새 1학년에는 견주는 칸이 없다', async () => {
    mockBox.file = file(putStudents(emptyDraft(2027, 2), demoRows(), ['평균', '국어']));
    await show([]);
    expect(page()).toContain('앱의 학생 정보와 견주지 못했습니다');
    expect(page()).not.toContain('모두 맞습니다');
    act(() => root.unmount());
    document.body.innerHTML = '';
    mockBox.file = file(putStudents(emptyDraft(2027, 1), demoRows(60, 10, 0), ['평균', '국어']));
    await show(pupils());
    expect(page()).toContain('60명은 엑셀에 반 번호가 없습니다');
    expect(page()).not.toMatch(/견주지|모두 맞습니다|다른 점이/);
    // 반 번호가 없는 신입생은 짐작하지 않고 담당자가 골라 보낸다
    await act(async () => (document.querySelector('input[aria-label="모두 고르기"]') as HTMLInputElement).click());
    await press('일반반으로');
    expect(page()).not.toContain('아직 일반반도');
  });
  it('이미 넣은 학생이 있으면 바꿀지 더할지 묻고, 그만두면 그대로다', async () => {
    mockBox.file = file(putStudents(emptyDraft(2027, 2), demoRows(), ['평균', '국어']));
    await show(pupils());
    const more = demoCsv([{ id: '11099', name: '새별하늘', sc: { 평균: 71.5, 국어: 80 } }]);
    await upload(more);
    await press('더하기');
    await wait(1700);
    expect(draft().list.length).toBe(263);
    await upload(more);
    await press('새 엑셀로 바꾸기');
    await wait(1700);
    expect(draft().list.length).toBe(1);
  });
});

describe('분리·같은 반 배정, AI로 채우기', () => {
  it('이름을 눌러 넣고, AI에는 번호로 바꾼 글만 가고, 체크한 것만 들어간다', async () => {
    let d = putStudents(emptyDraft(2027, 2), demoRows(), ['평균', '국어'], '지어낸 성적.csv');
    d = setFrom(setFrom(d, 'g', { from: 1, to: 8 }), 's', { from: 9, to: 10 });
    mockBox.file = file(d);
    await show(pupils());
    const [a, b, c, e] = sideOf(d, 'g');
    await press(/^\d?✓?분리·같은 반 배정$/);
    await press('＋ 학생 고르기');
    // 고른 학생이 나올 자리는 처음부터 있다(누를 때 목록이 밀리지 않게)
    expect(page()).toContain('고른 학생이 여기에 나옵니다.');
    await press(`${a.name}${a.id}`);
    expect(page()).not.toContain('고른 학생이 여기에 나옵니다.');
    expect(buttons('넣기')[0].disabled).toBe(true);
    await press(`${b.name}${b.id}`);
    await press('넣기');
    expect(page()).toContain('1묶음');
    await press('코파일럿이나 클로드 쓰기');
    await type(document.querySelector('textarea') as HTMLTextAreaElement, `${c.name}랑 ${e.name}는 작년에 크게 싸워서 꼭 떼어 주세요.`);
    await press('✨ 확인했으니 보내기');
    await until(() => page().indexOf('정리한 것입니다') >= 0);
    expect(mockBox.asks.length).toBe(1);
    for (const x of [c.name, e.name, c.name.slice(1), c.id!]) expect(mockBox.asks[0].split('[글]')[1]).not.toContain(x);
    // 평소 말로 적은 까닭은 그대로 간다(사용자 요청 2026-12-28)
    expect(mockBox.asks[0]).toContain('학생1랑 학생2는 작년에 크게 싸워서 꼭 떼어 주세요.');
    await press('체크한 1묶음 넣기');
    await wait(1700);
    expect(draft().groups[1]).toEqual([[a.k, b.k], [c.k, e.k]].map((g) => expect.arrayContaining(g)));
    // 적은 글은 저장하지 않는다
    expect(JSON.stringify(mockBox.file)).not.toContain('싸워');
  });
  it('AI가 멈추면 까닭을 알리고 적은 글이 남는다', async () => {
    mockBox.file = file(demoDraft());
    await show(pupils(), async () => Promise.reject(new Error('x')));
    await press(/^\d?✓?분리·같은 반 배정$/);
    await press('코파일럿이나 클로드 쓰기');
    const [a, b] = sideOf(draft(), 'g');
    await type(document.querySelector('textarea') as HTMLTextAreaElement, `${a.name} ${b.name} 떼기`);
    await press('✨ 확인했으니 보내기');
    expect(page()).toContain('적은 글은 그대로 있습니다');
    expect((document.querySelector('textarea') as HTMLTextAreaElement).value).toContain(a.name);
  });
});

describe('자동으로 나누기, 고치기, 저장, 엑셀', () => {
  it('처음부터 끝까지: 셋을 견주고, 맞바꾸고, 저장하고, 다시 열고, 엑셀로 받고, 다 끝나면 지운다', async () => {
    mockBox.file = file(demoDraft());
    await show(pupils());
    await solve();
    expect(page()).toContain('✓ 모두 지킴');
    expect(page()).not.toContain('못 지킴');
    expect(buttons(/^✓ 이 결과로 하기$/).length).toBe(1);
    await press('이 결과로 하기', 0);
    await press('물어보기');
    await press('코파일럿에게 물어보기');
    await until(() => page().indexOf('평균 차이가 가장 작습니다') >= 0);
    for (const s of draft().list) expect(mockBox.asks[0]).not.toContain(s.name);
    await press('고른 결과 자세히 보기');
    expect(page()).toContain('반마다 성적이 얼마나 고른가요?');
    await press('다음: 고치고 받기 →');
    await wait(1700);
    // 학생을 고르고 옮길 수 있는 반의 머리를 누르면 바꾸기 좋은 학생을 찾아 준다
    const d = draft();
    const s = sideOf(d, 'g').filter((x) => d.groups[1].concat(d.groups[2], d.groups[3]).every((g) => g.indexOf(x.k) < 0))[0];
    await act(async () => (Array.from(document.querySelectorAll('li button')).filter((x) => (x.textContent || '').indexOf(s.name) === 0)[0] as HTMLButtonElement).click());
    await press(/옮길 수 있음$/);
    expect(page()).toContain('서로 바꾸기');
    await press('바꾸기');
    await wait(1700);
    expect(draft().at![s.k]).not.toBe(d.at![s.k]);
    expect(draft().edited).toBe(1);
    expect(broken(draft(), draft().at!)).toEqual([]);
    await press('↩ 방금 고친 것 되돌리기');
    await wait(1700);
    expect(draft().at).toEqual(d.at);
    await press('💾 저장하기');
    expect(page()).toContain('저장했습니다');
    expect(mockBox.file!.saved.length).toBe(1);
    await press('📊 나눠 줄 명단 받기');
    expect(mockBox.books.length).toBe(1);
    expect(mockBox.books[0][1]).toEqual({ scores: false, full: false });
    await press('🔒 담당자용 받기');
    expect(mockBox.books[1][1]).toEqual({ scores: false, full: true });
    await press('확정');
    await press('열어서 고치기');
    expect(page()).toContain('옮길 학생을 누르세요');
    await press(/^💾 저장한 반 배정/);
    await press('🗑️ 다 끝났으면 성적과 분리 목록 지우기');
    await press('지우기', buttons('지우기').length - 1);
    await until(() => mockBox.wiped === 1);
    const left = JSON.stringify(mockBox.file);
    expect(left).not.toContain('평균');
    expect(mockBox.file!.saved[0].draft.groups).toEqual({ 1: [], 2: [], 3: [] });
    expect(mockBox.file!.saved[0].draft.care).toEqual([]);
    // 지운 것은 나눠 줄 명단만 받을 수 있다
    await press('📊 엑셀');
    expect(buttons('🔒 담당자용 받기')[0].disabled).toBe(true);
    expect(buttons('📊 나눠 줄 명단 받기')[0].disabled).toBe(false);
    // 사용 기록에는 무엇을 했는지와 몇 명인지만
    for (const c of (audit as jest.Mock).mock.calls) for (const x of d.list) expect(JSON.stringify(c)).not.toContain(x.name);
  });
  it('말로 고치기: 번호로 보내고 자동 계산이 정한 상대와 바꾼다', async () => {
    mockBox.file = file(demoDraft());
    await show(pupils());
    await solve();
    await press('다음: 고치고 받기 →');
    await wait(1700);
    const d = draft();
    const s = sideOf(d, 'g').filter((x) => d.groups[1].concat(d.groups[2], d.groups[3]).every((g) => g.indexOf(x.k) < 0) && d.care.indexOf(x.k) < 0)[0];
    await type(document.querySelector('textarea[aria-label="고치고 싶은 것"]') as HTMLTextAreaElement, `${s.name} 학생은 ${d.at![s.k]}반 말고 다른 반으로 옮겨 주세요`);
    await press('✨ 확인했으니 보내기');
    await until(() => page().indexOf('이렇게 바꿉니다') >= 0);
    expect(mockBox.asks[0]).not.toContain(s.name);
    expect(mockBox.asks[0]).toContain('다른 반으로 옮겨 주세요');
    await press('바꾸기');
    await wait(1700);
    expect(draft().at![s.k]).not.toBe(d.at![s.k]);
    expect(broken(draft(), draft().at!)).toEqual([]);
  });
  it('말로 고치기: 어떻게 할지 적은 말이 없으면 보기를 보여 주고 못 보내게 하고, 이름으로 보여 가린 말은 눌러야 간다', async () => {
    mockBox.file = file(demoDraft());
    await show(pupils());
    await solve();
    await press('다음: 고치고 받기 →');
    const s = sideOf(demoDraft(), 'g')[0];
    const write = (t: string): Promise<void> => type(document.querySelector('textarea[aria-label="고치고 싶은 것"]') as HTMLTextAreaElement, t);
    const send = (): HTMLButtonElement => buttons('✨ 확인했으니 보내기')[0] as HTMLButtonElement;
    await write(s.name);
    expect(page()).toContain('어떻게 할지 적은 말이 없습니다');
    expect(page()).toContain('○○○을 3반으로 옮겨 줘');
    expect(send().disabled).toBe(true);
    await write(`${s.name}은 1반 안될거 같아 다른 반으로`);
    expect(page()).not.toContain('줄 그은 말은 AI에');
    expect(send().disabled).toBe(false);
    await write(`${s.name}은 홍길동이랑 다른 반으로`);
    expect(page()).toContain('줄 그은 말은 AI에 보내지 않습니다.');
    const odd = buttons('홍길동이랑')[0];
    expect(odd.getAttribute('aria-pressed')).toBe('true');
    await press('홍길동이랑');
    expect(buttons('홍길동이랑')[0].getAttribute('aria-pressed')).toBe('false');
    expect(page()).not.toContain('줄 그은 말은 AI에');
  });
  it('1순위를 지킬 수 없으면 나누지 않고 누구 때문인지와 고치는 길을 보여 준다', async () => {
    const d = demoDraft();
    const s = sideOf(d, 's');
    mockBox.file = file(addGroup(addGroup(d, 1, s.slice(0, 3).map((x) => x.k)), 3, [s[0].k, s[1].k]));
    await show(pupils());
    await press(/^\d?✓?자동으로 나누기$/);
    await press(/^자동으로 나누기$/);
    expect(page()).toContain('1순위를 모두 지킬 수 없어 나누지 않았습니다');
    expect(page()).toContain(s[0].name);
    await press('분리만 남기기');
    // 1순위끼리 얽힌 것만 남으면 가장 적게 어기는 안이 이어서 뜬다. 직접 고치러 갈 수도 있다
    await until(() => page().indexOf('1순위를 모두 지킬 수는 없습니다') >= 0);
    await press('1순위 직접 고치기');
    expect(page()).toContain('반드시 분리');
    expect(draft().at).toBeUndefined();
  });
  it('나눈 뒤 학생이나 떼기를 고치면 다시 나누라고 한다', async () => {
    mockBox.file = file(demoDraft());
    await show(pupils());
    await solve();
    await press(/^\d?✓?분리·같은 반 배정$/);
    await act(async () => (document.querySelector('button[aria-label$="묶음 지우기"]') as HTMLButtonElement).click());
    await press(/^\d?✓?자동으로 나누기$/);
    expect(page()).toContain('다시 나눠 주세요');
  });
  it('학년을 바꾸면 하던 것을 저장할지 묻는다', async () => {
    mockBox.file = file(demoDraft());
    await show(pupils());
    await press('새 3학년 (지금 2학년)');
    await press('저장해 두고 계속');
    await wait(1700);
    expect(draft().grade).toBe(3);
    expect(draft().list).toEqual([]);
    expect(mockBox.file!.saved.length).toBe(1);
  });
  it('저장한 것을 열어 고치다 학년을 바꾸면 저장한 것은 그대로 두고 따로 남긴다', async () => {
    mockBox.file = file(demoDraft());
    await show(pupils());
    await solve();
    await press('다음: 고치고 받기 →');
    await press('💾 저장하기');
    await press('확정');
    expect(mockBox.file!.saved.length).toBe(1);
    await wait(1700);
    expect(mockBox.file!.saved[0].fixed).toBe(true);
    const was = JSON.stringify(mockBox.file!.saved[0].draft);
    await press('열어서 고치기');
    await press(/^\d?✓?학생과 성적$/);
    await pick('일반반 새 반 끝 반', 7);
    await press('새 3학년 (지금 2학년)');
    await press('저장해 두고 계속');
    await wait(1700);
    expect(mockBox.file!.saved.length).toBe(2);
    expect(JSON.stringify(mockBox.file!.saved.filter((x) => x.fixed)[0].draft)).toBe(was);
    expect(draft().grade).toBe(3);
  });
  it('지우는 동안에는 아무것도 누를 수 없고 성적이 다시 저장되지 않는다', async () => {
    mockBox.file = file(demoDraft());
    await show(pupils());
    await solve();
    await press('다음: 고치고 받기 →');
    await press('💾 저장하기');
    await wait(100);
    let free: () => void = () => undefined;
    mockBox.hold = new Promise<void>((resolve) => (free = resolve));
    await press('🗑️ 다 끝났으면 성적과 분리 목록 지우기');
    await press('지우기', buttons('지우기').length - 1);
    const before = JSON.stringify(mockBox.file);
    expect(buttons('확정')[0].matches(':disabled')).toBe(true);
    expect(buttons('← 하던 화면으로')[0].matches(':disabled')).toBe(true);
    await wait(1700);
    expect(JSON.stringify(mockBox.file)).toBe(before);
    free();
    await until(() => mockBox.wiped === 1);
    await wait(1700);
    expect(JSON.stringify(mockBox.file)).not.toContain('평균');
  });
  it('저장이 안 된 채 나갔다 오면 그때 것으로 이어서 할지 묻고, 다시 저장되면 알림이 사라진다', async () => {
    mockBox.file = file(demoDraft());
    await show(pupils());
    setDown(true);
    await pick('일반반 새 반 끝 반', 7);
    act(() => root.unmount());
    document.body.innerHTML = '';
    await show(pupils());
    // 알림 글은 조금 뒤에 그려진다
    await until(() => page().indexOf('지난번에 나가면서 저장하지 못한 것이 있습니다') >= 0);
    // 아무것도 안 누르고 나갔다 와도 남아 있다. 그 사이 다른 창에서 저장한 것은 지킨다
    act(() => root.unmount());
    document.body.innerHTML = '';
    mockBox.file = { ...mockBox.file!, saved: [{ id: 'other', name: '다른 창', at: '', draft: mockBox.file!.now }] };
    await show(pupils());
    await until(() => page().indexOf('지난번에 나가면서 저장하지 못한 것이 있습니다') >= 0);
    await press('그때 것으로 이어서 하기');
    await press('저장하지 않고 계속');
    await until(() => page().indexOf('저장하지 못했습니다') >= 0);
    setDown(false);
    await press('다시 저장');
    expect(page()).not.toContain('저장하지 못했습니다');
    expect(draft().range.g).toEqual({ from: 1, to: 7 });
    expect(mockBox.file!.saved.map((x) => x.id)).toEqual(['other']);
  });
  it('AI에 묻다가 다른 단계로 가면 묻던 것이 멈추고, 오류도 다른 화면에 남지 않는다', async () => {
    mockBox.file = file(demoDraft());
    let fail: (e: Error) => void = () => undefined;
    await show(pupils(), () => new Promise((_resolve, reject) => (fail = reject)));
    const [a, b] = sideOf(draft(), 'g');
    await press(/^\d?✓?분리·같은 반 배정$/);
    await press('코파일럿이나 클로드 쓰기');
    await type(document.querySelector('textarea') as HTMLTextAreaElement, `${a.name}이랑 ${b.name} 떼기`);
    await press('✨ 확인했으니 보내기');
    expect(page()).toContain('정리하는 중');
    await press(/^\d?✓?학생과 성적$/);
    await act(async () => fail(new Error('x')));
    await press(/^\d?✓?분리·같은 반 배정$/);
    await press('코파일럿이나 클로드 쓰기');
    expect(page()).not.toContain('정리하는 중');
    expect(page()).not.toContain('답하지 못했습니다');
  });
  it('AI가 정리한 것 가운데 뺀 말이 있던 문장은 체크를 꺼 두고 다시 보게 한다', async () => {
    mockBox.file = file(demoDraft());
    await show(pupils());
    const [a, b] = sideOf(draft(), 'g');
    await press(/^\d?✓?분리·같은 반 배정$/);
    await press('코파일럿이나 클로드 쓰기');
    await type(document.querySelector('textarea') as HTMLTextAreaElement, `${a.name}이랑 ${b.name}, 홍길동이랑 분리`);
    expect(page()).toContain('줄 그은 말은 AI에 보내지 않습니다. 밑에 점선이 있는 말은 이름으로 보여 가린 것이니');
    await press('✨ 확인했으니 보내기');
    await until(() => page().indexOf('보내지 않은 말이 있는 문장입니다') >= 0);
    expect(buttons('체크한 0묶음 넣기')[0].disabled).toBe(true);
  });
  it('저장하지 못한 것이 있어도 지우면 성적이 되살아나지 않는다', async () => {
    mockBox.file = file(demoDraft());
    await show(pupils());
    setDown(true);
    await pick('일반반 새 반 끝 반', 7);
    act(() => root.unmount());
    document.body.innerHTML = '';
    setDown(false);
    await show(pupils());
    await solve();
    await press('다음: 고치고 받기 →');
    await press('💾 저장하기');
    await press('🗑️ 다 끝났으면 성적과 분리 목록 지우기');
    await press('지우기', buttons('지우기').length - 1);
    await until(() => mockBox.wiped === 1);
    expect(buttons('그때 것으로 이어서 하기').length).toBe(0);
  });
  it('점수 칸을 바꾸면 앞 칸에 적은 점수가 새 칸을 덮지 않고, 엑셀을 바꾸다 빠진 쌍을 알려 준다', async () => {
    let d = putStudents(emptyDraft(2027, 2), [{ id: '10101', name: '가온별', sc: { 수학: 55 } }, { id: '10102', name: '나래별', sc: { 국어: 70, 수학: 60 } }], ['국어', '수학']);
    d = addGroup({ ...setFrom(d, 'g', { from: 1, to: 2 }), col: '국어' }, 1, d.list.map((x) => x.k));
    mockBox.file = file(d);
    await show(pupils());
    await press('점수 적어 넣기');
    const box = (): HTMLInputElement => document.querySelector('input[aria-label^="가온별"]:not([type="checkbox"])') as HTMLInputElement;
    await type(box(), '80');
    await act(async () => void box().dispatchEvent(new FocusEvent('focusout', { bubbles: true })));
    await wait(1700);
    expect(draft().list[0].sc).toEqual({ 국어: 80, 수학: 55 });
    const col = Array.from(document.querySelectorAll('select')).filter((x) => x.value === '국어')[0];
    await act(async () => {
      Object.getOwnPropertyDescriptor(HTMLSelectElement.prototype, 'value')!.set!.call(col, '수학');
      col.dispatchEvent(new Event('change', { bubbles: true }));
    });
    expect(box()).toBeNull();
    await upload(demoCsv([{ id: '10101', name: '가온벌', sc: { 평균: 55, 국어: 80 } }, { id: '10102', name: '나래별', sc: { 평균: 60, 국어: 70 } }]));
    await press('새 엑셀로 바꾸기');
    expect(page()).toContain('다음이 빠졌습니다');
    expect(page()).toContain('1순위 가온별, 나래별');
  });
  it('저장하지 못한 확정도 이어서 하면 돌아오고, 그 사이 다른 창에서 고친 것은 지킨다', async () => {
    const one = { id: 'a', name: '하나', at: '', draft: demoDraft(80) };
    const two = { id: 'b', name: '둘', at: '', draft: { ...demoDraft(80), grade: 3 as const } };
    mockBox.file = { ...file(emptyDraft(2027, 2)), saved: [one, two].map((x) => ({ ...x, fixed: true })) };
    await show(pupils());
    await press(/^💾 저장한 반 배정/);
    setDown(true);
    await press('확정 풀기', 1);
    await press('확정 풀기', 0);
    act(() => root.unmount());
    document.body.innerHTML = '';
    setDown(false);
    mockBox.file = { ...mockBox.file!, saved: mockBox.file!.saved.map((x) => (x.id === 'a' ? { ...x, name: '다른 창에서 바꾼 이름' } : x)) };
    await show(pupils());
    await until(() => buttons('그때 것으로 이어서 하기').length > 0);
    await press('그때 것으로 이어서 하기');
    await wait(1700);
    expect(mockBox.file!.saved.map((x) => [x.name, !!x.fixed])).toEqual([['다른 창에서 바꾼 이름', true], ['둘', false]]);
  });
  it('이어서 할 때 저장한 것이 20개를 넘으면 지우지 않고 멈추며, 다시 불러오면 적던 점수 칸도 비운다', async () => {
    const one = (i: number): ICaFile['saved'][0] => ({ id: `s${i}`, name: `저장 ${i}`, at: '', draft: demoDraft(80) });
    const many = Array.from({ length: 19 }, (_, i) => one(i));
    const base = demoDraft(80);
    const cell = (): HTMLInputElement => document.querySelector('input[inputmode="decimal"]') as HTMLInputElement;
    mockBox.file = { ...file({ ...base, list: base.list.map((x, i) => (i ? x : { ...x, sc: {} })) }), saved: many };
    await show(pupils());
    setDown(true);
    await press('점수 적어 넣기');
    await type(cell(), '88');
    await act(async () => cell().dispatchEvent(new FocusEvent('focusout', { bubbles: true })));
    await wait(1700);
    act(() => root.unmount());
    document.body.innerHTML = '';
    setDown(false);
    mockBox.file = { ...mockBox.file!, saved: many.concat([one(30), one(31)]).slice(-20) };
    await show(pupils());
    await until(() => buttons('그때 것으로 이어서 하기').length > 0);
    await press('점수 적어 넣기');
    expect(cell().value).toBe('');
    await press('그때 것으로 이어서 하기');
    await wait(1700);
    expect(mockBox.file!.saved.length).toBe(20);
  });
  it('저장하지 못한 채 여러 번 나가도 앞의 것이 남는다', async () => {
    mockBox.file = file(demoDraft(80));
    // 앞 시험이 남긴 것은 버리고 시작한다
    await show(pupils());
    if (buttons('버리기').length) await press('버리기');
    act(() => root.unmount());
    document.body.innerHTML = '';
    const range = (): unknown => mockBox.file!.now.range.g;
    const was = JSON.stringify(range());
    for (const [side, to] of [['일반반', 7], ['과중반', 11], ['과중반', 12]] as [string, number][]) {
      setDown(false);
      await show(pupils());
      setDown(true);
      await pick(`${side} 새 반 끝 반`, to);
      act(() => root.unmount());
      document.body.innerHTML = '';
      await wait(100);
    }
    setDown(false);
    await show(pupils());
    await press('그때 것으로 이어서 하기');
    if (buttons('저장하지 않고 계속').length) await press('저장하지 않고 계속');
    await wait(1700);
    expect(JSON.stringify(range())).toBe(was);
    expect(mockBox.file!.now.range.s!.to).toBe(12);
    expect(mockBox.file!.saved.map((x) => [x.name, x.draft.range.g!.to, x.draft.range.s!.to])).toEqual([['지난번에 저장하지 못한 것', 8, 11], ['지난번에 저장하지 못한 것', 7, 10]]);
  });
});

describe('이름이 같은 학생', () => {
  const twinRows = (): ReturnType<typeof demoRows> => {
    const rows = demoRows();
    const g = rows.filter((r) => Number(r.id!.slice(1, 3)) < 9);
    [g[4], g[97]].forEach((r) => (r.name = '문하늘'));
    [g[33], g[88], g[171]].forEach((r) => (r.name = '문가온'));
    return rows;
  };
  const twinDraft = (): ICaDraft => {
    const names: { [id: string]: string } = {};
    twinRows().forEach((r) => (names[r.id!] = r.name));
    const d = demoDraft();
    return { ...d, list: d.list.map((s) => ({ ...s, name: names[s.id!] })) };
  };
  const cell = (t: RegExp): HTMLButtonElement[] => Array.from(document.querySelectorAll('li button')).filter((b) => t.test(b.textContent || '')) as HTMLButtonElement[];

  it('엑셀을 넣으면 누구인지 알리고, 분리 칸에 저절로 들어가며, 나눈 결과에 모두 다른 반이라고 나온다', async () => {
    await show(pupils(twinRows()));
    await press('새 2학년 (지금 1학년)');
    await upload(demoCsv(twinRows()));
    expect(page()).not.toContain('문하늘 2명');
    await ranges();
    expect(page()).toContain('이름이 같은 학생은 저절로 서로 다른 반에 넣습니다: 문하늘 2명(일반반), 문가온 3명(일반반)');
    expect(page()).not.toContain('두 번 넣은 것이 아닌지');
    await press(/^\d?✓?분리·같은 반 배정$/);
    const auto = document.querySelector('[aria-label="이름이 같은 학생"]') as HTMLElement;
    expect(auto.closest('section')!.getAttribute('aria-label')).toBe('반드시 분리');
    expect(auto.textContent).toContain('자동이름이 같은 학생2묶음');
    expect(auto.textContent).toMatch(/문하늘\(\d{5}\)↔문하늘\(\d{5}\)/);
    // 지우거나 고치는 단추는 없다
    expect(auto.querySelectorAll('button').length).toBe(0);
    await solve();
    expect(page().split('✓ 모두 다른 반').length).toBe(4);
    expect(page()).not.toMatch(/떼기|떼어|함께 두기/);
  });
  it('손으로 옮겨 같은 반이 되면 바꾸기가 눌리지 않고 까닭이 나오며, 다른 반으로는 옮겨진다', async () => {
    mockBox.file = file(twinDraft());
    await show(pupils(twinRows()));
    await solve();
    await press('다음: 고치고 받기 →');
    const at = (): { [k: string]: number } => draft().at!;
    const now = (k: string): string => draft().list.filter((x) => x.k === k)[0].id!;
    await act(async () => cell(/^문하늘/)[0].click());
    const mate = cell(/^문하늘/).filter((b) => b.getAttribute('aria-pressed') !== 'true')[0];
    const box = mate.closest('ul')!.parentElement!;
    expect(box.textContent).toContain('못 옮김: 이름이 같음');
    const other = cell(/.*/).filter((b) => box.contains(b) && !/문하늘|문가온|순위/.test(b.textContent || ''))[0];
    await act(async () => other.click());
    expect(page()).toMatch(/바꿀 수 없습니다\. 이름이 같은 문하늘\(\d{5}\), 문하늘\(\d{5}\) 학생이 같은 반이 됩니다/);
    expect(page()).not.toContain('1순위는 그대로 지킵니다');
    expect(buttons('바꾸기')[0].disabled).toBe(true);
    await press(/만 옮기기$/);
    expect(buttons('옮기기')[0].disabled).toBe(true);
    await press('취소');
    // 이름이 같은 그 학생과 자리를 맞바꾸는 것은 된다
    const again = cell(/^문하늘/).filter((b) => b.getAttribute('aria-pressed') !== 'true')[0];
    const two = twinDraft().list.filter((x) => x.name === '문하늘').map((x) => x.k);
    await wait(1700);
    const was = two.map((k) => at()[k]);
    await act(async () => again.click());
    expect(buttons('바꾸기')[0].disabled).toBe(false);
    await press('바꾸기');
    await wait(1700);
    expect(two.map((k) => at()[k])).toEqual(was.slice().reverse());
    // 이름이 같은 학생이 없는 반으로는 옮겨진다
    await act(async () => cell(/^문하늘/)[0].click());
    const me = cell(/^문하늘/).filter((b) => b.getAttribute('aria-pressed') === 'true')[0];
    const free = Array.from(document.querySelectorAll('button')).filter((b) => /^\d+반 .*옮길 수 있음$/.test((b.textContent || '').trim()))[0];
    const goal = Number(/^(\d+)반/.exec(free.textContent!.trim())![1]);
    const mine = two.filter((k) => me.textContent!.indexOf(now(k)) >= 0)[0];
    await act(async () => free.click());
    expect(buttons('바꾸기')[0].disabled).toBe(false);
    await press('바꾸기');
    await wait(1700);
    expect(at()[mine]).toBe(goal);
  });
  it('반 수보다 많거나 같은 반에 두기로 한 이름은 화면마다 그렇게 알린다', async () => {
    const d = twinDraft();
    const s = d.list.filter((x) => x.side === 's').slice(0, 3).map((x) => x.k);
    const pair = d.list.filter((x) => x.name === '문하늘').map((x) => x.k);
    const many = { ...d, list: d.list.map((x) => (s.indexOf(x.k) >= 0 ? { ...x, name: '문슬기' } : x)) };
    mockBox.file = file(addGroup(many, 3, pair));
    await show(pupils(twinRows()));
    expect(page()).toContain('서로 다른 반에 넣습니다: 문가온 3명(일반반), 문슬기 3명(과중반). 이 가운데 문슬기 3명(과중반)은 반 수보다 많아');
    await press(/^\d?✓?분리·같은 반 배정$/);
    const auto = (document.querySelector('[aria-label="이름이 같은 학생"]') as HTMLElement).textContent!;
    expect(auto).toContain('과중반은 2개 반인데 문슬기 학생이 3명이라');
    expect(auto).toMatch(/문하늘\(\d{5}\)\+문하늘/);
    expect(auto).toMatch(/문하늘\(\d{5}\), 문하늘\(\d{5}\) 학생은 같은 반에 두기로 하셔서 나누지 않습니다/);
    await solve();
    await press('다음: 고치고 받기 →');
    expect(page()).toContain('이름이 같은 학생이 반 수보다 많아 되도록 흩어 넣은 것입니다');
    expect(buttons('💾 저장하기')[0].disabled).toBe(false);
  });
  it('이름을 나누지 않던 때의 결과를 열면 알리기만 하고 저장은 막지 않는다', async () => {
    const d = twinDraft();
    mockBox.file = file(d);
    await show(pupils(twinRows()));
    await solve();
    await press('다음: 고치고 받기 →');
    await wait(1700);
    const now = draft();
    const [a, b] = now.list.filter((x) => x.name === '문하늘').map((x) => x.k);
    const c = now.list.filter((x) => now.at![x.k] === now.at![a] && x.k !== a && !pairsOf([1, 2, 3].reduce((l: string[][], r) => l.concat(now.groups[r as 1]), [])).some((p) => p.indexOf(x.k) >= 0) && x.name !== '문가온')[0].k;
    act(() => root.unmount());
    document.body.innerHTML = '';
    mockBox.file = file({ ...now, at: { ...now.at!, [b]: now.at![a], [c]: now.at![b] } });
    await show(pupils(twinRows()));
    await press(/^\d?✓?고치고 받기$/);
    expect(page()).toContain('이름이 같은 학생이 같은 반에 있습니다');
    expect(buttons('💾 저장하기')[0].disabled).toBe(false);
  });
});

describe('1순위를 모두 지킬 수 없을 때', () => {
  /** 과중반 두 반에 서로 1순위인 학생 셋 */
  const tight = (): { d: ICaDraft; ks: string[]; names: string[] } => {
    const d = demoDraft();
    const used = d.groups[1].concat(d.groups[2], d.groups[3]).reduce((l: string[], g) => l.concat(g), []);
    const three = sideOf(d, 's').filter((s) => used.indexOf(s.k) < 0).slice(0, 3);
    return { d: addGroup(d, 1, three.map((s) => s.k)), ks: three.map((s) => s.k), names: three.map((s) => s.name) };
  };
  const hunt = async (): Promise<void> => {
    await press(/^\d?✓?자동으로 나누기$/);
    await press(/^(자동으로|다시) 나누기$/, buttons(/^(자동으로|다시) 나누기$/).length - 1);
    await until(() => page().indexOf('1순위를 가장 적게 어기는 안입니다') >= 0);
  };
  const radios = (): HTMLInputElement[] => Array.from(document.querySelectorAll('input[name="ca-least"]'));
  it('안을 보여 줄 뿐 고르기 전에는 저장도 엑셀도 없고, 고르면 그 쌍만 예외로 두고 나눈다', async () => {
    const { d, ks } = tight();
    mockBox.file = file(d);
    await show(pupils());
    await hunt();
    expect(radios().length).toBe(3);
    expect(radios().some((r) => r.checked)).toBe(false);
    expect(buttons('고른 안으로 나누기')[0].disabled).toBe(true);
    await wait(1700);
    expect(draft().at).toBeUndefined();
    expect(draft().skip).toBeUndefined();
    expect(JSON.stringify(mockBox.file)).not.toContain('"plans"');
    // 닫으면 아무것도 안 바뀐다
    await press('닫기');
    expect(draft().at).toBeUndefined();
    expect(buttons('다음: 고치고 받기 →').length).toBe(0);
    await hunt();
    await act(async () => radios()[1].click());
    await press('고른 안으로 나누기');
    expect(page()).toContain('1순위 예외로 고르신 쌍');
    expect(page()).toContain('✓ 예외 1쌍 말고 지킴');
    await press('고른 결과 자세히 보기');
    expect(Array.from(document.querySelectorAll('h3')).map((h) => h.textContent)).not.toContain('모두 지켰습니다');
    await press(/^\d?✓?분리·같은 반 배정$/);
    await press(/^\d?✓?자동으로 나누기$/);
    expect(page()).not.toContain('못 지킴');
    await wait(1700);
    const now = draft();
    expect(now.skip!.length).toBe(1);
    now.skip![0].forEach((k) => expect(ks).toContain(k));
    expect(broken(now, now.at!)).toEqual([]);
    expect(broken({ ...now, skip: undefined }, now.at!).length).toBe(1);
    // 다시 나누기도 같은 예외로 바로 된다
    await press('🔄 모두 다시 나누기');
    await until(() => page().indexOf('나누는 중입니다') < 0 && page().indexOf('세 가지 방법으로 나눠 봤습니다') >= 0);
    await press('다음: 고치고 받기 →');
    expect(page()).toContain('1순위 예외로 고르신 학생이 같은 반에 있습니다');
    await press('💾 저장하기');
    expect(mockBox.file!.saved[0].draft.skip).toEqual(now.skip);
    // 2단계에서 예외를 풀면 다시 나눠야 하고, 나누면 다시 고르게 한다
    await press(/^\d?✓?분리·같은 반 배정$/);
    await act(async () => (document.querySelector('button[aria-label$="예외 풀기"]') as HTMLButtonElement).click());
    await wait(1700);
    expect(draft().skip || []).toEqual([]);
    await hunt();
    for (const c of (audit as jest.Mock).mock.calls) for (const x of d.list) expect(JSON.stringify(c)).not.toContain(x.name);
  });
  it('이 둘은 안 된다고 하면 다른 안만 남고, 모두 안 된다고 하면 방법이 없다고 알린다', async () => {
    const { d } = tight();
    mockBox.file = file(d);
    await show(pupils());
    await hunt();
    const no = (): HTMLButtonElement[] => buttons('이 둘은 안 돼요');
    await press('이 둘은 안 돼요');
    await until(() => radios().length === 2 && !no()[0].disabled);
    expect(page()).toContain('안 됨:');
    await press('이 둘은 안 돼요');
    await until(() => radios().length === 1 && !no()[0].disabled);
    await press('이 둘은 안 돼요');
    await until(() => page().indexOf('나눌 방법이 없습니다') >= 0);
    // 안 된다고 한 쌍을 다시 내놓지 않고, 초점이 창 안에 남아 Esc가 이어진다
    expect(radios().length).toBe(0);
    expect(document.querySelector('[role="dialog"]')!.contains(document.activeElement)).toBe(true);
    await act(async () => (document.querySelector('button[aria-label$=" 지우기"][aria-label^="안 됨"]') as HTMLButtonElement).click());
    await until(() => page().indexOf('방법이 없습니다') < 0);
  });
});

describe('새 3학년 직업반', () => {
  const three = (): ReturnType<typeof demoRows> => demoRows(262, 10, 2);
  const list = (rows: { id?: string; name: string }[]): string => ['학번,이름'].concat(rows.map((r) => `${r.id || ''},${r.name}`)).join('\n');
  const put = (t: string): Promise<void> => upload(t, '직업반 명단.csv', 'input[aria-label="직업반 명단 엑셀"]');
  const jobs = three().filter((_, i) => i % 23 === 0);
  it('명단을 올리면 11반으로 따로 가고, 견주기에서 빠지고, 엑셀과 저장까지 이어진다', async () => {
    await show(pupils(three()));
    await press('새 3학년 (지금 2학년)');
    await upload(demoCsv(three()));
    await ranges();
    await put(list(jobs));
    expect(page()).toContain(`명단에서 읽은 ${jobs.length}명을 모두 직업반에 넣었습니다`);
    await wait(1700);
    expect(sideOf(draft(), 'j').length).toBe(jobs.length);
    expect(draft().range.j).toEqual({ from: 11, to: 11 });
    await solve();
    expect(page()).toContain(`${jobs.length}명은 새 11반에 따로 넣었습니다`);
    expect(page()).not.toContain('직업반 평균 차이');
    await press('다음: 고치고 받기 →');
    // 직업반 탭은 옮길 곳이 없다고 알린다
    await press(/^직업반/);
    expect(page()).toContain('직업반은 한 반이라 옮길 곳이 없습니다');
    await press('💾 저장하기');
    const { at, list: l } = mockBox.file!.saved[0].draft;
    l.forEach((s) => expect(at![s.k] === 11).toBe(s.side === 'j'));
    await press('📊 나눠 줄 명단 받기');
    expect(mockBox.books.length).toBe(1);
  });
  it('명단이 성적 엑셀과 다르면 한 명씩 정하게 하고, 없애면 원래대로 돌아간다', async () => {
    await show(pupils(three()));
    await press('새 3학년 (지금 2학년)');
    await upload(demoCsv(three()));
    await ranges();
    const [a, b] = three();
    await put(list([{ id: a.id, name: '남다름' }, { id: '20999', name: '없는이' }, b]));
    expect(page()).toContain('2명은 아직 직업반에 넣지 않았습니다');
    expect(page()).toContain('학번은 같은데 이름이 다릅니다');
    await press(/학생입니다$/);
    await press('점수 없이 직업반에 넣기');
    expect(page()).toContain('명단에서 읽은 3명을 모두 직업반에 넣었습니다');
    await wait(1700);
    expect(sideOf(draft(), 'j').length).toBe(3);
    await press('직업반 없애기');
    await press('없애기', buttons('없애기').length - 1);
    await wait(1700);
    expect(draft().job).toBeUndefined();
    expect(sideOf(draft(), 'j')).toEqual([]);
  });
  it('성적 엑셀을 직업반 칸에 잘못 넣으면 먼저 묻고, 그만두면 그대로다', async () => {
    await show(pupils(three()));
    await press('새 3학년 (지금 2학년)');
    await upload(demoCsv(three()));
    await ranges();
    await put(demoCsv(three()));
    expect(page()).toContain('직업반 명단이 맞나요?');
    await press('취소');
    await wait(1700);
    expect(draft().job).toBeUndefined();
    expect(sideOf(draft(), 'j')).toEqual([]);
    // 머리글이 없는 엑셀에는 점수 이야기를 하지 않는다
    await put('문하늘\n문바다');
    expect(page()).toContain("첫 줄에 '학번'과 '이름'을 적어 주세요");
  });
  it('새 1·2학년에는 직업반 칸이 없다', async () => {
    await show(pupils());
    for (const t of ['새 2학년 (지금 1학년)', '새 1학년 (신입생)']) {
      await press(t);
      expect(document.querySelector('input[aria-label="직업반 명단 엑셀"]')).toBeNull();
      // 위의 쓰는 법 글에는 새 3학년 이야기로 나온다
      expect(Array.from(document.querySelectorAll('h3')).map((h) => h.textContent)).not.toContain('직업반');
    }
  });
});
