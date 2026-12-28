/**
 * @jest-environment jsdom
 */
/** 우리 반 › 출결 서류·알림 화면 시험. 가짜 자료만 쓰고 채팅은 보내는 척만 한다. 이름은 지어낸 값 */
jest.setTimeout(60000);
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));

import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act } from 'react-dom/test-utils';
import { TextDecoder as TD, TextEncoder as TE } from 'util';
import { Graph } from '../services/graph';
import { IAttend, attendRows, newAttendKey, readAttendRows } from '../services/attend';
import { DetailOk, detailBook, textWorkbook } from '../services/myClassStore';
import { loadJSZip } from '../services/zip';
import { MyClassAttend } from './MyClassAttend';
import { stayWhy } from './useLeaveGuard';
import type { IMyClassCtx } from './MyClassView';

const g0 = globalThis as unknown as { TextEncoder?: unknown; TextDecoder?: unknown; IS_REACT_ACT_ENVIRONMENT?: boolean };
if (!g0.TextEncoder) g0.TextEncoder = TE;
if (!g0.TextDecoder) g0.TextDecoder = TD;
g0.IS_REACT_ACT_ENVIRONMENT = true;

const DAY = '2026-12-28';
const names = ['강이루', '고아람', '노을찬'];
const students = names.map((name, i) => ({ id: `1030${i + 1}`, name, grade: 1, cls: 3, num: i + 1 }));
const T = (id: string, name: string): object => ({ id, name, displayName: name, email: `${id}@x`, dept: '과학부', title: '' });
const cells = (l: string[]): { day: number; period: number; text: string }[] => ([] as { day: number; period: number; text: string }[]).concat(...[0, 1, 2, 3, 4].map((day) => l.map((text, i) => ({ day, period: i + 1, text }))));
const row = { name: '1-3', slots: cells(['국어 한아을', '수학 남가온', '영어 하늘빛', '체육 마한별', '과학 봄가람', '국어 한아을', '수학 남가온']) };

let chats: { to: string; html: string }[];
let files: { name: string }[];
let detail: DetailOk;
let root: Root;
let box: HTMLDivElement;
let graph: Graph;
let redraw: () => void;
/** 있으면 저장이 이 오류로 실패한다 */
let saveFail: string | undefined;
const ctxOf = (over: object = {}): IMyClassCtx =>
  ({
    graph,
    data: { students: [], settings: {}, settingsLoc: { driveId: 'd', path: 'p' }, homerooms: [], me: { id: 'me', displayName: '봄가람', mail: 'me@x', userPrincipalName: 'me@x' } },
    config: {},
    appName: '대진고 편의 기능',
    hr: { grade: 1, cls: 3, teacherName: '봄가람' },
    myName: '봄가람',
    year: 2026,
    students,
    allStudents: students,
    notifyStudents: students,
    clubs: [],
    classList: [],
    classListAll: [],
    sched: { cls: { periods: 7, rows: [row] } },
    row,
    teacherNames: ['한아을', '남가온', '하늘빛', '마한별', '봄가람'],
    teachers: [T('t1', '한아을'), T('t2', '남가온'), T('t3', '하늘빛'), T('t4', '마한별'), T('me', '봄가람'), T('t9', '윤서리')],
    needTeachers: () => undefined,
    retry: () => undefined,
    detail,
    saveStudents: async (_s: unknown, _c: unknown, latest: DetailOk) => {
      if (saveFail) throw new Error(saveFail);
      detail = latest;
      redraw();
    },
    ...over
  }) as unknown as IMyClassCtx;
let over: object;
const draw = (): void => root.render(<MyClassAttend ctx={ctxOf(over)} />);
const wait = async (ms: number = 1): Promise<void> => {
  for (let i = 0; i < 5; i++) await act(async () => { for (let k = 0; k < 4; k++) await new Promise((resolve) => setTimeout(resolve, ms)); });
};
/** 서류를 만들고 저장하는 데 걸리는 동안 글이 나올 때까지 */
const until = async (t: string): Promise<void> => {
  for (let i = 0; i < 200 && (document.body.textContent || '').indexOf(t) < 0; i++) await wait(5);
  expect(document.body.textContent).toContain(t);
};
const btn = (t: string): HTMLButtonElement => {
  const b = Array.from(document.querySelectorAll('button')).filter((x) => (x.textContent || '').indexOf(t) >= 0)[0] as HTMLButtonElement;
  if (!b) throw new Error(`단추 없음: ${t}`);
  return b;
};
const press = async (t: string): Promise<void> => {
  act(() => btn(t).click());
  await wait();
};
/** 확인창의 단추 */
const yes = async (t: string): Promise<void> => {
  const b = Array.from(document.querySelectorAll('.ms-Dialog-main button')).filter((x) => x.textContent === t)[0] as HTMLButtonElement;
  act(() => b.click());
  await wait();
};
const type = async (el: Element, v: string): Promise<void> => {
  const proto = el instanceof HTMLSelectElement ? HTMLSelectElement.prototype : el instanceof HTMLTextAreaElement ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype;
  act(() => {
    Object.getOwnPropertyDescriptor(proto, 'value')!.set!.call(el, v);
    el.dispatchEvent(new Event(el instanceof HTMLSelectElement ? 'change' : 'input', { bubbles: true }));
  });
  await wait();
};
const field = (label: string): HTMLInputElement => {
  const l = Array.from(document.querySelectorAll('label')).filter((x) => (x.textContent || '').indexOf(label) === 0)[0];
  return l.querySelector('input, select') as HTMLInputElement;
};
const log = (): IAttend[] => readAttendRows(((detail.others || []).filter((x) => x.name === '출결')[0] || { rows: [] }).rows).list;

beforeEach(async () => {
  // '마지막 날' 칸은 오늘로 채워진다. 시험이 도는 날에 따라 날수가 달라지지 않게 오늘을 정해 둔다
  jest.useFakeTimers({ now: new Date('2026-12-27T03:00:00.000Z'), doNotFake: ['nextTick', 'setImmediate', 'clearImmediate', 'setTimeout', 'clearTimeout', 'setInterval', 'clearInterval', 'queueMicrotask', 'requestAnimationFrame', 'cancelAnimationFrame', 'requestIdleCallback', 'cancelIdleCallback', 'hrtime', 'performance'] });
  chats = [];
  files = [];
  over = {};
  saveFail = undefined;
  redraw = draw;
  detail = { state: 'ok', item: { id: 'i' }, students: [], counsels: [], warnings: [], raw: { name: '학생', rows: [['학번', '이름'], ['10303', '노을찬']] } } as unknown as DetailOk;
  graph = {
    myDriveId: async () => 'od',
    getItemByPath: async (d: string) => (d === 'od' ? undefined : { id: 'i', name: 'a.xlsx', eTag: 'e' }),
    downloadItem: async () => detailBook([], [], { others: detail.others, raw: detail.raw }),
    sendOneOnOne: async (_me: string, to: string, html: string) => {
      chats.push({ to, html });
    }
  } as unknown as Graph;
  (URL as unknown as { createObjectURL: unknown }).createObjectURL = () => 'blob:x';
  (URL as unknown as { revokeObjectURL: unknown }).revokeObjectURL = () => undefined;
  jest.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(function (this: HTMLAnchorElement) {
    files.push({ name: this.download });
  });
  box = document.createElement('div');
  document.body.appendChild(box);
  root = createRoot(box);
  act(draw);
  await wait();
});
afterEach(() => {
  act(() => root.unmount());
  document.body.innerHTML = '';
  jest.restoreAllMocks();
  jest.useRealTimers();
});

it('질병 조퇴: 서류를 받고, 기록을 남기고, 5교시부터의 선생님께만 사유 없이 알린다', async () => {
  expect(btn('서류만 받기').disabled).toBe(true);
  await press('3 노을찬');
  await press('조퇴');
  await type(field('날짜'), DAY);
  await press('5교시');
  await type(field('사유'), '감기로 병원 진료');
  act(() => field('전화').click());
  await wait();
  // 미리 보기에 채워짐
  const doc = document.querySelector('[role="img"]')!.textContent!;
  expect(doc).toContain('2026년 12월 28일 ( 5 )교시부터');
  expect(doc).toContain('감기로 병원 진료');
  expect(stayWhy('attend')).toBe('dirty');
  await press('서류 받고 선생님께 알리기');
  await until('이 선생님들께 알릴까요?');
  expect(files.map((f) => f.name)).toEqual(['질병 신고서 1-3 3번 노을찬 12월 28일 조퇴.hwpx']);
  expect(stayWhy('attend')).toBeUndefined();
  expect(log()).toHaveLength(1);
  expect(log()[0]).toMatchObject({ id: '10303', code: '질병', what: '조퇴', from: DAY, p: 5, reason: '감기로 병원 진료', hows: ['전화'], told: 0 });
  // 학생 시트는 그대로
  expect(detail.raw!.rows[1]).toEqual(['10303', '노을찬']);
  await until('2분께 알림 보내기');
  expect(box.textContent).toContain('본인(보내지 않음)');
  // 교체로 바뀐 선생님 더하기
  await press('선생님 더하기');
  await type(field('교시'), '6');
  await type(field('선생님 이름'), '윤서');
  await press('윤서리');
  await press('3분께 알림 보내기');
  await yes('알림 보내기');
  await until('3분께 1:1 채팅으로 보냈습니다');
  expect(chats.map((c) => c.to).sort()).toEqual(['t1', 't2', 't9']);
  chats.forEach((c) => {
    expect(c.html).toContain('5교시부터 <b>조퇴</b>');
    expect(c.html).not.toContain('감기');
    expect(c.html).not.toContain('질병');
  });
  for (let i = 0; i < 100 && !log()[0].told; i++) await wait(5);
  expect(log()[0].told).toBe(3);
  const end = Array.from(document.querySelectorAll('button')).filter((b) => b.textContent === '마치기')[0];
  expect(end.disabled).toBe(false);
  // 닫히는 확인창이 사라질 때까지 바깥 단추는 눌리지 않는다
  for (let i = 0; i < 200 && document.querySelector('.ms-Dialog-main'); i++) await wait(5);
  act(() => end.click());
  await until('우리 반 출결 기록');
  expect(box.textContent).toContain('3분 보냄');
  await press('받을 서류 있음');
  await until('다 받음');
  expect(log()[0].got).toBe(true);
});

it('질병 결석 3일이면 진단서 안내, 날수는 공휴일을 빼고 고칠 수 있다', async () => {
  await press('1 강이루');
  await type(field('첫날'), '2026-12-23');
  expect(box.textContent).toContain('지필고사 기간');
  await type(field('마지막 날'), '2026-12-28');
  // 12/23·24·28 (성탄절과 주말 제외)
  expect(field('날수').value).toBe('3');
  expect(box.querySelector('[role="alert"]')!.textContent).toContain('의사소견서나 진단서가 꼭 필요합니다');
  act(() => field('진단서').click());
  await wait();
  expect(box.querySelector('[role="alert"]')).toBeNull();
  await type(field('날수'), '2');
  expect(document.querySelector('[role="img"]')!.textContent).toContain('( 2 일간 )');
});

it('미인정은 서류 없이 기록만, 두 번 눌러도 기록은 한 줄', async () => {
  await press('2 고아람');
  await press('미인정');
  expect(document.querySelector('[role="img"]')).toBeNull();
  expect(box.textContent).toContain('학교 서식이 없어');
  await type(field('첫날'), DAY);
  await press('기록만 하기');
  await until('출결 기록에 남겼습니다');
  await press('기록만 하기');
  await until('출결 기록에 남겼습니다');
  expect(files).toHaveLength(0);
  expect(log()).toHaveLength(1);
});

it('빈 양식 두 개와, 반 파일이 없을 때: 서류는 되고 기록은 못 남긴다고 알린다', async () => {
  await press('보호자 의견서');
  await until('보호자 의견서 빈 양식');
  await press('교외체험학습 신청서·보고서');
  await until('교외체험학습 신청서·보고서 빈 양식');
  expect(files.map((f) => f.name)).toEqual(['보호자 의견서 (빈 양식).hwpx', '교외체험학습 신청서·보고서 (빈 양식).hwpx']);
  over = { detail: { state: 'none' } };
  act(draw);
  await press('1 강이루');
  await press('출석인정');
  await press('감염병');
  expect(field('증빙 서류').value).toBe('진료확인서');
  await type(field('첫날'), DAY);
  await press('서류만 받기');
  await until('기록은 남기지 못했습니다');
  expect(files[2].name).toBe('출석인정 신고서 1-3 1번 강이루 12월 28일 결석.hwpx');
});

it('기록에서 고치면 같은 줄이 바뀌고, 지우면 그 줄만 없어진다', async () => {
  const one: IAttend = { key: newAttendKey(), id: '10301', name: '강이루', code: '질병', what: '결석', from: DAY, to: DAY, days: 1, p: 1, periods: [], reason: '몸살', proofs: [], proofText: '', hows: [], howText: '', seen: '', wrote: DAY, got: false, told: 0, at: DAY };
  detail = { ...detail, others: [{ name: '출결', rows: attendRows({ list: [one, { ...one, key: 'zz', id: '10302', name: '고아람' }], rest: [] }) }] };
  act(draw);
  await press('출결 기록');
  await press('고치기');
  expect(field('사유').value).toBe('몸살');
  await type(field('사유'), '독감');
  await press('서류만 받기');
  await until('출결 기록에 남겼습니다');
  expect(log().map((x) => x.reason).sort()).toEqual(['독감', '몸살']);
  await press('📋 출결 기록');
  const del = Array.from(document.querySelectorAll('button')).filter((b) => b.textContent === '지우기')[0];
  act(() => del.click());
  await wait();
  await yes('지우기');
  await until('기록을 지웠습니다');
  expect(log()).toHaveLength(1);
});

it('지각과 조퇴를 한 번에: 한 서류로 받고, 기록은 두 줄, 선생님마다 자기 시간만 한 번에 알린다', async () => {
  await press('3 노을찬');
  await press('지각');
  await type(field('날짜'), DAY);
  await press('2교시');
  expect(box.textContent).not.toContain('누른 건을 아래에서');
  await press('한 건 더 넣기');
  // 지각 다음은 같은 날 조퇴로 시작한다
  expect(box.textContent).toContain('1. 12/28(월) 2교시까지 지각');
  expect(box.textContent).toContain('2. 12/28(월) 5교시부터 조퇴');
  await press('7교시');
  await press('한 건 더 넣기');
  // 다음 수업일의 같은 종류
  expect(box.textContent).toContain('3. 12/29(화) 7교시부터 조퇴');
  act(() => (document.querySelector('[aria-label="3번째 건 빼기"]') as HTMLButtonElement).click());
  await wait();
  await type(field('사유'), '감기');
  await press('서류 받고 선생님께 알리기');
  await until('이 선생님들께 알릴까요?');
  expect(files.map((f) => f.name)).toEqual(['질병 신고서 1-3 3번 노을찬 12월 28일 지각·조퇴.hwpx']);
  expect(log().map((a) => [a.what, a.p, a.reason])).toEqual(expect.arrayContaining([['지각', 2, '감기'], ['조퇴', 7, '감기']]));
  expect(log()).toHaveLength(2);
  await press('2분께 알림 보내기');
  await yes('알림 보내기');
  await until('2분께 1:1 채팅으로 보냈습니다');
  // 월요일 1교시 한아을, 2교시와 7교시 남가온
  const to = (id: string): string => chats.filter((c) => c.to === id).map((c) => c.html).join('');
  expect(chats).toHaveLength(2);
  expect(to('t1')).toContain('<b>지각</b>');
  expect(to('t1')).not.toContain('조퇴');
  expect(to('t2')).toContain('<b>지각</b>');
  expect(to('t2')).toContain('7교시부터 <b>조퇴</b>');
  expect(to('t2')).not.toContain('감기');
  for (let i = 0; i < 100 && !log().every((a) => a.told); i++) await wait(5);
  expect(log().filter((a) => a.what === '지각')[0].told).toBe(2);
  expect(log().filter((a) => a.what === '조퇴')[0].told).toBe(1);
  for (let i = 0; i < 200 && document.querySelector('.ms-Dialog-main'); i++) await wait(5);
  await press('마치기');
  await until('우리 반 출결 기록');
  expect(box.textContent).toContain('질병 신고서 (2건 함께)');
  // 고치기를 누르면 두 건이 함께 열리고, 하나를 빼고 다시 받으면 기록도 한 줄
  await press('고치기');
  expect(box.textContent).toContain('누른 건을 아래에서');
  act(() => (document.querySelector('[aria-label="1번째 건 빼기"]') as HTMLButtonElement).click());
  await wait();
  await press('서류만 받기');
  await until('출결 기록에 남겼습니다');
  expect(log().map((a) => a.what)).toEqual(['조퇴']);
});

it('겹치게 넣으면 받기 전에 알려 준다', async () => {
  await press('1 강이루');
  await press('조퇴');
  await press('한 건 더 넣기');
  await type(field('날짜'), (box.querySelector('input[type="date"]') as HTMLInputElement).value);
  await press('1. ');
  const d = field('날짜').value;
  await press('2. ');
  await type(field('날짜'), d);
  await press('서류만 받기');
  await until('두 번 들어 있습니다');
  expect(files).toHaveLength(0);
});

/** 기록 한 줄 */
const rec = (o: Partial<IAttend>): IAttend => ({ key: 'k1', id: '10303', name: '노을찬', code: '질병', what: '결석', from: DAY, to: DAY, days: 1, p: 1, periods: [], reason: '몸살', proofs: [], proofText: '', hows: [], howText: '', seen: '', wrote: DAY, got: false, told: 0, at: DAY, ...o });
const put = (l: IAttend[]): void => {
  detail = { ...detail, others: [{ name: '출결', rows: attendRows({ list: l, rest: [] }) }] };
  act(draw);
};
/** 닫히는 확인창이 사라질 때까지 */
const closed = async (): Promise<void> => {
  for (let i = 0; i < 200 && document.querySelector('.ms-Dialog-main'); i++) await wait(5);
};
const got = async (): Promise<void> => {
  await press('서류만 받기');
  await until('출결 기록에 남겼습니다');
};
const notice = (): string => box.querySelector('.attTip')!.textContent!;

describe('출결 1회차 점검(2026-12-26)', () => {
  it('ATT-1 이어서 다른 학생을 고르면 새 기록: 앞 학생 기록은 그대로', async () => {
    await press('3 노을찬');
    await type(field('첫날'), DAY);
    await type(field('사유'), '감기');
    await got();
    expect(notice()).toContain('노을찬 학생의 12/28(월) 1일 결석 기록을 고치고 있습니다');
    await press('1 강이루');
    expect(notice()).toContain('강이루 학생의 새 기록');
    expect(notice()).toContain('노을찬 학생 기록은 그대로');
    await type(field('사유'), '몸살');
    await got();
    expect(log().map((a) => [a.name, a.reason]).sort()).toEqual([['강이루', '몸살'], ['노을찬', '감기']]);
    // 이어서 같은 학생을 고치면 그 줄만 바뀐다
    await type(field('사유'), '독감');
    await got();
    expect(log().map((a) => [a.name, a.reason]).sort()).toEqual([['강이루', '독감'], ['노을찬', '감기']]);
  });

  it('ATT-1 두 건 묶음 뒤 다른 학생, 잘못 눌렀다 되돌아온 학생', async () => {
    await press('3 노을찬');
    await press('지각');
    await type(field('날짜'), DAY);
    await press('한 건 더 넣기');
    await got();
    await press('1 강이루');
    await press('3 노을찬');
    await got();
    expect(log()).toHaveLength(2);
    await press('1 강이루');
    await got();
    expect(log().map((a) => `${a.name} ${a.what}`).sort()).toEqual(['강이루 조퇴', '강이루 지각', '노을찬 조퇴', '노을찬 지각']);
    expect(new Set(log().map((a) => a.group)).size).toBe(2);
  });

  it("ATT-1 기록에서 '고치기'로 열고 학생을 바꿔도 앞 기록이 사라지지 않는다", async () => {
    put([rec({ got: true, told: 3 })]);
    await press('출결 기록');
    await press('고치기');
    await press('1 강이루');
    expect(notice()).toContain('학생을 잘못 고른 것이면');
    await got();
    const l = log();
    expect(l).toHaveLength(2);
    expect(l.filter((a) => a.name === '노을찬')[0]).toMatchObject({ key: 'k1', got: true, told: 3 });
    expect(l.filter((a) => a.name === '강이루')[0]).toMatchObject({ got: false, told: 0 });
  });

  it('ATT-1 같은 학생을 받은 뒤 날짜가 아예 달라지면 고치는 것인지 묻는다', async () => {
    await press('3 노을찬');
    await type(field('첫날'), '2026-12-21');
    await type(field('마지막 날'), '2026-12-21');
    await got();
    await type(field('첫날'), DAY);
    await press('서류만 받기');
    await until('지금 날짜는 그 기록과 다릅니다');
    await yes('새 기록으로 남기기');
    await until('출결 기록에 남겼습니다');
    expect(log().map((a) => a.from).sort()).toEqual(['2026-12-21', DAY]);
    await closed();
    await type(field('첫날'), '2026-12-29');
    await press('서류만 받기');
    await until('지금 날짜는 그 기록과 다릅니다');
    await yes('앞 기록 고치기');
    await until('출결 기록에 남겼습니다');
    expect(log().map((a) => a.from).sort()).toEqual(['2026-12-21', '2026-12-29']);
  });

  it("R3E-1 '다 받음'인 기록에 한 건을 더하면 새 날은 '다 받음'이 아니다", async () => {
    put([rec({ got: true, told: 3 })]);
    await press('출결 기록');
    await press('고치기');
    await press('한 건 더 넣기');
    await got();
    const l = log();
    expect(l).toHaveLength(2);
    expect(l.filter((a) => a.key === 'k1')[0].got).toBe(true);
    expect(l.filter((a) => a.key !== 'k1')[0]).toMatchObject({ got: false, told: 0 });
  });

  it("R3I-6 '앞 기록 고치기' 물음에서 취소를 누르거나 Esc로 닫으면 저장도 내려받기도 하지 않는다", async () => {
    await press('3 노을찬');
    await type(field('첫날'), '2026-12-21');
    await type(field('마지막 날'), '2026-12-21');
    await got();
    const n = files.length;
    await type(field('첫날'), DAY);
    await press('서류만 받기');
    await until('지금 날짜는 그 기록과 다릅니다');
    await yes('취소');
    await closed();
    await press('서류만 받기');
    await until('지금 날짜는 그 기록과 다릅니다');
    act(() => {
      const e = new KeyboardEvent('keydown', { key: 'Escape', bubbles: true });
      Object.defineProperty(e, 'which', { value: 27 });
      Object.defineProperty(e, 'keyCode', { value: 27 });
      document.querySelector('.ms-Dialog-main button')!.dispatchEvent(e);
    });
    await closed();
    expect(document.querySelector('.ms-Dialog-main')).toBeNull();
    expect(files).toHaveLength(n);
    expect(log().map((a) => a.from)).toEqual(['2026-12-21']);
    // 적던 내용은 그대로 있다
    expect(field('첫날').value).toBe(DAY);
  });

  it("ATT-3 '다 받음'으로 바꾼 뒤 남아 있던 칸에서 다시 받아도 받음 표시가 남는다", async () => {
    await press('3 노을찬');
    await type(field('첫날'), DAY);
    await got();
    await press('📋 출결 기록');
    await press('받을 서류 있음');
    await until('다 받음');
    await press('출결 입력');
    await got();
    expect(log()).toHaveLength(1);
    expect(log()[0].got).toBe(true);
  });

  it('ATT-4·5 알린 뒤 같은 선생님께 다른 교시를 더하면 다시 보낼 수 있고, 안내 수는 한 분으로 센다', async () => {
    await press('3 노을찬');
    await press('결과');
    await type(field('날짜'), DAY);
    await press('1교시');
    await press('3교시');
    await press('서류 받고 선생님께 알리기');
    await until('2분께 알림 보내기');
    await press('2분께 알림 보내기');
    await yes('알림 보내기');
    await until('2분께 1:1 채팅으로 보냈습니다');
    await closed();
    // 3교시가 한아을 선생님으로 바뀐 것을 알고 더함
    await press('선생님 더하기');
    await type(field('교시'), '3');
    await type(field('선생님 이름'), '한아');
    await press('＋ 한아을');
    await press('1분께 알림 보내기');
    await yes('알림 보내기');
    await until('1분께 1:1 채팅으로 보냈습니다');
    expect(chats.map((c) => c.to).slice(0, 2).sort()).toEqual(['t1', 't3']);
    expect(chats[2].to).toBe('t1');
    expect(chats).toHaveLength(3);
    expect(chats[2].html).toContain('3교시');
    await until('0분께 알림 보내기');
    for (let i = 0; i < 100 && !log()[0].told; i++) await wait(5);
    await wait(5);
    expect(log()[0].told).toBe(2);
  });

  it('ATT-5 고쳐서 다시 알리면 이번에 보낸 수, 바뀐 뒤 아직 안 알렸으면 다시 알리기', async () => {
    put([rec({ what: '조퇴', p: 5, told: 2 })]);
    await press('출결 기록');
    await press('고치기');
    await type(field('사유'), '감기');
    await got();
    expect(log()[0].told).toBe(2); // 알린 내용은 그대로
    await press('📋 출결 기록');
    await press('고치기');
    await press('4교시');
    await got();
    expect(log()[0].told).toBe(0);
    await press('📋 출결 기록');
    await press('알리기');
    await until('3분께 알림 보내기'); // 4·5(·6)·7교시: 마한별, 한아을, 남가온
    await press('3분께 알림 보내기');
    await yes('알림 보내기');
    await until('3분께 1:1 채팅으로 보냈습니다');
    for (let i = 0; i < 100 && !log()[0].told; i++) await wait(5);
    expect(log()[0].told).toBe(3);
  });

  it('ATT-6 고치기로 결석을 늘리면 신고서 날짜도 마지막 날로, 확인 방법을 처음 고르면 확인한 날도 채운다', async () => {
    put([rec({})]);
    await press('출결 기록');
    await press('고치기');
    await type(field('사유'), '독감');
    expect(field('신고서 날짜').value).toBe(DAY);
    await type(field('마지막 날'), '2026-12-30');
    expect(field('신고서 날짜').value).toBe('2026-12-30');
    act(() => field('전화').click());
    await wait();
    expect(field('확인한 날').value).not.toBe('');
  });

  it("ATT-7 '알림만 보내기'의 결석도 공휴일(성탄절)은 뺀다", async () => {
    await press('알림만 보내기');
    await press('3 노을찬');
    const d = Array.from(box.querySelectorAll('input[type="date"]'));
    await type(d[0], '2026-12-24');
    await type(d[1], '2026-12-28');
    expect(box.textContent).toContain('알릴 날: 12/24(목), 12/28(월)');
    await type(d[0], '2026-12-25');
    await type(d[1], '2026-12-25');
    expect(box.textContent).toContain('주말이나 공휴일이라 수업이 없습니다');
  });

  it('ATT-8 반 파일을 아직 못 읽었으면 파일이 없다고 하지 않는다', async () => {
    over = { detail: undefined, detailErr: '연결이 끊겼습니다' };
    act(draw);
    await press('3 노을찬');
    await type(field('첫날'), DAY);
    await press('서류만 받기');
    await until('아직 읽지 못했습니다');
    expect(box.textContent).not.toContain('관리자가 우리 반 학생 정보를 올리면');
    await press('📋 출결 기록');
    expect(box.textContent).toContain('읽지 못해 기록을 보여 드리지 못합니다');
    // 읽힌 뒤 다시 받으면 기록에 남는다
    over = {};
    act(draw);
    await press('출결 입력');
    await got();
    expect(log()).toHaveLength(1);
  });

  it("ATT-9 채팅은 갔는데 '보냄' 표시를 남기지 못하면 알려 준다", async () => {
    await press('3 노을찬');
    await press('조퇴');
    await type(field('날짜'), DAY);
    await press('서류 받고 선생님께 알리기');
    await until('2분께 알림 보내기');
    saveFail = '파일이 열려 있어 저장하지 못했습니다.';
    await press('2분께 알림 보내기');
    await yes('알림 보내기');
    await until("'보냄' 표시를 남기지 못했습니다");
    expect(chats).toHaveLength(2);
  });

  it('ATT-10 마지막 날을 치는 중에는 첫날로 튕기지 않고, 칸을 떠날 때 맞춘다', async () => {
    await press('3 노을찬');
    await type(field('첫날'), DAY);
    await type(field('마지막 날'), '2026-01-28');
    expect(field('마지막 날').value).toBe('2026-01-28');
    expect(field('날수').value).toBe('1');
    expect(document.querySelector('[role="img"]')!.textContent).toContain('12월 28일');
    act(() => {
      field('마지막 날').dispatchEvent(new FocusEvent('focusout', { bubbles: true }));
    });
    await wait();
    expect(field('마지막 날').value).toBe(DAY);
  });

  it("ATT-11 적다가 '출결 기록'을 보러 가도 떠나기 전에 묻고, 고치기·새로 입력 앞에도 묻는다", async () => {
    put([rec({})]);
    await press('1 강이루');
    await type(field('사유'), '두통');
    await press('📋 출결 기록');
    expect(stayWhy('attend')).toBe('dirty');
    await press('고치기');
    await until('적던 내용이 있습니다');
    await yes('계속 적기');
    await closed();
    expect(field('사유').value).toBe('두통');
    await press('📋 출결 기록');
    await press('새로 입력');
    await until('적던 내용이 있습니다');
    await yes('지우고 계속');
    await closed();
    expect(field('사유').value).toBe('');
    expect(stayWhy('attend')).toBeUndefined();
  });

  it('ATT-11 적다가 기록에서 바로 알리고 마쳐도 적던 내용은 남는다', async () => {
    put([rec({ what: '조퇴', p: 5 })]);
    await press('1 강이루');
    await type(field('사유'), '두통');
    await press('📋 출결 기록');
    await press('알리기');
    await until('이 선생님들께 알릴까요?');
    expect(stayWhy('attend')).toBe('dirty');
    await press('알리지 않고 마치기');
    await press('출결 입력');
    expect(field('사유').value).toBe('두통');
  });
});

describe('출결 2회차 점검(2026-12-26)', () => {
  const FAIL = '파일이 열려 있어 저장하지 못했습니다.';
  const start = async (): Promise<void> => {
    await press('3 노을찬');
    await press('조퇴');
    await type(field('날짜'), DAY);
    await type(field('사유'), '감기');
    saveFail = FAIL;
    await press('서류 받고 선생님께 알리기');
    await until('2분께 알림 보내기');
    expect(box.textContent).toContain('기록은 아직 저장하지 못했습니다');
    // 적은 것이 기록에 없으니 떠날 때 묻는다
    expect(stayWhy('attend')).toBe('dirty');
  };
  const send = async (): Promise<void> => {
    await press('2분께 알림 보내기');
    await yes('알림 보내기');
    await until('2분께 1:1 채팅으로 보냈습니다');
    await closed();
  };
  const end = async (): Promise<void> => {
    act(() => Array.from(document.querySelectorAll('button')).filter((b) => b.textContent === '마치기')[0].click());
    await wait();
  };

  it('R2A-1 기록을 저장하지 못한 채 알려도, 보낼 때 저장되면 기록이 남는다', async () => {
    await start();
    saveFail = undefined;
    await send();
    await until('앞에서 저장하지 못한 것까지');
    expect(log()).toHaveLength(1);
    expect(log()[0]).toMatchObject({ name: '노을찬', reason: '감기', told: 2 });
    expect(stayWhy('attend')).toBeUndefined();
    await end();
    await until('우리 반 출결 기록');
    expect(box.textContent).toContain('2분 보냄');
    // 입력 화면은 새로 시작한다
    await press('출결 입력');
    expect(field('사유').value).toBe('');
  });

  it('R2A-1 끝까지 저장하지 못했으면 마쳐도 적은 것이 남고, 다시 받으면 한 줄로 남는다', async () => {
    await start();
    await send();
    await until('채팅은 보냈지만 출결 기록은 아직 저장하지 못했습니다');
    await end();
    await until('아직 출결 기록에 남기지 못했습니다');
    expect(box.textContent).toContain('다시 보내지 않으셔도 됩니다');
    expect(field('사유').value).toBe('감기');
    expect(stayWhy('attend')).toBe('dirty');
    expect(log()).toHaveLength(0);
    saveFail = undefined;
    await got();
    expect(log().map((a) => [a.name, a.reason])).toEqual([['노을찬', '감기']]);
    expect(stayWhy('attend')).toBeUndefined();
  });

  it('R2A-1 알리지 않고 마쳐도 저장하지 못한 입력은 남는다', async () => {
    await start();
    await press('알리지 않고 마치기');
    expect(box.textContent).toContain('아직 출결 기록에 남기지 못했습니다');
    expect(box.textContent).not.toContain('다시 보내지 않으셔도');
    expect(field('사유').value).toBe('감기');
  });

  it('학생을 바꿔 저장하지 못한 뒤 앞 학생으로 되돌아와 받아도 앞 학생 기록은 한 줄', async () => {
    await press('3 노을찬');
    await type(field('첫날'), DAY);
    await type(field('사유'), '감기');
    await got();
    const key = log()[0].key;
    await press('1 강이루');
    saveFail = FAIL;
    await press('서류만 받기');
    await until('기록은 저장하지 못했습니다');
    saveFail = undefined;
    await press('3 노을찬');
    await type(field('사유'), '독감');
    await got();
    expect(log().map((a) => [a.key, a.name, a.reason])).toEqual([[key, '노을찬', '독감']]);
    // 이어서 다른 학생은 새 줄
    await press('1 강이루');
    await got();
    expect(log().map((a) => a.name).sort()).toEqual(['강이루', '노을찬']);
  });
});

// ---------------------------------------------------------------- 나이스 엑셀로 입력(이름은 지어낸 값)
const NEIS_HEAD = ['일자', '번호', '성명', '출결구분', '결시교시', '사유'];
const ALLDAY = '조회,1교시,2교시,3교시,4교시,5교시,6교시,7교시,종례,';
const NEIS = [
  ['2026.12.02(수)', '1', '강이루', '질병조퇴', '4교시,5교시,6교시,종례,', '장염'],
  ['2026.12.09(수)', '1', '강이루', '질병결석', ALLDAY, '장염'],
  ['2026.12.14(월)', '2', '고아람', '출석인정결석', ALLDAY, '독감'],
  ['2026.12.15(화)', '2', '고아람', '출석인정결석', ALLDAY, '독감'],
  ['2026.12.23(수)', '3', '노을찬', '미인정지각', '조회,', ''],
  ['2026.12.21(월)', '3', '노을찬', '질병지각', '조회,1교시,', '']
];
const neisFile = async (rows: string[][] = NEIS, name: string = '월별출결.xlsx'): Promise<File> => {
  const data = await textWorkbook([{ name: 'sheet1', rows: [['1학년 3반 월별 출결 현황'], NEIS_HEAD, ...rows], widths: [] }]);
  return { name, arrayBuffer: async () => data } as unknown as File;
};
const drop = async (...fs: File[]): Promise<void> => {
  const input = document.querySelector('input[aria-label="나이스 출결 엑셀 넣기"]') as HTMLInputElement;
  Object.defineProperty(input, 'files', { value: fs, configurable: true });
  act(() => {
    input.dispatchEvent(new Event('change', { bubbles: true }));
  });
  await until('건을 읽었습니다');
};
const card = (t: string): HTMLElement => {
  const c = Array.from(document.querySelectorAll('[role=group]')).filter((x) => (x.getAttribute('aria-label') || '').indexOf(t) === 0)[0] as HTMLElement;
  if (!c) throw new Error(`카드 없음: ${t}`);
  return c;
};
const inCard = async (t: string, b: string, nth: number = 0): Promise<void> => {
  const x = Array.from(card(t).querySelectorAll('button')).filter((y) => y.textContent === b)[nth] as HTMLButtonElement;
  act(() => x.click());
  await wait();
};
/** 받은 한글 파일의 본문 */
const lastDoc = async (blob: Blob): Promise<string> => {
  const data = await new Promise<ArrayBuffer>((resolve) => {
    const r = new FileReader();
    r.onload = () => resolve(r.result as ArrayBuffer);
    r.readAsArrayBuffer(blob);
  });
  return (await (await loadJSZip()).loadAsync(data)).file('Contents/section0.xml')!.async('string');
};

it('나이스 엑셀: 학생마다 고른 것이 채워진 신고서를 한 파일로 받고 출결 기록에 학생별로 남는다', async () => {
  const blobs: Blob[] = [];
  (URL as unknown as { createObjectURL: unknown }).createObjectURL = (b: Blob) => blobs.push(b) && 'blob:x';
  await press('나이스 엑셀로 입력');
  expect(box.textContent).toContain('출결현황및통계');
  await drop(await neisFile(), await neisFile(NEIS, '또 같은 것.xlsx'));
  expect(box.textContent).toContain('엑셀 2개에서 우리 반 출결 6건');
  expect(box.textContent).toContain('똑같이 있는 6건은 한 번만');
  // 같은 달 같은 사유는 한 장에
  expect(card('1번 강이루').textContent).toContain('4교시부터 조퇴, ');
  await inCard('1번 강이루', '진료확인서');
  await inCard('1번 강이루', '전화');
  await type(card('1번 강이루').querySelector('input[type=date]')!, '2026-12-10');
  await type(card('3번 노을찬 질병').querySelector('input[type=text]')!, '두통');
  await press('질병 신고서 2장 받기');
  await until('출결 기록에도 남겼습니다');
  expect(files.map((f) => f.name)).toEqual(['질병 신고서 1-3 12월 2장.hwpx']);
  const xml = await lastDoc(blobs[0]);
  expect(xml.match(/☑ 진료확인서/g)).toHaveLength(1);
  expect(xml.match(/☑ 전화/g)).toHaveLength(1);
  expect(xml).toContain('2026년 12월 10일');
  expect(xml).toContain(' 두통');
  const l = log();
  expect(l.map((a) => `${a.name} ${a.from} ${a.what} ${a.reason} ${a.proofs.join()} ${a.hows.join()}`).sort()).toEqual([
    '강이루 2026-12-02 조퇴 장염 진료확인서 전화',
    '강이루 2026-12-09 결석 장염 진료확인서 전화',
    '노을찬 2026-12-21 지각 두통  '
  ]);
  expect(new Set(l.map((a) => a.key)).size).toBe(3);
  expect(l.filter((a) => a.name === '강이루').every((a) => !!a.group && a.group === l.filter((x) => x.name === '강이루')[0].group)).toBe(true);
  // 기록에 남은 것은 카드에서 빠진다(다시 받기와 고치기는 출결 기록에서)
  expect(() => card('1번 강이루')).toThrow();
  expect(box.textContent).toContain('이미 출결 기록에 있는 3건은');
  await press('방금 받은 파일 다시 받기');
  expect(files.pop()).toEqual({ name: '질병 신고서 1-3 12월 2장.hwpx' });
  // 출석인정은 따로, 이어진 이틀은 한 건
  await press('출석인정 신고서 1장 받기');
  await until('출결 기록에도 남겼습니다');
  expect(log().filter((a) => a.name === '고아람').map((a) => `${a.from}~${a.to} ${a.days}`)).toEqual(['2026-12-14~2026-12-15 2']);
  // 미인정은 신고서 없이 기록만
  await press('출결 기록에 1건 남기기');
  await wait(20);
  expect(log()).toHaveLength(5);
  expect(files).toHaveLength(2);
  await press('출결 기록에서 학생별로 보기');
  expect(Array.from(document.querySelectorAll('th[scope=rowgroup]')).map((x) => x.textContent)).toEqual(['1번 강이루 질병 결석 1일, 질병 조퇴 1번', '2번 고아람 출석인정 결석 2일', '3번 노을찬 질병 지각 1번, 미인정 지각 1번']);
});

it('나이스 엑셀: 이미 기록에 있는 것은 빼고, 다른 갈래에 다녀와도 넣은 것이 남는다', async () => {
  detail = { ...detail, others: [{ name: '출결', rows: attendRows({ list: [{ key: 'a', id: '10301', name: '강이루', code: '질병', what: '조퇴', from: '2026-12-02', to: '2026-12-02', days: 1, p: 4, periods: [], reason: '장염', proofs: [], proofText: '', hows: [], howText: '', seen: '', wrote: '', got: false, told: 0, at: '' }, { key: 'b', id: '10302', name: '고아람', code: '질병', what: '결석', from: '2026-12-14', to: '2026-12-14', days: 1, p: 1, periods: [], reason: '', proofs: [], proofText: '', hows: [], howText: '', seen: '', wrote: '', got: false, told: 0, at: '' }], rest: [] }) }] } as unknown as DetailOk;
  act(draw);
  await press('나이스 엑셀로 입력');
  await drop(await neisFile());
  expect(box.textContent).toContain('이미 출결 기록에 있는 1건은');
  expect(box.textContent).toContain('다른 것이 1건');
  expect(card('1번 강이루').textContent).not.toContain('4교시부터');
  await inCard('3번 노을찬 질병', '진단서');
  await press('출결 기록');
  // 고른 것이 남으니 갈래를 오갈 때는 묻지 않고, 앱을 떠날 때는 묻는다
  expect(document.querySelector('.ms-Dialog-main')).toBeNull();
  expect(stayWhy()).toBe('dirty');
  await press('나이스 엑셀로 입력');
  expect(box.textContent).toContain('우리 반 출결 6건');
  // 묶는 방법을 바꿔도 고른 것이 남는다
  await press('한 번 빠질 때마다 한 장');
  expect(card('3번 노을찬 질병').querySelector('button[aria-pressed=true]')!.textContent).toBe('진단서');
});

it('나이스 엑셀: 저장하지 못하면 그대로 골라져 있고, 다시 받으면 기록도 남는다', async () => {
  await press('나이스 엑셀로 입력');
  await drop(await neisFile());
  saveFail = '연결이 끊겼습니다.';
  await press('출석인정 신고서 1장 받기');
  await until('기록은 저장하지 못했습니다');
  expect(log()).toHaveLength(0);
  saveFail = undefined;
  await press('출석인정 신고서 1장 받기');
  await until('출결 기록에도 남겼습니다');
  expect(log()).toHaveLength(1);
});

it('나이스 엑셀: 자세히 고치기로 열어 받으면 기록에 한 번만 남고 목록에서는 이미 있는 것이 된다', async () => {
  await press('나이스 엑셀로 입력');
  await drop(await neisFile());
  await inCard('1번 강이루', '자세히 고치기');
  expect((field('사유') as HTMLInputElement).value).toBe('장염');
  await press('서류만 받기');
  await until('출결 기록에 남겼습니다');
  expect(log()).toHaveLength(2);
  await press('나이스 엑셀로 입력');
  expect(box.textContent).toContain('이미 출결 기록에 있는 2건은');
});

it('나이스 엑셀: 자세히 고치기로 열어 둔 것을 엑셀 화면에서 받아도 기록이 두 줄이 되지 않는다', async () => {
  await press('나이스 엑셀로 입력');
  await drop(await neisFile());
  await inCard('2번 고아람', '자세히 고치기');
  expect(box.textContent).toContain('나이스 엑셀에서 가져온 고아람');
  await type(field('사유'), '독감 확진');
  await press('나이스 엑셀로 돌아가기');
  expect(card('2번 고아람').textContent).toContain('고치는 중입니다');
  expect(btn('출석인정 신고서 0장 받기').disabled).toBe(true);
  await press('이어서 고치기');
  expect((field('사유') as HTMLInputElement).value).toBe('독감 확진');
  await press('서류만 받기');
  await until('출결 기록에 남겼습니다');
  expect(log().map((a) => a.reason)).toEqual(['독감 확진']);
  expect(log()).toHaveLength(1);
});

it('나이스 엑셀: 우리 반 기록을 읽는 동안에는 받지 못한다', async () => {
  over = { detail: undefined };
  act(draw);
  await press('나이스 엑셀로 입력');
  await drop(await neisFile());
  expect(btn('질병 신고서 2장 받기').disabled).toBe(true);
  over = {};
  act(draw);
  await wait();
  expect(btn('질병 신고서 2장 받기').disabled).toBe(false);
});

it('나이스 엑셀: 자세히 고치기에서 날짜를 고쳐 받으면 원래 날은 꺼진 채 남고, 확인한 날도 새 날짜로 맞춰진다', async () => {
  await press('나이스 엑셀로 입력');
  await drop(await neisFile());
  await inCard('3번 노을찬 질병', '전화');
  await inCard('3번 노을찬 질병', '자세히 고치기');
  await type(field('날짜'), '2026-12-22');
  await press('서류만 받기');
  await until('출결 기록에 남겼습니다');
  expect(log().map((a) => `${a.from} ${a.seen}`)).toEqual(['2026-12-22 2026-12-22']);
  await press('나이스 엑셀로 입력');
  expect(card('3번 노을찬 질병').textContent).toContain('고쳐서 받음');
  expect((card('3번 노을찬 질병').querySelector('input[type=checkbox]') as HTMLInputElement).checked).toBe(false);
});

it('나이스 엑셀: 나중 엑셀에서 구분이 바뀌면 질병 때 고른 서류와 방법은 넘어가지 않는다', async () => {
  await press('나이스 엑셀로 입력');
  await drop(await neisFile([NEIS[0]]));
  await inCard('1번 강이루', '처방전');
  await inCard('1번 강이루', '전화');
  await drop(await neisFile([['2026.12.02(수)', '1', '강이루', '출석인정조퇴', '4교시,5교시,6교시,종례,', '장염']], '고친 것.xlsx'));
  await until('출석인정 신고서');
  await press('출석인정 신고서 1장 받기');
  await until('출결 기록에도 남겼습니다');
  expect(log().map((a) => `${a.code} ${a.proofs.length} ${a.hows.length} ${a.seen}`)).toEqual(['출석인정 0 0 ']);
});

/** 노을찬의 엑셀 줄(질병조퇴, 장염) */
const NO3 = (day: string, what: string = '질병조퇴'): string[] => [`2026.12.${day}`, '3', '노을찬', what, '5교시,6교시,7교시,종례,', '장염'];
const ticked = (t: string): boolean => (card(t).querySelector('input[type=checkbox]') as HTMLInputElement).checked;
/** 카드를 '출결 입력'에서 열어 날짜를 고쳐 받고 엑셀 화면으로 돌아온다 */
const fixDay = async (t: string, day: string): Promise<void> => {
  await inCard(t, '자세히 고치기');
  await type(field('날짜'), day);
  await press('서류만 받기');
  await until('출결 기록에 남겼습니다');
  await press('나이스 엑셀로 입력');
};

it('나이스 엑셀: 고쳐서 받은 날은 새로 넣은 엑셀의 같은 달 같은 사유와 한 장으로 묶이지 않고, 새 날만 받아진다', async () => {
  await press('나이스 엑셀로 입력');
  await drop(await neisFile([NO3('09')]));
  await press('나이스 엑셀로 입력');
  await inCard('3번 노을찬', '전화');
  // 손으로 켜 둔 것도 고쳐서 받고 나면 꺼진다
  act(() => (card('3번 노을찬').querySelector('input[type=checkbox]') as HTMLInputElement).click());
  act(() => (card('3번 노을찬').querySelector('input[type=checkbox]') as HTMLInputElement).click());
  await fixDay('3번 노을찬', '2026-12-10');
  expect(ticked('3번 노을찬')).toBe(false);
  await drop(await neisFile([NO3('02'), NO3('09'), NO3('17')], '더 받은 것.xlsx'));
  await until('엑셀 2개');
  await press('질병 신고서 1장 받기');
  await until('출결 기록에도 남겼습니다');
  expect(log().map((a) => a.from).sort()).toEqual(['2026-12-02', '2026-12-10', '2026-12-17']);
  expect(card('3번 노을찬').textContent).toContain('고쳐서 받음');
});

it('나이스 엑셀: 구분이 바뀐 뒤 카드를 만져도 질병 때 고른 것이 되살아나지 않는다', async () => {
  await press('나이스 엑셀로 입력');
  await drop(await neisFile([NO3('02')]));
  await inCard('3번 노을찬', '기타');
  await type(card('3번 노을찬').querySelectorAll('input[type=text]')[1]!, '약 영수증');
  await inCard('3번 노을찬', '전화');
  await type(card('3번 노을찬').querySelector('input[type=text]')!, '장염 진료');
  await drop(await neisFile([NO3('02', '출석인정조퇴')], '고친 것.xlsx'));
  const dates = card('3번 노을찬').querySelectorAll('input[type=date]');
  await type(dates[dates.length - 1], '2026-12-20');
  await press('출석인정 신고서 1장 받기');
  await until('출결 기록에도 남겼습니다');
  expect(log().map((a) => [a.code, a.reason, a.proofs.join(), a.proofText, a.hows.join(), a.wrote])).toEqual([['출석인정', '장염', '', '', '', '2026-12-20']]);
});

it('나이스 엑셀: 자세히 고치기에서 다른 학생으로 바꿔 받으면 원래 학생은 받은 것이 되지 않는다', async () => {
  await press('나이스 엑셀로 입력');
  await drop(await neisFile([NO3('02')]));
  await inCard('3번 노을찬', '자세히 고치기');
  const other = Array.from(document.querySelectorAll('button')).filter((x) => /고아람$/.test(x.textContent || ''))[0];
  act(() => other.click());
  await press('서류만 받기');
  await until('출결 기록에 남겼습니다');
  expect(log().map((a) => a.name)).toEqual(['고아람']);
  await press('나이스 엑셀로 입력');
  expect(card('3번 노을찬').textContent).not.toContain('고쳐서 받음');
  expect(ticked('3번 노을찬')).toBe(true);
});

it('나이스 엑셀: 고치지 않고 받은 기록을 지우면 다시 받을 수 있게 켜진 채 돌아온다', async () => {
  await press('나이스 엑셀로 입력');
  await drop(await neisFile([NO3('02')]));
  await inCard('3번 노을찬', '자세히 고치기');
  await press('서류만 받기');
  await until('출결 기록에 남겼습니다');
  await press('출결 기록');
  await press('지우기');
  await yes('지우기');
  await wait(20);
  expect(log()).toHaveLength(0);
  await press('나이스 엑셀로 입력');
  expect(card('3번 노을찬').textContent).not.toContain('고쳐서 받음');
  expect(ticked('3번 노을찬')).toBe(true);
});

it('나이스 엑셀: 저장하지 못한 것을 알림과 함께 저장해도 고쳐서 받은 것이 된다', async () => {
  await press('나이스 엑셀로 입력');
  await drop(await neisFile([NO3('02')]));
  await inCard('3번 노을찬', '자세히 고치기');
  await type(field('날짜'), '2026-12-03');
  saveFail = '연결이 끊겼습니다.';
  await press('서류 받고 선생님께 알리기');
  await until('기록은 아직 저장하지 못했습니다');
  saveFail = undefined;
  for (let i = 0; i < 2; i++) {
    const b = Array.from(document.querySelectorAll('button')).filter((x) => /보내기/.test(x.textContent || '') && !x.disabled).pop();
    if (b) act(() => b.click());
    await wait(5);
  }
  await until('앞에서 저장하지 못한 것까지');
  expect(log().map((a) => a.from)).toEqual(['2026-12-03']);
  // 닫히는 확인창이 사라질 때까지 바깥 단추는 눌리지 않는다
  for (let i = 0; i < 200 && document.querySelector('.ms-Dialog-main'); i++) await wait(5);
  await press('마치기');
  await until('나이스 엑셀로 입력');
  await press('나이스 엑셀로 입력');
  expect(card('3번 노을찬').textContent).toContain('고쳐서 받음');
  expect(ticked('3번 노을찬')).toBe(false);
});

it('나이스 엑셀: 받은 뒤 이어서 날짜를 고쳐도 원래 날이 새것으로 돌아오지 않는다', async () => {
  await press('나이스 엑셀로 입력');
  await drop(await neisFile([NO3('02')]));
  await inCard('3번 노을찬', '자세히 고치기');
  await press('서류만 받기');
  await until('출결 기록에 남겼습니다');
  await type(field('날짜'), '2026-12-03');
  await press('서류만 받기');
  await yes('앞 기록 고치기');
  await until('출결 기록에 남겼습니다');
  await wait(20);
  expect(log().map((a) => a.from)).toEqual(['2026-12-03']);
  await press('나이스 엑셀로 입력');
  expect(card('3번 노을찬').textContent).toContain('고쳐서 받음');
  expect(ticked('3번 노을찬')).toBe(false);
});

it('나이스 엑셀: 엑셀 화면에서 받은 기록을 출결 기록에서 다른 날로 고쳐도 원래 날은 꺼진 채 남는다', async () => {
  await press('나이스 엑셀로 입력');
  await drop(await neisFile([NO3('02')]));
  await press('질병 신고서 1장 받기');
  await until('출결 기록에도 남겼습니다');
  await press('출결 기록');
  await press('고치기');
  await type(field('날짜'), '2026-12-03');
  await press('서류만 받기');
  await until('출결 기록에 남겼습니다');
  expect(log().map((a) => a.from)).toEqual(['2026-12-03']);
  await press('나이스 엑셀로 입력');
  expect(ticked('3번 노을찬')).toBe(false);
});

it('나이스 엑셀: 자세히 고치기에서 한 건을 빼고 받으면 뺀 날은 받지 않은 것으로 켜진 채 남는다', async () => {
  await press('나이스 엑셀로 입력');
  await drop(await neisFile([NO3('02'), NO3('09')]));
  await inCard('3번 노을찬', '자세히 고치기');
  act(() => (document.querySelector('button[aria-label="2번째 건 빼기"]') as HTMLButtonElement).click());
  await press('서류만 받기');
  await until('출결 기록에 남겼습니다');
  expect(log().map((a) => a.from)).toEqual(['2026-12-02']);
  await press('나이스 엑셀로 입력');
  expect(card('3번 노을찬').textContent).not.toContain('고쳐서 받음');
  expect(ticked('3번 노을찬')).toBe(true);
  await press('질병 신고서 1장 받기');
  await until('출결 기록에도 남겼습니다');
  expect(log().map((a) => a.from).sort()).toEqual(['2026-12-02', '2026-12-09']);
});

it('나이스 엑셀: 날짜를 고쳐 받은 기록을 지우면 원래 날을 다시 받을 수 있다', async () => {
  await press('나이스 엑셀로 입력');
  await drop(await neisFile([NO3('02')]));
  await fixDay('3번 노을찬', '2026-12-03');
  expect(ticked('3번 노을찬')).toBe(false);
  await press('출결 기록');
  await press('지우기');
  await yes('지우기');
  await wait(20);
  expect(log()).toHaveLength(0);
  await press('나이스 엑셀로 입력');
  expect(ticked('3번 노을찬')).toBe(true);
});

it('나이스 엑셀: 두 건 가운데 고친 건의 기록만 지워도 그 원래 날을 다시 받을 수 있다', async () => {
  await press('나이스 엑셀로 입력');
  await drop(await neisFile([NO3('02'), NO3('09')]));
  await fixDay('3번 노을찬', '2026-12-03');
  expect(ticked('3번 노을찬')).toBe(false);
  await press('출결 기록');
  const row = Array.from(document.querySelectorAll('tr')).filter((x) => (x.textContent || '').indexOf('12/3(') >= 0)[0];
  act(() => (Array.from(row.querySelectorAll('button')).filter((b) => b.textContent === '지우기')[0] as HTMLButtonElement).click());
  await yes('지우기');
  await wait(20);
  expect(log().map((a) => a.from)).toEqual(['2026-12-09']);
  await press('나이스 엑셀로 입력');
  expect(ticked('3번 노을찬')).toBe(true);
});
