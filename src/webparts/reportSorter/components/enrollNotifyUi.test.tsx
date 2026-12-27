/**
 * @jest-environment jsdom
 */
/**
 * 학적변동 입력 › 이번에 기록한 학생(2회차 R2H-1·R2H-5). 엑셀 저장소·채팅은 가짜, 이름·메일은 지어낸 값.
 */
jest.setTimeout(30000);
jest.mock('uuid', () => ({ v4: () => 'u' }));
jest.mock('../services/enrollment', () => {
  const real = jest.requireActual('../services/enrollment');
  class FakeStore {
    public hide: string[] = [];
    public book = { driveId: 'd', itemId: 'i', webUrl: 'https://x', sheet: '2026학년도', headRow: 2, firstCol: 1, lastRow: 300, rows: [] as { row: number }[], sheets: ['2026학년도'], tables: [] };
    private next = 5;
    public load = async (): Promise<unknown> => this.book;
    public add = async (e: object): Promise<number> => {
      const row = this.next++;
      this.book.rows = this.book.rows.concat([{ ...e, row }]);
      return row;
    };
    public update = async (old: { row: number }, e?: object): Promise<void> => {
      this.book.rows = e ? this.book.rows.map((r) => (r.row === old.row ? { ...e, row: old.row } : r)) : this.book.rows.filter((r) => r.row !== old.row);
    };
    public isUnverified = (): boolean => false;
    public takeWarnings = (): string[] => [];
  }
  return { ...real, EnrollmentStore: FakeStore };
});
jest.mock('../services/teachers', () => ({
  ...jest.requireActual('../services/teachers'),
  loadTeacherList: async () => [
    { id: 't3', name: '담삼이', email: 't3@x.kr' },
    { id: 't4', name: '담사이', email: 't4@x.kr' }
  ]
}));

import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act } from 'react-dom/test-utils';
import { DEFAULT_CONFIG, IAppData } from '../services/config';
import { Graph } from '../services/graph';
import { EnrollmentView } from './EnrollmentView';

(globalThis as unknown as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;

const chats: { to: string; html: string }[] = [];
/** 다음 한 통은 간 뒤 답만 끊긴다 */
let cutOnce = false;
const graph = {
  canAskScopes: false,
  call: async () => Promise.reject(Object.assign(new Error('없음'), { status: 404 })),
  sendOneOnOne: async (_me: string, to: string, html: string) => {
    chats.push({ to, html });
    if (cutOnce) {
      cutOnce = false;
      throw Object.assign(new Error('Gateway Timeout'), { status: 504 });
    }
  }
} as unknown as Graph;
const config = DEFAULT_CONFIG;
const data = {
  driveId: 'd', rosterDriveId: 'd', students: [], rosterYear: 2026,
  homerooms: [
    { grade: 1, cls: 3, teacherName: '담삼이', teacherEmail: 't3@x.kr' },
    { grade: 1, cls: 4, teacherName: '담사이', teacherEmail: 't4@x.kr' }
  ],
  me: { id: 'me', displayName: '도라온', mail: 'me@x.kr', userPrincipalName: 'me@x.kr' },
  settings: { files: { enroll: 'https://x/enroll' }, enrollment: { managers: [{ name: '도라온', email: 'me@x.kr' }], channel: { teamId: 't', teamName: '팀', channelId: 'c', channelName: '채널' } } },
  settingsLoc: { driveId: 'd', path: '설정', folderId: 'F' }
} as unknown as IAppData;

const wait = async (): Promise<void> => {
  await act(async () => {
    await new Promise((resolve) => setTimeout(resolve, 30));
  });
};
let root: Root;
beforeEach(async () => {
  chats.length = 0;
  window.localStorage.clear();
  const box = document.createElement('div');
  document.body.appendChild(box);
  root = createRoot(box);
  await act(async () => {
    root.render(<EnrollmentView data={data} graph={graph} config={config} appName="편의 기능" onSettings={() => undefined} />);
  });
  await wait();
});
afterEach(() => {
  act(() => root.unmount());
  document.body.innerHTML = '';
});
const els = <T extends Element>(sel: string): T[] => Array.prototype.slice.call(document.body.querySelectorAll(sel));
const click = async (t: string, sel: string = 'button'): Promise<void> => {
  const b = els<HTMLButtonElement>(sel).filter((x) => (x.textContent || '').indexOf(t) >= 0)[0];
  if (!b || b.disabled) throw new Error(`누를 수 없음: ${t}\n${document.body.textContent}`);
  await act(async () => b.click());
  await wait();
};
const type = async (label: string, v: string): Promise<void> => {
  const l = els<HTMLLabelElement>('label').filter((x) => (x.textContent || '').indexOf(label) === 0)[0];
  const i = l.querySelector('input')!;
  await act(async () => {
    Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, 'value')!.set!.call(i, v);
    i.dispatchEvent(new Event('input', { bubbles: true }));
  });
};
const confirmIfAsked = async (t: string): Promise<void> => {
  if (els('[role=dialog],[role=alertdialog]').length) await click(t, '[role=dialog] button,[role=alertdialog] button');
};
const record = async (id: string, name: string): Promise<void> => {
  if (!els('label').some((x) => (x.textContent || '').indexOf('학번 *') === 0)) await click('입력', '[role=tab]');
  await type('학번', id);
  await type('성명', name);
  await click('엑셀에 기록');
  await confirmIfAsked('그래도 저장');
};
const doneList = (): string[] => els('label').map((x) => x.textContent || '').filter((x) => /^전입 · /.test(x));
const sendChat = async (): Promise<void> => {
  if (!els('button').some((b) => (b.textContent || '').indexOf('1:1 채팅 보내기') >= 0)) await click('담임·교과 선생님께 1:1로도');
  await click('1:1 채팅 보내기');
};
const editRow = async (): Promise<void> => {
  await click('현황', '[role=tab]');
  await click('✏️');
};

it('기록한 줄을 고치면 고친 반 담임께만 가고, 지우면 목록에서 빠진다(R2H-1)', async () => {
  await record('10307', '가람이');
  expect(doneList()).toHaveLength(1);
  expect(doneList()[0]).toContain('3반');
  await editRow();
  await type('학번', '10407');
  await click('고친 내용 저장');
  await confirmIfAsked('그래도 저장');
  expect(doneList()).toHaveLength(1);
  expect(doneList()[0]).toContain('4반');
  await sendChat();
  expect(chats.map((c) => c.to)).toEqual(['t4']);
  await editRow();
  await click('이 줄 지우기');
  await confirmIfAsked('지우기');
  expect(doneList()).toEqual([]);
});

it('1:1로 보낸 뒤 학생을 더 기록하면 새 학생 안내만 간다(R2H-5)', async () => {
  await record('10307', '가람이');
  await sendChat();
  expect(chats).toHaveLength(1);
  await record('10308', '나루이');
  expect(doneList()).toHaveLength(2);
  await sendChat();
  expect(chats).toHaveLength(2);
  expect(chats[1].to).toBe('t3');
  expect(chats[1].html).toContain('나루이');
  expect(chats[1].html).not.toContain('가람이');
});

it('응답이 끊겨 이미 갔을 수 있는 분은 화면을 옮겼다 와도 물은 뒤에만 다시 간다(R3G-1)', async () => {
  await record('10307', '가람이');
  cutOnce = true;
  await sendChat();
  expect(chats).toHaveLength(1);
  expect(document.body.textContent).toContain('담삼이(응답이 끊겼습니다. 이미 갔을 수 있습니다)');
  await click('현황', '[role=tab]');
  await click('입력', '[role=tab]');
  await sendChat();
  expect(chats).toHaveLength(1);
  expect(document.body.textContent).toContain('담삼이 선생님은 지난번에 응답이 끊겨 이미 받았을 수 있습니다');
  await confirmIfAsked('그래도 보내기');
  expect(chats).toHaveLength(2);
});

it('1:1 알림의 덧붙일 말은 학생을 더 기록해도 남고, 모두 보낸 뒤에는 비어 다음 학생 안내에 따라가지 않는다', async () => {
  const note = (): HTMLTextAreaElement => {
    const l = els<HTMLLabelElement>('label').filter((x) => (x.textContent || '').indexOf('덧붙일 말') === 0);
    return document.getElementById(l[l.length - 1].htmlFor) as HTMLTextAreaElement;
  };
  await record('10307', '가람이');
  await click('담임·교과 선생님께 1:1로도');
  await act(async () => {
    Object.getOwnPropertyDescriptor(window.HTMLTextAreaElement.prototype, 'value')!.set!.call(note(), '월요일부터 나옵니다');
    note().dispatchEvent(new Event('input', { bubbles: true }));
  });
  await record('10308', '나루이');
  await sendChat();
  expect(chats).toHaveLength(1);
  expect(chats[0].html).toContain('월요일부터 나옵니다');
  expect(note().value).toBe('');
  await record('10309', '다솔이');
  await sendChat();
  expect(chats).toHaveLength(2);
  expect(chats[1].html).not.toContain('월요일부터 나옵니다');
});
