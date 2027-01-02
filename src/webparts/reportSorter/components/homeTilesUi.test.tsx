/**
 * @jest-environment jsdom
 */
/** 처음 화면 타일(2.4.41): 화살표로 묶음 건너가기, 묶음 이름, 회색 타일, 기능 찾기 */
import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act } from 'react-dom/test-utils';
import { ArrangeGroups, Finder, ITile } from './HomeTiles';
import { IHomePrefs, moveTile, schoolOrder } from '../services/homeGroups';

(globalThis as unknown as { IS_REACT_ACT_ENVIRONMENT: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
let host: HTMLDivElement;
let root: Root;
beforeEach(() => {
  host = document.createElement('div');
  document.body.appendChild(host);
  root = createRoot(host);
});
afterEach(async () => {
  await act(async () => root.unmount());
  host.remove();
});

const KEYS = ['chat', 'myclass', 'lookup', 'duty', 'rooms', 'enrollment', 'admin'];
const tile = (key: string): ITile => ({ key, icon: '📘', title: `기능 ${key}`, who: '', desc: '설명', color: '#27639f' });
const said: string[] = [];

/** ReportSorter처럼 옮긴 결과를 저장해 다시 그린다 */
function Box({ seen }: { seen: (p: { order: string[]; prefs: IHomePrefs }) => void }): React.ReactElement {
  const school = schoolOrder(KEYS.map((key) => ({ key }))).map((t) => t.key);
  const [order, setOrder] = React.useState<string[]>([]);
  const [prefs, setPrefs] = React.useState<IHomePrefs>({ place: {}, names: {} });
  seen({ order, prefs });
  const at = order.length ? order : school;
  return (
    <ArrangeGroups
      tiles={at.map(tile)}
      prefs={prefs}
      zoom={1}
      buttons={null}
      onGroups={(o) => setPrefs({ ...prefs, order: o })}
      onMove={(groups, key, to, i) => {
        const r = moveTile(groups, key, to, i, at, school, prefs.place || {});
        setOrder(r.order);
        setPrefs({ ...prefs, place: r.place });
      }}
      onName={(id, name) => setPrefs({ ...prefs, names: { ...prefs.names, [id]: name } })}
      onSay={(t) => said.push(t)}
    />
  );
}
const click = async (sel: string): Promise<void> => {
  await act(async () => host.querySelector<HTMLButtonElement>(sel)!.click());
};
const group = (id: string): string[] => Array.from(host.querySelectorAll(`[data-group="${id}"] [data-key]`)).map((e) => e.getAttribute('data-key')!);

describe('순서 바꾸기', () => {
  let last: { order: string[]; prefs: IHomePrefs };
  beforeEach(async () => {
    said.length = 0;
    await act(async () => root.render(<Box seen={(p) => { last = p; }} />));
  });

  it('묶음 끝에서 화살표를 더 누르면 다음 묶음으로 건너가고, 되돌리면 저장한 것이 빈다', async () => {
    expect(group('study')).toEqual(['myclass', 'lookup']);
    await click('[data-step="lookup:1"]');
    expect(group('study')).toEqual(['myclass']);
    expect(group('mine')).toEqual(['lookup', 'duty', 'rooms']);
    expect(last.prefs.place).toEqual({ lookup: 'mine' });
    expect(said[0]).toBe('‘기능 lookup’을(를) ‘수업과 학생’에서 ‘내 업무’ 묶음으로 옮겼습니다. 3개 중 1번째입니다.');
    expect((document.activeElement as HTMLElement).getAttribute('data-step')).toBe('lookup:1');
    await click('[data-step="lookup:-1"]');
    expect(group('study')).toEqual(['myclass', 'lookup']);
    expect(last.order).toEqual([]);
    expect(last.prefs.place).toEqual({});
  });

  it('맨 처음과 맨 끝의 화살표는 눌리지 않고, 맨 위 큰 칸과 관리는 옮길 수 없다', () => {
    expect(host.querySelector<HTMLButtonElement>('[data-step="myclass:-1"]')!.disabled).toBe(true);
    expect(host.querySelector<HTMLButtonElement>('[data-step="enrollment:1"]')!.disabled).toBe(true);
    ['chat', 'admin'].forEach((k) => expect(host.querySelector(`[data-key="${k}"]`)).toBeNull());
  });

  it('비운 묶음은 남아 있고 그 안으로 다시 넣을 수 있다', async () => {
    await click('[data-step="enrollment:-1"]');
    expect(group('charge')).toEqual([]);
    expect(host.querySelector('[data-group="charge"]')!.textContent).toContain('빈 묶음입니다');
    await click('[data-step="enrollment:1"]');
    expect(group('charge')).toEqual(['enrollment']);
  });

  it('묶음 순서를 바꾼다', async () => {
    await click('[data-group="mine"] [data-group-move="up"]');
    expect(Array.from(host.querySelectorAll('[data-group]')).map((e) => e.getAttribute('data-group'))).toEqual(['mine', 'study', 'charge']);
  });

  it('화살표 글쇠로도 옮긴다', async () => {
    const grip = host.querySelector<HTMLElement>('[data-grip="lookup"]')!;
    await act(async () => { grip.dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowRight', bubbles: true })); });
    expect(group('mine')[0]).toBe('lookup');
  });
});

describe('기능 찾기', () => {
  it('하려는 일로도 찾고, 멈춘 기능은 눌러도 열리지 않는다', async () => {
    const open: string[] = [];
    const tiles: ITile[] = [tile('myclass'), { ...tile('rooms'), state: 'paused', note: '잠시 멈춤' }];
    await act(async () => root.render(<Finder tiles={tiles} small={false} prefs={{}} onPick={(k) => open.push(k)} />));
    expect(host.querySelector('[data-tile="rooms"]')!.tagName).toBe('DIV');
    expect(host.textContent).toContain('점검 중');
    const input = host.querySelector('input')!;
    const type = async (v: string): Promise<void> => {
      await act(async () => {
        Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(input, v);
        input.dispatchEvent(new Event('input', { bubbles: true }));
      });
    };
    const enter = async (): Promise<void> => { await act(async () => { input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true })); }); };
    await type('과학실');
    expect(host.textContent).toContain('찾은 기능 1개');
    await enter();
    expect(open).toEqual([]);
    await type('결석');
    await enter();
    expect(open).toEqual(['myclass']);
  });
});
