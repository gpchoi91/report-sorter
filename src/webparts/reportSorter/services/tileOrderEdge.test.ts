/**
 * 처음 화면 타일 순서 바꾸기(선생님별, 타일을 바로 끌기) 오류 상황 시험.
 * 화면(ReportSorter.tsx)이 쓰는 순수 함수들을 같은 차례로 엮어 본다. 화면 상황(S..)은 /tmp/test-order 의 Playwright.
 */
import { dropIndex, dropIndexGrid, gridColumns, moveAmong, reorder, IBox } from './order';
import { cleanKeys, homeOrder } from './homeTiles';
import { orderFeatures } from './config';

interface IF {
  key: string;
}
const KEYS = ['chat', 'classChange', 'upload', 'homeroom', 'lookup', 'schedule', 'enrollment', 'duty', 'circular', 'rooms', 'survey'];
const FEATURES: IF[] = [...KEYS, 'admin'].map((key) => ({ key }));

interface IHome {
  /** 화면에 보이는 타일(⚙️ 관리 포함) */
  shown: string[];
  /** 끌 수 있는 타일 */
  drag: string[];
  /** 저장할 전체 순서 */
  full: string[];
  move(a: number, b: number): string[];
}

/** ReportSorter.tsx 의 ordered → features → fullKeys → dragTiles → moveTile 과 같은 계산 */
function home(opts: { features?: IF[]; adminOrder?: unknown; my?: unknown; adminHidden?: string[]; myHidden?: unknown; admin?: boolean }): IHome {
  const feats = opts.features || FEATURES;
  const myOrder = cleanKeys(opts.my);
  const myHidden = cleanKeys(opts.myHidden);
  const adminHidden = opts.adminHidden || [];
  const ordered = [...orderFeatures(feats.filter((f) => f.key !== 'admin'), opts.adminOrder as string[] | undefined), ...feats.filter((f) => f.key === 'admin')];
  const features = homeOrder(ordered, myOrder).filter((f) => (f.key === 'admin' ? opts.admin !== false : adminHidden.indexOf(f.key) < 0));
  const full = orderFeatures(ordered.filter((f) => f.key !== 'admin'), myOrder).map((f) => f.key);
  const shown = features.filter((f) => myHidden.indexOf(f.key) < 0).map((f) => f.key);
  const drag = shown.filter((k) => k !== 'admin');
  return { shown, drag, full, move: (a, b) => moveAmong(full, drag, a, b) };
}

const box = (i: number, cols = 3): IBox => ({ left: (i % cols) * 110, top: Math.floor(i / cols) * 90, width: 100, height: 80 });

describe('처음 화면 타일 순서 바꾸기: 저장된 내 순서 읽기', () => {
  test('O01 저장된 것이 없으면 관리자(기본) 순서, ⚙️ 관리는 끝', () => {
    const h = home({});
    expect(h.shown).toEqual([...KEYS, 'admin']);
    expect(h.drag).toEqual(KEYS);
  });
  test('O02 깨진 값(글자·숫자·객체·null)은 빈 순서로', () => {
    ['chat', 5, {}, null, undefined, true, { length: 2, 0: 'duty', 1: 'chat' }].forEach((raw) => {
      expect(cleanKeys(raw)).toEqual([]);
      expect(home({ my: raw }).shown).toEqual([...KEYS, 'admin']);
    });
  });
  test('O03 배열 안의 숫자·빈 글자·null·객체·배열은 버림', () => {
    expect(cleanKeys(['duty', 3, '', null, undefined, {}, ['chat'], 'chat'])).toEqual(['duty', 'chat']);
    expect(home({ my: ['duty', 3, '', null, {}, 'chat'] }).drag.slice(0, 3)).toEqual(['duty', 'chat', 'classChange']);
  });
  test('O04 같은 키가 겹치면 처음 것만', () => {
    expect(cleanKeys(['rooms', 'chat', 'rooms', 'chat', 'rooms'])).toEqual(['rooms', 'chat']);
    const h = home({ my: ['rooms', 'chat', 'rooms'] });
    expect(h.drag.filter((k) => k === 'rooms')).toHaveLength(1);
    expect(h.drag).toHaveLength(KEYS.length);
  });
  test('O05 없는 키(지워진 기능)는 무시하고 나머지 순서는 그대로', () => {
    const h = home({ my: ['gone1', 'survey', 'gone2', 'chat'] });
    expect(h.drag.slice(0, 2)).toEqual(['survey', 'chat']);
    expect(h.drag).toHaveLength(KEYS.length);
    expect(h.full.indexOf('gone1')).toBe(-1);
  });
  test("O06 내 순서에 'admin'이 맨 앞에 있어도 ⚙️ 관리는 늘 끝", () => {
    const h = home({ my: ['admin', 'survey', 'chat'] });
    expect(h.shown[h.shown.length - 1]).toBe('admin');
    expect(h.shown.slice(0, 2)).toEqual(['survey', 'chat']);
    expect(h.full.indexOf('admin')).toBe(-1);
  });
  test("O07 관리자 순서에 'admin'·없는 키·겹침이 있어도 ⚙️ 관리는 끝, 타일은 한 번씩", () => {
    const h = home({ adminOrder: ['admin', 'zzz', 'rooms', 'rooms', 'duty'] });
    expect(h.shown.slice(0, 2)).toEqual(['rooms', 'duty']);
    expect(h.shown[h.shown.length - 1]).toBe('admin');
    expect(new Set(h.shown).size).toBe(h.shown.length);
  });
  test('O08 관리자 순서가 배열이 아니어도(글자·숫자·객체) 멈추지 않고 타일은 모두 한 번씩', () => {
    ['duty,chat', 7, {}, true].forEach((raw) => {
      const h = home({ adminOrder: raw });
      expect(h.shown.slice().sort()).toEqual([...KEYS, 'admin'].sort());
      expect(h.shown[h.shown.length - 1]).toBe('admin');
    });
  });
  test('O09 대소문자가 다른 키(Chat)는 없는 키로 본다', () => {
    expect(home({ my: ['Chat', 'duty'] }).drag[0]).toBe('duty');
  });
  test('O10 내 순서에 일부만 있으면 나머지는 관리자 순서대로 뒤에', () => {
    const h = home({ adminOrder: ['survey', 'rooms', 'circular'], my: ['duty'] });
    expect(h.drag.slice(0, 4)).toEqual(['duty', 'survey', 'rooms', 'circular']);
  });
});

describe('처음 화면 타일 순서 바꾸기: 기능 추가·삭제·관리자 순서 변경', () => {
  test('O11 새 기능이 생기면 내 순서 뒤(⚙️ 관리 앞)에 붙는다', () => {
    const my = home({}).move(10, 0); // 모든 키가 저장됨
    const h = home({ features: [...KEYS, 'newThing', 'admin'].map((key) => ({ key })), my });
    expect(h.drag[0]).toBe('survey');
    expect(h.shown.slice(-2)).toEqual(['newThing', 'admin']);
  });
  test('O12 새 기능이 목록 가운데에 끼어 생겨도 내 순서는 안 흔들림', () => {
    const my = ['duty', 'chat'];
    const feats = ['chat', 'newThing', ...KEYS.slice(1), 'admin'].map((key) => ({ key }));
    const h = home({ features: feats, my });
    expect(h.drag.slice(0, 3)).toEqual(['duty', 'chat', 'newThing']);
  });
  test('O13 기능이 없어진 뒤 옮기면 저장 값에서 그 키가 사라진다(쓰레기 안 쌓임)', () => {
    const feats = FEATURES.filter((f) => f.key !== 'rooms');
    const h = home({ features: feats, my: ['rooms', 'survey', 'chat'] });
    const next = h.move(0, 1);
    expect(next.indexOf('rooms')).toBe(-1);
    expect(next.slice(0, 2)).toEqual(['chat', 'survey']);
    expect(next).toHaveLength(KEYS.length - 1);
  });
  test('O14 내 순서가 없으면 관리자 순서가 바뀌는 대로 따라간다', () => {
    expect(home({ adminOrder: ['survey', 'duty'] }).drag.slice(0, 2)).toEqual(['survey', 'duty']);
    expect(home({ adminOrder: ['duty', 'survey'] }).drag.slice(0, 2)).toEqual(['duty', 'survey']);
  });
  test('O15 한 번 옮긴 뒤에는 관리자가 순서를 바꿔도 내 순서 그대로', () => {
    const my = home({ adminOrder: ['survey', 'duty'] }).move(0, 1);
    const h = home({ adminOrder: KEYS.slice().reverse(), my });
    expect(h.drag).toEqual(my);
  });
  test('O16 옮겼다가 제자리로 되돌리면 보이는 순서는 처음과 같다', () => {
    const h0 = home({});
    const my1 = h0.move(2, 7);
    const h1 = home({ my: my1 });
    const my2 = h1.move(7, 2);
    expect(home({ my: my2 }).drag).toEqual(h0.drag);
  });
  test('O17 학교 기본 순서로(빈 순서 저장) 뒤에는 다시 관리자 순서', () => {
    const my = home({ adminOrder: ['duty'] }).move(0, 5);
    expect(home({ adminOrder: ['duty'], my }).drag[0]).not.toBe('duty');
    expect(home({ adminOrder: ['duty'], my: [] }).drag[0]).toBe('duty');
  });
});

describe('처음 화면 타일 순서 바꾸기: 숨긴 기능 사이로 옮기기', () => {
  test('O18 내가 숨긴 기능은 끌 목록에 없고, 옮겨도 전체 순서에서 자리를 지킨다', () => {
    const h = home({ myHidden: ['classChange', 'upload'] });
    expect(h.drag.indexOf('classChange')).toBe(-1);
    const next = h.move(0, 1); // chat → homeroom 뒤
    expect(next.slice(0, 4)).toEqual(['classChange', 'upload', 'homeroom', 'chat']);
    // 숨김을 풀면 숨겼던 것이 원래 이웃 곁에 그대로
    expect(home({ my: next }).drag.slice(0, 4)).toEqual(['classChange', 'upload', 'homeroom', 'chat']);
  });
  test('O19 관리자가 숨긴 기능 사이로 옮겨도 보이는 순서는 끈 그대로', () => {
    const h = home({ adminHidden: ['upload', 'lookup', 'duty'] });
    for (let a = 0; a < h.drag.length; a++)
      for (let b = 0; b < h.drag.length; b++) {
        const next = h.move(a, b);
        expect(home({ adminHidden: ['upload', 'lookup', 'duty'], my: next }).drag).toEqual(reorder(h.drag, a, b));
      }
  });
  test('O20 어떤 숨김 조합·어떤 옮김에서도: 보이는 순서 = 끈 결과, 키는 잃지도 겹치지도 않음(무작위 300회)', () => {
    let seed = 7;
    const rnd = (n: number): number => {
      seed = (seed * 1103515245 + 12345) & 0x7fffffff;
      return seed % n;
    };
    for (let t = 0; t < 300; t++) {
      const adminHidden = KEYS.filter(() => rnd(4) === 0);
      const myHidden = KEYS.filter(() => rnd(4) === 0);
      const my = KEYS.filter(() => rnd(2) === 0).sort(() => rnd(3) - 1);
      const h = home({ adminHidden, myHidden, my });
      if (h.drag.length < 2) continue;
      const a = rnd(h.drag.length);
      const b = rnd(h.drag.length);
      const next = h.move(a, b);
      expect(next.slice().sort()).toEqual(KEYS.slice().sort());
      expect(home({ adminHidden, myHidden, my: next }).drag).toEqual(reorder(h.drag, a, b));
    }
  });
  test('O21 숨김 목록이 깨져 있어도(숫자·없는 키·admin) 멈추지 않음. admin 은 숨김 목록에 있으면 타일이 안 보임', () => {
    const h = home({ myHidden: [1, 'nope', 'chat', 'chat'] });
    expect(h.drag.indexOf('chat')).toBe(-1);
    expect(h.drag).toHaveLength(KEYS.length - 1);
    expect(home({ myHidden: 'chat' }).drag).toEqual(KEYS);
  });
  test('O22 관리자가 아니면 ⚙️ 관리 타일이 없고 끌 목록은 같다', () => {
    const h = home({ admin: false });
    expect(h.shown).toEqual(KEYS);
    expect(h.drag).toEqual(KEYS);
  });
});

describe('처음 화면 타일 순서 바꾸기: moveAmong·reorder 끝 값', () => {
  test('O23 범위를 벗어난 번호(음수·개수 이상·NaN)는 그대로(같은 배열)', () => {
    const full = ['a', 'b', 'c'];
    expect(moveAmong(full, full, -1, 1)).toBe(full);
    expect(moveAmong(full, full, 0, 3)).toBe(full);
    expect(moveAmong(full, full, 3, 0)).toBe(full);
    expect(moveAmong(full, full, 1, 1)).toBe(full);
    expect(moveAmong(full, full, NaN, 1).slice().sort()).toEqual(['a', 'b', 'c']);
    expect(moveAmong(full, full, 0, NaN).slice().sort()).toEqual(['a', 'b', 'c']);
    expect(reorder(full, 0, NaN).slice().sort()).toEqual(['a', 'b', 'c']);
  });
  test('O24 타일 0·1개: 옮길 것이 없어 그대로', () => {
    expect(moveAmong([], [], 0, 0)).toEqual([]);
    expect(moveAmong(['a'], ['a'], 0, 0)).toEqual(['a']);
    expect(moveAmong(['a', 'h'], ['a'], 0, 1)).toEqual(['a', 'h']);
  });
  test('O25 타일 2개: 앞뒤 바꾸기', () => {
    expect(moveAmong(['a', 'b'], ['a', 'b'], 0, 1)).toEqual(['b', 'a']);
    expect(moveAmong(['a', 'b'], ['a', 'b'], 1, 0)).toEqual(['b', 'a']);
  });
  test('O26 보이는 목록에 전체에 없는 키가 있으면 옮기지 않음', () => {
    const full = ['a', 'b'];
    expect(moveAmong(full, ['a', 'x'], 0, 1)).toBe(full);
    expect(moveAmong(full, ['x', 'a'], 0, 1)).toBe(full);
  });
  test('O27 원래 배열은 바꾸지 않는다(취소 때 되돌릴 값이 상하지 않게)', () => {
    const full = ['a', 'b', 'c', 'd'];
    const copy = full.slice();
    moveAmong(full, full, 0, 3);
    reorder(full, 3, 0);
    expect(full).toEqual(copy);
  });
  test('O28 빠르게 100번 이어 옮겨도 키를 잃거나 겹치지 않음', () => {
    let my: string[] = [];
    for (let t = 0; t < 100; t++) {
      const h = home({ my, myHidden: ['duty'] });
      my = h.move(t % h.drag.length, (t * 7 + 3) % h.drag.length);
      expect(my.slice().sort()).toEqual(KEYS.slice().sort());
    }
  });
});

describe('처음 화면 타일 순서 바꾸기: 바둑판 놓을 자리', () => {
  const boxes = [0, 1, 2, 3, 4].map((i) => box(i));
  test('O29 마지막 줄 빈자리(마지막 칸 오른쪽)는 맨 끝', () => {
    expect(dropIndexGrid(boxes, 300, 130, 0)).toBe(4);
    expect(dropIndexGrid(boxes, 221, 170, 0)).toBe(4);
  });
  test('O30 제자리 위에서는 제자리', () => {
    for (let i = 0; i < 5; i++) expect(dropIndexGrid(boxes, box(i).left + 50, box(i).top + 40, i)).toBe(i);
  });
  test('O31 칸이 하나도 없거나 모두 사라졌으면 제자리(from)', () => {
    expect(dropIndexGrid([], 10, 10, 2)).toBe(2);
    expect(dropIndexGrid([undefined, undefined], 10, 10, 1)).toBe(1);
    expect(dropIndexGrid([{ left: 0, top: 0, width: 0, height: 0 }], 10, 10, 0)).toBe(0);
  });
  test('O32 좌표가 NaN·Infinity 여도 0..n-1 안의 번호', () => {
    [NaN, Infinity, -Infinity].forEach((v) => {
      const a = dropIndexGrid(boxes, v, 40, 1);
      const b = dropIndexGrid(boxes, 50, v, 1);
      [a, b].forEach((r) => {
        expect(r).toBeGreaterThanOrEqual(0);
        expect(r).toBeLessThan(5);
      });
    });
  });
  test('O33 타일 1개·2개·11개 바둑판', () => {
    expect(dropIndexGrid([box(0)], 999, 999, 0)).toBe(0);
    expect(dropIndexGrid([box(0), box(1)], 160, 40, 0)).toBe(1);
    const b11 = KEYS.map((_, i) => box(i, 4));
    expect(gridColumns(b11)).toBe(4);
    expect(dropIndexGrid(b11, 5, 5, 10)).toBe(0);
    expect(dropIndexGrid(b11, 430, 220, 0)).toBe(10); // 마지막 줄 빈자리
    expect(dropIndexGrid(b11, 380, 130, 0)).toBe(7);
  });
  test('O34 줄 칸 수: 한 칸(휴대폰)·사라진 칸·높이 0', () => {
    expect(gridColumns([0, 1, 2].map((i) => box(i, 1)))).toBe(1);
    expect(gridColumns([undefined, box(0), box(1)])).toBe(2);
    expect(gridColumns([{ left: 0, top: 0, width: 10, height: 0 }])).toBe(1);
    expect(gridColumns([undefined])).toBe(1);
  });
  test('O35 줄마다 높이가 달라(긴 설명) 첫 줄 칸의 top 이 조금(4px 미만) 어긋나도 같은 줄로', () => {
    const b = [box(0), { ...box(1), top: 3 }, { ...box(2), top: -3 }, box(3)];
    expect(gridColumns(b)).toBe(3);
  });
});

describe('다른 화면 세로 목록 끌기(회귀)', () => {
  test('O36 세로 목록 dropIndex: 맨 위·맨 아래·제자리', () => {
    const mids = [10, 30, 50];
    expect(dropIndex(mids, -100, 2)).toBe(0);
    expect(dropIndex(mids, 1000, 0)).toBe(2);
    expect(dropIndex(mids, 30, 1)).toBe(1);
    expect(dropIndex(mids, NaN, 1)).toBe(0);
  });
  test('O37 reorder: 한 줄·빈 목록·끝 넘김', () => {
    const one = ['a'];
    expect(reorder(one, 0, 0)).toBe(one);
    expect(reorder([], 0, 1)).toEqual([]);
    expect(reorder(['a', 'b', 'c'], 2, 3)).toEqual(['a', 'b', 'c']);
    expect(reorder(['a', 'b', 'c'], 0, 2)).toEqual(['b', 'c', 'a']);
  });
});
