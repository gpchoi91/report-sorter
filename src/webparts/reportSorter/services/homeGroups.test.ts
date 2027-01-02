/** 처음 화면의 묶음(2.4.41): 기본 차례, 저장한 순서·숨김과 함께 쓰기, 다른 묶음으로 옮기기, 묶음 이름, 학교 기본 순서로 */
import { HOME_GROUPS, canMove, cleanGroupNames, cleanPlace, groupTiles, homeGroupOf, IHomePrefs, moveTile, schoolOrder, soloTiles } from './homeGroups';
import { cleanKeys, homeOrder } from './homeTiles';
import { orderFeatures } from './config';
import { TEXT_SIZES, textSizeOf } from './textSize';
import { GUIDES, GUIDE_HINTS, guideHint, ITexts } from './guides';

const ALL = ['chat', 'classChange', 'upload', 'volunteer', 'myclass', 'lookup', 'schedule', 'enrollment', 'duty', 'rooms', 'training', 'm365', 'ttMake', 'classAssign'];
const T = (keys: string[]): { key: string }[] => keys.map((key) => ({ key }));
const keysOf = (l: { key: string }[]): string[] => l.map((t) => t.key);

/** ReportSorter가 하는 차례 그대로: 학교 순서 → 내 순서 → 보이는 것만 → 묶음 */
function screen(opts: { my?: unknown; school?: string[]; hide?: string[]; admin?: boolean; prefs?: IHomePrefs; depts?: string[] } = {}) {
  const ordered = schoolOrder(T(ALL), opts.school).concat(T(['admin']));
  const my = cleanKeys(opts.my);
  const shown = homeOrder(ordered, my).filter((t) => (t.key === 'admin' ? !!opts.admin : (opts.hide || []).indexOf(t.key) < 0));
  const tiles = shown.concat(T((opts.depts || []).map((d) => `dept:${d}`))).concat(T(['weekly']));
  const school = ordered.filter((t) => t.key !== 'admin').map((t) => t.key);
  const full = orderFeatures(T(school), my).map((t) => t.key);
  const prefs = opts.prefs || {};
  const view = (p: IHomePrefs = prefs, empty = false): { [id: string]: string[] } => {
    const out: { [id: string]: string[] } = {};
    groupTiles(tiles, p, empty).forEach((g) => (out[g.id] = keysOf(g.list)));
    return out;
  };
  const move = (key: string, to: string, i: number): { order: string[]; place: { [k: string]: string } } => moveTile(groupTiles(tiles, prefs, true), key, to, i, full, school, cleanPlace(prefs.place));
  return { tiles, view, move, full, school };
}

describe('기본 묶음과 차례', () => {
  it('사용자가 정한 차례 그대로 나온다', () => {
    const s = screen({ admin: true });
    expect(keysOf(soloTiles(s.tiles))).toEqual(['chat', 'weekly']);
    expect(s.view()).toEqual({
      study: ['myclass', 'lookup', 'schedule', 'volunteer', 'upload'],
      mine: ['duty', 'training', 'rooms'],
      charge: ['enrollment', 'classChange', 'ttMake', 'classAssign', 'm365', 'admin']
    });
    expect(groupTiles(s.tiles).map((g) => g.name)).toEqual(['수업과 학생', '내 업무', '담당 업무']);
  });
  it('부서가 하나면 맨 위 큰 칸, 여럿이면 부서 공간 묶음', () => {
    expect(keysOf(soloTiles(screen({ depts: ['a'] }).tiles))).toEqual(['chat', 'dept:a', 'weekly']);
    expect(screen({ depts: ['a'] }).view().dept).toBeUndefined();
    const two = screen({ depts: ['a', 'b'] });
    expect(keysOf(soloTiles(two.tiles))).toEqual(['chat', 'weekly']);
    expect(two.view().dept).toEqual(['dept:a', 'dept:b']);
  });
  it('묶음에 적지 않은 새 기능도 사라지지 않는다(그 밖)', () => {
    const g = groupTiles(T(['myclass', 'brandNew']));
    expect(g.map((x) => [x.id, x.name, keysOf(x.list)])).toEqual([['study', '수업과 학생', ['myclass']], ['etc', '그 밖', ['brandNew']]]);
  });
  it('관리자가 정한 학교 순서는 묶음 안 차례로 쓰인다', () => {
    const s = screen({ school: ['rooms', 'upload', 'duty', 'myclass'] });
    expect(s.view().study).toEqual(['upload', 'myclass', 'lookup', 'schedule', 'volunteer']);
    expect(s.view().mine).toEqual(['rooms', 'duty', 'training']);
  });
});

describe('전에 저장한 것과 함께 쓰기(권한은 그대로)', () => {
  it('2.4.40까지 저장한 내 순서는 묶음 안 차례로 이어진다', () => {
    const s = screen({ my: ['rooms', 'upload', 'chat', 'schedule', 'duty', 'myclass'] });
    expect(s.view().study.slice(0, 3)).toEqual(['upload', 'schedule', 'myclass']);
    expect(s.view().mine.slice(0, 2)).toEqual(['rooms', 'duty']);
  });
  it('숨긴 기능과 권한 없는 기능은 어느 묶음으로 옮겨 두었어도 나타나지 않는다', () => {
    const place = { ttMake: 'study', lookup: 'mine' };
    const s = screen({ hide: ['ttMake', 'lookup', 'm365'], prefs: { place } });
    const all = Object.values(s.view()).reduce((a, b) => a.concat(b), []);
    ['ttMake', 'lookup', 'm365', 'admin'].forEach((k) => expect(all).not.toContain(k));
  });
  it('묶음으로 나누기 전과 나눈 뒤에 보이는 기능이 똑같다(섞어 본 200가지)', () => {
    let seed = 7;
    const rnd = (n: number): number => ((seed = (seed * 1103515245 + 12345) % 2147483648) % n);
    for (let n = 0; n < 200; n++) {
      const hide = ALL.filter(() => rnd(3) === 0);
      const place: { [k: string]: string } = {};
      ALL.forEach((k) => { if (rnd(3) === 0) place[k] = ['study', 'mine', 'charge', 'dept', 'nope'][rnd(5)]; });
      const s = screen({ hide, admin: rnd(2) === 0, depts: ['a', 'b', 'c'].slice(0, rnd(4)), my: ALL.slice().sort(() => rnd(3) - 1), prefs: { place, order: ['mine', 'x', 'study'], names: { mine: '담당 업무' } } });
      const got = Object.values(s.view()).reduce((a, b) => a.concat(b), keysOf(soloTiles(s.tiles)));
      expect(got.slice().sort()).toEqual(keysOf(s.tiles).sort());
    }
  });
});

describe('기능 옮기기', () => {
  it('다른 묶음의 원하는 자리로 간다', () => {
    const s = screen();
    const r = s.move('rooms', 'study', 1);
    expect(r.place).toEqual({ rooms: 'study' });
    expect(screen({ my: r.order, prefs: { place: r.place } }).view().study).toEqual(['myclass', 'rooms', 'lookup', 'schedule', 'volunteer', 'upload']);
    expect(screen({ my: r.order, prefs: { place: r.place } }).view().mine).toEqual(['duty', 'training']);
  });
  it('되돌려 놓으면 저장한 것이 비어 학교 기본을 다시 따라간다', () => {
    const a = screen().move('rooms', 'study', 1);
    const b = screen({ my: a.order, prefs: { place: a.place } }).move('rooms', 'mine', 2);
    expect(b).toEqual({ order: [], place: {} });
  });
  it('숨긴 기능은 자리를 지켰다가 다시 켜면 그 자리에 나온다', () => {
    const s = screen({ hide: ['lookup'] });
    const r = s.move('upload', 'study', 0);
    expect(r.order).toContain('lookup');
    const back = screen({ my: r.order, prefs: { place: r.place } });
    expect(back.view().study).toEqual(['upload', 'myclass', 'lookup', 'schedule', 'volunteer']);
  });
  it('묶음을 비우면 처음 화면에서는 숨고, 순서 바꾸기에서는 남아 다시 넣을 수 있다', () => {
    let order: string[] = [];
    let place: { [k: string]: string } = {};
    ['duty', 'training', 'rooms'].forEach((k) => {
      const r = screen({ my: order, prefs: { place } }).move(k, 'study', 99);
      order = r.order;
      place = r.place;
    });
    const s = screen({ my: order, prefs: { place } });
    expect(s.view().mine).toBeUndefined();
    expect(s.view().study.slice(-3)).toEqual(['duty', 'training', 'rooms']);
    expect(s.view({ place }, true).mine).toEqual([]);
    const back = s.move('enrollment', 'mine', 0);
    expect(screen({ my: back.order, prefs: { place: back.place } }).view().mine).toEqual(['enrollment']);
  });
  it('채팅·주간·부서·관리는 옮기지 않고, 깨진 저장 값은 버린다', () => {
    ['chat', 'weekly', 'dept:a', 'admin'].forEach((k) => expect(canMove(k)).toBe(false));
    expect(cleanPlace({ chat: 'mine', admin: 'mine', 'dept:a': 'mine', rooms: 'nope', duty: 3, lookup: 'study', upload: 'mine' })).toEqual({ upload: 'mine' });
    [undefined, null, 'x', 3, ['a']].forEach((v) => expect(cleanPlace(v)).toEqual({}));
  });
  it('관리 타일은 담당 업무에서 늘 맨 끝', () => {
    const s = screen({ admin: true });
    const r = s.move('rooms', 'charge', 99);
    expect(screen({ admin: true, my: r.order, prefs: { place: r.place } }).view().charge.slice(-2)).toEqual(['rooms', 'admin']);
  });
  it('아무렇게나 300번 옮겨도 기능이 없어지거나 둘이 되지 않는다', () => {
    let seed = 99;
    const rnd = (n: number): number => ((seed = (seed * 1103515245 + 12345) % 2147483648) % n);
    let order: string[] = [];
    let place: { [k: string]: string } = {};
    const hide = ['m365', 'lookup'];
    for (let n = 0; n < 300; n++) {
      const s = screen({ my: order, hide, prefs: { place } });
      const can = keysOf(s.tiles).filter(canMove);
      const key = can[rnd(can.length)];
      const to = HOME_GROUPS[rnd(3)].id;
      const len = (s.view({ place }, true)[to] || []).filter((k) => k !== key).length;
      const i = rnd(len + 1);
      const r = s.move(key, to, i);
      order = r.order;
      place = r.place;
      if (order.length) expect(order.slice().sort()).toEqual(ALL.slice().sort());
      const after = screen({ my: order, hide, prefs: { place } });
      expect(after.view({ place }, true)[to][i]).toBe(key);
      expect(keysOf(after.tiles).sort()).toEqual(keysOf(s.tiles).sort());
    }
  });
});

describe('묶음 이름과 묶음 순서', () => {
  it('이름을 바꾸거나 두 묶음 이름이 같아도 기능은 섞이지 않는다', () => {
    const s = screen({ prefs: { names: { study: '내 업무', mine: '내 업무' } } });
    const g = groupTiles(s.tiles, { names: { study: '내 업무', mine: '내 업무' } });
    expect(g.map((x) => x.name)).toEqual(['내 업무', '내 업무', '담당 업무']);
    expect(g.map((x) => x.id)).toEqual(['study', 'mine', 'charge']);
    expect(keysOf(g[0].list)).toEqual(screen().view().study);
  });
  it('비운 이름은 원래 이름, 긴 이름은 20자까지, 깨진 값은 버린다', () => {
    expect(cleanGroupNames({ study: '   ', mine: '  아침   일  ', charge: 7 })).toEqual({ mine: '아침 일' });
    expect(Array.from(cleanGroupNames({ study: '가'.repeat(50) }).study)).toHaveLength(20);
    expect(cleanGroupNames({ study: '🐮'.repeat(30) }).study).toBe('🐮'.repeat(20));
    expect(cleanGroupNames(['a'])).toEqual({});
    expect(groupTiles(screen().tiles, { names: { study: '' } })[0].name).toBe('수업과 학생');
  });
  it('묶음 순서는 id로 기억하고, 모르는 id와 빠진 묶음이 있어도 모두 나온다', () => {
    const g = groupTiles(screen({ depts: ['a', 'b'] }).tiles, { order: ['charge', 'ghost', 'dept'] });
    expect(g.map((x) => x.id)).toEqual(['charge', 'dept', 'study', 'mine']);
  });
  it('모든 기본 기능이 묶음 하나에만 들어 있다', () => {
    const all = HOME_GROUPS.reduce<string[]>((a, g) => a.concat(g.keys), []);
    expect(new Set(all).size).toBe(all.length);
    ALL.filter((k) => k !== 'chat').forEach((k) => expect(homeGroupOf(k)).not.toBe('etc'));
  });
});

describe('글자 크기와 한 줄 안내', () => {
  it('고를 수 있는 크기가 아니면 보통', () => {
    expect(TEXT_SIZES.map((s) => textSizeOf(s[1]))).toEqual([1, 1.25, 1.5, 2]);
    [undefined, null, 0, 3, '2', {}].forEach((v) => expect(textSizeOf(v)).toBe(1));
  });
  it('관리자가 고친 안내 글이 기본 한 줄보다 먼저', () => {
    const lines = [{ text: '고친 첫 줄' }];
    expect(guideHint('rooms', lines)).toBe(GUIDE_HINTS.rooms);
    expect(guideHint('rooms', lines, { guides: { rooms: { lines } } } as unknown as ITexts)).toBe('고친 첫 줄');
    expect(guideHint('rooms', lines, { guides: { rooms: { intro: '고친 첫 문단' } } } as unknown as ITexts)).toBe('고친 첫 문단');
    expect(guideHint('rooms', lines, { guides: { rooms: { intro: '  ' } } } as unknown as ITexts)).toBe(GUIDE_HINTS.rooms);
  });
  it('한 줄 안내는 있는 안내에만 붙고 짧다', () => {
    const ids = GUIDES.map((g) => g.id);
    Object.keys(GUIDE_HINTS).forEach((k) => {
      expect(ids).toContain(k);
      expect(GUIDE_HINTS[k].length).toBeLessThanOrEqual(60);
    });
  });
});
