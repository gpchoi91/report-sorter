/**
 * 처음 화면의 묶음(2.4.41): 어느 기능이 어느 묶음에 보이는지, 선생님이 옮긴 자리와 바꾼 묶음 이름.
 * 묶음은 이름이 아니라 id로 가린다(이름을 바꾸거나 두 묶음 이름이 같아져도 섞이지 않게).
 * 묶음은 보이는 자리일 뿐이고, 누가 무엇을 쓸 수 있는지는 여기서 정하지 않는다.
 */
import { orderFeatures } from './config';

export interface IHomeTile {
  key: string;
}
export interface IGroupDef {
  id: string;
  name: string;
  keys: string[];
}

export const HOME_GROUPS: IGroupDef[] = [
  { id: 'study', name: '수업과 학생', keys: ['myclass', 'lookup', 'schedule', 'volunteer', 'upload'] },
  { id: 'mine', name: '내 업무', keys: ['duty', 'training', 'rooms'] },
  { id: 'charge', name: '담당 업무', keys: ['enrollment', 'classChange', 'ttMake', 'classAssign', 'm365', 'admin'] }
];
/** 부서가 여럿일 때 부서 타일이 모이는 묶음(기능을 넣고 뺄 수 없음) */
export const DEPT_GROUP = 'dept';
/** 위 묶음에 적지 않은 새 기능이 보이는 묶음 */
export const ETC_GROUP = 'etc';
/** 묶음에 넣지 않고 맨 위에 따로 두는 기능 */
const SOLO = ['chat', 'weekly'];
export const GROUP_NAME_MAX = 20;

const isDept = (k: string): boolean => k.indexOf('dept:') === 0;
/** 묶음 사이를 옮길 수 있는 기능인지(맨 위 큰 칸, 부서, ⚙️ 관리는 늘 그 자리) */
export const canMove = (k: string): boolean => k !== 'admin' && !isDept(k) && SOLO.indexOf(k) < 0;
export const homeGroupOf = (k: string): string => (HOME_GROUPS.filter((g) => g.keys.indexOf(k) >= 0)[0] || { id: ETC_GROUP }).id;
const BY_KEYS = HOME_GROUPS.reduce<string[]>((a, g) => a.concat(g.keys), []);

/** 학교 기본 순서: 관리자가 정한 순서가 있으면 그것, 없으면 묶음에 적은 차례. 둘 다에 없는 기능은 뒤에 */
export function schoolOrder<T extends IHomeTile>(list: T[], saved?: string[]): T[] {
  return orderFeatures(orderFeatures(list, SOLO.concat(BY_KEYS)), saved);
}

export interface IHomePrefs {
  /** 묶음 순서(id) */
  order?: string[];
  /** 다른 묶음으로 옮긴 기능: 기능 key → 묶음 id */
  place?: { [key: string]: string };
  /** 바꾼 묶음 이름: 묶음 id → 이름 */
  names?: { [id: string]: string };
}

const plain = (v: unknown): { [k: string]: unknown } => (v && typeof v === 'object' && !Array.isArray(v) ? (v as { [k: string]: unknown }) : {});

/** 저장된 '옮긴 기능'에서 쓸 수 있는 것만(없어진 묶음, 옮길 수 없는 기능은 뺀다) */
export function cleanPlace(raw: unknown): { [key: string]: string } {
  const out: { [key: string]: string } = {};
  const o = plain(raw);
  Object.keys(o).forEach((k) => {
    const id = o[k];
    if (typeof id === 'string' && canMove(k) && id !== homeGroupOf(k) && HOME_GROUPS.some((g) => g.id === id)) out[k] = id;
  });
  return out;
}

/** 저장된 묶음 이름에서 쓸 수 있는 것만(빈 이름은 원래 이름) */
export function cleanGroupNames(raw: unknown): { [id: string]: string } {
  const out: { [id: string]: string } = {};
  const o = plain(raw);
  Object.keys(o).forEach((id) => {
    const t = typeof o[id] === 'string' ? Array.from((o[id] as string).replace(/\s+/g, ' ').trim()).slice(0, GROUP_NAME_MAX).join('') : '';
    if (t) out[id] = t;
  });
  return out;
}

export interface IHomeGroup<T> {
  id: string;
  name: string;
  /** 원래 이름 */
  base: string;
  list: T[];
}

/** 보이는 부서가 하나뿐이면 그 부서(묶음 대신 맨 위 큰 칸으로 둔다) */
export function oneDept<T extends IHomeTile>(tiles: T[]): T | undefined {
  const d = tiles.filter((t) => isDept(t.key));
  return d.length === 1 ? d[0] : undefined;
}

/** 맨 위 큰 칸: 채팅, 부서 공간(보이는 부서가 하나일 때), 주간 업무 계획 */
export function soloTiles<T extends IHomeTile>(tiles: T[]): T[] {
  const at = (k: string): T | undefined => tiles.filter((t) => t.key === k)[0];
  return [at('chat'), oneDept(tiles), at('weekly')].filter((x): x is T => !!x);
}

/**
 * 기능을 묶음으로 나눈다. 묶음 안 차례는 tiles의 차례(⚙️ 관리는 그 묶음의 맨 끝).
 * keepEmpty: 순서 바꾸기에서는 빈 묶음도 보여 다시 넣을 수 있게 한다.
 */
export function groupTiles<T extends IHomeTile>(tiles: T[], prefs: IHomePrefs = {}, keepEmpty = false): IHomeGroup<T>[] {
  const place = cleanPlace(prefs.place);
  const names = cleanGroupNames(prefs.names);
  const order = prefs.order || [];
  const at = (t: T): string => (isDept(t.key) ? DEPT_GROUP : place[t.key] || homeGroupOf(t.key));
  const inGroups = tiles.filter((t) => SOLO.indexOf(t.key) < 0 && !(isDept(t.key) && oneDept(tiles)));
  const last = (l: T[]): T[] => l.filter((t) => t.key !== 'admin').concat(l.filter((t) => t.key === 'admin'));
  const all = HOME_GROUPS.map((g) => ({ id: g.id, base: g.name }))
    .concat([{ id: DEPT_GROUP, base: '부서 공간' }, { id: ETC_GROUP, base: '그 밖' }])
    .map((g) => ({ ...g, name: names[g.id] || g.base, list: last(inGroups.filter((t) => at(t) === g.id)) }))
    .filter((g) => g.list.length > 0 || (keepEmpty && HOME_GROUPS.some((x) => x.id === g.id)));
  const rank = (id: string): number => (order.indexOf(id) < 0 ? order.length + all.map((g) => g.id).indexOf(id) : order.indexOf(id));
  return all.sort((a, b) => rank(a.id) - rank(b.id));
}

/**
 * 기능 하나를 to 묶음의 i번째 자리로 옮긴 결과(같은 묶음 안에서도 씀).
 * full = 지금 안 보이는 기능까지 넣은 전체 순서, school = 학교 기본 순서.
 * 안 보이는 기능은 앞에 있던 기능 바로 뒤에 그대로 붙고, 학교 기본 순서와 같아지면 order는 빈다.
 */
export function moveTile<T extends IHomeTile>(groups: IHomeGroup<T>[], key: string, to: string, i: number, full: string[], school: string[], place: { [key: string]: string }): { order: string[]; place: { [key: string]: string } } {
  const lists: { [id: string]: string[] } = {};
  groups.forEach((g) => (lists[g.id] = g.list.map((t) => t.key).filter((k) => canMove(k) && k !== key)));
  lists[to] = lists[to] || [];
  lists[to].splice(Math.max(0, Math.min(i, lists[to].length)), 0, key);
  // 묶음 순서를 바꿔 두었어도 저장하는 차례는 늘 같은 묶음 차례로(학교 기본과 견줄 수 있게)
  const shown = HOME_GROUPS.map((g) => g.id).concat([ETC_GROUP]).reduce<string[]>((a, id) => a.concat(lists[id] || []), []);
  const next = shown.slice();
  full.forEach((k, n) => {
    if (next.indexOf(k) < 0) next.splice(n ? next.indexOf(full[n - 1]) + 1 : 0, 0, k);
  });
  const moved = { ...cleanPlace(place) };
  if (to === homeGroupOf(key)) delete moved[key];
  else moved[key] = to;
  const same = !Object.keys(moved).length && HOME_GROUPS.map((g) => g.id).concat([ETC_GROUP]).every((id) => {
    const of = (l: string[]): string => l.filter((k) => canMove(k) && homeGroupOf(k) === id).join();
    return of(next) === of(school);
  });
  return { order: same ? [] : next, place: moved };
}
