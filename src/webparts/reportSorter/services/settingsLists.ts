import type { IAppSettings, IDeptSetting, ISubjectSetting, ITeacherSource } from './config';
import { DUTY_KINDS, IDutySlot } from './dutyBase';
import { mergePeople } from './roleGuard';
import { mergeChanged } from './store';

/**
 * 설정의 줄 목록(부서 묶음·교과 묶음·특별실·선생님 명단·지도 당번 선생님·당번 자리) 3-way 합치기(R4H-1·R5D-2).
 * mergeChanged는 배열을 통째로 바꾸므로, 두 관리자가 다른 줄을 고치면 나중에 저장한 쪽이 앞 저장을 지웠다.
 */

const same = (a: unknown, b: unknown): boolean => JSON.stringify(a) === JSON.stringify(b);

/** 줄 이름표에 번호를 붙인다(같은 이름이 둘이어도 줄이 섞이지 않게) */
function numbered(keys: string[]): string[] {
  return keys.map((k, i) => `${k}\u0001${keys.slice(0, i).filter((x) => x === k).length}`);
}

/** 두 목록에 다 있는 줄의 순서가 다른지 */
const reordered = (a: string[], b: string[]): boolean => a.filter((k) => b.indexOf(k) >= 0).join('\u0002') !== b.filter((k) => a.indexOf(k) >= 0).join('\u0002');

/**
 * 내가 연 뒤(base) 고치고·더하고·뺀 줄만 최신 목록(latest)에 얹는다. 순서는 내가 옮겼으면(또는 아무도 안 옮겼으면) 내 순서.
 * 다른 분이 뺀 줄은 내가 손대지 않았으면 빠지고, 고치던 줄이면 남긴다. mergeRow = 둘 다 가진 줄을 합치는 법, mineKeys = 내 목록의 이름표(이름으로만 알아보는 줄에서 이름을 바꿨을 때)
 */
export function mergeRows<T>(mine: T[], base: T[], latest: T[], keyOf: (x: T) => string, mergeRow: (m: T, b: T | undefined, l: T) => T, mineKeys?: string[]): T[] {
  if (same(mine, latest) || same(mine, base)) return latest;
  if (same(base, latest)) return mine;
  const mk = numbered(mineKeys || mine.map(keyOf));
  const bk = numbered(base.map(keyOf));
  const lk = numbered(latest.map(keyOf));
  const rows = new Map<string, T>();
  mk.forEach((k, i) => {
    const b = bk.indexOf(k);
    const l = lk.indexOf(k);
    const untouched = b >= 0 && same(mine[i], base[b]);
    if (l < 0) {
      if (!untouched) rows.set(k, mine[i]);
    } else rows.set(k, untouched ? latest[l] : mergeRow(mine[i], b < 0 ? undefined : base[b], latest[l]));
  });
  lk.forEach((k, i) => {
    if (mk.indexOf(k) < 0 && bk.indexOf(k) < 0) rows.set(k, latest[i]);
  });
  const mineFirst = reordered(mk, bk) || !reordered(lk, bk);
  const order = (mineFirst ? mk : lk).filter((k) => rows.has(k));
  const rest = mineFirst ? lk : mk;
  rest.forEach((k, i) => {
    if (!rows.has(k) || order.indexOf(k) >= 0) return;
    // 원래 목록에서 바로 앞에 있던 줄 뒤에 끼운다
    const before = rest.slice(0, i).filter((x) => order.indexOf(x) >= 0).pop();
    order.splice(before === undefined ? 0 : order.indexOf(before) + 1, 0, k);
  });
  return order.map((k) => rows.get(k) as T);
}

const trimmed = (s: unknown): string => String(s || '').trim();
const fieldsOf = <T extends object>(m: T, b: T | undefined, l: T): T => mergeChanged(m, (b || {}) as T, l);

/** 번호·주소로 줄을 알아볼 수 있는 목록이면 그 이름표(아니면 undefined) */
function stableKey(x: unknown): string | undefined {
  if (typeof x === 'string') return x.indexOf('@') > 0 ? x.trim().toLowerCase() : undefined;
  if (!x || typeof x !== 'object') return undefined;
  const o = x as { id?: unknown; key?: unknown; mail?: unknown; email?: unknown };
  return trimmed(o.id || o.key || o.mail || o.email).toLowerCase() || undefined;
}

/** 번호·주소가 있는 줄 목록 셋이면 줄마다 합치고, 아니면 undefined(통째로 다뤄야 하는 목록) */
export function mergeKeyedRows(mine: unknown, base: unknown, latest: unknown): unknown[] | undefined {
  const lists = [mine, base, latest];
  if (!lists.every((l) => Array.isArray(l) && l.every((x) => !!stableKey(x)))) return undefined;
  return mergeRows<unknown>(mine as unknown[], base as unknown[], latest as unknown[], (x) => stableKey(x) as string, (m, b, l) => (typeof m === 'string' ? m : fieldsOf(m as object, b as object | undefined, l as object)));
}

/** 부서 묶음: 부서는 번호(id)로, 번호가 새로 붙은 부서는 이름으로 알아본다. 부서 안 선생님도 넣고 뺀 분만 */
export function mergeDepts(mine: IDeptSetting[], base: IDeptSetting[], latest: IDeptSetting[]): IDeptSetting[] {
  const known = base.map((d) => d.id).filter((x) => !!x);
  return mergeRows(
    mine,
    base,
    latest,
    (d) => (d.id && known.indexOf(d.id) >= 0 ? `id:${d.id}` : `name:${trimmed(d.name)}`),
    (m, b, l) => ({ ...fieldsOf(m, b, l), people: mergePeople(m.people || [], b && b.people, l.people) })
  );
}

const nameOf = (x: { name: string }): string => trimmed(x.name);
/** 이름만 바꾼 줄(같은 자리·같은 내용)은 옛 이름으로 알아본다(그사이 다른 분이 그 교과에 넣은 선생님이 빠지지 않게) */
function namesBefore<T extends { name: string }>(mine: T[], base: T[]): string[] {
  const all = (l: T[]): string[] => l.map(nameOf);
  return mine.map((x, i) => {
    const b = base[i];
    const renamed = !!b && all(base).indexOf(nameOf(x)) < 0 && all(mine).indexOf(nameOf(b)) < 0 && same({ ...x, name: '' }, { ...b, name: '' });
    return nameOf(renamed ? b : x);
  });
}

/** 교과 묶음: 교과·세부 교과는 이름으로 알아본다. 선생님은 넣고 뺀 분만 */
export function mergeSubjects(mine: ISubjectSetting[], base: ISubjectSetting[], latest: ISubjectSetting[]): ISubjectSetting[] {
  const merge = (m: ISubjectSetting, b: ISubjectSetting | undefined, l: ISubjectSetting): ISubjectSetting => {
    // 한쪽이 '세부 교과로 나누기'와 '선생님 바로 넣기'를 바꿨으면 섞지 않고 내 교과로
    if (!!m.direct !== !!l.direct) return m;
    const bc = (b && b.courses) || [];
    return {
      ...fieldsOf(m, b, l),
      courses: mergeRows(m.courses || [], bc, l.courses || [], nameOf, (x, y, z) => ({ ...fieldsOf(x, y, z), people: mergePeople(x.people || [], y && y.people, z.people) }), namesBefore(m.courses || [], bc)),
      ...(m.direct ? { people: mergePeople(m.people || [], b && b.people, l.people) } : {})
    };
  };
  return mergeRows(mine, base, latest, nameOf, merge, namesBefore(mine, base));
}

/**
 * 그룹: 그룹이 하나도 없으면 학교 계정 전체라는 뜻이라(loadTeacherList), 두 분이 서로 다른 그룹을 빼 합친 것이 비면 내 그룹을 그대로 쓴다(명단이 넓어지지 않게).
 * 줄마다 합칠 수 없으면 undefined
 */
function mergeGroups(mine: ITeacherSource['groups'], base: ITeacherSource['groups'], latest: ITeacherSource['groups']): ITeacherSource['groups'] | undefined {
  const r = mergeKeyedRows(mine, base, latest) as ITeacherSource['groups'] | undefined;
  return r && !r.length && mine.length && !same(mine, base) ? mine : r;
}

/**
 * 지도 당번 선생님 한 지도: 그룹·더한 분·뺀 분을 내가 더하고 뺀 것만 최신에 얹는다.
 * 설정 파일과 권한 명단의 보호값(roleGuard.mergeGuard)이 같은 계산을 써야 한다(다르면 보호값으로 되돌아가 저장한 것이 사라짐)
 */
export function mergePool(mine: ITeacherSource, base: ITeacherSource | undefined, latest: ITeacherSource): Required<ITeacherSource> {
  const list = <T>(x: T[] | undefined): T[] => (Array.isArray(x) ? x.filter((r) => !!r) : []);
  const b: Partial<ITeacherSource> = base || {};
  const [mi, bi, li] = [list(mine.include), list(b.include), list(latest.include)];
  const groups = mergeGroups(list(mine.groups), list(b.groups), list(latest.groups)) || list(mine.groups);
  const include = (mergeKeyedRows(mi, bi, li) as typeof mi | undefined) || mergePeople(mi, bi, li);
  // 한 분은 그룹을, 한 분은 더한 분을 모두 빼 합친 것이 비면(정하지 않음 = 모든 선생님) 내 것을 그대로 쓴다
  const none = !groups.length && !include.length;
  return {
    groups: none ? list(mine.groups) : groups,
    include: none ? mi : include,
    exclude: (mergeKeyedRows(list(mine.exclude), list(b.exclude), list(latest.exclude)) as string[] | undefined) || list(mine.exclude)
  };
}

/** 당번 자리: 이름으로 알아본다(이름만 바꾼 자리는 옛 이름으로). 합친 뒤 같은 이름이 둘이면 앞의 것만 */
export function mergeSlots(mine: IDutySlot[], base: IDutySlot[], latest: IDutySlot[]): IDutySlot[] {
  return mergeRows(mine, base, latest, nameOf, fieldsOf, namesBefore(mine, base)).filter((s, i, a) => a.map(nameOf).indexOf(nameOf(s)) === i);
}

/**
 * 설정 파일 저장(config.writeSettingsFile): 칸별로 합친 결과(next)에서 줄 목록 칸만 줄마다 다시 합친다.
 * 내가 바꾸지 않은 칸, 어느 한쪽에 목록이 없는 칸(자동으로 되돌림 등)은 next 그대로
 */
export function withListMerge(next: IAppSettings, mine: IAppSettings, base: IAppSettings, latest: IAppSettings): IAppSettings {
  const out = { ...next };
  const list = <T>(x: T[] | undefined): T[] => (Array.isArray(x) ? x.filter((r) => !!r) : []);
  const both = (m: unknown, b: unknown, l: unknown): boolean => Array.isArray(m) && Array.isArray(l) && !same(m, b);
  if (both(mine.deptGroups, base.deptGroups, latest.deptGroups)) out.deptGroups = mergeDepts(list(mine.deptGroups), list(base.deptGroups), list(latest.deptGroups));
  if (both(mine.subjectGroups, base.subjectGroups, latest.subjectGroups)) out.subjectGroups = mergeSubjects(list(mine.subjectGroups), list(base.subjectGroups), list(latest.subjectGroups));
  const rooms = (s: IAppSettings): unknown => s.rooms && s.rooms.list;
  if (out.rooms && both(rooms(mine), rooms(base), rooms(latest))) {
    const r = mergeKeyedRows(rooms(mine), rooms(base) || [], rooms(latest));
    if (r) out.rooms = { ...out.rooms, list: r as NonNullable<IAppSettings['rooms']>['list'] };
  }
  const [ms, bs, ls] = [mine.teacherSource, base.teacherSource, latest.teacherSource];
  if (out.teacherSource && ms && ls && !same(ms, bs)) {
    const src = { ...out.teacherSource };
    (['groups', 'include', 'exclude'] as const).forEach((k) => {
      if (same(ms[k] || [], (bs && bs[k]) || [])) return;
      const r = k === 'groups' ? mergeGroups(ms.groups || [], (bs && bs.groups) || [], ls.groups || []) : mergeKeyedRows(ms[k] || [], (bs && bs[k]) || [], ls[k] || []);
      if (r) (src as { [f: string]: unknown })[k] = r;
    });
    out.teacherSource = src;
  }
  // 지도 당번: 지도마다 선생님(그룹·더한 분·뺀 분)과 자리를 줄마다(R5D-2)
  const [md, bd, ld] = [mine.duty || {}, base.duty || {}, latest.duty || {}];
  Object.keys(md.pool || {}).forEach((k) => {
    const [m, b, l] = [md.pool![k], bd.pool && bd.pool[k], ld.pool && ld.pool[k]];
    if (m && !same(m, b)) out.duty = { ...out.duty, pool: { ...(out.duty && out.duty.pool), [k]: l ? mergePool(m, b, l) : m } };
  });
  Object.keys(md.slots || {}).forEach((k) => {
    const kind = DUTY_KINDS.filter((x) => x.key === k)[0];
    const [m, b, l] = [md.slots![k], bd.slots && bd.slots[k], ld.slots && ld.slots[k]];
    // 저장한 적 없는 지도는 화면에 기본 자리가 보였다(slotsOf): 그것을 기준으로 본다
    if (both(m, b, l)) out.duty = { ...out.duty, slots: { ...(out.duty && out.duty.slots), [k]: mergeSlots(list(m), list(b || (kind && kind.defaults.map((name) => ({ name })))), list(l)) } };
  });
  // 부서에 연 담당자용 기능: 두 관리자가 같은 부서에 서로 다른 기능을 열어도 둘 다 남게(권한 명단 보호값 roleGuard.mergeGuard와 같은 규칙)
  const opensAt = (s: IAppSettings, id: string): string[] | undefined => {
    const v = s.deptSpaces && s.deptSpaces[id] && s.deptSpaces[id].opens;
    return Array.isArray(v) ? v : undefined;
  };
  Object.keys(mine.deptSpaces || {}).forEach((id) => {
    const [m, b, l] = [opensAt(mine, id), opensAt(base, id) || [], opensAt(latest, id)];
    const at = out.deptSpaces && out.deptSpaces[id];
    if (!m || !l || !at || same(m, b)) return;
    const opens = l.filter((k) => b.indexOf(k) < 0 || m.indexOf(k) >= 0).concat(m.filter((k) => b.indexOf(k) < 0 && l.indexOf(k) < 0));
    out.deptSpaces = { ...out.deptSpaces, [id]: { ...at, opens } };
  });
  return out;
}
