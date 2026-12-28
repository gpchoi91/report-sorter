/**
 * 반 배정(담당자와 관리자만): 새 학년 학생을 일반반과 과중반(과학 중점반)으로 따로 나눈다. 새 3학년은 명단으로 올린 직업반을 또 따로 둔다.
 * 1순위(반드시 분리)는 한 쌍이라도 어기면 결과로 쓰지 않는다. 다 지킬 수 없을 때 담당자가 직접 고른 쌍(skip)만 예외이다. 2순위(되도록 분리)와 3순위(같은 반)는 성적을 고르게 맞추며 되도록 지킨다.
 * 이 파일은 자료의 모양과 검사만 맡고, 나누는 계산은 caSolve.ts에 있다.
 * 까닭을 적는 칸은 일부러 두지 않았다(누구를 떼고 붙일지만 저장).
 */
export type Side = 'g' | 's' | 'j';
export const SIDES: Side[] = ['g', 's', 'j'];
/** 지금 반 번호로 나뉘는 쪽. 직업반(j)은 명단으로만 들어간다 */
export const MAIN: Side[] = ['g', 's'];
export const SIDE_NAME: { [s in Side]: string } = { g: '일반반', s: '과중반', j: '직업반' };
/** 직업반을 두는 새 학년과, 새 반의 처음 값(사용자 2026-12-28 '보통 3-11반'. 화면에서 바꿀 수 있다) */
export const JOB_GRADE = 3;
export const JOB_FIRST = 11;
export type Rank = 1 | 2 | 3;
export const RANKS: Rank[] = [1, 2, 3];
export const RANK_NAME: { [r in Rank]: string } = { 1: '반드시 분리', 2: '되도록 분리', 3: '같은 반' };
export type Method = 'zig' | 'band' | 'auto';
export const METHODS: Method[] = ['zig', 'band', 'auto'];
export const METHOD_NAME: { [m in Method]: string } = { zig: '지그재그', band: '구간별', auto: '자동 맞춤' };
/** 따로 챙길 학생들을 어떻게 둘지. none = 아직 안 정함(표시만 해 둠) */
export type CareHow = 'same' | 'apart' | 'none';
export const MAX_CLS = 20;
/** 배치의 나쁜 정도를 재는 무게: 1·2·3순위, 1순위 예외, 이름이 같은 학생, 따로 챙길 학생, 반 평균, 성적 구간 */
export const WEIGHT = { 1: 10000, skip: 4000, name: 2000, 2: 40, 3: 25, care: 200, mean: 0.02, band: 6 };
export const round4 = (x: number): number => Math.round(x * 10000) / 10000;

export interface ICaStudent {
  /** 이 배정 안에서만 쓰는 열쇠(학번이 아님) */
  k: string;
  /** 지금(옛) 학번 5자리. 신입생은 없음 */
  id?: string;
  /** 신입생 수험 번호 */
  exam?: string;
  name: string;
  /** 지금 반(엑셀의 반 칸). 학번이 있으면 학번에서 읽는다 */
  cls?: number;
  /** 일반반인지 과중반인지. 없으면 아직 안 나눈 학생 */
  side?: Side;
  /** 담당자가 이 학생만 따로 정함(반 범위를 바꿔도 그대로) */
  own?: boolean;
  /** 직업반으로 옮기기 전에 담당자가 따로 정해 둔 쪽 */
  was?: Side;
  /** 직업반 명단을 보고 직업반으로 보낸 학생(손으로 보낸 학생이 아님) */
  listed?: boolean;
  /** 성적 엑셀에 없는데 직업반 명단을 보고 더한 학생 */
  added?: boolean;
  /** 점수 칸 이름 → 점수 */
  sc: { [col: string]: number };
}
/** 직업반 명단의 한 줄 */
export interface ICaJobRow {
  id?: string;
  name: string;
  /** 학번이 없을 때의 지금 반 */
  cls?: number;
  /** 담당자가 고른 학생(학번으로 이을 수 없을 때) */
  k?: string;
}
export interface ICaJob {
  file: string;
  rows: ICaJobRow[];
}
export interface ICaRange {
  from: number;
  to: number;
}
/** 학생 열쇠 → 반 번호 */
export type CaAt = { [k: string]: number };
export interface ICaDraft {
  v: 1;
  /** 새 학년도 */
  year: number;
  /** 새 학년(1 = 신입생) */
  grade: 1 | 2 | 3;
  /** 지금 몇 반부터 몇 반까지가 일반반이고 과중반인지(엑셀의 반 번호로 학생을 나눈다) */
  from: { [s in Side]?: ICaRange };
  /** 새 학년의 몇 반부터 몇 반까지에 넣을지 */
  range: { [s in Side]?: ICaRange };
  list: ICaStudent[];
  /** 올린 엑셀 이름들 */
  files: string[];
  cols: string[];
  /** 나눌 때 볼 점수 칸 */
  col: string;
  /** 낮을수록 잘함(등급) */
  low?: boolean;
  /** 순위마다 학생 묶음(열쇠 두 개 이상) */
  groups: { [r in Rank]: string[][] };
  care: string[];
  careHow: CareHow;
  /** 1순위를 모두 지킬 수 없을 때, 같은 반이 되어도 된다고 담당자가 직접 고른 쌍. 1순위에서 빠진 쌍은 여기서도 빠진다(tidySkip) */
  skip?: Pair[];
  /** 올린 직업반 명단(새 3학년만). 성적 엑셀을 나중에 넣어도 맞춰 보게 남긴다 */
  job?: ICaJob;
  /** 세 가지 방법의 결과와 그때의 자료 지문 */
  plans?: { sum: string; at: { [m in Method]: CaAt } };
  /** 고른 결과(손으로 고친 것 포함) */
  at?: CaAt;
  method?: Method;
  /** 손으로 고친 횟수 */
  edited?: number;
  /** 성적과 분리 목록을 지우고 반 명단만 남긴 것 */
  wiped?: boolean;
}

export const emptyDraft = (year: number, grade: 1 | 2 | 3 = 2): ICaDraft => ({ v: 1, year, grade, from: {}, range: {}, list: [], files: [], cols: [], col: '', groups: { 1: [], 2: [], 3: [] }, care: [], careHow: 'none' });
/** 나눌 새 학년도: 7월부터는 다음 해, 그 앞은 그해 */
export const nextYear = (now: Date = new Date()): number => now.getFullYear() + (now.getMonth() >= 6 ? 1 : 0);
export const gradeName = (g: number): string => `새 ${g}학년`;
export const draftTitle = (d: Pick<ICaDraft, 'year' | 'grade'>): string => `${d.year}학년도 ${gradeName(d.grade)}`;
export const isEmpty = (d: ICaDraft): boolean => !d.list.length && !SIDES.some((s) => d.range[s] || d.from[s]);

export const sideOf = (d: ICaDraft, s: Side): ICaStudent[] => d.list.filter((x) => x.side === s);
export const byKey = (d: ICaDraft): { [k: string]: ICaStudent } => {
  const m: { [k: string]: ICaStudent } = Object.create(null);
  d.list.forEach((s) => (m[s.k] = s));
  return m;
};
/** 아직 일반반도 과중반도 아닌 학생 */
export const loose = (d: ICaDraft): ICaStudent[] => d.list.filter((x) => !x.side);
const numbersIn = (r: ICaRange | undefined): number[] => (r && r.to >= r.from ? Array.from({ length: r.to - r.from + 1 }, (_, i) => r.from + i) : []);
/** 새 반 번호들 */
export const classesOf = (d: ICaDraft, s: Side): number[] => numbersIn(d.range[s]);
/** 한 반뿐이라 그 안에서는 누구도 분리할 수 없는 쪽(보통 직업반) */
export const oneClass = (d: ICaDraft, s: Side): boolean => classesOf(d, s).length === 1;
/** 한 반뿐인 직업반: 나눌 것이 없어 견주기와 반 평균 차이에 넣지 않는다 */
export const jobAlone = (d: ICaDraft, s: Side): boolean => s === 'j' && oneClass(d, s);
export const spanText = (r: ICaRange | undefined): string => (!r ? '' : r.from === r.to ? `${r.from}반` : `${r.from}~${r.to}반`);
export const rangeText = (d: ICaDraft, s: Side): string => spanText(d.range[s]);
/** 나눌 때 보는 점수. 없으면 undefined */
export const scoreOf = (d: ICaDraft, s: ICaStudent): number | undefined => (d.col ? s.sc[d.col] : undefined);
/** 점수가 큰 쪽이 잘하는 것이 되게 */
export const goodness = (d: ICaDraft, s: ICaStudent): number | undefined => {
  const x = scoreOf(d, s);
  return x === undefined ? undefined : d.low ? -x : x;
};
/** 같은 이름이 있으면 학번이나 수험 번호를 붙인 이름 */
export function shownName(d: ICaDraft, s: ICaStudent): string {
  const twin = d.list.some((x) => x.k !== s.k && x.name === s.name);
  const no = s.id || s.exam;
  return twin && no ? `${s.name}(${no})` : s.name;
}
export const oldClass = (s: ICaIn): number | undefined => (s.id ? Number(s.id.slice(1, 3)) : s.cls);

export type Pair = [string, string];
export const pairKey = (a: string, b: string): string => (a < b ? `${a}|${b}` : `${b}|${a}`);
/** 묶음들의 쌍(같은 쌍은 한 번만) */
export function pairsOf(groups: string[][]): Pair[] {
  const seen: { [k: string]: boolean } = Object.create(null);
  const out: Pair[] = [];
  groups.forEach((g) =>
    g.forEach((a, i) =>
      g.slice(i + 1).forEach((b) => {
        const k = pairKey(a, b);
        if (a === b || seen[k]) return;
        seen[k] = true;
        out.push([a, b]);
      })
    )
  );
  return out;
}
const sameSide = (d: ICaDraft, l: Pair[]): Pair[] => {
  const m = byKey(d);
  return l.filter(([a, b]) => m[a] && m[b] && !!m[a].side && m[a].side === m[b].side);
};
const keysOf = (l: Pair[]): { [p: string]: boolean } => {
  const o: { [p: string]: boolean } = Object.create(null);
  l.forEach(([a, b]) => (o[pairKey(a, b)] = true));
  return o;
};
/** 담당자가 1순위 예외로 고른 쌍(지금도 1순위이고 같은 쪽인 것만) */
export function skipped(d: ICaDraft): Pair[] {
  if (!d.skip || !d.skip.length) return [];
  const on = keysOf(d.skip);
  return sameSide(d, pairsOf(d.groups[1])).filter(([a, b]) => on[pairKey(a, b)]);
}
/** 1순위에서 빠진 쌍은 예외에서도 뺀다(나중에 다시 1순위로 넣었을 때 앞의 예외가 살아나지 않게) */
export function tidySkip(d: ICaDraft): ICaDraft {
  if (!d.skip) return d;
  const l = skipped(d);
  if (l.length && l.length === d.skip.length) return d;
  const next = { ...d, skip: l };
  if (!l.length) delete (next as ICaDraft).skip;
  return next;
}
/** 예외 하나를 푼다(다시 반드시 분리) */
export const unskip = (d: ICaDraft, a: string, b: string): ICaDraft => tidySkip({ ...d, skip: (d.skip || []).filter(([x, y]) => pairKey(x, y) !== pairKey(a, b)) });
/** 같은 쪽(일반반끼리, 과중반끼리)인 쌍만. 다른 쪽은 저절로 다른 반이 된다. 1순위는 예외로 고른 쌍을 뺀 것 */
export function sidePairs(d: ICaDraft, r: Rank): Pair[] {
  const l = sameSide(d, pairsOf(d.groups[r]));
  if (r !== 1 || !d.skip) return l;
  const off = keysOf(d.skip);
  return l.filter(([a, b]) => !off[pairKey(a, b)]);
}
/** 서로 다른 쪽 학생을 함께 두기로 넣은 쌍(될 수 없음) */
export function crossTogether(d: ICaDraft): Pair[] {
  const m = byKey(d);
  return pairsOf(d.groups[3]).filter(([a, b]) => m[a] && m[b] && !!m[a].side && !!m[b].side && m[a].side !== m[b].side);
}
export function carePairs(d: ICaDraft): Pair[] {
  if (d.careHow === 'none') return [];
  const m = byKey(d);
  return pairsOf([d.care]).filter(([a, b]) => m[a] && m[b] && !!m[a].side && m[a].side === m[b].side);
}

// ---------------------------------------------------------------- 이름이 같은 학생

/** 이름을 견줄 때의 꼴: 띄어쓰기와, 같은 이름을 가르려고 뒤에 붙인 글자(김하늘A, 김하늘2, 김하늘-1, 김하늘(가))를 뺀다 */
export const nameKey = (n: string): string =>
  n
    .normalize('NFKC')
    .replace(/\s/g, '')
    .replace(/^([가-힣]{2,})(?:[-_.·]?(?:[A-Za-z]|\d{1,2})|\([^)]{1,8}\))$/, '$1');
export interface ICaNamesake {
  side: Side;
  /** 뒤에 붙인 글자를 뺀 이름 */
  name: string;
  ks: string[];
  /** 저절로 나누는 쌍(같은 반에 두기로 한 쌍은 뺌) */
  apart: Pair[];
  /** 담당자가 같은 반에 두기로 해서 나누지 않는 쌍 */
  together: Pair[];
  /** 모두 다른 반에 넣을 수 있는지(반 수보다 많지 않은지) */
  fits: boolean;
  /** 아무리 해도 같은 반이 될 수밖에 없는 쌍의 가장 적은 수 */
  least: number;
}
/** 이 쌍들을 모두 다른 반에 넣을 수 있는지: 앞에서부터 하나씩 빈 반에 넣어 본다 */
function fitsIn(ks: string[], apart: Pair[], k: number): boolean {
  if (ks.length <= k || !apart.length) return true;
  const no: { [x: string]: string[] } = Object.create(null);
  apart.forEach(([a, b]) => ((no[a] = (no[a] || []).concat(b)), (no[b] = (no[b] || []).concat(a))));
  const at: { [x: string]: number } = Object.create(null);
  let left = 20000;
  const put = (i: number, used: number): boolean => {
    if (i === ks.length) return true;
    if (left-- < 0) return false;
    for (let c = 0; c < Math.min(k, used + 1); c++) {
      if ((no[ks[i]] || []).some((x) => at[x] === c)) continue;
      at[ks[i]] = c;
      if (put(i + 1, Math.max(used, c + 1))) return true;
      delete at[ks[i]];
    }
    return false;
  };
  return put(0, 0);
}
/** n명을 k개 반에 흩어도 같은 반이 되는 쌍의 가장 적은 수 */
const spread = (n: number, k: number): number => {
  const q = Math.floor(n / k);
  const r = n % k;
  return (r * (q + 1) * q + (k - r) * q * (q - 1)) / 2;
};
/** 자료는 고칠 때마다 새로 만들므로, 한 번 찾은 것은 그 자료에 달아 둔다 */
const alikeOf = new WeakMap<ICaDraft, ICaNamesake[]>();
/** 같은 쪽(일반반끼리, 과중반끼리)에 있는 이름이 같은 학생들. 다른 쪽은 저절로 다른 반이 된다 */
export function namesakes(d: ICaDraft): ICaNamesake[] {
  const had = alikeOf.get(d);
  if (had) return had;
  // 담당자가 일부러 같은 반에 두기로 한 쌍: 3순위(같은 반)에 넣었거나, 따로 챙길 학생을 같은 반에 두기로 함
  const keep: { [p: string]: boolean } = Object.create(null);
  pairsOf(d.groups[3].concat(d.careHow === 'same' ? [d.care] : [])).forEach(([a, b]) => (keep[pairKey(a, b)] = true));
  // 1순위로도 넣은 쌍은 1순위가 이긴다. 1순위 예외로 고른 쌍은 이름이 같아도 같은 반이 될 수 있다
  pairsOf(d.groups[1]).forEach(([a, b]) => delete keep[pairKey(a, b)]);
  skipped(d).forEach(([a, b]) => (keep[pairKey(a, b)] = true));
  const out: ICaNamesake[] = [];
  SIDES.forEach((side) => {
    const k = classesOf(d, side).length;
    const m: { [n: string]: string[] } = Object.create(null);
    sideOf(d, side).forEach((s) => {
      const n = nameKey(s.name);
      m[n] = (m[n] || []).concat(s.k);
    });
    Object.keys(m).forEach((name) => {
      const ks = m[name];
      if (ks.length < 2) return;
      const all = pairsOf([ks]);
      const apart = all.filter(([a, b]) => !keep[pairKey(a, b)]);
      const together = all.filter(([a, b]) => keep[pairKey(a, b)]);
      const fits = !k || fitsIn(ks, apart, k);
      out.push({ side, name, ks, apart, together, fits, least: fits ? 0 : Math.max(1, spread(ks.length, k) - together.length) });
    });
  });
  alikeOf.set(d, out);
  return out;
}
/** 저절로 나누는, 이름이 같은 쌍 */
export const namePairs = (d: ICaDraft): Pair[] => namesakes(d).reduce((l: Pair[], x) => l.concat(x.apart), []);
/** 이름이 같지만 담당자가 같은 반에 두기로 해서 나누지 않는 쌍 */
export const nameTogether = (d: ICaDraft): Pair[] => namesakes(d).reduce((l: Pair[], x) => l.concat(x.together), []);

/** 나누기에 쓰인 자료의 지문: 이것이 달라지면 앞서 나눈 결과는 옛것 */
export function draftSum(d: ICaDraft): string {
  const skip = skipped(d);
  const job = d.list.some((s) => s.side === 'j');
  const all: unknown[] = [
    d.range.g ? [d.range.g.from, d.range.g.to] : 0,
    d.range.s ? [d.range.s.from, d.range.s.to] : 0,
    d.list.map((s) => [s.k, s.side || '', scoreOf(d, s) === undefined ? null : scoreOf(d, s)]),
    !!d.low,
    d.groups[1],
    d.groups[2],
    d.groups[3],
    d.careHow === 'none' ? [] : d.care,
    d.careHow
  ];
  // 직업반과 예외가 없으면 예전에 저장한 지문과 같아야 한다
  if (job) all.push(d.range.j ? [d.range.j.from, d.range.j.to] : 0);
  if (skip.length) all.push(skip.map(([a, b]) => pairKey(a, b)).sort());
  const text = JSON.stringify(all);
  let h = 5381;
  for (let i = 0; i < text.length; i++) h = ((h * 33) ^ text.charCodeAt(i)) >>> 0;
  return `${text.length}.${h}`;
}

// ---------------------------------------------------------------- 묶음 고치기

const sameSet = (a: string[], b: string[]): boolean => a.length === b.length && a.every((x) => b.indexOf(x) >= 0);
export const uniq = (l: string[]): string[] => l.filter((x, i) => l.indexOf(x) === i);
/** 묶음 더하기(이미 같은 묶음이 있거나 두 명이 안 되면 그대로) */
export function addGroup(d: ICaDraft, r: Rank, ks: string[]): ICaDraft {
  const m = byKey(d);
  const g = uniq(ks).filter((k) => !!m[k]);
  if (g.length < 2 || d.groups[r].some((x) => sameSet(x, g))) return d;
  return { ...d, groups: { ...d.groups, [r]: d.groups[r].concat([g]) } };
}
export const setGroup = (d: ICaDraft, r: Rank, i: number, ks: string[]): ICaDraft => {
  const g = uniq(ks);
  // 고친 것이 다른 묶음과 같아지면 하나만 남긴다
  return { ...d, groups: { ...d.groups, [r]: d.groups[r].map((x, n) => (n === i ? g : x)).filter((x, n) => x.length > 1 && (n === i || !sameSet(x, g))) } };
};
export const dropGroup = (d: ICaDraft, r: Rank, i: number): ICaDraft => ({ ...d, groups: { ...d.groups, [r]: d.groups[r].filter((_, n) => n !== i) } });
/**
 * 그 순위에서 한 쌍만 빼기. 셋 이상인 묶음은 나머지 쌍이 사라지지 않게 나눈다.
 * (가, 나, 다)에서 (가, 나)를 빼면 (가, 다)와 (나, 다)가 남는다
 */
export function dropPair(d: ICaDraft, r: Rank, a: string, b: string): ICaDraft {
  const out: string[][] = [];
  d.groups[r].forEach((g) => {
    if (g.indexOf(a) < 0 || g.indexOf(b) < 0) out.push(g);
    else [g.filter((x) => x !== a), g.filter((x) => x !== b)].forEach((x) => x.length > 1 && !out.some((y) => sameSet(x, y)) && out.push(x));
  });
  return { ...d, groups: { ...d.groups, [r]: out } };
}
/** 학생을 뺀다(묶음과 표시에서도) */
export function dropStudents(d: ICaDraft, ks: string[]): ICaDraft {
  const gone: { [k: string]: boolean } = Object.create(null);
  ks.forEach((k) => (gone[k] = true));
  const cut = (g: string[][]): string[][] => g.map((x) => x.filter((k) => !gone[k])).filter((x) => x.length > 1);
  return { ...d, list: d.list.filter((s) => !gone[s.k]), groups: { 1: cut(d.groups[1]), 2: cut(d.groups[2]), 3: cut(d.groups[3]) }, care: d.care.filter((k) => !gone[k]) };
}

// ---------------------------------------------------------------- 학생 넣기

/** 엑셀이나 명단에서 읽은 한 줄 */
export interface ICaIn {
  id?: string;
  exam?: string;
  cls?: number;
  name: string;
  sc: { [col: string]: number };
}
const bare = (n: string): string => n.replace(/\s/g, '');
const inOf = (r: ICaIn, was?: ICaStudent): Pick<ICaStudent, 'id' | 'exam' | 'cls'> => {
  const id = r.id || (was && was.id);
  const exam = r.exam || (was && was.exam);
  const cls = r.cls || (was && was.cls);
  return { ...(id ? { id } : {}), ...(exam ? { exam } : {}), ...(cls ? { cls } : {}) };
};
export const nextKey = (d: ICaDraft): ((n: number) => string) => {
  const top = d.list.reduce((m, s) => Math.max(m, Number(s.k.slice(1)) || 0), 0);
  // 지운 학생의 열쇠를 다시 쓰지 않게 묶음과 결과에 남은 것도 본다
  const more = Object.keys(d.at || {}).concat(d.care, ...d.groups[1], ...d.groups[2], ...d.groups[3]);
  const base = more.reduce((m, k) => Math.max(m, Number(k.slice(1)) || 0), top);
  return (n) => `k${base + 1 + n}`;
};
/** 올린 줄이 누구인지: 학번 → 수험 번호 → 이름(양쪽에 하나뿐일 때) */
function matcher(old: ICaStudent[], rows: ICaIn[]): (r: ICaIn) => ICaStudent | undefined {
  const count = (l: { name: string }[]): { [n: string]: number } => {
    const m: { [n: string]: number } = Object.create(null);
    l.forEach((x) => (m[bare(x.name)] = (m[bare(x.name)] || 0) + 1));
    return m;
  };
  const a = count(old);
  const b = count(rows);
  return (r) => {
    // 번호가 같아도 이름이 다르면 다른 학생일 수 있어 잇지 않는다
    const same = (s: ICaStudent): boolean => bare(s.name) === bare(r.name);
    if (r.id) {
      const hit = old.filter((s) => s.id === r.id && same(s))[0];
      if (hit) return hit;
    }
    if (r.exam) {
      const hit = old.filter((s) => s.exam === r.exam && same(s))[0];
      if (hit) return hit;
    }
    const n = bare(r.name);
    if (a[n] !== 1 || b[n] !== 1) return undefined;
    const hit = old.filter((s) => same(s))[0];
    return (hit.id && r.id) || (hit.exam && r.exam) ? undefined : hit;
  };
}
const colsWith = (cols: string[], more: string[]): string[] => cols.concat(more.filter((c) => cols.indexOf(c) < 0));
/** 반이나 과목 전체의 평균 칸은 학생마다 같은 값이라 나눌 때 볼 점수가 아니다 */
const COMMON = /(?:(?<!전\s?)과목|학급|반|전체|학년|집단|응시자)\s*평균/;
const guessCol = (all: string[], cols: string[] = all.filter((c) => !COMMON.test(c))): string => [/평균/, /총점|합계|총합/, /환산|점수|성적/].map((re) => cols.filter((c) => re.test(c))[0]).filter((x) => !!x)[0] || cols[0] || all[0] || '';
const guessLow = (col: string): boolean => /등급|석차|순위|등수/.test(col);
/** 점수 칸 목록을 지금 학생에게 있는 것으로 맞추고, 고른 칸이 없어졌으면 다시 고른다 */
export function tidyCols(d: ICaDraft): ICaDraft {
  const cols = d.cols.filter((c) => d.list.some((s) => s.sc[c] !== undefined));
  if (d.col && cols.indexOf(d.col) >= 0) return { ...d, cols };
  const col = guessCol(cols);
  return { ...d, cols, col, low: guessLow(col) };
}
export const pickCol = (d: ICaDraft, col: string): ICaDraft => ({ ...d, col, low: guessLow(col) });
/** 지금 반 번호로 어느 쪽인지. 두 쪽에 다 들거나 어느 쪽에도 없으면 undefined(짐작해 넣지 않는다) */
export function sideByClass(d: Pick<ICaDraft, 'from'>, c: number | undefined): Side | undefined {
  if (c === undefined) return undefined;
  const l = MAIN.filter((s) => numbersIn(d.from[s]).indexOf(c) >= 0);
  return l.length === 1 ? l[0] : undefined;
}
/** 반 범위대로 학생을 다시 나눈다(담당자가 따로 정한 학생은 그대로) */
export const split = (d: ICaDraft): ICaDraft => ({
  ...d,
  list: d.list.map((s) => {
    if (s.own) return s;
    const side = sideByClass(d, oldClass(s));
    if (side === s.side) return s;
    const next = { ...s, side };
    if (!side) delete next.side;
    return next;
  })
});
/** 새 반 범위 정하기(undefined면 비움) */
export function setRange(d: ICaDraft, side: Side, r: ICaRange | undefined): ICaDraft {
  const range = { ...d.range };
  if (r) range[side] = r;
  else delete range[side];
  return { ...d, range };
}
/** 지금 반 범위 정하기(undefined면 비움). 새 반 범위를 따로 고치지 않았으면 함께 맞춘다 */
export function setFrom(d: ICaDraft, side: Side, r: ICaRange | undefined): ICaDraft {
  const was = d.from[side];
  const now = d.range[side];
  const follow = !now || (!!was && was.from === now.from && was.to === now.to);
  const from = { ...d.from };
  if (r) from[side] = r;
  else delete from[side];
  return split({ ...(follow ? setRange(d, side, r) : d), from });
}
/** 담당자가 고른 학생들을 한쪽으로. undefined면 반 범위대로 되돌린다 */
export function setSide(d: ICaDraft, ks: string[], side: Side | undefined): ICaDraft {
  const list = d.list.map((s) => {
    if (ks.indexOf(s.k) < 0) return s;
    const next: ICaStudent = { ...s };
    // 직업반으로 보내면 따로 정해 두었던 쪽을 적어 두고, 직업반에서 나오면 지운다
    if (side === 'j') {
      if (s.side !== 'j') delete next.was;
      if (s.own && s.side && s.side !== 'j') next.was = s.side;
    } else {
      delete next.was;
      delete next.listed;
    }
    if (side) return { ...next, side, own: true };
    delete next.own;
    return next;
  });
  return split({ ...d, list });
}
/** 넣은 학생 가운데 어느 쪽에도 안 고른(또는 두 쪽에 다 고른) 반과 학생 수. 반 번호가 없는 학생은 c가 없다 */
export function looseClasses(d: ICaDraft): { c?: number; n: number; both: boolean }[] {
  const m: { [c: string]: number } = {};
  loose(d).forEach((s) => (m[String(oldClass(s) || 0)] = (m[String(oldClass(s) || 0)] || 0) + 1));
  return Object.keys(m)
    .map(Number)
    .sort((a, b) => a - b)
    .map((c) => ({ ...(c ? { c } : {}), n: m[c], both: MAIN.every((s) => numbersIn(d.from[s]).indexOf(c) >= 0) }));
}
/**
 * 엑셀이나 명단에서 읽은 학생을 넣는다. keep이면 이미 있는 학생은 그대로 두고 점수를 채우며 없는 학생을 더하고, 아니면 모두 바꾼다.
 * 어느 쪽이든 같은 학생은 분리·같은 반과 표시를 이어 간다
 */
export function putStudents(d: ICaDraft, rows: ICaIn[], cols: string[], file?: string, keep?: boolean): ICaDraft {
  const find = matcher(d.list, rows);
  const key = nextKey(d);
  const used: { [k: string]: boolean } = Object.create(null);
  let n = 0;
  const now = rows.map((r): ICaStudent => {
    const x = find(r);
    const hit = x && !used[x.k] ? x : undefined;
    const k = hit ? hit.k : key(n++);
    used[k] = true;
    return { ...(hit && hit.own ? { own: true, side: hit.side } : {}), ...(hit && hit.was ? { was: hit.was } : {}), ...(hit && hit.listed ? { listed: true } : {}), k, name: r.name, sc: { ...(keep && hit ? hit.sc : {}), ...r.sc }, ...inOf(r, keep ? hit : undefined) };
  });
  const files = file ? (keep ? d.files.filter((f) => f !== file).concat(file) : [file]) : keep ? d.files : [];
  if (!keep) {
    const kept = dropStudents(d, d.list.filter((s) => !used[s.k]).map((s) => s.k));
    return split(tidyCols({ ...kept, list: now, cols: colsWith(d.cols, cols), files }));
  }
  const by: { [k: string]: ICaStudent } = Object.create(null);
  now.forEach((s) => (by[s.k] = s));
  const old = d.list.map((s) => by[s.k] || s);
  const have = byKey(d);
  return split(tidyCols({ ...d, list: old.concat(now.filter((s) => !have[s.k])), cols: colsWith(d.cols, cols), files }));
}
/** 한 학생의 점수 적기(빈 글이면 지움). 숫자가 아니면 undefined를 돌려준다 */
export function setScore(d: ICaDraft, k: string, text: string): ICaDraft | undefined {
  const t = text.replace(/,/g, '').trim();
  if (t && !/^-?\d+(\.\d+)?$/.test(t)) return undefined;
  const col = d.col || '점수';
  const list = d.list.map((s) => {
    if (s.k !== k) return s;
    const sc = { ...s.sc };
    if (t) sc[col] = round4(Number(t));
    else delete sc[col];
    return { ...s, sc };
  });
  return { ...d, list, col, cols: colsWith(d.cols, [col]) };
}

// ---------------------------------------------------------------- 나누기 전 검사

export interface ICaDup {
  a: ICaStudent;
  b: ICaStudent;
}
/** 두 번 든 학생: 학번이나 수험 번호가 같은 학생(둘 다 없으면 이름이 같은 학생은 follow에서 따로 알림) */
export function dupes(d: ICaDraft): ICaDup[] {
  const out: ICaDup[] = [];
  const ids: { [id: string]: ICaStudent } = Object.create(null);
  const exams: { [id: string]: ICaStudent } = Object.create(null);
  d.list.forEach((s) => {
    const was = (s.id && ids[s.id]) || (s.exam && exams[s.exam]) || undefined;
    if (was) out.push({ a: was, b: s });
    if (s.id && !ids[s.id]) ids[s.id] = s;
    if (s.exam && !exams[s.exam]) exams[s.exam] = s;
  });
  return out;
}
/** 이름은 같은데 학번이나 수험 번호로 가를 수 없는 학생(두 번 넣은 것인지 확인하시게) */
export function twins(d: ICaDraft): ICaStudent[][] {
  const m: { [n: string]: ICaStudent[] } = Object.create(null);
  d.list.forEach((s) => (m[bare(s.name)] = (m[bare(s.name)] || []).concat(s)));
  return Object.keys(m)
    .map((n) => m[n])
    .filter((l) => l.length > 1 && l.some((s) => !s.id && !s.exam));
}

export type CaBadKind = 'range' | 'none' | 'side' | 'few' | 'dup' | 'clique' | 'clash';
export interface ICaBad {
  kind: CaBadKind;
  text: string;
  side?: Side;
  /** 걸린 학생 */
  ks?: string[];
}
/** 서로 모두 떼어야 하는 학생이 max명보다 많은 무리를 찾는다(가장 큰 것 하나) */
export function bigClique(keys: string[], pairs: Pair[], max: number): string[] | undefined {
  const adj: { [k: string]: { [k: string]: boolean } } = Object.create(null);
  pairs.forEach(([a, b]) => {
    (adj[a] = adj[a] || Object.create(null))[b] = true;
    (adj[b] = adj[b] || Object.create(null))[a] = true;
  });
  const nodes = keys.filter((k) => adj[k] && Object.keys(adj[k]).length >= max).sort((a, b) => Object.keys(adj[b]).length - Object.keys(adj[a]).length);
  let best: string[] = [];
  let left = 200000;
  const grow = (r: string[], p: string[]): void => {
    if (left-- <= 0) return;
    if (r.length > best.length) best = r;
    for (let i = 0; i < p.length; i++) {
      if (r.length + p.length - i <= Math.max(best.length, max)) return;
      grow(
        r.concat(p[i]),
        p.slice(i + 1).filter((x) => adj[p[i]][x])
      );
    }
  };
  grow([], nodes);
  return best.length > max ? best : undefined;
}
/** 학번의 번호는 두 자리 */
const MAX_NUM = 99;
/** 두 쪽에 모두 들어 있는 새 반 번호(학생이 있는 쪽끼리만). 비었으면 겹치지 않음 */
export function overlaps(d: ICaDraft): string[] {
  const used = SIDES.filter((s) => sideOf(d, s).length > 0);
  const out: string[] = [];
  used.forEach((a, i) =>
    used.slice(i + 1).forEach((b) => {
      const l = classesOf(d, a).filter((c) => classesOf(d, b).indexOf(c) >= 0);
      if (l.length) out.push(`새 ${l.map((c) => `${c}반`).join(', ')}이 ${SIDE_NAME[a]}과 ${SIDE_NAME[b]}에 모두 들어 있습니다.`);
    })
  );
  return out;
}
/** 이대로는 나눌 수 없는 까닭들(비었으면 나눌 수 있음) */
export function stops(d: ICaDraft): ICaBad[] {
  const out: ICaBad[] = [];
  const used = SIDES.filter((s) => sideOf(d, s).length > 0);
  if (!d.list.length) return [{ kind: 'none', text: '학생을 먼저 넣어 주세요.' }];
  const free = loose(d);
  if (free.length) out.push({ kind: 'side', ks: free.map((s) => s.k), text: `일반반인지 과중반인지 정하지 않은 학생이 ${free.length}명 있습니다.` });
  used.forEach((s) => {
    const n = sideOf(d, s).length;
    const cls = classesOf(d, s);
    if (!cls.length) out.push({ kind: 'range', side: s, text: d.range[s] ? `${SIDE_NAME[s]} 반 범위가 거꾸로 되어 있습니다.` : `${SIDE_NAME[s]}이 새 학년에 몇 반부터 몇 반까지인지 골라 주세요.` });
    else if (n < cls.length) out.push({ kind: 'few', side: s, text: `${SIDE_NAME[s]} 학생이 ${n}명인데 반은 ${cls.length}개입니다.` });
    else if (n > cls.length * MAX_NUM) out.push({ kind: 'few', side: s, text: `${SIDE_NAME[s]} 학생 ${n}명을 ${cls.length}개 반으로 나누면 번호가 두 자리를 넘습니다. 반 수를 늘려 주세요.` });
  });
  if (!out.length) overlaps(d).forEach((text) => out.push({ kind: 'range', text }));
  dupes(d).forEach(({ a, b }) => out.push({ kind: 'dup', ks: [a.k, b.k], text: a.name === b.name ? `${a.name}(${a.id || a.exam}) 학생이 두 번 들어 있습니다.` : `${a.name}, ${b.name} 학생의 번호가 같습니다(${a.id && a.id === b.id ? a.id : a.exam}).` }));
  if (out.length) return out;
  used.forEach((s) => {
    const k = classesOf(d, s).length;
    const l = bigClique(sideOf(d, s).map((x) => x.k), sidePairs(d, 1).filter(([a]) => byKey(d)[a].side === s), k);
    if (l) out.push({ kind: 'clique', side: s, ks: l, text: k === 1 ? `${SIDE_NAME[s]}은 한 반이라 1순위 학생을 분리할 수 없습니다` : `서로 모두 분리해야 하는 ${SIDE_NAME[s]} 학생이 ${l.length}명인데 ${SIDE_NAME[s]}은 ${k}개입니다` });
  });
  // 예외로 고른 쌍이라도 두 순위에 함께 넣은 것은 잘못 넣은 것이다
  const one = keysOf(pairsOf(d.groups[1]));
  sidePairs(d, 3).forEach(([a, b]) => one[pairKey(a, b)] && out.push({ kind: 'clash', ks: [a, b], text: '같은 두 학생을 분리와 같은 반에 모두 넣었습니다' }));
  return out;
}

export interface ICaRosterCheck {
  /** 앱에는 있는데 엑셀에 없는 학생 */
  missing: { id: string; name: string }[];
  /** 엑셀에는 있는데 앱에 없는 학생 */
  extra: ICaStudent[];
  /** 학번은 같은데 이름이 다름 */
  renamed: { s: ICaStudent; name: string }[];
  /** 이름은 같은데 학번이 다름(또는 엑셀에 학번이 없음) */
  moved: { s: ICaStudent; id: string }[];
  /** 앱에 있는 그 학년 학생 수 */
  total: number;
}
/** 앱에 있는 지금 학생 정보와 견줌. 견줄 수 없으면(신입생, 명단을 못 읽음) undefined: 부르는 쪽은 '확인하지 못함'으로 보여야 한다 */
export function checkRoster(d: ICaDraft, now: { id: string; name: string; formal?: string }[]): ICaRosterCheck | undefined {
  if (d.grade === 1 || !now.length) return undefined;
  const same = (s: ICaStudent, r: { name: string; formal?: string }): boolean => [r.name, r.formal || ''].map(bare).indexOf(bare(s.name)) >= 0;
  const byId: { [id: string]: { id: string; name: string; formal?: string } } = Object.create(null);
  now.forEach((r) => (byId[r.id] = r));
  const fits = (s: ICaStudent): boolean => !!s.id && !!byId[s.id] && same(s, byId[s.id]);
  // 학번과 이름이 모두 맞는 학생을 먼저 뺀다
  const met: { [id: string]: boolean } = Object.create(null);
  let extra = d.list.filter((s) => (fits(s) ? ((met[s.id!] = true), false) : true));
  let missing = now.filter((r) => !met[r.id]);
  const moved: ICaRosterCheck['moved'] = [];
  // 한쪽씩 남은 같은 이름이 하나뿐이면 같은 학생의 학번이 다른 것
  extra.forEach((s) => {
    const l = missing.filter((r) => same(s, r));
    if (l.length === 1 && extra.filter((x) => same(x, l[0])).length === 1) moved.push({ s, id: l[0].id });
  });
  missing = missing.filter((r) => !moved.some((x) => x.id === r.id));
  extra = extra.filter((s) => !moved.some((x) => x.s === s));
  // 남은 것 가운데 학번이 같으면 이름이 다르게 적힌 것
  const renamed: ICaRosterCheck['renamed'] = [];
  extra.forEach((s) => {
    const r = missing.filter((x) => x.id === s.id)[0];
    if (r && !renamed.some((x) => x.s.id === s.id)) renamed.push({ s, name: r.name });
  });
  missing = missing.filter((r) => !renamed.some((x) => x.s.id === r.id));
  extra = extra.filter((s) => !renamed.some((x) => x.s === s));
  return { total: now.length, missing, extra, moved, renamed };
}

// ---------------------------------------------------------------- 결과 보기

export interface ICaRow {
  side: Side;
  c: number;
  n: number;
  /** 점수가 있는 학생의 평균, 가장 잘하는 학생과 가장 못하는 학생의 점수 */
  mean?: number;
  best?: number;
  worst?: number;
  /** 성적 다섯 구간(상위 20%부터)의 학생 수 */
  bands: number[];
}
export interface ICaMiss {
  rank: Rank | 'care' | 'name';
  a: string;
  b: string;
  why: string;
}
export interface ICaReport {
  rows: ICaRow[];
  /** 반 평균의 가장 큰 차이 */
  gap: { [s in Side]?: number };
  kept: { [r in Rank]: { n: number; of: number } };
  care?: { n: number; of: number };
  /** 이름이 같은 쌍 가운데 다른 반이 된 쌍 */
  names?: { n: number; of: number };
  /** 담당자가 1순위 예외로 고른 쌍과, 그 쌍이 같은 반이 되었는지(없으면 비움) */
  skips?: { a: string; b: string; same: boolean }[];
  miss: ICaMiss[];
}
/** 성적 구간(0 = 상위 20% … 4 = 하위 20%): 일반반과 과중반을 따로, 점수 있는 학생만 */
export function bandsOf(d: ICaDraft): { [k: string]: number } {
  const out: { [k: string]: number } = Object.create(null);
  SIDES.forEach((s) => {
    const l = sideOf(d, s).filter((x) => scoreOf(d, x) !== undefined);
    ranked(d, l).forEach((x, i) => (out[x.k] = Math.floor((i * 5) / l.length)));
  });
  return out;
}
/** 잘하는 학생부터(점수가 같으면 넣은 차례) */
export function ranked(d: ICaDraft, l: ICaStudent[]): ICaStudent[] {
  return l
    .map((s, i) => ({ s, i, v: goodness(d, s) }))
    .sort((a, b) => (b.v === undefined ? -Infinity : b.v) - (a.v === undefined ? -Infinity : a.v) || a.i - b.i)
    .map((x) => x.s);
}
export function report(d: ICaDraft, at: CaAt): ICaReport {
  const m = byKey(d);
  const band = bandsOf(d);
  const rows: ICaRow[] = [];
  const gap: ICaReport['gap'] = {};
  SIDES.forEach((side) => {
    const l = sideOf(d, side);
    if (!l.length) return;
    const mine = classesOf(d, side).map((c): ICaRow => {
      const cl = l.filter((s) => at[s.k] === c);
      const sc = cl.map((s) => scoreOf(d, s)).filter((x): x is number => x !== undefined);
      const bands = [0, 0, 0, 0, 0];
      cl.forEach((s) => band[s.k] !== undefined && bands[band[s.k]]++);
      const lo = Math.min(...sc);
      const hi = Math.max(...sc);
      return { side, c, n: cl.length, bands, ...(sc.length ? { mean: sc.reduce((a, x) => a + x, 0) / sc.length, best: d.low ? lo : hi, worst: d.low ? hi : lo } : {}) };
    });
    const means = mine.map((r) => r.mean).filter((x): x is number => x !== undefined);
    if (means.length && !jobAlone(d, side)) gap[side] = Math.max(...means) - Math.min(...means);
    rows.push(...mine);
  });
  const miss: ICaMiss[] = [];
  const kept = {} as ICaReport['kept'];
  const name = (k: string): string => (m[k] ? shownName(d, m[k]) : '');
  const apart: { [k: string]: boolean } = Object.create(null);
  sidePairs(d, 1).forEach(([a, b]) => (apart[pairKey(a, b)] = true));
  const same = (a: string, b: string): boolean => at[a] !== undefined && at[a] === at[b];
  RANKS.forEach((r) => {
    const l = sidePairs(d, r);
    const bad = l.filter(([a, b]) => (r === 3 ? !same(a, b) : same(a, b)));
    kept[r] = { n: l.length - bad.length, of: l.length };
    bad.forEach(([a, b]) => miss.push({ rank: r, a, b, why: whyMissed(d, r, a, b, name, apart) }));
  });
  const np = namePairs(d);
  const badName = np.filter(([a, b]) => same(a, b));
  badName.forEach(([a, b]) => {
    if (apart[pairKey(a, b)]) return;
    const side = m[a].side!;
    const n = namesakes(d).filter((x) => x.ks.indexOf(a) >= 0)[0].ks.length;
    const k = classesOf(d, side).length;
    miss.push({ rank: 'name', a, b, why: k === 1 ? `${SIDE_NAME[side]}은 한 반이라 분리할 수 없습니다.` : !canPart(d, a) ? `이름이 같은 학생이 ${n}명인데 ${SIDE_NAME[side]}은 ${k}개라 모두 분리할 수는 없습니다.` : '이름이 같은데 같은 반입니다. 다시 나누거나 한 학생을 옮겨 주세요. 다시 나눠도 같으면 1순위와 얽혀 분리할 수 없는 것입니다.' });
  });
  const cp = carePairs(d);
  const badCare = cp.filter(([a, b]) => (d.careHow === 'same' ? !same(a, b) : same(a, b)));
  badCare.forEach(([a, b]) =>
    miss.push({ rank: 'care', a, b, why: d.careHow === 'same' ? (apart[pairKey(a, b)] ? '1순위로 분리해야 하는 두 학생이라 같은 반에 둘 수 없습니다.' : `1순위를 지키고 ${np.length ? '이름이 같은 학생을 분리하며 ' : ''}성적을 맞추느라 같은 반에 두지 못했습니다.`) : oneClass(d, m[a].side!) ? `${SIDE_NAME[m[a].side!]}은 한 반이라 분리할 수 없습니다.` : '반 수보다 따로 챙길 학생이 많거나, 성적을 맞추느라 분리하지 못했습니다.' })
  );
  const skips = skipped(d).map(([a, b]) => ({ a, b, same: same(a, b) }));
  return { rows, gap, kept, miss, ...(skips.length ? { skips } : {}), ...(cp.length ? { care: { n: cp.length - badCare.length, of: cp.length } } : {}), ...(np.length ? { names: { n: np.length - badName.length, of: np.length } } : {}) };
}
function whyMissed(d: ICaDraft, r: Rank, a: string, b: string, name: (k: string) => string, apart: { [k: string]: boolean }): string {
  if (r === 1) return '반드시 분리해야 하는데 같은 반입니다.';
  if (r === 2) {
    const g = d.groups[2].filter((x) => x.indexOf(a) >= 0 && x.indexOf(b) >= 0)[0] || [];
    const m = byKey(d);
    const side = m[a].side!;
    const n = g.filter((k) => m[k] && m[k].side === side).length;
    const k = classesOf(d, side).length;
    if (k === 1) return `${SIDE_NAME[side]}은 한 반이라 분리할 수 없습니다.`;
    if (n > k) return `한 묶음이 ${n}명인데 ${SIDE_NAME[side]}은 ${k}개라 모두 분리할 수는 없습니다.`;
    if (pairsOf(d.groups[3]).some(([x, y]) => pairKey(x, y) === pairKey(a, b))) return '2순위와 3순위에 모두 들어 있습니다.';
    return '1순위를 지키고 성적을 맞추느라 분리하지 못했습니다.';
  }
  if (apart[pairKey(a, b)]) return '1순위로 분리해야 하는 두 학생입니다.';
  // 한 학생과 함께 둘 두 학생이 서로 1순위
  const mates = (k: string): string[] => pairsOf(d.groups[3]).filter((p) => p.indexOf(k) >= 0).map((p) => (p[0] === k ? p[1] : p[0]));
  for (const [x, y] of [[a, b], [b, a]]) {
    const z = mates(x).filter((q) => q !== y && apart[pairKey(q, y)])[0];
    if (z) return `${name(x)} 학생은 ${name(y)}, ${name(z)} 학생 모두와 같은 반 묶음인데, 그 두 학생은 1순위로 분리해야 합니다. 한쪽만 같은 반에 둘 수 있습니다.`;
  }
  const alike: { [k: string]: boolean } = Object.create(null);
  namePairs(d).forEach(([x, y]) => (alike[pairKey(x, y)] = true));
  for (const [x, y] of [[a, b], [b, a]]) {
    const z = mates(x).filter((q) => q !== y && alike[pairKey(q, y)])[0];
    if (z) return `${name(x)} 학생은 ${name(y)}, ${name(z)} 학생 모두와 같은 반 묶음인데, 그 두 학생은 이름이 같아 분리합니다. 한쪽만 같은 반에 둘 수 있습니다.`;
  }
  if (pairsOf(d.groups[2]).some(([x, y]) => pairKey(x, y) === pairKey(a, b))) return '2순위와 3순위에 모두 들어 있어 2순위를 먼저 지켰습니다.';
  return '1순위와 2순위를 지키고 성적을 맞추느라 같은 반에 두지 못했습니다.';
}

/** 결과가 온전한지: 모든 학생이 자기 쪽 반에 한 번씩, 1순위는 담당자가 고른 예외 말고 모두 지킴. 비었으면 온전함 */
export function broken(d: ICaDraft, at: CaAt): string[] {
  const m = byKey(d);
  const out: string[] = [];
  const name = (k: string): string => shownName(d, m[k]);
  const few = (l: string[]): string => `${l.slice(0, 5).join(', ')}${l.length > 5 ? ` 외 ${l.length - 5}명` : ''}`;
  const lost = d.list.filter((s) => at[s.k] === undefined);
  if (lost.length) out.push(`아직 반이 없는 학생이 ${lost.length}명 있습니다: ${few(lost.map((s) => name(s.k)))}`);
  const odd = d.list.filter((s) => at[s.k] !== undefined && (!s.side || classesOf(d, s.side).indexOf(at[s.k]) < 0));
  if (odd.length) out.push(`반 범위 밖에 있는 학생이 ${odd.length}명 있습니다: ${few(odd.map((s) => name(s.k)))}`);
  out.push(...overlaps(d));
  const size: { [c: number]: number } = {};
  d.list.forEach((s) => at[s.k] !== undefined && (size[at[s.k]] = (size[at[s.k]] || 0) + 1));
  Object.keys(size).forEach((c) => size[Number(c)] > MAX_NUM && out.push(`${c}반이 ${size[Number(c)]}명이라 번호가 두 자리를 넘습니다.`));
  dupes(d).forEach((x) => out.push(`${x.a.name}(${x.a.id || x.a.exam}) 학생이 두 번 들어 있습니다.`));
  // 쪽을 가리지 않고 모두 본다. 예외는 담당자가 고른 쌍뿐이다
  const free = keysOf(skipped(d));
  pairsOf(d.groups[1])
    .filter(([a, b]) => !free[pairKey(a, b)] && !!m[a] && !!m[b] && at[a] !== undefined && at[a] === at[b])
    .forEach(([a, b]) => out.push(`1순위인 ${name(a)}, ${name(b)} 학생이 같은 ${at[a]}반입니다.`));
  return out;
}

// ---------------------------------------------------------------- 손으로 고치기

export interface ICaMoveTo {
  c: number;
  /** me = 지금 반, ok = 옮길 수 있음, warn = 이름이 같은 학생이 있거나 2순위에 안 맞음, no = 1순위라 못 옮김 */
  state: 'me' | 'ok' | 'warn' | 'no';
  /** 걸리는 학생 */
  ks: string[];
  /** 그 가운데 이름이 같은 학생 */
  names?: string[];
  /** 그 가운데 1순위 예외로 고른 상대 */
  skips?: string[];
}
const mates = (pairs: Pair[], k: string): string[] => pairs.filter((p) => p[0] === k || p[1] === k).map((p) => (p[0] === k ? p[1] : p[0]));
export function moveTargets(d: ICaDraft, at: CaAt, k: string): ICaMoveTo[] {
  const s = byKey(d)[k];
  if (!s || !s.side) return [];
  const no = mates(sidePairs(d, 1), k);
  const soft = mates(sidePairs(d, 2), k);
  const alike = mates(namePairs(d), k);
  const free = mates(skipped(d), k);
  return classesOf(d, s.side).map((c): ICaMoveTo => {
    if (at[k] === c) return { c, state: 'me', ks: [] };
    const bad = no.filter((x) => at[x] === c);
    if (bad.length) return { c, state: 'no', ks: bad };
    const names = alike.filter((x) => at[x] === c);
    if (names.length && canPart(d, k)) return { c, state: 'no', ks: names, names };
    const skips = free.filter((x) => at[x] === c);
    const poor = uniq(skips.concat(names, soft.filter((x) => at[x] === c)));
    return poor.length ? { c, state: 'warn', ks: poor, ...(names.length ? { names } : {}), ...(skips.length ? { skips } : {}) } : { c, state: 'ok', ks: [] };
  });
}
/** 두 학생의 반을 바꾸거나(b), 한 학생만 옮긴다(c) */
export const swapped = (at: CaAt, a: string, b: string): CaAt => ({ ...at, [a]: at[b], [b]: at[a] });
export const moved = (at: CaAt, a: string, c: number): CaAt => ({ ...at, [a]: c });
/** 이 배치에서 같은 반이 된 1순위(또는 2순위) 쌍 가운데 이 학생들이 든 것 */
export function clashes(d: ICaDraft, at: CaAt, r: 1 | 2, ks: string[]): Pair[] {
  return sidePairs(d, r).filter(([a, b]) => at[a] !== undefined && at[a] === at[b] && (ks.indexOf(a) >= 0 || ks.indexOf(b) >= 0));
}
/** 이 배치에서 같은 반이 된, 이름이 같은 쌍 */
export const nameClashes = (d: ICaDraft, at: CaAt): Pair[] => namePairs(d).filter(([a, b]) => at[a] !== undefined && at[a] === at[b]);
/** 이 학생과 이름이 같은 학생들을 모두 다른 반에 넣을 수 있는지 */
export function canPart(d: ICaDraft, k: string): boolean {
  const g = namesakes(d).filter((x) => x.ks.indexOf(k) >= 0)[0];
  return !!g && g.fits;
}
/** 이 바꿈으로 새로 같은 반이 되는, 이름이 같은 쌍 */
export function newNames(d: ICaDraft, a: CaAt, b: CaAt): Pair[] {
  const was = nameClashes(d, a).map(([x, y]) => pairKey(x, y));
  return nameClashes(d, b).filter(([x, y]) => was.indexOf(pairKey(x, y)) < 0);
}
/** 이 바꿈으로 새로 같은 반이 되는, 1순위 예외로 고른 쌍 */
export const newSkips = (d: ICaDraft, a: CaAt, b: CaAt): Pair[] => skipped(d).filter(([x, y]) => a[x] !== a[y] && b[x] !== undefined && b[x] === b[y]);
/** 배치의 나쁜 정도(작을수록 좋음): 1순위, 1순위 예외, 이름이 같은 학생, 2순위, 3순위, 따로 챙길 학생, 반 평균 차이, 구간 치우침 */
/** 예외로 고른 쌍이 같은 반일 때의 값. 모두 더해도 1순위 한 쌍보다 작아야 예외가 아닌 1순위를 대신 어기지 않는다 */
export const skipWeight = (d: ICaDraft): number => Math.min(WEIGHT.skip, (WEIGHT[1] * 0.8) / Math.max(1, skipped(d).length));
export function costOf(d: ICaDraft, at: CaAt, side: Side): number {
  const m = byKey(d);
  const here = ([a]: Pair): boolean => m[a].side === side;
  const same = ([a, b]: Pair): boolean => at[a] === at[b];
  let cost = WEIGHT[1] * sidePairs(d, 1).filter((p) => here(p) && same(p)).length;
  cost += skipWeight(d) * skipped(d).filter((p) => here(p) && same(p)).length;
  cost += WEIGHT.name * nameClashes(d, at).filter(here).length;
  cost += WEIGHT[2] * sidePairs(d, 2).filter((p) => here(p) && same(p)).length;
  cost += WEIGHT[3] * sidePairs(d, 3).filter((p) => here(p) && !same(p)).length;
  cost += WEIGHT.care * carePairs(d).filter((p) => here(p) && (d.careHow === 'same' ? !same(p) : same(p))).length;
  const { v, band } = levels(d, side);
  const l = sideOf(d, side);
  classesOf(d, side).forEach((c) => {
    let sum = 0;
    const b = [0, 0, 0, 0, 0];
    l.forEach((s, i) => {
      if (at[s.k] !== c) return;
      sum += v[i];
      b[band[i]]++;
    });
    cost += WEIGHT.mean * sum * sum + WEIGHT.band * b.reduce((x, n) => x + (n * n) / 2, 0);
  });
  return cost;
}
/** 나누기에 쓰는 성적: 평균을 0, 퍼진 정도를 15로 맞춘 값(점수든 등급이든 같게)과 다섯 구간. 점수가 없는 학생은 가운데로 본다 */
export function levels(d: ICaDraft, side: Side): { v: number[]; band: number[] } {
  const l = sideOf(d, side);
  const raw = l.map((s) => goodness(d, s));
  const got = raw.filter((x): x is number => x !== undefined);
  const mean = got.length ? got.reduce((a, x) => a + x, 0) / got.length : 0;
  const sd = Math.sqrt(got.reduce((a, x) => a + (x - mean) * (x - mean), 0) / Math.max(1, got.length));
  const v = raw.map((x) => (x === undefined || !sd ? 0 : ((x - mean) * 15) / sd));
  const order = v.map((_, i) => i).sort((a, b) => v[b] - v[a] || a - b);
  const band: number[] = [];
  order.forEach((i, r) => (band[i] = Math.floor((r * 5) / l.length)));
  return { v, band };
}
/** 그 반에서 바꾸기에 가장 알맞은 학생(1순위를 어기지 않는 것만). ok = 더 지킬 것 */
export function bestPartner(d: ICaDraft, at: CaAt, k: string, c: number, ok: (b: string) => boolean = () => true): { b: string; cost: number } | undefined {
  const s = byKey(d)[k];
  const side = s && s.side;
  if (!side) return undefined;
  let best: { b: string; cost: number } | undefined;
  sideOf(d, side)
    .filter((x) => at[x.k] === c && x.k !== k)
    .forEach((x) => {
      const next = swapped(at, k, x.k);
      if (!ok(x.k) || clashes(d, next, 1, [k, x.k]).length || newNames(d, at, next).some(([a]) => canPart(d, a))) return;
      const cost = costOf(d, next, side);
      if (!best || cost < best.cost) best = { b: x.k, cost };
    });
  return best;
}

// ---------------------------------------------------------------- 새 학번

export interface ICaNumbered {
  s: ICaStudent;
  c: number;
  num: number;
  /** 새 학번 5자리 */
  id: string;
}
const pad2 = (n: number): string => (n < 10 ? `0${n}` : String(n));
const sorter = typeof Intl !== 'undefined' && Intl.Collator ? new Intl.Collator('ko') : undefined;
const cmp = (a: string, b: string): number => (sorter ? sorter.compare(a, b) : a < b ? -1 : a > b ? 1 : 0);
/** 반마다 이름 가나다순으로 번호를 매긴다. 이름이 같으면 옛 학번(신입생은 수험 번호)이 빠른 학생이 먼저 */
export function numbered(d: ICaDraft, at: CaAt): ICaNumbered[] {
  const all: { [c: number]: ICaStudent[] } = {};
  d.list.forEach((s) => at[s.k] !== undefined && (all[at[s.k]] = (all[at[s.k]] || []).concat(s)));
  const out: ICaNumbered[] = [];
  Object.keys(all)
    .map(Number)
    .sort((a, b) => a - b)
    .forEach((c) =>
      all[c]
        .slice()
        .sort((a, b) => cmp(bare(a.name), bare(b.name)) || cmp(a.id || '', b.id || '') || cmp(a.exam || '', b.exam || '') || Number(a.k.slice(1)) - Number(b.k.slice(1)))
        .forEach((s, i) => out.push({ s, c, num: i + 1, id: `${d.grade}${pad2(c)}${pad2(i + 1)}` }))
    );
  return out;
}

/** 성적, 분리 목록, 같은 반, 따로 챙길 표시를 지우고 반 명단만 남긴다 */
export function wipeDraft(d: ICaDraft): ICaDraft {
  return { v: 1, year: d.year, grade: d.grade, from: d.from, range: d.range, files: [], cols: [], col: '', groups: { 1: [], 2: [], 3: [] }, care: [], careHow: 'none', list: d.list.map((s) => ({ ...s, sc: {} })), ...(d.at ? { at: d.at } : {}), wiped: true };
}

// ---------------------------------------------------------------- 저장한 것 읽기

const isObj = (x: unknown): x is Record<string, unknown> => !!x && typeof x === 'object' && !Array.isArray(x);
const text = (x: unknown): string => (typeof x === 'string' ? x : '');
const intIn = (x: unknown, a: number, b: number): x is number => typeof x === 'number' && Math.floor(x) === x && x >= a && x <= b;
/** 파일에서 읽은 초안. 모양이 다르면 undefined(덮어쓰지 않게 부르는 쪽이 멈춘다) */
export function readDraft(x: unknown): ICaDraft | undefined {
  if (!isObj(x) || x.v !== 1 || !intIn(x.grade, 1, 3) || !intIn(x.year, 2020, 2100) || !Array.isArray(x.list)) return undefined;
  const d = emptyDraft(x.year, x.grade as 1 | 2 | 3);
  const seen: { [k: string]: boolean } = Object.create(null);
  for (const o of x.list) {
    if (!isObj(o) || !/^k\d+$/.test(text(o.k)) || seen[text(o.k)] || !text(o.name)) return undefined;
    seen[text(o.k)] = true;
    const sc: { [c: string]: number } = {};
    if (isObj(o.sc)) Object.keys(o.sc).forEach((c) => typeof (o.sc as Record<string, unknown>)[c] === 'number' && isFinite((o.sc as Record<string, number>)[c]) && (sc[c] = (o.sc as Record<string, number>)[c]));
    d.list.push({ k: text(o.k), name: text(o.name), sc, ...(o.side === 'g' || o.side === 's' || (o.side === 'j' && d.grade === JOB_GRADE) ? { side: o.side as Side } : {}), ...(o.own === true ? { own: true } : {}), ...(d.grade === JOB_GRADE && (o.was === 'g' || o.was === 's') ? { was: o.was as Side } : {}), ...(d.grade === JOB_GRADE && o.added === true ? { added: true } : {}), ...(d.grade === JOB_GRADE && o.listed === true ? { listed: true } : {}), ...(intIn(o.cls, 1, MAX_CLS) ? { cls: o.cls } : {}), ...(text(o.id) ? { id: text(o.id) } : {}), ...(text(o.exam) ? { exam: text(o.exam) } : {}) });
  }
  (['from', 'range'] as const).forEach((f) => {
    const o = isObj(x[f]) ? (x[f] as Record<string, unknown>) : {};
    SIDES.forEach((s) => {
      const r = o[s];
      if (isObj(r) && intIn(r.from, 1, MAX_CLS) && intIn(r.to, 1, MAX_CLS)) d[f][s] = { from: r.from, to: r.to };
    });
  });
  d.files = Array.isArray(x.files) ? x.files.filter((f): f is string => typeof f === 'string') : [];
  const keys = (l: unknown): string[] => (Array.isArray(l) ? uniq(l.filter((k): k is string => typeof k === 'string' && !!seen[k])) : []);
  const groups = isObj(x.groups) ? x.groups : {};
  RANKS.forEach((r) => {
    const g = groups[r];
    d.groups[r] = Array.isArray(g) ? g.map(keys).filter((l) => l.length > 1) : [];
  });
  d.care = keys(x.care);
  if (x.careHow === 'same' || x.careHow === 'apart') d.careHow = x.careHow;
  if (Array.isArray(x.skip)) d.skip = x.skip.map(keys).filter((l): l is Pair => l.length === 2);
  if (isObj(x.job) && Array.isArray(x.job.rows) && d.grade === JOB_GRADE)
    d.job = { file: text(x.job.file), rows: x.job.rows.filter((r): r is Record<string, unknown> => isObj(r) && !!text(r.name)).map((r) => ({ name: text(r.name), ...(text(r.id) ? { id: text(r.id) } : {}), ...(intIn(r.cls, 1, MAX_CLS) ? { cls: r.cls } : {}), ...(seen[text(r.k)] ? { k: text(r.k) } : {}) })) };
  d.cols = Array.isArray(x.cols) ? uniq(x.cols.filter((c): c is string => typeof c === 'string' && !!c)) : [];
  d.col = d.cols.indexOf(text(x.col)) >= 0 ? text(x.col) : '';
  if (typeof x.low === 'boolean') d.low = x.low;
  const at = (o: unknown): CaAt | undefined => {
    if (!isObj(o)) return undefined;
    const m: CaAt = {};
    Object.keys(o).forEach((k) => seen[k] && intIn(o[k], 1, MAX_CLS) && (m[k] = o[k] as number));
    return m;
  };
  if (isObj(x.plans) && isObj(x.plans.at) && text(x.plans.sum)) {
    const l = METHODS.map((m) => at((x.plans as { at: Record<string, unknown> }).at[m]));
    if (l.every((a) => !!a)) d.plans = { sum: text(x.plans.sum), at: { zig: l[0]!, band: l[1]!, auto: l[2]! } };
  }
  const final = at(x.at);
  if (final) d.at = final;
  if (METHODS.indexOf(x.method as Method) >= 0) d.method = x.method as Method;
  if (intIn(x.edited, 1, 1e6)) d.edited = x.edited;
  if (x.wiped === true) d.wiped = true;
  return tidySkip(d);
}
