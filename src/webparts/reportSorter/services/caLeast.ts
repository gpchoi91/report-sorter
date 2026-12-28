import { CaAt, ICaDraft, METHODS, Method, Pair, SIDES, Side, byKey, classesOf, nameKey, pairKey, sideOf, sidePairs } from './classAssign';
import { CaStuckError, solveAll } from './caSolve';

/**
 * 1순위를 모두 지킬 수 없을 때, 가장 적게 어기는 안을 찾는다. 찾은 안은 화면에만 있고, 담당자가 고르기 전에는 초안에 넣지 않는다.
 * 1순위로 이어진 묶음마다 모든 나누기를 따져 보아(가지치기), 같은 반이 될 수밖에 없는 쌍이 가장 적은 것들을 모은다.
 */
export interface ICaLeast {
  /** 안마다: 예외로 두어야 하는 1순위 쌍 */
  plans: Pair[][];
  /** 끝까지 따져 보았는지. false면 찾은 것 가운데 가장 적은 것 */
  sure: boolean;
  /** 담당자가 안 된다고 한 쌍을 빼고는 방법이 없음 */
  blocked: boolean;
}
export const PLAN_MAX = 3;
const COST = 10000;
const NEVER = 1e8;
const STEPS = 300000;
const SETS = 60;

/** 1순위로 이어진 묶음 하나를 k개 반에: 같은 반이 되는 쌍의 값이 가장 작은 나누기들 */
function leastOf(all: string[], every: Pair[], k: number, cost: (p: Pair) => number): { cost: number; sets: Pair[][]; sure: boolean } {
  // 이어진 학생이 반 수보다 적은 학생은 언제나 빈 반이 있어 어길 일이 없다. 되풀이해 빼면 정말 얽힌 학생만 남는다
  let ks = all;
  let pairs = every;
  for (;;) {
    const n: { [x: string]: number } = Object.create(null);
    pairs.forEach(([a, b]) => ((n[a] = (n[a] || 0) + 1), (n[b] = (n[b] || 0) + 1)));
    const left = ks.filter((x) => (n[x] || 0) >= k);
    if (left.length === ks.length) break;
    ks = left;
    pairs = pairs.filter(([a, b]) => left.indexOf(a) >= 0 && left.indexOf(b) >= 0);
  }
  if (!ks.length) return { cost: 0, sets: [[]], sure: true };
  const adj: { [x: string]: { o: string; w: number }[] } = Object.create(null);
  pairs.forEach((p) => {
    const w = cost(p);
    (adj[p[0]] = adj[p[0]] || []).push({ o: p[1], w });
    (adj[p[1]] = adj[p[1]] || []).push({ o: p[0], w });
  });
  // 이미 놓은 학생과 많이 이어진 학생부터(일찍 막히는 것을 먼저 본다)
  const order: string[] = [];
  const left = ks.slice();
  while (left.length) {
    const tied = (x: string): number => adj[x].filter((e) => order.indexOf(e.o) >= 0).length;
    left.sort((a, b) => tied(b) - tied(a) || adj[b].length - adj[a].length);
    order.push(left.shift()!);
  }
  const at: { [x: string]: number } = Object.create(null);
  let best = Infinity;
  let sets: Pair[][] = [];
  let seen: { [s: string]: boolean } = Object.create(null);
  let steps = STEPS;
  const put = (i: number, used: number, now: number): void => {
    if (steps-- <= 0 || best === 0 || now > best || (now === best && sets.length >= SETS)) return;
    if (i === order.length) {
      if (now < best) {
        best = now;
        sets = [];
        seen = Object.create(null);
      }
      const l = pairs.filter(([a, b]) => at[a] === at[b]);
      const id = l.map(([a, b]) => pairKey(a, b)).sort().join();
      if (!seen[id]) {
        seen[id] = true;
        sets.push(l);
      }
      return;
    }
    const x = order[i];
    const add = Array.from({ length: Math.min(k, used + 1) }, (_, c) => ({ c, w: adj[x].reduce((n, e) => n + (at[e.o] === c ? e.w : 0), 0) }));
    add
      .sort((a, b) => a.w - b.w || b.c - a.c)
      .forEach(({ c, w }) => {
        at[x] = c;
        put(i + 1, Math.max(used, c + 1), now + w);
        delete at[x];
      });
  };
  put(0, 0, 0);
  return { cost: best, sets, sure: steps > 0 };
}
/** 1순위로 이어진 학생 묶음들 */
function clusters(pairs: Pair[]): { ks: string[]; pairs: Pair[] }[] {
  const of: { [k: string]: string } = Object.create(null);
  const root = (k: string): string => {
    let x = k;
    while (of[x] !== x) x = of[x];
    return x;
  };
  pairs.forEach(([a, b]) => {
    of[a] = of[a] || a;
    of[b] = of[b] || b;
    of[root(a)] = root(b);
  });
  const m: { [r: string]: { ks: string[]; pairs: Pair[] } } = Object.create(null);
  Object.keys(of).forEach((k) => (m[root(k)] = m[root(k)] || { ks: [], pairs: [] }).ks.push(k));
  pairs.forEach((p) => m[root(p[0])].pairs.push(p));
  return Object.keys(m).map((r) => m[r]);
}
const bare = (d: ICaDraft): ICaDraft => {
  const next = { ...d };
  delete next.skip;
  return next;
};
/** 쪽마다 1순위 묶음과 새 반 수 */
const parts = (d: ICaDraft): { side: Side; k: number; ks: string[]; pairs: Pair[] }[] => {
  const m = byKey(d);
  const all = sidePairs(d, 1);
  return SIDES.filter((s) => sideOf(d, s).length > 0 && classesOf(d, s).length > 0).reduce(
    (l: { side: Side; k: number; ks: string[]; pairs: Pair[] }[], side) => l.concat(clusters(all.filter(([a]) => m[a].side === side)).map((x) => ({ side, k: classesOf(d, side).length, ...x }))),
    []
  );
};
/** 지금 고른 예외까지 두고도 1순위를 모두 지킬 수 없는 것이 확실한지 */
export const mustBreak = (d: ICaDraft): boolean =>
  parts(d).some((x) => {
    const r = leastOf(x.ks, x.pairs, x.k, () => 1);
    return r.sure && r.cost > 0;
  });
/** 가장 적게 어기는 안들. never = 담당자가 '이 둘은 안 돼요'라고 한 쌍 */
export function leastSkips(d: ICaDraft, never: Pair[] = [], max = PLAN_MAX): ICaLeast {
  const m = byKey(d);
  const no: { [p: string]: boolean } = Object.create(null);
  never.forEach(([a, b]) => (no[pairKey(a, b)] = true));
  const had: { [p: string]: boolean } = Object.create(null);
  (d.skip || []).forEach(([a, b]) => (had[pairKey(a, b)] = true));
  let sure = true;
  let blocked = false;
  // 앞에서 고른 예외가 있으면 그것을, 이름이 같은 쌍은 되도록 나중에
  const cost = (p: Pair): number => (no[pairKey(p[0], p[1])] ? NEVER : COST) + (nameKey(m[p[0]].name) === nameKey(m[p[1]].name) ? 1 : 0) - (had[pairKey(p[0], p[1])] ? 2 : 0);
  const got = parts(bare(d)).map((x) => {
    // 한 반뿐이면 고를 것이 없다: 모두 같은 반이 된다
    if (x.k === 1) return [x.pairs];
    const r = leastOf(x.ks, x.pairs, x.k, cost);
    sure = sure && r.sure;
    // 끝까지 따져 본 것이 아니면 방법이 없다고 하지 않는다
    if (r.sure && r.cost >= NEVER / 2) blocked = true;
    return r.sets;
  });
  const plans: Pair[][] = [];
  const most = Math.max(1, ...got.map((l) => l.length));
  for (let i = 0; i < most && plans.length < max; i++) plans.push(got.reduce((l: Pair[], x) => l.concat(x[i % x.length] || []), []));
  return { plans: blocked ? plans : plans.filter((l) => !l.some(([a, b]) => no[pairKey(a, b)])), sure, blocked };
}

export interface ICaOffer {
  /** 예외로 둘 쌍 */
  pairs: Pair[];
  /** 그대로 나눈 세 가지 결과 */
  at: { [m in Method]: CaAt };
}
/** 안마다 실제로 나눠 본다(새 반을 보여 주려고, 그리고 정말 되는지 확인하려고). 안 되는 안은 뺀다 */
export async function offers(d: ICaDraft, never: Pair[], seed: number, on: (ratio: number) => void = () => undefined, stopped: () => boolean = () => false): Promise<{ list: ICaOffer[]; sure: boolean; blocked: boolean } | undefined> {
  const r = leastSkips(d, never);
  // 안 된다고 한 쌍을 다시 내놓지 않는다
  if (r.blocked) return { list: [], sure: r.sure, blocked: true };
  const no = never.map(([a, b]) => pairKey(a, b));
  const list: ICaOffer[] = [];
  let { sure } = r;
  for (let i = 0; i < r.plans.length; i++) {
    let pairs = r.plans[i];
    // 반 인원 때문에 더 걸리는 쌍이 있으면 그 쌍까지 더해 한두 번 더 해 본다
    for (let t = 0; t < 3; t++) {
      try {
        const got = await solveAll({ ...d, skip: pairs }, seed + i, (x) => on((i + x) / r.plans.length), stopped, never);
        if (!got) return undefined;
        // 세 방법 어디에서도 같은 반이 되지 않은 쌍은 예외로 둘 까닭이 없다
        const need = pairs.filter(([a, b]) => METHODS.some((m) => got.at[m][a] === got.at[m][b]));
        list.push({ pairs: need, at: got.at });
        break;
      } catch (e) {
        if (!(e instanceof CaStuckError) || !e.pairs.length) throw e;
        sure = false;
        if (e.pairs.some(([a, b]) => no.indexOf(pairKey(a, b)) >= 0)) break;
        pairs = pairs.concat(e.pairs);
      }
    }
  }
  const ids = list.map((x) => x.pairs.map(([a, b]) => pairKey(a, b)).sort().join());
  const least = Math.min(...list.map((x) => x.pairs.length));
  return { list: list.filter((x, i) => ids.indexOf(ids[i]) === i && x.pairs.length === least), sure, blocked: false };
}
