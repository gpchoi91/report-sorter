import { CaAt, ICaDraft, METHODS, Method, Pair, SIDES, SIDE_NAME, Side, WEIGHT, broken, carePairs, classesOf, levels, namePairs, nameTogether, namesakes, shownName, byKey, sideOf, sidePairs } from './classAssign';

/**
 * 반 배정 계산: 세 가지 방법(지그재그, 구간별, 자동 맞춤). 일반반과 과중반은 서로 섞지 않고 따로 푼다.
 * 늘 두 학생의 반을 맞바꾸기만 하므로 반 인원은 처음 나눈 그대로(많아야 한 명 차이)이다.
 * 1순위를 하나라도 지키지 못한 결과는 돌려주지 않는다(끝에서 broken으로 다시 확인).
 * 이름이 같은 학생은 저절로 뗀다. 반 수보다 많거나 1순위와 얽혀 다 뗄 수 없으면 가장 많이 뗀 결과를 쓰고, 못 뗀 쌍은 report가 알린다.
 */
export type CaRandom = () => number;
export function randomFrom(seed: number): CaRandom {
  let a = seed >>> 0;
  return () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}
/** 1순위를 모두 지키는 배치를 찾지 못함 */
export class CaStuckError extends Error {
  constructor(
    public side: Side,
    /** 걸린 학생 */
    public ks: string[]
  ) {
    super(`${SIDE_NAME[side]}에서 1순위를 모두 지키는 배치를 찾지 못했습니다.`);
    Object.setPrototypeOf(this, CaStuckError.prototype);
    this.name = 'CaStuckError';
  }
}

interface IIn {
  n: number;
  k: number;
  v: number[];
  band: number[];
  /** 관계: [상대, 같은 반이면 더할 값] */
  adj: { j: number; w: number }[][];
  one: Pair2[];
  /** 이름이 같은 쌍과, 아무리 해도 같은 반이 될 수밖에 없는 쌍의 수 */
  names: Pair2[];
  least: number;
  /** 잘하는 학생부터의 차례 */
  order: number[];
}
type Pair2 = [number, number];

/** n명을 k개 반에 흩어도 같은 반이 되는 쌍의 가장 적은 수 */
const spread = (n: number, k: number): number => {
  const q = Math.floor(n / k);
  const r = n % k;
  return (r * (q + 1) * q + (k - r) * q * (q - 1)) / 2;
};
/** plain이면 이름이 같은 학생을 보지 않는다(1순위를 먼저 풀 때) */
function inputOf(d: ICaDraft, side: Side, plain = false): IIn {
  const l = sideOf(d, side);
  const at: { [k: string]: number } = Object.create(null);
  l.forEach((s, i) => (at[s.k] = i));
  const { v, band } = levels(d, side);
  const adj: IIn['adj'] = l.map(() => []);
  const here = (p: Pair[]): Pair2[] => p.filter(([a]) => at[a] !== undefined).map(([a, b]): Pair2 => [at[a], at[b]]);
  const put = (p: Pair[], w: number): void =>
    here(p).forEach(([a, b]) => {
      adj[a].push({ j: b, w });
      adj[b].push({ j: a, w });
    });
  put(sidePairs(d, 1), WEIGHT[1]);
  if (!plain) put(namePairs(d), WEIGHT.name);
  put(sidePairs(d, 2), WEIGHT[2]);
  put(sidePairs(d, 3), -WEIGHT[3]);
  put(carePairs(d), d.careHow === 'same' ? -WEIGHT.care : WEIGHT.care);
  const k = classesOf(d, side).length;
  const least = namesakes(d)
    .filter((x) => x.side === side)
    .reduce((sum, x) => sum + Math.max(0, spread(x.ks.length, k) - nameTogether(d).filter(([a, b]) => x.ks.indexOf(a) >= 0 && x.ks.indexOf(b) >= 0).length), 0);
  return { n: l.length, k, v, band, adj, one: here(sidePairs(d, 1)), names: here(namePairs(d)), least, order: l.map((_, i) => i).sort((a, b) => v[b] - v[a] || a - b) };
}
/** 학생 i가 반 k에 있을 때의 관계 값(skip은 자리를 바꾸는 상대라 뺌) */
const rel = (x: IIn, c: number[], i: number, k: number, skip: number): number => {
  let w = 0;
  for (const a of x.adj[i]) if (c[a.j] === k && a.j !== skip) w += a.w;
  return w;
};
const change = (x: IIn, c: number[], a: number, b: number): number => rel(x, c, a, c[b], b) - rel(x, c, a, c[a], -1) + rel(x, c, b, c[a], a) - rel(x, c, b, c[b], -1);
const badOnes = (x: IIn, c: number[]): Pair2[] => x.one.filter(([a, b]) => c[a] === c[b]);
const badNames = (x: IIn, c: number[]): number => x.names.filter(([a, b]) => c[a] === c[b]).length;

/** 성적순으로 1반부터 끝 반까지, 다음 줄은 거꾸로 */
function zigzag(x: IIn): number[] {
  const c: number[] = [];
  x.order.forEach((i, r) => (c[i] = Math.floor(r / x.k) % 2 ? x.k - 1 - (r % x.k) : r % x.k));
  return c;
}
/** 구간마다 섞은 뒤 반에 같은 수씩 */
function byBand(x: IIn, rnd: CaRandom): number[] {
  const c: number[] = [];
  let off = 0;
  for (let b = 0; b < 5; b++) {
    const l = x.order.filter((i) => x.band[i] === b);
    for (let i = l.length - 1; i > 0; i--) {
      const j = Math.floor(rnd() * (i + 1));
      [l[i], l[j]] = [l[j], l[i]];
    }
    l.forEach((i, r) => (c[i] = (r + off) % x.k));
    off += l.length;
  }
  return c;
}
/** 순위를 지키게, 성적이 가장 비슷한 학생끼리 바꿔 간다 */
function repair(x: IIn, c: number[], same: boolean): void {
  for (let t = 0; t < 400; t++) {
    let best: { v: number; a: number; b: number } | undefined;
    for (let a = 0; a < x.n; a++) {
      if (!x.adj[a].length) continue;
      for (let b = 0; b < x.n; b++) {
        if (c[a] === c[b] || (same && x.band[a] !== x.band[b])) continue;
        const g = change(x, c, a, b);
        if (g >= -1e-6) continue;
        const far = Math.abs(x.v[a] - x.v[b]);
        const v = g > -WEIGHT[1] / 2 ? g / WEIGHT[2] + far * 0.3 : g + far;
        if (!best || v < best.v) best = { v, a, b };
      }
    }
    if (!best) return;
    [c[best.a], c[best.b]] = [c[best.b], c[best.a]];
  }
}
/** 모든 조건을 한꺼번에 놓고 조금씩 바꿔 가며 가장 고른 배치를 찾는다. 가장 좋았던 것을 돌려준다 */
function anneal(x: IIn, start: number[], rnd: CaRandom, rounds: number, heat: number): number[] {
  const c = start.slice();
  if (x.k < 2) return c;
  const sum = Array.from({ length: x.k }, () => 0);
  const cnt = Array.from({ length: x.k }, () => [0, 0, 0, 0, 0]);
  for (let i = 0; i < x.n; i++) {
    sum[c[i]] += x.v[i];
    cnt[c[i]][x.band[i]]++;
  }
  let now = 0;
  let low = 0;
  let best = c.slice();
  for (let it = 0; it < rounds; it++) {
    const T = heat * (1 - it / rounds) + 0.02;
    const a = Math.floor(rnd() * x.n);
    const b = Math.floor(rnd() * x.n);
    const A = c[a];
    const B = c[b];
    if (A === B) continue;
    const p = x.band[a];
    const q = x.band[b];
    const d = x.v[b] - x.v[a];
    let dl = ((sum[A] + d) * (sum[A] + d) - sum[A] * sum[A] + (sum[B] - d) * (sum[B] - d) - sum[B] * sum[B]) * WEIGHT.mean;
    if (p !== q) dl += WEIGHT.band * (cnt[A][q] - cnt[A][p] + 1 + (cnt[B][p] - cnt[B][q] + 1));
    if (x.adj[a].length || x.adj[b].length) dl += change(x, c, a, b);
    if (dl > 0 && rnd() >= Math.exp(-dl / T)) continue;
    c[a] = B;
    c[b] = A;
    sum[A] += d;
    sum[B] -= d;
    if (p !== q) {
      cnt[A][p]--;
      cnt[A][q]++;
      cnt[B][q]--;
      cnt[B][p]++;
    }
    now += dl;
    if (now < low - 1e-9) {
      low = now;
      best = c.slice();
    }
  }
  return best;
}
/** 1순위를 다 지킨 배치. 처음 배치에서 안 되면 여러 번 다시 해 본다 */
function mustKeep(x: IIn, c: number[], rnd: CaRandom): number[] {
  let at = c;
  for (let t = 0; t < 12 && badOnes(x, at).length; t++) {
    // 앞의 몇 번은 지금 배치 가까이에서, 그래도 안 되면 섞어서 새로
    if (t > 5) {
      at = at.slice();
      for (let i = x.n - 1; i > 0; i--) {
        const j = Math.floor(rnd() * (i + 1));
        [at[i], at[j]] = [at[j], at[i]];
      }
    }
    at = anneal(x, at, rnd, 60000 + t * 20000, t < 6 ? 2 + t * 6 : 60);
    repair(x, at, false);
  }
  return at;
}
/** 이름이 같은 학생을 더 떼어 본다. 1순위가 깨지거나 나아지지 않은 것은 쓰지 않는다 */
function partNames(x: IIn, c: number[], rnd: CaRandom): number[] {
  let best = c;
  for (let t = 0; t < 6 && badNames(x, best) > x.least; t++) {
    const at = anneal(x, best, rnd, 60000, 2 + t * 10);
    repair(x, at, false);
    if (!badOnes(x, at).length && badNames(x, at) < badNames(x, best)) best = at;
  }
  return best;
}

export interface ICaSolved {
  at: { [m in Method]: CaAt };
}
const rest = (): Promise<void> => new Promise((resolve) => setTimeout(resolve, 0));
/** 세 가지 방법으로 나눈다. 나눌 수 있는 자료인지는 stops로 먼저 본다 */
export async function solveAll(d: ICaDraft, seed: number, on: (ratio: number) => void = () => undefined, stopped: () => boolean = () => false): Promise<ICaSolved | undefined> {
  const out: { [m in Method]: CaAt } = { zig: {}, band: {}, auto: {} };
  const used = SIDES.filter((s) => sideOf(d, s).length > 0);
  const total = used.length * METHODS.length;
  let done = 0;
  for (const side of used) {
    const x = inputOf(d, side);
    const cls = classesOf(d, side);
    const l = sideOf(d, side);
    for (const m of METHODS) {
      await rest();
      if (stopped()) return undefined;
      const rnd = randomFrom(seed + done * 7919);
      let c = m === 'band' ? byBand(x, rnd) : zigzag(x);
      if (m === 'auto') {
        // 두 번 풀어 더 고른 쪽을 쓴다
        const a = anneal(x, c, rnd, 250000, 30);
        await rest();
        const b = anneal(x, c, rnd, 250000, 30);
        c = costHere(x, a) <= costHere(x, b) ? a : b;
      } else repair(x, c, m === 'band');
      if (badOnes(x, c).length) {
        const start = c;
        c = mustKeep(x, start, rnd);
        // 이름이 같은 학생 때문에 1순위를 못 푸는 일이 없게, 이름은 빼고 한 번 더
        if (x.names.length && badOnes(x, c).length) c = mustKeep(inputOf(d, side, true), start, rnd);
        const bad = badOnes(x, c);
        if (bad.length) throw new CaStuckError(side, bad.reduce((q: string[], [a, b]) => q.concat([a, b].map((i) => l[i].k).filter((k) => q.indexOf(k) < 0)), []));
      }
      c = partNames(x, c, rnd);
      l.forEach((s, i) => (out[m][s.k] = cls[c[i]]));
      on(++done / total);
    }
  }
  // 마지막 확인: 빠지거나 두 번 든 학생, 다른 쪽 반, 1순위
  METHODS.forEach((m) => {
    const bad = broken(d, out[m]);
    if (bad.length) throw new Error('나눈 결과가 맞지 않아 쓰지 않았습니다. 다시 나누어 주세요.');
  });
  return { at: out };
}
function costHere(x: IIn, c: number[]): number {
  let cost = 0;
  for (let i = 0; i < x.n; i++) cost += rel(x, c, i, c[i], -1) / 2;
  const sum = Array.from({ length: x.k }, () => 0);
  const cnt = Array.from({ length: x.k }, () => [0, 0, 0, 0, 0]);
  for (let i = 0; i < x.n; i++) {
    sum[c[i]] += x.v[i];
    cnt[c[i]][x.band[i]]++;
  }
  sum.forEach((s) => (cost += WEIGHT.mean * s * s));
  cnt.forEach((b) => b.forEach((n) => (cost += (WEIGHT.band * n * n) / 2)));
  return cost;
}
/** 걸린 학생 이름들(화면에 보일 글) */
export const stuckNames = (d: ICaDraft, e: CaStuckError): string => e.ks.map((k) => shownName(d, byKey(d)[k])).join(', ');
