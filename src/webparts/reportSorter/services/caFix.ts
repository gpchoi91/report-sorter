import { CaAt, ICaDraft, Pair, SIDE_NAME, bestPartner, broken, byKey, canPart, clashes, classesOf, moveTargets, namePairs, newNames, newSkips, rangeText, shownName, sidePairs, pairKey, swapped, uniq } from './classAssign';
import { ICaFixAsk } from './caAi';

/**
 * 말로 고치기의 뒤쪽: AI가 정리한 부탁을 자동 계산이 실제 자리 바꿈으로 옮긴다.
 * 두 학생의 반을 맞바꾸기만 하므로 인원은 그대로이고, 1순위가 깨지는 바꿈은 하지 않는다.
 */
export interface ICaStep {
  a: string;
  b: string;
  /** a가 가는 반, b가 가는 반 */
  to: number;
  back: number;
}
export interface ICaFixPlan {
  at: CaAt;
  steps: ICaStep[];
  /** 못 한 것과 까닭 */
  fails: string[];
  /** 바꾸기 전에 알릴 것 */
  notes?: string[];
}
export function planFix(d: ICaDraft, start: CaAt, asks: ICaFixAsk[], pick: { [n: number]: string } = {}, hide = false): ICaFixPlan {
  const m = byKey(d);
  let at = start;
  const steps: ICaStep[] = [];
  const fails: string[] = [];
  const name = (k: string): string => shownName(d, m[k]);
  const names = (l: string[]): string => l.map(name).join(', ');
  const swap = (a: string, b: string): void => {
    steps.push({ a, b, to: at[b], back: at[a] });
    at = swapped(at, a, b);
  };
  const one: { [p: string]: boolean } = Object.create(null);
  sidePairs(d, 1).forEach(([a, b]) => (one[pairKey(a, b)] = true));
  /** 이름이 같아 서로 다른 반에 두는 쌍 */
  const alone: { [p: string]: boolean } = Object.create(null);
  const pairs = namePairs(d).filter(([a]) => canPart(d, a));
  pairs.forEach(([a, b]) => (alone[pairKey(a, b)] = true));
  const rule = pairs.length ? '1순위를 지키고 이름이 같은 학생을 서로 다른 반에 두면서' : '1순위를 지키며';
  const twin = (x: CaAt, y: CaAt): Pair[] => newNames(d, x, y).filter(([a]) => canPart(d, a));
  /** a를 반들 가운데 가장 알맞은 곳으로. 앞에서 한 부탁(keep)은 깨지 않는다 */
  const send = (a: string, cls: number[], keep: (x: CaAt) => boolean): boolean => {
    let best: { b: string; cost: number } | undefined;
    cls.forEach((c) => {
      const p = bestPartner(d, at, a, c, (b) => keep(swapped(at, a, b)));
      if (p && (!best || p.cost < best.cost)) best = p;
    });
    if (best) swap(a, best.b);
    return !!best;
  };
  const done: ((x: CaAt) => boolean)[] = [];
  const keepAll = (x: CaAt): boolean => done.every((f) => f(x));
  asks.forEach((q) => {
    const ks = q.who.map((w) => pick[w.n] || (w.ks.length === 1 ? w.ks[0] : ''));
    if (ks.some((k) => !k || !m[k] || at[k] === undefined)) {
      fails.push('이름이 같은 학생이 있어 누구인지 먼저 골라 주세요.');
      return;
    }
    const [a, b] = ks;
    const side = m[a].side!;
    const all = classesOf(d, side);
    if (q.kind === '옮기기' || q.kind === '빼기') {
      const c = q.c;
      if (q.kind === '옮기기' && all.indexOf(c!) < 0) {
        fails.push(`${name(a)} 학생은 ${SIDE_NAME[side]}이라 ${rangeText(d, side)} 안에서만 옮길 수 있습니다.`);
        return;
      }
      const goal = q.kind === '옮기기' ? (x: CaAt): boolean => x[a] === c : c ? (x: CaAt): boolean => x[a] !== c : (x: CaAt): boolean => x[a] !== start[a];
      if (goal(at)) {
        // 앞의 부탁으로 이미 되었거나, 반을 말하지 않은 '다른 반으로'이면 알릴 것이 없다
        if (c && goal(start)) fails.push(q.kind === '옮기기' ? `${name(a)} 학생은 이미 ${c}반입니다.` : `${name(a)} 학생은 이미 ${c}반이 아닙니다(지금 ${at[a]}반).`);
        done.push(goal);
        return;
      }
      const to = q.kind === '옮기기' ? [c!] : all.filter((x) => x !== at[a] && x !== c);
      if (send(a, to, (x) => goal(x) && keepAll(x))) done.push(goal);
      else {
        const bad = moveTargets(d, at, a).filter((x) => to.indexOf(x.c) >= 0 && x.state === 'no');
        fails.push(
          bad.length === to.length && to.length === 1
            ? `${name(a)} 학생은 ${to[0]}반으로 옮길 수 없습니다. ${bad[0].names ? '이름이 같은' : '1순위로 분리해야 하는'} ${hide && !bad[0].names ? '' : `${names(bad[0].ks)} `}학생이 있습니다.`
            : all.length === 1
              ? `${SIDE_NAME[side]}은 한 반이라 ${name(a)} 학생을 옮길 곳이 없습니다.`
              : `${name(a)} 학생을 ${rule} 옮길 자리가 없습니다.`
        );
      }
      return;
    }
    if (ks.some((k) => m[k].side !== side)) {
      // 떼기는 이미 떨어져 있는 쌍을 건너뛰고 같은 쪽끼리만 본다
      if (q.kind !== '떼기') {
        fails.push(`${names(ks)} 학생은 ${uniq(ks.map((k) => SIDE_NAME[m[k].side!])).join('과 ')}으로 나뉘어 있어 할 수 없습니다.`);
        return;
      }
    }
    if (q.kind === '맞바꾸기') {
      if (at[a] === at[b]) fails.push(`${names([a, b])} 학생은 같은 반입니다.`);
      else {
        const next = swapped(at, a, b);
        const bad = clashes(d, next, 1, [a, b]);
        if (bad.length) fails.push(`${names([a, b])} 학생을 바꾸면 1순위인 ${hide ? '' : `${names(bad[0])} `}학생이 같은 반이 됩니다.`);
        else if (twin(at, next).length) fails.push(`${names([a, b])} 학생을 바꾸면 이름이 같은 ${names(twin(at, next)[0])} 학생이 같은 반이 됩니다.`);
        else if (!keepAll(next)) fails.push(`${names([a, b])} 학생을 바꾸면 앞에서 부탁하신 것과 어긋납니다.`);
        else {
          swap(a, b);
          const [x, y] = [at[a], at[b]];
          done.push((z) => z[a] === x && z[b] === y);
        }
      }
      return;
    }
    for (let i = 0; i < ks.length; i++)
      for (let j = i + 1; j < ks.length; j++) {
        const [x, y] = [ks[i], ks[j]];
        if (x === y || m[x].side !== m[y].side) continue;
        const near = classesOf(d, m[x].side!);
        if (q.kind === '떼기') {
          const goal = (z: CaAt): boolean => z[x] !== z[y];
          const ok = (z: CaAt): boolean => goal(z) && keepAll(z);
          if (goal(at) || send(y, near.filter((c) => c !== at[y]), ok) || send(x, near.filter((c) => c !== at[x]), ok)) done.push(goal);
          else fails.push(near.length === 1 ? `${SIDE_NAME[m[x].side!]}은 한 반이라 ${names([x, y])} 학생을 분리할 수 없습니다.` : `${names([x, y])} 학생을 ${rule} 분리할 자리가 없습니다.`);
        } else {
          const goal = (z: CaAt): boolean => z[x] === z[y];
          const ok = (z: CaAt): boolean => goal(z) && keepAll(z);
          if (one[pairKey(x, y)]) fails.push(`${names([x, y])} 학생은 1순위로 분리해야 해서 같은 반에 둘 수 없습니다.`);
          else if (!goal(at) && alone[pairKey(x, y)]) fails.push(`${names([x, y])} 학생은 이름이 같아 서로 다른 반에 둡니다. 같은 반에 두려면 2번 화면의 3순위(같은 반)에 넣고 다시 나눠 주세요.`);
          else if (goal(at) || send(y, [at[x]], ok) || send(x, [at[y]], ok)) done.push(goal);
          else fails.push(`${names([x, y])} 학생을 ${rule} 같은 반에 둘 자리가 없습니다.`);
        }
      }
  });
  // 마지막 확인: 하나라도 어긋나면 아무것도 바꾸지 않는다
  if (broken(d, at).length) return { at: start, steps: [], fails: ['1순위를 지키며 바꿀 수 없어 그대로 두었습니다.'] };
  const notes = newSkips(d, start, at)
    .map(([a, b]) => `${hide ? '1순위 예외로 고르신 두' : `1순위 예외로 고르신 ${names([a, b])}`} 학생이 같은 ${at[a]}반이 됩니다.`)
    .concat(newNames(d, start, at).map(([a, b]) => `이름이 같은 ${names([a, b])} 학생이 같은 ${at[a]}반이 됩니다.`));
  return { at, steps, fails, ...(notes.length ? { notes } : {}) };
}
/** 이 바꿈으로 새로 생기는 2순위·3순위 못 지킴의 수 변화(음수면 나아짐) */
export function softChange(d: ICaDraft, a: CaAt, b: CaAt): { 2: number; 3: number } {
  const bad = (at: CaAt, r: 2 | 3): number => sidePairs(d, r).filter(([x, y]) => (r === 2 ? at[x] === at[y] : at[x] !== at[y])).length;
  return { 2: bad(b, 2) - bad(a, 2), 3: bad(b, 3) - bad(a, 3) };
}
