import { demoDraft } from './caDemo';
import { leastSkips, mustBreak, offers } from './caLeast';
import { ICaDraft, METHODS, Pair, addGroup, broken, draftSum, moveTargets, newSkips, pairKey, readDraft, report, setGroup, sidePairs, sideOf, skipped, stops, tidySkip, unskip, wipeDraft } from './classAssign';
import { CaStuckError, solveAll } from './caSolve';

/** 과중반 두 반에 서로 1순위인 학생 n명 */
const tight = (n = 3): { d: ICaDraft; ks: string[] } => {
  const d = demoDraft();
  const used = d.groups[1].concat(d.groups[2], d.groups[3]).reduce((l: string[], g) => l.concat(g), []);
  const ks = sideOf(d, 's').map((s) => s.k).filter((k) => used.indexOf(k) < 0).slice(0, n);
  return { d: addGroup(d, 1, ks), ks };
};
const ids = (l: Pair[]): string[] => l.map(([a, b]) => pairKey(a, b)).sort();

describe('1순위를 가장 적게 어기는 안', () => {
  it('지킬 수 있으면 예외가 없고, 저장 확인 값도 예전과 같다', () => {
    const d = demoDraft();
    expect(mustBreak(d)).toBe(false);
    expect(leastSkips(d).plans[0]).toEqual([]);
    // 예외도 직업반도 없으면 2.4.37에서 저장한 결과가 그대로 이어져야 한다
    expect(draftSum({ ...d, skip: undefined })).toBe(draftSum(d));
  });
  it('두 반에 세 명이면 한 쌍만 어기는 안 셋을 보여 주고, 예외 말고는 모두 지킨다', async () => {
    const { d, ks } = tight();
    expect(stops(d).map((x) => x.kind)).toEqual(['clique']);
    expect(mustBreak(d)).toBe(true);
    const r = (await offers(d, [], 1))!;
    expect(r.sure).toBe(true);
    expect(r.blocked).toBe(false);
    expect(r.list.length).toBe(3);
    r.list.forEach((o) => {
      expect(o.pairs.length).toBe(1);
      o.pairs[0].forEach((k) => expect(ks).toContain(k));
      const next = { ...d, skip: o.pairs };
      expect(stops(next)).toEqual([]);
      METHODS.forEach((m) => {
        expect(broken(next, o.at[m])).toEqual([]);
        // 고르지 않은 초안으로 보면 어긴 것이다
        expect(broken(d, o.at[m]).length).toBe(1);
        sidePairs(next, 1).forEach(([a, b]) => expect(o.at[m][a]).not.toBe(o.at[m][b]));
      });
    });
    expect(new Set(r.list.map((o) => ids(o.pairs).join())).size).toBe(3);
  });
  it('안 된다고 한 쌍은 다른 안에서 빠지고, 모두 안 된다고 하면 방법이 없다고 한다', async () => {
    const { d, ks } = tight();
    const no: Pair[] = [[ks[0], ks[1]]];
    const r = (await offers(d, no, 1))!;
    expect(r.list.length).toBe(2);
    r.list.forEach((o) => expect(ids(o.pairs)).not.toEqual(ids(no)));
    expect(r.blocked).toBe(false);
    expect((await offers(d, [[ks[0], ks[1]], [ks[0], ks[2]], [ks[1], ks[2]]], 1))!.blocked).toBe(true);
  });
  it('끝까지 따져 본 가장 적은 수가 손으로 센 값과 같다', () => {
    // n명이 모두 서로 1순위이고 반이 둘이면: 반씩 나눈 두 묶음 안의 쌍 수
    const pairs = (n: number): number => (n * (n - 1)) / 2;
    [3, 4, 5, 6, 7].forEach((n) => {
      const r = leastSkips(tight(n).d);
      expect(r.sure).toBe(true);
      expect(r.plans[0].length).toBe(pairs(Math.ceil(n / 2)) + pairs(Math.floor(n / 2)));
    });
  });
  it('안 된다고 한 쌍 때문에 어기는 쌍이 늘어도 그 쌍을 다시 내놓지 않는다', async () => {
    const d0 = demoDraft();
    const used = d0.groups[1].concat(d0.groups[2], d0.groups[3]).reduce((l: string[], g) => l.concat(g), []);
    const [a, b, ...rest] = sideOf(d0, 's').map((s) => s.k).filter((k) => used.indexOf(k) < 0);
    let d = addGroup(d0, 1, [a, b]);
    rest.slice(0, 4).forEach((k) => (d = addGroup(addGroup(d, 1, [a, k]), 1, [b, k])));
    expect((await offers(d, [], 1))!.list[0].pairs.length).toBe(1);
    const r = (await offers(d, [[a, b]], 1))!;
    expect(r.blocked).toBe(false);
    expect(r.sure).toBe(true);
    r.list.forEach((o) => {
      expect(o.pairs.length).toBe(4);
      expect(ids(o.pairs)).not.toContain(pairKey(a, b));
      METHODS.forEach((m) => expect(broken({ ...d, skip: o.pairs }, o.at[m])).toEqual([]));
    });
  }, 20000);
  it('반 인원 때문에 막혀도, 안 된다고 한 쌍 말고 다른 안을 찾는다', async () => {
    const n = 12;
    const names = demoDraft();
    let d: ICaDraft = { ...names, groups: { 1: [], 2: [], 3: [] }, care: [], list: names.list.filter((s) => s.side === 's').slice(0, n) };
    const k = d.list.map((s) => s.k);
    for (let i = 1; i <= 7; i++) d = addGroup(d, 1, [k[0], k[i]]);
    const no: Pair[] = [];
    for (let t = 0; t < 4; t++) {
      const r = (await offers(d, no, 1))!;
      expect(r.list.length).toBeGreaterThan(0);
      no.forEach((x) => expect(ids(r.list[0].pairs)).not.toContain(pairKey(x[0], x[1])));
      no.push(r.list[0].pairs[0]);
    }
  }, 30000);
  it('얽힌 학생에 한 쌍씩 더 이어진 학생이 많아도 안을 셋 보여 준다', () => {
    const d0 = demoDraft();
    const used = d0.groups[1].concat(d0.groups[2], d0.groups[3]).reduce((l: string[], g) => l.concat(g), []);
    const l = sideOf(d0, 'g').map((s) => s.k).filter((k) => used.indexOf(k) < 0);
    let d = addGroup(d0, 1, l.slice(0, 9));
    l.slice(9, 25).forEach((k, i) => (d = addGroup(d, 1, [l[i % 9], k])));
    const r = leastSkips(d);
    expect(r.sure).toBe(true);
    expect(r.plans.map((x) => x.length)).toEqual([1, 1, 1]);
  });
  it('예외가 없으면 나누기는 그대로 멈춘다', async () => {
    const { d } = tight();
    await expect(solveAll(d, 1)).rejects.toBeInstanceOf(CaStuckError);
  });
  it('고른 예외는 결과에 이름으로 보이고, 저장하고 다시 열어도 그대로이며, 손으로 옮길 때도 그 쌍만 허락한다', async () => {
    const { d, ks } = tight();
    const o = (await offers(d, [], 1))!.list[0];
    const next: ICaDraft = { ...d, skip: o.pairs };
    const done: ICaDraft = { ...next, plans: { sum: draftSum(next), at: o.at }, at: o.at.auto, method: 'auto' };
    const r = report(done, done.at!);
    expect(r.skips).toEqual([{ a: o.pairs[0][0], b: o.pairs[0][1], same: true }]);
    expect(r.kept[1].n).toBe(r.kept[1].of);
    const back = readDraft(JSON.parse(JSON.stringify(done)))!;
    expect(ids(back.skip!)).toEqual(ids(o.pairs));
    expect(draftSum(back)).toBe(draftSum(done));
    expect(broken(back, back.at!)).toEqual([]);
    const third = ks.filter((k) => o.pairs[0].indexOf(k) < 0)[0];
    const to = moveTargets(done, done.at!, third).filter((t) => t.c === done.at![o.pairs[0][0]])[0];
    expect(to.state).toBe('no');
    // 떨어져 있던 예외 쌍을 다시 붙이면 알린다
    const apart = { ...done.at!, [o.pairs[0][0]]: done.at![third] };
    expect(ids(newSkips(done, apart, done.at!))).toEqual(ids(o.pairs));
  });
  it('1순위에서 뺀 쌍의 예외는 남지 않고, 예외를 풀면 다시 반드시 분리이며, 다 지우면 이름 연결도 사라진다', async () => {
    const { d, ks } = tight();
    const skip: Pair[] = [[ks[0], ks[1]]];
    const on = { ...d, skip };
    expect(skipped(on).length).toBe(1);
    expect(skipped(tidySkip(setGroup(on, 1, on.groups[1].length - 1, [ks[1], ks[2]]))).length).toBe(0);
    expect(skipped(unskip(on, ks[1], ks[0])).length).toBe(0);
    expect(JSON.stringify(wipeDraft(on))).not.toContain('skip');
  });
});
