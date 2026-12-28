import { ICaFixAsk } from './caAi';
import { demoDraft } from './caDemo';
import { planFix } from './caFix';
import { solveAll } from './caSolve';
import { CaAt, ICaDraft, addGroup, broken, byKey, classesOf, moveTargets, nameClashes, sideOf, sidePairs } from './classAssign';

let d: ICaDraft;
let at: CaAt;
beforeAll(async () => {
  d = demoDraft();
  at = (await solveAll(d, 21))!.at.auto;
});
const who = (...ks: string[]): ICaFixAsk['who'] => ks.map((k, i) => ({ n: i + 1, ks: [k] }));
const sizes = (x: CaAt): number[] => classesOf(d, 'g').concat(classesOf(d, 's')).map((c) => d.list.filter((s) => x[s.k] === c).length);

describe('말로 고치기: 부탁을 자리 바꿈으로', () => {
  it('옮기기와 빼기는 맞바꿀 학생을 스스로 고르고, 인원과 1순위를 지킨다', () => {
    const s = sideOf(d, 'g').filter((x) => moveTargets(d, at, x.k).some((t) => t.state === 'ok'))[0].k;
    const c = moveTargets(d, at, s).filter((t) => t.state === 'ok')[0].c;
    const r = planFix(d, at, [{ kind: '옮기기', who: who(s), c }]);
    expect(r.fails).toEqual([]);
    expect(r.at[s]).toBe(c);
    expect(r.steps.length).toBe(1);
    expect(sizes(r.at)).toEqual(sizes(at));
    expect(broken(d, r.at)).toEqual([]);
    const q = planFix(d, at, [{ kind: '빼기', who: who(s), c: at[s] }]);
    expect(q.at[s]).not.toBe(at[s]);
    expect(planFix(d, at, [{ kind: '빼기', who: who(s) }]).at[s]).not.toBe(at[s]);
  });
  it('1순위가 있는 반, 다른 쪽 반으로는 옮기지 않고 까닭을 알린다', () => {
    const [a, b] = sidePairs(d, 1)[0];
    const r = planFix(d, at, [{ kind: '옮기기', who: who(a), c: 10 }]);
    expect(r).toMatchObject({ at, steps: [] });
    expect(r.fails[0]).toContain('1~8반 안에서만');
    expect(planFix(d, at, [{ kind: '함께', who: who(a, b) }]).fails[0]).toContain('1순위로 분리해야');
    const s = sideOf(d, 's')[0].k;
    expect(planFix(d, at, [{ kind: '함께', who: who(a, s) }]).fails[0]).toContain('일반반과 과중반');
    expect(planFix(d, at, [{ kind: '떼기', who: who(a, s) }])).toEqual({ at, steps: [], fails: [] });
  });
  it('여러 부탁을 차례로 하고, 뒤의 부탁이 앞의 것을 깨지 않는다', () => {
    for (let t = 0; t < 30; t++) {
      const g = sideOf(d, 'g').map((s) => s.k);
      const [a, b, c, e] = [g[t], g[t * 3 + 40], g[t * 2 + 90], g[t + 150]];
      const asks: ICaFixAsk[] = [
        { kind: '함께', who: who(a, b) },
        { kind: '떼기', who: who(a, c, e) },
        { kind: '맞바꾸기', who: who(c, e) },
        { kind: '옮기기', who: who(e), c: (t % 8) + 1 }
      ];
      const r = planFix(d, at, asks);
      expect(broken(d, r.at)).toEqual([]);
      expect(sizes(r.at)).toEqual(sizes(at));
      if (!r.fails.length) {
        expect(r.at[a]).toBe(r.at[b]);
        expect(r.at[a]).not.toBe(r.at[c]);
        expect(r.at[e]).toBe((t % 8) + 1);
      }
    }
  });
  it('이름이 같은 학생은 고르기 전에는 옮기지 않는다', () => {
    const [a, b] = sideOf(d, 'g').map((s) => s.k);
    const ask: ICaFixAsk = { kind: '빼기', who: [{ n: 1, ks: [a, b] }] };
    expect(planFix(d, at, [ask])).toMatchObject({ steps: [], at });
    expect(planFix(d, at, [ask], { 1: b }).at[b]).not.toBe(at[b]);
    expect(byKey(d)[a].name).not.toBe('');
  });
  it('이름이 같은 학생이 같은 반이 되는 부탁은 하지 않고 까닭을 알린다', async () => {
    const g = sideOf(d, 'g').filter((s) => !sidePairs(d, 1).concat(sidePairs(d, 2), sidePairs(d, 3)).some((p) => p.indexOf(s.k) >= 0) && d.care.indexOf(s.k) < 0).map((s) => s.k);
    const [a, b] = [g[0], g[1]];
    const two: ICaDraft = { ...d, list: d.list.map((s) => (s.k === a || s.k === b ? { ...s, name: '문하늘' } : s)) };
    const now = (await solveAll(two, 3))!.at.auto;
    expect(now[a]).not.toBe(now[b]);
    const ask = (q: ICaFixAsk): ReturnType<typeof planFix> => planFix(two, now, [q]);
    expect(ask({ kind: '함께', who: who(a, b) })).toMatchObject({ at: now, steps: [] });
    expect(ask({ kind: '함께', who: who(a, b) }).fails[0]).toContain('이름이 같아 서로 다른 반에 둡니다');
    // 그 반의 다른 학생과 맞바꾸기
    const c = g.filter((k) => k !== b && now[k] === now[b])[0];
    const r = ask({ kind: '맞바꾸기', who: who(a, c) });
    expect(r.steps).toEqual([]);
    expect(r.fails[0]).toContain('이름이 같은 문하늘');
    // 그 반으로 옮겨 달라면 이름이 같은 그 학생과 맞바꾸는 길만 남는다
    const m = ask({ kind: '옮기기', who: who(a), c: now[b] });
    expect(nameClashes(two, m.at)).toEqual([]);
    expect(m.at[b]).toBe(now[a]);
    // 앞의 부탁으로 이미 된 것은 못 한 것처럼 알리지 않는다
    expect(planFix(two, now, [{ kind: '옮기기', who: who(a), c: now[b] }, { kind: '옮기기', who: who(b), c: now[a] }]).fails).toEqual([]);
    // 같은 반에 두기로 넣어 둔 쌍은 된다
    const mate = addGroup(two, 3, [a, b]);
    const ok = planFix(mate, now, [{ kind: '함께', who: who(a, b) }]);
    expect(ok.fails).toEqual([]);
    expect(ok.at[a]).toBe(ok.at[b]);
  });
});
