import { auditPlan, ITtPlan } from './ttMake';
import { demoDouble } from './ttDemo';
import { TtSolver } from './ttSolve';

/** 말로 고치기: 지금 시간표에서 되도록 적게 옮겨 새 조건을 맞춘다. 이름은 지어낸 것 */
const run = (s: TtSolver): ITtPlan => {
  let r = s.step(500);
  while (!r.done) r = s.step(500);
  return s.plan();
};
const moved = (a: ITtPlan, b: ITtPlan): number => Object.keys(b.cells).reduce((n, k) => n + Object.keys(b.cells[k]).filter((s) => a.cells[k][s] !== b.cells[k][s]).length, 0);

describe('지금 시간표에서 조금만 고치기', () => {
  const d = demoDouble();
  let base: ITtPlan;
  beforeAll(() => {
    base = run(new TtSolver(d, 9000, 3));
  });
  it('조건이 그대로면 거의 그대로 둔다', () => {
    const p = run(new TtSolver(d, 1500, 5, base));
    expect(moved(base, p)).toBeLessThan(25);
  });
  it('못 하는 시간이 하나 생기면 몇 수업만 옮기고 겹치지 않는다', () => {
    const t = '황슬기';
    const no = ['4-1', '0-5', '0-6', '0-7'];
    const next = { ...d, no: { ...d.no, [t]: no } };
    const p = run(new TtSolver(next, 4000, 5, base));
    const a = auditPlan(next, p);
    expect(a.no).toEqual([]);
    expect(a.cls).toEqual([]);
    expect(a.count).toEqual([]);
    expect(p.miss.reduce((n, m) => n + m.n, 0)).toBeLessThanOrEqual(base.miss.reduce((n, m) => n + m.n, 0) + 4); // 느린 컴퓨터에서는 덜 다듬어진다
    expect(moved(base, p)).toBeLessThan(60);
  });
  it('과목이 피할 시간을 넣어도 상관없는 수업까지 흩지 않는다', () => {
    const sub = d.jobs.find((j) => j.g === 1 && !j.blk.length)!.sub;
    const next = { ...d, avoid: [...(d.avoid || []), { id: 'a', g: 1, sub, slots: ['0-1', '1-1', '2-1', '3-1', '4-1'] }] };
    const p = run(new TtSolver(next, 4000, 5, base));
    const a = auditPlan(next, p);
    expect([a.no, a.cls, a.count]).toEqual([[], [], []]);
    expect(moved(base, p)).toBeLessThan(45);
  });
  it('시수가 바뀌어도(수업 더하기·빼기) 시작한다', () => {
    const next = { ...d, jobs: d.jobs.filter((j) => j.t !== '황슬기').concat({ id: 'new', t: '새봄빛', sub: '음악', g: 1, cls: [1, 2, 3], blk: [], h: 2, pair: 1 }) };
    const p = run(new TtSolver(next, 2500, 5, base));
    const a = auditPlan(next, p);
    expect(a.cls).toEqual([]);
    expect(a.count).toEqual([]);
  });
});
