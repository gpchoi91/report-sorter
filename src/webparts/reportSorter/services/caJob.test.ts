import { demoRows } from './caDemo';
import { addJob, dropJob, dropJobRow, jobOdds, pickJob, putJob, putScores } from './caJob';
import { ICaDraft, addGroup, broken, classesOf, draftSum, emptyDraft, jobAlone, numbered, overlaps, readDraft, report, setFrom, setRange, setSide, sideOf, stops } from './classAssign';
import { offers } from './caLeast';
import { solveAll } from './caSolve';

const rows = (): ReturnType<typeof demoRows> => demoRows(262, 10, 2);
const base = (): ICaDraft => {
  const d = putScores({ ...emptyDraft(2027, 3) }, rows(), ['평균', '국어'], '지어낸 성적.xlsx');
  return setFrom(setFrom(d, 'g', { from: 1, to: 8 }), 's', { from: 9, to: 10 });
};
const some = rows().filter((_, i) => i % 23 === 0).map((r) => ({ id: r.id, name: r.name, sc: {} }));

describe('새 3학년 직업반', () => {
  it('명단의 학생만 직업반으로 가고 새 반은 11반, 나머지 계산에서는 빠진다', async () => {
    const d = putJob(base(), some, '직업반.xlsx');
    expect(sideOf(d, 'j').map((s) => s.name).sort()).toEqual(some.map((r) => r.name).sort());
    expect(classesOf(d, 'j')).toEqual([11]);
    expect(jobAlone(d, 'j')).toBe(true);
    expect(jobOdds(d)).toEqual([]);
    expect(stops(d)).toEqual([]);
    expect(overlaps(d)).toEqual([]);
    const { at } = (await solveAll(d, 1))!;
    sideOf(d, 'j').forEach((s) => expect(at.auto[s.k]).toBe(11));
    d.list.filter((s) => s.side !== 'j').forEach((s) => expect(at.auto[s.k]).toBeLessThan(11));
    // 번호는 이름 가나다순으로 1번부터
    const l = numbered(d, at.auto).filter((x) => x.c === 11);
    expect(l.map((x) => x.s.name)).toEqual(some.map((r) => r.name).sort((a, b) => a.localeCompare(b, 'ko')));
    expect(l.map((x) => x.id)).toEqual(some.map((_, i) => `311${`0${i + 1}`.slice(-2)}`));
    expect(report(d, at.auto).gap.j).toBeUndefined();
  });
  it('명단을 안 올리면 예전과 똑같다', () => {
    const d = base();
    expect(d.job).toBeUndefined();
    expect(d.range.j).toBeUndefined();
    expect(sideOf(d, 'j')).toEqual([]);
    expect(draftSum(dropJob(putJob(d, some, 'x')))).toBe(draftSum(d));
  });
  it('이름이나 학번이 다르면 저절로 넣지 않고 누구인지 고르게 한다', () => {
    const [a, b, c, e] = rows();
    let d = putJob(
      base(),
      [
        { id: a.id, name: '남다름', sc: {} },
        { id: '20999', name: b.name, sc: {} },
        { id: '20998', name: '없는이', sc: {} },
        { name: c.name, sc: {} },
        { id: e.id, name: ` ${e.name.slice(0, 1)} ${e.name.slice(1)}`, sc: {} }
      ],
      'x'
    );
    expect(jobOdds(d).map((x) => [x.i, x.kind])).toEqual([
      [0, 'name'],
      [1, 'id'],
      [2, 'none']
    ]);
    expect(sideOf(d, 'j').map((s) => s.name).sort()).toEqual([c.name, e.name].sort());
    d = pickJob(d, 0, jobOdds(d)[0].who[0]);
    expect(sideOf(d, 'j').some((s) => s.id === a.id)).toBe(true);
    const n = d.list.length;
    d = addJob(d, 2);
    expect(d.list.length).toBe(n + 1);
    expect(d.cols).toEqual(['평균', '국어']);
    expect(jobOdds(d).map((x) => x.kind)).toEqual(['id']);
    expect(jobOdds(dropJobRow(d, 1))).toEqual([]);
  });
  it('담당자가 직업반에서 뺀 학생은 알려 주고, 성적 엑셀을 다시 넣으면 명단과 다시 맞춘다', () => {
    let d = putJob(base(), some, 'x');
    d = setSide(d, [sideOf(d, 'j')[0].k], 'g');
    expect(jobOdds(d).map((x) => x.kind)).toEqual(['out']);
    const again = putScores(d, rows(), ['평균', '국어'], '새 성적.xlsx');
    expect(sideOf(again, 'j').length).toBeGreaterThanOrEqual(some.length - 1);
    // 명단을 먼저 올려도 성적 엑셀을 넣으면 맞춘다
    const early = putJob(emptyDraft(2027, 3), some, 'x');
    expect(jobOdds(early)).toEqual([]);
    expect(sideOf(putScores(early, rows(), ['평균'], 'y'), 'j').length).toBe(some.length);
  });
  it('새 반이 일반반이나 과중반과 겹치면 알리고, 저장한 것을 다시 열어도 직업반이 그대로다', () => {
    const d = putJob(base(), some, 'x', { from: 12, to: 12 });
    expect(classesOf(d, 'j')).toEqual([12]);
    expect(overlaps(setRange(d, 'j', { from: 8, to: 8 })).length).toBe(1);
    expect(stops(setRange(d, 'j', { from: 8, to: 8 })).length).toBeGreaterThan(0);
    const back = readDraft(JSON.parse(JSON.stringify(d)))!;
    expect(sideOf(back, 'j').length).toBe(some.length);
    expect(back.job).toEqual(d.job);
    expect(draftSum(back)).toBe(draftSum(d));
    // 새 1·2학년에는 직업반이 없다
    const two = readDraft({ ...JSON.parse(JSON.stringify(d)), grade: 2 })!;
    expect(sideOf(two, 'j')).toEqual([]);
    expect(two.job).toBeUndefined();
  });
  it('한 반이면 그 안의 1순위는 분리할 수 없는 쌍으로 보여 주고, 확인하면 나눈다', async () => {
    let d = putJob(base(), some, 'x');
    const [a, b] = sideOf(d, 'j').map((s) => s.k);
    d = addGroup(addGroup(d, 1, [a, b]), 2, sideOf(d, 'j').slice(2, 4).map((s) => s.k));
    expect(stops(d).map((x) => x.kind)).toEqual(['clique']);
    const r = (await offers(d, [], 1))!;
    expect(r.list.length).toBe(1);
    expect(r.list[0].pairs.length).toBe(1);
    const next = { ...d, skip: r.list[0].pairs };
    expect(broken(next, r.list[0].at.auto)).toEqual([]);
    expect(report(next, r.list[0].at.auto).skips![0].same).toBe(true);
  });
});
