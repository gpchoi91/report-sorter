import { demoRows } from './caDemo';
import { addJob, dropBoth, dropJob, dropJobRow, jobOdds, pickJob, putJob, putScores } from './caJob';
import { ICaDraft, addGroup, broken, classesOf, draftSum, emptyDraft, jobAlone, numbered, overlaps, readDraft, report, setFrom, setRange, setSide, sideOf, stops } from './classAssign';
import { offers } from './caLeast';
import { planFix } from './caFix';
import { solveAll } from './caSolve';

const rows = (): ReturnType<typeof demoRows> => demoRows(262, 10, 2);
const base = (): ICaDraft => {
  const d = putScores({ ...emptyDraft(2027, 3) }, rows(), ['평균', '국어'], '지어낸 성적.xlsx');
  return setFrom(setFrom(d, 'g', { from: 1, to: 8 }), 's', { from: 9, to: 10 });
};
const some = rows().filter((_, i) => i % 23 === 0).map((r) => ({ id: r.id, name: r.name, sc: {} }));

describe('새 3학년 직업반', () => {
  it('한 반뿐인 직업반 학생을 말로 옮기거나 분리해 달라고 하면 까닭을 바로 알린다', async () => {
    const d = putJob(base(), some, '직업반.xlsx');
    const at = (await solveAll(d, 3))!.at.auto;
    const [a, b] = sideOf(d, 'j').map((s) => s.k);
    const why = (kind: '빼기' | '떼기', ...ks: string[]): string => planFix(d, at, [{ kind, who: ks.map((k, i) => ({ n: i + 1, ks: [k] })) }]).fails.join();
    expect(why('빼기', a)).toMatch(/^직업반은 한 반이라 .* 학생을 옮길 곳이 없습니다\.$/);
    expect(why('떼기', a, b)).toMatch(/^직업반은 한 반이라 .* 학생을 분리할 수 없습니다\.$/);
  });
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
  it('학번이 없는 명단은 반까지 보고, 같은 이름 두 줄을 하나로 합치지 않는다', () => {
    const [a, b, c] = rows();
    const l = rows().map((r) => (r.id === b.id ? { ...r, name: a.name } : r));
    const d0 = putScores(emptyDraft(2027, 3), l, ['평균'], 'a');
    const cls = (x: { id?: string }): number => Number(x.id!.slice(1, 3));
    // 반이 다르면 넣지 않고 묻는다
    let d = putJob(d0, [{ name: c.name, cls: cls(c) === 7 ? 8 : 7, sc: {} }], 'x');
    expect(jobOdds(d).map((x) => x.kind)).toEqual(['cls']);
    expect(sideOf(d, 'j')).toEqual([]);
    // 이름이 같은 두 학생: 한 줄씩 고르고, 이미 고른 학생은 다시 나오지 않는다
    d = putJob(d0, [{ name: a.name, sc: {} }, { name: a.name, sc: {} }], 'x');
    expect(jobOdds(d).map((x) => [x.kind, x.who.length])).toEqual([['many', 2], ['many', 2]]);
    d = pickJob(d, 0, jobOdds(d)[0].who[0]);
    expect(jobOdds(d).map((x) => [x.i, x.who.length])).toEqual([[1, 1]]);
    d = pickJob(d, 1, jobOdds(d)[0].who[0]);
    expect(jobOdds(d)).toEqual([]);
    expect(sideOf(d, 'j').map((s) => s.id).sort()).toEqual([a.id, b.id].sort());
    // 성적 엑셀에 한 명뿐인데 두 번 적혀 있으면 알린다
    expect(jobOdds(putJob(d0, [{ name: c.name, sc: {} }, { id: c.id, name: c.name, sc: {} }], 'x')).map((x) => [x.i, x.kind])).toEqual([[0, 'twice']]);
  });
  it('성적 엑셀에 학번이 없어도 고른 학생은 정해진 것으로 남는다', () => {
    const l = [1, 2, 3].map((n) => ({ name: n < 3 ? '문하늘' : '문바다', cls: 1, sc: { 평균: 50 + n } }));
    let d = putJob(putScores(emptyDraft(2027, 3), l, ['평균'], 'a'), [{ id: '20101', name: '문하늘', sc: {} }], 'x');
    expect(jobOdds(d).map((x) => x.kind)).toEqual(['many']);
    d = pickJob(d, 0, jobOdds(d)[0].who[1]);
    expect(jobOdds(d)).toEqual([]);
    const back = readDraft(JSON.parse(JSON.stringify(d)))!;
    expect(back.job).toEqual(d.job);
    expect(jobOdds(back)).toEqual([]);
  });
  it('직업반을 없애거나 명단을 바꾸면 명단에만 있던 학생은 빠지고, 따로 정한 학생은 그쪽으로 돌아간다', () => {
    const [a, b] = rows();
    const own = setSide(base(), [base().list.filter((s) => s.id === a.id)[0].k], 's');
    let d = putJob(own, [{ id: a.id, name: a.name, sc: {} }, { id: '20999', name: '없는이', sc: {} }], 'x');
    d = addJob(d, 1);
    expect(sideOf(d, 'j').length).toBe(2);
    expect(readDraft(JSON.parse(JSON.stringify(d)))!.list).toEqual(d.list);
    const none = dropJob(d);
    expect(none.list).toEqual(own.list);
    // 손으로 직업반에 보낸 학생은 명단을 바꿔도 그대로다
    const hand = d.list.filter((s) => s.id === b.id)[0].k;
    const next = putJob(setSide(d, [hand], 'j'), [{ id: '20998', name: '딴이름', sc: {} }], 'y');
    expect(sideOf(next, 'j').map((s) => s.id)).toEqual([b.id]);
    expect(next.list.length).toBe(own.list.length);
    expect(next.list.filter((s) => s.id === a.id)[0].side).toBe('s');
  });
  it('이름이 같은 학생을 점수 없이 더해도 이미 정한 줄은 그대로다', () => {
    const l = [{ id: '20101', name: '문하늘', sc: { 평균: 1 } }, { id: '20102', name: '문바다', sc: { 평균: 2 } }];
    let d = putJob(putScores(emptyDraft(2027, 3), l, ['평균'], 'a'), [{ name: '문하늘', sc: {} }, { name: '문하늘', sc: {} }], 'x');
    expect(jobOdds(d).map((x) => [x.i, x.kind])).toEqual([[1, 'twice']]);
    d = addJob(d, 1);
    expect(jobOdds(d)).toEqual([]);
    expect(sideOf(d, 'j').length).toBe(2);
    expect(sideOf(putJob(d, [{ id: '20102', name: '문바다', sc: {} }], 'y'), 'j').map((s) => s.name)).toEqual(['문바다']);
    // 명단을 고쳐 다시 올려도 그대로 있는 학생은 1순위가 이어진다
    let e = addJob(putJob(d, [{ id: '20999', name: '문가온', sc: {} }, { id: '20102', name: '문바다', sc: {} }], 'z'), 0);
    e = addGroup(e, 1, sideOf(e, 'j').map((s) => s.k));
    const again = putJob(e, [{ id: '20102', name: '문바다', sc: {} }, { id: '20999', name: '문가온', sc: {} }], 'w');
    expect(again.groups[1]).toEqual(e.groups[1]);
    expect(jobOdds(again)).toEqual([]);
  });
  it('명단을 바꾸면 앞 명단에만 있던 학생이 남지 않고, 손으로 옮긴 학생은 원래 쪽으로 돌아간다', () => {
    const l = [{ id: '20101', name: '문하늘', sc: { 평균: 1 } }, { id: '20102', name: '문바다', sc: { 평균: 2 } }];
    const d0 = setFrom(putScores(emptyDraft(2027, 3), l, ['평균'], 'a'), 'g', { from: 1, to: 8 });
    const names = (d: ICaDraft): string[] => sideOf(d, 'j').map((s) => s.name);
    const one = addJob(putJob(d0, [{ name: '없는이', cls: 3, sc: {} }], 'x'), 0);
    expect(names(one)).toEqual(['없는이']);
    // 반이 다르면 다른 학생이다
    const five = putJob(one, [{ name: '없는이', cls: 5, sc: {} }], 'y');
    expect(names(five)).toEqual([]);
    expect(jobOdds(five).map((x) => [x.kind, x.who.length])).toEqual([['none', 0]]);
    expect(names(putJob(one, [{ id: '20102', name: '문바다', sc: {} }], 'y'))).toEqual(['문바다']);
    expect(names(putJob(one, [{ name: '없는이', cls: 3, sc: {} }], 'y'))).toEqual(['없는이']);
    // 두 명을 더했다가 한 명만 남은 명단, 성적 엑셀에 있는 학생이 먼저
    const two = addJob(putJob(d0, [{ name: '문하늘', sc: {} }, { name: '문하늘', sc: {} }], 'x'), 1);
    expect(sideOf(two, 'j').length).toBe(2);
    expect(sideOf(putJob(two, [{ name: '문하늘', sc: {} }], 'y'), 'j').map((s) => s.id)).toEqual(['20101']);
    // 손으로 과중반, 그다음 직업반으로 보낸 학생
    const k = d0.list[0].k;
    const hand = setSide(setSide(d0, [k], 's'), [k], 'j');
    expect(dropJob(hand).list[0]).toEqual(setSide(d0, [k], 's').list[0]);
    const twice = setSide(setSide(putJob(setSide(d0, [k], 's'), [{ id: '20101', name: '문하늘', sc: {} }], 'x'), [k], 'g'), [k], 'j');
    expect(dropJob(twice).list[0].side).toBe('g');
  });
  it('이름만으로 맞춘 학생은, 성적 엑셀을 더해 같은 이름이 생기면 되돌리고 다시 고르게 한다', () => {
    const one = putScores(emptyDraft(2027, 3), [{ id: '20106', name: '윤아라', sc: { 평균: 70 } }, { id: '20107', name: '가온별', sc: { 평균: 60 } }], ['평균'], 'a.xlsx');
    const d = putJob(setFrom(one, 'g', { from: 1, to: 8 }), [{ name: '윤아라', sc: {} }, { name: '가온별', sc: {} }], '직업반.xlsx');
    expect(sideOf(d, 'j').length).toBe(2);
    const two = putScores(d, [{ id: '20904', name: '윤아라', sc: { 평균: 80 } }], ['평균'], 'b.xlsx', true);
    expect(sideOf(two, 'j').map((s) => s.name)).toEqual(['가온별']);
    expect(jobOdds(two).map((x) => [x.kind, x.who.length])).toEqual([['many', 2]]);
    const right = two.list.filter((s) => s.id === '20904')[0];
    const done = pickJob(two, jobOdds(two)[0].i, right);
    expect(sideOf(done, 'j').map((s) => s.id).sort()).toEqual(['20107', '20904']);
    expect(jobOdds(done)).toEqual([]);
  });
  it('직업반에서 학생을 빼면 명단에서도 빠진다', () => {
    const d = putJob(base(), some, 'x');
    const next = dropBoth(d, [sideOf(d, 'j')[0].k]);
    expect(jobOdds(next)).toEqual([]);
    expect(next.job!.rows.length).toBe(some.length - 1);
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
