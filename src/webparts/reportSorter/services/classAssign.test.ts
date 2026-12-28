import { demoDraft, demoRows } from './caDemo';
import { CaStuckError, solveAll } from './caSolve';
import {
  CaAt,
  ICaDraft,
  METHODS,
  addGroup,
  bestPartner,
  bigClique,
  broken,
  byKey,
  canPart,
  checkRoster,
  clashes,
  classesOf,
  crossTogether,
  draftSum,
  dropPair,
  dropStudents,
  emptyDraft,
  loose,
  looseClasses,
  moveTargets,
  nameClashes,
  nameKey,
  namePairs,
  nameTogether,
  namesakes,
  newNames,
  nextYear,
  numbered,
  oldClass,
  pairsOf,
  putStudents,
  readDraft,
  report,
  setFrom,
  setGroup,
  setRange,
  setScore,
  setSide,
  sideOf,
  sidePairs,
  stops,
  swapped,
  wipeDraft
} from './classAssign';

/** 이름만으로 만든 작은 자료: '가1' = 1반 첫 학생 */
const small = (names: string[], from: [number, number, number, number] = [1, 2, 3, 4]): ICaDraft => {
  const cnt: { [c: string]: number } = {};
  const rows = names.map((x, i) => {
    const c = Number(x.slice(-1));
    cnt[c] = (cnt[c] || 0) + 1;
    return { name: `학${'가나다라마바사아자차카타파하거너더러머버서어저처'.charAt(i)}별`, id: `10${c}${`0${cnt[c]}`.slice(-2)}`.replace(/^10(\d)(\d\d)$/, '10$1$2'), sc: { 평균: 50 + i } };
  });
  return setFrom(setFrom(putStudents(emptyDraft(2027, 2), rows, ['평균']), 'g', { from: from[0], to: from[1] }), 's', { from: from[2], to: from[3] });
};
const complete = (d: ICaDraft, at: CaAt): void => {
  expect(Object.keys(at).sort()).toEqual(d.list.map((s) => s.k).sort());
  d.list.forEach((s) => expect(classesOf(d, s.side!)).toContain(at[s.k]));
  sidePairs(d, 1).forEach(([a, b]) => expect(at[a]).not.toBe(at[b]));
  (['g', 's'] as const).forEach((side) => {
    const n = classesOf(d, side).map((c) => sideOf(d, side).filter((s) => at[s.k] === c).length);
    if (n.length) expect(Math.max(...n) - Math.min(...n)).toBeLessThanOrEqual(1);
  });
};

// 여러 시험이 함께 돌 때는 나누는 계산이 느려진다
jest.setTimeout(60000);

describe('성적 파일 하나를 반 번호로 나누기', () => {
  it('고른 반 범위대로 일반반과 과중반으로 나누고, 안 고른 반은 알린다', () => {
    let d = putStudents(emptyDraft(2027, 2), demoRows(), ['평균', '국어'], 'a.xlsx');
    expect(loose(d).length).toBe(262);
    d = setFrom(d, 'g', { from: 1, to: 7 });
    d = setFrom(d, 's', { from: 9, to: 10 });
    expect(d.range).toEqual({ g: { from: 1, to: 7 }, s: { from: 9, to: 10 } });
    d.list.forEach((s) => expect(s.side).toBe(oldClass(s)! <= 7 ? 'g' : oldClass(s)! >= 9 ? 's' : undefined));
    expect(looseClasses(d)).toEqual([{ c: 8, n: 26, both: false }]);
    expect(stops(d).map((x) => x.kind)).toEqual(['side']);
    // 두 쪽에 다 고른 반도 짐작해 넣지 않는다
    const both = setFrom(d, 'g', { from: 1, to: 9 });
    expect(looseClasses(both)).toEqual([{ c: 9, n: 26, both: true }]);
    d = setFrom(d, 'g', { from: 1, to: 8 });
    expect(stops(d)).toEqual([]);
  });
  it('새 반 범위는 지금 반을 따라가다가, 따로 고치면 그대로 둔다', () => {
    let d = setFrom(emptyDraft(2027, 2), 'g', { from: 1, to: 8 });
    d = { ...d, range: { g: { from: 1, to: 7 } } };
    d = setFrom(d, 'g', { from: 1, to: 6 });
    expect(d.range.g).toEqual({ from: 1, to: 7 });
  });
  it('담당자가 따로 정한 학생은 반 범위를 바꿔도 그대로이고, 되돌리면 범위를 따른다', () => {
    let d = demoDraft();
    const s = sideOf(d, 'g')[0];
    d = setSide(d, [s.k], 's');
    d = setFrom(d, 'g', { from: 1, to: 7 });
    expect(byKey(d)[s.k].side).toBe('s');
    d = setSide(d, [s.k], undefined);
    expect(byKey(d)[s.k]).toEqual({ ...s, side: 'g' });
  });
  it('신입생 파일에 반 번호가 없으면 아무 쪽에도 넣지 않고 담당자가 고르게 둔다', () => {
    let d = putStudents(emptyDraft(2027, 1), demoRows(60, 10, 0), ['평균']);
    d = setFrom(setFrom(d, 'g', { from: 1, to: 8 }), 's', { from: 9, to: 10 });
    expect(loose(d).length).toBe(60);
    expect(looseClasses(d)).toEqual([{ n: 60, both: false }]);
    d = setSide(d, d.list.slice(0, 40).map((s) => s.k), 'g');
    d = setSide(d, d.list.slice(40).map((s) => s.k), 's');
    expect(stops(d)).toEqual([]);
  });
  it('엑셀을 다시 올려도 같은 학생은 떼기와 표시를 이어 가고, 없어진 학생만 빠진다', () => {
    const d = demoDraft();
    const [a, b] = d.groups[1][0];
    const gone = byKey(d)[d.groups[1][1][0]];
    const rows = demoRows().filter((r) => r.id !== gone.id).map((r) => ({ ...r, sc: { 평균: 1 } }));
    const next = putStudents(d, rows, ['평균'], 'b.xlsx');
    expect(next.list.length).toBe(261);
    expect(next.groups[1][0]).toEqual([a, b]);
    expect(next.groups[1].length).toBe(d.groups[1].length - 1);
    expect(byKey(next)[a].name).toBe(byKey(d)[a].name);
    expect(next.cols).toEqual(['평균']);
    // 점수만 채우기: 다른 학생과 다른 점수 칸은 그대로
    const more = putStudents(d, [{ id: byKey(d)[a].id, name: byKey(d)[a].name, sc: { 영어: 77 } }], ['영어'], 'c.xlsx', true);
    expect(more.list.length).toBe(262);
    expect(byKey(more)[a].sc).toEqual({ ...byKey(d)[a].sc, 영어: 77 });
    expect(more.files).toEqual(['지어낸 성적.xlsx', 'c.xlsx']);
  });
  it('학번이 같아도 이름이 다르면 다른 학생으로 본다', () => {
    const d = small(['가1', '나1']);
    const next = putStudents(d, [{ id: '10101', name: '다른별', sc: {} }], []);
    expect(next.list[0].k).not.toBe(d.list[0].k);
  });
  it('앱에 있는 학생 정보와 견준다', () => {
    const d = small(['가1', '나1', '다2', '라2', '마3', '바4']);
    const now = d.list.map((s) => ({ id: s.id!, name: s.name }));
    expect(checkRoster(d, now)).toEqual({ total: 6, missing: [], extra: [], renamed: [], moved: [] });
    const r = checkRoster(d, now.slice(1).concat({ id: '10309', name: '새로운' }).map((x) => (x.id === '10201' ? { ...x, id: '10409' } : x.id === '10202' ? { ...x, name: '고친이름' } : x)))!;
    expect(r.missing.map((x) => x.name)).toEqual(['새로운']);
    expect(r.extra.map((x) => x.id)).toEqual(['10101']);
    expect(r.moved.map((x) => [x.s.id, x.id])).toEqual([['10201', '10409']]);
    expect(r.renamed.map((x) => [x.s.id, x.name])).toEqual([['10202', '고친이름']]);
    // 견줄 수 없으면 '모두 맞음'이 아니라 undefined
    expect(checkRoster(d, [])).toBeUndefined();
    expect(checkRoster({ ...d, grade: 1 }, now)).toBeUndefined();
  });
});

describe('나누기 전 검사', () => {
  it('두 번 든 학생, 반 범위, 인원을 막는다', () => {
    const d = small(['가1', '나1', '다2', '라2', '마3', '바4']);
    expect(stops(d)).toEqual([]);
    expect(stops(emptyDraft(2027))[0].kind).toBe('none');
    expect(stops({ ...d, list: d.list.concat({ ...d.list[0], k: 'k99' }) }).map((x) => x.kind)).toEqual(['dup']);
    expect(stops({ ...d, range: { ...d.range, s: { from: 2, to: 3 } } })[0].text).toContain('새 2반이 일반반과 과중반에 모두');
    expect(stops({ ...d, range: { ...d.range, s: { from: 3, to: 9 } } })[0].kind).toBe('few');
    expect(stops({ ...d, range: { ...d.range, s: { from: 4, to: 3 } } })[0].kind).toBe('range');
  });
  it('서로 모두 떼어야 하는 학생이 반 수보다 많으면 누구인지 알린다', () => {
    let d = small(['가1', '나1', '다1', '라2', '마3', '바4']);
    const k = d.list.map((s) => s.k);
    d = addGroup(d, 1, [k[0], k[1]]);
    d = addGroup(d, 1, [k[1], k[2]]);
    expect(stops(d)).toEqual([]);
    d = addGroup(d, 1, [k[0], k[2]]);
    const bad = stops(d);
    expect(bad.map((x) => x.kind)).toEqual(['clique']);
    expect(bad[0].ks!.slice().sort()).toEqual([k[0], k[1], k[2]]);
    expect(bigClique(k, pairsOf([k]), 5)!.length).toBe(6);
  });
  it('같은 두 학생을 1순위와 함께 두기에 모두 넣으면 막고, 한쪽만 빼면 풀린다', () => {
    let d = small(['가1', '나1', '다2', '라2', '마2', '바3', '사4']);
    const k = d.list.map((s) => s.k);
    d = addGroup(addGroup(d, 1, [k[0], k[1]]), 3, [k[1], k[0], k[2]]);
    expect(stops(d).map((x) => x.kind)).toEqual(['clash']);
    const cut = dropPair(d, 3, k[0], k[1]);
    expect(cut.groups[3].map((g) => g.slice().sort())).toEqual([[k[1], k[2]], [k[0], k[2]]]);
    expect(stops(cut)).toEqual([]);
    expect(stops(dropPair(d, 1, k[0], k[1]))).toEqual([]);
  });
  it('일반반과 과중반 학생을 함께 두기로 넣으면 알린다. 떼기는 저절로 지켜져 세지 않는다', () => {
    let d = small(['가1', '나1', '다3', '라4']);
    const k = d.list.map((s) => s.k);
    d = addGroup(addGroup(d, 1, [k[0], k[2]]), 3, [k[1], k[3]]);
    expect(crossTogether(d)).toEqual([[k[1], k[3]]]);
    expect(sidePairs(d, 1)).toEqual([]);
  });
  it('묶음은 같은 학생을 두 번 넣지 않고, 학생을 빼면 두 명이 안 되는 묶음도 빠진다', () => {
    let d = small(['가1', '나1', '다2']);
    const k = d.list.map((s) => s.k);
    d = addGroup(d, 2, [k[0], k[0]]);
    expect(d.groups[2]).toEqual([]);
    d = addGroup(addGroup(d, 2, [k[0], k[1]]), 2, [k[1], k[0]]);
    expect(d.groups[2].length).toBe(1);
    expect(dropStudents({ ...d, care: [k[0]] }, [k[0]])).toMatchObject({ groups: { 2: [] }, care: [] });
  });
});

describe('세 가지 방법으로 나누기', () => {
  it('지어낸 262명: 모두 한 번씩, 자기 쪽 반에, 1순위를 지키고 인원 차이는 한 명까지', async () => {
    const d = demoDraft();
    expect(stops(d)).toEqual([]);
    const seen: number[] = [];
    const r = (await solveAll(d, 11, (x) => seen.push(x)))!;
    expect(seen[seen.length - 1]).toBe(1);
    METHODS.forEach((m) => complete(d, r.at[m]));
    const auto = report(d, r.at.auto);
    expect(auto.gap.g!).toBeLessThan(0.5);
    expect(auto.gap.s!).toBeLessThan(0.5);
    expect(auto.kept[2].n).toBe(auto.kept[2].of);
    // 지킬 수 없게 만든 함께 두기 한 쌍만 못 지키고, 까닭에 세 학생이 모두 나온다
    expect(auto.kept[3]).toEqual({ n: 6, of: 7 });
    expect(auto.miss.length).toBe(1);
    expect(auto.miss[0].why).toContain('그 두 학생은 1순위로 분리해야 합니다');
    auto.rows.forEach((x) => expect(Math.max(...x.bands) - Math.min(...x.bands)).toBeLessThanOrEqual(3));
  });
  it('여러 번, 여러 모양으로 해도 1순위를 어기거나 학생이 빠지지 않는다', async () => {
    for (let t = 0; t < 12; t++) {
      const d = demoDraft(80 + t * 9, t + 20);
      // 1순위를 더 얽히게
      const g = sideOf(d, 'g').map((s) => s.k);
      let x = d;
      for (let i = 0; i < 25; i++) x = addGroup(x, 1, [g[(i * 7 + t) % g.length], g[(i * 13 + 3) % g.length]]);
      x = { ...x, careHow: t % 2 ? 'same' : 'apart' };
      if (stops(x).length) x = { ...x, groups: { ...x.groups, 3: [] } };
      expect(stops(x)).toEqual([]);
      const r = (await solveAll(x, t))!;
      METHODS.forEach((m) => complete(x, r.at[m]));
    }
  }, 60000);
  it('빠듯한 1순위(반 수만큼 서로 모두 떼기)도 지킨다', async () => {
    let d = small('가1 나1 다1 라1 마2 바2 사2 아2 자2 차1 카3 타4 파4 하3'.split(' '), [1, 2, 3, 4]);
    const g = sideOf(d, 'g').map((s) => s.k);
    for (let i = 0; i < g.length; i += 2) d = addGroup(d, 1, [g[i], g[i + 1]]);
    d = addGroup(d, 1, [g[1], g[2]]);
    d = addGroup(d, 1, [g[3], g[4]]);
    const r = (await solveAll(d, 1))!;
    METHODS.forEach((m) => complete(d, r.at[m]));
  });
  it('풀 수 없는 1순위(다섯 명이 고리로 이어짐, 반은 둘)는 결과를 내지 않고 누구인지 알린다', async () => {
    let d = small(['가1', '나1', '다1', '라2', '마2', '바3', '사4']);
    const k = d.list.map((s) => s.k);
    for (let i = 0; i < 5; i++) d = addGroup(d, 1, [k[i], k[(i + 1) % 5]]);
    expect(stops(d)).toEqual([]);
    const e = await solveAll(d, 3).then(() => undefined, (x) => x);
    expect(e).toBeInstanceOf(CaStuckError);
    expect((e as CaStuckError).ks.length).toBeGreaterThan(1);
  });
  it('점수가 하나도 없거나 모두 같아도, 등급이어도, 한 반뿐이어도 나눈다', async () => {
    const base = demoDraft(60, 5);
    const none = { ...base, col: '' };
    const same = { ...base, list: base.list.map((s) => ({ ...s, sc: { 평균: 70 } })) };
    const level = { ...base, low: true, list: base.list.map((s, i) => ({ ...s, sc: { 평균: (i % 9) + 1 } })) };
    const one = { ...base, groups: { ...base.groups, 1: [], 2: [] }, range: { g: { from: 1, to: 1 }, s: { from: 2, to: 2 } } };
    for (const d of [none, same, level, one]) {
      const r = (await solveAll(d, 2))!;
      METHODS.forEach((m) => complete(d, r.at[m]));
    }
    const r = report(level, (await solveAll(level, 2))!.at.auto);
    expect(r.rows[0].best!).toBeLessThan(r.rows[0].worst!);
    expect(report(none, (await solveAll(none, 2))!.at.auto).gap).toEqual({});
  });
  it('그만두면 결과가 없다', async () => {
    expect(await solveAll(demoDraft(), 1, undefined, () => true)).toBeUndefined();
  });
  it('자료를 고치면 지문이 달라져 앞의 결과가 옛것인 줄 안다', () => {
    const d = demoDraft();
    expect(draftSum({ ...d })).toBe(draftSum(d));
    expect(draftSum(setScore(d, d.list[0].k, '12.5')!)).not.toBe(draftSum(d));
    expect(draftSum(dropPair(d, 1, d.groups[1][0][0], d.groups[1][0][1]))).not.toBe(draftSum(d));
    expect(draftSum({ ...d, careHow: 'same' })).not.toBe(draftSum(d));
    // 표시만 해 두는 것은 결과와 상관없다
    expect(draftSum({ ...d, care: [] })).toBe(draftSum(d));
  });
});

describe('고치기와 새 학번', () => {
  it('옮길 수 있는 반을 가리고, 바꾸면 1순위가 깨지는 짝은 권하지 않는다', async () => {
    const d = demoDraft();
    const at = (await solveAll(d, 4))!.at.auto;
    const [a, b] = sidePairs(d, 1)[0];
    const t = moveTargets(d, at, a);
    expect(t.filter((x) => x.state === 'me').map((x) => x.c)).toEqual([at[a]]);
    expect(t.filter((x) => x.c === at[b])[0]).toMatchObject({ state: 'no', ks: expect.arrayContaining([b]) });
    t.filter((x) => x.state === 'ok').forEach((x) => {
      const p = bestPartner(d, at, a, x.c)!;
      expect(broken(d, swapped(at, a, p.b))).toEqual([]);
    });
    const bad = { ...at, [a]: at[b] };
    expect(clashes(d, bad, 1, [a])).toEqual([[a, b]]);
    expect(broken(d, bad)[0]).toContain('같은');
    const lost = { ...at };
    delete lost[a];
    expect(broken(d, lost)[0]).toContain('아직 반이 없는 학생이 1명');
    expect(broken(d, { ...at, [a]: 10 })[0]).toContain('반 범위 밖');
  });
  it('반마다 가나다순 번호, 이름이 같으면 옛 학번이 빠른 학생이 먼저', () => {
    const rows = [
      { id: '10905', name: '홍가온', sc: {} },
      { id: '10203', name: '김하늘', sc: {} },
      { id: '10102', name: '홍 가온', sc: {} },
      { id: '10301', name: '강단비', sc: {} }
    ];
    const d = { ...setFrom(putStudents(emptyDraft(2027, 2), rows, []), 'g', { from: 1, to: 9 }), range: { g: { from: 1, to: 2 } } };
    const at: CaAt = {};
    d.list.forEach((s) => (at[s.k] = 2));
    expect(numbered(d, at).map((x) => [x.id, x.s.id, x.s.name])).toEqual([
      ['20201', '10301', '강단비'],
      ['20202', '10203', '김하늘'],
      ['20203', '10102', '홍 가온'],
      ['20204', '10905', '홍가온']
    ]);
  });
  it('새 학번은 모두 다르고 옛 학번과 한 명씩 이어진다', async () => {
    const d = demoDraft();
    const at = (await solveAll(d, 5))!.at.auto;
    const l = numbered(d, at);
    expect(l.length).toBe(262);
    expect(new Set(l.map((x) => x.id)).size).toBe(262);
    expect(new Set(l.map((x) => x.s.id)).size).toBe(262);
    l.forEach((x) => expect(Number(x.id.slice(1, 3))).toBe(at[x.s.k]));
  });
  it('성적과 떼기를 지우면 반 명단만 남는다', async () => {
    const d = { ...demoDraft(), careHow: 'same' as const };
    const at = (await solveAll(d, 6))!.at.auto;
    const w = wipeDraft({ ...d, at });
    const text = JSON.stringify(w);
    expect(text).not.toMatch(/평균|국어|지어낸/);
    expect(w).toMatchObject({ groups: { 1: [], 2: [], 3: [] }, care: [], careHow: 'none', cols: [], files: [], wiped: true });
    expect(numbered(w, w.at!).map((x) => x.id)).toEqual(numbered(d, at).map((x) => x.id));
  });
  it('저장한 것을 그대로 다시 읽고, 모양이 다르면 읽지 않는다', async () => {
    const d = demoDraft();
    const at = (await solveAll(d, 6))!.at;
    const all: ICaDraft = { ...d, plans: { sum: draftSum(d), at }, at: at.auto, method: 'auto', edited: 2 };
    expect(readDraft(JSON.parse(JSON.stringify(all)))).toEqual(all);
    expect(readDraft({ v: 2 })).toBeUndefined();
    expect(readDraft({ ...all, list: all.list.concat(all.list[0]) })).toBeUndefined();
    expect(readDraft(undefined)).toBeUndefined();
  });
  it('새 학년도: 7월부터는 다음 해', () => {
    expect([nextYear(new Date(2026, 11, 28)), nextYear(new Date(2027, 1, 3)), nextYear(new Date(2027, 6, 1))]).toEqual([2027, 2027, 2028]);
  });
  it('나눈 뒤 반 범위를 겹치게 고치면 저장과 엑셀을 막고, 두 쪽에 걸친 1순위도 같은 반이면 알린다', async () => {
    const d = demoDraft(80);
    const at = (await solveAll(d, 3, () => undefined, () => false))!.at.auto;
    expect(broken(d, at)).toEqual([]);
    const bad = setRange(d, 's', { from: 8, to: 10 });
    expect(broken(bad, at).join()).toContain('새 8반이 일반반과 과중반에 모두');
    const g = sideOf(d, 'g')[0].k;
    const s = sideOf(d, 's')[0].k;
    expect(broken(addGroup(bad, 1, [g, s]), { ...at, [g]: 8, [s]: 8 }).join()).toContain('1순위인');
  });
  it('번호가 밀린 명단: 이름이 같은 학생을 먼저 잇고, 정말 빠진 학생을 빠졌다고 한다', () => {
    const d = putStudents(emptyDraft(2027, 2), [{ id: '10105', name: '가온별', sc: {} }], []);
    const r = checkRoster(d, [{ id: '10105', name: '나래별' }, { id: '10106', name: '가온별' }])!;
    expect([r.missing.map((x) => x.name), r.moved.map((x) => x.id), r.renamed.length, r.extra.length]).toEqual([['나래별'], ['10106'], 0, 0]);
  });
  it('고친 묶음이 다른 묶음과 같아지면 하나만 남고, 과목 평균 칸은 저절로 고르지 않는다', () => {
    const d = demoDraft(80);
    const [a, b, c] = sideOf(d, 'g').map((x) => x.k);
    const e = addGroup(addGroup({ ...d, groups: { 1: [], 2: [], 3: [] } }, 2, [a, b, c]), 2, [a, b]);
    expect(setGroup(e, 2, 0, [b, a]).groups[2].length).toBe(1);
    const sc = { '국어 원점수': 90, '국어 과목평균': 61.2, 총점: 300 };
    expect(putStudents(emptyDraft(2027, 2), [{ id: '10101', name: '가온별', sc }], Object.keys(sc)).col).toBe('총점');
  });
});

describe('이름이 같은 학생은 저절로 다른 반', () => {
  /** 일반반(g)이나 과중반(s)의 i번째 학생들 이름을 바꾼다 */
  const rename = (d: ICaDraft, side: 'g' | 's', at: number[], name: string): ICaDraft => {
    const ks = sideOf(d, side).map((s) => s.k);
    const hit = at.map((i) => ks[i]);
    return { ...d, list: d.list.map((s) => (hit.indexOf(s.k) >= 0 ? { ...s, name } : s)) };
  };
  const ksOf = (d: ICaDraft, name: string): string[] => d.list.filter((s) => s.name === name).map((s) => s.k);
  const twin = (n = 262, seed = 7): ICaDraft => rename(rename(rename(demoDraft(n, seed), 'g', [4, 30], '문하늘'), 'g', [8, 21, 40], '문가온'), 's', [2, 9], '문슬기');

  it('띄어쓰기와 뒤에 붙인 구분 글자는 같은 이름으로 보고, 일반반과 과중반은 따로 센다', () => {
    ['문하늘', '문 하늘', '문하늘A', '문하늘b', '문하늘2', '문하늘(가)', '문하늘'.normalize('NFD')].forEach((x) => expect(nameKey(x)).toBe('문하늘'));
    expect(nameKey('문하늘별')).not.toBe('문하늘');
    expect(nameKey('Kim A')).toBe(nameKey('KimA'));
    const d = rename(rename(demoDraft(), 'g', [3], '문하늘'), 's', [3], '문하늘');
    expect(namesakes(d)).toEqual([]);
    expect(namePairs(twin()).length).toBe(1 + 3 + 1);
  });
  it('세 가지 방법 모두 다른 반에 넣고, 1순위와 인원도 그대로 지킨다', async () => {
    for (let t = 0; t < 8; t++) {
      const d = twin(90 + t * 24, t + 3);
      const r = (await solveAll(d, t))!;
      METHODS.forEach((m) => {
        complete(d, r.at[m]);
        expect(nameClashes(d, r.at[m])).toEqual([]);
        expect(report(d, r.at[m]).names).toEqual({ n: 5, of: 5 });
      });
    }
    expect(report(demoDraft(), (await solveAll(demoDraft(), 1))!.at.auto).names).toBeUndefined();
  }, 60000);
  it('이름이 같은 학생이 많아도(다섯 이름에 여덟 명씩) 모두 다른 반에 넣는다', async () => {
    let d = demoDraft();
    '가나다라마'.split('').forEach((x, i) => (d = rename(d, 'g', Array.from({ length: 8 }, (_, j) => i + j * 23), `문${x}람`)));
    const r = (await solveAll(d, 5))!;
    METHODS.forEach((m) => {
      complete(d, r.at[m]);
      expect(nameClashes(d, r.at[m])).toEqual([]);
    });
  }, 60000);
  it('반 수보다 많으면 고르게 흩고, 까닭을 알리고, 손으로 옮기는 것은 막지 않는다', async () => {
    const d = rename(demoDraft(), 's', [0, 5, 10, 15, 20], '문하늘');
    const r = (await solveAll(d, 2))!;
    const ks = ksOf(d, '문하늘');
    expect(canPart(d, ks[0])).toBe(false);
    METHODS.forEach((m) => {
      complete(d, r.at[m]);
      expect([9, 10].map((c) => ks.filter((k) => r.at[m][k] === c).length).sort()).toEqual([2, 3]);
    });
    const x = report(d, r.at.auto);
    expect(x.names).toEqual({ n: 6, of: 10 });
    expect(x.miss.filter((q) => q.rank === 'name')[0].why).toContain('이름이 같은 학생이 5명인데 과중반은 2개라');
    const to = moveTargets(d, r.at.auto, ks[0]).filter((q) => q.state !== 'me')[0];
    expect(to.state).toBe('warn');
    expect(to.names!.length).toBeGreaterThan(0);
  });
  it('1순위와 얽혀 다 가를 수 없으면 1순위를 지키고 알린다', async () => {
    // 두 반에 서로 1순위인 갑·을, 병·정. 갑과 병, 을과 정 가운데 한쪽만 갈라진다
    let d = small('가1 나1 다1 라2 마2 바2 사3 아4'.split(' '), [1, 2, 3, 4]);
    const k = sideOf(d, 'g').map((s) => s.k);
    d = addGroup(addGroup(d, 1, [k[0], k[1]]), 1, [k[1], k[2]]);
    d = rename(d, 'g', [0, 2], '문하늘');
    const r = (await solveAll(d, 1))!;
    METHODS.forEach((m) => {
      complete(d, r.at[m]);
      expect(nameClashes(d, r.at[m]).length).toBe(1);
      expect(report(d, r.at[m]).miss.filter((x) => x.rank === 'name')[0].why).toContain('1순위와 얽혀');
    });
  });
  it('같은 반(3순위)이나 따로 챙길 학생으로 같은 반에 두기로 한 두 학생은 나누지 않는다', async () => {
    const base = rename({ ...demoDraft(), groups: { 1: [], 2: [], 3: [] }, care: [] }, 'g', [4, 30], '문하늘');
    const ks = ksOf(base, '문하늘');
    const d = addGroup(base, 3, ks);
    expect(namePairs(d)).toEqual([]);
    expect(nameTogether(d).length).toBe(1);
    const r = (await solveAll(d, 4))!;
    expect(r.at.auto[ks[0]]).toBe(r.at.auto[ks[1]]);
    expect(report(d, r.at.auto).names).toBeUndefined();
    expect(namePairs({ ...base, care: ks, careHow: 'same' })).toEqual([]);
    expect(namePairs({ ...base, care: ks, careHow: 'apart' }).length).toBe(1);
    // 1순위로도 넣었으면 1순위가 이긴다
    expect(namesakes(addGroup({ ...base, care: ks, careHow: 'same' }, 1, ks))[0]).toMatchObject({ apart: [ks], together: [] });
  });
  it('세 명 가운데 두 명만 같은 반에 두기로 하면, 반이 둘이어도 나머지 한 명을 나눌 수 있는 것으로 본다', async () => {
    const base = rename({ ...demoDraft(), groups: { 1: [], 2: [], 3: [] }, care: [] }, 's', [0, 5, 10], '문하늘');
    const [a, b, c] = ksOf(base, '문하늘');
    expect(namesakes(base)[0]).toMatchObject({ name: '문하늘', fits: false, least: 1 });
    [addGroup(base, 3, [a, b]), { ...base, care: [a, b], careHow: 'same' as const }].forEach((d) => {
      expect(namesakes(d)[0]).toMatchObject({ fits: true, least: 0, together: [[a, b]] });
      expect(canPart(d, c)).toBe(true);
    });
    const d = addGroup(base, 3, [a, b]);
    const at = (await solveAll(d, 6))!.at.auto;
    expect(at[a]).toBe(at[b]);
    expect(nameClashes(d, at)).toEqual([]);
    expect(moveTargets(d, at, c).filter((x) => x.c === at[a])[0]).toMatchObject({ state: 'no' });
    expect(bestPartner(d, at, c, at[a])).toBeUndefined();
  });
  it('뒤에 붙인 글자가 달라도 같은 이름으로 묶고, 알릴 때는 붙인 글자를 뺀다', () => {
    const d = rename(rename(rename(demoDraft(), 'g', [3], '문하늘A'), 'g', [40], '문하늘-2'), 'g', [70], '문하늘Ｂ');
    expect(namesakes(d).map((x) => [x.name, x.ks.length])).toEqual([['문하늘', 3]]);
  });
  it('이름이 같은 두 학생을 한 학생과 같은 반에 두려 하면 한쪽만 된다고 알린다', async () => {
    let d = rename({ ...demoDraft(), groups: { 1: [], 2: [], 3: [] }, care: [] }, 'g', [4, 30], '문하늘');
    const ks = ksOf(d, '문하늘');
    const c = sideOf(d, 'g')[50].k;
    d = addGroup(addGroup(d, 3, [ks[0], c]), 3, [ks[1], c]);
    const r = (await solveAll(d, 4))!;
    expect(nameClashes(d, r.at.auto)).toEqual([]);
    expect(report(d, r.at.auto).miss[0].why).toContain('이름이 같아 분리합니다');
  });
  it('손으로 옮길 때 이름이 같은 학생이 있는 반은 막고, 바꾸기 좋은 학생도 그 규칙으로 찾는다', async () => {
    const d = twin();
    const at = (await solveAll(d, 9))!.at.auto;
    const [a, b] = ksOf(d, '문하늘');
    const t = moveTargets(d, at, a).filter((x) => x.c === at[b])[0];
    expect(t.state).toBe('no');
    if (t.names) expect(t.names).toEqual([b]);
    // 그 반에서는 이름이 같은 그 학생과 맞바꾸는 것만 된다
    const p = bestPartner(d, at, a, at[b]);
    if (p) expect(p.b).toBe(b);
    // 남이 옮겨 와서 이름이 겹치는 것도 막는다: a의 반 학생을 b의 반 학생과 바꿀 때 a가 끌려가는 일은 없다
    sideOf(d, 'g').slice(0, 30).forEach((s) => {
      moveTargets(d, at, s.k).filter((x) => x.state === 'ok' || x.state === 'warn').forEach((x) => {
        const q = bestPartner(d, at, s.k, x.c);
        if (q) expect(newNames(d, at, swapped(at, s.k, q.b))).toEqual([]);
      });
    });
  });
  it('이름을 떼지 않던 때 저장한 결과도 그대로 열리고, 겹친 쌍만 알 수 있다', async () => {
    const d = twin();
    const at = { ...(await solveAll(demoDraft(), 11))!.at.auto };
    const [a, b] = ksOf(d, '문하늘');
    at[b] = at[a];
    const back = readDraft(JSON.parse(JSON.stringify({ ...d, at })));
    expect(broken(back!, at)).toEqual([]);
    expect(nameClashes(back!, at).some((x) => x.indexOf(a) >= 0 && x.indexOf(b) >= 0)).toBe(true);
  });
});
