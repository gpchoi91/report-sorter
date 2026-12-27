/* eslint-disable @typescript-eslint/no-explicit-any */
/** 4회차 R4H-1: 두 관리자가 부서 묶음·교과 묶음·특별실·선생님 명단의 다른 줄을 따로 고쳐도 둘 다 남는다. 이름은 모두 지어낸 것 */
import { TextDecoder as TD, TextEncoder as TE } from 'util';
import { IAppSettings, saveSettingsAs } from './config';
import { applyGuard, guardSnapshot, mergeGuard } from './roleGuard';
import { mergeDepts, mergeKeyedRows, mergePool, mergeRows, mergeSlots, mergeSubjects } from './settingsLists';

Object.assign(global, { TextEncoder: (global as any).TextEncoder || TE, TextDecoder: (global as any).TextDecoder || TD });
const copy = <T>(x: T): T => JSON.parse(JSON.stringify(x));
const P = (n: string): { name: string; email: string } => ({ name: n, email: `${n}@s.kr` });

let file: IAppSettings;
let v = 1;
const graph: any = {
  childAt: async () => ({ id: 'I', eTag: `e${v}` }),
  call: async () => {
    const b = new TE().encode(JSON.stringify(file));
    return b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength);
  },
  replaceContent: async (_d: string, _i: string, buf: ArrayBuffer, tag: string) => {
    if (tag !== `e${v}`) throw Object.assign(new Error('x'), { status: 412 });
    file = JSON.parse(new TD().decode(new Uint8Array(buf)));
    v++;
    return { id: 'I', eTag: `e${v}` };
  }
};
const data: any = { settingsLoc: { driveId: 'D', folderId: 'F' }, me: { id: 'u', displayName: '가', userPrincipalName: 'adm@s.kr' } };

/** 관리자 가가 앱을 연 뒤(open) 나가 다른 기기에서 저장하고(theirs), 가가 열어 둔 화면에서 저장(mine) */
async function two(open: IAppSettings, theirs: (s: any) => void, mine: (s: any) => void): Promise<IAppSettings> {
  file = copy(open);
  const a = await saveSettingsAs(graph, data, copy(open), 'x', '가');
  const t = copy(file);
  theirs(t);
  file = t;
  v++;
  const m = copy(a);
  mine(m);
  return saveSettingsAs(graph, data, m, 'y', '가');
}

describe('R4H-1 설정의 줄 목록은 줄마다 합친다', () => {
  it('부서 묶음: 다른 관리자가 넣은 선생님이 남고, 같은 부서에 따로 넣어도 둘 다 남는다', async () => {
    const open: IAppSettings = { deptGroups: [{ id: 'daa', name: '가부', people: [P('ㄱ')] }, { id: 'dbb', name: '나부', people: [P('ㄴ')] }] };
    const r = await two(
      open,
      (s) => {
        s.deptGroups[1].people.push(P('ㄷ'));
        s.deptGroups[0].people.push(P('ㅁ'));
        s.deptGroups.push({ id: 'dcc', name: '다부', people: [] });
      },
      (s) => {
        s.deptGroups[0].people.push(P('ㄹ'));
        s.deptGroups[0].name = '가나부';
      }
    );
    expect(file.deptGroups).toEqual([
      { id: 'daa', name: '가나부', people: [P('ㄱ'), P('ㅁ'), P('ㄹ')] },
      { id: 'dbb', name: '나부', people: [P('ㄴ'), P('ㄷ')] },
      { id: 'dcc', name: '다부', people: [] }
    ]);
    expect(r.deptGroups).toEqual(file.deptGroups);
  });
  it('부서 묶음: 내가 지운 부서와 옮긴 순서는 그대로, 다른 관리자가 지운 부서는 되살리지 않는다', async () => {
    const d = (id: string): any => ({ id, name: id, people: [] });
    await two({ deptGroups: [d('daa'), d('dbb'), d('dcc'), d('ddd')] }, (s) => s.deptGroups.splice(2, 1), (s) => (s.deptGroups = [d('ddd'), d('dcc'), d('daa')]));
    expect(file.deptGroups!.map((x) => x.id)).toEqual(['ddd', 'daa']);
  });
  it("한쪽이 '자동으로 되돌리기'를 했거나 바꾸지 않았으면 예전처럼", async () => {
    await two({ deptGroups: [{ id: 'daa', name: '가부', people: [] }] }, (s) => s.deptGroups[0].people.push(P('ㄷ')), (s) => delete s.deptGroups);
    expect(file.deptGroups).toBeUndefined();
    await two({ deptGroups: [{ id: 'daa', name: '가부', people: [] }] }, (s) => s.deptGroups[0].people.push(P('ㄷ')), (s) => (s.soon = { next: '다음' }));
    expect(file.deptGroups![0].people).toEqual([P('ㄷ')]);
  });
  it('교과 묶음: 세부 교과의 선생님까지 줄마다', async () => {
    const open: IAppSettings = {
      subjectGroups: [
        { name: '과학', courses: [{ name: '물리', people: [P('ㄱ')] }, { name: '화학', people: [P('ㄴ')] }] },
        { name: '국어', courses: [], direct: true, people: [P('ㄷ')] }
      ]
    };
    await two(
      open,
      (s) => {
        s.subjectGroups[0].courses[1].people.push(P('ㄹ'));
        s.subjectGroups[1].people.push(P('ㅂ'));
      },
      (s) => s.subjectGroups[0].courses[0].people.push(P('ㅁ'))
    );
    expect(file.subjectGroups).toEqual([
      { name: '과학', courses: [{ name: '물리', people: [P('ㄱ'), P('ㅁ')] }, { name: '화학', people: [P('ㄴ'), P('ㄹ')] }] },
      { name: '국어', courses: [], direct: true, people: [P('ㄷ'), P('ㅂ')] }
    ]);
  });
  it('특별실: 다른 관리자가 더하거나 숨긴 특별실이 남는다', async () => {
    await two(
      { rooms: { list: [{ id: 'r1', name: '과학실' }, { id: 'r2', name: '음악실' }], periods: 7 } },
      (s) => {
        s.rooms.list[1].hidden = true;
        s.rooms.list.push({ id: 'r3', name: '미술실' });
      },
      (s) => (s.rooms.list[0].desc = '3층')
    );
    expect(file.rooms).toEqual({ list: [{ id: 'r1', name: '과학실', desc: '3층' }, { id: 'r2', name: '음악실', hidden: true }, { id: 'r3', name: '미술실' }], periods: 7 });
  });
  it('선생님 명단: 더한 분·뺀 분', async () => {
    await two(
      { teacherSource: { groups: [{ mail: 'g@s.kr' }], include: [P('ㄱ')], exclude: ['x@s.kr'] } },
      (s) => {
        s.teacherSource.include.push(P('ㄴ'));
        s.teacherSource.exclude.push('y@s.kr');
      },
      (s) => {
        s.teacherSource.include = [P('ㄷ')];
        s.teacherSource.exclude.push('z@s.kr');
      }
    );
    expect(file.teacherSource).toEqual({ groups: [{ mail: 'g@s.kr' }], include: [P('ㄴ'), P('ㄷ')], exclude: ['x@s.kr', 'y@s.kr', 'z@s.kr'] });
  });
  it('보호값: 같은 부서에 두 관리자가 따로 넣은 선생님이 모두 남고, 뺀 분은 빠진다', () => {
    const g = (l: string[]): any => ({ features: {}, depts: { 'id:daa': l }, homonyms: [] });
    expect(mergeGuard(g(['a', 'b', 'c']), g(['a', 'b']), g(['b', 'd'])).depts).toEqual({ 'id:daa': ['b', 'c', 'd'] });
  });
});

describe('R5D-2 지도 당번 선생님·자리도 줄마다 합친다', () => {
  const G = (m: string): any => ({ mail: `${m}@s.kr`, name: m });
  const S = (pool: any, slots?: any): any => ({ duty: { pool: { lunch: pool }, ...(slots ? { slots: { lunch: slots } } : {}) } });
  it('다른 분이 뺀 분·더한 분과 더한 자리가 남는다', async () => {
    const r = await two(
      S({ groups: [G('a')], include: [P('ㄱ')], exclude: ['x@s.kr'] }, [{ name: '지도 1' }, { name: '지도 2' }]),
      (s) => {
        s.duty.pool.lunch.exclude.push('y@s.kr');
        s.duty.pool.lunch.include = [P('ㄴ')];
        s.duty.pool.gate = { groups: [G('g')], include: [], exclude: [] };
        s.duty.slots.lunch = [{ name: '급식실 앞' }, { name: '지도 2' }, { name: '지도 3' }];
      },
      (s) => {
        s.duty.pool.lunch.exclude.push('z@s.kr');
        s.duty.pool.lunch.include.push(P('ㄷ'));
        s.duty.slots.lunch[1].desc = '2층';
      }
    );
    expect(file.duty!.pool).toEqual({ lunch: { groups: [G('a')], include: [P('ㄴ'), P('ㄷ')], exclude: ['x@s.kr', 'y@s.kr', 'z@s.kr'] }, gate: { groups: [G('g')], include: [], exclude: [] } });
    expect(file.duty!.slots).toEqual({ lunch: [{ name: '급식실 앞' }, { name: '지도 2', desc: '2층' }, { name: '지도 3' }] });
    expect(r.duty).toEqual(file.duty);
  });
  it('한 번도 저장하지 않은 자리(기본 자리)를 둘이 고쳐도 뺀 자리가 되살아나지 않는다', async () => {
    const d = ['지도 1', '지도 2'].map((name) => ({ name }));
    const kind = jest.requireActual('./dutyBase').DUTY_KINDS.filter((k: any) => k.key === 'lunch')[0];
    const names: { name: string }[] = kind.defaults.map((name: string) => ({ name }));
    expect(names.length).toBeGreaterThan(1);
    await two({}, (s) => (s.duty = { slots: { lunch: names.concat({ name: '새 자리' }) } }), (s) => (s.duty = { slots: { lunch: names.slice(1) } }));
    expect(file.duty!.slots!.lunch).toEqual(names.slice(1).concat({ name: '새 자리' }));
    // 이름을 바꾼 자리가 다른 분이 더한 자리와 이름이 같으면 하나로
    expect(mergeSlots([d[0], { name: '정문' }], d, d.concat({ name: '정문' }))).toEqual([d[0], { name: '정문' }]);
  });
  it('보호값과 설정 파일이 같은 결과라 저장한 것이 보호값으로 되돌아가지 않는다', () => {
    const base = { groups: [G('a'), G('b')], include: [P('ㄱ')], exclude: ['x@s.kr'] };
    const cases: [any, any][] = [
      [{ ...base, exclude: ['x@s.kr', 'Z@s.kr'] }, { ...base, exclude: ['x@s.kr', 'y@s.kr'] }],
      [{ ...base, groups: [G('a')] }, { ...base, groups: [G('b')] }],
      [{ ...base, include: [] }, { ...base, include: [P('ㄱ'), { name: '이름만' }] }],
      [{ groups: [G('c'), G('b')], include: [], exclude: [] }, base],
      [{ ...base, include: [P('ㄴ'), P('ㄱ')] }, { groups: [G('d')], include: [], exclude: [] }]
    ];
    cases.forEach(([mine, latest]) => {
      const merged = S(mergePool(mine, base, latest));
      const g = mergeGuard(guardSnapshot(S(latest)), guardSnapshot(S(base)), guardSnapshot(S(mine)));
      expect(g.dutyPool).toEqual(guardSnapshot(merged).dutyPool);
      expect(applyGuard(merged, g)).toBe(merged);
    });
  });
  it('보호값: 다른 관리자가 뺀 그룹·분을 되살리지 않고, 설정 파일에 누가 몰래 넣은 분은 여전히 받지 않는다', () => {
    const base = { groups: [G('a'), G('b')], include: [P('ㄱ'), P('ㄴ')], exclude: [] as string[] };
    const now = { groups: [G('a')], include: [P('ㄱ')], exclude: ['ㄴ@s.kr'] };
    const mine = { ...base, exclude: ['c@s.kr'] };
    const g = mergeGuard(guardSnapshot(S(now)), guardSnapshot(S(base)), guardSnapshot(S(mine)));
    expect(g.dutyPool).toEqual({ lunch: { groups: [G('a')], include: [P('ㄱ')], exclude: ['c@s.kr', 'ㄴ@s.kr'] } });
    // 관리자가 저장하는 사이 설정 파일에만 끼어든 사람·그룹
    const forged = S(mergePool(mine, base, { groups: [G('a'), G('evil')], include: [P('ㄱ'), P('몰래')], exclude: ['ㄴ@s.kr'] }));
    expect(guardSnapshot(applyGuard(forged, g)).dutyPool).toEqual(g.dutyPool);
  });
  it('서로 다른 그룹을 빼 합친 것이 비어도(그룹 없음 = 학교 계정 전체) 명단이 넓어지지 않는다', async () => {
    const base = { groups: [G('a'), G('b')], include: [P('ㄱ')], exclude: [] };
    expect(mergePool({ ...base, groups: [G('a')] }, base, { ...base, groups: [G('b')] }).groups).toEqual([G('a')]);
    const one = { groups: [G('a')], include: [P('ㄱ')], exclude: [] };
    expect(mergePool({ ...one, include: [] }, one, { ...one, groups: [] })).toEqual({ ...one, include: [] });
    await two({ teacherSource: base }, (s) => s.teacherSource.groups.shift(), (s) => s.teacherSource.groups.pop());
    expect(file.teacherSource!.groups).toEqual([G('a')]);
  });
});

describe('줄 합치기', () => {
  const run = (m: string, b: string, l: string): string => mergeRows(m.split(''), b.split(''), l.split(''), (x) => x, (x) => x).join('');
  it('순서', () => {
    expect(run('abc', 'abc', 'cab')).toBe('cab');
    expect(run('abcx', 'abc', 'aybc')).toBe('aybcx');
    expect(run('cab', 'abc', 'abcy')).toBe('cyab');
    expect(run('xabc', 'abc', 'cab')).toBe('xcab');
  });
  it('이름이 같은 줄이 둘이어도 줄이 없어지지 않는다', () => {
    const s = (name: string, n: string[]): any => ({ name, courses: [{ name: '', people: n.map(P) }] });
    expect(mergeSubjects([s('가', ['1', '9']), s('가', ['2'])], [s('가', ['1']), s('가', ['2'])], [s('가', ['1']), s('가', ['2', '3'])])).toEqual([s('가', ['1', '9']), s('가', ['2', '3'])]);
  });
  it('교과·세부 교과 이름만 바꾼 줄은 그사이 다른 분이 넣은 선생님을 잃지 않는다', () => {
    const s = (name: string, c: string, n: string[]): any => ({ name, courses: [{ name: c, people: n.map(P) }] });
    expect(mergeSubjects([s('국어과', '문학', ['1']), s('수학', '기하', ['2'])], [s('국어', '문학', ['1']), s('수학', '미적', ['2'])], [s('국어', '문학', ['1', '3']), s('수학', '미적', ['2', '4'])])).toEqual([
      s('국어과', '문학', ['1', '3']),
      s('수학', '기하', ['2', '4'])
    ]);
  });
  it('두 관리자가 부서 묶음을 저마다 처음 저장해도 부서가 둘씩 생기지 않는다', () => {
    const r = mergeDepts([{ id: 'd11', name: '가부', people: [P('ㄱ')] }], [], [{ id: 'd22', name: '가부', people: [P('ㄴ')] }]);
    expect(r).toEqual([{ id: 'd11', name: '가부', people: [P('ㄴ'), P('ㄱ')] }]);
  });
  it('번호·주소가 없는 목록(교시 끝 시각·당번 자리)은 줄마다 합치지 않는다', () => {
    expect(mergeKeyedRows(['09:40', '10:40'], ['09:40', ''], ['09:50', ''])).toBeUndefined();
    expect(mergeKeyedRows([{ name: '정문' }], [], [{ name: '후문' }])).toBeUndefined();
  });
});
