jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));
import { IClubRow, IStudentDetail } from './myClass';
import { clubReplacedText, enrollKeepsOthers, enrollStudents, mergeClubList, mergeDetailList, mergeEnrollSheet, midUploadFromSheets } from './midYear';

// 1.77.0 학기 중 다시 올리기: 올린 학생만 더하거나 고치고 다른 학생은 절대 빠지지 않아야 한다(사용자: 'N명 빠짐' 없이)

const st = (num: number, name: string, extra: Partial<IStudentDetail> = {}): IStudentDetail => ({
  id: `201${num < 10 ? '0' : ''}${num}`,
  grade: 2,
  cls: 1,
  num,
  name,
  ...extra
});
const club = (id: string, name: string, c: string, t: string[] = ['김가']): IClubRow => ({ id, name, club: c, teachers: t.map((n) => ({ name: n })) });

describe('학생 정보 합치기', () => {
  const prev = [st(1, '가'), st(2, '나', { phone: '010-1', note: '담임 메모', mark: '유지' }), st(3, '다')];

  it('1. 새 학생 한 명: 더하고 나머지 그대로', () => {
    const r = mergeDetailList(prev, [st(31, '전입', { birth: '2010.01.01.' })]);
    expect(r.students).toHaveLength(4);
    expect(r.changes[0].kind).toBe('add');
    expect(r.changes[0].fields).toEqual(['생년월일']);
  });
  it('2. 한 명 생년월일만 고침', () => {
    const r = mergeDetailList(prev, [st(1, '가', { birth: '2010.02.02.' })]);
    expect(r.students).toHaveLength(3);
    expect(r.students[0].birth).toBe('2010.02.02.');
    expect(r.changes[0]).toMatchObject({ kind: 'update', fields: ['생년월일'] });
  });
  it('3. 빈 칸은 지금 값을 지우지 않음', () => {
    const r = mergeDetailList(prev, [st(2, '나', { phone: '', birth: '2010.01.01.' })]);
    const n = r.students.find((s) => s.num === 2)!;
    expect(n.phone).toBe('010-1');
    expect(n.note).toBe('담임 메모');
  });
  it('4. 담임이 정한 명단 상태(mark)는 남음', () => {
    const r = mergeDetailList(prev, [st(2, '나', { phone: '010-2' })]);
    expect(r.students.find((s) => s.num === 2)!.mark).toBe('유지');
  });
  it('5. 올린 줄의 mark는 새 학생에 붙지 않음', () => {
    const r = mergeDetailList(prev, [st(40, '라', { mark: '빠짐' })]);
    expect(r.students.find((s) => s.num === 40)!.mark).toBeUndefined();
  });
  it('6. 같은 값이면 같음', () => {
    const r = mergeDetailList(prev, [st(2, '나', { phone: '010-1' })]);
    expect(r.changes[0].kind).toBe('same');
  });
  it('7. 같은 학번 다른 이름은 건너뜀', () => {
    const r = mergeDetailList(prev, [st(1, '엉뚱')]);
    expect(r.changes[0]).toMatchObject({ kind: 'conflict', other: '가' });
    expect(r.students).toHaveLength(3);
    expect(r.students[0].name).toBe('가');
  });
  it('8. 같은 학번 학생을 담임이 빠짐으로 뺐으면 새 학생으로 더함(번호 재사용)', () => {
    const r = mergeDetailList([st(1, '옛', { mark: '빠짐' })], [st(1, '새')]);
    expect(r.changes[0].kind).toBe('add');
    expect(r.students.map((s) => s.name).sort()).toEqual(['새', '옛']);
  });
  it('9. 이름 띄어쓰기 차이는 같은 학생', () => {
    const r = mergeDetailList([st(1, '김 가나')], [st(1, '김가나', { phone: '010-3' })]);
    expect(r.changes[0].kind).toBe('update');
  });
  it('10. 빈 반 파일에도 더함', () => {
    expect(mergeDetailList([], [st(1, '가')]).students).toHaveLength(1);
  });
  it('11. 원래 배열을 바꾸지 않음', () => {
    const p = [st(1, '가')];
    mergeDetailList(p, [st(1, '가', { phone: '010-9' })]);
    expect(p[0].phone).toBeUndefined();
  });
  it('12. 번호 순으로 정렬', () => {
    const r = mergeDetailList([st(5, '마'), st(1, '가')], [st(3, '다')]);
    expect(r.students.map((s) => s.num)).toEqual([1, 3, 5]);
  });
  it('13. 계정·비고·보호자 전화도 고침', () => {
    const r = mergeDetailList([st(1, '가')], [st(1, '가', { email: 'a@s', note: 'n', parentPhone: '010-7' })]);
    expect(r.changes[0].fields).toEqual(['MS 계정', '보호자 전화', '비고']);
  });
  it('14. 값 앞뒤 공백만 다르면 같음', () => {
    const r = mergeDetailList([st(1, '가', { phone: '010-1' })], [st(1, '가', { phone: ' 010-1 ' })]);
    expect(r.changes[0].kind).toBe('same');
  });
});

describe('동아리 합치기', () => {
  const prev = [club('20101', '가', '로봇'), club('20102', '나', '독서'), club('20103', '다', '축구')];
  it('15. 새 학생 더함, 나머지 그대로', () => {
    const r = mergeClubList(prev, [club('20131', '전입', '로봇')]);
    expect(r.list).toHaveLength(4);
    expect(r.changes[0].kind).toBe('add');
  });
  it('16. 한 학생 동아리 바꿈(자리 유지)', () => {
    const r = mergeClubList(prev, [club('20102', '나', '밴드')]);
    expect(r.list.map((c) => c.club)).toEqual(['로봇', '밴드', '축구']);
    expect(r.changes[0]).toMatchObject({ kind: 'update', before: '독서(김가)', after: '밴드(김가)' });
  });
  it('17. 같으면 같음(파일 그대로)', () => {
    const r = mergeClubList(prev, [club('20102', '나', '독서')]);
    expect(r.changes[0].kind).toBe('same');
    expect(r.list).toEqual(prev);
  });
  it('18. 지도 교사만 바뀌어도 고침', () => {
    expect(mergeClubList(prev, [club('20102', '나', '독서', ['이나'])]).changes[0].kind).toBe('update');
  });
  it('19. 같은 학번 다른 이름은 건너뜀', () => {
    const r = mergeClubList(prev, [club('20101', '엉뚱', '밴드')]);
    expect(r.changes[0].kind).toBe('conflict');
    expect(r.list).toEqual(prev);
  });
  it('20. 한 학생 두 동아리 → 두 줄로 바뀜', () => {
    const r = mergeClubList(prev, [club('20101', '가', '로봇'), club('20101', '가', '밴드')]);
    expect(r.list.filter((c) => c.id === '20101').map((c) => c.club)).toEqual(['로봇', '밴드']);
    expect(r.list).toHaveLength(4);
  });
  it('21. 두 동아리였던 학생을 하나로', () => {
    const p = [club('20101', '가', '로봇'), club('20101', '가', '밴드'), club('20102', '나', '독서')];
    const r = mergeClubList(p, [club('20101', '가', '로봇')]);
    expect(r.list.map((c) => c.club)).toEqual(['로봇', '독서']);
  });
  it('22. 올린 파일 안에 같은 학번 다른 이름이면 건너뜀', () => {
    const r = mergeClubList(prev, [club('20131', '갑', '로봇'), club('20131', '을', '밴드')]);
    expect(r.changes[0].kind).toBe('conflict');
    expect(r.list).toHaveLength(3);
  });
  it('23. 지금 이름이 빈 줄은 같은 학생으로 봄', () => {
    const r = mergeClubList([club('20101', '', '로봇')], [club('20101', '가', '밴드')]);
    expect(r.changes[0].kind).toBe('update');
    expect(r.list).toHaveLength(1);
  });
  it('24. 빈 편성에도 더함', () => {
    expect(mergeClubList([], [club('20101', '가', '로봇')]).list).toHaveLength(1);
  });
  it('25. 원래 배열을 바꾸지 않음', () => {
    const p = prev.slice();
    mergeClubList(p, [club('20101', '가', '밴드')]);
    expect(p).toEqual(prev);
  });
  it('26. 여러 학생 한 번에', () => {
    const r = mergeClubList(prev, [club('20101', '가', '밴드'), club('20103', '다', '농구'), club('20140', '새', '로봇')]);
    expect(r.changes.map((c) => c.kind)).toEqual(['update', 'update', 'add']);
    expect(r.list).toHaveLength(4);
  });
});

// 학생편성현황 시트(나이스 모양): 위에 제목 줄, A열 비움
const H = ['', '학년도', '학기', '계열/학년/학과', '반', '번호', '성명', '개설과목(학점)', '개설강의실', '비고'];
const row = (g: number, c: number, n: number, name: string, course: string, room: string, extra = ''): string[] => ['', '2026', '1', String(g), String(c), String(n), name, course, room, extra];
const target = (): string[][] => [
  ['학생편성현황'],
  H.slice(),
  row(2, 1, 1, '가', '물리(4)', 'A1'),
  row(2, 1, 1, '가', '화학(4)', 'B1'),
  row(2, 1, 2, '나', '생명(4)', 'A2'),
  row(2, 1, 2, '나', '지구(4)', 'B2'),
  row(2, 2, 1, '다', '물리(4)', 'A1'),
  row(3, 1, 1, '라', '경제(4)', 'C1')
];
const UH = ['학년', '반', '번호', '성명', '개설과목', '개설강의실'];
const urow = (g: number, c: number, n: number, name: string, course: string, room: string): string[] => [String(g), String(c), String(n), name, course, room];

describe('수강(학생편성현황) 합치기', () => {
  it('27. 전입생 수강을 같은 반 뒤에 넣고 나머지 그대로', () => {
    const t = target();
    const m = mergeEnrollSheet(t, [UH, urow(2, 1, 31, '전입', '물리(4)', 'A1'), urow(2, 1, 31, '전입', '지구(4)', 'B2')]);
    expect(m.before).toBe(6);
    expect(m.rows).toHaveLength(8);
    expect(m.rows[4][4]).toBe('31');
    expect(m.rows[6][5]).toBe('다');
    expect(m.changes[0]).toMatchObject({ kind: 'add', after: ['물리(A1)', '지구(B2)'] });
    expect(enrollKeepsOthers(m, t)).toBe(true);
  });
  it('28. 학년도·학기 칸을 비워 올리면 지금 값으로 채움', () => {
    const m = mergeEnrollSheet(target(), [UH, urow(2, 1, 31, '전입', '물리(4)', 'A1')]);
    const r = m.rows.find((x) => x[4] === '31')!;
    expect([r[0], r[1]]).toEqual(['2026', '1']);
  });
  it('29. 머리글 첫 빈 열은 빼고 시트 머리글을 돌려줌', () => {
    const m = mergeEnrollSheet(target(), [UH, urow(2, 1, 31, '전입', '물리(4)', 'A1')]);
    expect(m.header[0]).toBe('학년도');
    expect(m.rows.every((r) => r.length === m.header.length)).toBe(true);
  });
  it('30. 한 학생 수강 바꾸기: 그 학생 줄만 바뀌고 자리 유지', () => {
    const t = target();
    const m = mergeEnrollSheet(t, [UH, urow(2, 1, 2, '나', '물리(4)', 'A1'), urow(2, 1, 2, '나', '화학(4)', 'B1'), urow(2, 1, 2, '나', '정보(2)', 'C3')]);
    expect(m.rows).toHaveLength(7);
    expect(m.rows.slice(2, 5).map((r) => r[6])).toEqual(['물리(4)', '화학(4)', '정보(2)']);
    expect(m.changes[0]).toMatchObject({ kind: 'update', before: ['생명(A2)', '지구(B2)'] });
    expect(enrollKeepsOthers(m, t)).toBe(true);
  });
  it('31. 수업 하나 빠진 학생: 줄이 줄어도 다른 학생은 그대로', () => {
    const t = target();
    const m = mergeEnrollSheet(t, [UH, urow(2, 1, 1, '가', '물리(4)', 'A1')]);
    expect(m.rows).toHaveLength(5);
    expect(m.rows.filter((r) => r[5] === '나')).toHaveLength(2);
    expect(enrollKeepsOthers(m, t)).toBe(true);
  });
  it('32. 같으면 바뀌는 것 없음', () => {
    const m = mergeEnrollSheet(target(), [H.slice(1), row(2, 1, 1, '가', '물리(4)', 'A1').slice(1), row(2, 1, 1, '가', '화학(4)', 'B1').slice(1)]);
    expect(m.changes[0].kind).toBe('same');
    expect(m.rows).toEqual(target().slice(2).map((r) => r.slice(1)));
  });
  it('33. 같은 번호 다른 이름은 건너뜀', () => {
    const m = mergeEnrollSheet(target(), [UH, urow(2, 1, 1, '엉뚱', '물리(4)', 'A1')]);
    expect(m.changes[0].kind).toBe('conflict');
    expect(m.changes[0].other).toContain('가');
    expect(m.rows).toHaveLength(6);
  });
  it('34. 올린 파일에서 같은 번호 다른 이름은 건너뜀', () => {
    const m = mergeEnrollSheet(target(), [UH, urow(2, 1, 40, '갑', '물리(4)', 'A1'), urow(2, 1, 40, '을', '화학(4)', 'B1')]);
    expect(m.changes[0].kind).toBe('conflict');
    expect(m.rows).toHaveLength(6);
  });
  it('35. 한 학생 줄 중 개설강의실이 빈 줄이 있으면 그 학생은 통째로 건너뜀(수업이 조용히 빠지지 않게)', () => {
    const m = mergeEnrollSheet(target(), [UH, urow(2, 1, 1, '가', '물리(4)', ''), urow(2, 1, 1, '가', '화학(4)', 'B1')]);
    expect(m.changes[0].kind).toBe('conflict');
    expect(m.changes[0].other).toContain('2번째 줄');
    expect(m.rows).toEqual(mergeEnrollSheet(target(), [UH]).rows);
  });
  it('35-1. 같은 번호 다른 이름 판정은 이름의 / 글자와 무관', () => {
    const m = mergeEnrollSheet(target(), [UH, urow(2, 1, 31, '김/가', '물리(4)', 'A1')]);
    expect(m.changes[0].kind).toBe('add');
  });
  it('35-2. 머리글 밖 칸에 자료가 있으면 수강을 바꾸지 않음', () => {
    const t = target();
    t[3] = t[3].concat(['메모']);
    expect(() => mergeEnrollSheet(t, [UH, urow(2, 1, 31, '전입', '물리(4)', 'A1')])).toThrow('머리글이 없는 칸');
    const t2 = target();
    t2[2][0] = '1';
    expect(() => mergeEnrollSheet(t2, [UH, urow(2, 1, 31, '전입', '물리(4)', 'A1')])).toThrow();
  });
  it('35-3. 새로 넣는 학생과 같은 이름이 다른 반에 있으면 알림(반 이동)', () => {
    const m = mergeEnrollSheet(target(), [UH, urow(2, 2, 9, '가', '물리(4)', 'A1')]);
    expect(m.changes[0].elsewhere).toEqual(['2-1 1번']);
  });
  it('35-4. 고치는 학생에는 반 이동 알림 없음', () => {
    expect(mergeEnrollSheet(target(), [UH, urow(2, 1, 1, '가', '물리(4)', 'A1')]).changes[0].elsewhere).toBeUndefined();
  });
  it('36. 학년 4는 건너뜀', () => {
    const m = mergeEnrollSheet(target(), [UH, urow(4, 1, 1, '가', '물리(4)', 'A1')]);
    expect(m.changes).toHaveLength(0);
    expect(m.warnings.length).toBe(1);
  });
  it('37. 지금 수업에 없는 강의실 알림', () => {
    const m = mergeEnrollSheet(target(), [UH, urow(2, 1, 31, '전입', '물리(4)', 'Z9')], (g, r) => r !== 'Z9');
    expect(m.changes[0].unknownRooms).toEqual(['Z9']);
  });
  it('38. 반이 없는 새 반 학생은 시트 끝에', () => {
    const m = mergeEnrollSheet(target(), [UH, urow(2, 9, 1, '새반', '물리(4)', 'A1')]);
    expect(m.rows[m.rows.length - 1][5]).toBe('새반');
  });
  it('39. 같은 반 사이 번호면 그 번호 앞에', () => {
    const t = target();
    t.splice(4, 0, row(2, 1, 5, '마', '물리(4)', 'A1'));
    const m = mergeEnrollSheet(t, [UH, urow(2, 1, 3, '바', '화학(4)', 'B1')]);
    const names = m.rows.map((r) => r[5]);
    expect(names.indexOf('바')).toBeLessThan(names.indexOf('마'));
    expect(names.indexOf('바')).toBeGreaterThan(names.lastIndexOf('가'));
  });
  it('40. 나이스 학년 칸 글자 모양을 따름', () => {
    const t = target().map((r, i) => (i >= 2 ? r.map((v, j) => (j === 3 ? `일반/${v}` : v)) : r));
    const m = mergeEnrollSheet(t, [UH, urow(2, 1, 31, '전입', '물리(4)', 'A1')]);
    expect(m.rows.find((r) => r[4] === '31')![2]).toBe('일반/2');
  });
  it('41. 올린 파일의 같은 이름 다른 열(비고)도 옮김', () => {
    const m = mergeEnrollSheet(target(), [UH.concat('비고'), urow(2, 1, 31, '전입', '물리(4)', 'A1').concat('전입')]);
    expect(m.rows.find((r) => r[4] === '31')![8]).toBe('전입');
  });
  it('42. 머리글 못 찾으면 오류', () => {
    expect(() => mergeEnrollSheet([['아무']], [UH])).toThrow();
    expect(() => mergeEnrollSheet(target(), [['아무']])).toThrow();
  });
  it('43. 지금 시트가 비어 있어도 더함', () => {
    const m = mergeEnrollSheet([H.slice()], [UH, urow(2, 1, 1, '가', '물리(4)', 'A1')]);
    expect(m.rows).toHaveLength(1);
    expect(m.before).toBe(0);
  });
  it('44. 이름 띄어쓰기 차이는 같은 학생', () => {
    const m = mergeEnrollSheet(target(), [UH, urow(2, 1, 1, ' 가 ', '물리(4)', 'A1')]);
    expect(m.changes[0].kind).toBe('update');
  });
  it('45. 원래 시트 배열을 바꾸지 않음', () => {
    const t = target();
    const copy = JSON.stringify(t);
    mergeEnrollSheet(t, [UH, urow(2, 1, 1, '가', '물리(4)', 'A1')]);
    expect(JSON.stringify(t)).toBe(copy);
  });
  it('46. 빈 줄은 무시', () => {
    const t = target();
    t.push(['', '', '', '', '']);
    expect(mergeEnrollSheet(t, [UH, urow(2, 1, 31, '전입', '물리(4)', 'A1')]).before).toBe(6);
  });
  it('47. enrollKeepsOthers: 다른 학생 줄을 잃으면 false', () => {
    const t = target();
    const m = mergeEnrollSheet(t, [UH, urow(2, 1, 31, '전입', '물리(4)', 'A1')]);
    m.rows.splice(0, 1);
    expect(enrollKeepsOthers(m, t)).toBe(false);
  });
  it('48. enrollKeepsOthers: 같은 줄 두 개 중 하나를 잃어도 false', () => {
    const t = target();
    t.push(row(3, 1, 1, '라', '경제(4)', 'C1'));
    const m = mergeEnrollSheet(t, [UH, urow(2, 1, 31, '전입', '물리(4)', 'A1')]);
    m.rows.splice(m.rows.length - 1, 1);
    expect(enrollKeepsOthers(m, t)).toBe(false);
  });
  it('49. enrollStudents: 학생별로 묶음', () => {
    const r = enrollStudents([UH, urow(2, 1, 1, '가', 'a', 'A1'), urow(2, 1, 1, '가', 'b', 'B1'), urow(2, 1, 2, '나', 'a', 'A1')]);
    expect(r.students.map((s) => s.rows.length)).toEqual([2, 1]);
  });
  it('50. 개설과목이 없으면 강의실로 보임', () => {
    const m = mergeEnrollSheet(target(), [['학년', '반', '번호', '성명', '개설강의실'], ['2', '1', '31', '전입', 'A1']]);
    expect(m.changes[0].after).toEqual(['A1']);
  });
  it('51. 시트에 학년·반·번호·성명·강의실 열이 없으면 오류', () => {
    expect(() => mergeEnrollSheet([['반', '번호', '성명', '개설강의실']], [UH])).toThrow();
  });

  // 무작위: 어떤 학생을 올려도 올리지 않은 학생 줄은 하나도 빠지거나 바뀌지 않는다
  it('52. 무작위 200가지: 올리지 않은 학생 줄 그대로', () => {
    let seed = 7;
    const rnd = (n: number): number => {
      seed = (seed * 1103515245 + 12345) % 2147483648;
      return seed % n;
    };
    for (let k = 0; k < 200; k++) {
      const t: string[][] = [H.slice()];
      const people: [number, number, number, string][] = [];
      for (let i = 0; i < 12; i++) people.push([2 + rnd(2), 1 + rnd(3), 1 + i, `학생${i}`]);
      people.forEach((p) => {
        for (let j = 0; j < 1 + rnd(3); j++) t.push(row(p[0], p[1], p[2], p[3], `과목${j}(2)`, `R${j}`));
      });
      const up: string[][] = [UH];
      const picked: string[] = [];
      for (let j = 0; j < 1 + rnd(3); j++) {
        const p = rnd(3) === 0 ? ([2, 1 + rnd(3), 40 + j, `새${j}`] as [number, number, number, string]) : people[rnd(people.length)];
        if (picked.indexOf(p[3]) >= 0) continue;
        picked.push(p[3]);
        for (let c = 0; c < 1 + rnd(3); c++) up.push(urow(p[0], p[1], p[2], p[3], `새과목${c}`, `N${c}`));
      }
      const m = mergeEnrollSheet(t, up);
      expect(enrollKeepsOthers(m, t)).toBe(true);
      const untouched = t.slice(1).filter((r) => picked.indexOf(r[6]) < 0).map((r) => r.slice(1).join('|'));
      const after = m.rows.map((r) => r.join('|'));
      untouched.forEach((u) => expect(after).toContain(u));
      expect(m.rows.length).toBe(untouched.length + up.length - 1);
    }
  });
});

describe('올린 파일 읽기', () => {
  const detailSheet = [['학년', '반', '번호', '이름', '학번', '계정', '생년월일', '학생 전화', '보호자 전화', '비고'], ['2', '1', '31', '전입', '20131', '', '2010.01.01.', '', '', '']];
  const enrollSheet = [UH, urow(2, 1, 31, '전입', '물리(4)', 'A1')];
  const clubSheet = [['학번', '이름', '동아리명', '지도 교사', '지도 교사 이메일'], ['20131', '전입', '로봇', '김가', '']];
  it('53. 세 시트 모두', () => {
    const r = midUploadFromSheets([
      { file: 'a', sheet: '학생', rows: detailSheet },
      { file: 'a', sheet: '수강', rows: enrollSheet },
      { file: 'a', sheet: '동아리', rows: clubSheet }
    ]);
    expect([r.details.length, r.clubs.length, !!r.enroll]).toEqual([1, 1, true]);
    expect(r.used).toHaveLength(3);
  });
  it('54. 시트 이름이 달라도 머리글로 알아봄(나이스 파일)', () => {
    const r = midUploadFromSheets([{ file: 'neis', sheet: 'Sheet1', rows: enrollSheet }]);
    expect(r.enroll).toBeDefined();
  });
  it('55. 머리글만 있는 시트는 건너뜀', () => {
    const r = midUploadFromSheets([{ file: 'a', sheet: '학생', rows: [detailSheet[0]] }, { file: 'a', sheet: '동아리', rows: [clubSheet[0]] }]);
    expect([r.details.length, r.clubs.length, r.used.length, r.warnings.length]).toEqual([0, 0, 0, 0]);
  });
  it('56. 이동반 편성·담임 명단 시트는 이 화면에서 안 바꾼다고 알림', () => {
    const r = midUploadFromSheets([{ file: 'a', sheet: '담임', rows: [['학년', '반', '담임', '담임 이메일'], ['1', '1', '김가', 'k@s']] }]);
    expect(r.warnings.join(' ')).toContain('이 화면에서 바꾸지 않습니다');
  });
  it('57. 같은 학번이 두 번이면 한 명으로 읽고 알림', () => {
    const r = midUploadFromSheets([{ file: 'a', sheet: '학생', rows: detailSheet.concat([['2', '1', '31', '전입', '20131', '', '2010.02.02.', '', '', '']]) }]);
    expect(r.details).toHaveLength(1);
    expect(r.warnings.length).toBeGreaterThan(0);
  });
  it('58. 수강 시트가 둘이면 첫 번째만 쓰고 알림', () => {
    const r = midUploadFromSheets([
      { file: 'a', sheet: '수강', rows: enrollSheet },
      { file: 'b', sheet: 'Sheet1', rows: enrollSheet }
    ]);
    expect(r.enroll!.from).toBe('a › 수강');
    expect(r.warnings.join(' ')).toContain('2개');
  });
  it('59. 수강 시트 이름인데 머리글이 다르면 건너뛰고 알림', () => {
    const r = midUploadFromSheets([{ file: 'a', sheet: '수강', rows: [['학년', '이름'], ['2', '가']] }]);
    expect(r.enroll).toBeUndefined();
    expect(r.warnings.join(' ')).toContain('머리글');
  });
  it('60. 학생 시트 머리글이 틀리면 오류를 알림으로', () => {
    const r = midUploadFromSheets([{ file: 'a', sheet: '학생', rows: [['아무', '열'], ['1', '2']] }]);
    expect(r.details).toHaveLength(0);
    expect(r.warnings.length).toBe(1);
  });
  it('60-1. 학년 열이 없는 수강 시트는 수강으로 쓰지 않고 알림', () => {
    const r = midUploadFromSheets([{ file: 'a', sheet: '수강', rows: [['반', '번호', '성명', '개설강의실'], ['1', '31', '전입', 'A1']] }]);
    expect(r.enroll).toBeUndefined();
    expect(r.warnings.join(' ')).toContain('학년 열');
  });
  it('61. 작성 방법 시트 같은 설명은 무시', () => {
    const r = midUploadFromSheets([{ file: 'a', sheet: '메모', rows: [['아무 말'], ['설명']] }]);
    expect([r.used.length, r.warnings.length]).toEqual([0, 0]);
  });
});

import { withHistory, INyHistory } from './newYearApply';
describe('바꾸기 기록 한도', () => {
  const h = (i: number, parts: string[], status: 'done' | 'failed' = 'done'): INyHistory => ({ at: `2026-01-${10 + i}`, by: '관리', year: 2027, parts, backups: [], status });
  it('62. 학기 중 수강 기록이 10개 넘게 쌓여도 학생 명단 기록은 남음', () => {
    const list = Array.from({ length: 12 }, (_, i) => h(i, ['수업(학생편성현황)'])).concat([h(99, ['학생 명단', '담임 명단'])]);
    const out = withHistory({}, list).newYear!.history!;
    expect(out).toHaveLength(11);
    expect(out[10].parts).toContain('학생 명단');
  });
  it('63. 학생 명단 기록이 10개 안이면 그대로 10개', () => {
    const list = [h(0, ['학생 명단'])].concat(Array.from({ length: 12 }, (_, i) => h(i + 1, ['수업(학생편성현황)'])));
    expect(withHistory({}, list).newYear!.history).toHaveLength(10);
  });
  it('64. 되돌린 학생 명단 기록은 붙이지 않음', () => {
    const r = { ...h(99, ['학생 명단']), rolledBackAt: 'x' };
    const list = Array.from({ length: 12 }, (_, i) => h(i, ['수업(학생편성현황)'])).concat([r]);
    expect(withHistory({}, list).newYear!.history).toHaveLength(10);
  });
});

describe('바꾸기 기록 한도(명단 보관본 되돌림)', () => {
  it('65. 명단 보관본을 되돌린 학생 명단 기록은 붙이지 않음', () => {
    const base = (i: number, parts: string[]): INyHistory => ({ at: `2026-01-${10 + i}`, by: '관리', year: 2027, parts, backups: [], status: 'done' });
    const r: INyHistory = { ...base(99, ['학생 명단']), backups: [{ kind: 'roster', driveId: 'd', id: 'b', name: 'n', webUrl: '', target: { driveId: 'd', id: 't', name: 'n', webUrl: '' }, rolledBackAt: 'x' }] };
    const list = Array.from({ length: 12 }, (_, i) => base(i, ['수업(학생편성현황)'])).concat([r]);
    expect(withHistory({}, list).newYear!.history).toHaveLength(10);
  });
});

describe('검토 2회차 Y11: 학기 중 동아리 올리기에서 바뀌는 학생 알리기', () => {
  it('지금 동아리가 있고 다른 값으로 바뀌는 학생만 센다', () => {
    const cur: IClubRow[] = [
      { id: '10101', name: '가', club: '축구부', teachers: [] },
      { id: '10102', name: '나', club: '미술부', teachers: [] }
    ];
    const up: IClubRow[] = [
      { id: '10101', name: '가', club: '농구부', teachers: [] },
      { id: '10102', name: '나', club: '미술부', teachers: [] },
      { id: '10103', name: '다', club: '독서부', teachers: [] }
    ];
    const m = mergeClubList(cur, up);
    const t = clubReplacedText(m.changes)!;
    expect(t).toContain('1명');
    expect(t).toContain('10101');
    expect(t).not.toContain('10103');
    expect(clubReplacedText(mergeClubList(cur, cur).changes)).toBeUndefined();
  });
});
