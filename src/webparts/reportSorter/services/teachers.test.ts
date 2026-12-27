import { ITeacher, NO_DEPT, attachmentId, byDepartment, deptTree, personalize, pickTeachers, quickGroups, messageHtml } from './teachers';

const users = [
  { id: '1', displayName: '김가상(사회)', userPrincipalName: 't001@daejin.sen.hs.kr', department: '교무기획부', jobTitle: '교무기획부장' },
  { id: '2', displayName: '최나상', userPrincipalName: 't077@daejin.sen.hs.kr', mail: 't077@daejin.sen.hs.kr', department: '교육정보부' },
  { id: '3', displayName: '홍길동', userPrincipalName: '26_10101@daejin.sen.hs.kr' },
  { id: '4', displayName: '이진', userPrincipalName: 't010@daejin.sen.hs.kr' },
  { id: '5', displayName: '퇴직', userPrincipalName: 't099@daejin.sen.hs.kr', accountEnabled: false },
  { id: '6', displayName: '외부', userPrincipalName: 'x_gmail.com#EXT#@daejin.sen.hs.kr' }
];

describe('teachers', () => {
  const t = pickTeachers(users, 'daejin.sen.hs.kr');
  it('학생·사용 중지·외부 계정 제외', () => {
    expect(t.map((x) => x.id).sort()).toEqual(['1', '2', '4']);
    expect(t.find((x) => x.id === '1')!.name).toBe('김가상');
  });
  it('부서 묶음, 미지정은 맨 뒤', () => {
    expect(byDepartment(t).map((d) => d.dept)).toEqual(['교무기획부', '교육정보부', NO_DEPT]);
  });
  it('담임·부장 묶음', () => {
    const g = quickGroups(t, [
      { grade: 1, cls: 4, teacherName: '최나상', teacherEmail: 't077@daejin.sen.hs.kr' },
      { grade: 1, cls: 5, teacherName: '이진' },
      { grade: 2, cls: 1, teacherName: '없는사람' }
    ]);
    expect(g[0].ids).toEqual(['2', '4']);
    expect(g[1].ids).toEqual([]);
    expect(g[3].ids).toEqual(['1']);
  });
  it('CHT-5 부서별: 이메일이 명단에 없고 같은 이름 계정이 둘이면 고르지 않고 그 밖의 선생님에 둔다', () => {
    const p = (id: string, name: string): ITeacher => ({ id, name, displayName: name, email: `${id}@x`, dept: '', title: '' });
    const list = [p('a', '홍가온'), p('b', '홍가온'), p('c', '이나온')];
    const r = deptTree(list, [{ name: '과학부', people: [{ name: '홍가온', email: 'gone@x' }, { name: '이나온' }] }]);
    expect(r.map((d) => [d.dept, d.teachers.map((x) => x.id)])).toEqual([
      ['과학부', ['c']],
      ['그 밖의 선생님', ['a', 'b']]
    ]);
    expect(deptTree(list, [{ name: '과학부', people: [{ name: '홍가온', email: 'B@x' }] }])[0].teachers.map((x) => x.id)).toEqual(['b']);
  });
  it('이름 넣기·HTML', () => {
    expect(personalize('{이름} 선생님, 안녕하세요', t[0])).toBe(`${t[0].name} 선생님, 안녕하세요`);
    expect(messageHtml('a<b\n둘째')).toBe('a&lt;b<br>둘째');
  });
  it('첨부 id', () => {
    expect(attachmentId('"{1A2B3C4D-1111-2222-3333-444455556666},3"')).toBe('1A2B3C4D-1111-2222-3333-444455556666');
    expect(attachmentId(undefined)).toBeUndefined();
  });
});

describe('관리자 부서 묶음', () => {
  const tt = (id: string, name: string, email: string, dept: string): ITeacher => ({ id, name, displayName: name, email, dept, title: '' });
  const list = [tt('a', '김가', 'A@x', '교무부'), tt('b', '이나', 'b@x', '연구부'), tt('c', '박다', 'c@x', '연구부')];
  it('묶음이 없으면 계정 부서', () => {
    expect(deptTree(list).map((d) => d.dept)).toEqual(['교무부', '연구부']);
  });
  it('묶음이 있으면 그 순서, 빠진 선생님은 그 밖의 선생님', () => {
    const r = deptTree(list, [
      { name: '정보부', people: [{ name: '김가', email: 'a@x' }, { name: '박다' }] },
      { name: '빈 부서', people: [] }
    ]);
    expect(r.map((d) => [d.dept, d.teachers.map((t) => t.id)])).toEqual([
      ['정보부', ['a', 'c']],
      ['그 밖의 선생님', ['b']]
    ]);
  });
});
