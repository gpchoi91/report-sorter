import { NO_DEPT, attachmentId, byDepartment, personalize, pickTeachers, quickGroups, messageHtml } from './teachers';

const users = [
  { id: '1', displayName: '김영연(사회)', userPrincipalName: 't001@daejin.sen.hs.kr', department: '교무기획부', jobTitle: '교무기획부장' },
  { id: '2', displayName: '최기쁨', userPrincipalName: 't077@daejin.sen.hs.kr', mail: 't077@daejin.sen.hs.kr', department: '교육정보부' },
  { id: '3', displayName: '홍길동', userPrincipalName: '26_10101@daejin.sen.hs.kr' },
  { id: '4', displayName: '이진', userPrincipalName: 't010@daejin.sen.hs.kr' },
  { id: '5', displayName: '퇴직', userPrincipalName: 't099@daejin.sen.hs.kr', accountEnabled: false },
  { id: '6', displayName: '외부', userPrincipalName: 'x_gmail.com#EXT#@daejin.sen.hs.kr' }
];

describe('teachers', () => {
  const t = pickTeachers(users, 'daejin.sen.hs.kr');
  it('학생·사용 중지·외부 계정 제외', () => {
    expect(t.map((x) => x.id).sort()).toEqual(['1', '2', '4']);
    expect(t.find((x) => x.id === '1')!.name).toBe('김영연');
  });
  it('부서 묶음, 미지정은 맨 뒤', () => {
    expect(byDepartment(t).map((d) => d.dept)).toEqual(['교무기획부', '교육정보부', NO_DEPT]);
  });
  it('담임·부장 묶음', () => {
    const g = quickGroups(t, [
      { grade: 1, cls: 4, teacherName: '최기쁨', teacherEmail: 't077@daejin.sen.hs.kr' },
      { grade: 1, cls: 5, teacherName: '이진' },
      { grade: 2, cls: 1, teacherName: '없는사람' }
    ]);
    expect(g[0].ids).toEqual(['2', '4']);
    expect(g[1].ids).toEqual([]);
    expect(g[3].ids).toEqual(['1']);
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
