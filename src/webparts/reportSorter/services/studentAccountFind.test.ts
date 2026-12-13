import { accountNameFits, foundKey, guessStudentUpn, withFoundAccounts } from './myClass';

describe('명단에 계정이 없는 학생(전입생) 계정 찾기', () => {
  const pool = [
    { id: '10101', email: '26_10101@s.kr' },
    { id: '10102', email: '26_10102@s.kr' },
    { id: '10103', email: 'teacher@s.kr' }
  ];
  it('같은 반 계정 모양으로 주소를 짐작', () => {
    expect(guessStudentUpn(pool, '10128')).toBe('26_10128@s.kr');
    expect(guessStudentUpn([], '10128')).toBeUndefined();
    expect(guessStudentUpn(pool, '1012')).toBeUndefined();
    // 학번과 주소 숫자가 다른 줄은 모양으로 쓰지 않음
    expect(guessStudentUpn([{ id: '10101', email: '26_10999@s.kr' }], '10128')).toBeUndefined();
  });
  it('표시 이름이 학생 이름을 담고 있어야 맞음', () => {
    expect(accountNameFits('최학생', '최 학생')).toBe(true);
    expect(accountNameFits('10128 최학생', '최학생')).toBe(true);
    expect(accountNameFits('최다른', '최학생')).toBe(false);
    expect(accountNameFits(undefined, '최학생')).toBe(false);
  });
  it('찾은 주소는 주소가 빈 학생에게만 붙임', () => {
    const list = [
      { id: '10101', name: '가', email: 'a@s.kr' },
      { id: '10128', name: '최학생' }
    ];
    const out = withFoundAccounts(list, { [foundKey('10128', '최 학생')]: '26_10128@s.kr', [foundKey('10101', '가')]: 'x@s.kr' });
    expect(out[0]).toEqual(list[0]);
    expect(out[1]).toEqual({ id: '10128', name: '최학생', email: '26_10128@s.kr', acctFound: true });
  });
});
