import { IStudent } from './classify';
import { effectiveMissing, isNotSubmitted, logKind, notSubmittedIds, parseParticipants, refFromId } from './participants';

const roster: IStudent[] = [
  { grade: 1, cls: 4, num: 15, name: '윤사상' },
  { grade: 1, cls: 4, num: 16, name: '김다온' },
  { grade: 1, cls: 5, num: 3, name: '박서연' },
  { grade: 2, cls: 3, num: 7, name: '김다온' },
  { grade: 2, cls: 3, num: 8, name: '이하늘' }
];

const ids = (r: ReturnType<typeof parseParticipants>): string[] =>
  r.found.map((s) => `${s.grade}${String(s.cls).padStart(2, '0')}${String(s.num).padStart(2, '0')}`);

describe('parseParticipants', () => {
  it('학번·학년-반-번호·이름을 줄과 쉼표로 섞어 적어도 찾는다', () => {
    const r = parseParticipants('10415\n1-5-3, 이하늘', roster);
    expect(ids(r)).toEqual(['10415', '10503', '20308']);
    expect(r.unknown).toEqual([]);
  });
  it('엑셀에서 복사한 학번<탭>이름 줄', () => {
    const r = parseParticipants('학번\t이름\n10415\t윤사상\n10503\t박서연\n', roster);
    expect(ids(r)).toEqual(['10415', '10503']);
  });
  it('엑셀 "순번 반 번호 이름"을 학번으로 잘못 읽으면 이름을 믿는다', () => {
    // 3 4 15 → 3학년 4반 15번으로 읽히지만 이름 '윤사상'은 1학년 4반 15번
    const r = parseParticipants('3\t4\t15\t윤사상', roster);
    expect(ids(r)).toEqual(['10415']);
  });
  it('띄어 쓴 여러 이름', () => {
    expect(ids(parseParticipants('윤사상 박서연', roster))).toEqual(['10415', '10503']);
  });
  it('중복은 한 번만', () => {
    expect(ids(parseParticipants('10415, 윤사상, 1학년 4반 15번', roster))).toEqual(['10415']);
  });
  it('같은 이름이 여러 명이면 고르지 않고 알려 준다', () => {
    const r = parseParticipants('김다온', roster);
    expect(r.found).toEqual([]);
    expect(r.ambiguous[0].name).toBe('김다온');
    expect(r.ambiguous[0].candidates).toHaveLength(2);
  });
  it('다른 학생이 모두 한 학년이면 같은 이름을 그 학년에서 찾는다', () => {
    expect(ids(parseParticipants('10415\n김다온', roster))).toEqual(['10415', '10416']);
  });
  it('명단에 없는 이름은 알려 준다', () => {
    const r = parseParticipants('홍길동, 10415', roster);
    expect(ids(r)).toEqual(['10415']);
    expect(r.unknown).toEqual(['홍길동']);
  });
  it('빈 칸', () => {
    expect(parseParticipants('  \n ', roster)).toEqual({ found: [], unknown: [], ambiguous: [], corrected: [] });
  });
  it('명단에 없는 학번은 찾지 못함으로 알린다', () => {
    const r = parseParticipants('10499, 10415', roster);
    expect(ids(r)).toEqual(['10415']);
    expect(r.unknown).toEqual(['10499']);
  });
  it('학번과 이름이 다른 학생이면 이름을 믿고 알려 준다', () => {
    const r = parseParticipants('10503 이하늘', roster);
    expect(ids(r)).toEqual(['20308']);
    expect(r.corrected).toEqual(['10503 이하늘']);
  });
  it('빗금·님·학생·괄호 붙은 이름', () => {
    expect(ids(parseParticipants('윤사상/박서연', roster))).toEqual(['10415', '10503']);
    expect(ids(parseParticipants('윤사상님, 박서연 학생, 이하늘(2반)', roster))).toEqual(['10415', '10503', '20308']);
  });
});

describe('미제출 계산', () => {
  it('파일이 있는 학생은 미제출에서 뺀다', () => {
    const r = parseParticipants('10415, 10416, 10503', roster);
    expect(notSubmittedIds(r.found, new Set(['10416']))).toEqual(['10415', '10503']);
    expect(effectiveMissing(['10415', '10415', '10503'], new Set(['10503']))).toEqual(['10415']);
  });
  it('제출 상태 읽기(예전 기록은 빈 칸 = 제출)', () => {
    expect(isNotSubmitted('미제출(활동 참여)')).toBe(true);
    expect(isNotSubmitted('제출')).toBe(false);
    expect(isNotSubmitted('')).toBe(false);
    expect(logKind('나중에 제출함(예전 미제출 기록)')).toBe('ignore');
    expect(logKind('미제출 표시 취소')).toBe('ignore');
    expect(logKind('제출 완료', 'a.hwp')).toBe('submitted');
    expect(logKind('모름', '')).toBe('ignore');
    expect(logKind('미제출(활동 참여)')).toBe('missing');
  });
  it('학번 → 학년·반·번호', () => {
    expect(refFromId('10415')).toEqual({ grade: 1, cls: 4, num: 15 });
    expect(refFromId('10400')).toBeUndefined();
    expect(refFromId('abc')).toBeUndefined();
  });
});

describe('연번이 있는 표를 붙여 넣기(R5F-2)', () => {
  const S = (grade: number, cls: number, num: number, name: string): IStudent => ({ grade, cls, num, name });
  const R = [S(1, 1, 4, '강가람'), S(1, 4, 15, '김민준'), S(2, 7, 3, '김민준'), S(1, 4, 16, '이다온'), S(1, 2, 4, '박나래'), S(3, 1, 4, '윤아람')];

  it("'연번 학년 반 번호 이름'은 연번을 빼고 읽는다(머리글이 없어도, 이름이 없어도)", () => {
    const rows = '1\t1\t4\t15\t김민준\n2\t1\t4\t16\t이다온\n3\t1\t2\t4\t박나래';
    const want = { unknown: [], ambiguous: [], corrected: [] };
    [`연번\t학년\t반\t번호\t이름\n${rows}`, rows].forEach((t) => {
      const r = parseParticipants(t, R);
      expect(ids(r)).toEqual(['10415', '10416', '10204']);
      expect(r).toMatchObject(want);
    });
    const bare = parseParticipants('연번\t학년\t반\t번호\n1\t1\t4\t15\n2\t1\t4\t16', R);
    expect(ids(bare)).toEqual(['10415', '10416']);
    expect(bare).toMatchObject(want);
    expect(ids(parseParticipants('순번\t학번\t이름\n1\t10415\t김민준\n2\t10104\t강가람', R))).toEqual(['10415', '10104']);
  });

  it('학번 자리 학생과 이름이 다르고 같은 이름이 여럿이면, 학번 쪽을 넣지 않고 고르게 한다', () => {
    const r = parseParticipants('10104 김민준', R);
    expect(r.found).toEqual([]);
    expect(r.ambiguous.map((a) => [a.name, a.candidates.length])).toEqual([['김민준', 2]]);
    // 반·번호까지 맞는 학생이 하나면 그 학생('연번 반 번호 이름')
    expect(ids(parseParticipants('2\t4\t15\t김민준', R))).toEqual(['10415']);
  });

  it("머리글 없이 숫자 넷만 있으면 '연번 학년 반 번호'일 수 있어 넣지 않고 확인하게 한다", () => {
    const r = parseParticipants('1 1 4 15', R);
    expect(r.found).toEqual([]);
    expect(r.unknown).toEqual(['1 1 4 15']);
  });
});
