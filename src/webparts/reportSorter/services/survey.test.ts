import { IStudent } from './classify';
import { findTable, missingText, parseResponses, summarize, surveyNameOf, tidyCell } from './survey';

const roster: IStudent[] = [
  { grade: 1, cls: 1, num: 1, name: '김가람', email: '26_10101@school.kr' },
  { grade: 1, cls: 1, num: 2, name: '이나래', email: '26_10102@school.kr' },
  { grade: 1, cls: 1, num: 3, name: '박다온', email: '26_10103@school.kr' },
  { grade: 1, cls: 2, num: 1, name: '최라온', email: '26_10201@school.kr' },
  { grade: 1, cls: 2, num: 2, name: '정마루' },
  { grade: 2, cls: 1, num: 1, name: '한바다', email: '25_20101@school.kr' }
];

const sheet = {
  name: 'Sheet1',
  rows: [
    ['ID', '시작 시간', '완료 시간', '전자 메일', '이름', '희망 진로', ''],
    ['1', '2026-12-01T08:00:00.000Z', '2026-12-01T08:03:10.000Z', '26_10101@school.kr', '김가람', '교사', ''],
    ['2', '', '2026-12-01T08:05:00.000Z', '26_10201@SCHOOL.KR', '최라온', '의사', ''],
    ['3', '', '', 'anonymous', '정마루', '작가', ''],
    ['4', '', '', 't077@school.kr', '선생님', '-', ''],
    ['5', '', '', '26_10101@school.kr', '김가람', '연구원', ''],
    ['', '', '', '', '', '', '']
  ]
};

describe('설문 결과 모으기', () => {
  it('응답 표 찾기와 날짜 정리', () => {
    const t = findTable([{ name: '빈 시트', rows: [['제목']] }, sheet])!;
    expect(t.sheet).toBe('Sheet1');
    expect(t.header).toEqual(['ID', '시작 시간', '완료 시간', '전자 메일', '이름', '희망 진로']);
    expect(t.rows.length).toBe(5);
    expect(t.rows[0][2]).toBe('2026-12-01 08:03');
    expect(tidyCell('교사')).toBe('교사');
  });
  it('학생 찾기·중복·모르는 응답', () => {
    const p = parseResponses(findTable([sheet])!, roster);
    expect(p.matched.map((r) => [r.student && (r.student as IStudent).name, r.how])).toEqual([
      ['최라온', 'email'],
      ['정마루', 'name'],
      ['김가람', 'email']
    ]);
    expect(p.matched[2].row[5]).toBe('연구원');
    expect(p.duplicates.map((r) => r.line)).toEqual([2]);
    expect(p.unknown.map((r) => r.who)).toEqual(['선생님 · t077@school.kr']);
  });
  it('반별 응답·미응답', () => {
    const p = parseResponses(findTable([sheet])!, roster);
    const s = summarize(p, roster, [{ grade: 1, cls: 1, teacherName: '담임1' }], [1]);
    expect(s.map((x) => [x.grade, x.cls, x.responses.length, x.total, x.missing.map((m) => m.num)])).toEqual([
      [1, 1, 1, 3, [2, 3]],
      [1, 2, 2, 2, []]
    ]);
    expect(s[0].teacher && s[0].teacher.teacherName).toBe('담임1');
    expect(missingText(s[0].missing, 1)).toBe('2 이나래 외 1명');
  });
  it('설문 이름', () => {
    expect(surveyNameOf('2학기 진로 희망 조사(1-245).xlsx')).toBe('2학기 진로 희망 조사');
    expect(surveyNameOf('설문.xlsx')).toBe('설문');
  });
});
