import { channelHtml, colName, countLine, entryToCells, featureLink, isoToSerial, missingFields, parseInputSheet, parseSummary, rangeStart, serialToIso, toIso } from './enrollment';

const values = [
  ['■ 학생 전출입 입력', null, null, null, null, null, null, null, null, null, null, null, '■ 기초 설정'],
  ['구분', '학번', '성명', '생년월일', '전', '현', '전출일자 (자퇴일자)', '전입일자', '세부사유', '나이스 처리여부', '담임교사', null, '1학년 중점반'],
  ['재입학', 10108, '김산벗', 40309, null, '대진고', null, 46084, '진로 변경', null, '장화순', null, '9반'],
  ['전출', 20102, '김규현', '2009.04.11.', '대진고', '상문고', 46085, 46086, '거주지 이전', '완료', '남은님', null, null],
  [null, null, null, null, null, null, null, null, null, null, null, null, '학년'],
  ['자퇴', 10106, '김민수', 40462, '대진고', null, 46092, null, '질병', null, '장화순', null, '1']
];

describe('enrollment', () => {
  it('parses input sheet', () => {
    const p = parseInputSheet(values, 1, 1);
    expect(p.headRow).toBe(2);
    expect(p.firstCol).toBe(1);
    expect(p.rows.length).toBe(3);
    expect(p.rows[0]).toMatchObject({ row: 3, kind: '재입학', id: '10108', name: '김산벗', birth: '2010-05-11', inDate: '2026-03-03', teacher: '장화순' });
    expect(p.rows[1]).toMatchObject({ birth: '2009-04-11', neis: '완료', to: '상문고' });
    expect(p.rows[2].row).toBe(6);
  });
  it('dates', () => {
    expect(serialToIso(46084)).toBe('2026-03-03');
    expect(isoToSerial('2026-03-03')).toBe(46084);
    expect(toIso('2026.3.5.')).toBe('2026-03-05');
  });
  it('cells', () => {
    const p = parseInputSheet(values, 1, 1);
    const cols: Record<string, number> = {};
    for (const k of Object.keys(p.cols)) cols[k] = (p.cols as Record<string, number>)[k] + 1;
    const c = entryToCells({ kind: '전입', id: '10427', name: '김', birth: '2010-01-18', from: '동화고', to: '대진고', outDate: '', inDate: '2026-03-05', reason: '', neis: '', teacher: '최' }, cols, 1, 11);
    expect(c).toEqual(['전입', 10427, '김', isoToSerial('2010-01-18'), '동화고', '대진고', '', isoToSerial('2026-03-05'), '', '', '최']);
  });
  it('helpers', () => {
    expect(rangeStart("'2026학년도 학적변동'!B1:V34")).toEqual({ row: 1, col: 1 });
    expect(colName(1)).toBe('B');
    expect(colName(27)).toBe('AB');
    expect(missingFields({ kind: '전출', id: '1', name: 'a', birth: '', from: '', to: '', outDate: '', inDate: '', reason: '', neis: '', teacher: '' })).toEqual(['to', 'outDate']);
    const e = { kind: '전입', id: '1', name: 'a', birth: '', from: '', to: '', outDate: '', inDate: '', reason: '', neis: '', teacher: '' };
    expect(countLine([e, e, { ...e, kind: '전출' }])).toBe('전입 2명, 전출 1명');
    const h = channelHtml({ head: '2026. 11. 6. 학적변동사항입니다.', entries: [e], appName: '앱', appLink: 'https://x' });
    expect(h).toContain('전입 1명');
    expect(h).not.toContain('a</');
    expect(featureLink('https://teams.microsoft.com/l/entity/abc/page', 'enrollment')).toContain('?context=%7B%22subEntityId%22%3A%22enrollment%22%7D');
    expect(featureLink('https://x.io/app/', 'enrollment')).toBe('https://x.io/app/?feature=enrollment');
  });
  it('summary', () => {
    const t = [
      ['', '학년', '계열', '기준정원'],
      ['', '1', '구분없음', '216'],
      ['', '계', '', '837'],
      [''],
      ['', '학급/학년', '1학년', '2학년'],
      ['', '1', '26', '23'],
      ['', '계', '253', '255'],
      ['', '✔ 검증: 일치']
    ];
    const s = parseSummary(t);
    expect(s.tables.length).toBe(2);
    expect(s.tables[0].rows.length).toBe(2);
    expect(s.tables[1].head).toEqual(['학급/학년', '1학년', '2학년']);
    expect(s.check).toBe('✔ 검증: 일치');
  });
});
