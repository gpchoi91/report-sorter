jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));
import { parseStudents, studentSheetWarnings } from './roster';
import { detectKind, readStudents, rowsForSheet, senInStudentSheet, senSheetHeader, studentRecords } from './newYear';
import { DEFAULT_HEADERS, mergeHeader, midYearTemplateSheets } from './newYearTemplate';
import { midUploadFromSheets, planSenColumn, readSenRows, senCountText } from './midYear';
import { EXPORT_HEADERS } from './studentExport';

// SEN스쿨 계정(아이디만, 비밀번호는 받지도 두지도 않음). 모든 값은 지어낸 것이다.

const HEAD = ['학번', '학년', '반', '번호', '이름', 'MS 계정', '센스쿨 계정', '동아리', '비고'];
const sheet = (head: string[], rows: string[][]): string[][] => [head, ...rows];

describe('학생 시트 읽기', () => {
  it('MS 계정과 센스쿨 계정을 함께 읽는다', () => {
    const list = parseStudents(sheet(HEAD, [['10101', '1', '1', '1', '가나다', '26_10101@x.kr', 'sena01', '', '']]));
    expect(list[0].email).toBe('26_10101@x.kr');
    expect(list[0].senAccount).toBe('sena01');
  });
  it('예전 계정 머리글도 그대로 읽는다', () => {
    const list = parseStudents(sheet(['학번', '학년', '반', '번호', '이름', '계정'], [['10101', '1', '1', '1', '가나다', '26_10101@x.kr']]));
    expect(list[0].email).toBe('26_10101@x.kr');
    expect(list[0].senAccount).toBeUndefined();
  });
  it.each(['센스쿨 계정', 'SEN스쿨 계정', 'sen스쿨 계정', '센스쿨'])('%s 머리글도 센스쿨 계정으로 읽는다', (h) => {
    const list = parseStudents(sheet(['학번', '학년', '반', '번호', '이름', 'MS 계정', h], [['10101', '1', '1', '1', '가나다', 'a@x.kr', 'senb02']]));
    expect(list[0].senAccount).toBe('senb02');
  });
  it('센스쿨 열이 없거나 비어도 알림이 없다', () => {
    const none = sheet(['학번', '학년', '반', '번호', '이름', 'MS 계정', '동아리'], [['10101', '1', '1', '1', '가나다', 'a@x.kr', '']]);
    const blank = sheet(HEAD, [['10101', '1', '1', '1', '가나다', 'a@x.kr', '', '', '']]);
    expect(studentSheetWarnings(none)).toEqual([]);
    expect(studentSheetWarnings(blank)).toEqual([]);
    expect(parseStudents(blank)[0].senAccount).toBeUndefined();
  });
  it('MS 계정 열이 없으면 MS 계정이라는 이름으로 알린다', () => {
    const w = studentSheetWarnings(sheet(['학번', '학년', '반', '번호', '이름', '동아리'], [['10101', '1', '1', '1', '가나다', '']]));
    expect(w.join(' ')).toMatch(/'MS 계정'/);
  });
  it('새 학년도 바꾸기도 두 칸을 읽고 학생 시트로 알아본다', () => {
    const rows = sheet(HEAD, [['10101', '1', '1', '1', '가나다', 'a@x.kr', 'sena01', '', '']]);
    expect(detectKind(rows, '학생')).toBe('student');
    expect(readStudents(rows).list[0].senAccount).toBe('sena01');
  });
});

describe('학생 시트 쓰기는 센스쿨 계정을 지키고 칸을 밀지 않는다', () => {
  const cur = sheet(HEAD, [
    ['10101', '1', '1', '1', '가나다', 'a@x.kr', 'sena01', '축구부', ''],
    ['10102', '1', '1', '2', '라마바', 'b@x.kr', 'senb02', '', '']
  ]);
  it('같은 학년도 명단을 센스쿨 칸 없이 다시 올려도 지금 값을 남긴다', () => {
    const up = readStudents(sheet(['학번', '학년', '반', '번호', '이름', 'MS 계정'], [['10101', '1', '1', '1', '가나다', 'a@x.kr'], ['10103', '1', '1', '3', '사아', 'c@x.kr']])).list;
    const rows = rowsForSheet(HEAD, studentRecords(up, undefined, senInStudentSheet(cur))).rows;
    expect(rows[0].slice(5, 7)).toEqual(['a@x.kr', 'sena01']);
    expect(rows[1].slice(4, 7)).toEqual(['사아', 'c@x.kr', '']);
  });
  it('이름이 다른 같은 학번에는 옮기지 않는다', () => {
    const up = readStudents(sheet(['학번', '학년', '반', '번호', '이름', 'MS 계정'], [['10101', '1', '1', '1', '가힣', 'a@x.kr']])).list;
    expect(rowsForSheet(HEAD, studentRecords(up, undefined, senInStudentSheet(cur))).rows[0][6]).toBe('');
  });
  it('올린 값이 있으면 그 값을 쓴다(다른 이름의 센스쿨 머리글도)', () => {
    const up = readStudents(sheet(['학번', '이름', '학년', '반', '번호', 'SEN스쿨 계정', 'MS 계정'], [['10101', '가나다', '1', '1', '1', 'senz09', 'a@x.kr']])).list;
    const r = rowsForSheet(HEAD, studentRecords(up, undefined, senInStudentSheet(cur))).rows[0];
    expect(r).toEqual(['10101', '1', '1', '1', '가나다', 'a@x.kr', 'senz09', '', '']);
  });
  it('지금 시트에 센스쿨 열이 없어도 다른 칸이 밀리지 않는다', () => {
    const head = ['학번', '학년', '반', '번호', '이름', 'MS 계정', '동아리', '비고'];
    const up = readStudents(sheet(HEAD, [['10101', '1', '1', '1', '가나다', 'a@x.kr', 'sena01', '축구부', '메모']])).list;
    expect(rowsForSheet(head, studentRecords(up)).rows[0]).toEqual(['10101', '1', '1', '1', '가나다', 'a@x.kr', '축구부', '메모']);
  });
});

describe('양식', () => {
  it('학생 양식에 MS 계정 바로 뒤 센스쿨 계정', () => {
    const h = DEFAULT_HEADERS.student;
    expect(h.indexOf('센스쿨 계정')).toBe(h.indexOf('MS 계정') + 1);
  });
  it('지금 시트에 센스쿨 열이 없으면 MS 계정 뒤에 넣는다', () => {
    const h = mergeHeader('student', ['학번', '학년', '반', '번호', '이름', '계정', '동아리', '비고']);
    expect(h.slice(5, 8)).toEqual(['계정', '센스쿨 계정', '동아리']);
  });
  it('학기 중 다시 올리기 양식에 학번·센스쿨 계정 시트', () => {
    const s = midYearTemplateSheets().find((x) => x.name === '센스쿨 계정');
    expect(s && s.rows[0]).toEqual(['학번', '센스쿨 계정']);
  });
});

describe('학기 중 다시 올리기: 센스쿨 계정만', () => {
  const target = sheet(HEAD, [
    ['10101', '1', '1', '1', '가나다', 'a@x.kr', '', '', ''],
    ['10102', '1', '1', '2', '라마바', 'b@x.kr', 'senb02', '', ''],
    ['10103', '1', '1', '3', '사아', 'c@x.kr', 'senc03', '', ''],
    ['10104', '1', '1', '4', '가힣', 'd@x.kr', 'send04', '', '']
  ]);

  it('학번·센스쿨 계정 두 칸 시트를 알아보고 학생 정보로 읽지 않는다', () => {
    const rows = [['학번', '센스쿨 계정'], ['10101', 'sena01']];
    expect(senSheetHeader(rows)).toBe(0);
    const u = midUploadFromSheets([{ file: 'f.xlsx', sheet: 'Sheet1', rows }]);
    expect(u.sen).toEqual([{ id: '10101', value: 'sena01', clear: false, row: 2 }]);
    expect(u.details).toEqual([]);
  });
  it('학번·이름·센스쿨 계정 시트도 센스쿨 계정으로 읽는다', () => {
    const u = midUploadFromSheets([{ file: 'f.xlsx', sheet: '센스쿨 계정', rows: [['학번', '이름', '센스쿨 계정'], ['10101', '가나다', 'sena01']] }]);
    expect(u.sen.length).toBe(1);
    expect(u.details.length).toBe(0);
  });
  it('생년월일이 있는 학생 시트는 센스쿨 시트로 보지 않는다', () => {
    expect(senSheetHeader([['학번', '이름', '생년월일', '센스쿨 계정']])).toBe(-1);
  });
  it('비밀번호 열은 읽지 않고 알린다', () => {
    const r = readSenRows([['학번', '센스쿨 계정', '비밀번호'], ['10101', 'sena01', 'zzzz']]);
    expect(JSON.stringify(r.list)).not.toMatch(/zzzz/);
    expect(r.warnings.join(' ')).toMatch(/비밀번호 열은 읽지 않았습니다/);
  });
  it('바뀜·새로 채움·비움을 세고, 빈 칸과 없는 학생은 그대로', () => {
    const up = readSenRows([
      ['학번', '센스쿨 계정'],
      ['10101', 'sena01'],
      ['10102', 'senb99'],
      ['10103', '지움'],
      ['10104', ''],
      ['10199', 'senx00']
    ]).list;
    const p = planSenColumn(target, up);
    expect(p.col).toBe(6);
    expect(p.counts).toEqual({ change: 1, fill: 1, clear: 1 });
    expect(p.changes.map((c) => [c.id, c.row, c.kind, c.after])).toEqual([
      ['10101', 2, 'fill', 'sena01'],
      ['10102', 3, 'change', 'senb99'],
      ['10103', 4, 'clear', '']
    ]);
    expect(p.skipped).toEqual([{ id: '10199', why: '학생 시트에 없음' }]);
    expect(senCountText(p)).toBe('바뀜 1명, 새로 채움 1명, 비움 1명');
  });
  it('이름을 적었는데 다르면 넣지 않는다', () => {
    const p = planSenColumn(target, readSenRows([['학번', '이름', '센스쿨 계정'], ['10101', '라마바', 'sena01']]).list);
    expect(p.changes).toEqual([]);
    expect(p.skipped[0].why).toBe('이름이 다름');
  });
  it('학생 시트에 센스쿨 열이 없으면 쓰지 않는다', () => {
    const p = planSenColumn(sheet(['학번', '학년', '반', '번호', '이름', 'MS 계정'], [['10101', '1', '1', '1', '가나다', 'a@x.kr']]), [{ id: '10101', value: 's', clear: false, row: 2 }]);
    expect(p.col).toBe(-1);
    expect(p.changes).toEqual([]);
  });
});

describe('명단 내보내기', () => {
  it('MS 계정 뒤에 센스쿨 계정', () => {
    expect(EXPORT_HEADERS.indexOf('센스쿨 계정')).toBe(EXPORT_HEADERS.indexOf('MS 계정') + 1);
  });
});
