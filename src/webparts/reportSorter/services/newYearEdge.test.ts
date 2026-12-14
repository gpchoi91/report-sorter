// exceljs가 쓰는 uuid(ESM)를 jest에서 대신한다
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));
import {
  beforeYearStart,
  birthText,
  checkClubs,
  checkHomerooms,
  checkStudents,
  clubKeepOf,
  detectKind,
  diffRoster,
  enrollTerm,
  hasErrors,
  homeroomRecords,
  isPiiHeader,
  nextSchoolYear,
  phoneText,
  readClubs,
  readHomerooms,
  readStudents,
  replacedClubs,
  replacedClubsText,
  rowsForSheet,
  studentRecords
} from './newYear';
import { cellValue } from './newYearApply';
import { keepSheets, loadExcelJS } from './excelSplit';
import { loadJSZip } from './zip';

// 새 학년도 바꾸기: 실제 학교 파일에서 생길 만한 오류 상황(회귀 테스트)
const HEAD = ['학번', '이름', '계정'];
const stu = (rows: string[][], head: string[] = HEAD): ReturnType<typeof readStudents> => readStudents([head, ...rows]);

describe('새 학년도 오류 상황: 학생 명단 읽기', () => {
  it('머리글이 없으면 오류', () => {
    expect(hasErrors(readStudents([['가', '나'], ['1', '2']]).issues)).toBe(true);
  });
  it('빈 줄은 건너뛴다', () => {
    expect(stu([['10101', '가', 'a@s.kr'], ['', '', ''], ['10102', '나', 'b@s.kr']]).list.length).toBe(2);
  });
  it('학번 사이 띄어쓰기는 무시한다', () => {
    expect(stu([['1 01 01', '가', 'a@s.kr']]).list[0].id).toBe('10101');
  });
  it('이름이 없는 줄은 오류 줄 번호와 함께', () => {
    const r = stu([['10101', '', 'a@s.kr']]);
    expect(hasErrors(r.issues)).toBe(true);
    expect(r.issues[0].rows).toEqual([2]);
  });
  it('4학년·21반처럼 범위를 벗어나면 오류', () => {
    const r = readStudents([['학년', '반', '번호', '이름'], ['4', '1', '1', '가'], ['1', '21', '1', '나']]);
    expect(r.list.length).toBe(0);
    expect(r.issues.some((i) => i.level === 'error' && /범위/.test(i.text))).toBe(true);
  });
  it('학번과 학년·반·번호가 서로 다르면 오류', () => {
    const r = readStudents([['학번', '학년', '반', '번호', '이름'], ['10101', '1', '1', '2', '가']]);
    expect(hasErrors(r.issues)).toBe(true);
  });
  it('4자리 학번은 조용히 틀어지지 않고 오류', () => {
    expect(hasErrors(stu([['1011', '가', 'a@s.kr']]).issues)).toBe(true);
  });
  it("학적상태 열에 '전출'이 적힌 학생을 알린다", () => {
    const r = stu([['10101', '가', 'a@s.kr', '재학'], ['10102', '나', 'b@s.kr', '전출']], [...HEAD, '학적상태']);
    const w = r.issues.find((i) => /전출/.test(i.text));
    expect(w && w.level).toBe('warn');
    expect(w && w.rows).toEqual([3]);
  });
  it("비고 열의 '휴학'도 알린다", () => {
    const r = stu([['10101', '가', 'a@s.kr', '휴학 중']], [...HEAD, '비고']);
    expect(r.issues.some((i) => /휴학/.test(i.text))).toBe(true);
  });
  it('이름에 (전출)이 붙어도 알린다', () => {
    expect(stu([['10101', '가(전출)', 'a@s.kr']]).issues.some((i) => i.level === 'warn')).toBe(true);
  });
  it('재학생만 있으면 알림 없음', () => {
    expect(stu([['10101', '가', 'a@s.kr', '재학']], [...HEAD, '학적상태']).issues).toEqual([]);
  });
});

describe('새 학년도 오류 상황: 학생 명단 검사', () => {
  it('같은 학번 두 줄은 오류', () => {
    expect(hasErrors(checkStudents(stu([['10101', '가', 'a@s.kr'], ['10101', '나', 'b@s.kr']]).list))).toBe(true);
  });
  it('같은 계정 메일(대소문자만 다름)은 오류', () => {
    expect(hasErrors(checkStudents(stu([['10101', '가', 'A@s.kr'], ['10102', '나', 'a@S.kr']]).list))).toBe(true);
  });
  it('메일 모양이 아니면 오류', () => {
    expect(hasErrors(checkStudents(stu([['10101', '가', 'a@s']]).list))).toBe(true);
  });
  it('메일이 없으면 경고만', () => {
    const r = checkStudents(stu([['10101', '가', '']]).list);
    expect(hasErrors(r)).toBe(false);
    expect(r.length).toBe(1);
  });
  it('이름·생년월일이 같은데 학번이 다르면 경고', () => {
    const r = checkStudents(stu([['10101', '가', 'a@s.kr', '2010-03-03'], ['20101', '가', 'b@s.kr', '2010.3.3']], [...HEAD, '생년월일']).list);
    expect(r.some((i) => i.level === 'warn' && /생년월일/.test(i.text))).toBe(true);
  });
});

describe('새 학년도 오류 상황: 담임 명단', () => {
  it('합계 줄은 건너뛴다', () => {
    expect(readHomerooms([['학년', '반', '담임'], ['1', '1', '가'], ['소계', '', '1']]).list.length).toBe(1);
  });
  it("'공석'·'-'인 반은 빼고 경고", () => {
    const r = readHomerooms([['학년', '반', '담임'], ['1', '1', '공석'], ['1', '2', '-']]);
    expect(r.list.length).toBe(0);
    expect(r.issues[0].level).toBe('warn');
  });
  it('학년을 알아볼 수 없으면 오류', () => {
    expect(hasErrors(readHomerooms([['학년', '반', '담임'], ['일', '1', '가']]).issues)).toBe(true);
  });
  it('부담임·교실처럼 다른 열도 같은 이름이면 명단에 옮긴다', () => {
    const hr = readHomerooms([['학년', '반', '담임', '부담임', '교실'], ['1', '1', '가', '나', '301']]).list;
    const r = rowsForSheet(['학년', '반', '담임', '담임 이메일', '부담임', '교실'], homeroomRecords(hr));
    expect(r.rows[0]).toEqual(['1', '1', '가', '', '나', '301']);
    expect(r.blank).toEqual(['담임 이메일']);
  });
  it('같은 반이 두 번 나오면 오류', () => {
    expect(hasErrors(checkHomerooms(readHomerooms([['학년', '반', '담임'], ['1', '1', '가'], ['1', '1', '나']]).list))).toBe(true);
  });
});

describe('새 학년도 오류 상황: 개인정보·값 모양', () => {
  it('엑셀 날짜 일련번호로 들어온 생년월일을 날짜로 바꾼다', () => {
    expect(birthText('40240')).toBe('2010.03.03.');
  });
  it('알아볼 수 없는 생년월일은 그대로 둔다', () => {
    expect(birthText('모름')).toBe('모름');
  });
  it('숫자만 적힌 휴대전화를 010-1234-5678 꼴로', () => {
    expect(phoneText('01012345678')).toBe('010-1234-5678');
    expect(phoneText('010 1234 5678')).toBe('010-1234-5678');
    expect(phoneText('0111234567')).toBe('011-123-4567');
  });
  it('집 전화·국가번호는 그대로', () => {
    expect(phoneText('02-123-4567')).toBe('02-123-4567');
    expect(phoneText('+82 10-1234-5678')).toBe('+82 10-1234-5678');
  });
  it('주민번호·주소 열은 명단 엑셀에 넣지 않는다', () => {
    expect(isPiiHeader('주민등록번호')).toBe(true);
    expect(isPiiHeader('집 주소')).toBe(true);
    const st = stu([['10101', '가', 'a@s.kr', '서울']], [...HEAD, '주소']).list;
    const r = rowsForSheet(['학년', '반', '번호', '이름', '계정', '주소'], studentRecords(st));
    expect(r.rows[0][5]).toBe('');
    expect(r.pii).toEqual(['주소']);
  });
  it("엑셀이 바꿔 버릴 글자는 '를 붙인다", () => {
    expect(cellValue('-1')).toBe(-1);
    expect(cellValue('1234567890123456')).toBe("'1234567890123456");
    expect(cellValue('+82101234')).toBe("'+82101234");
    expect(cellValue('#1반')).toBe("'#1반");
    expect(cellValue('@kim')).toBe("'@kim");
    expect(cellValue('3/2')).toBe("'3/2");
    expect(cellValue('10:30')).toBe("'10:30");
    expect(cellValue('1학년')).toBe('1학년');
  });
});

describe('새 학년도 오류 상황: 동아리·종류 알아보기·비교·날짜', () => {
  it('동아리 명단에 학생 명단에 없는 학번이 있으면 알린다', () => {
    const st = stu([['10101', '가', 'a@s.kr']]).list;
    const cl = readClubs([['학번', '이름', '동아리명'], ['10101', '가', '축구'], ['10199', '없음', '농구']]).list;
    expect(checkClubs(cl, st).length).toBeGreaterThan(0);
  });
  it('동아리 칸의 쉼표는 여러 동아리로 나눠 읽고 오류로 보지 않는다(검토 2회차 Y10)', () => {
    const st = stu([['10101', '가', 'a@s.kr']]).list;
    const r = readClubs([['학번', '이름', '동아리명'], ['10101', '가', '축구부, 농구부']]);
    expect(r.list.map((c) => c.club)).toEqual(['축구부', '농구부']);
    expect(checkClubs(r.list, st).filter((i) => /쉼표/.test(i.text))).toEqual([]);
  });
  it('빈 시트는 종류를 모른다', () => {
    expect(detectKind([])).toBeUndefined();
    expect(detectKind([[''], ['']])).toBeUndefined();
  });
  it('학생편성현황의 학년도·학기를 읽는다', () => {
    expect(enrollTerm([['학년도', '학기', '학년', '반', '번호', '성명', '개설과목', '개설강의실'], ['2027', '1', '2', '1', '1', '가', '국어', '209']])).toBe('2027-1');
  });
  it('지금 명단과 비교해 이어지는·새·빠지는 학생을 센다', () => {
    const d = diffRoster(
      [],
      [{ grade: 1, cls: 1, num: 1, name: '가', email: 'a@s.kr' }, { grade: 3, cls: 1, num: 1, name: '졸', email: 'z@s.kr' }],
      undefined,
      [{ grade: 2, cls: 1, num: 1, name: '가', email: 'A@s.kr' }, { grade: 1, cls: 1, num: 1, name: '새', email: 'n@s.kr' }]
    );
    expect([d.kept, d.added, d.removed]).toEqual([1, 1, 1]);
  });
  it('9월까지는 올해, 10월부터는 다음 해를 고른다', () => {
    expect(nextSchoolYear(new Date(2027, 8, 30))).toBe(2027);
    expect(nextSchoolYear(new Date(2027, 9, 1))).toBe(2028);
  });
  it('3월 1일 전이면 이르다고 본다', () => {
    expect(beforeYearStart(2027, new Date(2027, 1, 28))).toBe(true);
    expect(beforeYearStart(2027, new Date(2027, 2, 1))).toBe(false);
  });
});

describe('새 학년도 오류 상황: 시간표 파일에서 시트 빼기', () => {
  it('뺀 시트를 가리키던 열린 탭 번호를 지운다(엑셀 복구 창 방지)', async () => {
    const ExcelJS = await loadExcelJS();
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet('교사');
    wb.addWorksheet('학급');
    wb.addWorksheet('메모');
    wb.views = [{ x: 0, y: 0, width: 100, height: 100, firstSheet: 2, activeTab: 2, visibility: 'visible' }];
    const buf = (await wb.xlsx.writeBuffer()) as ArrayBuffer;
    const out = await keepSheets(buf, (n) => n !== '메모');
    const back = new ExcelJS.Workbook();
    await back.xlsx.load(out);
    expect(back.worksheets.map((w) => w.name)).toEqual(['교사', '학급']);
    const JSZip = await loadJSZip();
    const xml = await (await JSZip.loadAsync(out)).file('xl/workbook.xml')!.async('string');
    expect(/activeTab="2"/.test(xml)).toBe(false);
  });
});

describe('새 학년도 3회차: 비고 열 알림을 지나치게 내지 않기', () => {
  it("비고의 '체육 면제'·'작년에 전학 옴'은 알리지 않는다", () => {
    const r = stu([['10101', '가', 'a@s.kr', '체육 면제'], ['10102', '나', 'b@s.kr', '작년에 전학 옴']], [...HEAD, '비고']);
    expect(r.issues).toEqual([]);
  });
  it("학적상태 열의 '자퇴'는 알린다", () => {
    expect(stu([['10101', '가', 'a@s.kr', '자퇴']], [...HEAD, '학적 상태']).issues.length).toBe(1);
  });
});

describe('검토 2회차 Y11: 올린 동아리 값이 앱 동아리를 바꾸는 학생 알리기', () => {
  const rec = (id: string, name: string, club: string): { known: { id: string; name: string; club: string }; raw: {} } => ({ known: { id, name, club }, raw: {} });
  const app = clubKeepOf([
    { id: '10101', name: '가', club: '축구부' },
    { id: '10102', name: '나', club: '미술부' },
    { id: '10103', name: '다', club: '독서부' }
  ]);
  it('올린 칸이 차 있고 다르면 센다. 같은 값(순서·띄어쓰기 달라도)과 빈 칸은 세지 않는다', () => {
    const r = [rec('10101', '가', '농구부'), rec('10102', '나', ' 미술부 '), rec('10103', '다', ''), rec('10104', '라', '축구부')];
    expect(replacedClubs(r, app)).toEqual(['10101']);
  });
  it('동아리 편성을 함께 올려 칸을 모두 채울 때는 빈 칸도 앱 동아리를 잃으니 센다', () => {
    const r = [rec('10101', '가', '축구부'), rec('10103', '다', '')];
    expect(replacedClubs(r, app, true)).toEqual(['10103']);
  });
  it('학번이 같아도 이름이 다르면 다른 학생으로 본다', () => {
    expect(replacedClubs([rec('10101', '다른', '농구부')], app)).toEqual([]);
  });
  it('알림 글은 수와 짧은 학번 목록을 담고, 없으면 없다', () => {
    expect(replacedClubsText([])).toBeUndefined();
    const ids = Array.from({ length: 10 }, (_, i) => String(10101 + i));
    const t = replacedClubsText(ids)!;
    expect(t).toContain('10명');
    expect(t).toContain('10108 외');
    expect(t).not.toContain('10109');
  });
});
