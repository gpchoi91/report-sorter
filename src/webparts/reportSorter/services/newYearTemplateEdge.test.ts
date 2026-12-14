// exceljs가 쓰는 uuid(ESM)를 jest에서 대신한다
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));
import { keepSheets, loadExcelJS, loadWorkbook, sheetToRows } from './excelSplit';
import { checkClubs, checkHomerooms, checkStudents, checkSchedule, detectKind, hasErrors, readClubs, readHomerooms, readStudents, rowsForSheet, sheetRecords, studentRecords, targetHeader } from './newYear';
import { parseSchedule } from './schedule';
import { findLabelValue } from './timetable';
import { DEFAULT_HEADERS, HELP_SHEET, NyTemplateKind, TEMPLATE_KINDS, buildTemplate, defaultSemester, mergeHeader, mergeHeaderInfo, templateFileName, templateSheets } from './newYearTemplate';
import { checkCourses, isPiiHeader } from './newYear';

// 빈 양식 내려받기: 앱이 만든 양식을 선생님이 채워 다시 올리는 흐름의 오류 상황(회귀 테스트)
type Rows = { name: string; rows: string[][] }[];

async function readBack(buf: ArrayBuffer): Promise<Rows> {
  const wb = await loadWorkbook('양식.xlsx', buf);
  return wb.worksheets.map((w) => ({ name: w.name, rows: sheetToRows(w) }));
}

/** 양식을 엑셀에서 채운 것처럼: 첫 시트 끝에 줄을 붙여 다시 저장 */
async function fill(buf: ArrayBuffer, rows: (string | number)[][], sheet?: string): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buf);
  const ws = sheet ? wb.getWorksheet(sheet)! : wb.worksheets[0];
  rows.forEach((r) => ws.addRow(r));
  return (await wb.xlsx.writeBuffer()) as ArrayBuffer;
}

/** 예전 양식 열 순서(학년·반·번호·이름·계정(MS 계정)·생년월일·학생 전화·보호자 전화)로 적은 줄을 통합 자료 학생 시트 순서로 */
const S = (r: (string | number)[]): (string | number)[] => (r.length ? ['', ...r.slice(0, 5), '', '', '', ...r.slice(5)] : r);
/** 예전 이동반 편성 순서(학년·블록·이동반·과목·개설강의실·교사)를 담당 수업 순서로 */
const C = (r: (string | number)[]): (string | number)[] => [r[0], r[1], r[2], r[3], '', r[5], '', '', '', r[4], '', ''];
/** 예전 학생편성현황 순서(학년도·학기·학년·반·번호·성명·개설과목·개설강의실)를 수강 순서로 */
const E = (r: (string | number)[]): (string | number)[] => [r[0], r[1], r[2], r[3], r[4], r[5], '', r[6], r[7]];

const KINDS: NyTemplateKind[] = ['homeroom', 'student', 'course', 'enroll', 'club'];

describe('빈 양식: 앱이 종류를 바로 알아본다', () => {
  it.each(KINDS)('%s 양식은 그 종류로 알아본다', async (k) => {
    const s = await readBack(await buildTemplate(k, 2027));
    expect(detectKind(s[0].rows)).toBe(k);
  });

  it.each(TEMPLATE_KINDS)("%s 양식의 '작성 방법' 시트는 어떤 자료로도 보지 않는다", async (k) => {
    const s = await readBack(await buildTemplate(k, 2027));
    const help = s.find((x) => x.name === '작성 방법')!;
    expect(help).toBeDefined();
    expect(detectKind(help.rows)).toBeUndefined();
  });

  it('시간표 양식은 교사·학급 표로 알아본다', async () => {
    const buf = await fill(await buildTemplate('schedule', 2027), [['김가', '209 국어']], '교사 시간표');
    const s = await readBack(await fill(buf, [['1-1', '국어']], '학급 시간표'));
    const sc = parseSchedule(s);
    expect(sc.teacher!.rows.length).toBe(1);
    expect(sc.cls!.rows.length).toBe(1);
    expect(checkSchedule(s).issues.filter((i) => i.level === 'error')).toEqual([]);
  });

  it('시간표 양식은 월~금 7교시, 35칸', () => {
    const t = templateSheets('schedule', 2027)[0];
    expect(t.rows[1].filter((x) => /교시$/.test(x)).length).toBe(35);
    expect(t.rows[0].filter((x) => /^[월화수목금]$/.test(x))).toEqual(['월', '화', '수', '목', '금']);
  });

  it("시간표 양식을 올리면 '작성 방법' 시트는 빼고 시간표만 남긴다", async () => {
    const buf = await fill(await buildTemplate('schedule', 2027), [['김가', '209 국어']], '교사 시간표');
    const out = await keepSheets(buf, (n) => n === '교사 시간표' || n === '학급 시간표');
    expect((await readBack(out)).map((x) => x.name)).toEqual(['교사 시간표', '학급 시간표']);
  });
});

describe('빈 양식: 비어 있는 채로 올려도 문제를 일으키지 않는다', () => {
  it.each([
    ['homeroom', readHomerooms],
    ['student', readStudents],
    ['club', readClubs]
  ] as [NyTemplateKind, (r: string[][]) => { list: unknown[]; issues: { level: string }[] }][])('%s 빈 양식은 0줄·오류 없음', async (k, read) => {
    const s = await readBack(await buildTemplate(k, 2027));
    const r = read(s[0].rows);
    expect(r.list.length).toBe(0);
    expect(r.issues.filter((i) => i.level === 'error')).toEqual([]);
  });

  it('빈 시간표 양식은 교사 0명', async () => {
    const sc = parseSchedule(await readBack(await buildTemplate('schedule', 2027)));
    expect(sc.teacher ? sc.teacher.rows.length : 0).toBe(0);
  });
});

describe('빈 양식: 채워서 올리면 그대로 읽힌다', () => {
  it('학생 전화·계정 앞 0이 지워지지 않는다(모든 칸 글자 서식)', async () => {
    const buf = await fill(await buildTemplate('student', 2027), [S(['1', '1', '1', '가', 'a@s.kr', '20100303', '01012345678', '01098765432'])]);
    const r = readStudents((await readBack(buf))[0].rows);
    expect(r.list[0].phone).toBe('010-1234-5678');
    expect(r.list[0].parentPhone).toBe('010-9876-5432');
    expect(r.list[0].birth).toBe('2010.03.03.');
    expect(r.list[0].id).toBe('10101');
  });

  it('학생 양식의 생년월일·전화는 명단 엑셀 계정 시트에 들어가지 않는다', async () => {
    const buf = await fill(await buildTemplate('student', 2027), [S(['1', '1', '1', '가', 'a@s.kr', '20100303', '01012345678', ''])]);
    const st = readStudents((await readBack(buf))[0].rows).list;
    const r = rowsForSheet(['학년', '반', '번호', '이름', '계정'], studentRecords(st));
    expect(r.rows).toEqual([['1', '1', '1', '가', 'a@s.kr']]);
  });

  it('담임 양식을 채우면 담임·이메일이 읽힌다', async () => {
    const buf = await fill(await buildTemplate('homeroom', 2027), [['1', '1', '김가', 'k@s.kr'], ['1', '2', '미정', '']]);
    const r = readHomerooms((await readBack(buf))[0].rows);
    expect(r.list).toEqual([expect.objectContaining({ grade: 1, cls: 1, teacherName: '김가', teacherEmail: 'k@s.kr' })]);
    expect(r.issues[0].level).toBe('warn');
  });

  it('동아리 양식의 학번 앞 0·지도 교사 둘', async () => {
    const buf = await fill(await buildTemplate('club', 2027), [['10101', '가', '축구부', '김가, 이나', '']]);
    const r = readClubs((await readBack(buf))[0].rows);
    expect(r.list.length).toBe(1);
    expect(r.issues.filter((i) => i.level === 'error')).toEqual([]);
  });

  it('숫자로 입력해도(서식 무시하고 붙여넣기) 읽힌다', async () => {
    const buf = await fill(await buildTemplate('homeroom', 2027), [[1, 3, '박다', 'p@s.kr']]);
    expect(readHomerooms((await readBack(buf))[0].rows).list[0].cls).toBe(3);
  });

  it('이동반 편성 양식 맨 윗줄에서 학년도·학기를 읽는다', async () => {
    const s = await readBack(await buildTemplate('course', 2028));
    expect(findLabelValue(s[0].rows, '학년도')).toBe(2028);
    expect(findLabelValue(s[0].rows, '학기')).toBe(1);
    expect(targetHeader(s[0].rows, 'course')).toBe(1);
  });

  it('이동반 편성 양식을 채우면 명단 엑셀에 쓸 줄이 나온다', async () => {
    const buf = await fill(await buildTemplate('course', 2027), [C(['2', 'A', '국어1', '국어', '209', '김가'])]);
    const rows = (await readBack(buf))[0].rows;
    expect(sheetRecords(rows, 'course').length).toBe(1);
  });
});

describe('빈 양식: 지금 명단 엑셀 머리글 따르기', () => {
  it('지금 머리글을 받으면 그 머리글로 만든다(열이 그대로 옮겨지게)', () => {
    const h = ['학년', '블록', '이동반', '과목', '학점', '개설강의실', '교사', '비고'];
    expect(templateSheets('course', 2027, h)[0].rows[1]).toEqual(h);
  });

  it('지금 머리글의 빈 칸·같은 이름 중복은 뺀다', () => {
    expect(templateSheets('enroll', 2027, ['', '학년도', '학기', '학년', '반', '번호', '성명', '성명', '개설강의실', ''])[0].rows[0]).toEqual([
      '학년도',
      '학기',
      '학년',
      '반',
      '번호',
      '성명',
      '개설강의실'
    ]);
  });

  it('지금 머리글이 비었으면 기본 머리글', () => {
    expect(templateSheets('course', 2027, ['', ' '])[0].rows[1]).toEqual(DEFAULT_HEADERS.course);
    expect(templateSheets('course', 2027, undefined)[0].rows[1]).toEqual(DEFAULT_HEADERS.course);
  });

  it('담임·학생·동아리는 지금 머리글을 받아도 그대로 쓴다', () => {
    expect(templateSheets('homeroom', 2027, ['학년', '반', '담임', '담임 이메일', '교실'])[0].rows[0]).toContain('교실');
  });
});

describe('빈 양식: 파일·시트 이름', () => {
  it.each(TEMPLATE_KINDS)('%s 양식 파일 이름에 학년도와 종류가 들어간다', (k) => {
    const n = templateFileName(k, 2027);
    expect(n).toMatch(/^2027학년도 .+ 양식\.xlsx$/);
    expect(/[\\/:*?"<>|]/.test(n)).toBe(false);
  });

  it.each(TEMPLATE_KINDS)('%s 양식 시트 이름은 엑셀 규칙(31자, 금지 글자 없음)을 지킨다', (k) => {
    for (const s of templateSheets(k, 2027)) {
      expect(s.name.length).toBeLessThanOrEqual(31);
      expect(/[\\/?*[\]:]/.test(s.name)).toBe(false);
    }
  });

  it.each(TEMPLATE_KINDS)('%s 양식은 만들 때마다 같은 모양(머리글 줄 고정)', async (k) => {
    const s = await readBack(await buildTemplate(k, 2027));
    expect(s.length).toBe(templateSheets(k, 2027).length + 1);
  });

  it('학년도를 바꾸면 양식의 학년도도 바뀐다', async () => {
    const s = await readBack(await buildTemplate('course', 2030));
    expect(s[0].rows[0].slice(0, 4)).toEqual(['학년도', '2030', '학기', '1']);
    expect(s.find((x) => x.name === '작성 방법')!.rows[0][0]).toContain('2030학년도');
  });

  it('만든 양식이 앱의 검사를 막지 않는다(머리글만 있으면 오류 없음)', async () => {
    for (const k of KINDS) {
      const s = await readBack(await buildTemplate(k, 2027));
      if (k === 'homeroom') expect(hasErrors(readHomerooms(s[0].rows).issues)).toBe(false);
      if (k === 'student') expect(hasErrors(readStudents(s[0].rows).issues)).toBe(false);
    }
  });
});

describe('빈 양식: 채울 때 흔한 실수를 검사가 잡는다', () => {
  const st = async (rows: (string | number)[][]): Promise<ReturnType<typeof readStudents>> => readStudents((await readBack(await fill(await buildTemplate('student', 2027), rows.map(S))))[0].rows);
  const hr = async (rows: (string | number)[][]): Promise<ReturnType<typeof readHomerooms>> => readHomerooms((await readBack(await fill(await buildTemplate('homeroom', 2027), rows)))[0].rows);

  it('같은 반·번호 두 줄이면 오류', async () => {
    const r = await st([['1', '1', '1', '가', 'a@s.kr'], ['1', '1', '1', '나', 'b@s.kr']]);
    expect(hasErrors(checkStudents(r.list))).toBe(true);
  });

  it('같은 계정 두 학생이면 오류', async () => {
    const r = await st([['1', '1', '1', '가', 'a@s.kr'], ['1', '1', '2', '나', 'a@s.kr']]);
    expect(hasErrors(checkStudents(r.list))).toBe(true);
  });

  it('계정 칸에 메일이 아닌 글자면 오류', async () => {
    const r = await st([['1', '1', '1', '가', '없음']]);
    expect(hasErrors(checkStudents(r.list))).toBe(true);
  });

  it('계정을 비우면 경고만(바꾸기는 가능)', async () => {
    const r = await st([['1', '1', '1', '가', '']]);
    const is = checkStudents(r.list);
    expect(hasErrors(is)).toBe(false);
    expect(is.some((i) => i.level === 'warn')).toBe(true);
  });

  it('생년월일·전화를 비워도 된다', async () => {
    const r = await st([['1', '1', '1', '가', 'a@s.kr', '', '', '']]);
    expect(r.list.length).toBe(1);
    expect(hasErrors(r.issues)).toBe(false);
  });

  it('생년월일을 2010-03-03·2010.3.3. 으로 적어도 같은 모양으로', async () => {
    const r = await st([['1', '1', '1', '가', 'a@s.kr', '2010-03-03'], ['1', '1', '2', '나', 'b@s.kr', '2010.3.3.']]);
    expect(r.list.map((s) => s.birth)).toEqual(['2010.03.03.', '2010.03.03.']);
  });

  it('빈 줄이 사이에 끼어 있어도 읽힌다', async () => {
    const r = await st([['1', '1', '1', '가', 'a@s.kr'], [], ['1', '1', '2', '나', 'b@s.kr']]);
    expect(r.list.length).toBe(2);
  });

  it('칸 앞뒤 빈칸은 지운다', async () => {
    const r = await st([[' 1 ', '1', '1', ' 가 ', ' a@s.kr ']]);
    expect(r.list[0].name).toBe('가');
    expect(r.list[0].email).toBe('a@s.kr');
  });

  it('한 반에 담임 두 줄이면 오류', async () => {
    const r = await hr([['1', '1', '김가', 'k@s.kr'], ['1', '1', '이나', 'l@s.kr']]);
    expect(hasErrors(checkHomerooms(r.list))).toBe(true);
  });

  it('담임 이메일을 비우면 경고', async () => {
    const r = await hr([['1', '1', '김가', '']]);
    const is = checkHomerooms(r.list);
    expect(hasErrors(is)).toBe(false);
    expect(is.some((i) => i.level === 'warn')).toBe(true);
  });

  it('학생은 있는데 담임 양식에 없는 반은 경고', async () => {
    const h = await hr([['1', '1', '김가', 'k@s.kr']]);
    const s = await st([['1', '2', '1', '가', 'a@s.kr']]);
    expect(checkHomerooms(h.list, s.list).some((i) => /담임 명단에 없는 반/.test(i.text))).toBe(true);
  });

  it('동아리 양식 학번 이름이 학생 양식과 다르면 오류', async () => {
    const c = readClubs((await readBack(await fill(await buildTemplate('club', 2027), [['10101', '다른이름', '축구부', '김가', '']])))[0].rows);
    const s = await st([['1', '1', '1', '가', 'a@s.kr']]);
    expect(hasErrors(checkClubs(c.list, s.list))).toBe(true);
  });

  it('동아리 지도 교사를 비우면 경고', async () => {
    const c = readClubs((await readBack(await fill(await buildTemplate('club', 2027), [['10101', '가', '축구부', '', '']])))[0].rows);
    expect(checkClubs(c.list).some((i) => i.level === 'warn')).toBe(true);
  });

  it("'작성 방법' 시트를 지우고 올려도 된다", async () => {
    const ExcelJS = await loadExcelJS();
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(await fill(await buildTemplate('homeroom', 2027), [['1', '1', '김가', 'k@s.kr']]));
    wb.removeWorksheet(wb.getWorksheet('작성 방법')!.id);
    const s = await readBack((await wb.xlsx.writeBuffer()) as ArrayBuffer);
    expect(s.length).toBe(1);
    expect(readHomerooms(s[0].rows).list.length).toBe(1);
  });

  it('학생 양식을 담임 양식으로 잘못 알아보지 않는다(머리글에 담임 없음)', async () => {
    const s = await readBack(await buildTemplate('student', 2027));
    expect(detectKind(s[0].rows)).not.toBe('homeroom');
  });

  it('학생편성현황 양식을 채우면 학기 단위 줄이 나온다', async () => {
    const buf = await fill(await buildTemplate('enroll', 2027), [E(['2027', '1', '2', '1', '1', '가', '국어', '209']), E(['2027', '1', '2', '1', '1', '가', '수학', '210'])]);
    expect(sheetRecords((await readBack(buf))[0].rows, 'enroll').length).toBe(2);
  });

  it('시간표 양식 칸을 비워 두면 그 교시는 수업 없음', async () => {
    const buf = await fill(await buildTemplate('schedule', 2027), [['김가']], '교사 시간표');
    const sc = parseSchedule(await readBack(buf));
    expect(sc.teacher!.rows.length).toBe(1);
  });

  it('작성 방법에 개인정보 안내가 들어 있다(학생·동아리)', async () => {
    for (const k of ['student', 'club'] as NyTemplateKind[]) {
      const help = (await readBack(await buildTemplate(k, 2027))).find((x) => x.name === '작성 방법')!;
      expect(help.rows.map((r) => r[0]).join(' ')).toMatch(/개인정보|교육정보부 명단 엑셀에는 넣지 않습니다/);
    }
  });
});

describe('빈 양식 1회차 검토 반영', () => {
  it('빈 시간표 양식을 그대로 올리면 비워진다는 경고(일부러 비우는 경우가 있어 막지는 않음)', async () => {
    const r = checkSchedule(await readBack(await buildTemplate('schedule', 2027)));
    expect(hasErrors(r.issues)).toBe(false);
    expect(r.issues.some((i) => /비워집니다/.test(i.text))).toBe(true);
  });

  it('시간표 교사 시트만 채우면 학급 0줄 경고', async () => {
    const s = await readBack(await fill(await buildTemplate('schedule', 2027), [['김가', '209 국어']], '교사 시간표'));
    const r = checkSchedule(s);
    expect(hasErrors(r.issues)).toBe(false);
    expect(r.issues.some((i) => /학급/.test(i.text))).toBe(true);
  });

  it('이동반 편성만 채우고 빈 학생편성현황을 올리면 비워진다는 경고', async () => {
    const co = (await readBack(await fill(await buildTemplate('course', 2027), [C(['2', 'A', '국어1', '국어', '209', '김가'])])))[0].rows;
    const en = (await readBack(await buildTemplate('enroll', 2027)))[0].rows;
    expect(checkCourses(co, en, []).issues.some((i) => i.kind === 'enroll' && /비워집니다/.test(i.text))).toBe(true);
  });

  it('담임 양식: 지금 명단의 부담임·교실 열을 뒤에 붙인다', () => {
    expect(mergeHeader('homeroom', ['학년', '반', '담임교사', '부담임', '교실', '이메일'])).toEqual(['학년', '반', '담임교사', '부담임', '교실', '담임 이메일']);
  });

  it('학생 양식: 지금 명단의 개인정보 열은 붙이지 않는다', () => {
    const h = mergeHeader('student', ['학년', '반', '번호', '성명', '계정', '주소', '성별', '보호자 연락처']);
    expect(h).not.toContain('성별');
    expect(h).not.toContain('주소');
    expect(h).not.toContain('보호자 연락처');
    expect(h.slice(0, 5)).toEqual(['학년', '반', '번호', '성명', '계정']);
  });

  it('지금 머리글이 없으면 기본 머리글', () => {
    expect(mergeHeader('student', undefined)).toEqual(DEFAULT_HEADERS.student);
  });

  it('지금 머리글을 붙인 담임 양식도 담임 명단으로 알아본다', async () => {
    const s = await readBack(await buildTemplate('homeroom', 2027, ['학년', '반', '담임', '교실']));
    expect(detectKind(s[0].rows)).toBe('homeroom');
  });

  it('붙인 열의 값이 명단 엑셀로 그대로 옮겨진다', async () => {
    const buf = await fill(await buildTemplate('homeroom', 2027, ['학년', '반', '담임', '교실']), [['1', '1', '김가', '201', 'k@s.kr']]);
    const r = readHomerooms((await readBack(buf))[0].rows);
    const out = rowsForSheet(['학년', '반', '담임', '교실'], r.list.map((h) => ({ known: { grade: h.grade, cls: h.cls, teacher: h.teacherName }, raw: h.raw || {} })));
    expect(out.rows[0]).toEqual(['1', '1', '김가', '201']);
  });

  it.each([
    [2027, new Date(2027, 7, 20), 2],
    [2027, new Date(2027, 2, 2), 1],
    [2028, new Date(2027, 11, 10), 1],
    [2027, new Date(2027, 6, 1), 2],
    [2027, new Date(2028, 0, 15), 2]
  ])('학기 기본값(%s학년도, %s) = %s', (y, d, want) => {
    expect(defaultSemester(y as number, d as Date)).toBe(want);
  });

  it('2학기 양식은 학기 칸이 2', async () => {
    const s = await readBack(await buildTemplate('course', 2027, undefined, 2));
    expect(findLabelValue(s[0].rows, '학기')).toBe(2);
  });

  it("양식 첫 칸 메모가 '작성 방법' 시트를 알려 준다", async () => {
    const ExcelJS = await loadExcelJS();
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(await buildTemplate('student', 2027));
    expect(JSON.stringify(wb.worksheets[0].getCell(1, 1).note)).toContain(HELP_SHEET);
  });

  it.each(TEMPLATE_KINDS)('%s 작성 방법에 머리글·값 붙여넣기 안내', async (k) => {
    const help = (await readBack(await buildTemplate(k, 2027))).find((x) => x.name === HELP_SHEET)!;
    const t = help.rows.map((r) => r[0]).join(' ');
    expect(t).toMatch(/머리글/);
    expect(t).toMatch(/값으로 붙여넣기/);
  });

  it("담임 이메일 안내가 '@로 끝나는'이라고 하지 않는다", async () => {
    const help = (await readBack(await buildTemplate('homeroom', 2027))).find((x) => x.name === HELP_SHEET)!;
    expect(help.rows.map((r) => r[0]).join(' ')).not.toMatch(/@로 끝나는/);
  });

  it('시간표 안내는 8교시를 요일마다 끼워 넣으라고 한다', async () => {
    const help = (await readBack(await buildTemplate('schedule', 2027))).find((x) => x.name === HELP_SHEET)!;
    expect(help.rows.map((r) => r[0]).join(' ')).toMatch(/요일마다 7교시 열 바로 뒤/);
  });

  it('학생 양식 안내에 파일 지우기·메신저 금지가 있다', async () => {
    const help = (await readBack(await buildTemplate('student', 2027))).find((x) => x.name === HELP_SHEET)!;
    expect(help.rows.map((r) => r[0]).join(' ')).toMatch(/파일을 지우고/);
  });
});

describe('빈 양식 2회차 검토 반영', () => {
  it('학생 양식: 지금 열 순서를 따르고 없는 열만 뒤에 붙인다(복사해 붙여도 맞게)', () => {
    expect(mergeHeader('student', ['학년', '반', '번호', '이름', '계정', '학번', '비고'])).toEqual([
      '학년', '반', '번호', '이름', '계정', '센스쿨 계정', '학번', '비고', '동아리', '생년월일', '학생 전화', '보호자 전화', '지난 학번', '지난 계정'
    ]);
  });

  it('학생 양식: 지금 순서대로 채우면 학번·비고가 생년월일·전화로 읽히지 않는다', async () => {
    const h = mergeHeader('student', ['학년', '반', '번호', '이름', '계정', '학번', '비고']);
    const buf = await fill(await buildTemplate('student', 2027, h), [['1', '1', '1', '가', 'a@s.kr', '', '10101', '체육 면제']]);
    const st = readStudents((await readBack(buf))[0].rows).list[0];
    expect(st.birth || '').toBe('');
    expect(st.phone || '').toBe('');
  });

  it('담임 양식: 지금 순서(담임·부담임·교실·담임 이메일)를 그대로 쓴다', () => {
    expect(mergeHeader('homeroom', ['학년', '반', '담임', '부담임', '교실', '담임 이메일'])).toEqual(['학년', '반', '담임', '부담임', '교실', '담임 이메일']);
  });

  it.each([
    ['동아리 열이 있는 학생 시트', 'student', ['학년', '반', '번호', '이름', '계정', '동아리']],
    ['개설강의실 열이 있는 학생 시트', 'student', ['학년', '반', '번호', '이름', '계정', '개설강의실']],
    ['이름 열이 있는 담임 시트', 'homeroom', ['학년', '반', '담임', '이름', '담임 이메일']],
    ['성명 열이 있는 담임 시트', 'homeroom', ['학년', '반', '성명', '담임']]
  ] as [string, 'homeroom' | 'student', string[]][])('%s도 그 종류로 알아보는 양식이 된다', (_t, k, cur) => {
    expect(detectKind([mergeHeader(k, cur)])).toBe(k);
  });

  it.each(['학생폰', '부모폰', 'HP', '모(HP)', 'phone', 'birth', '보호자명', '보호자 이메일', '우편번호', '거주지', '성별', '알레르기', '종교', '다문화', '기초수급', '성적', '특이사항'])(
    "학생 양식에 '%s' 열은 옮기지 않는다",
    (h) => {
      expect(mergeHeader('student', ['학년', '반', '번호', '이름', '계정', h])).not.toContain(h);
    }
  );

  it('수업 양식도 지금 머리글의 개인정보 열은 뺀다', () => {
    const r = templateSheets('enroll', 2027, ['학년도', '학기', '학년', '반', '번호', '성명', '연락처', '개설강의실'])[0].rows[0];
    expect(r).not.toContain('연락처');
    expect(r).toContain('개설강의실');
  });

  it('덧붙인 열을 모두 비워 올리면 비워진다고 알린다', () => {
    const out = rowsForSheet(['학년', '반', '담임', '교실'], [{ known: { grade: 1, cls: 1, teacher: '김가' }, raw: { 교실: '' } }]);
    expect(out.blank).toEqual(['교실']);
  });
});

describe('빈 양식 3회차 검토 반영', () => {
  it('담임 이메일 칸에 전화번호(열 밀림)가 있으면 오류', () => {
    const r = readHomerooms([['학년', '반', '담임', '담임 이메일', '교실'], ['1', '1', '김가', '010-1234-5678', 'k@s.kr']]);
    expect(hasErrors(r.issues)).toBe(true);
  });

  it("담임 이메일 칸의 '-'·'없음'은 빈 칸처럼 본다", () => {
    const r = readHomerooms([['학년', '반', '담임', '담임 이메일'], ['1', '1', '김가', '-'], ['1', '2', '이나', '없음']]);
    expect(hasErrors(r.issues)).toBe(false);
  });

  it('앱이 읽은 칸이 비면 올린 칸 값(밀린 값)을 명단 엑셀에 쓰지 않는다', () => {
    const out = rowsForSheet(['학년', '반', '담임', '담임 이메일'], [{ known: { grade: 1, cls: 1, teacher: '김가', teacherEmail: '' }, raw: { 담임이메일: '010-1234-5678' } }]);
    expect(out.rows[0][3]).toBe('');
  });

  it('수업 시트(앱이 따로 읽지 않는 칸)는 올린 값을 그대로 옮긴다', () => {
    const out = rowsForSheet(['학년', '반', '번호', '성명', '개설강의실'], [{ known: {}, raw: { 학년: '2', 반: '1', 번호: '3', 성명: '가', 개설강의실: '209' } }]);
    expect(out.rows[0]).toEqual(['2', '1', '3', '가', '209']);
  });

  it.each(['HP', '모바일', 'Mobile', 'Tel', '학생폰'])("'%s' 열은 명단 엑셀에서도 개인정보로 본다", (h) => {
    expect(isPiiHeader(h)).toBe(true);
  });

  it('학생 양식에서 뺀 열을 알려 준다', () => {
    const r = mergeHeaderInfo('student', ['학년', '반', '번호', '이름', '계정', '성별', '기숙사', '비고']);
    expect(r.dropped).toEqual(['성별', '기숙사']);
    expect(r.header).toContain('비고');
  });

  it("담임 시트의 '이메일' 열은 그 자리에 '담임 이메일'로 둔다(순서 유지)", () => {
    expect(mergeHeader('homeroom', ['학년', '반', '담임', '이메일', '교실'])).toEqual(['학년', '반', '담임', '담임 이메일', '교실']);
  });

  it('담임 양식에서 뺀 연락처 열을 알려 준다', () => {
    expect(mergeHeaderInfo('homeroom', ['학년', '반', '담임', '연락처', '담임 이메일']).dropped).toEqual(['연락처']);
  });

  it("시간표 작성 방법에는 맞지 않는 '정렬' 안내가 없다", async () => {
    const help = (await readBack(await buildTemplate('schedule', 2027))).find((x) => x.name === HELP_SHEET)!;
    expect(help.rows.map((r) => r[0]).join(' ')).not.toMatch(/정렬/);
  });

  it("이동반 편성 작성 방법에 '맨 윗줄' 안내가 한 번만", async () => {
    const help = (await readBack(await buildTemplate('course', 2027))).find((x) => x.name === HELP_SHEET)!;
    expect(help.rows.map((r) => r[0]).join(' ').match(/맨 윗줄/g)!.length).toBe(1);
  });
});

describe('빈 양식 4회차 검토 반영', () => {
  it.each(['추후 안내', '미 정', 'X', 'N/A', '이메일 없음', 'kim01'])("담임 이메일 칸의 '%s'는 막지 않는다(이메일 없음으로 봄)", (v) => {
    const r = readHomerooms([['학년', '반', '담임', '담임 이메일'], ['1', '1', '김가', v]]);
    expect(hasErrors(r.issues)).toBe(false);
    expect(r.list[0].teacherEmail).toBeUndefined();
  });

  it('전화번호 모양(괄호·공백)도 열 밀림으로 막는다', () => {
    const r = readHomerooms([['학년', '반', '담임', '담임 이메일'], ['1', '1', '김가', '(02) 123 4567']]);
    expect(hasErrors(r.issues)).toBe(true);
  });

  it('학생 작성 방법에 비고·메모 민감 정보 안내가 있다', async () => {
    const help = (await readBack(await buildTemplate('student', 2027))).find((x) => x.name === HELP_SHEET)!;
    expect(help.rows.map((r) => r[0]).join(' ')).toMatch(/민감한 내용은 적지 않습니다/);
  });

  it("양식 끝에 다시 들어간 열(생년월일)은 '뺀 열'로 알리지 않는다", () => {
    const r = mergeHeaderInfo('student', ['학년', '반', '번호', '이름', '계정', '생년월일']);
    expect(r.dropped).toEqual([]);
    expect(r.header).toContain('생년월일');
  });
});
