// exceljs가 쓰는 uuid(ESM)를 jest에서 대신한다
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));
import { loadExcelJS, loadWorkbook, sheetToRows } from './excelSplit';
import { CLUB_LIST_SHEET, CLUB_MEMBER_SHEET, DETAIL_SHEET } from './myClass';
import { HELP_SHEET, MID_SHEETS, buildMidYearTemplate, buildTemplate, midYearTemplateFileName, midYearTemplateSheets } from './newYearTemplate';
import { detectKind } from './newYear';
import { ENROLL_SHEET, readMidUpload } from './midYear';

// 1.77.0: 학기 중 다시 올리기 양식(학생·수강·동아리 한 파일) — 받아서 채워 올리면 그대로 읽혀야 한다
async function fill(buf: ArrayBuffer, rows: { [sheet: string]: (string | number)[][] }): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buf);
  Object.keys(rows).forEach((s) => rows[s].forEach((r) => wb.getWorksheet(s)!.addRow(r)));
  return (await wb.xlsx.writeBuffer()) as ArrayBuffer;
}
const NEIS = ['학년도', '학기', '계열/학년/학과', '반', '번호', '성명', '개설과목(학점)', '개설강의실', '주민번호'];

describe('학기 중 다시 올리기 양식', () => {
  it('시트 이름 네 개(학생·수강·학생 동아리·동아리 목록)와 작성 방법 시트, 새 이름 안내', async () => {
    const wb = await loadWorkbook('a.xlsx', await buildMidYearTemplate(2027));
    expect(wb.worksheets.map((w) => w.name).slice(0, 4)).toEqual([DETAIL_SHEET, ENROLL_SHEET, CLUB_MEMBER_SHEET, CLUB_LIST_SHEET]);
    const text = sheetToRows(wb.getWorksheet(HELP_SHEET)!).map((r) => r.join('')).join('\n');
    expect(text).toContain('2027학년도');
    expect(text).toContain('학기 중 다시 올리기');
    expect(text).toContain('빠지지 않습니다');
    expect(text).not.toContain('학기 중 우리 반 자료 다시 올리기');
  });

  it('파일 이름', () => {
    expect(midYearTemplateFileName(2027)).toBe('2027학년도 학기 중 다시 올리기 양식.xlsx');
    expect(MID_SHEETS.enroll).toBe(ENROLL_SHEET);
  });

  it('빈 양식 그대로 올리면 아무 줄도 없음(오류로 튕기지 않음)', async () => {
    const r = await readMidUpload([{ name: 'a.xlsx', buf: await buildMidYearTemplate(2027) }]);
    expect(r.details).toHaveLength(0);
    expect(r.clubs).toHaveLength(0);
    expect(r.clubList).toHaveLength(0);
    expect(r.enroll).toBeUndefined();
  });

  it('지금 학생편성현황 머리글을 따르고 개인정보 열은 뺌', () => {
    const s = midYearTemplateSheets(NEIS);
    expect(s[1].rows[0]).toEqual(NEIS.slice(0, 8));
  });

  it('지금 머리글이 수강 모양이 아니면 기본 머리글', () => {
    expect(midYearTemplateSheets(['아무', '열'])[1].rows[0]).toContain('개설강의실');
    expect(midYearTemplateSheets(undefined)[1].rows[0]).toContain('개설강의실');
  });

  it('머리글은 매번 새 배열', () => {
    const a = midYearTemplateSheets();
    a[0].rows[0].push('x');
    expect(midYearTemplateSheets()[0].rows[0]).not.toContain('x');
  });

  it('네 시트를 채우면 모두 읽힘(앞 0·생년월일·전화·동아리 목록의 담당 교사 둘·수업 위치)', async () => {
    const buf = await fill(await buildMidYearTemplate(2027, NEIS), {
      [DETAIL_SHEET]: [['2', '3', '31', '전입생', '20331', 'n@s.kr', '2010.03.03.', '010-1234-5678', '010-9999-0000', '']],
      [ENROLL_SHEET]: [
        ['2027', '1', '2', '3', '31', '전입생', '물리학Ⅰ(4)', 'A1'],
        ['2027', '1', '2', '3', '31', '전입생', '화학Ⅰ(4)', 'B2']
      ],
      [CLUB_MEMBER_SHEET]: [['20331', '전입생', '로봇반']],
      [CLUB_LIST_SHEET]: [['로봇반', '김영수, 이민지', 'k@s.kr, l@s.kr', '과학실']]
    });
    const r = await readMidUpload([{ name: 'a.xlsx', buf }]);
    expect(r.details).toHaveLength(1);
    expect(r.details[0].phone).toBe('010-1234-5678');
    expect(r.details[0].birth).toContain('2010');
    expect(r.enroll).toBeDefined();
    expect(r.used.join(' ')).toContain('수강 1명');
    expect(r.clubs.map((c) => `${c.id}:${c.club}`)).toEqual(['20331:로봇반']);
    expect(r.clubList).toHaveLength(1);
    expect(r.clubList[0].teachers.map((t) => t.name)).toEqual(['김영수', '이민지']);
    expect(r.clubList[0].place).toBe('과학실');
  });

  it('작성 방법 시트는 자료로 보지 않음', async () => {
    const wb = await loadWorkbook('a.xlsx', await buildMidYearTemplate(2027));
    expect(detectKind(sheetToRows(wb.getWorksheet(HELP_SHEET)!))).toBeUndefined();
  });

  it('기존 새 학년도 양식은 그대로(바꾸기 안내 문구)', async () => {
    const wb = await loadWorkbook('a.xlsx', await buildTemplate('club', 2027));
    const text = sheetToRows(wb.getWorksheet(HELP_SHEET)!).map((r) => r.join('')).join('\n');
    expect(text).toContain('새 학년도 바꾸기에 올립니다');
    expect(text).not.toContain('그 반 담임과 관리자만');
  });
});
