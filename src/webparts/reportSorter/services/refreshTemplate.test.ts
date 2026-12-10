// exceljs가 쓰는 uuid(ESM)를 jest에서 대신한다
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));
import { loadExcelJS, loadWorkbook, sheetToRows } from './excelSplit';
import { parseClubUpload, parseDetailUpload } from './myClassStore';
import { CLUB_SHEET, DETAIL_SHEET } from './myClass';
import { HELP_SHEET, REFRESH_LABEL, RefreshTemplateKind, buildRefreshTemplate, buildTemplate, refreshTemplateFileName, refreshTemplateSheets } from './newYearTemplate';
import { detectKind } from './newYear';

// 1.72.1: 학생 정보·동아리 다시 올리기 탭의 빈 양식 — 받아서 채워 올리면 그대로 읽혀야 한다
async function fill(buf: ArrayBuffer, rows: (string | number)[][]): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buf);
  rows.forEach((r) => wb.worksheets[0].addRow(r));
  return (await wb.xlsx.writeBuffer()) as ArrayBuffer;
}
const KINDS: RefreshTemplateKind[] = ['detail', 'club'];

describe('다시 올리기 빈 양식', () => {
  it.each(KINDS)('%s 양식: 첫 시트 이름과 작성 방법 시트', async (k) => {
    const wb = await loadWorkbook('a.xlsx', await buildRefreshTemplate(k, 2027));
    expect(wb.worksheets[0].name).toBe(k === 'detail' ? DETAIL_SHEET : CLUB_SHEET);
    const help = wb.getWorksheet(HELP_SHEET)!;
    expect(help).toBeDefined();
    const text = sheetToRows(help).map((r) => r.join('')).join('\n');
    expect(text).toContain('2027학년도');
    expect(text).toContain('학기 중 우리 반 자료 다시 올리기');
  });

  it.each(KINDS)('%s 빈 양식 그대로 올리면 줄 0개로 읽힘(오류로 튕기지 않음)', async (k) => {
    const buf = await buildRefreshTemplate(k, 2027);
    const r = k === 'detail' ? await parseDetailUpload('a.xlsx', buf) : await parseClubUpload('a.xlsx', buf);
    expect(r.list.length).toBe(0);
  });

  it('파일 이름', () => {
    expect(refreshTemplateFileName('detail', 2027)).toBe('2027학년도 학생 정보 양식.xlsx');
    expect(refreshTemplateFileName('club', 2026)).toBe('2026학년도 동아리 편성 양식.xlsx');
    expect(REFRESH_LABEL.club).toBe('동아리 편성');
  });

  it('학생 정보 양식을 채우면 앞 0·생년월일·전화가 글자 그대로 읽힘', async () => {
    const buf = await fill(await buildRefreshTemplate('detail', 2027), [
      ['1', '2', '3', '김가나', '10203', 'a@s.kr', '2010.03.03.', '010-1234-5678', '010-9999-0000', '메모'],
      ['2', '1', '1', '이다라', '', '', '', '', '', '']
    ]);
    const r = await parseDetailUpload('a.xlsx', buf);
    expect(r.list).toHaveLength(2);
    const a = r.list.find((s) => s.name === '김가나')!;
    expect([a.grade, a.cls, a.num]).toEqual([1, 2, 3]);
    expect(a.birth).toContain('2010');
    expect(a.phone).toBe('010-1234-5678');
    expect(a.parentPhone).toBe('010-9999-0000');
    const b = r.list.find((s) => s.name === '이다라')!;
    expect([b.grade, b.cls, b.num]).toEqual([2, 1, 1]);
  });

  it('학생 정보: 학년·반·번호 없이 학번만 적어도 읽힘', async () => {
    const buf = await fill(await buildRefreshTemplate('detail', 2027), [['', '', '', '박마바', '30512', '', '', '', '', '']]);
    const r = await parseDetailUpload('a.xlsx', buf);
    expect(r.list).toHaveLength(1);
    expect([r.list[0].grade, r.list[0].cls, r.list[0].num]).toEqual([3, 5, 12]);
  });

  it('동아리 양식을 채우면 지도 교사 둘(쉼표)까지 읽힘', async () => {
    const buf = await fill(await buildRefreshTemplate('club', 2027), [
      ['10101', '김가나', '로봇반', '김영수, 이민지', 'k@s.kr, l@s.kr'],
      ['10102', '이다라', '독서반', '박선생', '']
    ]);
    const r = await parseClubUpload('a.xlsx', buf);
    expect(r.list).toHaveLength(2);
    const a = r.list.find((c) => c.club === '로봇반')!;
    expect(a.teachers.map((t) => t.name)).toEqual(['김영수', '이민지']);
  });

  it('작성 방법 시트는 새 학년도 바꾸기에서도 자료로 보지 않음', async () => {
    for (const k of KINDS) {
      const wb = await loadWorkbook('a.xlsx', await buildRefreshTemplate(k, 2027));
      expect(detectKind(sheetToRows(wb.getWorksheet(HELP_SHEET)!))).toBeUndefined();
    }
  });

  it('머리글은 시트 정의와 같고 매번 새 배열', () => {
    const a = refreshTemplateSheets('detail');
    a[0].rows[0].push('x');
    expect(refreshTemplateSheets('detail')[0].rows[0]).not.toContain('x');
  });

  it('기존 새 학년도 양식은 그대로(바꾸기 안내 문구)', async () => {
    const wb = await loadWorkbook('a.xlsx', await buildTemplate('club', 2027));
    const text = sheetToRows(wb.getWorksheet(HELP_SHEET)!).map((r) => r.join('')).join('\n');
    expect(text).toContain('새 학년도 바꾸기에 올립니다');
    expect(text).not.toContain('그 반 담임과 관리자만');
  });
});
