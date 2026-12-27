// exceljs가 쓰는 uuid(ESM)를 jest에서 대신한다
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));
import { loadExcelJS } from './excelSplit';
import { mergeGridSheets } from './gridMerge';

type Rows = (string | number)[][];

async function book(sheets: { name: string; rows: Rows; formula?: { cell: string; f: string; result: number } }[]): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  for (const s of sheets) {
    const ws = wb.addWorksheet(s.name);
    s.rows.forEach((r) => ws.addRow(r));
    if (s.formula) ws.getCell(s.formula.cell).value = { formula: s.formula.f, result: s.formula.result } as never;
  }
  return (await wb.xlsx.writeBuffer()) as ArrayBuffer;
}

async function open(buf: ArrayBuffer): Promise<import('exceljs').Workbook> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buf);
  return wb;
}

const grid = (head: string, names: string[]): Rows => [[head, '월', '월'], ['', '1교시', '2교시'], ...names.map((n) => [n, '국어', ''])];

/** 지금 선생님 통합 자료 모양 */
const current = (): Promise<ArrayBuffer> =>
  book([
    { name: '작성 방법', rows: [['안내']] },
    { name: '선생님', rows: [['이름', '이메일'], ['김옛', 'k@s']] },
    { name: '담당 수업', rows: [['학년도', 2026], ['학기', 2], [], ['학년', '블록', '이동반', '과목명', '약칭', '교사', '수강 인원', '비고', '확인', '개설강의실', '개설과목', '표시 과목']] },
    { name: '교사 시간표', rows: grid('교사', ['김옛', '이옛']) },
    { name: '학급 시간표', rows: grid('학급', ['1-1']) },
    { name: '시정표', rows: [['1교시', '08:40']] },
    { name: '교사별 수업 목록', rows: [['교사', '수업']] },
    { name: '교사별 요약', rows: [['교사', '시수']], formula: { cell: 'B2', f: "COUNTA('교사 시간표'!B3:C9)", result: 2 } }
  ]);

describe('시간표 격자 넣기(선생님 통합 자료)', () => {
  it('격자 시트만 바꾸고 다른 시트·순서·수식은 그대로 둔다', async () => {
    const up = await book([
      { name: '교사', rows: grid('교사', ['김새', '이새', '박새']) },
      { name: '학급', rows: grid('학급', ['1-1', '1-2']) }
    ]);
    const r = await mergeGridSheets(await current(), up);
    expect(r.teachers).toBe(3);
    expect(r.classes).toBe(2);
    expect(r.replaced).toEqual(['교사 시간표', '학급 시간표']);
    expect(r.kept).toEqual(['작성 방법', '선생님', '담당 수업', '시정표', '교사별 수업 목록', '교사별 요약']);
    const wb = await open(r.buf);
    expect(wb.worksheets.map((w) => w.name)).toEqual(['작성 방법', '선생님', '담당 수업', '교사 시간표', '학급 시간표', '시정표', '교사별 수업 목록', '교사별 요약']);
    expect(wb.getWorksheet('교사 시간표')!.getCell('A5').value).toBe('박새');
    expect(wb.getWorksheet('선생님')!.getCell('A2').value).toBe('김옛');
    expect(wb.getWorksheet('담당 수업')!.getCell('B1').value).toBe(2026);
    const f = wb.getWorksheet('교사별 요약')!.getCell('B2').value as { formula?: string };
    expect(f.formula).toContain('교사 시간표');
  });

  it('올린 파일에 교사 격자만 있으면 학급 시간표는 그대로 둔다', async () => {
    const up = await book([{ name: 'Sheet1', rows: grid('교사', ['김새']) }]);
    const r = await mergeGridSheets(await current(), up);
    expect(r.replaced).toEqual(['교사 시간표']);
    expect(r.classes).toBe(1);
    const wb = await open(r.buf);
    expect(wb.getWorksheet('학급 시간표')!.getCell('A3').value).toBe('1-1');
  });

  it('지금 파일에 격자 시트가 없으면 새 이름으로 넣는다', async () => {
    const cur = await book([{ name: '선생님', rows: [['이름']] }]);
    const up = await book([
      { name: '교사', rows: grid('교사', ['김새']) },
      { name: '학급', rows: grid('학급', ['1-1']) }
    ]);
    const r = await mergeGridSheets(cur, up);
    const wb = await open(r.buf);
    expect(wb.worksheets.map((w) => w.name)).toEqual(['선생님', '교사 시간표', '학급 시간표']);
  });

  it('같은 파일을 다시 올려도(재업로드) 시트가 늘지 않는다', async () => {
    const up = await book([
      { name: '교사', rows: grid('교사', ['김새']) },
      { name: '학급', rows: grid('학급', ['1-1']) }
    ]);
    const once = await mergeGridSheets(await current(), up);
    const twice = await mergeGridSheets(once.buf, up);
    const wb = await open(twice.buf);
    expect(wb.worksheets.length).toBe(8);
    expect(twice.teachers).toBe(1);
  });

  it('격자가 없는 파일을 올리면 바꾸지 않고 까닭을 알린다', async () => {
    const up = await book([{ name: '목록', rows: [['이름'], ['김새']] }]);
    await expect(mergeGridSheets(await current(), up)).rejects.toThrow('격자를 찾지 못했습니다');
  });
});

describe('숨긴 지난 학기 시간표(R5F-3)', () => {
  const hide = async (buf: ArrayBuffer, name: string): Promise<ArrayBuffer> => {
    const wb = await open(buf);
    wb.getWorksheet(name)!.state = 'hidden';
    return (await wb.xlsx.writeBuffer()) as ArrayBuffer;
  };
  it('보이는 격자를 보이는 시트에 넣고, 숨긴 시트는 그대로 두되 새 시간표보다 뒤에 둔다', async () => {
    const cur = await hide(await book([{ name: '1학기', rows: grid('교사', ['김옛']) }, { name: '안내', rows: [['안내']] }, { name: '2학기', rows: grid('교사', ['이옛']) }]), '1학기');
    const up = await hide(await book([{ name: '지난', rows: grid('교사', ['가', '나']) }, { name: '새것', rows: grid('교사', ['다', '라', '마']) }]), '지난');
    const r = await mergeGridSheets(cur, up);
    expect(r).toMatchObject({ replaced: ['2학기'], kept: ['안내', '1학기'], teachers: 3 });
    const wb = await open(r.buf);
    // 앞 시트부터 읽는 예전 버전·API도 새 시간표를 읽는다
    expect(wb.worksheets.map((w) => [w.name, w.state])).toEqual([['2학기', 'visible'], ['안내', 'visible'], ['1학기', 'hidden']]);
    expect(wb.getWorksheet('2학기')!.getCell('A3').value).toBe('다');
    expect(wb.getWorksheet('1학기')!.getCell('A3').value).toBe('김옛');
  });
});
