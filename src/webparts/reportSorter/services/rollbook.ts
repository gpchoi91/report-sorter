import type * as ExcelJSType from 'exceljs';
import { toArrayBuffer } from './graph';

/** 명렬표 한 줄 */
export interface IRollRow {
  id: string;
  name: string;
  /** MS 계정 */
  email?: string;
  /** 센스쿨 계정 아이디(없으면 비움) */
  senAccount?: string;
}

let excelPromise: Promise<typeof ExcelJSType> | undefined;
function loadExcelJS(): Promise<typeof ExcelJSType> {
  if (!excelPromise) {
    excelPromise = import(/* webpackChunkName: 'exceljs' */ 'exceljs').then(
      (m) => ((m as unknown as { default?: typeof ExcelJSType }).default || m) as typeof ExcelJSType
    );
  }
  return excelPromise;
}

/** 학번 10415 → 반 4, 번호 15 */
function clsNum(id: string): { cls: string; num: string } {
  const m = /^(\d)(\d{2})(\d{2})$/.exec(id);
  return m ? { cls: String(Number(m[2])), num: String(Number(m[3])) } : { cls: '', num: '' };
}

/**
 * 명렬표·체크표 엑셀: '명렬표' 시트(순번·반(학년이 섞이면 학년-반)·번호·이름 + 빈 체크 칸 + 비고, A4 한 장 너비로 인쇄)와 '계정' 시트(학번·이름·MS 계정, 센스쿨 계정이 있으면 그 열도).
 * checkCols = 빈 체크 칸 수(수행평가·제출 확인용)
 */
export async function buildRollbook(title: string, rows: IRollRow[], checkCols: number = 10): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('명렬표', {
    pageSetup: { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0, margins: { left: 0.4, right: 0.4, top: 0.5, bottom: 0.5, header: 0.2, footer: 0.2 } }
  });
  const head = ['순번', '반', '번호', '이름', ...Array.from({ length: checkCols }, () => ''), '비고'];
  const last = head.length;
  ws.mergeCells(1, 1, 1, last);
  const t = ws.getCell(1, 1);
  t.value = title;
  t.font = { bold: true, size: 14 };
  t.alignment = { horizontal: 'center', vertical: 'middle' };
  ws.getRow(1).height = 26;
  ws.getRow(2).values = head;
  const thin: ExcelJSType.Border = { style: 'thin', color: { argb: 'FF999999' } };
  const box: Partial<ExcelJSType.Borders> = { top: thin, left: thin, bottom: thin, right: thin };
  ws.getRow(2).eachCell({ includeEmpty: true }, (c) => {
    c.font = { bold: true };
    c.alignment = { horizontal: 'center', vertical: 'middle' };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEFEFF7' } };
    c.border = box;
  });
  // 동아리처럼 학년이 섞인 명단이면 반 칸을 '학년-반'으로(반만 적으면 1학년 2반과 2학년 2반이 같아 보임)
  const mixed = rows.some((r) => clsNum(r.id).cls && r.id.charAt(0) !== rows[0].id.charAt(0));
  rows.forEach((r, i) => {
    const { cls, num } = clsNum(r.id);
    const row = ws.getRow(i + 3);
    row.values = [i + 1, cls ? (mixed ? `${r.id.charAt(0)}-${cls}` : Number(cls)) : '', num ? Number(num) : '', r.name, ...Array.from({ length: checkCols }, () => ''), ''];
    row.height = 20;
    for (let c = 1; c <= last; c++) {
      const cell = row.getCell(c);
      cell.border = box;
      cell.alignment = { horizontal: c === 4 || c === last ? 'left' : 'center', vertical: 'middle' };
    }
  });
  ws.getColumn(1).width = 6;
  ws.getColumn(2).width = 5;
  ws.getColumn(3).width = 6;
  ws.getColumn(4).width = 12;
  for (let c = 5; c < last; c++) ws.getColumn(c).width = 5.5;
  ws.getColumn(last).width = 14;
  ws.views = [{ state: 'frozen', ySplit: 2 }];
  ws.pageSetup.printTitlesRow = '2:2';

  const sen = rows.some((r) => !!r.senAccount);
  const acc = wb.addWorksheet('계정');
  acc.addTable({
    name: 'StudentAccounts',
    ref: 'A1',
    headerRow: true,
    style: { theme: 'TableStyleLight9', showRowStripes: true },
    // 센스쿨 계정은 한 학생이라도 있을 때만 열을 둔다(받기 전이면 열 없음)
    columns: [{ name: '학번' }, { name: '이름' }, { name: 'MS 계정' }, ...(sen ? [{ name: '센스쿨 계정' }] : [])],
    rows: rows.map((r) => [r.id, r.name, r.email || '', ...(sen ? [r.senAccount || ''] : [])])
  });
  acc.getColumn(1).width = 10;
  acc.getColumn(2).width = 12;
  acc.getColumn(3).width = 34;
  if (sen) acc.getColumn(4).width = 20;
  wb.title = title;
  return toArrayBuffer((await wb.xlsx.writeBuffer()) as unknown as ArrayBufferView);
}
