// exceljs 가 쓰는 uuid 는 ESM 이라 jest 에서 못 읽는다 → 가짜로 대체
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));

import { TextDecoder as NodeTextDecoder, TextEncoder as NodeTextEncoder } from 'util';

const g0 = global as unknown as Record<string, unknown>;
if (!g0.TextEncoder) g0.TextEncoder = NodeTextEncoder;
if (!g0.TextDecoder) g0.TextDecoder = NodeTextDecoder;

/**
 * 2.3.6: '보고서 올리기'에서 아래로 채운 수식(공유 수식, 예: 글자 수 =LEN(C2))이 있는 엑셀이
 * '엑셀 내용을 읽지 못해(암호가 걸렸거나 손상)'로 나뉘지 않던 문제의 회귀 테스트.
 * 원인: 둘째 행부터의 칸은 첫 칸(D2)을 가리키는 공유 수식인데, 반별로 나누면 D2가 다른 반 파일로 가거나
 * 행 위치가 바뀌어 ExcelJS가 저장할 때 'Shared Formula master must exist' 오류를 냈다.
 */
import * as excelSplit from './excelSplit';
import { analyzeWorkbook, excelOpenProblem, loadExcelJS, plainValue, splitWorkbook } from './excelSplit';
import { IStudent, toClassCode } from './classify';
import { buildPlan, resplitExcel } from './processor';
import { loadJSZip } from './zip';

const roster: IStudent[] = [
  { grade: 1, cls: 1, num: 4, name: '윤사상' },
  { grade: 1, cls: 1, num: 5, name: '김하늘' },
  { grade: 2, cls: 3, num: 7, name: '이진' }
];
const u8ab = (u: Uint8Array): ArrayBuffer => u.buffer.slice(u.byteOffset, u.byteOffset + u.byteLength) as ArrayBuffer;
const ab = (s: string): ArrayBuffer => u8ab(new TextEncoder().encode(s));
function fileOf(name: string, data: ArrayBuffer): File {
  return { name, size: data.byteLength, arrayBuffer: async () => data } as unknown as File;
}

/** 엑셀에서 '글자 수' 열을 아래로 채운 것과 같은 파일(D2가 첫 칸, D3·D4는 D2를 가리키는 공유 수식) */
async function sharedFormulaBook(rows: [number | string, string, string][], perSheet = false): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  const fill = (ws: import('exceljs').Worksheet, list: [number | string, string, string][]): void => {
    ws.addRow(['학번', '이름', '특기사항', '글자 수', '바이트 수']);
    list.forEach((r) => ws.addRow(r));
    const last = list.length + 1;
    list.forEach((r, i) => {
      const row = i + 2;
      ws.getCell(`D${row}`).value =
        i === 0
          ? ({ formula: 'LEN(C2)', result: r[2].length, shareType: 'shared', ref: `D2:D${last}` } as unknown as import('exceljs').CellValue)
          : ({ sharedFormula: 'D2', result: r[2].length } as unknown as import('exceljs').CellValue);
      // 수식 결과만 있는 일반 수식 칸도 함께
      ws.getCell(`E${row}`).value = { formula: `LENB(C${row})*2-LEN(C${row})`, result: r[2].length * 2 };
    });
  };
  // 시트마다 한 학생: 같은 학생 행 2개(공유 수식의 첫 칸과 복제 칸이 모두 생기게)
  if (perSheet) rows.forEach((r, i) => fill(wb.addWorksheet(`학생${i + 1}`), [r, [r[0], r[1], `${r[2]}더`]]));
  else fill(wb.addWorksheet('Sheet1'), rows);
  return u8ab(new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer));
}

async function sheetXml(data: ArrayBuffer): Promise<string> {
  const JSZip = await loadJSZip();
  const z = await JSZip.loadAsync(data);
  return z.file('xl/worksheets/sheet1.xml')!.async('string');
}

describe('엑셀 공유 수식(아래로 채운 수식)', () => {
  it('F01 시험 파일이 실제로 공유 수식을 담고 있다(재현 조건 확인)', async () => {
    const data = await sharedFormulaBook([
      [10104, '윤사상', '가나다'],
      [20307, '이진', '라마바사'],
      [10105, '김하늘', '아자']
    ]);
    expect(await sheetXml(data)).toMatch(/t="shared"/);
  });

  it('F02 첫 칸(D2)과 같은 수식을 쓰는 행이 다른 반으로 나뉘어도 오류 없이 반별 파일이 된다', async () => {
    const data = await sharedFormulaBook([
      [10104, '윤사상', '가나다'],
      [20307, '이진', '라마바사'],
      [10105, '김하늘', '아자']
    ]);
    const plan = await buildPlan([fileOf('2026 특기사항.xlsx', data)], roster);
    expect(plan.warnings).toEqual([]);
    expect(plan.items.map((i) => `${i.grade}-${i.cls}:${i.reason}`).sort()).toEqual(['1-1:excel', '2-3:excel']);
  });

  it('F03 나뉜 파일의 수식 칸은 계산된 값으로 들어가고, 다시 열 수 있다', async () => {
    const data = await sharedFormulaBook([
      [10104, '윤사상', '가나다'],
      [20307, '이진', '라마바사'],
      [10105, '김하늘', '아자']
    ]);
    const an = await analyzeWorkbook('a.xlsx', data, roster);
    const out = await splitWorkbook('a.xlsx', data, an, toClassCode);
    const ExcelJS = await loadExcelJS();
    const read = async (d: ArrayBuffer): Promise<unknown[][]> => {
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.load(d);
      const ws = wb.worksheets[0];
      const rows: unknown[][] = [];
      for (let r = 2; r <= ws.rowCount; r++) rows.push([ws.getCell(`A${r}`).value, ws.getCell(`D${r}`).value, ws.getCell(`E${r}`).value]);
      return rows;
    };
    const c11 = out.find((o) => o.cls === 1)!;
    const c23 = out.find((o) => o.cls === 3)!;
    expect(await read(c11.data)).toEqual([
      [10104, 3, 6],
      [10105, 2, 4]
    ]);
    expect(await read(c23.data)).toEqual([[20307, 4, 8]]);
  });

  it('F04 첫 칸이 같은 반에 있어도 행 위치가 바뀌는 경우(중간 행이 다른 반)', async () => {
    const data = await sharedFormulaBook([
      [20307, '이진', '하'],
      [10104, '윤사상', '가나'],
      [10105, '김하늘', '다라마']
    ]);
    const plan = await buildPlan([fileOf('b.xlsx', data)], roster);
    expect(plan.warnings).toEqual([]);
    expect(plan.items).toHaveLength(2);
    const ExcelJS = await loadExcelJS();
    const c11 = plan.items.find((i) => i.cls === 1)!;
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(c11.data!);
    expect([wb.worksheets[0].getCell('D2').value, wb.worksheets[0].getCell('D3').value]).toEqual([2, 3]);
  });

  it('F05 시트마다 한 학생(시트째 복사)에도 공유 수식이 있어도 나뉜다', async () => {
    const data = await sharedFormulaBook(
      [
        [10104, '윤사상', '가나다'],
        [20307, '이진', '라마']
      ],
      true
    );
    const plan = await buildPlan([fileOf('c.xlsx', data)], roster);
    expect(plan.warnings).toEqual([]);
    expect(plan.items.map((i) => `${i.grade}-${i.cls}`).sort()).toEqual(['1-1', '2-3']);
    expect(await sheetXml(data)).toMatch(/t="shared"/);
  });

  it('F06 계산값이 없는 수식(다른 프로그램이 수식만 저장)은 비우고 몇 칸인지 알린다', async () => {
    const ExcelJS = await loadExcelJS();
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('s');
    ws.addRow(['학번', '이름', '특기사항', '글자 수']);
    ws.addRow([10104, '윤사상', '가나']);
    ws.addRow([20307, '이진', '다라마']);
    ws.getCell('D2').value = { formula: 'LEN(C2)' } as unknown as import('exceljs').CellValue;
    ws.getCell('D3').value = { formula: 'LEN(C3)' } as unknown as import('exceljs').CellValue;
    const data = u8ab(new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer));
    const plan = await buildPlan([fileOf('e.xlsx', data)], roster);
    expect(plan.items).toHaveLength(2);
    expect((plan.warnings || []).join()).toMatch(/수식 칸 2개는 빈 칸으로/);
    const c = plan.items.find((i) => i.cls === 1)!;
    const out = new ExcelJS.Workbook();
    await out.xlsx.load(c.data!);
    expect(out.worksheets[0].getCell('D2').value).toBeNull();
  });

  it('F07 plainValue: 첫 칸 없이 결과만 남은 값도 값으로, 일반 값은 그대로', () => {
    expect(plainValue({ result: 3 } as unknown as import('exceljs').CellValue)).toBe(3);
    expect(plainValue({ sharedFormula: 'D2', result: 'x' } as unknown as import('exceljs').CellValue)).toBe('x');
    expect(plainValue({ formula: 'A1', result: { error: '#DIV/0!' } } as unknown as import('exceljs').CellValue)).toEqual({ error: '#DIV/0!' });
    expect(plainValue('글')).toBe('글');
    const rich = { richText: [{ text: 'a' }] } as unknown as import('exceljs').CellValue;
    expect(plainValue(rich)).toBe(rich);
  });

  it('F08 병합된 제목 행에 \'학년\' 낱말이 있어도 그 아래 진짜 머리글을 찾는다', async () => {
    const ExcelJS = await loadExcelJS();
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('s');
    ws.getCell('A1').value = '2026학년도 2학기 세특';
    ws.mergeCells('A1:D1');
    ws.addRow(['학번', '이름', '특기사항', '글자 수']);
    ws.addRow([10104, '윤사상', '가나', 2]);
    ws.addRow([20307, '이진', '다라', 2]);
    const data = u8ab(new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer));
    const a = (await analyzeWorkbook('t.xlsx', data, roster)).sheets[0];
    expect(a.headerRow).toBe(2);
    expect(a.unassignedRows).toEqual([]);
    expect(a.hits).toHaveLength(2);
  });
});

describe('엑셀을 못 읽을 때 안내 문구', () => {
  it('E01 .xlsx인데 OLE이고 안에 EncryptedPackage가 있으면 암호 안내', () => {
    const name = Array.from('EncryptedPackage').flatMap((ch) => [ch.charCodeAt(0), 0]);
    const d = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0, 0, ...name, 0, 0]);
    expect(excelOpenProblem('a.xlsx', u8ab(d))).toMatch(/암호를 묻는/);
  });
  it('E01b .xlsx인데 OLE지만 EncryptedPackage 없음(이름만 바꾼 .xls) → 암호라고 단정하지 않음', () => {
    const d = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0, 0, 0, 0]);
    const m = excelOpenProblem('a.xlsx', u8ab(d));
    expect(m).toMatch(/예전 형식이거나/);
    expect(m).not.toMatch(/암호/);
  });
  it('E02 zip도 아닌 파일 → 엑셀 모양이 아님(암호라고 하지 않음)', () => {
    const m = excelOpenProblem('a.xlsx', ab('hello'));
    expect(m).toMatch(/엑셀 파일이 아닌 것 같아/);
    expect(m).not.toMatch(/암호/);
  });
  it('E03 zip으로 시작하지만 깨진 파일 → 다시 저장 안내(암호라고 단정하지 않음), 파일은 그대로 남는다', async () => {
    const d = u8ab(new Uint8Array([0x50, 0x4b, 0x03, 0x04, 1, 2, 3, 4, 5, 6, 7, 8, 9]));
    const plan = await buildPlan([fileOf('깨짐.xlsx', d)], roster);
    const w = (plan.warnings || []).join('\n');
    expect(w).toMatch(/다른 이름으로 저장/);
    expect(w).not.toMatch(/암호/);
    expect(plan.items).toHaveLength(1);
  });
  it('E04 .xls는 예전 형식 안내 그대로', async () => {
    const plan = await buildPlan([fileOf('명단.xls', ab('old'))], roster);
    expect((plan.warnings || []).join()).toMatch(/\.xlsx로 저장/);
  });
  it('E05 열기는 됐는데 나누다 실패하면 암호·손상이라 하지 않고, 파일은 그대로 남는다', async () => {
    const data = await sharedFormulaBook([
      [10104, '윤사상', '가나다'],
      [20307, '이진', '라마']
    ]);
    const spy = jest.spyOn(excelSplit, 'splitWorkbook').mockRejectedValueOnce(new Error('boom'));
    try {
      const plan = await buildPlan([fileOf('d.xlsx', data)], roster);
      const w = (plan.warnings || []).join('\n');
      expect(w).toMatch(/엑셀은 열었지만 반별로 나누지 못했습니다/);
      expect(w).toMatch(/여러 반 학생이 섞인 파일이면 목록에서 ✕로 빼/);
      expect(plan.excels).toEqual([]);
      expect(w).not.toMatch(/암호/);
      expect(plan.items).toHaveLength(1);
      expect(plan.items[0].reason).not.toBe('excel');
    } finally {
      spy.mockRestore();
    }
  });
});

describe('2회차 검토 반영', () => {
  const book = async (build: (ws: import('exceljs').Worksheet) => void): Promise<ArrayBuffer> => {
    const ExcelJS = await loadExcelJS();
    const wb = new ExcelJS.Workbook();
    build(wb.addWorksheet('s'));
    return u8ab(new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer));
  };
  it('R01 =IF(…,"",…)처럼 결과가 빈 글자인 수식은, 다른 수식이 계산돼 있으면 경고하지 않는다', async () => {
    const data = await book((ws) => {
      ws.addRow(['학번', '이름', '내용', '글자 수', '비고']);
      ws.addRow([10104, '윤사상', '가나']);
      ws.addRow([20307, '이진', '다라']);
      ws.getCell('D2').value = { formula: 'LEN(C2)', result: 2 } as unknown as import('exceljs').CellValue;
      ws.getCell('D3').value = { formula: 'LEN(C3)', result: 2 } as unknown as import('exceljs').CellValue;
      ws.getCell('E2').value = { formula: 'IF(D2>5,"길다","")' } as unknown as import('exceljs').CellValue;
      ws.getCell('E3').value = { formula: 'IF(D3>5,"길다","")' } as unknown as import('exceljs').CellValue;
    });
    const plan = await buildPlan([fileOf('r1.xlsx', data)], roster);
    expect(plan.items).toHaveLength(2);
    expect(plan.warnings).toEqual([]);
  });
  it('R02 병합 제목(학년 포함) + 머리글 낱말 없는 머리글 + "1학년 1반 4번 이름" 자료 칸 → 학생 행을 머리글로 잡지 않는다', async () => {
    const data = await book((ws) => {
      ws.getCell('A1').value = '2026학년도 세특';
      ws.mergeCells('A1:B1');
      ws.addRow(['학생', '내용']);
      ws.addRow(['1학년 1반 4번 윤사상', 'a']);
      ws.addRow(['2학년 3반 7번 이진', 'b']);
    });
    const a = (await analyzeWorkbook('r2.xlsx', data, roster)).sheets[0];
    expect(a.headerRow).not.toBe(3);
    expect(a.hits.map((h) => h.row).sort()).toEqual([3, 4]);
    const out = await splitWorkbook('r2.xlsx', data, a.mode === 'rows' ? { fileName: 'r2.xlsx', sheets: [a] } : { fileName: 'r2.xlsx', sheets: [] }, toClassCode);
    expect(out.map((o) => o.students.length)).toEqual([1, 1]);
  });
  it('R03 가로 병합된 머리글은 열 목록에 한 번만 나온다', async () => {
    const data = await book((ws) => {
      ws.addRow(['학번', '', '이름', '내용']);
      ws.mergeCells('A1:B1');
      ws.addRow([10104, '', '윤사상', 'a']);
      ws.addRow([20307, '', '이진', 'b']);
    });
    const a = (await analyzeWorkbook('r3.xlsx', data, roster)).sheets[0];
    expect(a.columns.map((c) => c.title)).toEqual(['학번', '이름', '내용']);
  });
  it('R04 학번 열을 다시 골라 나눠도 처음 안내(경고)가 사라지지 않는다', async () => {
    const data = await book((ws) => {
      ws.addRow(['번호표', '성명', '소감']);
      ws.addRow(['10104', '가나다', 'a']);
      ws.addRow(['x', '라마바', 'b']);
    });
    const plan = await buildPlan([fileOf('r4.xlsx', data), fileOf('빈.hwp', new ArrayBuffer(0))], roster);
    expect(plan.warnings!.length).toBe(1);
    const again = await resplitExcel(plan, plan.excels[0].key, 's', 1, roster);
    expect(again.warnings).toEqual(plan.warnings);
  });
});
