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
import { analyzeWorkbook, excelOpenProblem, loadExcelJS, splitWorkbook } from './excelSplit';
import { IStudent, toClassCode } from './classify';
import { buildPlan } from './processor';
import { loadJSZip } from './zip';

const roster: IStudent[] = [
  { grade: 1, cls: 1, num: 4, name: '윤승민' },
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
  if (perSheet) rows.forEach((r, i) => fill(wb.addWorksheet(`학생${i + 1}`), [r]));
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
      [10104, '윤승민', '가나다'],
      [20307, '이진', '라마바사'],
      [10105, '김하늘', '아자']
    ]);
    expect(await sheetXml(data)).toMatch(/t="shared"/);
  });

  it('F02 첫 칸(D2)과 같은 수식을 쓰는 행이 다른 반으로 나뉘어도 오류 없이 반별 파일이 된다', async () => {
    const data = await sharedFormulaBook([
      [10104, '윤승민', '가나다'],
      [20307, '이진', '라마바사'],
      [10105, '김하늘', '아자']
    ]);
    const plan = await buildPlan([fileOf('2026 특기사항.xlsx', data)], roster);
    expect(plan.warnings).toEqual([]);
    expect(plan.items.map((i) => `${i.grade}-${i.cls}:${i.reason}`).sort()).toEqual(['1-1:excel', '2-3:excel']);
  });

  it('F03 나뉜 파일의 수식 칸은 계산된 값으로 들어가고, 다시 열 수 있다', async () => {
    const data = await sharedFormulaBook([
      [10104, '윤승민', '가나다'],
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
      [10104, '윤승민', '가나'],
      [10105, '김하늘', '다라마']
    ]);
    const plan = await buildPlan([fileOf('b.xlsx', data)], roster);
    expect(plan.warnings).toEqual([]);
    expect(plan.items).toHaveLength(2);
  });

  it('F05 시트마다 한 학생(시트째 복사)에도 공유 수식이 있어도 나뉜다', async () => {
    const data = await sharedFormulaBook(
      [
        [10104, '윤승민', '가나다'],
        [20307, '이진', '라마']
      ],
      true
    );
    const plan = await buildPlan([fileOf('c.xlsx', data)], roster);
    expect(plan.warnings).toEqual([]);
    expect(plan.items.map((i) => `${i.grade}-${i.cls}`).sort()).toEqual(['1-1', '2-3']);
  });
});

describe('엑셀을 못 읽을 때 안내 문구', () => {
  it('E01 .xlsx인데 OLE로 시작(엑셀 암호 파일 모양) → 암호 안내', () => {
    const d = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
    expect(excelOpenProblem('a.xlsx', u8ab(d))).toMatch(/암호/);
  });
  it('E02 zip도 아닌 파일 → 엑셀 모양이 아님(암호라고 하지 않음)', () => {
    const m = excelOpenProblem('a.xlsx', ab('hello'));
    expect(m).toMatch(/엑셀 파일 모양이 아니/);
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
      [10104, '윤승민', '가나다'],
      [20307, '이진', '라마']
    ]);
    const spy = jest.spyOn(excelSplit, 'splitWorkbook').mockRejectedValueOnce(new Error('boom'));
    try {
      const plan = await buildPlan([fileOf('d.xlsx', data)], roster);
      const w = (plan.warnings || []).join('\n');
      expect(w).toMatch(/엑셀은 열었지만 반별 파일로 나누다가/);
      expect(w).not.toMatch(/암호/);
      expect(plan.items).toHaveLength(1);
      expect(plan.items[0].reason).not.toBe('excel');
    } finally {
      spy.mockRestore();
    }
  });
});
