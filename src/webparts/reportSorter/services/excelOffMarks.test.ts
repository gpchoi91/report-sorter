// exceljs가 쓰는 uuid(ESM)를 jest에서 대신한다
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));

import { TextDecoder as NodeTextDecoder, TextEncoder as NodeTextEncoder } from 'util';

const g0 = global as unknown as Record<string, unknown>;
if (!g0.TextEncoder) g0.TextEncoder = NodeTextEncoder;
if (!g0.TextDecoder) g0.TextDecoder = NodeTextDecoder;

/**
 * 2026-12-22: 글꼴에 <strike val="0"/>(취소선 끔)이라고 적힌 엑셀을 '보고서 올리기'로 나누면
 * 반별 파일의 모든 글자에 취소선·굵게·기울임이 생기던 문제의 회귀 테스트(학생·글은 모두 가상).
 */
import { cellText, dropOffMarks, loadExcelJS, loadWorkbook, withoutOffMarks } from './excelSplit';
import { IStudent } from './classify';
import { mergeGridSheets } from './gridMerge';
import { buildPlan } from './processor';
import { loadJSZip } from './zip';

type Font = Partial<import('exceljs').Font>;

const roster: IStudent[] = [
  { grade: 1, cls: 1, num: 4, name: '윤사상' },
  { grade: 1, cls: 1, num: 5, name: '김하늘' },
  { grade: 2, cls: 3, num: 7, name: '이진' }
];
const u8ab = (u: Uint8Array): ArrayBuffer => u.buffer.slice(u.byteOffset, u.byteOffset + u.byteLength) as ArrayBuffer;
const fileOf = (name: string, data: ArrayBuffer): File => ({ name, size: data.byteLength, arrayBuffer: async () => data }) as unknown as File;

async function save(wb: import('exceljs').Workbook): Promise<ArrayBuffer> {
  return u8ab(new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer));
}

/** 글꼴·칸 안 글자 서식마다 켜지 않은 굵게·기울임·취소선을 '끔'(val="0")으로 적어 넣는다 */
async function writeOffMarks(data: ArrayBuffer): Promise<ArrayBuffer> {
  const JSZip = await loadJSZip();
  const zip = await JSZip.loadAsync(data);
  const add = (body: string): string => ['b', 'i', 'strike'].filter((t) => !new RegExp(`<${t}\\s*/>`).test(body)).map((t) => `<${t} val="0"/>`).join('') + body;
  const edit = async (path: string, tag: string): Promise<void> => {
    const f = zip.file(path);
    if (!f) return;
    const xml = await f.async('string');
    zip.file(path, xml.replace(new RegExp(`<${tag}>([\\s\\S]*?)</${tag}>`, 'g'), (_m, body: string) => `<${tag}>${add(body)}</${tag}>`));
  };
  await edit('xl/styles.xml', 'font');
  await edit('xl/sharedStrings.xml', 'rPr');
  return zip.generateAsync({ type: 'arraybuffer' });
}

const plainFont: Font = { name: 'Calibri', size: 11, color: { argb: 'FF000000' } };

async function reportBook(): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Sheet1');
  ws.addRow(['학번', '이름', '제목', '글내용']);
  ws.addRow([10104, '윤사상', '가상 제목 1', '가상 글 1']);
  ws.addRow([10105, '김하늘', '가상 제목 2', '가상 글 2']);
  ws.addRow([20307, '이진', '가상 제목 3', '가상 글 3']);
  ws.eachRow((r) => r.eachCell((c) => (c.font = { ...plainFont })));
  // 선생님이 일부러 넣은 서식
  ws.getCell('C2').font = { ...plainFont, strike: true };
  ws.getCell('C3').font = { ...plainFont, bold: true };
  ws.getCell('D3').font = { ...plainFont, italic: true };
  ws.getCell('D2').value = { richText: [{ font: { ...plainFont }, text: '남길 글 ' }, { font: { ...plainFont, strike: true }, text: '지운 글' }] };
  return writeOffMarks(await save(wb));
}

const marks = (f: Font | undefined): string => [f?.bold ? '굵게' : '', f?.italic ? '기울임' : '', f?.strike ? '취소선' : ''].filter((x) => x).join('+');

describe("엑셀 글꼴의 '끔' 표시(val=0)", () => {
  it('시험 파일이 문제를 그대로 일으킨다: ExcelJS로 바로 읽으면 모든 칸이 굵게+기울임+취소선', async () => {
    const ExcelJS = await loadExcelJS();
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(await reportBook());
    expect(marks(wb.worksheets[0].getCell('A2').font)).toBe('굵게+기울임+취소선');
  });

  it('반별로 나눈 파일에 없던 취소선·굵게·기울임이 생기지 않고, 원래 있던 서식과 글은 남는다', async () => {
    const plan = await buildPlan([fileOf('가상 활동 보고서.xlsx', await reportBook())], roster);
    expect(plan.items.map((i) => `${i.grade}-${i.cls}`)).toEqual(['1-1', '2-3']);
    const ExcelJS = await loadExcelJS();
    const open = async (data: ArrayBuffer): Promise<import('exceljs').Worksheet> => {
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.load(data);
      return wb.worksheets[0];
    };
    const a = await open(plan.items[0].data);
    const found: Record<string, string> = {};
    a.eachRow((r) => r.eachCell((c) => marks(c.font) && (found[c.address] = marks(c.font))));
    expect(found).toEqual({ C2: '취소선', C3: '굵게', D3: '기울임' });
    const rich = (a.getCell('D2').value as unknown as { richText: { font?: Font; text: string }[] }).richText;
    expect(rich.map((t) => [t.text, marks(t.font)])).toEqual([['남길 글 ', ''], ['지운 글', '취소선']]);
    expect(cellText(a.getCell('D3').value)).toBe('가상 글 2');
    const b = await open(plan.items[1].data);
    b.eachRow((r) => r.eachCell((c) => expect(marks(c.font)).toBe('')));
    expect(cellText(b.getCell('D2').value)).toBe('가상 글 3');
  });

  it('시간표 넣기(같은 읽기 길)에서도 생기지 않는다', async () => {
    const ExcelJS = await loadExcelJS();
    const grid = async (name: string): Promise<ArrayBuffer> => {
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('교사 시간표');
      [['교사', '월', '월'], ['', '1교시', '2교시'], [name, '국어', '']].forEach((r) => ws.addRow(r));
      ws.eachRow((r) => r.eachCell((c) => (c.font = { ...plainFont })));
      ws.getCell('B3').font = { ...plainFont, bold: true };
      return writeOffMarks(await save(wb));
    };
    const r = await mergeGridSheets(await grid('김옛'), await grid('김새'));
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(r.buf);
    const ws = wb.getWorksheet('교사 시간표')!;
    expect(ws.getCell('A3').value).toBe('김새');
    expect(marks(ws.getCell('A3').font)).toBe('');
    expect(marks(ws.getCell('B3').font)).toBe('굵게');
  });

  it('필요한 시트만 읽을 때(keep)도 같다', async () => {
    const wb = await loadWorkbook('a.xlsx', await reportBook(), (n) => n === 'Sheet1');
    expect(marks(wb.worksheets[0].getCell('A2').font)).toBe('');
    expect(marks(wb.worksheets[0].getCell('C2').font)).toBe('취소선');
  });

  it("'끔' 표시만 빼고 켬 표시와 다른 글은 그대로 둔다", () => {
    expect(withoutOffMarks('<font><b val="0"/><i val=\'false\' /><strike val="0"></strike><sz val="10"/></font>')).toBe('<font><sz val="10"/></font>');
    const on = '<font><b/><i val="1"/><strike val="true"/><u val="none"/><sz val="11"/></font><t>&lt;b val="0"/&gt;</t>';
    expect(withoutOffMarks(on)).toBe(on);
  });

  it("'끔' 표시가 없거나 zip이 아닌 파일은 받은 그대로 돌려준다", async () => {
    const ExcelJS = await loadExcelJS();
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet('Sheet1').addRow(['학번']);
    const plain = await save(wb);
    expect(await dropOffMarks(plain)).toBe(plain);
    const junk = u8ab(new TextEncoder().encode('엑셀이 아님'));
    expect(await dropOffMarks(junk)).toBe(junk);
  });
});
