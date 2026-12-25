// exceljs가 쓰는 uuid(ESM)를 jest에서 대신한다
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));

import { TextDecoder as TD, TextEncoder as TE } from 'util';
import { loadExcelJS, loadWorkbook } from './excelSplit';
import { readPlainXlsx, readSheets } from './plainXlsx';
import { IClassSummary, answerCols, classWorkbook, findTable, parseResponses } from './survey';
import { loadJSZip } from './zip';

const g0 = globalThis as unknown as { TextEncoder?: unknown; TextDecoder?: unknown };
if (!g0.TextEncoder) g0.TextEncoder = TE;
if (!g0.TextDecoder) g0.TextDecoder = TD;

// 실제 팀즈 퀴즈 엑셀과 같은 열(이름·답은 지어냄)
const HEAD = ['ID', '시작 시간', '완료 시간', '전자 메일', '이름', '총 점수', '퀴즈 피드백', '가까운 별은?', '점수 - 가까운 별은?', '피드백 - 가까운 별은?', '까닭을 적어 주세요.', '점수 - 까닭을 적어 주세요.', '피드백 - 까닭을 적어 주세요.'];
const START = new Date(Date.UTC(2026, 11, 25, 15, 19, 55));
const END = new Date(Date.UTC(2026, 11, 25, 15, 20, 8));

async function base(): Promise<ArrayBuffer> {
  const wb = new (await loadExcelJS()).Workbook();
  const ws = wb.addWorksheet('Sheet1');
  const row = (id: number, mail: string, name: string, a: string, b: string): (string | number | Date)[] => [id, START, END, mail, name, 5, '', a, 5, '', b, '', ''];
  ws.addTable({ name: 'Table1', ref: 'A1', columns: HEAD.map((name) => ({ name })), rows: [row(1, '26_10101@school.kr', '강이루', '태양', '지구의 자전 & 공전'), row(2, 'test@school.kr', '최시험', '북극성', '모름')] });
  ws.getColumn(2).numFmt = 'm/d/yy h:mm:ss';
  ws.getColumn(3).numFmt = 'm/d/yy h:mm:ss';
  return (await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer;
}

async function edit(data: ArrayBuffer, fn: (path: string, xml: string) => string): Promise<ArrayBuffer> {
  const zip = await (await loadJSZip()).loadAsync(data);
  for (const p of Object.keys(zip.files)) if (!zip.files[p].dir) zip.file(p, fn(p, await zip.file(p)!.async('string')));
  return zip.generateAsync({ type: 'arraybuffer' });
}
/** 서버(Open XML SDK)가 만든 엑셀처럼 이름 앞에 x: 를 붙인다 */
const prefixed = (p: string, xml: string): string =>
  /^xl\/(?!theme|.*_rels).*\.xml$/.test(p) ? xml.replace(/<(\/?)([A-Za-z]\w*)(?=[\s/>])/g, '<$1x:$2').replace(' xmlns="', ' xmlns:x="') : xml;

describe('값만 읽는 엑셀 읽기', () => {
  it('보통 엑셀은 예전 읽기와 같은 글자로 읽는다', async () => {
    const data = await base();
    const plain = (await readPlainXlsx(data))[0];
    expect(plain.name).toBe('Sheet1');
    expect(plain.rows[0]).toEqual(HEAD);
    expect(plain.rows[1].slice(0, 9)).toEqual(['1', '2026-12-25 15:19', '2026-12-25 15:20', '26_10101@school.kr', '강이루', '5', '', '태양', '5']);
    expect((await readSheets('a.xlsx', data))[0].rows).toEqual(plain.rows);
  });

  it('이름 앞에 접두사가 붙은 엑셀: 예전 읽기는 열지 못하지만 답을 바르게 나눈다', async () => {
    const data = await edit(await base(), prefixed);
    await expect(loadWorkbook('퀴즈(1-2).xlsx', data)).rejects.toThrow();
    const table = findTable(await readSheets('퀴즈(1-2).xlsx', data))!;
    const p = parseResponses(table, [{ grade: 1, cls: 1, num: 1, name: '강이루', email: '26_10101@school.kr' }]);
    expect(p.matched).toHaveLength(1);
    expect(p.unknown.map((r) => r.who)).toEqual(['최시험 · test@school.kr']);
    expect(answerCols(table.header).map((i) => [table.header[i], p.matched[0].row[i]])).toEqual([
      ['가까운 별은?', '태양'],
      ['까닭을 적어 주세요.', '지구의 자전 & 공전']
    ]);
  });

  it('칸 주소가 없거나 안쪽 경로가 절대 경로여도 읽는다', async () => {
    const data = await edit(await base(), (p, x) =>
      p === 'xl/_rels/workbook.xml.rels' ? x.replace(/Target="(?!\/)/g, 'Target="/xl/') : /sheet1\.xml$/.test(p) ? prefixed(p, x.replace(/<c r="[A-Z]+\d+"/g, '<c').replace(/<row r="\d+"/g, '<row')) : prefixed(p, x)
    );
    const rows = (await readSheets('a.xlsx', data))[0].rows;
    expect(rows[0]).toEqual(HEAD);
    expect(rows).toHaveLength(3);
  });

  it('엑셀이 아니거나 깨진 파일은 처음 오류를 그대로 낸다', async () => {
    await expect(readSheets('a.xlsx', new TE().encode('아님').buffer as ArrayBuffer)).rejects.toThrow();
    await expect(readSheets('a.xls', await base())).resolves.toHaveLength(1);
  });

  it('담임용 엑셀: 명단 밖 이름과 긴 질문 제목이 잘리지 않게 칸을 넓히고 제목 줄을 높인다', async () => {
    const long = '낮과 밤이 생기는 까닭을 한 문장으로 적고, 그렇게 생각한 까닭도 함께 적어 주세요.';
    const sum = { grade: 1, cls: 4, total: 0, responses: [], missing: [], extra: [{ name: '최시험', row: ['최시험', '답'] }] } as unknown as IClassSummary;
    const ws = (await loadWorkbook('a.xlsx', await classWorkbook('퀴즈', ['이름', long], sum))).worksheets[0];
    expect(ws.getCell('B2').text).toBe('최시험(명단에 없음)');
    expect(ws.getColumn(2).width).toBeGreaterThanOrEqual(20);
    expect(ws.getRow(1).height).toBeGreaterThan(30);
  });
});
