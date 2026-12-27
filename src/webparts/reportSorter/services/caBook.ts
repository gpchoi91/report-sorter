import type * as ExcelJSType from 'exceljs';
import { ICaDraft, ICaNumbered, SIDES, SIDE_NAME, classesOf, numbered, scoreOf } from './classAssign';
import { loadExcelJS } from './excelSplit';
import { toArrayBuffer } from './graph';

/**
 * 반 배정 엑셀: 전체 한 장('학생')과 반마다 한 장.
 * '학생' 시트는 관리의 '새 학년도 바꾸기'가 그대로 읽는 모양(구학번, 이름, 학년, 반, 번호)이다. 반마다 한 장인 시트는 거기서 학생 명단으로 읽히지 않게 머리글을 다르게 둔다.
 * 떼기, 함께 두기, 따로 챙길 학생 표시는 어떤 경우에도 넣지 않는다.
 */
const LINE = { style: 'thin' as const, color: { argb: 'FFD4D8E5' } };
const EDGE: Partial<ExcelJSType.Borders> = { top: LINE, left: LINE, bottom: LINE, right: LINE };
const MID: Partial<ExcelJSType.Alignment> = { horizontal: 'center', vertical: 'middle' };

export interface ICaBookOpts {
  /** 성적도 넣기(처음에는 꺼짐) */
  scores?: boolean;
}
type Cell = string | number;
const paint = (s: ExcelJSType.Worksheet, head: number, widths: number[]): void => {
  widths.forEach((w, i) => (s.getColumn(i + 1).width = w));
  s.eachRow((r, i) => {
    if (i < head) return;
    r.eachCell({ includeEmpty: true }, (c) => {
      c.border = EDGE;
      c.alignment = MID;
      if (i === head) {
        c.font = { bold: true };
        c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEEF0FC' } };
      }
    });
  });
};

/** 한 학년이나, 확정한 여러 학년을 한 엑셀로(학년이 다르면 '학생' 시트에 이어 붙임) */
export async function buildCaBook(l: ICaDraft[], opts: ICaBookOpts = {}): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  const all = l
    .slice()
    .sort((a, b) => a.grade - b.grade)
    .map((d) => ({ d, rows: numbered(d, d.at || {}) }));
  const exam = all.some((x) => x.d.grade === 1);
  const scored = !!opts.scores && all.some((x) => !!x.d.col);
  const score = (d: ICaDraft, x: ICaNumbered): Cell => {
    const v = scoreOf(d, x.s);
    return v === undefined ? '' : v;
  };
  const s = wb.addWorksheet('학생', { views: [{ state: 'frozen', ySplit: 1 }] });
  s.addRow((['구학번', '이름', '신학번', '학년', '반', '번호'] as Cell[]).concat(exam ? ['수험 번호'] : [], scored ? ['점수'] : []));
  all.forEach(({ d, rows }) =>
    rows.forEach((x) => s.addRow(([x.s.id || '', x.s.name, x.id, d.grade, x.c, x.num] as Cell[]).concat(exam ? [d.grade === 1 ? x.s.exam || '' : ''] : [], scored ? [score(d, x)] : [])))
  );
  // 학번과 수험 번호는 글자로(0147의 0이 사라지지 않게)
  [1, 3].concat(exam ? [7] : []).forEach((c) => (s.getColumn(c).numFmt = '@'));
  paint(s, 1, [10, 12, 10, 7, 7, 7].concat(exam ? [12] : [], scored ? [9] : []));
  s.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: 6 } };
  all.forEach(({ d, rows }) =>
    SIDES.forEach((side) =>
      classesOf(d, side).forEach((c) => {
        const mine = rows.filter((x) => x.c === c && x.s.side === side);
        if (!mine.length) return;
        const w = wb.addWorksheet(all.length > 1 ? `${d.grade}-${c}반` : `${c}반`, { views: [{ state: 'frozen', ySplit: 2 }], pageSetup: { paperSize: 9, fitToPage: true, fitToWidth: 1, fitToHeight: 1 } });
        const head = ['새 번호', '성명', '신학번', d.grade === 1 ? '수험 번호' : '구학번'].concat(scored ? ['점수'] : []);
        w.addRow([`${d.year}학년도 ${d.grade}학년 ${c}반 (${SIDE_NAME[side]}, ${mine.length}명)`]);
        w.addRow(head);
        mine.forEach((x) => w.addRow(([x.num, x.s.name, x.id, (d.grade === 1 ? x.s.exam : x.s.id) || ''] as Cell[]).concat(scored ? [score(d, x)] : [])));
        w.getColumn(3).numFmt = '@';
        w.getColumn(4).numFmt = '@';
        paint(w, 2, [9, 14, 12, 12].concat(scored ? [9] : []));
        w.mergeCells(1, 1, 1, head.length);
        w.getRow(1).getCell(1).font = { bold: true, size: 14 };
      })
    )
  );
  return toArrayBuffer((await wb.xlsx.writeBuffer()) as ArrayBuffer);
}
export const bookName = (l: ICaDraft[]): string => (l.length === 1 ? `${l[0].year}학년도 ${l[0].grade}학년 새 반 명단.xlsx` : `${l[0].year}학년도 ${l.map((d) => d.grade).sort().join('·')}학년 새 반 명단.xlsx`);
