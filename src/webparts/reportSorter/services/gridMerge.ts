import type * as ExcelJSType from 'exceljs';
import { copyWholeSheet, loadWorkbook, sheetToRows } from './excelSplit';
import { IScheduleGrid, parseGrid, parseSchedule } from './schedule';

/**
 * 선생님 통합 자료에 올린 시간표 격자 넣기.
 * 지금 파일의 교사·학급 시간표 시트(앱이 읽는 첫 격자)만 올린 파일의 격자로 바꾸고,
 * '선생님'·'담당 수업'·'시정표' 같은 다른 시트는 그대로 둔다.
 * 바꾼 시트는 원래 이름과 자리를 그대로 쓴다(다른 시트의 수식이 시트 이름으로 가리켜도 이어지게).
 */

export const GRID_SHEET_NAME = { teacher: '교사 시간표', class: '학급 시간표' } as const;

export interface IGridMerge {
  buf: ArrayBuffer;
  /** 바꾼 시트 이름(지금 파일 기준, 새로 넣었으면 새 이름) */
  replaced: string[];
  /** 그대로 둔 다른 시트 이름 */
  kept: string[];
  teachers: number;
  classes: number;
}

type Kind = 'teacher' | 'class';

function firstGrids(wb: ExcelJSType.Workbook): { ws: ExcelJSType.Worksheet; grid: IScheduleGrid }[] {
  const out: { ws: ExcelJSType.Worksheet; grid: IScheduleGrid }[] = [];
  const seen: Record<string, boolean> = {};
  for (const ws of wb.worksheets) {
    const g = parseGrid(ws.name, sheetToRows(ws));
    if (!g || seen[g.kind]) continue;
    seen[g.kind] = true;
    out.push({ ws, grid: g });
  }
  return out;
}

const orderOf = (ws: ExcelJSType.Worksheet): number => (ws as unknown as { orderNo?: number }).orderNo || 0;

/**
 * current: 지금 선생님 통합 자료, upload: 올린 시간표 파일(교사·학급 격자 중 하나 이상).
 * 올린 파일에 있는 종류의 격자만 바꾼다(없는 종류는 지금 것을 그대로 둠).
 */
export async function mergeGridSheets(current: ArrayBuffer, upload: ArrayBuffer, currentName: string = '선생님 통합 자료.xlsx'): Promise<IGridMerge> {
  const up = await loadWorkbook('upload.xlsx', upload);
  const newGrids = firstGrids(up);
  if (!newGrids.length) throw new Error("올린 파일에서 교사·학급 시간표 격자를 찾지 못했습니다(첫 칸이 '교사' 또는 '학급'이고 요일·교시 줄이 있는 시트).");
  let wb: ExcelJSType.Workbook;
  try {
    wb = await loadWorkbook(currentName, current);
  } catch (e) {
    throw new Error(`${currentName}을(를) 열지 못해 시간표를 넣지 못했습니다(아무것도 바꾸지 않음). ${(e as Error).message || ''}`.trim());
  }
  const oldGrids = firstGrids(wb);
  const replaced: string[] = [];
  const kinds: Kind[] = [];
  for (const ng of newGrids) {
    const kind = ng.grid.kind;
    kinds.push(kind);
    const old = oldGrids.find((o) => o.grid.kind === kind);
    const name = old ? old.ws.name : GRID_SHEET_NAME[kind];
    const order = old ? orderOf(old.ws) : undefined;
    if (old) wb.removeWorksheet(old.ws.id);
    // 같은 이름의 다른 시트(격자가 아닌)가 있으면 그 시트를 지우지 않고 이름을 바꿔 넣는다
    let finalName = name;
    for (let n = 2; wb.worksheets.some((w) => w.name.toLowerCase() === finalName.toLowerCase()); n++) finalName = `${name} (${n})`;
    const dst = wb.addWorksheet(finalName);
    copyWholeSheet(ng.ws, dst);
    if (order !== undefined) (dst as unknown as { orderNo: number }).orderNo = order;
    replaced.push(finalName);
  }
  const kept = wb.worksheets.map((w) => w.name).filter((n) => replaced.indexOf(n) < 0);
  const buf = (await wb.xlsx.writeBuffer()) as ArrayBuffer;
  // 만든 파일을 다시 열어 앱이 읽는 격자가 올린 것과 같은지, 다른 시트가 다 있는지 본다(다르면 쓰지 않음)
  const check = await loadWorkbook(currentName, buf);
  const names = check.worksheets.map((w) => w.name);
  const lost = kept.filter((n) => names.indexOf(n) < 0);
  if (lost.length) throw new Error(`시간표를 넣은 파일에서 ${lost.map((n) => `'${n}'`).join(', ')} 시트가 빠져 바꾸지 않았습니다.`);
  const sc = parseSchedule(check.worksheets.map((w) => ({ name: w.name, rows: sheetToRows(w) })));
  const count = (k: Kind): number => {
    const g = k === 'teacher' ? sc.teacher : sc.cls;
    return g ? g.rows.length : 0;
  };
  for (const k of kinds) {
    const want = newGrids.find((g) => g.grid.kind === k)!.grid.rows.length;
    const got = count(k);
    const g = k === 'teacher' ? sc.teacher : sc.cls;
    if (got !== want || !g || replaced.indexOf(g.sheet) < 0)
      throw new Error(`시간표를 넣은 파일을 다시 읽어 보니 ${k === 'teacher' ? '교사' : '학급'} 시간표가 올린 것과 달라 바꾸지 않았습니다.`);
  }
  return { buf, replaced, kept, teachers: count('teacher'), classes: count('class') };
}
