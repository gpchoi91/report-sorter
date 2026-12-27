import type * as ExcelJSType from 'exceljs';
import { copyWholeSheet, isHiddenSheet, loadWorkbook, sheetToRows, visibleFirst } from './excelSplit';
import { IScheduleGrid, parseGrid, parseSchedule } from './schedule';
import { friendlyError } from './graph';

/**
 * 선생님 통합 자료에 올린 시간표 격자 넣기.
 * 지금 파일의 교사·학급 시간표 시트(앱이 읽는 첫 격자)만 올린 파일의 격자로 바꾸고,
 * '선생님'·'담당 수업'·'시정표' 같은 다른 시트는 그대로 둔다.
 * 바꾼 시트는 원래 이름과 자리를 그대로 쓴다(다른 시트의 수식이 시트 이름으로 가리켜도 이어지게).
 * '교사별 수업 목록'·'교사별 요약' 같은 참고용 시트는 저절로 새로 고쳐지지 않는다(수식은 엑셀에서 열 때 다시 계산).
 */

/** 시간표를 바꾼 뒤 알릴 말: 참고용 시트는 저절로 새로 고쳐지지 않음 */
export const GRID_REFERENCE_NOTE = "'교사별 수업 목록'·'교사별 요약'은 참고용 시트라 저절로 새로 고쳐지지 않습니다(수식은 엑셀에서 열 때 다시 계산됩니다). 필요하면 엑셀에서 직접 고쳐 주세요.";

export const GRID_SHEET_NAME = { teacher: '교사 시간표', class: '학급 시간표' } as const;

export interface IGridMerge {
  buf: ArrayBuffer;
  /** 바꾼 시트 이름(지금 파일 기준, 새로 넣었으면 새 이름) */
  replaced: string[];
  /** 그대로 둔 다른 시트 이름 */
  kept: string[];
  /** 바꾼 격자 종류(올린 파일에 있던 것만. 없는 종류는 지금 시트 그대로) */
  kinds: Kind[];
  teachers: number;
  classes: number;
}

export type Kind = 'teacher' | 'class';

/** 앱이 읽는 격자(종류마다 하나): 보이는 시트 먼저, 없으면 숨긴 시트(parseSchedule과 같은 규칙, R5F-3) */
function firstGrids(wb: ExcelJSType.Workbook): { ws: ExcelJSType.Worksheet; grid: IScheduleGrid }[] {
  const out: { ws: ExcelJSType.Worksheet; grid: IScheduleGrid }[] = [];
  const seen: Record<string, boolean> = {};
  for (const ws of visibleFirst(wb.worksheets)) {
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
    throw new Error(`${currentName}을(를) 열지 못해 시간표를 넣지 못했습니다(아무것도 바꾸지 않음). ${friendlyError(e)}`.trim());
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
    // 조건부 서식(빈 교시 색칠 등)도 올린 시트 그대로 옮긴다
    const cf = (ng.ws as unknown as { conditionalFormattings?: unknown[] }).conditionalFormattings;
    if (cf && cf.length) (dst as unknown as { conditionalFormattings: unknown[] }).conditionalFormattings = JSON.parse(JSON.stringify(cf));
    if (order !== undefined) {
      (dst as unknown as { orderNo: number }).orderNo = order;
      // 숨긴 옛 격자가 더 앞에 있으면 자리를 바꾼다(앞 시트부터 읽는 예전 버전·API도 새 시간표를 읽게)
      const early = wb.worksheets.filter((w) => isHiddenSheet(w) && orderOf(w) < order && (parseGrid(w.name, sheetToRows(w)) || { kind: '' }).kind === kind)[0];
      if (early) {
        (dst as unknown as { orderNo: number }).orderNo = orderOf(early);
        (early as unknown as { orderNo: number }).orderNo = order;
      }
    }
    replaced.push(finalName);
  }
  const kept = wb.worksheets.map((w) => w.name).filter((n) => replaced.indexOf(n) < 0);
  // '교사별 요약'처럼 시간표 시트를 가리키는 수식은 엑셀에서 열 때 다시 계산하게 한다(저장된 옛 결과가 남지 않게)
  wb.calcProperties = { ...(wb.calcProperties || {}), fullCalcOnLoad: true };
  const buf = (await wb.xlsx.writeBuffer()) as ArrayBuffer;
  // 만든 파일을 다시 열어 앱이 읽는 격자가 올린 것과 같은지, 다른 시트가 다 있는지 본다(다르면 쓰지 않음)
  const check = await loadWorkbook(currentName, buf);
  const names = check.worksheets.map((w) => w.name);
  const lost = kept.filter((n) => names.indexOf(n) < 0);
  if (lost.length) throw new Error(`시간표를 넣은 파일에서 ${lost.map((n) => `'${n}'`).join(', ')} 시트가 빠져 바꾸지 않았습니다.`);
  const sc = parseSchedule(check.worksheets.map((w) => ({ name: w.name, rows: sheetToRows(w), hidden: isHiddenSheet(w) })));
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
  return { buf, replaced, kept, kinds, teachers: count('teacher'), classes: count('class') };
}
