import { IAppConfig, IAppData, fileLink, openConfiguredFile, scheduleFilePath } from './config';
import { loadWorkbook, sheetToRows } from './excelSplit';
import { Graph } from './graph';
import { ISchedule, parseSchedule } from './schedule';

/** 앱이 켜져 있는 동안 시간표 엑셀을 한 번만 읽는다(기기에 저장하지 않음, 메모리에만) */
let cache: { key: string; p: Promise<ISchedule> } | undefined;

export function loadSchedule(graph: Graph, config: IAppConfig, data: Pick<IAppData, 'rosterDriveId' | 'settings'>): Promise<ISchedule> {
  const key = fileLink(config, data.settings, 'schedule') || scheduleFilePath(config);
  if (cache && cache.key === key) return cache.p;
  const p = (async () => {
    const f = await openConfiguredFile(graph, config, data, 'schedule');
    const wb = await loadWorkbook('schedule.xlsx', f.buf);
    return parseSchedule(wb.worksheets.map((w) => ({ name: w.name, rows: sheetToRows(w) })));
  })();
  cache = { key, p };
  // 실패하면 다음에 다시 읽는다
  p.catch(() => {
    if (cache && cache.p === p) cache = undefined;
  });
  return p;
}

/** '다시 읽기': 관리자가 파일을 바꿨을 때 앱을 닫지 않고 새로 읽게 */
export function clearScheduleCache(): void {
  cache = undefined;
}
