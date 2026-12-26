import { IAppConfig, IAppData, configuredFilePlace, openConfiguredFile } from './config';
import { isHiddenSheet, loadWorkbook, sheetToRows } from './excelSplit';
import { Graph } from './graph';
import { ISchedule, parseSchedule } from './schedule';

/**
 * 선생님 통합 자료의 교사·학급 시간표를 읽는다(기기에 저장하지 않음, 메모리에만).
 * 한 번 읽은 것은 잠시 그대로 쓰되, 오래 켜 두는 곳(앱 화면·API 서버)이 바뀐 시간표를 계속 놓치지 않게 일정 시간이 지나면 다시 읽는다.
 */
export const scheduleCacheMs = { ms: 10 * 60 * 1000 };
let cache: { key: string; at: number; p: Promise<ISchedule> } | undefined;

export function loadSchedule(graph: Graph, config: IAppConfig, data: Pick<IAppData, 'rosterDriveId' | 'settings'>, now: number = Date.now()): Promise<ISchedule> {
  // 선생님 통합 자료를 찾는 자리: 링크·기본 경로, 또는 학생 통합 자료 링크와 같은 폴더(sibling).
  // 학생 통합 자료 링크만 바꿔도 다른 파일을 읽게 되니 두 자리를 함께 키로 쓴다(검토 7회차 H6)
  const key = JSON.stringify([configuredFilePlace(config, data.settings, 'schedule'), configuredFilePlace(config, data.settings, 'roster'), data.rosterDriveId || '']);
  if (cache && cache.key === key && now - cache.at < scheduleCacheMs.ms) return cache.p;
  const p = (async () => {
    const f = await openConfiguredFile(graph, config, data, 'schedule');
    const wb = await loadWorkbook('schedule.xlsx', f.buf);
    return parseSchedule(wb.worksheets.map((w) => ({ name: w.name, rows: sheetToRows(w), hidden: isHiddenSheet(w) })));
  })();
  cache = { key, at: now, p };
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
