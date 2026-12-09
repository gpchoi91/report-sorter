import { Graph, IDriveItem, getAllPages } from './graph';
import { classFolderPath } from './classFolder';
import { IHomeroom, toClassCode, yearFolderName } from './classify';
import { LOG_COLUMNS, LOG_TABLE, cellLink, cellText, loadWorkbook } from './excelSplit';
import { STATUS_CANCELED, logKind } from './participants';

/** 학년도 폴더 아래 모든 반의 활동 폴더 이름을 모은다(활동명 자동완성용) */
export async function listActivityNames(graph: Graph, driveId: string, root: string, year: number): Promise<string[]> {
  const yearFolder = await graph.getItemByPath(driveId, `${root}/${yearFolderName(year)}`);
  if (!yearFolder) return [];
  const classes = (await graph.listChildren(driveId, yearFolder.id)).filter((c) => c.folder);
  const counts = new Map<string, { n: number; last: string }>();
  // 동시에 너무 많이 부르지 않도록 6개씩
  for (let i = 0; i < classes.length; i += 6) {
    const batch = await Promise.all(
      classes.slice(i, i + 6).map((c) => graph.listChildren(driveId, c.id).catch(() => [] as IDriveItem[]))
    );
    batch.flat().forEach((a) => {
      if (!a.folder) return;
      const prev = counts.get(a.name);
      const last = a.lastModifiedDateTime || '';
      counts.set(a.name, { n: (prev?.n || 0) + 1, last: prev && prev.last > last ? prev.last : last });
    });
  }
  return Array.from(counts.entries())
    .sort((a, b) => b[1].last.localeCompare(a[1].last))
    .map(([name]) => name);
}

export interface ILogRow {
  studentId: string;
  name: string;
  activity: string;
  when: string;
  teacher: string;
  fileName: string;
  url: string;
  description: string;
  areas: string;
  remark: string;
  /** '제출 상태'(예전 기록은 빈 칸 = 제출) */
  status: string;
}

/** 학년반 폴더의 참여기록 엑셀을 읽는다(없으면 빈 배열) */
export async function readLog(graph: Graph, driveId: string, root: string, year: number, hr: IHomeroom): Promise<ILogRow[]> {
  const code = toClassCode(hr.grade, hr.cls);
  const path = `${await classFolderPath(graph, driveId, root, year, hr)}/${code} 참여기록.xlsx`;
  const item = await graph.getItemByPath(driveId, path);
  if (!item) return [];
  const buf = await graph.downloadItem(item, driveId);
  const wb = await loadWorkbook(`${code}.xlsx`, buf);
  const ws = wb.worksheets[0];
  if (!ws) return [];
  const header = (ws.getRow(1).values as unknown[]).map((v) => cellText(v as never).trim());
  const idx = (name: string): number => header.indexOf(name);
  const col = LOG_COLUMNS.map(idx);
  const rows: ILogRow[] = [];
  for (let r = 2; r <= ws.rowCount; r++) {
    const row = ws.getRow(r);
    const get = (i: number): string => (i > 0 ? cellText(row.getCell(i).value).trim() : '');
    const activity = get(col[2]);
    if (!activity) continue;
    rows.push({
      studentId: get(col[0]),
      name: get(col[1]),
      activity,
      when: get(col[3]),
      teacher: get(col[4]),
      fileName: get(col[5]),
      url: col[6] > 0 ? cellLink(row.getCell(col[6]).value) : '',
      description: get(col[7]),
      areas: get(col[8]),
      remark: get(col[9]),
      status: get(col[10])
    });
  }
  return rows;
}

/**
 * 잘못 표시한 '미제출(활동 참여)'을 취소한다(담임 현황표, 올린 선생님의 결과 화면).
 * 줄을 지우지 않고 '제출 상태' 칸만 '미제출 표시 취소'로 바꿔 기록은 남긴다. 바꾼 줄 수를 돌려준다.
 */
export async function cancelNotSubmitted(
  graph: Graph,
  driveId: string,
  root: string,
  year: number,
  hr: IHomeroom,
  studentIds: string[],
  activity: string
): Promise<number> {
  const code = toClassCode(hr.grade, hr.cls);
  const item = await graph.getItemByPath(driveId, `${await classFolderPath(graph, driveId, root, year, hr)}/${code} 참여기록.xlsx`);
  if (!item) return 0;
  const cols = await graph.tableColumns(driveId, item.id, LOG_TABLE);
  const ci = (n: string): number => cols.indexOf(n);
  const stCol = ci('제출 상태');
  if (stCol < 0) return 0;
  const rows = await getAllPages<{ index?: number; values: (string | number)[][] }>(
    graph,
    `/drives/${driveId}/items/${item.id}/workbook/tables/${encodeURIComponent(LOG_TABLE)}/rows?$select=index,values`
  );
  const want = new Set(studentIds.map((x) => x.replace(/\D/g, '')));
  const get = (v: (string | number)[], name: string): string => String(v[ci(name)] === undefined ? '' : v[ci(name)]).trim();
  const match = (v: (string | number)[]): boolean =>
    want.has(get(v, '학번').replace(/\D/g, '')) && get(v, '활동명') === activity.trim() && logKind(get(v, '제출 상태')) === 'missing';
  let n = 0;
  for (let i = 0; i < rows.value.length; i++) {
    const v = (rows.value[i].values && rows.value[i].values[0]) || [];
    if (!match(v)) continue;
    const idx = rows.value[i].index;
    if (await graph.setTableCell(driveId, item.id, LOG_TABLE, typeof idx === 'number' ? idx : i, stCol, STATUS_CANCELED, match)) n++;
  }
  return n;
}
