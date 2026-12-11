import { Graph, IDriveItem, getAllPages, inWorkbookSession } from './graph';
import { classFolderPath } from './classFolder';
import { IHomeroom, findStudentRefs, toClassCode, toStudentId, yearFolderName } from './classify';
import { LOG_COLUMNS, LOG_TABLE, cellLink, cellText, loadWorkbook } from './excelSplit';
import { STATUS_CANCELED, logKind } from './participants';

/** 학년도 폴더 아래 모든 반의 활동 폴더 이름을 모은다(활동명 자동완성용) */
export async function listActivityNames(
  graph: Graph,
  driveId: string,
  root: string,
  year: number,
  /** 학년도 폴더의 반 폴더 이름(같은 조회 결과를 다시 씀. 3회차 C4 명단·폴더 담임 비교) */
  onClassFolders?: (names: string[]) => void
): Promise<string[]> {
  const yearFolder = await graph.getItemByPath(driveId, `${root}/${yearFolderName(year)}`);
  if (!yearFolder) return [];
  const classes = (await graph.listChildren(driveId, yearFolder.id)).filter((c) => c.folder);
  if (onClassFolders) onClassFolders(classes.map((c) => c.name));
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

/**
 * 참여기록의 학번 칸을 5자리 학번으로 맞춘다.
 * '30201', '30201.0'(숫자 칸), '3-2-1', '3학년 2반 1번' 모두 '30201'. 알아볼 수 없으면 숫자만 남긴다.
 */
export function normStudentId(raw: string): string {
  const t = String(raw === undefined || raw === null ? '' : raw).trim().replace(/^(\d+)\.0+$/, '$1');
  if (/^\d{5}$/.test(t)) return t;
  const ref = findStudentRefs(t)[0];
  return ref ? toStudentId(ref) : t.replace(/\D/g, '');
}

/** 활동명 묶음 키: 띄어쓰기 차이('활동1' / '활 동1' / 끝 공백)는 같은 활동으로 본다 */
export function activityKey(name: string): string {
  return String(name || '').normalize('NFC').replace(/\s+/g, '');
}

const squeeze = (t: string): string => (t || '').replace(/\s+/g, '');
/** 꼭 있어야 하는 열 */
const REQUIRED_LOG_COLUMNS = ['학번', '활동명'];

/**
 * 참여기록 시트의 머리글 행 찾기(위쪽 15행 안, 제목 행이 끼어 있어도 됨).
 * 돌려주는 row는 1부터, col은 LOG_COLUMNS 순서의 열 번호(1부터, 없으면 -1).
 * 필수 열(학번·활동명)이 든 행이 없으면 undefined.
 */
export function findLogHeader(rows: string[][]): { row: number; col: number[] } | undefined {
  const want = LOG_COLUMNS.map(squeeze);
  for (let r = 0; r < Math.min(rows.length, 15); r++) {
    const cells = (rows[r] || []).map(squeeze);
    const col = want.map((w) => {
      const i = cells.indexOf(w);
      return i < 0 ? -1 : i + 1;
    });
    if (REQUIRED_LOG_COLUMNS.every((n) => col[LOG_COLUMNS.indexOf(n)] > 0)) return { row: r + 1, col };
  }
  return undefined;
}

export const LOG_BROKEN_MSG = '참여기록 엑셀이 손상되어 열 수 없습니다. 엑셀로 열어 보거나 관리자에게 알려 주세요.';
export const LOG_HEADER_MSG = `참여기록 엑셀에서 머리글을 찾지 못했습니다(필요한 열: ${REQUIRED_LOG_COLUMNS.join(', ')}). 첫 줄의 열 이름이 바뀌었는지 확인해 주세요.`;

/** 학년반 폴더의 참여기록 엑셀을 읽는다(없으면 빈 배열) */
export async function readLog(graph: Graph, driveId: string, root: string, year: number, hr: IHomeroom): Promise<ILogRow[]> {
  const code = toClassCode(hr.grade, hr.cls);
  const path = `${await classFolderPath(graph, driveId, root, year, hr)}/${code} 참여기록.xlsx`;
  const item = await graph.getItemByPath(driveId, path);
  if (!item) return [];
  const buf = await graph.downloadItem(item, driveId);
  let wb: Awaited<ReturnType<typeof loadWorkbook>>;
  try {
    wb = await loadWorkbook(`${code}.xlsx`, buf);
  } catch {
    throw new Error(LOG_BROKEN_MSG);
  }
  const ws = wb.worksheets[0];
  if (!ws || ws.rowCount === 0) return [];
  const top: string[][] = [];
  for (let r = 1; r <= Math.min(ws.rowCount, 15); r++) {
    top.push((ws.getRow(r).values as unknown[]).slice(1).map((v) => cellText(v as never).trim()));
  }
  // 아무것도 안 적힌 시트는 기록 없음
  if (!top.some((cells) => cells.some((c) => c))) return [];
  const head = findLogHeader(top);
  if (!head) throw new Error(LOG_HEADER_MSG);
  const col = head.col;
  const rows: ILogRow[] = [];
  for (let r = head.row + 1; r <= ws.rowCount; r++) {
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
  // 읽고 고치기를 한 엑셀 세션 안에서(1.90.2)
  return inWorkbookSession(graph, driveId, item.id, async () => {
  const cols = await graph.tableColumns(driveId, item.id, LOG_TABLE);
  const ci = (n: string): number => cols.indexOf(n);
  const stCol = ci('제출 상태');
  if (stCol < 0) return 0;
  const rows = await getAllPages<{ index?: number; values: (string | number)[][] }>(
    graph,
    `/drives/${driveId}/items/${item.id}/workbook/tables/${encodeURIComponent(LOG_TABLE)}/rows?$select=index,values`
  );
  const want = new Set(studentIds.map(normStudentId));
  const get = (v: (string | number)[], name: string): string => String(v[ci(name)] === undefined ? '' : v[ci(name)]).trim();
  const match = (v: (string | number)[]): boolean =>
    want.has(normStudentId(get(v, '학번'))) &&
    activityKey(get(v, '활동명')) === activityKey(activity) &&
    logKind(get(v, '제출 상태')) === 'missing';
  let n = 0;
  for (let i = 0; i < rows.value.length; i++) {
    const v = (rows.value[i].values && rows.value[i].values[0]) || [];
    if (!match(v)) continue;
    const idx = rows.value[i].index;
    if (await graph.setTableCell(driveId, item.id, LOG_TABLE, typeof idx === 'number' ? idx : i, stCol, STATUS_CANCELED, match)) n++;
  }
  return n;
  });
}
