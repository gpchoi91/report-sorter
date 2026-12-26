import { Graph, IDriveItem, friendlyError, isStatus } from './graph';
import { IClubChange, IClubDirChange, IDetailChange, mergeClubDir, mergeClubList, mergeDetailList } from './midYear';
import { IStoreLocation } from './store';
import { IStudent, toStudentId } from './classify';
import { sameStudentName, sameStudentNames } from './studentName';
import { IClubEdit, IClubEditChange, IClubMember, applyClubEdits, badClubNames, canonicalClub, clubNameError } from './clubEdit';
import { splitClubCell } from './roster';
import { loadWorkbook, loadExcelJS, sameBookContent, sheetToRows } from './excelSplit';
import { PUT_CONFLICT, putIfSame } from './guardedPut';
import type { Worksheet } from 'exceljs';
import { IClubRoster, IClubRosterRead, IClubSheetRow, clubMembersOf, idList, planClubCells } from './clubRoster';
import {
  CLUB_LIST_SHEET,
  CLUB_MEMBER_SHEET,
  CLUB_SHEET,
  COUNSEL_SHEET,
  DETAIL_DIR,
  DETAIL_SHEET,
  ICounsel,
  IClubInfo,
  IClubRow,
  IParseTrace,
  IStudentDetail,
  MYCLASS_DIR,
  clubListPath,
  clubListRows,
  clubMemberPath,
  clubMemberRows,
  clubPath,
  joinClubs,
  parseClubList,
  splitClubRows,
  cleanCellText,
  counselKey,
  counselRows,
  detailPath,
  yearDir,
  detailRows,
  parseClubs,
  parseCounsels,
  parseStudentDetails,
  splitByClass
} from './myClass';

/**
 * 우리 반 자료 읽고 쓰기(앱 설정 폴더 '우리 반/{학년도}/').
 * 학생 정보 파일은 개인정보라, 사이트 소유자인 관리자가 관리 화면을 열 때 파일마다 그 반 담임·관리자만 보게 맞춘다(classFileLock.ts).
 */

/** 다른 시트(앱이 쓰지 않는 시트): 저장할 때 글자 그대로 다시 쓴다(지워지지 않게) */
export interface ISheetRows {
  name: string;
  rows: string[][];
}

/** 학생 상세 읽기 결과 */
export type DetailRead =
  | {
      state: 'ok';
      students: IStudentDetail[];
      counsels: ICounsel[];
      item: IDriveItem;
      warnings: string[];
      /** 자료가 있는데 읽지 못한 줄 수(학생 시트 + 상담 시트) */
      unread?: number;
      /** 학생 시트에서 읽지 못한 줄 수(학생 넣기·정보 고치기를 막음) */
      studentUnread?: number;
      /** 상담 시트에서 읽지 못한 줄 수(상담 기록 저장을 막음) */
      counselUnread?: number;
      /** 읽지 못한 곳 안내('학생' 시트 5·12번째 줄 등, R1U-8) */
      unreadWhere?: string[];
      /** 학생 시트를 읽은 그대로(상담 기록만 저장할 때 학생 시트를 손대지 않고 다시 쓰려고) */
      raw?: ISheetRows;
      /** 앱이 쓰지 않는 다른 시트(저장할 때 그대로 다시 씀) */
      others?: ISheetRows[];
    }
  /** 아직 파일이 없음(관리자가 올리기 전) */
  | { state: 'none' }
  /** 파일은 있는데 열 권한이 없음 */
  | { state: 'denied' };

export type DetailOk = Extract<DetailRead, { state: 'ok' }>;

async function readBook(graph: Graph, loc: IStoreLocation, it: IDriveItem): Promise<Awaited<ReturnType<typeof loadWorkbook>>> {
  const buf = await graph.downloadItem(it, loc.driveId);
  return loadWorkbook(it.name, buf);
}

async function itemAt(graph: Graph, loc: IStoreLocation, rel: string): Promise<IDriveItem | undefined> {
  if (loc.folderId) return graph.childAt(loc.driveId, loc.folderId, rel);
  return graph.getItemByPath(loc.driveId, `${loc.path}/${rel}`);
}

async function writeAt(graph: Graph, loc: IStoreLocation, rel: string, data: ArrayBuffer): Promise<IDriveItem> {
  if (loc.folderId) return graph.uploadAt(loc.driveId, loc.folderId, rel, data);
  return graph.upload(loc.driveId, `${loc.path}/${rel}`, data, 'replace');
}

/** 시트들을 글자 칸으로만 된 엑셀로(전화 앞 0·날짜 모양을 엑셀이 바꾸지 않게) */
export interface ITextSheet {
  name: string;
  rows: string[][];
  widths?: number[];
  plain?: boolean;
  /** 머리글 줄에 필터 단추 */
  filter?: boolean;
  /** 왼쪽에서 이만큼 열 고정(머리글 줄 고정과 함께) */
  freezeCols?: number;
  /** 머리글 글자 줄바꿈(긴 머리글이 좁은 열에 보이게) */
  wrapHeader?: boolean;
  /** 이 열(0부터)부터 가운데 정렬 */
  centerFrom?: number;
}

export async function textWorkbook(sheets: ITextSheet[]): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  for (const s of sheets) {
    const ws = wb.addWorksheet(s.name);
    s.rows.forEach((r, i) => {
      // 엑셀에 넣을 수 없는 글자는 미리 뺀다(라이브러리가 말없이 지우거나 \uFFFE처럼 파일을 다시 못 읽게 만듦, 11회차 R11F-10)
      const row = ws.addRow(r.map((v) => (typeof v === 'string' ? cleanCellText(v) : v)));
      row.eachCell((c) => {
        c.numFmt = '@';
      });
      if (i === 0 && !s.plain) row.font = { bold: true };
      // 줄바꿈한 머리글은 엑셀이 줄 높이를 늘리지 않을 수 있어 세 줄 높이로 둔다
      if (i === 0 && s.wrapHeader) row.height = 48;
      if (s.centerFrom !== undefined || (i === 0 && s.wrapHeader)) {
        const from = s.centerFrom === undefined ? Infinity : s.centerFrom;
        row.eachCell((c, n) => {
          const center = n - 1 >= from;
          const wrap = i === 0 && !!s.wrapHeader;
          if (center || wrap) c.alignment = { ...(center ? { horizontal: 'center' as const } : {}), ...(wrap ? { wrapText: true, vertical: 'middle' as const } : {}) };
        });
      }
    });
    if (!s.plain) ws.views = [{ state: 'frozen', ySplit: 1, ...(s.freezeCols ? { xSplit: s.freezeCols } : {}) }];
    const cols = s.rows.length ? s.rows[0].length : 0;
    if (s.filter && cols && s.rows.length > 1) ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: cols } };
    (s.widths || []).forEach((w, i) => (ws.getColumn(i + 1).width = w));
  }
  return (await wb.xlsx.writeBuffer()) as ArrayBuffer;
}

/** 머리글(첫 줄) 아래 값이 하나라도 있는 줄 수(앱이 쓴 파일은 머리글이 첫 줄) */
function dataRows(rows: string[][]): number {
  return rows.slice(1).filter((r) => r.some((v) => String(v || '').trim())).length;
}

const hasValue = (r: string[] | undefined): boolean => !!r && r.some((v) => String(v || '').trim());

/**
 * 저장하면 사라질 줄(0부터 센 줄 번호): 둘째 줄부터 값이 있는데 머리글도 아니고 읽지도 않은 줄.
 * 머리글을 못 찾았으면 둘째 줄부터 값이 있는 줄 모두
 */
export function lostRows(rows: string[][], trace: IParseTrace): number[] {
  const out: number[] = [];
  for (let i = 1; i < rows.length; i++) {
    if (!hasValue(rows[i]) || i === trace.header || trace.used.indexOf(i) >= 0) continue;
    out.push(i);
  }
  return out;
}

/** 줄 번호(0부터) → '5·12·20번째 줄 외 3줄'(엑셀 줄 번호) */
export function rowListText(idx: number[], max: number = 6): string {
  const nums = idx.map((i) => i + 1);
  const head = nums.slice(0, max).join('·');
  return `${head}번째 줄${nums.length > max ? ` 외 ${nums.length - max}줄` : ''}`;
}

/** 엑셀 파일 하나에서 학생·상담·다른 시트를 읽는다(readDetail의 파일 읽기 부분, 시험용으로 따로) */
export function readDetailBook(wb: { worksheets: Worksheet[]; getWorksheet: (name: string) => Worksheet | undefined }): Omit<DetailOk, 'state' | 'item'> {
  const ws = wb.getWorksheet(DETAIL_SHEET) || wb.worksheets[0];
  const rows = ws ? sheetToRows(ws) : [];
  // 담임이 덧붙인 열은 그대로 들고 있다가 저장할 때 다시 쓴다(C-2)
  const st: IParseTrace = { used: [] };
  let parsed: { list: IStudentDetail[]; warnings: string[] } = { list: [], warnings: [] };
  let noHead = false;
  if (ws)
    try {
      parsed = parseStudentDetails(rows, { keepExtra: true, trace: st });
    } catch {
      // 머리글을 못 찾음: 모든 줄이 '읽지 못한 줄'(저장하면 지워지므로)
      noHead = dataRows(rows) > 0;
    }
  const cs = wb.getWorksheet(COUNSEL_SHEET);
  const csRows = cs ? sheetToRows(cs) : [];
  const ct: IParseTrace = { used: [] };
  const counsels = cs ? parseCounsels(csRows, { keepExtra: true, trace: ct }) : [];
  const sLost = ws ? lostRows(rows, st) : [];
  const cLost = cs ? lostRows(csRows, ct) : [];
  const where: string[] = [];
  const sName = ws ? ws.name : DETAIL_SHEET;
  if (noHead) where.push(`'${sName}' 시트 머리글(이름·학번 칸을 찾지 못함)`);
  else if (sLost.length) where.push(`'${sName}' 시트 ${rowListText(sLost)}(이름·학번이 비었거나, 같은 학생이 두 번이거나, 학년이 1~3이 아님)`);
  if (cs && ct.header === undefined && cLost.length) where.push(`'${COUNSEL_SHEET}' 시트 머리글(날짜·학번·내용 칸을 찾지 못함)`);
  else if (cLost.length) where.push(`'${COUNSEL_SHEET}' 시트 ${rowListText(cLost)}(학번과 내용이 모두 비었음)`);
  const others = wb.worksheets
    .filter((x) => x !== ws && x !== cs)
    .map((x) => ({ name: x.name, rows: sheetToRows(x) }))
    .filter((x) => x.rows.some(hasValue));
  const studentUnread = sLost.length;
  const counselUnread = cLost.length;
  return {
    students: parsed.list,
    counsels,
    warnings: parsed.warnings,
    unread: studentUnread + counselUnread,
    studentUnread,
    counselUnread,
    unreadWhere: where.length ? where : undefined,
    raw: ws ? { name: sName, rows } : undefined,
    others: others.length ? others : undefined
  };
}

export async function readDetail(graph: Graph, loc: IStoreLocation, year: number, grade: number, cls: number): Promise<DetailRead> {
  let it: IDriveItem | undefined;
  try {
    it = await itemAt(graph, loc, detailPath(year, grade, cls));
  } catch (e) {
    if (isStatus(e, 403) || isStatus(e, 401)) return { state: 'denied' };
    throw e;
  }
  if (!it) return { state: 'none' };
  try {
    const wb = await readBook(graph, loc, it);
    return { state: 'ok', item: it, ...readDetailBook(wb) };
  } catch (e) {
    if (isStatus(e, 403) || isStatus(e, 401)) return { state: 'denied' };
    throw e;
  }
}

/** 학생 정보 파일에 앱이 읽지 못하는 줄이 있어 저장을 막을 때 안내(학기 중 다시 올리기·담임 저장 공통) */
export const DETAIL_UNREAD_STOP = (n: number, where?: string[]): string =>
  `학생 정보 파일에 앱이 읽지 못하는 줄이 ${n}줄 있어, 그 줄이 지워지지 않도록 저장하지 않았습니다${where && where.length ? `: ${where.join(', ')}` : '(이름·학번이 비었거나, 같은 학번·이름이 두 번이거나, 학년이 1~3이 아닌 줄 등)'}. 학생 정보 파일을 열어 그 줄을 고쳐 주세요.`;

/** 저장 직전 읽기가 화면보다 모자랄 때 다시 읽기 전에 기다리는 시간(ms) */
export const SAVE_READ_WAITS = [1500, 3000];

/**
 * 저장을 멈춘 뒤 할 일(10회차 g6, R10X-5): 화면 자료는 창을 닫았다 열어도 새로 읽히지 않으므로, 오류 아래 '파일 다시 읽기'를 누르게 한다.
 * 이 글이 들어 있는 오류면 담임 화면이 '파일 다시 읽기' 링크를 붙인다(needsDetailReload)
 */
export const DETAIL_RELOAD_TAIL = "잠시 뒤 아래 '파일 다시 읽기'를 눌러 최신 파일을 불러온 다음, 목록을 확인하고 다시 저장해 주세요.";

/** 저장 직전에 다시 읽은 파일이 화면보다 모자라 저장을 멈출 때 안내 */
export const DETAIL_BEHIND_STOP = (m: { counsels: number; students: number }): string =>
  `학생 정보 파일을 다시 읽었더니 화면에 있는 ${[m.counsels ? `상담 기록 ${m.counsels}건` : '', m.students ? `학생 ${m.students}명` : '']
    .filter((x) => x)
    .join('·')}이 파일에 보이지 않아, 그 기록이 지워지지 않도록 저장하지 않았습니다. 방금 저장한 내용이 아직 파일에 반영되지 않았거나 다른 곳에서 지웠을 수 있습니다. ${DETAIL_RELOAD_TAIL}`;

/** 지우기를 멈춘 뒤 할 일(지우기에는 저장 단계가 없어 '다시 저장' 대신 '다시 지우기', 11회차 R11U-8). 이 글도 '파일 다시 읽기' 링크를 붙인다 */
export const COUNSEL_RELOAD_TAIL = "아래 '파일 다시 읽기'를 눌러 최신 파일을 불러온 다음, 그 기록이 아직 있으면 다시 지워 주세요.";

/** 지우려는 상담 기록이 다시 읽은 파일에 없을 때(잠시 기다려 다시 읽어도 없을 때) */
export const COUNSEL_GONE_STOP = `지우려는 기록이 파일에 없습니다(다른 곳에서 이미 지웠거나 고쳤을 수 있음). 아무것도 지우지 않았습니다. ${COUNSEL_RELOAD_TAIL}`;

/** 이 오류 글이 '파일 다시 읽기'로 풀리는 멈춤인지 */
export const needsDetailReload = (msg: string | undefined): boolean => !!msg && (msg.indexOf(DETAIL_RELOAD_TAIL) >= 0 || msg.indexOf(COUNSEL_RELOAD_TAIL) >= 0);

/** 저장 종류: students = 학생 넣기·정보 고치기(학생 시트를 새로 씀), counsel = 상담 기록만(학생 시트는 읽은 그대로 다시 씀) */
export type DetailSaveKind = 'students' | 'counsel';

/** 이 저장을 막는 읽지 못한 줄 수(상담 기록만 쓸 때는 학생 시트를 그대로 다시 쓰므로 상담 시트만 본다) */
export function blockingUnread(latest: DetailRead, kind: DetailSaveKind = 'students'): number {
  if (latest.state !== 'ok') return 0;
  if (kind === 'counsel') return latest.counselUnread !== undefined ? latest.counselUnread : latest.unread || 0;
  return latest.unread || 0;
}

/**
 * 담임 저장(학생 넣기·정보 고치기·상담 기록) 직전에 최신 학생 정보 파일을 읽는다.
 * 열 권한이 없거나, 앱이 읽지 못하는 줄이 있으면(저장하면 그 줄이 사라지므로) 오류로 막는다(C-2: mergeDetails와 같은 규칙).
 * 상담 기록만 쓸 때는 학생 시트를 읽은 그대로 다시 쓰므로 학생 시트의 읽지 못한 줄은 막지 않는다(R1F-17).
 * 파일이 아직 없으면 { state: 'none' }(새로 만듦).
 */
export async function readDetailForSave(
  graph: Graph,
  loc: IStoreLocation,
  year: number,
  grade: number,
  cls: number,
  kind: DetailSaveKind = 'students',
  /** 화면에 있는(방금 저장한 것까지 든) 학생 정보: 다시 읽은 파일에 이 가운데 빠진 것이 있으면 저장하지 않는다 */
  screen?: DetailRead,
  waits: number[] = SAVE_READ_WAITS,
  /** 상담 기록 지우기: 지울 기록. 끝내 빠진 것이 이 기록뿐이면 '이미 지웠을 수 있음'(COUNSEL_GONE_STOP)으로 멈춘다(11회차 R11C-2) */
  removing?: ICounsel
): Promise<Exclude<DetailRead, { state: 'denied' }>> {
  for (let i = 0; ; i++) {
    const latest = detailSaveCheck(await readDetail(graph, loc, year, grade, cls), kind);
    const miss = detailMissing(screen, latest);
    // 지울 기록이 화면에 없었던 경우(드묾)도 파일에 없으면 기다렸다 다시 읽는다
    const gone = !!removing && latest.state === 'ok' && !latest.counsels.some((c) => counselKey(c) === counselKey(removing));
    if (!miss && !gone) return latest;
    // 방금 저장한 판이 아직 안 읽혔을 수 있어 조금 기다렸다 다시 읽는다. 끝내 모자라면 덮어쓰지 않고 멈춘다.
    // 빠진 것이 지울 기록뿐이면(다른 곳에서 이미 지움) 원인에 맞는 안내로 멈춘다. 이때도 아무것도 쓰지 않는다
    if (i >= waits.length) throw new Error(onlyRemoving(screen, latest, miss, removing) ? COUNSEL_GONE_STOP : DETAIL_BEHIND_STOP(miss || { counsels: 1, students: 0 }));
    await new Promise((resolve) => setTimeout(resolve, waits[i]));
  }
}

/** 화면과 견줘 빠진 것이 지울 기록(같은 기록 모두)뿐인지 */
function onlyRemoving(screen: DetailRead | undefined, latest: DetailRead, miss: { counsels: number; students: number } | undefined, removing: ICounsel | undefined): boolean {
  if (!removing || (miss && miss.students)) return false;
  const k = counselKey(removing);
  const inFile = latest.state === 'ok' ? latest.counsels.filter((c) => counselKey(c) === k).length : 0;
  if (inFile) return false;
  const onScreen = screen && screen.state === 'ok' ? screen.counsels.filter((c) => counselKey(c) === k).length : 0;
  return (miss ? miss.counsels : 0) === onScreen;
}

/**
 * 화면(screen)에 있는데 다시 읽은 파일(latest)에 없는 상담 기록 수·학생 수(같은 기록이 여럿이면 그 수만큼 센다).
 * 없으면 undefined. 화면이 아직 읽기 전이거나 파일이 없던 화면이면 견주지 않는다
 */
export function detailMissing(screen: DetailRead | undefined, latest: DetailRead): { counsels: number; students: number } | undefined {
  if (!screen || screen.state !== 'ok') return undefined;
  const have: { [k: string]: number } = {};
  const lc = latest.state === 'ok' ? latest.counsels : [];
  lc.forEach((c) => (have[counselKey(c)] = (have[counselKey(c)] || 0) + 1));
  let counsels = 0;
  screen.counsels.forEach((c) => {
    const k = counselKey(c);
    if (have[k]) have[k]--;
    else counsels++;
  });
  const stuKey = (x: IStudentDetail): string => `${x.id}|${cleanCellText(x.name).replace(/\s/g, '')}`;
  const ls = latest.state === 'ok' ? latest.students.map(stuKey) : [];
  const students = screen.students.filter((x) => ls.indexOf(stuKey(x)) < 0).length;
  return counsels || students ? { counsels, students } : undefined;
}

/** readDetailForSave의 판정만(시험용) */
export function detailSaveCheck(latest: DetailRead, kind: DetailSaveKind = 'students'): Exclude<DetailRead, { state: 'denied' }> {
  if (latest.state === 'denied') throw new Error('학생 정보 파일을 고칠 권한이 없습니다.');
  const n = blockingUnread(latest, kind);
  if (latest.state === 'ok' && n) {
    const where = (latest.unreadWhere || []).filter((w) => kind !== 'counsel' || w.indexOf(`'${COUNSEL_SHEET}'`) >= 0);
    throw new Error(DETAIL_UNREAD_STOP(n, where));
  }
  return latest;
}

const DETAIL_WIDTHS = [6, 5, 6, 10, 8, 26, 13, 15, 15, 24];
const COUNSEL_WIDTHS = [12, 8, 10, 8, 60, 10];

/** 학생 정보 파일 내용(학생·상담 + 그대로 둘 다른 시트) */
export function detailBook(students: IStudentDetail[], counsels: ICounsel[], keep?: { others?: ISheetRows[]; raw?: ISheetRows }): Promise<ArrayBuffer> {
  const sheets: { name: string; rows: string[][]; widths?: number[]; plain?: boolean }[] = [
    keep && keep.raw ? { name: keep.raw.name, rows: keep.raw.rows, widths: DETAIL_WIDTHS } : { name: DETAIL_SHEET, rows: detailRows(students), widths: DETAIL_WIDTHS },
    { name: COUNSEL_SHEET, rows: counselRows(counsels), widths: COUNSEL_WIDTHS }
  ];
  const used = sheets.map((x) => x.name);
  ((keep && keep.others) || []).forEach((o) => {
    if (used.indexOf(o.name) >= 0) return;
    used.push(o.name);
    sheets.push({ name: o.name, rows: o.rows, plain: true });
  });
  return textWorkbook(sheets);
}

/**
 * 학생 상세 저장(같은 파일에 덮어씀: 파일 권한은 그대로). base(방금 읽은 파일)를 주면 그 판(eTag)일 때만 덮어쓴다:
 * 그사이 다른 기기·공동 담임이 고쳤으면 412 → '다시 열어 주세요'(남의 상담 기록을 지우지 않게).
 * base가 없으면 경로에 쓴다(관리자 올리기).
 * keep: 읽은 파일의 다른 시트(others)는 그대로 다시 쓰고, raw를 주면 학생 시트를 students 대신 읽은 그대로 쓴다(상담 기록만 저장).
 */
export async function saveDetail(
  graph: Graph,
  loc: IStoreLocation,
  year: number,
  grade: number,
  cls: number,
  students: IStudentDetail[],
  counsels: ICounsel[],
  base?: IDriveItem,
  keep?: { others?: ISheetRows[]; raw?: ISheetRows }
): Promise<IDriveItem> {
  const buf = await detailBook(students, counsels, keep);
  if (base && base.id) {
    if (!base.eTag) throw new Error('학생 정보 파일의 버전 정보(eTag)를 받지 못해 덮어쓰지 않았습니다. 다시 해 주세요.');
    // 저절로 다시 보내지 않고, 412·결과 모름이면 다시 읽어 내 저장이 들어갔는지 본다(R16C-3: 들어간 저장을 '그사이 고침'으로 알리지 않게)
    const r = await putIfSame(graph, loc.driveId, base.id, buf, base.eTag, (now) => sameBookContent(now, buf));
    if (r === PUT_CONFLICT) throw new Error('그사이 다른 곳에서 학생 정보 파일을 고쳤습니다. 창을 닫고 다시 열어 주세요.');
    return r;
  }
  // 새로 만들 때는 같은 이름 파일이 생겼으면 덮지 않는다(공동 담임이 동시에 처음 저장하는 경우 등)
  try {
    if (loc.folderId) return await graph.uploadIn(loc.driveId, loc.folderId, detailPath(year, grade, cls), buf, 'fail');
    return await graph.upload(loc.driveId, `${loc.path}/${detailPath(year, grade, cls)}`, buf, 'fail');
  } catch (e) {
    if (isStatus(e, 409)) throw new Error('그사이 학생 정보 파일이 만들어졌습니다. 창을 닫고 다시 열어 주세요.');
    throw e;
  }
}

/** 동아리 자료(2.3.0): 동아리 목록 + 학생 동아리 편성을 붙인 것 */
export interface IClubData {
  /** 학생 줄마다 담당 교사·수업 위치를 붙인 것(우리 반·내보내기·API가 읽음) */
  list: IClubRow[];
  /** 동아리 목록 */
  dir: IClubInfo[];
  /** 학생 동아리 편성(학번·이름·동아리명) */
  members: IClubMember[];
  warnings: string[];
  /** 자료가 있는데 읽지 못한 줄 수(저장하면 지워질 수 있어 저장을 막음) */
  unread: number;
  /** 새 두 파일 가운데 없는 것을 2.2 이전 '동아리 편성' 파일에서 읽었음(다음 저장 때 새 파일로 옮김) */
  legacy: boolean;
  listItem?: IDriveItem;
  memberItem?: IDriveItem;
  /** 학생 동아리 편성을 학생 통합 자료 '학생' 시트 동아리 칸에서 읽었음(그 학년도). 저장도 그 칸에 한다 */
  roster?: IClubRoster;
  rosterBase?: IClubRosterRead;
  /** 학생 시트에 아직 줄이 없는 학생(전입생 등)의 동아리(대기 중). 그 학생 줄이 생기면 저절로 동아리 칸에 넣는다 */
  pending?: IClubMember[];
  pendingItem?: IDriveItem;
  /** 대기 파일을 읽지 못함(그때는 대기에 더하는 저장을 막음) */
  pendingError?: string;
  /**
   * 앱 설정 폴더의 그 학년도 학생 동아리 편성 파일에만 있고 학생 시트 동아리 칸이 빈 학생(가져오기 단추).
   * 한 번 가져오면(표시 파일) 그 파일로는 다시 알리지 않는다(관리자가 일부러 비운 칸을 되살리지 않게)
   */
  fileOnly?: IClubMember[];
  /** 그 파일에만 있는데 학생 시트에 줄이 없는 학생 수(가져올 수 없음, 알림만) */
  fileOnlyAbsent?: number;
  /**
   * 앱 설정 폴더의 그 학년도 학생 동아리 편성 파일과 학생 시트 동아리 칸이 다른 학생(칸이 찬 학생, 파일 값). 아직 가져오기 표시가 없을 때만.
   * '동아리 칸으로 가져오기'에서 관리자가 고르면 이 학생들도 파일 값으로 바꾼다(기본은 빈 칸만)
   */
  fileDiff?: IClubMember[];
  /** 대기 중인데 학생 시트에 같은 학번 줄이 생겼고 이름이 다른 학생(넣지 않고 대기에 그대로 둠) */
  pendingMismatch?: IClubMember[];
}

/** 동아리 저장 결과: 대기에 둔 학생·넣지 못한 학생(학번·이름 다름) */
export interface IClubSave {
  /** 학생 시트에 아직 줄이 없어 대기에 둔 학생 */
  pending: IClubMember[];
  /** 학번은 있는데 이름이 달라 넣지 않은 학생 */
  skipped: IClubMember[];
  /** 학생 시트에 이름이 다른 두 줄 이상으로 있는 학번 */
  dupIds: string[];
}

/** 대기 파일(학생 시트에 줄이 없는 학생의 동아리): '우리 반/{학년도}/동아리 대기.json' */
export const CLUB_PENDING_FILE = '동아리 대기.json';
export const clubPendingPath = (year: number): string => `${MYCLASS_DIR}/${yearDir(year)}/${CLUB_PENDING_FILE}`;

/** 앱 설정 폴더 학생 동아리 편성 파일을 학생 시트 동아리 칸으로 가져왔다는 표시: '우리 반/{학년도}/동아리 칸으로 옮김.json' */
export const CLUB_IMPORTED_FILE = '동아리 칸으로 옮김.json';
export const clubImportedPath = (year: number): string => `${MYCLASS_DIR}/${yearDir(year)}/${CLUB_IMPORTED_FILE}`;

/** 글의 짧은 지문(표시 파일에 이름을 남기지 않으려고 편성 내용 대신 씀) */
export function textHash(t: string): string {
  let h1 = 5381;
  let h2 = 52711;
  for (let i = 0; i < t.length; i++) {
    const c = t.charCodeAt(i);
    h1 = (h1 * 33) ^ c;
    h2 = (h2 * 33) ^ c;
  }
  return `${(h1 >>> 0).toString(16)}${(h2 >>> 0).toString(16)}`;
}

/** 대기 중인데 학생 시트에 같은 학번 줄이 생겼고 이름이 다른 학생 알림(학번만) */
export function clubPendingMismatchText(list: IClubMember[]): string {
  return `대기 중인 학생 가운데 학생 시트에 같은 학번 줄이 생겼지만 이름이 달라 동아리 칸에 넣지 않은 학생이 있습니다(학번 ${idList(list)}). 대기에 그대로 두었으니 학번·이름을 확인한 뒤 동아리 입력에서 그 학생을 고치거나 빼 주세요.`;
}

/** 대기 중인 학생 알림(학번만, 이름은 넣지 않음) */
export function clubPendingText(list: IClubMember[]): string {
  const ids = list.map((m) => m.id).filter((x, i, a) => a.indexOf(x) === i);
  return `학생 시트에 아직 줄이 없는 학생 ${ids.length}명(학번 ${idList(list)})의 동아리는 대기에 두었습니다. 그 학생 줄이 학생 시트에 생긴 뒤(평일 아침 6:30 학적변동 자동 반영 또는 새 학년도 명단 올리기) 우리 반이나 동아리 화면을 열면 동아리 칸에 넣습니다.`;
}

/** 동아리 저장 결과를 한 줄 알림으로(대기·넣지 못한 학생) */
export function clubSaveText(r: IClubSave): string[] {
  const out: string[] = [];
  if (r.pending.length) out.push(clubPendingText(r.pending));
  if (r.skipped.length) {
    const dup = r.dupIds.filter((id) => r.skipped.some((m) => m.id === id));
    out.push(
      `학번은 학생 시트에 있는데 이름이 달라 동아리를 넣지 않은 학생이 있습니다(학번 ${idList(r.skipped)}). 학번과 이름을 확인해 주세요.${
        dup.length ? ` 학번 ${dup.join(', ')}은(는) 학생 시트에 이름이 다른 두 줄 이상으로 있으니 먼저 정리해 주세요.` : ''
      }`
    );
  }
  return out;
}

/** 학생 이름 같음(띄어쓰기 무시) */
/** 앱이 쓴 동아리 기록끼리(둘 다 학생 시트 이름) 같은 학생인지: 띄어쓰기만 무시(studentName.ts의 sameStudentName과 다름) */
const sameRecordName = (a: string, b: string): boolean => String(a || '').replace(/\s/g, '') === String(b || '').replace(/\s/g, '');

const NO_SAVE: IClubSave = { pending: [], skipped: [], dupIds: [] };

/** 글 ↔ UTF-8 바이트(TextEncoder·TextDecoder가 없는 곳에서도) */
function utf8Bytes(text: string): Uint8Array {
  if (typeof TextEncoder !== 'undefined') return new TextEncoder().encode(text);
  const bin = encodeURIComponent(text).replace(/%([0-9A-F]{2})/g, (_, h: string) => String.fromCharCode(parseInt(h, 16)));
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}
function bufText(buf: ArrayBuffer): string {
  if (typeof TextDecoder !== 'undefined') return new TextDecoder('utf-8').decode(buf);
  const bytes = new Uint8Array(buf);
  let bin = '';
  for (let i = 0; i < bytes.length; i++) bin += String.fromCharCode(bytes[i]);
  return decodeURIComponent(bin.replace(/[\s\S]/g, (c) => `%${c.charCodeAt(0).toString(16).padStart(2, '0')}`));
}

async function readClubPending(graph: Graph, loc: IStoreLocation, year: number): Promise<{ members: IClubMember[]; item?: IDriveItem }> {
  const item = await itemAt(graph, loc, clubPendingPath(year));
  if (!item) return { members: [] };
  const buf = await graph.downloadItem(item, loc.driveId);
  const text = bufText(buf).trim();
  let obj: { members?: unknown };
  try {
    obj = text ? (JSON.parse(text) as { members?: unknown }) : {};
  } catch {
    throw new Error(`${CLUB_PENDING_FILE} 파일을 읽지 못했습니다(내용이 깨짐).`);
  }
  const list = Array.isArray(obj.members) ? (obj.members as { id?: unknown; name?: unknown; club?: unknown }[]) : [];
  const members = list
    .map((m) => ({ id: String((m && m.id) || '').trim(), name: String((m && m.name) || '').trim(), club: String((m && m.club) || '').trim() }))
    .filter((m) => /^\d{5}$/.test(m.id) && m.name && m.club);
  return { members, item };
}

async function writeClubPending(graph: Graph, loc: IStoreLocation, year: number, base: IDriveItem | undefined, members: IClubMember[]): Promise<void> {
  const b = utf8Bytes(JSON.stringify({ members: members.map((m) => ({ id: m.id, name: m.name, club: m.club })) }, undefined, 2));
  await writeGuarded(graph, loc, clubPendingPath(year), '동아리 대기', base, b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) as ArrayBuffer);
}

async function readImported(graph: Graph, loc: IStoreLocation, year: number): Promise<{ sig?: string; item?: IDriveItem }> {
  const item = await itemAt(graph, loc, clubImportedPath(year));
  if (!item) return {};
  try {
    const o = JSON.parse(bufText(await graph.downloadItem(item, loc.driveId)) || '{}') as { sig?: unknown };
    return { sig: typeof o.sig === 'string' ? o.sig : undefined, item };
  } catch {
    return { item };
  }
}

const memberSig = (l: IClubMember[]): string =>
  JSON.stringify(
    l
      .map((m) => `${m.id}|${m.name.replace(/\s/g, '')}|${m.club}`)
      .sort()
  );

const more = (a: string[]): string => `${a.slice(0, 5).join(', ')}${a.length > 5 ? ` 외 ${a.length - 5}개` : ''}`;

/** 동아리 목록 파일(없으면 2.2 이전 '동아리 편성' 파일에서 동아리 줄만) */
async function readClubDir(graph: Graph, loc: IStoreLocation, year: number): Promise<{ dir: IClubInfo[]; warnings: string[]; unread: number; item?: IDriveItem }> {
  const li = await itemAt(graph, loc, clubListPath(year));
  if (li) {
    const wb = await readBook(graph, loc, li);
    const ws = wb.getWorksheet(CLUB_LIST_SHEET) || wb.worksheets[0];
    const rows = ws ? sheetToRows(ws) : [];
    if (!ws || !dataRows(rows)) return { dir: [], warnings: [], unread: 0, item: li };
    const p = parseClubList(rows);
    return { dir: p.list, warnings: p.warnings.filter((w) => w.indexOf('빈 줄') < 0), unread: p.unread, item: li };
  }
  const old = await itemAt(graph, loc, clubPath(year));
  if (!old) return { dir: [], warnings: [], unread: 0 };
  const wb = await readBook(graph, loc, old);
  const ws = wb.getWorksheet(CLUB_SHEET) || wb.worksheets[0];
  const split = splitClubRows(ws ? parseClubs(sheetToRows(ws)).list : []);
  return { dir: split.dir, warnings: split.differ.length ? [`옛 동아리 편성에 담당 교사가 줄마다 다르게 적힌 동아리(첫 줄을 씀): ${more(split.differ)}`] : [], unread: 0 };
}

/**
 * 대기 중인 학생 가운데 학생 시트에 줄이 생긴 학생: 칸이 비었으면 넣고, 이미 찼으면(다른 곳에서 넣음) 칸을 그대로 둔다.
 * 둘 다 대기에서 뺀다. 실패하면 대기를 그대로 두고 알림만 붙인다
 */
async function applyClubPending(
  graph: Graph,
  loc: IStoreLocation,
  year: number,
  roster: IClubRoster,
  r: IClubRosterRead,
  pending: IClubMember[],
  pendingItem: IDriveItem | undefined,
  quiet?: boolean
): Promise<{ pending: IClubMember[]; pendingItem: IDriveItem | undefined; r: IClubRosterRead; warnings: string[] }> {
  const rowOf = (m: IClubMember): { club: string } | undefined => r.rows.find((x) => x.id === m.id && sameStudentName(x, m.name));
  const ready = pending.filter((m) => !!rowOf(m));
  if (!ready.length) return { pending, pendingItem, r, warnings: [] };
  const fill = ready.filter((m) => !rowOf(m)!.club);
  try {
    if (fill.length) await roster.write(r, r.members.concat(fill), { skipMissing: true });
    const rest = pending.filter((m) => ready.indexOf(m) < 0);
    await writeClubPending(graph, loc, year, pendingItem, rest);
    const item = await itemAt(graph, loc, clubPendingPath(year)).catch(() => pendingItem);
    const again = await roster.read();
    const n = fill.map((m) => m.id).filter((x, i, a) => a.indexOf(x) === i).length;
    return { pending: rest, pendingItem: item, r: again, warnings: n ? [`대기 중이던 학생 ${n}명의 동아리를 학생 시트 동아리 칸에 넣었습니다.`] : [] };
  } catch (e) {
    return { pending, pendingItem, r, warnings: quiet ? [] : [`대기 중인 동아리를 학생 시트에 넣지 못했습니다(다음에 다시 해 봅니다). ${friendlyError(e)}`] };
  }
}

/** 'try'로 대기 넣기를 이번 창에서 해 본 것(같은 대기를 여러 번 쓰지 않게) */
const pendingTried: { [k: string]: true } = {};

/**
 * 지금 명단 학년도: 학생은 '학생' 시트 동아리 칸, 동아리 목록은 앱 설정 폴더 파일.
 * 대기(학생 시트에 줄이 없던 학생의 동아리)도 읽고, applyPending이면 그 학생 줄이 생긴 것은 동아리 칸에 넣는다
 * (칸이 이미 차 있으면 칸이 이김). 'try'면 이번 창에서 그 대기로 한 번만 해 보고 못 해도 알리지 않는다.
 * 넣지 않은(읽기만 하는) 경우에도 줄이 생긴 대기 학생은 결과 list에 동아리로 보인다(칸에는 쓰지 않음).
 * 앱 설정 폴더의 그 학년도 학생 동아리 편성 파일에만 있는 학생은 fileOnly로 알린다(한 번 가져온 파일이면 알리지 않음)
 */
async function readClubsFromRoster(graph: Graph, loc: IStoreLocation, year: number, roster: IClubRoster, applyPending: boolean | 'try'): Promise<IClubData> {
  const [d, r0, pend, file, imported] = await Promise.all([
    readClubDir(graph, loc, year),
    roster.read(),
    readClubPending(graph, loc, year).then(
      (x) => ({ ...x, error: undefined as string | undefined }),
      (e) => ({ members: [] as IClubMember[], item: undefined as IDriveItem | undefined, error: friendlyError(e) })
    ),
    itemAt(graph, loc, clubMemberPath(year)).catch(() => undefined),
    readImported(graph, loc, year).catch(() => ({ sig: undefined as string | undefined, item: undefined as IDriveItem | undefined }))
  ]);
  const warnings = d.warnings.concat(r0.warnings);
  if (pend.error) warnings.push(`동아리 대기 파일을 읽지 못했습니다(${pend.error}). 학생 시트에 없는 학생의 동아리는 지금 저장할 수 없습니다.`);
  const rowOf = (rows: IClubRosterRead['rows'], m: IClubMember): IClubRosterRead['rows'][number] | undefined => rows.find((x) => x.id === m.id && sameStudentName(x, m.name));
  const readyIds = (rows: IClubRosterRead['rows']): string =>
    pend.members
      .filter((m) => !!rowOf(rows, m))
      .map((m) => `${m.id}|${m.club}`)
      .sort()
      .join(',');
  let doApply = applyPending === true;
  if (applyPending === 'try' && pend.members.length) {
    const ids = readyIds(r0.rows);
    const key = `${loc.driveId}|${year}|${ids}`;
    if (ids && !pendingTried[key]) {
      pendingTried[key] = true;
      doApply = true;
    }
  }
  const applied =
    pend.members.length && doApply && r0.col >= 0
      ? await applyClubPending(graph, loc, year, roster, r0, pend.members, pend.item, applyPending === 'try')
      : { pending: pend.members, pendingItem: pend.item, r: r0, warnings: [] as string[] };
  const { pending, pendingItem, r } = applied;
  warnings.push(...applied.warnings);
  // 대기 학생 나누기: 줄이 생겼는데 칸이 빈 학생(읽기만 할 때 결과에 보임), 같은 학번에 이름이 다른 줄만 있는 학생(대기에 둠)
  const virtual = pending.filter((m) => {
    const row = rowOf(r.rows, m);
    return !!row && !row.club;
  });
  const pendingMismatch = pending.filter((m) => !rowOf(r.rows, m) && r.rows.some((x) => x.id === m.id));
  const waiting = pending.filter((m) => !rowOf(r.rows, m) && pendingMismatch.indexOf(m) < 0);
  if (waiting.length) warnings.push(clubPendingText(waiting));
  if (pendingMismatch.length) warnings.push(clubPendingMismatchText(pendingMismatch));
  // 앱 설정 폴더의 그 학년도 학생 동아리 편성 파일에만 있는 학생(칸이 빈 학생은 가져오기, 시트에 없는 학생은 수만)
  let fileOnly: IClubMember[] = [];
  let fileOnlyAbsent = 0;
  let fileDiff: IClubMember[] = [];
  if (file) {
    try {
      const list = memberListOf(await readBook(graph, loc, file));
      // 한 번 가져온 같은 내용의 파일이면 다시 알리지 않는다
      const done = !!imported.sig && imported.sig === textHash(memberSig(list));
      const only = done
        ? []
        : list
            .filter((x) => x.id && x.club && !r.members.some((m) => m.id === x.id && sameRecordName(m.name, x.name)))
            .filter((x) => !pending.some((m) => m.id === x.id && sameRecordName(m.name, x.name)));
      fileOnly = only.filter((x) => !!rowOf(r.rows, x));
      // 칸이 찬 학생 가운데 파일 값과 다른 학생(동아리 묶음으로 견줌)
      if (!done) {
        const clubSet = (l: string[]): string =>
          l
            .map((c) => c.replace(/\s/g, ''))
            .filter((c, i, a) => c && a.indexOf(c) === i)
            .sort()
            .join(',');
        const ids: string[] = [];
        list.forEach((x) => {
          if (!x.id || !x.club || !rowOf(r.rows, x) || ids.some((k) => k === `${x.id}|${x.name.replace(/\s/g, '')}`)) return;
          const col = r.members.filter((m) => m.id === x.id && sameRecordName(m.name, x.name)).map((m) => m.club);
          if (!col.length) return;
          const want = list.filter((y) => y.id === x.id && sameRecordName(y.name, x.name)).map((y) => y.club);
          if (clubSet(col) !== clubSet(want)) {
            ids.push(`${x.id}|${x.name.replace(/\s/g, '')}`);
            fileDiff = fileDiff.concat(list.filter((y) => y.id === x.id && sameRecordName(y.name, x.name) && !!y.club));
          }
        });
      }
      fileOnlyAbsent = only
        .filter((x) => !rowOf(r.rows, x))
        .map((m) => m.id)
        .filter((x, i, a) => a.indexOf(x) === i).length;
      const nDiff = fileDiff.map((m) => m.id).filter((x, i, a) => a.indexOf(x) === i).length;
      if (fileOnly.length || nDiff) {
        const n = fileOnly.map((m) => m.id).filter((x, i, a) => a.indexOf(x) === i).length;
        warnings.push(
          `앱 설정 폴더의 ${year}학년도 학생 동아리 편성 파일에 학생 시트 동아리 칸이 빈 학생 ${n}명의 동아리가 있습니다${
            nDiff ? `(칸과 파일이 다른 학생 ${nDiff}명)` : ''
          }. 관리 › 학기 중 다시 올리기의 '동아리 칸으로 가져오기'로 한 번에 옮길 수 있습니다.`
        );
      }
    } catch (e) {
      warnings.push(`앱 설정 폴더의 ${year}학년도 학생 동아리 편성 파일을 읽지 못했습니다. ${friendlyError(e)}`);
    }
  }
  const j = joinClubs(r.members.concat(virtual), d.dir);
  if (j.unknown.length) warnings.push(`동아리 목록에 없는 동아리(담당 교사 없이 보임): ${more(j.unknown)}`);
  return {
    list: j.list,
    dir: d.dir,
    members: r.members,
    warnings,
    unread: d.unread,
    legacy: !d.item,
    listItem: d.item,
    roster,
    rosterBase: r,
    pending,
    pendingItem,
    pendingError: pend.error,
    fileOnly,
    fileOnlyAbsent,
    fileDiff,
    pendingMismatch
  };
}

/**
 * 동아리 목록·학생 동아리 편성 읽기.
 * roster: 학생 통합 자료 '학생' 시트(그 시트의 학년도와 year가 같으면 학생 동아리 편성은 그 시트의 동아리 칸에서 읽음).
 * 다른 학년도(지난 학년도)는 앱 설정 폴더의 학생 동아리 편성 파일을 읽는다. 동아리 목록은 언제나 앱 설정 폴더 파일.
 * 새 파일이 없으면 2.2 이전 '동아리 편성' 한 파일에서 나눠 읽는다(그 파일은 고치지 않음). 읽을 것이 하나도 없으면 undefined.
 * applyPending: 대기 중인 동아리 가운데 학생 줄이 생긴 것을 동아리 칸에 넣는다(동아리를 고치는 화면). 'try'는 이번 창에서 한 번만
 * 해 보고 못 해도 알리지 않는다(우리 반·내보내기). 없으면 쓰지 않고, 줄이 생긴 대기 학생을 결과 list에만 넣어 보인다(API 등 읽기만 하는 곳)
 */
export async function readClubs(
  graph: Graph,
  loc: IStoreLocation,
  year: number,
  roster: IClubRoster | null,
  opts?: { applyPending?: boolean | 'try' }
): Promise<IClubData | undefined> {
  if (roster && roster.year === year) return readClubsFromRoster(graph, loc, year, roster, (opts && opts.applyPending) || false);
  const [li, mi] = await Promise.all([itemAt(graph, loc, clubListPath(year)), itemAt(graph, loc, clubMemberPath(year))]);
  const old = li && mi ? undefined : await itemAt(graph, loc, clubPath(year));
  if (!li && !mi && !old) return undefined;
  const warnings: string[] = [];
  let unread = 0;
  let split: ReturnType<typeof splitClubRows> | undefined;
  if (old) {
    const wb = await readBook(graph, loc, old);
    const ws = wb.getWorksheet(CLUB_SHEET) || wb.worksheets[0];
    const rows = ws ? sheetToRows(ws) : [];
    const parsed = ws ? parseClubs(rows) : { list: [], warnings: [] };
    split = splitClubRows(parsed.list);
    if (!mi) {
      unread += Math.max(0, dataRows(rows) - parsed.list.length);
      if (!li) warnings.push(...parsed.warnings);
    }
    if (!li && split.differ.length) warnings.push(`옛 동아리 편성에 담당 교사가 줄마다 다르게 적힌 동아리(첫 줄을 씀): ${more(split.differ)}`);
  }
  let dir: IClubInfo[] = split && !li ? split.dir : [];
  if (li) {
    const wb = await readBook(graph, loc, li);
    const ws = wb.getWorksheet(CLUB_LIST_SHEET) || wb.worksheets[0];
    const rows = ws ? sheetToRows(ws) : [];
    if (ws && dataRows(rows)) {
      const p = parseClubList(rows);
      dir = p.list;
      unread += p.unread;
      warnings.push(...p.warnings.filter((w) => w.indexOf('빈 줄') < 0));
    }
  }
  let members: IClubMember[] = split && !mi ? split.members : [];
  if (mi) {
    const wb = await readBook(graph, loc, mi);
    const ws = wb.getWorksheet(CLUB_MEMBER_SHEET) || wb.worksheets[0];
    const rows = ws ? sheetToRows(ws) : [];
    if (ws && dataRows(rows)) {
      const p = parseClubs(rows);
      members = p.list.map((r) => ({ id: r.id, name: r.name, club: r.club }));
      unread += Math.max(0, dataRows(rows) - p.list.length);
    }
  }
  const j = joinClubs(members, dir);
  if (j.unknown.length) warnings.push(`동아리 목록에 없는 동아리(담당 교사 없이 보임): ${more(j.unknown)}`);
  return { list: j.list, dir, members, warnings, unread, legacy: !li || !mi, listItem: li, memberItem: mi };
}

/** 학생 정보 폴더(없으면 만듦) */
export async function detailFolder(graph: Graph, loc: IStoreLocation, year: number): Promise<IDriveItem> {
  const rel = `${MYCLASS_DIR}/${yearDir(year)}/${DETAIL_DIR}`;
  const it = await itemAt(graph, loc, rel);
  if (it) return it;
  if (loc.folderId) {
    let parent = await itemAt(graph, loc, `${MYCLASS_DIR}/${yearDir(year)}`);
    if (!parent) {
      let top = await itemAt(graph, loc, MYCLASS_DIR);
      if (!top) top = await graph.createFolderIn(loc.driveId, loc.folderId, MYCLASS_DIR);
      parent = await graph.createFolderIn(loc.driveId, top.id, yearDir(year));
    }
    return graph.createFolderIn(loc.driveId, parent.id, DETAIL_DIR);
  }
  return graph.ensureFolder(loc.driveId, `${loc.path}/${rel}`);
}

/** 관리자 올리기 결과(반마다) */
export interface IImportResult {
  grade: number;
  cls: number;
  count: number;
  /** 파일 저장까지 다 됨 */
  ok: boolean;
  error?: string;
  /** 예전 파일에 있었는데 새 명단에 없는 학생 수(그 학생 줄은 빠지고 상담 기록은 남음) */
  dropped?: number;
  /** 같은 학번인데 이름이 달라 예전 전화·비고·상담 기록을 이어 보여 주지 않는 학생 수(상담 기록은 파일에 남음) */
  renamed?: number;
  /** 새 명단에서 같은 학생을 찾지 못해 담임이 적은 비고(덧붙인 열 포함)를 이어받지 못한 학생 수 */
  lost?: number;
}

/** 번호만 바뀐 같은 학생(예전 줄 → 새 줄) */
interface IMovedStudent {
  from: IStudentDetail;
  to: IStudentDetail;
}

const normName = (s: string): string => (s || '').replace(/\s/g, '');

/**
 * 새 명단 + 예전 파일 → 저장할 학생·상담(학번과 이름이 같을 때만 담임이 적은 값을 이어받음).
 * 번호만 바뀐 학생(같은 반에 그 이름이 양쪽에 한 명뿐이고 생년월일이 어긋나지 않음)은 같은 학생으로 보고 상담 기록의 학번도 새 번호로 고친다.
 * 상담 기록은 지우지 않고 모두 남긴다(화면은 학번+이름이 맞는 기록만 그 학생에게 보여 줌).
 */
export function mergePrevious(
  list: IStudentDetail[],
  prev: { students: IStudentDetail[]; counsels: ICounsel[] } | undefined
): { students: IStudentDetail[]; counsels: ICounsel[]; dropped: number; renamed: number; lost?: number; moved?: IMovedStudent[] } {
  if (!prev) return { students: list, counsels: [], dropped: 0, renamed: 0 };
  const count = (l: IStudentDetail[], name: string): number => l.filter((x) => normName(x.name) === normName(name)).length;
  /** 번호가 바뀐 학생: 예전 줄 → 새 줄(담임이 명단 상태를 정한 줄은 그대로 남기므로 뺀다) */
  const moved: IMovedStudent[] = [];
  list.forEach((s) => {
    if (!normName(s.name) || count(list, s.name) !== 1 || count(prev.students, s.name) !== 1) return;
    const p = prev.students.find((x) => normName(x.name) === normName(s.name)) as IStudentDetail;
    if (p.id !== s.id && !p.mark && (!p.birth || !s.birth || p.birth === s.birth)) moved.push({ from: p, to: s });
  });
  const movedFrom = (p: IStudentDetail): boolean => moved.some((m) => m.from === p);
  const students = list.map((s) => {
    const mv = moved.find((m) => m.to === s);
    const p = mv ? mv.from : prev.students.find((x) => x.id === s.id && normName(x.name) === normName(s.name));
    if (!p) return s;
    // 담임이 덧붙인 열(extra)도 이어받는다
    return { ...s, birth: s.birth || p.birth, phone: s.phone || p.phone, parentPhone: s.parentPhone || p.parentPhone, note: s.note || p.note, mark: s.mark || p.mark, ...(s.extra || p.extra ? { extra: s.extra || p.extra } : {}) };
  });
  // 담임이 '반에서 빼기·남기기'를 정한 줄은 새 명단에 없어도 남긴다(다시 올려도 담임 결정이 사라지지 않게)
  const inNew = (p: IStudentDetail): boolean => list.some((s) => s.id === p.id && normName(s.name) === normName(p.name));
  prev.students.filter((p) => !!p.mark && !inNew(p)).forEach((p) => students.push(p));
  students.sort((a, b) => a.num - b.num);
  const counsels = prev.counsels.map((c) => {
    const mv = moved.find((m) => m.from.id === c.id && normName(m.from.name) === normName(c.name));
    return mv ? { ...c, id: mv.to.id } : c;
  });
  const dropped = prev.students.filter((p) => !p.mark && !movedFrom(p) && !list.some((s) => s.id === p.id)).length;
  const renamed = prev.students.filter((p) => !movedFrom(p) && list.some((s) => s.id === p.id && normName(s.name) !== normName(p.name))).length;
  const lost = prev.students.filter((p) => !p.mark && !movedFrom(p) && !inNew(p) && !!(p.note || p.extra)).length;
  return { students, counsels, dropped, renamed, lost, moved };
}

/** 출결 기록 시트 이름(attend.ts의 ATTEND_SHEET와 같음. 이 파일은 편의 기능 API도 쓰므로 출결 코드를 불러오지 않는다) */
const ATTEND_SHEET = '출결';
interface IMovedId {
  from: { id: string; name: string };
  to: { id: string };
}
/** 번호가 바뀐 학생: '출결' 시트에서 예전 학번·이름이 모두 같은 줄의 학번만 새 번호로 고친다(상담 기록과 같게, R4E-3) */
function moveAttendRows(sheets: ISheetRows[], moved: IMovedId[]): ISheetRows[] {
  if (!moved.length) return sheets;
  return sheets.map((x) => {
    const head = x.name === ATTEND_SHEET ? x.rows.filter((r) => r.some((v) => String(v || '').trim()))[0] : undefined;
    const col = (h: string): number => (head || []).map((v) => String(v || '').trim()).indexOf(h);
    const id = col('학번');
    const name = col('이름');
    if (id < 0 || name < 0) return x;
    return {
      ...x,
      rows: x.rows.map((r) => {
        const mv = moved.filter((m) => m.from.id === String(r[id] || '').trim() && normName(m.from.name) === normName(String(r[name] || '')))[0];
        return mv ? r.map((v, i) => (i === id ? mv.to.id : v)) : r;
      })
    };
  });
}

const asMoved = (m: INumberMove): IMovedId[] => m.names.map((name) => ({ from: { id: m.from, name }, to: { id: m.to } }));

/**
 * 관리자: 전체 학생 상세 → 반 파일로 나눠 저장한다(파일 권한은 관리자가 화면을 열 때 classFileLock이 담임·관리자로 맞춤).
 * 반마다 예전 파일의 상담·출결 기록과 생년월일, 담임이 적은 전화·비고·명단 상태를 이어받는다(학번·이름이 같고 새 칸이 비었을 때만).
 * 예전 파일을 읽지 못하면(일시 오류) 상담 기록을 지우지 않게 그 반은 건너뛴다.
 */
export async function importDetails(o: {
  graph: Graph;
  loc: IStoreLocation;
  year: number;
  classes: { grade: number; cls: number; list: IStudentDetail[] }[];
  onStep?: (done: number, total: number) => void;
}): Promise<{ results: IImportResult[] }> {
  const { graph, loc, year } = o;
  await detailFolder(graph, loc, year);
  const out: IImportResult[] = [];
  let i = 0;
  for (const c of o.classes) {
    if (o.onStep) o.onStep(i, o.classes.length);
    i++;
    let prev: DetailRead;
    try {
      prev = await readDetail(graph, loc, year, c.grade, c.cls);
    } catch (e) {
      out.push({ grade: c.grade, cls: c.cls, count: c.list.length, ok: false, error: `예전 파일을 읽지 못해 상담 기록을 지우지 않도록 건너뛰었습니다. 다시 해 주세요. (${friendlyError(e)})` });
      continue;
    }
    if (prev.state === 'denied') {
      out.push({ grade: c.grade, cls: c.cls, count: c.list.length, ok: false, error: "예전 파일을 열 권한이 없어 건너뛰었습니다. 앱 설정 폴더 › 우리 반 › 학생 정보 폴더의 권한을 확인해 주세요." });
      continue;
    }
    // 앱이 읽지 못하는 줄(담임이 고친 줄 등)이 있으면 그 줄이 지워지지 않게 건너뛴다(R1C-8: 담임 저장·학기 중 다시 올리기와 같은 규칙)
    if (prev.state === 'ok' && prev.unread) {
      out.push({ grade: c.grade, cls: c.cls, count: c.list.length, ok: false, error: DETAIL_UNREAD_STOP(prev.unread, prev.unreadWhere) });
      continue;
    }
    const m = mergePrevious(c.list, prev.state === 'ok' ? prev : undefined);
    try {
      // 읽은 판일 때만 덮어씀: 그사이 담임이 상담 기록을 저장했으면 지우지 않게 실패로 알림. 다른 시트는 그대로 둔다
      await saveDetail(graph, loc, year, c.grade, c.cls, m.students, m.counsels, prev.state === 'ok' ? prev.item : undefined, prev.state === 'ok' ? { others: moveAttendRows(prev.others || [], m.moved || []) } : undefined);
    } catch (e) {
      out.push({ grade: c.grade, cls: c.cls, count: c.list.length, ok: false, error: friendlyError(e) });
      continue;
    }
    out.push({ grade: c.grade, cls: c.cls, count: m.students.length, ok: true, dropped: m.dropped || undefined, renamed: m.renamed || undefined, lost: m.lost || undefined });
  }
  if (o.onStep) o.onStep(o.classes.length, o.classes.length);
  return { results: out };
}

/** 번호만 바뀐 학생(같은 반): 예전 학번 → 새 학번. names = 그 학생을 적은 이름들(학생 시트 이름·정식 이름) */
export interface INumberMove {
  grade: number;
  cls: number;
  from: string;
  to: string;
  names: string[];
}

/**
 * 같은 학년도 '학생' 시트 두 벌(바꾸기 전·뒤)에서 번호만 바뀐 학생을 찾는다(R5B-1).
 * 그 이름이 그 학년에 두 벌 모두 한 명뿐이고 반이 같을 때만(동명이인은 누구인지 알 수 없어 옮기지 않는다).
 * unsure = 이름은 같은데 동명이인이거나 반이 바뀌어 옮기지 않는 학생(to는 비움). 다른 반 동명이인만 번호가 바뀌고 자기 반은 그대로면 넣지 않는다(R6B-2)
 */
export function numberMoves(old: IStudent[], now: IStudent[]): { moves: INumberMove[]; unsure: INumberMove[] } {
  const moves: INumberMove[] = [];
  const unsure: INumberMove[] = [];
  const like = (list: IStudent[], s: IStudent): IStudent[] => list.filter((x) => x.grade === s.grade && sameStudentNames(x, s));
  old.forEach((s) => {
    const from = toStudentId(s);
    const was = like(old, s);
    const next = like(now, s);
    // 그 이름의 번호 가운데 없어진 것과 새로 생긴 것이 모두 있어야 번호가 바뀐 것(전출만·전입만이면 아님)
    const missing = (a: IStudent[], b: IStudent[]): boolean => a.some((x) => !b.some((y) => toStudentId(y) === toStudentId(x)));
    if (!missing(was, next) || !missing(next, was)) return;
    // 이 반에서 그 이름의 번호가 그대로면 이 학생은 바뀐 것이 아님
    const here = (l: IStudent[]): IStudent[] => l.filter((x) => x.cls === s.cls);
    if (!missing(here(was), here(next)) && !missing(here(next), here(was))) return;
    const names = [s.name, s.formalName || ''].filter((n) => !!normName(n));
    const one = was.length === 1 && next.length === 1 && like(old, next[0]).length === 1;
    if (one && next[0].cls === s.cls) moves.push({ grade: s.grade, cls: s.cls, from, to: toStudentId(next[0]), names });
    else unsure.push({ grade: s.grade, cls: s.cls, from, to: '', names });
  });
  return { moves, unsure };
}

/**
 * 번호만 바뀐 학생의 반 파일(생년월일·전화·비고, 상담, 출결 기록)을 새 번호로 옮긴다. 다른 줄은 손대지 않고, 파일이 없는 반은 만들지 않는다.
 * 담임이 빼기·남기기를 정한 줄과 그 파일에 같은 이름이 둘 이상인 학생은 옮기지 않는다(mergePrevious와 같은 규칙).
 * moved: 옮긴 학생 수, left: 자료가 있는데 옮기지 않은 학생의 예전 학번, failed: 반마다 실패한 까닭
 */
export async function moveDetailNumbers(o: {
  graph: Graph;
  loc: IStoreLocation;
  year: number;
  moves: INumberMove[];
  unsure: INumberMove[];
  onStep?: (grade: number, cls: number) => void;
}): Promise<{ moved: number; left: string[]; failed: string[] }> {
  const { graph, loc, year } = o;
  const out = { moved: 0, left: [] as string[], failed: [] as string[] };
  const all = o.moves.concat(o.unsure);
  const classes = all.map((m) => `${m.grade}-${m.cls}`).filter((k, i, a) => a.indexOf(k) === i);
  const named = (m: INumberMove, name: string): boolean => m.names.some((n) => normName(n) === normName(name));
  for (const k of classes) {
    const mine = (l: INumberMove[]): INumberMove[] => l.filter((m) => `${m.grade}-${m.cls}` === k);
    const [grade, cls] = k.split('-').map(Number);
    if (o.onStep) o.onStep(grade, cls);
    try {
      const prev = await readDetail(graph, loc, year, grade, cls);
      if (prev.state === 'none') continue;
      if (prev.state === 'denied') throw new Error('반 파일을 열 권한이 없습니다.');
      if (prev.unread) throw new Error(DETAIL_UNREAD_STOP(prev.unread, prev.unreadWhere));
      const others = prev.others || [];
      const has = (m: INumberMove): boolean =>
        prev.students.some((p) => p.id === m.from && named(m, p.name)) ||
        prev.counsels.some((c) => c.id === m.from && named(m, c.name)) ||
        moveAttendRows(others, asMoved(m)).some((x, i) => x.rows.some((r, j) => r !== others[i].rows[j]));
      const go = mine(o.moves).filter((m) => {
        const rows = prev.students.filter((p) => named(m, p.name));
        return has(m) && rows.length < 2 && !rows.some((p) => !!p.mark || p.id !== m.from);
      });
      mine(all).forEach((m) => go.indexOf(m) < 0 && has(m) && out.left.push(m.from));
      if (!go.length) continue;
      const to = (id: string, name: string): string => (go.filter((m) => m.from === id && named(m, name))[0] || { to: id }).to;
      const students = prev.students
        .map((p) => {
          const id = to(p.id, p.name);
          return id === p.id ? p : { ...p, id, num: Number(id.slice(3)) };
        })
        .sort((a, b) => a.num - b.num);
      const counsels = prev.counsels.map((c) => ({ ...c, id: to(c.id, c.name) }));
      await saveDetail(graph, loc, year, grade, cls, students, counsels, prev.item, { others: moveAttendRows(others, ([] as IMovedId[]).concat(...go.map(asMoved))) });
      out.moved += go.length;
    } catch (e) {
      out.failed.push(`${k}(${friendlyError(e)})`);
    }
  }
  return out;
}

export async function parseDetailUpload(name: string, data: ArrayBuffer): Promise<{ list: IStudentDetail[]; warnings: string[] }> {
  const wb = await loadWorkbook(name, data);
  const ws = wb.getWorksheet(DETAIL_SHEET) || wb.worksheets[0];
  if (!ws) throw new Error('엑셀에 시트가 없습니다.');
  return parseStudentDetails(sheetToRows(ws));
}

export async function parseClubUpload(name: string, data: ArrayBuffer): Promise<{ list: IClubRow[]; warnings: string[] }> {
  const wb = await loadWorkbook(name, data);
  const ws = wb.getWorksheet(CLUB_SHEET) || wb.worksheets[0];
  if (!ws) throw new Error('엑셀에 시트가 없습니다.');
  return parseClubs(sheetToRows(ws));
}

/** 새 학년도 바꾸기가 반별 학생 상세를 쓸 때 쓰는 함수(setDetailWriter에 등록) */
export function makeDetailWriter(graph: Graph, loc: IStoreLocation): (year: number, grade: number, cls: number, headers: string[], rows: string[][]) => Promise<{ lost?: number }> {
  return async (year: number, grade: number, cls: number, headers: string[], rows: string[][]): Promise<{ lost?: number }> => {
    const list = parseStudentDetails([headers, ...rows]).list.filter((s) => s.grade === grade && s.cls === cls);
    if (!list.length) throw new Error('학생 줄을 읽지 못했습니다.');
    const { results } = await importDetails({ graph, loc, year, classes: [{ grade, cls, list }] });
    const r = results[0];
    if (!r || !r.ok) throw new Error((r && r.error) || '저장하지 못했습니다.');
    return { lost: r.lost };
  };
}

// ---------------------------------------------------------------- 학기 중 다시 올리기(1.77.0): 올린 학생만 합치기

export interface IMergeDetailResult {
  grade: number;
  cls: number;
  ok: boolean;
  error?: string;
  changes: IDetailChange[];
}

/**
 * 올린 학생만 반 파일에 더하거나 고친다(다른 학생·상담 기록·담임이 정한 명단 상태는 그대로).
 * 반마다 새로 읽어 합친 뒤 읽은 판(eTag)일 때만 저장한다. dryRun이면 읽고 합쳐 보기만 한다(미리 보기).
 */
export async function mergeDetails(o: {
  graph: Graph;
  loc: IStoreLocation;
  year: number;
  list: IStudentDetail[];
  dryRun?: boolean;
  onStep?: (done: number, total: number) => void;
  /** 학생 통합 자료 '학생' 시트 명단: 비고의 정식 이름으로 적은 학생도 같은 학생으로 합친다(9회차 R9F-6) */
  roster?: IStudent[];
}): Promise<IMergeDetailResult[]> {
  const { graph, loc, year } = o;
  const groups = splitByClass(o.list);
  if (!o.dryRun && groups.length) await detailFolder(graph, loc, year);
  const out: IMergeDetailResult[] = [];
  let i = 0;
  for (const g of groups) {
    if (o.onStep) o.onStep(i, groups.length);
    i++;
    let prev: DetailRead;
    try {
      prev = await readDetail(graph, loc, year, g.grade, g.cls);
    } catch (e) {
      out.push({ grade: g.grade, cls: g.cls, ok: false, error: `지금 학생 정보 파일을 읽지 못해 건너뛰었습니다. 다시 해 주세요. (${friendlyError(e)})`, changes: [] });
      continue;
    }
    if (prev.state === 'denied') {
      out.push({ grade: g.grade, cls: g.cls, ok: false, error: "지금 학생 정보 파일을 열 권한이 없어 건너뛰었습니다. 앱 설정 폴더 › 우리 반 › 학생 정보 폴더의 권한을 확인해 주세요.", changes: [] });
      continue;
    }
    if (prev.state === 'ok' && prev.unread) {
      out.push({
        grade: g.grade,
        cls: g.cls,
        ok: false,
        error: DETAIL_UNREAD_STOP(prev.unread, prev.unreadWhere),
        changes: []
      });
      continue;
    }
    const m = mergeDetailList(prev.state === 'ok' ? prev.students : [], g.list, o.roster);
    const work = m.changes.some((c) => c.kind === 'add' || c.kind === 'update');
    if (o.dryRun || !work) {
      out.push({ grade: g.grade, cls: g.cls, ok: true, changes: m.changes });
      continue;
    }
    try {
      await saveDetail(graph, loc, year, g.grade, g.cls, m.students, prev.state === 'ok' ? prev.counsels : [], prev.state === 'ok' ? prev.item : undefined, prev.state === 'ok' ? { others: prev.others } : undefined);
      out.push({ grade: g.grade, cls: g.cls, ok: true, changes: m.changes });
    } catch (e) {
      out.push({ grade: g.grade, cls: g.cls, ok: false, error: friendlyError(e), changes: m.changes });
    }
  }
  if (o.onStep) o.onStep(groups.length, groups.length);
  return out;
}

/** 파일 하나 쓰기: 읽은 판(eTag)일 때만 덮어쓰고, 없던 파일은 새로 만든다(그사이 생겼으면 덮지 않음) */
async function writeGuarded(graph: Graph, loc: IStoreLocation, rel: string, label: string, base: IDriveItem | undefined, buf: ArrayBuffer): Promise<void> {
  if (base) {
    if (!base.eTag) throw new Error(`${label} 파일의 버전 정보(eTag)를 받지 못해 덮어쓰지 않았습니다. 다시 해 주세요.`);
    // saveDetail과 같은 틀(R16C-3)
    const r = await putIfSame(graph, loc.driveId, base.id, buf, base.eTag, (now) => sameBookContent(now, buf));
    if (r === PUT_CONFLICT) throw new Error(`그사이 다른 곳에서 ${label} 파일을 고쳤습니다. 다시 해 주세요.`);
    return;
  }
  try {
    if (loc.folderId) await graph.uploadIn(loc.driveId, loc.folderId, rel, buf, 'fail');
    else await graph.upload(loc.driveId, `${loc.path}/${rel}`, buf, 'fail');
  } catch (e) {
    if (isStatus(e, 409)) throw new Error(`그사이 ${label} 파일이 만들어졌습니다. 다시 해 주세요.`);
    throw e;
  }
}

export const clubListBook = (dir: IClubInfo[]): Promise<ArrayBuffer> => textWorkbook([{ name: CLUB_LIST_SHEET, rows: clubListRows(dir), widths: [20, 16, 30, 16] }]);
export const clubMemberBook = (members: IClubMember[]): Promise<ArrayBuffer> => textWorkbook([{ name: CLUB_MEMBER_SHEET, rows: clubMemberRows(members), widths: [8, 10, 20] }]);

/**
 * 동아리 목록·학생 동아리 편성 저장. 바뀐 파일(또는 아직 없는 파일)만 쓴다.
 * 학생 통합 자료에서 읽은 학년도(cur.roster)면 학생 동아리 편성은 '학생' 시트 동아리 칸에 쓰고 파일은 만들지 않는다.
 * 그때 동아리 목록을 먼저 쓰고(칸에 쓴 동아리가 목록에 없는 때가 없게) 학생 칸을 쓴다. 학생 시트에 아직 줄이 없는 학생은
 * 대기 파일에 두고(줄이 생기면 저절로 넣음), 학번은 있는데 이름이 다른 학생은 넣지 않고 알린다. 다른 학생은 그대로 저장한다.
 * 2.2 이전 '동아리 편성' 파일은 건드리지 않는다(새 두 파일이 생기면 앱은 그 파일을 읽지 않음).
 */
export async function writeClubFiles(
  graph: Graph,
  loc: IStoreLocation,
  year: number,
  cur: IClubData | undefined,
  dir: IClubInfo[],
  members: IClubMember[]
): Promise<IClubSave> {
  const same = (a: string[][], b: string[][]): boolean => JSON.stringify(a) === JSON.stringify(b);
  if (cur && cur.roster && cur.rosterBase) {
    const plan = planClubCells(cur.rosterBase.rows, members);
    const prevPending = cur.pending || [];
    // 대기에 있던 학생은 넣었거나(학생 줄이 생김) 고치는 화면에서 뺐을 때만 대기에서 뺀다. 이름이 달라 넣지 못한 학생은 대기에 그대로 둔다
    const keepWaiting = (mismatch: IClubMember[]): IClubMember[] =>
      mismatch.filter((m) => prevPending.some((p) => p.id === m.id && sameRecordName(p.name, m.name) && p.club === m.club));
    const pendingChanged = memberSig(plan.missing.concat(keepWaiting(plan.mismatch))) !== memberSig(prevPending);
    if (pendingChanged && cur.pendingError) throw new Error(`동아리 대기 파일을 읽지 못해 학생 시트에 없는 학생의 동아리를 저장하지 않았습니다(${cur.pendingError}). 다시 해 주세요.`);
    // 동아리 열이 없으면 목록도 쓰지 않고 멈춘다(write가 알기 쉬운 오류를 냄)
    if (cur.rosterBase.col < 0) await cur.roster.write(cur.rosterBase, members, { skipMissing: true });
    // 동아리 목록을 먼저 쓴다(새 동아리를 칸에 넣었는데 목록에 없는 때가 없게)
    if (!cur.listItem ? dir.length > 0 : !same(clubListRows(dir), clubListRows(cur.dir)))
      await writeGuarded(graph, loc, clubListPath(year), '동아리 목록', cur.listItem, await clubListBook(dir));
    const w = await cur.roster.write(cur.rosterBase, members, { skipMissing: true });
    if (pendingChanged) await writeClubPending(graph, loc, year, cur.pendingItem, w.missing.concat(keepWaiting(w.mismatch)));
    return { pending: w.missing, skipped: w.mismatch, dupIds: w.dupIds };
  }
  if (!cur || !cur.listItem || !same(clubListRows(dir), clubListRows(cur.dir)))
    await writeGuarded(graph, loc, clubListPath(year), '동아리 목록', cur ? cur.listItem : undefined, await clubListBook(dir));
  if (!cur || !cur.memberItem || !same(clubMemberRows(members), clubMemberRows(cur.members)))
    await writeGuarded(graph, loc, clubMemberPath(year), '학생 동아리 편성', cur ? cur.memberItem : undefined, await clubMemberBook(members));
  return NO_SAVE;
}

/** 저장 결과의 대기·넣지 못한 학생을 요청한 학번으로 좁힌다 */
export function onlyIds(sv: IClubSave, ids: string[]): IClubSave {
  const want = ids.map((x) => String(x || '').trim());
  const mine = (m: IClubMember): boolean => want.indexOf(m.id) >= 0;
  return { pending: sv.pending.filter(mine), skipped: sv.skipped.filter(mine), dupIds: sv.dupIds.filter((id) => want.indexOf(id) >= 0) };
}

/**
 * 동아리 저장 결과를 학생 수로 나눈다(학생 단위, 같은 학번 여러 동아리는 한 명): 동아리 칸에 적음, 대기, 넣지 못함.
 * ids: 이번에 넣거나 고친 학번(빼기만 한 학번은 넣지 않음)
 */
export function clubSaveCounts(sv: IClubSave, ids: string[]): { put: number; pending: number; skipped: number } {
  const uniq = (l: string[]): string[] => l.map((x) => String(x || '').trim()).filter((x, i, a) => x && a.indexOf(x) === i);
  const all = uniq(ids);
  const pending = uniq(sv.pending.map((m) => m.id)).filter((id) => all.indexOf(id) >= 0);
  const skipped = uniq(sv.skipped.map((m) => m.id)).filter((id) => all.indexOf(id) >= 0 && pending.indexOf(id) < 0);
  return { put: all.length - pending.length - skipped.length, pending: pending.length, skipped: skipped.length };
}

/** 나눈 수에 맞는 알림 색: 못 넣음이 있으면 오류, 대기만 있으면 주의, 모두 적었으면 성공 */
export function clubSaveTone(c: { put: number; pending: number; skipped: number }): 'success' | 'warning' | 'error' {
  return c.skipped ? 'error' : c.pending ? 'warning' : 'success';
}

/** '동아리 칸에 적음 N명, 대기 N명, 못 넣음 N명'(0인 것은 뺌, 적음은 늘 보임) */
export function clubSaveCountText(c: { put: number; pending: number; skipped: number }): string {
  return [`동아리 칸에 적음 ${c.put}명`, c.pending ? `대기 ${c.pending}명` : '', c.skipped ? `못 넣음 ${c.skipped}명` : ''].filter((x) => x).join(', ');
}

/** 미리 보기: 저장하면 대기에 둘 학생·넣지 못할 학생(파일 모드는 없음) */
function previewSave(cur: IClubData | undefined, members: IClubMember[]): IClubSave {
  if (!cur || !cur.rosterBase) return NO_SAVE;
  const p = planClubCells(cur.rosterBase.rows, members);
  return { pending: p.missing, skipped: p.mismatch, dupIds: p.dupIds };
}

/** 지금 편성 + 대기 중인 학생(고칠 때 대기 학생도 함께 본다) */
const withPending = (cur: IClubData | undefined): IClubMember[] => (cur ? cur.members.concat(cur.pending || []) : []);

const UNREAD_STOP = (n: number): string =>
  `지금 동아리 목록·학생 동아리 편성 파일에 앱이 읽지 못하는 줄(학번·동아리명이 빈 줄)이 ${n}줄 있어, 그 줄이 지워지지 않도록 저장하지 않습니다. 파일을 열어 그 줄을 고쳐 주세요.`;

/**
 * 학생 몇 명의 동아리만 넣기·빼기·바꾸기(2.3.0, 관리센터). 담당 교사·수업 위치는 동아리 목록에서 붙는다.
 * dryRun이면 미리 보기만. 다른 학생 줄은 그대로.
 */
export async function editClubs(
  graph: Graph,
  loc: IStoreLocation,
  year: number,
  edits: IClubEdit[],
  roster: IClubRoster | null,
  dryRun?: boolean
): Promise<{ changes: IClubEditChange[]; newClubs: string[]; saved: boolean } & IClubSave> {
  const cur = await readClubs(graph, loc, year, roster, { applyPending: !dryRun });
  if (cur && cur.unread) throw new Error(UNREAD_STOP(cur.unread));
  const dir = cur ? cur.dir : [];
  // 동아리 이름 칸의 쉼표는 여러 동아리로 나눠 읽으므로(cleanClubs) 따로 막지 않는다
  const m = applyClubEdits(withPending(cur), dir, edits);
  const work = m.changes.some((c) => c.kind === 'add' || c.kind === 'update');
  if (dryRun || !work) return { changes: m.changes, newClubs: m.newClubs, saved: false, ...(work ? onlyIds(previewSave(cur, m.members), edits.map((e) => e.id)) : NO_SAVE) };
  // 목록에 없는 동아리는 목록에 새 줄로(담당 교사·수업 위치는 비워 두고 관리자가 채움)
  const nextDir = dir.concat(m.newClubs.map((club) => ({ club, teachers: [], place: '' })));
  const sv = await writeClubFiles(graph, loc, year, cur, nextDir, m.members);
  // 결과의 대기·넣지 못한 학생은 이번에 고친 학번만(전에 대기에 있던 다른 학생까지 이번 일로 알리지 않게)
  return { changes: m.changes, newClubs: m.newClubs, saved: true, ...onlyIds(sv, edits.map((e) => e.id)) };
}

/**
 * 학기 중 다시 올리기: 올린 학생의 동아리 줄만 바꾸고(동아리 이름만 비교), 올린 동아리 목록 줄만 더하거나 고친다.
 * 읽은 판(eTag)일 때만 덮어씀. dryRun이면 합쳐 보기만
 */
export async function mergeClubs(
  graph: Graph,
  loc: IStoreLocation,
  year: number,
  upload: IClubRow[],
  roster: IClubRoster | null,
  dryRun?: boolean,
  clubList: IClubInfo[] = []
): Promise<{ changes: IClubChange[]; dirChanges: IClubDirChange[]; total: number; saved: boolean } & IClubSave> {
  const cur = await readClubs(graph, loc, year, roster, { applyPending: !dryRun });
  if (cur && cur.unread) throw new Error(UNREAD_STOP(cur.unread));
  // 학생 줄 동아리 칸의 '미술부, 축구부'는 두 동아리로 나눠 받는다(학생 시트와 같게). 쉼표는 동아리 목록 이름에서만 막는다
  upload = ([] as IClubRow[]).concat(...upload.map((r) => splitClubCell(r.club).map((club) => ({ ...r, club }))));
  const bad = badClubNames(clubList.map((c) => c.club));
  if (bad.length) throw new Error(clubNameError(bad));
  const dirM = mergeClubDir(cur ? cur.dir : [], clubList, upload);
  const bare = (l: { id: string; name: string; club: string }[]): IClubRow[] => l.map((r) => ({ id: r.id, name: r.name, club: canonicalClub(dirM.dir, r.club).club, teachers: [] }));
  const m = mergeClubList(bare(withPending(cur)), bare(upload));
  const work = m.changes.some((c) => c.kind === 'add' || c.kind === 'update') || dirM.changes.some((c) => c.kind !== 'same');
  const next = m.list.map((r) => ({ id: r.id, name: r.name, club: r.club }));
  if (dryRun || !work) return { changes: m.changes, dirChanges: dirM.changes, total: m.list.length, saved: false, ...(work ? onlyIds(previewSave(cur, next), upload.map((r) => r.id)) : NO_SAVE) };
  const sv = await writeClubFiles(graph, loc, year, cur, dirM.dir, next);
  return { changes: m.changes, dirChanges: dirM.changes, total: m.list.length, saved: true, ...onlyIds(sv, upload.map((r) => r.id)) };
}

/**
 * 앱 설정 폴더의 그 학년도 학생 동아리 편성 파일에만 있는 학생(동아리 칸이 빈 학생)을 학생 시트 동아리 칸으로 가져온다.
 * 한 번만 한다: 가져온 뒤 그 파일 내용의 지문을 '동아리 칸으로 옮김.json'에 남겨, 같은 파일로는 다시 알리거나 가져오지 않는다
 * (관리자가 일부러 비운 칸을 되살리지 않게). 학생 시트에 줄이 없는 학생은 수만 한 번 알린다(absent). 파일은 지우지 않는다
 */
export async function importClubFile(
  graph: Graph,
  loc: IStoreLocation,
  year: number,
  roster: IClubRoster,
  /** true면 칸과 파일이 다른 학생(fileDiff)도 파일 값으로 바꾼다(관리자가 고름). 기본은 빈 칸만 */
  takeDiff?: boolean
): Promise<{ added: number; replaced: number; skipped: IClubMember[]; dupIds: string[]; absent: number }> {
  const cur = await readClubs(graph, loc, year, roster, { applyPending: true });
  if (!cur || !cur.roster || !cur.rosterBase) throw new Error(`${year}학년도 동아리는 학생 시트 동아리 칸에 두지 않습니다(가져올 것 없음).`);
  const fileOnly = cur.fileOnly || [];
  const absent = cur.fileOnlyAbsent || 0;
  const diff = takeDiff ? cur.fileDiff || [] : [];
  if (!fileOnly.length && !absent && !diff.length) return { added: 0, replaced: 0, skipped: [], dupIds: [], absent: 0 };
  // 칸이 빈 학생은 가져오고, 고르면 칸과 파일이 다른 학생도 파일 값으로(그 학생의 칸 값은 뺌)
  const add = fileOnly.filter((m) => !cur.members.some((x) => x.id === m.id && sameRecordName(x.name, m.name)));
  const diffKey = (m: IClubMember): boolean => diff.some((d) => d.id === m.id && sameRecordName(d.name, m.name));
  const base = cur.members.filter((m) => !diffKey(m));
  const none: { missing: IClubMember[]; mismatch: IClubMember[]; dupIds: string[] } = { missing: [], mismatch: [], dupIds: [] };
  const w = add.length || diff.length ? await cur.roster.write(cur.rosterBase, base.concat(add, diff), { skipMissing: true }) : none;
  const skipped = w.missing.concat(w.mismatch).filter((m) => add.indexOf(m) >= 0 || diff.indexOf(m) >= 0);
  const uniq = (l: IClubMember[]): number => l.map((m) => m.id).filter((x, i, a) => a.indexOf(x) === i).length;
  // 가져왔다는 표시(지문만, 이름은 남기지 않음)
  await markClubFileImported(graph, loc, year);
  return { added: add.length - skipped.filter((m) => add.indexOf(m) >= 0).length, replaced: uniq(diff.filter((m) => skipped.indexOf(m) < 0)), skipped, dupIds: w.dupIds, absent };
}

/** 앱 설정 폴더 학생 동아리 편성 파일 내용(학번·이름·동아리) */
function memberListOf(wb: Awaited<ReturnType<typeof loadWorkbook>>): IClubMember[] {
  const ws = wb.getWorksheet(CLUB_MEMBER_SHEET) || wb.worksheets[0];
  return (ws ? parseClubs(sheetToRows(ws)).list : []).map((x) => ({ id: x.id, name: x.name, club: x.club }));
}

/**
 * 그 학년도 동아리는 이제 학생 시트 동아리 칸이 맞다는 표시를 남긴다('동아리 칸으로 옮김.json'에 앱 설정 폴더 학생 동아리 편성
 * 파일 내용의 지문만). 그 뒤로는 같은 파일로 '동아리 칸으로 가져오기' 알림·단추가 나오지 않는다(지운 칸을 되살리지 않게).
 * 가져오기를 했을 때와, 새 학년도 바꾸기가 그 학년도 동아리 칸을 썼을 때 부른다. 파일이 없거나 이미 같은 표시면 쓰지 않는다(false).
 * 파일은 지우지 않는다
 */
export async function markClubFileImported(graph: Graph, loc: IStoreLocation, year: number): Promise<boolean> {
  const file = await itemAt(graph, loc, clubMemberPath(year));
  if (!file) return false;
  const sig = textHash(memberSig(memberListOf(await readBook(graph, loc, file))));
  const prev = await readImported(graph, loc, year).catch(() => ({ sig: undefined as string | undefined, item: undefined as IDriveItem | undefined }));
  if (prev.sig === sig) return false;
  const item = prev.item || (await itemAt(graph, loc, clubImportedPath(year)));
  const b = utf8Bytes(JSON.stringify({ at: new Date().toISOString(), sig }, undefined, 2));
  await writeGuarded(graph, loc, clubImportedPath(year), '동아리 칸으로 옮김 표시', item, b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) as ArrayBuffer);
  return true;
}

/**
 * 새 학년도 바꾸기 전에 앱 설정 폴더에 옮겨 둘 지난 학년도 동아리: '학생' 시트 동아리 칸 + 앱 설정 폴더 그 학년도 학생 동아리 편성
 * 파일에만 있고 동아리 칸이 빈 학생(읽기의 fileOnly와 같은 기준). 그 파일을 이미 동아리 칸으로 옮겼으면(표시) 칸만.
 * 칸이 모두 비었으면 옮길 것이 없다(있는 파일을 그대로 둠). fileOnly: 파일에서 더한 학생 수
 */
export async function clubSnapshotMembers(
  graph: Graph,
  loc: IStoreLocation,
  year: number,
  rows: IClubSheetRow[]
): Promise<{ members: IClubMember[]; fileOnly: number }> {
  const col = clubMembersOf(rows);
  if (!col.length) return { members: [], fileOnly: 0 };
  const file = await itemAt(graph, loc, clubMemberPath(year));
  if (!file) return { members: col, fileOnly: 0 };
  const [list, imported] = await Promise.all([
    readBook(graph, loc, file).then(memberListOf),
    readImported(graph, loc, year).catch(() => ({ sig: undefined as string | undefined }))
  ]);
  if (imported.sig && imported.sig === textHash(memberSig(list))) return { members: col, fileOnly: 0 };
  const only = list.filter(
    (x) =>
      x.id &&
      x.club &&
      !col.some((m) => m.id === x.id && sameRecordName(m.name, x.name)) &&
      rows.some((r) => r.id === x.id && sameRecordName(r.name, x.name))
  );
  return { members: col.concat(only), fileOnly: only.map((m) => m.id).filter((x, i, a) => a.indexOf(x) === i).length };
}

/** 대기 중인 동아리(학생 시트에 줄이 없던 학생) 읽기. 파일이 없으면 빈 목록, 읽지 못하면 오류 */
export async function readClubPendingList(graph: Graph, loc: IStoreLocation, year: number): Promise<IClubMember[]> {
  return (await readClubPending(graph, loc, year)).members;
}

/** 대기 파일 지금 상태(내용과 항목). 쓰기 전에 읽어 둔다 */
export interface IClubPendingState {
  members: IClubMember[];
  item?: IDriveItem;
}
export async function readClubPendingState(graph: Graph, loc: IStoreLocation, year: number): Promise<IClubPendingState> {
  return readClubPending(graph, loc, year);
}

/** 새 학년도 바꾸기가 바꾼 대기 파일의 되돌리기 정보(보관본이 없으면 바꾸기 전에 파일이 없었던 것: 되돌리면 비움) */
export interface IClubPendingBackup {
  year: number;
  driveId: string;
  /** 대기 파일 */
  targetId: string;
  /** 바꾸기 전 대기 파일 사본 */
  backupId?: string;
  backupName?: string;
}

/**
 * 학생 동아리 편성 전체를 올려 그 학년도 동아리를 통째로 바꿀 때의 대기(writeClubFiles와 같은 규칙):
 * 학생 시트에 줄이 없는 학생(missing)은 올린 값으로 대기에 두고, 대기에 있던 같은 학번은 올린 값으로 바뀐다.
 * 올린 편성에 없는 학번의 대기는 뺀다(편성 전체가 바뀌므로). 학번은 있는데 이름이 다른 학생(mismatch)은 같은 값으로 이미
 * 대기에 있던 것만 남긴다. 바뀌면 쓰기 전에 지금 대기 파일을 '동아리 대기(라벨).json'으로 복사해 두고 그 정보를 돌려준다
 */
export function nextClubPending(prev: IClubMember[], missing: IClubMember[], mismatch: IClubMember[]): IClubMember[] {
  const keep = mismatch.filter((m) => prev.some((p) => p.id === m.id && sameRecordName(p.name, m.name) && p.club === m.club));
  return missing.concat(keep).map((m) => ({ id: m.id, name: m.name, club: m.club }));
}

export async function replaceClubPending(
  graph: Graph,
  loc: IStoreLocation,
  year: number,
  prev: IClubPendingState,
  missing: IClubMember[],
  mismatch: IClubMember[],
  label: string
): Promise<{ pending: IClubMember[]; removed: number; backup?: IClubPendingBackup }> {
  const next = nextClubPending(prev.members, missing, mismatch);
  const removed = prev.members
    .map((m) => m.id)
    .filter((x, i, a) => a.indexOf(x) === i)
    .filter((id) => !next.some((m) => m.id === id)).length;
  if (memberSig(next) === memberSig(prev.members)) return { pending: next, removed: 0 };
  let backupId: string | undefined;
  let backupName: string | undefined;
  if (prev.item) {
    const buf = await graph.downloadItem(prev.item, loc.driveId);
    const name = `동아리 대기(${label}).json`;
    const rel = `${MYCLASS_DIR}/${yearDir(year)}/${name}`;
    const it = loc.folderId ? await graph.uploadIn(loc.driveId, loc.folderId, rel, buf, 'rename') : await graph.upload(loc.driveId, `${loc.path}/${rel}`, buf, 'rename');
    backupId = it && it.id;
    backupName = (it && it.name) || name;
  }
  await writeClubPending(graph, loc, year, prev.item, next);
  const item = await itemAt(graph, loc, clubPendingPath(year));
  return { pending: next, removed, backup: item ? { year, driveId: loc.driveId, targetId: item.id, backupId, backupName } : undefined };
}

/** 되돌리기에서 대기 파일을 비울 때의 내용 */
export function emptyClubPendingBody(): ArrayBuffer {
  const b = utf8Bytes(JSON.stringify({ members: [] }, undefined, 2));
  return b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) as ArrayBuffer;
}

/**
 * 새 학년도 '학생' 시트를 바꾸기 전에, 그 시트 동아리 칸(지난 학년도 편성)을 앱 설정 폴더
 * '우리 반/{학년도}학년도/학생 동아리 편성.xlsx'로 옮겨 둔다(지난 학년도 동아리를 우리 반·내보내기에서 계속 보게).
 * 같은 내용이 이미 있으면 쓰지 않는다. 다른 내용이 있으면 그 파일을 '(바꾸기 전 …)' 이름으로 복사해 둔 뒤 덮어쓴다(지우지 않음).
 */
export async function saveClubSnapshot(graph: Graph, loc: IStoreLocation, year: number, members: IClubMember[], label: string): Promise<{ wrote: boolean; copy?: string }> {
  const item = await itemAt(graph, loc, clubMemberPath(year));
  let copy: string | undefined;
  if (item) {
    const wb = await readBook(graph, loc, item);
    const ws = wb.getWorksheet(CLUB_MEMBER_SHEET) || wb.worksheets[0];
    const now = ws ? parseClubs(sheetToRows(ws)).list.map((r) => ({ id: r.id, name: r.name, club: r.club })) : [];
    if (memberSig(now) === memberSig(members)) return { wrote: false };
    if (now.length) {
      const buf = await graph.downloadItem(item, loc.driveId);
      const name = `학생 동아리 편성(${label}).xlsx`;
      const rel = `${MYCLASS_DIR}/${yearDir(year)}/${name}`;
      const it = loc.folderId ? await graph.uploadIn(loc.driveId, loc.folderId, rel, buf, 'rename') : await graph.upload(loc.driveId, `${loc.path}/${rel}`, buf, 'rename');
      copy = (it && it.name) || name;
    }
  }
  await writeGuarded(graph, loc, clubMemberPath(year), '학생 동아리 편성', item, await clubMemberBook(members));
  return { wrote: true, copy };
}
