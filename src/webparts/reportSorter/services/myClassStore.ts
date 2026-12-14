import { Graph, IDriveItem, friendlyError, isStatus } from './graph';
import { IClubChange, IClubDirChange, IDetailChange, mergeClubDir, mergeClubList, mergeDetailList } from './midYear';
import { IStoreLocation } from './store';
import { IClubEdit, IClubEditChange, IClubMember, applyClubEdits, canonicalClub } from './clubEdit';
import { loadWorkbook, loadExcelJS, sheetToRows } from './excelSplit';
import type { IClubRoster, IClubRosterRead } from './clubRoster';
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
 * 학생 상세 파일은 개인정보라 '학생 정보' 폴더를 관리자만 보게 하고, 반 파일마다 그 반 담임 권한을 더한다(SharePoint REST).
 */

/** 학생 상세 읽기 결과 */
export type DetailRead =
  | { state: 'ok'; students: IStudentDetail[]; counsels: ICounsel[]; item: IDriveItem; warnings: string[]; /** 자료가 있는데 읽지 못한(이름·학번 빈) 줄 수 */ unread?: number }
  /** 아직 파일이 없음(관리자가 올리기 전) */
  | { state: 'none' }
  /** 파일은 있는데 열 권한이 없음 */
  | { state: 'denied' };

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
export async function textWorkbook(sheets: { name: string; rows: string[][]; widths?: number[] }[]): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  for (const s of sheets) {
    const ws = wb.addWorksheet(s.name);
    s.rows.forEach((r, i) => {
      const row = ws.addRow(r);
      row.eachCell((c) => {
        c.numFmt = '@';
      });
      if (i === 0) row.font = { bold: true };
    });
    ws.views = [{ state: 'frozen', ySplit: 1 }];
    (s.widths || []).forEach((w, i) => (ws.getColumn(i + 1).width = w));
  }
  return (await wb.xlsx.writeBuffer()) as ArrayBuffer;
}

/** 머리글(첫 줄) 아래 값이 하나라도 있는 줄 수(앱이 쓴 파일은 머리글이 첫 줄) */
function dataRows(rows: string[][]): number {
  return rows.slice(1).filter((r) => r.some((v) => String(v || '').trim())).length;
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
    const ws = wb.getWorksheet(DETAIL_SHEET) || wb.worksheets[0];
    const rows = ws ? sheetToRows(ws) : [];
    const parsed = ws ? parseStudentDetails(rows) : { list: [], warnings: [] };
    const cs = wb.getWorksheet(COUNSEL_SHEET);
    const unread = Math.max(0, dataRows(rows) - parsed.list.length);
    return { state: 'ok', students: parsed.list, counsels: cs ? parseCounsels(sheetToRows(cs)) : [], item: it, warnings: parsed.warnings, unread };
  } catch (e) {
    if (isStatus(e, 403) || isStatus(e, 401)) return { state: 'denied' };
    throw e;
  }
}

const DETAIL_WIDTHS = [6, 5, 6, 10, 8, 26, 13, 15, 15, 24];
const COUNSEL_WIDTHS = [12, 8, 10, 8, 60, 10];

/** 담임이 고친 학생 정보·상담 기록 저장(같은 파일에 덮어씀: 파일 권한은 그대로) */
/**
 * 학생 상세 저장. base(방금 읽은 파일)를 주면 그 판(eTag)일 때만 덮어쓴다:
 * 그사이 다른 기기·공동 담임이 고쳤으면 412 → '다시 열어 주세요'(남의 상담 기록을 지우지 않게).
 * base가 없으면 경로에 쓴다(관리자 올리기).
 */
export async function saveDetail(
  graph: Graph,
  loc: IStoreLocation,
  year: number,
  grade: number,
  cls: number,
  students: IStudentDetail[],
  counsels: ICounsel[],
  base?: IDriveItem
): Promise<IDriveItem> {
  const buf = await textWorkbook([
    { name: DETAIL_SHEET, rows: detailRows(students), widths: DETAIL_WIDTHS },
    { name: COUNSEL_SHEET, rows: counselRows(counsels), widths: COUNSEL_WIDTHS }
  ]);
  if (base && base.id) {
    if (!base.eTag) throw new Error('학생 정보 파일의 판 정보를 받지 못해 덮어쓰지 않았습니다. 다시 해 주세요.');
    try {
      return await graph.call<IDriveItem>('PUT', `/drives/${loc.driveId}/items/${base.id}/content`, buf, base.eTag ? { 'If-Match': base.eTag } : undefined);
    } catch (e) {
      if (isStatus(e, 412)) throw new Error('그사이 다른 곳에서 학생 정보 파일을 고쳤습니다. 창을 닫고 다시 열어 주세요.');
      throw e;
    }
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
}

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

/** 지금 명단 학년도: 학생은 '학생' 시트 동아리 칸, 동아리 목록은 앱 설정 폴더 파일 */
async function readClubsFromRoster(graph: Graph, loc: IStoreLocation, year: number, roster: IClubRoster): Promise<IClubData> {
  const [d, r] = await Promise.all([readClubDir(graph, loc, year), roster.read()]);
  const warnings = d.warnings.concat(r.warnings);
  const j = joinClubs(r.members, d.dir);
  if (j.unknown.length) warnings.push(`동아리 목록에 없는 동아리(담당 교사 없이 보임): ${more(j.unknown)}`);
  return { list: j.list, dir: d.dir, members: r.members, warnings, unread: d.unread, legacy: !d.item, listItem: d.item, roster, rosterBase: r };
}

/**
 * 동아리 목록·학생 동아리 편성 읽기.
 * roster: 학생 통합 자료 '학생' 시트(그 시트의 학년도와 year가 같으면 학생 동아리 편성은 그 시트의 동아리 칸에서 읽음).
 * 다른 학년도(지난 학년도)는 앱 설정 폴더의 학생 동아리 편성 파일을 읽는다. 동아리 목록은 언제나 앱 설정 폴더 파일.
 * 새 파일이 없으면 2.2 이전 '동아리 편성' 한 파일에서 나눠 읽는다(그 파일은 고치지 않음). 읽을 것이 하나도 없으면 undefined.
 */
export async function readClubs(graph: Graph, loc: IStoreLocation, year: number, roster: IClubRoster | null): Promise<IClubData | undefined> {
  if (roster && roster.year === year) return readClubsFromRoster(graph, loc, year, roster);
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
}

const normName = (s: string): string => (s || '').replace(/\s/g, '');

/**
 * 새 명단 + 예전 파일 → 저장할 학생·상담(학번과 이름이 같을 때만 담임이 적은 값을 이어받음).
 * 상담 기록은 지우지 않고 모두 남긴다(화면은 학번+이름이 맞는 기록만 그 학생에게 보여 줌).
 */
export function mergePrevious(
  list: IStudentDetail[],
  prev: { students: IStudentDetail[]; counsels: ICounsel[] } | undefined
): { students: IStudentDetail[]; counsels: ICounsel[]; dropped: number; renamed: number } {
  if (!prev) return { students: list, counsels: [], dropped: 0, renamed: 0 };
  const students = list.map((s) => {
    const p = prev.students.find((x) => x.id === s.id && normName(x.name) === normName(s.name));
    if (!p) return s;
    return { ...s, phone: s.phone || p.phone, parentPhone: s.parentPhone || p.parentPhone, note: s.note || p.note, mark: s.mark || p.mark };
  });
  // 담임이 '반에서 빼기·남기기'를 정한 줄은 새 명단에 없어도 남긴다(다시 올려도 담임 결정이 사라지지 않게)
  const inNew = (p: IStudentDetail): boolean => list.some((s) => s.id === p.id && normName(s.name) === normName(p.name));
  prev.students.filter((p) => !!p.mark && !inNew(p)).forEach((p) => students.push(p));
  students.sort((a, b) => a.num - b.num);
  const counsels = prev.counsels.slice();
  const dropped = prev.students.filter((p) => !p.mark && !list.some((s) => s.id === p.id)).length;
  const renamed = prev.students.filter((p) => list.some((s) => s.id === p.id && normName(s.name) !== normName(p.name))).length;
  return { students, counsels, dropped, renamed };
}

/**
 * 관리자: 전체 학생 상세 → 반 파일로 나눠 저장한다(1.70.0부터 반별 권한은 걸지 않음: 앱 설정 폴더 권한을 따름).
 * 반마다 예전 파일의 상담 기록과 담임이 적은 전화·비고·명단 상태를 이어받는다(학번·이름이 같고 새 칸이 비었을 때만).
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
      out.push({ grade: c.grade, cls: c.cls, count: c.list.length, ok: false, error: `예전 파일을 읽지 못해 상담 기록을 지우지 않도록 건너뛰었습니다. 다시 해 주세요. (${(e as Error).message})` });
      continue;
    }
    if (prev.state === 'denied') {
      out.push({ grade: c.grade, cls: c.cls, count: c.list.length, ok: false, error: "예전 파일을 열 권한이 없어 건너뛰었습니다. 앱 설정 폴더 › 우리 반 › 학생 정보 폴더의 권한을 확인해 주세요." });
      continue;
    }
    const m = mergePrevious(c.list, prev.state === 'ok' ? prev : undefined);
    try {
      // 읽은 판일 때만 덮어씀: 그사이 담임이 상담 기록을 저장했으면 지우지 않게 실패로 알림
      await saveDetail(graph, loc, year, c.grade, c.cls, m.students, m.counsels, prev.state === 'ok' ? prev.item : undefined);
    } catch (e) {
      out.push({ grade: c.grade, cls: c.cls, count: c.list.length, ok: false, error: (e as Error).message });
      continue;
    }
    out.push({ grade: c.grade, cls: c.cls, count: m.students.length, ok: true, dropped: m.dropped || undefined, renamed: m.renamed || undefined });
  }
  if (o.onStep) o.onStep(o.classes.length, o.classes.length);
  return { results: out };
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
export function makeDetailWriter(graph: Graph, loc: IStoreLocation): (year: number, grade: number, cls: number, headers: string[], rows: string[][]) => Promise<void> {
  return async (year: number, grade: number, cls: number, headers: string[], rows: string[][]): Promise<void> => {
    const list = parseStudentDetails([headers, ...rows]).list.filter((s) => s.grade === grade && s.cls === cls);
    if (!list.length) throw new Error('학생 줄을 읽지 못했습니다.');
    const { results } = await importDetails({ graph, loc, year, classes: [{ grade, cls, list }] });
    const r = results[0];
    if (!r || !r.ok) throw new Error((r && r.error) || '저장하지 못했습니다.');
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
      out.push({ grade: g.grade, cls: g.cls, ok: false, error: `지금 반 파일을 읽지 못해 건너뛰었습니다. 다시 해 주세요. (${friendlyError(e)})`, changes: [] });
      continue;
    }
    if (prev.state === 'denied') {
      out.push({ grade: g.grade, cls: g.cls, ok: false, error: "지금 반 파일을 열 권한이 없어 건너뛰었습니다. 앱 설정 폴더 › 우리 반 › 학생 정보 폴더의 권한을 확인해 주세요.", changes: [] });
      continue;
    }
    if (prev.state === 'ok' && prev.unread) {
      out.push({
        grade: g.grade,
        cls: g.cls,
        ok: false,
        error: `지금 반 파일에 앱이 읽지 못하는 줄(이름·학번이 비었거나 같은 학번 두 번)이 ${prev.unread}줄 있어, 그 줄이 지워지지 않도록 저장하지 않습니다. 반 파일을 열어 그 줄을 고쳐 주세요.`,
        changes: []
      });
      continue;
    }
    const m = mergeDetailList(prev.state === 'ok' ? prev.students : [], g.list);
    const work = m.changes.some((c) => c.kind === 'add' || c.kind === 'update');
    if (o.dryRun || !work) {
      out.push({ grade: g.grade, cls: g.cls, ok: true, changes: m.changes });
      continue;
    }
    try {
      await saveDetail(graph, loc, year, g.grade, g.cls, m.students, prev.state === 'ok' ? prev.counsels : [], prev.state === 'ok' ? prev.item : undefined);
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
    if (!base.eTag) throw new Error(`${label} 파일의 판 정보를 받지 못해 덮어쓰지 않았습니다. 다시 해 주세요.`);
    try {
      await graph.call<IDriveItem>('PUT', `/drives/${loc.driveId}/items/${base.id}/content`, buf, { 'If-Match': base.eTag });
    } catch (e) {
      if (isStatus(e, 412)) throw new Error(`그사이 다른 곳에서 ${label} 파일을 고쳤습니다. 다시 해 주세요.`);
      throw e;
    }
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
 * 2.2 이전 '동아리 편성' 파일은 건드리지 않는다(새 두 파일이 생기면 앱은 그 파일을 읽지 않음).
 */
export async function writeClubFiles(graph: Graph, loc: IStoreLocation, year: number, cur: IClubData | undefined, dir: IClubInfo[], members: IClubMember[]): Promise<void> {
  const same = (a: string[][], b: string[][]): boolean => JSON.stringify(a) === JSON.stringify(b);
  if (cur && cur.roster && cur.rosterBase) {
    // 학생 칸을 먼저 쓴다(시트에 없는 학생이 있으면 여기서 멈추고 목록 파일도 그대로)
    await cur.roster.write(cur.rosterBase, members);
    if (!cur.listItem ? dir.length > 0 : !same(clubListRows(dir), clubListRows(cur.dir)))
      await writeGuarded(graph, loc, clubListPath(year), '동아리 목록', cur.listItem, await clubListBook(dir));
    return;
  }
  if (!cur || !cur.listItem || !same(clubListRows(dir), clubListRows(cur.dir)))
    await writeGuarded(graph, loc, clubListPath(year), '동아리 목록', cur ? cur.listItem : undefined, await clubListBook(dir));
  if (!cur || !cur.memberItem || !same(clubMemberRows(members), clubMemberRows(cur.members)))
    await writeGuarded(graph, loc, clubMemberPath(year), '학생 동아리 편성', cur ? cur.memberItem : undefined, await clubMemberBook(members));
}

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
): Promise<{ changes: IClubEditChange[]; newClubs: string[]; saved: boolean }> {
  const cur = await readClubs(graph, loc, year, roster);
  if (cur && cur.unread) throw new Error(UNREAD_STOP(cur.unread));
  const dir = cur ? cur.dir : [];
  const m = applyClubEdits(cur ? cur.members : [], dir, edits);
  const work = m.changes.some((c) => c.kind === 'add' || c.kind === 'update');
  if (dryRun || !work) return { changes: m.changes, newClubs: m.newClubs, saved: false };
  // 목록에 없는 동아리는 목록에 새 줄로(담당 교사·수업 위치는 비워 두고 관리자가 채움)
  const nextDir = dir.concat(m.newClubs.map((club) => ({ club, teachers: [], place: '' })));
  await writeClubFiles(graph, loc, year, cur, nextDir, m.members);
  return { changes: m.changes, newClubs: m.newClubs, saved: true };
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
): Promise<{ changes: IClubChange[]; dirChanges: IClubDirChange[]; total: number; saved: boolean }> {
  const cur = await readClubs(graph, loc, year, roster);
  if (cur && cur.unread) throw new Error(UNREAD_STOP(cur.unread));
  const dirM = mergeClubDir(cur ? cur.dir : [], clubList, upload);
  const bare = (l: { id: string; name: string; club: string }[]): IClubRow[] => l.map((r) => ({ id: r.id, name: r.name, club: canonicalClub(dirM.dir, r.club).club, teachers: [] }));
  const m = mergeClubList(bare(cur ? cur.members : []), bare(upload));
  const work = m.changes.some((c) => c.kind === 'add' || c.kind === 'update') || dirM.changes.some((c) => c.kind !== 'same');
  if (dryRun || !work) return { changes: m.changes, dirChanges: dirM.changes, total: m.list.length, saved: false };
  await writeClubFiles(graph, loc, year, cur, dirM.dir, m.list.map((r) => ({ id: r.id, name: r.name, club: r.club })));
  return { changes: m.changes, dirChanges: dirM.changes, total: m.list.length, saved: true };
}
