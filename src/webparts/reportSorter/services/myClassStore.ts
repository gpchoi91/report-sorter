import { Graph, IDriveItem, isStatus } from './graph';
import { IStoreLocation } from './store';
import { loadWorkbook, loadExcelJS, sheetToRows } from './excelSplit';
import {
  CLUB_SHEET,
  COUNSEL_SHEET,
  DETAIL_DIR,
  DETAIL_SHEET,
  ICounsel,
  IClubRow,
  IStudentDetail,
  MYCLASS_DIR,
  clubPath,
  clubRows,
  counselRows,
  detailPath,
  yearDir,
  detailRows,
  parseClubs,
  parseCounsels,
  parseStudentDetails
} from './myClass';

/**
 * 우리 반 자료 읽고 쓰기(앱 설정 폴더 '우리 반/{학년도}/').
 * 학생 상세 파일은 개인정보라 '학생 정보' 폴더를 관리자만 보게 하고, 반 파일마다 그 반 담임 권한을 더한다(SharePoint REST).
 */

/** 학생 상세 읽기 결과 */
export type DetailRead =
  | { state: 'ok'; students: IStudentDetail[]; counsels: ICounsel[]; item: IDriveItem; warnings: string[] }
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
    const parsed = ws ? parseStudentDetails(sheetToRows(ws)) : { list: [], warnings: [] };
    const cs = wb.getWorksheet(COUNSEL_SHEET);
    return { state: 'ok', students: parsed.list, counsels: cs ? parseCounsels(sheetToRows(cs)) : [], item: it, warnings: parsed.warnings };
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
  return writeAt(graph, loc, detailPath(year, grade, cls), buf);
}

export async function readClubs(graph: Graph, loc: IStoreLocation, year: number): Promise<{ list: IClubRow[]; warnings: string[]; item: IDriveItem } | undefined> {
  const it = await itemAt(graph, loc, clubPath(year));
  if (!it) return undefined;
  const wb = await readBook(graph, loc, it);
  const ws = wb.getWorksheet(CLUB_SHEET) || wb.worksheets[0];
  const parsed = ws ? parseClubs(sheetToRows(ws)) : { list: [], warnings: [] };
  return { ...parsed, item: it };
}

export async function saveClubs(graph: Graph, loc: IStoreLocation, year: number, list: IClubRow[]): Promise<IDriveItem> {
  const buf = await textWorkbook([{ name: CLUB_SHEET, rows: clubRows(list), widths: [8, 10, 20, 20, 30] }]);
  return writeAt(graph, loc, clubPath(year), buf);
}

// ---------------------------------------------------------------- 파일 권한(SharePoint REST)

interface ISpIds {
  siteUrl: string;
  item: string;
}

async function spItem(graph: Graph, driveId: string, itemId: string): Promise<ISpIds> {
  const it = await graph.call<{ sharepointIds?: { listId?: string; listItemId?: string; siteUrl?: string } }>('GET', `/drives/${driveId}/items/${itemId}?$select=sharepointIds`);
  const sp = it.sharepointIds || {};
  const { siteUrl, listId, listItemId } = sp;
  if (!siteUrl || !listId || !listItemId) throw new Error('SharePoint 파일 정보를 아직 받지 못했습니다. 잠시 뒤 다시 해 주세요.');
  return { siteUrl, item: `web/lists(guid'${listId}')/items(${listItemId})` };
}

async function roleDef(graph: Graph, siteUrl: string, type: number): Promise<number> {
  return (await graph.sp<{ Id: number }>(siteUrl, 'GET', `web/roledefinitions/getbytype(${type})?$select=Id`)).Id;
}

async function userId(graph: Graph, siteUrl: string, email: string): Promise<number> {
  const u = await graph.sp<{ Id: number }>(siteUrl, 'POST', 'web/ensureuser', { logonName: `i:0#.f|membership|${email.trim().toLowerCase()}` });
  return u.Id;
}

async function grant(graph: Graph, ids: ISpIds, principal: number, role: number): Promise<void> {
  await graph.sp(ids.siteUrl, 'POST', `${ids.item}/roleassignments/addroleassignment(principalid=${principal},roledefid=${role})`);
}

/** SharePoint 권한 종류: 1 = 제한된 접근(Limited Access, 아래 파일을 공유받은 사람이 경로를 지나가는 데 필요) */
const LIMITED_ACCESS = 1;

/**
 * '학생 정보' 폴더를 관리자만 보게: 상속을 끊고(권한 복사 없이) 사이트 소유자 그룹(모든 권한) + 앱 관리자(편집)만.
 * 이미 고유 권한이면(누가 폴더를 따로 공유했던 경우 등) 소유자 그룹·관리자·'제한된 접근' 말고는 모두 뺀다.
 * 관리자 한 분을 사이트 사용자로 찾지 못하면(퇴직 계정 등) 그분만 건너뛰고 warnings로 알린다.
 * 폴더를 막지 못하면 예외(이때는 학생 파일을 만들지 않는다).
 */
export async function restrictFolder(graph: Graph, driveId: string, folderId: string, adminEmails: string[]): Promise<{ warnings: string[] }> {
  const warnings: string[] = [];
  const ids = await spItem(graph, driveId, folderId);
  const cur = await graph.sp<{ HasUniqueRoleAssignments: boolean }>(ids.siteUrl, 'GET', `${ids.item}?$select=HasUniqueRoleAssignments`);
  if (!cur.HasUniqueRoleAssignments) await graph.sp(ids.siteUrl, 'POST', `${ids.item}/breakroleinheritance(copyRoleAssignments=false,clearSubscopes=false)`);
  const owners = await graph.sp<{ Id: number }>(ids.siteUrl, 'GET', 'web/associatedownergroup?$select=Id');
  await grant(graph, ids, owners.Id, await roleDef(graph, ids.siteUrl, 5));
  const contrib = await roleDef(graph, ids.siteUrl, 3);
  const keep: { [id: number]: boolean } = { [owners.Id]: true };
  for (const m of adminEmails) {
    let uid: number;
    try {
      uid = await userId(graph, ids.siteUrl, m);
    } catch {
      warnings.push(`관리자 ${m} 계정을 사이트에서 찾지 못해 이분은 학생 정보 폴더 권한을 받지 못했습니다.`);
      continue;
    }
    keep[uid] = true;
    await grant(graph, ids, uid, contrib);
  }
  // 허용한 사람 말고 남은 권한(예전 공유·복사된 권한) 빼기. '제한된 접근'만 있는 사람은 담임 파일 공유 때문이라 둔다
  const ra = await graph.sp<{ value: { PrincipalId: number; RoleDefinitionBindings: { RoleTypeKind: number }[] }[] }>(
    ids.siteUrl,
    'GET',
    `${ids.item}/roleassignments?$expand=RoleDefinitionBindings&$select=PrincipalId,RoleDefinitionBindings/RoleTypeKind`
  );
  for (const r of (ra && ra.value) || []) {
    if (keep[r.PrincipalId]) continue;
    const kinds = (r.RoleDefinitionBindings || []).map((b) => b.RoleTypeKind);
    if (kinds.length && kinds.every((k) => k === LIMITED_ACCESS)) continue;
    await graph.sp(ids.siteUrl, 'POST', `${ids.item}/roleassignments/getbyprincipalid(${r.PrincipalId})`, undefined, { 'X-HTTP-Method': 'DELETE' });
  }
  const after = await graph.sp<{ HasUniqueRoleAssignments: boolean }>(ids.siteUrl, 'GET', `${ids.item}?$select=HasUniqueRoleAssignments`);
  if (!after.HasUniqueRoleAssignments) throw new Error('학생 정보 폴더의 권한을 나누지 못했습니다.');
  return { warnings };
}

/** 학교 계정(같은 도메인)만 권한을 받는다: 담임 명단 이메일 오타·개인 메일로 학생 정보가 밖으로 공유되지 않게 */
export function schoolEmails(emails: string[], domain?: string | string[]): { ok: string[]; bad: string[] } {
  // domain을 아예 안 주면(부르는 쪽이 이미 선생님 목록으로 확인) 모양만 본다. 주었는데 비었으면 아무도 허용하지 않는다(fail-closed)
  const anyDomain = domain === undefined;
  const ds = anyDomain ? [] : (Array.isArray(domain) ? domain : [domain]).map((x) => (x || '').toLowerCase().replace(/^@/, '')).filter((x) => !!x);
  const ok: string[] = [];
  const bad: string[] = [];
  emails.forEach((e) => {
    const m = (e || '').trim().toLowerCase();
    if (!m) return;
    if (/^[^@\s]+@[^@\s]+$/.test(m) && (anyDomain || ds.indexOf(m.slice(m.lastIndexOf('@') + 1)) >= 0)) {
      if (ok.indexOf(m) < 0) ok.push(m);
    } else bad.push(e);
  });
  return { ok, bad };
}

/**
 * 반 파일: 폴더 권한(관리자만)으로 되돌린 뒤 그 반 담임께 편집 권한을 공유(알림 메일 없이).
 * 공유로 주면 SharePoint가 위 폴더에 '제한된 접근'을 함께 줘서 담임이 경로로 파일을 찾을 수 있다.
 * 담임이 바뀌어도 이것만 다시 부르면 예전 담임 권한이 빠진다.
 */
export async function grantClassFile(graph: Graph, driveId: string, itemId: string, homeroomEmails: string[]): Promise<void> {
  const ids = await spItem(graph, driveId, itemId);
  const cur = await graph.sp<{ HasUniqueRoleAssignments: boolean }>(ids.siteUrl, 'GET', `${ids.item}?$select=HasUniqueRoleAssignments`);
  if (cur.HasUniqueRoleAssignments) await graph.sp(ids.siteUrl, 'POST', `${ids.item}/resetroleinheritance`);
  if (!homeroomEmails.length) return;
  await graph.call('POST', `/drives/${driveId}/items/${itemId}/invite`, {
    recipients: homeroomEmails.map((email) => ({ email })),
    requireSignIn: true,
    sendInvitation: false,
    roles: ['write']
  });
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
  /** 파일 저장·권한까지 다 됨 */
  ok: boolean;
  /** 파일은 저장함(권한만 실패했을 수 있음) */
  saved?: boolean;
  error?: string;
  /** 권한을 준 담임 이메일 */
  granted: string[];
  /** 학교 계정이 아니라 권한을 주지 않은 이메일 */
  skipped?: string[];
  /** 예전 파일에 있었는데 새 명단에 없는 학생 수(그 학생 줄은 빠지고 상담 기록은 남음) */
  dropped?: number;
  /** 같은 학번인데 이름이 달라 예전 전화·비고·상담 기록을 이어 보여 주지 않는 학생 수(상담 기록은 파일에 남음) */
  renamed?: number;
  /** 담임 계정을 정하지 못해 권한을 건드리지 않은 반 */
  untouched?: boolean;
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
    return { ...s, phone: s.phone || p.phone, parentPhone: s.parentPhone || p.parentPhone, note: s.note || p.note };
  });
  const counsels = prev.counsels.slice();
  const dropped = prev.students.filter((p) => !list.some((s) => s.id === p.id)).length;
  const renamed = prev.students.filter((p) => list.some((s) => s.id === p.id && normName(s.name) !== normName(p.name))).length;
  return { students, counsels, dropped, renamed };
}

/**
 * 관리자: 전체 학생 상세 → 반 파일로 나눠 저장하고 권한을 맞춘다.
 * 먼저 폴더를 관리자만 보게 막고(실패하면 아무 파일도 만들지 않음), 반마다 예전 파일의 상담 기록과 담임이 적은 전화·비고를 이어받는다
 * (학번·이름이 같고 새 칸이 비었을 때만). 예전 파일을 읽지 못하면(일시 오류) 상담 기록을 지우지 않게 그 반은 건너뛴다.
 * 담임 권한을 주지 못하면 파일은 관리자만 보이는 채로 남고(새지 않음) 그 반을 실패로 알린다.
 * domain을 주면 그 도메인 계정에만 권한을 준다.
 */
export async function importDetails(o: {
  graph: Graph;
  loc: IStoreLocation;
  year: number;
  /** keepGrant = 담임 계정을 다 정하지 못한 반: 내용만 바꾸고 권한은 건드리지 않음(새 파일이면 관리자만) */
  classes: { grade: number; cls: number; list: IStudentDetail[]; homeroomEmails: string[]; keepGrant?: boolean }[];
  adminEmails: string[];
  /** 학교 계정 도메인(여럿 가능). 주면 그 도메인 계정에만 담임 권한 */
  domain?: string | string[];
  onStep?: (done: number, total: number) => void;
}): Promise<{ results: IImportResult[]; warnings: string[] }> {
  const { graph, loc, year } = o;
  const folder = await detailFolder(graph, loc, year);
  const { warnings } = await restrictFolder(graph, loc.driveId, folder.id, o.adminEmails);
  const out: IImportResult[] = [];
  let i = 0;
  for (const c of o.classes) {
    if (o.onStep) o.onStep(i, o.classes.length);
    i++;
    const { ok: emails, bad } = schoolEmails(c.homeroomEmails, o.domain);
    let prev: DetailRead;
    try {
      prev = await readDetail(graph, loc, year, c.grade, c.cls);
    } catch (e) {
      out.push({ grade: c.grade, cls: c.cls, count: c.list.length, ok: false, error: `예전 파일을 읽지 못해 상담 기록을 지우지 않도록 건너뛰었습니다. 다시 해 주세요. (${(e as Error).message})`, granted: [] });
      continue;
    }
    if (prev.state === 'denied') {
      out.push({ grade: c.grade, cls: c.cls, count: c.list.length, ok: false, error: '예전 파일을 열 권한이 없어 건너뛰었습니다.', granted: [] });
      continue;
    }
    const m = mergePrevious(c.list, prev.state === 'ok' ? prev : undefined);
    let it: IDriveItem;
    try {
      // 읽은 판일 때만 덮어씀: 그사이 담임이 상담 기록을 저장했으면 지우지 않게 실패로 알림
      it = await saveDetail(graph, loc, year, c.grade, c.cls, m.students, m.counsels, prev.state === 'ok' ? prev.item : undefined);
    } catch (e) {
      out.push({ grade: c.grade, cls: c.cls, count: c.list.length, ok: false, error: (e as Error).message, granted: [] });
      continue;
    }
    if (c.keepGrant) {
      out.push({
        grade: c.grade,
        cls: c.cls,
        count: m.students.length,
        ok: false,
        saved: true,
        untouched: true,
        error: prev.state === 'ok' ? '파일은 저장했고, 담임 계정을 다 정하지 못해 권한은 그대로 두었습니다.' : '파일은 저장했고, 담임 계정을 다 정하지 못해 지금은 관리자만 봅니다.',
        granted: [],
        dropped: m.dropped || undefined,
        renamed: m.renamed || undefined
      });
      continue;
    }
    try {
      await grantClassFile(graph, loc.driveId, it.id, emails);
      out.push({
        grade: c.grade,
        cls: c.cls,
        count: m.students.length,
        ok: true,
        saved: true,
        granted: emails,
        skipped: bad.length ? bad : undefined,
        dropped: m.dropped || undefined,
        renamed: m.renamed || undefined
      });
    } catch (e) {
      out.push({
        grade: c.grade,
        cls: c.cls,
        count: m.students.length,
        ok: false,
        saved: true,
        error: `파일은 저장했지만 담임 권한을 주지 못했습니다(지금은 관리자만 봄). ${(e as Error).message}`,
        granted: [],
        skipped: bad.length ? bad : undefined,
        dropped: m.dropped || undefined,
        renamed: m.renamed || undefined
      });
    }
  }
  if (o.onStep) o.onStep(o.classes.length, o.classes.length);
  return { results: out, warnings };
}

/**
 * 관리자: 담임이 바뀐 뒤 반 파일 권한 다시 맞추기.
 * 폴더 안 모든 반 파일을 돌며, 담임 명단에 없는 반 파일은 관리자만 보게 되돌린다.
 */
export async function regrantAll(o: {
  graph: Graph;
  loc: IStoreLocation;
  year: number;
  /** keep = 담임 계정을 정하지 못한 반: 권한을 건드리지 않는다(멀쩡한 담임 권한을 말없이 빼지 않게) */
  classes: { grade: number; cls: number; homeroomEmails: string[]; keep?: boolean }[];
  adminEmails: string[];
  domain?: string | string[];
  /** 지난 학년도 닫기: 폴더를 만들지 않고 모든 반 파일을 관리자만으로 */
  closeOnly?: boolean;
}): Promise<{ results: IImportResult[]; warnings: string[] }> {
  const { graph, loc, year } = o;
  // 닫기만 할 때(지난 학년도)는 폴더를 새로 만들지 않는다
  const folder = o.closeOnly ? await itemAt(graph, loc, `${MYCLASS_DIR}/${yearDir(year)}/${DETAIL_DIR}`) : await detailFolder(graph, loc, year);
  if (!folder) return { results: [], warnings: [`${year}학년도 학생 정보 폴더가 없어 닫을 파일이 없습니다.`] };
  const { warnings } = await restrictFolder(graph, loc.driveId, folder.id, o.adminEmails);
  const out: IImportResult[] = [];
  let files: IDriveItem[] = [];
  try {
    files = await graph.listChildren(loc.driveId, folder.id);
  } catch (e) {
    // 닫기는 목록이 전부라 실패하면 오류로 알린다
    if (o.closeOnly) throw new Error(`학생 정보 폴더의 파일 목록을 읽지 못해 아무 파일도 닫지 못했습니다. (${(e as Error).message})`);
    warnings.push(`학생 정보 폴더의 파일 목록을 읽지 못해, 담임 명단에 없는 반 파일은 정리하지 못했습니다. (${(e as Error).message})`);
  }
  const fileOf = (g: number, c: number): IDriveItem | undefined => files.find((f) => f.name === `학생 상세 ${g}-${c}.xlsx`);
  const done: { [id: string]: boolean } = {};
  for (const c of o.classes) {
    // 목록에서 찾은 파일은 아래 '명단에 없는 반 정리'에서 빠지게 먼저 표시(조회가 실패해도 담임 권한을 빼지 않게)
    const listed = fileOf(c.grade, c.cls);
    if (listed) done[listed.id] = true;
    const { ok: emails, bad } = schoolEmails(c.homeroomEmails, o.domain);
    try {
      const it = listed || (await itemAt(graph, loc, detailPath(year, c.grade, c.cls)));
      if (!it) {
        out.push({ grade: c.grade, cls: c.cls, count: 0, ok: false, error: '학생 정보 파일이 없습니다(올리기 필요).', granted: [], untouched: true });
        continue;
      }
      done[it.id] = true;
      if (c.keep) {
        out.push({ grade: c.grade, cls: c.cls, count: 0, ok: false, error: '담임 계정을 다 정하지 못해 권한을 그대로 두었습니다.', granted: [], untouched: true });
        continue;
      }
      await grantClassFile(graph, loc.driveId, it.id, emails);
      out.push({ grade: c.grade, cls: c.cls, count: 0, ok: true, granted: emails, skipped: bad.length ? bad : undefined });
    } catch (e) {
      out.push({ grade: c.grade, cls: c.cls, count: 0, ok: false, error: (e as Error).message, granted: [] });
    }
  }
  // 담임 명단에 없는 반 파일(반이 없어졌거나 이메일이 빠진 반): 예전 담임 권한을 빼고 관리자만
  for (const f of files) {
    if (done[f.id] || f.folder) continue;
    const m = /학생 상세 (\d+)-(\d+)\.xlsx$/.exec(f.name || '');
    if (!m) continue;
    try {
      await grantClassFile(graph, loc.driveId, f.id, []);
      out.push({ grade: +m[1], cls: +m[2], count: 0, ok: true, granted: [] });
    } catch (e) {
      out.push({ grade: +m[1], cls: +m[2], count: 0, ok: false, error: (e as Error).message, granted: [] });
    }
  }
  if (o.closeOnly && !out.length) warnings.push(`${year}학년도 학생 정보 폴더에 반 파일이 없습니다.`);
  return { results: out, warnings };
}

/** 올린 엑셀(첫 시트 또는 '학생' 시트) → 학생 상세 */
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

/**
 * 새 학년도 바꾸기가 반별 학생 상세를 쓸 때 쓰는 함수(setDetailWriter에 등록).
 * 그때 담임 명단은 아직 바뀌는 중이라 담임 권한은 주지 않고 관리자만 보게 저장한다(이후 관리 › 우리 반 자료 › 담임 권한 다시 맞추기).
 */
export function makeDetailWriter(graph: Graph, loc: IStoreLocation, adminEmails: () => string[]): (year: number, grade: number, cls: number, headers: string[], rows: string[][]) => Promise<void> {
  return async (year: number, grade: number, cls: number, headers: string[], rows: string[][]): Promise<void> => {
    const list = parseStudentDetails([headers, ...rows]).list.filter((s) => s.grade === grade && s.cls === cls);
    if (!list.length) throw new Error('학생 줄을 읽지 못했습니다.');
    const { results } = await importDetails({ graph, loc, year, classes: [{ grade, cls, list, homeroomEmails: [] }], adminEmails: adminEmails() });
    const r = results[0];
    if (!r || !r.saved) throw new Error((r && r.error) || '저장하지 못했습니다.');
  };
}
