import { Graph, IN_UNIT_TEST, friendlyError, inWorkbookSession, isStatus, withSheetUnprotected } from './graph';
import { FILE_LABEL, IAppConfig, IAppData, IAppSettings, SHEET_FILE, SheetKind, configSheet, isLegacyHistory, resolveConfiguredFile, sheetOf } from './config';
import { IStoreLocation } from './store';
import { colName, rangeStart } from './enrollment';
import { parseHomerooms, parseStudents } from './roster';
import { parseSchedule } from './schedule';
import { buildTimetable, enrollSheetYear, findLabelValue } from './timetable';
import { isTestEnv } from './env';
import { pathMarked } from './testGuard';
import { isHiddenSheet, loadExcelJS, loadWorkbook, sameBookContent, sheetToRows } from './excelSplit';
import { CLUB_LIST_FILE, CLUB_LIST_HEADERS, CLUB_MEMBER_FILE, CLUB_MEMBER_HEADERS, DETAIL_FOLDER, DETAIL_HEADERS, colOf, fillBlankClubs, getDetailWriter, targetHeader } from './newYear';
import { ISenPlan, ISenRow, planSenColumn } from './midYear';
import { CLUB_LIST_SHEET, CLUB_MEMBER_SHEET, clubListRows, rosterSheetYearOf } from './myClass';
import {
  IClubPendingBackup,
  IClubPendingState,
  clubPendingText,
  clubSnapshotMembers,
  emptyClubPendingBody,
  markClubFileImported,
  moveDetailNumbers,
  numberMoves,
  readClubPendingList,
  readClubPendingState,
  readClubs,
  replaceClubPending,
  saveClubSnapshot
} from './myClassStore';
import { GRID_REFERENCE_NOTE, mergeGridSheets } from './gridMerge';
import { IClubSheetRow, clubSkipText, planClubCells, readClubColumn, rosterFileYearFor, rosterYearFor, studentClubRoster } from './clubRoster';
import type { IClubMember } from './clubEdit';

/**
 * 새 학년도 바꾸기의 쓰기. 두 통합 자료(학생 통합 자료·선생님 통합 자료)만 바꾼다.
 * 보관본 만들기(바꾸는 파일마다) → 선생님 통합 자료의 시간표 격자 시트 넣기(파일 전체 쓰기, 다른 시트는 그대로)
 * → 시트 내용 교체(엑셀 온라인 API: 학생 통합 자료의 반·담임·학생·수강, 선생님 통합 자료의 담당 수업)
 * → 다시 읽어 확인(다르면 보관본으로 자동 되돌림) → 기록. 되돌리기 단추는 보관본 내용을 원래 파일에 다시 쓴다.
 * 어느 시트가 어느 파일에 있는지는 config.ts SHEET_FILE을 따른다.
 */

export interface INyFileRef {
  driveId: string;
  id: string;
  name: string;
  parentId: string;
  webUrl: string;
  eTag?: string;
  /** 드라이브 안 경로(폴더/파일 이름). 테스트 주소에서 '(테스트)' 폴더 안인지 본다 */
  path?: string;
  /** 테스트 주소에서만: '(테스트)' 폴더 안인지(true/false), 확인 못 함('unknown') */
  marked?: boolean | 'unknown';
}

export type NySheetKind = 'homeroom' | 'student' | 'course' | 'enroll';

export interface INySheetPlan {
  kind: NySheetKind;
  sheet: string;
  /** 미리 볼 때 읽은 통합 자료 시트의 머리글(바꾸기 직전 다시 읽어 같은지 본다) */
  header: string[];
  rows: string[][];
  /** 머리글 위 '학년도'·'학기' 칸처럼 함께 바꿀 칸(담당 수업) */
  labels?: { label: string; value: string }[];
}

/** 바꾼 것 이름(기록에 남음. '학생 명단'은 우리 반 명단 학년도를 정하는 데 쓰니 바꾸지 않는다) */
export const PART_LABEL: Record<NySheetKind, string> = { homeroom: '담임 명단', student: '학생 명단', course: '수업(담당 수업)', enroll: '수업(수강)' };

export interface INyPlan {
  year: number;
  /** 학생 통합 자료(반·담임·학생·수강 시트). expect.courses는 담당 수업과 수강을 함께 읽어 센 수업 수 */
  roster?: {
    ref: INyFileRef;
    sheets: INySheetPlan[];
    expect: { homerooms?: number; students?: number; courses?: number };
    /** 끝나지 않은 앞 바꾸기의 보관본(id)을 바꾸기 전 '학생' 시트로 보고 짝·학년도를 정했으면 그 보관본 */
    from?: string;
  };
  /**
   * 선생님 통합 자료. buf: 올린 시간표 파일(교사·학급 격자 시트만 지금 파일에 바꿔 넣음),
   * sheets: 담당 수업 시트. expect는 buf가 있을 때 격자의 교사·학급 수
   */
  schedule?: { ref: INyFileRef; buf?: ArrayBuffer; sheets?: INySheetPlan[]; expect: { teachers?: number; classes?: number } };
  /** 동아리 목록 줄(머리글 빼고, 동아리명·담당 교사·담당 교사 이메일·수업 위치). 없으면 지금 목록 그대로 */
  clubList?: string[][];
  /** 학생 동아리 편성 줄(머리글 빼고, 학번·이름·동아리명) */
  clubMembers?: string[][];
  /** 동아리 편성을 이번에 바꾸는 '학생' 시트 동아리 칸에 이미 넣었다(따로 쓰지 않음) */
  clubsInStudent?: boolean;
  /**
   * 바꾼 뒤 수자 상(담당 수업·수강 가운데 하나만 바꾸면 다른 하나는 지금 시트로 센 것).
   * 담당 수업만 바꾸면 학생 통합 자료를 바꾸지 않으니 roster.expect가 없어 여기에 둔다
   */
  expectCourses?: number;
  details?: { grade: number; cls: number; rows: string[][] }[];
}

/** 시트 계획을 파일별로 나눈다(SHEET_FILE: 담당 수업은 선생님 통합 자료, 나머지는 학생 통합 자료) */
export function routeSheets(sheets: INySheetPlan[]): { roster: INySheetPlan[]; schedule: INySheetPlan[] } {
  return { roster: sheets.filter((s) => SHEET_FILE[s.kind] === 'roster'), schedule: sheets.filter((s) => SHEET_FILE[s.kind] === 'schedule') };
}

export interface INyBackup {
  kind: 'roster' | 'schedule';
  /** 보관본 */
  driveId: string;
  id: string;
  name: string;
  webUrl: string;
  /** 원래 파일 */
  target: { driveId: string; id: string; name: string; webUrl: string };
  /** 바꾼 직후 원래 파일의 eTag(되돌리기 전에 그 뒤 고친 내용이 있는지 본다) */
  afterETag?: string;
  /** 바꾼 직후 시각(엑셀 온라인의 늦은 자동 저장은 고친 것으로 보지 않는다) */
  afterAt?: string;
  /** 끝나지 않은 앞 바꾸기의 보관본을 이어받았으면 그때 만든 보관본 이름 */
  carriedFrom?: string;
  /** 이 파일을 되돌린 때 */
  rolledBackAt?: string;
  /** 학생 통합 자료와 함께 바꾼 동아리 대기 파일(되돌리면 함께 되돌림) */
  queue?: IClubPendingBackup;
}

export interface INyHistory {
  at: string;
  by: string;
  year: number;
  /** 바꾼 것(담임 명단·학생 명단·수업·시간표·동아리·학생 상세) */
  parts: string[];
  backups: INyBackup[];
  counts?: { homerooms?: number; students?: number; courses?: number; teachers?: number; clubs?: number; details?: number };
  /** running = 바꾸는 중(끝나지 않았으면 중단된 것), done = 끝남, failed = 실패(restored면 자동 복구됨) */
  status?: 'running' | 'done' | 'failed';
  restored?: boolean;
  rolledBackAt?: string;
  rolledBackBy?: string;
  /** 끝나지 않은 앞 기록(at)의 보관본을 이어받았으면 그 기록의 at(저장할 때 그 기록은 지운다) */
  carriedAt?: string;
}

export const BACKUP_SUBFOLDER = '보관';
const HISTORY_MAX = 10;

export function historyOf(s: IAppSettings): INyHistory[] {
  const h = s.newYear;
  return h && Array.isArray(h.history) ? h.history : [];
}

export function withHistory(s: IAppSettings, list: INyHistory[]): IAppSettings {
  const kept = list.slice(0, HISTORY_MAX);
  // 학기 중 수강 올리기가 쌓여도 '학생 명단'을 바꾼 가장 최근 끝난 기록은 남긴다(우리 반의 명단 학년도가 이 기록으로 정해짐, 1.77.0)
  const roster = list.find(
    (h) =>
      !isLegacyHistory(h) &&
      h.status === 'done' &&
      !h.rolledBackAt &&
      (h.parts || []).indexOf('학생 명단') >= 0 &&
      !(h.backups.some((x) => x.kind === 'roster') && h.backups.filter((x) => x.kind === 'roster').every((x) => !!x.rolledBackAt))
  );
  if (roster && kept.indexOf(roster) < 0) kept.push(roster);
  // 명단 학년도 표시(실행기가 3월 1일 전 새 학년도 명단을 지난해 학적변동으로 고치지 않게, 검토 6회차 G5)
  return { ...s, newYear: { history: kept, ...(roster && typeof roster.year === 'number' ? { rosterYear: roster.year } : {}) } };
}

/** 학생·선생님 통합 자료 파일의 위치(공유 링크가 있으면 링크로, 없으면 기본 경로로) */
export async function fileRef(graph: Graph, cfg: IAppConfig, data: Pick<IAppData, 'rosterDriveId' | 'settings'>, kind: 'roster' | 'schedule'): Promise<INyFileRef> {
  // 앱 읽기·열기 링크와 같은 규칙으로 찾는다(학생 통합 자료만 연결했으면 선생님 통합 자료는 그 옆 폴더에서)
  const loc = await resolveConfiguredFile(graph, cfg, data, kind);
  const driveId = loc.driveId;
  const id = loc.id;
  const full = await graph.call<{ id: string; name: string; webUrl: string; eTag?: string; parentReference: { id: string; path?: string } }>(
    'GET',
    `/drives/${driveId}/items/${id}?$select=id,name,webUrl,eTag,parentReference`
  );
  const decode = (x: string): string => {
    try {
      return decodeURIComponent(x);
    } catch {
      return x;
    }
  };
  const parentPath = full.parentReference.path ? decode(full.parentReference.path.replace(/^.*?root:/, '')) : undefined;
  // 테스트 주소에서는 '(테스트)' 폴더 안인지 미리 본다(경로가 없으면 위 폴더를 하나씩 따라 올라감)
  let marked: boolean | 'unknown' | undefined;
  if (isTestEnv()) {
    if (parentPath !== undefined) marked = pathMarked(parentPath, true);
    else {
      marked = 'unknown';
      let up: string | undefined = full.parentReference.id;
      for (let i = 0; up && i < 30; i++) {
        const it: { name?: string; folder?: unknown; parentReference?: { id?: string; path?: string } } | undefined = await graph
          .call<{ name?: string; folder?: unknown; parentReference?: { id?: string; path?: string } }>('GET', `/drives/${driveId}/items/${up}?$select=name,folder,parentReference`)
          .catch(() => undefined);
        if (!it) break;
        if (it.name && pathMarked(it.name, true)) {
          marked = true;
          break;
        }
        if (it.parentReference && it.parentReference.path) {
          marked = pathMarked(decode(it.parentReference.path.replace(/^.*?root:/, '')), true);
          break;
        }
        if (!it.parentReference || !it.parentReference.id) {
          marked = false;
          break;
        }
        up = it.parentReference.id;
      }
    }
  }
  return {
    driveId,
    id: full.id,
    name: full.name,
    parentId: full.parentReference.id,
    webUrl: full.webUrl,
    eTag: full.eTag,
    path: parentPath !== undefined ? `${parentPath}/${full.name}` : undefined,
    marked
  };
}

/** 테스트 주소에서는 '(테스트)'로 끝나는 폴더 안 파일만 바꿀 수 있다(testGuard와 같은 규칙). 막히면 까닭 */
export function testBlocked(refs: (INyFileRef | undefined)[]): string | undefined {
  if (!isTestEnv()) return undefined;
  const bad = refs.filter((r): r is INyFileRef => !!r && r.marked !== true && !(r.marked === undefined && r.path && pathMarked(r.path, false)));
  if (!bad.length) return undefined;
  if (bad.every((r) => r.marked === 'unknown'))
    return `${bad.map((r) => r.name).join(', ')}이(가) '(테스트)' 폴더 안인지 확인하지 못했습니다(폴더를 읽을 권한이 없거나 링크로만 공유된 파일). 테스트 폴더 안 사본을 관리 › 파일·연결에 연결해 주세요.`;
  return `테스트 주소에서는 '(테스트)'로 끝나는 폴더 안의 파일만 바꿀 수 있습니다. ${bad
    .map((r) => r.name)
    .join(', ')}의 사본을 테스트 폴더에 두고 관리 › 파일·연결에서 그 사본을 연결해 주세요.`;
}

/** 잠깐 잠긴 파일(누가 열어 둠·저장 중)은 몇 번 다시 해 본다 */
export const nyTiming = { retryMs: [3000, 6000, 10000, 15000], autosaveMs: 3 * 60 * 1000, deadlineMs: 2 * 60 * 1000 };

/** 잠깐의 실패(잠김·503·끊김)를 한 번 더 해 본다 */
export async function retryOnce<T>(fn: () => Promise<T>): Promise<T> {
  try {
    return await fn();
  } catch {
    await new Promise((resolve) => setTimeout(resolve, nyTiming.retryMs[0] || 0));
    return fn();
  }
}

// 412(조건 불일치)는 기다려도 풀리지 않아 빼고, 잠김·충돌·일시 오류만 다시 한다(graph.call의 자체 다시 하기 위에 한 겹 더)
const RETRY_STATUS = [409, 423, 429, 500, 502, 503, 504];
export async function retryLocked<T>(fn: () => Promise<T>, onWait?: (n: number) => void): Promise<T> {
  const start = Date.now();
  for (let i = 0; ; i++) {
    try {
      return await fn();
    } catch (e) {
      if (i >= nyTiming.retryMs.length || Date.now() - start > nyTiming.deadlineMs || !RETRY_STATUS.some((st) => isStatus(e, st))) throw e;
      if (onWait) onWait(i + 1);
      await new Promise((resolve) => setTimeout(resolve, nyTiming.retryMs[i]));
    }
  }
}

export async function downloadRef(graph: Graph, ref: { driveId: string; id: string }): Promise<ArrayBuffer> {
  return graph.call<ArrayBuffer>('GET', `/drives/${ref.driveId}/items/${ref.id}/content`, undefined, undefined, undefined, true);
}

const p2 = (n: number): string => (n < 10 ? `0${n}` : String(n));
export function stamp(d: Date = new Date()): string {
  return `${d.getFullYear()}-${p2(d.getMonth() + 1)}-${p2(d.getDate())} ${p2(d.getHours())}${p2(d.getMinutes())}`;
}

/** '명단.xlsx' → '명단(2026학년도 보관 2027-03-01 0930).xlsx' */
export function backupName(name: string, label: string): string {
  const dot = name.lastIndexOf('.');
  const base = dot > 0 ? name.slice(0, dot) : name;
  const ext = dot > 0 ? name.slice(dot) : '.xlsx';
  return `${base}(${label})${ext}`;
}

/** 보관본 만들기: 원래 파일과 같은 폴더의 '보관' 폴더에 지금 내용을 복사해 둔다 */
async function saveBackup(graph: Graph, ref: INyFileRef, buf: ArrayBuffer, label: string): Promise<{ id: string; name: string; webUrl: string }> {
  const it = await graph.uploadIn(ref.driveId, ref.parentId, `${BACKUP_SUBFOLDER}/${backupName(ref.name, label)}`, buf, 'rename');
  if (!it || !it.id) throw new Error('보관본을 만들지 못했습니다.');
  return { id: it.id, name: it.name, webUrl: it.webUrl };
}

export class NyChangedError extends Error {
  constructor(message: string) {
    super(message);
    // 컴파일 결과(ES5)에서도 instanceof가 맞게(점검자 1회차)
    Object.setPrototypeOf(this, NyChangedError.prototype);
  }
}

/** 엑셀 온라인이 날짜·숫자·수식으로 바꿔 버릴 글자는 앞에 '를 붙여 글자로 넣는다 */
export function cellValue(v: string): string | number {
  const s = v === undefined || v === null ? '' : String(v);
  if (s === '') return '';
  if (/^-?(0|[1-9]\d{0,14})$/.test(s)) return Number(s);
  if (/^[=+@#]/.test(s) || /^-\D/.test(s)) return `'${s}`;
  // 2-1, 1/3, 3.4, 10:00, 1,234, 10%, 1e5 처럼 날짜·시각·숫자로 읽힐 수 있는 글자
  if (/^[\d\s./:,%eE+-]+$/.test(s) && /\d/.test(s)) return `'${s}`;
  // TRUE/FALSE, Mar-5·5-Mar 같은 날짜
  if (/^(true|false)$/i.test(s) || /^[A-Za-z]{3,9}[-\s/]\d{1,4}$/.test(s) || /^\d{1,4}[-\s/][A-Za-z]{3,9}$/.test(s)) return `'${s}`;
  return s;
}

const normH = (s: unknown): string => String(s === undefined || s === null ? '' : s).replace(/[\s_·.()]/g, '').toLowerCase();
const trimHeader = (h: string[]): string[] => {
  const out = h.slice();
  while (out.length && !String(out[out.length - 1] || '').trim()) out.pop();
  return out;
};
export function sameHeader(a: string[], b: string[]): boolean {
  const x = trimHeader(a).map(normH);
  const y = trimHeader(b).map(normH);
  return x.length === y.length && x.every((v, i) => v === y[i]);
}

/** 이어진 열 묶음: 수식이 든 열은 건너뛴다 */
export function columnBlocks(width: number, skip: boolean[]): { a: number; b: number }[] {
  const out: { a: number; b: number }[] = [];
  for (let i = 0; i < width; i++) {
    if (skip[i]) continue;
    const last = out[out.length - 1];
    if (last && last.b === i - 1) last.b = i;
    else out.push({ a: i, b: i });
  }
  return out;
}

// eslint-disable-next-line @rushstack/no-new-null
type ApiCell = string | number | boolean | null;
interface IUsed {
  address: string;
  values: ApiCell[][];
  formulas?: ApiCell[][];
}

const CHUNK = 400;
/** 바꾼 뒤 확인이 다를 때 한 번 더 읽기 전 기다리는 시간(ms, 시험에서 줄임) */
export const verifyWait = { ms: IN_UNIT_TEST ? 1 : 3000 };
/** 다시 읽기 전에 잠깐 기다린다(i번째: 갈수록 길게) */
const verifyPause = (i: number): Promise<void> => new Promise((resolve) => setTimeout(resolve, verifyWait.ms * (i + 1)));

class Book {
  public warnings: string[] = [];
  /** 시트마다 건너뛴 수식 열(다시 읽어 비교할 때 뺀다) */
  public skips: Record<string, boolean[]> = {};
  private ids: Record<string, string> | undefined;
  constructor(private graph: Graph, private ref: { driveId: string; id: string }) {}
  /** 시트는 이름 대신 id로 부른다(괄호가 든 시트 이름을 주소에 넣지 않게) */
  public async ws(sheet: string): Promise<string> {
    const base = `/drives/${this.ref.driveId}/items/${this.ref.id}/workbook/worksheets`;
    if (!this.ids) {
      // 못 읽으면 저장하지 않고 이번만 이름으로(다음 호출에서 다시 읽음)
      const r = await retryLocked(() => this.graph.call<{ value?: { id: string; name: string }[] }>('GET', `${base}?$select=id,name`)).catch(() => undefined);
      if (r) {
        const ids: Record<string, string> = {};
        (r.value || []).forEach((w) => (ids[w.name] = w.id));
        this.ids = ids;
      }
    }
    const id = this.ids ? this.ids[sheet] : undefined;
    return `${base}/${encodeURIComponent(id || sheet.replace(/'/g, "''"))}`;
  }
  /** 시트 이름(읽지 못하면 빈 목록) */
  public async names(): Promise<string[]> {
    if (!this.ids) await this.ws('');
    return this.ids ? Object.keys(this.ids) : [];
  }
  public async used(sheet: string, formulas: boolean): Promise<IUsed> {
    const sel = formulas ? 'address,values,formulas' : 'address,values';
    return this.graph.call<IUsed>('GET', `${await this.ws(sheet)}/usedRange(valuesOnly=true)?$select=${sel}`);
  }
  public async rows(sheet: string): Promise<string[][]> {
    const u = await this.used(sheet, false);
    const st = rangeStart(u.address);
    const pad: string[][] = [];
    for (let r = 1; r < st.row; r++) pad.push([]);
    return pad.concat(u.values.map((r) => new Array(st.col).fill('').concat(r.map((v) => (v === null || v === undefined ? '' : String(v).trim())))));
  }
  /** 암호 없는 시트 보호는 잠깐 풀고 쓴 뒤 다시 건다(학적변동과 같은 방법) */
  public async unprotected<T>(sheet: string, fn: () => Promise<T>): Promise<T> {
    return withSheetUnprotected(this.graph, await this.ws(sheet), sheet, fn, (w) => this.warnings.push(w));
  }
  /**
   * 머리글 아래 줄을 새 줄로 덮어쓰고 남는 옛 줄만 비운다(머리글·서식·수식 열·다른 시트는 그대로).
   * onWrite는 처음으로 실제 쓰기를 보내기 직전에 한 번 부른다(그 전에 실패하면 파일은 그대로).
   */
  public async replace(p: INySheetPlan, onWrite?: () => void): Promise<void> {
    const ws = await this.ws(p.sheet);
    const u = await this.used(p.sheet, true);
    const st = rangeStart(u.address);
    const text = u.values.map((r) => new Array(st.col).fill('').concat(r.map((v) => (v === null || v === undefined ? '' : String(v).trim()))));
    const pad: string[][] = [];
    for (let r = 1; r < st.row; r++) pad.push([]);
    const all = pad.concat(text);
    const h = targetHeader(all, p.kind);
    if (h < 0) throw new NyChangedError(`'${p.sheet}' 시트의 머리글을 찾지 못했습니다.`);
    const header = all[h];
    // 머리글은 미리 볼 때와 같아야 한다(그사이 열을 바꿨으면 엉뚱한 열에 쓰게 됨)
    const firstCol = header.findIndex((v) => String(v || '').trim() !== '');
    if (!sameHeader(header.slice(firstCol < 0 ? 0 : firstCol), p.header)) throw new NyChangedError(`'${p.sheet}' 시트의 머리글이 미리 볼 때와 다릅니다.`);
    const c0 = firstCol < 0 ? 0 : firstCol; // 0부터(A열 = 0, rangeStart·colName과 같게)
    const width = trimHeader(p.header).length;
    const headRow = h + 1; // 엑셀 줄 번호
    const lastRow = st.row + u.values.length - 1;
    // 수식이 든 열은 지우지도 쓰지도 않는다(엑셀이 계산하는 열)
    const skip: boolean[] = [];
    const fs = u.formulas || [];
    for (let i = 0; i < width; i++) {
      const col = c0 + i - st.col; // usedRange 안의 열 위치
      let f = false;
      for (let r = headRow + 1 - st.row; r < fs.length && !f; r++) {
        const v = col >= 0 && fs[r] ? fs[r][col] : undefined;
        if (typeof v === 'string' && v.charAt(0) === '=') f = true;
      }
      skip.push(f);
    }
    this.skips[p.sheet] = skip;
    const blocks = columnBlocks(width, skip);
    // 서식이 '텍스트(@)'인 열은 '를 붙이지 않는다(붙이면 '까지 글자로 남음)
    const textCol: boolean[] = [];
    const fmt = await retryLocked(() =>
      this.graph.call<{ numberFormat?: unknown[][] }>('GET', `${ws}/range(address='${colName(c0)}${headRow + 1}:${colName(c0 + width - 1)}${headRow + 1}')?$select=numberFormat`)
    ).catch(() => undefined);
    for (let i = 0; i < width; i++) textCol.push(!!(fmt && fmt.numberFormat && fmt.numberFormat[0] && fmt.numberFormat[0][i] === '@'));
    const cell = (v: string, i: number): string | number => (textCol[i] ? (v === undefined || v === null ? '' : String(v)) : cellValue(v));
    // 머리글 위 '학년도'·'학기' 칸: '학년도 | 2026'처럼 옆 칸에 값이 있거나 '2026학년도 2학기'처럼 한 칸에 적힌 모양
    const labelCells: { addr: string; value: string | number }[] = [];
    const isFormula = (r: number, c: number): boolean => {
      const row = fs[r - (st.row - 1)];
      const v = row ? row[c - st.col] : undefined;
      return typeof v === 'string' && v.charAt(0) === '=';
    };
    const inText: Record<string, { r: number; c: number; text: string }> = {};
    for (const l of p.labels || []) {
      let done = false;
      for (let r = 0; r < h && !done; r++) {
        const row = all[r] || [];
        const c = row.findIndex((v) => String(v || '').replace(/\s/g, '') === l.label);
        if (c >= 0) {
          if (isFormula(r, c + 1)) this.warnings.push(`'${p.sheet}' 시트의 ${l.label} 칸은 수식이라 그대로 두었습니다.`);
          else labelCells.push({ addr: `${colName(c + 1)}${r + 1}`, value: cellValue(l.value) });
          done = true;
        }
      }
      const re = l.label === '학년도' ? /\d{4}(\s*학년도)/ : /(^|[^\d])[12](\s*학기)/;
      for (let r = 0; r < h && !done; r++) {
        const row = all[r] || [];
        for (let c = 0; c < row.length && !done; c++) {
          const k = `${r},${c}`;
          const cur = inText[k] ? inText[k].text : String(row[c] || '');
          if (!re.test(cur)) continue;
          if (isFormula(r, c)) this.warnings.push(`'${p.sheet}' 시트의 ${l.label} 칸은 수식이라 그대로 두었습니다.`);
          else inText[k] = { r, c, text: l.label === '학년도' ? cur.replace(re, `${l.value}$1`) : cur.replace(re, `$1${l.value}$2`) };
          done = true;
        }
      }
      if (!done) this.warnings.push(`'${p.sheet}' 시트 머리글 위에서 '${l.label}' 칸을 찾지 못해 ${l.label}(${l.value})는 바꾸지 않았습니다. 엑셀에서 직접 고쳐 주세요.`);
    }
    Object.keys(inText).forEach((k) => labelCells.push({ addr: `${colName(inText[k].c)}${inText[k].r + 1}`, value: inText[k].text }));
    let started = false;
    const send = async (method: string, url: string, body: unknown): Promise<void> => {
      if (!started) {
        started = true;
        if (onWrite) onWrite();
      }
      await retryLocked(() => this.graph.call(method, url, body));
    };
    await this.unprotected(p.sheet, async () => {
      // 새 줄을 먼저 쓰고 남는 옛 줄만 비운다(그사이 다른 선생님이 빈 명단을 읽는 시간을 줄임)
      for (let i = 0; i < p.rows.length; i += CHUNK) {
        const part = p.rows.slice(i, i + CHUNK);
        const r0 = headRow + 1 + i;
        const r1 = r0 + part.length - 1;
        for (const b of blocks)
          await send('PATCH', `${ws}/range(address='${colName(c0 + b.a)}${r0}:${colName(c0 + b.b)}${r1}')`, {
            values: part.map((row) => row.slice(b.a, b.b + 1).map((v, j) => cell(v, b.a + j)))
          });
      }
      const from = headRow + 1 + p.rows.length;
      if (lastRow >= from)
        for (const b of blocks) await send('POST', `${ws}/range(address='${colName(c0 + b.a)}${from}:${colName(c0 + b.b)}${lastRow}')/clear`, { applyTo: 'Contents' });
      for (const l of labelCells) await send('PATCH', `${ws}/range(address='${l.addr}')`, { values: [[l.value]] });
    });
    if (skip.some((x) => x)) {
      const names = p.header.filter((_, i) => skip[i]);
      this.warnings.push(
        `'${p.sheet}' 시트의 수식 열(${names.join(', ')})은 그대로 두었습니다.${p.rows.length > lastRow - headRow ? ' 줄이 늘었으니 엑셀에서 이 열의 수식을 맨 아래 줄까지 채워 주세요.' : ''}`
      );
    }
  }
}

/** 꼭 맞아야 하는 열(학생·반·담임·수업을 알아보는 열). 다른 열은 엑셀이 모양만 바꿨을 수 있어 알림만 */
const KEY_COL = /학년|^반$|^번호$|^이름$|성명|학번|계정|메일|담임|교사|강의실|과목|이동반|블록|학기/;

/**
 * 다시 읽은 시트가 쓴 내용과 같은지(수식 열 제외). 꼭 맞아야 하는 열이 다르면 그 까닭(오류),
 * 다른 열만 다르면 warns에 알림. 문구에는 학생 정보 값을 넣지 않는다(사용 기록에 남으므로)
 */
async function sameRows(book: Book, sp: INySheetPlan, warns: string[]): Promise<string | undefined> {
  const all = await book.rows(sp.sheet);
  const h = targetHeader(all, sp.kind);
  if (h < 0) return `'${sp.sheet}' 시트의 머리글이 없어졌습니다.`;
  const header = all[h];
  const c0 = Math.max(0, header.findIndex((v) => String(v || '').trim() !== ''));
  const width = trimHeader(sp.header).length;
  const skip = book.skips[sp.sheet] || [];
  const norm = (v: unknown): string =>
    String(v === undefined || v === null ? '' : v)
      .trim()
      .replace(/^'/, '');
  const n = Math.max(sp.rows.length, all.length - h - 1);
  const soft: string[] = [];
  for (let r = 0; r < n; r++) {
    const want = sp.rows[r] || [];
    const got = all[h + 1 + r] || [];
    for (let i = 0; i < width; i++) {
      if (skip[i] || norm(want[i]) === norm(got[c0 + i])) continue;
      const where = `'${sp.sheet}' 시트 ${h + 2 + r}번째 줄 '${sp.header[i]}' 칸`;
      if (KEY_COL.test(String(sp.header[i] || '').replace(/\s/g, ''))) return `${where}이 쓴 값과 다릅니다.`;
      if (soft.indexOf(sp.header[i]) < 0) soft.push(sp.header[i]);
    }
  }
  if (soft.length) warns.push(`'${sp.sheet}' 시트의 ${soft.map((x) => `'${x}'`).join(', ')} 열에서 엑셀이 값 모양을 바꾼 칸이 있습니다(날짜·숫자로 바뀌었을 수 있음). 엑셀에서 확인해 주세요.`);
  return undefined;
}

/** 바꾼 시트마다 수식 열·학년도·학기 칸까지 다시 읽어 본다(다르면 그 까닭) */
async function sameSheets(book: Book, sheets: INySheetPlan[], warns: string[]): Promise<string | undefined> {
  for (const sp of sheets) {
    const bad = await sameRows(book, sp, warns);
    if (bad) return bad;
    // 학년도·학기 칸을 바꿨으면 앱이 읽는 방법으로 다시 읽어 본다
    if (sp.labels && sp.labels.length) {
      const rows = await book.rows(sp.sheet);
      for (const l of sp.labels) {
        const v = findLabelValue(rows, l.label);
        if (v !== undefined && String(v) !== l.value) warns.push(`'${sp.sheet}' 시트의 ${l.label}가 ${l.value}이(가) 아니라 ${v}로 읽힙니다. 엑셀에서 확인해 주세요.`);
      }
    }
  }
  return undefined;
}

/**
 * 두 통합 자료를 다시 읽어 쓴 내용·담임·학생·수업 수가 미리 본 것과 같은지 본다(다르면 그 까닭). 학년도·학기가 안 맞으면 warns에.
 * 수업 수는 선생님 통합 자료의 담당 수업과 학생 통합 자료의 수강·학생을 함께 읽어 센다.
 * 둘 중 하나만 바꿨으면 다른 하나는 지금 시트(other: 바꾸지 않는 파일)를 읽는다. 시트 이름은 앱이 읽는 방법(sheetOf)으로 찾는다
 */
async function verifySheets(
  rbook: Book | undefined,
  sbook: Book | undefined,
  cfg: IAppConfig,
  plan: INyPlan,
  warns: string[],
  other: { roster?: Book; schedule?: Book } = {}
): Promise<string | undefined> {
  const rs = (plan.roster && plan.roster.sheets) || [];
  const ss = (plan.schedule && plan.schedule.sheets) || [];
  if (sbook) {
    const bad = await sameSheets(sbook, ss, warns);
    if (bad) return bad;
  }
  if (rbook) {
    const bad = await sameSheets(rbook, rs, warns);
    if (bad) return bad;
  }
  const expect = (plan.roster && plan.roster.expect) || {};
  const by = (list: INySheetPlan[], k: NySheetKind): INySheetPlan | undefined => list.find((s) => s.kind === k);
  // 시트 이름: 앱이 읽는 방법(띄어쓰기 달라도 찾음). 시트 목록을 못 읽으면 설정 이름 그대로
  const find = async (book: Book, kind: SheetKind): Promise<string | undefined> => {
    const names = await book.names();
    return names.length ? sheetOf(cfg, kind, names) : configSheet(cfg, kind);
  };
  const hr = by(rs, 'homeroom');
  if (rbook && hr && expect.homerooms !== undefined) {
    const n = parseHomerooms(await rbook.rows(hr.sheet)).length;
    if (n !== expect.homerooms) return `담임이 ${expect.homerooms}명이어야 하는데 ${n}명으로 읽혔습니다.`;
  }
  const st = by(rs, 'student');
  let students = rbook && st ? parseStudents(await rbook.rows(st.sheet)) : undefined;
  if (st && students && expect.students !== undefined && students.length !== expect.students)
    return `학생이 ${expect.students}명이어야 하는데 ${students.length}명으로 읽혔습니다.`;
  const co = by(ss, 'course');
  const en = by(rs, 'enroll');
  const wantC = plan.expectCourses !== undefined ? plan.expectCourses : expect.courses;
  if ((co || en) && wantC !== undefined) {
    const rAny = rbook || other.roster;
    const sAny = sbook || other.schedule;
    if (!rAny || !sAny) {
      warns.push('바꾼 뒤 수업 수를 다시 세지 못했습니다(다른 통합 자료를 찾지 못함). 수업 화면에서 확인해 주세요.');
      return undefined;
    }
    const coSheet = co ? co.sheet : await find(sAny, 'course');
    const enSheet = en ? en.sheet : await find(rAny, 'enroll');
    if (!coSheet) return `${FILE_LABEL.schedule}에서 '담당 수업' 시트를 찾지 못했습니다.`;
    if (!enSheet) return `${FILE_LABEL.roster}에서 '수강' 시트를 찾지 못했습니다.`;
    if (!students) {
      const stSheet = await find(rAny, 'student');
      students = stSheet ? parseStudents(await rAny.rows(stSheet)) : [];
    }
    const tt = buildTimetable(await sAny.rows(coSheet), await rAny.rows(enSheet), students);
    if (tt.courses.length !== wantC) return `수업이 ${wantC}개여야 하는데 ${tt.courses.length}개로 읽혔습니다.`;
    warns.push(...(tt.warnings || []));
  }
  return undefined;
}

export interface INyResult {
  ok: boolean;
  history?: INyHistory;
  /** 한 일(화면에 줄마다) */
  done: string[];
  warnings: string[];
  error?: string;
  /** 실패했을 때 보관본으로 되돌렸는가 */
  restored?: boolean;
}

/** 앱 설정 폴더 안 상대 경로에 파일 쓰기 */
async function writeInSettings(graph: Graph, loc: IStoreLocation, rel: string, buf: ArrayBuffer): Promise<void> {
  if (loc.folderId) await graph.uploadAt(loc.driveId, loc.folderId, rel, buf);
  else await graph.upload(loc.driveId, `${loc.path}/${rel}`, buf, 'replace');
}

export async function sheetBook(headers: string[], rows: string[][], sheet: string): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet(sheet);
  ws.addRow(headers);
  ws.getRow(1).font = { bold: true };
  // 학번·전화·생년월일은 글자로(앞 0 유지)
  headers.forEach((_, i) => (ws.getColumn(i + 1).numFmt = '@'));
  rows.forEach((r) => ws.addRow(r));
  ws.columns.forEach((c, i) => (c.width = Math.max(8, Math.min(30, headers[i].length * 2 + 4))));
  ws.views = [{ state: 'frozen', ySplit: 1 }];
  return (await wb.xlsx.writeBuffer()) as ArrayBuffer;
}

/** 내려받은 학생 통합 자료 내용에서 한 시트의 줄(시트가 없으면 undefined) */
async function rosterFileRows(cfg: IAppConfig, buf: ArrayBuffer, kind: 'enroll' | 'student'): Promise<string[][] | undefined> {
  const names: string[] = [];
  const wb = await loadWorkbook('roster.xlsx', buf, (n) => {
    names.push(n);
    return sheetOf(cfg, kind, [n]) === n;
  });
  const at = sheetOf(cfg, kind, names);
  const ws = at ? wb.getWorksheet(at) : undefined;
  return ws ? sheetToRows(ws) : undefined;
}

/** 내려받은 학생 통합 자료 내용에서 '수강' 시트의 학년도(못 읽으면 undefined) */
export async function rosterFileYear(cfg: IAppConfig, buf: ArrayBuffer): Promise<number | undefined> {
  const rows = await rosterFileRows(cfg, buf, 'enroll');
  return rows ? enrollSheetYear(rows) : undefined;
}

/** 내려받은 학생 통합 자료 내용에서 '학생' 시트 학생(명단 학년도를 MS 계정으로 알기 위해) */
async function rosterFileStudents(cfg: IAppConfig, buf: ArrayBuffer): Promise<ReturnType<typeof parseStudents> | undefined> {
  const rows = await rosterFileRows(cfg, buf, 'student');
  return rows ? parseStudents(rows) : undefined;
}

/**
 * 지금 '학생' 시트 학생과 올린 학생이 얼마나 겹치는지(학번+이름이 같은 학생 / 둘 중 적은 쪽 학생 수).
 * 학년이 올라가면 학번이 바뀌므로 지난 학년도 명단과는 거의 겹치지 않는다
 */
export function rosterOverlap(oldList: Pick<IClubSheetRow, 'id' | 'name'>[], newList: Pick<IClubSheetRow, 'id' | 'name'>[]): number {
  if (!oldList.length || !newList.length) return 0;
  const key = (x: { id: string; name: string }): string => `${x.id}|${String(x.name || '').replace(/\s/g, '')}`;
  const have: { [k: string]: boolean } = {};
  newList.forEach((x) => (have[key(x)] = true));
  const same = oldList.filter((x) => have[key(x)]).length;
  return same / Math.min(oldList.length, newList.length);
}

/**
 * 같은 학년도 '학생' 시트 두 벌인가: 같은 반에 같은 이름이 절반 넘게 있음(번호가 모두 바뀌어도 안다).
 * 학년이 올라가면 학년·반이 바뀌어 거의 겹치지 않는다
 */
function sameClasses(old: ReturnType<typeof parseStudents>, now: ReturnType<typeof parseStudents>): boolean {
  const at = (l: typeof old): { id: string; name: string }[] => l.map((s) => ({ id: `${s.grade}-${s.cls}`, name: s.name }));
  return rosterOverlap(at(old), at(now)) >= 0.5;
}

/**
 * 같은 학년도 명단인데 번호가 바뀐 학생의 반 파일(전화·상담·출결)을 새 번호로 옮긴다(R5B-1, 되돌릴 때는 거꾸로).
 * 실패해도 통합 자료 바꾸기·되돌리기는 그대로 두고 알린다
 */
async function followNumbers(
  o: { graph: Graph; loc: IStoreLocation; year: number; old: ReturnType<typeof parseStudents>; now: ReturnType<typeof parseStudents>; step: (t: string) => void },
  done: string[],
  warnings: string[]
): Promise<void> {
  if (!sameClasses(o.old, o.now)) return;
  const r = await moveDetailNumbers({
    graph: o.graph,
    loc: o.loc,
    year: o.year,
    ...numberMoves(o.old, o.now),
    onStep: (g, c) => o.step(`${g}-${c} 번호가 바뀐 학생의 우리 반 자료 옮기는 중…`)
  });
  if (r.moved) done.push(`번호가 바뀐 학생 ${r.moved}명의 우리 반 전화·상담·출결 기록도 바뀐 번호로 옮겼습니다.`);
  if (r.left.length)
    warnings.push(
      `번호나 반이 바뀐 학생 ${r.left.length}명(바뀌기 전 학번 ${r.left.slice(0, 5).join(', ')}${r.left.length > 5 ? ' 외' : ''})은 같은 이름 학생이 있거나 반이 바뀌었거나 담임 선생님이 빼기·남기기를 정해 두어, 우리 반 전화·상담·출결 기록을 옮기지 않았습니다. 다른 반에 같은 이름 학생이 있는 경우는 생년월일이나 전화번호를 함께 넣은 학생 명단을 한 번 더 올리면 새 번호로 옮겨집니다. 나머지는 담임 선생님께 확인을 부탁해 주세요.`
    );
  if (r.failed.length)
    warnings.push(
      `번호가 바뀐 학생의 우리 반 전화·상담·출결 기록을 옮기지 못한 반이 있습니다: ${r.failed.join(', ')}. 생년월일이나 전화번호를 함께 넣은 학생 명단을 한 번 더 올리면 새 번호로 옮겨집니다.`
    );
}

/** 두 엑셀 내용이 같은가: excelSplit으로 옮김(R16C-3: 우리 반·동아리 저장도 씀). 예전 이름 그대로 내보냄 */
export { sameBookContent } from './excelSplit';

/**
 * 바꾸기. 순서: 두 파일이 그사이 바뀌었는지 확인 → 바꾸는 파일마다 보관본 → '바꾸는 중' 기록 저장
 * → 선생님 통합 자료에 시간표 격자 넣기·확인 → 시트 교체(두 파일) → 다시 읽어 확인 → 동아리·학생 상세 → 결과(기록은 화면이 '끝남'으로 저장).
 * 파일을 바꾸는 단계에서 실패하면 쓰기를 시작한 파일만 보관본 내용으로 되돌린다.
 * saveRunning: 보관본을 만든 뒤 '바꾸는 중' 기록을 저장한다. 저장하지 못하면 아무것도 바꾸지 않는다
 * (중간에 창을 닫아도 다음에 열 때 되돌리기 단추가 보이게, 확인자 1회차).
 */
export async function applyPlan(
  graph: Graph,
  cfg: IAppConfig,
  data: Pick<IAppData, 'rosterDriveId' | 'settings' | 'settingsLoc'> & { rosterYear?: number },
  plan: INyPlan,
  by: string,
  onStep?: (text: string) => void,
  saveRunning?: (h: INyHistory) => Promise<void>,
  /** 끝나지 않은(중단된) 앞 바꾸기 기록: 같은 파일이면 그때 보관본을 되돌리기 기준으로 이어받는다 */
  carry?: INyHistory
): Promise<INyResult> {
  const done: string[] = [];
  const warnings: string[] = [];
  const backups: INyBackup[] = [];
  const parts: string[] = [];
  const step = (t: string): void => {
    if (onStep) onStep(t);
  };
  const label = `${plan.year}학년도 바꾸기 전 ${stamp()}`;
  const restores: { ref: INyFileRef; buf: ArrayBuffer; what: string; touched: boolean }[] = [];
  const history: INyHistory = { at: new Date().toISOString(), by, year: plan.year, parts, backups, status: 'running' };
  const restoreTouched = async (): Promise<boolean> => {
    let ok = true;
    for (const r of restores) {
      if (!r.touched) continue;
      try {
        await retryLocked(
          () => graph.replaceContent(r.ref.driveId, r.ref.id, r.buf),
          (n) => step(`${r.what}이(가) 잠겨 있어 다시 되돌려 보는 중…(${n}번째)`)
        );
        done.push(`${r.what}을(를) 바꾸기 전 내용으로 되돌렸습니다.`);
      } catch (e) {
        ok = false;
        warnings.push(
          `${r.what}을(를) 자동으로 되돌리지 못했습니다(누가 파일을 열어 두었을 수 있음). 위 '바꾸기 전으로 되돌리기'를 다시 눌러 보거나, 보관 폴더의 보관본·SharePoint '버전 기록'에서 되돌려 주세요. (${friendlyError(e)})`
        );
      }
    }
    return ok;
  };
  const touch = (ref: INyFileRef): void => {
    const r = restores.find((x) => x.ref.id === ref.id);
    if (r) r.touched = true;
  };
  /** 지금 '학생' 시트가 담은 학년도(바꾸기 직전 설정 기록 + 지금 파일 수강 시트의 학년도). 2-1 단계에서 정한다 */
  let sheetYear = rosterSheetYearOf(rosterFileYearFor(data));
  /** 바꾸기 전 '학생' 시트가 이미 바꿀 학년도 명단이면 그 학생들(번호가 바뀐 학생의 우리 반 자료를 옮길 때) */
  let sameYearOld: ReturnType<typeof parseStudents> | undefined;
  const hasMembers = !!(plan.clubMembers && plan.clubMembers.length);
  /** 학생 명단 없이 동아리 편성만 지금 '학생' 시트 학년도로 올림(동아리 칸에 씀) */
  const clubColumnOnly = hasMembers && !plan.roster && !plan.clubsInStudent && sheetYear === plan.year;
  /** 바꾸기 전 동아리 대기(동아리 편성을 올렸을 때 쓰기 전에 읽어 둔다) */
  let pendPrev: IClubPendingState | undefined;
  let pendErr: unknown;
  try {
    // 1) 그사이 바뀌었나(eTag가 없으면 비교할 수 없으니 막는다)
    step('파일이 그사이 바뀌었는지 확인하는 중…');
    const misplaced = [
      ...(plan.roster ? plan.roster.sheets.filter((s) => SHEET_FILE[s.kind] !== 'roster') : []),
      ...(plan.schedule && plan.schedule.sheets ? plan.schedule.sheets.filter((s) => SHEET_FILE[s.kind] !== 'schedule') : [])
    ];
    if (misplaced.length)
      throw new Error(`'${misplaced[0].sheet}' 시트는 ${FILE_LABEL[SHEET_FILE[misplaced[0].kind]]}에 있어야 합니다. 미리 보기를 다시 해 주세요.`);
    const now: { roster?: INyFileRef; schedule?: INyFileRef } = {};
    // 동아리 편성만 올렸는데 그 학년도가 지금 '학생' 시트 학년도면 동아리 칸에 쓰므로 학생 통합 자료도 보관해 둔다(되돌리기 대상)
    if (plan.roster || clubColumnOnly) now.roster = await fileRef(graph, cfg, data, 'roster');
    if (plan.schedule) now.schedule = await fileRef(graph, cfg, data, 'schedule');
    if (now.roster && now.schedule && now.roster.driveId === now.schedule.driveId && now.roster.id === now.schedule.id)
      throw new Error(`${FILE_LABEL.roster}와 ${FILE_LABEL.schedule}가 같은 파일로 연결되어 있습니다. 관리 › 파일·연결에서 두 파일을 따로 연결해 주세요.`);
    const changed = (a: INyFileRef | undefined, b: INyFileRef | undefined): boolean => !!a && !!b && (a.id !== b.id || !a.eTag || !b.eTag || a.eTag !== b.eTag);
    if (changed(now.roster, plan.roster && plan.roster.ref))
      throw new NyChangedError(`미리 본 뒤 ${FILE_LABEL.roster}가 바뀌었습니다(누가 고쳤거나 연결된 파일이 바뀜).`);
    if (changed(now.schedule, plan.schedule && plan.schedule.ref)) throw new NyChangedError(`미리 본 뒤 ${FILE_LABEL.schedule}가 바뀌었습니다(누가 고쳤거나 연결된 파일이 바뀜).`);

    // 2) 보관본(바꾸는 파일마다)
    const current: { roster?: ArrayBuffer; schedule?: ArrayBuffer } = {};
    /** 화면이 앞 바꾸기의 보관본과 견주었으면(plan.roster.from) 그 보관본 내용 */
    let fromBuf: ArrayBuffer | undefined;
    for (const k of ['roster', 'schedule'] as const) {
      const ref = now[k];
      if (!ref) continue;
      const what = FILE_LABEL[k];
      step(`${what} 보관본 만드는 중…`);
      const buf = await downloadRef(graph, ref);
      current[k] = buf;
      const b = await saveBackup(graph, ref, buf, label);
      backups.push({ kind: k, driveId: ref.driveId, id: b.id, name: b.name, webUrl: b.webUrl, target: { driveId: ref.driveId, id: ref.id, name: ref.name, webUrl: ref.webUrl } });
      restores.push({ ref, buf, what, touched: false });
      done.push(`${what} 보관본: ${BACKUP_SUBFOLDER} › ${b.name}`);
      const old = carry ? carry.backups.find((x) => x.kind === k && x.target.id === ref.id && !x.rolledBackAt) : undefined;
      if (old) {
        // 반쯤 바뀐 지금 파일이 아니라, 끝나지 않은 앞 바꾸기 전에 만든 보관본으로 되돌리게 한다(자동 복구도 그 내용으로)
        const oldBuf = await downloadRef(graph, { driveId: old.driveId, id: old.id }).catch(() => undefined);
        if (oldBuf) {
          if (k === 'roster' && plan.roster && plan.roster.from === old.id) fromBuf = oldBuf;
          const nb = backups[backups.length - 1];
          nb.carriedFrom = nb.name;
          nb.id = old.id;
          nb.name = old.name;
          nb.webUrl = old.webUrl;
          restores[restores.length - 1].buf = oldBuf;
          history.carriedAt = carry!.at;
          done.push(`끝나지 않았던 앞 바꾸기의 보관본(${old.name})을 되돌리기 기준으로 이어 씁니다.`);
        } else warnings.push(`끝나지 않았던 앞 바꾸기의 보관본(${old.name})을 찾지 못해, 지금 파일을 보관본으로 삼았습니다.`);
      }
    }
    if (plan.roster && plan.roster.from && !fromBuf)
      throw new Error('끝나지 않은 앞 바꾸기의 보관본을 다시 읽지 못해 시작하지 않았습니다(이번에는 아무것도 바꾸지 않음). 앱을 닫았다 다시 연 뒤 다시 해 주세요.');
    // 이어받은 앞 기록에서 이번에 바꾸지 않는 파일의 보관본도 새 기록으로 옮긴다(앞 기록을 지워도 되돌릴 수 있게)
    if (history.carriedAt && carry) {
      for (const ob of carry.backups) {
        if (ob.rolledBackAt || backups.some((b) => b.kind === ob.kind && b.target.id === ob.target.id)) continue;
        backups.push({ ...ob });
      }
    }
    if (saveRunning && backups.length) {
      step('바꾸는 중이라는 기록을 남기는 중…');
      try {
        await saveRunning({ ...history, backups: backups.slice(), parts: [] });
      } catch (e) {
        throw new Error(`바꾸기 기록을 설정 파일에 남기지 못해 시작하지 않았습니다(아무것도 바꾸지 않음). ${friendlyError(e)}`);
      }
    }

    // 2-0) 동아리 편성을 올렸으면 지금 동아리 대기를 미리 읽는다(편성 전체로 대기를 바꾸므로). 학생 칸에 쓰는 경우 못 읽으면 시작하지 않는다
    if (hasMembers) {
      try {
        pendPrev = await retryOnce(() => readClubPendingState(graph, data.settingsLoc, plan.year));
      } catch (e) {
        pendErr = e;
        if (plan.clubsInStudent || clubColumnOnly)
          throw new Error(`동아리 대기 파일을 읽지 못해 시작하지 않았습니다(통합 자료는 아무것도 바꾸지 않았습니다). 잠시 뒤 다시 해 주세요. ${friendlyError(e)}`);
      }
    }

    // 2-1) 새 학년도 '학생' 시트로 바꿀 때(시트가 아직 지난 학년도 명단이면)
    //  지난 학년도 동아리 칸을 앱 설정 폴더 지난 학년도 학생 동아리 편성 파일로 옮겨 둔다(못 하면 시작하지 않음).
    //  새 학년도 동아리를 함께 올리지 않았으면, 3월에 앱에서 미리 넣어 둔 새 학년도 동아리(앱 설정 폴더·대기)를 빈 칸에 채운다.
    //  시트 학년도는 바꾸기 기록이 없어도 알 수 있게 방금 내려받은 파일의 수강 시트 학년도·'학생' 시트 MS 계정과 함께 본다
    if (current.roster) {
      const was = fromBuf || current.roster;
      const fy = await rosterFileYear(cfg, was).catch(() => undefined);
      const students = await rosterFileStudents(cfg, was).catch(() => undefined);
      sheetYear = rosterSheetYearOf(rosterYearFor({ settings: data.settings, rosterYear: fy !== undefined ? fy : data.rosterYear, students }));
      if (sheetYear === plan.year) sameYearOld = students;
    }
    const stPlan = plan.roster ? plan.roster.sheets.find((x) => x.kind === 'student') : undefined;
    if (stPlan && now.roster) {
      let old: ReturnType<typeof readClubColumn> | undefined;
      let oldErr: unknown;
      let halfClubs: IClubMember[] = [];
      try {
        const rows = await new Book(graph, now.roster).rows(stPlan.sheet);
        const was = fromBuf ? await rosterFileRows(cfg, fromBuf, 'student') : undefined;
        old = readClubColumn(was || rows);
        // 앞 바꾸기가 끊긴 뒤 새 명단 줄에 들어간 동아리(보관본에 없는 값)
        const seen = was && old ? old.list : undefined;
        const live = seen ? readClubColumn(rows) : undefined;
        if (seen && live) halfClubs = live.list.filter((x) => x.club && !seen.some((o) => o.id === x.id && o.name === x.name)).map((x) => ({ id: x.id, name: x.name, club: x.club }));
      } catch (e) {
        oldErr = e;
      }
      // 같은 학년도로 보이는데 지금 학생과 올린 학생이 거의 겹치지 않으면 지난 학년도 명단으로 본다
      if (sheetYear === plan.year && old && old.list.length) {
        const neu = readClubColumn([stPlan.header, ...stPlan.rows]);
        // 번호만 많이 바뀐 확정 명단(반과 이름은 그대로)은 같은 학년도다
        const byClass = (l: IClubSheetRow[]): Pick<IClubSheetRow, 'id' | 'name'>[] => l.map((x) => ({ id: x.id.slice(0, 3), name: x.name }));
        if (neu && neu.list.length && rosterOverlap(old.list, neu.list) < 0.5 && rosterOverlap(byClass(old.list), byClass(neu.list)) < 0.5) {
          sheetYear = plan.year - 1;
          done.push(`지금 '학생' 시트 학생이 올린 명단과 거의 겹치지 않아 ${sheetYear}학년도 명단으로 보았습니다.`);
        }
      }
      if (sheetYear !== plan.year) {
        step(`${sheetYear}학년도 동아리를 앱 설정 폴더에 옮겨 두는 중…`);
        try {
          if (oldErr) throw oldErr;
          // 동아리 칸 + 앱 설정 폴더 그 학년도 파일에만 있고 칸이 빈 학생(아직 칸으로 옮기지 않은 파일이면). 칸만 넣으면 파일의 그 학생이 빠진다
          const snap = old ? await clubSnapshotMembers(graph, data.settingsLoc, sheetYear, old.list) : { members: [], fileOnly: 0 };
          const members = snap.members;
          if (members.length) {
            const sv = await saveClubSnapshot(graph, data.settingsLoc, sheetYear, members, `${plan.year}학년도 바꾸기 전 ${stamp()}`);
            if (sv.wrote)
              done.push(
                `지난 '학생' 시트의 ${sheetYear}학년도 동아리(${members.length}줄${
                  snap.fileOnly ? `, 그 가운데 동아리 칸이 비어 있던 학생 ${snap.fileOnly}명은 있던 파일에서 가져옴` : ''
                })를 앱 설정 폴더 › ${DETAIL_FOLDER} › ${sheetYear}학년도 › ${CLUB_MEMBER_FILE}에 옮겨 두었습니다${sv.copy ? `(있던 파일은 ${sv.copy}로 남겨 둠)` : ''}.`
              );
          }
        } catch (e) {
          throw new Error(`바꾸기 전에 ${sheetYear}학년도 동아리를 앱 설정 폴더에 옮겨 두지 못해 시작하지 않았습니다(아무것도 바꾸지 않음). ${friendlyError(e)}`);
        }
        if (!plan.clubsInStudent) {
          // 앱에서 미리 넣어 둔 새 학년도 동아리(설정 폴더 편성 파일 + 대기)를 빈 칸에 채운다. 잠깐의 실패면 한 번 더 읽고,
          // 그래도 못 읽으면 시작하지 않는다(채우지 못한 채 바꾸면 그 동아리가 사라지고 가져오기 표시까지 남으므로)
          let cur: Awaited<ReturnType<typeof readClubs>>;
          let pend: IClubMember[];
          try {
            cur = await retryOnce(() => readClubs(graph, data.settingsLoc, plan.year, null));
            pend = await retryOnce(() => readClubPendingList(graph, data.settingsLoc, plan.year));
          } catch (e) {
            throw new Error(
              `앱 설정 폴더의 ${plan.year}학년도 동아리(앱에서 미리 넣어 둔 동아리·대기)를 읽지 못해 시작하지 않았습니다(통합 자료는 아무것도 바꾸지 않았습니다). 잠시 뒤 다시 해 주세요. ${friendlyError(e)}`
            );
          }
          if (halfClubs.length) stPlan.rows = fillBlankClubs(stPlan.header, stPlan.rows, halfClubs).rows;
          const fill = fillBlankClubs(stPlan.header, stPlan.rows, ((cur && cur.members) || []).concat(pend));
          if (fill.filled) {
            stPlan.rows = fill.rows;
            done.push(`앱에서 미리 넣어 둔 ${plan.year}학년도 동아리를 학생 ${fill.filled}명의 빈 동아리 칸에 채웠습니다.`);
          }
        }
      }
    }

    // 3) 시간표 격자(파일 전체를 한 번에 쓰므로 시트 쓰기보다 먼저: 잠겨서 실패하면 아무것도 바뀌지 않음).
    //    지금 선생님 통합 자료에 교사·학급 시간표 시트만 바꿔 넣고 다른 시트는 그대로 둔다
    const splan = plan.schedule;
    /** 격자를 넣었으면, 같은 파일 시트를 바꾼 뒤 격자를 다시 확인하는 것 */
    let recheckGrids: (() => Promise<void>) | undefined;
    if (splan && splan.buf && now.schedule && current.schedule) {
      const sref = now.schedule;
      step(`${FILE_LABEL.schedule}에 시간표 넣는 중…`);
      const merged = await mergeGridSheets(current.schedule, splan.buf, sref.name);
      // 내려받은 뒤 그사이 누가 고쳤으면 그 내용을 덮어쓰게 되므로 막는다
      const cur = await graph.call<{ eTag?: string }>('GET', `/drives/${sref.driveId}/items/${sref.id}?$select=eTag`).catch(() => undefined);
      if (!cur || !cur.eTag || cur.eTag !== sref.eTag) throw new NyChangedError(`시간표를 넣는 사이 ${FILE_LABEL.schedule}가 바뀌었습니다.`);
      // 보내기 전에 복구 대상으로 둔다(응답을 못 받아 결과를 모르는 쓰기도 되돌릴 수 있게). 아래에서 쓰지 않은 것이 확실하면 다시 뺀다
      const sr = restores.find((x) => x.ref.id === sref.id);
      const wasTouched = !!sr && sr.touched;
      touch(sref);
      try {
        // 확인한 판(eTag)일 때만 쓴다(확인과 쓰기 사이에 누가 고친 것도 덮지 않게)
        await retryLocked(
          () => graph.replaceContent(sref.driveId, sref.id, merged.buf, sref.eTag),
          (n) => step(`${FILE_LABEL.schedule}가 잠겨 있어(누가 열어 둠) 다시 해 보는 중…(${n}번째)`)
        );
      } catch (e) {
        if (isStatus(e, 412)) {
          // 앞 쓰기가 서버에 들어갔는데 응답만 잃고 다시 보낸 경우일 수 있다: 지금 내용이 넣으려던 내용과 같으면 성공으로 본다
          const nowBuf = await downloadRef(graph, sref).catch(() => undefined);
          if (!nowBuf || !(await sameBookContent(nowBuf, merged.buf))) {
            // 다른 사람이 고친 내용: 되돌리면 그 내용을 지우게 되니 복구 대상에서 뺀다
            if (sr) sr.touched = wasTouched;
            throw new NyChangedError(`시간표를 넣는 사이 ${FILE_LABEL.schedule}가 바뀌었습니다.`);
          }
        } else {
          // 거절(4xx)이면 서버에 쓰이지 않았으니 복구 대상에서 뺀다. 그 밖(응답 없음·5xx)은 바뀌었을 수 있어 그대로 둔다
          const st = (e as { status?: number }).status;
          if (sr && st !== undefined && st >= 400 && st < 500) sr.touched = wasTouched;
          throw e;
        }
      }
      const count = async (): Promise<{ t: number; c: number; lost: string[] }> => {
        const wb = await loadWorkbook('schedule.xlsx', await downloadRef(graph, sref));
        const sc = parseSchedule(wb.worksheets.map((w) => ({ name: w.name, rows: sheetToRows(w), hidden: isHiddenSheet(w) })));
        const names = wb.worksheets.map((w) => w.name);
        return { t: sc.teacher ? sc.teacher.rows.length : 0, c: sc.cls ? sc.cls.rows.length : 0, lost: merged.kept.filter((x) => names.indexOf(x) < 0) };
      };
      // 올린 파일에 있던 격자 종류만 센다(없는 종류는 지금 시트 그대로라 세지 않음)
      const hasT = merged.kinds.indexOf('teacher') >= 0;
      const hasC = merged.kinds.indexOf('class') >= 0;
      const wantT = splan.expect.teachers !== undefined ? splan.expect.teachers : merged.teachers;
      const wantC = splan.expect.classes !== undefined ? splan.expect.classes : merged.classes;
      const off = (n: { t: number; c: number; lost: string[] }): boolean => (hasT && n.t !== wantT) || (hasC && n.c !== wantC) || n.lost.length > 0;
      // 다시 받아 바꾼 격자 수와 그대로 둔 시트를 확인한다(맞지 않으면 오류). 4단계에서 같은 파일 담당 수업 시트를 바꾼 뒤에도 다시 부른다
      const checkGrids = async (when: string): Promise<{ t: number; c: number; lost: string[] }> => {
        let n = await count();
        // 바로 받으면 옛 내용이 올 수 있어, 다르면 잠깐 기다렸다 한 번 더 받아 본다(1.90.2)
        for (let i = 0; i < 2 && off(n); i++) {
          await new Promise((resolve) => setTimeout(resolve, verifyWait.ms * (i + 1)));
          n = await count();
        }
        if (n.lost.length) throw new Error(`${when} ${FILE_LABEL.schedule}를 다시 읽어 보니 ${n.lost.map((x) => `'${x}'`).join(', ')} 시트가 없습니다.`);
        const got = [hasT ? `교사 ${n.t}명` : '', hasC ? `학급 ${n.c}개` : ''].filter((x) => x).join('·');
        const wantWhat = [hasT ? `교사 ${wantT}명` : '', hasC ? `학급 ${wantC}개` : ''].filter((x) => x).join('·');
        if (off(n)) throw new Error(`${when} ${FILE_LABEL.schedule}를 다시 읽어 보니 시간표가 ${got}입니다(미리 본 것: ${wantWhat}).`);
        return n;
      };
      recheckGrids = () => checkGrids(`담당 수업 시트를 바꾼 뒤`).then(() => undefined);
      const n = await checkGrids('시간표를 넣은 뒤');
      const what = [hasT ? `교사 ${n.t}명` : '', hasC ? `학급 ${n.c}개` : ''].filter((x) => x).join('·');
      const keptGrid = !hasT ? ' 교사 시간표는 올린 파일에 없어 지금 것 그대로 두었습니다.' : !hasC ? ' 학급 시간표는 올린 파일에 없어 지금 것 그대로 두었습니다.' : '';
      done.push(
        `${FILE_LABEL.schedule}의 ${merged.replaced.map((x) => `'${x}'`).join('·')} 시트를 올린 시간표로 바꿨습니다(${what}). 다른 시트 ${merged.kept.length}개는 그대로 두었습니다.${keptGrid}`
      );
      done.push(GRID_REFERENCE_NOTE);
      parts.push('시간표');
    }

    // 4) 시트 교체 + 확인(학생 통합 자료: 반·담임·학생·수강, 선생님 통합 자료: 담당 수업)
    const rplan = plan.roster;
    const sheetsOf = (p?: { sheets?: INySheetPlan[] }): INySheetPlan[] => (p && p.sheets) || [];
    const rbook = rplan && now.roster && rplan.sheets.length ? new Book(graph, now.roster) : undefined;
    const sbook = splan && now.schedule && sheetsOf(splan).length ? new Book(graph, now.schedule) : undefined;
    // 담당 수업·수강 가운데 하나만 바꾸면 수업 수는 바꾸지 않는 파일의 시트와 함께 센다
    const other: { roster?: Book; schedule?: Book } = {};
    const wantCourses = plan.expectCourses !== undefined ? plan.expectCourses : rplan ? rplan.expect.courses : undefined;
    const changesCourse = sheetsOf(splan).some((x) => x.kind === 'course') || sheetsOf(rplan).some((x) => x.kind === 'enroll');
    if (wantCourses !== undefined && changesCourse) {
      // 시트를 바꾸지 않는 파일은 읽기만 한다(읽지 못하면 확인에서 알림)
      for (const k of ['roster', 'schedule'] as const) {
        if (k === 'roster' ? rbook : sbook) continue;
        const ref = now[k] || (await fileRef(graph, cfg, data, k).catch(() => undefined));
        if (ref) other[k] = new Book(graph, ref);
      }
    }
    if (rbook || sbook) {
      const session = (ref: INyFileRef | undefined, use: boolean, fn: () => Promise<void>): Promise<void> =>
        use && ref ? inWorkbookSession(graph, ref.driveId, ref.id, fn) : fn();
      // 시트 바꾸기와 다시 읽어 확인하기를 파일마다 한 엑셀 세션 안에서(방금 쓴 내용이 바로 보이게, 1.90.2)
      await session(now.schedule, !!sbook, () =>
        session(now.roster, !!rbook, async () => {
          const jobs: { book: Book; ref: INyFileRef; sp: INySheetPlan }[] = [
            ...(sbook ? sheetsOf(splan).map((sp) => ({ book: sbook, ref: now.schedule!, sp })) : []),
            ...(rbook ? sheetsOf(rplan).map((sp) => ({ book: rbook, ref: now.roster!, sp })) : [])
          ];
          for (const j of jobs) {
            step(`'${j.sp.sheet}' 시트 바꾸는 중… (${j.sp.rows.length}줄)`);
            await j.book.replace(j.sp, () => touch(j.ref));
            done.push(`${FILE_LABEL[SHEET_FILE[j.sp.kind]]}의 '${j.sp.sheet}' 시트를 새 내용 ${j.sp.rows.length}줄로 바꿨습니다.`);
            parts.push(PART_LABEL[j.sp.kind]);
          }
          if (sbook) warnings.push(...sbook.warnings);
          if (rbook) warnings.push(...rbook.warnings);
          step('바꾼 내용이 맞게 들어갔는지 확인하는 중…');
          let vw: string[] = [];
          let bad = await verifySheets(rbook, sbook, cfg, plan, vw, other);
          // 다르게 보이면 바로 되돌리지 않고, 잠깐씩 기다렸다 두 번 더 읽어 그래도 다를 때만 되돌린다
          for (let i = 0; bad && i < 2; i++) {
            step('저장이 반영되기를 잠시 기다리는 중… (잠시만 기다려 주세요)');
            await new Promise((resolve) => setTimeout(resolve, verifyWait.ms * (i + 1)));
            vw = [];
            bad = await verifySheets(rbook, sbook, cfg, plan, vw, other);
          }
          if (bad) throw new Error(`시트를 바꾼 뒤 확인해 보니 ${bad}`);
          warnings.push(...vw);
        })
      );
      done.push('바꾼 시트를 다시 읽어 쓴 내용과 담임·학생·수업 수가 미리 본 것과 같음을 확인했습니다.');
      // 담당 수업 시트 쓰기(엑셀 세션)가 앞에서 통째로 넣은 시간표 격자를 덮지 않았는지 세션을 닫은 뒤 파일을 다시 받아 확인한다
      if (sbook && recheckGrids) {
        step('시간표 격자가 그대로인지 다시 확인하는 중…');
        await recheckGrids();
      }
    }
  } catch (e) {
    const isChanged = e instanceof NyChangedError;
    const touched = restores.some((r) => r.touched);
    const restored = touched ? await restoreTouched() : true;
    // 끝나지 않은 앞 바꾸기를 이어받았으면 앞에서 반쯤 바뀐 파일까지 이번에 모두 되돌린 때만 '바뀐 것 없음'이다.
    // 쓰기 전에 멈췄으면 앞 보관본을 그대로 남겨 다시 하기·되돌리기가 이어지게 한다(R4A-1)
    const half = (history.carriedAt && carry && carry.backups.filter((b) => !b.rolledBackAt)) || [];
    if (half.length && !touched) backups.splice(0, backups.length, ...carry!.backups.map((b) => ({ ...b })));
    const clean = restored && half.every((b) => restores.some((r) => r.touched && r.ref.id === b.target.id));
    return {
      ok: false,
      done,
      warnings,
      restored: touched && restored,
      // 쓰기 전에 멈췄으면 restored(바뀐 것 없음)로 남겨 되돌리기 대상에서 빠지게 한다
      history: backups.length ? { ...history, parts: [], status: 'failed', restored: clean } : undefined,
      error: isChanged ? `${(e as Error).message} 파일을 다시 읽었으니 미리 보기를 확인한 뒤 다시 바꿔 주세요.` : `바꾸지 못했습니다: ${friendlyError(e)}`
    };
  }

  // 5) 동아리·학생 상세(명단·시간표가 끝난 뒤. 실패해도 위 결과는 그대로 두고 알림)
  let clubs = 0;
  let details = 0;
  let clubColumnWritten = false;
  const clubAt = `앱 설정 폴더 › ${DETAIL_FOLDER} › ${plan.year}학년도`;
  if (plan.clubList && plan.clubList.length) {
    try {
      step('동아리 목록 저장하는 중…');
      await writeInSettings(graph, data.settingsLoc, `${DETAIL_FOLDER}/${plan.year}학년도/${CLUB_LIST_FILE}`, await sheetBook(CLUB_LIST_HEADERS, plan.clubList, CLUB_LIST_SHEET));
      done.push(`동아리 목록 ${plan.clubList.length}개를 ${clubAt} › ${CLUB_LIST_FILE}에 저장했습니다.`);
      if (parts.indexOf('동아리') < 0) parts.push('동아리');
    } catch (e) {
      warnings.push(`동아리 목록을 저장하지 못했습니다: ${friendlyError(e)}`);
    }
  }
  if (plan.clubMembers && plan.clubMembers.length) {
    // 지금 '학생' 시트가 담은 학년도의 동아리는 그 시트 동아리 칸에, 다른 학년도는 앱 설정 폴더 파일에 둔다.
    // 이번에 '학생' 시트를 바꿨으면 새 학년도, 아니면 2-1 단계에서 정한 시트 학년도
    const roster = { ...studentClubRoster(graph, cfg, data), year: parts.indexOf('학생 명단') >= 0 ? plan.year : sheetYear };
    const cell = (v: unknown): string => (v === undefined || v === null ? '' : String(v).trim());
    const upMembers = plan.clubMembers.map((r) => ({ id: cell(r[0]), name: cell(r[1]), club: cell(r[2]) })).filter((m) => m.id && m.club);
    /** 편성 전체로 대기를 바꾼다(학생 줄이 없는 학생은 올린 값으로 대기, 편성에 없는 학번의 대기는 뺌). 쓰기 전 대기는 보관해 되돌리기에 넣는다 */
    const putQueue = async (missing: IClubMember[], mismatch: IClubMember[]): Promise<void> => {
      if (!pendPrev) {
        warnings.push(`동아리 대기 파일을 읽지 못해 학생 시트에 줄이 없는 학생의 동아리를 대기에 두지 못했습니다. ${friendlyError(pendErr)}`);
        return;
      }
      try {
        const q = await replaceClubPending(graph, data.settingsLoc, plan.year, pendPrev, missing, mismatch, label);
        const rb = backups.find((b) => b.kind === 'roster');
        if (q.backup && rb) rb.queue = q.backup;
        const n = q.pending.map((m) => m.id).filter((x, i, a) => a.indexOf(x) === i).length;
        if (n) warnings.push(clubPendingText(q.pending));
        if (q.removed) done.push(`올린 편성에 없는 학생 ${q.removed}명의 동아리 대기를 뺐습니다.`);
      } catch (e) {
        warnings.push(`동아리 대기를 바꾸지 못했습니다(학생 시트에 줄이 없는 학생의 동아리). 동아리 입력에서 그 학생을 다시 넣어 주세요. ${friendlyError(e)}`);
      }
    };
    try {
      if (plan.clubsInStudent && parts.indexOf('학생 명단') >= 0) {
        // 올린 학생 명단에서 찾지 못한 편성 줄은 동아리 칸 대신 대기로(writeClubFiles와 같은 규칙)
        const stp = plan.roster ? plan.roster.sheets.find((x) => x.kind === 'student') : undefined;
        const col = stp ? readClubColumn([stp.header, ...stp.rows]) : undefined;
        const p = col ? planClubCells(col.list, upMembers) : { missing: [] as IClubMember[], mismatch: [] as IClubMember[] };
        const off = p.missing.length + p.mismatch.length;
        clubs = upMembers.length - off;
        done.push(`학생 동아리 편성 ${clubs}줄을 ${FILE_LABEL.roster} '학생' 시트 동아리 칸에 함께 넣었습니다.`);
        await putQueue(p.missing, p.mismatch);
        if (p.mismatch.length) warnings.push(...clubSkipText({ missing: [], mismatch: p.mismatch, dupIds: [] }));
      } else if (!plan.clubsInStudent && roster.year === plan.year) {
        step('학생 동아리 편성을 학생 시트 동아리 칸에 쓰는 중…');
        if (!pendPrev) throw new Error(`동아리 대기 파일을 읽지 못해 동아리 칸에 쓰지 않았습니다. ${friendlyError(pendErr)}`);
        const base = await roster.read();
        const w = await roster.write(base, upMembers, { skipMissing: true });
        clubColumnWritten = true;
        clubs = upMembers.length - w.missing.length - w.mismatch.length;
        done.push(`학생 동아리 편성 ${clubs}줄을 ${FILE_LABEL.roster} '${base.sheet}' 시트 동아리 칸에 넣었습니다(바뀐 학생 ${w.changed}명).`);
        await putQueue(w.missing, w.mismatch);
        warnings.push(...clubSkipText({ ...w, missing: [] }));
      } else if (plan.clubsInStudent) {
        throw new Error(`${FILE_LABEL.roster} '학생' 시트를 바꾸지 못해 동아리 칸도 넣지 못했습니다.`);
      } else {
        step('학생 동아리 편성 저장하는 중…');
        await writeInSettings(graph, data.settingsLoc, `${DETAIL_FOLDER}/${plan.year}학년도/${CLUB_MEMBER_FILE}`, await sheetBook(CLUB_MEMBER_HEADERS, plan.clubMembers, CLUB_MEMBER_SHEET));
        clubs = plan.clubMembers.length;
        done.push(`학생 동아리 편성 ${clubs}줄을 ${clubAt} › ${CLUB_MEMBER_FILE}에 저장했습니다.`);
      }
      if (clubs && parts.indexOf('동아리') < 0) parts.push('동아리');
    } catch (e) {
      warnings.push(`학생 동아리 편성을 저장하지 못했습니다: ${friendlyError(e)}`);
    }
  }
  // 목록을 함께 올리지 않았고 그 학년도 목록도 없으면 지난 학년도 동아리 목록을 옮겨 둔다(담당 교사·수업 위치가 비지 않게).
  // 동아리 편성을 올렸을 때와, '학생' 시트를 새 학년도로 바꿨을 때(2월에 바꾸면 동아리를 3월에 넣으므로) 한다. 옮기기만 하고 지우지 않는다
  const newRoster = parts.indexOf('학생 명단') >= 0 && sheetYear !== plan.year;
  if (!(plan.clubList && plan.clubList.length) && ((plan.clubMembers && plan.clubMembers.length) || newRoster)) {
    try {
      const cur = await readClubs(graph, data.settingsLoc, plan.year, null);
      if (!cur || !cur.dir.length) {
        const prev = await readClubs(graph, data.settingsLoc, plan.year - 1, null);
        if (prev && prev.dir.length) {
          await writeInSettings(graph, data.settingsLoc, `${DETAIL_FOLDER}/${plan.year}학년도/${CLUB_LIST_FILE}`, await sheetBook(CLUB_LIST_HEADERS, clubListRows(prev.dir).slice(1), CLUB_LIST_SHEET));
          done.push(`동아리 목록을 함께 올리지 않아 ${plan.year - 1}학년도 동아리 목록 ${prev.dir.length}개를 그대로 옮겼습니다(바뀐 동아리는 '학기 중 다시 올리기'에서 고칩니다).`);
        } else if (plan.clubMembers && plan.clubMembers.length) warnings.push('동아리 목록이 없어 동아리 담당 교사·수업 위치가 비어 보입니다. 동아리 목록을 올려 주세요.');
      }
    } catch (e) {
      warnings.push(`동아리 목록을 확인하지 못했습니다: ${friendlyError(e)}`);
    }
  }
  if (plan.details && plan.details.length) {
    const writer = getDetailWriter();
    if (!writer) warnings.push("생년월일·전화번호는 저장하지 않았습니다. 담임용 '우리 반' 기능이 준비되면(반별 권한을 거는 기능) 그때 함께 저장합니다.");
    else {
      let lost = 0;
      for (const d of plan.details) {
        try {
          step(`${d.grade}-${d.cls} 학생 상세 저장하는 중…`);
          const w = await writer(plan.year, d.grade, d.cls, DETAIL_HEADERS, d.rows);
          if (w && w.lost) lost += w.lost;
          details++;
        } catch (e) {
          warnings.push(`${d.grade}-${d.cls} 학생 상세를 저장하지 못했습니다: ${friendlyError(e)}`);
        }
      }
      if (details) {
        done.push(`반별 학생 상세 ${details}개 반을 저장했습니다(우리 반 화면에서 담임 선생님이 봅니다).`);
        parts.push('학생 상세');
      }
      if (lost)
        warnings.push(
          `학생 ${lost}명은 반이나 이름이 바뀌었거나 새 명단에 없어, 담임 선생님이 적은 비고를 이어받지 못했습니다(예전 내용은 앱 설정 폴더 › 우리 반 › 학생 정보 폴더 반 파일의 SharePoint 버전 기록에 있습니다).`
        );
    }
  }

  // 생년월일·전화 없이 번호가 바뀐 명단만 올렸으면 반 파일은 새로 쓰지 않으니, 있는 반 파일의 번호만 옮긴다(R5B-1)
  const stNew = plan.roster && parts.indexOf('학생 명단') >= 0 ? plan.roster.sheets.find((x) => x.kind === 'student') : undefined;
  if (stNew && sameYearOld && !(plan.details && plan.details.length && getDetailWriter()))
    await followNumbers({ graph, loc: data.settingsLoc, year: plan.year, old: sameYearOld, now: parseStudents([stNew.header, ...stNew.rows]), step }, done, warnings);

  // 이번에 그 학년도 동아리 칸을 썼으면(새 학년도 '학생' 시트로 바꿈, 동아리를 함께 넣음, 동아리 칸에 씀) 이제 그 칸이 맞다:
  // 앱 설정 폴더 그 학년도 학생 동아리 편성 파일로 '동아리 칸으로 가져오기'를 다시 알리지 않게 표시를 남긴다(파일은 그대로)
  const replacedStudent = parts.indexOf('학생 명단') >= 0;
  if ((replacedStudent && (sheetYear !== plan.year || plan.clubsInStudent)) || clubColumnWritten) {
    try {
      await retryOnce(() => markClubFileImported(graph, data.settingsLoc, plan.year));
    } catch (e) {
      warnings.push(
        `앱 설정 폴더 › ${DETAIL_FOLDER} › ${plan.year}학년도 › ${CLUB_MEMBER_FILE}를 동아리 칸으로 옮겼다는 표시를 남기지 못했습니다. 관리 › 학기 중 다시 올리기에 '동아리 칸으로 가져오기'가 보여도 누르지 말고 필요한 학생만 앱에서 고쳐 주세요. ${friendlyError(e)}`
      );
    }
  }

  // 바꾼 직후 eTag(되돌리기 전에 그 뒤 고친 것이 있는지 비교). 동아리 칸 쓰기까지 끝난 뒤에 잰다
  for (const b of backups) {
    const cur = await graph
      .call<{ eTag?: string }>('GET', `/drives/${b.target.driveId}/items/${b.target.id}?$select=eTag`)
      .catch(() => undefined);
    if (cur && cur.eTag) b.afterETag = cur.eTag;
    b.afterAt = new Date().toISOString();
  }

  history.status = 'done';
  history.counts = {
    homerooms: plan.roster ? plan.roster.expect.homerooms : undefined,
    students: plan.roster ? plan.roster.expect.students : undefined,
    courses: plan.expectCourses !== undefined ? plan.expectCourses : plan.roster ? plan.roster.expect.courses : undefined,
    teachers: plan.schedule ? plan.schedule.expect.teachers : undefined,
    clubs: clubs || undefined,
    details: details || undefined
  };
  return { ok: true, history, done, warnings };
}

/** 파일을 바꾸지 않은 기록(보관본 없음, 실패했지만 자동 복구됨)인가 */
function changedNothing(h: INyHistory): boolean {
  return !h.backups.length || (h.status === 'failed' && !!h.restored);
}

/**
 * 되돌릴 수 있는 기록: 파일을 바꾼 가장 최근 기록 하나(끝났거나, 중단됐거나, 실패했는데 자동 복구를 못 한 것).
 * 그 뒤 동아리만 올렸거나 실패해 자동 복구된 기록은 건너뛴다. 이미 다 되돌렸으면 없음
 */
export function rollbackTarget(list: INyHistory[]): INyHistory | undefined {
  // 예전(통합 자료 전) 파일을 바꾼 기록은 되돌리기 대상으로 내놓지 않는다(검토 8회차 I13)
  const h = list.find((x) => !changedNothing(x) && !isLegacyHistory(x));
  if (!h || h.rolledBackAt) return undefined;
  if (h.backups.every((b) => b.rolledBackAt)) return undefined;
  return h;
}

/** 이어받을 끝나지 않은 기록: 파일을 바꾼 가장 최근 기록이 '바꾸는 중'으로 남아 있고 하루 안이며 되돌리지 않은 것 */
export function carryFrom(list: INyHistory[], now: number = Date.now()): INyHistory | undefined {
  const h = unfinished(list);
  return h && now - Date.parse(h.at) < 24 * 60 * 60 * 1000 ? h : undefined;
}

/** 끝나지 않은 기록(중단됐거나, 실패했는데 자동 복구를 못 함)이 파일을 바꾼 가장 최근 기록이면 그 기록 */
export function unfinished(list: INyHistory[]): INyHistory | undefined {
  const h = list.find((x) => !changedNothing(x) && !isLegacyHistory(x));
  if (!h || h.rolledBackAt || h.backups.every((b) => b.rolledBackAt)) return undefined;
  return h.status === 'running' || (h.status === 'failed' && !h.restored) ? h : undefined;
}

/** 하루가 넘은 끝나지 않은 기록: 그 위에 다시 바꾸면 반쯤 바뀐 파일이 보관본이 되므로 먼저 되돌리게 한다 */
export function staleUnfinished(list: INyHistory[], now: number = Date.now()): INyHistory | undefined {
  const h = unfinished(list);
  return h && now - Date.parse(h.at) >= 24 * 60 * 60 * 1000 ? h : undefined;
}

/** 바꾼 뒤 누가 고친 파일(되돌리면 그 내용도 사라짐) */
export async function changedSince(graph: Graph, h: INyHistory): Promise<{ name: string; when?: string; by?: string }[]> {
  const out: { name: string; when?: string; by?: string }[] = [];
  for (const b of h.backups) {
    if (b.rolledBackAt) continue;
    const cur = await graph
      .call<{ eTag?: string; name: string; lastModifiedDateTime?: string; lastModifiedBy?: { user?: { displayName?: string } } }>(
        'GET',
        `/drives/${b.target.driveId}/items/${b.target.id}?$select=eTag,name,lastModifiedDateTime,lastModifiedBy`
      )
      .catch(() => undefined);
    // 바꾼 직후 eTag를 모르면(중단·실패) 고쳤는지 알 수 없으니 고친 것으로 본다.
    // 바꾼 직후 몇 분 안의 변경은 엑셀 온라인의 늦은 자동 저장으로 본다
    // 단, 바꾼 사람이 아닌 다른 사람이 고쳤으면 시간과 상관없이 알린다
    const who = cur && cur.lastModifiedBy && cur.lastModifiedBy.user && cur.lastModifiedBy.user.displayName;
    const mine = !who || who.indexOf(h.by) >= 0 || h.by.indexOf(who) >= 0;
    const late = (x?: string): boolean => !mine || !x || !b.afterAt || Date.parse(x) - Date.parse(b.afterAt) > nyTiming.autosaveMs;
    if (!cur || !b.afterETag || (cur.eTag !== b.afterETag && late(cur.lastModifiedDateTime)))
      out.push({ name: (cur && cur.name) || b.target.name, when: cur && cur.lastModifiedDateTime, by: cur && cur.lastModifiedBy && cur.lastModifiedBy.user && cur.lastModifiedBy.user.displayName });
  }
  return out;
}

/** 되돌리기: 기록의 보관본 내용을 원래 파일에 다시 쓴다(지금 내용도 '되돌리기 전' 보관본으로 남긴다). 되돌린 파일은 rolledBackAt을 찍는다. at을 주면 번호가 바뀌었던 학생의 우리 반 자료도 되돌린 번호로 옮긴다 */
export async function rollback(graph: Graph, h: INyHistory, onStep?: (t: string) => void, at?: { cfg: IAppConfig; loc: IStoreLocation }): Promise<{ done: string[]; warnings: string[]; history: INyHistory }> {
  const done: string[] = [];
  const warnings: string[] = [];
  const backups = h.backups.map((b) => ({ ...b }));
  for (const b of backups) {
    if (b.rolledBackAt) continue;
    const what = FILE_LABEL[b.kind];
    try {
      if (onStep) onStep(`${what} 되돌리는 중…`);
      const old = await downloadRef(graph, { driveId: b.driveId, id: b.id });
      const cur = await graph.call<{ id: string; name: string; webUrl: string; parentReference: { id: string } }>(
        'GET',
        `/drives/${b.target.driveId}/items/${b.target.id}?$select=id,name,webUrl,parentReference`
      );
      const ref: INyFileRef = { driveId: b.target.driveId, id: cur.id, name: cur.name, parentId: cur.parentReference.id, webUrl: cur.webUrl };
      const now = await downloadRef(graph, ref);
      await saveBackup(graph, ref, now, `되돌리기 전 ${stamp()}`);
      await retryLocked(
        () => graph.replaceContent(ref.driveId, ref.id, old),
        (n) => onStep && onStep(`${what}이(가) 잠겨 있어 다시 해 보는 중…(${n}번째)`)
      );
      b.rolledBackAt = new Date().toISOString();
      done.push(`${what}을(를) 바꾸기 전 내용으로 되돌렸습니다(지금 내용은 '되돌리기 전' 보관본으로 남겼습니다).`);
      if (b.kind === 'roster' && at) {
        const was = await rosterFileStudents(at.cfg, now).catch(() => undefined);
        const back = await rosterFileStudents(at.cfg, old).catch(() => undefined);
        if (was && back) await followNumbers({ graph, loc: at.loc, year: h.year, old: was, now: back, step: (t) => onStep && onStep(t) }, done, warnings);
      }
      if (b.queue) {
        // 함께 바꾼 동아리 대기도 바꾸기 전으로(그때 대기 파일이 없었으면 비운다)
        const q = b.queue;
        try {
          const body = q.backupId ? await downloadRef(graph, { driveId: q.driveId, id: q.backupId }) : emptyClubPendingBody();
          await retryLocked(() => graph.replaceContent(q.driveId, q.targetId, body));
          done.push(`${q.year}학년도 동아리 대기도 바꾸기 전 내용으로 되돌렸습니다.`);
        } catch (e) {
          warnings.push(`${q.year}학년도 동아리 대기를 되돌리지 못했습니다${q.backupName ? `(사본: ${q.backupName})` : ''}. 동아리 입력에서 대기 학생을 확인해 주세요. ${friendlyError(e)}`);
        }
      }
    } catch (e) {
      warnings.push(
        isStatus(e, 404)
          ? `${what}의 보관본을 찾지 못했습니다(지워졌거나 옮겨짐). SharePoint '버전 기록'에서 되돌려 주세요.`
          : `${what}을(를) 되돌리지 못했습니다(누가 파일을 열어 두었으면 닫은 뒤 다시 눌러 주세요): ${friendlyError(e)}`
      );
    }
  }
  const all = backups.every((b) => b.rolledBackAt);
  return { done, warnings, history: { ...h, backups, rolledBackAt: all ? new Date().toISOString() : undefined } };
}

export interface ISenApplyResult {
  ok: boolean;
  /** 바꾼 칸 수(바뀜·새로 채움·비움) */
  plan?: ISenPlan;
  /** 보관본 이름(보관 폴더) */
  backup?: string;
  error?: string;
  /** 쓰다가 실패해 바꾸기 전 내용으로 되돌렸으면 true, 되돌리지 못했으면 false */
  restored?: boolean;
  /** 바꾸기 기록('바꾸기 전으로 되돌리기' 대상). 파일을 바꾸기 시작했으면 있음 */
  history?: INyHistory;
  warnings: string[];
}

export interface ISenApplyOptions {
  /** 기록에 남길 이름 */
  by?: string;
  /** 쓰기 시작 전에 '바꾸는 중' 기록을 설정 파일에 남긴다(창을 닫아도 되돌리기 단추가 보이게). 실패하면 바꾸지 않는다 */
  saveRunning?: (h: INyHistory) => Promise<void>;
}

/**
 * 학기 중 다시 올리기: 학생 통합 자료 '학생' 시트의 센스쿨 계정 칸만 채운다(같은 학년도 명단일 때만, 화면에서 막음).
 * 보관본을 먼저 남기고, 쓰기 직전 시트를 다시 읽어 계산하고, 쓴 뒤 다시 읽어 학번·값을 확인한다(한 엑셀 세션 안에서, 다르면 두 번 더 읽음). 어긋나면 앱이 쓴 칸만 처음 값으로 되돌린다(보관본은 남김).
 * 다른 칸과 줄은 건드리지 않는다. 비밀번호는 받지도 쓰지도 않는다.
 */
export async function applySenColumn(
  graph: Graph,
  cfg: IAppConfig,
  data: Pick<IAppData, 'rosterDriveId' | 'settings'>,
  year: number,
  upload: ISenRow[],
  onStep?: (text: string) => void,
  opts: ISenApplyOptions = {}
): Promise<ISenApplyResult> {
  const warnings: string[] = [];
  const step = (t: string): void => {
    if (onStep) onStep(t);
  };
  const ref = await fileRef(graph, cfg, data, 'roster');
  const block = testBlocked([ref]);
  if (block) return { ok: false, error: block, warnings };
  const book = new Book(graph, ref);
  const sheet = sheetOf(cfg, 'student', await book.names());
  if (!sheet) return { ok: false, error: `${FILE_LABEL.roster}에서 '${configSheet(cfg, 'student')}' 시트를 찾지 못했습니다.`, warnings };
  const first = planSenColumn(await book.rows(sheet), upload);
  if (first.header < 0) return { ok: false, error: `${FILE_LABEL.roster} '${sheet}' 시트에서 학년·반·번호·이름 머리글을 찾지 못했습니다.`, warnings };
  if (first.col < 0)
    return { ok: false, error: `${FILE_LABEL.roster} '${sheet}' 시트에 '센스쿨 계정' 열이 없습니다. 'MS 계정' 열 오른쪽에 '센스쿨 계정' 열을 더한 뒤 다시 해 주세요.`, warnings };
  if (!first.changes.length) return { ok: true, plan: first, warnings };
  step('학생 통합 자료 보관본 만드는 중…');
  const buf = await downloadRef(graph, ref);
  const b = await saveBackup(graph, ref, buf, `${year}학년도 센스쿨 계정 넣기 전 ${stamp()}`);
  // 보관본을 만든 판(eTag)과 지금 파일이 같아야 쓴다(그사이 누가 고쳤으면 보관본으로 되돌릴 때 그 내용이 사라짐)
  const cur = await graph.call<{ eTag?: string }>('GET', `/drives/${ref.driveId}/items/${ref.id}?$select=eTag`).catch(() => undefined);
  if (!cur || !cur.eTag || !ref.eTag || cur.eTag !== ref.eTag)
    return { ok: false, backup: b.name, error: `그사이 ${FILE_LABEL.roster}가 바뀌었습니다. 다시 올려 미리 본 뒤 해 주세요(아무것도 바꾸지 않았습니다).`, warnings };
  // 쓰기 직전 읽기부터 다시 읽어 확인하기·되돌리기까지 한 엑셀 세션 안에서(세션 없이 보내면 방금 쓴 칸이 옛 값으로 읽혀 잘못 실패로 봄, 2026-12-24 신고)
  const r0 = await inWorkbookSession(graph, ref.driveId, ref.id, async (): Promise<ISenApplyResult> => {
    const p = planSenColumn(await book.rows(sheet), upload);
    if (p.col !== first.col || p.header !== first.header || p.changes.length !== first.changes.length)
      return { ok: false, backup: b.name, error: `그사이 '${sheet}' 시트가 바뀌었습니다. 다시 올려 미리 본 뒤 해 주세요(아무것도 바꾸지 않았습니다).`, warnings };
    // '바꾸기 전으로 되돌리기'가 이 보관본을 쓰게 기록을 먼저 남긴다(검토 5회차 F4)
    const history: INyHistory = {
      at: new Date().toISOString(),
      by: opts.by || '',
      year,
      parts: ['센스쿨 계정'],
      backups: [{ kind: 'roster', driveId: ref.driveId, id: b.id, name: b.name, webUrl: b.webUrl, target: { driveId: ref.driveId, id: ref.id, name: ref.name, webUrl: ref.webUrl } }],
      status: 'running'
    };
    if (opts.saveRunning) {
      try {
        await opts.saveRunning(history);
      } catch (e) {
        return { ok: false, backup: b.name, error: `바꾸기 기록을 앱 설정 파일에 남기지 못해 바꾸지 않았습니다. 잠시 뒤 다시 해 주세요. ${friendlyError(e)}`, warnings };
      }
    }
    const ws = await book.ws(sheet);
    const sorted = p.changes.slice().sort((x, y) => x.row - y.row);
    /** 실제로 쓴(PATCH가 성공한) 줄 번호 */
    const written: { [row: number]: true } = {};
    /** PATCH가 오류(502·504·네트워크 끊김 등)로 끝나 서버에 쓰였는지 모르는 줄(검토 7회차 H2) */
    const maybe: { [row: number]: true } = {};
    const wroteAny = (): boolean => Object.keys(written).length > 0;
    /** 센스쿨 열의 이어진 줄끼리 묶어 PATCH(done: 성공한 묶음, fail: 오류로 끝난 묶음) */
    const patchSen = async (cells: { row: number; text: string }[], done?: (part: { row: number }[]) => void, fail?: (part: { row: number }[]) => void): Promise<void> => {
      for (let i = 0; i < cells.length; ) {
        let j = i;
        while (j + 1 < cells.length && cells[j + 1].row === cells[j].row + 1) j++;
        const part = cells.slice(i, j + 1);
        const a = `${colName(p.col)}${part[0].row}:${colName(p.col)}${part[part.length - 1].row}`;
        try {
          await retryLocked(() => graph.call('PATCH', `${ws}/range(address='${a}')`, { values: part.map((c) => [cellValue(c.text)]) }));
        } catch (e) {
          // 응답을 잃었어도 서버에는 쓰였을 수 있다
          if (fail) fail(part);
          throw e;
        }
        if (done) done(part);
        i = j + 1;
      }
    };
    const cellOf = (row: string[] | undefined, i: number): string => (row && i >= 0 && row[i] !== undefined && row[i] !== null ? String(row[i]).trim() : '');
    /** 센스쿨 칸이 모두 처음 값 그대로인지(아무것도 쓰이지 않음) */
    const noneWritten = async (): Promise<boolean> => {
      const now = await book.rows(sheet);
      return sorted.every((c) => cellOf(now[c.row - 1], p.col) === c.before);
    };
    try {
      step('센스쿨 계정 칸에 쓰는 중…');
      await book.unprotected(sheet, async () => {
        await patchSen(
          sorted.map((c) => ({ row: c.row, text: c.after })),
          (part) => part.forEach((c) => (written[c.row] = true)),
          (part) => part.forEach((c) => (maybe[c.row] = true))
        );
      });
      step('다시 읽어 확인하는 중…');
      /** 쓴 줄의 학번(학번 열이 없으면 학년·반·번호로 계산한 그대로 둠)과 값이 맞는지 본다. 다르면 그 까닭 */
      const wrong = async (): Promise<string | undefined> => {
        const check = await book.rows(sheet);
        const hd = targetHeader(check, 'student');
        const ii = hd >= 0 ? colOf(check[hd], 'id') : -1;
        const si = hd >= 0 ? colOf(check[hd], 'sen') : -1;
        const bad = sorted.filter((c) => cellOf(check[c.row - 1], si) !== c.after || (ii >= 0 && cellOf(check[c.row - 1], ii).replace(/\s/g, '') !== c.id));
        return hd !== p.header || si !== p.col || bad.length ? `다시 읽어 보니 ${bad.length || '일부'}칸이 올린 값과 다릅니다.` : undefined;
      };
      let why = await wrong();
      // 쓴 직후에는 옛 값이 읽힐 수 있어 바로 되돌리지 않고, 잠깐씩 기다렸다 두 번 더 읽어 그래도 다를 때만 멈춘다(applyPlan과 같게)
      for (let i = 0; why && i < 2; i++) {
        step('저장이 반영되기를 잠시 기다리는 중… (잠시만 기다려 주세요)');
        await verifyPause(i);
        why = await wrong();
      }
      if (why) throw new Error(why);
    } catch (e) {
      const w = warnings.concat(book.warnings);
      const untouched: INyHistory = { ...history, parts: [], status: 'failed', restored: true };
      const none = `센스쿨 계정을 쓰지 못했습니다(바뀐 칸 없음). ${friendlyError(e)}`;
      if (!wroteAny()) {
        // 성공한 쓰기가 없어도 오류로 끝난 쓰기가 서버에 들어갔을 수 있어 칸을 다시 읽어 본다(검토 7회차 H2).
        // 읽지 못하면 쓰기를 보낸 적이 있을 때 바뀌었을 수도 있다고 본다
        const clean = await noneWritten().catch(() => Object.keys(maybe).length === 0);
        if (clean) return { ok: false, backup: b.name, restored: true, history: untouched, error: none, warnings: w };
      }
      // 앱이 쓴(또는 썼을 수도 있는) 칸만 처음 값으로 되돌린다(파일 전체를 덮지 않음, 검토 7회차 H4)
      const touched: ISenRestoreCell[] = sorted
        .filter((c) => written[c.row] || maybe[c.row])
        .map((c) => ({ row: c.row, id: c.id, before: c.before, after: c.after, maybe: !written[c.row] }));
      const r = await restoreSen(
        {
          read: () => book.rows(sheet),
          write: (cells) => book.unprotected(sheet, () => patchSen(cells)),
          header: p.header,
          senCol: p.col
        },
        touched,
        b.name
      );
      if (r.untouched) return { ok: false, backup: b.name, restored: true, history: untouched, error: none, warnings: w };
      const h: INyHistory = { ...history, status: 'failed', restored: r.ok };
      if (r.ok)
        return {
          ok: false,
          backup: b.name,
          restored: true,
          history: h,
          error: `센스쿨 계정을 쓰다가 멈춰 앱이 쓴 칸을 처음 값으로 되돌렸습니다(보관본 '${b.name}'도 남아 있습니다). ${friendlyError(e)}`,
          warnings: w
        };
      return { ok: false, backup: b.name, restored: false, history: h, error: `센스쿨 계정을 쓰다가 멈췄습니다. ${r.why} ${friendlyError(e)}`, warnings: w };
    }
    return { ok: true, plan: p, backup: b.name, history, warnings: warnings.concat(book.warnings) };
  });
  if (!r0.ok || !r0.history) return r0;
  const running = r0.history;
  // 바꾼 직후 eTag(되돌리기 전에 그 뒤 고친 것이 있는지 비교)
  const after = await graph.call<{ eTag?: string }>('GET', `/drives/${ref.driveId}/items/${ref.id}?$select=eTag`).catch(() => undefined);
  const done: INyHistory = {
    ...running,
    status: 'done',
    backups: running.backups.map((x) => ({ ...x, ...(after && after.eTag ? { afterETag: after.eTag } : {}), afterAt: new Date().toISOString() }))
  };
  return { ...r0, history: done };
}

/** 센스쿨 계정을 쓰다 멈췄을 때 되돌릴 칸(maybe: 쓰기가 오류로 끝나 쓰였는지 모르는 칸) */
export interface ISenRestoreCell {
  row: number;
  id: string;
  before: string;
  after: string;
  maybe?: boolean;
}

/**
 * 센스쿨 계정을 쓰다 멈췄을 때 앱이 쓴 칸만 처음 값으로 되돌린다(검토 6회차 G4, 7회차 H4).
 * 파일 전체를 보관본으로 덮지 않으므로 그사이 다른 분이 다른 칸을 고쳤어도 지워지지 않는다.
 * - 시트를 다시 읽어 머리글·센스쿨 열 자리가 같고, 되돌릴 줄의 학번이 그대로이고,
 *   센스쿨 칸이 처음 값이나 앱이 쓴 값일 때만 되돌린다(다른 값이면 다른 분이 고친 것이라 아무것도 쓰지 않는다)
 * - 칸이 모두 처음 값이면 아무것도 쓰이지 않은 것(untouched)
 * - 되돌린 뒤 다시 읽어 처음 값이 맞는지 본다
 * - 쓴 직후에는 옛 값이 읽힐 수 있어, 다르게 읽히면 잠깐씩 기다렸다 두 번 더 읽는다
 */
export async function restoreSen(
  io: { read: () => Promise<string[][]>; write: (cells: { row: number; text: string }[]) => Promise<void>; header: number; senCol: number },
  cells: ISenRestoreCell[],
  backupName: string
): Promise<{ ok: boolean; why: string; untouched?: boolean; conflict?: boolean }> {
  // '멈췄'은 부르는 쪽 오류 글 앞에 한 번만 쓴다(검토 8회차 I4)
  const head = '일부 학생 칸이 바뀌었을 수 있습니다.';
  const look = `학생 통합 자료의 센스쿨 계정 칸을 보관 폴더의 '${backupName}'와 견주어 확인해 주세요.`;
  const cellOf = (row: string[] | undefined, i: number): string => (row && i >= 0 && row[i] !== undefined && row[i] !== null ? String(row[i]).trim() : '');
  const sq = (v: string): string => v.replace(/\s/g, '');
  try {
    let now = await io.read();
    // 쓰기가 성공한 칸이 처음 값으로 읽히면 아직 옛 값이 읽힌 것일 수 있어 잠깐씩 기다렸다 두 번 더 읽는다('바뀐 칸 없음'이라 잘못 알리지 않게)
    for (let i = 0; i < 2 && cells.some((c) => !c.maybe && cellOf(now[c.row - 1], io.senCol) === c.before); i++) {
      await verifyPause(i);
      now = await io.read();
    }
    const hd = targetHeader(now, 'student');
    const ii = hd >= 0 ? colOf(now[hd], 'id') : -1;
    const si = hd >= 0 ? colOf(now[hd], 'sen') : -1;
    // 줄이 밀렸거나(학번이 다름) 열 자리가 바뀌었으면 엉뚱한 학생 칸에 쓰게 되어 되돌리지 않는다
    const moved = hd !== io.header || si !== io.senCol || cells.some((c) => ii >= 0 && sq(cellOf(now[c.row - 1], ii)) !== c.id);
    // 처음 값도 앱이 쓴 값도 아니면 다른 분이 고친 칸
    const other = cells.some((c) => {
      const v = cellOf(now[c.row - 1], io.senCol);
      return v !== c.before && v !== c.after;
    });
    if (moved || other) return { ok: false, conflict: true, why: `${head} 그사이 다른 분이 고친 칸이 있어 앱이 되돌리지 않았습니다. ${look}` };
    const fix = cells.filter((c) => cellOf(now[c.row - 1], io.senCol) !== c.before);
    if (!fix.length) return { ok: true, why: '', untouched: true };
    await io.write(fix.map((c) => ({ row: c.row, text: c.before })));
    const differs = async (): Promise<boolean> => {
      const back = await io.read();
      return fix.some((c) => cellOf(back[c.row - 1], io.senCol) !== c.before);
    };
    let left = await differs();
    for (let i = 0; left && i < 2; i++) {
      await verifyPause(i);
      left = await differs();
    }
    if (left) return { ok: false, why: `${head} 앱이 되돌린 칸을 다시 읽어 보니 처음 값과 다릅니다. ${look}` };
    return { ok: true, why: '' };
  } catch (e) {
    return { ok: false, why: `${head} 앱이 되돌리지 못했습니다. ${look} (${friendlyError(e)})` };
  }
}
