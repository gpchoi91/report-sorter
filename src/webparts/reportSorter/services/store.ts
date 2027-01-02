import { Graph, IDriveItem, friendlyError, getAllPages, isStatus, outcomeUnknown, readbackSleep } from './graph';
import type { ISavedMsg } from './directChat';
import { pool } from './pool';

/**
 * 앱 설정 폴더(공유 링크로 지정한 폴더 안 '00. 앱 설정')에 JSON으로 저장하는 정보.
 *  - 편의 기능 설정.json: 학교 전체 설정(관리자, 수업 변경 담당자 등)
 *  - 사용자 설정/{계정}.json: 선생님 한 분의 설정(채팅 묶음, 올린 기록 등). 예전에는 브라우저(이 컴퓨터)에 저장했다
 */

export interface IStoreLocation {
  driveId: string;
  /** '00. 앱 설정' 폴더 id */
  folderId?: string;
  /** folderId를 못 구했을 때: 드라이브 루트 기준 경로 */
  path?: string;
  webUrl?: string;
}

function toBuf(obj: unknown): ArrayBuffer {
  const b = new TextEncoder().encode(JSON.stringify(obj, undefined, 2));
  return b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) as ArrayBuffer;
}

export async function readJson<T>(graph: Graph, loc: IStoreLocation, rel: string): Promise<T | undefined> {
  try {
    const buf: unknown = loc.folderId
      ? await graph.downloadAt(loc.driveId, loc.folderId, rel)
      : await graph.download(loc.driveId, `${loc.path}/${rel}`);
    if (buf instanceof ArrayBuffer) {
      const text = new TextDecoder('utf-8').decode(buf).trim();
      // 빈 파일은 '아직 아무것도 없음'
      return (text ? JSON.parse(text) : undefined) as T;
    }
    return buf as T;
  } catch (e) {
    if (isStatus(e, 404)) return undefined;
    throw e;
  }
}

/**
 * 통째로 덮어쓴다(읽은 뒤 누가 바꿨는지 보지 않음). 여럿이 같이 고치는 파일은 writeJsonIf·updateJson을 쓴다.
 * opts.tag(또는 tag: undefined로 '없던 파일')를 주면 writeJsonIf와 같다(판이 다르면 StoreConflictError).
 */
export async function writeJson(graph: Graph, loc: IStoreLocation, rel: string, obj: unknown, opts?: { tag: IJsonTag | undefined }): Promise<void> {
  if (opts) {
    await writeJsonIf(graph, loc, rel, obj, opts.tag);
    return;
  }
  if (loc.folderId) await graph.uploadAt(loc.driveId, loc.folderId, rel, toBuf(obj));
  else await graph.upload(loc.driveId, `${loc.path}/${rel}`, toBuf(obj), 'replace');
}

// ---------------------------------------------------------------- 판(eTag)을 보고 쓰기(덮어쓰기 막기)

/** 읽은 파일의 판. 쓸 때 이 판 그대로일 때만 바꾼다 */
export interface IJsonTag {
  itemId: string;
  /** 비어 있으면 서버가 판을 알려 주지 않은 것: 대신 sum(읽은 내용의 지문)으로 그사이 바뀌었는지 본다 */
  eTag: string;
  /** eTag를 못 받았을 때 읽은(또는 쓴) 내용의 지문 */
  sum?: string;
  /** 서버가 적은 그 판의 고친 시각(lastModifiedDateTime, 있을 때만). 기기 시계 대신 견줄 때(W-23) */
  at?: string;
}

/** 내용 지문(같은 내용이면 같은 값). eTag가 없을 때 그사이 바뀌었는지 견주는 데만 쓴다 */
export function jsonSum(value: unknown): string {
  const t = value === undefined ? '' : JSON.stringify(value);
  // FNV-1a 두 갈래(32비트 둘)와 길이: 우연히 같을 일이 거의 없다
  let a = 0x811c9dc5;
  let b = 0x01000193 ^ t.length;
  for (let i = 0; i < t.length; i++) {
    const c = t.charCodeAt(i);
    a = Math.imul(a ^ c, 0x01000193) >>> 0;
    b = Math.imul(b ^ c, 0x5bd1e995) >>> 0;
  }
  return `${t.length}:${a.toString(16)}:${b.toString(16)}`;
}

/** 판과 함께 읽은 내용. tag가 없으면 파일이 아직 없음 */
export interface ITaggedJson<T> {
  value: T | undefined;
  tag: IJsonTag | undefined;
}

/** 읽은 뒤 그사이 다른 사람(또는 다른 기기)이 먼저 저장해서 쓰지 않았다 */
export class StoreConflictError extends Error {
  public readonly status: number = 412;
  public readonly code: string = 'storeConflict';
  public readonly rel: string;
  constructor(rel: string) {
    super('그사이 다른 분이 먼저 저장했습니다. 다시 불러온 뒤 저장해 주세요.');
    // ES5로 컴파일해도 instanceof가 맞게
    Object.setPrototypeOf(this, StoreConflictError.prototype);
    this.name = 'StoreConflictError';
    this.rel = rel;
  }
}

/** 저장 충돌(다른 사람이 먼저 저장)인가 */
export function isStoreConflict(e: unknown): e is StoreConflictError {
  return !!e && typeof e === 'object' && (e as { code?: string }).code === 'storeConflict';
}

async function itemOf(graph: Graph, loc: IStoreLocation, rel: string): Promise<IDriveItem | undefined> {
  return loc.folderId ? graph.childAt(loc.driveId, loc.folderId, rel) : graph.getItemByPath(loc.driveId, `${loc.path}/${rel}`);
}

const tagOf = (it: IDriveItem | undefined): IJsonTag | undefined =>
  it && it.id && it.eTag ? { itemId: it.id, eTag: it.eTag, ...(it.lastModifiedDateTime ? { at: it.lastModifiedDateTime } : {}) } : undefined;

/** 받은 내용이 파일 바이트인가(시험 환경처럼 ArrayBuffer가 다른 창의 것이어도 맞게) */
const isBuf = (b: unknown): b is ArrayBuffer => b instanceof ArrayBuffer || Object.prototype.toString.call(b) === '[object ArrayBuffer]';

/**
 * 판(eTag)과 함께 읽는다. 판을 먼저 읽고 내용을 읽으므로, 그 사이에 바뀌면 판이 옛것이 되어 다음 쓰기가 충돌로 멈춘다(덮어쓰지 않음).
 * 올린 직후에는 서버가 새 판에 옛 내용을 줄 때가 있어(graph.ownWrite), 방금 내가 올린 판이면 올린 내용을 쓰고,
 * 받은 크기가 판의 크기와 다르면 잠깐 뒤 한 번 더 받는다(앞에 저장한 것이 사라지지 않게)
 */
export async function readJsonTagged<T>(graph: Graph, loc: IStoreLocation, rel: string): Promise<ITaggedJson<T>> {
  const it = await itemOf(graph, loc, rel);
  if (!it) return { value: undefined, tag: undefined };
  const get = (): Promise<unknown> => graph.call<unknown>('GET', `/drives/${loc.driveId}/items/${it.id}/content`, undefined, undefined, undefined, true);
  // 시험용 가짜 graph에는 ownWrite가 없을 수 있다
  let buf: unknown = typeof graph.ownWrite === 'function' ? graph.ownWrite(it) : undefined;
  try {
    if (!buf) {
      buf = await get();
      if (isBuf(buf) && typeof it.size === 'number' && buf.byteLength !== it.size) {
        await readbackSleep(0);
        buf = await get();
      }
    }
  } catch (e) {
    // 판을 읽은 뒤 지워졌다: 없는 파일
    if (isStatus(e, 404)) return { value: undefined, tag: undefined };
    throw e;
  }
  let value: T | undefined;
  if (isBuf(buf)) {
    const text = new TextDecoder('utf-8').decode(buf).trim();
    value = (text ? JSON.parse(text) : undefined) as T | undefined;
  } else value = buf as T;
  // 판(eTag)이 없는 응답이면 한 번 더 물어 본다. 그래도 없으면 읽은 내용의 지문을 판 대신 둔다(쓰기 전에 견줌, R1C-11)
  const tag = tagOf(it) || tagOf(await itemOf(graph, loc, rel).catch(() => undefined));
  return { value, tag: tag || { itemId: it.id, eTag: '', sum: jsonSum(value) } };
}

/**
 * 판(eTag)을 모르는 채 쓰려 할 때: 지금 내용을 다시 읽어 읽을 때의 지문(sum)과 같을 때만 쓸 판을 돌려준다.
 * 다르거나 지문도 없으면(그사이 바뀌었는지 알 수 없음) StoreConflictError: 조용히 덮어쓰지 않는다.
 */
async function freshTag(graph: Graph, loc: IStoreLocation, rel: string, tag: IJsonTag): Promise<IJsonTag> {
  const now = await readJsonTagged<unknown>(graph, loc, rel);
  if (!now.tag || now.tag.itemId !== tag.itemId || tag.sum === undefined || jsonSum(now.value) !== tag.sum) throw new StoreConflictError(rel);
  return now.tag;
}

/**
 * 읽을 때의 판(tag)일 때만 쓴다. tag가 없으면 '없던 파일'일 때만 만든다.
 * 그사이 누가 바꿨거나(412)·지웠거나(404)·먼저 만들었으면(409) StoreConflictError. 쓴 뒤의 새 판을 돌려준다.
 */
export async function writeJsonIf(graph: Graph, loc: IStoreLocation, rel: string, obj: unknown, tag: IJsonTag | undefined): Promise<IJsonTag> {
  const buf = toBuf(obj);
  let it: IDriveItem | undefined;
  // 판을 모르면(읽을 때 eTag가 없었음) 지금 내용을 다시 읽어 그대로인지 확인하고, 그때 받은 판으로 쓴다
  const use = tag && !tag.eTag ? await freshTag(graph, loc, rel, tag) : tag;
  try {
    if (use) {
      // 그래도 판이 비면(서버가 끝내 안 줌) 방금 내용을 견준 것으로 갈음하고 조건 없이 쓴다
      it = await graph.replaceContent(loc.driveId, use.itemId, buf, use.eTag || undefined);
    } else if (loc.folderId) it = await graph.uploadIn(loc.driveId, loc.folderId, rel, buf, 'fail');
    else it = await graph.upload(loc.driveId, `${loc.path}/${rel}`, buf, 'fail');
  } catch (e) {
    // 결과 모름(저절로 다시 보내기까지 모두 5xx·끊김, R16C-3): 들어갔을 수 있으니 다시 읽어 내 내용이면 성공, 아니면 그 오류 그대로
    const unknown = outcomeUnknown(e);
    if (!(unknown || isStatus(e, 412) || isStatus(e, 409) || (tag && isStatus(e, 404)))) throw e;
    // 응답만 끊겨 다시 보낸 내 저장이 충돌로 보인 것일 수 있다: 지금 내용이 내가 쓴 것과 같으면 성공
    const now = await readJsonTagged<unknown>(graph, loc, rel).catch(() => undefined);
    if (now && now.tag && JSON.stringify(now.value) === JSON.stringify(obj)) return now.tag;
    if (unknown) throw e;
    throw new StoreConflictError(rel);
  }
  const t = tagOf(it);
  if (t) return t;
  // 응답에 판이 없으면 한 번 더 읽어 다음 저장에 쓸 판을 얻는다
  const again = tagOf(await itemOf(graph, loc, rel));
  // 끝내 판이 없으면 쓴 내용의 지문을 둔다(다음 저장이 그사이 바뀌었는지 견줄 수 있게)
  return again || { itemId: (it && it.id) || (tag && tag.itemId) || '', eTag: '', sum: jsonSum(JSON.parse(JSON.stringify(obj === undefined ? null : obj))) };
}

/**
 * 최신 내용을 읽어 mutate로 바꾼 뒤 판을 보고 쓴다. 그사이 누가 저장했으면 다시 읽어 mutate를 다시 적용한다.
 * mutate가 undefined를 돌려주면 쓰지 않는다(바꿀 것 없음). tries번 모두 충돌하면 StoreConflictError.
 * 쓴(또는 바꿀 것이 없어 그대로인) 내용을 돌려준다.
 */
export async function updateJson<T>(
  graph: Graph,
  loc: IStoreLocation,
  rel: string,
  mutate: (cur: T | undefined) => T | undefined,
  tries: number = 4
): Promise<T | undefined> {
  for (let n = 0; n < Math.max(1, tries); n++) {
    const cur = await readJsonTagged<T>(graph, loc, rel);
    const next = mutate(cur.value);
    if (next === undefined) return cur.value;
    try {
      await writeJsonIf(graph, loc, rel, next, cur.tag);
      return next;
    } catch (e) {
      if (!isStoreConflict(e)) throw e;
    }
  }
  throw new StoreConflictError(rel);
}

/** 판 목록에서 지금 판을 뺀 지난 판(판 번호가 가장 큰 것이 지금 판, 목록 순서에 기대지 않는다) */
function oldVersionIds(list: { id: string }[]): string[] {
  const num = (id: string): number => {
    const n = parseFloat(id);
    return isFinite(n) ? n : -1;
  };
  return list
    .filter((v) => v && typeof v.id === 'string' && v.id !== 'current')
    .sort((a, b) => num(b.id) - num(a.id))
    .slice(1)
    .map((v) => v.id);
}

/** 지난 판(지금 판 말고)이 남아 있는지. 판 목록은 Graph로만 읽으므로 SharePoint 동의가 없어도 된다 */
export async function hasOldVersions(graph: Graph, loc: IStoreLocation, rel: string): Promise<boolean> {
  const it = await itemOf(graph, loc, rel);
  if (!it) return false;
  const list = await getAllPages<{ id: string }>(graph, `/drives/${loc.driveId}/items/${it.id}/versions`);
  return oldVersionIds(list.value).length > 0;
}

/**
 * 파일의 지난 판(버전 기록)을 지운다(지금 판만 남김). 지운 내용이 판 기록에 남아 다른 분이 볼 수 있을 때 쓴다(R1F-6).
 * Microsoft Graph(v1.0)의 판 기능은 목록·받기·되돌리기뿐이라 지우기가 없다(R2C-13·R2F-11). 그래서 SharePoint REST의
 * 파일 판 모음 지우기(`web/GetFileById(…)/versions/DeleteAll()`)를 쓴다.
 * 앱을 열 때 저절로 하는 일에서는 동의 창을 띄우지 않는다. 관리자가 단추로 할 때만 opts.ask(동의 창을 띄워도 됨, R3F-16).
 * 지운 뒤 판 목록을 다시 읽어 정말 줄었는지 본다.
 * done = 지움, none = 지울 판이 없음, manual = 지우지 못함(권한·동의 없음·서버가 막음: 관리자가 SharePoint '버전 기록'에서 지워야 함)
 */
export async function deleteOldVersions(graph: Graph, loc: IStoreLocation, rel: string, opts?: { ask?: boolean }): Promise<'done' | 'none' | 'manual'> {
  const it = await itemOf(graph, loc, rel);
  if (!it) return 'none';
  return deleteItemVersions(graph, loc.driveId, it.id, !!(opts && opts.ask));
}

async function deleteItemVersions(graph: Graph, driveId: string, itemId: string, ask: boolean): Promise<'done' | 'none' | 'manual'> {
  const base = `/drives/${driveId}/items/${itemId}/versions`;
  const list = await getAllPages<{ id: string }>(graph, base);
  if (!oldVersionIds(list.value).length) return 'none';
  try {
    const meta = await graph.call<{ sharepointIds?: { siteUrl?: string; listItemUniqueId?: string } }>('GET', `/drives/${driveId}/items/${itemId}?$select=id,sharepointIds`);
    const ids = meta && meta.sharepointIds;
    const uid = ids && ids.listItemUniqueId ? ids.listItemUniqueId.replace(/[{}]/g, '') : '';
    // 개인 OneDrive가 아니라 학교 SharePoint 라이브러리의 파일만(사이트 주소·파일 고유 번호가 있어야 함)
    if (!ids || !ids.siteUrl || !/^[0-9a-f-]{36}$/i.test(uid)) return 'manual';
    await graph.sp(ids.siteUrl, 'POST', `web/GetFileById('${uid}')/versions/DeleteAll()`, undefined, undefined, !ask);
  } catch {
    return 'manual';
  }
  // 정말 지워졌는지 다시 본다(서버가 조용히 남겼으면 관리자 안내)
  const after = await getAllPages<{ id: string }>(graph, base).catch(() => undefined);
  return after && !oldVersionIds(after.value).length ? 'done' : 'manual';
}

/** 폴더 안 파일들의 지난 판 정리 결과(관리자 화면) */
export interface IFolderVersionsResult {
  /** 지난 판을 지운 파일 수 */
  done: number;
  /** 지울 판이 없던 파일 수 */
  none: number;
  /** 지우지 못한 파일 이름(관리자가 SharePoint에서 손으로) */
  manual: string[];
}

/**
 * 관리자 일괄 정리(R3F-16): 앱 설정 폴더 안 dir 폴더(예: '사용자 설정')의 .json 파일마다 지난 판을 지운다.
 * 선생님 화면은 동의 창 없이 해 보다가 대부분 못 지우므로(학교 SharePoint 동의 없음), 관리자가 한 번에 정리한다.
 * 관리자 단추로만 부르므로 SharePoint 권한 동의 창이 뜰 수 있다. 4개씩만 동시에(요청 과다 막기).
 * 폴더가 없으면 모두 0. 폴더를 읽지 못하면 오류를 그대로 던진다.
 */
export async function deleteOldVersionsIn(
  graph: Graph,
  loc: IStoreLocation,
  dir: string,
  onProgress?: (doneCount: number, total: number) => void
): Promise<IFolderVersionsResult> {
  const folder = await itemOf(graph, loc, dir);
  const out: IFolderVersionsResult = { done: 0, none: 0, manual: [] };
  if (!folder) return out;
  const items = (await graph.listChildren(loc.driveId, folder.id)) as { id: string; name: string; folder?: unknown }[];
  const files = items.filter((i) => i && !i.folder && /\.json$/i.test(i.name));
  let n = 0;
  const one = async (f: { id: string; name: string }): Promise<void> => {
    const r = await deleteItemVersions(graph, loc.driveId, f.id, true).catch((): 'manual' => 'manual');
    if (r === 'done') out.done++;
    else if (r === 'none') out.none++;
    else out.manual.push(f.name);
    n++;
    if (onProgress) onProgress(n, files.length);
  };
  // 첫 파일은 혼자(동의 창이 필요하면 한 번만 뜨게), 나머지는 4개씩
  if (files.length) await one(files[0]);
  await pool(files.slice(1), 4, one);
  out.manual.sort();
  return out;
}

// ---------------------------------------------------------------- 선생님 한 분의 설정

export interface IUserData {
  chatGroups?: { name: string; ids: string[] }[];
  history?: unknown[];
  help?: boolean;
  copilotRequest?: string;
  /** 처음 화면 '오늘 한눈에' 접기 */
  todayFolded?: boolean;
  /** 오늘 한눈에에서 숨긴 칸(classes·changes·duty·week·meal) */
  todayHidden?: string[];
  /** 처음 화면에서 내가 닫아 둔 기능 타일 */
  myHiddenTiles?: string[];
  /** 처음 화면 타일 크기: small = 이름만, large = 설명까지(고른 적 없으면 휴대폰 이름만·PC 설명까지) */
  tileSize?: 'small' | 'large';
  /** 휴대폰(좁은 화면)에서의 타일 크기(PC와 따로) */
  tileSizePhone?: 'small' | 'large';
  /** 내가 끌어서 정한 처음 화면 타일 순서(관리자 순서 위에 얹음, 없는 기능은 관리자 순서대로 뒤에) */
  myTileOrder?: string[];
  /** 내가 정한 처음 화면 묶음 순서(묶음 id, services/homeGroups.ts) */
  myGroupOrder?: string[];
  /** 내가 다른 묶음으로 옮긴 기능(기능 key → 묶음 id) */
  myTilePlace?: { [key: string]: string };
  /** 내가 바꾼 묶음 이름(묶음 id → 이름) */
  myGroupNames?: { [id: string]: string };
  /** 글자 크기 배수(고른 적 없으면 보통). 휴대폰은 따로 */
  textSize?: number;
  textSizePhone?: number;
  /**
   * 옛 자리: 1:1 대화에서 저장한 메시지. 이 파일은 공용 설정 폴더에 있어 다른 선생님도 열 수 있으므로
   * 지금은 본인 OneDrive 앱 폴더(services/savedMsgs.ts)에 두고, 여기 남은 것은 처음 열 때 옮긴 뒤 지운다. 새로 쓰지 않는다
   */
  savedMsgs?: ISavedMsg[];
  /** 옛 저장한 메시지를 이 파일에서 뺐지만 이 파일의 지난 판(옛 내용)을 아직 지우지 못함(services/savedMsgs.ts) */
  savedVersionsLeft?: boolean;
  /** 지난 판 지우기를 마지막으로 해 보고 못 지운 때(ISO). 7일 안에는 다시 해 보지 않는다(R2C-13) */
  savedVersionsTriedAt?: string;
  /** 옛 목록을 뺀 뒤 처음 본 지금 판 번호. 이보다 앞 판에만 옛 내용이 있다(그 뒤 판은 깨끗함, R4F-7) */
  savedVersionsCut?: number;
  /** 부서 공간: 부서 id → 부서 공지를 마지막으로 본 때(처음 화면 '새 공지' 표시) */
  deptSeen?: { [id: string]: string };
}

let cache: IUserData = {};
/** 마지막으로 파일과 맞춘 내용(바뀐 칸만 골라 저장하려고) */
let base: IUserData = {};
let saver: ((d: IUserData, quick?: boolean) => Promise<void>) | undefined;
let timer: ReturnType<typeof setTimeout> | undefined;
/** 저장이 겹치지 않게 차례로 */
let saving: Promise<void> = Promise.resolve();
let saveFailed = false;
/** 내 설정 파일의 자리(읽기에 성공했을 때만) */
let fileRef: { loc: IStoreLocation; rel: string } | undefined;
/** 마지막으로 읽거나 쓴 내 설정 파일의 판(창을 닫을 때의 빠른 저장이 이 판일 때만 쓰게, N-4) */
let fileTag: IJsonTag | undefined;
/** 내 설정 파일이 깨져(JSON이 아님) 저장을 멈췄다: 자리와 계정(복구 단추용, N-5) */
let brokenRef: { graph: Graph; loc: IStoreLocation; rel: string; account: string; bak?: string; bakText?: string } | undefined;

const isPlain = (v: unknown): v is Record<string, unknown> => !!v && typeof v === 'object' && !Array.isArray(v);

/** 창을 닫을 때 다른 기기가 먼저 저장해서 쓰지 못한 바뀐 칸(다음에 앱을 열 때 최신 내용에 얹는다, N-4) */
interface IPendingUserData {
  mine: IUserData;
  start: IUserData;
  /** 남긴 때(이 기기 시각, ISO). 그 뒤에 다른 기기가 저장했는지 견준다(R3C-12) */
  at?: string;
}

/** 남긴 변경을 얹지 않고 버리기까지(30일): 오래된 변경이 그사이 다른 기기에서 바꾼 설정을 되돌리지 않게 */
const PENDING_MAX_MS = 30 * 86400000;
/** 기기 시계 차이를 봐 주는 폭(2분) */
const PENDING_SKEW_MS = 2 * 60000;

/**
 * 남긴 변경(pending)을 지금 파일 내용(latest)에 얹을 때 쓸 '내 바뀐 칸'(R3C-12).
 * 남긴 뒤에 다른 기기가 다시 저장했으면(파일 수정 시각 latestAt이 남긴 때보다 뒤) 그쪽도 바꾼 칸은 더 새 값이므로
 * 그 칸은 내 것을 버린다(start 값으로 돌려 '안 바꿈'으로 만든다). 다른 쪽이 손대지 않은 칸만 얹는다.
 * 남긴 때를 모르거나(예전 형식) 30일이 넘었으면 버린다(undefined).
 */
export function pendingToApply(p: IPendingUserData, latest: IUserData, latestAt: string | undefined, now: number = Date.now()): IUserData | undefined {
  const at = Date.parse(p.at || '');
  if (!isFinite(at) || now - at > PENDING_MAX_MS) return undefined;
  const t = Date.parse(latestAt || '');
  // 파일 수정 시각을 모르면 더 새 저장이 있었는지 알 수 없으므로 겹치는 칸은 지금 파일 쪽을 지킨다
  const savedAfter = !isFinite(t) || t > at + PENDING_SKEW_MS;
  if (!savedAfter) return p.mine;
  return keepTheirs(p.mine, p.start, latest) as IUserData;
}

/** mine에서 latest도 start와 다르게 바꾼 칸(양쪽이 바꾼 칸)은 start 값으로 돌린다(객체 칸은 안쪽 키까지) */
function keepTheirs(mine: unknown, start: unknown, latest: unknown): unknown {
  const m = (isPlain(mine) ? mine : {}) as Record<string, unknown>;
  const b = (isPlain(start) ? start : {}) as Record<string, unknown>;
  const l = (isPlain(latest) ? latest : {}) as Record<string, unknown>;
  const out: Record<string, unknown> = { ...m };
  const same = (x: unknown, y: unknown): boolean => JSON.stringify(x) === JSON.stringify(y);
  new Set([...Object.keys(m), ...Object.keys(b)]).forEach((k) => {
    if (same(m[k], b[k]) || same(l[k], b[k])) return;
    if (isPlain(m[k]) && isPlain(b[k]) && isPlain(l[k])) out[k] = keepTheirs(m[k], b[k], l[k]);
    else if (b[k] === undefined) delete out[k];
    else out[k] = b[k];
  });
  return out;
}
const pendingKey = (rel: string): string => `rs-user-pending:${rel}`;
function pendingStore(): Storage | undefined {
  try {
    return typeof window !== 'undefined' && window.localStorage ? window.localStorage : undefined;
  } catch {
    return undefined;
  }
}
function keepPending(rel: string, p: IPendingUserData): void {
  try {
    const ls = pendingStore();
    if (ls) ls.setItem(pendingKey(rel), JSON.stringify(p));
  } catch {
    /* 저장 공간이 없으면 이번 변경은 이 창에서만 */
  }
}
function takePending(rel: string): IPendingUserData | undefined {
  try {
    const ls = pendingStore();
    const t = ls ? ls.getItem(pendingKey(rel)) : null;
    if (!ls || !t) return undefined;
    ls.removeItem(pendingKey(rel));
    const p = JSON.parse(t) as IPendingUserData;
    return p && isPlain(p.mine) && isPlain(p.start) ? p : undefined;
  } catch {
    return undefined;
  }
}

/** 선생님 설정 파일 폴더(앱 설정 폴더 안) */
export const USER_SETTINGS_DIR = '사용자 설정';
export const userFileName = (account: string): string => `${USER_SETTINGS_DIR}/${account.toLowerCase().replace(/[\\/:*?"<>|#%]/g, '_')}.json`;


/**
 * 바뀐 칸만 최신 내용에 얹는다. 다른 기기(휴대폰·PC)나 다른 관리자가 바꾼 다른 칸은 그대로 둔다.
 * mine = 이 화면의 내용, start = 이 화면이 처음 읽은(또는 마지막 저장한) 내용, latest = 지금 파일 내용
 * 객체 칸(features·texts 등)은 안쪽 키 단위로 한 번 더 들어가 합친다. 배열은 통째로 바꾼다.
 * 한쪽이 객체 칸을 통째로 지운 경우:
 *  - 내가 지웠으면 지운 상태를 지킨다(상대가 그 안쪽을 바꿨어도). 내가 손대지 않은 다른 칸만 상대 값.
 *  - 상대가 지웠는데 내가 안쪽을 바꿨으면 내가 바꾼 안쪽 칸만 내 값으로 살린다(안 바꾼 칸은 상대처럼 지운 상태).
 */
export function mergeChanged<T extends object>(mine: T, start: T, latest: T): T {
  const out = { ...((isPlain(latest) ? latest : {}) as object) } as Record<string, unknown>;
  const m = (mine || {}) as Record<string, unknown>;
  const b = (start || {}) as Record<string, unknown>;
  const keys = new Set([...Object.keys(m), ...Object.keys(b)]);
  keys.forEach((k) => {
    if (JSON.stringify(m[k]) === JSON.stringify(b[k])) return;
    // 내가 통째로 지운 칸: 상대가 안쪽을 바꿨어도 지운 상태 유지
    if (m[k] === undefined) delete out[k];
    // 객체 칸: 안쪽 키 단위로. 상대가 통째로 지웠으면(out[k] 없음) 빈 객체에 내가 바꾼 안쪽 칸만 얹는다
    else if (isPlain(m[k]) && (isPlain(out[k]) || out[k] === undefined) && (isPlain(b[k]) || b[k] === undefined))
      out[k] = mergeChanged(m[k] as object, (b[k] || {}) as object, (out[k] || {}) as object);
    // 객체가 아닌 칸(배열·글 등)이나 상대가 다른 꼴로 바꾼 칸: 내가 바꿨으면 내 값
    else out[k] = m[k];
  });
  return out as T;
}

/** 파일 내용을 글자 그대로 읽는다(없으면 undefined). 깨진 JSON을 살펴볼 때 */
export async function readText(graph: Graph, loc: IStoreLocation, rel: string): Promise<string | undefined> {
  try {
    const buf: unknown = loc.folderId
      ? await graph.downloadAt(loc.driveId, loc.folderId, rel)
      : await graph.download(loc.driveId, `${loc.path}/${rel}`);
    if (buf instanceof ArrayBuffer) return new TextDecoder('utf-8').decode(buf);
    return typeof buf === 'string' ? buf : JSON.stringify(buf);
  } catch (e) {
    if (isStatus(e, 404)) return undefined;
    throw e;
  }
}

/** 백업 파일 이름: '사용자 설정/a@b.kr.json' → '사용자 설정/a@b.kr.손상-20261214-093000.json.bak' */
export function brokenBackupName(rel: string, at: Date = new Date()): string {
  const p = (n: number): string => (n < 10 ? '0' : '') + n;
  const stamp = `${at.getFullYear()}${p(at.getMonth() + 1)}${p(at.getDate())}-${p(at.getHours())}${p(at.getMinutes())}${p(at.getSeconds())}`;
  return `${rel.replace(/\.json$/i, '')}.손상-${stamp}.json.bak`;
}

/** 깨진 JSON 파일인지(읽기에서 난 오류로 판정) */
export function isBrokenJson(e: unknown): boolean {
  return e instanceof SyntaxError || (!!e && typeof e === 'object' && (e as { name?: string }).name === 'SyntaxError');
}

/**
 * 깨진 파일의 내용을 같은 폴더에 '.bak'으로 따로 보관한다(같은 이름이 있으면 새 이름). 보관한 상대 경로를 돌려준다(파일이 없으면 undefined).
 * 보관하지 못하면 오류를 그대로 던진다(그때는 새로 만들지 않아야 깨진 내용이라도 잃지 않는다)
 */
export async function backupBrokenFile(graph: Graph, loc: IStoreLocation, rel: string, at: Date = new Date()): Promise<string | undefined> {
  const text = await readText(graph, loc, rel);
  if (text === undefined) return undefined;
  return backupText(graph, loc, rel, text, at);
}

/** 글을 '.bak' 보관 파일로 올린다(같은 이름이 있으면 새 이름). 보관한 상대 경로 */
async function backupText(graph: Graph, loc: IStoreLocation, rel: string, text: string, at: Date = new Date()): Promise<string> {
  const b = new TextEncoder().encode(text);
  const buf = b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) as ArrayBuffer;
  const bak = brokenBackupName(rel, at);
  if (loc.folderId) await graph.uploadIn(loc.driveId, loc.folderId, bak, buf, 'rename');
  else await graph.upload(loc.driveId, `${loc.path}/${bak}`, buf, 'rename');
  return bak;
}

/**
 * 앱을 열 때 한 번: 폴더의 내 설정 파일을 판(eTag)과 함께 읽어 둔다(없으면 빈 설정).
 * 읽기가 실패하면 저장하지 않는다(덮어쓰기 방지). 파일이 깨졌으면(JSON이 아님) 저장을 멈추고 userFileBroken()으로 알린다(N-5).
 * 저장은 판을 보고 쓴다(N-4): 그사이 다른 기기가 저장했으면 다시 읽어 바뀐 칸만 얹는다.
 */
export async function initUserData(graph: Graph, loc: IStoreLocation, account: string): Promise<void> {
  const rel = userFileName(account);
  // 다시 불러오기 직전에 바꾼 것(0.8초 저장 대기 중)이 새로 읽은 내용에 덮여 사라지지 않게 먼저 보낸다
  if (timer) flush();
  await saving;
  brokenRef = undefined;
  try {
    const r = await readJsonTagged<IUserData>(graph, loc, rel);
    const read = isPlain(r.value) ? (r.value as IUserData) : {};
    cache = read;
    base = read;
    fileTag = r.tag;
    fileRef = { loc, rel };
    saver = async (d, quick) => {
      if (quick) {
        // 창을 닫는 중(quick)에는 읽을 틈이 없다: 마지막으로 맞춘 판일 때만 쓴다.
        // 그사이 다른 기기가 저장했으면(충돌) 덮지 않고 바뀐 칸을 이 기기에 남겨 다음에 얹는다
        const next = mergeChanged(d, base, base);
        try {
          // eslint-disable-next-line require-atomic-updates
          fileTag = await writeJsonIf(graph, loc, rel, next, fileTag);
        } catch (e) {
          if (isStoreConflict(e)) {
            keepPending(rel, { mine: d, start: base, at: new Date().toISOString() });
            return;
          }
          throw e;
        }
        // eslint-disable-next-line require-atomic-updates
        base = next;
        cache = mergeChanged(cache, d, next);
        return;
      }
      for (let n = 0; ; n++) {
        const latest = await readJsonTagged<IUserData>(graph, loc, rel);
        const next = mergeChanged(d, base, isPlain(latest.value) ? (latest.value as IUserData) : {});
        try {
          fileTag = await writeJsonIf(graph, loc, rel, next, latest.tag);
        } catch (e) {
          // 읽고 쓰는 사이 다른 기기가 저장: 다시 읽어 얹는다(세 번까지)
          if (isStoreConflict(e) && n < 2) continue;
          throw e;
        }
        // eslint-disable-next-line require-atomic-updates
        base = next;
        cache = mergeChanged(cache, d, next);
        return;
      }
    };
    // 지난번 창을 닫을 때 쓰지 못한 바뀐 칸이 있으면 지금 내용에 얹어 저장한다
    // 남긴 뒤 다른 기기가 다시 저장했으면 그쪽이 바꾼 칸은 더 새 값이라 덮지 않는다(R3C-12)
    const p = takePending(rel);
    const mine = p ? pendingToApply(p, cache, r.tag && r.tag.at) : undefined;
    if (p && mine) {
      const merged = mergeChanged(mine, p.start, cache);
      if (JSON.stringify(merged) !== JSON.stringify(cache)) {
        cache = merged;
        save();
      }
    }
  } catch (e) {
    cache = {};
    base = {};
    saver = undefined;
    fileRef = undefined;
    fileTag = undefined;
    // 깨진 JSON(SyntaxError): 저장은 멈추고 화면에 알려 복구할 수 있게
    if (isBrokenJson(e)) brokenRef = { graph, loc, rel, account };
  }
}

/** 내 설정 파일이 깨져 저장을 멈췄는지(화면에 "설정 파일이 손상되어 저장하지 못합니다"와 복구 단추, N-5) */
export function userFileBroken(): boolean {
  return !!brokenRef;
}

/** 저장할 수 없는 까닭(화면 안내). 저장할 수 있으면 undefined */
export function userSaveProblem(): string | undefined {
  if (brokenRef) return '내 설정 파일이 손상되어 바꾼 설정을 저장하지 못합니다(이 창에서만 유지). ‘설정 파일 고치기’를 누르면 손상된 파일을 따로 보관하고 새로 만듭니다.';
  if (!saver) return '지금은 설정을 저장할 수 없어 이 창에서만 유지됩니다.';
  if (saveFailed) return '설정을 저장하지 못했습니다(인터넷·권한 확인). 이 창에서만 유지됩니다.';
  return undefined;
}

/** 설정 파일 고치기 결과: ok = 새로 만들었음(또는 그사이 이미 고쳐져 있었음), bak = 손상된 내용을 보관한 파일(상대 경로) */
export interface IRepairResult {
  ok: boolean;
  bak?: string;
  /** 고치지 못한 까닭(화면 안내용, friendlyError로 바꾼 말) */
  error?: string;
}

/** '설정 파일 고치기' 누르기 전 확인(R3U-2) */
export const REPAIR_ASK = '지금 이 창의 설정으로 내 설정 파일을 새로 만듭니다. 손상된 파일은 따로 보관합니다. 고칠까요?';

/** '설정 파일 고치기' 결과를 눈에 보이는 한 줄로(R3U-2) */
export function repairResultText(r: IRepairResult): { ok: boolean; text: string } {
  if (r.ok) {
    const name = r.bak ? r.bak.split('/').pop() : '';
    return { ok: true, text: name ? `내 설정 파일을 새로 만들었습니다. 손상된 파일은 ‘${name}’(으)로 보관했습니다.` : '내 설정 파일을 새로 만들었습니다.' };
  }
  const why = r.error ? ` (${r.error})` : '';
  return { ok: false, text: `내 설정 파일을 고치지 못했습니다(손상된 파일은 그대로). 잠시 뒤 다시 눌러 주세요.${why}` };
}

/** 고치는 중인 일(두 번 눌러도 한 번만 고치고 보관 파일도 하나만, R3U-2) */
let repairing: Promise<IRepairResult> | undefined;

/**
 * 깨진 내 설정 파일 고치기(N-5): 깨진 내용을 같은 폴더에 '.bak'으로 따로 보관한 뒤, 이 창에서 바꾼 설정으로 새 파일을 만들고 다시 읽는다.
 * 보관하지 못하면 새로 만들지 않는다(깨진 내용이라도 잃지 않게).
 * 고치는 동안 다시 부르면 같은 일을 돌려준다. 보관은 했는데 새로 만들기가 실패해 다시 누르면, 내용이 그대로인 한 보관을 또 하지 않는다.
 * 그사이 다른 기기에서 고쳐 이미 올바른 파일이면 덮지 않고 그 내용을 다시 읽는다.
 */
export function repairUserFile(): Promise<IRepairResult> {
  if (repairing) return repairing;
  const job = doRepair()
    .catch((e): IRepairResult => ({ ok: false, error: friendlyError(e) }))
    .then((r) => {
      repairing = undefined;
      return r;
    });
  repairing = job;
  return job;
}

async function doRepair(): Promise<IRepairResult> {
  const b = brokenRef;
  if (!b) return { ok: !!saver };
  const text = await readText(b.graph, b.loc, b.rel);
  let bak: string | undefined;
  if (text !== undefined) {
    let fixedElsewhere = false;
    try {
      JSON.parse(text);
      fixedElsewhere = !!text.trim();
    } catch {
      fixedElsewhere = false;
    }
    if (fixedElsewhere) {
      // 다른 기기·창이 이미 고쳤다: 덮지 않고 다시 읽는다(이 창에서 바꾼 설정은 그 위에 얹는다)
      const keep = cache;
      await initUserData(b.graph, b.loc, b.account);
      if (!brokenRef && saver) {
        const merged = mergeChanged(keep, {}, cache);
        if (JSON.stringify(merged) !== JSON.stringify(cache)) {
          cache = merged;
          save();
        }
      }
      return { ok: !brokenRef && !!saver };
    }
    if (b.bakText === text && b.bak) bak = b.bak;
    else {
      bak = await backupText(b.graph, b.loc, b.rel, text);
      b.bak = bak;
      b.bakText = text;
    }
  }
  const keep = cache;
  try {
    await writeJson(b.graph, b.loc, b.rel, keep);
  } catch (e) {
    // 보관은 했으니(다시 눌러도 또 보관하지 않음) 무엇을 보관했는지와 함께 알린다
    return { ok: false, bak, error: friendlyError(e) };
  }
  await initUserData(b.graph, b.loc, b.account);
  const ok = !brokenRef && !!saver;
  return ok ? { ok, bak } : { ok, bak, error: '새로 만든 파일을 다시 읽지 못했습니다.' };
}

/** 내 설정 파일의 자리(못 읽었거나 저장을 멈췄으면 undefined) */
export function userFileRef(): { loc: IStoreLocation; rel: string } | undefined {
  return saver ? fileRef : undefined;
}

/** 로그아웃 직전: 기다리던 저장을 바로 보내고 끝날 때까지 기다린다 */
export async function flushUserData(): Promise<void> {
  flush();
  await saving;
}

/** 개인 설정을 파일에 저장할 수 있는지(못 읽었거나 저장을 멈췄으면 false: 이 창에서만 유지) */
export function userCanSave(): boolean {
  return !!saver;
}

/** 마지막 저장이 실패했는지(권한·네트워크 등). 다음 저장이 되면 다시 false */
export function userSaveFailed(): boolean {
  return saveFailed;
}

/** 설정 위치가 확실하지 않을 때: 이번에는 개인 설정을 저장하지 않는다(화면에서 바꾼 것은 이 창에서만 유지) */
export function stopUserSave(): void {
  saver = undefined;
  if (timer) clearTimeout(timer);
  timer = undefined;
}

export function userGet<K extends keyof IUserData>(key: K): IUserData[K] {
  return cache[key];
}

function save(quick?: boolean): void {
  const s = saver;
  if (!s) return;
  const snapshot = cache;
  saving = saving
    .then(() => s(snapshot, quick))
    .then(() => {
      saveFailed = false;
    })
    .catch(() => {
      saveFailed = true;
    });
}

function flush(): void {
  if (!timer || !saver) return;
  clearTimeout(timer);
  timer = undefined;
  save(true);
}

if (typeof window !== 'undefined' && window.addEventListener) {
  // 창을 닫거나 다른 앱으로 넘어갈 때 기다리던 저장을 바로 보낸다
  window.addEventListener('pagehide', flush);
  document.addEventListener('visibilitychange', () => {
    if (document.visibilityState === 'hidden') flush();
  });
}

/** 바꾸면 잠시 뒤 폴더에 저장한다(여러 번 바꿔도 한 번만) */
export function userSet<K extends keyof IUserData>(key: K, value: IUserData[K]): void {
  cache = { ...cache, [key]: value };
  if (!saver) return;
  if (timer) clearTimeout(timer);
  timer = setTimeout(() => {
    timer = undefined;
    save();
  }, 800);
}
