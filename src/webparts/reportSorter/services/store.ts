import { Graph, IDriveItem, getAllPages, isStatus } from './graph';
import type { ISavedMsg } from './directChat';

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

const tagOf = (it: IDriveItem | undefined): IJsonTag | undefined => (it && it.id && it.eTag ? { itemId: it.id, eTag: it.eTag } : undefined);

/**
 * 판(eTag)과 함께 읽는다. 판을 먼저 읽고 내용을 읽으므로, 그 사이에 바뀌면 판이 옛것이 되어 다음 쓰기가 충돌로 멈춘다(덮어쓰지 않음).
 */
export async function readJsonTagged<T>(graph: Graph, loc: IStoreLocation, rel: string): Promise<ITaggedJson<T>> {
  const it = await itemOf(graph, loc, rel);
  if (!it) return { value: undefined, tag: undefined };
  let buf: unknown;
  try {
    buf = await graph.call<unknown>('GET', `/drives/${loc.driveId}/items/${it.id}/content`, undefined, undefined, undefined, true);
  } catch (e) {
    // 판을 읽은 뒤 지워졌다: 없는 파일
    if (isStatus(e, 404)) return { value: undefined, tag: undefined };
    throw e;
  }
  let value: T | undefined;
  if (buf instanceof ArrayBuffer) {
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
    if (!(isStatus(e, 412) || isStatus(e, 409) || (tag && isStatus(e, 404)))) throw e;
    // 응답만 끊겨 다시 보낸 내 저장이 충돌로 보인 것일 수 있다: 지금 내용이 내가 쓴 것과 같으면 성공
    const now = await readJsonTagged<unknown>(graph, loc, rel).catch(() => undefined);
    if (now && now.tag && JSON.stringify(now.value) === JSON.stringify(obj)) return now.tag;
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

/**
 * 파일의 지난 판(버전 기록)을 지운다(지금 판만 남김). 지운 내용이 판 기록에 남아 다른 분이 볼 수 있을 때 쓴다(R1F-6).
 * done = 지움, none = 지울 판이 없음, manual = 지우지 못함(권한·서버가 막음: 관리자가 SharePoint '버전 기록'에서 지워야 함)
 */
export async function deleteOldVersions(graph: Graph, loc: IStoreLocation, rel: string): Promise<'done' | 'none' | 'manual'> {
  const it = await itemOf(graph, loc, rel);
  if (!it) return 'none';
  const base = `/drives/${loc.driveId}/items/${it.id}/versions`;
  const list = await getAllPages<{ id: string }>(graph, base);
  // 판 번호가 가장 큰 것이 지금 판(목록 순서에 기대지 않는다)
  const num = (id: string): number => {
    const n = parseFloat(id);
    return isFinite(n) ? n : -1;
  };
  const old = list.value
    .filter((v) => v && typeof v.id === 'string' && v.id !== 'current')
    .sort((a, b) => num(b.id) - num(a.id))
    .slice(1);
  if (!old.length) return 'none';
  for (const v of old) {
    try {
      await graph.call('DELETE', `${base}/${encodeURIComponent(v.id)}`);
    } catch {
      // 하나라도 못 지우면(권한·지원 안 함) 나머지도 못 지울 것이라 멈춘다
      return 'manual';
    }
  }
  return 'done';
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
  /**
   * 옛 자리: 1:1 대화에서 저장한 메시지. 이 파일은 공용 설정 폴더에 있어 다른 선생님도 열 수 있으므로
   * 지금은 본인 OneDrive 앱 폴더(services/savedMsgs.ts)에 두고, 여기 남은 것은 처음 열 때 옮긴 뒤 지운다. 새로 쓰지 않는다
   */
  savedMsgs?: ISavedMsg[];
  /** 옛 저장한 메시지를 이 파일에서 뺐지만 이 파일의 지난 판(옛 내용)을 아직 지우지 못함(services/savedMsgs.ts) */
  savedVersionsLeft?: boolean;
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

export const userFileName = (account: string): string => `사용자 설정/${account.toLowerCase().replace(/[\\/:*?"<>|#%]/g, '_')}.json`;

const isPlain = (v: unknown): v is Record<string, unknown> => !!v && typeof v === 'object' && !Array.isArray(v);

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

/** 앱을 열 때 한 번: 폴더의 내 설정 파일을 읽어 둔다(없으면 빈 설정). 읽기가 실패하면 저장하지 않는다(덮어쓰기 방지) */
export async function initUserData(graph: Graph, loc: IStoreLocation, account: string): Promise<void> {
  const rel = userFileName(account);
  // 다시 불러오기 직전에 바꾼 것(0.8초 저장 대기 중)이 새로 읽은 내용에 덮여 사라지지 않게 먼저 보낸다
  if (timer) flush();
  await saving;
  try {
    cache = (await readJson<IUserData>(graph, loc, rel)) || {};
    base = cache;
    fileRef = { loc, rel };
    saver = async (d, quick) => {
      // 창을 닫는 중(quick)에는 읽을 틈이 없어 마지막으로 맞춘 내용에 바로 얹어 한 번만 쓴다
      const latest = quick ? base : (await readJson<IUserData>(graph, loc, rel)) || {};
      const next = mergeChanged(d, base, latest);
      await writeJson(graph, loc, rel, next);
      // eslint-disable-next-line require-atomic-updates
      base = next;
      cache = mergeChanged(cache, d, next);
    };
  } catch {
    cache = {};
    base = {};
    saver = undefined;
    fileRef = undefined;
  }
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
