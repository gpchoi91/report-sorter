import { Graph, isStatus } from './graph';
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

export async function writeJson(graph: Graph, loc: IStoreLocation, rel: string, obj: unknown): Promise<void> {
  if (loc.folderId) await graph.uploadAt(loc.driveId, loc.folderId, rel, toBuf(obj));
  else await graph.upload(loc.driveId, `${loc.path}/${rel}`, toBuf(obj), 'replace');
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
  /** 1:1 대화에서 저장한 메시지(최근 것이 앞) */
  savedMsgs?: ISavedMsg[];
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
  }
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
