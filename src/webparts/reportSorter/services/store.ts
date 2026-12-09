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
    return (buf instanceof ArrayBuffer ? JSON.parse(new TextDecoder('utf-8').decode(buf)) : buf) as T;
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
  /** 1:1 대화에서 저장한 메시지(최근 것이 앞) */
  savedMsgs?: ISavedMsg[];
}

let cache: IUserData = {};
/** 마지막으로 파일과 맞춘 내용(바뀐 칸만 골라 저장하려고) */
let base: IUserData = {};
let saver: ((d: IUserData) => Promise<void>) | undefined;
let timer: ReturnType<typeof setTimeout> | undefined;

export const userFileName = (account: string): string => `사용자 설정/${account.toLowerCase().replace(/[\\/:*?"<>|#%]/g, '_')}.json`;

/**
 * 바뀐 칸만 최신 내용에 얹는다. 다른 기기(휴대폰·PC)에서 바꾼 다른 칸은 그대로 둔다.
 * mine = 이 화면의 내용, start = 이 화면이 처음 읽은(또는 마지막 저장한) 내용, latest = 지금 파일 내용
 */
export function mergeChanged<T extends object>(mine: T, start: T, latest: T): T {
  const out = { ...(latest as object) } as Record<string, unknown>;
  const m = mine as Record<string, unknown>;
  const b = start as Record<string, unknown>;
  const keys = new Set([...Object.keys(m), ...Object.keys(b)]);
  keys.forEach((k) => {
    if (JSON.stringify(m[k]) === JSON.stringify(b[k])) return;
    if (m[k] === undefined) delete out[k];
    else out[k] = m[k];
  });
  return out as T;
}

/** 앱을 열 때 한 번: 폴더의 내 설정 파일을 읽어 둔다(없으면 빈 설정). 읽기가 실패하면 저장하지 않는다(덮어쓰기 방지) */
export async function initUserData(graph: Graph, loc: IStoreLocation, account: string): Promise<void> {
  const rel = userFileName(account);
  try {
    cache = (await readJson<IUserData>(graph, loc, rel)) || {};
    base = cache;
    saver = async (d) => {
      const latest = (await readJson<IUserData>(graph, loc, rel)) || {};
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

export function userGet<K extends keyof IUserData>(key: K): IUserData[K] {
  return cache[key];
}

function flush(): void {
  if (!timer || !saver) return;
  clearTimeout(timer);
  timer = undefined;
  saver(cache).catch(() => undefined);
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
    if (saver) saver(cache).catch(() => undefined);
  }, 800);
}
