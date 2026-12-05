import { Graph, isStatus } from './graph';

/**
 * 앱 설정 폴더(공유 링크로 지정한 폴더 안 '00. 앱 설정')에 JSON으로 저장하는 정보.
 *  - 편의 기능 설정.json: 학교 전체 설정(관리 담당자, 수업 변경 담당자 등)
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
}

let cache: IUserData = {};
let saver: ((d: IUserData) => Promise<void>) | undefined;
let timer: ReturnType<typeof setTimeout> | undefined;

export const userFileName = (account: string): string => `사용자 설정/${account.toLowerCase().replace(/[\\/:*?"<>|#%]/g, '_')}.json`;

/** 앱을 열 때 한 번: 폴더의 내 설정 파일을 읽어 둔다. 없으면 이 컴퓨터(브라우저)에 있던 설정을 옮긴다 */
export async function initUserData(graph: Graph, loc: IStoreLocation, account: string, userId: string): Promise<void> {
  const rel = userFileName(account);
  saver = (d) => writeJson(graph, loc, rel, d);
  let d: IUserData | undefined;
  try {
    d = await readJson<IUserData>(graph, loc, rel);
  } catch {
    d = undefined;
  }
  if (d) {
    cache = d;
    return;
  }
  cache = fromBrowser(account, userId);
  if (Object.keys(cache).length) saver(cache).catch(() => undefined);
}

function local(key: string): string | null {
  try {
    return localStorage.getItem(key);
  } catch {
    return null;
  }
}

/** 예전 버전이 브라우저에 저장한 값 */
function fromBrowser(account: string, userId: string): IUserData {
  const out: IUserData = {};
  try {
    const groups = JSON.parse(local('reportSorter.chatGroups') || '{}')[userId];
    if (Array.isArray(groups) && groups.length) out.chatGroups = groups;
  } catch {
    /* 무시 */
  }
  try {
    const h = JSON.parse(local(`reportSorter.history.${account.toLowerCase()}`) || '[]');
    if (Array.isArray(h) && h.length) out.history = h;
  } catch {
    /* 무시 */
  }
  if (local('reportSorter.help') === 'off') out.help = false;
  const req = local('reportSorter.copilotRequest');
  if (req) out.copilotRequest = req;
  return out;
}

export function userGet<K extends keyof IUserData>(key: K): IUserData[K] {
  return cache[key];
}

/** 바꾸면 잠시 뒤 폴더에 저장한다(여러 번 바꿔도 한 번만) */
export function userSet<K extends keyof IUserData>(key: K, value: IUserData[K]): void {
  cache = { ...cache, [key]: value };
  if (!saver) return;
  if (timer) clearTimeout(timer);
  const s = saver;
  timer = setTimeout(() => {
    s(cache).catch(() => undefined);
  }, 800);
}
