import { Graph, isStatus } from './graph';
import type { IPerson } from './config';
import { IStoreLocation } from './store';

/**
 * 관리자 명단 지키기(2.4.x, N-1).
 * '편의 기능 설정.json'은 모든 선생님이 쓰는 폴더에 있어 누구나 admins에 자기 이메일을 넣을 수 있었다.
 * 그래서 관리자 명단의 원본을 '00. 앱 설정/관리자 명단.json'에 따로 두고, 이 파일의 판(버전)마다
 * '고친 분(lastModifiedBy, SharePoint가 적는 값)'이 바로 앞 판의 관리자이거나 기본 관리자(앱 구성의 feedbackEmail)인
 * 판만 믿는다. 앞 판 관리자가 아닌 분이 고친 판은 건너뛰고 그 앞의 믿을 수 있는 판을 쓴다.
 *  - 파일은 모든 선생님이 읽을 수 있어야 한다(없으면 = 아직 옮기기 전, 예전처럼 설정 파일의 admins).
 *  - 사이트 소유자인 관리자가 앱을 열면 이 파일만 권한을 따로(관리자 = 편집, 나머지 = 읽기) 맞춘다(secureAdminRecord).
 *  - 처음 만들기(옮기기)는 기본 관리자만 한다. 첫 판은 기본 관리자가 쓴 것만 믿는다(다른 분이 지우고 새로 만들어도 소용없게).
 */
export const ADMIN_RECORD_FILE = '관리자 명단.json';

export interface IAdminRecord {
  admins: IPerson[];
  at?: string;
  by?: string;
}

/** 파일의 한 판: 고친 분 메일(소문자, 모르면 빈 값) */
export interface IAdminVersion {
  id: string;
  by: string;
}

const lower = (s?: string): string => String(s || '').trim().toLowerCase();

/** 판 내용을 관리자 목록으로(형식이 틀리면 undefined) */
export function parseAdminRecord(raw: unknown): IPerson[] | undefined {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return undefined;
  const list = (raw as { admins?: unknown }).admins;
  if (!Array.isArray(list)) return undefined;
  return list
    .filter((p): p is IPerson => !!p && typeof p === 'object' && typeof (p as IPerson).name === 'string')
    .map((p) => (p.email ? { name: p.name, email: String(p.email) } : { name: p.name }));
}

/**
 * 믿을 수 있는 가장 최근 판의 관리자 목록.
 * versions: 최근 판부터. load(i): i번째 판의 관리자 목록(못 읽거나 깨졌으면 undefined).
 * 판 i를 믿는 조건: 고친 분이 기본 관리자이거나, 바로 앞 판(i+1)을 믿을 수 있고 고친 분이 그 판의 관리자.
 * 믿을 수 있는 판이 없으면 undefined.
 */
export async function trustedAdmins(
  versions: IAdminVersion[],
  load: (i: number) => Promise<IPerson[] | undefined>,
  defaults: string[]
): Promise<{ admins: IPerson[]; index: number } | undefined> {
  const def = defaults.map(lower).filter((x) => !!x);
  const content: { [i: number]: Promise<IPerson[] | undefined> } = {};
  const get = (i: number): Promise<IPerson[] | undefined> => (content[i] = content[i] || load(i).catch(() => undefined));
  const memo: { [i: number]: boolean } = {};
  // 뒤(오래된 판)에서부터 차례로 정한다(재귀 대신)
  for (let i = versions.length - 1; i >= 0; i--) {
    const by = lower(versions[i].by);
    if (!by) {
      memo[i] = false;
      continue;
    }
    if (def.indexOf(by) >= 0) {
      memo[i] = true;
      continue;
    }
    if (i + 1 >= versions.length || !memo[i + 1]) {
      memo[i] = false;
      continue;
    }
    const prev = await get(i + 1);
    memo[i] = !!prev && prev.some((p) => lower(p.email) === by);
  }
  for (let i = 0; i < versions.length; i++) {
    if (!memo[i]) continue;
    const admins = await get(i);
    if (admins) return { admins, index: i };
  }
  return undefined;
}

export type AdminRecordState =
  /** 파일이 있고 믿을 수 있는 판을 찾음 */
  | { kind: 'record'; admins: IPerson[]; latestTrusted: boolean }
  /** 파일이 없음(아직 옮기기 전) */
  | { kind: 'absent' }
  /** 파일은 있지만 믿을 수 있는 판이 없음 / 읽을 권한이 없음 */
  | { kind: 'untrusted'; why: string };

/** 판을 너무 많이 거슬러 가지 않게(관리자 명단은 드물게 바뀐다) */
const MAX_VERSIONS = 50;

function filePath(loc: IStoreLocation): string {
  const f = encodeURIComponent(ADMIN_RECORD_FILE);
  return loc.folderId ? `/drives/${loc.driveId}/items/${loc.folderId}:/${f}:` : `/drives/${loc.driveId}/root:/${encodeURI(loc.path || '')}/${f}:`;
}

function decode(buf: unknown): unknown {
  if (buf instanceof ArrayBuffer) {
    const text = new TextDecoder('utf-8').decode(buf).trim();
    return text ? JSON.parse(text) : undefined;
  }
  return buf;
}

interface IVersionRow {
  id: string;
  lastModifiedBy?: { user?: { email?: string } };
}

/**
 * 관리자 명단 파일을 읽어 믿을 수 있는 관리자를 정한다.
 * 404 = 없음. 403 = 읽을 권한 없음(관리자가 아님으로 본다). 그 밖의 오류는 그대로 던진다.
 */
export async function readAdminRecord(graph: Graph, loc: IStoreLocation, defaults: string[]): Promise<AdminRecordState> {
  let meta: { id: string; lastModifiedBy?: { user?: { email?: string } } };
  try {
    meta = await graph.call<{ id: string; lastModifiedBy?: { user?: { email?: string } } }>('GET', `${filePath(loc)}?$select=id,lastModifiedBy`);
  } catch (e) {
    if (isStatus(e, 404)) return { kind: 'absent' };
    if (isStatus(e, 403)) return { kind: 'untrusted', why: '관리자 명단 파일을 읽을 권한이 없습니다.' };
    throw e;
  }
  if (!meta || !meta.id) return { kind: 'absent' };
  let rows: IVersionRow[] = [];
  try {
    const v = await graph.call<{ value?: IVersionRow[] }>('GET', `/drives/${loc.driveId}/items/${meta.id}/versions?$select=id,lastModifiedBy`);
    rows = (v && v.value) || [];
  } catch {
    rows = [];
  }
  // 판 목록을 못 받으면 지금 판 하나만 본다(기본 관리자가 쓴 경우만 믿게 됨)
  if (!rows.length) rows = [{ id: '', lastModifiedBy: meta.lastModifiedBy }];
  rows = rows.slice(0, MAX_VERSIONS);
  const versions: IAdminVersion[] = rows.map((r) => ({ id: r.id, by: lower(r.lastModifiedBy && r.lastModifiedBy.user && r.lastModifiedBy.user.email) }));
  const load = async (i: number): Promise<IPerson[] | undefined> => {
    // 맨 앞(지금 판)은 파일 내용으로, 지난 판은 판 내용으로 읽는다
    const buf =
      i === 0
        ? await graph.call<unknown>('GET', `/drives/${loc.driveId}/items/${meta.id}/content`, undefined, undefined, undefined, true)
        : await graph.call<unknown>('GET', `/drives/${loc.driveId}/items/${meta.id}/versions/${encodeURIComponent(versions[i].id)}/content`, undefined, undefined, undefined, true);
    return parseAdminRecord(decode(buf));
  };
  const t = await trustedAdmins(versions, load, defaults);
  if (!t) {
    return {
      kind: 'untrusted',
      why: '관리자 명단 파일을 지금 관리자가 아닌 분이 고쳐 믿을 수 없습니다. 기본 관리자만 관리자로 봅니다. 기본 관리자가 ⚙️ 관리에서 관리자 명단을 다시 저장해 주세요.'
    };
  }
  return { kind: 'record', admins: t.admins, latestTrusted: t.index === 0 };
}

/** 관리자 명단 파일 쓰기 */
export async function writeAdminRecord(graph: Graph, loc: IStoreLocation, rec: IAdminRecord): Promise<void> {
  const b = new TextEncoder().encode(JSON.stringify(rec, undefined, 2));
  const buf = b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) as ArrayBuffer;
  if (loc.folderId) await graph.uploadAt(loc.driveId, loc.folderId, ADMIN_RECORD_FILE, buf);
  else await graph.upload(loc.driveId, `${loc.path}/${ADMIN_RECORD_FILE}`, buf, 'replace');
}

/** 관리자 명단 파일의 Graph 경로(권한 맞추기용) */
export function adminRecordPath(loc: IStoreLocation): string {
  return filePath(loc);
}
