/**
 * 학생 사진 보기(읽기 전용, 2.4.0).
 *
 * 사진 자리: 앱 설정 폴더(APP_ROOT_FOLDER, '01. 학교 자료'와 같은 드라이브·같은 부모 폴더) 안
 *   '02. 학생 사진/{학년도}/{학번}.jpg'   (테스트 환경은 '02. 학생 사진(테스트)/{학년도}/')
 * 학년도는 지금 '학생' 시트가 담은 명단 학년도(rosterYearFor → rosterSheetYearOf)다. 학번은 해마다 바뀌므로
 * 학생 시트와 같은 학년도 폴더를 읽어야 맞는 학생의 사진이 나온다.
 *
 * - 앱은 사진을 읽기만 한다(올리기·지우기 없음). 권한은 사람이 SharePoint에서 정한다
 *   (선생님 그룹 읽기, 관리자와 M365 간편 관리센터 담당자 편집).
 * - 학년도 폴더가 없거나 비었거나 읽지 못하면(404·403·일시 오류) 사진이 없는 것으로 보고 화면에 아무것도 그리지 않는다.
 * - 개인정보라 API(피클)·키·MCP에는 열지 않는다(studentPhotos.test.ts가 api/src를 읽어 확인).
 *   학번·이름을 콘솔에 찍지 않는다.
 */
import { Graph, IDriveItem, getAllPages, isStatus } from './graph';
import { APP_ROOT_FOLDER, IAppData } from './config';
import { envName } from './env';
import { rosterYearFor } from './clubRoster';
import { rosterSheetYearOf } from './myClass';
import { IStudentRef, toStudentId } from './classify';

/** 사진 폴더 이름(운영). 테스트 환경은 envName으로 (테스트)가 붙는다 */
export const PHOTO_FOLDER = '02. 학생 사진';

/** 이 환경의 사진 폴더 이름: 운영 '02. 학생 사진', 테스트 '02. 학생 사진(테스트)' */
export function photoFolderName(): string {
  return envName(PHOTO_FOLDER);
}

/** 학년도 사진 폴더의 '문서' 기준 경로(앱 설정 폴더 바로 아래, '01. 학교 자료'와 나란히) */
export function photoYearPath(year: number): string {
  return `${APP_ROOT_FOLDER}/${photoFolderName()}/${year}`;
}

/** 사진 파일 이름: 학번(다섯 자리 숫자) + .jpg·.jpeg·.png(대소문자 상관없음) */
const PHOTO_NAME = /^(\d{5})\.(jpe?g|png)$/i;

/** 파일 이름에서 학번(맞지 않는 이름이면 undefined) */
export function photoIdOf(name: string | undefined): string | undefined {
  const m = PHOTO_NAME.exec(String(name || '').trim());
  return m ? m[1] : undefined;
}

export interface IPhotoItem {
  id: string;
  name: string;
  /** 크게 볼 때 쓰는 원본 형식 */
  type: string;
  /** Graph가 만든 미리 보기 주소(잠깐 쓰는 주소, 화면 밖으로 내보내지 않음). 없으면 원본으로 대신 */
  thumbs?: { small?: string; medium?: string };
}

/** 폴더 목록 한 줄(미리 보기 주소 포함) */
export interface IPhotoListItem extends Pick<IDriveItem, 'id' | 'name' | 'folder'> {
  thumbnails?: { small?: { url?: string }; medium?: { url?: string } }[];
}

/** 학번 → 사진 파일 */
export type PhotoIndex = { [studentId: string]: IPhotoItem };

const EXT_RANK: { [ext: string]: number } = { jpg: 0, jpeg: 1, png: 2 };
const extOf = (name: string): string => name.slice(name.lastIndexOf('.') + 1).toLowerCase();

/**
 * 폴더 항목 → 학번별 사진. 하위 폴더와 이름이 맞지 않는 파일('10101 (1).jpg', '사진.jpg', '10101.gif')은 무시한다.
 * 같은 학번 파일이 둘 이상이면 .jpg, .jpeg, .png 순으로 하나만 쓴다(어느 기기에서나 같은 사진이 보이게)
 */
export function mapPhotos(items: IPhotoListItem[]): PhotoIndex {
  const out: PhotoIndex = {};
  (items || []).forEach((it) => {
    if (!it || !it.id || it.folder) return;
    const sid = photoIdOf(it.name);
    if (!sid) return;
    const name = String(it.name).trim();
    const ext = extOf(name);
    const prev = out[sid];
    if (prev && EXT_RANK[extOf(prev.name)] <= EXT_RANK[ext]) return;
    const t = (it.thumbnails || [])[0];
    const url = (v?: { url?: string }): string | undefined => (v && typeof v.url === 'string' && /^https:\/\//.test(v.url) ? v.url : undefined);
    const small = url(t && t.small);
    const medium = url(t && t.medium);
    out[sid] = { id: it.id, name, type: ext === 'png' ? 'image/png' : 'image/jpeg', ...(small || medium ? { thumbs: { ...(small ? { small } : {}), ...(medium ? { medium } : {}) } } : {}) };
  });
  return out;
}

/** 사진 칸을 둘지: 이 목록의 학생 가운데 한 명이라도 사진이 있을 때만(없으면 머리글도 칸도 없음) */
export function showPhotoColumn(index: PhotoIndex | undefined, ids: string[]): boolean {
  if (!index) return false;
  return ids.some((id) => !!index[id]);
}

/** 한 학생의 사진(없으면 undefined) */
export function photoOf(index: PhotoIndex | undefined, id: string): IPhotoItem | undefined {
  return index ? index[id] : undefined;
}

export interface IPhotoSet {
  driveId: string;
  year: number;
  index: PhotoIndex;
}

/** 화면이 쓸 사진 자료: 사진이 한 장도 없으면(폴더 없음·빈 폴더·못 읽음) undefined라 사진 칸·안내가 전혀 생기지 않는다 */
export function photoSetOf(driveId: string, year: number, index: PhotoIndex | undefined): IPhotoSet | undefined {
  return index && Object.keys(index).length ? { driveId, year, index } : undefined;
}

/** 사진 목록을 기억하는 시간(새로 올린 사진이 너무 늦지 않게 보이도록 짧게). 미리 보기 주소도 이 시간쯤 지나면 쓸 수 없다 */
export const PHOTO_LIST_TTL = 10 * 60000;
/** 미리 보기 주소가 실패해 목록을 다시 읽는 것은 목록을 읽은 지 이만큼 지났을 때만(방금 읽은 목록이면 주소가 낡은 것이 아님) */
export const PHOTO_REFRESH_GAP = 60000;
/** 작은 사진(표·카드)을 기억하는 개수 상한 */
const THUMB_MAX = 400;

interface IListEntry {
  p: Promise<PhotoIndex>;
  /** 읽기 시작한 때(ms) */
  at: number;
  /** 미리 보기 주소가 실패해 다시 읽기로 한 목록 */
  stale?: boolean;
}

const listCache = new Map<string, IListEntry>();
const thumbCache = new Map<string, Promise<Blob | undefined>>();
const staleListeners = new Set<(driveId: string) => void>();

/** 시험용: 기억해 둔 목록·사진을 모두 잊는다 */
export function clearPhotoCache(): void {
  listCache.clear();
  thumbCache.clear();
}

const later = (fn: () => void, ms: number): void => {
  const t = setTimeout(fn, ms) as unknown as { unref?: () => void };
  if (t && t.unref) t.unref();
};

/** 다시 물어도 같은 실패(없음·권한 없음): 빈 목록을 기억해 다시 묻지 않는다. 그 밖(일시 오류)은 기억하지 않는다 */
const lasting = (e: unknown): boolean => isStatus(e, 404) || isStatus(e, 403) || isStatus(e, 401) || isStatus(e, 410);

const listKey = (driveId: string, year: number): string => `${driveId}|${photoYearPath(year)}`;

/** 이 학년도 사진 목록을 다시 읽어야 하는가(읽은 적 없음·기억 시간 지남·미리 보기 주소 실패로 다시 읽기로 함) */
export function photoListExpired(driveId: string, year: number, now: number = Date.now()): boolean {
  const e = listCache.get(listKey(driveId, year));
  return !e || !!e.stale || now - e.at >= PHOTO_LIST_TTL;
}

/** 목록을 다시 읽기로 했을 때 알림 받기(화면의 사진 자료가 목록을 다시 부른다). 돌려준 함수로 그만 받는다 */
export function onPhotoListStale(fn: (driveId: string) => void): () => void {
  staleListeners.add(fn);
  return () => {
    staleListeners.delete(fn);
  };
}

/**
 * 미리 보기 주소가 실패했을 때: 목록을 읽은 지 PHOTO_REFRESH_GAP이 지났으면 그 드라이브의 목록을 한 번만 다시 읽게 한다.
 * 'refresh' 지금 다시 읽기로 함, 'pending' 이미 다시 읽는 중, 'no' 목록이 새것이라 다시 읽지 않음(원본으로 대신)
 */
export function askPhotoListRefresh(driveId: string, now: number = Date.now()): 'refresh' | 'pending' | 'no' {
  const mine = Array.from(listCache.entries()).filter(([k]) => k.indexOf(`${driveId}|`) === 0);
  if (!mine.length) return 'no';
  if (mine.some(([, e]) => e.stale)) return 'pending';
  const old = mine.filter(([, e]) => now - e.at >= PHOTO_REFRESH_GAP);
  if (!old.length) return 'no';
  old.forEach(([, e]) => (e.stale = true));
  staleListeners.forEach((fn) => {
    try {
      fn(driveId);
    } catch {
      /* 알림 하나가 실패해도 나머지는 받는다 */
    }
  });
  return 'refresh';
}

/**
 * 학년도 폴더의 사진 목록(PHOTO_LIST_TTL 동안 기억, 지나면 다시 읽는다).
 * 폴더가 없거나 읽지 못하면 빈 목록(사진 기능이 없는 것처럼 보임). 오류를 던지지 않는다
 */
export function loadPhotoIndex(graph: Pick<Graph, 'call' | 'getItemByPath'>, driveId: string, year: number, now: number = Date.now()): Promise<PhotoIndex> {
  const path = photoYearPath(year);
  const key = listKey(driveId, year);
  const hit = listCache.get(key);
  if (hit && !hit.stale && now - hit.at < PHOTO_LIST_TTL) return hit.p;
  if (hit) {
    // 목록을 다시 읽을 때 그 드라이브의 작은 사진도 잊는다(바뀐 사진·새 미리 보기 주소가 보이게)
    Array.from(thumbCache.keys())
      .filter((k) => k.indexOf(`${driveId}|`) === 0)
      .forEach((k) => thumbCache.delete(k));
  }
  const p = (async (): Promise<PhotoIndex> => {
    try {
      const folder = await graph.getItemByPath(driveId, path);
      if (!folder || !folder.folder || !folder.folder.childCount) return {};
      // 미리 보기 주소도 목록과 함께 한 번에 받는다(학생마다 따로 묻지 않음)
      const r = await getAllPages<IPhotoListItem>(graph, `/drives/${driveId}/items/${folder.id}/children?$top=200&$select=id,name,file,folder&$expand=thumbnails(select=small,medium)`);
      return mapPhotos(r.value);
    } catch (e) {
      if (!lasting(e))
        later(() => {
          const cur = listCache.get(key);
          if (cur && cur.p === p) listCache.delete(key);
        }, 0);
      return {};
    }
  })();
  listCache.set(key, { p, at: now });
  return p;
}

/**
 * 지금 '학생' 시트 학번이 속한 학년도(명단 학년도, 지난 학년도 명단이면 지난 학년도).
 * 학년도를 짐작만 할 수 있으면(기록도 수강 시트 학년도 칸도 없는 3·4월) undefined: 다른 학년도 사진이 붙지 않게 사진을 쓰지 않는다
 */
export function photoYearOf(data: Pick<IAppData, 'settings'> & { rosterYear?: number }, now: Date = new Date()): number | undefined {
  const r = rosterYearFor(data, now);
  if (r.guess) return undefined;
  return rosterSheetYearOf(r);
}

export type ThumbSize = 'small' | 'medium';

/**
 * 표·카드용 작은 사진(Graph 미리 보기, 목록과 함께 받은 주소). 같은 사진은 한 번만 받는다.
 * - 미리 보기 주소가 실패하면(주소 기한이 지남) 목록을 한 번 다시 읽게 하고 undefined(새 목록의 주소로 다시 받는다).
 * - 목록이 방금 읽은 것이거나 미리 보기가 없으면(방금 올린 파일) 원본으로 대신한다. 원본은 크니 받는 동안만 같이 쓰고 기억하지 않는다.
 * 그래도 받지 못하면 undefined(빈 칸)
 */
export function loadThumb(graph: Pick<Graph, 'call'>, driveId: string, item: IPhotoItem, size: ThumbSize): Promise<Blob | undefined> {
  const key = `${driveId}|${item.id}|${size}`;
  const hit = thumbCache.get(key);
  if (hit) return hit;
  // 받는 동안만 같은 사진을 함께 쓰고, 원본·실패는 끝나면 잊는다(이 받기의 것일 때만)
  let mine: Promise<Blob | undefined> | undefined;
  const forget = (): void => {
    if (mine && thumbCache.get(key) === mine) thumbCache.delete(key);
  };
  const p: Promise<Blob | undefined> = (async (): Promise<Blob | undefined> => {
    const url = item.thumbs && (item.thumbs[size] || item.thumbs.medium || item.thumbs.small);
    if (url) {
      try {
        // 미리 보기 주소는 Graph가 준 짧은 시간용 주소라 토큰 없이 받는다
        const res = await fetch(url);
        if (res.ok) {
          const b = await res.blob();
          if (b.size) return b;
        }
      } catch {
        /* 아래로 */
      }
      if (askPhotoListRefresh(driveId) !== 'no') {
        forget();
        return undefined;
      }
    }
    try {
      const full = await loadFull(graph, driveId, item);
      forget();
      return full;
    } catch {
      forget();
      return undefined;
    }
  })();
  if (thumbCache.size >= THUMB_MAX) {
    const first = thumbCache.keys().next();
    if (!first.done) thumbCache.delete(first.value);
  }
  mine = p;
  thumbCache.set(key, p);
  return p;
}

/** 시험용: 기억해 둔 작은 사진 개수 */
export function thumbCacheSize(): number {
  return thumbCache.size;
}

/** 크게 볼 때만 받는 원본(기억하지 않음) */
export async function loadFull(graph: Pick<Graph, 'call'>, driveId: string, item: IPhotoItem): Promise<Blob> {
  const buf = await graph.call<ArrayBuffer>('GET', `/drives/${driveId}/items/${item.id}/content`, undefined, undefined, undefined, true);
  if (!buf || !buf.byteLength) throw new Error('빈 파일');
  return new Blob([buf], { type: item.type });
}

/** 학번·이름 확인: 학번과 이름(띄어쓰기 무시)이 학생 시트 한 줄과 같을 때만 true */
export type RosterCheck = (id: string, name: string) => boolean;

const squash = (v: string | undefined): string => String(v || '').replace(/\s/g, '');

/**
 * 지금 학생 시트(data.students)로 만든 학번·이름 확인(timetable.ts emailOf와 같은 규칙).
 * 수강 시트 학번은 학년도가 어긋날 수 있어, 학번만 맞고 이름이 다르면 사진을 붙이지 않는다.
 * 같은 학번에 이름이 둘 이상이면(입력 실수) 어느 쪽인지 몰라 붙이지 않는다
 */
export function rosterCheckOf(roster: (IStudentRef & { name: string })[] | undefined): RosterCheck {
  const names: { [id: string]: string | null } = {};
  (roster || []).forEach((s) => {
    const id = toStudentId(s);
    const n = squash(s.name);
    if (!n) return;
    names[id] = id in names && names[id] !== n ? null : n;
  });
  return (id: string, name: string): boolean => {
    const n = names[id];
    return !!n && n === squash(name);
  };
}

/** 이 학생에게 보일 사진: 학번·이름이 학생 시트와 같을 때만 */
export function photoFor(index: PhotoIndex | undefined, ok: RosterCheck, id: string, name: string): IPhotoItem | undefined {
  return index && ok(id, name) ? index[id] : undefined;
}

/** 사진 칸을 둘지(학번·이름 확인을 거친 학생 가운데 한 명이라도 사진이 있을 때만) */
export function photoColumnFor(index: PhotoIndex | undefined, ok: RosterCheck, people: { id: string; name: string }[]): boolean {
  return people.some((p) => !!photoFor(index, ok, p.id, p.name));
}

/** 우리 반 표에서 사진을 붙여도 되는 줄(이름 다른 상세 줄·학생 명단에 없는 줄은 빈 칸) */
export function photoRowOk(s: { staleOf?: string; noRoster?: boolean }): boolean {
  return !s.staleOf && !s.noRoster;
}

/** 우리 반 사진 칸 여부: 검색으로 줄인 목록이 아니라 반 전체(사진을 붙이지 않는 줄 제외)로 정한다 */
export function classPhotoColumn(index: PhotoIndex | undefined, ok: RosterCheck, rows: { id: string; name: string; staleOf?: string; noRoster?: boolean }[]): boolean {
  return photoColumnFor(index, ok, rows.filter(photoRowOk));
}

/** 받아 둔 사진과 그 주인(학번). 주인이 지금 학생과 같을 때만 보인다(학생을 바꾼 순간 앞 학생 사진이 보이지 않게) */
export interface IOwnedBlob {
  owner: string;
  blob: Blob;
}
export function ownedBlob(held: IOwnedBlob | undefined, id: string): Blob | undefined {
  return held && held.owner === id ? held.blob : undefined;
}
