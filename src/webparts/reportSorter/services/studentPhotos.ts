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

/** 사진 목록을 기억하는 시간(새로 올린 사진이 너무 늦지 않게 보이도록 짧게) */
export const PHOTO_LIST_TTL = 10 * 60000;
/** 작은 사진(표·카드)을 기억하는 개수 상한 */
const THUMB_MAX = 400;

const listCache = new Map<string, Promise<PhotoIndex>>();
const thumbCache = new Map<string, Promise<Blob | undefined>>();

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

/**
 * 학년도 폴더의 사진 목록(세션마다 한 번, PHOTO_LIST_TTL 동안 기억).
 * 폴더가 없거나 읽지 못하면 빈 목록(사진 기능이 없는 것처럼 보임). 오류를 던지지 않는다
 */
export function loadPhotoIndex(graph: Pick<Graph, 'call' | 'getItemByPath'>, driveId: string, year: number): Promise<PhotoIndex> {
  const path = photoYearPath(year);
  const key = `${driveId}|${path}`;
  const hit = listCache.get(key);
  if (hit) return hit;
  const p = (async (): Promise<PhotoIndex> => {
    try {
      const folder = await graph.getItemByPath(driveId, path);
      if (!folder || !folder.folder || !folder.folder.childCount) return {};
      // 미리 보기 주소도 목록과 함께 한 번에 받는다(학생마다 따로 묻지 않음)
      const r = await getAllPages<IPhotoListItem>(graph, `/drives/${driveId}/items/${folder.id}/children?$top=200&$select=id,name,file,folder&$expand=thumbnails(select=small,medium)`);
      return mapPhotos(r.value);
    } catch (e) {
      if (!lasting(e)) later(() => listCache.delete(key), 0);
      return {};
    }
  })();
  listCache.set(key, p);
  later(() => {
    if (listCache.get(key) === p) listCache.delete(key);
    // 목록을 잊을 때 그 학년도의 작은 사진도 잊는다(바뀐 사진이 보이게)
    Array.from(thumbCache.keys())
      .filter((k) => k.indexOf(`${driveId}|`) === 0)
      .forEach((k) => thumbCache.delete(k));
  }, PHOTO_LIST_TTL);
  return p;
}

/** 지금 '학생' 시트 학번이 속한 학년도(명단 학년도, 지난 학년도 명단이면 지난 학년도) */
export function photoYearOf(data: Pick<IAppData, 'settings'> & { rosterYear?: number }, now: Date = new Date()): number {
  return rosterSheetYearOf(rosterYearFor(data, now));
}

export type ThumbSize = 'small' | 'medium';

/**
 * 표·카드용 작은 사진(Graph 미리 보기, 목록과 함께 받은 주소로 한 번만 시도). 미리 보기가 없거나(방금 올린 파일)
 * 받지 못하면 원본으로 대신한다. 그래도 받지 못하면 undefined(빈 칸). 같은 사진은 한 번만 받는다
 */
export function loadThumb(graph: Pick<Graph, 'call'>, driveId: string, item: IPhotoItem, size: ThumbSize): Promise<Blob | undefined> {
  const key = `${driveId}|${item.id}|${size}`;
  const hit = thumbCache.get(key);
  if (hit) return hit;
  const p = (async (): Promise<Blob | undefined> => {
    const url = item.thumbs && (item.thumbs[size] || item.thumbs.medium || item.thumbs.small);
    if (url) {
      try {
        // 미리 보기 주소는 Graph가 준 짧은 시간용 주소라 토큰 없이 받는다(다시 시도하지 않고 바로 원본으로)
        const res = await fetch(url);
        if (res.ok) {
          const b = await res.blob();
          if (b.size) return b;
        }
      } catch {
        /* 아래 원본으로 */
      }
    }
    try {
      return await loadFull(graph, driveId, item);
    } catch {
      thumbCache.delete(key);
      return undefined;
    }
  })();
  if (thumbCache.size >= THUMB_MAX) {
    const first = thumbCache.keys().next();
    if (!first.done) thumbCache.delete(first.value);
  }
  thumbCache.set(key, p);
  return p;
}

/** 크게 볼 때만 받는 원본(기억하지 않음) */
export async function loadFull(graph: Pick<Graph, 'call'>, driveId: string, item: IPhotoItem): Promise<Blob> {
  const buf = await graph.call<ArrayBuffer>('GET', `/drives/${driveId}/items/${item.id}/content`, undefined, undefined, undefined, true);
  if (!buf || !buf.byteLength) throw new Error('빈 파일');
  return new Blob([buf], { type: item.type });
}
