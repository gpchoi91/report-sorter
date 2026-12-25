/**
 * 학생 사진 보기(2.4.0). 이 파일은 읽기만 한다. 올리기·바꾸기·지우기는 photoUpload.ts, 새 학년도에 옮기기는 photoCarry.ts(관리 › 학생 사진).
 *
 * 사진 자리: 앱 설정 폴더(APP_ROOT_FOLDER, '01. 학교 자료'와 같은 드라이브·같은 부모 폴더) 안
 *   '02. 학생 사진/{학년도}/{학번}.jpg' 또는 '{학번}_{이름}.jpg'   (테스트 환경은 '02. 학생 사진(테스트)/{학년도}/')
 * 학년도는 지금 '학생' 시트가 담은 명단 학년도(rosterYearFor → rosterSheetYearOf)다. 학번은 해마다 바뀌므로
 * 학생 시트와 같은 학년도 폴더를 읽어야 맞는 학생의 사진이 나온다.
 * '{학번}_{이름}' 파일은 이름이 학생 시트와 같을 때만 보인다(전출 뒤 같은 학번으로 전입생이 와도 앞 학생 사진이 붙지 않게).
 * 그런 파일이 하나라도 있는 학번은 '{학번}.jpg'를 쓰지 않는다.
 * 학년도 폴더는 이름이 학년도 숫자와 똑같을 때만 읽는다('2027 쉼'처럼 이름을 바꾸면 사진이 보이지 않는다).
 *
 * - 폴더 권한은 사람이 SharePoint에서 정한다. 올리기도 로그인한 관리자 본인의 폴더 권한으로 한다
 *   (선생님 그룹 읽기, 관리자와 M365 간편 관리센터 담당자 편집).
 * - 학년도 폴더가 없거나 비었거나 권한이 없으면(404·403) 사진이 없는 것으로 보고 화면에 아무것도 그리지 않는다.
 *   다시 읽다가 일시 오류(5xx·429·네트워크)가 나면 같은 학년도의 앞 목록을 그대로 쓴다.
 * - 개인정보라 API(피클)·키·MCP에는 열지 않는다(studentPhotos.test.ts가 api/src를 읽어 확인).
 *   학번·이름을 콘솔에 찍지 않는다.
 */
import { Graph, IDriveItem, getAllPages, isStatus } from './graph';
import { APP_ROOT_FOLDER, IAppData } from './config';
import { envName } from './env';
import { rosterYearFor, rosterYearMarksFor } from './clubRoster';
import { rosterSheetYearOf } from './myClass';
import { msAccountYear } from './midYear';
import { IStudentRef, toStudentId } from './classify';
import { INamedStudent, studentNameKey, studentNameKeys } from './studentName';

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
/** 이름을 붙인 사진 파일 이름: 학번_이름 + .jpg·.jpeg·.png */
const PHOTO_NAMED = /^(\d{5})_(.+)\.(jpe?g|png)$/i;

/**
 * 학생 이름 비교 규칙(띄어쓰기 무시, 한글 자모를 모은 꼴로 맞춤, 영문 대소문자 무시). 학생 시트 확인과 사진 파일 이름에 같이 쓴다.
 * 앱 전체의 학생 이름 비교 규칙(studentName.ts)과 같다
 */
export function photoNameKey(v: string | undefined): string {
  return studentNameKey(v);
}

/** 파일 이름에서 학번(이름을 붙이지 않은 '학번.jpg'만, 맞지 않는 이름이면 undefined) */
export function photoIdOf(name: string | undefined): string | undefined {
  const m = PHOTO_NAME.exec(String(name || '').trim());
  return m ? m[1] : undefined;
}

/**
 * 사진 목록의 열쇠: '학번.jpg'는 학번, '학번_이름.jpg'는 '학번_이름'(이름은 photoNameKey로 맞춤).
 * 맞지 않는 이름이면 undefined
 */
export function photoKeyOf(name: string | undefined): string | undefined {
  const t = String(name || '').trim();
  const plain = PHOTO_NAME.exec(t);
  if (plain) return plain[1];
  const named = PHOTO_NAMED.exec(t);
  if (!named) return undefined;
  const n = photoNameKey(named[2]);
  return n ? `${named[1]}_${n}` : undefined;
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

/** 학번(또는 '학번_이름') → 사진 파일 */
export type PhotoIndex = { [key: string]: IPhotoItem };

const EXT_RANK: { [ext: string]: number } = { jpg: 0, jpeg: 1, png: 2 };
const extOf = (name: string): string => name.slice(name.lastIndexOf('.') + 1).toLowerCase();

/**
 * 폴더 항목 → 학번별 사진('학번_이름' 파일은 '학번_이름' 열쇠로 따로). 하위 폴더와 이름이 맞지 않는 파일
 * ('10101 (1).jpg', '사진.jpg', '10101.gif')은 무시한다.
 * 같은 열쇠 파일이 둘 이상이면 .jpg, .jpeg, .png 순으로 하나만 쓴다(어느 기기에서나 같은 사진이 보이게).
 * 사진 3회차 R1: 한 학번에 '학번_이름' 파일이 하나라도 있으면 그 학번의 '학번.jpg'는 쓰지 않는다
 * (이름이 맞는 파일이 없을 때 이름 없는 파일로 돌아가면 떠난 학생 사진이 같은 학번 학생에게 붙을 수 있다)
 */
export function mapPhotos(items: IPhotoListItem[]): PhotoIndex {
  const out: PhotoIndex = {};
  // 학번마다 '학번_이름' 파일의 이름 목록
  const named = new Map<string, string[]>();
  (items || []).forEach((it) => {
    if (!it || !it.id || it.folder) return;
    const sid = photoKeyOf(it.name);
    if (!sid) return;
    const cut = sid.indexOf('_');
    if (cut > 0) {
      const id = sid.slice(0, cut);
      const list = named.get(id) || [];
      list.push(sid.slice(cut + 1));
      named.set(id, list);
    }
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
  // 이름을 붙인 파일이 있는 학번은 이름 없는 파일을 빼서, 이름이 맞을 때만 사진이 보이게 한다
  named.forEach((names, id) => {
    if (names.length) delete out[id];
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
  /**
   * 목록을 읽은 차례(사진 3회차 R4). 다시 읽다가 일시 오류가 나면 같은 사진 항목이 그대로 오므로,
   * 작은 사진은 이 값이 바뀔 때 한 번 다시 받아 본다(목록을 읽을 때마다 한 번뿐이라 요청이 몰리지 않음)
   */
  ver?: number;
}

/** 화면이 쓸 사진 자료: 사진이 한 장도 없으면(폴더 없음·빈 폴더·못 읽음) undefined라 사진 칸·안내가 전혀 생기지 않는다 */
export function photoSetOf(driveId: string, year: number, index: PhotoIndex | undefined, ver?: number): IPhotoSet | undefined {
  return index && Object.keys(index).length ? { driveId, year, index, ...(ver !== undefined ? { ver } : {}) } : undefined;
}

/** 사진 목록을 기억하는 시간(새로 올린 사진이 너무 늦지 않게 보이도록 짧게). 미리 보기 주소도 이 시간쯤 지나면 쓸 수 없다 */
export const PHOTO_LIST_TTL = 10 * 60000;
/** 미리 보기 주소가 실패해 목록을 다시 읽는 것은 목록을 읽어 본 지 이만큼 지났을 때만(방금 읽은 목록이면 주소가 낡은 것이 아님) */
export const PHOTO_REFRESH_GAP = 60000;
/** 작은 사진(표·카드)을 기억하는 개수 상한 */
const THUMB_MAX = 400;

interface IListEntry {
  p: Promise<PhotoIndex>;
  /** 기억 시간을 세는 때(ms). 읽기 시작한 때, 일시 오류로 앞 목록을 그대로 쓰면 PHOTO_REFRESH_GAP 뒤 다시 읽게 앞당긴 때 */
  at: number;
  /** 마지막으로 읽어 본 때(ms). 미리 보기 주소가 실패했을 때 다시 읽을지는 이 때로 정한다 */
  tried: number;
  /** 미리 보기 주소가 실패해 다시 읽기로 한 목록 */
  stale?: boolean;
  /** 다시 읽기로 한 때 */
  staleAt?: number;
}

const listCache = new Map<string, IListEntry>();
const thumbCache = new Map<string, Promise<Blob | undefined>>();
const staleListeners = new Set<(driveId: string, year: number) => void>();

/** 시험용: 기억해 둔 목록·사진을 모두 잊는다 */
export function clearPhotoCache(): void {
  listCache.clear();
  thumbCache.clear();
}

/**
 * 다시 물어도 같은 실패(없음·권한 없음): 빈 목록을 기억해 다시 묻지 않는다(사진을 지운 것으로 본다).
 * 그 밖(5xx·429·네트워크·로그인 만료 같은 일시 오류)은 앞 목록을 그대로 쓰거나, 앞 목록이 없으면 기억하지 않는다
 */
const lasting = (e: unknown): boolean => isStatus(e, 404) || isStatus(e, 403) || isStatus(e, 410);

/** 그 드라이브의 작은 사진을 잊는다(목록을 새로 읽었을 때: 바뀐 사진·새 미리 보기 주소가 보이게) */
const dropThumbs = (driveId: string): void => {
  Array.from(thumbCache.keys())
    .filter((k) => k.indexOf(`${driveId}|`) === 0)
    .forEach((k) => thumbCache.delete(k));
};

const listKey = (driveId: string, year: number): string => `${driveId}|${photoYearPath(year)}`;

/** 사진을 올리거나 지운 뒤: 그 학년도 목록과 작은 사진을 잊고, 보고 있는 화면이 새 목록을 읽게 한다 */
export function photoListChanged(driveId: string, year: number): void {
  listCache.delete(listKey(driveId, year));
  dropThumbs(driveId);
  staleListeners.forEach((fn) => {
    try {
      fn(driveId, year);
    } catch {
      /* 알림 하나가 실패해도 나머지는 받는다 */
    }
  });
}

/** 이 학년도 사진 목록을 다시 읽어야 하는가(읽은 적 없음·기억 시간 지남·미리 보기 주소 실패로 다시 읽기로 함) */
export function photoListExpired(driveId: string, year: number, now: number = Date.now()): boolean {
  const e = listCache.get(listKey(driveId, year));
  return !e || !!e.stale || now - e.at >= PHOTO_LIST_TTL;
}

/** 목록을 다시 읽기로 했을 때 알림 받기(화면의 사진 자료가 그 드라이브·학년도 목록을 다시 부른다). 돌려준 함수로 그만 받는다 */
export function onPhotoListStale(fn: (driveId: string, year: number) => void): () => void {
  staleListeners.add(fn);
  return () => {
    staleListeners.delete(fn);
  };
}

/**
 * 미리 보기 주소가 실패했을 때: 그 학년도 목록을 마지막으로 읽어 본 지 PHOTO_REFRESH_GAP이 지났으면 그 목록만 한 번 다시 읽게 한다
 * (같은 드라이브의 다른 학년도 목록은 건드리지 않는다).
 * 'refresh' 지금 다시 읽기로 함, 'pending' 이미 다시 읽는 중, 'no' 목록이 새것이거나 다시 읽기가 오래 일어나지 않음(원본으로 대신)
 */
export function askPhotoListRefresh(driveId: string, year: number, now: number = Date.now()): 'refresh' | 'pending' | 'no' {
  const e = listCache.get(listKey(driveId, year));
  if (!e) return 'no';
  // 다시 읽기로 했는데 GAP이 지나도록 아무도 읽지 않았으면 기다리지 않고 원본으로 대신한다
  if (e.stale) return now - (e.staleAt || 0) < PHOTO_REFRESH_GAP ? 'pending' : 'no';
  if (now - e.tried < PHOTO_REFRESH_GAP) return 'no';
  e.stale = true;
  e.staleAt = now;
  staleListeners.forEach((fn) => {
    try {
      fn(driveId, year);
    } catch {
      /* 알림 하나가 실패해도 나머지는 받는다 */
    }
  });
  return 'refresh';
}

const PHOTO_FIELDS = 'children?$top=200&$select=id,name,file,folder&$expand=thumbnails(select=small,medium)';

/** 학년도 폴더의 파일 목록 그대로(관리 화면용: 기억하지 않고, 오류를 그대로 던진다). 폴더가 없으면 빈 목록 */
export async function loadPhotoItems(graph: Pick<Graph, 'call' | 'getItemByPath'>, driveId: string, year: number): Promise<IPhotoListItem[]> {
  const folder = await graph.getItemByPath(driveId, photoYearPath(year));
  if (!folder || !folder.folder || !folder.folder.childCount) return [];
  return (await getAllPages<IPhotoListItem>(graph, `/drives/${driveId}/items/${folder.id}/${PHOTO_FIELDS}`)).value;
}

/**
 * 학년도 폴더의 사진 목록(PHOTO_LIST_TTL 동안 기억, 지나면 다시 읽는다). 오류를 던지지 않는다.
 * - 폴더가 없거나(404, 이름이 학년도와 똑같지 않은 폴더 포함) 권한이 없거나(403) 비었으면 빈 목록(사진 기능이 없는 것처럼 보임).
 * - 일시 오류(5xx·429·네트워크)면 같은 학년도의 앞 목록을 그대로 돌려주고 PHOTO_REFRESH_GAP 뒤 다시 읽는다.
 *   앞 목록이 없으면 빈 목록이고 기억하지 않는다(다음에 다시 읽음)
 */
export function loadPhotoIndex(graph: Pick<Graph, 'call' | 'getItemByPath'>, driveId: string, year: number, now: number = Date.now()): Promise<PhotoIndex> {
  const path = photoYearPath(year);
  const key = listKey(driveId, year);
  const hit = listCache.get(key);
  if (hit && !hit.stale && now - hit.at < PHOTO_LIST_TTL) return hit.p;
  const prev = hit ? hit.p : undefined;
  // 이 읽기의 약속(아래 catch가 지금 기억한 목록이 이 읽기의 것인지 본다)
  const self: { p?: Promise<PhotoIndex> } = {};
  const p: Promise<PhotoIndex> = (async (): Promise<PhotoIndex> => {
    // 아래 catch가 self.p를 본 뒤에 돌도록 한 번 쉰다(graph가 곧바로 던져도)
    await Promise.resolve();
    try {
      const folder = await graph.getItemByPath(driveId, path);
      // 학년도 폴더는 이름이 학년도 숫자와 똑같을 때만 읽는다
      const exact = !!folder && (folder.name === undefined || String(folder.name).trim() === String(year));
      let index: PhotoIndex = {};
      if (folder && folder.folder && exact && folder.folder.childCount) {
        // 미리 보기 주소도 목록과 함께 한 번에 받는다(학생마다 따로 묻지 않음)
        const r = await getAllPages<IPhotoListItem>(graph, `/drives/${driveId}/items/${folder.id}/${PHOTO_FIELDS}`);
        index = mapPhotos(r.value);
      }
      if (prev) dropThumbs(driveId);
      return index;
    } catch (e) {
      if (lasting(e)) {
        if (prev) dropThumbs(driveId);
        return {};
      }
      const cur = listCache.get(key);
      if (prev) {
        // 일시 오류: 같은 학년도의 앞 목록을 그대로 쓰고(작은 사진도 그대로), PHOTO_REFRESH_GAP 뒤 다시 읽는다
        const kept = await prev.catch((): PhotoIndex => ({}));
        if (cur && self.p && cur.p === self.p) listCache.set(key, { p: self.p, at: now - PHOTO_LIST_TTL + PHOTO_REFRESH_GAP, tried: now });
        return kept;
      }
      if (cur && self.p && cur.p === self.p) listCache.delete(key);
      return {};
    }
  })();
  self.p = p;
  listCache.set(key, { p, at: now, tried: now });
  return p;
}

/**
 * 지금 '학생' 시트 학번이 속한 학년도(명단 학년도, 지난 학년도 명단이면 지난 학년도).
 * - 믿을 수 있는 MS 계정 앞자리가 있으면 그 학년도를 그대로 쓴다(사진 5회차 T1).
 *   계정 속 학번이 줄 학번과 맞으면 시트 학번은 앞자리 학년도의 학번이다. 달·바꾸기 기록·수강 시트 학년도 칸과 달라도 앞자리를 따른다.
 *   예: 앱 밖에서 명단과 계정을 27_로 바꿈(기록 없음)이면 2027, 버전 기록으로 2026 명단을 되살림(기록 2027)이면 2026.
 *   학생마다 학번과 이름이 맞는지는 사진을 붙일 때 따로 본다
 * MS 계정 앞자리는 그 앞자리이면서 계정 속 학번이 그 줄 학번과 맞는 줄이 절반을 넘을 때만 믿는다(msAccountMatchesRows, 사진 6회차 U1).
 *   다른 앞자리 줄이 맞는 것은 세지 않는다. 예: 27_새학번 4줄, 26_같은 학번 2줄(다시 다니는 학생처럼), 26_옛학번 4줄이면 앞자리 26을 믿지 않는다.
 * 믿지 못하는 앞자리가 명단 학년도와 같으면 명단을 손으로 바꿨을 수 있어 사진을 쓰지 않고, 다르면 앞자리는 보지 않는다.
 * 그래서 앱에서 명단을 바꾸고 계정 주소만 아직 지난 학년도('26_옛학번')면 앞자리를 보지 않고 바꾸기 기록으로 정한다.
 * 그다음 학년도를 짐작만 할 수 있으면 undefined: 다른 학년도 사진이 붙지 않게 사진을 쓰지 않는다
 * (바꾸기 기록·수강 시트 학년도 칸 어느 것도 그 학년도를 말하지 않을 때. 3·4월 짐작, 5월 뒤 짐작 모두)
 */
export function photoYearOf(
  data: Pick<IAppData, 'settings'> & { rosterYear?: number; students?: IAccountRow[] },
  now: Date = new Date()
): number | undefined {
  const r = rosterYearFor(data, now);
  const year = rosterSheetYearOf(r);
  const k = rosterYearMarksFor(data);
  const rows = data.students || [];
  // '학생' 시트 MS 계정 앞자리(학년도 뒤 두 자리)가 말하는 학년도. 계정 속 학번이 그 줄 학번과 맞을 때만 믿는다(사진 3회차 R2)
  const ms = msAccountYear(rows.map((s) => [String((s && s.email) || '')]));
  if (ms !== undefined) {
    if (msAccountMatchesRows(rows, ms)) {
      // 사진 5회차 T1: 계정 속 학번이 줄 학번과 맞으면 시트 학번은 앞자리 학년도의 학번이라 그 학년도 폴더를 읽는다.
      // 앱 바꾸기 기록·달로 정한 학년도와 달라도 따르지 않는다(예: 버전 기록으로 지난 명단을 되살림, 앱 밖에서 명단을 바꿈).
      // 계정 주소만 아직 지난 학년도인 경우(R3)는 계정 속 학번이 지난 학번이라 아래 믿지 못하는 쪽에서 기록을 따른다
      return ms;
    }
    // 앞자리는 이 학년도라는데 계정 속 학번이 줄 학번과 맞지 않으면 명단을 손으로 다른 학년도 것으로 바꾼 것일 수 있어 쓰지 않는다
    if (ms === year) return undefined;
  }
  if (r.guess) return undefined;
  // 바꾸기 기록도 수강 시트 학년도 칸도 그 학년도를 말하지 않으면(5월 뒤 '올해 명단이겠지'처럼 달로만 짐작) 쓰지 않는다
  return k.histLast === year || k.fileYear === year ? year : undefined;
}

/** 학생 시트 한 줄의 MS 계정과 학번 */
export type IAccountRow = { email?: string } & Partial<IStudentRef>;

/**
 * MS 계정 앞자리를 믿어도 되는가(사진 3회차 R2): 계정이 있는 줄 가운데 절반 넘게 계정 속 학번('yy_학번@')이 그 줄 학번과 같을 때만.
 * 명단은 새 학년도로 바꿨는데 계정은 지난해 그대로인 시트(계정 속 학번이 지난해 학번)는 앞자리가 명단 학년도를 말하지 않는다.
 * 사진 6회차 U1: 맞는 줄은 가장 많은 앞자리(ms, 주지 않으면 msAccountYear로 구함)의 줄만 센다.
 * 다른 앞자리 줄이 맞아도 그 앞자리 학년도를 말해 주지 않는다
 */
export function msAccountMatchesRows(rows: IAccountRow[] | undefined, ms?: number): boolean {
  const list = rows || [];
  const year = ms !== undefined ? ms : msAccountYear(list.map((s) => [String((s && s.email) || '')]));
  if (year === undefined) return false;
  const yy = String(year % 100).padStart(2, '0');
  let has = 0;
  let same = 0;
  list.forEach((s) => {
    const e = String((s && s.email) || '').trim();
    if (!/^\d{2}_\d{4,6}@/.test(e)) return;
    has++;
    const m = /^(\d{2})_(\d{5})@/.exec(e);
    if (!m || m[1] !== yy) return;
    const g = Number(s.grade);
    const c = Number(s.cls);
    const n = Number(s.num);
    if ([g, c, n].every((v) => Number.isInteger(v) && v > 0) && m[2] === toStudentId({ grade: g, cls: c, num: n })) same++;
  });
  return same * 2 > has;
}

export type ThumbSize = 'small' | 'medium';

/**
 * 표·카드용 작은 사진(Graph 미리 보기, 목록과 함께 받은 주소). 같은 사진은 한 번만 받는다.
 * - 미리 보기 주소가 실패하면(주소 기한이 지남) 그 학년도 목록을 한 번 다시 읽게 하고 undefined(새 목록의 주소로 다시 받는다).
 * - 목록이 방금 읽은 것이거나 미리 보기가 없으면(방금 올린 파일) 원본으로 대신한다. 원본은 크니 받는 동안만 같이 쓰고 기억하지 않는다.
 * 그래도 받지 못하면 undefined(빈 칸)
 */
export function loadThumb(graph: Pick<Graph, 'call'>, photos: Pick<IPhotoSet, 'driveId' | 'year'>, item: IPhotoItem, size: ThumbSize): Promise<Blob | undefined> {
  const { driveId, year } = photos;
  const key = `${driveId}|${item.id}|${size}`;
  const hit = thumbCache.get(key);
  if (hit) return hit;
  // 받는 동안만 같은 사진을 함께 쓰고, 원본·실패는 끝나면 잊는다(이 받기의 것일 때만)
  const box: { mine?: Promise<Blob | undefined> } = {};
  const forget = (): void => {
    if (box.mine && thumbCache.get(key) === box.mine) thumbCache.delete(key);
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
      if (askPhotoListRefresh(driveId, year) !== 'no') {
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
  box.mine = p;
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

/**
 * 학번·이름 확인: 학번과 이름(띄어쓰기 무시)이 학생 시트 한 줄과 같을 때만 true.
 * 학생 시트 비고에 정식 이름이 있으면 그 이름이어도 true(8회차 A). keysOf는 그 학번 학생의 이름 열쇠들(학생 시트 이름 먼저)
 */
export interface RosterCheck {
  (id: string, name: string): boolean;
  keysOf?: (id: string) => string[];
}

/**
 * 지금 학생 시트(data.students)로 만든 학번·이름 확인(timetable.ts emailOf와 같은 규칙).
 * 수강 시트 학번은 학년도가 어긋날 수 있어, 학번만 맞고 이름이 다르면 사진을 붙이지 않는다.
 * 같은 학번에 이름이 둘 이상이면(입력 실수) 어느 쪽인지 몰라 붙이지 않는다
 */
export function rosterCheckOf(roster: (IStudentRef & INamedStudent)[] | undefined): RosterCheck {
  // 같은 학번에 이름이 둘 이상이면 빈 목록(어느 쪽인지 모름). 한 학생의 열쇠: 학생 시트 이름, 비고의 정식 이름
  const names = new Map<string, string[]>();
  (roster || []).forEach((s) => {
    const id = toStudentId(s);
    const keys = studentNameKeys(s);
    if (!photoNameKey(s.name)) return;
    const had = names.get(id);
    names.set(id, had !== undefined && had[0] !== keys[0] ? [] : had && had.length > keys.length ? had : keys);
  });
  const check = ((id: string, name: string): boolean => {
    const keys = names.get(id) || [];
    return keys.indexOf(photoNameKey(name)) >= 0 && !!photoNameKey(name);
  }) as RosterCheck;
  check.keysOf = (id: string): string[] => (names.get(id) || []).slice();
  return check;
}

/**
 * 이 학생에게 보일 사진: 학번·이름이 학생 시트와 같을 때만.
 * '학번_이름' 파일은 이름까지 같을 때만 쓴다. '학번' 파일은 그 학번에 '학번_이름' 파일이 하나도 없을 때만 목록에 있다
 * (mapPhotos가 뺀다: 학번을 다시 쓴 전입생에게 앞 학생 사진이 붙지 않게)
 */
export function photoFor(index: PhotoIndex | undefined, ok: RosterCheck, id: string, name: string): IPhotoItem | undefined {
  if (!index || !ok(id, name)) return undefined;
  // 정식 이름으로 물어도 '학번_학생 시트 이름' 파일을 찾고, '학번_정식 이름' 파일도 쓴다
  const keys = ok.keysOf ? ok.keysOf(id) : [];
  if (keys.indexOf(photoNameKey(name)) < 0) keys.unshift(photoNameKey(name));
  for (const k of keys) if (index[`${id}_${k}`]) return index[`${id}_${k}`];
  return index[id];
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
