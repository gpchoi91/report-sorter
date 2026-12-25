/**
 * 학생 사진 올리기(관리 › 학생 사진).
 *
 * 리로스쿨·나이스에 쓰던 사진('이름(번호).jpg'를 반별 폴더나 압축 파일로 묶은 것)을 이름을 바꾸지 않고 받아,
 * 학생 명단에서 학생을 찾아 앱이 읽는 이름('학번_이름.jpg')으로 올린다.
 * - 반은 압축 파일·폴더 이름(104, 1학년 4반, 1-4)으로 안다. 모르면 묶음마다 한 번 고르게 한다.
 * - '이름(번호)'는 번호와 이름이 둘 다 명단과 맞을 때만 저절로 맞춘다. 하나라도 다르면 사람이 고른다.
 * - 개인정보라 API(피클)·키·MCP에는 열지 않는다. 학번·이름을 콘솔·사용 기록에 남기지 않는다.
 */
import { Graph, isStatus } from './graph';
import { APP_ROOT_FOLDER } from './config';
import { IStudentRef, sanitizeName, toStudentId } from './classify';
import { isTestEnv } from './env';
import { pool } from './pool';
import { INamedStudent, studentNameKey, studentNameKeys, tidyName } from './studentName';
import { IPhotoItem, IPhotoListItem, PHOTO_FOLDER, photoFolderName, photoKeyOf, photoListChanged, photoYearPath } from './studentPhotos';
import { expandZip, isJunk, isZipLimit } from './zip';

export type PhotoStudent = IStudentRef & INamedStudent & { name: string };

/** 고른 사진 한 장 */
export interface IPhotoPick {
  /** 이 사진의 열쇠(경로. 같은 경로가 두 번이면 번호를 붙임) */
  key: string;
  /** 파일 이름(확장자 포함) */
  name: string;
  /** 사진이 든 폴더·압축 파일 경로(낱장이면 빈 글자) */
  group: string;
  data: () => Promise<ArrayBuffer>;
}

export interface ISkipped {
  name: string;
  why: string;
}

const IMAGE = /\.(jpe?g|jfif|png|bmp|webp)$/i;
const ARCHIVE = /\.(alz|egg|7z|rar|tar|gz)$/i;

export const ZIP_ONLY = 'zip으로 다시 압축하거나, 압축을 풀어 폴더째 놓아 주세요';

/** 사진이 아닌 파일을 뺀 까닭(사진이면 undefined) */
export function skipWhy(name: string): string | undefined {
  if (IMAGE.test(name)) return undefined;
  if (/\.hei[cf]$/i.test(name)) return '아이폰 사진 형식, jpg로 바꿔서 올려 주세요';
  if (ARCHIVE.test(name)) return `앱에서 열 수 없는 압축 형식, ${ZIP_ONLY}`;
  return '사진 아님';
}

/**
 * 끌어 놓거나 고른 파일들 → 사진 목록. zip은 풀고(안의 폴더·안쪽 zip도), 압축 파일 이름을 폴더 이름처럼 경로 앞에 붙인다.
 * 사진이 아닌 것은 까닭과 함께 skipped로(윈도·맥이 만든 숨은 파일은 말하지 않음)
 */
export async function collectPhotos(files: { path: string; data: () => Promise<ArrayBuffer> }[]): Promise<{ photos: IPhotoPick[]; skipped: ISkipped[]; zips: number }> {
  const photos: IPhotoPick[] = [];
  const skipped: ISkipped[] = [];
  const used: { [k: string]: number } = {};
  // 압축 파일을 여러 개 놓아도 한도(파일 수·크기)는 모두 합쳐서 센다
  const budget = { files: 0, bytes: 0 };
  let zips = 0;
  const add = (path: string, data: () => Promise<ArrayBuffer>): void => {
    if (isJunk(path)) return;
    const cut = path.lastIndexOf('/');
    const name = path.slice(cut + 1);
    // 번호만 있는 사진은 누구인지 확인할 수 없어 올리지 않는다(사진을 안 찍은 학생 자리에 아무 그림이나 넣어 둔 것도 많다)
    const parts = parsePhotoName(name);
    const why = skipWhy(name) || (parts.num && !parts.name && !parts.id ? '이름 없는 사진' : undefined);
    if (why) {
      skipped.push({ name, why });
      return;
    }
    const n = (used[path] = (used[path] || 0) + 1);
    photos.push({ key: n > 1 ? `${path}#${n}` : path, name, group: cut > 0 ? path.slice(0, cut) : '', data });
  };
  for (const f of files) {
    const path = f.path.normalize('NFC').replace(/\\/g, '/').replace(/^\/+/, '');
    if (!/\.zip$/i.test(path)) {
      add(path, f.data);
      continue;
    }
    zips++;
    const name = path.slice(path.lastIndexOf('/') + 1);
    try {
      const inner = await expandZip(name, await f.data(), 0, budget);
      inner.forEach((x) => add(`${path}/${x.path.normalize('NFC')}`, async () => x.data));
    } catch (e) {
      if (isZipLimit(e)) throw e;
      const locked = /encrypted/i.test(String((e as Error).message || ''));
      skipped.push({ name, why: locked ? '암호가 걸린 압축 파일, 암호 없이 다시 압축해 주세요' : `열지 못한 압축 파일, ${ZIP_ONLY}` });
    }
  }
  return { photos, skipped, zips };
}

export interface IClassRef {
  grade: number;
  cls: number;
}

export const classText = (c: IClassRef): string => `${c.grade}학년 ${c.cls}반`;

/** 폴더·압축 파일 이름 하나에서 학년·반('104', '1학년 4반', '1-4'). 하나만 있으면 그것만 */
export function classInName(raw: string): Partial<IClassRef> {
  const t = raw.normalize('NFC').replace(/\.zip$/i, '');
  const both =
    /(?:^|\D)([1-3])\s*학년\s*(\d{1,2})\s*반/.exec(t) ||
    /(?:^|[^\d.-])([1-3])\s*[-_]\s*(\d{1,2})(?![\d월일]|\s*[-_.]\s*\d)/.exec(t) ||
    /(?:^|\D)([1-3])(\d{2})(?!\d|\s*[장명개])/.exec(t);
  if (both && Number(both[2])) return { grade: Number(both[1]), cls: Number(both[2]) };
  const g = /(?:^|\D)([1-3])\s*학년(?!도)/.exec(t);
  const c = /(?:^|\D)(\d{1,2})\s*반/.exec(t);
  return { ...(g ? { grade: Number(g[1]) } : {}), ...(c && Number(c[1]) ? { cls: Number(c[1]) } : {}) };
}

/** 사진이 든 경로에서 반 찾기: 안쪽 폴더부터 보고, 학년과 반이 다른 폴더에 나뉘어 있어도('1학년/4반') 잇는다. 명단에 있는 반일 때만 */
export function classOfGroup(group: string, has: (c: IClassRef) => boolean): IClassRef | undefined {
  let cls: number | undefined;
  for (const part of group.split('/').reverse()) {
    const f = classInName(part);
    const got = f.grade && f.cls ? { grade: f.grade, cls: f.cls } : f.grade && cls ? { grade: f.grade, cls } : undefined;
    if (got) return has(got) ? got : undefined;
    if (f.cls && !cls) cls = f.cls;
  }
  return undefined;
}

export interface IPhotoNameParts {
  id?: string;
  num?: number;
  name?: string;
}

/** 이름 뒤에 붙은 것 떼기: ' (1)', ' 복사본' */
const bare = (v: string): string =>
  tidyName(v.replace(/\s*[(（]\s*\d+\s*[)）]\s*$/, '').replace(/[\s_-]*(복사본|사본|사진)$/, '').replace(/^[\s_.\-(（]+|[\s_.\-)）]+$/g, ''));

/** 사진 파일 이름 읽기: '한여름(5)', '05한여름', '5번 한여름', '10405_한여름', '한여름_10405', '10405', '한여름' */
export function parsePhotoName(file: string): IPhotoNameParts {
  const t = tidyName(file.normalize('NFC').replace(/\.[^.]+$/, ''));
  let m = /^(\d{5})(?!\d)(.*)$/.exec(t);
  if (m) return { id: m[1], ...(bare(m[2]) ? { name: bare(m[2]) } : {}) };
  m = /^(\D+?)[\s_\-(（]*(\d{5})\s*[)）]?$/.exec(t);
  if (m && bare(m[1])) return { id: m[2], name: bare(m[1]) };
  m = /^(\D+?)[\s_-]*[(（]\s*(\d{1,2})\s*번?\s*[)）]$/.exec(t) || /^(\D+?)[\s_-]*(\d{1,2})번?$/.exec(t);
  if (m && bare(m[1])) return { name: bare(m[1]), num: Number(m[2]) };
  // 번호가 앞에 오는 이름: 01한여름, 5 한여름, 5번_한여름, (5) 한여름. 뒤에 붙은 ' (1)'은 같은 파일을 또 받은 표시라 뺀다
  m = /^[[(（]?\s*(\d{1,2})\s*번?[\s_.\-\])）]*(\D*)$/.exec(t.replace(/\s*[(（]\s*\d+\s*[)）]$/, ''));
  if (m) return { num: Number(m[1]), ...(bare(m[2]) ? { name: bare(m[2]) } : {}) };
  return bare(t) ? { name: bare(t) } : {};
}

/** 학생 명단에서 찾기(같은 학번에 이름이 둘이면 그 학번은 쓰지 않는다) */
export interface IRosterFind {
  all: PhotoStudent[];
  byId: (id: string) => PhotoStudent | undefined;
  byName: (name: string, c?: IClassRef) => PhotoStudent[];
  hasClass: (c: IClassRef) => boolean;
  classes: IClassRef[];
}

export function rosterFind(roster: PhotoStudent[]): IRosterFind {
  const ids = new Map<string, PhotoStudent | undefined>();
  roster.forEach((s) => {
    if (!studentNameKey(s.name)) return;
    const id = toStudentId(s);
    const had = ids.get(id);
    ids.set(id, ids.has(id) && (!had || studentNameKey(had.name) !== studentNameKey(s.name)) ? undefined : s);
  });
  const all: PhotoStudent[] = [];
  ids.forEach((s) => s && all.push(s));
  all.sort((a, b) => (toStudentId(a) < toStudentId(b) ? -1 : 1));
  const names = new Map<string, PhotoStudent[]>();
  all.forEach((s) =>
    studentNameKeys(s).forEach((k) => {
      const l = names.get(k) || [];
      if (l.indexOf(s) < 0) l.push(s);
      names.set(k, l);
    })
  );
  const cls = new Map<string, IClassRef>();
  all.forEach((s) => cls.set(`${s.grade}-${s.cls}`, { grade: s.grade, cls: s.cls }));
  return {
    all,
    byId: (id) => ids.get(id),
    byName: (name, c) => (names.get(studentNameKey(name)) || []).filter((s) => !c || (s.grade === c.grade && s.cls === c.cls)),
    hasClass: (c) => cls.has(`${c.grade}-${c.cls}`),
    classes: Array.from(cls.values()).sort((a, b) => a.grade - b.grade || a.cls - b.cls)
  };
}

const isNamed = (s: PhotoStudent | undefined, name: string): boolean => !!s && studentNameKeys(s).indexOf(studentNameKey(name)) >= 0;

/** 사람이 고른 것 */
export interface IPhotoChoices {
  /** 묶음 → 반 */
  cls: { [group: string]: IClassRef };
  /** 사진 → 학번 */
  student: { [key: string]: string };
  /** 학번만 있는 사진을 학번대로 올리기로 함 */
  idOnly?: boolean;
  /** 사진이 여러 장인 학생: 학번 → 쓸 사진 */
  one: { [id: string]: string };
  /** 이미 사진이 있는 학생 가운데 그대로 둘 학번 */
  keep: { [id: string]: boolean };
}

export const NO_CHOICE: IPhotoChoices = { cls: {}, student: {}, one: {}, keep: {} };

export interface IPhotoRow {
  id: string;
  student: PhotoStudent;
  photo: IPhotoPick;
  /** 지금 보이는 사진(있으면 바꾸기) */
  old?: IPhotoItem;
}

export interface IPhotoPlan {
  /** 새로 올릴 사진 */
  add: IPhotoRow[];
  /** 이미 사진이 있는 학생 */
  replace: IPhotoRow[];
  /** 어느 반인지 모르는 묶음 */
  classAsk: { group: string; photos: IPhotoPick[]; guess?: IClassRef }[];
  /** 누구인지 골라야 하는 사진(candidates가 비면 명단에서 찾게 함). chosen: 고른 학번 */
  pick: { photo: IPhotoPick; why: string; candidates: PhotoStudent[]; chosen?: string }[];
  /** 이름 없이 학번만 있는 사진 */
  idOnly: IPhotoPick[];
  /** 한 학생에 사진이 여러 장. chosen: 고른 사진 */
  dup: { id: string; student: PhotoStudent; photos: IPhotoPick[]; chosen?: string }[];
}

/** 고른 사진을 학생 명단과 맞춰 본다. 고를 때마다 처음부터 다시 셈한다 */
export function planPhotos(photos: IPhotoPick[], find: IRosterFind, have: (s: PhotoStudent) => IPhotoItem | undefined, ch: IPhotoChoices): IPhotoPlan {
  const plan: IPhotoPlan = { add: [], replace: [], classAsk: [], pick: [], idOnly: [], dup: [] };
  const hits = new Map<string, { student: PhotoStudent; photos: IPhotoPick[] }>();
  const asks = new Map<string, IPhotoPick[]>();
  const known = new Map<string, IClassRef | undefined>();
  const clsOf = (g: string): IClassRef | undefined => {
    if (!known.has(g)) known.set(g, ch.cls[g] || classOfGroup(g, find.hasClass));
    return known.get(g);
  };
  const hit = (s: PhotoStudent, p: IPhotoPick): void => {
    const id = toStudentId(s);
    const h = hits.get(id) || { student: s, photos: [] };
    h.photos.push(p);
    hits.set(id, h);
  };
  photos.forEach((p) => {
    const n = parsePhotoName(p.name);
    const ask = (why: string, candidates: (PhotoStudent | undefined)[]): void => {
      const list = candidates.filter((s, i, a): s is PhotoStudent => !!s && a.indexOf(s) === i).slice(0, 6);
      const chosen = ch.student[p.key];
      plan.pick.push({ photo: p, why, candidates: list, ...(chosen ? { chosen } : {}) });
      const s = chosen ? find.byId(chosen) : undefined;
      if (s) hit(s, p);
    };
    if (n.id) {
      const at = find.byId(n.id);
      if (n.name && isNamed(at, n.name)) return hit(at!, p);
      if (n.name) return ask(at ? `학생 명단에는 ${n.id}이(가) ${at.name}입니다` : `학생 명단에 ${n.id}이(가) 없습니다`, [at, ...find.byName(n.name)]);
      if (!at) return ask(`학생 명단에 ${n.id}이(가) 없습니다`, []);
      if (ch.idOnly) return hit(at, p);
      plan.idOnly.push(p);
      return undefined;
    }
    if (n.num) {
      const c = clsOf(p.group);
      if (!c) {
        asks.set(p.group, (asks.get(p.group) || []).concat(p));
        return undefined;
      }
      const at = find.byId(toStudentId({ ...c, num: n.num }));
      const name = n.name || '';
      if (isNamed(at, name)) return hit(at!, p);
      const here = `${classText(c)} ${n.num}번`;
      const same = find.byName(name, c);
      return ask(at ? `학생 명단에는 ${here}이 ${at.name}입니다` : `학생 명단에 ${here}이 없습니다`, [at, ...(same.length ? same : find.byName(name))]);
    }
    if (n.name) {
      const c = clsOf(p.group);
      const inCls = c ? find.byName(n.name, c) : [];
      const list = inCls.length ? inCls : find.byName(n.name);
      // 반을 아는데 그 반에 없으면 다른 반의 같은 이름 학생으로 저절로 맞추지 않는다
      if (list.length === 1 && (!c || inCls.length)) return hit(list[0], p);
      return ask(list.length > 1 ? `이름이 같은 학생이 ${list.length}명입니다` : list.length ? `${classText(c!)}에 이 이름이 없습니다` : '파일 이름으로는 누구인지 알 수 없습니다', list);
    }
    return ask('파일 이름으로는 누구인지 알 수 없습니다', []);
  });
  asks.forEach((list, group) => {
    // 번호와 이름이 가장 많이 맞는 반을 권한다(저절로 정하지는 않음)
    const votes = new Map<string, { c: IClassRef; n: number }>();
    list.forEach((p) => {
      const n = parsePhotoName(p.name);
      if (n.name) find.byName(n.name).filter((s) => s.num === n.num).forEach((s) => {
        const k = `${s.grade}-${s.cls}`;
        votes.set(k, { c: { grade: s.grade, cls: s.cls }, n: (votes.get(k) || { n: 0 }).n + 1 });
      });
    });
    const best = Array.from(votes.values()).sort((a, b) => b.n - a.n)[0];
    plan.classAsk.push({ group, photos: list, ...(best && best.n * 2 >= list.length ? { guess: best.c } : {}) });
  });
  hits.forEach((h, id) => {
    let photo: IPhotoPick | undefined = h.photos[0];
    if (h.photos.length > 1) {
      photo = h.photos.filter((p) => p.key === ch.one[id])[0];
      plan.dup.push({ id, student: h.student, photos: h.photos, ...(photo ? { chosen: photo.key } : {}) });
    }
    if (!photo) return;
    const old = have(h.student);
    (old ? plan.replace : plan.add).push({ id, student: h.student, photo, ...(old ? { old } : {}) });
  });
  const byId = (a: { id: string }, b: { id: string }): number => (a.id < b.id ? -1 : 1);
  plan.add.sort(byId);
  plan.replace.sort(byId);
  plan.dup.sort(byId);
  return plan;
}

/** 실제로 올릴 줄(그대로 두기로 한 학생은 뺌) */
export function photoJobs(plan: IPhotoPlan, ch: IPhotoChoices): IPhotoRow[] {
  return plan.add.concat(plan.replace.filter((r) => !ch.keep[r.id]));
}

/** 올리는 파일 이름 '학번_이름.jpg'(이름에 파일 이름으로 못 쓰는 글자가 있으면 '학번.jpg') */
export function photoFileName(id: string, name: string): string {
  const clean = sanitizeName(tidyName(name), 80);
  return studentNameKey(clean) === studentNameKey(name) ? `${id}_${clean}.jpg` : `${id}.jpg`;
}

/** 긴 쪽이 이보다 크면 줄인다(크게 보기에 넉넉한 크기) */
export const PHOTO_MAX_SIDE = 1200;
const PHOTO_MAX_BYTES = 1.5 * 1024 * 1024;

export const BAD_IMAGE = '사진으로 열 수 없는 파일입니다';

interface IDecoded {
  src: CanvasImageSource;
  w: number;
  h: number;
  close: () => void;
}

async function decode(blob: Blob): Promise<IDecoded> {
  if (typeof createImageBitmap === 'function') {
    try {
      const b = await createImageBitmap(blob, { imageOrientation: 'from-image' });
      return { src: b, w: b.width, h: b.height, close: () => b.close() };
    } catch {
      /* 예전 브라우저는 아래로 */
    }
  }
  const url = URL.createObjectURL(blob);
  try {
    const img = await new Promise<HTMLImageElement>((resolve, reject) => {
      const i = new Image();
      i.onload = () => resolve(i);
      i.onerror = () => reject(new Error(BAD_IMAGE));
      i.src = url;
    });
    return { src: img, w: img.naturalWidth, h: img.naturalHeight, close: () => undefined };
  } finally {
    URL.revokeObjectURL(url);
  }
}

/** 올리기 전에 다듬기: 큰 사진은 줄이고 jpg가 아니면 jpg로 바꾼다. 알맞은 jpg는 그대로. 사진이 아니면 오류 */
export async function tidyPhoto(data: ArrayBuffer): Promise<ArrayBuffer> {
  if (!data.byteLength) throw new Error(BAD_IMAGE);
  const head = new Uint8Array(data.slice(0, 2));
  const d = await decode(new Blob([data]));
  try {
    if (!d.w || !d.h) throw new Error(BAD_IMAGE);
    const k = Math.min(1, PHOTO_MAX_SIDE / Math.max(d.w, d.h));
    if (k === 1 && head[0] === 0xff && head[1] === 0xd8 && data.byteLength <= PHOTO_MAX_BYTES) return data;
    const c = document.createElement('canvas');
    c.width = Math.max(1, Math.round(d.w * k));
    c.height = Math.max(1, Math.round(d.h * k));
    const g = c.getContext('2d');
    if (!g) throw new Error(BAD_IMAGE);
    // 투명한 png는 흰 바탕으로
    g.fillStyle = '#fff';
    g.fillRect(0, 0, c.width, c.height);
    g.drawImage(d.src, 0, 0, c.width, c.height);
    const out = await new Promise<Blob | null>((resolve) => c.toBlob(resolve, 'image/jpeg', 0.88));
    if (!out) throw new Error(BAD_IMAGE);
    return await out.arrayBuffer();
  } finally {
    d.close();
  }
}

export type PhotoGraph = Pick<Graph, 'call' | 'getItemByPath' | 'ensureFolder' | 'uploadIn'>;

/** 사진 폴더가 없을 때 할 일(폴더 이름과 만들 자리) */
export const MAKE_ROOT = `SharePoint의 ‘${APP_ROOT_FOLDER}’ 폴더 안에 ‘${PHOTO_FOLDER}’ 폴더를 만들고, 권한을 선생님은 읽기, 관리자는 편집으로 정해 주세요.`;
export const NO_ROOT = `사진을 넣을 ‘${PHOTO_FOLDER}’ 폴더가 없습니다. ${MAKE_ROOT}`;
export const NO_RIGHT = '사진 폴더를 고칠 권한이 없습니다. SharePoint에서 사진 폴더 권한(관리자 편집)을 확인해 주세요.';

/** 사진 폴더가 없어 올릴 수 없는지. 테스트 환경은 올릴 때 저절로 만드니 묻지 않는다 */
export async function photoRootMissing(graph: Pick<Graph, 'getItemByPath'>, driveId: string): Promise<boolean> {
  return !isTestEnv() && !(await graph.getItemByPath(driveId, `${APP_ROOT_FOLDER}/${photoFolderName()}`));
}

/**
 * 학년도 사진 폴더(없으면 만듦). 사진 폴더 자체가 없으면 만들지 않고 알린다:
 * 새로 만들면 위 폴더 권한을 이어받아 선생님 누구나 고칠 수 있는 폴더가 될 수 있다(테스트 환경은 만든다)
 */
export async function photoYearFolder(graph: Pick<Graph, 'getItemByPath' | 'ensureFolder'>, driveId: string, year: number): Promise<string> {
  if (await photoRootMissing(graph, driveId)) throw new Error(NO_ROOT);
  return (await graph.ensureFolder(driveId, photoYearPath(year))).id;
}

/** 이 학생의 다른 사진 파일(이름 붙은 파일의 다른 확장자, 지금 보이던 파일). 새 사진을 올린 뒤 휴지통으로 보낸다 */
export function oldFilesOf(items: IPhotoListItem[], s: PhotoStudent, shown: IPhotoItem | undefined, newName: string): IPhotoListItem[] {
  const id = toStudentId(s);
  const keys = studentNameKeys(s).map((k) => `${id}_${k}`);
  return items.filter((x) => !x.folder && x.name.toLowerCase() !== newName.toLowerCase() && ((shown && x.id === shown.id) || keys.indexOf(photoKeyOf(x.name) || '') >= 0));
}

export interface IPhotoFail {
  id: string;
  name: string;
  why: string;
}

/**
 * 사진 올리기. 한 장이 실패해도 나머지는 계속하고, 권한이 없으면(403) 바로 멈춘다.
 * 새 사진을 먼저 올리고 그 학생의 옛 파일을 지운다(중간에 멈춰도 사진이 사라지지 않게)
 */
export async function uploadPhotos(
  graph: PhotoGraph,
  driveId: string,
  year: number,
  jobs: { id: string; student: PhotoStudent; old?: IPhotoItem; data: () => Promise<ArrayBuffer> }[],
  items: IPhotoListItem[],
  o: { tidy?: (d: ArrayBuffer) => Promise<ArrayBuffer>; onStep?: (done: number) => void; why?: (e: unknown) => string } = {}
): Promise<{ ok: number; failed: IPhotoFail[] }> {
  const failed: IPhotoFail[] = [];
  let ok = 0;
  let done = 0;
  // 권한이 없으면 나머지도 같은 까닭으로 실패하니 더 올리지 않는다
  const stop: { why?: string } = {};
  const halt = (): void => {
    stop.why = NO_RIGHT;
  };
  const why = o.why || ((e: unknown): string => String((e as Error).message || e));
  try {
    const folder = await photoYearFolder(graph, driveId, year);
    await pool(jobs, 4, async (j) => {
      const fail = (w: string): void => {
        failed.push({ id: j.id, name: j.student.name, why: w });
      };
      if (stop.why) return fail(stop.why);
      try {
        const file = photoFileName(j.id, j.student.name);
        const data = await (o.tidy || tidyPhoto)(await j.data());
        await graph.uploadIn(driveId, folder, file, data, 'replace');
        ok++;
        for (const x of oldFilesOf(items, j.student, j.old, file)) await removePhoto(graph, driveId, x.id).catch(() => fail('새 사진은 올렸지만 옛 사진 파일을 지우지 못했습니다'));
      } catch (e) {
        if (isStatus(e, 403)) halt();
        fail(stop.why || why(e));
      }
      if (o.onStep) o.onStep(++done);
      return undefined;
    });
  } catch (e) {
    if (isStatus(e, 403)) throw new Error(NO_RIGHT);
    throw e;
  } finally {
    photoListChanged(driveId, year);
  }
  failed.sort((a, b) => (a.id < b.id ? -1 : 1));
  return { ok, failed };
}

/** 사진 파일 지우기(SharePoint 휴지통으로). 이미 없으면 된 것으로 본다 */
export async function removePhoto(graph: Pick<Graph, 'call'>, driveId: string, itemId: string): Promise<void> {
  try {
    await graph.call('DELETE', `/drives/${driveId}/items/${itemId}`);
  } catch (e) {
    if (!isStatus(e, 404)) throw e;
  }
}

/** 사진을 다른 학생 것으로(파일 이름만 바꿈). 그 학생에게 있던 사진은 먼저 휴지통으로 보낸다 */
export async function movePhoto(graph: Pick<Graph, 'call'>, driveId: string, item: IPhotoItem, to: PhotoStudent, toOld: IPhotoItem | undefined, items: IPhotoListItem[]): Promise<void> {
  const ext = item.name.slice(item.name.lastIndexOf('.')).toLowerCase();
  const file = photoFileName(toStudentId(to), to.name).replace(/\.jpg$/, ext);
  for (const x of oldFilesOf(items, to, toOld, '')) if (x.id !== item.id) await removePhoto(graph, driveId, x.id);
  await graph.call('PATCH', `/drives/${driveId}/items/${item.id}`, { name: file });
}
