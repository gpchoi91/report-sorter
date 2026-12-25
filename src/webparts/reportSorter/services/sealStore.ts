/**
 * 선생님 직인 그림(사용자 요청 2026-12-25): 선생님마다 자기 것을 한 번 올려 두면 출결 서류의 담임 (인)과
 * 봉사활동 관리대장의 지도교사 (인) 자리에 찍힌다. 로그인한 본인 OneDrive의 앱 자료 폴더에만 두고(자리 배치와 같은 곳),
 * 공용 폴더·앱 설정·편의 기능 API에는 두지 않는다.
 */
import { Graph } from './graph';
import { envName } from './env';
import type { ISealImage } from './hwpxSeal';
import { SAVED_DIR, myAppFolder } from './savedMsgs';
import { readJsonTagged, updateJson } from './store';
import { shortName } from './classify';

export const sealFileName = (): string => `${envName('내 직인')}.json`;
export const sealWhere = (): string => `내 원드라이브 › ${SAVED_DIR.split('/').join(' › ')} › ${sealFileName()}`;
/** 저장하는 그림의 긴 쪽(픽셀). 11mm로 찍어도 또렷한 크기 */
export const SEAL_PX = 360;
const MAX_FILE = 10 * 1024 * 1024;

export interface ISavedSeal extends ISealImage {
  /** 서류에 찍기(끄면 올려 둔 채로 비워 둠) */
  on: boolean;
  at: string;
}

function sealOf(raw: unknown): ISavedSeal | undefined {
  const s = raw as Partial<ISavedSeal> | undefined;
  if (!s || typeof s !== 'object' || typeof s.png !== 'string' || !/^iVBOR[A-Za-z0-9+/=]+$/.test(s.png) || !(Number(s.w) > 0) || !(Number(s.h) > 0)) return undefined;
  return { png: s.png, w: Number(s.w), h: Number(s.h), on: s.on !== false, at: String(s.at || '') };
}

export async function loadSeal(graph: Graph): Promise<ISavedSeal | undefined> {
  const loc = await myAppFolder(graph);
  return sealOf((await readJsonTagged<ISavedSeal>(graph, loc, sealFileName())).value);
}

export async function saveSeal(graph: Graph, seal: ISealImage & { on?: boolean }, now: Date = new Date()): Promise<ISavedSeal> {
  const loc = await myAppFolder(graph);
  const next: ISavedSeal = { png: seal.png, w: seal.w, h: seal.h, on: seal.on !== false, at: now.toISOString() };
  await updateJson<ISavedSeal>(graph, loc, sealFileName(), () => next);
  return next;
}

/** 지우기: 파일째 지운다(지난 판도 함께 본인 OneDrive 휴지통으로 감) */
export async function removeSeal(graph: Graph): Promise<void> {
  const loc = await myAppFolder(graph);
  const it = await graph.getItemByPath(loc.driveId, `${loc.path}/${sealFileName()}`);
  if (it) await graph.call('DELETE', `/drives/${loc.driveId}/items/${it.id}`);
}

const same = (s: string): string => shortName(s || '').replace(/\s/g, '');
/** 로그인한 본인 이름으로 적힌 칸에만 찍는다(다른 선생님 이름 옆에 내 직인이 찍히지 않게) */
export const mySealFor = (seal: ISavedSeal | undefined, myName: string, writtenName: string): ISavedSeal | undefined =>
  seal && seal.on && same(myName) && same(myName) === same(writtenName) ? seal : undefined;

// ---------------------------------------------------------------- 그림 다듬기

/**
 * 종이 바탕을 투명하게 하고 도장이 있는 곳만 남긴다(RGBA를 그 자리에서 고침). 바탕색은 그림 가장자리에서 읽는다.
 * 이미 투명한 그림이면 투명도는 그대로 둔다. 도장이 안 보이면 undefined
 */
export function clearPaper(px: Uint8ClampedArray, w: number, h: number): { x: number; y: number; w: number; h: number } | undefined {
  const edge: number[] = [];
  for (let x = 0; x < w; x++) edge.push(x, (h - 1) * w + x);
  for (let y = 0; y < h; y++) edge.push(y * w, y * w + w - 1);
  const clear = edge.filter((i) => px[i * 4 + 3] < 32).length > edge.length / 2;
  if (!clear) {
    const mid = (c: number): number => edge.map((i) => px[i * 4 + c]).sort((a, b) => a - b)[Math.floor(edge.length / 2)];
    const bg = [mid(0), mid(1), mid(2)];
    for (let i = 0; i < w * h; i++) {
      const d = Math.max(Math.abs(px[i * 4] - bg[0]), Math.abs(px[i * 4 + 1] - bg[1]), Math.abs(px[i * 4 + 2] - bg[2]));
      px[i * 4 + 3] = Math.min(px[i * 4 + 3], d <= 40 ? 0 : d >= 100 ? 255 : Math.round(((d - 40) / 60) * 255));
    }
  }
  // 티끌 한두 점 때문에 넓어지지 않게, 줄마다 보이는 점이 어느 만큼 있을 때만 도장으로 본다
  const min = Math.max(1, Math.round(Math.max(w, h) / 200));
  const rows: number[] = [];
  const cols: number[] = [];
  for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) if (px[(y * w + x) * 4 + 3] > 96) (rows[y] = (rows[y] || 0) + 1), (cols[x] = (cols[x] || 0) + 1);
  const span = (l: number[]): [number, number] | undefined => {
    const on = Object.keys(l).map(Number).filter((i) => l[i] >= min);
    return on.length ? [on[0], on[on.length - 1]] : undefined;
  };
  const r = span(rows);
  const c = span(cols);
  if (!r || !c || r[1] - r[0] < 8 || c[1] - c[0] < 8) return undefined;
  return { x: c[0], y: r[0], w: c[1] - c[0] + 1, h: r[1] - r[0] + 1 };
}

const canvas = (w: number, h: number): HTMLCanvasElement => {
  const c = document.createElement('canvas');
  c.width = w;
  c.height = h;
  return c;
};

/** 고른 그림 파일(png·jpg)을 직인으로: 바탕을 투명하게, 도장만 잘라 작게 */
export async function sealFromFile(file: File): Promise<ISealImage> {
  if (!/^image\/(png|jpe?g|webp)$/i.test(file.type)) throw new Error('png나 jpg 그림 파일을 골라 주세요.');
  if (file.size > MAX_FILE) throw new Error('그림이 너무 큽니다. 10MB보다 작은 그림을 골라 주세요.');
  const url = URL.createObjectURL(file);
  try {
    const img = new Image();
    await new Promise<void>((resolve, reject) => {
      img.onload = () => resolve();
      img.onerror = () => reject(new Error('그림을 열지 못했습니다. 다른 그림으로 다시 해 주세요.'));
      img.src = url;
    });
    const k = Math.min(1, 1200 / Math.max(img.naturalWidth, img.naturalHeight));
    const w = Math.max(1, Math.round(img.naturalWidth * k));
    const h = Math.max(1, Math.round(img.naturalHeight * k));
    const a = canvas(w, h);
    const ctx = a.getContext('2d')!;
    ctx.drawImage(img, 0, 0, w, h);
    const data = ctx.getImageData(0, 0, w, h);
    const box = clearPaper(data.data, w, h);
    if (!box) throw new Error('그림에서 도장을 찾지 못했습니다. 흰 종이에 찍은 도장을 가까이에서 찍은 그림으로 다시 해 주세요.');
    ctx.putImageData(data, 0, 0);
    const s = Math.min(1, SEAL_PX / Math.max(box.w, box.h));
    const b = canvas(Math.max(1, Math.round(box.w * s)), Math.max(1, Math.round(box.h * s)));
    b.getContext('2d')!.drawImage(a, box.x, box.y, box.w, box.h, 0, 0, b.width, b.height);
    return { png: b.toDataURL('image/png').split(',')[1], w: b.width, h: b.height };
  } finally {
    URL.revokeObjectURL(url);
  }
}
