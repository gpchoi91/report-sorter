/**
 * 채팅 입력 칸에 붙여 넣은 그림.
 * Teams처럼 메시지 안에 작은 그림으로 보내려고 Graph의 hostedContents(그림 바이트를 메시지와 함께 올림)를 쓴다.
 */

export interface IChatImage {
  key: string;
  name: string;
  /** image/png 등 */
  type: string;
  /** 보낼 바이트(base64) */
  base64: string;
  /** 미리 보기 주소(data:) */
  url: string;
  width: number;
  height: number;
}

/** 보낼 그림의 가장 긴 변(넘으면 줄임) */
export const MAX_SIDE = 1600;
/** 채팅에 처음 보이는 크기(누르면 Teams가 크게 보여 줌) */
export const SHOW_MAX = 360;
/** 그림 한 장 최대 바이트(Graph 요청 하나 4MB 안쪽으로).
 * base64로 바꾸면 4/3배가 되므로, 보낼 때의 합계 한도(limits.ts MAX_CHAT_IMAGES 3MB) 안에 들도록 2.2MB */
export const MAX_BYTES = 2.2 * 1024 * 1024;

/** 붙여 넣은 그림을 보낼 수 있는 크기로(크면 줄이고 JPEG로) */
export async function prepareImage(file: File, n: number): Promise<IChatImage> {
  const url = await readDataUrl(file);
  const img = await loadImage(url);
  let w = img.naturalWidth;
  let h = img.naturalHeight;
  const big = Math.max(w, h) > MAX_SIDE;
  if (!big && file.size <= MAX_BYTES && /^image\/(png|jpeg|gif)$/.test(file.type)) {
    return { key: `img${Date.now()}${n}`, name: file.name || `그림 ${n}`, type: file.type, base64: url.split(',')[1], url, width: w, height: h };
  }
  const r = big ? MAX_SIDE / Math.max(w, h) : 1;
  w = Math.round(w * r);
  h = Math.round(h * r);
  const c = document.createElement('canvas');
  c.width = w;
  c.height = h;
  const ctx = c.getContext('2d')!;
  ctx.fillStyle = '#ffffff';
  ctx.fillRect(0, 0, w, h);
  ctx.drawImage(img, 0, 0, w, h);
  let out = c.toDataURL('image/png');
  let type = 'image/png';
  if (bytesOf(out) > MAX_BYTES) {
    out = c.toDataURL('image/jpeg', 0.85);
    type = 'image/jpeg';
  }
  // 아주 복잡한 그림은 JPEG로도 넘을 수 있다(M-20): 화질과 변 길이를 더 낮춰 맞추고, 끝내 넘으면 알린다
  for (const step of [
    { side: 1, q: 0.7 },
    { side: 0.75, q: 0.7 },
    { side: 0.5, q: 0.65 },
    { side: 0.35, q: 0.6 }
  ]) {
    if (bytesOf(out) <= MAX_BYTES) break;
    const sw = Math.max(1, Math.round(w * step.side));
    const sh = Math.max(1, Math.round(h * step.side));
    c.width = sw;
    c.height = sh;
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, sw, sh);
    ctx.drawImage(img, 0, 0, sw, sh);
    out = c.toDataURL('image/jpeg', step.q);
    type = 'image/jpeg';
    w = sw;
    h = sh;
  }
  if (bytesOf(out) > MAX_BYTES) throw new Error(`그림이 너무 커서 줄여도 ${Math.round(MAX_BYTES / 1024 / 1024 * 10) / 10}MB를 넘습니다. 파일(📎)로 붙여 주세요.`);
  return { key: `img${Date.now()}${n}`, name: file.name || `그림 ${n}`, type, base64: out.split(',')[1], url: out, width: w, height: h };
}

/** data: 주소가 담은 그림의 실제 바이트 수(대략, base64 기준) */
export function bytesOf(dataUrl: string): number {
  const b64 = dataUrl.slice(dataUrl.indexOf(',') + 1);
  return Math.floor((b64.length * 3) / 4) - (b64.endsWith('==') ? 2 : b64.endsWith('=') ? 1 : 0);
}

/**
 * 그림을 글자 수 안에 들어가는 data: 주소로(예약 게시처럼 목록 칸에 글로 담아 흐름이 보낼 때).
 * 크기와 화질을 낮춰 가며 맞추고, 끝내 넘으면 undefined.
 */
export async function fitDataUrl(im: Pick<IChatImage, 'url' | 'width' | 'height'>, maxChars: number): Promise<{ url: string; width: number; height: number } | undefined> {
  if (im.url.length <= maxChars) return { url: im.url, width: im.width, height: im.height };
  const img = await loadImage(im.url);
  for (const side of [1200, 1000, 800, 640, 480, 360]) {
    const r = Math.min(1, side / Math.max(im.width, im.height));
    const w = Math.max(1, Math.round(im.width * r));
    const h = Math.max(1, Math.round(im.height * r));
    const c = document.createElement('canvas');
    c.width = w;
    c.height = h;
    const ctx = c.getContext('2d')!;
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, w, h);
    ctx.drawImage(img, 0, 0, w, h);
    for (const q of [0.8, 0.65, 0.5]) {
      const out = c.toDataURL('image/jpeg', q);
      if (out.length <= maxChars) return { url: out, width: w, height: h };
    }
  }
  return undefined;
}

/** data: 주소 그림을 메시지 안에 작게 보이게 */
export function dataImageTag(im: { url: string; width: number; height: number }): string {
  const r = Math.min(1, SHOW_MAX / Math.max(1, im.width), SHOW_MAX / Math.max(1, im.height));
  const w = Math.max(1, Math.round(im.width * r));
  const h = Math.max(1, Math.round(im.height * r));
  return `<p><img src="${im.url}" alt="그림" width="${w}" height="${h}" style="width:${w}px;height:${h}px"></p>`;
}

/** 메시지에 넣을 그림 태그(작게 보이게 크기를 줄여 적음) */
export function imageTags(images: Pick<IChatImage, 'width' | 'height'>[]): string {
  return images
    .map((im, i) => {
      const r = Math.min(1, SHOW_MAX / Math.max(1, im.width), SHOW_MAX / Math.max(1, im.height));
      const w = Math.max(1, Math.round(im.width * r));
      const h = Math.max(1, Math.round(im.height * r));
      return `<p><img src="../hostedContents/${i + 1}/$value" alt="그림" width="${w}" height="${h}" style="width:${w}px;height:${h}px"></p>`;
    })
    .join('');
}

export function hostedContents(images: Pick<IChatImage, 'base64' | 'type'>[]): { '@microsoft.graph.temporaryId': string; contentBytes: string; contentType: string }[] {
  return images.map((im, i) => ({ '@microsoft.graph.temporaryId': String(i + 1), contentBytes: im.base64, contentType: im.type }));
}

/** 붙여 넣은 것 중 그림 파일만(글이 함께 있으면 글을 붙인다) */
export function pastedImages(dt: DataTransfer | null): File[] {
  if (!dt) return [];
  if ((dt.getData('text/plain') || '').trim()) return [];
  const out: File[] = [];
  for (let i = 0; i < dt.items.length; i++) {
    const it = dt.items[i];
    if (it.kind === 'file' && /^image\//.test(it.type)) {
      const f = it.getAsFile();
      if (f) out.push(f);
    }
  }
  return out;
}

function readDataUrl(f: Blob): Promise<string> {
  return new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onload = () => resolve(String(r.result));
    r.onerror = () => reject(r.error);
    r.readAsDataURL(f);
  });
}

function loadImage(url: string): Promise<HTMLImageElement> {
  return new Promise((resolve, reject) => {
    const i = new Image();
    i.onload = () => resolve(i);
    i.onerror = () => reject(new Error('그림을 읽지 못했습니다.'));
    i.src = url;
  });
}
