import * as pdfjs from 'pdfjs-dist/legacy/build/pdf.mjs';
import pdfWorkerUrl from 'pdfjs-dist/legacy/build/pdf.worker.min.mjs?url';
import rhwpWasmUrl from '@rhwp/core/rhwp_bg.wasm?url';
import { createWorker, OEM, PSM, type Worker as OcrWorker } from 'tesseract.js';
import { ICellBox, IGrayImage, cellRows, findCells, flatten, peopleRowCount, skewOf } from '../src/webparts/reportSorter/services/certGrid';
import { CertReadError, Col, ICertFile, ICertPage, ICertReaders, ICertRow, STANDARD, colOf } from '../src/webparts/reportSorter/services/volunteerCert';

/**
 * 봉사활동 확인서를 읽는 무거운 도구(웹 버전에만, 확인서를 올릴 때만 받음).
 *  - hwp: rhwp로 열어 hwpx로 바꾼다
 *  - PDF: pdf.js로 그려 표의 칸을 찾고, 글자가 들어 있으면 그 글자를, 스캔이면 Tesseract로 칸마다 읽는다
 *  - 사진: 그림에서 바로 칸을 찾아 읽는다
 * 도구 파일(인식 자료·글꼴 표 포함)은 vite.config.ts가 앱의 vendor/ 폴더에 함께 담는다. 밖의 주소에서 받지 않고, 확인서도 밖으로 보내지 않는다.
 */
const vendor = (p: string): string => new URL(`vendor/${p}`, document.baseURI).href;
/** 글자가 든 PDF·사진을 그리는 폭(A4 300dpi). 시험한 크기라 바꾸면 읽기 정확도를 다시 봐야 한다 */
const WIDTH = 2481;
const MAX_PAGES = 8;

function canvasOf(w: number, h: number): [HTMLCanvasElement, CanvasRenderingContext2D] {
  const c = document.createElement('canvas');
  c.width = w;
  c.height = h;
  const x = c.getContext('2d', { willReadFrequently: true });
  if (!x) throw new CertReadError('이 기기에서는 그림을 그릴 수 없어 확인서를 읽지 못했습니다. 직접 적어 주세요.');
  x.fillStyle = '#fff';
  x.fillRect(0, 0, w, h);
  return [c, x];
}

function grayOf(c: HTMLCanvasElement): IGrayImage {
  const d = c.getContext('2d')!.getImageData(0, 0, c.width, c.height).data;
  const g = new Uint8Array(c.width * c.height);
  for (let i = 0, k = 0; i < g.length; i++, k += 4) g[i] = (d[k] * 77 + d[k + 1] * 150 + d[k + 2] * 29) >> 8;
  return { data: g, w: c.width, h: c.height };
}

function rotated(c: HTMLCanvasElement, deg: number): HTMLCanvasElement {
  if (!deg) return c;
  const [out, x] = canvasOf(c.width, c.height);
  x.translate(c.width / 2, c.height / 2);
  x.rotate((deg * Math.PI) / 180);
  x.drawImage(c, -c.width / 2, -c.height / 2);
  return out;
}

interface IGrid {
  canvas: HTMLCanvasElement;
  gray: IGrayImage;
  rows: ICellBox[][];
  score: number;
}

/** 기운 것을 바로 세우고 그늘을 편 뒤 표의 칸을 찾는다. 잘 안 되면 둘레 밝기와 견주는 방법으로 한 번 더 */
async function gridOf(c: HTMLCanvasElement): Promise<IGrid> {
  const first = flatten(grayOf(c));
  const deg = skewOf(first);
  const canvas = Math.abs(deg) >= 0.6 ? rotated(c, -deg) : c;
  const gray = canvas === c ? first : flatten(grayOf(canvas));
  let best: IGrid | undefined;
  for (const mode of ['fixed', 'local'] as const) {
    await new Promise((r) => setTimeout(r));
    const rows = cellRows(findCells(gray, mode), canvas.width);
    const score = peopleRowCount(rows);
    if (!best || score > best.score) best = { canvas, gray, rows, score };
    if (score >= 4) break;
  }
  return best!;
}

// ---------------------------------------------------------------- 글자 읽기(Tesseract)

interface IOcr {
  kor: OcrWorker;
  num: OcrWorker;
  end: () => Promise<void>;
}

async function startOcr(): Promise<IOcr> {
  const opt = { workerPath: vendor(`${__OCR_DIR__}/worker.min.js`), corePath: vendor(`${__OCR_DIR__}/tesseract-core-simd-lstm.wasm.js`), langPath: vendor(__OCR_DIR__), gzip: true, workerBlobURL: false, cacheMethod: 'none' };
  const [kor, num] = await Promise.all([createWorker('kor', OEM.LSTM_ONLY, opt), createWorker('eng', OEM.LSTM_ONLY, opt)]);
  await num.setParameters({ tessedit_char_whitelist: '0123456789', tessedit_pageseg_mode: PSM.SINGLE_LINE });
  return {
    kor,
    num,
    end: async () => {
      await Promise.all([kor.terminate(), num.terminate()]);
    }
  };
}

/** f배로 키우기(3차 보간). 브라우저마다 다른 그림 키우기에 기대지 않아 어디서나 같은 글자로 읽힌다 */
function enlarge(g: IGrayImage, x: number, y: number, w: number, h: number, W: number, H: number): Float32Array {
  const A = -0.75;
  const near = (t: number): number => ((A + 2) * t - (A + 3)) * t * t + 1;
  const far = (t: number): number => ((A * t - 5 * A) * t + 8 * A) * t - 4 * A;
  const plan = (n: number, N: number): { at: Int32Array; wt: Float32Array } => {
    const at = new Int32Array(N * 4);
    const wt = new Float32Array(N * 4);
    for (let i = 0; i < N; i++) {
      const p = ((i + 0.5) * n) / N - 0.5;
      const b = Math.floor(p);
      const f = p - b;
      [far(1 + f), near(f), near(1 - f), far(2 - f)].forEach((v, t) => {
        at[i * 4 + t] = Math.min(n - 1, Math.max(0, b - 1 + t));
        wt[i * 4 + t] = v;
      });
    }
    return { at, wt };
  };
  const px = plan(w, W);
  const py = plan(h, H);
  const mid = new Float32Array(W * h);
  for (let j = 0; j < h; j++)
    for (let i = 0; i < W; i++) {
      let v = 0;
      for (let t = i * 4; t < i * 4 + 4; t++) v += px.wt[t] * g.data[(y + j) * g.w + x + px.at[t]];
      mid[j * W + i] = v;
    }
  const out = new Float32Array(W * H);
  for (let j = 0; j < H; j++)
    for (let i = 0; i < W; i++) {
      let v = 0;
      for (let t = j * 4; t < j * 4 + 4; t++) v += py.wt[t] * mid[py.at[t] * W + i];
      out[j * W + i] = v;
    }
  return out;
}

/** 칸 그림: 테두리를 빼고 600dpi쯤으로 키워 흰 여백을 두른다. 빈칸이면 undefined. tint = 바탕색이 있는 칸(시간) */
function cellImage(gray: IGrayImage, b: ICellBox, tint: boolean): HTMLCanvasElement | undefined {
  const p = Math.round((5 * gray.w) / WIDTH);
  const x = b.x + p;
  const y = b.y + p;
  const w = b.w - p * 2;
  const h = b.h - p * 2;
  if (w < 6 || h < 6) return undefined;
  let lo = 255;
  let hi = 0;
  let ink = 0;
  for (let j = y; j < y + h; j++)
    for (let i = x; i < x + w; i++) {
      const v = gray.data[j * gray.w + i];
      if (v < lo) lo = v;
      if (v > hi) hi = v;
      if (v < 130) ink++;
    }
  if (ink < (12 * gray.w) / WIDTH || hi - lo < 60) return undefined;
  const f = (WIDTH * 2) / gray.w;
  const bw = Math.round(w * f);
  const bh = Math.round(h * f);
  const big = enlarge(gray, x, y, w, h, bw, bh);
  const W = bw + 80;
  const [out, o] = canvasOf(W, bh + 60);
  const img = o.getImageData(0, 0, out.width, out.height);
  const k = 255 / (hi - lo);
  for (let j = 0; j < bh; j++)
    for (let i = 0; i < bw; i++) {
      let v = (big[j * bw + i] - lo) * k;
      if (tint && v > 170) v = 255;
      const q = ((j + 30) * W + i + 40) * 4;
      img.data[q] = img.data[q + 1] = img.data[q + 2] = v;
    }
  o.putImageData(img, 0, 0);
  return out;
}

const LABEL: { [k in Col]: string } = { g: '학년', cls: '반', num: '번호', id: '학번', name: '성명', h: '활동시간', x: '-' };

async function ocrRows(ocr: IOcr, gray: IGrayImage, rows: ICellBox[][], prev: Col[] | undefined, onPart: (r: number) => void): Promise<{ rows: ICertRow[]; cols?: Col[] }> {
  // 명부 = 칸 수가 가장 자주 나오는 줄
  const count: { [n: number]: number } = {};
  rows.forEach((r) => r.length >= 4 && (count[r.length] = (count[r.length] || 0) + 1));
  const size = Number(Object.keys(count).sort((a, b) => count[Number(b)] - count[Number(a)] || Number(b) - Number(a))[0] || 0);
  const out: ICertRow[] = rows.map((r) => r.map((_, c) => ({ c, text: '' })));
  const read = async (w: OcrWorker, img: HTMLCanvasElement | undefined): Promise<string> => (img ? (await w.recognize(img)).data.text.trim() : '');
  await ocr.kor.setParameters({ tessedit_pageseg_mode: PSM.SINGLE_BLOCK });
  const headAt = size ? rows.findIndex((r) => r.length === size) : -1;
  let cols: Col[] | undefined;
  for (let i = 0; i < rows.length; i++) {
    if (rows[i].length === size && i !== headAt) continue;
    // 아주 작은 칸(결재 칸 등)과 명부 아래는 읽지 않아도 된다
    if (headAt >= 0 && i > headAt) continue;
    for (let c = 0; c < rows[i].length; c++) out[i][c].text = await read(ocr.kor, cellImage(gray, rows[i][c], false));
  }
  if (headAt >= 0) {
    const kinds = out[headAt].map((x) => colOf(x.text));
    const std = STANDARD[size];
    const named = kinds.indexOf('name') >= 0 && kinds.some((k) => k === 'id' || k === 'num' || k === 'g');
    const like = std ? kinds.filter((k, i) => k !== 'x' && k === std[i]).length : 0;
    const against = std ? kinds.filter((k, i) => k !== 'x' && k !== std[i]).length : 0;
    if (std && against <= like) cols = std;
    else if (named) cols = kinds;
    // 제목 없이 이어지는 쪽
    if (prev && prev.length === size && !kinds.some((k) => k !== 'x')) cols = prev;
    if (cols && kinds.some((k) => k !== 'x')) out[headAt] = cols.map((k, c) => ({ c, text: LABEL[k] }));
    else if (cols) out[headAt].forEach((x) => (x.text = ''));
  }
  if (!cols) return { rows: out };
  const use = cols;
  await ocr.kor.setParameters({ tessedit_pageseg_mode: PSM.SINGLE_LINE });
  const jobs: { r: number; c: number }[] = [];
  rows.forEach((r, i) => r.length === size && (i !== headAt || !out[i].some((x) => x.text)) && use.forEach((k, c) => k !== 'x' && jobs.push({ r: i, c })));
  let done = 0;
  const lane = async (list: { r: number; c: number }[], w: OcrWorker): Promise<void> => {
    for (const j of list) {
      out[j.r][j.c].text = await read(w, cellImage(gray, rows[j.r][j.c], use[j.c] === 'h'));
      onPart(++done / jobs.length);
    }
  };
  await Promise.all([lane(jobs.filter((j) => use[j.c] === 'name'), ocr.kor), lane(jobs.filter((j) => use[j.c] !== 'name'), ocr.num)]);
  return { rows: out, cols };
}

// ---------------------------------------------------------------- 글자가 든 PDF

interface IChar {
  x: number;
  y: number;
  s: string;
  /** 글자 높이 */
  h: number;
}

/** 글자들을 칸에 넣는다. 같은 줄은 왼쪽부터, 사이가 벌어지면 빈칸 */
function joinChars(list: IChar[]): string {
  const lines: IChar[][] = [];
  list
    .slice()
    .sort((a, b) => a.y - b.y)
    .forEach((c) => {
      const l = lines[lines.length - 1];
      if (l && Math.abs(l[0].y - c.y) < c.h * 0.6) l.push(c);
      else lines.push([c]);
    });
  return lines
    .map((l) => {
      l.sort((a, b) => a.x - b.x);
      return l.map((c, i) => (i && c.x - l[i - 1].x > c.h * 1.5 ? ' ' : '') + c.s).join('');
    })
    .join('\n')
    .replace(/ +/g, ' ')
    .trim();
}

function textRows(rows: ICellBox[][], chars: IChar[]): ICertRow[] {
  return rows.map((r) => r.map((b, c) => ({ c, text: joinChars(chars.filter((k) => k.x >= b.x && k.x < b.x + b.w && k.y >= b.y && k.y < b.y + b.h)) })));
}

const preview = (c: HTMLCanvasElement): string => {
  const w = 1100;
  const [out, x] = canvasOf(w, Math.round((c.height * w) / c.width));
  x.imageSmoothingQuality = 'high';
  x.drawImage(c, 0, 0, out.width, out.height);
  return out.toDataURL('image/jpeg', 0.8);
};

const NO_TABLE = '확인서에서 표를 찾지 못했습니다. 흐리거나 기울어지지 않게 다시 스캔해 올리거나 직접 적어 주세요.';

/** 그린 쪽들을 읽는다. chars가 있는 쪽은 그 글자를, 없는 쪽은 그림에서 */
async function readPages(pages: { canvas: HTMLCanvasElement; chars?: IChar[] }[], onStatus: (s: string) => void): Promise<ICertFile> {
  const out: ICertPage[] = [];
  let ocr: IOcr | undefined;
  let cols: Col[] | undefined;
  const noTable: number[] = [];
  try {
    for (let i = 0; i < pages.length; i++) {
      const p = pages[i];
      const of = pages.length > 1 ? ` (${i + 1}/${pages.length}쪽)` : '';
      onStatus(`확인서의 표를 찾는 중...${of}`);
      const g = await gridOf(p.canvas);
      const image = preview(g.canvas);
      if (g.score < 2) {
        out.push({ rows: [], image });
        noTable.push(i + 1);
        continue;
      }
      if (p.chars) {
        out.push({ rows: textRows(g.rows, p.chars), image });
        continue;
      }
      if (!ocr) {
        onStatus('글자 읽는 도구를 준비하는 중(처음에는 조금 걸립니다)...');
        ocr = await startOcr();
      }
      const r = await ocrRows(ocr, g.gray, g.rows, cols, (k) => onStatus(`글자를 읽는 중... ${Math.round(k * 100)}%${of}`));
      cols = r.cols || cols;
      out.push({ rows: r.rows, image });
    }
  } finally {
    if (ocr) await ocr.end().catch(() => undefined);
  }
  if (noTable.length === pages.length) throw new CertReadError(NO_TABLE);
  return { pages: out, ocr: pages.some((p) => !p.chars), noTable };
}

/** 스캔 PDF면 그 그림의 원래 폭. 원래 크기 그대로 그려야 글자가 뭉개지지 않는다 */
async function imageWidth(page: pdfjs.PDFPageProxy): Promise<number> {
  const ops = await page.getOperatorList();
  let w = 0;
  ops.fnArray.forEach((fn, i) => {
    if (fn === pdfjs.OPS.paintImageXObject) w = Math.max(w, Number(ops.argsArray[i][1]) || 0);
  });
  return w;
}
const scanWidth = async (page: pdfjs.PDFPageProxy): Promise<number | undefined> => {
  const w = await imageWidth(page);
  return w >= 1200 && w <= 3600 ? w : undefined;
};

type IDrawn = { canvas: HTMLCanvasElement; chars?: IChar[] };
async function readPdf(data: ArrayBuffer, onStatus: (s: string) => void, use: (pages: IDrawn[], onStatus: (s: string) => void) => Promise<ICertFile> = readPages, whole: boolean = false): Promise<ICertFile> {
  pdfjs.GlobalWorkerOptions.workerSrc = new URL(pdfWorkerUrl, document.baseURI).href;
  const dir = vendor(__PDF_DIR__);
  const task = pdfjs.getDocument({ data: new Uint8Array(data), cMapUrl: `${dir}/cmaps/`, cMapPacked: true, standardFontDataUrl: `${dir}/standard_fonts/`, wasmUrl: `${dir}/wasm/` });
  let doc;
  try {
    doc = await task.promise;
  } catch (e) {
    throw new CertReadError((e as Error).name === 'PasswordException' ? 'PDF에 암호가 걸려 있습니다. 암호를 풀어 다시 올려 주세요.' : 'PDF 파일을 열지 못했습니다. 파일이 깨지지 않았는지 확인해 주세요.');
  }
  try {
    // 자료는 뒤쪽이 말없이 빠지면 안 되므로, 많으면 나눠 올리게 한다
    if (whole && doc.numPages > MAX_PAGES) throw new CertReadError(`PDF가 ${doc.numPages}쪽입니다. ${MAX_PAGES}쪽까지 읽을 수 있으니 나눠 올려 주세요.`);
    const pages: IDrawn[] = [];
    for (let n = 1; n <= Math.min(doc.numPages, MAX_PAGES); n++) {
      onStatus(`PDF를 여는 중... ${n}/${Math.min(doc.numPages, MAX_PAGES)}쪽`);
      const page = await doc.getPage(n);
      const items = (await page.getTextContent()).items;
      const count = items.reduce((n, it) => n + ('str' in it ? it.str.replace(/\s/g, '').length : 0), 0);
      // 시수표의 마지막 쪽은 한두 줄만 있기도 하다. 스캔한 그림이 없으면 글자가 적어도 글자로 읽는다
      const hasText = count >= 30 || (whole && count > 0 && (await imageWidth(page)) < 400);
      const width = (!hasText && (await scanWidth(page))) || WIDTH;
      const viewport = page.getViewport({ scale: width / page.getViewport({ scale: 1 }).width });
      const [canvas, ctx] = canvasOf(Math.round(viewport.width), Math.round(viewport.height));
      await page.render({ canvas, canvasContext: ctx, viewport }).promise;
      const chars: IChar[] = [];
      items.forEach((it) => {
        if (!('str' in it) || !it.str) return;
        const t = pdfjs.Util.transform(viewport.transform, it.transform);
        const h = Math.hypot(t[2], t[3]) || 20;
        const list = Array.from(it.str as string);
        const step = (it.width * viewport.scale) / list.length;
        list.forEach((s, i) => s.trim() ? chars.push({ x: t[4] + step * (i + 0.5), y: t[5] - h * 0.35, s, h }) : chars.push({ x: t[4] + step * (i + 0.5), y: t[5] - h * 0.35, s: ' ', h }));
      });
      pages.push({ canvas, ...(hasText ? { chars } : {}) });
    }
    return { ...(await use(pages, onStatus)), total: doc.numPages };
  } finally {
    await task.destroy().catch(() => undefined);
  }
}

async function readImage(file: Blob, onStatus: (s: string) => void, use: (pages: IDrawn[], onStatus: (s: string) => void) => Promise<ICertFile> = readPages): Promise<ICertFile> {
  let bmp: ImageBitmap;
  try {
    bmp = await createImageBitmap(file, { imageOrientation: 'from-image' });
  } catch {
    throw new CertReadError('사진을 열지 못했습니다. jpg나 png로 저장해 다시 올려 주세요.');
  }
  const [canvas, x] = canvasOf(WIDTH, Math.round((bmp.height * WIDTH) / bmp.width));
  x.imageSmoothingQuality = 'high';
  x.drawImage(bmp, 0, 0, canvas.width, canvas.height);
  return use([{ canvas }], onStatus);
}

// ---------------------------------------------------------------- 확인서가 아닌 자료(시수표 등)

/** 그림에서 읽은 낱말들을 글자 자리로 */
async function ocrChars(ocr: IOcr, canvas: HTMLCanvasElement): Promise<IChar[]> {
  const { data } = await ocr.kor.recognize(canvas, {}, { blocks: true, text: false });
  const out: IChar[] = [];
  (data.blocks || []).forEach((b) =>
    b.paragraphs.forEach((p) =>
      p.lines.forEach((l) =>
        l.words.forEach((w) => {
          if (w.confidence < 30) return;
          const list = Array.from(w.text);
          const step = (w.bbox.x1 - w.bbox.x0) / list.length;
          list.forEach((s, i) => out.push({ x: w.bbox.x0 + step * (i + 0.5), y: (l.bbox.y0 + l.bbox.y1) / 2, s, h: Math.max(12, w.bbox.y1 - w.bbox.y0) }));
        })
      )
    )
  );
  return out;
}
/** 표 밖의 글: 같은 줄에서 많이 벌어진 곳을 칸으로 나눈다 */
function looseRows(chars: IChar[]): { y: number; row: ICertRow }[] {
  const lines: IChar[][] = [];
  chars.slice().sort((a, b) => a.y - b.y).forEach((c) => {
    const l = lines[lines.length - 1];
    if (l && Math.abs(l[0].y - c.y) < c.h * 0.6) l.push(c);
    else lines.push([c]);
  });
  return lines.map((l) => {
    l.sort((a, b) => a.x - b.x);
    const cells: string[] = [''];
    l.forEach((c, i) => {
      const gap = i ? c.x - l[i - 1].x : 0;
      if (gap > c.h * 2.5) cells.push('');
      cells[cells.length - 1] += (gap > c.h * 1.3 ? ' ' : '') + c.s;
    });
    return { y: l[0].y, row: cells.map((text, c) => ({ c, text: text.replace(/ +/g, ' ').trim() })).filter((x) => !!x.text) };
  });
}
/** 글자 둘레만 남긴다(넓은 칸에 숫자 하나만 있으면 빈칸으로 읽히곤 한다) */
function tight(c: HTMLCanvasElement): HTMLCanvasElement {
  const d = c.getContext('2d')!.getImageData(0, 0, c.width, c.height).data;
  let [x0, y0, x1, y1] = [c.width, c.height, 0, 0];
  for (let y = 0; y < c.height; y++)
    for (let x = 0; x < c.width; x++)
      if (d[(y * c.width + x) * 4] < 110) {
        x0 = Math.min(x0, x);
        x1 = Math.max(x1, x);
        y0 = Math.min(y0, y);
        y1 = Math.max(y1, y);
      }
  if (x1 <= x0 || y1 <= y0) return c;
  const m = 24;
  const [out, o] = canvasOf(x1 - x0 + m * 2, y1 - y0 + m * 2);
  o.drawImage(c, x0, y0, x1 - x0 + 1, y1 - y0 + 1, m, m, x1 - x0 + 1, y1 - y0 + 1);
  return out;
}
/** 그림에서 표의 칸을 하나씩 읽는다. 숫자만 든 세로줄은 숫자 읽기로(훨씬 덜 틀린다) */
async function ocrTable(ocr: IOcr, gray: IGrayImage, table: ICellBox[][], colAt: (x: number) => number, onPart: (r: number) => void): Promise<string[][]> {
  const out = table.map((r) => r.map(() => ''));
  const cells: { r: number; k: number; c: number; img: HTMLCanvasElement }[] = [];
  /** 여러 줄에 걸친 칸은 한 번만 읽는다 */
  const where = new Map<ICellBox, [number, number]>();
  const read = async (w: OcrWorker, img: HTMLCanvasElement): Promise<string> => (await w.recognize(img)).data.text.replace(/\s+/g, ' ').trim();
  await ocr.kor.setParameters({ tessedit_pageseg_mode: PSM.SINGLE_BLOCK });
  for (let r = 0; r < table.length; r++) {
    await new Promise((x) => setTimeout(x));
    for (let k = 0; k < table[r].length; k++) {
      if (where.has(table[r][k])) continue;
      where.set(table[r][k], [r, k]);
      const img = cellImage(gray, table[r][k], true);
      if (!img) continue;
      if (r < 2) out[r][k] = await read(ocr.kor, img);
      else cells.push({ r, k, c: colAt(table[r][k].x), img });
    }
  }
  const digit: { [c: number]: boolean } = {};
  for (const c of cells.map((x) => x.c).filter((x, i, l) => l.indexOf(x) === i)) {
    const some = cells.filter((x) => x.c === c).slice(0, 4);
    let word = 0;
    for (const x of some) if (/[가-힣]{2}|[가-힣].*[가-힣]/.test(await read(ocr.kor, x.img))) word++;
    digit[c] = word * 2 < some.length;
  }
  let done = 0;
  const lane = async (list: typeof cells, w: OcrWorker): Promise<void> => {
    for (const x of list) {
      out[x.r][x.k] = await read(w, x.img);
      onPart(++done / cells.length);
    }
  };
  await Promise.all([lane(cells.filter((x) => !digit[x.c]), ocr.kor), lane(cells.filter((x) => digit[x.c]), ocr.num)]);
  // 글자가 있는데 비어 나온 칸은 한 글자로 보고 한 번 더. 그래도 모르면 '?'로 남겨 빈칸과 가린다
  const blank = cells.filter((x) => !out[x.r][x.k]);
  if (blank.length) {
    await ocr.num.setParameters({ tessedit_pageseg_mode: PSM.SINGLE_CHAR });
    for (const x of blank) out[x.r][x.k] = (digit[x.c] && (await read(ocr.num, tight(x.img)))) || '?';
    await ocr.num.setParameters({ tessedit_pageseg_mode: PSM.SINGLE_LINE });
  }
  table.forEach((row, r) =>
    row.forEach((b, k) => {
      const [p, q] = where.get(b)!;
      out[r][k] = out[p][q];
    })
  );
  return out;
}
/** 표를 지운 그림(표 밖의 글만 읽으려고) */
function withoutTable(c: HTMLCanvasElement, table: ICellBox[][]): HTMLCanvasElement {
  const [out, x] = canvasOf(c.width, c.height);
  x.drawImage(c, 0, 0);
  x.fillStyle = '#fff';
  const m = Math.round(c.width * 0.004);
  table.forEach((r) => r.forEach((b) => x.fillRect(b.x - m, b.y - m, b.w + m * 2, b.h + m * 2)));
  return out;
}
/**
 * 칸들을 표의 줄로. 여러 줄을 합친 칸(이름, 교과)은 가운데 높이로 묶으면 엉뚱한 줄에 가므로,
 * 보통 높이의 칸으로 줄을 세운 뒤 합친 칸을 그 칸이 걸친 모든 줄에 넣는다(엑셀에서 읽을 때와 같은 모양)
 */
function tableRows(found: ICellBox[][], width: number): ICellBox[][] {
  const all = found.reduce((a: ICellBox[], r) => a.concat(r), []);
  // 훨씬 낮은 칸이 그 높이 안에 둘 이상 들어가면 합친 칸
  const tall = all.filter((b) => all.filter((x) => x !== b && x.h < b.h * 0.7 && x.y >= b.y - 6 && x.y + x.h <= b.y + b.h + 6).length > 1);
  const rows = cellRows(all.filter((b) => tall.indexOf(b) < 0), width);
  tall.forEach((b) =>
    rows.forEach((r) => {
      const own = r.find((x) => tall.indexOf(x) < 0)!;
      const cy = own.y + own.h / 2;
      if (cy > b.y && cy < b.y + b.h && !r.some((x) => x.x < b.x + b.w * 0.7 && x.x + x.w > b.x + b.w * 0.3)) r.push(b);
    })
  );
  return rows.map((r) => r.sort((a, b) => a.x - b.x));
}
/** 표는 칸대로, 나머지 글은 줄대로 */
async function plainPages(pages: IDrawn[], onStatus: (s: string) => void): Promise<ICertFile> {
  const out: ICertPage[] = [];
  let ocr: IOcr | undefined;
  try {
    for (let i = 0; i < pages.length; i++) {
      const p = pages[i];
      const of = pages.length > 1 ? ` (${i + 1}/${pages.length}쪽)` : '';
      onStatus(`표를 찾는 중...${of}`);
      const g = await gridOf(p.canvas);
      const found = tableRows(g.rows, g.gray.w).filter((r) => r.length > 1);
      const table = found.length < 2 ? [] : found;
      // 칸 번호는 줄마다가 아니라 표 전체에서 같은 세로줄로 매긴다(합친 칸이 있어도 머리글과 어긋나지 않게)
      const edges = table.reduce((a: number[], r) => a.concat(r.map((b) => b.x)), []).sort((a, b) => a - b).filter((x, k, l) => !k || x - l[k - 1] > g.gray.w * 0.006);
      const colAt = (x: number): number => Math.max(0, edges.filter((e) => e <= x + g.gray.w * 0.004).length - 1);
      let text: string[][];
      let loose: { y: number; row: ICertRow }[];
      if (p.chars) {
        const inside = (c: IChar, b: ICellBox): boolean => c.x >= b.x && c.x < b.x + b.w && c.y >= b.y && c.y < b.y + b.h;
        text = table.map((r) => r.map((b) => joinChars(p.chars!.filter((c) => inside(c, b)))));
        loose = looseRows(p.chars.filter((c) => !table.some((r) => r.some((b) => inside(c, b)))));
      } else {
        if (!ocr) {
          onStatus('글자 읽는 도구를 준비하는 중(처음에는 조금 걸립니다)...');
          ocr = await startOcr();
        }
        onStatus(`그림에서 글자를 읽는 중...${of}`);
        text = table.length ? await ocrTable(ocr, g.gray, table, colAt, (k) => onStatus(`그림에서 글자를 읽는 중... ${Math.round(k * 100)}%${of}`)) : [];
        await ocr.kor.setParameters({ tessedit_pageseg_mode: PSM.SINGLE_COLUMN });
        loose = looseRows(await ocrChars(ocr, table.length ? withoutTable(g.canvas, table) : g.canvas));
      }
      // 살짝 기운 스캔에서 옆 칸을 덮지 않게 바로 다음 칸 앞까지만.
      // 옆으로 합친 머리글(1학년, 2학년)은 걸친 칸마다 되풀이한다(엑셀에서 읽을 때와 같은 모양). 숫자는 되풀이하지 않는다
      const spread = (b: ICellBox, t: string, next?: ICellBox): ICertRow => {
        const from = colAt(b.x);
        const to = /[가-힣]/.test(t) ? Math.max(from, Math.min(colAt(b.x + b.w - g.gray.w * 0.012), next ? colAt(next.x) - 1 : 99)) : from;
        return Array.from({ length: to - from + 1 }, (_, j) => ({ c: from + j, text: t }));
      };
      const rows = table.map((r, k) => ({ y: Math.max(...r.map((b) => b.y)), row: r.reduce((a: ICertRow, b, j) => a.concat(spread(b, text[k][j], r[j + 1])), []) }));
      out.push({ rows: rows.concat(loose).sort((a, b) => a.y - b.y).map((x) => x.row) });
    }
  } finally {
    if (ocr) await ocr.end().catch(() => undefined);
  }
  return { pages: out, ocr: pages.some((p) => !p.chars) };
}
const readPlain = async (file: File, pdf: boolean, onStatus: (s: string) => void): Promise<ICertFile> => (pdf ? readPdf(await file.arrayBuffer(), onStatus, plainPages, true) : readImage(file, onStatus, plainPages));

// ---------------------------------------------------------------- hwp

let hwpReady: Promise<typeof import('@rhwp/core')> | undefined;
async function hwpToHwpx(data: ArrayBuffer): Promise<ArrayBuffer> {
  if (!hwpReady) {
    hwpReady = (async () => {
      const m = await import('@rhwp/core');
      // 쪽 나눔 계산에 쓰는 글자 폭(글자를 꺼내는 데에는 영향이 없음)
      const [, x] = canvasOf(4, 4);
      (globalThis as unknown as { measureTextWidth: (font: string, text: string) => number }).measureTextWidth = (font, text) => {
        x.font = font;
        return x.measureText(text).width;
      };
      await m.default({ module_or_path: new URL(rhwpWasmUrl, document.baseURI).href });
      return m;
    })();
    hwpReady.catch(() => (hwpReady = undefined));
  }
  const { HwpDocument } = await hwpReady;
  const doc = new HwpDocument(new Uint8Array(data));
  try {
    const b = doc.exportHwpx();
    return b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) as ArrayBuffer;
  } finally {
    doc.free();
  }
}

export const readers: ICertReaders = { hwpToHwpx, readPdf: (data, on) => readPdf(data, on), readImage: (file, on) => readImage(file, on), readPlain };
