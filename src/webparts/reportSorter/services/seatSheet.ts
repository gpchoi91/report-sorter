/**
 * 자리표 한 장(A4 가로) 그리기: 인쇄와 PDF가 같은 그림을 쓴다.
 * 브라우저가 화면 글꼴로 그린 그림을 PDF 한 쪽에 넣으므로 한글·사진이 화면 그대로 나오고, PDF 만드는 부품이나 서버가 필요 없다.
 */
import { ISeatPlan, cellOf, dateText, isAisle, isSeat, seatLabel, shownCols, shownRows } from './seating';

/** A4 가로(mm) */
export const PAPER = { w: 297, h: 210 };
/** 1mm를 몇 점으로 그릴지(10 = 약 254dpi) */
export const DOT = 10;
const MARGIN = 10;
const HEAD = 13;
const BOARD = 9;
const GAP = 2;
const AISLE = 0.28;

export interface IBox {
  x: number;
  y: number;
  w: number;
  h: number;
}
export interface ISeatBox extends IBox {
  cell: string;
}

/** 자리마다 종이 위의 자리(mm). 통로는 좁게, 비운 자리는 칸만 비워 둔다 */
export function sheetLayout(p: ISeatPlan): { board: IBox; seats: ISeatBox[] } {
  const flip = p.view.flip;
  const rows = shownRows(p, flip);
  const cols = shownCols(p, flip);
  const rw = rows.map((r): number => (p.offRows.indexOf(r) >= 0 ? AISLE : 1));
  const cw = cols.map((c): number => (p.offCols.indexOf(c) >= 0 ? AISLE : 1));
  const sum = (l: number[]): number => l.reduce((a, b) => a + b, 0);
  const areaW = PAPER.w - MARGIN * 2;
  const areaH = PAPER.h - MARGIN * 2 - HEAD - BOARD - 4;
  const w = Math.min(areaW / sum(cw), 44);
  const h = Math.min(areaH / sum(rw), p.view.photo === 'none' ? 22 : 38);
  const usedW = w * sum(cw);
  const usedH = h * sum(rw);
  const x0 = MARGIN + (areaW - usedW) / 2;
  const top = MARGIN + HEAD;
  const bw = Math.min(110, areaW * 0.42);
  // 칠판은 자리 바로 앞(교탁에서 본 모습이면 맨 아래)
  const y0 = top + (flip ? 0 : BOARD + 4);
  const board = { x: (PAPER.w - bw) / 2, y: flip ? y0 + usedH + 4 : top, w: bw, h: BOARD };
  const seats: ISeatBox[] = [];
  let y = y0;
  rows.forEach((r, i) => {
    let x = x0;
    cols.forEach((c, j) => {
      if (!isAisle(p, r, c)) seats.push({ cell: cellOf(r, c), x: x + GAP / 2, y: y + GAP / 2, w: w * cw[j] - GAP, h: h * rw[i] - GAP });
      x += w * cw[j];
    });
    y += h * rw[i];
  });
  return { board, seats: seats.filter((s) => isSeat(p, Number(s.cell.split('-')[0]), Number(s.cell.split('-')[1]))) };
}

const FONT = "'Pretendard', 'Malgun Gothic', 'Apple SD Gothic Neo', 'Noto Sans KR', sans-serif";

function roundBox(g: CanvasRenderingContext2D, b: IBox, r: number): void {
  const x = b.x * DOT;
  const y = b.y * DOT;
  const w = b.w * DOT;
  const h = b.h * DOT;
  const k = Math.min(r * DOT, w / 2, h / 2);
  g.beginPath();
  g.moveTo(x + k, y);
  g.arcTo(x + w, y, x + w, y + h, k);
  g.arcTo(x + w, y + h, x, y + h, k);
  g.arcTo(x, y + h, x, y, k);
  g.arcTo(x, y, x + w, y, k);
  g.closePath();
}

/** 글을 칸 폭에 맞춰 쓴다(긴 이름은 글자를 줄이고, 그래도 넘으면 끝을 줄임표로) */
function fitText(g: CanvasRenderingContext2D, text: string, x: number, y: number, maxW: number, size: number, bold: boolean): void {
  const set = (s: number): void => {
    g.font = `${bold ? '700 ' : ''}${Math.round(s * DOT)}px ${FONT}`;
  };
  let s = size;
  set(s);
  while (s > size * 0.55 && g.measureText(text).width > maxW * DOT) set((s -= size * 0.05));
  let t = text;
  while (t.length > 1 && g.measureText(t).width > maxW * DOT) t = `${t.replace(/…$/, '').slice(0, -1)}…`;
  g.fillText(t, x * DOT, y * DOT);
}

/** 그림(가로세로 비율대로, 상자 가운데) */
export function fitImage(iw: number, ih: number, b: IBox): IBox {
  const k = Math.min(b.w / iw, b.h / ih);
  const w = iw * k;
  const h = ih * k;
  return { x: b.x + (b.w - w) / 2, y: b.y + (b.h - h) / 2, w, h };
}

/** 자리표를 그린다. photos: 학번 → 사진 그림(없는 학생은 이름만) */
export function drawSheet(p: ISeatPlan, photos: { [id: string]: CanvasImageSource & { width: number; height: number } }): HTMLCanvasElement {
  const cv = document.createElement('canvas');
  cv.width = PAPER.w * DOT;
  cv.height = PAPER.h * DOT;
  const g = cv.getContext('2d');
  if (!g) throw new Error('이 브라우저에서는 자리표 그림을 만들 수 없습니다. 다른 브라우저로 열어 주세요.');
  g.fillStyle = '#ffffff';
  g.fillRect(0, 0, cv.width, cv.height);
  g.textBaseline = 'middle';
  g.fillStyle = '#1f2430';
  g.textAlign = 'left';
  fitText(g, p.title || `${p.grade}학년 ${p.cls}반 자리표`, MARGIN, MARGIN + 4, 175, 7, true);
  g.textAlign = 'right';
  g.fillStyle = '#5a6275';
  fitText(g, [dateText(p.date), p.view.flip ? '교탁에서 본 모습' : ''].filter(Boolean).join(' · '), PAPER.w - MARGIN, MARGIN + 4.5, 95, 4, false);
  const { board, seats } = sheetLayout(p);
  g.textAlign = 'center';
  g.fillStyle = '#2f5d50';
  roundBox(g, board, 1.5);
  g.fill();
  g.fillStyle = '#ffffff';
  fitText(g, '칠판', board.x + board.w / 2, board.y + board.h / 2 + 0.2, board.w, 4.5, true);
  seats.forEach((b) => {
    const s = p.seats[b.cell];
    g.lineWidth = 0.35 * DOT;
    g.strokeStyle = s ? '#8a90a6' : '#c3c8d8';
    g.setLineDash(s ? [] : [1.2 * DOT, 1.2 * DOT]);
    roundBox(g, b, 2);
    g.stroke();
    g.setLineDash([]);
    if (!s) return;
    const lb = seatLabel(s, p.view.name);
    const main = Math.min(6, b.h * (p.view.photo === 'none' ? 0.34 : 0.17), b.w * 0.24);
    const sub = lb.sub ? main * 0.78 : 0;
    const textH = main * 1.3 + (sub ? sub * 1.25 : 0);
    const mid = b.x + b.w / 2;
    let ty = b.y + (b.h - textH) / 2;
    if (p.view.photo !== 'none') {
      const pic = photos[s.id];
      const room = { x: b.x + 1, y: b.y + 1, w: b.w - 2, h: b.h - 2 - textH - 0.6 };
      const hh = p.view.photo === 'small' ? room.h * 0.7 : room.h;
      ty = b.y + b.h - 1 - textH;
      if (pic && hh > 2) {
        const f = fitImage(pic.width, pic.height, { ...room, y: room.y + (room.h - hh) / 2, h: hh });
        g.drawImage(pic, f.x * DOT, f.y * DOT, f.w * DOT, f.h * DOT);
      }
    }
    g.fillStyle = '#1f2430';
    fitText(g, lb.main, mid, ty + main * 0.65, b.w - 2, main, true);
    if (lb.sub) {
      g.fillStyle = '#5a6275';
      fitText(g, lb.sub, mid, ty + main * 1.3 + sub * 0.6, b.w - 2, sub, false);
    }
  });
  return cv;
}

export const canvasJpeg = (cv: HTMLCanvasElement): Promise<Blob> =>
  new Promise((resolve, reject) => cv.toBlob((b) => (b ? resolve(b) : reject(new Error('자리표 그림을 만들지 못했습니다. 다시 눌러 주세요.'))), 'image/jpeg', 0.92));

const ascii = (s: string): Uint8Array => Uint8Array.from(s, (c) => c.charCodeAt(0) & 255);
/** PDF 안의 한글 제목(UTF-16BE 16진수) */
const pdfText = (s: string): string => {
  let h = 'FEFF';
  for (let i = 0; i < s.length; i++) h += s.charCodeAt(i).toString(16).toUpperCase().padStart(4, '0');
  return `<${h}>`;
};

/** JPEG 한 장을 A4 가로 한 쪽 PDF로 */
export function jpegPdf(jpeg: Uint8Array, w: number, h: number, title: string): Uint8Array {
  const PW = 841.89;
  const PH = 595.28;
  const draw = `q ${PW} 0 0 ${PH} 0 0 cm /Im0 Do Q`;
  const objs: Uint8Array[][] = [
    [ascii('<< /Type /Catalog /Pages 2 0 R >>')],
    [ascii('<< /Type /Pages /Kids [3 0 R] /Count 1 >>')],
    [ascii(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${PW} ${PH}] /Resources << /XObject << /Im0 4 0 R >> >> /Contents 5 0 R >>`)],
    [ascii(`<< /Type /XObject /Subtype /Image /Width ${w} /Height ${h} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ${jpeg.length} >>\nstream\n`), jpeg, ascii('\nendstream')],
    [ascii(`<< /Length ${draw.length} >>\nstream\n${draw}\nendstream`)],
    [ascii(`<< /Title ${pdfText(title)} >>`)]
  ];
  const parts: Uint8Array[] = [ascii('%PDF-1.4\n%\xE2\xE3\xCF\xD3\n')];
  let at = parts[0].length;
  const push = (u: Uint8Array): void => {
    parts.push(u);
    at += u.length;
  };
  const offs: number[] = [];
  objs.forEach((o, i) => {
    offs.push(at);
    push(ascii(`${i + 1} 0 obj\n`));
    o.forEach(push);
    push(ascii('\nendobj\n'));
  });
  const xref = at;
  push(ascii(`xref\n0 ${objs.length + 1}\n0000000000 65535 f \n${offs.map((n) => `${String(n).padStart(10, '0')} 00000 n \n`).join('')}`));
  push(ascii(`trailer\n<< /Size ${objs.length + 1} /Root 1 0 R /Info 6 0 R >>\nstartxref\n${xref}\n%%EOF\n`));
  const out = new Uint8Array(at);
  let n = 0;
  parts.forEach((u) => {
    out.set(u, n);
    n += u.length;
  });
  return out;
}

/** 그림 한 장 인쇄(보이지 않는 틀에 넣어 브라우저 인쇄 창을 띄움) */
export function printImage(img: Blob, title: string): Promise<void> {
  return new Promise((resolve, reject) => {
    const url = URL.createObjectURL(img);
    const f = document.createElement('iframe');
    f.setAttribute('aria-hidden', 'true');
    f.style.cssText = 'position:fixed;right:0;bottom:0;width:0;height:0;border:0';
    const drop = (): void => {
      f.remove();
      URL.revokeObjectURL(url);
    };
    const fail = (): void => {
      drop();
      reject(new Error("인쇄 창을 열지 못했습니다. 'PDF로 받기'로 받아 인쇄해 주세요."));
    };
    document.body.appendChild(f);
    const w = f.contentWindow;
    const d = f.contentDocument;
    if (!w || !d) return fail();
    d.title = title;
    const st = d.createElement('style');
    st.textContent = '@page{size:A4 landscape;margin:0}html,body{margin:0;padding:0}img{display:block;width:100vw;height:auto;max-height:100vh;object-fit:contain}';
    d.head.appendChild(st);
    const im = d.createElement('img');
    im.onerror = fail;
    im.onload = () => {
      // 인쇄 창을 닫은 뒤 치운다(닫힘을 알려 주지 않는 브라우저는 5분 뒤)
      w.onafterprint = () => setTimeout(drop, 500);
      setTimeout(drop, 300000);
      try {
        w.focus();
        w.print();
        resolve();
      } catch {
        fail();
      }
    };
    im.src = url;
    d.body.appendChild(im);
    return undefined;
  });
}
