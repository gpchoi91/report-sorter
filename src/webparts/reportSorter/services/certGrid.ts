/**
 * 확인서 그림(스캔·사진·PDF를 그린 것)에서 표의 칸을 찾는 순수 함수.
 * 가로줄·세로줄을 찾아 그 줄로 둘러싸인 빈 곳을 칸으로 본다. 글자는 읽지 않는다(읽는 것은 web/certReaders.ts).
 */
export interface ICellBox {
  x: number;
  y: number;
  w: number;
  h: number;
}

export interface IGrayImage {
  data: Uint8Array | Uint8ClampedArray;
  w: number;
  h: number;
}

/** 어두운 점(1). mode 'fixed' = 스캔(정해진 밝기), 'local' = 사진(그늘이 있어 둘레 밝기와 견줌) */
export function darkMap(g: IGrayImage, mode: 'fixed' | 'local' = 'fixed'): Uint8Array {
  const { w, h, data } = g;
  const out = new Uint8Array(w * h);
  if (mode === 'fixed') {
    for (let i = 0; i < out.length; i++) out[i] = data[i] < 150 ? 1 : 0;
    return out;
  }
  // 둘레 평균(적분 그림)
  const r = Math.max(8, Math.round(w / 80));
  const sum = new Float64Array((w + 1) * (h + 1));
  for (let y = 0; y < h; y++) {
    let row = 0;
    for (let x = 0; x < w; x++) {
      row += data[y * w + x];
      sum[(y + 1) * (w + 1) + x + 1] = sum[y * (w + 1) + x + 1] + row;
    }
  }
  for (let y = 0; y < h; y++) {
    const y0 = Math.max(0, y - r);
    const y1 = Math.min(h, y + r + 1);
    for (let x = 0; x < w; x++) {
      const x0 = Math.max(0, x - r);
      const x1 = Math.min(w, x + r + 1);
      const s = sum[y1 * (w + 1) + x1] - sum[y0 * (w + 1) + x1] - sum[y1 * (w + 1) + x0] + sum[y0 * (w + 1) + x0];
      out[y * w + x] = data[y * w + x] < s / ((y1 - y0) * (x1 - x0)) - 14 ? 1 : 0;
    }
  }
  return out;
}

/**
 * 그늘진 사진 펴기: 칸칸이 바탕 밝기를 재어 종이가 고르게 희도록 나눈다. 바탕이 이미 고르게 희면 그대로 돌려준다
 */
export function flatten(g: IGrayImage): IGrayImage {
  const { w, h, data } = g;
  const step = Math.max(16, Math.round(w / 40));
  const nx = Math.ceil(w / step) + 1;
  const ny = Math.ceil(h / step) + 1;
  const bg = new Float32Array(nx * ny);
  for (let by = 0; by < ny; by++)
    for (let bx = 0; bx < nx; bx++) {
      // 격자점 둘레 한 칸 안의 밝기 가운데 위쪽 15% 자리
      const hist = new Uint32Array(256);
      let n = 0;
      for (let y = Math.max(0, by * step - step); y < Math.min(h, by * step + step); y += 3)
        for (let x = Math.max(0, bx * step - step); x < Math.min(w, bx * step + step); x += 3) {
          hist[data[y * w + x]]++;
          n++;
        }
      let left = n * 0.15;
      let v = 255;
      while (v > 0 && (left -= hist[v]) > 0) v--;
      bg[by * nx + bx] = n ? Math.max(40, v) : 255;
    }
  const sorted = Array.from(bg).sort((a, b) => a - b);
  if (sorted[Math.floor(sorted.length * 0.12)] >= 225) return g;
  const out = new Uint8Array(w * h);
  for (let y = 0; y < h; y++) {
    const fy = y / step;
    const y0 = Math.floor(fy);
    const ty = fy - y0;
    for (let x = 0; x < w; x++) {
      const fx = x / step;
      const x0 = Math.floor(fx);
      const tx = fx - x0;
      const i = y0 * nx + x0;
      const b = (bg[i] * (1 - tx) + bg[i + 1] * tx) * (1 - ty) + (bg[i + nx] * (1 - tx) + bg[i + nx + 1] * tx) * ty;
      const v = (data[y * w + x] * 250) / b;
      out[y * w + x] = v > 255 ? 255 : v;
    }
  }
  return { data: out, w, h };
}

/** 글줄·표 줄이 기운 각도(도). 줄이 가로로 곧을수록 가로줄마다 어두운 점이 몰리는 것으로 잰다 */
export function skewOf(g: IGrayImage): number {
  const { w, h, data } = g;
  const s = Math.max(1, Math.round(w / 800));
  const px: number[] = [];
  const py: number[] = [];
  for (let y = 0; y < h; y += s)
    for (let x = 0; x < w; x += s) {
      if (data[y * w + x] >= 140) continue;
      px.push(x / s);
      py.push(y / s);
    }
  if (px.length < 200) return 0;
  const H = Math.ceil(h / s);
  const pad = Math.ceil(w / s);
  let best = 0;
  let top = -1;
  for (let k = -20; k <= 20; k++) {
    const t = Math.tan((k * 0.2 * Math.PI) / 180);
    const line = new Uint32Array(H + pad);
    for (let i = 0; i < px.length; i++) line[Math.round(py[i] - px[i] * t + pad / 2)]++;
    let sum = 0;
    for (let i = 0; i < line.length; i++) sum += line[i] * line[i];
    if (sum > top * 1.0001 || (sum >= top && Math.abs(k) < Math.abs(best / 0.2))) {
      top = sum;
      best = k * 0.2;
    }
  }
  return Math.round(best * 10) / 10;
}

/** 표의 줄만 남긴 그림(가로 minX, 세로 minY 넘게 이어진 어두운 점). 한 점씩 굵게 해 끊긴 곳을 잇는다 */
function linesOf(dark: Uint8Array, w: number, h: number, minX: number, minY: number): Uint8Array {
  const line = new Uint8Array(w * h);
  // 조금 기운 줄도 이어지게 위아래(왼오른) 한 점까지 같은 줄로 본다
  const row = (y: number, x: number): number => dark[y * w + x] || (y > 0 && dark[(y - 1) * w + x]) || (y + 1 < h && dark[(y + 1) * w + x]) ? 1 : 0;
  const col = (y: number, x: number): number => dark[y * w + x] || (x > 0 && dark[y * w + x - 1]) || (x + 1 < w && dark[y * w + x + 1]) ? 1 : 0;
  for (let y = 0; y < h; y++) {
    let start = -1;
    for (let x = 0; x <= w; x++) {
      const on = x < w && row(y, x);
      if (on && start < 0) start = x;
      if (!on && start >= 0) {
        if (x - start >= minX) for (let k = start; k < x; k++) line[y * w + k] = 1;
        start = -1;
      }
    }
  }
  for (let x = 0; x < w; x++) {
    let start = -1;
    for (let y = 0; y <= h; y++) {
      const on = y < h && col(y, x);
      if (on && start < 0) start = y;
      if (!on && start >= 0) {
        if (y - start >= minY) for (let k = start; k < y; k++) line[k * w + x] = 1;
        start = -1;
      }
    }
  }
  return line;
}

/** 줄로 둘러싸인 네모 칸들. 너무 작거나(점) 너무 크거나(바깥), 네모가 아닌 곳은 뺀다 */
export function findCells(g: IGrayImage, mode: 'fixed' | 'local' = 'fixed'): ICellBox[] {
  const { w, h } = g;
  const k = w / 2481;
  const line = linesOf(darkMap(g, mode), w, h, Math.max(24, Math.round(120 * k)), Math.max(14, Math.round(45 * k)));
  const seen = new Uint8Array(w * h);
  const stack = new Int32Array(w * h);
  const out: ICellBox[] = [];
  for (let i = 0; i < seen.length; i++) {
    if (seen[i] || line[i]) continue;
    let n = 0;
    let area = 0;
    let x0 = w;
    let x1 = 0;
    let y0 = h;
    let y1 = 0;
    stack[n++] = i;
    seen[i] = 1;
    while (n) {
      const p = stack[--n];
      const x = p % w;
      const y = (p - x) / w;
      area++;
      if (x < x0) x0 = x;
      if (x > x1) x1 = x;
      if (y < y0) y0 = y;
      if (y > y1) y1 = y;
      if (x > 0 && !seen[p - 1] && !line[p - 1]) {
        seen[p - 1] = 1;
        stack[n++] = p - 1;
      }
      if (x < w - 1 && !seen[p + 1] && !line[p + 1]) {
        seen[p + 1] = 1;
        stack[n++] = p + 1;
      }
      if (y > 0 && !seen[p - w] && !line[p - w]) {
        seen[p - w] = 1;
        stack[n++] = p - w;
      }
      if (y < h - 1 && !seen[p + w] && !line[p + w]) {
        seen[p + w] = 1;
        stack[n++] = p + w;
      }
    }
    const bw = x1 - x0 + 1;
    const bh = y1 - y0 + 1;
    if (bw < 30 * k || bh < 26 * k || bw > w * 0.96 || bh > h * 0.25) continue;
    if (area < bw * bh * 0.85) continue;
    out.push({ x: x0, y: y0, w: bw, h: bh });
  }
  return out;
}

/** 가운데 높이가 비슷한 칸끼리 한 줄로(위에서 아래로, 왼쪽에서 오른쪽으로) */
export function cellRows(cells: ICellBox[], width: number): ICellBox[][] {
  const gap = 18 * (width / 2481);
  const rows: { cy: number; list: ICellBox[] }[] = [];
  cells
    .slice()
    .sort((a, b) => a.y + a.h / 2 - (b.y + b.h / 2) || a.x - b.x)
    .forEach((c) => {
      const cy = c.y + c.h / 2;
      const last = rows[rows.length - 1];
      if (last && Math.abs(last.cy - cy) < gap) {
        last.list.push(c);
        last.cy = (last.cy * (last.list.length - 1) + cy) / last.list.length;
      } else rows.push({ cy, list: [c] });
    });
  return rows.map((r) => r.list.sort((a, b) => a.x - b.x));
}

/** 명부로 보이는 줄 수(칸이 5개 넘고 칸 수가 같은 줄이 가장 많은 묶음). 표를 제대로 찾았는지 볼 때 */
export function peopleRowCount(rows: ICellBox[][]): number {
  const by: { [n: number]: number } = {};
  rows.forEach((r) => r.length >= 4 && (by[r.length] = (by[r.length] || 0) + 1));
  return Object.keys(by).reduce((m, n) => Math.max(m, by[Number(n)]), 0);
}
