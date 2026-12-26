/** 글 칸 안 표의 칸 너비·줄 높이 바꾸기(브라우저 DOM) */

export interface IGridCell {
  el: HTMLTableCellElement;
  r: number;
  c: number;
  span: number;
}

/** 표 → 격자(합친 칸 반영). cols = 격자 칸 수 */
export function tableGrid(t: HTMLTableElement): { cols: number; cells: IGridCell[] } {
  const taken: boolean[][] = [];
  const cells: IGridCell[] = [];
  let cols = 0;
  Array.prototype.slice.call(t.rows).forEach((tr: HTMLTableRowElement, r: number) => {
    taken[r] = taken[r] || [];
    let c = 0;
    Array.prototype.slice.call(tr.cells).forEach((td: HTMLTableCellElement) => {
      while (taken[r][c]) c++;
      const span = Math.max(1, Math.min(30, td.colSpan || 1));
      const rs = Math.max(1, Math.min(100, td.rowSpan || 1));
      for (let dr = 0; dr < rs; dr++) {
        taken[r + dr] = taken[r + dr] || [];
        for (let dc = 0; dc < span; dc++) taken[r + dr][c + dc] = true;
      }
      cells.push({ el: td, r, c, span });
      c += span;
      cols = Math.max(cols, c);
    });
  });
  return { cols, cells };
}

/** 두 칸이 같은 열(너비도 같음)의 다른 줄이면 그 열에서 두 칸 사이의 칸 모두(위에서 아래로). 아니면 undefined */
export function cellsBetween(t: HTMLTableElement, a: HTMLTableCellElement, b: HTMLTableCellElement): HTMLTableCellElement[] | undefined {
  const cells = tableGrid(t).cells;
  const from = cells.filter((x) => x.el === a)[0];
  const to = cells.filter((x) => x.el === b)[0];
  if (!from || !to || from.r === to.r || from.c !== to.c) return undefined;
  const mid = cells.filter((x) => x.r >= from.r && x.r <= to.r && x.c < from.c + from.span && x.c + x.span > from.c);
  return mid.every((x) => x.c === from.c && x.span === from.span) ? mid.map((x) => x.el) : undefined;
}

/** 격자 칸마다 오른쪽 끝(화면 x). 그 자리에서 끝나는 칸이 없으면 앞뒤 사이를 나눈다 */
export function columnEdges(t: HTMLTableElement): number[] {
  const g = tableGrid(t);
  const tr = t.getBoundingClientRect();
  const edges: (number | undefined)[] = [];
  g.cells.forEach((x) => {
    const e = x.c + x.span - 1;
    if (edges[e] === undefined) edges[e] = x.el.getBoundingClientRect().right;
  });
  const out: number[] = [];
  for (let i = 0; i < g.cols; i++) {
    let v = edges[i];
    if (v === undefined) {
      let j = i + 1;
      while (j < g.cols && edges[j] === undefined) j++;
      const prev = i ? out[i - 1] : tr.left;
      const next = j < g.cols ? (edges[j] as number) : tr.right;
      v = prev + (next - prev) / (j - i + 1);
    }
    out.push(v);
  }
  return out;
}

/** <colgroup>을 격자 칸 수만큼 맞추고 지금 보이는 너비(px)로 고정한다 */
export function ensureCols(t: HTMLTableElement): HTMLTableColElement[] {
  const edges = columnEdges(t);
  const left = t.getBoundingClientRect().left;
  let cg = t.querySelector(':scope > colgroup') as HTMLTableColElement | null;
  if (!cg || cg.children.length !== edges.length) {
    if (cg) cg.remove();
    cg = document.createElement('colgroup') as unknown as HTMLTableColElement;
    edges.forEach(() => (cg as HTMLElement).appendChild(document.createElement('col')));
    t.insertBefore(cg, t.firstChild);
  }
  const cols = Array.prototype.slice.call(cg.children) as HTMLTableColElement[];
  cols.forEach((col, i) => {
    col.style.width = `${Math.max(20, Math.round(edges[i] - (i ? edges[i - 1] : left)))}px`;
  });
  t.style.tableLayout = 'fixed';
  fixTableWidth(t, cols);
  return cols;
}

export function fixTableWidth(t: HTMLTableElement, cols: HTMLTableColElement[]): void {
  const sum = cols.reduce((a, c) => a + (parseFloat(c.style.width) || 0), 0);
  t.style.width = `${Math.round(sum)}px`;
}
