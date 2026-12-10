/** 배열에서 from 번째를 빼서 to 자리에 넣는다 */
export function reorder<T>(arr: T[], from: number, to: number): T[] {
  if (from === to || from < 0 || to < 0 || from >= arr.length || to >= arr.length) return arr;
  const next = arr.slice();
  const [x] = next.splice(from, 1);
  next.splice(to, 0, x);
  return next;
}

/**
 * 끄는 손가락·마우스 높이(y)로 놓을 자리: 끄는 줄(from)을 뺀 나머지 줄 중 가운데 높이가 y보다 위인 줄 수.
 * (그 수가 곧 옮긴 뒤의 순번)
 */
export function dropIndex(mids: number[], y: number, from: number): number {
  if (!mids.length) return 0;
  return mids.filter((m, i) => i !== from && m < y).length;
}

export interface IBox {
  left: number;
  top: number;
  width: number;
  height: number;
}

/**
 * 바둑판(여러 줄·여러 칸)에서 놓을 자리: 손가락·마우스(x, y)가 올라간 칸, 칸 사이면 가장 가까운 칸의 순번.
 * 그 칸 자리로 옮긴다(앞 칸으로 가면 그 칸 앞에, 뒤 칸으로 가면 그 칸 뒤에 들어간다).
 * 사라진 칸(undefined)은 고르지 않는다.
 */
export function dropIndexGrid(boxes: (IBox | undefined)[], x: number, y: number, from: number): number {
  let best = from;
  let bestD = Infinity;
  // 마지막 줄의 빈자리(마지막 칸 오른쪽)는 맨 끝
  let lastI = -1;
  for (let i = boxes.length - 1; i >= 0; i--) {
    const b = boxes[i];
    if (b && b.width > 0 && b.height > 0) {
      lastI = i;
      break;
    }
  }
  const lb = lastI >= 0 ? boxes[lastI] : undefined;
  if (lb && y >= lb.top && y <= lb.top + lb.height && x > lb.left + lb.width) return lastI;
  for (let i = 0; i < boxes.length; i++) {
    const b = boxes[i];
    if (!b || b.width <= 0 || b.height <= 0) continue;
    if (x >= b.left && x <= b.left + b.width && y >= b.top && y <= b.top + b.height) return i;
    const dx = Math.max(b.left - x, 0, x - (b.left + b.width));
    const dy = Math.max(b.top - y, 0, y - (b.top + b.height));
    const d = dx * dx + dy * dy;
    if (d < bestD) {
      bestD = d;
      best = i;
    }
  }
  return best;
}

/** 바둑판 한 줄의 칸 수(첫 칸과 같은 높이에서 시작하는 칸 수) */
export function gridColumns(boxes: (IBox | undefined)[]): number {
  const shown = boxes.filter((b): b is IBox => !!b && b.height > 0);
  if (!shown.length) return 1;
  const t = shown[0].top;
  return Math.max(1, shown.filter((b) => Math.abs(b.top - t) < 4).length);
}

/**
 * 보이는 것(visible)만 끌어 옮겼을 때 전체 순서(full, 숨긴 것 포함)를 고친다.
 * visible[from]을 visible[to] 자리로: 앞으로 가면 그 앞에, 뒤로 가면 그 뒤에. 숨긴 것들의 자리는 그대로.
 */
export function moveAmong(full: string[], visible: string[], from: number, to: number): string[] {
  if (from === to || from < 0 || to < 0 || from >= visible.length || to >= visible.length) return full;
  const k = visible[from];
  const target = visible[to];
  if (full.indexOf(k) < 0 || full.indexOf(target) < 0) return full;
  const rest = full.filter((x) => x !== k);
  const at = rest.indexOf(target) + (to > from ? 1 : 0);
  rest.splice(at, 0, k);
  return rest;
}
