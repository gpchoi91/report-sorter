/** 배열에서 from 번째를 빼서 to 자리에 넣는다 */
export function reorder<T>(arr: T[], from: number, to: number): T[] {
  if (from === to || from < 0 || to < 0 || from >= arr.length || to >= arr.length) return arr;
  const next = arr.slice();
  const [x] = next.splice(from, 1);
  next.splice(to, 0, x);
  return next;
}

/** 끄는 손가락·마우스 높이(y)로 들어갈 자리: 가운데 높이(mids)가 y보다 위인 줄 수(마지막 줄 넘으면 마지막) */
export function dropIndex(mids: number[], y: number): number {
  if (!mids.length) return 0;
  const above = mids.filter((m) => m < y).length;
  return Math.min(above, mids.length - 1);
}
