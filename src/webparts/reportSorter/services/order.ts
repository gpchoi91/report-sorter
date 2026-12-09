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
