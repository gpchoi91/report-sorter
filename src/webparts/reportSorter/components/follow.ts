import * as React from 'react';
import { mergeKeyedRows } from '../services/settingsLists';

/**
 * 관리 설정 화면의 적던 칸 맞추기. 저장하면 다른 관리자가 그사이 바꾼 것까지 합친 설정이 오는데,
 * 화면에 옛 값이 남으면 다음 저장 때 '내가 바꾼 것'이 되어 그분이 고친 것을 되돌린다(M3T-2, R3H-1).
 * 그래서 내가 손대지 않은 칸(옛 설정과 같은 칸)만 새 값으로 바꾸고, 적던 칸은 그대로 둔다.
 */
export const same = (a: unknown, b: unknown): boolean => JSON.stringify(a) === JSON.stringify(b);

/**
 * 칸 하나: 손대지 않았으면(mine = was) 새 값.
 * 번호·주소가 있는 줄 목록(특별실·선생님 명단·탭)은 줄마다: 적던 줄만 남기고 다른 분이 고치거나 더한 줄은 따라간다(R4H-1)
 */
export const follow = <T>(mine: T, was: T, now: T): T => (same(mine, was) ? now : (mergeKeyedRows(mine, was, now) as T | undefined) || mine);

/**
 * 기록을 더하거나 보낸 뒤 글 칸에 남길 글: 그대로면 비우고, 그사이 이어 적었으면 저장된 앞부분은 빼고 이어 적은 것만 남긴다
 * (다시 누르면 앞부분이 두 번 적히지 않게). 앞부분까지 고쳤으면 가릴 수 없어 그대로 둔다
 */
export const restText = (now: string, saved: string): string => (now.indexOf(saved) === 0 ? now.slice(saved.length).replace(/^\s+/, '') : now);

/** 이름마다 칸이 있는 묶음: 칸마다 따로 */
export function followKeys<T>(mine: { [k: string]: T }, was: { [k: string]: T }, now: { [k: string]: T }): { [k: string]: T } {
  const out = { ...mine };
  Object.keys(now).forEach((k) => (out[k] = follow(mine[k], was[k], now[k])));
  return out;
}

/** now(설정에서 만든 값)가 바뀌면 옛 값과 새 값을 준다. 처음 그릴 때는 부르지 않는다 */
export function useFollow<T>(now: T, onChange: (was: T, now: T) => void): void {
  const seen = React.useRef(now);
  const key = JSON.stringify(now);
  React.useEffect(() => {
    const was = seen.current;
    seen.current = now;
    if (!same(was, now)) onChange(was, now);
  }, [key]);
}
