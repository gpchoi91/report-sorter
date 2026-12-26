import * as React from 'react';
import { useConfirm } from './Confirm';
import { Keeps, askStay, stayWhy } from './useLeaveGuard';

/**
 * 화면 안에서 옮기는 단추(탭·갈래·목록·새로 고침)에 쓴다. 보내거나 저장하는 중이면 기다리게, 적던 내용이 있으면 묻고 나서 옮긴다.
 * [옮기기(할 일), 확인창]. 확인창은 그 단추와 같은 갈래에 그릴 것. keeps = 옮겨도 남아 있어 묻지 않을 문 이름
 */
export function useStay(keeps?: Keeps): [(f: () => void) => void, React.ReactElement] {
  const [ask, el] = useConfirm();
  const go = (f: () => void): void => {
    if (!stayWhy(undefined, keeps)) return f();
    askStay(ask, undefined, keeps)
      .then((ok) => ok && f())
      .catch(() => undefined);
  };
  return [go, el];
}
