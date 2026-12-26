import * as React from 'react';
import { useStayGate } from './useLeaveGuard';

/**
 * 여러 분께 보내는 동안 창을 닫으려 하면 브라우저가 한 번 묻게 한다(M-29: 일부 선생님께만 가는 일 막기).
 * 앱 안에서 '처음 화면'이나 다른 탭으로 나가는 것도 끝날 때까지 막는다(누구에게 못 갔는지 볼 수 있게).
 * active가 참인 동안만 건다.
 */
export function useLeaveWarning(active: boolean): void {
  useStayGate('sending', active ? 'busy' : undefined);
  React.useEffect(() => {
    if (!active || typeof window === 'undefined') return undefined;
    const warn = (e: BeforeUnloadEvent): string => {
      e.preventDefault();
      e.returnValue = '';
      return '';
    };
    window.addEventListener('beforeunload', warn);
    return () => window.removeEventListener('beforeunload', warn);
  }, [active]);
}
