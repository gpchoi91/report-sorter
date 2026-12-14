import * as React from 'react';

/**
 * 여러 분께 보내는 동안 창을 닫으려 하면 브라우저가 한 번 묻게 한다(M-29: 일부 선생님께만 가는 일 막기).
 * active가 참인 동안만 건다.
 */
export function useLeaveWarning(active: boolean): void {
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
