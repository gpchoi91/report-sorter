import * as React from 'react';

/** on인 동안 창(탭)을 닫거나 새로 고치려 하면 브라우저가 한 번 묻게 한다(보내는·저장하는 중) */
export function useLeaveGuard(on: boolean): void {
  React.useEffect(() => {
    if (!on) return undefined;
    const warn = (e: BeforeUnloadEvent): string => {
      e.preventDefault();
      e.returnValue = '';
      return '';
    };
    window.addEventListener('beforeunload', warn);
    return () => window.removeEventListener('beforeunload', warn);
  }, [on]);
}
