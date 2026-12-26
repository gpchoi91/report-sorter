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

/** 화면 안에서 옮길 때(카드·탭·처음 화면) 물어야 하는 것: 적던 내용이 있음 / 저장하거나 보내는 중 / 떠나면 버려지는 계산이 도는 중 */
export type StayWhy = 'busy' | 'dirty' | 'run';
const gates: { key: string; why: StayWhy }[] = [];

/** why인 동안 이 화면을 떠나기 전에 묻게 한다 */
export function useStayGate(key: string, why: StayWhy | undefined): void {
  React.useEffect(() => {
    if (!why) return undefined;
    const g = { key, why };
    gates.push(g);
    return () => {
      const i = gates.indexOf(g);
      if (i >= 0) gates.splice(i, 1);
    };
  }, [key, why]);
}

/** 떠나도 되는지 물을 것(key를 주면 그 화면만). 없으면 undefined */
export function stayWhy(key?: string): StayWhy | undefined {
  const l = gates.filter((g) => key === undefined || g.key === key);
  return l.some((g) => g.why === 'busy') ? 'busy' : l.some((g) => g.why === 'run') ? 'run' : l.length ? 'dirty' : undefined;
}

type Ask = (message: string, okText?: string, opts?: { cancelText?: string; safe?: boolean }) => Promise<boolean>;
/** 떠나기 전에 묻기. 떠나도 되면 true */
export async function askStay(ask: Ask, key?: string): Promise<boolean> {
  const why = stayWhy(key);
  if (!why) return true;
  if (why === 'run') return ask('시간표를 짜는 중입니다. 나가면 짜던 것과 적던 내용은 사라집니다. 나갈까요?', '나가기', { cancelText: '계속 짜기', safe: true });
  if (why === 'dirty') return ask('적던 내용이 있습니다. 저장하지 않고 닫을까요?', '저장하지 않고 닫기', { cancelText: '계속 적기', safe: true });
  await ask('저장하거나 담임 선생님께 알리는 중입니다. 끝날 때까지 잠시 기다려 주세요.', '확인', { cancelText: '닫기' });
  return false;
}
