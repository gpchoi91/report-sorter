import * as React from 'react';

/**
 * on인 동안 창(탭)을 닫거나 새로 고치려 하면 브라우저가 한 번 묻게만 한다.
 * 앱 안에서 옮길 때의 물음을 그 화면이 따로 하는 곳만 쓴다(보내기·저장은 useLeaveGuard).
 */
export function useCloseGuard(on: boolean): void {
  React.useEffect(() => {
    if (!on || typeof window === 'undefined') return undefined;
    const warn = (e: BeforeUnloadEvent): string => {
      e.preventDefault();
      e.returnValue = '';
      return '';
    };
    window.addEventListener('beforeunload', warn);
    return () => window.removeEventListener('beforeunload', warn);
  }, [on]);
}

/** 화면 안에서 옮길 때(카드·탭·처음 화면) 물어야 하는 것: 적던 내용이 있음 / 저장하거나 보내는 중 */
export type StayWhy = 'busy' | 'dirty';
interface IGate {
  key: string;
  why: StayWhy;
  at: number;
  /** 'dirty'일 때 '적던 내용이 있습니다' 대신 물을 말 */
  note?: string;
}
const gates: IGate[] = [];
/** 이만큼 지나도 안 끝난 일은 기다리라고만 하지 않고 그래도 나갈 수 있게 한다(멈춘 일에 갇히지 않게) */
export const STUCK_MS = 10 * 60 * 1000;

/** why인 동안 이 화면을 떠나기 전에 묻게 한다. 화면이 사라지면 저절로 풀린다 */
export function useStayGate(key: string, why: StayWhy | undefined, note?: string): void {
  React.useEffect(() => {
    if (!why) return undefined;
    const g: IGate = { key, why, at: Date.now(), note };
    gates.push(g);
    return () => {
      const i = gates.indexOf(g);
      if (i >= 0) gates.splice(i, 1);
    };
  }, [key, why, note]);
}

/**
 * 보내거나 바꾸거나 저장하는 동안(on = true 또는 'busy') · 적던 내용이 있는 동안('dirty') 건다.
 * 창 닫기·새로 고침과 앱 안에서 옮기기(처음 화면·기능 탭)를 함께 막으므로 새 화면은 이 한 줄이면 된다.
 * key: 탭을 옮겨도 결과가 남는 화면을 그 탭 줄(FeaturePivot의 keeps)에서 뺄 때 쓰는 이름.
 * note: 'dirty'일 때 물을 말(기본 '적던 내용이 있습니다…')
 */
export function useLeaveGuard(on: boolean | StayWhy | undefined, key: string = 'work', note?: string): void {
  const why: StayWhy | undefined = on === true ? 'busy' : on || undefined;
  useCloseGuard(!!why);
  useStayGate(key, why, note);
}

/** 탭을 옮겨도 화면이 남아 있어 묻지 않을 문 이름들(모두면 'all') */
export type Keeps = string[] | 'all';
const held = (key?: string, keeps?: Keeps): IGate[] => (keeps === 'all' ? [] : gates.filter((g) => (key === undefined || g.key === key) && !(keeps && keeps.indexOf(g.key) >= 0)));
/** 떠나도 되는지 물을 것(key를 주면 그 화면만, keeps는 뺌). 없으면 undefined */
export function stayWhy(key?: string, keeps?: Keeps): StayWhy | undefined {
  const l = held(key, keeps);
  return l.some((g) => g.why === 'busy') ? 'busy' : l.length ? 'dirty' : undefined;
}

export type Ask = (message: string, okText?: string, opts?: { cancelText?: string; safe?: boolean }) => Promise<boolean>;
/** 적던 내용을 버리고 닫을지 묻기 */
export function askDirty(ask: Ask): Promise<boolean> {
  return ask('적던 내용이 있습니다. 저장하지 않고 닫을까요?', '저장하지 않고 닫기', { cancelText: '계속 적기', safe: true });
}
/** 떠나기 전에 묻기. 떠나도 되면 true */
export async function askStay(ask: Ask, key?: string, keeps?: Keeps): Promise<boolean> {
  const l = held(key, keeps);
  if (!l.length) return true;
  const busy = l.filter((g) => g.why === 'busy');
  if (!busy.length) {
    // 적던 내용이 하나라도 있으면 그 말로, 아니면 그 화면이 정한 말로
    const note = l.every((g) => !!g.note) ? l[0].note : undefined;
    return note ? ask(note, '그래도 나가기', { cancelText: '머무르기', safe: true }) : askDirty(ask);
  }
  const now = Date.now();
  if (busy.every((g) => now - g.at >= STUCK_MS))
    return ask('저장하거나 보내는 일이 10분이 넘도록 끝나지 않았습니다. 지금 나가면 결과를 볼 수 없습니다. 그래도 나갈까요?', '그래도 나가기', { cancelText: '더 기다리기', safe: true });
  await ask('저장하거나 보내는 중입니다. 끝날 때까지 잠시 기다려 주세요.', '확인', { cancelText: '닫기' });
  return false;
}
