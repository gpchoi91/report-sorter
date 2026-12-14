import { isStatus } from './graph';

/**
 * 여러 분께 하나씩 보내는 반복(회람·투표 다시 알림, 특별실 안내, 설문 반별 보내기 등)의 공용 규칙(M-30).
 * Microsoft가 '요청이 많다'(429·503)를 잇달아 THROTTLE_STOP번 돌려주면 남은 분께는 보내지 않고 멈춘다
 * (채팅 보내기와 같은 규칙: 끝까지 하나씩 실패하며 더 막히지 않게).
 */
export const THROTTLE_STOP = 3;

export const BUSY_STOP_MSG = '요청이 많아 Microsoft 서버가 잠시 쉬어 가라고 해서 남은 분께는 보내지 않았습니다. 1~2분 뒤 다시 해 주세요.';

export const isBusyError = (e: unknown): boolean => isStatus(e, 429) || isStatus(e, 503);

export interface ISendInTurn<T> {
  ok: T[];
  failed: { item: T; error: unknown }[];
  /** 멈춰서 보내지 않은 분 */
  skipped: T[];
  /** 요청이 많아 멈췄는가 */
  stopped: boolean;
}

export async function sendInTurn<T>(items: T[], send: (x: T, i: number) => Promise<unknown>, shouldStop?: () => boolean): Promise<ISendInTurn<T>> {
  const out: ISendInTurn<T> = { ok: [], failed: [], skipped: [], stopped: false };
  let busy = 0;
  for (let i = 0; i < items.length; i++) {
    if (busy >= THROTTLE_STOP || (shouldStop && shouldStop())) {
      out.stopped = busy >= THROTTLE_STOP;
      out.skipped = items.slice(i);
      break;
    }
    try {
      await send(items[i], i);
      out.ok.push(items[i]);
      busy = 0;
    } catch (e) {
      out.failed.push({ item: items[i], error: e });
      busy = isBusyError(e) ? busy + 1 : 0;
    }
  }
  return out;
}
