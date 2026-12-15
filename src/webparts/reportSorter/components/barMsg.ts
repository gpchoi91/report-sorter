import { MessageBarType } from '@fluentui/react';

/**
 * 결과 막대 한 줄(R2U-25: 초록은 다 됐을 때만, 빨강은 정말 안 됐을 때만).
 * ok: 다 됨(초록). warn: 일이 일부만 됐거나 그사이 바뀌어 확인이 필요함(노랑). 둘 다 아니면 오류(빨강)
 */
export interface IBarMsg {
  ok: boolean;
  text: string;
  warn?: boolean;
}

export function barType(m: Pick<IBarMsg, 'ok' | 'warn'>): MessageBarType {
  return m.ok ? MessageBarType.success : m.warn ? MessageBarType.warning : MessageBarType.error;
}
