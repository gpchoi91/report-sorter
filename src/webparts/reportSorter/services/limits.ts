import { IChatImage } from './chatImage';
import { friendlyError } from './graph';

/** Teams 메시지 한 통의 본문 한도(약 28KB, UTF-8 바이트)보다 조금 작게. 한글은 한 글자에 3바이트 */
export const MAX_CHAT_HTML = 24000;
/** 본문에 붙이는 그림(합계, base64 기준) */
export const MAX_CHAT_IMAGES = 3 * 1024 * 1024;
/** 채팅 첨부 파일 하나(휴대폰 메모리를 생각해 넉넉히 제한) */
export const MAX_ATTACH = 250 * 1024 * 1024;

const mb = (n: number): string => `${Math.round((n / 1024 / 1024) * 10) / 10}MB`;

/** 보내기 전에 막아야 할 크기 문제(없으면 undefined) */
export function chatSizeProblem(html: string, images: IChatImage[] = [], files: { name: string; size: number }[] = []): string | undefined {
  const bytes = new TextEncoder().encode(html || '').length;
  if (bytes > MAX_CHAT_HTML)
    return `메시지가 너무 깁니다(한도의 ${Math.round((bytes / MAX_CHAT_HTML) * 100)}%). Teams 한 통에 다 들어가지 않으니 줄이거나 긴 내용은 파일로 붙여 주세요.`;
  const img = images.reduce((n, i) => n + (i.base64 ? i.base64.length : 0), 0);
  if (img > MAX_CHAT_IMAGES)
    return images.length === 1
      ? `붙인 그림이 너무 큽니다(${mb(img)}). 더 작은 그림을 붙이거나 파일로 붙여 주세요.`
      : `붙인 그림이 너무 큽니다(합계 ${mb(img)}). 그림 수를 줄이거나 파일로 붙여 주세요.`;
  const big = files.find((f) => f.size > MAX_ATTACH);
  if (big) return `'${big.name}'(${mb(big.size)})은 너무 커서 보낼 수 없습니다. ${mb(MAX_ATTACH)}보다 작게 나누거나 SharePoint 링크로 보내 주세요.`;
  const empty = files.find((f) => f.size === 0);
  if (empty) return `'${empty.name}'은 빈 파일(0바이트)입니다. 다른 파일을 골라 주세요.`;
  return undefined;
}

/** {이름}을 가장 긴 받는 분 이름으로 바꾼 본문(크기 검사용) */
export function longestName(names: string[]): string {
  return names.reduce((a, b) => (b.length > a.length ? b : a), '');
}

/**
 * 서버가 처리한 뒤 응답만 끊겼을 수 있는 실패인지(504·502·연결 끊김, 받던 응답이 잘림).
 * 이런 실패는 실제로는 메시지가 갔을 수 있어, 다시 보내면 두 번 갈 수 있다.
 */
export function mayHaveArrived(e: unknown): boolean {
  const err = e as { status?: number; code?: string; message?: string };
  if (!err) return false;
  if (err.status === 502 || err.status === 504 || err.status === 0 || err.code === 'network') return true;
  return /Failed to fetch|Network ?Error|network connection was lost|Load failed|Unexpected end of (JSON|input)/i.test(err.message || '');
}

/**
 * 채팅을 못 보냈을 때 선생님께 보일 짧은 이유(영어 원문 대신).
 * stage 'chat' = 1:1 채팅 만들기(계정 문제일 수 있음), 'send' = 메시지 보내기
 */
export function chatFailText(e: unknown, stage: 'chat' | 'send' = 'send'): string {
  const st = (e as { status?: number } | undefined)?.status;
  if (stage === 'chat' && (st === 403 || st === 404)) return '계정이 없거나 사용 중지된 선생님일 수 있습니다';
  if (stage === 'send' && mayHaveArrived(e)) return '응답이 끊겼습니다. 이미 갔을 수 있습니다';
  if (st === 403) return '보낼 권한이 없습니다';
  return friendlyError(e);
}

/** 못 보낸 분 이름. 응답만 끊겨 이미 갔을 수 있으면 그 말을 붙인다(R3G-1: 다시 보내거나 직접 알리기 전에 확인하시게) */
export function failName(name: string, e: unknown): string {
  return mayHaveArrived(e) ? `${name}(${chatFailText(e)})` : name;
}

/** 채널에 올리다 응답만 끊겼을 때(이미 올라갔을 수 있음) */
export const CHANNEL_CUT_MSG = '응답이 끊겨 채널에 올라갔는지 알 수 없습니다. 채널에 글이 보이는지 확인한 뒤, 없을 때만 다시 올려 주세요.';

/** 1:1 채팅 한 통을 보내다 응답만 끊겼을 때(이미 갔을 수 있음) */
export const CHAT_CUT_MSG = '응답이 끊겨 갔는지 알 수 없습니다. Teams 채팅에서 확인한 뒤, 없을 때만 다시 보내 주세요.';

/** 이미 받았을 수 있는 분께 다시 보내기 전에 묻는 글(회람·채팅 보내기와 같은 말). who는 이름 뒤에 붙는 말 */
export function maybeAskText(names: string[], who: string = ' 선생님'): string {
  return `${names.join(', ')}${who}은 지난번에 응답이 끊겨 이미 받았을 수 있습니다. Teams 채팅에서 확인한 뒤, 받지 못한 것이 맞으면 보내 주세요(두 번 갈 수 있음).`;
}
