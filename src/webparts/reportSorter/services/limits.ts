import { IChatImage } from './chatImage';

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
  if (img > MAX_CHAT_IMAGES) return `붙인 그림이 너무 큽니다(합계 ${mb(img)}). 그림 수를 줄이거나 파일로 붙여 주세요.`;
  const big = files.find((f) => f.size > MAX_ATTACH);
  if (big) return `'${big.name}'(${mb(big.size)})은 너무 커서 보낼 수 없습니다. ${mb(MAX_ATTACH)}보다 작게 나누거나 SharePoint 링크로 보내 주세요.`;
  const empty = files.find((f) => f.size === 0);
  if (empty) return `'${empty.name}'은 빈 파일(0바이트)입니다. 다른 파일을 골라 주세요.`;
  return undefined;
}
