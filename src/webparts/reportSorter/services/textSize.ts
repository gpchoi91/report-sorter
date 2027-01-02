/** 글자 크기(더 보기에서 고름, 나에게만). 휴대폰과 컴퓨터를 따로 기억한다 */
import { userGet, userSet } from './store';

export const TEXT_SIZES: [string, number][] = [['보통', 1], ['1.25배', 1.25], ['1.5배', 1.5], ['2배', 2]];
const EVENT = 'reportSorter.textSize';
const key = (phone: boolean): 'textSize' | 'textSizePhone' => (phone ? 'textSizePhone' : 'textSize');

/** 저장된 값이 고를 수 있는 크기가 아니면 보통 */
export const textSizeOf = (raw: unknown): number => (TEXT_SIZES.some((s) => s[1] === raw) ? (raw as number) : 1);
export const readTextSize = (phone: boolean): number => textSizeOf(userGet(key(phone)));
export function saveTextSize(phone: boolean, n: number): void {
  userSet(key(phone), n === 1 ? undefined : n);
  window.dispatchEvent(new Event(EVENT));
}
export function onTextSize(f: () => void): () => void {
  window.addEventListener(EVENT, f);
  return () => window.removeEventListener(EVENT, f);
}
