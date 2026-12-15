const two = (n: number): string => String(n).padStart(2, '0');

/** 날짜 → 'YYYY-MM-DD'(이 기기 시간대 기준). 없으면 오늘 */
export function isoDate(d: Date = new Date()): string {
  return `${d.getFullYear()}-${two(d.getMonth() + 1)}-${two(d.getDate())}`;
}

/** 날짜 → 'YYYY-MM' */
export function isoMonth(d: Date = new Date()): string {
  return `${d.getFullYear()}-${two(d.getMonth() + 1)}`;
}

/** 날짜 → 'M/D HH:mm' */
export function shortStamp(d: Date): string {
  return `${d.getMonth() + 1}/${d.getDate()} ${two(d.getHours())}:${two(d.getMinutes())}`;
}

/**
 * 시작·끝 날짜(또는 'YYYY-MM-DD HH:MM'처럼 같은 모양의 글) 짝에서 실제로 쓸 끝 값.
 * 끝이 시작보다 앞이면 끝을 시작과 같게 본다(둘을 조용히 뒤바꾸지 않는다, 10회차 사용자 요청).
 * 어느 한쪽이 비어 있으면 끝을 그대로 둔다.
 */
export function fitEnd(start: string, end: string): string {
  return start && end && end < start ? start : end;
}
