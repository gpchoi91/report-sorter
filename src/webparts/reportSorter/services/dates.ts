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
