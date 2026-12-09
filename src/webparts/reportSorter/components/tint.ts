import type * as React from 'react';

/** #rrggbb 두 색을 섞는다(ratio = b 쪽 비율 0~1) */
export function mix(a: string, b: string, ratio: number): string {
  const p = (h: string): number[] => {
    const x = h.replace('#', '');
    const f = x.length === 3 ? x.split('').map((c) => c + c).join('') : x;
    return [0, 2, 4].map((i) => parseInt(f.slice(i, i + 2), 16) || 0);
  };
  const ca = p(a);
  const cb = p(b);
  return `#${ca
    .map((v, i) => Math.round(v * (1 - ratio) + cb[i] * ratio))
    .map((v) => (v < 16 ? '0' : '') + v.toString(16))
    .join('')}`;
}

/** 기능 색 하나로 타일 색 변수(--tc 글자, --tc-soft 바탕, 다크 테마용 둘; scss가 --c로 고른다)를 만든다 */
export function tileVars(color: string): React.CSSProperties {
  return {
    '--tc': color,
    '--tc-soft': mix(color, '#ffffff', 0.88),
    '--tc-dark': mix(color, '#ffffff', 0.5),
    '--tc-dark-soft': mix(color, '#2a2b33', 0.72)
  } as React.CSSProperties;
}
