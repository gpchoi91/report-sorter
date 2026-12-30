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

/** 구름 송아지(2.4.40)의 여섯 색: 글자색 → [밝은 바탕, 어두운 화면 글자, 어두운 화면 바탕]. 여기 없는 색은 섞어서 만든다 */
const SOFT: { [ink: string]: [string, string, string] } = {
  '#27639f': ['#dcedff', '#bfdcff', '#2f4a73'],
  '#6349b0': ['#eae4ff', '#d6ccff', '#443f78'],
  '#24704d': ['#d9f3e4', '#b5ebd0', '#2b5556'],
  '#a44a22': ['#ffe4d6', '#ffd0b8', '#5c4350'],
  '#7d5a00': ['#fff0c4', '#ffe59a', '#575039'],
  '#a93a62': ['#ffe0e9', '#ffc6da', '#5b3e62']
};

/** 기능 색 하나로 타일 색 변수(--tc 글자, --tc-soft 바탕, 다크 테마용 둘; scss가 --c로 고른다)를 만든다 */
export function tileVars(color: string): React.CSSProperties {
  const soft = SOFT[color.toLowerCase()];
  return {
    '--tc': color,
    '--tc-soft': soft ? soft[0] : mix(color, '#ffffff', 0.86),
    '--tc-dark': soft ? soft[1] : mix(color, '#ffffff', 0.66),
    '--tc-dark-soft': soft ? soft[2] : mix(color, '#2c355d', 0.7)
  } as React.CSSProperties;
}
