import * as React from 'react';
import styles from './ReportSorter.module.scss';

/** 가려진 탭이 있는 쪽 끝을 흐리게 하는 폭(px). ReportSorter.module.scss의 --rs-fade-l·--rs-fade-r와 같은 값 */
export const TAB_FADE = 40;

/** 지금 자리에서 흐리게 할 쪽: 왼쪽에 가려진 탭이 있으면 l, 오른쪽에 있으면 r */
export function fadeSides(left: number, width: number, full: number): '' | 'l' | 'r' | 'lr' {
  const l = left > 2;
  const r = left + width < full - 2;
  return l && r ? 'lr' : l ? 'l' : r ? 'r' : '';
}

/** 고른 탭이 가려졌거나 흐린 자리에 걸리면 옮길 자리(그대로면 undefined). at·to = 줄 왼쪽 끝에서 잰 탭의 왼쪽·오른쪽 */
export function slideTo(left: number, width: number, full: number, at: number, to: number): number | undefined {
  if (full <= width) return undefined;
  const s = fadeSides(left, width, full);
  const from = s.indexOf('l') >= 0 ? TAB_FADE : 0;
  const until = width - (s.indexOf('r') >= 0 ? TAB_FADE : 0);
  if (at >= from && to <= until) return undefined;
  return Math.min(full - width, Math.max(0, left + at - TAB_FADE - 8));
}

/**
 * 휴대폰에서 한 줄로 두고 옆으로 미는 탭(2026-12-25 선생님 결정): 고른 탭을 보이는 자리로 옮기고, 가려진 탭이 있는 쪽을 흐리게 할 클래스를 준다.
 * PC에서는 줄이 넘치지 않으므로 아무것도 하지 않는다.
 */
export function useTabSlide(root: () => HTMLElement | null, on: string, selected: string): string {
  const [side, setSide] = React.useState<'' | 'l' | 'r' | 'lr'>('');
  React.useEffect(() => {
    const el = root();
    const t = el && (el.querySelector(on) as HTMLElement | null);
    if (!el || !t) return;
    const r = el.getBoundingClientRect();
    const b = t.getBoundingClientRect();
    const x = slideTo(el.scrollLeft, el.clientWidth, el.scrollWidth, b.left - r.left, b.right - r.left);
    if (x !== undefined) el.scrollLeft = x;
  }, [selected]);
  // 탭 이름·개수가 바뀔 수 있어 그릴 때마다 다시 본다(같은 값이면 다시 그리지 않음)
  React.useEffect(() => {
    const el = root();
    if (!el) return undefined;
    const check = (): void => setSide(fadeSides(el.scrollLeft, el.clientWidth, el.scrollWidth));
    check();
    el.addEventListener('scroll', check);
    window.addEventListener('resize', check);
    return () => {
      el.removeEventListener('scroll', check);
      window.removeEventListener('resize', check);
    };
  });
  return `${side.indexOf('l') >= 0 ? styles.fadeL : ''} ${side.indexOf('r') >= 0 ? styles.fadeR : ''}`.trim();
}

/** 기능 안 작은 탭 줄(단추로 만든 탭). PC 모양은 className 그대로, 휴대폰에서는 한 줄로 두고 옆으로 민다 */
export function SlideTabs(p: { className: string; selected: string; label?: string; role?: string; style?: React.CSSProperties; children: React.ReactNode }): React.ReactElement {
  const box = React.useRef<HTMLDivElement>(null);
  const fade = useTabSlide(() => box.current, '[aria-selected="true"], [aria-pressed="true"]', p.selected);
  return (
    <div ref={box} className={`${p.className} ${styles.slideTabs} ${fade}`.trim()} role={p.role || 'tablist'} aria-label={p.label} style={p.style}>
      {p.children}
    </div>
  );
}
