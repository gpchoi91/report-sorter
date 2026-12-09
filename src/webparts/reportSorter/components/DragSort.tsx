import * as React from 'react';
import styles from './ReportSorter.module.scss';

import { dropIndex } from '../services/order';
export { reorder } from '../services/order';

interface IDrag {
  list: string;
  from: number;
  over: number;
}

export interface IDragSort {
  /** 끌어서 옮기는 손잡이(⠿). 마우스·터치로 끌거나, 손잡이에서 키보드 ↑↓ */
  handle(list: string, i: number, count: number, label: string, onMove: (from: number, to: number) => void): React.ReactElement;
  /** 줄 요소에 붙인다(위치 계산용) */
  rowRef(list: string, i: number): (el: HTMLElement | null) => void;
  /** 끄는 줄·놓을 자리 표시 클래스 */
  rowClass(list: string, i: number): string;
}

/**
 * 끌어서 순서 바꾸기(마우스·터치 모두: Pointer Events). 한 화면에 목록이 여럿이면 list 이름으로 나눈다.
 */
export function useDragSort(): IDragSort {
  const [drag, setDrag] = React.useState<IDrag | undefined>();
  const live = React.useRef<IDrag | undefined>();
  const moveRef = React.useRef<((from: number, to: number) => void) | undefined>();
  const rows = React.useRef<{ [list: string]: (HTMLElement | null)[] }>({});

  const update = (d: IDrag | undefined): void => {
    live.current = d;
    setDrag(d);
  };
  const overAt = (list: string, y: number): number => {
    const els = (rows.current[list] || []).filter((e) => !!e) as HTMLElement[];
    const mids = els.map((e) => {
      const r = e.getBoundingClientRect();
      return r.top + r.height / 2;
    });
    return dropIndex(mids, y);
  };

  return {
    handle: (list, i, count, label, onMove) => (
      <span
        role="button"
        tabIndex={0}
        className={styles.dragHandle}
        title="끌어서 순서 바꾸기"
        aria-label={`${label} 순서 바꾸기(끌거나 위·아래 화살표)`}
        onPointerDown={(e) => {
          if (e.button !== 0) return;
          e.preventDefault();
          try {
            (e.currentTarget as Element).setPointerCapture(e.pointerId);
          } catch {
            /* 무시 */
          }
          moveRef.current = onMove;
          update({ list, from: i, over: i });
        }}
        onPointerMove={(e) => {
          const d = live.current;
          if (!d || d.list !== list) return;
          const over = overAt(list, e.clientY);
          if (over !== d.over) update({ ...d, over });
        }}
        onPointerUp={() => {
          const d = live.current;
          update(undefined);
          if (d && d.over !== d.from && moveRef.current) moveRef.current(d.from, d.over);
        }}
        onPointerCancel={() => update(undefined)}
        onKeyDown={(e) => {
          const to = e.key === 'ArrowUp' ? i - 1 : e.key === 'ArrowDown' ? i + 1 : -1;
          if (to < 0 || to >= count) return;
          e.preventDefault();
          onMove(i, to);
        }}
      >
        ⠿
      </span>
    ),
    rowRef: (list, i) => (el) => {
      (rows.current[list] || (rows.current[list] = []))[i] = el;
    },
    rowClass: (list, i) =>
      !drag || drag.list !== list ? '' : i === drag.from ? styles.dragFrom : i === drag.over ? (drag.over < drag.from ? styles.dropAbove : styles.dropBelow) : ''
  };
}
