import * as React from 'react';
import styles from './ReportSorter.module.scss';
import { dropIndex } from '../services/order';
export { reorder } from '../services/order';

interface IDrag {
  list: string;
  from: number;
  over: number;
  /** 누른 높이(몇 px 움직여야 끌기로 본다) */
  startY: number;
  moved: boolean;
}

export interface IDragSort {
  /** 끌어서 옮기는 손잡이(점 6개). 마우스·터치로 끌거나, 손잡이에서 키보드 ↑↓. Esc는 끌기 취소 */
  handle(list: string, i: number, count: number, label: string, onMove: (from: number, to: number) => void): React.ReactElement;
  /** 줄 요소에 붙인다(위치 계산용) */
  rowRef(list: string, i: number): (el: HTMLElement | null) => void;
  /** 끄는 줄·놓을 자리 표시 클래스 */
  rowClass(list: string, i: number): string;
}

const GRIP = (
  <svg viewBox="0 0 10 16" aria-hidden="true">
    <circle cx="2.5" cy="3" r="1.6" />
    <circle cx="7.5" cy="3" r="1.6" />
    <circle cx="2.5" cy="8" r="1.6" />
    <circle cx="7.5" cy="8" r="1.6" />
    <circle cx="2.5" cy="13" r="1.6" />
    <circle cx="7.5" cy="13" r="1.6" />
  </svg>
);

/** 이만큼 움직여야 끌기로 본다(살짝 건드린 것으로 순서가 바뀌지 않게) */
const THRESHOLD = 6;

/**
 * 끌어서 순서 바꾸기(마우스·터치 모두: Pointer Events). 한 화면에 목록이 여럿이면 list 이름으로 나눈다.
 */
export function useDragSort(): IDragSort {
  const [drag, setDrag] = React.useState<IDrag | undefined>();
  const live = React.useRef<IDrag | undefined>();
  // 목록마다 가장 최근 렌더의 onMove(끄는 중 상태가 바뀌어도 최신 것으로)
  const moves = React.useRef<{ [list: string]: (from: number, to: number) => void }>({});
  const rows = React.useRef<{ [list: string]: (HTMLElement | null)[] }>({});
  const handles = React.useRef<{ [key: string]: HTMLElement | null }>({});

  const update = (d: IDrag | undefined): void => {
    live.current = d;
    setDrag(d);
  };
  React.useEffect(() => {
    const esc = (e: KeyboardEvent): void => {
      if (e.key === 'Escape' && live.current) update(undefined);
    };
    window.addEventListener('keydown', esc);
    return () => window.removeEventListener('keydown', esc);
  }, []);

  const overAt = (list: string, y: number, from: number): number => {
    const mids = (rows.current[list] || []).map((e) => {
      if (!e) return -Infinity;
      const r = e.getBoundingClientRect();
      return r.top + r.height / 2;
    });
    return dropIndex(mids, y, from);
  };
  const focusAt = (list: string, i: number): void => {
    window.setTimeout(() => {
      const el = handles.current[`${list}:${i}`];
      if (el) el.focus();
    }, 0);
  };

  return {
    handle: (list, i, count, label, onMove) => {
      moves.current[list] = onMove;
      return (
        <span
          ref={(el) => {
            handles.current[`${list}:${i}`] = el;
          }}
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
            update({ list, from: i, over: i, startY: e.clientY, moved: false });
          }}
          onPointerMove={(e) => {
            const d = live.current;
            if (!d || d.list !== list) return;
            if (!d.moved && Math.abs(e.clientY - d.startY) < THRESHOLD) return;
            // 화면 위·아래 끝에 가까우면 조금씩 굴린다(긴 목록)
            if (e.clientY < 40) window.scrollBy(0, -12);
            else if (e.clientY > window.innerHeight - 40) window.scrollBy(0, 12);
            const over = overAt(list, e.clientY, d.from);
            if (over !== d.over || !d.moved) update({ ...d, over, moved: true });
          }}
          onPointerUp={() => {
            const d = live.current;
            update(undefined);
            const fn = moves.current[list];
            if (d && d.moved && d.over !== d.from && fn) fn(d.from, d.over);
          }}
          onPointerCancel={() => update(undefined)}
          onLostPointerCapture={() => live.current && update(undefined)}
          onKeyDown={(e) => {
            const to = e.key === 'ArrowUp' ? i - 1 : e.key === 'ArrowDown' ? i + 1 : -1;
            if (to < 0 || to >= count) return;
            e.preventDefault();
            onMove(i, to);
            focusAt(list, to);
          }}
        >
          {GRIP}
        </span>
      );
    },
    rowRef: (list, i) => (el) => {
      (rows.current[list] || (rows.current[list] = []))[i] = el;
    },
    rowClass: (list, i) => {
      if (!drag || drag.list !== list || !drag.moved) return '';
      if (i === drag.from) return styles.dragFrom;
      if (i !== drag.over || drag.over === drag.from) return '';
      return drag.over < drag.from ? styles.dropAbove : styles.dropBelow;
    }
  };
}
