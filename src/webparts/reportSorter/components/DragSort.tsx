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

/** 가장 가까운 세로 스크롤 부모(없으면 창 전체) */
function scrollParent(el: HTMLElement | null): HTMLElement | undefined {
  for (let n = el ? el.parentElement : null; n && n !== document.body; n = n.parentElement) {
    const oy = window.getComputedStyle(n).overflowY;
    if ((oy === 'auto' || oy === 'scroll') && n.scrollHeight - n.clientHeight > 1) return n;
  }
  return undefined;
}

/** 가장자리에서 이만큼 안쪽이면 자동으로 굴린다 */
const EDGE = 48;

/**
 * 끌어서 순서 바꾸기(마우스·터치 모두: Pointer Events). 한 화면에 목록이 여럿이면 list 이름으로 나눈다.
 */
export function useDragSort(): IDragSort {
  const [drag, setDrag] = React.useState<IDrag | undefined>();
  const live = React.useRef<IDrag | undefined>();
  // 목록마다 가장 최근 렌더의 onMove(끄는 중 상태가 바뀌어도 최신 것으로)
  const moves = React.useRef<{ [list: string]: (from: number, to: number) => void }>({});
  const counts = React.useRef<{ [list: string]: number }>({});
  const rows = React.useRef<{ [list: string]: (HTMLElement | null)[] }>({});
  const handles = React.useRef<{ [key: string]: HTMLElement | null }>({});
  // 자동 스크롤: 마지막 손가락 높이, 굴릴 곳, 잡은 손잡이
  const lastY = React.useRef(0);
  const scroller = React.useRef<HTMLElement | undefined>();
  const grabbed = React.useRef<{ el: Element; id: number } | undefined>();
  const raf = React.useRef(0);
  const timer = React.useRef(0);

  const stopLoop = (): void => {
    if (raf.current) window.cancelAnimationFrame(raf.current);
    raf.current = 0;
  };
  const update = (d: IDrag | undefined): void => {
    live.current = d;
    setDrag(d);
    if (!d) {
      stopLoop();
      const g = grabbed.current;
      grabbed.current = undefined;
      if (g) {
        try {
          if (g.el.hasPointerCapture(g.id)) g.el.releasePointerCapture(g.id);
        } catch {
          /* 무시 */
        }
      }
    }
  };
  React.useEffect(() => {
    // 끄는 중 Esc = 끌기만 취소(창·패널이 같이 닫히지 않게 먼저 잡는다)
    const esc = (e: KeyboardEvent): void => {
      if (e.key === 'Escape' && live.current) {
        e.stopPropagation();
        e.preventDefault();
        update(undefined);
      }
    };
    window.addEventListener('keydown', esc, true);
    return () => {
      window.removeEventListener('keydown', esc, true);
      stopLoop();
      window.clearTimeout(timer.current);
    };
  }, []);

  const overAt = (list: string, y: number, from: number): number => {
    const n = counts.current[list] ?? 0;
    // 사라진 줄(null)은 아래에 있는 것으로(위 줄 수에 안 셈)
    const boxes = (rows.current[list] || []).slice(0, n).map((e) => (e ? e.getBoundingClientRect() : undefined));
    const shown = boxes.filter((b): b is DOMRect => !!b && b.height > 0);
    if (shown.length) {
      // 목록 밖으로 한 줄 넘게 벗어나면(다른 목록 위 등) 옮기지 않는다
      const top = Math.min(...shown.map((b) => b.top));
      const bottom = Math.max(...shown.map((b) => b.bottom));
      const h = 2 * (shown[0].height || 30);
      if (y < top - h || y > bottom + h) return from;
    }
    const mids = boxes.map((b) => (b ? b.top + b.height / 2 : Infinity));
    return Math.min(dropIndex(mids, y, from), Math.max(0, n - 1));
  };
  // 가장자리에 머물러 있어도 계속 굴리고, 굴린 만큼 놓을 자리도 다시 계산
  const loop = (): void => {
    raf.current = 0;
    const d = live.current;
    if (!d || !d.moved) return;
    const box = scroller.current;
    const top = box ? Math.max(0, box.getBoundingClientRect().top) : 0;
    const bottom = box ? Math.min(window.innerHeight, box.getBoundingClientRect().bottom) : window.innerHeight;
    const y = lastY.current;
    const step = y < top + EDGE ? -Math.ceil((top + EDGE - y) / 4) : y > bottom - EDGE ? Math.ceil((y - bottom + EDGE) / 4) : 0;
    if (step) {
      if (box) box.scrollTop += step;
      else window.scrollBy(0, step);
      const over = overAt(d.list, y, d.from);
      if (over !== d.over) update({ ...d, over });
      raf.current = window.requestAnimationFrame(loop);
    }
  };
  const focusAt = (list: string, i: number): void => {
    window.clearTimeout(timer.current);
    timer.current = window.setTimeout(() => {
      const el = handles.current[`${list}:${i}`];
      if (el) el.focus();
    }, 0);
  };

  return {
    handle: (list, i, count, label, onMove) => {
      moves.current[list] = onMove;
      // 줄 수가 바뀌면(지우기·다른 기능으로 바꾸기·다시 읽기) 남은 위치 기록을 자르고, 끄는 중이면 취소
      if (counts.current[list] !== count) {
        counts.current[list] = count;
        const r = rows.current[list];
        if (r && r.length > count) r.length = count;
        if (live.current && live.current.list === list) {
          window.clearTimeout(timer.current);
          timer.current = window.setTimeout(() => {
            if (live.current && live.current.list === list && counts.current[list] === count) update(undefined);
          }, 0);
        }
      }
      return (
        <span
          ref={(el) => {
            handles.current[`${list}:${i}`] = el;
          }}
          role="button"
          tabIndex={0}
          className={styles.dragHandle}
          title="끌어서 순서 바꾸기"
          aria-label={`${label}, ${count}개 중 ${i + 1}번째. 끌거나 위·아래 화살표로 순서 바꾸기`}
          aria-keyshortcuts="ArrowUp ArrowDown"
          onPointerDown={(e) => {
            if (e.button !== 0 || !e.isPrimary) return;
            e.preventDefault();
            // 입력 중이던 칸에서 손을 떼게(한글 조합 글자가 다른 줄로 가지 않게)
            const act = document.activeElement as HTMLElement | null;
            if (act && act !== e.currentTarget && typeof act.blur === 'function') act.blur();
            (e.currentTarget as HTMLElement).focus();
            try {
              e.currentTarget.setPointerCapture(e.pointerId);
              grabbed.current = { el: e.currentTarget, id: e.pointerId };
            } catch {
              /* 무시 */
            }
            scroller.current = scrollParent(e.currentTarget as HTMLElement);
            lastY.current = e.clientY;
            update({ list, from: i, over: i, startY: e.clientY, moved: false });
          }}
          onPointerMove={(e) => {
            const d = live.current;
            if (!d || d.list !== list || !e.isPrimary) return;
            lastY.current = e.clientY;
            if (!d.moved && Math.abs(e.clientY - d.startY) < THRESHOLD) return;
            const over = overAt(list, e.clientY, d.from);
            if (over !== d.over || !d.moved) update({ ...d, over, moved: true });
            if (!raf.current) raf.current = window.requestAnimationFrame(loop);
          }}
          onPointerUp={(e) => {
            if (!e.isPrimary) return;
            const d0 = live.current;
            // 휠로 굴렸거나 다시 그려졌을 수 있으니 놓는 순간 자리를 다시 계산
            const d = d0 && d0.list === list && d0.moved ? { ...d0, over: overAt(list, e.clientY, d0.from) } : d0;
            update(undefined);
            const fn = moves.current[list];
            if (d && d.list === list && d.moved && d.over !== d.from && fn) fn(d.from, d.over);
          }}
          onPointerCancel={() => update(undefined)}
          onLostPointerCapture={() => live.current && update(undefined)}
          onKeyDown={(e) => {
            if ((e.key !== 'ArrowUp' && e.key !== 'ArrowDown') || e.altKey || e.ctrlKey || e.metaKey) return;
            e.preventDefault(); // 맨 끝에서도 페이지가 굴러가지 않게
            const to = e.key === 'ArrowUp' ? i - 1 : i + 1;
            if (to < 0 || to >= count) return;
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
