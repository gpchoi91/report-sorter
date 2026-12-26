import * as React from 'react';
import styles from './ReportSorter.module.scss';

/** 긴 표의 한 쪽 줄 수 */
export const PAGE_ROWS = 20;
/** 한 번에 보이는 쪽 번호 수(휴대폰 390px에서 ‹ ›와 함께 한 줄에 들어가는 수) */
export const PAGE_NUMS = 8;

/** 모두 몇 쪽인지(빈 표도 1쪽) */
export function pageCount(total: number, size: number = PAGE_ROWS): number {
  return Math.max(1, Math.ceil(total / size));
}

/** page쪽(1부터)의 줄들. 줄이 줄어 그 쪽이 없어졌으면 마지막 쪽 */
export function pageRows<T>(rows: T[], page: number, size: number = PAGE_ROWS): T[] {
  const n = Math.min(Math.max(1, page), pageCount(rows.length, size));
  return rows.slice((n - 1) * size, n * size);
}

/** page쪽이 든 번호 묶음(1~8, 9~16, …) */
export function pageGroup(page: number, pages: number, nums: number = PAGE_NUMS): number[] {
  const from = Math.floor((Math.min(Math.max(1, page), pages) - 1) / nums) * nums + 1;
  const out: number[] = [];
  for (let n = from; n < from + nums && n <= pages; n++) out.push(n);
  return out;
}

/** 여러 쪽이면 꼭 봐야 할 줄(hit)을 앞으로(뒤쪽에 묻히지 않게). 한 쪽이면 그대로 */
export function pageFirst<T>(rows: T[], hit: (r: T) => boolean): T[] {
  return pageCount(rows.length) > 1 ? rows.filter(hit).concat(rows.filter((r) => !hit(r))) : rows;
}

/** 표 아래 쪽 번호. ‹ ›는 앞·뒤 번호 묶음으로 넘긴다. 한 쪽뿐이면 보이지 않는다 */
export function Pager(p: { page: number; pages: number; onPage: (page: number) => void; label: string }): React.ReactElement | null {
  if (p.pages <= 1) return null;
  const nums = pageGroup(p.page, p.pages);
  const first = nums[0];
  const last = nums[nums.length - 1];
  return (
    <nav className={styles.pager} aria-label={p.label}>
      <button type="button" className={styles.pageBtn} aria-label="앞 번호 보기" title="앞 번호 보기" disabled={first <= 1} onClick={() => p.onPage(first - 1)}>
        ‹
      </button>
      {nums.map((n) => (
        <button
          key={n}
          type="button"
          className={`${styles.pageBtn} ${n === p.page ? styles.pageOn : ''}`}
          aria-label={`${n}쪽`}
          aria-current={n === p.page ? 'page' : undefined}
          onClick={() => p.onPage(n)}
        >
          {n}
        </button>
      ))}
      <button type="button" className={styles.pageBtn} aria-label="뒤 번호 보기" title="뒤 번호 보기" disabled={last >= p.pages} onClick={() => p.onPage(last + 1)}>
        ›
      </button>
    </nav>
  );
}

/**
 * 긴 표를 쪽으로 나눠 그린다: children에 그 쪽의 줄을 주고, 표 아래에 쪽 번호를 단다.
 * 거르기·차례(reset)가 바뀌면 1쪽으로. 줄이 줄어 그 쪽이 없어지면 마지막 쪽.
 * picked: 고르기 체크가 있는 표에서 고른 줄인지(안 보이는 쪽에 고른 수를 표 아래에 알림)
 */
export function PagedRows<T>(p: { rows: T[]; label: string; reset?: string; picked?: (r: T) => boolean; children: (rows: T[]) => React.ReactNode }): React.ReactElement {
  const [at, setAt] = React.useState<{ page: number; reset?: string }>({ page: 1, reset: p.reset });
  const box = React.useRef<HTMLDivElement>(null);
  const pages = pageCount(p.rows.length);
  const page = at.reset === p.reset ? Math.min(at.page, pages) : 1;
  const now = pageRows(p.rows, page);
  const away = p.picked && pages > 1 ? p.rows.filter(p.picked).length - now.filter(p.picked).length : 0;
  // 쪽을 넘겼는데 표 머리가 화면 위로 지나가 있으면 머리가 보이게
  React.useEffect(() => {
    const el = box.current;
    if (el && el.scrollIntoView && el.getBoundingClientRect().top < 0) el.scrollIntoView({ block: 'start' });
  }, [at]);
  return (
    <div ref={box}>
      {p.children(now)}
      {away > 0 && <p className={styles.muted} style={{ margin: '6px 0 0' }}>다른 쪽에 고른 것이 {away}개 더 있습니다.</p>}
      <Pager page={page} pages={pages} onPage={(n) => setAt({ page: n, reset: p.reset })} label={p.label} />
    </div>
  );
}
