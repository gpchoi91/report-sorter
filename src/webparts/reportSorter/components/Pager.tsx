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
