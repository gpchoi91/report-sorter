import * as React from 'react';
import styles from './ReportSorter.module.scss';

export function Steps({ steps, current }: { steps: string[]; current: number }): React.ReactElement {
  return (
    <ol className={styles.steps} aria-label="진행 단계">
      {steps.map((s, i) => (
        <li
          key={s}
          className={i < current ? styles.stepDone : i === current ? styles.stepNow : undefined}
          aria-current={i === current ? 'step' : undefined}
        >
          <span className={styles.stepNum}>{i < current ? '✓' : i + 1}</span>
          <span className={styles.stepLabel}>{s}</span>
        </li>
      ))}
    </ol>
  );
}
