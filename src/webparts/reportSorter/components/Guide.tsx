import * as React from 'react';
import { Link } from '@fluentui/react';
import styles from './ReportSorter.module.scss';

const KEY = 'reportSorter.help';

function readOn(): boolean {
  try {
    return localStorage.getItem(KEY) !== 'off';
  } catch {
    return true;
  }
}

/** 설명 켜고 끄기(브라우저에 기억). 처음에는 켜져 있다 */
export function useHelp(): [boolean, (on: boolean) => void] {
  const [on, setOn] = React.useState(readOn);
  React.useEffect(() => {
    const h = (): void => setOn(readOn());
    window.addEventListener('reportSorter.help', h);
    return () => window.removeEventListener('reportSorter.help', h);
  }, []);
  const set = (v: boolean): void => {
    try {
      localStorage.setItem(KEY, v ? 'on' : 'off');
    } catch {
      /* 무시 */
    }
    setOn(v);
    window.dispatchEvent(new Event('reportSorter.help'));
  };
  return [on, set];
}

export function HelpToggle(): React.ReactElement {
  const [on, set] = useHelp();
  return (
    <button type="button" className={styles.navBtn} onClick={() => set(!on)} title={on ? '안내 상자를 숨깁니다' : '안내 상자를 다시 보여 줍니다'}>
      {on ? '🙈' : '💡'} <span className={styles.navText}>{on ? '설명 숨기기' : '설명 보기'}</span>
    </button>
  );
}

/** 단계마다 보여 주는 안내 상자 */
export function Guide({ title, children }: { title: string; children: React.ReactNode }): React.ReactElement | null {
  const [on, set] = useHelp();
  if (!on) return null;
  return (
    <div className={styles.guide} role="note">
      <div className={styles.guideHead}>
        <strong>💡 {title}</strong>
        <Link onClick={() => set(false)}>숨기기</Link>
      </div>
      <div className={styles.guideBody}>{children}</div>
    </div>
  );
}
