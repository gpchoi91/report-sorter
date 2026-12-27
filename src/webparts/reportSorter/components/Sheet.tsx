import * as React from 'react';
import styles from './ReportSorter.module.scss';
import { useConfirm } from './Confirm';
import { askDirty } from './useLeaveGuard';

/** 글을 적는 창의 닫기: 적던 글이 있으면(dirty) 버릴지 먼저 묻는다. [닫기 함수(Sheet의 onClose와 '닫기' 단추에), 확인창] */
export function useSheetClose(dirty: boolean, onClose: () => void): [() => void, React.ReactElement] {
  const [ask, el] = useConfirm();
  const close = (): void => {
    if (!dirty) return onClose();
    askDirty(ask)
      .then((ok) => ok && onClose())
      .catch(() => undefined);
  };
  return [close, el];
}

/**
 * 앱 안에 그리는 대화 창(모임 예약·투표 만들기).
 * Fluent 대화상자는 앱 바깥 층에 그려져 어두운 테마 색을 못 받으므로, 앱 안에서 화면 위에 띄운다.
 */
export function Sheet(props: {
  title: React.ReactNode;
  onClose: () => void;
  /** 닫기를 막을 때(보내는 중) */
  busy?: boolean;
  width?: number;
  footer?: React.ReactNode;
  children: React.ReactNode;
}): React.ReactElement {
  const { onClose, busy } = props;
  React.useEffect(() => {
    const key = (e: KeyboardEvent): void => {
      if (e.key !== 'Escape' || busy) return;
      // 창 안에서 띄운 확인창(Fluent 대화상자, 앱 바깥 층)이 열려 있으면 Esc는 그 확인창만 닫는다
      if (document.querySelector('.ms-Layer .ms-Dialog-main')) return;
      onClose();
    };
    // capture 단계: 확인창이 Esc로 닫히기 전에 열려 있는지 본다
    document.addEventListener('keydown', key, true);
    return () => document.removeEventListener('keydown', key, true);
  }, [onClose, busy]);
  return (
    <div
      className={styles.sheetBack}
      onMouseDown={(e) => {
        if (e.target === e.currentTarget && !busy) onClose();
      }}
    >
      <div className={styles.sheet} role="dialog" aria-modal="true" style={props.width ? { maxWidth: props.width } : undefined}>
        <div className={styles.sheetHead}>
          <b>{props.title}</b>
          <span className={styles.spacer} />
          <button type="button" className={styles.ceBtn} aria-label="닫기" title="닫기" disabled={busy} onClick={onClose}>
            ✕
          </button>
        </div>
        <div className={styles.sheetBody}>{props.children}</div>
        {props.footer && <div className={styles.sheetFoot}>{props.footer}</div>}
      </div>
    </div>
  );
}
