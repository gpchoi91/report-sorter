import * as React from 'react';
import styles from './ReportSorter.module.scss';
import { splitDetail } from '../services/errorDetail';

/** 원문(영어일 수 있음)은 접은 '관리자용 자세히' 안에(R5U-12) */
export function DetailFold({ detail }: { detail?: string }): React.ReactElement {
  if (!detail) return <></>;
  return (
    <details>
      <summary>관리자용 자세히</summary>
      <span className={styles.muted}>{detail}</span>
    </details>
  );
}

/** withDetail로 만든 글: 한국어 첫 줄은 그대로, 원문은 접어서 */
export function DetailText({ text }: { text: string }): React.ReactElement {
  const p = splitDetail(text);
  return (
    <>
      {p.text}
      <DetailFold detail={p.detail} />
    </>
  );
}

/**
 * 한 기능 화면에서 예상 못 한 오류가 나도 앱 전체가 하얗게 멈추지 않게.
 * 선생님께는 한국어 안내만, 오류 원문(영어일 수 있음)은 접은 '관리자용 자세히' 안에(R5U-12)
 */
export class ViewBoundary extends React.Component<{ onHome?: () => void; children?: React.ReactNode }, { error?: string }> {
  public state: { error?: string } = {};
  public static getDerivedStateFromError(e: Error): { error: string } {
    return { error: (e && e.message) || String(e) };
  }
  public render(): React.ReactNode {
    if (!this.state.error) return this.props.children;
    return (
      <div className={styles.emptyCard}>
        <div className={styles.emptyIcon}>🛠️</div>
        <h3>이 화면에서 예상하지 못한 문제가 생겼습니다</h3>
        <p>아래 &apos;🔄 다시 열기&apos;를 눌러 보시고, 계속되면 오른쪽 위 📮 오류·개선 요청으로 알려 주세요.</p>
        <DetailFold detail={this.state.error} />
        <div className={styles.emptyBtns}>
          <button type="button" className={styles.folderBtn} onClick={() => this.setState({ error: undefined })}>
            🔄 다시 열기
          </button>
          {this.props.onHome && (
            <button type="button" className={styles.folderBtn} onClick={this.props.onHome}>
              ← 처음 화면
            </button>
          )}
        </div>
      </div>
    );
  }
}
