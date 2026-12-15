import * as React from 'react';
import styles from './ReportSorter.module.scss';

/** 열 수 없는 주소에 붙이는 글(R2U-19: 놀라지 않게, 할 일이 보이게. 마우스를 올리지 않아도 보임) */
export const BAD_LINK_NOTE = '열 수 없는 주소 · 보낸 분께 알려 주세요';

/**
 * 주소가 https가 아니라 열지 않는 파일·링크를 단추가 아닌 흐린 글로 보인다(R1U-14·R2U-19).
 * 채팅 파일·카드 단추·회람 첨부가 같은 모양·같은 글을 쓴다
 */
export function BlockedLink(p: { icon?: string; name: string; extra?: string; fontSize?: number }): React.ReactElement {
  return (
    <span className={styles.muted} style={{ fontSize: p.fontSize || 12 }}>
      {p.icon ? `${p.icon} ` : ''}
      {p.name}
      {p.extra ? ` ${p.extra}` : ''} ({BAD_LINK_NOTE})
    </span>
  );
}
