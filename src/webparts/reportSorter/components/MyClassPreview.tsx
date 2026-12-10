import * as React from 'react';
import styles from './ReportSorter.module.scss';
import { AppComboBox } from './Combo';
import { safeChatHtml } from './safeHtml';

/** 받는 분 한 명에게 갈 메시지 */
export interface IChatPreviewItem {
  key: string;
  name: string;
  /** 보낼 HTML 그대로(보내는 곳과 같은 함수로 만든 것) */
  html: string;
  /** 이름 뒤 꼬리('(동아리)' 등) */
  note?: string;
}

/**
 * 우리 반 채팅 미리 보기: 받는 분마다 내용이 다르면 고르기 칸으로 한 분씩 본다.
 * 보낼 때 쓰는 HTML을 그대로 보여 주므로(같은 함수) 미리 보기와 실제 채팅이 어긋나지 않는다.
 */
export function ChatPreview(props: { from: string; items: IChatPreviewItem[]; title?: string; same?: boolean; student?: boolean }): React.ReactElement | null {
  const { items } = props;
  const title = props.student ? '학생' : '선생님';
  const unit = props.student ? '명' : '분';
  const [key, setKey] = React.useState<string | undefined>();
  if (!items.length) return null;
  const cur = items.find((x) => x.key === key) || items[0];
  const many = items.length > 1 && !props.same;
  return (
    <div className={styles.myClassPreview} role="group" aria-label="보낼 채팅 미리 보기">
      <div className={styles.row} style={{ alignItems: 'center', flexWrap: 'wrap', gap: 8 }}>
        <b>👀 {props.title || '미리 보기'}</b>
        <span className={styles.muted}>
          {props.same && items.length > 1 ? `${items.length}${unit} 모두 같은 내용을 받습니다.` : `${cur.name} ${title}이 받는 모습`}
        </span>
      </div>
      {many && (
        <AppComboBox
          label={`${props.student ? '받는 학생' : '받는 분'} 고르기 (${items.length}${unit}, ${props.student ? '학생' : '받는 분'}마다 내용이 다릅니다)`}
          selectedKey={cur.key}
          options={items.map((x) => ({ key: x.key, text: `${x.name}${x.note ? ` ${x.note}` : ''}` }))}
          onChange={(_, o) => o && setKey(String(o.key))}
          styles={{ root: { maxWidth: 360 } }}
        />
      )}
      <div className={styles.chatBubble}>
        <div className={styles.chatFrom}>
          <span className={styles.avatar}>{props.from.slice(0, 1)}</span>
          {props.from} → {props.same && items.length > 1 ? `${items.length}${unit}` : cur.name}
        </div>
        <div className={styles.chatPreviewBody} dangerouslySetInnerHTML={{ __html: safeChatHtml(cur.html) }} />
      </div>
    </div>
  );
}
