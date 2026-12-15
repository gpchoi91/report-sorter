import * as React from 'react';
import { DefaultButton } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { Graph, friendlyError } from '../services/graph';
import { IAppData } from '../services/config';
import { USER_SETTINGS_DIR, deleteOldVersionsIn } from '../services/store';
import { USER_VERSIONS_ASK, USER_VERSIONS_BUTTON, userVersionsResultText } from '../services/savedMsgs';
import { audit } from '../services/audit';
import { useConfirm } from './Confirm';

/** 파일·연결 › 앱 설정 폴더: 선생님 설정 파일들의 지난 판 한 번에 지우기(관리자, R3F-16) */
export function UserVersionsClean(props: { graph: Graph; data: IAppData }): React.ReactElement {
  const [ask, askEl] = useConfirm();
  const [st, setSt] = React.useState<{ busy?: string; ok?: boolean; text?: string }>({});
  const run = async (): Promise<void> => {
    if (st.busy || !(await ask(USER_VERSIONS_ASK, '지난 판 지우기'))) return;
    setSt({ busy: '지난 판을 지우는 중…' });
    try {
      const r = await deleteOldVersionsIn(props.graph, props.data.settingsLoc, USER_SETTINGS_DIR, (n, total) => setSt({ busy: `지난 판을 지우는 중… (${n}/${total})` }));
      setSt(userVersionsResultText(r));
      audit('admin', '사용자 설정 지난 판 정리', r.done);
    } catch (e) {
      setSt({ ok: false, text: `사용자 설정 폴더를 읽지 못했습니다. ${friendlyError(e)}` });
    }
  };
  return (
    <div style={{ marginTop: 6 }}>
      <DefaultButton text={st.busy ? '지우는 중…' : USER_VERSIONS_BUTTON} disabled={!!st.busy} onClick={() => run().catch(() => undefined)} />
      {(st.busy || st.text) && (
        <div className={st.busy ? styles.muted : st.ok ? styles.okText : styles.badText} role="status">
          {st.busy || st.text}
        </div>
      )}
      {askEl}
    </div>
  );
}
