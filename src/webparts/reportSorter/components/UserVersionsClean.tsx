import * as React from 'react';
import { DefaultButton } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { useLeaveGuard } from './useLeaveGuard';
import { Graph, friendlyError } from '../services/graph';
import { IAppData } from '../services/config';
import { USER_SETTINGS_DIR, deleteOldVersionsIn } from '../services/store';
import { USER_VERSIONS_BUTTON, USER_VERSIONS_WHEN, VersionsLevel, userVersionsAsk, userVersionsResultText } from '../services/savedMsgs';
import { audit } from '../services/audit';
import { useConfirm } from './Confirm';

/** 결과 글 색: 다 됨 초록, 일부 못 지움 노랑(할 일), 하나도 못 지움·읽기 실패 빨강(R4U-5) */
const LEVEL_CLASS: Record<VersionsLevel, string> = { ok: styles.okText, warn: styles.trWarnText, err: styles.badText };

/**
 * 파일·연결 › 앱 설정 폴더: 선생님 설정 파일들의 지난 버전 한 번에 지우기(관리자, R3F-16).
 * R4U-5: 진행(몇 번째 파일)은 화면에만 보이고(읽어 주지 않음), 끝난 결과만 상태 칸이 한 번 읽는다. 상태 칸은 늘 그려 둔다
 */
export function UserVersionsClean(props: { graph: Graph; data: IAppData }): React.ReactElement {
  const [ask, askEl] = useConfirm();
  const [busy, setBusy] = React.useState<string | undefined>();
  useLeaveGuard(!!busy);
  const [res, setRes] = React.useState<{ level: VersionsLevel; text: string } | undefined>();
  const run = async (): Promise<void> => {
    if (busy || !(await ask(userVersionsAsk(props.graph.canAskScopes), '지난 버전 지우기'))) return;
    setRes(undefined);
    setBusy('지난 버전을 지우는 중…');
    try {
      const r = await deleteOldVersionsIn(props.graph, props.data.settingsLoc, USER_SETTINGS_DIR, (n, total) => setBusy(`지난 버전을 지우는 중… (${n}/${total})`));
      const t = userVersionsResultText(r);
      setRes({ level: t.level, text: t.text });
      audit('admin', '사용자 설정 지난 버전 정리', r.done);
    } catch (e) {
      setRes({ level: 'err', text: `사용자 설정 폴더를 읽지 못했습니다. ${friendlyError(e)}` });
    } finally {
      setBusy(undefined);
    }
  };
  return (
    <div style={{ marginTop: 6 }}>
      <DefaultButton text={busy ? '지우는 중…' : USER_VERSIONS_BUTTON} disabled={!!busy} onClick={() => run().catch(() => undefined)} />
      <div className={styles.muted}>{USER_VERSIONS_WHEN}</div>
      {busy && (
        <div className={styles.muted} aria-live="off">
          {busy}
        </div>
      )}
      <div className={res ? LEVEL_CLASS[res.level] : undefined} role="status">
        {res ? res.text : ''}
      </div>
      {askEl}
    </div>
  );
}
