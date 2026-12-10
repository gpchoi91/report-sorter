import * as React from 'react';
import { MessageBar, MessageBarType, Spinner, SpinnerSize } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IAppConfig, IAppData } from '../services/config';
import { Graph, friendlyError } from '../services/graph';
import { XLSX_TYPE, saveBlob } from '../services/download';
import { audit } from '../services/audit';
import { buildStudentExport } from '../services/studentExport';
import { useConfirm } from './Confirm';

/** 수업·분반 조회 › 📥 전체 재학생 정보 엑셀 받기(1.74.0 사용자 요청) */
export function StudentExportButton(props: { data: IAppData; graph: Graph; config: IAppConfig }): React.ReactElement {
  const [busy, setBusy] = React.useState(false);
  const [msg, setMsg] = React.useState<{ type: MessageBarType; lines: string[] } | undefined>();
  const [ask, askEl] = useConfirm();
  const run = async (): Promise<void> => {
    if (busy) return;
    const ok = await ask(
      '전체 재학생 정보를 엑셀로 내려받습니다.\n• 학번·이름·담임·계정·생년월일·전화번호·동아리·선택 과목이 들어 있습니다.\n• 학생 개인정보이므로 쓰고 나면 지우고, 메신저·메일로 주고받지 않습니다.',
      '엑셀 받기'
    );
    if (!ok) return;
    setBusy(true);
    setMsg(undefined);
    try {
      const r = await buildStudentExport(props.graph, props.config, props.data);
      saveBlob(new Blob([r.buf], { type: XLSX_TYPE }), r.name);
      audit('lookup', '전체 재학생 정보 엑셀 받기', r.count);
      setMsg({ type: r.notes.length ? MessageBarType.warning : MessageBarType.success, lines: [`내려받기 폴더에 '${r.name}' 파일이 생겼습니다(${r.count}명).`, ...r.notes] });
    } catch (e) {
      setMsg({ type: MessageBarType.error, lines: [`엑셀을 만들지 못했습니다. ${friendlyError(e)}`] });
    } finally {
      setBusy(false);
    }
  };
  return (
    <div className={styles.studentExport}>
      {askEl}
      <button type="button" className={styles.folderBtn} disabled={busy} onClick={() => run().catch(() => undefined)} aria-label="전체 재학생 정보 엑셀 내려받기">
        {busy ? '만드는 중…' : '📥 전체 재학생 정보 엑셀 받기'}
      </button>
      {busy && <Spinner size={SpinnerSize.xSmall} label="반별 학생 정보를 모으는 중…" labelPosition="right" styles={{ root: { justifyContent: 'flex-start', marginTop: 4 } }} />}
      {msg && (
        <MessageBar messageBarType={msg.type} isMultiline onDismiss={() => setMsg(undefined)} styles={{ root: { marginTop: 6 }, text: { wordBreak: 'keep-all' } }}>
          {msg.lines.map((l, i) => (
            <div key={i}>{l}</div>
          ))}
        </MessageBar>
      )}
    </div>
  );
}
