import * as React from 'react';
import { MessageBar, MessageBarType, Spinner, SpinnerSize } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IAppConfig, IAppData } from '../services/config';
import { Graph, friendlyError } from '../services/graph';
import { XLSX_TYPE, saveBlob } from '../services/download';
import { audit } from '../services/audit';
import { buildStudentExport, exportScope } from '../services/studentExport';
import { permissionWho } from '../services/names';
import { useConfirm } from './Confirm';
import { useSchoolAccounts } from './useSchoolAccounts';

/**
 * 엑셀 받기 결과 막대(R2U-6): 첫 줄은 '내려받기를 시작했습니다'(Teams 데스크톱은 폴더에 생겼는지 알 수 없음),
 * Teams 데스크톱 안내는 둘째 줄. 막대 색은 성공(따로 알릴 것(notes)이 있을 때만 노랑)
 */
export function exportDoneMsg(name: string, count: number, hint: string | undefined, notes: string[]): { type: MessageBarType; lines: string[] } {
  return {
    type: notes.length ? MessageBarType.warning : MessageBarType.success,
    lines: [`'${name}' 파일 내려받기를 시작했습니다(${count}명).`, ...(hint ? [hint] : []), ...notes]
  };
}

/**
 * 수업·분반 조회 › 📥 학생 정보 엑셀 받기(1.74.0 사용자 요청).
 * 생년월일·전화가 들어 있어 앱 관리자는 전교생, 담임은 맡은 반만 받는다(C-1).
 * 받을 수 없는 선생님에게는 단추를 숨긴다(R1U-9). 같은 이름 때문에 담임 반을 정하지 못한 담임만 까닭을 한 줄 보인다
 */
export function StudentExportButton(props: { data: IAppData; graph: Graph; config: IAppConfig }): React.ReactElement {
  const school = useSchoolAccounts();
  // 담임 반 판정은 우리 반 화면과 같게(학교 계정 목록까지 보고, 같은 이름이면 정하지 않음)
  const scope = React.useMemo(() => exportScope(props.config, props.data, permissionWho(props.data, school ? { school } : {})), [props.config, props.data, school]);
  const checking = !!school && school.status === 'loading' && scope.kind === 'none';
  const all = scope.kind === 'all';
  const classText = scope.kind === 'classes' ? scope.classes.map((c) => `${c.grade}학년 ${c.cls}반`).join('·') : '';
  const [busy, setBusy] = React.useState(false);
  const [msg, setMsg] = React.useState<{ type: MessageBarType; lines: string[] } | undefined>();
  const [ask, askEl] = useConfirm();
  // 담임 반을 확인하는 동안에는 아무것도 그리지 않는다(모든 선생님께 단추가 잠깐 보였다 사라지지 않게, R2U-6)
  if (checking) return <></>;
  if (scope.kind === 'none') return scope.homonym ? <p className={styles.muted}>{scope.why}</p> : <></>;
  const run = async (): Promise<void> => {
    if (busy) return;
    const ok = await ask(
      `${all ? '전체 재학생' : `${classText} 학생`} 정보를 엑셀로 내려받습니다.\n• 학번·이름·담임·계정·생년월일·전화번호·동아리·선택 과목이 들어 있습니다.\n• 학생 개인정보이므로 쓰고 나면 지우고, 메신저·메일로 주고받지 않습니다.`,
      '엑셀 받기'
    );
    if (!ok) return;
    setBusy(true);
    setMsg(undefined);
    try {
      const r = await buildStudentExport(props.graph, props.config, props.data, undefined, scope);
      const hint = saveBlob(new Blob([r.buf], { type: XLSX_TYPE }), r.name, { note: false });
      audit('lookup', all ? '전체 재학생 정보 엑셀 받기' : '우리 반 학생 정보 엑셀 받기', r.count);
      setMsg(exportDoneMsg(r.name, r.count, hint, r.notes));
    } catch (e) {
      setMsg({ type: MessageBarType.error, lines: [`엑셀을 만들지 못했습니다. ${friendlyError(e)}`] });
    } finally {
      setBusy(false);
    }
  };
  return (
    <div className={styles.studentExport}>
      {askEl}
      <button
        type="button"
        className={styles.folderBtn}
        disabled={busy}
        onClick={() => run().catch(() => undefined)}
        aria-busy={busy || undefined}
        aria-label={busy ? undefined : all ? '전체 재학생 정보 엑셀 내려받기' : `${classText} 학생 정보 엑셀 내려받기`}
      >
        {busy ? '만드는 중…' : all ? '📥 전체 재학생 정보 엑셀 받기' : `📥 우리 반(${classText}) 학생 정보 엑셀 받기`}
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
