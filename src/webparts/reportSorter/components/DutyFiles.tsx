import * as React from 'react';
import { DefaultButton, MessageBar, MessageBarType, PrimaryButton } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { useLeaveGuard } from './useLeaveGuard';
import { DUTY_FILE, DutyStore, IDutyBook, IDutyKind, IDutyTeacher, dutyFileOf, dutyPool, legacyPart } from '../services/duty';
import { buildDutyTemplate } from '../services/dutyBook';
import { ITeacher } from '../services/teachers';
import { audit } from '../services/audit';
import { saveBlob, XLSX_TYPE } from '../services/download';
import { friendlyError } from '../services/graph';
import { safeUrl } from '../services/safeUrl';
import { useConfirm } from './Confirm';
import { ExternalLink } from './ExternalLink';

/** 넣을 선생님 명단이 비었을 때 묻는 말(R2U-12: 같은 단추를 두 번 누르게 하지 않고 확인 창으로) */
export const EMPTY_POOL_ASK =
  "넣을 선생님 명단이 비어 있습니다. '선생님' 시트가 빈 당번표를 만들까요?\n• 나중에 당번 정하기 › 👥 이 지도 선생님에서 채울 수 있습니다.";

/**
 * 지도별 당번표 엑셀 만들기. 1.40까지의 합친 '지도 당번표.xlsx'가 있으면 그 지도 줄·선생님·변경 요청을 옮겨 담는다.
 * full = 세 파일 모두 없을 때(큰 안내), 아니면 빠진 지도만 한 줄로.
 */
export function DutyFilesMaker(props: {
  store: DutyStore;
  teachers: ITeacher[] | undefined;
  /** 선생님 명단을 읽지 못한 까닭(있으면 빈 '선생님' 시트로 만들지 않게 막음, D-12) */
  teacherErr?: string;
  /** 없는 지도 */
  missing: IDutyKind[];
  /** 내가 만들 수 있는 지도(담당자·관리자) */
  canMake: IDutyKind[];
  full: boolean;
  onCreated: () => void;
}): React.ReactElement {
  const { store, missing } = props;
  const [legacy, setLegacy] = React.useState<IDutyBook | null | undefined>();
  const [busy, setBusy] = React.useState(false);
  useLeaveGuard(busy);
  const [err, setErr] = React.useState<string | undefined>();
  /** 선생님 명단이 비었으면 만들기 전에 확인 창으로 묻는다(D-12, R2U-12) */
  const [ask, askEl] = useConfirm();
  const mine = missing.filter((k) => props.canMake.indexOf(k) >= 0);
  React.useEffect(() => {
    if (!mine.length) return;
    store
      .loadLegacy()
      .then((b) => setLegacy(b || null))
      .catch(() => setLegacy(null));
  }, [store, mine.length]);
  const pool = (): IDutyTeacher[] => dutyPool(props.teachers || []).map((t) => ({ name: t.name, email: t.email }));
  const fileFor = (k: IDutyKind): Promise<ArrayBuffer> => {
    if (legacy) {
      const part = legacyPart(legacy, k);
      return buildDutyTemplate(part.teachers.length ? part.teachers : pool(), k, part);
    }
    return buildDutyTemplate(pool(), k);
  };
  /** 새로 넣을 선생님이 없음(예전 파일에서 옮기는 지도는 그 명단을 쓰므로 빼고 셈) */
  const emptyPool = !pool().length && mine.some((k) => !legacy || !legacyPart(legacy, k).teachers.length);
  const make = async (): Promise<void> => {
    if (props.teacherErr) {
      setErr(`선생님 명단을 읽지 못해 만들지 않았습니다(${props.teacherErr}). 위 '다시 시도'를 누른 뒤 만들어 주세요.`);
      return;
    }
    if (emptyPool && !(await ask(EMPTY_POOL_ASK, '빈 명단으로 만들기', { cancelText: '만들지 않기' }))) return;
    setBusy(true);
    setErr(undefined);
    try {
      for (const k of mine) {
        await store.create(k, await fileFor(k));
        audit('duty', `${legacy ? '당번표 엑셀 나눠 옮기기' : '당번표 엑셀 만들기'} (${k.short})`);
      }
      props.onCreated();
    } catch (e) {
      setErr(friendlyError(e));
    } finally {
      setBusy(false);
    }
  };
  const download = async (k: IDutyKind): Promise<void> => {
    setErr(undefined);
    try {
      saveBlob(new Blob([await fileFor(k)], { type: XLSX_TYPE }), dutyFileOf(k));
    } catch (e) {
      setErr(`서식을 만들지 못했습니다(${friendlyError(e)}).`);
    }
  };

  if (!mine.length) {
    if (!props.full) return <React.Fragment />;
    return <MessageBar messageBarType={MessageBarType.info}>아직 당번표가 준비되지 않았습니다. 담당 선생님이 당번을 정하면 여기에 보입니다.</MessageBar>;
  }
  const names = mine.map((k) => dutyFileOf(k)).join(', ');
  const ready = props.teachers !== undefined && legacy !== undefined;
  const label = busy ? '만드는 중...' : legacy ? `${mine.length}개로 나눠 옮기기` : `${mine.length}개 만들기`;
  if (!props.full)
    return (
      <>
        {askEl}
        <MessageBar
          messageBarType={MessageBarType.warning}
          isMultiline
          actions={<PrimaryButton text={label} disabled={busy || !ready} onClick={make} />}
        >
          아직 없는 당번표 엑셀: <b>{names}</b>. 만들어야 이 지도의 당번을 저장할 수 있습니다.
          {err && <div>{err}</div>}
        </MessageBar>
      </>
    );
  return (
    <div className={styles.section}>
      {askEl}
      <h3 className={styles.h3}>당번표 엑셀이 아직 없습니다</h3>
      <p>
        지도마다 엑셀을 하나씩 앱 설정 폴더에 만듭니다: <b>{names}</b>. 한 줄이 한 선생님의 당번(날짜·지도·자리·선생님)이라 자리 수를 바꿔도 엑셀 열을 고칠 필요가 없고, 선생님별 당번 횟수를 자동으로 셉니다.
      </p>
      <ul className={styles.muted} style={{ fontSize: 13 }}>
        <li>당번표: 날짜 · 요일 · 지도 · 자리 · 선생님 · 비고 (그 지도 당번만)</li>
        <li>선생님: 그 지도에 들어가는 선생님 이름 · 이메일 · 횟수(처음엔 교사 계정 t000@ {props.teachers ? `${dutyPool(props.teachers).length}명` : '불러오는 중'} 모두, 당번 정하기 › 👥 이 지도 선생님에서 고침)</li>
        <li>변경 요청: 앱이 요청과 수락·거절을 기록</li>
      </ul>
      {legacy && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline>
          예전에 쓰던 <b>{DUTY_FILE}</b>이 있습니다. 그 안의 당번·지도별 선생님·변경 요청을 지도별 엑셀로 나눠 옮깁니다. 예전 파일은 지우지 않고 그대로 둡니다(옮긴 뒤엔 앱이 쓰지 않습니다).
        </MessageBar>
      )}
      {err && <MessageBar messageBarType={MessageBarType.error}>{err}</MessageBar>}
      <div className={styles.ccSummary}>
        <PrimaryButton text={label} disabled={busy || !ready} onClick={make} />
        {mine.map((k) => (
          <DefaultButton
            key={k.key}
            text={`${k.short} 서식 내려받기`}
            disabled={!ready}
            onClick={() => download(k)}
          />
        ))}
      </div>
    </div>
  );
}

/** 지도 칩 안의 '엑셀 열기' 단추(지도 색) */
export function DutyOpenLink(props: { kind: IDutyKind; url?: string }): React.ReactElement {
  const { kind } = props;
  // 설정에 적힌 주소라 링크로 그리기 전에 검사한다(javascript: 같은 주소 막기)
  const url = safeUrl(props.url);
  if (!url) return <React.Fragment />;
  return (
    <ExternalLink className={styles.dutyKindOpen} href={url} style={{ color: kind.color, borderColor: kind.color }}>
      📗 {kind.short} 당번표 엑셀 열기
    </ExternalLink>
  );
}
