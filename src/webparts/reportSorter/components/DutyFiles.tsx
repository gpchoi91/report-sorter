import * as React from 'react';
import { DefaultButton, MessageBar, MessageBarType, PrimaryButton } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { DUTY_FILE, DutyStore, IDutyBook, IDutyKind, IDutyTeacher, dutyFileOf, dutyPool, legacyPart } from '../services/duty';
import { buildDutyTemplate } from '../services/dutyBook';
import { ITeacher } from '../services/teachers';
import { audit } from '../services/audit';
import { saveBlob, XLSX_TYPE } from '../services/download';

/**
 * 지도별 당번표 엑셀 만들기. 1.40까지의 합친 '지도 당번표.xlsx'가 있으면 그 지도 줄·선생님·변경 요청을 옮겨 담는다.
 * full = 세 파일 모두 없을 때(큰 안내), 아니면 빠진 지도만 한 줄로.
 */
export function DutyFilesMaker(props: {
  store: DutyStore;
  teachers: ITeacher[] | undefined;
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
  const [err, setErr] = React.useState<string | undefined>();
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
  const make = async (): Promise<void> => {
    setBusy(true);
    setErr(undefined);
    try {
      for (const k of mine) {
        await store.create(k, await fileFor(k));
        audit('duty', `${legacy ? '당번표 엑셀 나눠 옮기기' : '당번표 엑셀 만들기'} (${k.short})`);
      }
      props.onCreated();
    } catch (e) {
      setErr((e as Error).message);
    } finally {
      setBusy(false);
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
      <MessageBar
        messageBarType={MessageBarType.warning}
        isMultiline
        actions={<PrimaryButton text={label} disabled={busy || !ready} onClick={make} />}
      >
        아직 없는 당번표 엑셀: <b>{names}</b>. 만들어야 이 지도의 당번을 저장할 수 있습니다.
        {err && <div>{err}</div>}
      </MessageBar>
    );
  return (
    <div className={styles.section}>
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
            onClick={async () => saveBlob(new Blob([await fileFor(k)], { type: XLSX_TYPE }), dutyFileOf(k))}
          />
        ))}
      </div>
    </div>
  );
}

/** 지도 칩 안의 '엑셀 열기' 단추(지도 색) */
export function DutyOpenLink(props: { kind: IDutyKind; url?: string }): React.ReactElement {
  const { kind, url } = props;
  if (!url) return <React.Fragment />;
  return (
    <a className={styles.dutyKindOpen} href={url} target="_blank" rel="noreferrer" style={{ color: kind.color, borderColor: kind.color }}>
      📗 {kind.short} 당번표 엑셀 열기
    </a>
  );
}
