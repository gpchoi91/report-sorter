import * as React from 'react';
import { DefaultButton, Dialog, DialogFooter, DialogType, Link, MessageBar, MessageBarType, PrimaryButton, SearchBox, Spinner } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { useLeaveGuard } from './useLeaveGuard';
import { DEFAULT_CONFIG, IAppConfig, IAppData, IPerson } from '../services/config';
import { Graph, friendlyError } from '../services/graph';
import { ITeacher, loadTeacherList, teacherSource, searchTeachers } from '../services/teachers';

interface IProps {
  graph: Graph;
  data: IAppData;
  config: IAppConfig;
  title: string;
  subText: string;
  initial: IPerson[];
  /** 저장할 때 적어도 몇 명 */
  minCount?: number;
  /** 저장 전에 한 번 더 알릴 말(없으면 바로 저장) */
  warn?: (list: IPerson[]) => string | undefined;
  /** 있으면 '새로 들어온 사람에게 채팅으로 알리기' 체크박스를 보인다(기본 켬) */
  notifyLabel?: string;
  /** 이메일 없이 이름만 있는 항목을 칩에서 '⚠ 이메일 없음'으로 구분(관리자 목록) */
  flagNoEmail?: boolean;
  /** 한 분 고르기: 새로 고르면 이미 있는 칩을 바꿔 끼운다(계정 연결 '바꾸기') */
  single?: boolean;
  /** 후보 줄·칩에 이메일(계정)을 함께 보인다(같은 이름 계정 가리기) */
  showEmail?: boolean;
  /** 후보 줄 꼬리표(예: 계정 연결 창의 '이미 연결: 김영수(국어)') */
  tagOf?: (email: string) => string | undefined;
  /** 저장 단추 글(기본 '저장'). 인수인계 요청처럼 바로 바뀌지 않을 때 하는 일을 말한다(R3U-5) */
  saveText?: string;
  /** 누르는 동안 단추 글(기본 '<saveText> 중...', R4U-13: '요청 남기는 중...') */
  busyText?: string;
  /** 경고가 있을 때 단추 글(기본 '그래도 <saveText>'. 좁은 창에서 한 줄에 들어가게 짧게, R4U-13) */
  forceText?: string;
  /** 맨 위 안내 한 줄(예: 이미 남긴 인수인계 요청) */
  notice?: string;
  onSave: (list: IPerson[], notify: boolean) => Promise<void>;
  onDismiss: () => void;
}

/** 선생님을 이름으로 찾아 넣고 빼는 대화상자(담당자 바꾸기 등) */
export function PersonPicker(props: IProps): React.ReactElement {
  const saveText = props.saveText || '저장';
  const { graph, data, config } = props;
  const [list, setList] = React.useState<IPerson[]>(props.initial);
  const [teachers, setTeachers] = React.useState<ITeacher[] | undefined>();
  const [query, setQuery] = React.useState('');
  const [saving, setSaving] = React.useState(false);
  useLeaveGuard(saving);
  const [err, setErr] = React.useState<string | undefined>();
  const [warning, setWarning] = React.useState<string | undefined>();
  const [notify, setNotify] = React.useState(true);
  /** 선생님 목록을 읽지 못함(저장 오류와 나눠 '다시 시도'를 붙인다) */
  const [loadErr, setLoadErr] = React.useState<string | undefined>();
  const [tries, setTries] = React.useState(0);

  React.useEffect(() => {
    const upn = data.me.userPrincipalName || data.me.mail || '';
    setLoadErr(undefined);
    loadTeacherList(graph, teacherSource(config, data.settings, DEFAULT_CONFIG.teacherGroupMail), upn)
      .then(setTeachers)
      .catch((e) => setLoadErr(`선생님 목록을 읽지 못했습니다. ${friendlyError(e)}`));
  }, [graph, data.me, config.teacherGroupMail, data.settings.teacherSource, tries]);

  const min = props.minCount || 0;
  // 이메일 없는 항목은 이름이 같은 선생님이 한 분뿐일 때만 같은 분으로 본다(동명이인, M-23)
  const same = (p: IPerson, t: ITeacher): boolean =>
    p.email ? p.email.toLowerCase() === t.email.toLowerCase() : p.name === t.name && (teachers || []).filter((x) => x.name === t.name).length === 1;
  const found = teachers && query.trim() ? searchTeachers(teachers, query.trim()).slice(0, 8) : [];

  const save = async (): Promise<void> => {
    const w = props.warn ? props.warn(list) : undefined;
    if (w && warning !== w) {
      setWarning(w);
      return;
    }
    setSaving(true);
    setErr(undefined);
    try {
      await props.onSave(list, !!props.notifyLabel && notify);
    } catch (e) {
      setErr(`저장하지 못했습니다. ${friendlyError(e)}`);
    } finally {
      // 창을 닫지 않고 끝난 때(부르는 쪽 확인창에서 '취소')에도 다시 고르거나 닫을 수 있게(R3A-4)
      setSaving(false);
    }
  };

  return (
    <Dialog
      hidden={false}
      onDismiss={() => !saving && props.onDismiss()}
      dialogContentProps={{ type: DialogType.normal, title: props.title, subText: props.subText }}
      modalProps={{ isBlocking: true, className: styles.reqDialog }}
      minWidth={360}
    >
      {props.notice && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline styles={{ root: { marginBottom: 8 } }}>
          {props.notice}
        </MessageBar>
      )}
      <div className={styles.selChips} style={{ marginBottom: 10 }}>
        {list.length === 0 && <span className={styles.muted}>{props.single ? '아직 고르지 않았습니다. 아래에서 찾아 골라 주세요.' : '아무도 없습니다. 아래에서 찾아 넣어 주세요.'}</span>}
        {list.map((p, i) => {
          const bare = !!props.flagNoEmail && !(p.email && p.email.trim());
          return (
            <span
              key={`${i}|${p.email || ''}|${p.name}`}
              className={bare ? `${styles.selChip} ${styles.roleTagBare}` : styles.selChip}
              title={bare ? '이메일이 없어 관리자로 적용되지 않습니다' : undefined}
            >
              <span style={{ whiteSpace: 'normal', overflowWrap: 'anywhere' }}>
                {p.name}
                {props.showEmail && p.email && <span className={styles.muted}> · {p.email}</span>}
              </span>
              {bare && <span className={styles.bareMark}>⚠ 이메일 없음</span>}
              <button
                type="button"
                disabled={saving}
                onClick={() => {
                  setList(list.filter((x) => x !== p));
                  setWarning(undefined);
                }}
                aria-label={`${p.name} 빼기`}
              >
                ✕
              </button>
            </span>
          );
        })}
      </div>
      <SearchBox placeholder="선생님 이름으로 찾기" value={query} onChange={(_, v) => setQuery(v || '')} disabled={!teachers || saving} />
      {!teachers && !loadErr && <Spinner label="선생님 목록을 불러오는 중..." styles={{ root: { marginTop: 8 } }} />}
      <div className={styles.tList}>
        {found.map((t) => {
          const has = list.some((p) => same(p, t));
          return (
            <button
              key={t.id}
              type="button"
              className={styles.tRow}
              disabled={has || saving}
              style={{ border: 0, background: 'none', textAlign: 'left', color: 'inherit', font: 'inherit' }}
              onClick={() => {
                setList(props.single ? [{ name: t.name, email: t.email }] : list.concat({ name: t.name, email: t.email }));
                setQuery('');
                setWarning(undefined);
              }}
            >
              <span className={styles.tName}>
                {has ? '✓ ' : '＋ '}
                {t.name}
              </span>
              <span className={styles.tMeta} style={props.showEmail ? { whiteSpace: 'normal', overflowWrap: 'anywhere' } : undefined}>
                {[t.dept, t.title, props.showEmail ? t.email : ''].filter(Boolean).join(' · ')}
                {props.tagOf && props.tagOf(t.email) && <span className={styles.linkedTag}>{props.tagOf(t.email)}</span>}
              </span>
            </button>
          );
        })}
      </div>
      {list.length < min && <p className={styles.muted}>적어도 {min}명은 있어야 합니다.</p>}
      {props.notifyLabel && (
        <label style={{ display: 'flex', alignItems: 'center', gap: 6, fontSize: 13, margin: '10px 0 4px', cursor: 'pointer' }}>
          <input type="checkbox" checked={notify} disabled={saving} onChange={(e) => setNotify(e.target.checked)} /> {props.notifyLabel}
        </label>
      )}
      {warning && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          {warning} {props.saveText ? '그래도 하려면 아래 단추를 눌러 주세요.' : '그래도 저장하려면 [그래도 저장]을 눌러 주세요.'}
        </MessageBar>
      )}
      {loadErr && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline>
          {loadErr} <Link onClick={() => setTries((n) => n + 1)}>다시 시도</Link>
        </MessageBar>
      )}
      {err && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline>
          {err}
        </MessageBar>
      )}
      <DialogFooter>
        <PrimaryButton
          text={saving ? props.busyText || `${saveText} 중...` : props.saveText ? (warning ? props.forceText || `그래도 ${saveText}` : saveText) : warning ? '그래도 저장' : '저장'}
          disabled={saving || list.length < min}
          onClick={save}
        />
        <DefaultButton text="취소" disabled={saving} onClick={props.onDismiss} />
      </DialogFooter>
    </Dialog>
  );
}
