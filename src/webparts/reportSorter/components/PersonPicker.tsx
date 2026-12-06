import * as React from 'react';
import { DefaultButton, Dialog, DialogFooter, DialogType, MessageBar, MessageBarType, PrimaryButton, SearchBox, Spinner } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { DEFAULT_CONFIG, IAppConfig, IAppData, IPerson } from '../services/config';
import { Graph } from '../services/graph';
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
  onSave: (list: IPerson[], notify: boolean) => Promise<void>;
  onDismiss: () => void;
}

/** 선생님을 이름으로 찾아 넣고 빼는 대화상자(담당자 바꾸기 등) */
export function PersonPicker(props: IProps): React.ReactElement {
  const { graph, data, config } = props;
  const [list, setList] = React.useState<IPerson[]>(props.initial);
  const [teachers, setTeachers] = React.useState<ITeacher[] | undefined>();
  const [query, setQuery] = React.useState('');
  const [saving, setSaving] = React.useState(false);
  const [err, setErr] = React.useState<string | undefined>();
  const [warning, setWarning] = React.useState<string | undefined>();
  const [notify, setNotify] = React.useState(true);

  React.useEffect(() => {
    const upn = data.me.userPrincipalName || data.me.mail || '';
    loadTeacherList(graph, teacherSource(config, data.settings, DEFAULT_CONFIG.teacherGroupMail), upn)
    .then(setTeachers)
      .catch((e) => setErr(`선생님 목록을 읽지 못했습니다: ${(e as Error).message}`));
  }, [graph, data.me, config.teacherGroupMail, data.settings.teacherSource]);

  const min = props.minCount || 0;
  const same = (p: IPerson, t: ITeacher): boolean => (p.email ? p.email.toLowerCase() === t.email.toLowerCase() : p.name === t.name);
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
      setErr(`저장하지 못했습니다: ${(e as Error).message}`);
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
      <div className={styles.selChips} style={{ marginBottom: 10 }}>
        {list.length === 0 && <span className={styles.muted}>아무도 없습니다. 아래에서 찾아 넣어 주세요.</span>}
        {list.map((p) => (
          <span key={p.email || p.name} className={styles.selChip}>
            {p.name}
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
        ))}
      </div>
      <SearchBox placeholder="선생님 이름으로 찾기" value={query} onChange={(_, v) => setQuery(v || '')} disabled={!teachers || saving} />
      {!teachers && !err && <Spinner label="선생님 목록을 불러오는 중..." styles={{ root: { marginTop: 8 } }} />}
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
                setList(list.concat({ name: t.name, email: t.email }));
                setQuery('');
                setWarning(undefined);
              }}
            >
              <span className={styles.tName}>
                {has ? '✓ ' : '＋ '}
                {t.name}
              </span>
              <span className={styles.tMeta}>{[t.dept, t.title].filter(Boolean).join(' · ')}</span>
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
          {warning} 그래도 저장하려면 한 번 더 [저장]을 누르세요.
        </MessageBar>
      )}
      {err && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline>
          {err}
        </MessageBar>
      )}
      <DialogFooter>
        <PrimaryButton text={saving ? '저장 중...' : '저장'} disabled={saving || list.length < min} onClick={save} />
        <DefaultButton text="취소" disabled={saving} onClick={props.onDismiss} />
      </DialogFooter>
    </Dialog>
  );
}
