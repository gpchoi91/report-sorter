import * as React from 'react';
import { DefaultButton, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { DEFAULT_CONFIG, IAppConfig, IAppData, IAppSettings, IPerson, ISubjectSetting, saveSettingsAs } from '../services/config';
import { Graph } from '../services/graph';
import { shortName } from '../services/classify';
import { ITeacher, loadTeacherList, teacherSource } from '../services/teachers';
import { loadSchedule } from '../services/scheduleSource';
import { settingFromTree, subjectTree } from '../services/subjects';
import { PersonPicker } from './PersonPicker';
import { useConfirm } from './Confirm';
import { audit } from '../services/audit';

interface IProps {
  graph: Graph;
  data: IAppData;
  config: IAppConfig;
  onSettings: (s: IAppSettings) => void;
}

const clone = (x: ISubjectSetting[]): ISubjectSetting[] =>
  x.map((g) => ({ name: g.name, courses: (g.courses || []).map((c) => ({ name: c.name, people: (c.people || []).map((p) => ({ ...p })) })) }));

function move<T>(list: T[], i: number, d: number): T[] {
  const j = i + d;
  if (j < 0 || j >= list.length) return list;
  const out = list.slice();
  const t = out[i];
  out[i] = out[j];
  out[j] = t;
  return out;
}

/**
 * 관리 › 교과 묶음: 채팅 보내기의 '교과별' 목록(교과 › 세부 교과 › 선생님)을 관리자가 직접 묶는다.
 * 저장하면 시간표 자동 묶음 대신 이것을 쓴다. 지우면 다시 시간표로.
 */
export function SubjectsTab(props: IProps): React.ReactElement {
  const { graph, data, config } = props;
  const saved = data.settings.subjectGroups;
  const [draft, setDraft] = React.useState<ISubjectSetting[] | undefined>(() => (saved && saved.length ? clone(saved) : undefined));
  const [teachers, setTeachers] = React.useState<ITeacher[]>();
  const [loadMsg, setLoadMsg] = React.useState<string>();
  const [pick, setPick] = React.useState<{ g: number; c: number }>();
  const [busy, setBusy] = React.useState(false);
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string }>();
  const [dirty, setDirty] = React.useState(false);
  const [ask, confirmEl] = useConfirm();

  const fromSchedule = React.useCallback(
    async (list: ITeacher[]): Promise<ISubjectSetting[]> => {
      const s = await loadSchedule(graph, config, data);
      if (!s.teacher) throw new Error('교사 시간표 시트를 찾지 못했습니다.');
      return settingFromTree(subjectTree(s.teacher, list).groups, list);
    },
    [graph, config, data]
  );

  React.useEffect(() => {
    const upn = data.me.userPrincipalName || data.me.mail || '';
    loadTeacherList(graph, teacherSource(config, data.settings, DEFAULT_CONFIG.teacherGroupMail), upn)
      .then(async (list) => {
        setTeachers(list);
        if (!draft) {
          setLoadMsg('교사 시간표에서 묶는 중...');
          setDraft(await fromSchedule(list));
          setLoadMsg(undefined);
        }
      })
      .catch((e) => {
        setLoadMsg(undefined);
        setMsg({ ok: false, text: `불러오지 못했습니다: ${(e as Error).message}` });
        if (!draft) setDraft([]);
      });
  }, [graph]);

  const change = (next: ISubjectSetting[]): void => {
    setDraft(next);
    setDirty(true);
    setMsg(undefined);
  };
  const setGroup = (gi: number, patch: Partial<ISubjectSetting>): void => change((draft || []).map((g, i) => (i === gi ? { ...g, ...patch } : g)));
  const setCourses = (gi: number, courses: ISubjectSetting['courses']): void => setGroup(gi, { courses });

  const save = async (next: IAppSettings, what: string): Promise<void> => {
    setBusy(true);
    try {
      const r = await saveSettingsAs(graph, data, next, 'subjectGroups', shortName(data.me.displayName));
      props.onSettings(r);
      audit('admin', `${what} 바꿈`);
      setDirty(false);
      setMsg({ ok: true, text: `${what}을(를) 저장했습니다. 선생님들이 앱을 새로 열면 적용됩니다.` });
    } catch (e) {
      setMsg({ ok: false, text: `저장하지 못했습니다: ${(e as Error).message}` });
    } finally {
      setBusy(false);
    }
  };

  const saveDraft = (): void => {
    const clean = (draft || [])
      .map((g) => ({ name: g.name.trim(), courses: g.courses.map((c) => ({ name: c.name.trim(), people: c.people })).filter((c) => c.name || c.people.length) }))
      .filter((g) => g.name);
    save({ ...data.settings, subjectGroups: clean }, '교과 묶음').catch(() => undefined);
  };

  const reset = async (): Promise<void> => {
    if (!(await ask('관리자가 정한 교과 묶음을 지우고, 교사 시간표로 자동으로 묶을까요?', '자동으로 되돌리기'))) return;
    const next = { ...data.settings };
    delete next.subjectGroups;
    await save(next, '교과 묶음(자동으로 되돌림)');
    if (teachers) setDraft(await fromSchedule(teachers).catch(() => []));
  };

  const reload = async (): Promise<void> => {
    if (!teachers) return;
    if (dirty && !(await ask('지금 고친 내용을 버리고 교사 시간표에서 다시 불러올까요?', '다시 불러오기'))) return;
    setLoadMsg('교사 시간표에서 묶는 중...');
    try {
      change(await fromSchedule(teachers));
    } catch (e) {
      setMsg({ ok: false, text: `시간표를 읽지 못했습니다: ${(e as Error).message}` });
    } finally {
      setLoadMsg(undefined);
    }
  };

  const using = saved && saved.length ? '관리자가 정한 묶음' : '교사 시간표에서 자동으로 묶음';
  const cur = pick && draft ? draft[pick.g].courses[pick.c] : undefined;

  return (
    <div>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        &lsquo;선생님께 채팅 보내기&rsquo;의 받는 선생님 고르기 › <b>교과별</b> 목록을 직접 묶습니다. 교과 아래 세부 교과를 두고, 세부 교과마다 선생님을 넣습니다. 한 선생님을 여러 곳에 넣어도 됩니다.
        저장하면 시간표 자동 묶음 대신 이 묶음이 모든 선생님께 보입니다.
      </p>
      <div className={styles.groupRow}>
        <span>
          지금 쓰는 것: <b>{using}</b>
        </span>
        <span className={styles.spacer} />
        <DefaultButton text="시간표에서 다시 불러오기" iconProps={{ iconName: 'Refresh' }} disabled={busy || !teachers} onClick={() => reload()} />
        {saved && saved.length > 0 && <DefaultButton text="자동으로 되돌리기" disabled={busy} onClick={() => reset()} />}
      </div>
      {loadMsg && <Spinner size={SpinnerSize.small} label={loadMsg} labelPosition="right" styles={{ root: { justifyContent: 'flex-start', margin: '8px 0' } }} />}
      {draft &&
        draft.map((g, gi) => (
          <div key={gi} className={styles.txBox}>
            <div className={styles.sbHead}>
              <button type="button" className={styles.orderBtn} title="위로" aria-label={`${g.name} 위로`} disabled={gi === 0} onClick={() => change(move(draft, gi, -1))}>
                ▲
              </button>
              <button type="button" className={styles.orderBtn} title="아래로" aria-label={`${g.name} 아래로`} disabled={gi === draft.length - 1} onClick={() => change(move(draft, gi, 1))}>
                ▼
              </button>
              <TextField ariaLabel="교과 이름" placeholder="교과 이름(예: 과학)" value={g.name} onChange={(_, v) => setGroup(gi, { name: v || '' })} styles={{ root: { width: 200 } }} />
              <span className={styles.muted}>세부 교과 {g.courses.length}개</span>
              <span className={styles.spacer} />
              <button
                type="button"
                className={styles.ceBtn}
                title="교과 지우기"
                aria-label={`${g.name} 교과 지우기`}
                onClick={async () => {
                  if (await ask(`'${g.name || '(이름 없음)'}' 교과를 지울까요? 세부 교과와 선생님 묶음도 함께 지워집니다.`, '지우기')) change(draft.filter((_, i) => i !== gi));
                }}
              >
                🗑
              </button>
            </div>
            {g.courses.map((c, ci) => (
              <div key={ci} className={styles.sbCourse}>
                <button type="button" className={styles.orderBtn} title="위로" aria-label={`${c.name} 위로`} disabled={ci === 0} onClick={() => setCourses(gi, move(g.courses, ci, -1))}>
                  ▲
                </button>
                <button type="button" className={styles.orderBtn} title="아래로" aria-label={`${c.name} 아래로`} disabled={ci === g.courses.length - 1} onClick={() => setCourses(gi, move(g.courses, ci, 1))}>
                  ▼
                </button>
                <TextField
                  ariaLabel="세부 교과 이름"
                  placeholder="세부 교과(예: 물리)"
                  value={c.name}
                  onChange={(_, v) => setCourses(gi, g.courses.map((x, i) => (i === ci ? { ...x, name: v || '' } : x)))}
                  styles={{ root: { width: 190 } }}
                />
                <div className={styles.sbPeople}>
                  {c.people.length ? c.people.map((p) => p.name).join(', ') : <span className={styles.muted}>선생님 없음</span>}
                </div>
                <DefaultButton text={`선생님 ${c.people.length}명 고르기`} onClick={() => setPick({ g: gi, c: ci })} />
                <button
                  type="button"
                  className={styles.ceBtn}
                  title="세부 교과 지우기"
                  aria-label={`${c.name} 세부 교과 지우기`}
                  onClick={() => setCourses(gi, g.courses.filter((_, i) => i !== ci))}
                >
                  ✕
                </button>
              </div>
            ))}
            <button type="button" className={styles.pillBtn} style={{ marginLeft: 0, marginTop: 8 }} onClick={() => setCourses(gi, g.courses.concat({ name: '', people: [] }))}>
              ＋ 세부 교과 더하기
            </button>
          </div>
        ))}
      {draft && (
        <div className={styles.groupRow} style={{ marginTop: 12 }}>
          <DefaultButton text="＋ 교과 더하기" onClick={() => change(draft.concat({ name: '', courses: [{ name: '', people: [] }] }))} />
          <span className={styles.spacer} />
          {dirty && <span className={styles.muted}>저장하지 않은 변경이 있습니다.</span>}
          <PrimaryButton text={busy ? '저장하는 중...' : '교과 묶음 저장'} disabled={busy || !dirty} onClick={saveDraft} />
        </div>
      )}
      {msg && (
        <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.error} isMultiline styles={{ root: { marginTop: 8 } }}>
          {msg.text}
        </MessageBar>
      )}
      {pick && cur && draft && (
        <PersonPicker
          graph={graph}
          data={data}
          config={config}
          title={`${draft[pick.g].name || '교과'} › ${cur.name || '세부 교과'} 선생님`}
          subText="이름으로 찾아 넣고 ✕로 뺍니다. 여기서 '저장'을 누른 뒤 아래 '교과 묶음 저장'까지 눌러야 모든 선생님께 적용됩니다."
          initial={cur.people.slice()}
          onSave={async (list: IPerson[]) => {
            setCourses(pick.g, draft[pick.g].courses.map((x, i) => (i === pick.c ? { ...x, people: list } : x)));
            setPick(undefined);
          }}
          onDismiss={() => setPick(undefined)}
        />
      )}
      {confirmEl}
    </div>
  );
}
