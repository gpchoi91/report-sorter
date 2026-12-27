import * as React from 'react';
import { homonymKnown } from '../services/names';
import { DefaultButton, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { useLeaveGuard } from './useLeaveGuard';
import { useStay } from './useStay';
import { SlideTabs } from './SlideTabs';
import { reorder, useDragSort } from './DragSort';
import { DEFAULT_CONFIG, IAppConfig, IAppData, IAppSettings, IDeptSetting, IPerson, ISubjectSetting, saveSettingsAs } from '../services/config';
import { Graph, friendlyError } from '../services/graph';
import { shortName } from '../services/classify';
import { ITeacher, NO_DEPT, byDepartment, loadTeacherList, teacherSource } from '../services/teachers';
import { loadSchedule } from '../services/scheduleSource';
import { settingFromTree, subjectTree } from '../services/subjects';
import { PersonPicker } from './PersonPicker';
import { useConfirm } from './Confirm';
import { audit } from '../services/audit';
import { idsByName, withDeptIds } from '../services/deptSpace';
import { mergeDepts, mergeSubjects } from '../services/settingsLists';
import { same } from './follow';

interface IProps {
  graph: Graph;
  data: IAppData;
  config: IAppConfig;
  onSettings: (s: IAppSettings) => void;
}

const clone = (x: ISubjectSetting[]): ISubjectSetting[] =>
  x.map((g) => ({
    name: g.name,
    courses: (g.courses || []).map((c) => ({ name: c.name, people: (c.people || []).map((p) => ({ ...p })) })),
    ...(g.direct ? { direct: true, people: (g.people || []).map((p) => ({ ...p })) } : {})
  }));

/** 세부 교과의 선생님을 모아 교과 아래에 바로(같은 사람은 한 번) */
function toDirect(g: ISubjectSetting): Partial<ISubjectSetting> {
  const people: IPerson[] = (g.people || []).slice();
  g.courses.forEach((c) => c.people.forEach((p) => !people.some((x) => (x.email && x.email === p.email) || x.name === p.name) && people.push(p)));
  return { direct: true, people };
}

/** 바로 넣은 선생님을 세부 교과 하나로(이미 세부 교과가 있으면 그대로) */
function toCourses(g: ISubjectSetting): Partial<ISubjectSetting> {
  const courses = g.courses.length ? g.courses : [{ name: '', people: (g.people || []).slice() }];
  return { direct: false, courses };
}


/** 관리 › 교과·부서 묶음: 받는 선생님 고르기의 교과별·부서별 목록을 관리자가 묶는다 */
export function SubjectsTab(props: IProps): React.ReactElement {
  const [kind, setKind] = React.useState<'subject' | 'dept'>('subject');
  // 갈래를 옮기면 저장하지 않은 묶음이 사라진다
  const [stay, stayEl] = useStay();
  const go = (k: 'subject' | 'dept'): void => {
    if (k !== kind) stay(() => setKind(k));
  };
  return (
    <div>
      {stayEl}
      <SlideTabs className={styles.viewSwitch} selected={kind} label="묶음 종류" style={{ marginTop: 0, marginBottom: 10 }}>
        <button type="button" role="tab" aria-selected={kind === 'subject'} className={kind === 'subject' ? styles.on : ''} onClick={() => go('subject')}>
          교과 묶음
        </button>
        <button type="button" role="tab" aria-selected={kind === 'dept'} className={kind === 'dept' ? styles.on : ''} onClick={() => go('dept')}>
          부서 묶음
        </button>
      </SlideTabs>
      {kind === 'subject' ? <SubjectEditor {...props} /> : <DeptEditor {...props} />}
    </div>
  );
}

/**
 * 관리 › 교과 묶음: 채팅 보내기의 '교과별' 목록(교과 › 세부 교과 › 선생님)을 관리자가 직접 묶는다.
 * 저장하면 시간표 자동 묶음 대신 이것을 쓴다. 지우면 다시 시간표로.
 */
function SubjectEditor(props: IProps): React.ReactElement {
  const ds = useDragSort();
  const { graph, data, config } = props;
  const saved = data.settings.subjectGroups;
  const [draft, setDraft] = React.useState<ISubjectSetting[] | undefined>(() => (saved && saved.length ? clone(saved) : undefined));
  const [teachers, setTeachers] = React.useState<ITeacher[]>();
  const [loadMsg, setLoadMsg] = React.useState<string>();
  const [pick, setPick] = React.useState<{ g: number; c: number }>();
  const [busy, setBusy] = React.useState(false);
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string }>();
  const [dirty, setDirty] = React.useState(false);
  useLeaveGuard(busy ? 'busy' : dirty && 'dirty');
  const [ask, confirmEl] = useConfirm();

  const fromSchedule = React.useCallback(
    async (list: ITeacher[]): Promise<ISubjectSetting[]> => {
      const s = await loadSchedule(graph, config, data);
      if (!s.teacher) throw new Error('교사 시간표 시트를 찾지 못했습니다.');
      return settingFromTree(subjectTree(s.teacher, list, homonymKnown(data)).groups, list);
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
        setMsg({ ok: false, text: `불러오지 못했습니다: ${friendlyError(e)}` });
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

  const latestDraft = React.useRef(draft);
  latestDraft.current = draft;
  const save = async (next: IAppSettings, what: string): Promise<boolean> => {
    // 이름을 안 적어 저장되지 않는 교과라도 선생님을 넣어 두었으면 화면에 남긴다
    const sent = (draft || []).filter((g) => !!g.name.trim() || !(g.people || []).length && !g.courses.some((c) => !!c.people.length));
    setBusy(true);
    try {
      const r = await saveSettingsAs(graph, data, next, 'subjectGroups', shortName(data.me.displayName));
      props.onSettings(r);
      audit('admin', `${what} 바꿈`);
      // 다른 관리자가 그사이 바꾼 것까지 합친 결과로 화면을 맞추되, 저장하는 동안 이어 고친 것은 '저장 전'으로 남긴다(R4H-1·R4B-3)
      const saved2 = r.subjectGroups ? clone(r.subjectGroups) : undefined;
      const left = saved2 && mergeSubjects(latestDraft.current || [], sent, saved2);
      if (left) setDraft(left);
      setDirty(!!left && !same(left, saved2));
      setMsg({ ok: true, text: `${what}을(를) 저장했습니다. 선생님들이 앱을 새로 열면 적용됩니다.` });
      return true;
    } catch (e) {
      setMsg({ ok: false, text: `저장하지 못했습니다: ${friendlyError(e)}` });
      return false;
    } finally {
      setBusy(false);
    }
  };

  const saveDraft = (): void => {
    const clean = (draft || [])
      .map((g) =>
        g.direct
          ? { name: g.name.trim(), courses: [], direct: true, people: g.people || [] }
          : { name: g.name.trim(), courses: g.courses.map((c) => ({ name: c.name.trim(), people: c.people })).filter((c) => c.name || c.people.length) }
      )
      .filter((g) => g.name);
    save({ ...data.settings, subjectGroups: clean }, '교과 묶음').catch(() => undefined);
  };

  const reset = async (): Promise<void> => {
    if (!(await ask('관리자가 정한 교과 묶음을 지우고, 교사 시간표로 자동으로 묶을까요?', '자동으로 되돌리기'))) return;
    const next = { ...data.settings };
    delete next.subjectGroups;
    if (!(await save(next, '교과 묶음(자동으로 되돌림)'))) return;
    if (teachers) setDraft(await fromSchedule(teachers).catch(() => []));
  };

  const reload = async (): Promise<void> => {
    if (!teachers) return;
    if (dirty && !(await ask('지금 고친 내용을 버리고 교사 시간표에서 다시 불러올까요?', '다시 불러오기'))) return;
    setLoadMsg('교사 시간표에서 묶는 중...');
    try {
      change(await fromSchedule(teachers));
    } catch (e) {
      setMsg({ ok: false, text: `시간표를 읽지 못했습니다: ${friendlyError(e)}` });
    } finally {
      setLoadMsg(undefined);
    }
  };

  const using = saved && saved.length ? '관리자가 정한 묶음' : '교사 시간표에서 자동으로 묶음';
  const cur: { name: string; people: IPerson[] } | undefined =
    pick && draft ? (pick.c < 0 ? { name: '', people: draft[pick.g].people || [] } : draft[pick.g].courses[pick.c]) : undefined;

  return (
    <div>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        &lsquo;선생님께 채팅 보내기&rsquo;의 받는 선생님 고르기 › <b>교과별</b> 목록을 직접 묶습니다. 교과 아래 세부 교과를 두고, 세부 교과마다 선생님을 넣습니다. 한 선생님을 여러 곳에 넣어도 됩니다.
        교과마다 <b>세부 교과로 나누기</b>(예: 국어 › 화언·언매 › 선생님) 또는 <b>선생님 바로 넣기</b>(국어 › 선생님)를 고릅니다. 저장하면 시간표 자동 묶음 대신 이 묶음이 모든 선생님께 보입니다. 교과·세부 교과 순서는 줄 왼쪽 손잡이를 끌어서 바꿉니다(세부 교과는 같은 교과 안에서만).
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
          <div key={gi} ref={ds.rowRef('groups', gi)} className={`${styles.txBox} ${ds.rowClass('groups', gi)}`}>
            <div className={styles.sbHead}>
              {ds.handle('groups', gi, draft.length, g.name || '교과', (a, b) => change(reorder(draft, a, b)))}
              <TextField ariaLabel="교과 이름" placeholder="교과 이름(예: 과학)" value={g.name} onChange={(_, v) => setGroup(gi, { name: v || '' })} styles={{ root: { width: 200 } }} />
              <span className={styles.sbMode} role="radiogroup" aria-label={`${g.name} 묶는 방법`}>
                <label>
                  <input type="radio" checked={!g.direct} onChange={() => setGroup(gi, toCourses(g))} /> 세부 교과로 나누기
                </label>
                <label>
                  <input type="radio" checked={!!g.direct} onChange={() => setGroup(gi, toDirect(g))} /> 선생님 바로 넣기
                </label>
              </span>
              <span className={styles.muted}>{g.direct ? `선생님 ${(g.people || []).length}명` : `세부 교과 ${g.courses.length}개`}</span>
              <span className={styles.spacer} />
              <button
                type="button"
                className={styles.ceBtn}
                title="교과 지우기"
                disabled={busy}
                aria-label={`${g.name} 교과 지우기`}
                onClick={async () => {
                  if (await ask(`'${g.name || '(이름 없음)'}' 교과를 지울까요? 세부 교과와 선생님 묶음도 함께 지워집니다.`, '지우기')) change(draft.filter((_, i) => i !== gi));
                }}
              >
                🗑
              </button>
            </div>
            {g.direct && (
              <div className={styles.sbCourse}>
                <div className={styles.sbPeople}>{(g.people || []).length ? (g.people || []).map((p) => p.name).join(', ') : <span className={styles.muted}>선생님 없음</span>}</div>
                <DefaultButton text={`선생님 ${(g.people || []).length}명 고르기`} disabled={busy} onClick={() => setPick({ g: gi, c: -1 })} />
              </div>
            )}
            {!g.direct && g.courses.map((c, ci) => (
              <div key={ci} ref={ds.rowRef(`courses${gi}`, ci)} className={`${styles.sbCourse} ${ds.rowClass(`courses${gi}`, ci)}`}>
                {ds.handle(`courses${gi}`, ci, g.courses.length, c.name || '세부 교과', (a, b) => setCourses(gi, reorder(g.courses, a, b)))}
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
                <DefaultButton text={`선생님 ${c.people.length}명 고르기`} disabled={busy} onClick={() => setPick({ g: gi, c: ci })} />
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
            {!g.direct && (
              <button type="button" className={styles.pillBtn} style={{ marginLeft: 0, marginTop: 8 }} onClick={() => setCourses(gi, g.courses.concat({ name: '', people: [] }))}>
                ＋ 세부 교과 더하기
              </button>
            )}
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
          title={pick.c < 0 ? `${draft[pick.g].name || '교과'} 선생님` : `${draft[pick.g].name || '교과'} › ${cur.name || '세부 교과'} 선생님`}
          subText="이름으로 찾아 넣고 ✕로 뺍니다. 여기서 '저장'을 누른 뒤 아래 '교과 묶음 저장'까지 눌러야 모든 선생님께 적용됩니다."
          initial={cur.people.slice()}
          onSave={async (list: IPerson[]) => {
            if (pick.c < 0) setGroup(pick.g, { people: list });
            else setCourses(pick.g, draft[pick.g].courses.map((x, i) => (i === pick.c ? { ...x, people: list } : x)));
            setPick(undefined);
          }}
          onDismiss={() => setPick(undefined)}
        />
      )}
      {confirmEl}
    </div>
  );
}

/**
 * 관리 › 부서 묶음: 받는 선생님 고르기 › 부서별 목록(부서 › 선생님)을 관리자가 직접 묶는다.
 * 처음엔 계정의 부서로 채운다. 어느 부서에도 넣지 않은 선생님은 목록 맨 끝 '그 밖의 선생님'에 나온다.
 */
function DeptEditor(props: IProps): React.ReactElement {
  const ds = useDragSort();
  const { graph, data, config } = props;
  const saved = data.settings.deptGroups;
  const [draft, setDraft] = React.useState<IDeptSetting[] | undefined>(() => (saved && saved.length ? saved.map((d) => ({ ...d, name: d.name, people: d.people.slice() })) : undefined));
  const [teachers, setTeachers] = React.useState<ITeacher[]>();
  const [pick, setPick] = React.useState<number>();
  const [busy, setBusy] = React.useState(false);
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string }>();
  const [dirty, setDirty] = React.useState(false);
  useLeaveGuard(busy ? 'busy' : dirty && 'dirty');
  const [ask, confirmEl] = useConfirm();

  const fromAccounts = (list: ITeacher[]): IDeptSetting[] =>
    byDepartment(list)
      .filter((d) => d.dept !== NO_DEPT)
      .map((d) => ({ name: d.dept, people: d.teachers.map((t) => ({ name: t.name, email: t.email })) }));

  React.useEffect(() => {
    const upn = data.me.userPrincipalName || data.me.mail || '';
    loadTeacherList(graph, teacherSource(config, data.settings, DEFAULT_CONFIG.teacherGroupMail), upn)
      .then((list) => {
        setTeachers(list);
        setDraft((d) => d || fromAccounts(list));
      })
      .catch((e) => {
        setMsg({ ok: false, text: `선생님 명단을 읽지 못했습니다: ${friendlyError(e)}` });
        setDraft((d) => d || []);
      });
  }, [graph]);

  const change = (next: IDeptSetting[]): void => {
    setDraft(next);
    setDirty(true);
    setMsg(undefined);
  };
  const setDept = (i: number, patch: Partial<IDeptSetting>): void => change((draft || []).map((d, j) => (j === i ? { ...d, ...patch } : d)));

  const latestDraft = React.useRef(draft);
  latestDraft.current = draft;
  const save = async (next: IAppSettings, what: string, sent: IDeptSetting[]): Promise<boolean> => {
    setBusy(true);
    try {
      const r = await saveSettingsAs(graph, data, next, 'deptGroups', shortName(data.me.displayName));
      props.onSettings(r);
      audit('admin', `${what} 바꿈`);
      // 다른 관리자가 그사이 바꾼 것까지 합친 결과로 화면을 맞추되, 저장하는 동안 이어 고친 것은 '저장 전'으로 남긴다(R4H-1·R4B-3)
      const left = r.deptGroups && mergeDepts(latestDraft.current || [], sent, r.deptGroups);
      if (left) setDraft(left);
      setDirty(!!left && !same(left, r.deptGroups));
      setMsg({ ok: true, text: `${what}을(를) 저장했습니다. 선생님들이 앱을 새로 열면 적용됩니다.` });
      return true;
    } catch (e) {
      setMsg({ ok: false, text: `저장하지 못했습니다: ${friendlyError(e)}` });
      return false;
    } finally {
      setBusy(false);
    }
  };
  const saveDraft = (): void => {
    // 부서 공간 번호(id)는 그대로 둔다(이름을 바꿔도 부서 공간이 이어지게)
    const clean = (draft || []).map((d) => ({ ...d, name: d.name.trim(), people: d.people })).filter((d) => d.name);
    // 번호 없는 부서는 같은 이름의 옛 부서 공간 번호를 이어 받는다(자동으로 되돌린 뒤 다시 저장해도 부서 공간이 이어지게)
    const groups = withDeptIds(clean, idsByName(data.settings));
    // 새 번호를 화면의 부서에도 붙여 둔다(같은 화면에서 다시 저장해도 번호가 바뀌지 않게, R4H-2)
    const ids = groups.map((g) => g.id);
    const sent = (draft || []).map((d) => (d.name.trim() ? { ...d, id: ids.shift() } : d));
    setDraft(sent);
    latestDraft.current = sent;
    // 부서 공간 설정에 적어 둔 이름도 새 이름으로(나중에 번호를 이어 줄 때 옛 이름으로 남의 자료가 붙지 않게)
    const spaces = { ...(data.settings.deptSpaces || {}) };
    groups.forEach((g) => g.id && spaces[g.id] && (spaces[g.id] = { ...spaces[g.id], name: g.name }));
    // 지운 부서에 열어 둔 담당자용 기능은 닫는다(나중에 같은 이름으로 만든 부서가 물려받지 않게)
    Object.keys(spaces).forEach((id) => {
      if (spaces[id] && spaces[id].opens && !groups.some((g) => g.id === id)) spaces[id] = { ...spaces[id], opens: [] };
    });
    save({ ...data.settings, deptGroups: groups, ...(data.settings.deptSpaces ? { deptSpaces: spaces } : {}) }, '부서 묶음', sent.filter((d) => !!d.name.trim() || !d.people.length)).catch(() => undefined);
  };
  const reset = async (): Promise<void> => {
    const spacesOn = Object.keys(data.settings.deptSpaces || {}).some((k) => !!data.settings.deptSpaces && !!data.settings.deptSpaces[k] && data.settings.deptSpaces[k].on);
    if (!(await ask(`관리자가 정한 부서 묶음을 지우고, 계정에 적힌 부서로 되돌릴까요?${spacesOn ? ' 켜 둔 부서 공간 타일이 잠시 사라집니다. 같은 이름 부서로 다시 저장하면(관리 › 부서 공간 또는 이 탭) 부서 공지·업무 분장이 다시 이어집니다.' : ''}`, '자동으로 되돌리기'))) return;
    const next = { ...data.settings };
    delete next.deptGroups;
    if (!(await save(next, '부서 묶음(자동으로 되돌림)', draft || []))) return;
    if (teachers) setDraft(fromAccounts(teachers));
  };
  const reload = async (): Promise<void> => {
    if (!teachers) return;
    if (dirty && !(await ask('지금 고친 내용을 버리고 계정의 부서로 다시 불러올까요?', '다시 불러오기'))) return;
    // 같은 이름 부서는 부서 공간 번호(id)를 이어 받는다
    const ids: { [name: string]: string } = {};
    (draft || []).forEach((d) => d.id && !ids[d.name.trim()] && (ids[d.name.trim()] = d.id));
    change(fromAccounts(teachers).map((d) => (ids[d.name] ? { ...d, id: ids[d.name] } : d)));
  };

  const inAny: { [mail: string]: boolean } = {};
  (draft || []).forEach((d) => d.people.forEach((p) => p.email && (inAny[p.email.toLowerCase()] = true)));
  const rest = (teachers || []).filter((t) => !t.email || !inAny[t.email.toLowerCase()]);
  const using = saved && saved.length ? '관리자가 정한 묶음' : '계정에 적힌 부서(자동)';
  const cur = pick !== undefined && draft ? draft[pick] : undefined;

  return (
    <div>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        받는 선생님 고르기 › <b>부서별</b> 목록을 직접 묶습니다(채팅 보내기·회람 확인). 부서 이름·순서(줄 왼쪽 손잡이를 끌어서)를 바꾸고 선생님을 넣고 뺍니다. 한 선생님을 여러 부서에 넣어도 되고,
        어느 부서에도 넣지 않은 선생님은 목록 맨 끝 &lsquo;그 밖의 선생님&rsquo;에 나옵니다.
      </p>
      <div className={styles.groupRow}>
        <span>
          지금 쓰는 것: <b>{using}</b>
        </span>
        <span className={styles.spacer} />
        <DefaultButton text="계정의 부서로 다시 불러오기" iconProps={{ iconName: 'Refresh' }} disabled={busy || !teachers} onClick={() => reload()} />
        {saved && saved.length > 0 && <DefaultButton text="자동으로 되돌리기" disabled={busy} onClick={() => reset()} />}
      </div>
      {!draft && <Spinner size={SpinnerSize.small} label="선생님 명단을 읽는 중..." labelPosition="right" styles={{ root: { justifyContent: 'flex-start', margin: '8px 0' } }} />}
      {draft &&
        draft.map((d, i) => (
          <div key={i} ref={ds.rowRef('depts', i)} className={`${styles.txBox} ${styles.sbDept} ${ds.rowClass('depts', i)}`}>
            {ds.handle('depts', i, draft.length, d.name || '부서', (a, b) => change(reorder(draft, a, b)))}
            <TextField ariaLabel="부서 이름" placeholder="부서 이름(예: 교육정보부)" value={d.name} onChange={(_, v) => setDept(i, { name: v || '' })} styles={{ root: { width: 190 } }} />
            <div className={styles.sbPeople}>{d.people.length ? d.people.map((p) => p.name).join(', ') : <span className={styles.muted}>선생님 없음</span>}</div>
            <DefaultButton text={`선생님 ${d.people.length}명 고르기`} disabled={busy} onClick={() => setPick(i)} />
            <button
              type="button"
              className={styles.ceBtn}
              title="부서 지우기"
              disabled={busy}
              aria-label={`${d.name} 부서 지우기`}
              onClick={async () => {
                if (await ask(`'${d.name || '(이름 없음)'}' 부서를 지울까요?${d.id && data.settings.deptSpaces && data.settings.deptSpaces[d.id] && data.settings.deptSpaces[d.id].on ? ' 이 부서의 부서 공간 타일도 사라집니다(부서 공지·업무 분장 파일은 남습니다).' : ''}`, '지우기')) change(draft.filter((_, j) => j !== i));
              }}
            >
              🗑
            </button>
          </div>
        ))}
      {draft && teachers && (
        <p className={styles.muted}>
          그 밖의 선생님(어느 부서에도 없음) {rest.length}명{rest.length ? `: ${rest.map((t) => t.name).join(', ')}` : ''}
        </p>
      )}
      {draft && (
        <div className={styles.groupRow} style={{ marginTop: 12 }}>
          <DefaultButton text="＋ 부서 더하기" onClick={() => change(draft.concat({ name: '', people: [] }))} />
          <span className={styles.spacer} />
          {dirty && <span className={styles.muted}>저장하지 않은 변경이 있습니다.</span>}
          <PrimaryButton text={busy ? '저장하는 중...' : '부서 묶음 저장'} disabled={busy || !dirty} onClick={saveDraft} />
        </div>
      )}
      {msg && (
        <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.error} isMultiline styles={{ root: { marginTop: 8 } }}>
          {msg.text}
        </MessageBar>
      )}
      {cur && pick !== undefined && draft && (
        <PersonPicker
          graph={graph}
          data={data}
          config={config}
          title={`${cur.name || '부서'} 선생님`}
          subText="이름으로 찾아 넣고 ✕로 뺍니다. 여기서 '저장'을 누른 뒤 아래 '부서 묶음 저장'까지 눌러야 모든 선생님께 적용됩니다."
          initial={cur.people.slice()}
          onSave={async (list: IPerson[]) => {
            setDept(pick, { people: list });
            setPick(undefined);
          }}
          onDismiss={() => setPick(undefined)}
        />
      )}
      {confirmEl}
    </div>
  );
}
