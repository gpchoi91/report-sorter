import * as React from 'react';
import { DefaultButton, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, TextField, Toggle } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { DEFAULT_CONFIG, IAppConfig, IAppData, IAppSettings, IDeptSetting, IPerson, saveSettingsAs } from '../services/config';
import { Graph } from '../services/graph';
import { shortName } from '../services/classify';
import { ITeacher, NO_DEPT, byDepartment, loadTeacherList, teacherSource } from '../services/teachers';
import { DEPT_ICON, DEPT_ICONS, IDeptSpaceSetting, withDeptIds } from '../services/deptSpace';
import { PersonPicker } from './PersonPicker';
import { useConfirm } from './Confirm';
import { useLeaveGuard } from './useLeaveGuard';
import { audit } from '../services/audit';
import { AppComboBox } from './Combo';

interface IProps {
  graph: Graph;
  data: IAppData;
  config: IAppConfig;
  onSettings: (s: IAppSettings) => void;
}

const fromAccounts = (list: ITeacher[]): IDeptSetting[] =>
  byDepartment(list)
    .filter((d) => d.dept !== NO_DEPT)
    .map((d) => ({ name: d.dept, people: d.teachers.map((t) => ({ name: t.name, email: t.email })) }));

/**
 * 관리 › 부서 공간(2.1.0): 부서별 편의 기능 켜기·끄기와 부서 인원·부서 관리자만 정한다.
 * 부서 안 기능(공지·업무 분장·바로가기)은 부서 관리자가 부서 공간 안 ⚙️ 부서 관리에서 스스로 정한다.
 * 부서 인원은 '교과·부서 묶음'의 부서 명단과 같은 것(받는 선생님 고르기 › 부서별에도 함께 반영).
 */
export function DeptSpacesTab(props: IProps): React.ReactElement {
  const { graph, data, config } = props;
  const saved = data.settings.deptGroups;
  const hasSaved = !!(saved && saved.length);
  const [groups, setGroups] = React.useState<IDeptSetting[] | undefined>(() => (hasSaved ? withDeptIds((saved as IDeptSetting[]).map((d) => ({ ...d, people: d.people.slice() }))) : undefined));
  const [spaces, setSpaces] = React.useState<{ [id: string]: IDeptSpaceSetting }>(() => ({ ...(data.settings.deptSpaces || {}) }));
  const [teachers, setTeachers] = React.useState<ITeacher[]>();
  const [pick, setPick] = React.useState<{ i: number; what: 'people' | 'managers' }>();
  const [busy, setBusy] = React.useState(false);
  const [dirty, setDirty] = React.useState(false);
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string }>();
  const [newName, setNewName] = React.useState('');
  const [ask, confirmEl] = useConfirm();
  useLeaveGuard(dirty);

  React.useEffect(() => {
    const upn = data.me.userPrincipalName || data.me.mail || '';
    loadTeacherList(graph, teacherSource(config, data.settings, DEFAULT_CONFIG.teacherGroupMail), upn)
      .then((list) => {
        setTeachers(list);
        setGroups((g) => g || withDeptIds(fromAccounts(list)));
      })
      .catch((e) => {
        setMsg({ ok: false, text: `선생님 명단을 읽지 못했습니다: ${(e as Error).message}` });
        setGroups((g) => g || []);
      });
  }, [graph]);

  const touch = (): void => {
    setDirty(true);
    setMsg(undefined);
  };
  const setGroup = (i: number, patch: Partial<IDeptSetting>): void => {
    setGroups((gs) => (gs || []).map((g, j) => (j === i ? { ...g, ...patch } : g)));
    touch();
  };
  const setSpace = (id: string, patch: Partial<IDeptSpaceSetting>): void => {
    setSpaces((s) => ({ ...s, [id]: { ...(s[id] || {}), ...patch } }));
    touch();
  };
  /** 계정의 부서 칸(M365)이 이 부서 이름과 같은 선생님 */
  const accountPeople = (name: string): IPerson[] =>
    (teachers || []).filter((t) => t.dept.trim() === name.trim()).map((t) => ({ name: t.name, email: t.email }));

  const save = async (): Promise<void> => {
    if (!groups) return;
    const clean = withDeptIds(groups.map((g) => ({ ...g, name: g.name.trim() })).filter((g) => g.name));
    // 없어진 부서의 설정은 버린다(부서 공지·업무 분장 파일은 남음)
    const ids = clean.map((g) => g.id as string);
    const nextSpaces: { [id: string]: IDeptSpaceSetting } = {};
    ids.forEach((id) => {
      const sp = spaces[id];
      if (sp && (sp.on || (sp.managers && sp.managers.length) || (sp.icon && sp.icon !== DEPT_ICON))) nextSpaces[id] = sp;
    });
    setBusy(true);
    try {
      const r = await saveSettingsAs(graph, data, { ...data.settings, deptGroups: clean, deptSpaces: nextSpaces }, 'deptSpaces', shortName(data.me.displayName));
      props.onSettings(r);
      setGroups(clean);
      setDirty(false);
      const on = clean.filter((g) => nextSpaces[g.id as string] && nextSpaces[g.id as string].on).map((g) => g.name);
      audit('admin', '부서 공간 바꿈', on.length, on.join(', '));
      setMsg({ ok: true, text: `저장했습니다. 켜진 부서: ${on.length ? on.join(', ') : '없음'}. 선생님들이 앱을 새로 열면 적용됩니다.` });
    } catch (e) {
      setMsg({ ok: false, text: `저장하지 못했습니다: ${(e as Error).message}` });
    } finally {
      setBusy(false);
    }
  };

  const cur = pick && groups ? groups[pick.i] : undefined;
  const curId = cur ? (cur.id as string) : '';

  return (
    <div>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        부서마다 처음 화면에 <b>부서 타일</b>을 켭니다. 부서 타일은 그 부서 선생님(과 관리자)에게만 보이고, 안에 부서 공지·업무 분장·자주 쓰는 기능이 있습니다. 부서 안 기능은 <b>부서 관리자</b>가 부서 공간 안 ⚙️ 부서 관리에서 스스로 정합니다.
      </p>
      <MessageBar messageBarType={MessageBarType.info} isMultiline styles={{ root: { marginBottom: 8 } }}>
        부서 인원은 ‘교과·부서 묶음’ 탭의 부서 명단과 같은 명단입니다. 여기서 바꾸면 채팅 보내기·회람의 ‘받는 선생님 고르기 › 부서별’에도 함께 바뀝니다. 부서 이름은 교과·부서 묶음 탭에서 바꿉니다(이름을 바꿔도 부서 공간은 그대로 이어집니다).
        {!hasSaved && ' 지금은 계정에 적힌 부서(M365 부서 칸)로 채운 명단입니다. 저장하면 이 명단이 고정됩니다.'}
      </MessageBar>
      {!groups && <Spinner size={SpinnerSize.small} label="선생님 명단을 읽는 중..." labelPosition="right" styles={{ root: { justifyContent: 'flex-start', margin: '8px 0' } }} />}
      {groups && !groups.length && <p className={styles.muted}>부서가 없습니다. 아래에서 부서를 더해 주세요.</p>}
      {groups &&
        groups.map((g, i) => {
          const id = g.id as string;
          const sp = spaces[id] || {};
          const managers = sp.managers || [];
          const acct = accountPeople(g.name);
          return (
            <div key={id} className={styles.txBox}>
              <div className={styles.groupRow} style={{ margin: 0 }}>
                <Toggle checked={!!sp.on} onText="켬" offText="끔" ariaLabel={`${g.name} 부서 공간 켜기`} onChange={(_, v) => setSpace(id, { on: !!v })} styles={{ root: { margin: 0 } }} />
                <AppComboBox
                  ariaLabel={`${g.name} 아이콘`}
                  selectedKey={sp.icon || DEPT_ICON}
                  options={DEPT_ICONS.map((ic) => ({ key: ic, text: ic }))}
                  onChange={(_, o) => o && setSpace(id, { icon: String(o.key) })}
                  styles={{ root: { width: 74 } }}
                />
                <b style={{ fontSize: 16 }}>{g.name}</b>
              </div>
              <div style={{ marginTop: 8 }}>
                <b>부서 인원 {g.people.length}명</b>: {g.people.length ? g.people.map((x) => x.name).join(', ') : <span className={styles.muted}>없음</span>}
              </div>
              <div className={styles.groupRow} style={{ marginTop: 4 }}>
                <DefaultButton text="인원 고르기" disabled={busy} onClick={() => setPick({ i, what: 'people' })} />
                <DefaultButton
                  text={`M365 부서 칸으로 채우기(${acct.length}명)`}
                  title={`계정의 부서 칸이 ‘${g.name}’인 선생님으로 바꿉니다`}
                  disabled={busy || !teachers || !acct.length}
                  onClick={async () => {
                    if (g.people.length && !(await ask(`${g.name} 인원을 계정의 부서 칸이 ‘${g.name}’인 선생님 ${acct.length}명으로 바꿀까요?`, '바꾸기'))) return;
                    setGroup(i, { people: acct });
                  }}
                />
              </div>
              <div style={{ marginTop: 8 }}>
                <b>부서 관리자</b>: {managers.length ? managers.map((x) => x.name).join(', ') : <span className={styles.muted}>없음(학교 관리자만 부서 관리)</span>}
              </div>
              <div className={styles.groupRow} style={{ marginTop: 4 }}>
                <DefaultButton text="부서 관리자 고르기" disabled={busy} onClick={() => setPick({ i, what: 'managers' })} />
              </div>
            </div>
          );
        })}
      {groups && (
        <div className={styles.groupRow} style={{ marginTop: 12 }}>
          <TextField ariaLabel="새 부서 이름" placeholder="새 부서 이름(예: 교무부)" value={newName} onChange={(_, v) => setNewName(v || '')} styles={{ root: { width: 200 } }} />
          <DefaultButton
            text="＋ 부서 더하기"
            disabled={!newName.trim() || groups.some((g) => g.name.trim() === newName.trim())}
            title={groups.some((g) => g.name.trim() === newName.trim()) ? '같은 이름 부서가 있습니다' : undefined}
            onClick={() => {
              const name = newName.trim();
              setGroups(withDeptIds(groups.concat({ name, people: accountPeople(name) })));
              setNewName('');
              touch();
            }}
          />
          <span className={styles.spacer} />
          {dirty && <span className={styles.muted}>저장하지 않은 변경이 있습니다.</span>}
          <PrimaryButton text={busy ? '저장하는 중...' : '부서 공간 저장'} disabled={busy || !dirty} onClick={() => save()} />
        </div>
      )}
      {msg && (
        <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.error} isMultiline styles={{ root: { marginTop: 8 } }}>
          {msg.text}
        </MessageBar>
      )}
      {cur && pick && (
        <PersonPicker
          graph={graph}
          data={data}
          config={config}
          title={pick.what === 'people' ? `${cur.name} 인원` : `${cur.name} 부서 관리자`}
          subText={
            pick.what === 'people'
              ? "이름으로 찾아 넣고 ✕로 뺍니다. 여기서 '저장'을 누른 뒤 아래 '부서 공간 저장'까지 눌러야 적용됩니다."
              : "부서 관리자는 부서 공간 안 ⚙️ 부서 관리에서 공지·업무 분장·보일 기능을 정합니다(보통 부장님). 아래 '부서 공간 저장'까지 눌러야 적용됩니다."
          }
          initial={(pick.what === 'people' ? cur.people : (spaces[curId] && spaces[curId].managers) || []).slice()}
          onSave={async (list: IPerson[]) => {
            if (pick.what === 'people') setGroup(pick.i, { people: list });
            else setSpace(curId, { managers: list });
            setPick(undefined);
          }}
          onDismiss={() => setPick(undefined)}
        />
      )}
      {confirmEl}
    </div>
  );
}
