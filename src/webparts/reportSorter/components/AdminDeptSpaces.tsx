import * as React from 'react';
import { Checkbox, DefaultButton, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, TextField, Toggle } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { DEFAULT_CONFIG, IAppConfig, IAppData, IAppSettings, IDeptSetting, IPerson, saveSettingsAs } from '../services/config';
import { Graph, friendlyError } from '../services/graph';
import { shortName } from '../services/classify';
import { ITeacher, NO_DEPT, byDepartment, loadTeacherList, teacherSource } from '../services/teachers';
import { DEPT_ICON, DEPT_ICONS, IDeptSpaceSetting, deptSpaces, idsByName, lower, withDeptIds } from '../services/deptSpace';
import { addedPeople, notifyNewManagers } from '../services/handover';
import { featureLink } from '../services/enrollment';
import { PersonPicker } from './PersonPicker';
import { useConfirm } from './Confirm';
import { useLeaveGuard } from './useLeaveGuard';
import { same } from './follow';
import { mergeDepts } from '../services/settingsLists';
import { mergeChanged } from '../services/store';
import { audit } from '../services/audit';
import { AppComboBox } from './Combo';

interface IProps {
  graph: Graph;
  data: IAppData;
  config: IAppConfig;
  onSettings: (s: IAppSettings) => void;
  appName?: string;
  appLink?: string;
  /** 켠 부서 공간 열기(관리자는 부서 인원이 아니어도 열 수 있다) */
  onOpenDept?: (id: string) => void;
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
  // 번호 없는 부서는 같은 이름의 옛 부서 공간 번호를 이어 받는다(교과·부서 묶음을 자동으로 되돌렸을 때 등)
  const oldIds = React.useMemo(() => idsByName(data.settings), []);
  const [groups, setGroups] = React.useState<IDeptSetting[] | undefined>(() => (hasSaved ? withDeptIds((saved as IDeptSetting[]).map((d) => ({ ...d, people: d.people.slice() })), oldIds) : undefined));
  const [notify, setNotify] = React.useState(true);
  const [spaces, setSpaces] = React.useState<{ [id: string]: IDeptSpaceSetting }>(() => ({ ...(data.settings.deptSpaces || {}) }));
  const [teachers, setTeachers] = React.useState<ITeacher[]>();
  const [pick, setPick] = React.useState<{ i: number; what: 'people' | 'managers' }>();
  const [busy, setBusy] = React.useState(false);
  const [dirty, setDirty] = React.useState(false);
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string }>();
  const [newName, setNewName] = React.useState('');
  const [ask, confirmEl] = useConfirm();
  useLeaveGuard(busy ? 'busy' : dirty && 'dirty');

  React.useEffect(() => {
    const upn = data.me.userPrincipalName || data.me.mail || '';
    loadTeacherList(graph, teacherSource(config, data.settings, DEFAULT_CONFIG.teacherGroupMail), upn)
      .then((list) => {
        setTeachers(list);
        setGroups((g) => g || withDeptIds(fromAccounts(list), oldIds));
      })
      .catch((e) => {
        setMsg({ ok: false, text: `선생님 명단을 읽지 못했습니다: ${friendlyError(e)}` });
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

  const latest = React.useRef({ groups, spaces });
  latest.current = { groups, spaces };
  const save = async (): Promise<void> => {
    if (!groups) return;
    if (
      !hasSaved &&
      !(await ask(
        '처음 저장하면 지금 보이는 모든 부서 명단(계정에 적힌 부서로 채운 것)이 고정됩니다. 앞으로 전입·전출은 여기나 교과·부서 묶음 탭에서 직접 고칩니다. 채팅·회람의 받는 선생님 고르기 › 부서별도 이 명단을 씁니다. 저장할까요?',
        '저장'
      ))
    )
      return;
    const clean = withDeptIds(groups.map((g) => ({ ...g, name: g.name.trim() })).filter((g) => g.name), oldIds);
    // 없어진 부서의 설정은 버린다(부서 공지·업무 분장 파일은 남음)
    const ids = clean.map((g) => g.id as string);
    const nextSpaces: { [id: string]: IDeptSpaceSetting } = {};
    ids.forEach((id) => {
      const sp = spaces[id];
      // 이름도 함께 적어 둔다(부서 번호가 없어졌을 때 같은 이름으로 이어 주려고)
      if (sp && (sp.on || (sp.managers && sp.managers.length) || (sp.icon && sp.icon !== DEPT_ICON) || (sp.opens && sp.opens.length))) nextSpaces[id] = { ...sp, name: (clean.find((g) => g.id === id) as IDeptSetting).name };
    });
    // 부서 관리자를 바꾼 부서: 담당자 표·인수인계 문서의 '누가·언제 바꿈'에 남기고, 새로 들어온 분께 알린다
    const before = data.settings.deptSpaces || {};
    const at = new Date().toISOString();
    const by = shortName(data.me.displayName);
    const changes = { ...(data.settings.changes || {}) };
    const added: { id: string; name: string; people: IPerson[] }[] = [];
    ids.forEach((id) => {
      const was = (before[id] && before[id].managers) || [];
      const now = (nextSpaces[id] && nextSpaces[id].managers) || [];
      if (JSON.stringify(was) === JSON.stringify(now)) return;
      changes[`deptSpaces.${id}`] = { by, at };
      const add = addedPeople(was, now);
      // 켠 부서만 알린다(꺼진 부서는 알림 링크로 열 수 없으니)
      if (add.length && nextSpaces[id] && nextSpaces[id].on) added.push({ id, name: (clean.find((g) => g.id === id) as IDeptSetting).name, people: add });
    });
    setBusy(true);
    try {
      const r = await saveSettingsAs(graph, data, { ...data.settings, changes, deptGroups: clean, deptSpaces: nextSpaces }, 'deptSpaces', by);
      props.onSettings(r);
      // 다른 관리자가 그사이 바꾼 것까지 합친 결과로 화면을 맞춘다(다음 저장에서 그 변경을 지우지 않게).
      // 저장하는 동안 이어 고친 것은 '저장 전'으로 남긴다(R4B-3)
      const saved2 = withDeptIds((r.deptGroups || clean).map((d) => ({ ...d, people: d.people.slice() })), idsByName(r));
      const cur2 = latest.current;
      setGroups(mergeDepts(cur2.groups || [], groups, saved2));
      setSpaces(mergeChanged(cur2.spaces, spaces, r.deptSpaces || {}));
      setDirty(!same(cur2.groups, groups) || !same(cur2.spaces, spaces));
      const on = clean.filter((g) => nextSpaces[g.id as string] && nextSpaces[g.id as string].on).map((g) => g.name);
      audit('admin', '부서 공간 바꿈', on.length, on.join(', '));
      let told = '';
      if (notify && added.length) {
        let sent = 0;
        const failed: string[] = [];
        for (const a of added) {
          const res = await notifyNewManagers(graph, data.me, a.people, { role: `${a.name} 부서 관리자`, appName: props.appName || '대진고 편의 기능', appLink: featureLink(props.appLink, `dept:${a.id}`), byName: by });
          sent += res.sent;
          failed.push(...res.failed);
        }
        told = ` 새 부서 관리자 ${sent}명에게 채팅으로 알렸습니다.${failed.length ? ` (알리지 못함: ${failed.join(', ')})` : ''}`;
      }
      setMsg({ ok: true, text: `저장했습니다. 켜진 부서: ${on.length ? on.join(', ') : '없음'}. 선생님들이 앱을 새로 열면 적용됩니다.${told}` });
    } catch (e) {
      setMsg({ ok: false, text: `저장하지 못했습니다: ${friendlyError(e)}` });
    } finally {
      setBusy(false);
    }
  };

  const cur = pick && groups ? groups[pick.i] : undefined;
  const curId = cur ? (cur.id as string) : '';

  return (
    <div>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        켠 부서는 그 부서 선생님의 처음 화면에 <b>부서 타일</b>로 보입니다. 부서 안 공지·업무 분장은 <b>부서 관리자</b>가 정합니다.
      </p>
      <ul className={styles.muted} style={{ margin: '0 0 8px', paddingLeft: 20 }}>
        <li>부서 인원은 교과·부서 묶음 탭의 부서 명단과 같습니다(받는 선생님 고르기 › 부서별에도 함께 바뀜). 부서 이름은 그 탭에서 바꿉니다.</li>
        {!hasSaved && <li>지금은 계정에 적힌 부서로 채운 명단입니다. 저장하면 이 명단이 고정됩니다.</li>}
        <li>부서 공지·업무 분장은 앱 설정 폴더에 저장되어, 앱 화면에서는 그 부서 선생님만 보지만 앱 설정 폴더를 열 수 있는 다른 선생님도 SharePoint에서 열어 볼 수 있습니다. 학생·선생님 개인정보는 올리지 않게 안내해 주세요.</li>
      </ul>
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
                {!sp.on && <b className={styles.muted}>꺼짐</b>}
                <span className={styles.spacer} />
                {props.onOpenDept && deptSpaces(data.settings).some((d) => d.id === id && d.on) && (
                  <DefaultButton text="부서 공간 열기 →" disabled={dirty} title={dirty ? '먼저 저장해 주세요' : undefined} onClick={() => props.onOpenDept && props.onOpenDept(id)} />
                )}
              </div>
              <div style={{ marginTop: 8 }}>
                <b>부서 인원 {g.people.length}명</b>: {g.people.length ? g.people.map((x) => x.name).join(', ') : <span className={styles.muted}>없음</span>}
              </div>
              {g.people.some((x) => !lower(x.email)) && (
                <div className={styles.muted} style={{ fontSize: 13 }}>
                  ⚠ 계정(이메일)이 없는 분({g.people.filter((x) => !lower(x.email)).map((x) => x.name).join(', ')})은 부서 타일이 보이지 않습니다. ‘인원 고르기’에서 목록으로 다시 골라 주세요.
                </div>
              )}
              <div className={styles.groupRow} style={{ marginTop: 4 }}>
                <DefaultButton text="인원 고르기" disabled={busy} onClick={() => setPick({ i, what: 'people' })} />
                <DefaultButton
                  text={`계정에 적힌 부서로 채우기(${acct.length}명)`}
                  title={`계정의 부서 칸이 ‘${g.name}’인 선생님으로 바꿉니다`}
                  disabled={busy || !teachers || !acct.length}
                  onClick={async () => {
                    if (g.people.length && !(await ask(`${g.name} 인원을 계정의 부서 칸이 ‘${g.name}’인 선생님 ${acct.length}명으로 바꿀까요?`, '바꾸기'))) return;
                    setGroup(i, { people: acct });
                  }}
                />
                {teachers && !acct.length && <span className={styles.muted}>계정에 ‘{g.name}’로 적힌 선생님이 없습니다.</span>}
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
          <Checkbox label="새 부서 관리자에게 채팅으로 알리기" checked={notify} onChange={(_, v) => setNotify(!!v)} />
          {dirty && <span className={styles.muted}>저장하지 않은 변경이 있습니다.</span>}
          <PrimaryButton text={busy ? '저장하는 중...' : '부서 공간 저장'} disabled={busy || !groups.length || !(dirty || !hasSaved)} onClick={() => save()} />
        </div>
      )}
      {groups && <p className={styles.muted} style={{ margin: '4px 0 0', fontSize: 13 }}>더한 부서는 교과·부서 묶음 탭의 부서 명단에도 함께 생깁니다.</p>}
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
