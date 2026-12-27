import * as React from 'react';
import { NEIS_DEFAULT, checkNeis, hasNeis } from '../services/neis';
import { readJson, writeJson } from '../services/store';
import { CAL_FILE, IStoredCal, checkSchoolCal, parseIcs, storedEvents } from '../services/schoolCal';
import { hasTarget as hasCalTarget, readSchoolCalendar } from '../services/academicSync';
import {
  DefaultButton,
  Dropdown,
  Link,
  MessageBar,
  MessageBarType,
  PrimaryButton,
  SearchBox,
  Spinner,
  TextField
} from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { useStay } from './useStay';
import { useLeaveGuard } from './useLeaveGuard';
import { follow, followKeys, same, useFollow } from './follow';
import { reorder, useDragSort } from './DragSort';
import {
  DEFAULT_CONFIG,
  FILE_LABEL,
  FileKind,
  SheetKind,
  configSheet,
  missingConfiguredSheetText,
  sheetOf,
  sheetParse,
  IAppConfig,
  IAppData,
  IAppSettings,
  IFeatureState,
  configuredFileUrl,
  featureState,
  fileLink,
  oneLinkedWarning,
  openConfiguredFile,
  rosterWarningsOf,
  saveSettingsAs,
  TILE_DESC_MAX,
  TILE_NAME_MAX,
  TILE_WHO_MAX,
  clampText,
  noEmailPeople,
  unresolvedAdmins, effectiveAdmins, isAdmin, m365Managers, notYetLive, roleStatus, settingsUnavailable } from '../services/config';
import { RolesPanel } from './AdminRoles';
import { LegacyFileBar } from './LegacyFileBar';
import { Graph, friendlyError } from '../services/graph';
import { isTestEnv } from '../services/env';
import { shortName } from '../services/classify';
import { isHiddenSheet, loadWorkbook, sheetToRows } from '../services/excelSplit';
import { parseHomerooms, parseStudents } from '../services/roster';
import { parseSchedule } from '../services/schedule';
import { buildTimetable } from '../services/timetable';
import { EnrollmentStore } from '../services/enrollment';
import { loadTeacherList, teacherSource } from '../services/teachers';
import { IAuditEntry, audit, auditMonths, purgeOldAudit, readAuditMonth } from '../services/audit';
import { Pager, pageCount, pageRows } from './Pager';
import { userFileName } from '../services/store';
import { UserVersionsClean } from './UserVersionsClean';
import { APP_VERSION } from '../services/version';
import { AdminScopeTable } from './AdminScopeTable';
import { RemindLog } from './RemindLog';
import { RemindLogStore, todayCountsText } from '../services/remindLog';
import { ManagerPicker } from './ManagerPicker';
import { DutyPoolPanel, SourceEditor } from './DutyPool';
import { SubjectsTab } from './AdminSubjects';
import { DeptSpacesTab } from './AdminDeptSpaces';
import { HomonymsTab } from './AdminHomonyms';
import { AdminMyClass } from './AdminMyClass';
import { Segment } from './LookupView';
import { makeDetailWriter } from '../services/myClassStore';
import { setDetailWriter, targetHeader } from '../services/newYear';
import { DUTY_KINDS, DutyFile, dutyFileOf } from '../services/duty';
import { ChannelPicker } from './EnrollmentView';
import { AdminAutomation, AdminFilesHelp } from './AdminGuide';
import { useConfirm } from './Confirm';
import { isoDate, shortStamp } from '../services/dates';
import {
  FEATURE_INTROS,
  FEATURE_TABS,
  tabDefs,
  GUIDES,
  GuideWho,
  IGuideDef,
  IGuideDraft,
  IGuideLine,
  ITabDef,
  ITabText,
  ITexts,
  ITileText,
  buildTexts,
  diffGuide,
  diffTabs,
  featureIntro,
  featureTabs,
  guideDraft,
  visibleLines
} from '../services/guides';
import { FeaturePivot, GuideText, Rich, useFirstTab, FeatureTitle } from './Guide';
import { ExternalFluentLink } from './ExternalLink';

/** 다른 기능 안의 탭으로 옮긴 기능 */
export interface ISubFeatureInfo {
  key: string;
  icon: string;
  title: string;
  /** 들어 있는 기능 이름 */
  parent: string;
  /** 들어 있는 기능 key */
  parentKey: string;
  /** 켜기·끄기를 적는 설정 칸(없으면 key) */
  stateKey?: string;
}

export interface IFeatureInfo {
  key: string;
  icon: string;
  title: string;
  /** 처음 화면 타일의 쓰는 사람·설명·색(관리자가 고친 것 포함) */
  who?: string;
  desc?: string;
  color?: string;
  /** 담당자가 있는 기능이면 '관리자·담당자' 선택지를 보여 준다 */
  managed?: boolean;
  /** '모두 사용'을 고를 수 없는 기능(M365 간편 관리센터) */
  noAll?: boolean;
}

import { PollView } from './PollView';
import { roleRows } from '../services/roles';
import { AdminNoStudentTeams } from './AdminNoStudentTeams';
import { AdminYearChecklist } from './AdminYearChecklist';
import { NewYearTab } from './AdminNewYear';
import { AdminAccounts } from './AdminAccounts';
import { AdminGraphRunner, useAuWantAutoSync } from './AdminGraphRunner';
import { IRunnerMark, ITaskConfig, RUNNER_MARK_FILE, TASK_FILE, cleanRunnerMark, cleanTaskConfig, oldRunnerText, personWho, runnerDowngradeText } from '../services/graphRunner';
import { AdminAcademic } from './AdminAcademic';
import { AdminPhotos } from './AdminPhotos';
import { AdminPwGrants } from './AdminPwGrants';
import { AdminStudentAccounts } from './AdminStudentAccounts';
import { clearScheduleCache } from '../services/scheduleSource';
import { FEATURE_NAME } from '../services/featureLabels';
/** 선택 칸 글자가 잘리지 않게(줄바꿈) */
const WRAP_DROPDOWN = {
  root: { width: 190 },
  title: { whiteSpace: 'normal', height: 'auto', minHeight: 32, lineHeight: 18, paddingTop: 6, paddingBottom: 6 },
  dropdownItem: { whiteSpace: 'normal', height: 'auto', minHeight: 36, lineHeight: 18, paddingTop: 6, paddingBottom: 6 },
  dropdownItemSelected: { whiteSpace: 'normal', height: 'auto', minHeight: 36, lineHeight: 18, paddingTop: 6, paddingBottom: 6 },
  dropdownOptionText: { whiteSpace: 'normal', overflow: 'visible' },
  caretDownWrapper: { height: '100%', display: 'flex', alignItems: 'center' },
  callout: { maxWidth: 320 }
} as const;

interface IProps {
  data: IAppData;
  graph: Graph;
  config: IAppConfig;
  appName: string;
  appLink?: string;
  /** 지금 처음 화면 순서대로 */
  features: IFeatureInfo[];
  /** 다른 기능 안의 탭으로 옮긴 기능(회람 확인·설문 결과 모으기): 켜기·끄기만, 타일·순서는 없음 */
  subFeatures?: ISubFeatureInfo[];
  /** 기본 순서(되돌리기용) */
  defaultOrder?: string[];
  /** 타일 글 기본값(설명 고치기의 '기본으로') */
  tileDefaults?: { [key: string]: { who: string; desc: string } };
  /** 기능 기본 이름(기능 켜기·끄기에서 이름 바꾸기) */
  nameDefaults?: { [key: string]: string };
  /** '관리자만' 기능 열기 */
  onOpen?: (key: string) => void;
  /** 체크리스트의 '기능 열기'(관리자가 지금 열 수 있는 기능인지·열기) */
  canOpen?: (key: string) => boolean;
  onOpenFeature?: (key: string) => void;
  onSettings: (s: IAppSettings) => void;
  /** 관리 › 부서 공간의 '부서 공간 열기' */
  onOpenDept?: (id: string) => void;
}

type Tab = 'people' | 'features' | 'texts' | 'tabs' | 'teachers' | 'dutyPool' | 'subjects' | 'deptSpaces' | 'homonyms' | 'pwGrants' | 'photos' | 'polls' | 'files' | 'yearList' | 'newYear' | 'mailRunner' | 'runnerTasks' | 'academic' | 'auto' | 'log' | 'home' | 'check';

/**
 * '새 학년도·학생 자료' 안 갈래 key. 갈래를 더하면 여기에도 key를 넣는다
 * → 새 학년도 체크리스트(services/yearChecklist.ts)의 그 갈래 '바로 가기'가 저절로 켜진다.
 */
export const NEW_YEAR_PARTS: string[] = ['year', 'myclass', 'accounts', 'students'];

function when(iso?: string): string {
  if (!iso) return '';
  const d = new Date(iso);
  return shortStamp(d);
}

/** 저장된 실행기가 예전 버전이면 관리 첫 화면 맨 위에 알린다(실행기 탭을 열지 않아도 보이게, 검토 5회차 F5) */
function OldRunnerBar(props: IProps & { go: () => void; tab: string }): React.ReactElement | null {
  const [text, setText] = React.useState<{ t: string; down?: boolean } | undefined>();
  // 탭을 바꿀 때마다 다시 읽는다(실행기 탭에서 다시 준비·저장한 뒤 다른 탭으로 오면 막대가 사라지게, 검토 6회차 G7)
  React.useEffect(() => {
    let live = true;
    // 예전 버전 화면이 실행기를 다시 준비·저장했으면 빨간 막대(R8F-2), 아니면 예전 버전 알림
    const mark = readJson<IRunnerMark>(props.graph, props.data.settingsLoc, RUNNER_MARK_FILE).catch(() => undefined);
    Promise.all([readJson<ITaskConfig>(props.graph, props.data.settingsLoc, TASK_FILE), mark])
      .then(([t, m]) => {
        const tc = t ? cleanTaskConfig(t) : undefined;
        const people = effectiveAdmins(props.config, props.data.settings).concat(m365Managers(props.data.settings));
        // 실행기 탭과 같은 할 일 순서(R9U-5), 저장한 분은 이름(모르면 메일, R10U-3)
        const ctx = { roles: roleStatus().kind, rosterOn: !!tc && !!tc.features.roster && tc.features.roster.on, whoOf: (x: string) => personWho(people, x) };
        const down = runnerDowngradeText(tc, cleanRunnerMark(m), undefined, (props.config.feedbackEmail || '').trim().toLowerCase(), undefined, ctx);
        const old = down || oldRunnerText(tc);
        if (live) setText(old ? { t: old, down: !!down } : undefined);
      })
      .catch(() => undefined);
    return () => {
      live = false;
    };
  }, [props.graph, props.data.settingsLoc, props.tab]);
  if (!text) return null;
  return (
    <MessageBar
      messageBarType={text.down ? MessageBarType.error : MessageBarType.warning}
      isMultiline
      styles={{ root: { marginBottom: 8 } }}
      actions={<DefaultButton text="실행기 자동 작업 열기" onClick={props.go} />}
    >
      {text.t}
    </MessageBar>
  );
}

export function AdminView(props: IProps): React.ReactElement {
  const firstTab = useFirstTab('admin') as Tab;
  const [tab, setTab] = React.useState<Tab>(firstTab);
  const [stay, stayEl] = useStay();
  /** 체크리스트 '바로 가기'로 열 새 학년도·학생 자료 갈래(탭을 직접 누르면 처음 갈래) */
  const [nyPart, setNyPart] = React.useState<string | undefined>();
  // 이메일 없이 이름만 적힌 관리자 항목은 동명이인 권한 상승을 막으려고 적용하지 않는다
  const bareAdmins = unresolvedAdmins(props.config, props.data);
  // 실행기 담임 권한 맞추기가 켜져 있으면 명단이 바뀐 것을 목표 파일에 반영
  useAuWantAutoSync(props.graph, props.data, props.config);
  // 새 학년도 바꾸기가 생년월일·전화를 반별 학생 상세 파일로 저장하게 우리 반 쓰기 함수를 등록
  React.useEffect(() => {
    setDetailWriter(makeDetailWriter(props.graph, props.data.settingsLoc));
    return () => setDetailWriter(undefined);
  }, [props.graph, props.data]);
  return (
    <div>
      <FeatureTitle feature="admin" icon="⚙️" name="관리" />
      <p className={styles.muted} style={{ marginTop: 0 }}>
        관리자에게만 보이는 화면입니다. 여기서 바꾼 설정은 앱 설정 폴더의 &apos;편의 기능 설정.json&apos;(관리자·담당자 명단은 &apos;권한 명단.json&apos;)에 저장되어 모든 선생님께 바로 적용됩니다.
      </p>
      {bareAdmins.length > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginBottom: 8 } }}>
          이메일 없는 관리자 항목 {bareAdmins.length}개({bareAdmins.map((p) => p.name).join(', ')})는 이메일이 없어 관리자로 적용되지 않습니다. 담당자·권한 탭의 관리자 &apos;바꾸기&apos;에서 목록으로 다시 지정해 주세요.
        </MessageBar>
      )}
      {/* 실행기 탭에는 같은 글의 막대가 따로 있어 맨 위 막대는 숨긴다 */}
      {tab !== 'runnerTasks' && <OldRunnerBar {...props} tab={tab} go={() => stay(() => setTab('runnerTasks'))} />}
      {stayEl}
      <LegacyFileBar graph={props.graph} data={props.data} config={props.config} />
      <FeaturePivot
        feature="admin"
        selected={tab}
        onSelect={(k) => {
          if (k !== tab) setNyPart(undefined);
          setTab(k as Tab);
        }}
        icons={{ people: 'People', features: 'Switch', texts: 'Edit', tabs: 'Tab', teachers: 'Group', dutyPool: 'Contact', subjects: 'BulletedTreeList', deptSpaces: 'Org', homonyms: 'ContactLink', pwGrants: 'Permissions', photos: 'ContactCard', polls: 'BarChartVertical', files: 'Link', yearList: 'CheckList', newYear: 'Education', runnerTasks: 'Robot', academic: 'Calendar', auto: 'Ringer', log: 'History', home: 'Megaphone', check: 'Health' }}
      />
      <div className={styles.lookupBody}>
        {tab === 'people' && <PeopleTab {...props} />}
        {tab === 'features' && <FeaturesTab {...props} />}
        {tab === 'texts' && <TextsTab {...props} />}
        {tab === 'tabs' && <TabOrderTab {...props} />}
        {tab === 'teachers' && <TeachersTab {...props} />}
        {tab === 'dutyPool' && <DutyPoolPanel data={props.data} graph={props.graph} config={props.config} onSettings={props.onSettings} kinds={DUTY_KINDS} syncAll />}
        {tab === 'subjects' && <SubjectsTab {...props} />}
        {tab === 'deptSpaces' && <DeptSpacesTab {...props} />}
        {tab === 'homonyms' && <HomonymsTab {...props} />}
        {tab === 'pwGrants' && <AdminPwGrants graph={props.graph} data={props.data} config={props.config} appName={props.appName} appLink={props.appLink} />}
        {tab === 'photos' && <AdminPhotos graph={props.graph} data={props.data} />}
        {tab === 'polls' && <PollView graph={props.graph} data={props.data} config={props.config} appLink={props.appLink} allMode />}
        {tab === 'files' && <FilesTab {...props} />}
        {tab === 'yearList' && (
          <AdminYearChecklist
            data={props.data}
            graph={props.graph}
            config={props.config}
            appName={props.appName}
            appLink={props.appLink}
            tabs={tabDefs('admin').map((t) => t.key)}
            parts={NEW_YEAR_PARTS}
            canOpen={props.canOpen}
            onOpenFeature={props.onOpenFeature}
            onGo={(t, part) =>
              stay(() => {
                setNyPart(t === 'newYear' ? part : undefined);
                setTab((t === 'mailRunner' ? 'runnerTasks' : t) as Tab);
                if (typeof window !== 'undefined' && window.scrollTo) window.scrollTo(0, 0);
              })
            }
          />
        )}
        {tab === 'newYear' && <NewYearArea {...props} initialPart={nyPart} />}
        {(tab === 'runnerTasks' || tab === 'mailRunner') && <AdminGraphRunner graph={props.graph} data={props.data} config={props.config} onSettings={props.onSettings} />}
        {tab === 'academic' && <AdminAcademic data={props.data} graph={props.graph} onSettings={props.onSettings} />}
        {tab === 'auto' && <AutoTab {...props} />}
        {tab === 'log' && <LogTab {...props} />}
        {tab === 'home' && <HomeTab {...props} />}
        {tab === 'check' && <CheckTab {...props} />}
      </div>
    </div>
  );
}

/** 설정 저장. save는 저장된 설정을 돌려준다(실패하면 undefined: 적던 칸을 비우거나 됐다고 알리지 않게) */
function useSaver(props: IProps): [(next: IAppSettings, key: string, what: string) => Promise<IAppSettings | undefined>, { busy: boolean; msg?: { ok: boolean; text: string } }] {
  const [state, setState] = React.useState<{ busy: boolean; msg?: { ok: boolean; text: string } }>({ busy: false });
  useLeaveGuard(state.busy);
  const save = async (next: IAppSettings, key: string, what: string): Promise<IAppSettings | undefined> => {
    setState({ busy: true });
    try {
      const saved = await saveSettingsAs(props.graph, props.data, next, key, shortName(props.data.me.displayName));
      props.onSettings(saved);
      audit('admin', `${what} 바꿈`);
      setState({ busy: false, msg: { ok: true, text: `${what}을(를) 저장했습니다. 선생님들이 앱을 새로 열면 적용됩니다.` } });
      return saved;
    } catch (e) {
      setState({ busy: false, msg: { ok: false, text: `저장하지 못했습니다. ${friendlyError(e)}` } });
      return undefined;
    }
  };
  return [save, state];
}

function SaveMsg(p: { msg?: { ok: boolean; text: string } }): React.ReactElement | null {
  if (!p.msg) return null;
  return (
    <MessageBar messageBarType={p.msg.ok ? MessageBarType.success : MessageBarType.error} isMultiline styles={{ root: { marginTop: 8 } }}>
      {p.msg.text}
    </MessageBar>
  );
}

function LastChange(p: { settings: IAppSettings; k: string }): React.ReactElement | null {
  const c = p.settings.changes && p.settings.changes[p.k];
  if (!c) return null;
  return (
    <span className={styles.muted} style={{ fontSize: 12 }}>
      최근 변경: {c.by} · {when(c.at)}
    </span>
  );
}

function PeopleTab(props: IProps): React.ReactElement {
  const { data, config } = props;
  const [edit, setEdit] = React.useState<string | undefined>();
  const [note, setNote] = React.useState<string | undefined>();
  const rows = roleRows(config, data);
  const cur = rows.find((r) => r.key === edit);
  return (
    <div>
      <RolesPanel {...props} />
      <h4 className={styles.mySetHead}>👥 역할별 담당자</h4>
      {note && (
        <MessageBar messageBarType={MessageBarType.info} onDismiss={() => setNote(undefined)}>
          {note}
        </MessageBar>
      )}
      <div className={styles.tableWrap}>
        <table className={`${styles.table} ${styles.adminRoleTable}`}>
          <thead>
            <tr>
              <th>역할</th>
              <th>지금 맡은 선생님</th>
              <th />
            </tr>
          </thead>
          <tbody>
            {rows.map((r) => (
              <tr key={r.key}>
                <td className={styles.adminRoleCol}>
                  <b>{r.role}</b>
                  <div className={styles.muted} style={{ fontSize: 12 }}>
                    {r.desc}
                  </div>
                </td>
                <td>
                  <div className={styles.ccSummary} style={{ margin: 0 }}>
                    {r.list.length ? (
                      r.list.map((p) => {
                        // 관리자 줄: 이메일 없이 이름만 적힌 항목은 적용되지 않으므로 칩으로 구분
                        const bare = r.key === 'admins' && noEmailPeople([p]).length > 0;
                        return (
                          <span
                            key={p.email || p.name}
                            className={bare ? `${styles.roleTag} ${styles.roleTagBare}` : styles.roleTag}
                            title={bare ? '이메일이 없어 관리자로 적용되지 않습니다' : undefined}
                          >
                            {p.name}
                            {bare && <span className={styles.bareMark}>⚠ 이메일 없음</span>}
                          </span>
                        );
                      })
                    ) : (
                      <span className={styles.muted}>없음(관리자만)</span>
                    )}
                  </div>
                  <LastChange settings={data.settings} k={r.key} />
                </td>
                <td className={styles.adminRoleAct}>
                  <DefaultButton text="바꾸기" onClick={() => setEdit(r.key)} />
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      {cur && (
        <ManagerPicker
          graph={props.graph}
          data={data}
          config={config}
          appName={props.appName}
          appLink={props.appLink}
          settingsKey={cur.key}
          role={cur.role}
          current={cur.list}
          apply={cur.apply}
          onSettings={props.onSettings}
          onNotified={(r) => setNote(`새로 들어온 ${r.sent}명께 채팅으로 알렸습니다.${r.failed.length ? ` (못 보냄: ${r.failed.join(', ')})` : ''}`)}
          onDismiss={() => setEdit(undefined)}
        />
      )}
    </div>
  );
}

// ---------------------------------------------------------------- 기능 켜기·끄기

type Choice = 'all' | 'managers' | 'paused' | 'hidden';
const CHOICES: { key: Choice; text: string; tip: string }[] = [
  { key: 'all', text: '모두 사용', tip: '모든 선생님이 씁니다' },
  { key: 'managers', text: '관리자·담당자', tip: '관리자와 이 기능 담당자에게만 보이고, 다른 선생님께는 보이지 않습니다' },
  { key: 'paused', text: '점검 중', tip: '관리자만 쓰고, 선생님께는 회색 점검 중 타일로 보입니다' },
  { key: 'hidden', text: '숨김', tip: '관리자만 쓰고, 선생님께는 타일이 보이지 않습니다' }
];
const choiceOf = (v: IFeatureState): Choice => (v.mode === 'all' ? 'all' : v.mode === 'managers' ? 'managers' : v.hide ? 'hidden' : 'paused');
const fromChoice = (v: IFeatureState, c: Choice): IFeatureState =>
  c === 'all' || c === 'managers' ? { mode: c, note: v.note } : { mode: 'admin', note: v.note, hide: c === 'hidden' };

function FeaturesTab(props: IProps): React.ReactElement {
  const { data } = props;
  const subs = props.subFeatures || [];
  // 켜기·끄기를 정하는 기능 = 타일 기능 + 다른 기능 안 탭
  const allKeys = props.features.map((f) => f.key).concat(subs.map((f) => f.stateKey || f.key));
  const draftOf = (s: IAppSettings, k: string): IFeatureState => fromChoice(featureState(s, k), choiceOf(featureState(s, k)));
  const [draft, setDraft] = React.useState<{ [k: string]: IFeatureState }>(() => {
    const d: { [k: string]: IFeatureState } = {};
    allKeys.forEach((k) => (d[k] = draftOf(data.settings, k)));
    return d;
  });
  const [save, st] = useSaver(props);
  const [order, setOrder] = React.useState<string[]>(() => props.features.map((f) => f.key));
  const byKey = (k: string): IFeatureInfo => props.features.find((f) => f.key === k)!;
  const rows = order.filter((k) => props.features.some((f) => f.key === k)).map(byKey);
  const defName = (k: string): string => (props.nameDefaults && props.nameDefaults[k]) || byKey(k).title;
  const namesOf = (s: IAppSettings): { [k: string]: string } => (s.texts && s.texts.names) || {};
  const savedNames = namesOf(data.settings);
  const [names, setNames] = React.useState<{ [k: string]: string }>(() => {
    const d: { [k: string]: string } = {};
    props.features.forEach((f) => (d[f.key] = savedNames[f.key] || defName(f.key)));
    return d;
  });
  // 저장하면 다른 관리자가 그사이 바꾼 것까지 합친 설정이 온다: 내가 손대지 않은 칸은 그 값으로 맞춘다
  // (옛 값으로 두면 다음 저장 때 내가 바꾼 것으로 보여 되돌린다)
  const seen = React.useRef({ settings: data.settings, order: props.features.map((f) => f.key) });
  React.useEffect(() => {
    const old = seen.current;
    const now = { settings: data.settings, order: props.features.map((f) => f.key) };
    seen.current = now;
    if (old.settings !== now.settings) {
      setDraft((d) => {
        const n = { ...d };
        allKeys.forEach((k) => {
          const a = draftOf(old.settings, k);
          if (choiceOf(a) === choiceOf(d[k]) && (a.note || '') === (d[k].note || '')) n[k] = draftOf(now.settings, k);
        });
        return n;
      });
      setNames((d) => {
        const n = { ...d };
        props.features.forEach((f) => {
          if (d[f.key] === (namesOf(old.settings)[f.key] || defName(f.key))) n[f.key] = namesOf(now.settings)[f.key] || defName(f.key);
        });
        return n;
      });
    }
    if (old.order.join() !== now.order.join()) setOrder((o) => (o.join() === old.order.join() ? now.order : o));
  }, [data.settings, props.features]);
  /** 저장할 이름: 비었거나 기본과 같으면 뺀다 */
  const cleanNames = (): { [k: string]: string } => {
    const out: { [k: string]: string } = {};
    props.features.forEach((f) => {
      const v = clampText((names[f.key] || '').trim(), TILE_NAME_MAX);
      if (v && v !== defName(f.key)) out[f.key] = v;
    });
    // 타일이 아닌 기능(다른 기능 안 탭 등)에 예전에 저장한 이름은 그대로 둔다
    Object.keys(savedNames).forEach((k) => {
      if (!props.features.some((f) => f.key === k)) out[k] = savedNames[k];
    });
    return out;
  };
  const sortedJson = (o: { [k: string]: string }): string => JSON.stringify(Object.keys(o).sort().map((k) => [k, o[k]]));
  const namesDirty = sortedJson(cleanNames()) !== sortedJson(savedNames);
  const orderDirty = rows.map((f) => f.key).join() !== props.features.map((f) => f.key).join();
  const ds = useDragSort();
  const moveTo = (a: number, b: number): void => setOrder(reorder(order, order.indexOf(rows[a].key), order.indexOf(rows[b].key)));
  const dirty =
    orderDirty ||
    namesDirty ||
    allKeys.some((k) => {
      const a = featureState(data.settings, k);
      const b = draft[k];
      return a.mode !== b.mode || choiceOf(a) !== choiceOf(b) || (a.note || '') !== (b.note || '');
    });
  // 저장할 이름은 빈칸을 다듬어 적으므로 다듬은 값끼리 견준다(예전에 저장한 이름만으로는 묻지 않게)
  const shownName = (k: string, v: string | undefined): string => clampText((v || '').trim(), TILE_NAME_MAX) || defName(k);
  const typed =
    orderDirty ||
    props.features.some((f) => shownName(f.key, names[f.key]) !== shownName(f.key, savedNames[f.key])) ||
    allKeys.some((k) => {
      const a = draftOf(data.settings, k);
      return choiceOf(a) !== choiceOf(draft[k]) || (a.note || '') !== (draft[k].note || '');
    });
  useLeaveGuard(typed && 'dirty');
  return (
    <div>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        <b>관리자·담당자</b>(수업 변경 안내·지도 당번처럼 담당자가 있는 기능)는 관리자와 담당자에게만 타일이 보입니다. 부서 공간의 ‘자주 쓰는 기능’에 넣으면 그 부서 선생님도 부서 공간에서 엽니다(M365 간편 관리센터 빼고). <b>점검 중</b>·<b>숨김</b>은 관리자만 쓸 수 있고, 선생님들께는 &apos;점검 중&apos; 회색 타일로 보이거나(점검 중) 아예 보이지 않습니다(숨김). 새 기능을 먼저 시험하거나
        잠시 멈출 때 씁니다. 관리자는 회색 타일의 <b>관리자로 열기</b>나 아래 <b>열기 →</b>로 들어갑니다. 적은 안내 문구는 회색 타일에 나옵니다.
      </p>
      <p className={styles.muted}>
        줄 왼쪽 <b>손잡이</b>를 끌어서 처음 화면 타일 순서를 바꿉니다(위에 있을수록 앞). 모든 선생님 화면에 같은 순서로 보이고(처음 화면에서 <b>↕ 순서 바꾸기</b>로 자기 순서를 정한 선생님은 그 순서가 먼저), ⚙️ 관리 타일은 늘 맨 끝입니다. 기능 <b>이름</b>을 바꾸면 처음 화면 타일과 기능 화면 제목이 바뀝니다(비우면 기본 이름).
        {props.defaultOrder && (
          <Link style={{ marginLeft: 8 }} onClick={() => setOrder(props.defaultOrder!.filter((k) => props.features.some((f) => f.key === k)))}>
            기본 순서로
          </Link>
        )}
      </p>
      <div className={styles.tableWrap}>
        <table className={styles.table}>
          <thead>
            <tr>
              <th>순서</th>
              <th>기능</th>
              <th>상태</th>
              <th>점검 중 안내 문구(선택)</th>
            </tr>
          </thead>
          <tbody>
            {rows.map((f, i) => {
              const v = draft[f.key];
              return (
                <tr key={f.key} ref={ds.rowRef('feat', i)} className={ds.rowClass('feat', i)}>
                  <td style={{ whiteSpace: 'nowrap' }}>
                    <span className={styles.muted} style={{ display: 'inline-block', width: 18 }}>
                      {i + 1}
                    </span>
                    {ds.handle('feat', i, rows.length, f.title, moveTo)}
                  </td>
                  <td style={{ minWidth: 230 }}>
                    <div className={styles.featName}>
                      <span>{f.icon}</span>
                      <TextField
                        ariaLabel={`${defName(f.key)} 이름`}
                        value={names[f.key] || ''}
                        placeholder={defName(f.key)}
                        maxLength={TILE_NAME_MAX}
                        onChange={(_, t) => setNames({ ...names, [f.key]: t || '' })}
                        styles={{ root: { flex: 1, minWidth: 150 }, field: { fontWeight: 600 } }}
                      />
                    </div>
                    {(names[f.key] || '').trim() && names[f.key].trim() !== defName(f.key) && <div className={styles.muted} style={{ fontSize: 12 }}>기본 이름: {defName(f.key)}</div>}
                    {props.onOpen && featureState(data.settings, f.key).mode === 'admin' && (
                      <Link style={{ marginLeft: 8 }} onClick={() => props.onOpen && props.onOpen(f.key)}>
                        열기 →
                      </Link>
                    )}
                    <div>
                      <LastChange settings={data.settings} k={`features.${f.key}`} />
                    </div>
                  </td>
                  <td>
                    <div className={styles.segment}>
                      {CHOICES.filter((c) => (c.key !== 'managers' || f.managed) && !(c.key === 'all' && f.noAll)).map((c) => (
                        <button
                          key={c.key}
                          type="button"
                          title={c.tip}
                          className={choiceOf(v) === c.key ? styles.segOn : ''}
                          onClick={() => setDraft({ ...draft, [f.key]: fromChoice(v, c.key) })}
                        >
                          {c.text}
                        </button>
                      ))}
                    </div>
                  </td>
                  <td style={{ minWidth: 220 }}>
                    <TextField
                      value={v.note || ''}
                      placeholder="예: 12월 10일까지 점검합니다"
                      disabled={choiceOf(v) !== 'paused'}
                      onChange={(_, t) => setDraft({ ...draft, [f.key]: { ...v, note: t || '' } })}
                    />
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
      {subs.length > 0 && (
        <>
          <div className={styles.sectionTitle} style={{ marginTop: 16 }}>
            다른 기능 안의 탭
          </div>
          <p className={styles.muted} style={{ marginTop: 0 }}>
            처음 화면 타일 없이 다른 기능 안의 탭으로 들어 있습니다. <b>들어 있는 기능을 쓸 수 있는 선생님께만</b> 보이고, 탭 이름·순서는 <b>탭 순서·이름</b>에서 바꿉니다.
          </p>
          <div className={styles.tableWrap}>
            <table className={styles.table}>
              <thead>
                <tr>
                  <th>기능</th>
                  <th>들어 있는 곳</th>
                  <th>상태</th>
                  <th>점검 중 안내 문구(선택)</th>
                </tr>
              </thead>
              <tbody>
                {subs.map((f) => {
                  const sk = f.stateKey || f.key;
                  const v = draft[sk];
                  return (
                    <tr key={f.key}>
                      <td style={{ whiteSpace: 'nowrap' }}>
                        {f.icon} <b>{f.title}</b>
                        {props.onOpen && featureState(data.settings, sk).mode === 'admin' && (
                          <Link style={{ marginLeft: 8 }} onClick={() => props.onOpen && props.onOpen(f.key)}>
                            열기 →
                          </Link>
                        )}
                        <div>
                          <LastChange settings={data.settings} k={`features.${sk}`} />
                        </div>
                      </td>
                      <td>
                        {f.parent} 안 탭
                        {draft[f.parentKey] && choiceOf(draft[f.parentKey]) !== 'all' && choiceOf(v) !== 'hidden' && (
                          <div className={styles.badText} style={{ fontSize: 12 }}>
                            ‘{f.parent}’이(가) 모두 사용이 아니라 이 탭도 그 기능을 쓸 수 있는 분께만 보입니다.
                          </div>
                        )}
                      </td>
                      <td>
                        <div className={styles.segment}>
                          {CHOICES.filter((c) => c.key !== 'managers' || choiceOf(v) === 'managers').map((c) => (
                            <button key={c.key} type="button" title={c.tip} className={choiceOf(v) === c.key ? styles.segOn : ''} onClick={() => setDraft({ ...draft, [sk]: fromChoice(v, c.key) })}>
                              {c.text}
                            </button>
                          ))}
                        </div>
                      </td>
                      <td style={{ minWidth: 220 }}>
                        <TextField
                          ariaLabel={`${f.title} 점검 중 안내 문구`}
                          value={v.note || ''}
                          placeholder="예: 12월 10일까지 점검합니다"
                          disabled={choiceOf(v) !== 'paused'}
                          onChange={(_, t) => setDraft({ ...draft, [sk]: { ...v, note: t || '' } })}
                        />
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </>
      )}
      <div className={styles.composeSend} style={{ marginTop: 12 }}>
        <PrimaryButton
          text={st.busy ? '저장 중...' : '저장'}
          disabled={!dirty || st.busy}
          onClick={() => {
            // 바꾼 기능만 적는다(다른 관리자가 그사이 바꾼 기능을 내 화면의 옛 값으로 되돌리지 않도록)
            const features: { [k: string]: IFeatureState } = { ...(data.settings.features || {}) };
            const touched = allKeys.filter((k) => {
              const a = featureState(data.settings, k);
              const b = draft[k];
              return choiceOf(a) !== choiceOf(b) || (a.note || '') !== (b.note || '');
            });
            touched.forEach((k) => {
              const v = draft[k];
              // 기본값이 기능마다 달라(수업 변경 = 관리자·담당자) 바꾼 것은 상태를 모두 적어 둔다
              features[k] = { mode: v.mode, ...(v.note ? { note: v.note } : {}), ...(v.mode === 'admin' && v.hide ? { hide: true } : {}) };
            });
            const changed = allKeys
              .filter((k) => {
                const a = featureState(data.settings, k);
                return choiceOf(a) !== choiceOf(draft[k]);
              })
              .map((k) => `features.${k}`);
            const featureOrder = orderDirty ? rows.map((f) => f.key) : data.settings.featureOrder;
            const nm = cleanNames();
            const texts = { ...(data.settings.texts || {}) };
            if (namesDirty) {
              if (Object.keys(nm).length) texts.names = nm;
              else delete texts.names;
            }
            save(
              {
                ...data.settings,
                features: Object.keys(features).length ? features : undefined,
                featureOrder,
                texts: Object.keys(texts).length ? texts : undefined
              },
              changed[0] || (orderDirty ? 'featureOrder' : namesDirty ? 'names' : 'features'),
              orderDirty && !changed.length ? '기능 순서' : namesDirty && !changed.length ? '기능 이름' : '기능 켜기·끄기'
            ).catch(() => undefined);
          }}
        />
      </div>
      <SaveMsg msg={st.msg} />
    </div>
  );
}

// ---------------------------------------------------------------- 설명 고치기

const WHO_OPTIONS: { key: GuideWho; text: string }[] = [
  { key: 'all', text: '모두에게' },
  { key: 'managers', text: '관리자·담당자만' },
  { key: 'managerOnly', text: '담당자만' },
  { key: 'admin', text: '관리자만' }
];
/** 담당자가 있어 '관리자·담당자만' 줄이 뜻이 있는 기능 */
const MANAGED_GUIDES = ['classChange', 'enrollment', 'duty', 'training', 'm365', 'ttMake', 'classAssign'];
type Viewer = 'teacher' | 'manager' | 'admin';

function TextsTab(props: IProps): React.ReactElement {
  const { data } = props;
  const defaults = props.tileDefaults || {};
  const texts = data.settings.texts;
  const initOf = (texts: ITexts | undefined): { tiles: { [k: string]: ITileText }; guides: { [id: string]: IGuideDraft }; tabs: { [f: string]: { key: string; name: string }[] }; intros: { [f: string]: string } } => {
    const tiles: { [k: string]: ITileText } = {};
    props.features.forEach((f) => {
      const d = defaults[f.key];
      if (!d) return;
      const o = (texts && texts.tiles && texts.tiles[f.key]) || {};
      tiles[f.key] = { who: o.who !== undefined ? o.who : d.who, desc: o.desc !== undefined ? o.desc : d.desc };
    });
    const guides: { [id: string]: IGuideDraft } = {};
    GUIDES.forEach((g) => (guides[g.id] = guideDraft(g.id, texts)));
    const tabs: { [f: string]: { key: string; name: string }[] } = {};
    Object.keys(FEATURE_TABS).forEach((f) => (tabs[f] = featureTabs(f, texts)));
    const intros: { [f: string]: string } = {};
    // 다른 기능 안 탭의 소개 글은 화면에 안 나오지만 저장된 값은 지우지 않게 함께 둔다
    props.features.concat((props.subFeatures || []) as IFeatureInfo[]).forEach((f) => (intros[f.key] = featureIntro(f.key, texts)));
    return { tiles, guides, tabs, intros };
  };
  const init = React.useMemo(() => initOf(texts), [texts]);
  const [tiles, setTiles] = React.useState(init.tiles);
  const [guides, setGuides] = React.useState(init.guides);
  const [intros, setIntros] = React.useState(init.intros);
  const [sel, setSel] = React.useState('home');
  const [viewer, setViewer] = React.useState<Viewer>('teacher');
  const [save, st] = useSaver(props);
  useFollow(init, (was, now) => {
    setTiles((d) => followKeys(d, was.tiles, now.tiles));
    setGuides((d) => followKeys(d, was.guides, now.guides));
    setIntros((d) => followKeys(d, was.intros, now.intros));
  });

  const subSections = (props.subFeatures || []).map((f) => ({ key: f.key, icon: f.icon, title: `${f.title}(${f.parent} 안)` }));
  const sections = [{ key: 'home', icon: '🏠', title: '처음 화면 안내' }, ...props.features, ...subSections, { key: 'admin', icon: '⚙️', title: '관리' }].filter(
    (f) => f.key === 'home' || !!defaults[f.key] || GUIDES.some((g) => g.feature === f.key)
  );
  const guidesOf = (key: string): IGuideDef[] => GUIDES.filter((g) => g.feature === key);
  // 탭 이름·순서는 '탭 순서·이름' 탭에서 고친다. 여기서는 저장된 것을 그대로 둔다
  const names = texts && texts.names;
  const built = buildTexts(tiles, defaults, guides, { tabs: init.tabs, intros, names });
  const savedTexts = buildTexts(init.tiles, defaults, init.guides, { tabs: init.tabs, intros: init.intros, names });
  const dirty = !same(built || {}, savedTexts || {});
  useLeaveGuard(dirty && 'dirty');
  // 저장 단추와 같이 다듬은 값끼리 견준다(끝의 줄바꿈·빈 줄은 저장하지 않으므로 '저장 전'이 아님, R4H-4)
  const partOf = (t: ITexts | undefined, key: string): unknown[] => [
    t && t.tiles && t.tiles[key],
    t && t.intros && t.intros[key],
    guidesOf(key).map((g) => t && t.guides && t.guides[g.id])
  ];
  const unsaved = (key: string): boolean => !same(partOf(built, key), partOf(savedTexts, key));
  const customized = (key: string): boolean =>
    !!built &&
    (!!(built.tiles && built.tiles[key]) ||
      !!(built.intros && built.intros[key] !== undefined) ||
      guidesOf(key).some((g) => !!(built.guides && built.guides[g.id])));
  const tileChanged = (key: string): boolean => !!(built && built.tiles && built.tiles[key]);
  const visibleFor = (key: string): boolean => {
    const s = featureState(data.settings, key);
    if (s.mode === 'all') return true;
    if (s.mode === 'managers') return viewer !== 'teacher';
    return !s.hide;
  };
  const cur = sections.find((f) => f.key === sel) || sections[0];
  const info = props.features.find((f) => f.key === cur.key);
  const tile = tiles[cur.key];

  return (
    <div>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        처음 화면 타일의 설명, 기능 화면 맨 위 소개 글, 기능을 열면 위에 나오는 💡 안내 상자의 글을 고칩니다(기능 안 탭의 이름·순서는 옆 <b>탭 순서·이름</b>에서 바꿉니다). 필요 없는 줄은 🗑로 지우고, 필요한 줄은 <b>+ 줄 추가</b>로 넣어 주세요. 줄마다 <b>보일 사람</b>을 정하면 관리자나
        담당자에게만 보이게 할 수 있습니다. 글 속에서 <b>**이렇게**</b> 별표 두 개로 감싸면 굵게 보입니다. 고치지 않은 글은 앱이 업데이트될 때 새 기본 글로 바뀝니다.
      </p>
      <div className={styles.chatSplit}>
        <div className={styles.pickPanel}>
          <div className={styles.panelTitle}>기능 고르기</div>
          {sections.map((f) => (
            <button key={f.key} type="button" className={`${styles.dmItem} ${f.key === cur.key ? styles.dmOn : ''}`} onClick={() => setSel(f.key)}>
              <span style={{ width: 24, textAlign: 'center' }}>{f.icon}</span>
              <span className={styles.dmWho}>{f.title}</span>
              {unsaved(f.key) ? (
                <span className={styles.txDirty} title="저장하지 않은 고침">
                  ● 저장 전
                </span>
              ) : (
                customized(f.key) && <span className={styles.txMine}>고침</span>
              )}
            </button>
          ))}
          <div className={styles.composeSend} style={{ marginTop: 12 }}>
            <PrimaryButton
              text={st.busy ? '저장 중...' : '설명 저장'}
              disabled={!dirty || st.busy}
              onClick={() =>
                save({ ...data.settings, texts: built }, 'texts', '설명')
                  .then((s) => {
                    if (!s) return;
                    // 저장된(다듬은) 글로 칸을 맞춘다. 저장하는 동안 더 적은 칸은 그대로(R4H-4)
                    const now = initOf(s.texts);
                    setTiles((d) => followKeys(d, tiles, now.tiles));
                    setGuides((d) => followKeys(d, guides, now.guides));
                    setIntros((d) => followKeys(d, intros, now.intros));
                  })
                  .catch(() => undefined)
              }
            />
          </div>
          <div style={{ marginTop: 6 }}>
            <LastChange settings={data.settings} k="texts" />
          </div>
          {dirty && <p className={styles.muted}>저장하지 않은 고침이 있습니다. 모든 기능의 고침을 한 번에 저장합니다.</p>}
          <SaveMsg msg={st.msg} />
        </div>

        <div className={styles.composePanel}>
          <div className={styles.panelTitle}>
            {cur.icon} {cur.title}
            <span className={styles.spacer} />
            <span className={styles.muted} style={{ fontWeight: 400, fontSize: 12 }}>
              미리 보기:
            </span>
            <div className={styles.segment}>
              {(
                [
                  ['teacher', '일반 선생님'],
                  ['manager', '담당자'],
                  ['admin', '관리자']
                ] as [Viewer, string][]
              ).map(([k, t]) => (
                <button key={k} type="button" className={viewer === k ? styles.segOn : ''} onClick={() => setViewer(k)}>
                  {t}
                </button>
              ))}
            </div>
          </div>

          {tile && (
            <div className={styles.txBox}>
              <div className={styles.panelTitle}>
                🧱 처음 화면 타일
                <span className={styles.spacer} />
                {tileChanged(cur.key) && (
                  <Link onClick={() => setTiles({ ...tiles, [cur.key]: { ...defaults[cur.key] } })} style={{ fontWeight: 400 }}>
                    기본으로 되돌리기
                  </Link>
                )}
              </div>
              <div className={styles.txTile}>
                <div style={{ flex: '1 1 260px', minWidth: 0 }}>
                  <TextField
                    label="쓰는 사람(타일 위 색 글씨, 비우면 안 보임)"
                    value={tile.who || ''}
                    maxLength={TILE_WHO_MAX}
                    placeholder="(비어 있음: 타일에 안 보임)"
                    onChange={(_, v) => setTiles({ ...tiles, [cur.key]: { ...tile, who: v || '' } })}
                  />
                  <TextField
                    label={`설명(${TILE_DESC_MAX}자까지)`}
                    multiline
                    autoAdjustHeight
                    maxLength={TILE_DESC_MAX}
                    value={tile.desc || ''}
                    placeholder={defaults[cur.key].desc}
                    onChange={(_, v) => setTiles({ ...tiles, [cur.key]: { ...tile, desc: v || '' } })}
                  />
                </div>
                <div className={`${styles.roleCard} ${styles.txTilePreview}`} style={{ borderTopColor: info && info.color }} aria-hidden="true">
                  <div className={styles.icon} style={{ background: info && info.color ? `${info.color}22` : undefined }}>
                    {cur.icon}
                  </div>
                  <h2>{cur.title}</h2>
                  {tile.who && tile.who.trim() && (
                    <div className={styles.who} style={{ color: info && info.color }}>
                      {tile.who}
                    </div>
                  )}
                  {tile.desc && tile.desc.trim() && (
                    <p>
                      <Rich text={tile.desc} />
                    </p>
                  )}
                </div>
              </div>
            </div>
          )}

          {cur.key !== 'home' && cur.key !== 'admin' && !(props.subFeatures || []).some((f) => f.key === cur.key) && (
            <div className={styles.txBox}>
              <div className={styles.panelTitle}>
                🔝 기능 화면 맨 위 소개 글
                <span className={styles.spacer} />
                {(intros[cur.key] || '').trim() !== (FEATURE_INTROS[cur.key] || '') && (
                  <Link onClick={() => setIntros({ ...intros, [cur.key]: FEATURE_INTROS[cur.key] || '' })} style={{ fontWeight: 400 }}>
                    기본으로 되돌리기
                  </Link>
                )}
              </div>
              <TextField
                ariaLabel="기능 화면 맨 위 소개 글"
                multiline
                autoAdjustHeight
                value={intros[cur.key] || ''}
                placeholder="기능 이름 바로 아래에 회색 글씨로 보입니다(비우면 안 보임)"
                onChange={(_, v) => setIntros({ ...intros, [cur.key]: v || '' })}
              />
            </div>
          )}

          {guidesOf(cur.key).map((g) => (
            <GuideEditor
              key={g.id}
              def={g}
              draft={guides[g.id]}
              onChange={(d) => setGuides({ ...guides, [g.id]: d })}
              features={props.features.concat((props.subFeatures || []).map((f) => ({ key: f.key, icon: f.icon, title: `${f.title}(${f.parent} 안 탭)` })))}
              managed={MANAGED_GUIDES.indexOf(cur.key) >= 0}
              viewer={viewer}
              visible={visibleFor}
            />
          ))}
          {!tile && !guidesOf(cur.key).length && <p className={styles.muted}>이 기능에는 고칠 설명이 없습니다.</p>}
        </div>
      </div>
    </div>
  );
}

/** 관리 › 탭 순서·이름: 기능 안 탭의 순서와 이름 */
function TabOrderTab(props: IProps): React.ReactElement {
  const { data } = props;
  const texts = data.settings.texts;
  const initOf = (texts: ITexts | undefined): { [f: string]: { key: string; name: string }[] } => {
    const tabs: { [f: string]: { key: string; name: string }[] } = {};
    Object.keys(FEATURE_TABS).forEach((f) => (tabs[f] = featureTabs(f, texts)));
    return tabs;
  };
  const init = React.useMemo(() => initOf(texts), [texts]);
  const [tabs, setTabs] = React.useState(init);
  const [save, st] = useSaver(props);
  useFollow(init, (was, now) => setTabs((d) => followKeys(d, was, now)));
  const subSections = (props.subFeatures || []).map((f) => ({ key: f.key, icon: f.icon, title: `${f.title}(${f.parent} 안)` }));
  const sections = [...props.features, ...subSections, { key: 'admin', icon: '⚙️', title: '관리' }].filter((f) => tabDefs(f.key).length > 1);
  const [sel, setSel] = React.useState(sections.length ? sections[0].key : '');
  const cur = sections.find((f) => f.key === sel) || sections[0];

  const builtTabs: { [f: string]: ITabText } = {};
  Object.keys(tabs).forEach((f) => {
    const x = diffTabs(f, tabs[f]);
    if (x) builtTabs[f] = x;
  });
  const next: ITexts = { ...(texts || {}) };
  if (Object.keys(builtTabs).length) next.tabs = builtTabs;
  else delete next.tabs;
  const dirty = !same(builtTabs, (texts && texts.tabs) || {}) && !same(tabs, init);
  useLeaveGuard(dirty && 'dirty');
  // 저장 단추와 같이 다듬은 값끼리 견준다(비운 이름은 기본 이름과 같음, R4H-4)
  const unsaved = (key: string): boolean => !same(diffTabs(key, tabs[key] || []), diffTabs(key, init[key] || []));
  const changed = (key: string): boolean => !!builtTabs[key];

  if (!cur) return <p className={styles.muted}>탭이 여러 개인 기능이 없습니다.</p>;
  return (
    <div>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        기능 안에 있는 탭의 <b>순서</b>와 <b>이름</b>을 바꿉니다. 왼쪽에서 기능을 고르고 손잡이를 끌어서 순서를, 글 칸에서 이름을 바꾼 뒤 <b>탭 저장</b>을 눌러 주세요. 맨 위 탭이 기능을 열 때 처음 보이는 탭입니다.
      </p>
      <div className={styles.chatSplit}>
        <div className={styles.pickPanel}>
          <div className={styles.panelTitle}>기능 고르기</div>
          {sections.map((f) => (
            <button key={f.key} type="button" className={`${styles.dmItem} ${f.key === cur.key ? styles.dmOn : ''}`} onClick={() => setSel(f.key)}>
              <span style={{ width: 24, textAlign: 'center' }}>{f.icon}</span>
              <span className={styles.dmWho}>{f.title}</span>
              {unsaved(f.key) ? (
                <span className={styles.txDirty} title="저장하지 않은 고침">
                  ● 저장 전
                </span>
              ) : (
                changed(f.key) && <span className={styles.txMine}>고침</span>
              )}
            </button>
          ))}
          <div className={styles.composeSend} style={{ marginTop: 12 }}>
            <PrimaryButton
              text={st.busy ? '저장 중...' : '탭 저장'}
              disabled={!dirty || st.busy}
              onClick={() =>
                save({ ...data.settings, texts: Object.keys(next).length ? next : undefined }, 'tabs', '탭 순서·이름')
                  // 저장된 이름으로 칸을 맞춘다(비운 칸은 기본 이름). 저장하는 동안 더 고친 탭은 그대로(R4H-4)
                  .then((s) => s && setTabs((d) => followKeys(d, tabs, initOf(s.texts))))
                  .catch(() => undefined)
              }
            />
          </div>
          <div style={{ marginTop: 6 }}>
            <LastChange settings={data.settings} k="tabs" />
          </div>
          {dirty && <p className={styles.muted}>저장하지 않은 고침이 있습니다. 모든 기능의 고침을 한 번에 저장합니다.</p>}
          <SaveMsg msg={st.msg} />
        </div>
        <div className={styles.composePanel}>
          <div className={styles.panelTitle}>
            {cur.icon} {cur.title}
          </div>
          <TabsEditor key={cur.key} feature={cur.key} list={tabs[cur.key]} onChange={(list) => setTabs({ ...tabs, [cur.key]: list })} />
        </div>
      </div>
    </div>
  );
}

function TabsEditor(p: { feature: string; list: { key: string; name: string }[]; onChange: (list: { key: string; name: string }[]) => void }): React.ReactElement {
  const defs = tabDefs(p.feature);
  const def = (k: string): ITabDef => defs.find((d) => d.key === k) || { key: k, name: k };
  const ds = useDragSort();
  const moveTo = (a: number, b: number): void => p.onChange(reorder(p.list, a, b));
  const changed = !!diffTabs(p.feature, p.list);
  return (
    <div className={styles.txBox}>
      <div className={styles.panelTitle}>
        🗂️ 기능 안 탭
        <span className={styles.spacer} />
        {changed && (
          <Link onClick={() => p.onChange(featureTabs(p.feature))} style={{ fontWeight: 400 }}>
            기본으로 되돌리기
          </Link>
        )}
      </div>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        줄 왼쪽 손잡이를 끌어서 순서를 바꾸면 그 순서대로 보이고, 맨 위 탭이 기능을 열 때 처음 보이는 탭이 됩니다. 이름을 비우면 기본 이름으로 돌아갑니다.
      </p>
      {p.list.map((t, i) => (
        <div key={t.key} ref={ds.rowRef('tabs', i)} className={`${styles.txLine} ${ds.rowClass('tabs', i)}`}>
          <span className={styles.txNo}>{i + 1}</span>
          <div style={{ whiteSpace: 'nowrap', paddingTop: 3 }}>
            {ds.handle('tabs', i, p.list.length, `${def(t.key).name} 탭`, moveTo)}
          </div>
          <div style={{ flex: 1, minWidth: 0 }}>
            <TextField
              ariaLabel={`${def(t.key).name} 탭 이름`}
              value={t.name}
              maxLength={20}
              errorMessage={t.name.length > 20 ? `탭 이름은 20자까지 쓸 수 있습니다(지금 ${t.name.length}자). 줄여 주세요.` : undefined}
              placeholder={def(t.key).name}
              onChange={(_, v) => p.onChange(p.list.map((x) => (x.key === t.key ? { ...x, name: v || '' } : x)))}
            />
            <div className={styles.muted} style={{ fontSize: 12, marginTop: 2 }}>
              기본 이름: {def(t.key).name}
              {def(t.key).note ? ` · ${def(t.key).note}` : ''}
            </div>
          </div>
        </div>
      ))}
      <div className={styles.txLabel}>미리 보기</div>
      <div className={styles.tabPreview} aria-hidden="true">
        {p.list.map((t, i) => (
          <span key={t.key} className={i === 0 ? styles.tabOn : ''}>
            {t.name.trim() || def(t.key).name}
          </span>
        ))}
      </div>
    </div>
  );
}

function GuideEditor(p: {
  def: IGuideDef;
  draft: IGuideDraft;
  onChange: (d: IGuideDraft) => void;
  features: IFeatureInfo[];
  managed: boolean;
  viewer: Viewer;
  visible: (key: string) => boolean;
}): React.ReactElement {
  const { def, draft } = p;
  const set = (patch: Partial<IGuideDraft>): void => p.onChange({ ...draft, ...patch });
  const setLine = (i: number, patch: Partial<IGuideLine>): void => set({ lines: draft.lines.map((l, j) => (j === i ? { ...l, ...patch } : l)) });
  const ds = useDragSort();
  const moveTo = (a: number, b: number): void => set({ lines: reorder(draft.lines, a, b) });
  const isHome = def.feature === 'home';
  const changed = !!diffGuide(def.id, draft);
  const shown = visibleLines(draft.lines, { admin: p.viewer === 'admin', manager: p.viewer !== 'teacher', visible: isHome ? p.visible : undefined });
  const featureName = (k: string): string => {
    const f = p.features.find((x) => x.key === k);
    return f ? `${f.icon} ${f.title}` : k;
  };
  return (
    <div className={styles.txBox}>
      <div className={styles.panelTitle}>
        💡 안내 상자
        <span className={styles.spacer} />
        {changed && (
          <Link onClick={() => p.onChange(guideDraft(def.id))} style={{ fontWeight: 400 }}>
            기본으로 되돌리기
          </Link>
        )}
      </div>
      <TextField label="제목" value={draft.title} placeholder={def.title} onChange={(_, v) => set({ title: v || '' })} />
      <TextField label="첫 문단(선택)" multiline autoAdjustHeight value={draft.intro} onChange={(_, v) => set({ intro: v || '' })} />
      <div className={styles.txLabel}>줄 {draft.lines.length}개</div>
      {draft.lines.map((l, i) => (
        <div key={i} ref={ds.rowRef('lines', i)} className={`${styles.txLine} ${ds.rowClass('lines', i)}`}>
          <span className={styles.txNo}>{i + 1}</span>
          <TextField
            multiline
            autoAdjustHeight
            value={l.text}
            placeholder="안내할 내용을 적어 주세요"
            ariaLabel={`${i + 1}번째 줄`}
            onChange={(_, v) => setLine(i, { text: v || '' })}
            styles={{ root: { flex: 1, minWidth: 0 } }}
          />
          <div className={styles.txSide}>
            <Dropdown
              ariaLabel="보일 사람"
              selectedKey={l.who || 'all'}
              options={WHO_OPTIONS.filter((o) => p.managed || o.key === 'all' || o.key === 'admin' || l.who === o.key)}
              onChange={(_, o) => o && setLine(i, { who: o.key === 'all' ? undefined : (o.key as GuideWho) })}
              styles={WRAP_DROPDOWN}
            />
            {isHome && (
              <Dropdown
                ariaLabel="이 줄이 보이는 조건"
                selectedKey={l.feature || ''}
                options={[{ key: '', text: '늘 보임' }, ...p.features.map((f) => ({ key: f.key, text: `${f.icon} ${f.title} 기능을 쓸 수 있는 분께만` }))]}
                onChange={(_, o) => o && setLine(i, { feature: o.key ? String(o.key) : undefined })}
                styles={WRAP_DROPDOWN}
                title={
                  l.feature
                    ? `'${featureName(l.feature)}' 기능 타일이 처음 화면에 있는(쓸 수 있는) 선생님께만 이 줄이 보입니다. 그 기능을 끄거나 숨기면 이 줄도 함께 사라집니다.`
                    : '모든 선생님께 늘 보입니다.'
                }
              />
            )}
            <div>
              {ds.handle('lines', i, draft.lines.length, `${i + 1}번째 줄`, moveTo)}
              <button
                type="button"
                className={styles.orderBtn}
                title="이 줄 지우기"
                aria-label={`${i + 1}번째 줄 지우기`}
                onClick={() => set({ lines: draft.lines.filter((_, j) => j !== i) })}
              >
                🗑
              </button>
            </div>
          </div>
        </div>
      ))}
      <DefaultButton text="+ 줄 추가" onClick={() => set({ lines: [...draft.lines, { text: '' }] })} styles={{ root: { marginTop: 4 } }} />
      <TextField label="끝 글(선택, 회색 작은 글씨)" multiline autoAdjustHeight value={draft.foot} onChange={(_, v) => set({ foot: v || '' })} />
      <div className={styles.txLabel}>미리 보기</div>
      <div className={styles.guide} role="note">
        <div className={styles.guideHead}>
          <strong>💡 {draft.title.trim() || def.title}</strong>
        </div>
        <div className={styles.guideBody}>
          <GuideText intro={draft.intro} lines={shown} foot={draft.foot} ordered={def.ordered} />
          {!shown.length && !draft.intro.trim() && !draft.foot.trim() && <p className={styles.muted}>이 사람에게는 안내 상자가 보이지 않습니다.</p>}
        </div>
      </div>
    </div>
  );
}

// ---------------------------------------------------------------- 선생님 명단

function TeachersTab(props: IProps): React.ReactElement {
  const { data, config } = props;
  const [save, st] = useSaver(props);
  const init = React.useMemo(() => {
    const s = teacherSource(config, data.settings, DEFAULT_CONFIG.teacherGroupMail);
    return { groups: s.groups.slice(), include: s.include.slice(), exclude: s.exclude.slice() };
  }, []);
  return (
    <SourceEditor
      props={props}
      initial={init}
      saved={teacherSource(config, data.settings, DEFAULT_CONFIG.teacherGroupMail)}
      intro={
        <React.Fragment>
          &apos;선생님께 채팅 보내기&apos;와 담당자 고르기에 나오는 선생님 명단입니다. 그룹 구성원을 합치고(같은 사람은 한 번), 아래에서 더하거나 뺄 수
          있습니다. 그룹이 하나도 없으면 학교 계정 전체(학생 계정 제외)를 씁니다.
        </React.Fragment>
      }
      footer={(src) => (
        <React.Fragment>
          <div className={styles.composeSend} style={{ marginTop: 12 }}>
            <PrimaryButton
              text={st.busy ? '저장 중...' : '이 명단으로 저장'}
              disabled={st.busy}
              onClick={() => save({ ...data.settings, teacherSource: src }, 'teacherSource', '선생님 명단').catch(() => undefined)}
            />
            <LastChange settings={data.settings} k="teacherSource" />
          </div>
          <SaveMsg msg={st.msg} />
        </React.Fragment>
      )}
    />
  );
}

// ---------------------------------------------------------------- 파일·연결

function FilesTab(props: IProps): React.ReactElement {
  const { data, graph, config } = props;
  const kinds: FileKind[] = ['roster', 'schedule', 'enroll'];
  /** undefined = 찾는 중, null = 찾지 못함 */
  const [urls, setUrls] = React.useState<{ [k: string]: string | null | undefined }>({});
  const [draft, setDraft] = React.useState<{ [k: string]: string }>({});
  const [check, setCheck] = React.useState<{ [k: string]: { busy?: boolean; ok?: boolean; text?: string; warn?: string[] } }>({});
  const [save, st] = useSaver(props);
  useLeaveGuard(kinds.some((k) => !!(draft[k] || '').trim()) && 'dirty');
  // 학생 통합 자료 알림(MS 계정·동아리 열 없음, 수강 학년도 빈칸)과 두 파일 중 하나만 링크인 경우는 맨 위 노란 막대로
  const topWarn = (data.rosterWarnings || []).concat(oneLinkedWarning(config, data.settings) || []);

  React.useEffect(() => {
    // 링크를 바꾼 뒤 늦게 온 옛 파일 주소는 버린다
    let live = true;
    const found = (k: FileKind, u: string | undefined): void => {
      if (live) setUrls((x) => ({ ...x, [k]: u || null }));
    };
    setUrls({});
    kinds.forEach((k) =>
      configuredFileUrl(graph, config, data, k)
        .then((u) => found(k, u))
        .catch(() => found(k, undefined))
    );
    return () => {
      live = false;
    };
  }, [data.settings.files]);

  const runCheck = async (k: FileKind): Promise<void> => {
    const link = draft[k] !== undefined && draft[k].trim() ? draft[k].trim() : undefined;
    setCheck((c) => ({ ...c, [k]: { busy: true } }));
    try {
      let text = '';
      let warn: string[] | undefined;
      if (k === 'enroll') {
        const b = await new EnrollmentStore(graph, link || fileLink(config, data.settings, 'enroll') || '').load();
        text = `정상: '${b.sheet}' 시트, ${b.rows.length}줄, 집계 표 ${b.tables.length}개`;
      } else {
        const f = await openConfiguredFile(graph, config, data, k, link);
        const wb = await loadWorkbook('x.xlsx', f.buf);
        const names = wb.worksheets.map((w) => w.name);
        // 확인하는 링크(새로 넣은 링크가 있으면 그것)로 옛 파일인지도 알린다(앱이 읽을 때와 같은 안내)
        const linkSettings: IAppSettings = link ? { ...data.settings, files: { ...(data.settings.files || {}), [k]: link } } : data.settings;
        /** 설정된 시트(공백만 달라도 찾음)를 읽는다. 없으면 파일·시트 이름을 담은 알림 */
        const rowsOf = (kind: SheetKind): string[][] => {
          const at = sheetOf(config, kind, names);
          if (!at) throw new Error(missingConfiguredSheetText(config, linkSettings, kind, names));
          return sheetToRows(wb.getWorksheet(at)!);
        };
        if (k === 'roster') {
          // 학생 통합 자료: 학생 시트를 먼저 본다(옛 파일이면 여기서 옛 파일 안내), 그다음 반·담임, 수강
          const stRows = rowsOf('student');
          const stu = sheetParse('roster', configSheet(config, 'student'), () => parseStudents(stRows));
          const hr = sheetParse('roster', configSheet(config, 'homeroom'), () => parseHomerooms(rowsOf('homeroom')));
          const en = rowsOf('enroll');
          // 수강 줄 수: 머리글 위 안내·학년도 줄은 세지 않는다
          const eh = targetHeader(en, 'enroll');
          const enCount = eh < 0 ? 0 : en.slice(eh + 1).filter((r) => r.some((v) => String(v).trim())).length;
          const noMail = stu.filter((x) => !x.email).length;
          const club = stu.filter((x) => !!x.club).length;
          // 'MS 계정'·'동아리' 열이 없거나 수강 학년도 칸이 비었으면 읽기는 되지만 노란 막대로 함께 알린다(앱 읽기와 같은 문구)
          const headWarn = rosterWarningsOf(config, stRows, en);
          if (headWarn.length) warn = headWarn;
          text = `정상: 담임 ${hr.length}명, 학생 ${stu.length}명(MS 계정 빈칸 ${noMail}명, 동아리 적힌 학생 ${club}명), 수강 시트 ${enCount}줄${eh < 0 ? "(머리글 '반·번호·성명·개설강의실'을 찾지 못함)" : ''}`;
        } else {
          // 선생님 통합 자료: 담당 수업, 교사·학급 시간표
          const course = rowsOf('course');
          const tt = sheetParse('schedule', configSheet(config, 'course'), () => buildTimetable(course, [['반', '번호', '성명', '개설강의실']], []));
          const s = parseSchedule(wb.worksheets.map((w) => ({ name: w.name, rows: sheetToRows(w), hidden: isHiddenSheet(w) })));
          if (!s.teacher && !s.cls) throw new Error(`${FILE_LABEL.schedule}에서 교사·학급 시간표 표를 찾지 못했습니다.`);
          text = `정상: 담당 수업 ${tt.courses.length}개, 교사 시간표 ${s.teacher ? s.teacher.rows.length : 0}명, 학급 시간표 ${s.cls ? s.cls.rows.length : 0}개`;
        }
      }
      setCheck((c) => ({ ...c, [k]: { ok: true, text, warn } }));
    } catch (e) {
      setCheck((c) => ({ ...c, [k]: { ok: false, text: `읽지 못했습니다: ${friendlyError(e)}` } }));
    }
  };

  const setLink = (k: FileKind, v: string | undefined): void => {
    const typed = draft[k];
    const files = { ...(data.settings.files || {}) };
    if (v) files[k] = v;
    else delete files[k];
    save({ ...data.settings, files }, `files.${k}`, FILE_LABEL[k])
      .then((ok) => {
        if (!ok) return;
        // 링크가 바뀌면 시간표를 새 파일에서 다시 읽게 한다(검토 7회차 H6)
        clearScheduleCache();
        // 저장하는 동안 다시 적은 링크는 지우지 않는다(R4B-3)
        setDraft((d) => (d[k] === typed ? { ...d, [k]: '' } : d));
      })
      .catch(() => undefined);
  };

  return (
    <div>
      {topWarn.map((w, i) => (
        <MessageBar key={i} messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginBottom: 6 } }}>
          {w}
        </MessageBar>
      ))}
      <p className={styles.muted} style={{ marginTop: 0 }}>
        새 학년도에 파일을 새로 만들었으면, SharePoint에서 파일의 <b>링크 복사</b>(조직 내 사용자)로 얻은 주소를 붙여 넣고 <b>연결 확인</b> 뒤 저장해 주세요.
      </p>
      <div className={styles.tableWrap}>
        <table className={styles.table}>
          <thead>
            <tr>
              <th>파일</th>
              <th>지금 쓰는 파일</th>
              <th>새 공유 링크</th>
            </tr>
          </thead>
          <tbody>
            {kinds.map((k) => {
              const custom = !!(data.settings.files && data.settings.files[k]);
              const c = check[k];
              return (
                <tr key={k}>
                  <td style={{ whiteSpace: 'nowrap' }}>
                    <b>{FILE_LABEL[k]}</b>
                    <div>
                      <LastChange settings={data.settings} k={`files.${k}`} />
                    </div>
                  </td>
                  <td>
                    {urls[k] ? (
                      <ExternalFluentLink href={urls[k] as string}>
                        파일 열기
                      </ExternalFluentLink>
                    ) : urls[k] === null ? (
                      <span className={styles.badText}>{"파일을 찾지 못함('연결 확인'을 누르면 까닭이 나옵니다)"}</span>
                    ) : (
                      <span className={styles.muted}>찾는 중…</span>
                    )}{' '}
                    <span className={styles.muted}>({custom ? '관리에서 정한 링크' : '기본 위치'})</span>
                    {c && (
                      <div className={c.busy ? styles.muted : c.ok ? styles.okText : styles.badText}>{c.busy ? '읽는 중…' : c.text}</div>
                    )}
                    {c &&
                      !c.busy &&
                      (c.warn || []).map((w, i) => (
                        <MessageBar key={i} messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginTop: 4 } }}>
                          {w}
                        </MessageBar>
                      ))}
                  </td>
                  <td style={{ minWidth: 280 }}>
                    <TextField placeholder="https://sen1098.sharepoint.com/:x:/…" value={draft[k] || ''} onChange={(_, v) => setDraft({ ...draft, [k]: v || '' })} />
                    <div style={{ display: 'flex', gap: 6, marginTop: 6, flexWrap: 'wrap' }}>
                      <DefaultButton text="연결 확인" disabled={c && c.busy} onClick={() => runCheck(k)} />
                      <PrimaryButton text="저장" disabled={!draft[k] || !draft[k].trim() || st.busy} onClick={() => setLink(k, draft[k].trim())} />
                      {custom && <DefaultButton text="기본 위치로" disabled={st.busy} onClick={() => setLink(k, undefined)} />}
                    </div>
                  </td>
                </tr>
              );
            })}
            {DUTY_KINDS.map((k) => (
              <DutyFileRow key={k.key} {...props} kindKey={k.key} />
            ))}
            <tr>
              <td>
                <b>앱 설정 폴더</b>
              </td>
              <td colSpan={2}>
                {data.settingsLoc.webUrl ? (
                  <ExternalFluentLink href={data.settingsLoc.webUrl}>폴더 열기</ExternalFluentLink>
                ) : (
                  <span className={styles.badText}>공유 링크 폴더를 열지 못해 예전 위치({data.settingsLoc.path})를 쓰고 있습니다.</span>
                )}{' '}
                <span className={styles.muted}>편의 기능 설정.json, 사용자 설정, 사용 기록이 저장됩니다. 선생님들이 이 폴더를 편집할 수 있어야 합니다.</span>
                <UserVersionsClean graph={graph} data={data} />
              </td>
            </tr>
          </tbody>
        </table>
      </div>
      <SaveMsg msg={st.msg} />
      <NeisBox {...props} />
      <SchoolCalBox {...props} />
      <AdminNoStudentTeams graph={graph} data={data} onSettings={props.onSettings} />
      <AdminFilesHelp data={data} graph={graph} config={config} />
    </div>
  );
}

/** 파일·연결: 지도별 당번표 엑셀(기본 = 앱 설정 폴더의 '○○ 당번표.xlsx', 공유 링크로 바꿀 수 있음) */
function DutyFileRow(props: IProps & { kindKey: string }): React.ReactElement {
  const { data, graph } = props;
  const kind = DUTY_KINDS.filter((k) => k.key === props.kindKey)[0];
  const links = (data.settings.files && data.settings.files.duty) || {};
  const link = links[kind.key];
  const [url, setUrl] = React.useState<string | null | undefined>();
  const [draft, setDraft] = React.useState('');
  const [check, setCheck] = React.useState<{ busy?: boolean; ok?: boolean; text?: string } | undefined>();
  const [save, st] = useSaver(props);
  useLeaveGuard(!!draft.trim() && 'dirty');
  React.useEffect(() => {
    let live = true;
    setUrl(undefined);
    new DutyFile(graph, data.settingsLoc, dutyFileOf(kind), link)
      .findFile()
      .then((f) => live && setUrl(f ? f.webUrl : null))
      .catch(() => live && setUrl(null));
    return () => {
      live = false;
    };
  }, [link]);
  const runCheck = async (): Promise<void> => {
    setCheck({ busy: true });
    try {
      const f = new DutyFile(graph, data.settingsLoc, dutyFileOf(kind), draft.trim() || link);
      const b = await f.load();
      if (!b) throw new Error(`앱 설정 폴더에 '${dutyFileOf(kind)}'이(가) 없습니다. 지도 당번 화면에서 만들 수 있습니다.`);
      const n = b.days.reduce((s, d) => s + Object.keys(d.cells).filter((c) => d.cells[c]).length, 0);
      setCheck({ ok: true, text: `정상: 당번 ${n}칸, 선생님 ${b.teachers.length}명` });
    } catch (e) {
      setCheck({ ok: false, text: `읽지 못했습니다: ${friendlyError(e)}` });
    }
  };
  const setLink = (v: string | undefined): void => {
    const files = { ...(data.settings.files || {}) };
    const duty = { ...(files.duty || {}) };
    if (v) duty[kind.key] = v;
    else delete duty[kind.key];
    files.duty = duty;
    save({ ...data.settings, files }, `files.duty.${kind.key}`, dutyFileOf(kind))
      .then((ok) => ok && setDraft((x) => (x === draft ? '' : x)))
      .catch(() => undefined);
  };
  return (
    <tr>
      <td style={{ whiteSpace: 'nowrap' }}>
        <b>
          {kind.icon} {dutyFileOf(kind)}
        </b>
        <div>
          <LastChange settings={data.settings} k={`files.duty.${kind.key}`} />
        </div>
      </td>
      <td>
        {url === undefined ? (
          <span className={styles.muted}>찾는 중…</span>
        ) : url ? (
          <ExternalFluentLink href={url}>
            파일 열기
          </ExternalFluentLink>
        ) : (
          <span className={styles.badText}>{link ? '링크로 파일을 찾지 못함' : '아직 없음(지도 당번 화면에서 만들기)'}</span>
        )}{' '}
        <span className={styles.muted}>({link ? '관리에서 정한 링크' : '기본 위치: 앱 설정 폴더'})</span>
        {check && <div className={check.busy ? styles.muted : check.ok ? styles.okText : styles.badText}>{check.busy ? '읽는 중…' : check.text}</div>}
        <SaveMsg msg={st.msg} />
      </td>
      <td style={{ minWidth: 280 }}>
        <TextField placeholder="https://sen1098.sharepoint.com/:x:/…" value={draft} onChange={(_, v) => setDraft(v || '')} />
        <div style={{ display: 'flex', gap: 6, marginTop: 6, flexWrap: 'wrap' }}>
          <DefaultButton text="연결 확인" disabled={check && check.busy} onClick={runCheck} />
          <PrimaryButton text="저장" disabled={!draft.trim() || st.busy} onClick={() => setLink(draft.trim())} />
          {link && <DefaultButton text="기본 위치로" disabled={st.busy} onClick={() => setLink(undefined)} />}
        </div>
      </td>
    </tr>
  );
}

/** NEIS 개방 포털 인증키: 학사일정(당번 없는 날)·급식(오늘 한눈에) */
function NeisBox(props: IProps): React.ReactElement {
  const { data } = props;
  const cur = data.settings.neis || {};
  const [key, setKey] = React.useState('');
  const [check, setCheck] = React.useState<{ busy?: boolean; ok?: boolean; text?: string } | undefined>();
  const [save, st] = useSaver(props);
  useLeaveGuard(!!key.trim() && 'dirty');
  const has = hasNeis(cur);
  const runCheck = async (): Promise<void> => {
    setCheck({ busy: true });
    try {
      setCheck({ ok: true, text: await checkNeis({ ...cur, key: key.trim() || cur.key }) });
    } catch (e) {
      setCheck({ ok: false, text: friendlyError(e) });
    }
  };
  const put = (k: string | undefined): void => {
    const neis = { ...cur };
    if (k) neis.key = k;
    else delete neis.key;
    save({ ...data.settings, neis }, 'neis', 'NEIS 인증키')
      .then((ok) => ok && setKey((x) => (x === key ? '' : x)))
      .catch(() => undefined);
  };
  return (
    <div className={styles.personCard} style={{ marginTop: 12 }}>
      <h4 style={{ marginTop: 0 }}>🏫 NEIS 학사일정·급식 연결</h4>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        개방 포털 인증키를 넣으면 지도 당번 정하기에 학사일정 휴업일이 &lsquo;당번 없음&rsquo;으로 들어가고, 처음 화면 오늘 한눈에 급식이 보입니다. 학교 코드: 서울({cur.office || NEIS_DEFAULT.office})
        · 대진고({cur.school || NEIS_DEFAULT.school}). 키는 앱 설정 파일에 저장되어 학교 계정으로는 볼 수 있으니, 다른 곳에 쓰는 키는 넣지 말아 주세요. 인증키는{' '}
        <ExternalFluentLink href="https://open.neis.go.kr/portal/mainPage.do">
          개방 포털
        </ExternalFluentLink>
        에서 로그인한 뒤 &lsquo;인증키 신청&rsquo;으로 받습니다.
      </p>
      <div>
        지금: {has ? <b>저장됨(끝자리 …{(cur.key || '').trim().slice(-4)})</b> : <span className={styles.badText}>없음</span>} <LastChange settings={data.settings} k="neis" />
      </div>
      <div style={{ display: 'flex', gap: 6, marginTop: 6, flexWrap: 'wrap', alignItems: 'flex-end' }}>
        <TextField type="password" canRevealPassword placeholder="새 인증키" value={key} onChange={(_, v) => setKey(v || '')} styles={{ root: { minWidth: 280 } }} />
        <DefaultButton text="연결 확인" disabled={(check && check.busy) || (!key.trim() && !has)} onClick={runCheck} />
        <PrimaryButton text="저장" disabled={!key.trim() || st.busy} onClick={() => put(key.trim())} />
        {has && <DefaultButton text="키 지우기" disabled={st.busy} onClick={() => put(undefined)} />}
      </div>
      {check && <div className={check.busy ? styles.muted : check.ok ? styles.okText : styles.badText}>{check.busy ? '확인 중…' : check.text}</div>}
      <SaveMsg msg={st.msg} />
    </div>
  );
}

/**
 * 학교 학사력 → 이번 주 학사일정·당번 정하기 비고·아침 채팅.
 * 1.84.0부터 학사력 계정(학사력 일정 넣기에서 정함)을 Graph로 바로 읽고, 못 읽을 때만 ICS 주소·'학사력.json'을 쓴다
 */
function SchoolCalBox(props: IProps): React.ReactElement {
  const { data } = props;
  const cur = (data.settings.schoolCal && data.settings.schoolCal.url) || '';
  const [url, setUrl] = React.useState('');
  const [check, setCheck] = React.useState<{ busy?: boolean; ok?: boolean; text?: string } | undefined>();
  const [save, st] = useSaver(props);
  useLeaveGuard(!!url.trim() && 'dirty');
  const runCheck = async (): Promise<void> => {
    setCheck({ busy: true });
    try {
      setCheck({ ok: true, text: await checkSchoolCal(url.trim() || cur) });
    } catch (e) {
      setCheck({ ok: false, text: friendlyError(e) });
    }
  };
  const put = (v: string | undefined): void => {
    const next = { ...data.settings };
    const file = data.settings.schoolCal && data.settings.schoolCal.file;
    if (v) next.schoolCal = { url: v, file };
    else if (file) next.schoolCal = { file };
    else delete next.schoolCal;
    save(next, 'schoolCal', '학교 학사력 주소')
      .then((ok) => ok && setUrl((x) => (x === url ? '' : x)))
      .catch(() => undefined);
  };
  const fileRef = React.useRef<HTMLInputElement>(null);
  const upload = async (f: File): Promise<void> => {
    setCheck({ busy: true });
    try {
      const events = parseIcs(await f.text());
      if (!events.length) throw new Error('파일에서 일정을 찾지 못했습니다. Outlook 학사력의 .ics 파일인지 확인해 주세요.');
      const at = new Date().toISOString();
      const stored: IStoredCal = { at, by: data.me.displayName || '', events };
      await writeJson(props.graph, data.settingsLoc, CAL_FILE, stored);
      // 저장하지 못했으면 까닭은 저장 안내 줄에 나온다
      if (!(await save({ ...data.settings, schoolCal: { ...(data.settings.schoolCal || {}), file: at } }, 'schoolCal', '학교 학사력 파일'))) return setCheck(undefined);
      const ds = events.map((e) => e.start).sort();
      setCheck({ ok: true, text: `올렸습니다: 일정 ${events.length}개 (${ds[0]} ~ ${ds[ds.length - 1]})` });
    } catch (e) {
      setCheck({ ok: false, text: friendlyError(e) });
    }
  };
  const fileAt = data.settings.schoolCal && data.settings.schoolCal.file;
  /** Power Automate 흐름이 설정 폴더에 저장한 '학사력.json'을 확인하고 쓰기 시작 */
  const useFlowFile = async (): Promise<void> => {
    setCheck({ busy: true });
    try {
      const events = storedEvents(await readJson<unknown>(props.graph, data.settingsLoc, CAL_FILE));
      if (!events || !events.length) throw new Error(`앱 설정 폴더에 '${CAL_FILE}'이 없거나 일정이 없습니다. 흐름을 한 번 실행했는지 확인해 주세요.`);
      if (!(await save({ ...data.settings, schoolCal: { ...(data.settings.schoolCal || {}), file: new Date().toISOString() } }, 'schoolCal', '학교 학사력 파일'))) return setCheck(undefined);
      const ds = events.map((e) => e.start).sort();
      setCheck({ ok: true, text: `흐름이 저장한 학사력을 씁니다: 일정 ${events.length}개 (${ds[0]} ~ ${ds[ds.length - 1]})` });
    } catch (e) {
      setCheck({ ok: false, text: friendlyError(e) });
    }
  };
  const bad = !!url.trim() && !/^https:\/\/.+\.ics(\?.*)?$/i.test(url.trim());
  const sync = data.settings.academicSync;
  const [direct, setDirect] = React.useState<{ busy?: boolean; ok?: boolean; note?: boolean; text?: string } | undefined>();
  const runDirect = async (): Promise<void> => {
    setDirect({ busy: true });
    try {
      const t = new Date();
      const ym = `${t.getFullYear()}-${String(t.getMonth() + 1).padStart(2, '0')}`;
      const last = new Date(t.getFullYear(), t.getMonth() + 1, 0).getDate();
      const me = data.me.userPrincipalName || data.me.mail || '';
      const list = await readSchoolCalendar(props.graph, sync, `${ym}-01`, `${ym}-${String(last).padStart(2, '0')}`, { fresh: true, user: me });
      setDirect(
        list.length
          ? { ok: true, text: `정상입니다. 지금 로그인한 계정으로 이번 달 학사력 일정 ${list.length}개를 읽었습니다. 다른 선생님도 학사력 공유를 받아야 읽을 수 있습니다.` }
          : { note: true, text: '읽기는 됩니다. 다만 이번 달 일정이 없습니다. 학사력 계정이 맞는지, 일정이 모두 비공개로 표시되지는 않았는지 확인해 주세요.' }
      );
    } catch (e) {
      const fallback = !!(cur || (data.settings.schoolCal && data.settings.schoolCal.file));
      setDirect({ ok: false, text: `바로 읽지 못했습니다. ${friendlyError(e)} ${fallback ? '그동안은 아래 예비 자료로 보여 줍니다.' : '예비 자료도 없어 학사력 일정이 비어 보입니다.'}` });
    }
  };
  return (
    <div className={styles.personCard} style={{ marginTop: 12 }}>
      <h4 style={{ marginTop: 0 }}>📆 학교 학사력(Outlook 일정)</h4>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        학사력 일정은 오늘 한눈에 &lsquo;이번 주 학사일정&rsquo;, 당번 정하기 비고, 아침 채팅에 NEIS 학사일정과 함께 나옵니다. 앱이 학사력 계정의 일정을 바로 읽어 옵니다. 이를 위해 학사력 계정이 전
        교직원에게 일정을 공유해 두어야 합니다(읽기만 하는 분은 &lsquo;보기&rsquo;면 됩니다). Outlook에서 고친 일정과 새로 준 공유는 15분쯤 뒤에 앱에 보입니다(앱을 다시 열면 바로). 비공개로 표시한 일정은 앱에 나오지 않습니다.
      </p>
      <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap', alignItems: 'center' }}>
        <span>
          학사력 계정:{' '}
          {hasCalTarget(sync) ? (
            <b>
              {sync!.mailbox}
              {sync!.calendarId && sync!.calendarName ? ` › ${sync!.calendarName}` : ''}
            </b>
          ) : (
            <span className={styles.badText}>아직 정해지지 않았습니다. ⚙️ 관리 › &lsquo;학사력 일정 넣기&rsquo; 1단계에서 정해 주세요.</span>
          )}
        </span>
        {hasCalTarget(sync) && <DefaultButton text="바로 읽기 확인" disabled={direct && direct.busy} onClick={runDirect} />}
      </div>
      {direct && (
        <div role="status" className={direct.busy || direct.note ? styles.muted : direct.ok ? styles.okText : styles.badText}>
          {direct.busy ? '확인하고 있습니다.' : direct.text}
        </div>
      )}
      {isTestEnv() && <div className={styles.muted}>시험용으로 넣은 일정(내 일정의 &lsquo;학사력(테스트)&rsquo;)은 여기서 읽는 학사력에 나오지 않습니다.</div>}
      <h5 style={{ margin: '14px 0 4px' }}>예비: 바로 읽지 못할 때 쓰는 학사력</h5>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        공유를 못 받은 선생님 등 바로 읽지 못할 때는 예비 자료, 곧 아래 Outlook 게시 주소(끝이 calendar.ics인 주소)나 설정 폴더의 학사력 파일(학사력.json)로 대신 보여 줍니다. 이 예비 자료는 저장한 날 기준이라 그 뒤 바뀐
        일정은 나오지 않습니다.
      </p>
      <div>
        게시 주소: {cur ? <b>저장됨</b> : <span className={styles.muted}>없음</span>} <LastChange settings={data.settings} k="schoolCal" />
      </div>
      <div style={{ display: 'flex', gap: 6, marginTop: 6, flexWrap: 'wrap', alignItems: 'flex-end' }}>
        <TextField placeholder="https://outlook.office365.com/owa/calendar/(긴 글자)/calendar.ics" value={url} onChange={(_, v) => setUrl(v || '')} styles={{ root: { minWidth: 320, flex: 1 } }} errorMessage={bad ? '끝이 calendar.ics인 주소를 넣어 주세요.' : undefined} />
        <DefaultButton text="연결 확인" disabled={(check && check.busy) || (!url.trim() && !cur) || bad} onClick={runCheck} />
        <PrimaryButton text="저장" disabled={!url.trim() || bad || st.busy} onClick={() => put(url.trim())} />
        {cur && <DefaultButton text="주소 지우기" disabled={st.busy} onClick={() => put(undefined)} />}
      </div>
      <div style={{ display: 'flex', gap: 6, marginTop: 10, flexWrap: 'wrap', alignItems: 'center' }}>
        <input
          ref={fileRef}
          type="file"
          accept=".ics,text/calendar"
          style={{ display: 'none' }}
          onChange={(e) => {
            const f = e.target.files && e.target.files[0];
            e.target.value = '';
            if (f) upload(f).catch(() => undefined);
          }}
        />
        <DefaultButton text="📤 ICS 파일 올리기" disabled={st.busy || (check && check.busy)} onClick={() => fileRef.current && fileRef.current.click()} />
        <DefaultButton text="🔄 흐름이 저장한 파일 확인·쓰기" disabled={st.busy || (check && check.busy)} onClick={useFlowFile} />
        <span className={styles.muted}>
          {fileAt ? `올린 파일: ${fileAt.slice(0, 10)} 기준. ` : ''}바로 읽기와 게시 주소가 모두 안 될 때 학사력 파일(학사력.json)을 씁니다. 예전에 만든 Power Automate 흐름(이 파일을 매일 새로 씀)은 학사력 계정이 전 교직원 그룹에 일정을 공유했고 &lsquo;바로 읽기
          확인&rsquo;이 정상이면 꺼도 됩니다. 끄면 이 파일은 끈 날의 일정에서 멈춥니다.
        </span>
      </div>
      {check && <div className={check.busy ? styles.muted : check.ok ? styles.okText : styles.badText}>{check.busy ? '확인 중…' : check.text}</div>}
      <SaveMsg msg={st.msg} />
    </div>
  );
}

// ---------------------------------------------------------------- 알림·자동화

/** 관리 화면은 모든 종류를 본다 */
const anyRow = (): boolean => true;

function AutoTab(props: IProps): React.ReactElement {
  const { data, graph, config } = props;
  const [chEdit, setChEdit] = React.useState<'enrollment' | 'exam' | undefined>();
  const [today, setToday] = React.useState<string | undefined>();
  const channel = data.settings.enrollment && data.settings.enrollment.channel;
  const examChannel = data.settings.exam && data.settings.exam.channel;

  /** 기록의 받는 분을 이름으로 보이려고 읽는 선생님 명단(R10X-13). 못 읽으면 메일로 보인다 */
  const [teachers, setTeachers] = React.useState<{ name: string; email: string }[] | undefined>();
  React.useEffect(() => {
    loadTeacherList(graph, teacherSource(config, data.settings, DEFAULT_CONFIG.teacherGroupMail), data.me.userPrincipalName)
      .then(setTeachers)
      .catch(() => setTeachers(undefined));
  }, [graph, config, data.settings.teacherSource]);
  React.useEffect(() => {
    // 한두 번 실패한 뒤 간 줄은 보냄, 3번 실패해 멈춘 줄만 못 보냄(예약 확인·보낸 기록과 같은 규칙)
    new RemindLogStore(graph, config)
      .countsOn(isoDate())
      .then((c) => setToday(c ? todayCountsText(c) : '목록이 아직 없습니다'))
      .catch((e) => setToday(`읽지 못함: ${friendlyError(e)}`));
  }, [graph, config.siteUrl]);

  return (
    <div>
      <h4 style={{ marginTop: 0 }}>📢 학적변동 알림 채널</h4>
      <p>
        지금: <b>{channel ? `${channel.teamName} › ${channel.channelName}` : '정하지 않음'}</b> <DefaultButton text="채널 정하기" onClick={() => setChEdit('enrollment')} />{' '}
        <LastChange settings={data.settings} k="enrollment.channel" />
      </p>
      <h4>📢 시험 감독 알림 채널(감독배정표 올리는 곳)</h4>
      <p>
        지금: <b>{examChannel ? `${examChannel.teamName} › ${examChannel.channelName}` : '정하지 않음'}</b>{' '}
        <DefaultButton text="채널 정하기" onClick={() => setChEdit('exam')} /> <LastChange settings={data.settings} k="exam.channel" />
      </p>
      <h4>⏰ 오늘 예약 알림(수업 변경·당번·오늘 한눈에·연수 독촉·시험 감독)</h4>
      <p>
        {today === undefined ? '확인 중…' : today}
      </p>
      {/* 10회차: 모든 종류의 예약 확인·보낸 기록(화면이 따로 없는 오늘 한눈에 아침 채팅도 여기서 봄) */}
      <RemindLog graph={graph} config={config} what="예약 알림" feature="admin" subtitle="모든 종류를 함께 봅니다(화면이 따로 없는 '오늘 한눈에' 아침 채팅도 여기서 봅니다)." level={5} match={anyRow} showKind canEdit teachers={teachers}
        cancelNote="각 화면에서 표를 다시 저장하거나 다시 예약하면(지도 당번·수업 변경·연수 독촉) 다시 걸릴 수 있습니다." />
      <AdminAutomation data={data} graph={graph} config={config} />
      {chEdit && (
        <ChannelPicker
          graph={graph}
          initial={chEdit === 'exam' ? examChannel : channel}
          onSave={async (ch) => {
            const s = data.settings;
            const next = await saveSettingsAs(
              graph,
              data,
              chEdit === 'exam' ? { ...s, exam: { ...(s.exam || {}), channel: ch } } : { ...s, enrollment: { ...(s.enrollment || {}), channel: ch } },
              chEdit === 'exam' ? 'exam.channel' : 'enrollment.channel',
              shortName(data.me.displayName)
            );
            props.onSettings(next);
            setChEdit(undefined);
          }}
          onDismiss={() => setChEdit(undefined)}
        />
      )}
    </div>
  );
}

// ---------------------------------------------------------------- 사용 기록

function LogTab(props: IProps): React.ReactElement {
  const { data, graph } = props;
  const months = auditMonths();
  const [month, setMonth] = React.useState(months[0]);
  const [rows, setRows] = React.useState<IAuditEntry[] | undefined>();
  const [feature, setFeature] = React.useState('all');
  const [q, setQ] = React.useState('');
  const [page, setPage] = React.useState(1);
  /** 방금 지운 1년 지난 달 */
  const [gone, setGone] = React.useState<string[]>([]);
  /** 다 읽지 못함: 폴더를 못 읽은 까닭 또는 못 읽은 선생님 파일 수(R3H-3: '기록이 없습니다'로 보이지 않게) */
  const [fail, setFail] = React.useState<{ folder?: unknown; files?: number } | undefined>();
  const [tries, setTries] = React.useState(0);
  const table = React.useRef<HTMLDivElement>(null);

  React.useEffect(() => {
    // 달을 바로 다시 바꾸면 늦게 온 앞 달의 기록은 버린다
    let live = true;
    setRows(undefined);
    setFail(undefined);
    readAuditMonth(graph, data.settingsLoc, month, (f) => live && setFail(f))
      .then((r) => live && setRows(r))
      .catch((e) => {
        if (!live) return;
        setFail({ folder: e });
        setRows([]);
      });
    return () => {
      live = false;
    };
  }, [graph, month, tries]);

  // 1년이 지난 달의 기록 지우기: 관리자가 이 화면을 열 때 뒤에서 한 번. 실패해도 화면은 그대로(다음에 열 때 다시)
  React.useEffect(() => {
    if (settingsUnavailable() || !isAdmin(props.config, data)) return undefined;
    let live = true;
    purgeOldAudit(graph, data.settingsLoc)
      .then((m) => {
        if (!m.length) return;
        audit('admin', '1년 지난 사용 기록 지움', m.length, m.join(', '));
        if (live) setGone(m);
      })
      .catch(() => undefined);
    return () => {
      live = false;
    };
  }, [graph]);

  // 쪽을 넘겼는데 표 머리가 화면 위로 지나가 있으면 머리가 보이게
  React.useEffect(() => {
    const el = table.current;
    if (el && el.scrollIntoView && el.getBoundingClientRect().top < 0) el.scrollIntoView({ block: 'start' });
  }, [page]);

  const shown = (rows || []).filter(
    (r) => (feature === 'all' || r.feature === feature) && (!q.trim() || r.by.indexOf(q.trim()) >= 0 || (r.detail || '').indexOf(q.trim()) >= 0)
  );
  return (
    <div>
      <div className={styles.filterRow}>
        <Dropdown label="달" selectedKey={month} options={months.map((m) => ({ key: m, text: m }))} onChange={(_, o) => { if (o) { setMonth(String(o.key)); setPage(1); } }} styles={{ root: { minWidth: 110 } }} />
        <Dropdown
          label="기능"
          selectedKey={feature}
          options={[{ key: 'all', text: '전체' }].concat(Object.keys(FEATURE_NAME).filter((k) => !notYetLive(k)).map((k) => ({ key: k, text: FEATURE_NAME[k] })))}
          onChange={(_, o) => { if (o) { setFeature(String(o.key)); setPage(1); } }}
          styles={{ root: { minWidth: 130 } }}
        />
        <div style={{ alignSelf: 'flex-end', minWidth: 160 }}>
          <SearchBox placeholder="선생님·내용 검색" value={q} onChange={(_, v) => { setQ(v || ''); setPage(1); }} />
        </div>
        <span className={styles.spacer} />
        <span className={styles.muted} style={{ alignSelf: 'flex-end' }}>
          {rows && !(fail && !fail.files) ? `${shown.length}건` : ''}
        </span>
      </div>
      <p className={styles.muted}>1년이 지난 달의 기록은 관리자가 이 화면을 열 때 지워집니다(SharePoint 휴지통에서 되살릴 수 있음).</p>
      {gone.length > 0 && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline onDismiss={() => setGone([])} dismissButtonAriaLabel="닫기" styles={{ root: { marginBottom: 8 } }}>
          1년이 지난 사용 기록({gone.join(', ')})을 지웠습니다. SharePoint 휴지통에서 되살릴 수 있습니다.
        </MessageBar>
      )}
      {!rows && <Spinner label="기록을 읽는 중..." />}
      {rows && fail && (
        <MessageBar
          messageBarType={fail.files ? MessageBarType.warning : MessageBarType.error}
          isMultiline
          styles={{ root: { marginBottom: 8 } }}
          actions={<DefaultButton text="다시 시도" onClick={() => setTries((x) => x + 1)} />}
        >
          {fail.files ? `선생님 ${fail.files}분의 기록을 읽지 못해 아래에 빠져 있습니다.` : `기록을 읽지 못했습니다. ${friendlyError(fail.folder)}`}
        </MessageBar>
      )}
      {rows && !(fail && !fail.files) && (
        <>
          {/* 우리 반 보고서 표와 같은 방식: 칸을 좁히지 않고 옆으로 밀어 본다 */}
          <div ref={table} className={styles.tableWrap} tabIndex={0} role="region" aria-label="사용 기록 표(옆으로 밀어 보기)">
            <table className={`${styles.table} ${styles.auditTable}`}>
              <thead>
                <tr>
                  <th>때</th>
                  <th>선생님</th>
                  <th>기능</th>
                  <th>한 일</th>
                  <th>수</th>
                  <th>내용</th>
                </tr>
              </thead>
              <tbody>
                {pageRows(shown, page).map((r, i) => (
                  <tr key={i}>
                    <td>{when(r.at)}</td>
                    <td>{r.by}</td>
                    <td>{FEATURE_NAME[r.feature] || r.feature}</td>
                    <td>{r.action}</td>
                    <td>{r.count !== undefined ? r.count : ''}</td>
                    <td className={styles.muted}>{r.detail}</td>
                  </tr>
                ))}
                {!shown.length && (
                  <tr>
                    <td colSpan={6} className={styles.muted}>
                      이 달의 기록이 없습니다. (기록은 1.9.0부터 남습니다)
                    </td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>
          <Pager page={page} pages={pageCount(shown.length)} onPage={setPage} label="사용 기록 쪽 번호" />
        </>
      )}
    </div>
  );
}

// ---------------------------------------------------------------- 처음 화면 공지

export const DEFAULT_SOON = {
  next: '경건반 안내, 중식지도 안내, 등교 지도 안내',
  ask: '필요한 기능이 있으면 교육정보부에 알려주세요.'
};

function HomeTab(props: IProps): React.ReactElement {
  const { data } = props;
  const n = data.settings.notice;
  const soon = data.settings.soon || {};
  const init = {
    text: n ? n.text : '',
    tone: (n && n.tone ? n.tone : 'info') as 'info' | 'warning',
    until: n && n.until ? n.until : '',
    next: soon.next !== undefined ? soon.next : DEFAULT_SOON.next,
    ask: soon.ask !== undefined ? soon.ask : DEFAULT_SOON.ask
  };
  const [text, setText] = React.useState(init.text);
  const [tone, setTone] = React.useState<'info' | 'warning'>(init.tone);
  const [until, setUntil] = React.useState(init.until);
  const [next, setNext] = React.useState(init.next);
  const [ask, setAsk] = React.useState(init.ask);
  const [save, st] = useSaver(props);
  useFollow(init, (was, now) => {
    setText((x) => follow(x, was.text, now.text));
    setTone((x) => follow(x, was.tone, now.tone));
    setUntil((x) => follow(x, was.until, now.until));
    setNext((x) => follow(x, was.next, now.next));
    setAsk((x) => follow(x, was.ask, now.ask));
  });
  useLeaveGuard((text.trim() !== init.text.trim() || (!!text.trim() && (tone !== init.tone || until !== init.until)) || next !== init.next || ask !== init.ask) && 'dirty');
  return (
    <div className={styles.chatSplit}>
      <div className={styles.pickPanel}>
        <div className={styles.panelTitle}>📣 처음 화면 맨 위 공지</div>
        <TextField label="공지 문구(비우면 공지 없음)" multiline autoAdjustHeight value={text} onChange={(_, v) => setText(v || '')} />
        <div className={styles.filterRow} style={{ marginTop: 8 }}>
          <Dropdown
            label="모양"
            selectedKey={tone}
            options={[
              { key: 'info', text: '💡 안내(파랑)' },
              { key: 'warning', text: '⚠️ 주의(노랑)' }
            ]}
            onChange={(_, o) => o && setTone(o.key as 'info' | 'warning')}
            styles={{ root: { minWidth: 140 } }}
          />
          <label className={styles.enField}>
            <span>이 날까지 보이기(선택)</span>
            <input type="date" value={until} onChange={(e) => setUntil(e.target.value)} />
          </label>
        </div>
        {text.trim() && (
          <MessageBar messageBarType={tone === 'warning' ? MessageBarType.warning : MessageBarType.info} isMultiline styles={{ root: { marginTop: 8 } }}>
            {text}
          </MessageBar>
        )}
        <div className={styles.composeSend} style={{ marginTop: 12 }}>
          <PrimaryButton
            text={st.busy ? '저장 중...' : '공지 저장'}
            disabled={st.busy}
            onClick={() =>
              save(
                { ...data.settings, notice: text.trim() ? { text: text.trim(), tone, ...(until ? { until } : {}) } : undefined },
                'notice',
                '처음 화면 공지'
              ).catch(() => undefined)
            }
          />
          <LastChange settings={data.settings} k="notice" />
        </div>
      </div>
      <div className={styles.composePanel}>
        <div className={styles.panelTitle}>🧩 &apos;새 기능 준비 중&apos; 카드</div>
        <TextField label="다음 기능 업데이트" value={next} onChange={(_, v) => setNext(v || '')} />
        <TextField label="아래 안내 문구" value={ask} onChange={(_, v) => setAsk(v || '')} />
        <div className={styles.composeSend} style={{ marginTop: 12 }}>
          <PrimaryButton text={st.busy ? '저장 중...' : '카드 문구 저장'} disabled={st.busy} onClick={() => save({ ...data.settings, soon: { next, ask } }, 'soon', '새 기능 카드 문구').catch(() => undefined)} />
          <LastChange settings={data.settings} k="soon" />
        </div>
        <SaveMsg msg={st.msg} />
      </div>
    </div>
  );
}

// ---------------------------------------------------------------- 점검·정보

function CheckTab(props: IProps): React.ReactElement {
  const { data, graph } = props;
  const [resetMail, setResetMail] = React.useState('');
  const [resetMsg, setResetMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const [confirm, confirmEl] = useConfirm();

  const reset = async (): Promise<void> => {
    const m = resetMail.trim().toLowerCase();
    if (!m) return;
    if (!(await confirm(`${m} 선생님의 개인 설정을 지웁니다. 되돌릴 수 없습니다.\n• 채팅 묶음, 올린 기록, 설명 보기 등이 함께 지워집니다.`, '지우기'))) return;
    try {
      const loc = data.settingsLoc;
      let ok = false;
      if (loc.folderId) ok = await graph.deleteAt(loc.driveId, loc.folderId, userFileName(m));
      else {
        const it = await graph.getItemByPath(loc.driveId, `${loc.path}/${userFileName(m)}`);
        if (it) {
          await graph.call('DELETE', `/drives/${loc.driveId}/items/${it.id}`);
          ok = true;
        }
      }
      if (ok) audit('admin', '개인 설정 초기화', 1, m);
      setResetMsg(ok ? { ok: true, text: `${m} 선생님의 개인 설정을 지웠습니다. 앱을 새로 열면 처음 상태가 됩니다.` } : { ok: false, text: '그 계정의 개인 설정 파일이 없습니다.' });
    } catch (e) {
      setResetMsg({ ok: false, text: `지우지 못했습니다: ${friendlyError(e)}` });
    }
  };

  return (
    <div>
      <p>
        앱 버전: <b>{APP_VERSION}</b> · 로그인: {data.me.displayName} ({data.me.mail || data.me.userPrincipalName})
      </p>
      <AdminScopeTable graph={graph} />
      <h4>🧹 선생님 개인 설정 초기화</h4>
      <p className={styles.muted}>앱이 이상하게 동작한다는 선생님이 있으면 그 계정의 개인 설정 파일만 지웁니다(보고서·엑셀은 그대로).</p>
      <div style={{ display: 'flex', gap: 6, maxWidth: 460 }}>
        <TextField placeholder="t000@daejin.sen.hs.kr" value={resetMail} onChange={(_, v) => setResetMail(v || '')} styles={{ root: { flex: 1 } }} />
        <DefaultButton text="초기화" disabled={!resetMail.trim()} onClick={reset} />
      </div>
      <SaveMsg msg={resetMsg} />
      {confirmEl}
    </div>
  );
}

/**
 * 관리 › 새 학년도·학생 자료: 새 학년도 한 번에 바꾸기 + 학기 중 다시 올리기(전입생 등 몇 명만: 학생 정보·수강·동아리, 담임 권한 맞추기)
 * (1.70.0 사용자: 우리 반 자료를 따로 두지 말고 새 학년도 바꾸기 안에)
 */
type NyPart = 'year' | 'myclass' | 'accounts' | 'students';
function NewYearArea(props: IProps & { initialPart?: string }): React.ReactElement {
  const [part, setPart] = React.useState<NyPart>(props.initialPart && NEW_YEAR_PARTS.indexOf(props.initialPart) >= 0 ? (props.initialPart as NyPart) : 'year');
  /** 학기 중 다시 올리기에서 '명단·수업·시간표 바꾸기'로 넘어온 학년도(1.73.0) */
  const [mid, setMid] = React.useState<number | undefined>();
  // 바꾸거나 만드는 중에 갈래를 옮기면 화면이 사라져 결과를 볼 수 없다(R2F-3)
  const [stay, stayEl] = useStay();
  return (
    <>
      {stayEl}
      <div style={{ marginBottom: 10 }}>
        <Segment
          items={[
            { key: 'year', text: '🗓️ 새 학년도 한 번에 바꾸기' },
            { key: 'myclass', text: '🏫 학기 중 다시 올리기' },
            { key: 'accounts', text: '👩‍🏫 선생님 계정(M365)' },
            { key: 'students', text: '🎓 학생 계정(M365)' }
          ]}
          value={part}
          onChange={(k) => {
            if (k === part) return;
            stay(() => {
              setMid(undefined);
              setPart(k as NyPart);
            });
          }}
        />
      </div>
      {part === 'students' ? (
        <AdminStudentAccounts
          data={props.data}
          graph={props.graph}
          allowed={effectiveAdmins(props.config, props.data.settings)
            .concat(m365Managers(props.data.settings))
            .map((x) => x.email || '')
            .filter((x) => !!x)}
        />
      ) : part === 'accounts' ? (
        <AdminAccounts
          data={props.data}
          graph={props.graph}
          allowed={effectiveAdmins(props.config, props.data.settings)
            .concat(m365Managers(props.data.settings))
            .map((x) => x.email || '')
            .filter((x) => !!x)}
        />
      ) : part === 'year' ? (
        <NewYearTab key={mid || 0} data={props.data} graph={props.graph} config={props.config} onSettings={props.onSettings} initialYear={mid} midYear={!!mid} />
      ) : (
        <AdminMyClass
          data={props.data}
          graph={props.graph}
          config={props.config}
          onSettings={props.onSettings}
          onGoSwap={(y) =>
            stay(() => {
              setMid(y);
              setPart('year');
            })
          }
        />
      )}
    </>
  );
}

/** 동작 시험용: 탭을 가짜 props로 그려 본다(R12C-13. 화면에는 쓰지 않음) */
export const AdminViewParts = { AutoTab, LogTab, FeaturesTab, TextsTab, TabOrderTab, HomeTab, NeisBox, SchoolCalBox, NewYearArea };
