import * as React from 'react';
import { Checkbox, ChoiceGroup, DefaultButton, MessageBar, MessageBarType, PrimaryButton, ProgressIndicator, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IAppData } from '../services/config';
import { Graph, friendlyError, silentScopes } from '../services/graph';
import { shortName, toStudentId } from '../services/classify';
import { idOfUpn, isStudentUpn } from '../services/studentAccounts';
import { rosterYearFor } from '../services/clubRoster';
import { rosterSheetYearOf } from '../services/myClass';
import { ClubEditBox, plainStudentName } from './ClubInput';
import { isTestEnv } from '../services/env';
import { readJson, updateJson, writeJson } from '../services/store';
import { audit } from '../services/audit';
import { CENTER_FOLDER, rolesNotReady, secureCenterFolder } from '../services/centerFolder';
import { useLeaveGuard } from './useLeaveGuard';
import { FeatureIntro, FeaturePivot, FeatureTitle, Guide, useFirstTab } from './Guide';
import {
  CENTER_HISTORY_FILE,
  CENTER_MAX_TARGETS,
  CENTER_SCOPES,
  CONTACT_FIELDS,
  CONTACT_LABEL,
  CenterCall,
  ContactField,
  ICApplyResult,
  ICContext,
  ICDeps,
  ICGroup,
  ICHistory,
  IHistoryMeta,
  historyHold,
  historyTamper,
  partialListText,
  ICPlan,
  ICRow,
  ICRun,
  ICStep,
  ICTasks,
  ICUser,
  adminRolesOnly,
  applyCenterPlan,
  buildCenterPlan,
  doRows,
  emptyTasks,
  ensureCenterScopes,
  loadCenterGroups,
  loadCenterSkus,
  loadCenterUsers,
  isPartialList,
  loadGroupOwnerIds,
  loadGroupUserIds,
  loadManagers,
  loadRoleHolders,
  othersRunning,
  planScripts,
  planMailOps,
  pwLostRows,
  runsOf,
  samePlanShape,
  summaryOf
} from '../services/m365Center';
import { ConfirmRun, GroupMulti, ICenterData, PasswordDialog, ScriptBox, SkuChecks, TargetPicker, UserPick, when } from './M365Parts';
import { CenterLog, NewUserTab } from './M365Create';
import { EnrollTab } from './M365Enroll';
import { MailOpsTable, MailRunBox, UnfinishedMailRuns } from './MailRun';
import { GroupMembersTab } from './M365GroupMembers';
import { GroupMakeDeleteTab } from './M365GroupDelete';
import { IMailOp } from '../services/exoRunner';
import { clearEnrollTodoCache } from './EnrollTodoBox';
import { useCenterRunner } from './centerRunner';
import { CENTER_OPS_PER_JOB, ITaskConfig, TASK_FILE, withoutAppHeaders } from '../services/graphRunner';
import { DetailText } from './ViewBoundary';
import { noStudentTeamIds } from '../services/noStudentGroups';

type Tab = 'change' | 'enroll' | 'groupMembers' | 'newUser' | 'newGroup' | 'log';

/** 다른 탭(학적변동 계정)에서 계정 바꾸기 탭을 미리 채워 열 때 */
export interface IChangePreset {
  n: number;
  targets: ICUser[];
  on: { [k in TaskKey]?: boolean };
  t?: Partial<ICTasks>;
  signIn?: 'block' | 'allow';
  revoke?: boolean;
  note?: string;
}

/**
 * 🧰 M365 간편 관리센터(1.87.0): 관리자·담당자만.
 * 계정을 골라 그룹·라이선스·연락처·관리자·비밀번호·로그인·삭제를 바꾸고, 계정·그룹을 만든다.
 */
export function M365CenterView(props: { data: IAppData; graph: Graph; manager: boolean; allowed: string[]; enrollLink?: string; openTab?: { key: string; n: number } }): React.ReactElement {
  const { data, graph } = props;
  const test = isTestEnv();
  const me = React.useMemo(
    () => ({ id: data.me.id, name: shortName(data.me.displayName), mail: (data.me.mail || data.me.userPrincipalName || '').toLowerCase() }),
    [data.me]
  );
  // 앱 안에서만 쓰는 머리글(새 도메인 확인)은 Graph로 보내지 않는다
  const direct = React.useCallback<CenterCall>((m, p, b, h, s) => graph.call(m, p, b, withoutAppHeaders(h), s), [graph]);
  // 실행기 자동 작업 '간편 관리센터 대신 실행'이 켜져 있고 내 계정에 활성 관리자 역할이 없으면 바꾸기는 실행기가 대신 한다
  const runner = useCenterRunner(graph, data, direct);
  const call = runner ? runner.call : direct;
  const [users, setUsers] = React.useState<ICUser[] | undefined>();
  const [groups, setGroups] = React.useState<ICGroup[] | undefined>();
  const [skus, setSkus] = React.useState<ICenterData['skus']>([]);
  const [loadErr, setLoadErr] = React.useState<string | undefined>();
  const [runs, setRuns] = React.useState<ICRun[] | undefined>();
  const [runsErr, setRunsErr] = React.useState<string | undefined>();
  const pwLost = React.useMemo(() => (runs ? pwLostRows(runs) : []), [runs]);
  const firstTab = useFirstTab('m365') as Tab;
  const okTab = (k?: string): k is Tab => ['change', 'enroll', 'groupMembers', 'newUser', 'newGroup', 'log'].indexOf(String(k)) >= 0;
  const [tab, setTab] = React.useState<Tab>(props.openTab && okTab(props.openTab.key) ? props.openTab.key : firstTab);
  React.useEffect(() => {
    if (props.openTab && okTab(props.openTab.key)) setTab(props.openTab.key);
  }, [props.openTab && props.openTab.n]);
  const [preset, setPreset] = React.useState<IChangePreset | undefined>();
  /** 새로 고침·그룹 고르기를 끄는 표시(떠나기 전 묻기는 화면마다 스스로 건다) */
  const [busyAny, setBusyAny] = React.useState(false);
  const loc = data.settingsLoc;
  const [tamper, setTamper] = React.useState<string | undefined>();
  /** 권한 명단을 아직 믿을 수 없어 기록 파일 판정을 미룬 안내(R3F-9) */
  const [tamperHold, setTamperHold] = React.useState<string | undefined>();
  const [folderNote, setFolderNote] = React.useState<string | undefined>();
  // 기록은 '00. 앱 설정/관리자 기록' 폴더(관리자·담당자만 편집)에 둔다
  const HIST = `${CENTER_FOLDER}/${CENTER_HISTORY_FILE}`;
  const allowedKey = props.allowed.join();
  React.useEffect(() => {
    // 폴더 권한을 관리자·담당자 명단에 맞춘다(사이트 소유자만 바꿀 수 있어, 못 하면 안내만)
    if (!graph.canAskScopes || !loc.folderId) return;
    let live = true;
    secureCenterFolder({ call: (m, p, b) => graph.call(m, p, b), sp: (u, m, p, b) => graph.sp(u, m, p, b) }, loc, props.allowed)
      .then((r) => live && setFolderNote(r.ok ? undefined : r.error))
      .catch(() => undefined);
    return () => {
      live = false;
    };
  }, [graph, loc, allowedKey]);
  /** 기록 파일을 마지막으로 고친 분이 관리자·담당자인지 */
  const checkHistory = React.useCallback(async (op?: 'rollback'): Promise<string | undefined> => {
    const f = `${encodeURIComponent(CENTER_FOLDER)}/${encodeURIComponent(CENTER_HISTORY_FILE)}`;
    const p = loc.folderId ? `/drives/${loc.driveId}/items/${loc.folderId}:/${f}:` : `/drives/${loc.driveId}/root:/${encodeURI(loc.path || '')}/${f}:`;
    try {
      const meta = await graph.call<IHistoryMeta>('GET', `${p}?$select=lastModifiedBy`);
      const v = historyHold(historyTamper(meta, props.allowed), !!rolesNotReady(), op);
      setTamper(v.tamper);
      setTamperHold(v.hold);
      return v.block;
    } catch (e) {
      if ((e as { status?: number }).status === 404) {
        setTamper(undefined);
        setTamperHold(undefined);
        return undefined;
      }
      throw new Error(`관리센터 기록 파일을 확인하지 못했습니다. ${friendlyError(e)}`);
    }
  }, [graph, loc, allowedKey]);

  const loadAll = React.useCallback(async (): Promise<{ users: ICUser[]; groups: ICGroup[] }> => {
    setLoadErr(undefined);
    try {
      const [u, g, s] = await Promise.all([loadCenterUsers(call), loadCenterGroups(call), loadCenterSkus(call).catch(() => [])]);
      setUsers(u);
      setGroups(g);
      setSkus(s);
      return { users: u, groups: g };
    } catch (e) {
      const msg = `Microsoft 365 계정·그룹 목록을 읽지 못했습니다. ${friendlyError(e)}`;
      setLoadErr(msg);
      throw new Error(msg);
    }
  }, [call]);
  const loadRuns = React.useCallback(async (): Promise<ICRun[]> => {
    setRunsErr(undefined);
    try {
      let h = await readJson<ICHistory>(graph, loc, HIST);
      if (!h) {
        // 예전 자리('00. 앱 설정' 바로 아래)의 기록을 옮긴다. 관리자·담당자가 아닌 분이 고친 기록은 옮기지 않는다
        const old = await readJson<ICHistory>(graph, loc, CENTER_HISTORY_FILE).catch(() => undefined);
        if (old && runsOf(old).length && loc.folderId) {
          const meta = await graph
            .call<IHistoryMeta>('GET', `/drives/${loc.driveId}/items/${loc.folderId}:/${encodeURIComponent(CENTER_HISTORY_FILE)}:?$select=lastModifiedBy`)
            .catch(() => undefined);
          if (!historyTamper(meta, props.allowed)) {
            await writeJson(graph, loc, HIST, old);
            await graph.call('DELETE', `/drives/${loc.driveId}/items/${loc.folderId}:/${encodeURIComponent(CENTER_HISTORY_FILE)}`).catch(() => undefined);
            h = old;
          }
        }
      }
      const r = runsOf(h);
      setRuns(r);
      checkHistory().catch(() => undefined);
      return r;
    } catch (e) {
      setRunsErr(`관리센터 기록을 읽지 못했습니다. ${friendlyError(e)}`);
      throw e;
    }
  }, [graph, loc, allowedKey]);
  React.useEffect(() => {
    loadAll().catch(() => undefined);
    loadRuns().catch(() => undefined);
  }, [loadAll, loadRuns]);

  const deps = (onProgress?: (d: number, t: number) => void): ICDeps => ({
    call,
    loadHistory: () => readJson<ICHistory>(graph, loc, HIST),
    saveHistory: (h) => writeJson(graph, loc, HIST, h),
    updateHistory: (fn) => updateJson<ICHistory>(graph, loc, HIST, fn),
    me,
    test,
    onProgress,
    checkHistory,
    parallel: runner ? CENTER_OPS_PER_JOB : undefined,
    noStudentTeams: noStudentTeamIds(data.settings),
    // 실행기와 같은 학생 판정으로 학생을 넣을 수 없는 팀을 막는다(앱 모양 + 실행기 설정이 더한 모양, R16C-6)
    studentPattern: () => readJson<ITaskConfig>(graph, loc, TASK_FILE).then((t) => (t && typeof t.studentPattern === 'string' ? t.studentPattern : undefined))
  });
  /** 믿을 수 없는 기록을 따로 남기고 새로 시작 */
  const resetHistory = async (): Promise<void> => {
    const old = await readJson<ICHistory>(graph, loc, HIST);
    const stamp = new Date().toISOString().slice(0, 16).replace(/[-:T]/g, '');
    if (old) await writeJson(graph, loc, `${CENTER_FOLDER}/간편 관리센터 기록(의심 ${stamp}).json`, old);
    await writeJson(graph, loc, HIST, { runs: [] });
    audit('m365', '관리센터 기록 새로 시작', 1, tamper ? '관리자 아닌 분이 고친 기록' : undefined);
    await loadRuns().catch(() => undefined);
  };
  const groupMap = React.useMemo(() => {
    const m: { [id: string]: ICGroup } = {};
    (groups || []).forEach((g) => (m[g.id] = g));
    return m;
  }, [groups]);
  const loadSkus = async (): Promise<void> => {
    await ensureCenterScopes(call);
    setSkus(await loadCenterSkus(call, CENTER_SCOPES));
  };
  const cd: ICenterData | undefined =
    users && groups
      ? { users, groups, groupMap, skus, me, call, test, canWrite: graph.canAskScopes, loadSkus: graph.canAskScopes ? loadSkus : undefined, viaRunner: !!runner, noStudentTeams: noStudentTeamIds(data.settings) }
      : undefined;
  const runningOther = runs ? othersRunning(runs, me.mail) : undefined;
  const after = async (): Promise<void> => {
    clearEnrollTodoCache();
    await Promise.all([loadRuns().catch(() => undefined), loadAll().catch(() => undefined)]);
  };

  return (
    <div>
      <div className={styles.lookupHead}>
        <div>
          <FeatureTitle feature="m365" icon="🧰" name="M365 간편 관리센터" />
          <FeatureIntro feature="m365" />
        </div>
        <div className={styles.detailBtns}>
          <button type="button" className={styles.pillBtn} disabled={busyAny} onClick={() => after().catch(() => undefined)} aria-label="새로 고침" title="계정·그룹·라이선스를 다시 읽습니다">
            🔄 새로 고침
          </button>
        </div>
      </div>
      <Guide id="m365" manager={props.manager} />
      {!graph.canAskScopes && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginBottom: 8 } }}>
          이 기능은 Teams 앱(웹 버전)에서만 실행할 수 있습니다. SharePoint 페이지에서는 미리 보기까지만 됩니다.
        </MessageBar>
      )}
      {runner && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline styles={{ root: { marginBottom: 8 }, text: { wordBreak: 'keep-all' } }}>
          선생님 계정에 문제가 있는 것이 아닙니다. 관리자 역할이 없는 계정이라 &apos;바꾸기&apos;는 학교 실행기가 대신 합니다. 한 번에 1~3분 걸리니 기다려 주세요. 새 비밀번호는 첫 로그인 때 꼭 바꾸게 됩니다. 관리자 역할이 있는 계정과 이 앱의 관리자·담당자 계정, Azure에서 실행기 권한이 있는 분의 계정은 실행기로 바꿀 수 없습니다.
        </MessageBar>
      )}
      {test && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline styles={{ root: { marginBottom: 8 }, text: { wordBreak: 'keep-all' } }}>
          테스트 주소입니다. 계정·그룹·라이선스는 실제로 바꾸지 않고, 바꾼 것처럼 &apos;시험&apos; 기록만 남깁니다.
        </MessageBar>
      )}
      {runningOther && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginBottom: 8 } }}>
          {runningOther.by} 선생님이 {when(runningOther.at)}에 시작한 관리센터 작업이 아직 진행 중일 수 있습니다. 30분이 지나면 다시 할 수 있습니다.
        </MessageBar>
      )}
      {folderNote && !props.manager && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginBottom: 8 }, text: { wordBreak: 'keep-all' } }}>
          {folderNote}
        </MessageBar>
      )}
      {graph.canAskScopes && <UnfinishedMailRuns graph={graph} app={{ settingsLoc: props.data.settingsLoc }} />}
      {pwLost.length > 0 && (
        <MessageBar messageBarType={MessageBarType.severeWarning} isMultiline styles={{ root: { marginBottom: 8 }, text: { wordBreak: 'keep-all' } }}>
          계정 만들기·비밀번호 초기화가 끝까지 마치지 못한 채 멈췄습니다(창이 닫힘 등). 새 비밀번호는 저장하지 않으므로 아래 계정은 아무도 비밀번호를 모를 수 있습니다.
          &apos;계정 바꾸기&apos; 탭에서 비밀번호 초기화를 다시 해 주세요: {pwLost.slice(0, 10).map((x) => x.upn).join(', ')}
          {pwLost.length > 10 ? ` 외 ${pwLost.length - 10}개` : ''}
        </MessageBar>
      )}
      {tamperHold && !tamper && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline styles={{ root: { marginBottom: 8 }, text: { wordBreak: 'keep-all' } }}>
          {tamperHold}
        </MessageBar>
      )}
      {tamper && (
        <MessageBar messageBarType={MessageBarType.severeWarning} isMultiline styles={{ root: { marginBottom: 8 }, text: { wordBreak: 'keep-all' } }}>
          {tamper}
        </MessageBar>
      )}
      {users && groups && (isPartialList(users) || isPartialList(groups)) && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { margin: '6px 0' }, text: { wordBreak: 'keep-all' } }}>
          {partialListText(isPartialList(users), isPartialList(groups))} 고를 대상이 안 보이면 Microsoft 365 관리 센터에서 직접 해 주세요.
        </MessageBar>
      )}
      {loadErr && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline styles={{ root: { marginBottom: 8 } }} actions={<DefaultButton text="다시 시도" onClick={() => loadAll().catch(() => undefined)} />}>
          <DetailText text={loadErr} />
        </MessageBar>
      )}
      <FeaturePivot feature="m365" selected={tab} onSelect={(k) => {
          // 앞 탭이 남긴 바쁨 표시를 푼다(떠나도 되는지는 탭 줄이 이미 물음)
          setBusyAny(false);
          setPreset(undefined);
          setTab(k as Tab);
        }} suffix={{ log: runs && runs.length ? ` (${runs.length})` : '' }} headersOnly />
      <div className={styles.lookupBody}>
        {!cd ? (
          !loadErr && <Spinner size={SpinnerSize.medium} label="학교 계정·그룹·라이선스를 읽는 중…" />
        ) : tab === 'change' ? (
          <ChangeTab data={cd} deps={deps} onBusy={setBusyAny} onDone={after} preset={preset} runner={{ graph: props.graph, app: props.data, allowed: props.allowed }} />
        ) : tab === 'enroll' ? (
          <EnrollTab
            data={cd}
            deps={deps}
            onBusy={setBusyAny}
            onDone={after}
            graph={graph}
            app={data}
            runs={runs || []}
            enrollLink={props.enrollLink}
            allowed={props.allowed}
            onPrefill={(x) => {
              setPreset({ ...x, n: Date.now() });
              setTab('change');
            }}
          />
        ) : tab === 'groupMembers' ? (
          <GroupMembersTab
            data={cd}
            disabled={busyAny}
            onPick={(g, users) => {
              setPreset({
                n: Date.now(),
                targets: users,
                on: { group: true },
                t: { groupRemove: [g.id] },
                note: `'${g.displayName}' 그룹에서 ${users.length}명 빼기를 채웠습니다. '미리 보기'로 확인한 뒤 실행해 주세요.`
              });
              setTab('change');
            }}
          />
        ) : tab === 'newUser' ? (
          <NewUserTab data={cd} deps={deps} onBusy={setBusyAny} onDone={after} runner={{ graph: props.graph, app: props.data, allowed: props.allowed }} />
        ) : tab === 'newGroup' ? (
          <GroupMakeDeleteTab data={cd} deps={deps} onBusy={setBusyAny} onDone={after} runner={{ graph: props.graph, app: props.data, allowed: props.allowed }} />
        ) : (
          <CenterLog data={cd} runs={runs} runsErr={runsErr} deps={deps} onBusy={setBusyAny} onDone={after} tamper={tamper} onReset={resetHistory} />
        )}
      </div>
    </div>
  );
}

export interface ITabProps {
  data: ICenterData;
  /** 메일 그룹 자동 실행기(1.91.0)에 쓰는 Graph·앱 정보 */
  runner?: { graph: Graph; app: IAppData; allowed?: string[] };
  deps: (onProgress?: (d: number, t: number) => void) => ICDeps;
  onBusy: (b: boolean) => void;
  onDone: () => Promise<void>;
}

/** 단계 한 줄 모양 */
export function StepLine({ s }: { s: ICStep }): React.ReactElement {
  const icon = s.state === 'do' ? '✅' : s.state === 'same' ? '＝' : '⛔';
  return (
    <div className={`${styles.mcStep} ${s.state === 'blocked' ? styles.mcBlocked : s.state === 'same' ? styles.mcSame : ''}`}>
      <span aria-hidden="true">{icon}</span>{' '}
      <span className={styles.srOnly}>{s.state === 'do' ? '할 일' : s.state === 'same' ? '그대로' : '막힘'}</span>
      <b>{s.label}</b>
      {s.state === 'do' && (s.before || s.after) && (
        <span className={styles.mcStepChange}>
          {s.before !== undefined && <span className={styles.muted}>{s.before} → </span>}
          {s.after}
        </span>
      )}
      {s.note && <span className={styles.muted}> — {s.note}</span>}
      {s.warn && s.state === 'do' && <div className={styles.mcWarn}>⚠ {s.warn}</div>}
    </div>
  );
}

const TASK_KEYS = ['group', 'license', 'contact', 'manager', 'signIn', 'password', 'del'] as const;
type TaskKey = (typeof TASK_KEYS)[number];
const TASK_TITLE: Record<TaskKey, string> = {
  group: '👥 그룹 넣기·빼기',
  license: '🪪 라이선스 주기·회수',
  contact: '📇 연락처(부서·직책·전화·사무실)',
  manager: '🧑‍💼 관리자(상사)',
  signIn: '🚪 로그인 막기·풀기',
  password: '🔑 비밀번호 초기화',
  del: '🗑️ 계정 삭제'
};

const PREVIEWING = '지금 값을 읽어 미리 보기를 만드는 중…';

/**
 * 계정 바꾸기. embedded(학적변동 계정 탭 안): 대상 고르기를 숨기고 채워 넘긴 할 일 칸만 보인다.
 * 미리 보기·관리자 역할 확인·기록·되돌리기는 그대로.
 */
export function ChangeTab(p: ITabProps & { preset?: IChangePreset; embedded?: boolean }): React.ReactElement {
  const { data } = p;
  const [targets, setTargets] = React.useState<ICUser[]>([]);
  const [on, setOn] = React.useState<{ [k in TaskKey]?: boolean }>({});
  const [t, setT] = React.useState<ICTasks>(emptyTasks());
  const [contact, setContact] = React.useState<{ [f in ContactField]?: { on: boolean; v: string } }>({});
  const [mgrMode, setMgrMode] = React.useState<'set' | 'clear'>('set');
  const [mgr, setMgr] = React.useState<ICUser | undefined>();
  const [pwMode, setPwMode] = React.useState<'random' | 'same'>('random');
  const [pwSame, setPwSame] = React.useState('');
  const [pwForce, setPwForce] = React.useState(true);
  const [signIn, setSignIn] = React.useState<'block' | 'allow'>('block');
  const [revoke, setRevoke] = React.useState(true);
  const [plan, setPlan] = React.useState<{ plan: ICPlan; tasks: ICTasks; ctx: ICContext } | undefined>();
  const [off, setOff] = React.useState<{ [id: string]: boolean }>({});
  const [busy, setBusy] = React.useState<string | undefined>();
  // 미리 보기는 계정을 읽기만 한다(나가도 잃는 것이 없음, R3A-2)
  useLeaveGuard(!!busy && busy !== PREVIEWING);
  const [progress, setProgress] = React.useState<{ done: number; total: number } | undefined>();
  const [note, setNote] = React.useState<{ ok: boolean; text: string } | undefined>();
  const [ask, setAsk] = React.useState<'one' | 'all' | undefined>();
  const [trial, setTrial] = React.useState<{ id: string; ok: boolean } | undefined>();
  /** 이 미리 보기에서 한 명 먼저 잘 된 사람(off에 넣어 두 번 바꾸지 않게 하지만 메일 그룹 건은 아직 안 함) */
  const [tried, setTried] = React.useState<{ [id: string]: boolean }>({});
  /** 메일 그룹 건에서 뺄 사람: 직접 체크를 푼 사람만 */
  const mailOff: { [id: string]: boolean } = {};
  Object.keys(off).forEach((id) => (mailOff[id] = off[id] && !tried[id]));
  const [result, setResult] = React.useState<ICApplyResult | undefined>();
  const [pwShow, setPwShow] = React.useState<{ list: ICApplyResult['passwords']; force: boolean } | undefined>();
  const [roles, setRoles] = React.useState<{ [id: string]: string[] } | undefined>();
  const lock = React.useRef(false);
  const resultRef = React.useRef<HTMLDivElement>(null);
  // 같은 미리 보기에서 바꾼 비밀번호(한 명 먼저 + 모두 바꾸기)를 모아 둔다(화면에만, 저장 안 함)
  const pwAcc = React.useRef<ICApplyResult['passwords']>([]);

  // 대상이나 할 일을 바꾸면 미리 보기는 다시 만들어야 한다
  const tasks = React.useMemo((): ICTasks => {
    const x: ICTasks = emptyTasks();
    if (on.del) return { ...x, del: true };
    if (on.group) {
      x.groupAdd = t.groupAdd;
      x.groupRemove = t.groupRemove;
    }
    if (on.license) {
      x.licAdd = t.licAdd;
      x.licRemove = t.licRemove;
    }
    if (on.contact) {
      const c: Partial<Record<ContactField, string>> = {};
      CONTACT_FIELDS.forEach((f) => {
        const v = contact[f];
        if (v && v.on) c[f] = v.v;
      });
      if (Object.keys(c).length) x.contact = c;
    }
    if (on.manager && (mgrMode === 'clear' || mgr)) x.manager = mgrMode === 'clear' ? null : { id: mgr!.id, name: mgr!.displayName };
    if (on.signIn) {
      x.signIn = signIn;
      x.revoke = signIn === 'block' && revoke;
    }
    if (on.password) x.password = { mode: pwMode, same: pwMode === 'same' ? pwSame : undefined, force: pwForce };
    return x;
  }, [on, t, contact, mgrMode, mgr, signIn, revoke, pwMode, pwSame, pwForce]);
  const sig = JSON.stringify(tasks) + targets.map((u) => u.id).join();
  const lastSig = React.useRef('');
  /** 모두 바꾸기를 끝낸 고른 계정·할 일 */
  const [doneSig, setDoneSig] = React.useState('');
  // 고른 계정과 할 일이 있으면 떠나기 전에 묻는다(모두 바꾼 뒤 그대로면 묻지 않고, 다시 고르면 묻는다)
  useLeaveGuard(!p.embedded && sig !== doneSig && targets.length > 0 && TASK_KEYS.some((k) => !!on[k]) && 'dirty');
  React.useEffect(() => {
    if (lastSig.current && lastSig.current !== sig) {
      setPlan(undefined);
      setTrial(undefined);
    }
    lastSig.current = sig;
  }, [sig]);

  // 메일 그룹 실행 중에도 바쁨(본 계획 바꾸기·탭 옮기기를 막음). 둘을 합쳐 한 번에 알린다
  const [mailBusy, setMailBusy] = React.useState(false);
  /** '바꾸기'와 함께 실행기로 바꾸는 메일 그룹 건(2.3.5): 미리 보기가 닫혀도 결과가 남게 시작할 때 고정 */
  const [mailRun, setMailRun] = React.useState<{ ops: IMailOp[]; leftover: string[]; scripts: string[]; summary: string; n: number } | undefined>();
  // 🎨 동아리(학생 계정): 학생 동아리 편성 파일만 바꾼다(계정 미리 보기·실행과 따로)
  const [clubOn, setClubOn] = React.useState(false);
  const clubStudents = React.useMemo(() => {
    const app = p.runner && p.runner.app;
    const sheetYear = app ? rosterSheetYearOf(rosterYearFor(app)) : undefined;
    return targets
      .filter((u) => isStudentUpn(u.userPrincipalName))
      .map((u) => {
        const id = idOfUpn(u.userPrincipalName) || '';
        // 앞자리가 명단 학년도와 다른 계정은 같은 학번이 다른 학생이라(학년 전환 앞뒤) 명단에서 이름을 가져오지 않는다
        const yy = (/^(\d{2})_/.exec(u.userPrincipalName) || [])[1] || '';
        const r = app && (!yy || Number(yy) === sheetYear! % 100) ? app.students.find((s) => toStudentId(s) === id) : undefined;
        return { id, name: r ? r.name : plainStudentName(u.displayName), yy };
      })
      .filter((s) => /^\d{5}$/.test(s.id) && !!s.name);
  }, [targets, p.runner && p.runner.app]);
  const working = !!busy || mailBusy;
  React.useEffect(() => p.onBusy(working), [working]);
  // 학적변동 계정 탭 안에서 다른 학생을 고르면 사라지므로, 사라질 때 바쁨을 푼다
  React.useEffect(() => () => p.onBusy(false), []);
  // 학적변동 계정 탭에서 넘어온 할 일을 채운다(미리 보기·실행은 직접)
  const [presetNote, setPresetNote] = React.useState<string | undefined>();
  React.useEffect(() => {
    const x = p.preset;
    if (!x) return;
    setTargets(x.targets);
    setOn(x.on);
    setT({ ...emptyTasks(), ...(x.t || {}) });
    if (x.signIn) setSignIn(x.signIn);
    if (x.revoke !== undefined) setRevoke(x.revoke);
    setPresetNote(x.note);
    setResult(undefined);
    setNote(undefined);
  }, [p.preset && p.preset.n]);

  /** 미리 보기에 필요한 지금 값(고른 그룹 회원·소유자, 관리자) 읽기 */
  const makeContext = async (list: ICUser[], tk: ICTasks, withRoles?: { [id: string]: string[] }): Promise<ICContext> => {
    const gids = tk.groupAdd.concat(tk.groupRemove);
    const members: ICContext['members'] = {};
    const owners: NonNullable<ICContext['owners']> = {};
    for (const g of gids) {
      members[g] = await loadGroupUserIds(data.call, g);
      if (tk.groupRemove.indexOf(g) >= 0) owners[g] = await loadGroupOwnerIds(data.call, g);
    }
    const managers = tk.manager !== undefined ? await loadManagers(data.call, list.map((u) => u.id)) : undefined;
    return { me: data.me, groups: data.groupMap, members, owners, skus: data.skus, managers, roles: withRoles || roles, noStudentTeams: data.noStudentTeams };
  };

  const preview = async (): Promise<void> => {
    setNote(undefined);
    setResult(undefined);
    setTrial(undefined);
    setBusy(PREVIEWING);
    setPlan(undefined);
    pwAcc.current = [];
    try {
      // 고른 뒤 바뀐 값(다른 관리자·지난 실행)을 반영해 계정을 새로 읽는다
      const fresh = await loadCenterUsers(data.call);
      const byId: { [id: string]: ICUser } = {};
      fresh.forEach((u) => (byId[u.id] = u));
      const list = targets.map((u) => byId[u.id]).filter((u) => !!u);
      const gone = targets.length - list.length;
      // 빠진 계정 때문에 미리 보기가 곧바로 지워지지 않게 비교 값을 맞춰 둔다
      lastSig.current = JSON.stringify(tasks) + list.map((u) => u.id).join();
      setTargets(list);
      // 관리자 역할은 동의를 이미 받았으면 창 없이 읽어 미리 보기에 바로 보인다
      let r = roles;
      if (!r && data.canWrite && !data.test)
        r = await loadRoleHolders(data.call, silentScopes(CENTER_SCOPES))
          .then((x) => adminRolesOnly(x))
          .catch(() => undefined);
      if (r) setRoles(r);
      const ctx = await makeContext(list, tasks, r);
      setPlan({ plan: buildCenterPlan(list, tasks, ctx), tasks, ctx });
      setOff({});
      setTried({});
      if (gone) setNote({ ok: false, text: `고른 계정 가운데 ${gone}개는 그사이 지워졌거나 찾을 수 없어 뺐습니다.` });
    } catch (e) {
      setNote({ ok: false, text: `미리 보기를 만들지 못했습니다. ${friendlyError(e)}` });
    } finally {
      setBusy(undefined);
    }
  };

  const run = async (mode: 'one' | 'all'): Promise<void> => {
    if (lock.current || !plan) return;
    lock.current = true;
    setAsk(undefined);
    setNote(undefined);
    setResult(undefined);
    // 메일 그룹 건은 모두 바꿀 때 함께(한 명 먼저는 Graph로 바꾸는 것만)
    const mailNow = mode === 'all' ? planMailOps(plan.plan, plan.tasks, data.groupMap, mailOff) : undefined;
    const scriptsNow = mode === 'all' ? planScripts(plan.plan, plan.tasks, data.groupMap, mailOff) : [];
    if (mode === 'all') setMailRun(undefined);
    try {
      setBusy('권한을 확인하는 중… (처음이면 동의 창이 뜹니다)');
      await ensureCenterScopes(data.call);
      setBusy('관리자 역할이 있는 계정과 지금 값을 다시 확인하는 중…');
      let r: { [id: string]: string[] } | undefined;
      try {
        r = adminRolesOnly(await loadRoleHolders(data.call, CENTER_SCOPES));
        setRoles(r);
      } catch (e) {
        // 막아야 할 계정(관리자 역할)을 모르면 바꾸지 않는다: 예전에 읽은 역할은 그사이 바뀌었을 수 있고,
        // 위험해 보이지 않는 일(그룹 넣기·연락처 등)도 관리자 계정에는 권한을 넓히는 일이 될 수 있다
        throw new Error(`관리자 역할이 있는 계정을 확인하지 못해 멈췄습니다(아무것도 바꾸지 않음). 잠시 뒤 다시 해 주세요. ${friendlyError(e)}`);
      }
      if (r && !data.test && !data.viaRunner) {
        const mine = (r[data.me.id] || []).filter((x) => !/\(대기\)$/.test(x));
        if (!mine.length)
          throw new Error(
            (r[data.me.id] || []).length
              ? '내 관리자 역할이 대기 상태입니다. Microsoft Entra(Privileged Identity Management)에서 역할을 활성화한 뒤 다시 해 주세요.'
              : '내 계정에 관리자 역할(사용자 관리자 등)이 없어 바꿀 수 없습니다. 전역 관리자에게 역할을 받아 주세요.'
          );
      }
      const fresh = await loadCenterUsers(data.call);
      const byId: { [id: string]: ICUser } = {};
      fresh.forEach((u) => (byId[u.id] = u));
      const list = plan.plan.rows.map((row) => byId[row.user.id]).filter((u) => !!u);
      const ctx = await makeContext(list, plan.tasks, r);
      const again = buildCenterPlan(list, plan.tasks, ctx);
      // 한 명 먼저: 할 일이 있는 첫 사람만
      const first = doRows(plan.plan, off)[0];
      const offNow: { [id: string]: boolean } = { ...off };
      if (mode === 'one' && first) plan.plan.rows.forEach((row) => row.user.id !== first.user.id && (offNow[row.user.id] = true));
      if (list.length !== plan.plan.rows.length || !samePlanShape(plan.plan, again, offNow)) {
        setPlan({ plan: again, tasks: plan.tasks, ctx });
        setTrial(undefined);
        setNote({ ok: false, text: '미리 본 뒤 계정·그룹 값이 바뀌었거나 관리자 역할이 있는 계정이 있어 미리 보기를 새로 만들었습니다. 아무것도 바꾸지 않았습니다. 새 미리 보기를 확인하고 다시 눌러 주세요.' });
        return;
      }
      setBusy(mode === 'one' ? '한 명 먼저 해 보는 중…' : '바꾸는 중… 끝날 때까지 이 화면을 닫지 마세요.');
      const res = await applyCenterPlan(p.deps((done, total) => setProgress({ done, total })), again, plan.tasks, {
        off: offNow,
        summary: `${summaryOf(plan.tasks, data.groupMap, data.skus)}${mode === 'one' ? ' (한 명 먼저)' : ''}`
      });
      setResult(res);
      if (mailNow && p.runner && (mailNow.ops.length || scriptsNow.length))
        setMailRun({ ops: mailNow.ops, leftover: mailNow.leftover, scripts: scriptsNow, summary: summaryOf(plan.tasks, data.groupMap, data.skus), n: Date.now() });
      if (res.passwords.length) {
        const ids = res.passwords.map((x) => x.userId);
        pwAcc.current = pwAcc.current.filter((x) => ids.indexOf(x.userId) < 0).concat(res.passwords);
        setPwShow({ list: pwAcc.current.slice(), force: !!(plan.tasks.password && plan.tasks.password.force) });
      }
      audit('m365', `관리센터 ${plan.tasks.del ? '계정 삭제' : '계정 바꾸기'}${data.test ? '(테스트)' : ''}`, res.ok + res.simulated, res.failed ? `실패 ${res.failed}` : undefined);
      if (mode === 'one' && first) setTrial({ id: first.user.id, ok: res.failed === 0 });
      else setTrial(undefined);
      // 한 명 먼저 한 사람은 다시 미리 보기를 만들면 '그대로'가 된다
      await p.onDone();
      const fresh3 = await loadCenterUsers(data.call).catch(() => undefined);
      // 한 명 먼저 지운 계정은 목록에 잠깐 남아 있어도 뺀다
      const cut = mode === 'one' && first && plan.tasks.del && res.failed === 0 && !res.simulated ? first.user.id : undefined;
      if (fresh3 || cut) {
        const by3: { [id: string]: ICUser } = {};
        (fresh3 || fresh).forEach((u) => u.id !== cut && (by3[u.id] = u));
        const live = targets.map((u) => by3[u.id]).filter((u) => !!u);
        // 지운 계정이 빠져도 미리 보기와 '한 명 먼저' 결과가 지워지지 않게 비교 값을 맞춰 둔다
        lastSig.current = JSON.stringify(tasks) + live.map((u) => u.id).join();
        setTargets(live);
      }
      if (mode === 'all') {
        setPlan(undefined);
        setDoneSig(lastSig.current);
      } else {
        const ctx2 = await makeContext(list, plan.tasks, r).catch(() => ctx);
        const by2: { [id: string]: ICUser } = {};
        (fresh3 || fresh).forEach((u) => u.id !== cut && (by2[u.id] = u));
        const keep = list.map((u) => by2[u.id]).filter((u) => !!u);
        setPlan({ plan: buildCenterPlan(keep, plan.tasks, ctx2), tasks: plan.tasks, ctx: ctx2 });
        // 먼저 해 본 사람이 잘 됐으면 '모두 바꾸기'에서 빼 둔다(비밀번호를 두 번 바꾸지 않게). 실패했으면 다시 할 수 있게 둔다
        if (first && res.failed === 0) {
          setOff({ ...off, [first.user.id]: true });
          setTried({ ...tried, [first.user.id]: true });
        }
      }
    } catch (e) {
      setNote({ ok: false, text: friendlyError(e) });
    } finally {
      setBusy(undefined);
      setProgress(undefined);
      // eslint-disable-next-line require-atomic-updates
      lock.current = false;
      setTimeout(() => resultRef.current && resultRef.current.scrollIntoView && resultRef.current.scrollIntoView({ block: 'nearest', behavior: 'smooth' }), 50);
    }
  };

  const editable = data.groups.filter((g) => !g.membershipRule);
  const rowsDo = plan ? doRows(plan.plan, off) : [];
  const stepsDo = rowsDo.reduce((n, r) => n + r.steps.filter((s) => s.state === 'do').length, 0);
  const scripts = plan ? planScripts(plan.plan, plan.tasks, data.groupMap, mailOff) : [];
  const mail = plan ? planMailOps(plan.plan, plan.tasks, data.groupMap, mailOff) : { ops: [], leftover: [] };
  const needTrial = rowsDo.length > 1 && !(trial && trial.ok);
  const toggle = (k: TaskKey, v: boolean): void => setOn((o) => (k === 'del' && v ? { del: true } : { ...o, [k]: v, ...(v ? { del: false } : {}) }));

  return (
    <div>
      {presetNote && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline onDismiss={() => setPresetNote(undefined)} styles={{ root: { marginBottom: 8 }, text: { wordBreak: 'keep-all' } }}>
          {presetNote}
        </MessageBar>
      )}
      {!p.embedded && (
        <>
          <h4 className={styles.mySetHead}>① 바꿀 계정 고르기</h4>
          <TargetPicker data={data} list={targets} onChange={setTargets} disabled={working} roles={roles} />

          <h4 className={styles.mySetHead}>② 할 일 고르기</h4>
          <div className={styles.muted} style={{ marginBottom: 6, wordBreak: 'keep-all' }}>
            여러 가지를 함께 고를 수 있습니다. 계정 삭제는 따로만 합니다.
          </div>
        </>
      )}
      <div className={styles.mcTasks}>
        {TASK_KEYS.filter((k) => !p.embedded || !!(p.preset && p.preset.on[k])).map((k) => (
          <div key={k} className={`${styles.mcTask} ${on[k] ? styles.mcTaskOn : ''} ${k === 'del' ? styles.mcTaskDanger : ''}`}>
            <Checkbox label={TASK_TITLE[k]} checked={!!on[k]} disabled={working} onChange={(_, c) => toggle(k, !!c)} styles={{ text: { fontWeight: 600 } }} />
            {on[k] && k === 'group' && (
              <div className={styles.mcTaskBody}>
                <GroupMulti label="넣을 그룹" groups={editable} value={t.groupAdd} onChange={(v) => setT({ ...t, groupAdd: v })} disabled={working} />
                <GroupMulti label="뺄 그룹" groups={editable} value={t.groupRemove} onChange={(v) => setT({ ...t, groupRemove: v })} disabled={working} />
                <div className={styles.muted} style={{ fontSize: 12 }}>동적 그룹(규칙으로 회원이 정해지는 그룹)은 목록에 없습니다.</div>
              </div>
            )}
            {on[k] && k === 'license' && (
              <div className={styles.mcTaskBody}>
                <div className={styles.mcSub}>줄 라이선스</div>
                <SkuChecks skus={data.skus} value={t.licAdd} onChange={(v) => setT({ ...t, licAdd: v })} disabled={working} onLoad={data.loadSkus} />
                <div className={styles.mcSub}>회수할 라이선스</div>
                <SkuChecks skus={data.skus} value={t.licRemove} onChange={(v) => setT({ ...t, licRemove: v })} showLeft={false} disabled={working} />
              </div>
            )}
            {on[k] && k === 'contact' && (
              <div className={styles.mcTaskBody}>
                <div className={styles.muted} style={{ fontSize: 12, wordBreak: 'keep-all' }}>
                  바꿀 칸만 체크합니다. 체크하고 비워 두면 그 값을 지웁니다. 고른 계정 모두 같은 값이 됩니다. 사람마다 다른 값은 관리 › 새 학년도·학생 자료의 &apos;선생님 계정 정보&apos; 엑셀로 바꿔 주세요.
                </div>
                {contact.mobilePhone && contact.mobilePhone.on && (
                  <div className={styles.mcWarn} style={{ wordBreak: 'keep-all' }}>
                    ⚠ 휴대전화는 Teams·Outlook 프로필 카드로 학생을 포함한 학교 전체에 보입니다. 꼭 필요할 때만 넣어 주세요.
                  </div>
                )}
                {CONTACT_FIELDS.map((f) => {
                  const v = contact[f] || { on: false, v: '' };
                  return (
                    <div key={f} className={styles.mcField}>
                      <Checkbox label={CONTACT_LABEL[f]} checked={v.on} disabled={working} onChange={(_, c) => setContact({ ...contact, [f]: { ...v, on: !!c } })} styles={{ root: { minWidth: 130 } }} />
                      <TextField
                        value={v.v}
                        disabled={!v.on || working}
                        placeholder={v.on ? '(비우면 지움)' : ''}
                        ariaLabel={CONTACT_LABEL[f]}
                        onChange={(_, x) => setContact({ ...contact, [f]: { on: true, v: x || '' } })}
                        styles={{ root: { flex: 1, minWidth: 160 } }}
                      />
                    </div>
                  );
                })}
              </div>
            )}
            {on[k] && k === 'manager' && (
              <div className={styles.mcTaskBody}>
                <ChoiceGroup
                  selectedKey={mgrMode}
                  disabled={working}
                  options={[
                    { key: 'set', text: '이 분으로 정하기' },
                    { key: 'clear', text: '관리자 지우기' }
                  ]}
                  onChange={(_, o) => o && setMgrMode(o.key as 'set' | 'clear')}
                />
                {mgrMode === 'set' && <UserPick label="관리자(상사)" users={data.users} value={mgr && mgr.id} onChange={setMgr} disabled={working} />}
              </div>
            )}
            {on[k] && k === 'signIn' && (
              <div className={styles.mcTaskBody}>
                <ChoiceGroup
                  selectedKey={signIn}
                  disabled={working}
                  options={[
                    { key: 'block', text: '로그인 막기(계정은 그대로 둠)' },
                    { key: 'allow', text: '로그인 풀기' }
                  ]}
                  onChange={(_, o) => o && setSignIn(o.key as 'block' | 'allow')}
                />
                {signIn === 'block' && <Checkbox label="이미 로그인된 기기에서도 로그아웃시키기" checked={revoke} disabled={working} onChange={(_, c) => setRevoke(!!c)} />}
              </div>
            )}
            {on[k] && k === 'password' && (
              <div className={styles.mcTaskBody}>
                <ChoiceGroup
                  selectedKey={pwMode}
                  disabled={working}
                  options={[
                    { key: 'random', text: '사람마다 다른 임시 비밀번호(추천)' },
                    { key: 'same', text: '모두 같은 비밀번호' }
                  ]}
                  onChange={(_, o) => o && setPwMode(o.key as 'random' | 'same')}
                />
                {pwMode === 'same' && (
                  <TextField label="비밀번호" type="password" canRevealPassword revealPasswordAriaLabel="비밀번호 보기" value={pwSame} onChange={(_, v) => setPwSame(v || '')} disabled={working} autoComplete="new-password" description="8자 이상, 대문자·소문자·숫자·기호 가운데 3가지 이상" />
                )}
                <Checkbox label="첫 로그인 때 새 비밀번호로 바꾸게 하기" checked={pwForce} disabled={working} onChange={(_, c) => setPwForce(!!c)} />
                <div className={styles.muted} style={{ fontSize: 12, wordBreak: 'keep-all' }}>
                  바꾼 비밀번호는 실행 결과 창에서 한 번만 보이고 앱에는 남지 않습니다. 되돌릴 수 없습니다.
                </div>
              </div>
            )}
            {on[k] && k === 'del' && (
              <div className={styles.mcTaskBody}>
                <div className={styles.mcWarn} style={{ wordBreak: 'keep-all' }}>
                  계정을 지우면 메일·OneDrive·Teams를 쓸 수 없게 됩니다. 30일 안에는 기록 탭의 &apos;되돌리기&apos;로 되살릴 수 있고, 30일이 지나면 완전히 지워집니다. 잠시 못 쓰게만 하려면 &apos;로그인 막기&apos;를 써 주세요.
                </div>
              </div>
            )}
          </div>
        ))}
      </div>

      {!p.embedded && p.runner && targets.some((u) => isStudentUpn(u.userPrincipalName)) && (
        <div className={styles.mcTasks} style={{ marginTop: 8 }}>
          <div className={`${styles.mcTask} ${clubOn ? styles.mcTaskOn : ''}`}>
            <Checkbox label="🎨 동아리 넣기·빼기·바꾸기(학생)" checked={clubOn} disabled={working} onChange={(_, c) => setClubOn(!!c)} styles={{ text: { fontWeight: 600 } }} />
            {clubOn && (
              <div className={styles.mcTaskBody}>
                <ClubEditBox graph={p.runner.graph} app={p.runner.app} students={clubStudents} disabled={!!busy} onBusy={setMailBusy} />
              </div>
            )}
          </div>
        </div>
      )}
      <div style={{ marginTop: 10, display: 'flex', gap: 8, flexWrap: 'wrap', alignItems: 'center' }}>
        <PrimaryButton text={p.embedded ? '미리 보기 만들기' : '③ 미리 보기 만들기'} disabled={working || !targets.length || targets.length > CENTER_MAX_TARGETS} onClick={() => preview().catch(() => undefined)} />
        {!targets.length && <span className={styles.muted}>먼저 계정을 골라 주세요.</span>}
      </div>
      {busy && (
        <div style={{ marginTop: 8 }}>
          {progress ? (
            <ProgressIndicator label={busy} description={`${progress.done} / ${progress.total}명`} percentComplete={progress.total ? progress.done / progress.total : 0} />
          ) : (
            <Spinner size={SpinnerSize.small} label={busy} labelPosition="right" style={{ justifyContent: 'flex-start' }} />
          )}
        </div>
      )}
      {note && (
        <MessageBar messageBarType={note.ok ? MessageBarType.success : MessageBarType.error} isMultiline onDismiss={() => setNote(undefined)} styles={{ root: { marginTop: 8 }, text: { wordBreak: 'keep-all' } }}>
          <DetailText text={note.text} />
        </MessageBar>
      )}

      {plan && (
        <PlanView
          plan={plan.plan}
          off={off}
          setOff={setOff}
          disabled={working}
          scripts={scripts}
          mail={mail}
          runner={p.runner}
          summary={plan ? summaryOf(plan.tasks, data.groupMap, data.skus) : ''}
          onMailBusy={setMailBusy}
          mailWithRun={rowsDo.length > 0}
          trial={trial}
          rowsDo={rowsDo.length}
          stepsDo={stepsDo}
          needTrial={needTrial}
          canWrite={data.canWrite}
          onOne={() => setAsk('one')}
          onAll={() => setAsk('all')}
          del={!!plan.tasks.del}
        />
      )}
      <div ref={resultRef}>{result && <ResultBox r={result} onShowPw={() => setPwShow({ list: pwAcc.current.length ? pwAcc.current.slice() : result.passwords, force: !!(plan && plan.tasks.password && plan.tasks.password.force) })} />}</div>
      {mailRun && p.runner && (
        <MailRunBox
          key={mailRun.n}
          graph={p.runner.graph}
          app={p.runner.app}
          allowed={p.runner.allowed}
          ops={mailRun.ops}
          source="간편 관리센터"
          title={`메일 그룹: ${mailRun.summary}`.slice(0, 120)}
          heading="메일 그룹 회원 바꾸기(실행기)"
          fallback={
            <>
              {mailRun.scripts.map((s, i) => (
                <ScriptBox key={i} title="메일 그룹 회원 바꾸기(PowerShell)" script={s} />
              ))}
            </>
          }
          leftover={mailRun.leftover.length ? `${mailRun.leftover.join(', ')}은(는) 자동으로 바꿀 수 없는 그룹이라 아래 PowerShell 명령으로 바꿔 주세요.` : undefined}
          onBusy={setMailBusy}
          noConfirm
          autoStart
        />
      )}
      {ask && plan && (
        <ConfirmRun
          title={ask === 'one' ? '한 명 먼저 해 볼까요?' : plan.tasks.del ? `계정 ${rowsDo.length}개를 지울까요?` : `${rowsDo.length}명을 바꿀까요?`}
          lines={[
            ask === 'one' ? `${rowsDo[0] ? rowsDo[0].user.displayName : ''} 한 명만 먼저 바꿔 봅니다. 잘 되면 나머지를 바꿀 수 있습니다.` : `할 일 ${stepsDo}개: ${summaryOf(plan.tasks, data.groupMap, data.skus)}`,
            '바꾸기 전 값은 기록에 남아 기록 탭에서 되돌릴 수 있습니다(비밀번호는 되돌릴 수 없음).',
            ...(ask === 'all' && mail.ops.length ? [`메일 그룹 ${mail.ops.length}건은 바꾼 뒤 학교 Azure 실행기로 함께 바꿉니다.`] : []),
            ...(data.test ? ['테스트 주소라 실제로는 바꾸지 않고 시험 기록만 남깁니다.'] : [])
          ]}
          danger={!!plan.tasks.del}
          typeCount={ask === 'all' && (plan.tasks.del || rowsDo.length >= 10) ? rowsDo.length : undefined}
          okText={ask === 'one' ? '한 명 먼저 하기' : plan.tasks.del ? '지우기' : '바꾸기'}
          onOk={() => run(ask).catch(() => undefined)}
          onDismiss={() => setAsk(undefined)}
        />
      )}
      {pwShow && <PasswordDialog list={pwShow.list} force={pwShow.force} onDismiss={() => setPwShow(undefined)} />}
    </div>
  );
}

function PlanView(p: {
  plan: ICPlan;
  off: { [id: string]: boolean };
  setOff: (o: { [id: string]: boolean }) => void;
  disabled: boolean;
  scripts: string[];
  mail: { ops: IMailOp[]; leftover: string[] };
  runner?: { graph: Graph; app: IAppData; allowed?: string[] };
  summary: string;
  onMailBusy: (b: boolean) => void;
  /** 바꿀 것이 함께 있으면 메일 그룹은 '바꾸기'를 누를 때 실행기로 함께 바꾼다(2.3.5) */
  mailWithRun?: boolean;
  trial?: { id: string; ok: boolean };
  rowsDo: number;
  stepsDo: number;
  needTrial: boolean;
  canWrite: boolean;
  del: boolean;
  onOne: () => void;
  onAll: () => void;
}): React.ReactElement {
  const { plan } = p;
  const blocked = plan.rows.reduce((n, r) => n + r.steps.filter((s) => s.state === 'blocked').length, 0);
  const same = plan.rows.reduce((n, r) => n + r.steps.filter((s) => s.state === 'same').length, 0);
  const [onlyDo, setOnlyDo] = React.useState(plan.rows.length > 30);
  const rows: ICRow[] = onlyDo ? plan.rows.filter((r) => r.steps.some((s) => s.state !== 'same')) : plan.rows;
  const err = plan.errors.length > 0;
  return (
    <div style={{ marginTop: 12 }}>
      <h4 className={styles.mySetHead}>④ 미리 보기</h4>
      {plan.errors.map((x, i) => (
        <MessageBar key={i} messageBarType={MessageBarType.error} isMultiline styles={{ root: { marginBottom: 6 }, text: { wordBreak: 'keep-all' } }}>
          {x}
        </MessageBar>
      ))}
      {plan.warnings.map((x, i) => (
        <MessageBar key={i} messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginBottom: 6 }, text: { wordBreak: 'keep-all' } }}>
          {x}
        </MessageBar>
      ))}
      <div className={styles.mcSummary}>
        <span>
          ✅ 할 일 <b>{p.stepsDo}</b>개({p.rowsDo}명)
        </span>
        <span>＝ 그대로 {same}개</span>
        <span>⛔ 막힘 {blocked}개</span>
        {plan.rows.length > 10 && <Checkbox label="그대로인 사람 숨기기" checked={onlyDo} onChange={(_, c) => setOnlyDo(!!c)} />}
      </div>
      <div className={styles.tableWrap} style={{ maxHeight: 520, overflow: 'auto' }}>
        <table className={styles.table}>
          <thead>
            <tr>
              <th style={{ width: 36 }}>포함</th>
              <th>MS 계정</th>
              <th>할 일</th>
            </tr>
          </thead>
          <tbody>
            {rows.map((r) => {
              const has = r.steps.some((s) => s.state === 'do');
              return (
                <tr key={r.user.id} style={p.off[r.user.id] ? { opacity: 0.5 } : undefined}>
                  <td>
                    <Checkbox
                      ariaLabel={`${r.user.displayName} 포함`}
                      checked={has && !p.off[r.user.id]}
                      disabled={!has || p.disabled}
                      onChange={(_, c) => p.setOff({ ...p.off, [r.user.id]: !c })}
                    />
                  </td>
                  <td className={styles.mcName}>
                    {r.user.displayName}
                    <div className={styles.muted} style={{ fontSize: 12, overflowWrap: 'anywhere' }}>
                      {r.user.userPrincipalName}
                    </div>
                    {r.tags.map((x) => (
                      <span key={x} className={styles.mcTag}>
                        {x}
                      </span>
                    ))}
                    {p.trial && p.trial.id === r.user.id && <span className={styles.mcTag}>{p.trial.ok ? '먼저 해 봄 ✓' : '먼저 해 봄 · 실패 있음'}</span>}
                  </td>
                  <td>
                    {r.steps.map((s, i) => (
                      <StepLine key={i} s={s} />
                    ))}
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
      {p.runner && p.scripts.length > 0 && p.mailWithRun ? (
        <div className={styles.mcScript} style={{ background: 'var(--rs-card)', wordBreak: 'keep-all' }}>
          📬 메일 그룹 {p.mail.ops.length ? `${p.mail.ops.length}건` : ''}은 아래 &apos;바꾸기&apos;를 누르면 바꾼 뒤 학교 Azure 실행기로 함께 바꿉니다.
          {p.mail.ops.length > 0 && <MailOpsTable ops={p.mail.ops} />}
        </div>
      ) : p.runner && p.scripts.length > 0 ? (
        <MailRunBox
          key={p.mail.ops.map((o) => `${o.op}${o.g}${o.m}`).join('|')}
          graph={p.runner.graph}
          app={p.runner.app}
          allowed={p.runner.allowed}
          ops={p.mail.ops}
          source="간편 관리센터"
          title={`메일 그룹: ${p.summary}`.slice(0, 120)}
          fallback={
            <>
              {p.scripts.map((s, i) => (
                <ScriptBox key={i} title="메일 그룹 회원 바꾸기(PowerShell)" script={s} />
              ))}
            </>
          }
          leftover={p.mail.leftover.length ? `${p.mail.leftover.join(', ')}은(는) 자동으로 바꿀 수 없는 그룹이라 아래 PowerShell 명령으로 바꿔 주세요.` : undefined}
          disabled={p.disabled}
          onBusy={p.onMailBusy}
        />
      ) : (
        p.scripts.map((s, i) => <ScriptBox key={i} title="메일 그룹 회원 바꾸기(PowerShell)" script={s} />)
      )}
      <div style={{ marginTop: 10, display: 'flex', gap: 8, flexWrap: 'wrap', alignItems: 'center' }}>
        {p.rowsDo > 1 && <DefaultButton text="한 명 먼저 해 보기" disabled={p.disabled || err || !p.canWrite} onClick={p.onOne} />}
        <PrimaryButton
          text={p.del ? `${p.rowsDo}개 계정 지우기` : `${p.rowsDo}명 바꾸기`}
          disabled={p.disabled || err || !p.rowsDo || p.needTrial || !p.canWrite}
          onClick={p.onAll}
          styles={p.del ? { root: { background: '#b3261e', borderColor: '#b3261e' } } : undefined}
        />
        {p.needTrial && p.rowsDo > 1 && (
          <span className={styles.muted} style={{ wordBreak: 'keep-all' }}>
            {p.trial && !p.trial.ok ? '먼저 해 본 계정에 실패가 있었습니다. 아래 결과를 확인하고 다시 한 명 먼저 해 보세요.' : '여러 명이면 한 명 먼저 해 보고 문제가 없을 때 모두 바꿀 수 있습니다.'}
          </span>
        )}
      </div>
    </div>
  );
}

export function ResultBox({ r, onShowPw }: { r: ICApplyResult; onShowPw?: () => void }): React.ReactElement {
  const fails = r.run.rows.reduce((a, row) => a.concat(row.steps.filter((s) => s.result === 'fail').map((s) => ({ name: row.name, label: s.label, error: s.error || '' }))), [] as { name: string; label: string; error: string }[]);
  const notes = r.run.rows.reduce((a, row) => a.concat(row.steps.filter((s) => s.result === 'ok' && s.error).map((s) => `${row.name}: ${s.error}`)), [] as string[]);
  return (
    <MessageBar messageBarType={r.failed ? MessageBarType.warning : MessageBarType.success} isMultiline styles={{ root: { marginTop: 10 }, text: { wordBreak: 'keep-all' } }}>
      <b>
        {r.simulated ? `시험으로 ${r.simulated}개를 기록했습니다(실제로 바꾸지 않음).` : `${r.ok}개를 했습니다.`}
        {r.failed ? ` ${r.failed}개는 하지 못했습니다.` : ''}
      </b>
      {r.saveFailed && <div>⚠ 결과 기록을 저장하지 못했습니다. 기록 탭의 되돌리기가 정확하지 않을 수 있으니 잠시 뒤 위 &lsquo;🔄 새로 고침&rsquo;을 눌러 확인해 주세요.</div>}
      {r.stoppedForRights && <div>권한 오류가 이어져 중간에 멈췄습니다. 로그인한 계정의 관리자 역할을 확인해 주세요.</div>}
      {fails.length > 0 && (
        <ul style={{ margin: '4px 0 0', paddingLeft: 18 }}>
          {fails.slice(0, 30).map((f, i) => (
            <li key={i}>
              {f.name} · {f.label}: <DetailText text={f.error} />
            </li>
          ))}
          {fails.length > 30 && <li>그 밖에 {fails.length - 30}개(기록 탭에서 모두 볼 수 있음)</li>}
        </ul>
      )}
      {notes.map((n, i) => (
        <div key={i}>
          ⚠ <DetailText text={n} />
        </div>
      ))}
      {r.passwords.length > 0 && onShowPw && (
        <div style={{ marginTop: 6 }}>
          <DefaultButton text="🔑 임시 비밀번호 다시 보기" onClick={onShowPw} />
          <span className={styles.muted}> 이 화면을 떠나면 다시 볼 수 없습니다.</span>
        </div>
      )}
      <div className={styles.muted} style={{ marginTop: 4 }}>
        Microsoft 365에 반영되기까지 몇 분 걸릴 수 있습니다. 결과와 되돌리기는 기록 탭에 있습니다.
      </div>
    </MessageBar>
  );
}
