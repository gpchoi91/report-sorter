/**
 * 관리 › 실행기 자동 작업(1.91.0): 반 메일 그룹(배포 목록) 회원을 앱 단추로 바꾸게 해 주는 Azure 실행기 설정·상태·실행 권한·실행 기록.
 * 설정은 구독 소유자 + 전역 관리자가 한 번(단추 하나로 단계를 차례로), 그 뒤로는 관리자·간편 관리센터 담당자가 앱에서 단추로 실행.
 */
import * as React from 'react';
import { Checkbox, DefaultButton, Dropdown, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IAppConfig, IAppData, effectiveAdmins, m365Managers } from '../services/config';
import { Graph, friendlyError } from '../services/graph';
import { audit } from '../services/audit';
import { isTestEnv } from '../services/env';
import { secureCenterFolder } from '../services/centerFolder';
import {
  ARM,
  ARM_SCOPES,
  DEFAULT_GROUP_PATTERN,
  EXO_MODULE_VERSION,
  IMailOp,
  IMailRunRec,
  IOperator,
  IRunnerConfig,
  ISubscription,
  RUNBOOK_VERSION,
  RUNNER_DEFAULTS,
  RUNNER_FILE,
  RUNNER_LOG_FILE,
  RUNNER_SETUP_SCOPES,
  SETUP_STEPS,
  armBase,
  armError,
  configProblems,
  ensureAccount,
  ensureExoPermission,
  ensureExoRole,
  ensureModule,
  ensurePatternVariable,
  ensureAllowVariable,
  cleanAllow,
  readAllowVariable,
  isRunnerGroup,
  patternMatches,
  ALLOW_MAX,
  ALLOW_RUNBOOK,
  ensureProvider,
  ensureResourceGroup,
  ensureRunbook,
  initialDomain,
  listOperators,
  listSubscriptions,
  moduleState,
  newJobId,
  patternProblem,
  publishedRunbookVersion,
  startJob,
  combineRecs,
  summarize,
  syncOperators,
  undoOps,
  waitJobs
} from '../services/exoRunner';
import { fileTamper, forgetRunnerConfig, loadRunLog, loadRunnerConfig, refreshRun, resetRunLog, runMailOps, runnerDeps, saveRunnerConfig } from '../services/exoRunnerStore';
import { MailOpsTable, summaryText } from './MailRun';
import { ConfirmRun, Upn } from './M365Parts';
import { SubTitle } from './AccountShared';
import { useLeaveGuard } from './useLeaveGuard';
import { DetailText } from './ViewBoundary';
import { hasKorean, splitDetail, withDetail } from '../services/errorDetail';
import { ExternalButton } from './ExternalLink';

type StepState = 'wait' | 'run' | 'ok' | 'fail';

const LOCATIONS = [
  { key: 'koreacentral', text: '한국 중부(koreacentral)' },
  { key: 'koreasouth', text: '한국 남부(koreasouth)' },
  { key: 'japaneast', text: '일본 동부(japaneast)' }
];

const stamp = (iso?: string): string => {
  if (!iso) return '';
  const d = new Date(iso);
  return `${d.getMonth() + 1}/${d.getDate()} ${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
};

export interface IMailRunnerState {
  cfg?: IRunnerConfig;
  setCfg: (c: IRunnerConfig | undefined) => void;
  loading: boolean;
  loadErr?: string;
  folderNote?: string;
  cfgTamper?: string;
  setCfgTamper: (s: string | undefined) => void;
  allowed: string[];
  reload: () => void;
}

/** 실행기(Azure Automation) 설정 읽기: 메일 그룹·자동 작업이 함께 쓰는 실행기 하나 */
export function useMailRunner(graph: Graph, data: IAppData, config: IAppConfig): IMailRunnerState {
  const [cfg, setCfg] = React.useState<IRunnerConfig | undefined>();
  const [loading, setLoading] = React.useState(true);
  const [loadErr, setLoadErr] = React.useState<string | undefined>();
  const [folderNote, setFolderNote] = React.useState<string | undefined>();
  const [cfgTamper, setCfgTamper] = React.useState<string | undefined>();
  const allowed = React.useMemo(() => allowedOf(config, data), [config, data.settings]);
  const allowedKey = allowed.join();
  // '관리자 기록' 폴더를 관리자·담당자만 편집하게(사이트 소유자만 맞출 수 있음, 못 맞추면 알림)
  React.useEffect(() => {
    if (isTestEnv() || !allowed.length) return undefined;
    let live = true;
    secureCenterFolder({ call: (m, pth, b) => graph.call(m, pth, b), sp: (u, m, pth, b) => graph.sp(u, m, pth, b) }, data.settingsLoc, allowed)
      .then((r) => live && setFolderNote(r.ok ? undefined : r.error))
      .catch(() => undefined);
    return () => {
      live = false;
    };
  }, [graph, data.settingsLoc, allowedKey]);
  const reload = React.useCallback(() => {
    setLoading(true);
    loadRunnerConfig(graph, data.settingsLoc, true)
      .then((c) => {
        setCfg(c);
        setLoadErr(undefined);
        if (c) {
          fileTamper(graph, data.settingsLoc, RUNNER_FILE, allowed, '메일 그룹 자동 실행기 설정')
            .then((why) => setCfgTamper(why ? `${why} 설정 값을 확인한 뒤 '실행기 다시 설정하기'로 다시 저장해 주세요.` : undefined))
            .catch(() => undefined);
        }
      })
      .catch((e) => setLoadErr(`설정을 읽지 못했습니다: ${friendlyError(e)}`))
      .finally(() => setLoading(false));
  }, [graph, data.settingsLoc, allowedKey]);
  React.useEffect(reload, [reload]);
  return { cfg, setCfg, loading, loadErr, folderNote, cfgTamper, setCfgTamper, allowed, reload };
}

/** 실행기 공통: 만들기·다시 설정하기·상태·실행 권한(관리 › 실행기 자동 작업 맨 위) */
export function RunnerCommon(p: { graph: Graph; data: IAppData; config: IAppConfig; st: IMailRunnerState }): React.ReactElement {
  const { graph, data, config, st } = p;
  const d = React.useMemo(() => runnerDeps(graph), [graph]);
  const [setupOpen, setSetupOpen] = React.useState(false);
  const { cfg } = st;
  return (
    <div>
      {!graph.canAskScopes && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          SharePoint 페이지의 예전 웹 파트 화면에서는 Azure 권한을 받을 수 없습니다. Teams 앱이나 앱 웹 주소로 열어 주세요.
        </MessageBar>
      )}
      {st.folderNote && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          설정·기록이 있는 &apos;관리자 기록&apos; 폴더를 관리자·담당자만 고칠 수 있게 맞추지 못했습니다. 사이트 소유자 계정으로 이 화면을 한 번 열거나, 아래 ⏰ 예약 자동 작업의 🔒 관리자 기록 폴더 권한 맞추기를 켜 주세요. ({st.folderNote})
        </MessageBar>
      )}
      {st.cfgTamper && (
        <MessageBar messageBarType={MessageBarType.severeWarning} isMultiline>
          {st.cfgTamper}
        </MessageBar>
      )}
      {st.loading && <Spinner size={SpinnerSize.small} label="실행기 설정을 읽는 중…" labelPosition="right" style={{ justifyContent: 'flex-start' }} />}
      {st.loadErr && <MessageBar messageBarType={MessageBarType.error}>{st.loadErr}</MessageBar>}
      {!st.loading && !st.loadErr && (
        <>
          {cfg && !setupOpen && <RunnerStatus d={d} cfg={cfg} onSetup={() => setSetupOpen(true)} graph={graph} data={data} onSaved={st.setCfg} />}
          {(!cfg || setupOpen) && (
            <SetupPanel
              graph={graph}
              data={data}
              config={config}
              cfg={cfg}
              onCancel={cfg ? () => setSetupOpen(false) : undefined}
              allowed={st.allowed}
              onDone={(c) => {
                st.setCfg(c);
                st.setCfgTamper(undefined);
                setSetupOpen(false);
              }}
            />
          )}
          {cfg && <Operators d={d} cfg={cfg} graph={graph} data={data} config={config} />}
        </>
      )}
    </div>
  );
}

/** 📬 메일 그룹 넣기·빼기: 허용 그룹·실행 기록(실행기 자동 작업의 한 기능) */
export function MailGroupPart(p: { graph: Graph; data: IAppData; st: IMailRunnerState }): React.ReactElement {
  const { graph, data, st } = p;
  const d = React.useMemo(() => runnerDeps(graph), [graph]);
  const { cfg } = st;
  return (
    <div>
      <p className={styles.muted} style={{ margin: '4px 0 8px', wordBreak: 'keep-all' }}>
        반 그룹(110@·201@ 같은 메일 그룹·배포 목록)은 Microsoft가 웹 앱에서 회원을 바꾸지 못하게 막아 두어, 실행기가 대신 넣고 뺍니다. 학생 계정 학년 전환·선생님 계정·🧰 간편 관리센터·🔄 학적변동 계정 화면의
        &apos;앱에서 바로 바꾸기&apos; 단추로 씁니다. 예약 없이 누를 때만 돌고, 반 그룹 주소 모양(기본: 110@처럼 숫자 3~4자리)과 아래에서 고른 그룹만 바꿉니다. 모든 실행은 &apos;00. 앱 설정/관리자 기록/메일 그룹 실행
        기록.json&apos;에 남고 아래 실행 기록에서 되돌릴 수 있습니다.
      </p>
      {!cfg && !st.loading && <div className={styles.muted}>위에서 실행기를 먼저 만들어 주세요.</div>}
      {cfg && <AllowGroups d={d} cfg={cfg} graph={graph} data={data} onSaved={st.setCfg} />}
      {cfg && <RunLog graph={graph} data={data} cfg={cfg} allowed={st.allowed} />}
    </div>
  );
}

const stepLabel = (k: string): string => (SETUP_STEPS.find((s) => s.key === k) || { label: k }).label;

/** 설정 중 오류 글: Microsoft 365 쪽 단계의 권한 오류는 '전역 관리자가 아님' */
function setupError(e: unknown, step: string): string {
  const st = (e as { status?: number }).status;
  const raw = String((e as Error).message || e);
  if ((st === 403 || /Authorization_RequestDenied|Insufficient privileges/i.test(raw)) && ['consent', 'exoPerm', 'exoRole'].indexOf(step) >= 0)
    return 'Microsoft 365 전역 관리자 계정이어야 합니다. 전역 관리자로 로그인해 다시 눌러 주세요.';
  if (st === 403 || /AuthorizationFailed/i.test(raw)) return '이 계정은 이 Azure 구독의 소유자가 아닙니다. Azure Portal › 구독 › 액세스 제어(IAM)에서 소유자인지 확인해 주세요.';
  const t = st !== undefined || /AADSTS|consent|popup|cancel/i.test(raw) ? armError(e) : raw;
  // 앱이 만든 한국어 안내는 그대로, 영어 원문만 온 경우는 한국어 첫 줄 + 접은 원문(R5U-12)
  if (/^Azure 오류/.test(t) || !hasKorean(t)) return withDetail('Azure·Microsoft 365 쪽에서 예상하지 못한 오류가 났습니다. 잠시 뒤 다시 눌러 주세요.', raw);
  return t;
}

/** 관리자·간편 관리센터 담당자 메일 */
function allowedOf(config: IAppConfig, data: IAppData): string[] {
  const seen: { [m: string]: boolean } = {};
  return effectiveAdmins(config, data.settings)
    .concat(m365Managers(data.settings))
    .map((x) => String(x.email || '').trim().toLowerCase())
    .filter((m) => {
      if (!m || seen[m]) return false;
      seen[m] = true;
      return true;
    });
}

// ---------------------------------------------------------------- 만들기

function SetupPanel(p: { graph: Graph; data: IAppData; config: IAppConfig; cfg?: IRunnerConfig; allowed: string[]; onCancel?: () => void; onDone: (c: IRunnerConfig) => void }): React.ReactElement {
  const { graph, data } = p;
  const d = React.useMemo(() => runnerDeps(graph), [graph]);
  const [subs, setSubs] = React.useState<ISubscription[] | undefined>();
  const [form, setForm] = React.useState<Partial<IRunnerConfig>>(
    p.cfg
      ? { ...p.cfg, groupPattern: p.cfg.groupPattern || DEFAULT_GROUP_PATTERN }
      : { resourceGroup: RUNNER_DEFAULTS.resourceGroup, account: RUNNER_DEFAULTS.account, location: RUNNER_DEFAULTS.location, groupPattern: DEFAULT_GROUP_PATTERN }
  );
  const [retarget, setRetarget] = React.useState(false);
  const [busy, setBusy] = React.useState<string | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  const [steps, setSteps] = React.useState<{ [k: string]: { s: StepState; note?: string } }>({});
  const lock = React.useRef(false);
  // 만드는 중 창을 닫으면 중간에 멈춤(다시 누르면 된 단계는 건너뛰고 이어서 함)
  useLeaveGuard(!!busy && busy !== 'subs');

  const loadSubs = async (): Promise<void> => {
    setErr(undefined);
    setBusy('subs');
    try {
      const [list, org] = await Promise.all([listSubscriptions(d), form.organization ? Promise.resolve(form.organization) : initialDomain(d).catch(() => '')]);
      setSubs(list);
      setForm((f) => ({
        ...f,
        organization: f.organization || org,
        ...(list.length === 1 || (!f.subscriptionId && list.length) ? { subscriptionId: f.subscriptionId || list[0].subscriptionId, subscriptionName: f.subscriptionName || list[0].displayName } : {})
      }));
      if (!list.length) setErr('이 계정으로 쓸 수 있는 Azure 구독이 없습니다. Azure Portal › 구독에서 내 역할이 소유자인지 확인해 주세요.');
    } catch (e) {
      setErr(armError(e));
    } finally {
      setBusy(undefined);
    }
  };

  const patErr = patternProblem(form.groupPattern);
  const problems = configProblems(form).concat(patErr ? [patErr] : []);
  /** 이미 설정한 실행기와 다른 곳(구독·리소스 그룹·계정)으로 바꾸는지 */
  const moved =
    !!p.cfg &&
    (p.cfg.subscriptionId !== form.subscriptionId ||
      p.cfg.resourceGroup.toLowerCase() !== String(form.resourceGroup || '').trim().toLowerCase() ||
      p.cfg.account.toLowerCase() !== String(form.account || '').trim().toLowerCase());

  const build = async (): Promise<void> => {
    if (lock.current || problems.length) return;
    lock.current = true;
    setRetarget(false);
    setErr(undefined);
    const c: IRunnerConfig = {
      v: 1,
      subscriptionId: String(form.subscriptionId),
      subscriptionName: form.subscriptionName,
      resourceGroup: String(form.resourceGroup).trim(),
      account: String(form.account).trim(),
      location: String(form.location),
      organization: String(form.organization).trim().toLowerCase(),
      groupPattern: String(form.groupPattern || DEFAULT_GROUP_PATTERN).trim(),
      allowGroups: []
    };
    const mark = (k: string, s: StepState, note?: string): void => setSteps((x) => ({ ...x, [k]: { s, note } }));
    SETUP_STEPS.forEach((s) => mark(s.key, 'wait'));
    let cur = '';
    try {
      cur = 'consent';
      mark(cur, 'run');
      // 필요한 동의를 처음에 한꺼번에 받는다(중간 단계에서 창이 뜨지 않게)
      setBusy("Azure 권한 창: '조직을 대신하여 동의'에 체크하고 수락해 주세요(담당자 선생님도 쓰게).");
      await graph.call('GET', `${ARM}/subscriptions?api-version=2022-12-01`, undefined, undefined, ARM_SCOPES);
      setBusy("Microsoft 365 권한 창: 체크하지 말고 '수락'만 눌러 주세요(이 계정에만 필요).");
      await graph.call('GET', '/organization?$select=id', undefined, undefined, RUNNER_SETUP_SCOPES);
      mark(cur, 'ok');
      cur = 'provider';
      mark(cur, 'run');
      setBusy(`${stepLabel('provider')} 중…`);
      await ensureProvider(d, c.subscriptionId);
      mark(cur, 'ok');
      cur = 'rg';
      mark(cur, 'run');
      setBusy(`${stepLabel('rg')} 중…`);
      await ensureResourceGroup(d, c);
      mark(cur, 'ok');
      cur = 'account';
      mark(cur, 'run');
      setBusy(`${stepLabel('account')} 중…`);
      c.principalId = await ensureAccount(d, c);
      mark(cur, 'ok');
      cur = 'module';
      mark(cur, 'run');
      setBusy(`${stepLabel('module')} 중…`);
      await ensureModule(d, c, (t) => {
        setBusy(t);
        mark('module', 'run', t);
      });
      mark(cur, 'ok', `버전 ${EXO_MODULE_VERSION}`);
      cur = 'variable';
      mark(cur, 'run');
      setBusy(`${stepLabel('variable')} 중…`);
      await ensurePatternVariable(d, c);
      // 허용 그룹은 설정 파일(담당자도 고칠 수 있음)이 아니라 실행기에 이미 저장된 값을 그대로 쓴다(새 실행기면 비움)
      c.allowGroups = await readAllowVariable(d, c);
      await ensureAllowVariable(d, c);
      mark(cur, 'ok', c.allowGroups && c.allowGroups.length ? `${c.groupPattern} + 허용 그룹 ${c.allowGroups.length}개` : c.groupPattern);
      cur = 'runbook';
      mark(cur, 'run');
      setBusy(`${stepLabel('runbook')} 중…`);
      await ensureRunbook(d, c);
      c.runbookVersion = RUNBOOK_VERSION;
      mark(cur, 'ok');
      cur = 'exoPerm';
      mark(cur, 'run');
      setBusy(`${stepLabel('exoPerm')} 중…`);
      const a = await ensureExoPermission(d, c.principalId);
      mark(cur, 'ok', a === 'had' ? '이미 있음' : '줌');
      cur = 'exoRole';
      mark(cur, 'run');
      setBusy(`${stepLabel('exoRole')} 중…`);
      const r = await ensureExoRole(d, c.principalId);
      mark(cur, 'ok', r === 'had' ? '이미 있음' : '줌');
      cur = 'save';
      mark(cur, 'run');
      setBusy(`${stepLabel('save')} 중…`);
      // '관리자 기록' 폴더를 관리자·담당자만 편집하게(못 맞춰도 저장: 비밀 값은 없음, 화면 위에 알림)
      await secureCenterFolder({ call: (m, pth, b) => graph.call(m, pth, b), sp: (u, m, pth, b) => graph.sp(u, m, pth, b) }, data.settingsLoc, p.allowed).catch(() => undefined);
      c.setupAt = new Date().toISOString();
      c.setupBy = data.me.displayName;
      forgetRunnerConfig();
      await saveRunnerConfig(graph, data.settingsLoc, c);
      mark(cur, 'ok');
      audit('admin', '메일 그룹 자동 실행기 설정');
      p.onDone(c);
    } catch (e) {
      const msg = splitDetail(setupError(e, cur));
      mark(cur, 'fail', msg.text);
      setErr(withDetail(`'${stepLabel(cur)}' 단계에서 멈췄습니다. ${msg.text} 다시 누르면 된 단계는 건너뛰고 이어서 합니다.`, msg.detail));
    } finally {
      // eslint-disable-next-line require-atomic-updates
      lock.current = false;
      setBusy(undefined);
    }
  };

  const running = !!busy && busy !== 'subs';
  return (
    <div className={styles.mcRun} style={{ marginTop: 8 }}>
      <SubTitle>{p.cfg ? '실행기 다시 설정·새로 고치기' : '실행기 만들기(처음 한 번)'}</SubTitle>
      <ol style={{ marginTop: 0, paddingLeft: 20, wordBreak: 'keep-all' }}>
        <li>Azure 구독 <b>소유자</b>이면서 Microsoft 365 <b>전역 관리자</b>인 계정으로 합니다(설정할 때만).</li>
        <li>
          실행기(v{RUNBOOK_VERSION})는 반 그룹·허용 그룹의 회원 넣기·빼기와 함께, 간편 관리센터에서 학교 도메인의 메일 그룹을 새로 만들고(관리용 주소 제외) 만든 지 7일 안의 빈 그룹만 지울 수 있습니다. 실행 권한을 받은 관리자·담당자 모두 쓸 수 있습니다.
        </li>
        <li>
          &apos;Azure 구독 불러오기&apos;를 누르고 구독을 고른 뒤 &apos;실행기 만들기&apos;를 누릅니다. 처음에 동의 창이 두세 번 뜹니다. <b>Azure</b> 권한 창에서는 &apos;조직을 대신하여 동의&apos;에 체크하고(담당자
          선생님도 쓰게), <b>Microsoft 365</b> 권한 창에서는 체크하지 말고 수락만 합니다. 다 만드는 데 10~20분 걸립니다.
        </li>
        <li>끝나면 &apos;시험 실행&apos;으로 연결을 확인하고, &apos;실행 권한 맞추기&apos;를 누릅니다. 시험 실행이 실패하면 Exchange 권한이 퍼질 때까지(길면 1시간) 기다렸다 다시 합니다.</li>
      </ol>
      <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', alignItems: 'flex-end' }}>
        <DefaultButton text={subs ? 'Azure 구독 다시 불러오기' : 'Azure 구독 불러오기'} disabled={!!busy || isTestEnv() || !graph.canAskScopes} onClick={() => loadSubs()} />
        {busy === 'subs' && <Spinner size={SpinnerSize.small} />}
        {subs && subs.length > 0 && (
          <Dropdown
            label="Azure 구독"
            selectedKey={form.subscriptionId}
            options={subs.map((s) => ({ key: s.subscriptionId, text: s.displayName || s.subscriptionId }))}
            onChange={(_, o) => o && setForm({ ...form, subscriptionId: String(o.key), subscriptionName: (subs.find((s) => s.subscriptionId === o.key) || { displayName: '' }).displayName })}
            disabled={running}
            styles={{ root: { minWidth: 260, maxWidth: '100%' } }}
          />
        )}
      </div>
      {(subs || p.cfg) && (
        <details style={{ marginTop: 6 }} open={problems.length > 0 || undefined}>
          <summary>자세한 설정(보통 그대로 두세요)</summary>
        <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', marginTop: 6 }}>
          <TextField label="리소스 그룹" value={form.resourceGroup || ''} onChange={(_, v) => setForm({ ...form, resourceGroup: v || '' })} disabled={running} styles={{ root: { width: 200, maxWidth: '100%' } }} />
          <TextField label="Automation 계정 이름" value={form.account || ''} onChange={(_, v) => setForm({ ...form, account: v || '' })} disabled={running} styles={{ root: { width: 200, maxWidth: '100%' } }} />
          <Dropdown label="지역" selectedKey={form.location} options={LOCATIONS} onChange={(_, o) => o && setForm({ ...form, location: String(o.key) })} disabled={running} styles={{ root: { width: 200, maxWidth: '100%' } }} />
          <TextField label="학교 테넌트 기본 도메인" value={form.organization || ''} onChange={(_, v) => setForm({ ...form, organization: v || '' })} disabled={running} styles={{ root: { width: 260, maxWidth: '100%' } }} />
          <TextField
            label="바꿀 수 있는 반 그룹 주소 모양"
            description="실행기는 이 모양의 메일 그룹만 바꿉니다(기본: 110@·201@처럼 숫자 3~4자리)."
            value={form.groupPattern || ''}
            onChange={(_, v) => setForm({ ...form, groupPattern: v || '' })}
            disabled={running}
            styles={{ root: { width: 260, maxWidth: '100%' } }}
          />
        </div>
        </details>
      )}
      {(subs || p.cfg) && problems.length > 0 && (
        <ul className={styles.badText} style={{ margin: '6px 0', paddingLeft: 18 }}>
          {problems.map((x) => (
            <li key={x}>{x}</li>
          ))}
        </ul>
      )}
      {Object.keys(steps).length > 0 && (
        <ul style={{ listStyle: 'none', paddingLeft: 0, margin: '8px 0' }}>
          {SETUP_STEPS.map((s) => {
            const x = steps[s.key];
            const icon = !x ? '○' : x.s === 'ok' ? '✔' : x.s === 'fail' ? '✖' : x.s === 'run' ? '⏳' : '○';
            return (
              <li key={s.key} style={{ wordBreak: 'keep-all' }} className={x && x.s === 'fail' ? styles.badText : undefined}>
                {icon} {s.label}
                {x && x.note ? <span className={styles.muted}> — {x.note}</span> : null}
              </li>
            );
          })}
        </ul>
      )}
      {running && <Spinner size={SpinnerSize.small} label={busy} labelPosition="right" style={{ justifyContent: 'flex-start', marginTop: 6 }} />}
      {err && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline styles={{ root: { marginTop: 6 } }}>
          <DetailText text={err} />
        </MessageBar>
      )}
      <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', marginTop: 8 }}>
        <PrimaryButton
          text={p.cfg ? '실행기 다시 설정하기' : '실행기 만들기'}
          disabled={!!busy || problems.length > 0 || isTestEnv() || !graph.canAskScopes}
          onClick={() => (moved ? setRetarget(true) : build().catch(() => undefined))}
        />
        {p.onCancel && <DefaultButton text="닫기" disabled={running} onClick={p.onCancel} />}
      </div>
      {retarget && p.cfg && (
        <ConfirmRun
          title="다른 실행기로 바꿀까요?"
          lines={[
            `지금 실행기(${p.cfg.subscriptionName || p.cfg.subscriptionId} · ${p.cfg.resourceGroup} · ${p.cfg.account})가 아닌 곳에 새로 만들고, 앱은 앞으로 새 실행기만 씁니다.`,
            '예전 실행기는 지우지 않습니다. 필요 없으면 Azure Portal에서 지워 주세요. 실행 권한은 새 실행기에 다시 맞춰야 합니다.'
          ]}
          okText="새로 만들기"
          onOk={() => build().catch(() => undefined)}
          onDismiss={() => setRetarget(false)}
        />
      )}
    </div>
  );
}

// ---------------------------------------------------------------- 허용 그룹(반 그룹 말고)

interface IMailGroupRow {
  id: string;
  displayName: string;
  mail: string;
  securityEnabled?: boolean;
}

/** 반 그룹 주소 모양이 아니어도 실행기가 바꿔도 되는 메일 그룹(선생님 부서·업무 그룹 등) 고르기. Automation 변수라 구독 소유자만 저장 */
function AllowGroups(p: { d: ReturnType<typeof runnerDeps>; cfg: IRunnerConfig; graph: Graph; data: IAppData; onSaved: (c: IRunnerConfig) => void }): React.ReactElement {
  const { d, cfg } = p;
  const cur = cleanAllow(cfg.allowGroups);
  const [open, setOpen] = React.useState(false);
  const [groups, setGroups] = React.useState<IMailGroupRow[] | undefined>();
  const [pick, setPick] = React.useState<{ [mail: string]: boolean }>({});
  const [q, setQ] = React.useState('');
  const [busy, setBusy] = React.useState<string | undefined>();
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const [askClose, setAskClose] = React.useState(false);
  useLeaveGuard(!!busy && busy !== 'load');

  const load = async (): Promise<void> => {
    setOpen(true);
    setMsg(undefined);
    setBusy('load');
    try {
      const rows: IMailGroupRow[] = [];
      let url: string | undefined = '/groups?$select=id,displayName,mail,mailEnabled,securityEnabled,groupTypes,membershipRule,onPremisesSyncEnabled&$top=999';
      for (let i = 0; url && i < 50; i++) {
        const r: { value?: (IMailGroupRow & { mailEnabled?: boolean; groupTypes?: string[]; membershipRule?: string; onPremisesSyncEnabled?: boolean })[]; '@odata.nextLink'?: string } = await p.graph.call('GET', url);
        (r.value || []).forEach((g) => {
          if (g.mail && isRunnerGroup(g) && !patternMatches(cfg, g.mail)) rows.push({ id: g.id, displayName: g.displayName || g.mail, mail: g.mail.toLowerCase(), securityEnabled: g.securityEnabled });
        });
        url = r['@odata.nextLink'];
      }
      rows.sort((a, b) => a.displayName.localeCompare(b.displayName, 'ko'));
      setGroups(rows);
      const m: { [mail: string]: boolean } = {};
      cur.forEach((x) => (m[x] = true));
      setPick(m);
    } catch (e) {
      setMsg({ ok: false, text: friendlyError(e) });
    }
    setBusy(undefined);
  };

  const pickedKeys = Object.keys(pick).filter((k) => pick[k]);
  const chosen = cleanAllow(pickedKeys);
  const tooMany = pickedKeys.length > ALLOW_MAX;
  const v4 = (cfg.runbookVersion || 0) >= ALLOW_RUNBOOK;
  /** 예전 실행기(v3)에 허용 그룹이 남아 있으면 바꾸지 않아도 저장(새 실행 프로그램 올리기) */
  const changed = chosen.join(';') !== cur.join(';') || (!v4 && cur.length > 0);
  /** 지금 목록에 없는(지워졌거나 주소가 바뀌었거나 반 그룹 모양이 된) 허용 주소 */
  const missing = groups ? cur.filter((m) => !groups.some((g) => g.mail === m)) : [];
  const close = (): void => {
    if (chosen.join(';') !== cur.join(';')) setAskClose(true);
    else setOpen(false);
  };

  const save = async (): Promise<void> => {
    if (tooMany) return;
    setMsg(undefined);
    const next: IRunnerConfig = { ...cfg, allowGroups: chosen };
    try {
      setBusy('실행기에 허용 그룹을 저장하는 중…');
      await ensureAllowVariable(d, next);
      if ((cfg.runbookVersion || 0) < RUNBOOK_VERSION) {
        setBusy('허용 그룹을 읽는 새 실행 프로그램을 올리는 중…(1~2분)');
        await ensureRunbook(d, next);
        next.runbookVersion = RUNBOOK_VERSION;
      }
      forgetRunnerConfig();
      await saveRunnerConfig(p.graph, p.data.settingsLoc, next);
      audit('admin', `메일 그룹 자동 실행기 허용 그룹 ${chosen.length}개`);
      p.onSaved(next);
      setOpen(false);
      setMsg({ ok: true, text: chosen.length ? `저장했습니다. 이제 이 ${chosen.length}개 그룹도 앱에서 바로 바꿀 수 있습니다.` : '허용 그룹을 모두 뺐습니다. 이제 반 그룹 모양의 메일 그룹만 바꿉니다.' });
    } catch (e) {
      const st = (e as { status?: number }).status;
      setMsg({ ok: false, text: st === 403 ? 'Azure 구독 소유자(또는 Automation 계정 기여자)만 저장할 수 있습니다. 구독 소유자 계정으로 다시 해 주세요.' : armError(e) });
    }
    setBusy(undefined);
  };

  const ql = q.trim().toLowerCase();
  const shown = (groups || []).filter((g) => !ql || g.displayName.toLowerCase().indexOf(ql) >= 0 || g.mail.indexOf(ql) >= 0);
  return (
    <div className={styles.mcRun} style={{ marginTop: 8 }}>
      <SubTitle>반 그룹 말고 바꿔도 되는 메일 그룹</SubTitle>
      <div className={styles.muted} style={{ wordBreak: 'keep-all' }}>
        실행기는 반 그룹 주소 모양({cfg.groupPattern || DEFAULT_GROUP_PATTERN})의 메일 그룹만 바꿉니다. 선생님 부서·업무 메일 그룹도 앱(선생님 계정·간편 관리센터·학생 계정 &apos;추가 그룹&apos;)에서 바로 바꾸려면 여기서 골라 두세요.
      </div>
      <div className={styles.mcWarn} style={{ margin: '4px 0' }}>
        ⚠ 고른 그룹은 관리자·담당자 누구나 회원을 넣고 뺄 수 있게 됩니다. 관리자 권한·중요한 파일에 쓰는 그룹은 고르지 마세요.
      </div>
      <details>
        <summary className={styles.muted}>자세히</summary>
        <ul className={styles.muted} style={{ margin: '4px 0', paddingLeft: 18, wordBreak: 'keep-all' }}>
          <li>고르지 않은 메일 그룹은 앱이 바꾸지 않고 Exchange 관리 센터·명령 파일로 안내합니다.</li>
          <li>앱이 바꿀 수 없는 그룹(동적 그룹·학교 서버에서 받아 오는 그룹)과 앱이 직접 바꾸는 Microsoft 365 그룹은 목록에 나오지 않습니다.</li>
          <li>저장은 Azure 구독 소유자만 할 수 있습니다.</li>
        </ul>
      </details>
      {cur.length > 0 ? (
        <ul style={{ margin: '6px 0', paddingLeft: 18 }}>
          {cur.map((m) => (
            <li key={m} style={{ wordBreak: 'keep-all' }}>
              <Upn v={m} />
            </li>
          ))}
        </ul>
      ) : (
        <div style={{ margin: '6px 0' }}>아직 고른 그룹이 없습니다.</div>
      )}
      {cur.length > 0 && !v4 && (
        <div className={styles.badText} style={{ wordBreak: 'keep-all' }}>
          실행기가 예전 버전이라 위 그룹은 아직 바꾸지 못합니다. 구독 소유자가 &apos;그룹 고르기&apos; › &apos;저장&apos;을 한 번 눌러 주세요.
        </div>
      )}
      {!open && (
        <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', alignItems: 'center' }}>
          <DefaultButton text="그룹 고르기" disabled={!!busy || isTestEnv() || !p.graph.canAskScopes} onClick={() => load().catch(() => undefined)} />
          {isTestEnv() && <span className={styles.muted}>테스트 주소에서는 고를 수 없습니다.</span>}
          {!isTestEnv() && !p.graph.canAskScopes && <span className={styles.muted}>Teams 앱이나 브라우저에서 앱을 열어 주세요.</span>}
        </div>
      )}
      {open && (
        <div style={{ marginTop: 6 }}>
          {busy === 'load' && <Spinner size={SpinnerSize.small} label="메일 그룹을 읽는 중…" labelPosition="right" style={{ justifyContent: 'flex-start' }} />}
          {groups && (
            <>
              <TextField ariaLabel="메일 그룹 이름·주소로 찾기" placeholder="이름·주소로 찾기" value={q} onChange={(_, v) => setQ(v || '')} styles={{ root: { maxWidth: 360 } }} />
              <div role="group" aria-label="바꿔도 되는 메일 그룹 고르기" style={{ maxHeight: 320, overflowY: 'auto', margin: '6px 0', border: '1px solid var(--rs-grid, #ddd)', borderRadius: 14, padding: 6 }}>
                {missing.map((m) => (
                  <div key={m} style={{ display: 'flex', gap: 6, alignItems: 'flex-start', padding: '3px 0', wordBreak: 'keep-all' }}>
                    <Checkbox checked={!!pick[m]} disabled={!!busy} onChange={(_, v) => setPick({ ...pick, [m]: !!v })} ariaLabel={`목록에 없는 그룹 ${m}`} />
                    <span className={styles.badText}>
                      <Upn v={m} /> — 목록에 없는 주소입니다. 체크를 풀어 빼 주세요.
                    </span>
                  </div>
                ))}
                {shown.length === 0 && <div className={styles.muted}>맞는 메일 그룹이 없습니다.</div>}
                {shown.map((g) => (
                  <div key={g.id} style={{ display: 'flex', gap: 6, alignItems: 'flex-start', padding: '3px 0', wordBreak: 'keep-all' }}>
                    <Checkbox checked={!!pick[g.mail]} disabled={!!busy} onChange={(_, v) => setPick({ ...pick, [g.mail]: !!v })} ariaLabel={`${g.displayName} ${g.mail}`} />
                    <span>
                      {g.displayName} <Upn v={g.mail} />
                      {g.securityEnabled ? <span className={styles.muted}> · 메일 사용 보안 그룹</span> : null}
                    </span>
                  </div>
                ))}
              </div>
              <div className={styles.muted}>
                {pickedKeys.length}개 고름
                {tooMany && <span className={styles.badText}> — 최대 {ALLOW_MAX}개까지만 됩니다.</span>}
                {groups && !changed && <span> · 바뀐 것이 없습니다.</span>}
              </div>
            </>
          )}
          <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', marginTop: 6 }}>
            {!groups && busy !== 'load' && <DefaultButton text="다시 시도" onClick={() => load().catch(() => undefined)} />}
            <PrimaryButton text="저장" disabled={!!busy || !groups || !changed || tooMany} onClick={() => save().catch(() => undefined)} />
            <DefaultButton text="닫기" disabled={!!busy && busy !== 'load'} onClick={close} />
          </div>
        </div>
      )}
      {askClose && (
        <ConfirmRun
          title="저장하지 않고 닫을까요?"
          lines={['고른 그룹을 저장하지 않았습니다. 닫으면 고른 것이 사라집니다.']}
          okText="닫기"
          onOk={() => {
            setAskClose(false);
            setOpen(false);
          }}
          onDismiss={() => setAskClose(false)}
        />
      )}
      {busy && busy !== 'load' && <Spinner size={SpinnerSize.small} label={busy} labelPosition="right" style={{ justifyContent: 'flex-start', marginTop: 6 }} />}
      {msg && (
        <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.error} isMultiline styles={{ root: { marginTop: 6 }, text: { wordBreak: 'keep-all' } }}>
          {msg.text}
        </MessageBar>
      )}
    </div>
  );
}

// ---------------------------------------------------------------- 상태·시험 실행

function RunnerStatus(p: { d: ReturnType<typeof runnerDeps>; cfg: IRunnerConfig; graph: Graph; data: IAppData; onSetup: () => void; onSaved: (c: IRunnerConfig) => void }): React.ReactElement {
  const { d, cfg } = p;
  const [busy, setBusy] = React.useState<string | undefined>();
  const [lines, setLines] = React.useState<{ ok: boolean; text: string }[] | undefined>();
  const [test, setTest] = React.useState<{ ok: boolean; text: string } | undefined>();
  const [ask, setAsk] = React.useState(false);
  useLeaveGuard(!!busy);

  /** 전역 관리자용: 실행기 관리 ID에 Exchange 권한만 다시 주기(구독 소유자와 전역 관리자가 다른 분일 때) */
  const grantExo = async (): Promise<void> => {
    if (!cfg.principalId) return;
    setTest(undefined);
    try {
      setBusy("Microsoft 365 권한 창이 뜨면 체크하지 말고 '수락'만 눌러 주세요.");
      await p.graph.call('GET', '/organization?$select=id', undefined, undefined, RUNNER_SETUP_SCOPES);
      setBusy(`${stepLabel('exoPerm')} 중…`);
      await ensureExoPermission(d, cfg.principalId);
      setBusy(`${stepLabel('exoRole')} 중…`);
      await ensureExoRole(d, cfg.principalId);
      audit('admin', '메일 그룹 자동 실행기 Exchange 권한 주기');
      setTest({ ok: true, text: "실행기에 Exchange 권한을 주었습니다. 퍼지는 데 길면 1시간 걸리니 그 뒤 '시험 실행'을 눌러 주세요." });
    } catch (e) {
      setTest({ ok: false, text: setupError(e, 'exoRole') });
    }
    setBusy(undefined);
  };

  const check = async (): Promise<void> => {
    setBusy('실행기 상태를 확인하는 중…');
    setLines(undefined);
    const out: { ok: boolean; text: string }[] = [];
    try {
      await d.call('GET', `${armBase(cfg)}?api-version=2023-11-01`, undefined, undefined, ['https://management.azure.com/user_impersonation']);
      out.push({ ok: true, text: 'Automation 계정 있음' });
      const m = await moduleState(d, cfg);
      out.push({
        ok: m.state === 'ready',
        text: m.state === 'ready' ? `Exchange 모듈 준비됨(${m.version || ''})` : m.state === 'importing' ? 'Exchange 모듈을 넣는 중(잠시 뒤 다시 확인)' : `Exchange 모듈 없음·실패${m.error ? `: ${m.error}` : ''} → 실행기 다시 설정하기`
      });
      const v = await publishedRunbookVersion(d, cfg);
      out.push({
        ok: v >= 3,
        text:
          v === RUNBOOK_VERSION
            ? `실행기 v${v} 게시됨`
            : v >= 3
              ? `실행기 v${v} 게시됨(반 그룹 넣기·빼기는 그대로 됨. 간편 관리센터에서 메일 그룹을 만들려면 '실행기 다시 설정하기'로 v${RUNBOOK_VERSION}을 올려 주세요)`
              : v
                ? `실행기 v${v}(새 버전 v${RUNBOOK_VERSION} 있음) → 실행기 다시 설정하기`
                : '실행기가 게시되지 않음 → 실행기 다시 설정하기'
      });
    } catch (e) {
      const st = (e as { status?: number }).status;
      out.push({ ok: false, text: st === 403 ? '모듈·실행기 상태는 구독 소유자만 볼 수 있습니다(실행 권한만 있으면 실행에는 문제 없음).' : armError(e) });
    }
    setLines(out);
    setBusy(undefined);
  };

  const tryRun = async (): Promise<void> => {
    setAsk(false);
    setTest(undefined);
    setBusy('시험 실행: Azure가 실행기를 준비하고 Exchange에 연결하는 중… (보통 1~2분)');
    try {
      const id = newJobId();
      await startJob(d, cfg, [], true, id);
      const w = await waitJobs(d, cfg, [id], { waitMs: 10 * 60 * 1000, onTick: (_, ms) => setBusy(`시험 실행 중… ${Math.floor(ms / 60000)}분 지남`) });
      const o = w.outs[0];
      if (!o) setTest({ ok: false, text: '10분 안에 끝나지 않았습니다. Azure Portal › Automation 계정 › 작업에서 확인하거나 잠시 뒤 다시 해 주세요.' });
      else if (o.ok) {
        setTest({ ok: true, text: 'Exchange에 연결했습니다. 이제 학생 계정·간편 관리센터·학적변동 계정 화면에서 \'앱에서 바로 바꾸기\'를 쓸 수 있습니다.' });
        // 시험하는 몇 분 사이 다른 분이 바꾼 설정(허용 그룹 등)을 옛 값으로 덮지 않게 최신 설정에 얹는다
        const fresh = await loadRunnerConfig(p.graph, p.data.settingsLoc, true).catch(() => undefined);
        const next = { ...(fresh || cfg), checkedAt: new Date().toISOString() };
        await saveRunnerConfig(p.graph, p.data.settingsLoc, next).catch(() => undefined);
        p.onSaved(next);
      } else
        setTest({
          ok: false,
          text: `${o.stage === 'connect' ? 'Exchange 연결 실패' : '실행기 오류'}: ${o.error || ''} — 방금 설정했다면 Exchange 권한이 퍼지는 데 길면 1시간 걸립니다. 한 시간쯤 뒤 다시 해 보고, 그래도 안 되면 '실행기 다시 설정하기'를 눌러 주세요.`
        });
    } catch (e) {
      setTest({ ok: false, text: armError(e) });
    }
    setBusy(undefined);
  };

  return (
    <div className={styles.mcRun} style={{ marginTop: 8 }}>
      <SubTitle>실행기</SubTitle>
      <div style={{ wordBreak: 'keep-all' }}>
        {cfg.checkedAt ? `✔ 준비됨 · 마지막 시험 실행 성공 ${stamp(cfg.checkedAt)}` : "만들었습니다. 아직 시험 실행 전입니다. '시험 실행'을 눌러 주세요."}
        {cfg.setupBy ? <span className={styles.muted}> · {cfg.setupBy}님이 {stamp(cfg.setupAt)}에 설정</span> : null}
      </div>
      <details>
        <summary className={styles.muted}>Azure 정보</summary>
        <div className={styles.muted} style={{ wordBreak: 'keep-all', fontSize: 12 }}>
          구독 {cfg.subscriptionName || cfg.subscriptionId} · 리소스 그룹 {cfg.resourceGroup} · Automation 계정 {cfg.account} ({cfg.location}) · 테넌트 {cfg.organization} · 반 그룹 주소 모양{' '}
          {cfg.groupPattern || DEFAULT_GROUP_PATTERN}
        </div>
      </details>
      <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', marginTop: 8 }}>
        <PrimaryButton text="시험 실행(연결 확인)" disabled={!!busy || isTestEnv() || !p.graph.canAskScopes} onClick={() => setAsk(true)} />
        <DefaultButton text="상태 확인" disabled={!!busy || !p.graph.canAskScopes} onClick={() => check()} />
      </div>
      <details style={{ marginTop: 6 }}>
        <summary className={styles.muted}>다시 설정·Exchange 권한·Azure Portal</summary>
        <div className={styles.muted} style={{ wordBreak: 'keep-all', margin: '4px 0' }}>
          구독 소유자와 전역 관리자가 다른 분이면, 소유자가 실행기를 만든 뒤 전역 관리자가 여기서 &apos;Exchange 권한 주기&apos;를 누릅니다.
        </div>
        <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
          <DefaultButton text="실행기 다시 설정하기" disabled={!!busy} onClick={p.onSetup} />
          <DefaultButton text="Exchange 권한 주기(전역 관리자)" disabled={!!busy || !cfg.principalId || isTestEnv() || !p.graph.canAskScopes} onClick={() => grantExo().catch(() => undefined)} />
          <ExternalButton
            text="Azure Portal에서 보기 ↗"
            href={`https://portal.azure.com/#@${cfg.organization}/resource/subscriptions/${cfg.subscriptionId}/resourceGroups/${cfg.resourceGroup}/providers/Microsoft.Automation/automationAccounts/${cfg.account}/overview`}
          />
        </div>
      </details>
      {busy && <Spinner size={SpinnerSize.small} label={busy} labelPosition="right" style={{ justifyContent: 'flex-start', marginTop: 6 }} />}
      {lines && (
        <ul style={{ listStyle: 'none', paddingLeft: 0, margin: '6px 0' }}>
          {lines.map((l, i) => (
            <li key={i} className={l.ok ? undefined : styles.badText} style={{ wordBreak: 'keep-all' }}>
              {l.ok ? '✔' : '✖'} {l.text}
            </li>
          ))}
        </ul>
      )}
      {test && (
        <MessageBar messageBarType={test.ok ? MessageBarType.success : MessageBarType.error} isMultiline styles={{ root: { marginTop: 6 } }}>
          <DetailText text={test.text} />
        </MessageBar>
      )}
      {ask && (
        <ConfirmRun
          title="시험 실행"
          lines={['아무 회원도 바꾸지 않고, 실행기가 Exchange에 연결되는지만 확인합니다.', '보통 1~2분 걸립니다.']}
          okText="시험 실행"
          onOk={() => tryRun().catch(() => undefined)}
          onDismiss={() => setAsk(false)}
        />
      )}
    </div>
  );
}

// ---------------------------------------------------------------- 실행 권한

const LOOKING = '실행 권한을 읽는 중…';

function Operators(p: { d: ReturnType<typeof runnerDeps>; cfg: IRunnerConfig; graph: Graph; data: IAppData; config: IAppConfig }): React.ReactElement {
  const { d, cfg, graph, data, config } = p;
  const people = React.useMemo(() => {
    const seen: { [m: string]: boolean } = {};
    return effectiveAdmins(config, data.settings)
      .map((x) => ({ ...x, role: '관리자' }))
      .concat(m365Managers(data.settings).map((x) => ({ ...x, role: '간편 관리센터 담당자' })))
      .filter((x) => {
        const m = (x.email || '').trim().toLowerCase();
        if (!m || seen[m]) return false;
        seen[m] = true;
        return true;
      });
  }, [config, data.settings]);
  const [ids, setIds] = React.useState<{ [mail: string]: string }>({});
  const [ops, setOps] = React.useState<IOperator[] | undefined>();
  const [busy, setBusy] = React.useState<string | undefined>();
  // 열 때 저절로 읽는 동안은 막지 않는다
  useLeaveGuard(!!busy && busy !== LOOKING);
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const [ask, setAsk] = React.useState(false);

  /** 메일 → 계정 id. 없는 계정(404)만 건너뛰고, 다른 오류는 멈춘다(권한을 잘못 빼지 않게) */
  const resolveIds = async (): Promise<{ [mail: string]: string }> => {
    const out: { [mail: string]: string } = {};
    for (const x of people) {
      const m = String(x.email).trim().toLowerCase();
      try {
        const u = await graph.call<{ id: string }>('GET', `/users/${encodeURIComponent(m)}?$select=id`);
        out[m] = u.id;
      } catch (e) {
        if ((e as { status?: number }).status !== 404) throw new Error(`${x.name}님 계정을 확인하지 못했습니다. ${friendlyError(e)}`);
      }
    }
    setIds(out);
    return out;
  };

  const look = async (): Promise<void> => {
    setBusy(LOOKING);
    setMsg(undefined);
    try {
      const [list] = await Promise.all([listOperators(d, cfg), resolveIds()]);
      setOps(list);
    } catch (e) {
      setMsg({ ok: false, text: armError(e) });
    }
    setBusy(undefined);
  };  React.useEffect(() => {
    if (graph.canAskScopes && !isTestEnv()) look().catch(() => undefined);
  }, [cfg.account]);


  const sync = async (): Promise<void> => {
    setAsk(false);
    setBusy('실행 권한을 맞추는 중…');
    setMsg(undefined);
    try {
      const map = await resolveIds();
      const want = people.map((x) => map[String(x.email).trim().toLowerCase()]).filter((x) => !!x);
      const missing = people.length - want.length;
      // 못 찾은 분이 있으면 빼기는 하지 않는다(그분이 이미 받은 권한일 수 있음)
      const r = await syncOperators(d, cfg, want, undefined, !missing);
      setOps(await listOperators(d, cfg));
      audit('admin', '메일 그룹 자동 실행 권한 맞추기', r.added.length + r.removed.length);
      setMsg({
        ok: !r.failed.length,
        text: `준 분 ${r.added.length}명 · 뺀 분 ${r.removed.length}명${r.failed.length ? ` · 실패 ${r.failed.length}명(구독 소유자 계정인지 확인)` : ''}${missing ? ` · 계정을 못 찾은 분 ${missing}명(이번에는 아무 권한도 빼지 않음)` : ''}. Azure 권한이 퍼지는 데 몇 분 걸릴 수 있습니다.`
      });
    } catch (e) {
      setMsg({ ok: false, text: armError(e) });
    }
    setBusy(undefined);
  };

  const has = (mail: string): string => {
    const id = ids[mail];
    if (!ops || !id) return '';
    const mine = ops.filter((o) => o.principalId === id);
    if (mine.some((o) => o.roleName === 'owner' || o.roleName === 'contributor')) return '✔ 있음(구독·리소스 그룹 소유자 등)';
    if (mine.some((o) => o.roleName === 'operator')) return '✔ 있음';
    return '✖ 없음';
  };

  return (
    <div className={styles.mcRun} style={{ marginTop: 8 }}>
      <SubTitle>실행 권한</SubTitle>
      <p className={styles.muted} style={{ marginTop: 0, wordBreak: 'keep-all' }}>
        관리자와 🧰 간편 관리센터 담당자에게 이 실행기 하나만 돌릴 수 있는 실행 권한(Azure 역할 이름: Automation Operator)을 줍니다. 담당자를 바꾼 뒤에는 &apos;실행 권한 맞추기&apos;를 다시 누르면, 빠진 분의 권한은 빼고 새로
        들어온 분께 줍니다. 구독 소유자는 따로 주지 않아도 됩니다.
      </p>
      <div className={styles.tableWrap}>
        <table className={styles.table}>
          <thead>
            <tr>
              <th>선생님</th>
              <th>역할</th>
              <th>실행 권한</th>
            </tr>
          </thead>
          <tbody>
            {people.map((x) => {
              const m = String(x.email).trim().toLowerCase();
              return (
                <tr key={m}>
                  <td style={{ wordBreak: 'keep-all' }}>
                    {x.name}
                    <div className={styles.muted} style={{ fontSize: 12 }}>
                      <Upn v={m} />
                    </div>
                  </td>
                  <td style={{ wordBreak: 'keep-all' }}>{x.role}</td>
                  <td style={{ wordBreak: 'keep-all' }}>{ops ? has(m) || '계정 못 찾음' : '아직 확인 안 함'}</td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
      <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', marginTop: 8 }}>
        <DefaultButton text="지금 권한 보기" disabled={!!busy || !graph.canAskScopes || isTestEnv()} onClick={() => look()} />
        <PrimaryButton text="실행 권한 맞추기" disabled={!!busy || !graph.canAskScopes || isTestEnv() || !people.length} onClick={() => setAsk(true)} />
      </div>
      {busy && <Spinner size={SpinnerSize.small} label={busy} labelPosition="right" style={{ justifyContent: 'flex-start', marginTop: 6 }} />}
      {msg && (
        <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.error} isMultiline styles={{ root: { marginTop: 6 } }}>
          {msg.text}
        </MessageBar>
      )}
      {ask && (
        <ConfirmRun
          title="실행 권한 맞추기"
          lines={[
            `위 ${people.length}명에게 이 실행기의 실행 권한(Automation Operator)을 줍니다.`,
            '이 실행기에 직접 준 실행 권한 가운데 위 목록에 없는 분의 권한은 뺍니다(구독 소유자 등 다른 역할은 그대로).'
          ]}
          okText="맞추기"
          onOk={() => sync().catch(() => undefined)}
          onDismiss={() => setAsk(false)}
        />
      )}
    </div>
  );
}

// ---------------------------------------------------------------- 실행 기록

function RunLog(p: { graph: Graph; data: IAppData; cfg: IRunnerConfig; allowed: string[] }): React.ReactElement {
  const { graph, data, cfg } = p;
  const [more, setMore] = React.useState(false);
  const [tamper, setTamper] = React.useState<string | undefined>();
  const [askReset, setAskReset] = React.useState(false);
  const [runs, setRuns] = React.useState<IMailRunRec[] | undefined>();
  const [busy, setBusy] = React.useState<string | undefined>();
  useLeaveGuard(!!busy);
  const [err, setErr] = React.useState<string | undefined>();
  const [open, setOpen] = React.useState<string | undefined>();
  const [undo, setUndo] = React.useState<IMailRunRec | undefined>();
  const lock = React.useRef(false);

  const load = React.useCallback(async (): Promise<void> => {
    setErr(undefined);
    try {
      const log = await loadRunLog(graph, data.settingsLoc);
      setRuns(log.runs);
      setTamper(await fileTamper(graph, data.settingsLoc, RUNNER_LOG_FILE, p.allowed, '메일 그룹 실행 기록').catch(() => undefined));
    } catch (e) {
      setErr(`실행 기록을 읽지 못했습니다: ${friendlyError(e)}`);
    }
  }, [graph, data.settingsLoc]);
  React.useEffect(() => {
    load().catch(() => undefined);
  }, [load]);

  const reset = async (): Promise<void> => {
    setAskReset(false);
    setBusy('기록을 새로 시작하는 중…');
    try {
      await resetRunLog(graph, data.settingsLoc);
      audit('admin', '메일 그룹 실행 기록 새로 시작');
      await load();
    } catch (e) {
      setErr(`기록을 새로 시작하지 못했습니다: ${friendlyError(e)}`);
    }
    setBusy(undefined);
  };

  const refresh = async (r: IMailRunRec, resume: boolean): Promise<void> => {
    if (lock.current) return;
    lock.current = true;
    setBusy('Azure에서 결과를 읽는 중…');
    setErr(undefined);
    try {
      const out = await refreshRun(graph, data.settingsLoc, cfg, r, { allowed: p.allowed, resume, onTick: (t) => setBusy(t) });
      if (out.warnings.length) setErr(out.warnings.join(' / '));
      if (out.resumable) setErr("시작한 작업은 끝났고, 아직 시작하지 않은 묶음이 남았습니다. '남은 것 이어서 하기'를 눌러 주세요.");
      await load();
    } catch (e) {
      setErr(armError(e));
    } finally {
      // eslint-disable-next-line require-atomic-updates
      lock.current = false;
      setBusy(undefined);
    }
  };

  /** 되돌릴 묶음: 처음 기록 + '실패한 것만 다시' 기록들 */
  const group = (r: IMailRunRec): IMailRunRec[] => [r].concat((runs || []).filter((x) => x.retryOf === r.id && !x.simulated && x.status !== 'running' && !x.undoneBy));
  const groupUndo = (r: IMailRunRec): IMailOp[] => {
    const c = combineRecs(group(r));
    return undoOps({ ops: c.ops, results: c.ops.map((_, i) => ({ i, r: c.changed[i] ? ('ok' as const) : ('already' as const) })) });
  };

  const doUndo = async (r: IMailRunRec): Promise<void> => {
    if (lock.current) return;
    lock.current = true;
    setUndo(undefined);
    setErr(undefined);
    setBusy('되돌리는 중…');
    try {
      await runMailOps(
        graph,
        data.settingsLoc,
        cfg,
        groupUndo(r),
        {
          by: data.me.displayName,
          email: (data.me.mail || data.me.userPrincipalName || '').toLowerCase(),
          source: `${r.source} 되돌리기`,
          title: `되돌리기: ${r.title}`.slice(0, 160),
          undoOf: group(r).map((x) => x.id)
        },
        { allowed: p.allowed, onTick: (t) => setBusy(t) }
      );
      audit('admin', '메일 그룹 자동 실행 되돌리기', r.ops.length, r.source);
      await load();
    } catch (e) {
      // Azure 오류(상태 번호 있음)는 Azure 안내로, 앱이 만든 한국어 문구는 그대로
      setErr((e as { status?: number }).status !== undefined ? armError(e) : friendlyError(e));
    } finally {
      // eslint-disable-next-line require-atomic-updates
      lock.current = false;
      setBusy(undefined);
    }
  };

  return (
    <div className={styles.mcRun} style={{ marginTop: 8 }}>
      <SubTitle right={<DefaultButton text="새로 읽기" disabled={!!busy} onClick={() => load().catch(() => undefined)} styles={{ root: { minWidth: 0, minHeight: 32 } }} />}>실행 기록</SubTitle>
      {!runs && !err && <Spinner size={SpinnerSize.small} label="기록을 읽는 중…" labelPosition="right" style={{ justifyContent: 'flex-start' }} />}
      {runs && !runs.length && <div className={styles.muted}>아직 실행한 기록이 없습니다.</div>}
      {busy && <Spinner size={SpinnerSize.small} label={busy} labelPosition="right" style={{ justifyContent: 'flex-start', margin: '6px 0' }} />}
      {err && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline styles={{ root: { margin: '6px 0' } }}>
          {err}
        </MessageBar>
      )}
      {tamper && (
        <MessageBar messageBarType={MessageBarType.severeWarning} isMultiline styles={{ root: { margin: '6px 0' } }}>
          {tamper.replace(' 관리 › 실행기 자동 작업에서 확인해 주세요.', '')} 아래 기록을 확인한 뒤 &apos;기록 새로 시작&apos;을 눌러 주세요(되돌리기는 기록을 믿을 수 있을 때만).
          <div style={{ marginTop: 6 }}>
            <DefaultButton text="기록 새로 시작" disabled={!!busy} onClick={() => setAskReset(true)} />
          </div>
        </MessageBar>
      )}
      {(runs || []).slice(0, more ? 60 : 10).map((r) => {
        const u = r.retryOf ? [] : groupUndo(r);
        const canUndo = !tamper && !r.simulated && r.status !== 'running' && !r.undoneBy && !r.undoOf && u.length > 0;
        const st = summarize(r);
        const head =
          r.status === 'running'
            ? '⏳ 실행 중 또는 결과 확인 전'
            : st.fail && !st.ok && !st.already && !st.dry
              ? '✖ 모두 실패'
              : st.fail
                ? '⚠ 일부 실패'
                : st.skipped
                  ? `⚠ 끝남(건너뜀 ${st.skipped})`
                  : r.status === 'failed'
                    ? '⚠ 오류'
                    : '✔ 끝남';
        const resumable = r.status === 'running' && !r.simulated && r.jobs.length < (r.chunks ? r.chunks.length : 1) && st.pending > 0;
        return (
          <div key={r.id} style={{ borderTop: '1px solid var(--rs-border)', padding: '6px 0' }}>
            <div className={styles.mcRunHead}>
              <b style={{ wordBreak: 'keep-all' }}>{r.title}</b>
              <span className={styles.muted} style={{ fontSize: 12 }}>
                {stamp(r.at)} · {r.by} · {r.source}
                {r.simulated ? ' · 시험' : ''}
              </span>
            </div>
            <div style={{ wordBreak: 'keep-all' }} className={r.status === 'failed' ? styles.badText : undefined}>
              {head} · {summaryText(r)}
              {r.retryOf ? ' · 실패한 것 다시(되돌리기는 처음 기록에서 함께)' : ''}
              {r.undoneBy ? ' · 되돌림' : ''}
            </div>
            {r.error && (
              <details>
                <summary className={styles.muted}>자세한 오류</summary>
                <div style={{ wordBreak: 'keep-all' }}>{r.error}</div>
              </details>
            )}
            <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', marginTop: 4 }}>
              <DefaultButton text={open === r.id ? '접기' : '자세히'} onClick={() => setOpen(open === r.id ? undefined : r.id)} styles={{ root: { minWidth: 0, minHeight: 32 } }} />
              {r.status === 'running' && !r.simulated && <DefaultButton text="결과 다시 읽기" disabled={!!busy} onClick={() => refresh(r, false)} styles={{ root: { minWidth: 0, minHeight: 32 } }} />}
              {resumable && <DefaultButton text="남은 것 이어서 하기" disabled={!!busy || !!tamper} onClick={() => refresh(r, true)} styles={{ root: { minWidth: 0, minHeight: 32 } }} />}
              {canUndo && <DefaultButton text={`되돌리기 (${u.length}건)`} disabled={!!busy || isTestEnv()} onClick={() => setUndo(r)} styles={{ root: { minWidth: 0, minHeight: 32 } }} />}
            </div>
            {open === r.id && <MailOpsTable ops={r.ops} results={r.results} max={50} />}
          </div>
        );
      })}
      {runs && runs.length > 10 && <DefaultButton text={more ? '최근 10개만' : `더 보기 (${runs.length}개)`} onClick={() => setMore(!more)} styles={{ root: { marginTop: 6 } }} />}
      {askReset && (
        <ConfirmRun
          title="기록 새로 시작"
          lines={['메일 그룹 실행 기록을 모두 비우고 새로 시작합니다. 지금 기록으로는 되돌리기를 할 수 없게 됩니다.', '메일 그룹 회원은 바뀌지 않습니다.']}
          okText="새로 시작"
          danger
          onOk={() => reset().catch(() => undefined)}
          onDismiss={() => setAskReset(false)}
        />
      )}
      {undo && (
        <ConfirmRun
          title="메일 그룹 바꾼 것 되돌리기"
          lines={[`'${undo.title}'${group(undo).length > 1 ? `(다시 한 ${group(undo).length - 1}번 포함)` : ''}에서 실제로 바뀐 ${groupUndo(undo).length}건을 반대로 되돌립니다(뺀 회원은 다시 넣고, 넣은 회원은 빼고, 앱에서 만든 메일 그룹은 지웁니다).`, '그 뒤에 다른 곳에서 바꾼 회원이면 그 변경도 함께 되돌려질 수 있습니다.']}
          okText="되돌리기"
          danger
          onOk={() => doUndo(undo).catch(() => undefined)}
          onDismiss={() => setUndo(undefined)}
        />
      )}
    </div>
  );
}

