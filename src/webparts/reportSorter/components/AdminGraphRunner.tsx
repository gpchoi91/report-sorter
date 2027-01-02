import * as React from 'react';
import { Checkbox, DefaultButton, Dropdown, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, Toggle } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { FILE_LABEL, IAppConfig, STUDENT_FILE_NAME, IAppData, IAppSettings, configSheet, effectiveAdmins, fileLink, m365Managers, missingSheetText, peekSettings, resolveConfiguredFile, roleStatus, rolesTrusted, saveSettingsAs, sheetOf } from '../services/config';
import { Graph, friendlyError } from '../services/graph';
import { audit } from '../services/audit';
import { isTestEnv } from '../services/env';
import { mergeChanged, readJson, writeJson } from '../services/store';
import { centerFolder } from '../services/centerFolder';
import { ARM, ARM_SCOPES, IRunnerConfig, armError } from '../services/exoRunner';
import { runnerDeps } from '../services/exoRunnerStore';
import { MailGroupPart, RunnerCommon, useMailRunner } from './AdminMailRunner';
import { listOperators } from '../services/exoRunner';
import {
  DAY_NAMES,
  DUTY_RUNBOOK_VERSION,
  IDutyFileRef,
  IRosterFileRef,
  ISchedState,
  ROSTER_RUNBOOK_VERSION,
  ROSTER_OFF_KEEP_BUTTON,
  ROSTER_OFF_NOTE,
  rosterOffNoteShown,
  ROSTER_OLD_TEXT,
  rosterRunBlock,
  runnerSaveBlock,
  RUNNER_MARK_FAIL_LINE,
  RUNNER_SAVE_BLOCKED_LINE,
  ROSTER_WAIT_TEXT,
  rosterPastLines,
  IRunnerMark,
  ITaskConfig,
  ITaskOut,
  RUNNER_MARK_FILE,
  TASK_FILE,
  TASK_META,
  TASK_SETUP_SCOPES,
  TaskKey,
  cleanRunnerMark,
  cleanTaskConfig,
  dutyErrorText,
  graphRunbookVersion,
  oldRunnerText,
  personWho,
  dutyLinkSig,
  ensureGraphRunbook,
  ensureSiteGrant,
  ensureTaskPermissions,
  readSchedules,
  resultFile,
  rosterSig,
  runnerDowngrade,
  runnerMarkOf,
  schedText,
  scheduleSig,
  startTaskJob,
  syncSchedules,
  taskConfigProblems,
  taskErrorText,
  waitTaskJob,
  withFileStudentPattern,
  writeTaskVariable
} from '../services/graphRunner';
import { GRAPH_RUNBOOK_VERSION } from '../services/graphRunbook';
import { repairDeep } from '../services/textRepair';
import { ROLES } from '../services/classPassword';
import { readAuWant, syncAuWant } from '../services/auWant';
import { wantFromData } from './AdminPasswordAu';
import { AdminGraduates } from './AdminGraduates';
import { SubTitle } from './AccountShared';
import { useLeaveGuard } from './useLeaveGuard';
import { useConfirm } from './Confirm';
import { shortStamp } from '../services/dates';
import { DUTY_KINDS } from '../services/duty';

/** 연결 확인 결과에 적힌 실행기 원문(영어)을 접은 '자세히'에 둘 때 쓰는 구분(R3U-21) */
const CHECK_DETAIL = '\n§자세히§';

interface IProps {
  graph: Graph;
  data: IAppData;
  config: IAppConfig;
  onSettings: (s: IAppSettings) => void;
}

const lower = (s?: unknown): string => String(s || '').trim().toLowerCase();
const mails = (xs: { email?: string }[]): string[] => Array.from(new Set(xs.map((x) => lower(x.email)).filter((m) => m.indexOf('@') > 0))).sort();
const stamp = (iso?: string): string => (iso ? shortStamp(new Date(iso)) : '');
const TIMES = Array.from({ length: 48 }, (_, i) => `${String(Math.floor(i / 2)).padStart(2, '0')}:${i % 2 ? '30' : '00'}`);
const JOB_WAIT_MS = 12 * 60 * 1000;
const num = (x: unknown): number => (typeof x === 'number' && isFinite(x) ? x : 0);
const sigOf = (t: ITaskConfig): unknown => TASK_META.map((m) => [m.key, t.features[m.key].on, t.features[m.key].days.join(''), t.features[m.key].time]);

/** 화면에 보일 마지막 결과(실행기가 '관리자 기록/실행기 결과 - …json'에 남긴 것) */
interface IResult extends ITaskOut {
  at?: string;
  scheduled?: boolean;
}

/** 담임 권한 목표 파일을 쓸 수 있는 분(관리자·담당자, 실행기가 믿는 분과 같음) */
const auEditors = (config: IAppConfig, data: IAppData): string[] => mails(effectiveAdmins(config, data.settings).concat(m365Managers(data.settings)));

/** 관리자가 관리 화면을 열 때: 담임 권한 맞추기가 켜져 있으면 명단으로 목표 파일을 맞춰 둔다 */
export function useAuWantAutoSync(graph: Graph, data: IAppData, config: IAppConfig): void {
  const key = `${data.students.length}|${data.homerooms.length}|${data.rosterError || ''}`;
  React.useEffect(() => {
    if (isTestEnv() || data.rosterError || !data.students.length) return;
    let live = true;
    readJson<ITaskConfig>(graph, data.settingsLoc, TASK_FILE)
      .then((t) => {
        if (!live || !t || !cleanTaskConfig(t).features.au.on) return undefined;
        return syncAuWant(graph, data.settingsLoc, data, wantFromData(data).want, undefined, { allowed: auEditors(config, data) });
      })
      .catch(() => undefined);
    return () => {
      live = false;
    };
  }, [graph, data.settingsLoc, key]);
}

/**
 * 관리 › 실행기 자동 작업: 메일 그룹 실행기(같은 Azure Automation 계정)에 자동 작업 runbook을 더 두고
 * 기능마다 켜기/끄기·요일·시각을 정한다. 켜기/끄기·요일·시각 저장은 Azure 구독 소유자만(실행기가 그 값을 믿음).
 */
/** 학생 명단 맞추기 새 실행 프로그램에서 달라진 점(막대 글) */
export const ROSTER_NEW_VERSION_CHANGES =
  "'MS 계정' 머리글, 실행 기록 이름 깨짐 고침, 앱 설정을 못 읽거나 새 학년도 명단으로 바꾸기 전이면 맞추지 않음, 앱에서 명단을 바꾼 기록이 없으면 MS 계정 앞자리·수강 시트 학년도로 명단 학년도를 알아봄, 학생 시트 비고의 정식 이름도 앱처럼 같은 학생 이름으로 봄";

export function AdminGraphRunner(props: IProps): React.ReactElement {
  const { graph, data, config } = props;
  const [askDuty, askDutyEl] = useConfirm();
  const d = React.useMemo(() => runnerDeps(graph), [graph]);
  // 실행기(Azure Automation) 하나를 메일 그룹·자동 작업이 함께 씀
  const mr = useMailRunner(graph, data, config);
  const rc: IRunnerConfig | undefined = mr.cfg;
  const [saved, setSaved] = React.useState<ITaskConfig | undefined>();
  // 이 앱이 마지막으로 준비·저장한 기록과 Azure에 올라가 있는 실행 프로그램 버전: 예전 페이지가 내렸는지 알아봄(R8F-2)
  const [mark, setMark] = React.useState<IRunnerMark | undefined>();
  const [published, setPublished] = React.useState<number | undefined>();
  const [draft, setDraft] = React.useState<ITaskConfig | undefined>();
  const [scheds, setScheds] = React.useState<{ [k: string]: ISchedState } | undefined>();
  const [results, setResults] = React.useState<{ [k: string]: IResult | undefined }>({});
  const [loading, setLoading] = React.useState(true);
  const [loadErr, setLoadErr] = React.useState<string | undefined>();
  const [busy, setBusy] = React.useState<string | undefined>();
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const [runs, setRuns] = React.useState<{ [k: string]: string | undefined }>({});
  const [schedErr, setSchedErr] = React.useState(false);
  const [schedNonce, setSchedNonce] = React.useState(0);
  const latestRef = React.useRef<IAppSettings | undefined>();
  React.useEffect(() => {
    latestRef.current = undefined;
  }, [data.settings]);
  const lock = React.useRef(false);

  const admins = React.useMemo(() => mails(effectiveAdmins(config, data.settings)), [config, data.settings]);
  const managers = React.useMemo(() => mails(m365Managers(data.settings)), [data.settings]);
  const me = lower(data.me.mail || data.me.userPrincipalName);
  const iAmAdmin = admins.indexOf(me) >= 0;

  const loadResults = React.useCallback(async (): Promise<void> => {
    const out: { [k: string]: IResult | undefined } = {};
    await Promise.all(
      TASK_META.filter((m) => m.scheduled).map((m) =>
        readJson<IResult>(graph, data.settingsLoc, resultFile(m.key))
          // 예전 실행기가 깨뜨려 저장한 한글(이름)을 되돌려 보인다(v14부터는 새로 깨지지 않음)
          .then((r) => (out[m.key] = r ? repairDeep(r) : r))
          .catch(() => undefined)
      )
    );
    setResults(out);
  }, [graph, data.settingsLoc]);

  const reload = React.useCallback(() => {
    setLoading(true);
    setLoadErr(undefined);
    readJson<IRunnerMark>(graph, data.settingsLoc, RUNNER_MARK_FILE)
      .then((m) => setMark(cleanRunnerMark(m)))
      .catch(() => undefined);
    readJson<ITaskConfig>(graph, data.settingsLoc, TASK_FILE)
      .then((t) => {
        const tc = t ? cleanTaskConfig(t) : undefined;
        setSaved(tc);
        setDraft(tc || cleanTaskConfig({}));
        return loadResults();
      })
      .catch((e) => setLoadErr(`설정을 읽지 못했습니다: ${friendlyError(e)}`))
      .finally(() => setLoading(false));
  }, [graph, data.settingsLoc, loadResults]);
  React.useEffect(reload, [reload]);
  const hasSaved = !!saved;
  React.useEffect(() => {
    if (!rc || !hasSaved) return undefined;
    let live = true;
    readSchedules(d, rc)
      .then((x) => {
        if (!live) return;
        setScheds(x);
        setSchedErr(false);
      })
      .catch(() => {
        if (!live) return;
        setScheds(undefined);
        setSchedErr(true);
      });
    // 올라가 있는 실행 프로그램 버전(읽지 못하면 모름: 구독을 읽을 수 없는 계정)
    graphRunbookVersion(d, rc)
      .then((v) => live && setPublished(v))
      .catch(() => live && setPublished(undefined));
    return () => {
      live = false;
    };
  }, [d, rc, hasSaved, schedNonce]);

  const ownerError = (e: unknown): string => {
    const st = (e as { status?: number }).status;
    if (st === 403 || /AuthorizationFailed/i.test(String((e as Error).message || '')))
      return '이 계정은 실행기 설정을 바꿀 수 없습니다. 켜기/끄기·요일·시각은 Azure 구독 소유자 계정으로 저장해 주세요(실행기가 그 값만 믿습니다).';
    return st !== undefined ? armError(e) : friendlyError(e);
  };

  /** Azure에서 실행기에 권한이 있는 분(소유자·기여자 등) 계정: 대신 실행으로 이분들 비밀번호를 바꾸면 실행기를 손에 넣을 수 있어 보호 */
  const azurePeople = async (): Promise<string[]> => {
    if (!rc) return [];
    const ops = await listOperators(d, rc);
    const out: string[] = [];
    for (const o of ops) {
      const t = String(o.principalType || '').toLowerCase();
      if (t === 'user') {
        const u = await graph.call<{ userPrincipalName?: string; mail?: string }>('GET', `/users/${o.principalId}?$select=userPrincipalName,mail`).catch(() => undefined);
        if (u) [u.userPrincipalName, u.mail].forEach((m) => m && out.push(lower(m)));
      } else if (t === 'group') {
        const g = await graph.call<{ value?: { userPrincipalName?: string; mail?: string }[] }>(
          'GET',
          `/groups/${o.principalId}/transitiveMembers/microsoft.graph.user?$select=userPrincipalName,mail&$top=999`
        );
        (g.value || []).forEach((u) => [u.userPrincipalName, u.mail].forEach((m) => m && out.push(lower(m))));
      }
    }
    return Array.from(new Set(out)).sort();
  };

  /** ⑦ 학생 명단·학적변동 엑셀 파일 id(켜져 있으면 못 찾을 때 저장하지 않음) */
  /** failed: strict가 아닐 때 파일을 열지 못함(잠깐의 실패일 수 있어 '바뀜'으로 보지 않는다) */
  const rosterRefs = async (latest: IAppSettings, strict: boolean): Promise<{ roster?: IRosterFileRef; enroll?: IRosterFileRef; failed?: boolean }> => {
    const out: { roster?: IRosterFileRef; enroll?: IRosterFileRef; failed?: boolean } = {};
    const siteOf = async (driveId: string): Promise<string> => {
      const dr = await graph.call<{ sharePointIds?: { siteId?: string } }>('GET', `/drives/${driveId}?$select=sharePointIds`);
      return lower(dr.sharePointIds && dr.sharePointIds.siteId);
    };
    const fail = (what: string, e: unknown): void => {
      if (strict) throw new Error(`학생 명단 맞추기: ${what}을(를) 열지 못해 저장하지 않았습니다. ${friendlyError(e)}`);
      out.failed = true;
    };
    let home = '';
    try {
      home = await siteOf(data.settingsLoc.driveId);
    } catch {
      home = '';
    }
    const sameSite = async (what: string, driveId: string): Promise<boolean> => {
      if (!home) return true;
      const s = await siteOf(driveId).catch(() => '');
      if (s && s !== home) {
        if (strict) throw new Error(`학생 명단 맞추기: ${what}이(가) 앱 설정 사이트 밖에 있어 실행기가 고칠 수 없습니다. 앱 설정 사이트 안의 파일로 정해 주세요(관리 › 파일·연결).`);
        return false;
      }
      return true;
    };
    const rLink = (fileLink(config, latest, 'roster') || '').trim();
    try {
      // 앱 읽기와 같은 규칙으로 찾는다(설정에 링크가 있으면 링크, 없으면 기본 경로)
      const loc = await resolveConfiguredFile(graph, config, { rosterDriveId: data.rosterDriveId, settings: latest }, 'roster');
      const driveId = loc.driveId;
      const itemId = loc.id;
      if (await sameSite(FILE_LABEL.roster, driveId)) {
        // 실행기는 시트 이름을 그대로 쓰므로 파일에 있는 그대로의 이름(공백 포함)을 찾아 둔다
        const ws = await graph.call<{ value?: { name: string }[] }>('GET', `/drives/${driveId}/items/${itemId}/workbook/worksheets?$select=name`);
        const names = (ws.value || []).map((w) => w.name);
        const sheet = sheetOf(config, 'student', names);
        if (!sheet) throw new Error(missingSheetText('roster', configSheet(config, 'student'), names));
        out.roster = { link: rLink, driveId, itemId, sheet };
      }
    } catch (e) {
      if (/앱 설정 사이트 밖/.test(String((e as Error).message))) throw e;
      fail(FILE_LABEL.roster, e);
    }
    const eLink = (fileLink(config, latest, 'enroll') || '').trim();
    try {
      if (!eLink) {
        // 링크가 없는 것은 잠깐의 실패가 아니라 정해진 상태(견줄 때는 '없음'으로 본다)
        if (strict) throw new Error('학적변동 엑셀 링크가 없습니다.');
        return out;
      }
      const f = await graph.resolveShare(eLink);
      if (await sameSite('학적변동 엑셀', f.driveId)) out.enroll = { link: eLink, driveId: f.driveId, itemId: f.id };
    } catch (e) {
      if (/앱 설정 사이트 밖/.test(String((e as Error).message))) throw e;
      fail('학적변동 엑셀', e);
    }
    return out;
  };

  /** 저장할 값(폴더·관리자·학사력 주소·보호 계정은 지금 값으로) */
  /** runbookVersion: 실제로 올린(권한까지 준) 실행 프로그램 버전. 저장만 할 때는 예전 값을 그대로 */
  const build = async (drafted: ITaskConfig, runbookVersion: number | undefined): Promise<ITaskConfig> => {
    // studentPattern은 파일에서 고치므로 누를 때마다 파일 값을 다시 읽는다(고친 뒤 '새로 고치기' 없이 다시 눌러도 되게, R17U-3)
    const base = await withFileStudentPattern(drafted, () => readJson<ITaskConfig>(graph, data.settingsLoc, TASK_FILE));
    let protect: string[];
    try {
      protect = await azurePeople();
    } catch (e) {
      throw new Error(`Azure에서 실행기 권한이 있는 분을 읽지 못해 저장하지 않았습니다(이분들 계정을 보호해야 함). ${ownerError(e)}`);
    }
    const folder = await centerFolder({ call: (m, p, b) => graph.call(m, p, b), sp: (u, m, p, b) => graph.sp(u, m, p, b) }, data.settingsLoc);
    // 화면에 들고 있는 값이 아니라 설정 폴더의 최신 값(다른 탭에서 방금 저장한 학사력 주소 등)
    const peek = await peekSettings(graph, data.settingsLoc).catch(() => undefined);
    const latest = peek || data.settings;
    latestRef.current = peek;
    const cal = latest.schoolCal;
    const url = cal && cal.url ? cal.url.trim() : undefined;
    const sync = latest.academicSync;
    // 공유 링크로 정한 당번표는 실행기가 링크를 못 열 수도 있어 저장 때 파일 id를 찾아 둔다(링크가 바뀌면 다시 저장)
    const dutyLinks = (latest.files && latest.files.duty) || {};
    const dutyFiles: { [kind: string]: IDutyFileRef } = {};
    for (const k of DUTY_KINDS) {
      const link = (dutyLinks[k.key] || '').trim();
      if (!link) continue;
      try {
        const f = await graph.resolveShare(link);
        dutyFiles[k.key] = { link, driveId: f.driveId, itemId: f.id };
      } catch (e) {
        if (base.features.duty && base.features.duty.on)
          throw new Error(`관리 › 파일·연결의 ${k.short} 당번표 링크를 열지 못해 저장하지 않았습니다. ${friendlyError(e)}`);
      }
    }
    // ⑦ 학생 명단·학적변동 엑셀도 저장 때 파일 id를 찾아 둔다(실행기는 이 값만 믿음). 앱 설정 사이트 밖이면 실행기가 못 씀
    const rosterOn = !!(base.features.roster && base.features.roster.on);
    const files = await rosterRefs(latest, rosterOn);
    return cleanTaskConfig({
      ...base,
      dutyFiles,
      rosterFile: files.roster,
      enrollFile: files.enroll,
      admins,
      managers,
      // 실행기가 권한 명단 판 사슬을 시작할 기본 관리자: 배포된 구성 값(R2C-12)
      defAdmin: (config.feedbackEmail || '').trim().toLowerCase(),
      protect,
      icsUrl: url,
      calMailbox: sync && sync.mailbox ? sync.mailbox.trim().toLowerCase() : undefined,
      calId: sync && sync.calendarId ? sync.calendarId : undefined,
      driveId: data.settingsLoc.driveId,
      adminFolderId: folder.id,
      settingsFolderId: data.settingsLoc.folderId || '',
      runbookVersion,
      savedAt: new Date().toISOString(),
      savedBy: data.me.displayName
    });
  };

  /**
   * 이 앱이 준비·저장했다는 기록(예전 페이지가 다시 준비·저장했는지 알아보는 데만 씀, R8F-2). 못 적어도 저장은 된 것.
   * 못 적었으면 결과 글 끝에 붙일 안내를 돌려준다(R9F-12: 다음에 열 때 빨간 막대가 잘못 뜰 수 있음)
   */
  const saveMark = async (tc: ITaskConfig): Promise<string> => {
    const m = runnerMarkOf(tc, mark);
    if (!m) return '';
    const ok = await writeJson(graph, data.settingsLoc, RUNNER_MARK_FILE, m).then(
      () => true,
      () => false
    );
    setMark(m);
    setPublished(undefined);
    setSchedNonce((n) => n + 1);
    return ok ? '' : ` ${RUNNER_MARK_FAIL_LINE}`;
  };

  /** 학생 명단 맞추기를 일부러 끈 채로 쓴다고 학교 설정에 적기(꺼짐 안내 닫기, 11회차 R11F-11) */
  const [keepBusy, setKeepBusy] = React.useState(false);
  const keepRosterOff = async (savedAt: string): Promise<void> => {
    setKeepBusy(true);
    try {
      const base = latestRef.current || data.settings;
      const next = await saveSettingsAs(graph, data, { ...base, rosterOffKept: { savedAt, by: data.me.displayName, at: new Date().toISOString() } }, 'rosterOffKept', data.me.displayName);
      props.onSettings(next);
    } catch (e) {
      setMsg({ ok: false, text: `학교 설정에 적지 못했습니다. ${friendlyError(e)}` });
    } finally {
      setKeepBusy(false);
    }
  };

  /** 학사력 파일 만들기를 켜면 앱이 '학사력.json'을 예비로 읽게 표시 */
  const markCalendarFile = async (tc: ITaskConfig): Promise<void> => {
    const base = latestRef.current || data.settings;
    if (!tc.features.calendar.on || (base.schoolCal && base.schoolCal.file)) return;
    const next = await saveSettingsAs(graph, data, { ...base, schoolCal: { ...(base.schoolCal || {}), file: new Date().toISOString() } }, 'schoolCal', data.me.displayName);
    props.onSettings(next);
  };


  /**
   * 이 화면을 연 뒤 다른 분이 저장했는지. 그랬으면 그 값에 내가 고친 것만 얹어 보이고, 확인한 뒤 다시 누르게 한다
   * (옛 화면으로 저장해 그분이 켜거나 바꾼 것을 말없이 되돌리지 않게)
   */
  const savedElsewhere = async (mine: ITaskConfig): Promise<boolean> => {
    const file = await readJson<ITaskConfig>(graph, data.settingsLoc, TASK_FILE).catch(() => undefined);
    const now = file ? cleanTaskConfig(file) : undefined;
    const next = laterTaskConfig(mine, saved, now);
    if (!now || !next) return false;
    setSaved(now);
    setDraft(next);
    setMsg({ ok: false, text: `이 화면을 연 뒤 ${now.savedBy ? `${now.savedBy}님이` : '다른 분이'} 자동 작업 설정을 저장해, 아직 저장하지 않았습니다. 그 내용에 여기서 고친 것을 얹어 두었으니 아래 켜기·요일·시각을 확인하고 다시 눌러 주세요.` });
    return true;
  };

  /** 처음 한 번(또는 다시): runbook·권한·사이트 권한·설정·예약 */
  const setup = async (): Promise<void> => {
    if (lock.current || !rc || !draft) return;
    if (!rc.principalId) {
      setMsg({ ok: false, text: "실행기를 아직 찾지 못했습니다. 위 ① 실행기 만들기에서 '실행기 다시 설정하기'를 먼저 눌러 주세요." });
      return;
    }
    lock.current = true;
    setMsg(undefined);
    let step = '';
    try {
      if (await savedElsewhere(draft)) return;
      step = '권한 동의';
      setBusy("Azure 권한 창이 뜨면 수락해 주세요.");
      await graph.call('GET', `${ARM}/subscriptions?api-version=2022-12-01`, undefined, undefined, ARM_SCOPES);
      setBusy("Microsoft 365 권한 창: 체크하지 말고 '수락'만 눌러 주세요(전역 관리자, 이 계정에만 필요).");
      await graph.call('GET', '/organization?$select=id', undefined, undefined, TASK_SETUP_SCOPES);
      step = '실행 프로그램 올리기';
      setBusy('자동 작업 실행 프로그램을 올리는 중… (1~3분)');
      await ensureGraphRunbook(d, rc);
      step = '실행기 권한 주기';
      setBusy('실행기에 Microsoft 365 권한을 주는 중…');
      const added = await ensureTaskPermissions(d, rc.principalId);
      step = '앱 설정 사이트 권한 주기';
      setBusy('실행기에 앱 설정 사이트(이 사이트 하나만) 권한을 주는 중…');
      await ensureSiteGrant(d, data.settingsLoc.driveId, rc.principalId);
      step = '설정 저장';
      setBusy('켜기/끄기·요일·시각을 실행기에 저장하는 중…');
      const tc = await build(draft, GRAPH_RUNBOOK_VERSION);
      const probs = taskConfigProblems(tc);
      if (probs.length) throw new Error(probs.join(' '));
      await writeTaskVariable(d, rc, tc);
      step = '예약 맞추기';
      await syncSchedules(d, rc, tc);
      await writeJson(graph, data.settingsLoc, TASK_FILE, tc);
      const markFail = await saveMark(tc);
      await markCalendarFile(tc).catch(() => undefined);
      setSaved(tc);
      setDraft(tc);
      readSchedules(d, rc).then(setScheds).catch(() => undefined);
      audit('admin', '실행기 자동 작업 설정');
      setMsg({
        ok: true,
        text: `준비했습니다.${added.length ? ` 새로 준 권한: ${added.join(', ')}. 권한이 퍼지는 데 길면 1시간 걸릴 수 있어, 바로 '지금 실행'이 권한 오류로 실패하면 잠시 뒤 다시 해 주세요.` : ''}${markFail}`
      });
    } catch (e) {
      const st = (e as { status?: number }).status;
      const raw = String((e as Error).message || e);
      const text =
        (st === 403 || /Authorization_RequestDenied|Insufficient privileges/i.test(raw)) && step !== '설정 저장' && step !== '예약 맞추기' && step !== '실행 프로그램 올리기'
          ? 'Microsoft 365 전역 관리자 계정이어야 합니다.'
          : ownerError(e);
      setMsg({ ok: false, text: `'${step}' 단계에서 멈췄습니다. ${text} 다시 누르면 된 단계는 건너뛰고 이어서 합니다.` });
    } finally {
      // eslint-disable-next-line require-atomic-updates
      lock.current = false;
      setBusy(undefined);
    }
  };

  /** 켜기/끄기·요일·시각 저장 */
  const save = async (): Promise<void> => {
    if (lock.current || !rc || !draft) return;
    // 명단 확인 전·예전 실행기: 다른 관리자·담당자가 폴더에서 빠질 수 있어 저장하지 않는다(R6F-2)
    const blocked = runnerSaveBlock(saved, roleStatus().kind);
    if (blocked) {
      setMsg({ ok: false, text: blocked });
      return;
    }
    lock.current = true;
    setMsg(undefined);
    setBusy('저장하는 중…');
    try {
      if (await savedElsewhere(draft)) return;
      const tc = await build(draft, saved ? saved.runbookVersion : undefined);
      const probs = taskConfigProblems(tc, saved);
      if (probs.length) throw new Error(probs.join(' '));
      await writeTaskVariable(d, rc, tc);
      await syncSchedules(d, rc, tc);
      await writeJson(graph, data.settingsLoc, TASK_FILE, tc);
      const markFail = await saveMark(tc);
      await markCalendarFile(tc).catch(() => undefined);
      if (tc.features.au.on) await syncAuWant(graph, data.settingsLoc, data, wantFromData(data).want, undefined, { allowed: admins.concat(managers) }).catch(() => undefined);
      setSaved(tc);
      setDraft(tc);
      readSchedules(d, rc).then(setScheds).catch(() => undefined);
      audit('admin', '실행기 자동 작업 켜기/끄기·예약 저장');
      setMsg({ ok: true, text: `저장했습니다. 끈 기능은 예약도 멈췄습니다.${markFail}` });
    } catch (e) {
      setMsg({ ok: false, text: ownerError(e) });
    } finally {
      // eslint-disable-next-line require-atomic-updates
      lock.current = false;
      setBusy(undefined);
    }
  };

  /** 지금 실행(실행 권한이 있는 관리자·담당자) */
  const runNow = async (k: TaskKey | 'check', input?: unknown): Promise<void> => {
    if (lock.current || !rc) return;
    const oldRoster = k === 'roster' ? rosterRunBlock(saved) : undefined;
    if (oldRoster) {
      setRuns((r) => ({ ...r, roster: `✖ ${oldRoster}` }));
      return;
    }
    lock.current = true;
    setRuns((r) => ({ ...r, [k]: '작업을 보내는 중…' }));
    try {
      if (k === 'au') await syncAuWant(graph, data.settingsLoc, data, wantFromData(data).want, undefined, { allowed: admins.concat(managers) }).catch(() => undefined);
      const job = await startTaskJob(d, rc, k, input);
      const out = await waitTaskJob(d, rc, job, {
        waitMs: JOB_WAIT_MS,
        onTick: (s, ms) => setRuns((r) => ({ ...r, [k]: `실행 중… ${s || '대기'} (${Math.round(ms / 1000)}초, 보통 1~3분)` }))
      });
      // 결과 파일을 저장하지 못했으면(E-30) 다음 실행이 예전 상태를 믿을 수 있어 함께 알린다
      const saveNote = out && out.saveError ? ' ⚠ 실행 결과를 기록 파일에 저장하지 못했습니다(다음 실행이 같은 일을 다시 확인할 수 있음). 기록 폴더 권한을 확인해 주세요.' : '';
      setRuns((r) => ({ ...r, [k]: out ? ((k === 'duty' || k === 'roster') && !out.error ? resultText(k, out as IResult) : out.ok ? '✔ 끝났습니다.' : `✖ ${taskErrorText(out.error)}`) + saveNote : "아직 끝나지 않았습니다. Azure에서 계속 돌고 있으니 잠시 뒤 '새로 고치기'를 눌러 결과를 보세요." }));
      if (k === 'check' && out) setRuns((r) => ({ ...r, check: checkText(out) }));
      audit('admin', `실행기 자동 작업 지금 실행: ${k}`);
      await loadResults();
    } catch (e) {
      setRuns((r) => ({ ...r, [k]: `✖ ${armError(e)}` }));
    } finally {
      // eslint-disable-next-line require-atomic-updates
      lock.current = false;
    }
  };

  // 지금 값도 저장할 때와 같은 규칙(cleanTaskConfig)으로 다듬어 견준다(주소 모양·대소문자·순서 차이로 늘 '다름'이 되지 않게)
  // 저장 때 읽은 최신 설정(화면 설정이 바뀌면 버림): 저장한 값과 견줄 기준
  const curSettings = latestRef.current || data.settings;
  // 지금 학생 통합 자료·학적변동 엑셀(드라이브·파일 id·학생 시트 이름): 저장한 값과 다르면 다시 저장하라고 알린다
  const [liveRoster, setLiveRoster] = React.useState<{ roster: string; enroll: string } | undefined>();
  const rosterOnSaved = !!(saved && saved.features.roster && saved.features.roster.on);
  const rosterKey = `${fileLink(config, curSettings, 'roster') || ''}|${fileLink(config, curSettings, 'enroll') || ''}|${saved ? saved.savedAt || '' : ''}`;
  React.useEffect(() => {
    if (!rosterOnSaved) return;
    let live = true;
    setLiveRoster(undefined);
    // 파일을 열지 못하면(잠깐의 실패일 수 있음) 견주지 않는다: '바뀜' 알림을 잘못 띄우지 않게 모름으로 둔다
    rosterRefs(curSettings, false)
      .then((f) => {
        const sig = liveRosterSig(f);
        if (live && sig) setLiveRoster(sig);
      })
      .catch(() => undefined);
    return () => {
      live = false;
    };
  }, [rosterOnSaved, rosterKey]);
  const now = cleanTaskConfig({
    admins,
    managers,
    icsUrl: curSettings.schoolCal && curSettings.schoolCal.url,
    calMailbox: curSettings.academicSync && curSettings.academicSync.mailbox,
    calId: curSettings.academicSync && curSettings.academicSync.calendarId
  });
  const icsNow = now.icsUrl;
  const calNow = now.calMailbox || '';
  const icsRejected = !!(curSettings.schoolCal && curSettings.schoolCal.url && curSettings.schoolCal.url.trim()) && !icsNow;
  // 학생 통합 자료(파일·학생 시트)와 학적변동 엑셀은 따로 견준다(어느 쪽이 바뀌었는지 알리게)
  const rosterLive = !!saved && !!saved.features.roster && saved.features.roster.on && !!liveRoster;
  const rosterFileMoved = rosterLive && liveRoster!.roster !== rosterSig(saved!.rosterFile);
  const enrollFileMoved = rosterLive && liveRoster!.enroll !== rosterSig(undefined, saved!.enrollFile);
  const diffs: string[] = !saved
    ? []
    : [
        now.admins.join(',') !== (saved.admins || []).join(',') ? '앱 관리자 명단' : '',
        now.managers.join(',') !== (saved.managers || []).join(',') ? '담당자 명단' : '',
        // 기본 관리자를 바꿔 배포했거나 기본 관리자를 적지 않은 예전 저장(R2F-9)
        (config.feedbackEmail || '').trim().toLowerCase() !== (saved.defAdmin || '') ? '기본 관리자' : '',
        (icsNow || '') !== (saved.icsUrl || '') ? '학사력 공개 주소' : '',
        calNow !== (saved.calMailbox || '') || (now.calId || '') !== (saved.calId || '') ? '학사력 계정' : '',
        saved.features.duty && saved.features.duty.on && dutyLinkSig(curSettings.files && curSettings.files.duty) !== dutyLinkSig(saved.dutyFiles) ? '당번표 링크' : '',
        rosterFileMoved ? `${STUDENT_FILE_NAME.replace(/\.xlsx$/, '')} 파일·'${config.studentSheet}' 시트` : '',
        enrollFileMoved ? '학적변동 엑셀 링크' : ''
      ].filter(Boolean);
  const metaDirty = diffs.length > 0;
  // 저장된 학생 명단 파일·시트가 지금과 다르거나 실행 프로그램이 옛 버전: 다시 저장하라고 알린다(옛 파일이면 v14부터의 실행기는 고치지 않음)
  const rosterOld =
    !!saved &&
    !!saved.features.roster &&
    saved.features.roster.on &&
    !!saved.rosterFile &&
    ((saved.runbookVersion || 0) < ROSTER_RUNBOOK_VERSION || rosterFileMoved);
  // 실행 프로그램이 새 버전이면 '자동 작업 다시 준비하기', 아니면 '켜기/끄기·요일·시각 저장'으로 파일 id를 다시 저장한다(한 막대에 단추 하나만)
  const rosterSaveButton = saved && saved.runbookVersion !== GRAPH_RUNBOOK_VERSION ? '자동 작업 다시 준비하기' : '켜기/끄기·요일·시각 저장';
  const rosterSaveText =
    rosterSaveButton === '자동 작업 다시 준비하기' ? "위 '자동 작업 다시 준비하기'를 누릅니다(누르면 저장까지 됩니다)." : "'켜기/끄기·요일·시각 저장'으로 다시 저장해 주세요.";
  // 관리 첫 화면 막대와 같은 글(켜진 작업이 없어도 이 탭에서는 보임, 검토 6회차 G7). saved가 바뀌면(다시 준비·저장) 저절로 사라진다
  const oldText = oldRunnerText(saved, GRAPH_RUNBOOK_VERSION, false);
  // 예전 버전 화면(SharePoint 페이지의 예전 웹 파트 등)이 실행기를 다시 준비(실행 프로그램을 내림)하거나 저장했으면 빨간 막대(R8F-2).
  // 이 막대가 뜨면 이것 하나만 보인다(R9U-5): 할 일 순서(명단 확인 먼저·학생 명단 맞추기 확인)를 막대 글이 상황에 맞게 말함
  const down = runnerDowngrade(saved, mark, published, (config.feedbackEmail || '').trim().toLowerCase(), GRAPH_RUNBOOK_VERSION, {
    roles: roleStatus().kind,
    rosterOn: !!saved && !!saved.features.roster && saved.features.roster.on,
    whoOf: (m) => personWho(effectiveAdmins(config, curSettings).concat(m365Managers(curSettings)), m)
  });
  const downText = down ? down.text : undefined;
  const rosterMovedText = rosterOld
    ? rosterFileMoved
      ? `학생 명단 맞추기: 실행기에 저장된 학생 파일·시트${
          saved && saved.rosterFile && saved.rosterFile.sheet ? `('${saved.rosterFile.sheet}' 시트)` : ''
        }가 지금 '${STUDENT_FILE_NAME.replace(/\.xlsx$/, '')}' › '${config.studentSheet}' 시트와 다릅니다. ${rosterSaveText} 저장된 파일이 통합 자료로 바꾸기 전의 옛 파일이면 실행기(v${ROSTER_RUNBOOK_VERSION}부터)는 아무것도 고치지 않습니다.`
      : `학생 명단 맞추기: 실행 프로그램이 새 버전(v${ROSTER_RUNBOOK_VERSION})입니다(${ROSTER_NEW_VERSION_CHANGES}). ${rosterSaveText}`
    : '';
  // 예전 실행기로는 학생 명단 맞추기를 손으로도 돌리지 않는다(예전 파일을 고칠 수 있음, 검토 9회차 J3)
  const rosterRunWhy = rosterRunBlock(saved);
  // '켜기/끄기·요일·시각 저장'을 막는 까닭(R6F-2: 명단 확인 전·예전 실행기)
  const saveBlock = runnerSaveBlock(saved, roleStatus().kind);
  // 명단을 믿지 못하면 '실행기가 예전 버전' 막대 대신 명단 막대 하나로 순서를 말한다(R8U-2: 빨간 막대 두 개가 서로 다른 순서를 말하지 않게)
  const { showOldBar, showSaveBlockBar } = runnerBars({ downText, oldText, saveBlock, rolesOk: rolesTrusted() });
  // 다른 곳에서 설정만 저장한 경우는 바꾼 것이 없어도 '켜기/끄기·요일·시각 저장'을 다시 누를 수 있게(R9F-12)
  const resave = !!down && down.kind === 'save';
  /** 이 화면에서 직접 고친 것(명단·주소만 달라진 metaDirty는 저장할 것일 뿐 적던 것이 아니라, 떠날 때 묻지 않는다) */
  const typed = !!draft && !!saved && JSON.stringify(sigOf(draft)) !== JSON.stringify(sigOf(saved));
  const dirty = typed || (!!draft && !!saved && metaDirty);
  useLeaveGuard(busy || keepBusy ? 'busy' : typed && 'dirty');
  const featDirty = (k: TaskKey): boolean => !!draft && !!saved && JSON.stringify(sigOf({ ...saved, features: { ...saved.features, [k]: draft.features[k] } })) !== JSON.stringify(sigOf(saved));
  const setFeat = (k: TaskKey, patch: Partial<ITaskConfig['features'][TaskKey]>): void =>
    setDraft((t) => (t ? { ...t, features: { ...t.features, [k]: { ...t.features[k], ...patch } } } : t));

  return (
    <div>
      {askDutyEl}
      <h4 className={styles.mySetHead}>🤖 실행기 자동 작업</h4>
      <p style={{ marginTop: 0, wordBreak: 'keep-all' }}>
        학교 Azure 구독에 만든 실행기(Azure Automation) 하나가 메일 그룹 넣기·빼기와, 정해 둔 요일·시각의 아래 일을 대신 합니다. 자동 작업은 기능마다 켜고 끌 수 있고, 끄면 예약도 멈춥니다. 모든 결과는
        &apos;00. 앱 설정/관리자 기록&apos;에 남습니다.
      </p>
      <details>
        <summary className={styles.muted}>알아 두기(권한·안전·비용)</summary>
      <ul className={styles.muted} style={{ marginTop: 4, paddingLeft: 18, wordBreak: 'keep-all' }}>
        <li>켜기/끄기·요일·시각은 Azure 구독 소유자만 저장할 수 있습니다(실행기는 저장된 값만 따릅니다). &apos;지금 실행&apos;은 실행 권한을 받은 관리자·담당자도 누를 수 있습니다.</li>
        <li>실행기는 관리자 역할이 있는 계정, 이 앱의 관리자·담당자 계정, 동기화 계정, 역할 그룹은 바꾸지 않습니다. 관리자 역할을 읽지 못하면 위험한 일(비밀번호·막기·삭제)은 하지 않고 멈춥니다.</li>
        <li>앱은 비밀 키를 갖고 있지 않습니다. 실행하는 분의 로그인으로 Azure에 작업을 만들고, 실행 권한을 받은 분과 구독 소유자만 실행할 수 있습니다.</li>
        <li>비용: 대부분 Azure Automation 한 달 무료 500분 안에서 돕니다(작업 한 번에 1~3분).</li>
      </ul>
      </details>
      {isTestEnv() && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline>
          테스트 주소에서는 실행기를 설정하거나 실행하지 않습니다. 운영 주소에서 해 주세요.
        </MessageBar>
      )}
      <h4 className={styles.mySetHead} style={{ marginTop: 12 }}>
        ① ⚙️ 실행기
      </h4>
      <RunnerCommon graph={graph} data={data} config={config} st={mr} />
      <h4 className={styles.mySetHead} style={{ marginTop: 16 }}>
        📬 메일 그룹 넣기·빼기
      </h4>
      <div className={styles.personCard}>
        <MailGroupPart graph={graph} data={data} st={mr} />
      </div>
      <h4 className={styles.mySetHead} style={{ marginTop: 16 }}>
        ② ⏰ 예약 자동 작업
      </h4>
      {(loading || mr.loading) && <Spinner size={SpinnerSize.small} label="설정을 읽는 중…" labelPosition="right" style={{ justifyContent: 'flex-start' }} />}
      {loadErr && <MessageBar messageBarType={MessageBarType.error}>{loadErr}</MessageBar>}
      {!loading && !mr.loading && !loadErr && !mr.loadErr && !rc && <div className={styles.muted}>① 실행기를 먼저 만들어 주세요. 그다음 여기서 자동 작업을 준비합니다(같은 실행기에 더함).</div>}
      {!loading && !mr.loading && !loadErr && rc && draft && (
        <>
          <div className={styles.personCard} style={{ marginTop: 8 }}>
            <SubTitle>{saved ? '자동 작업 준비 상태' : '자동 작업 준비하기(처음 한 번)'}</SubTitle>
            {!saved && (
              <ol style={{ marginTop: 0, paddingLeft: 20, wordBreak: 'keep-all' }}>
                <li>
                  Azure 구독 <b>소유자</b>이면서 Microsoft 365 <b>전역 관리자</b>인 계정으로 아래에서 켤 기능과 요일·시각을 고른 뒤 &apos;자동 작업 준비하기&apos;를 누릅니다.
                </li>
                <li>Microsoft 365 권한 창이 한 번 뜹니다. 체크하지 말고 수락만 합니다. 실행기에 계정·그룹·관리 단위 권한과 앱 설정 사이트 하나의 권한을 줍니다.</li>
              </ol>
            )}
            {saved && (
              <div className={styles.muted}>
                마지막 저장: {saved.savedBy} · {stamp(saved.savedAt)} · 실행 프로그램 {saved.runbookVersion ? `v${saved.runbookVersion}` : '버전 모름'}
                {saved.runbookVersion !== GRAPH_RUNBOOK_VERSION ? `. 새 버전(v${GRAPH_RUNBOOK_VERSION})이 있습니다. '자동 작업 다시 준비하기'를 누릅니다(누르면 저장까지 됩니다).` : ''}
              </div>
            )}
            <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', marginTop: 8 }}>
              <PrimaryButton text={saved ? '자동 작업 다시 준비하기' : '자동 작업 준비하기'} disabled={!!busy || isTestEnv() || !graph.canAskScopes} onClick={setup} />
              {saved && <DefaultButton text="연결 확인" disabled={!!busy || !!runs.check && /실행 중|보내는/.test(runs.check) || isTestEnv()} onClick={() => runNow('check')} />}
              {saved && (
                <DefaultButton
                  text="새로 고치기"
                  disabled={!!busy}
                  onClick={() => {
                    mr.reload();
                    reload();
                    setSchedNonce((n) => n + 1);
                  }}
                />
              )}
            </div>
            {!graph.canAskScopes && !isTestEnv() && (
              <div className={styles.muted} style={{ marginTop: 6 }}>
                이 화면에서는 Microsoft 권한 창을 띄울 수 없어 준비할 수 없습니다. Teams 앱(웹)에서 열어 주세요.
              </div>
            )}
            {saved && (
              <div className={styles.muted} style={{ marginTop: 6, wordBreak: 'keep-all' }}>
                보호 계정(Azure에서 실행기 권한이 있는 분) {saved.protect.length}명은 실행기가 바꾸지 않습니다. Azure 소유자·기여자가 바뀌면 다시 저장해 주세요.
              </div>
            )}
            {runs.check && (
              <div className={styles.muted} style={{ marginTop: 6 }} role="status">
                {runs.check.split(CHECK_DETAIL)[0]}
                {runs.check.indexOf(CHECK_DETAIL) >= 0 && (
                  <details>
                    <summary>자세히(실행기 원문)</summary>
                    <span style={{ wordBreak: 'break-all' }}>{runs.check.split(CHECK_DETAIL)[1]}</span>
                  </details>
                )}
              </div>
            )}
          </div>

          {downText && (
            <MessageBar messageBarType={MessageBarType.error} isMultiline styles={{ root: { marginBottom: 8 }, text: { wordBreak: 'keep-all' } }}>
              {downText}
              {rosterMovedText && <div style={{ marginTop: 4 }}>{rosterMovedText}</div>}
            </MessageBar>
          )}
          {showOldBar && (
            <MessageBar messageBarType={MessageBarType.severeWarning} isMultiline styles={{ root: { marginBottom: 8 }, text: { wordBreak: 'keep-all' } }}>
              {oldText}
              {rosterMovedText && <div style={{ marginTop: 4 }}>{rosterMovedText}</div>}
            </MessageBar>
          )}
          {showSaveBlockBar && (
            <MessageBar messageBarType={MessageBarType.severeWarning} isMultiline styles={{ root: { marginBottom: 8 }, text: { wordBreak: 'keep-all' } }}>
              {saveBlock}
              {oldText && !showOldBar && rosterMovedText && <div style={{ marginTop: 4 }}>{rosterMovedText}</div>}
            </MessageBar>
          )}
          {metaDirty && saved && saved.runbookVersion === GRAPH_RUNBOOK_VERSION && !saveBlock && (
            <MessageBar messageBarType={MessageBarType.severeWarning} isMultiline styles={{ root: { marginBottom: 8 }, text: { wordBreak: 'keep-all' } }}>
              {rosterMovedText && <div style={{ marginBottom: 4 }}>{rosterMovedText}</div>}
              {diffs.join('·')}이(가) 실행기에 저장된 것과 다릅니다. 실행기는 저장된 옛 값을 계속 믿습니다(폴더 권한·졸업생 명단 승인·보호 계정·학사력). Azure 구독 소유자 계정으로 아래 &apos;켜기/끄기·요일·시각 저장&apos;을 눌러 주세요.
              관리자가 바뀔 때는 떠나는 분이 새 관리자를 구독 소유자로 먼저 추가해 두어야 합니다.
            </MessageBar>
          )}
          {TASK_META.map((m) => {
            const f = draft.features[m.key];
            const s = scheds && scheds[m.key];
            const res = results[m.key];
            const on = saved && saved.features[m.key].on;
            return (
              <div key={m.key} className={styles.personCard} style={{ wordBreak: 'keep-all' }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: 12, flexWrap: 'wrap' }}>
                  <h4 style={{ margin: 0 }}>
                    {m.icon} {m.name}
                  </h4>
                  <Toggle
                    checked={f.on}
                    onText="켬"
                    offText="끔"
                    disabled={!!busy}
                    onChange={(_, v) => setFeat(m.key, { on: !!v })}
                    styles={{ root: { margin: 0 } }}
                    aria-label={m.name}
                  />
                  {featDirty(m.key) && <span className={styles.badText}>저장해야 적용됩니다</span>}
                </div>
                <p className={styles.muted} style={{ margin: '4px 0 8px' }}>
                  {m.desc}
                </p>
                {m.scheduled && (
                  <div style={{ display: 'flex', gap: 10, flexWrap: 'wrap', alignItems: 'center' }} role="group" aria-label={`${m.name} 실행 요일·시각`}>
                    <span>요일</span>
                    {DAY_NAMES.map((n, i) => (
                      <Checkbox
                        key={n}
                        label={n}
                        ariaLabel={`${n}요일`}
                        checked={f.days.indexOf(i) >= 0}
                        disabled={!!busy || !f.on}
                        onChange={(_, c) => setFeat(m.key, { days: (c ? f.days.concat([i]) : f.days.filter((x) => x !== i)).sort() })}
                      />
                    ))}
                    <span>시각</span>
                    <Dropdown
                      ariaLabel={`${m.name} 실행 시각`}
                      selectedKey={f.time}
                      options={TIMES.indexOf(f.time) >= 0 ? TIMES.map((t) => ({ key: t, text: t })) : [{ key: f.time, text: f.time }].concat(TIMES.map((t) => ({ key: t, text: t })))}
                      onChange={(_, o) => o && setFeat(m.key, { time: String(o.key) })}
                      disabled={!!busy || !f.on}
                      styles={{ root: { width: 100 } }}
                    />
                    <span className={styles.muted}>{!f.on
                        ? '꺼져 있으면 요일·시각을 바꿀 수 없습니다'
                        : f.days.length === 0
                          ? ''
                          : f.days.length === 7
                            ? '매일'
                            : `매주 ${f.days.map((i) => DAY_NAMES[i]).join('·')}요일`}
                    </span>
                    {f.on && !f.days.length && <span className={styles.badText}>요일을 하나 이상 골라 주세요.</span>}
                  </div>
                )}
                {m.scheduled && saved && (
                  <div className={styles.muted} style={{ marginTop: 6, wordBreak: 'keep-all' }}>
                    <div>
                      {on
                        ? `예약: ${schedText(saved.features[m.key])}${s ? (s.exists && s.enabled && s.sig === scheduleSig(saved.features[m.key]) ? (s.nextRun ? ` · 다음 실행 ${stamp(s.nextRun)}` : '') : ' · 예약이 실행기와 다릅니다(위의 \'자동 작업 다시 준비하기\'를 눌러 주세요)') : ''}`
                        : '꺼져 있음(예약 멈춤)'}
                    </div>
                    {res && res.at && <div>{`마지막 실행 ${stamp(res.at)}${res.scheduled ? '(예약)' : '(지금 실행)'}: ${resultText(m.key, res)}`}</div>}
                    {on && schedErr && <div className={styles.badText}>예약 상태를 읽지 못했습니다. Azure 구독이 멈췄거나 실행기에 문제가 있을 수 있으니 &apos;연결 확인&apos;을 눌러 보세요.</div>}
                    {on && staleRun(saved.features[m.key], saved.savedAt, res && res.at) && (
                      <div className={styles.badText}>예약대로 돌지 않은 것 같습니다(마지막 결과가 오래됨). &apos;연결 확인&apos;을 누르거나 Azure 구독 상태를 확인해 주세요.</div>
                    )}
                    {m.key === 'au' && res && res.wantAt ? <div>{`맞춘 기준: ${stamp(String(res.wantAt))}에 저장한 학생·담임 명단`}</div> : null}
                  </div>
                )}
                {m.key === 'au' && <AuExtra graph={graph} data={data} allowed={admins.concat(managers)} busy={!!busy} canForce={!!on && !!res && num(res.bigMoveHeld) > 0} onForce={() => runNow('au', { force: true })} />}
                {m.key === 'calendar' && !calNow && !icsNow && (
                  <div className={styles.badText} style={{ marginTop: 6 }}>
                    학사력 계정이 정해지지 않았습니다. 관리 › 학사력 일정 넣기에서 학사력 계정을 정하거나, 관리 › 파일·연결의 &apos;학교 학사력&apos;에 Outlook 게시 주소를 넣어 주세요.
                  </div>
                )}
                {m.key === 'calendar' && icsRejected && (
                  <div className={styles.badText} style={{ marginTop: 6 }}>
                    관리 › 파일·연결의 학사력 공개 주소 모양이 올바르지 않아(https://로 시작하고 빈칸이 없어야 함) 실행기에 넣지 않았습니다.
                  </div>
                )}
                {m.key === 'calendar' && (calNow || icsNow) && (
                  <div className={styles.muted} style={{ marginTop: 6, wordBreak: 'keep-all' }}>
                    {saved && saved.runbookVersion !== GRAPH_RUNBOOK_VERSION
                      ? "'자동 작업 다시 준비하기'를 누른 뒤부터 학사력 계정 일정을 실행기가 바로 읽습니다."
                      : calNow ? `학사력 계정(${calNow}) 일정을 실행기가 바로 읽습니다(비공개 일정 제외).${icsNow ? ' 못 읽으면 공개 일정 주소를 씁니다.' : ''}` : '학사력 공개 일정 주소(ICS)를 읽습니다.'}
                  </div>
                )}
                {m.key === 'calendar' && (
                  <div className={styles.muted} style={{ marginTop: 6 }}>
                    &apos;마지막 실행&apos;이 ✔로 며칠 나온 뒤에는 예전 Power Automate &apos;학사력.json&apos; 흐름을 지워도 됩니다. 불안하면 먼저 끄기만 해 두세요.
                  </div>
                )}
                {m.key === 'duty' && (
                  <div className={styles.muted} style={{ marginTop: 6, wordBreak: 'keep-all' }}>
                    그룹·더한 분·뺀 분은 관리 › 지도 당번 선생님에서 정합니다. 한 지도에서 한꺼번에 많은 분이 빠지게 되면(5명 이상이면서 30% 넘게) 실수를 막으려고 바꾸지 않고 멈춥니다.
                    {saved && (saved.runbookVersion || 0) < DUTY_RUNBOOK_VERSION ? " '자동 작업 다시 준비하기'를 누른 뒤부터 켤 수 있습니다." : ''}
                  </div>
                )}
                {m.key === 'duty' && on && res && Array.isArray(res.held) && res.held.length > 0 && (
                  <div style={{ marginTop: 8 }}>
                    <DefaultButton
                      text="많이 빠져도 맞추기"
                      disabled={!!busy || isTestEnv()}
                      onClick={async () => {
                        if (await askDuty('지난 실행에서 한 지도의 당번 선생님이 한꺼번에 많이 빠지게 되어 멈췄습니다. 관리 › 지도 당번 선생님의 그룹이 맞는지 확인하셨다면, 멈춘 지도만 이번 한 번 명단을 그대로 맞춥니다.', '명단 맞추기'))
                          runNow('duty', { force: true, kinds: (res.held as { kind: string }[]).map((h) => h.kind) }).catch(() => undefined);
                      }}
                    />
                  </div>
                )}
                {m.key === 'roster' && (
                  <div className={styles.muted} style={{ marginTop: 6, wordBreak: 'keep-all' }}>
                    학적변동 엑셀은 관리 › 파일·연결의 &apos;학적변동 엑셀&apos;, 학생 명단은 &apos;{FILE_LABEL.roster}&apos;의 &apos;{config.studentSheet}&apos; 시트입니다. 넣을 때는 같은 반 번호 순서 자리에 학번·학년·반·번호·이름·MS 계정만 적고(센스쿨 계정·동아리·비고는 비움), 지울 때는 그 줄을 지웁니다. 날짜가
                    아직 오지 않은 기록과 휴학은 그대로 둡니다. 한 번에 많이 바뀌게 되면(넣기 20명·빼기 10명 넘게) 실수를 막으려고 멈춥니다.
                    {saved && (saved.runbookVersion || 0) < ROSTER_RUNBOOK_VERSION && !on ? " '자동 작업 다시 준비하기'를 누른 뒤부터 켤 수 있습니다." : ''}
                  </div>
                )}
                {m.key === 'roster' && saved && rosterOffNoteShown({ saved, on: !!on, enrollLinked: !!fileLink(config, curSettings, 'enroll'), kept: curSettings.rosterOffKept }) && (
                  // 배포 날 막대를 보고 잠시 껐다가 다시 켜지 않은 채 남지 않게(10회차 R10F-1). 일부러 끈 학교는 닫을 수 있음(11회차 R11F-11)
                  <div className={styles.muted} style={{ marginTop: 6, wordBreak: 'keep-all' }}>
                    {ROSTER_OFF_NOTE}
                    {saved.savedAt && (
                      <div style={{ marginTop: 4 }}>
                        <DefaultButton text={keepBusy ? '적는 중...' : ROSTER_OFF_KEEP_BUTTON} disabled={!!busy || keepBusy} onClick={() => keepRosterOff(saved.savedAt as string).catch(() => undefined)} />
                      </div>
                    )}
                  </div>
                )}
                {m.key === 'roster' && on && res && res.held ? (
                  <div style={{ marginTop: 8 }}>
                    <DefaultButton
                      text="많아도 반영하기"
                      disabled={!!busy || isTestEnv() || !!rosterRunWhy}
                      onClick={async () => {
                        if (await askDuty('지난 실행에서 학생 명단이 한꺼번에 많이 바뀌게 되어 멈췄습니다. 학적변동 엑셀과 학생 통합 자료가 맞는 파일인지 확인하셨다면 이번 한 번 그대로 반영합니다.', '명단에 반영'))
                          runNow('roster', { force: true }).catch(() => undefined);
                      }}
                    />
                    {rosterRunWhy && (
                      <span className={styles.muted} style={{ marginLeft: 8 }}>
                        {rosterRunWhy}
                      </span>
                    )}
                  </div>
                ) : null}
                {m.key === 'center' && (
                  <div className={styles.muted} style={{ marginTop: 6 }}>
                    켜 두면 관리자 역할이 없는 담당자가 🧰 간편 관리센터에서 &apos;바꾸기&apos;를 누를 때 실행기가 대신 바꿉니다(한 번에 1~3분씩 더 걸림). 관리자 역할이 있는 분은 지금처럼 바로 바꿉니다. 실행 권한은
                    관리 › 실행기 자동 작업 › &apos;실행 권한 맞추기&apos;로 담당자에게 줍니다.
                  </div>
                )}
                {m.key === 'graduates' && <AdminGraduates graph={graph} data={data} iAmAdmin={iAmAdmin} featureOn={!!on} onChanged={loadResults} />}
                {m.scheduled && saved && (
                  <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', alignItems: 'center', marginTop: 8 }}>
                    <DefaultButton
                      text="지금 실행"
                      disabled={!!busy || !on || isTestEnv() || (m.key === 'roster' && !!rosterRunWhy) || (!!runs[m.key] && /실행 중|보내는/.test(runs[m.key] || ''))}
                      onClick={() => runNow(m.key)}
                    />
                    {runs[m.key] && (
                      <span className={styles.muted} role="status">
                        {runs[m.key]}
                      </span>
                    )}
                    {!on && <span className={styles.muted}>켜고 저장해야 실행할 수 있습니다.</span>}
                    {on && m.key === 'roster' && rosterRunWhy && <span className={styles.muted}>{rosterRunWhy}</span>}
                  </div>
                )}
                {res && m.scheduled && <ResultDetail k={m.key} r={res} />}
              </div>
            );
          })}
          <div
            style={{
              position: 'sticky',
              bottom: 0,
              zIndex: 1,
              padding: '8px 10px calc(8px + env(safe-area-inset-bottom))',
              background: 'var(--rs-card, #fff)',
              borderTop: '1px solid var(--rs-grid, #ddd)'
            }}
          >
            {msg && (
              <MessageBar
                messageBarType={msg.ok ? MessageBarType.success : MessageBarType.error}
                isMultiline
                onDismiss={() => setMsg(undefined)}
                styles={{ root: { marginBottom: 6, maxHeight: 110, overflowY: 'auto' } }}
              >
                {msg.text}
              </MessageBar>
            )}
            <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', alignItems: 'center' }}>
              {saved && <PrimaryButton text="켜기/끄기·요일·시각 저장" disabled={!!busy || !(dirty || resave) || isTestEnv() || !!saveBlock} onClick={save} />}
              {saved && dirty && (
                <span className={styles.badText} style={{ wordBreak: 'keep-all' }} role="status">
                  {saveBlock
                    ? RUNNER_SAVE_BLOCKED_LINE
                    : metaDirty && !(draft && JSON.stringify(sigOf(draft)) !== JSON.stringify(sigOf(saved)))
                    ? `${diffs.join('·')}이(가) 바뀌어 저장이 필요합니다(실행기는 저장한 값만 믿습니다).`
                    : '저장하지 않은 바뀐 내용이 있습니다.'}
                </span>
              )}
              {saved && !dirty && !busy && (
                <span className={styles.muted}>{resave ? '다른 곳에서 저장한 설정입니다. 확인한 뒤 저장을 한 번 더 눌러 주세요.' : '저장한 값과 화면이 같습니다.'}</span>
              )}
              {busy && (
                <span role="status">
                  <Spinner size={SpinnerSize.small} label={busy} labelPosition="right" />
                </span>
              )}
            </div>
          </div>
        </>
      )}
    </div>
  );
}


/** 켠 기능의 마지막 결과가 예약 간격의 2배보다 오래되었는지(저장한 지 하루 넘었을 때만) */
/**
 * 지금 학생 파일·학적변동 엑셀의 견줄 값. 파일을 열지 못했으면(failed, 잠깐의 실패일 수 있음) 견주지 않게 undefined:
 * '바뀜' 알림을 잘못 띄우지 않는다(검토 2회차 Y7)
 */
/**
 * 실행기 탭 위 막대 가운데 무엇을 보일지(R8U-2·R9U-5, 10회차 R10C-6에서 동작 시험이 되게 뺌).
 * 빨간 막대(downText)가 있으면 그것 하나만. 없으면 명단을 믿을 때는 '실행기가 예전 버전' 막대, 명단을 믿지 못하고 저장이 막혔으면
 * 저장 막기 막대 하나로 순서를 말한다(두 막대가 서로 다른 순서를 말하지 않게)
 */
export function runnerBars(o: { downText?: string; oldText?: string; saveBlock?: string; rolesOk: boolean }): { showOldBar: boolean; showSaveBlockBar: boolean } {
  return {
    showOldBar: !o.downText && !!o.oldText && (o.rolesOk || !o.saveBlock),
    showSaveBlockBar: !o.downText && !!o.saveBlock && !(o.oldText && o.rolesOk)
  };
}

export function liveRosterSig(f: { roster?: IRosterFileRef; enroll?: IRosterFileRef; failed?: boolean }): { roster: string; enroll: string } | undefined {
  if (!f || f.failed) return undefined;
  return { roster: rosterSig(f.roster), enroll: rosterSig(undefined, f.enroll) };
}

export function staleRun(f: { days: number[] }, savedAt: string | undefined, lastAt: string | undefined, now: number = Date.now()): boolean {
  if (!f.days.length || !savedAt || now - Date.parse(savedAt) < 36 * 3600e3) return false;
  const sorted = f.days.slice().sort();
  let gap = 1;
  sorted.forEach((d, i) => {
    const next = i + 1 < sorted.length ? sorted[i + 1] : sorted[0] + 7;
    gap = Math.max(gap, next - d);
  });
  const limit = (gap * 2 + 1) * 86400e3;
  const last = lastAt ? Date.parse(lastAt) : NaN;
  if (!isFinite(last)) return now - Date.parse(savedAt) > limit;
  return now - last > limit;
}

/** 실행기가 저장한 명단을 지금 권한 명단에 있는 분으로 좁혀 썼을 때 붙는 말(체크리스트도 같은 말을 쓴다) */
export const PEOPLE_NARROWED = '지금 권한 명단 파일에도 있는 분만';

/** 화면을 연 뒤(saved) 다른 분이 켜기·요일·시각을 바꿔 저장했으면(now) 그 값에 내가 고친 것(mine)만 얹은 설정, 아니면 undefined */
export function laterTaskConfig(mine: ITaskConfig, saved: ITaskConfig | undefined, now: ITaskConfig | undefined): ITaskConfig | undefined {
  if (!saved || !now || now.savedAt === saved.savedAt || JSON.stringify(now.features) === JSON.stringify(saved.features)) return undefined;
  return { ...now, features: mergeChanged(mine.features, saved.features, now.features) };
}

/**
 * 실행기가 믿은 명단의 출처(people)를 쉬운 말로(R3U-21). 실행기는 'record' 또는 'config (까닭)'을 돌려준다.
 * 까닭 키만 한국어로 바꾸고, 실행기 원문은 detail로(화면이 접은 '자세히'에 둔다)
 */
export function peopleSourceText(people: string): { text: string; detail?: string } {
  if (!people) return { text: '' };
  if (people === 'record') return { text: '관리자·담당자 명단: 권한 명단 사용' };
  // 실행기 v21부터: 권한 명단 파일이 없으면 앱처럼 기본 관리자만 믿는다(R4F-10)
  if (/^default admin only/i.test(people)) return { text: "관리자·담당자 명단: 기본 관리자만(권한 명단 파일이 없음. 담당자·권한에서 '명단 옮기기 확인')" };
  // 실행기 v20: 믿을 버전이 없거나 읽기 오류면 저장한 명단을 지금 권한 명단에 있는 분으로 좁히고 ' narrowed to the current role list'를 붙인다(R3C-8)
  const narrowRe = / ?narrowed to the current role list\s*$/i;
  const narrowed = narrowRe.test(people);
  const why = people.replace(narrowRe, '').replace(/^config ?/, '').replace(/^\(|\)$/g, '').trim();
  const head = '관리자·담당자 명단: 이 화면에 저장한 명단 사용';
  const tail = narrowed ? `, ${PEOPLE_NARROWED}` : '';
  if (!why) return { text: `${head}(권한 명단 없음${tail})` };
  if (/^role list missing/i.test(why)) return { text: `${head}(권한 명단 파일이 없음${tail})` };
  if (/^no version saved by the default admin/i.test(why)) return { text: `${head}(기본 관리자가 저장한 권한 명단 버전이 없음${tail})` };
  if (/^role list unreadable/i.test(why)) return { text: `${head}(권한 명단 파일을 읽지 못함${tail})`, detail: why.slice(0, 300) };
  return { text: `${head}(권한 명단을 쓰지 못함${tail})`, detail: why.slice(0, 300) };
}

function checkText(out: ITaskOut): string {
  const roles = Array.isArray(out.graphRoles) ? (out.graphRoles as string[]) : [];
  const site = String(out.site || '');
  const pim = String(out.pim || '');
  const folder = String(out.folder || '');
  const people = String(out.people || '');
  const parts = [
    `실행기 Microsoft 365 권한 ${roles.length}개`,
    // 실행기가 믿은 관리자·담당자 명단의 출처(R2F-9): 권한 명단(판 사슬) 또는 이 화면에 저장한 명단
    peopleSourceText(people).text,
    site === 'ok' ? '앱 설정 사이트 읽기·쓰기 정상' : `앱 설정 사이트: ${site.slice(0, 160)}`,
    folder === 'ok' ? '관리자 기록 폴더 정상' : folder ? `관리자 기록 폴더: ${folder.slice(0, 160)}` : '',
    pim === 'ok' ? '관리자 역할 읽기 정상' : pim ? `관리자 역할 읽기 실패(위험한 일은 멈춤): ${pim.slice(0, 160)}` : ''
  ].filter(Boolean);
  const detail = peopleSourceText(people).detail;
  return `${out.ok ? '✔' : '✖'} ${parts.join(' · ')}${detail ? `${CHECK_DETAIL}${detail}` : ''}`;
}


interface IDutyChange {
  kind: string;
  added?: string[];
  removed?: string[];
  renamed?: number;
}
const dutyName = (k: string): string => {
  const d = DUTY_KINDS.filter((x) => x.key === k)[0];
  return d ? d.short : k;
};
/** '경건반 2명 더함·1명 뺌·이름 고침 1명' */
const dutyChangeText = (c: IDutyChange): string => {
  const parts = [
    c.added && c.added.length ? `${c.added.length}명 더함` : '',
    c.removed && c.removed.length ? `${c.removed.length}명 뺌` : '',
    num(c.renamed) ? `이름 고침 ${num(c.renamed)}명` : ''
  ].filter(Boolean);
  return `${dutyName(c.kind)} ${parts.join('·')}`;
};

/**
 * 실행기가 권한 명단을 아직 믿지 못한 까닭·그동안 믿은 분·풀리는 길(R5F-1·R6F-5·R6U-3). people = 실행기 v23이 알린 명단 출처(Trusted-People.source).
 *  - 파일 없음: 기본 관리자만 믿음 → '명단 옮기기 확인'
 *  - 기본 관리자가 저장한 버전 없음: 이 화면에 저장한 명단 가운데 지금 권한 명단에도 있는 분 → '명단 다시 저장'(또는 다시 만들기)
 *  - 버전이 너무 많음: 같은 좁힌 명단 → 기본 관리자가 '명단 다시 저장'(R8U-3)
 *  - 읽기 실패: 같은 좁힌 명단 → 실행마다 다시 읽음(계속되면 '연결 확인')
 *  - 모름(예전 실행기): 까닭을 단정하지 않는다
 */
export function rolesPendingText(people?: unknown): { why: string; trusted?: string; fix: string } {
  const p = String(people || '');
  const narrowed = '이 화면에 저장한 명단 가운데 지금 권한 명단에도 있는 분';
  if (/^default admin only|role list missing/i.test(p))
    return {
      why: '권한 명단 파일이 없어(명단 옮기기 전이거나 파일이 지워짐)',
      trusted: '기본 관리자',
      fix: "기본 관리자가 ⚙️ 관리 › 담당자·권한에서 '명단 옮기기 확인'을 누르면(파일이 지워졌으면 먼저 사이트 휴지통에서 복원) 다음 실행부터 그대로 됩니다."
    };
  if (/no version saved by the default admin/i.test(p))
    return {
      why: '권한 명단 파일에 기본 관리자가 저장한 버전이 없어(오래되어 버전 기록에서 지워졌거나 기본 관리자를 바꿔 배포함)',
      trusted: narrowed,
      fix: "기본 관리자가 ⚙️ 관리 › 담당자·권한 맨 위에서 명단을 확인하고 '명단 다시 저장'(믿을 수 없다고 나오면 '이 내용으로 다시 만들기')을 누르면 다음 실행부터 그대로 됩니다."
    };
  // 버전이 너무 많으면 다음 실행에도 똑같이 멈추므로 풀리는 길을 따로 말한다(R8U-3)
  if (/too many versions/i.test(p))
    return {
      why: '권한 명단 파일의 버전이 너무 많아(150개 넘음) 확인하지 못해',
      trusted: narrowed,
      fix: "기본 관리자가 ⚙️ 관리 › 담당자·권한 맨 위에서 명단을 확인하고 '명단 다시 저장'을 누르면 다음 실행부터 그대로 됩니다."
    };
  // 잠깐인지 계속되는 오류(권한 없음 등)인지 모르므로 '잠깐'이라 단정하지 않는다(R8U-3)
  if (/unreadable|read role list/i.test(p))
    return {
      why: '권한 명단 파일을 읽지 못해',
      trusted: narrowed,
      fix: "실행할 때마다 다시 읽습니다. 같은 안내가 계속되면 위 '연결 확인'으로 까닭을 봐 주세요."
    };
  return {
    why: '권한 명단을 아직 확인하지 못해',
    fix: "기본 관리자가 ⚙️ 관리 › 담당자·권한에서 명단을 확인('명단 옮기기 확인' 또는 '명단 다시 저장')하면 다음 실행부터 그대로 됩니다."
  };
}

/** 명단을 믿지 못해 거절한 목표·명단 파일 결과(R6U-3: '관리자가 아닌 분'·'다시 저장해 주세요'라고 단정하지 않음) */
function rolesPendingError(error: string, people?: unknown): string {
  const t = rolesPendingText(people);
  const file = /graduate/i.test(error) ? '졸업생 정리 명단' : '담임 비밀번호 권한 목표 파일';
  const who = t.trusted ? `${t.why} ${t.trusted}만 믿었는데, ${file}을 마지막으로 저장한 분이 그 안에 없어` : `${t.why} ${file}을 마지막으로 저장한 분을 확인할 수 없어`;
  return `✖ ${who} 실행하지 않았습니다. ${t.fix} 파일을 다시 저장할 필요는 없습니다.`;
}

/** 마지막 결과 한 줄 */
export function resultText(k: TaskKey, r: IResult): string {
  // 실행기 v22: 권한 명단을 아직 믿지 못해(옮기기 전·파일 없음) 기본 관리자만 믿은 탓이면 풀리는 길을 함께(R5F-1)
  if (!r.ok && r.error) return r.rolesPending ? rolesPendingError(String(r.error), r.people) : `✖ ${taskErrorText(String(r.error))}`;
  const failed = Array.isArray(r.failed) ? r.failed.length : 0;
  if (k === 'au') {
    const big = num(r.bigMoveHeld);
    return `${failed ? '✖' : '✔'} 새 관리 단위 ${num(r.created)}개 · 학생 넣기 ${num(r.added)}명 · 빼기 ${num(r.removed)}명 · 담임 권한 주기 ${num(r.rolesAdded)}명 · 거두기 ${num(r.rolesRemoved)}명${
      num(r.heldRemove) ? ` · 빼기 미룸 ${num(r.heldRemove)}명` : ''
    }${big || num(r.bigMoveRoles) ? ` · 한 번에 학생 ${big}명·담임 권한 ${num(r.bigMoveRoles)}개가 빠지게 되어 아무것도 바꾸지 않고 멈춤(아래 '많이 빠져도 맞추기')` : ''}${
      Array.isArray(r.heldClasses) && r.heldClasses.length ? ` · 빼기 미룬 반 ${(r.heldClasses as string[]).join(', ')}` : ''
    }${failed ? ` · 실패 ${failed}건` : ''}`;
  }
  if (k === 'folder') {
    // 실행기 v23: 아직 사이트 권한을 물려받는 폴더는 명단을 믿기 전에는 상속을 끊지 않고 기다린다(R6C-2)
    if (r.waitInherit) {
      const t = rolesPendingText(r.people);
      return `△ 관리자 기록 폴더가 아직 사이트 권한을 그대로 물려받고 있고, ${t.why} 폴더 권한을 바꾸지 않고 기다렸습니다(그동안은 사이트 구성원도 이 폴더를 열 수 있음). ${t.fix}`;
    }
    const added = Array.isArray(r.added) ? r.added.length : 0;
    const removed = Array.isArray(r.removed) ? r.removed.length : 0;
    return `${failed ? '✖' : '✔'} ${r.broke ? '권한 상속 해제 · ' : ''}${r.ownerMissing ? '사이트 소유자 그룹을 다시 넣지 못함(사이트 소유자가 확인 필요) · ' : ''}편집 권한 주기 ${added}명 · 빼기 ${removed}명${
      num(r.heldRemove) ? (r.rolesPending ? ` · ${rolesPendingText(r.people).why} ${num(r.heldRemove)}명은 빼지 않음. ${rolesPendingText(r.people).fix}` : ' · 넣기 실패가 있어 빼기 미룸') : ''
    }${failed ? ` · 실패 ${failed}건` : ''}`;
  }
  if (k === 'graduates') {
    const c = (r.counts || {}) as { [k: string]: number };
    return `${r.ok ? '✔' : '✖'} 막음 ${num(c.blocked)}명 · 지움 ${num(c.deleted)}명 · 기다림 ${num(c.waiting)}명${num(c.skipped) ? ` · 건드리지 않음 ${num(c.skipped)}명` : ''}${num(c.failed) ? ` · 실패 ${num(c.failed)}명` : ''}`;
  }
  if (k === 'calendar')
    return r.ok
      ? `✔ 학사력 일정 ${num(r.events)}개(${r.from === 'account' ? '학사력 계정에서' : '공개 주소에서'})${r.accountError ? ` · 학사력 계정은 못 읽음: ${taskErrorText(String(r.accountError))}` : ''}`
      : '✖ 실패(까닭을 받지 못함). \'지금 실행\'으로 다시 해 보세요.';
  if (k === 'duty') {
    const changes = Array.isArray(r.changes) ? (r.changes as IDutyChange[]) : [];
    const errs = Array.isArray(r.kindErrors) ? (r.kindErrors as { kind: string }[]) : [];
    const held = Array.isArray(r.held) ? (r.held as { kind: string }[]) : [];
    const skipped = Array.isArray(r.skipped) ? (r.skipped as { kind: string }[]) : [];
    const un = Array.isArray(r.unresolved) ? r.unresolved.length : 0;
    if (!num(r.kinds)) return '✔ 그룹을 정해 둔 지도가 없어 할 일이 없습니다(관리 › 지도 당번 선생님에서 그룹 정하기).';
    const mark = errs.length || held.length ? '✖' : skipped.length || un ? '△' : '✔';
    const parts = [
      changes.length ? changes.map(dutyChangeText).join(' · ') : '바꾼 지도 없음(엑셀 명단이 그룹과 같음)',
      held.length ? `많은 분이 빠지게 되어 멈춘 지도: ${held.map((h) => dutyName(h.kind)).join(', ')}(아래 '많이 빠져도 맞추기')` : '',
      errs.length ? `못 한 지도: ${errs.map((e) => dutyName(e.kind)).join(', ')}(까닭은 '자세히'에서 확인)` : '',
      skipped.length ? `그대로 둔 지도: ${skipped.map((x) => dutyName(x.kind)).join(', ')}(까닭은 '자세히'에서 확인)` : '',
      un ? `계정을 연결해야 하는 같은 이름 선생님 ${un}명` : ''
    ].filter(Boolean);
    return `${mark} ${parts.join(' · ')}`;
  }
  if (k === 'roster') {
    const added = Array.isArray(r.added) ? r.added.length : 0;
    const removed = Array.isArray(r.removed) ? r.removed.length : 0;
    const noAcct = Array.isArray(r.noAccount) ? r.noAccount.length : 0;
    if (r.noSheet) return `✔ 학적변동 엑셀에 ${num(r.year)}학년도 시트가 아직 없어 할 일이 없습니다.`;
    // 앱 설정에 명단 학년도 표시가 없어 파일로 정했으면 무엇으로 정했는지 함께(검토 10회차 K1)
    const from = r.rosterYearFrom === 'msAccount' ? '(MS 계정 앞자리로 봄)' : r.rosterYearFrom === 'enrollSheet' ? '(수강 시트 학년도로 봄)' : '';
    if (r.waitNewYear) return `✔ ${ROSTER_WAIT_TEXT}. 학생 시트 ${num(r.rosterYear)}학년도${from}, 실행기 ${num(r.year)}학년도.`;
    if (r.waitOldRoster) return `△ 학생 시트 ${num(r.rosterYear)}학년도${from}, 실행기 ${num(r.year)}학년도: ${ROSTER_OLD_TEXT}`;
    if (r.held) {
      const h = r.held as { adds?: number; removes?: number };
      return `✖ 넣기 ${num(h.adds)}명·빼기 ${num(h.removes)}명으로 한꺼번에 많이 바뀌게 되어 아무것도 바꾸지 않고 멈춤(아래 '많아도 반영하기')`;
    }
    const parts = [
      added || removed ? `명단에 넣음 ${added}명 · 뺌 ${removed}명` : failed ? '넣거나 빼지 못함' : '바꿀 것 없음(명단이 학적변동과 맞음)',
      num(r.kept) ? `휴학이라 그대로 둠 ${num(r.kept)}명` : '',
      num(r.future) ? `날짜가 아직 안 된 기록 ${num(r.future)}건` : '',
      noAcct ? `MS 계정을 못 찾아 'MS 계정' 칸을 비워 둔 학생 ${noAcct}명` : '',
      failed ? `실패 ${failed}건` : '',
      r.relockFailed ? "학생 시트 보호를 다시 걸지 못함(엑셀에서 시트 보호를 다시 걸어 주세요)" : ''
    ].filter(Boolean);
    return `${failed || r.relockFailed ? '✖' : noAcct ? '△' : '✔'} ${parts.join(' · ')}`;
  }
  return r.ok ? '✔ 정상' : '✖ 실패';
}



function ResultDetail(p: { k: TaskKey; r: IResult }): React.ReactElement | null {
  const { r } = p;
  const lines: string[] = [];
  if (Array.isArray(r.failed)) (r.failed as unknown[]).slice(0, 20).forEach((x) => lines.push(`실패: ${String(x)}`));
  if (p.k === 'au' && num(r.missing)) lines.push(`학생·담임 계정을 찾지 못한 주소 ${num(r.missing)}개(그 반은 빼기를 미룸)`);
  if (p.k === 'au' && num(r.refused)) lines.push(`학생 계정 모양이 아니거나 관리자인 주소 ${num(r.refused)}개는 넣지 않음`);
  if (p.k === 'au' && Array.isArray(r.duplicates) && r.duplicates.length) lines.push(`같은 반 관리 단위가 두 개 이상: ${(r.duplicates as string[]).join(', ')}(첫 것만 맞춤)`);
  if (p.k === 'duty') {
    ((Array.isArray(r.changes) ? r.changes : []) as IDutyChange[]).forEach((c) => {
      const parts: string[] = [];
      if (c.added && c.added.length) parts.push(`더한 분 ${c.added.join(', ')}`);
      if (c.removed && c.removed.length) parts.push(`뺀 분 ${c.removed.join(', ')}`);
      if (num(c.renamed)) parts.push(`이름 고침 ${num(c.renamed)}명`);
      lines.push(`${dutyName(c.kind)}: ${parts.join(' / ')}`);
    });
    ((Array.isArray(r.held) ? r.held : []) as { kind: string; removed?: number; before?: number; after?: number }[]).forEach((h) =>
      lines.push(`${dutyName(h.kind)}: ${num(h.before)}명에서 ${num(h.removed)}명이 빠지게 되어 바꾸지 않았습니다. 그룹이 맞으면 '많이 빠져도 맞추기'를 눌러 주세요.`)
    );
    ((Array.isArray(r.kindErrors) ? r.kindErrors : []) as { kind: string; error?: string }[]).forEach((e) => lines.push(`${dutyName(e.kind)}: ${dutyErrorText(e.error)}`));
    ((Array.isArray(r.skipped) ? r.skipped : []) as { kind: string; why?: string }[]).forEach((x) =>
      lines.push(
        `${dutyName(x.kind)}: ${x.why === 'no file' ? '당번표 엑셀이 아직 없어 건너뛰었습니다(지도 당번 화면에서 먼저 만들기).' : '그룹에서 읽은 명단이 비어 엑셀을 그대로 두었습니다. 관리 › 지도 당번 선생님에서 그룹을 확인해 주세요.'}`
      )
    );
    if (Array.isArray(r.unresolved) && r.unresolved.length)
      lines.push(`${(r.unresolved as string[]).join(', ')}: 같은 이름 선생님이 있어 구분하지 못하고 기본 이름으로 넣었습니다. 관리 › 같은 이름 선생님에서 계정을 연결해 주세요.`);
    // 이번 실행에 바뀐 것이 있으면 기록 맨 앞이 이번 실행이라 건너뜀
    const hasNow = Array.isArray(r.changes) && r.changes.length > 0;
    ((Array.isArray(r.history) ? r.history : []) as { at?: string; changes?: IDutyChange[] }[]).slice(hasNow ? 1 : 0, hasNow ? 6 : 5).forEach((h) => {
      if (h && h.at && Array.isArray(h.changes)) lines.push(`예전 ${stamp(h.at)}: ${h.changes.map(dutyChangeText).join(' · ')}`);
    });
  }
  if (p.k === 'roster') {
    const list = (x: unknown): string[] => (Array.isArray(x) ? (x as unknown[]).map(String) : []);
    if (list(r.added).length) lines.push(`명단에 넣은 학생: ${list(r.added).join(', ')}`);
    if (list(r.removed).length) lines.push(`명단에서 뺀 학생: ${list(r.removed).join(', ')}`);
    if (list(r.noAccount).length) lines.push(`MS 계정을 못 찾은 학생: ${list(r.noAccount).join(', ')}(MS 계정을 만든 뒤 학생 통합 자료 '학생' 시트의 'MS 계정' 칸에 적어 주세요)`);
    // 이번 실행이 남긴 맨 앞 기록은 위 결과 줄과 같아 '예전'으로 다시 보이지 않게 한다(검토 8회차 I8)
    rosterPastLines(r, stamp).forEach((l) => lines.push(l));
  }
  if (!lines.length) return null;
  return (
    <details style={{ marginTop: 6 }}>
      <summary className={styles.muted}>자세히</summary>
      <ul className={styles.muted} style={{ margin: '4px 0', paddingLeft: 18 }}>
        {lines.map((l, i) => (
          <li key={i}>{l}</li>
        ))}
      </ul>
    </details>
  );
}

/** ① 담임 권한: 역할 고르기·목표 파일 상태·많이 빠져도 맞추기 */
function AuExtra(p: { graph: Graph; data: IAppData; allowed: string[]; busy: boolean; canForce: boolean; onForce: () => void }): React.ReactElement {
  const [ask, askEl] = useConfirm();
  const { graph, data } = p;
  const [cur, setCur] = React.useState<{ roleId: string; at?: string; by?: string; n: number } | undefined>();
  const [note, setNote] = React.useState<string | undefined>();
  const [working, setWorking] = React.useState(false);
  useLeaveGuard(working);
  const load = React.useCallback(() => {
    readAuWant(graph, data.settingsLoc)
      .then((w) => setCur(w ? { roleId: w.roleId, at: w.at, by: w.by, n: (w.classes || []).length } : undefined))
      .catch(() => undefined);
  }, [graph, data.settingsLoc]);
  React.useEffect(load, [load]);
  const shown = (cur && cur.roleId) || ROLES[0].id;
  const write = async (roleId?: string): Promise<void> => {
    setWorking(true);
    setNote(undefined);
    try {
      const r = await syncAuWant(graph, data.settingsLoc, data, wantFromData(data).want, roleId, { allowed: p.allowed, shown });
      setNote(r === 'held' ? '목표를 마지막으로 쓴 분이 이제 관리자·담당자가 아닙니다. 위의 역할이 맞는지 확인한 뒤 한 번 더 눌러 주세요.' : r === 'skipped' ? '학생 명단을 읽지 못해 목표를 쓰지 않았습니다.' : r === 'same' ? '이미 지금 명단과 같습니다.' : '지금 명단으로 목표를 저장했습니다. 다음 실행 때 맞춥니다.');
      load();
    } catch (e) {
      setNote(`저장하지 못했습니다. ${friendlyError(e)}`);
    } finally {
      setWorking(false);
    }
  };
  return (
    <div style={{ marginTop: 8 }}>
      <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', alignItems: 'flex-end' }}>
        <Dropdown
          label="담임에게 줄 역할(자기 반 학생에게만)"
          selectedKey={shown}
          options={ROLES.map((r) => ({ key: r.id, text: `${r.name} — ${r.note}` }))}
          onChange={(_, o) => o && write(String(o.key))}
          disabled={p.busy || working || isTestEnv()}
          styles={{ root: { width: '100%', maxWidth: 420 }, dropdownItem: { height: 'auto', whiteSpace: 'normal' }, title: ['rsWrap', { whiteSpace: 'normal', height: 'auto', minHeight: 32, lineHeight: 18, paddingTop: 6, paddingBottom: 6 }] }}
        />
        <DefaultButton text="명단으로 목표 다시 쓰기" disabled={p.busy || working || isTestEnv()} onClick={() => write()} />
        {p.canForce && (
          <DefaultButton
            text="많이 빠져도 맞추기"
            disabled={p.busy || working || isTestEnv()}
            onClick={async () => {
              if (await ask('지난 실행에서 한 번에 많은 학생이 관리 단위에서 빠지게 되어 멈췄습니다. 새 학년도 명단으로 바꾼 직후라면 정상입니다. 명단이 맞는지 확인했다면 이번 한 번만 모두 맞춥니다.', '모두 맞추기')) p.onForce();
            }}
          />
        )}
      </div>
      {askEl}
      <div className={styles.muted} style={{ marginTop: 4 }}>
        고르면 바로 저장되고, 실행은 이 기능을 켜고 저장한 뒤 다음 예약 때입니다. {cur ? `담임 권한 목표: ${cur.n}개 반 · ${cur.by || ''} ${stamp(cur.at)} 저장` : '목표 파일이 아직 없습니다. 기능을 켜고 저장하면 만듭니다.'} · 관리 화면을 열 때 명단이 바뀌었으면 앱이 목표를 다시 씁니다.
      </div>
      {note && <div className={styles.muted}>{note}</div>}
    </div>
  );
}

