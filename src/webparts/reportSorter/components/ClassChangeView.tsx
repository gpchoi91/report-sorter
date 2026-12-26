import * as React from 'react';
import { useLeaveGuard } from './useLeaveGuard';
import { openRemindList } from '../services/remindList';
import { refreshDigests } from '../services/todayDigest';
import {
  Checkbox,
  DefaultButton,
  Link,
  MessageBar,
  MessageBarType,
  PrimaryButton,
  ProgressIndicator,
  Spinner,
  SpinnerSize,
  TextField
} from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import {
  DEFAULT_CONFIG,
  IAppConfig,
  IAppData,
  IAppSettings,
  IPerson,
  classChangeManagerDenied,
  classChangeManagerPending,
  classChangeManagers,
  firstDenial,
  isClassChangeManager,
  managerWho,
  saveSettingsAs
} from '../services/config';
import { Graph, IChatAttachment, friendlyError, isStatus } from '../services/graph';
import { chatFailText, mayHaveArrived, maybeAskText } from '../services/limits';
import {
  IFailedRemind,
  INotRemoved,
  IPruneFail,
  IQueued,
  IRemindCarry,
  PRUNE_GONE_MSG,
  RemindQueue,
  failedGroupText,
  notRemovedGroups,
  pruneFailCause,
  pruneFailText,
  pruneWarns,
  tellWarns,
  remindCarry,
  remindHasNews,
  sentTodayFail,
  shortCause,
  unreadCauseText,
  withCarry
} from '../services/remindQueue';
import { shortName } from '../services/classify';
import { ACCOUNTS_LOADING_MSG, denyMessage, managerDenyMsg, HOMONYM_CELL_MSG, ambiguousName, appHomonyms, homonymEmail, homonymKnown, homonymMissingMsg, nameBase, nameKey, nameParen, sharedEmails } from '../services/names';
import { loadWorkbook, sheetToRows } from '../services/excelSplit';
import { useSchoolAccounts } from './useSchoolAccounts';
import { homeroomLabeler, quietWithoutSentAt, remindKey } from '../services/classChange';
import { IScheduleGrid } from '../services/schedule';
import { loadSchedule } from '../services/scheduleSource';
import { localAccounts } from '../services/access';
import { ITeacher, attachmentId, matchHomeroom, loadTeacherList, teacherSource } from '../services/teachers';
import {
  IChangeSet,
  INotice,
  Role,
  noticeGroup,
  REMIND_LIST,
  buildNotices,
  SharedTarget,
  sharedNote,
  splitSharedNotice,
  changeDates,
  coveredDates,
  dateKey,
  dateLabel,
  lateToday,
  noticeHtml,
  offDayNote,
  parseChangeWorkbook,
  remapDates,
  changeSources,
  knownCoverSlots,
  planConfirmCounts,
  planReminders,
  remindResultText,
  IRemindPlan,
  pruneRetryLeft,
  sentBeforeText,
  sendConfirmText,
  staleExamples,
  staleReminders,
  goneSourceReminders,
  goneSourceRemindText,
  IProtectGone,
  IPrunedRemind,
  protectedGoneReminders,
  protectGoneLines,
  protectGoneLinkAt,
  confirmProtect,
  prunedRemindText,
  todayTooLate
} from '../services/classChange';
import { FeatureIntro, FeaturePivot, Guide, FeatureTitle, useFirstTab, useFirstTabAfterCheck } from './Guide';
import { ExamView } from './ExamView';
import { ManagerPicker } from './ManagerPicker';
import { audit } from '../services/audit';
import { useConfirm } from './Confirm';
import { RemindQueueView } from './RemindQueueView';
import { RemindLog } from './RemindLog';
import { isClassChangeRow } from '../services/remindLog';
import { ensureRemindColumns, isKept } from '../services/dutyRemind';

import { featureLink } from '../services/enrollment';
import { ExternalFluentLink } from './ExternalLink';

interface IProps {
  data: IAppData;
  graph: Graph;
  config: IAppConfig;
  appName: string;
  appLink?: string;
  onSettings: (s: IAppSettings) => void;
}

/** maybe = 응답이 끊겨 이미 받았을 수 있음(다시 보내기 전에 묻는다, R3G-1) */
type Status = { state: 'wait' | 'sending' | 'ok' | 'fail' | 'skip'; error?: string; maybe?: boolean };

const CHAT_FOLDER = 'Microsoft Teams 채팅 파일';
/** 결과 안내의 '예약된 당일 알림 보기'가 내려갈 곳 */
const REMIND_QUEUE_ANCHOR = 'rs-remind-queue';

/** '예약된 당일 알림'으로 가기(이 화면 위쪽에 있다, R15U-4) */
const scrollToQueue = (): void => {
  const el = document.getElementById(REMIND_QUEUE_ANCHOR);
  if (el) el.scrollIntoView({ behavior: 'smooth', block: 'start' });
};

/**
 * 이번 엑셀에서 빠져 지우려 했지만 지우지 못한 알림 안내(R14U-3). '못 건 알림'과 따로, 한 번만 말한다
 * (옆의 '못 건 알림 다시 걸기'가 이 줄을 다시 거는 것처럼 읽히지 않게).
 * R15U-4: '예약된 당일 알림'은 결과 막대보다 위에 있다('위'). 예외로 끝난 줄은 지워졌을 수도 있어 '확인하지 못한 알림'으로 따로 모으고
 * 까닭 글은 한 번만, 끝 마침표를 떼어 괄호에 넣는다. 지우지 못한 줄은 까닭(그사이 바뀜·다른 화면이 바꾸는 중)을 붙인다(R15U-5)
 */
export function notRemovedText(list: INotRemoved[]): string {
  const g = notRemovedGroups(list);
  return (
    [
      g.kept ? `이번 엑셀에서 빠졌지만 지우지 못한 알림 ${g.kept}건(아직 갈 수 있음): ${g.keptNames}.` : '',
      g.unread
        ? `이번 엑셀에서 빠져 지우려 했지만 지웠는지 확인하지 못한 알림 ${g.unread}건${unreadCauseText(g.unreadCause)}: ${g.unreadNames}.`
        : ''
    ]
      .filter(Boolean)
      .join(' ') + ' 남아 있으면 위 ‘📬 예약된 당일 알림’에서 지워 주세요.'
  );
}

const GROUPS: { key: Role; label: string; desc: string }[] = [
  { key: 'original', label: '🔴 원래 선생님', desc: '출장·결강 등으로 수업이 빠지는 선생님' },
  { key: 'changed', label: '🔵 변경된 선생님', desc: '보강하거나 수업이 새로 들어가는 선생님' },
  { key: 'homeroom', label: '🟢 담임 선생님', desc: '수업이 바뀌는 반의 담임' }
];

function defaultTexts(myName: string): { head: string; foot: string } {
  return {
    head: '{이름} 선생님, 안녕하세요. 수업 변경 내용을 알려 드립니다.',
    foot: '자세한 내용은 첨부한 엑셀 파일을 확인해 주세요.\n문의: {담당자} 선생님'
  };
}

function loadTexts(myName: string, shared?: { head: string; foot: string }): { head: string; foot: string } {
  if (shared && typeof shared.head === 'string' && typeof shared.foot === 'string') return shared;
  return defaultTexts(myName);
}

interface IRecipient {
  notice: INotice;
  teacher?: ITeacher;
  /** 같은 이름이 여럿이면 경고 */
  note?: string;
  /** 같은 이름 선생님이 여럿(처음엔 꺼 둠) */
  ambiguous?: boolean;
}

export function ClassChangeView(props: IProps): React.ReactElement {
  const { data, graph, config } = props;
  const myId = data.me.id;
  const myName = shortName(data.me.displayName);
  // 받는 선생님은 수업 변경 안내 기능을 못 여니, 처음 화면의 '오늘 한눈에'(당일 바뀐 수업)로 보낸다
  const ccLink = featureLink(props.appLink, 'today');

  const [teachers, setTeachers] = React.useState<ITeacher[] | undefined>();
  const [base, setBase] = React.useState<IScheduleGrid | undefined>();
  const [baseErr, setBaseErr] = React.useState<string | undefined>();
  const [loadErr, setLoadErr] = React.useState<string | undefined>();

  const [file, setFile] = React.useState<File | undefined>();
  const [parsing, setParsing] = React.useState(false);
  const [parseErr, setParseErr] = React.useState<string | undefined>();
  const [set, setSet] = React.useState<IChangeSet | undefined>();
  const [dateMap, setDateMap] = React.useState<{ [from: string]: string }>({});
  const [off, setOff] = React.useState<{ [name: string]: boolean }>({});
  const [focus, setFocus] = React.useState<string | undefined>();
  const [dragOver, setDragOver] = React.useState(false);
  const inputRef = React.useRef<HTMLInputElement>(null);

  const [texts, setTexts] = React.useState(() => loadTexts(myName, data.settings.classChangeTexts));
  /** 열 때(또는 보냈을 때)의 문구: 지금 것과 다르면 적던 것 */
  const [texts0, setTexts0] = React.useState(texts);
  const [attach, setAttach] = React.useState(true);
  const [remind, setRemind] = React.useState(true);

  const [phase, setPhase] = React.useState<'edit' | 'sending' | 'done'>('edit');
  useLeaveGuard(phase === 'sending', 'classChange');
  const [status, setStatus] = React.useState<{ [name: string]: Status }>({});
  const [stepText, setStepText] = React.useState('');
  const [sendErr, setSendErr] = React.useState<string | undefined>();
  const [remindResult, setRemindResult] = React.useState<
    | {
        ok: number;
        updated?: number;
        removed?: number;
        /** 지우려던 알림을 그사이 자동 보내기가 이미 보냄(R13C-1) */
        sentBefore?: number;
        today?: number;
        same?: number;
        error?: string;
        url?: string;
        /** 이 엑셀에 없는 날의 예전 알림(3회차 C2: 지우지 않고 알리기만) */
        stale?: { name: string; date: string }[];
        /** 이번 엑셀에 없는 수업변경 시간표 변경의 아직 안 간 예약 알림(R23F-1·R24C-1: 지우지 않고 참고로 알리기만) */
        goneSrc?: { name: string; date: string; from: string[]; mixed?: boolean }[];
        /** 받는 사람에서 끈 분의 알림에 남은 취소된 수업(쓰기 없음, 알리기만) */
        protectGone?: IProtectGone[];
        /** 덜어 내기로 지우거나 그 수업 줄만 뺀 알림(이름·날짜, 받는 분께 직접 알릴 할 일) */
        pruned?: IPrunedRemind[];
        /** 못 건 알림(받는 분·날짜와 짧은 까닭). 까닭별로 묶어 보인다(R18U-1) */
        failed?: IFailedRemind[];
        /** 이번 엑셀에서 빠져 지우려 했지만 지우지 못한 알림(까닭별, R14U-3: '못 건 알림'과 따로, R15U-4) */
        notRemoved?: INotRemoved[];
        retry?: IRecipient[];
        /**
         * 이번 엑셀에서 빠진 분의 알림에서 빠진 수업을 덜어 내지 못한 알림(remindKey, R19C-2). '못 건 알림 다시 걸기'가 이 알림만 다시 읽어
         * 다시 덜어 낸다(그대로 두면 취소된 수업 변경이 적힌 알림이 아침에 감)
         */
        pruneRetry?: string[];
        /** 덜어 내기 실패(R20U-1: '못 건 알림'과 따로 센다. 다시 하지 않는 것(그사이 감)도 여기에) */
        pruneFailed?: IPruneFail[];
        /** 다시 걸기로 덜어 내려던 알림이 그사이 이미 고쳐져 있음 */
        pruneAlready?: number;
        /** 예약 목록을 읽거나 열지 못해 아무것도 하지 못함: 다시 걸 때 빠진 분의 알림 덜어 내기(prune)도 처음처럼 다시 한다(R19C-2) */
        pruneAll?: boolean;
      }
    | undefined
  >();
  const [remindVer, setRemindVer] = React.useState(0);
  const [ask, confirmEl] = useConfirm();
  const managers = classChangeManagers(config, data.settings);
  // 담당자 바꾸기는 관리자와 담당자만(모두 사용으로 열어 둔 때도)
  // 담당자 판정은 처음 화면이 앱 시작 때 읽은 학교 계정 목록과 같은 것으로(화면마다 달라지지 않게, I1·C2).
  // 이 화면이 다시 읽는 동안(teachers 비움)에도 판정이 흔들리지 않는다. 읽는 중이면 이름만 적힌 담당자는 열지 않는다
  const school = useSchoolAccounts();
  const mgrWho = React.useMemo(
    // 처음 화면 밖(Provider 없음)에서 읽기에 실패하면 failed로(영영 '확인 중'에 머물지 않게, 4회차 I5)
    () => managerWho(data, { school: school || localAccounts(teachers, !!loadErr) }),
    [data, school, teachers, loadErr]
  );
  const canManage = isClassChangeManager(config, data, myName, mgrWho);
  const mgrPending = !canManage && classChangeManagerPending(config, data, myName, mgrWho);
  const mgrDenied = !canManage && classChangeManagerDenied(config, data, myName, mgrWho);
  const mgrDenyText = (): string => {
    const d = firstDenial(managers.filter((p) => !(p.email || '').trim()).map((p) => p.name), mgrWho!);
    return d && d.check.why !== 'homonym' ? denyMessage(d.check, d.name, 'manager') : managerDenyMsg('수업 변경');
  };
  const managerNames = managers.map((p) => p.name).join(', ') || myName;
  const withManager = (t: string): string => t.replace(/\{\s*담당자\s*\}/g, managerNames);
  const [mgrEdit, setMgrEdit] = React.useState<IPerson[] | undefined>();
  // 탭: 수업 변경 안내 / 시험 감독 알림(담당자 같음, 관리자·담당자에게만)
  const firstTab = useFirstTab('classChange', { exam: canManage });
  const [tab, setTab] = React.useState<string>(firstTab);
  // 이름만 적힌 담당자: 확인이 끝나면 한 번 처음 탭으로(사용자가 탭을 누르지 않았으면, 4회차 I2)
  const pickTab = useFirstTabAfterCheck(firstTab, !!mgrWho && mgrWho.acct === 'loading', tab, setTab);
  const [handover, setHandover] = React.useState<string | undefined>();

  // 선생님 계정 + 학기 시간표
  const load = React.useCallback(() => {
    setLoadErr(undefined);
    setTeachers(undefined);
    const upn = data.me.userPrincipalName || data.me.mail || '';
    loadTeacherList(graph, teacherSource(config, data.settings, DEFAULT_CONFIG.teacherGroupMail), upn)
    .then(setTeachers)
      .catch((e) =>
        setLoadErr(isStatus(e, 403) ? '선생님 목록을 읽을 권한이 없습니다. 관리자 권한 승인을 확인해 주세요.' : friendlyError(e))
      );
    (async () => {
      const s = await loadSchedule(graph, config, data);
      if (!s.teacher) throw new Error('교사시간표를 찾지 못했습니다.');
      setBase(s.teacher);
    })().catch((e) => setBaseErr(friendlyError(e)));
  }, [graph, data.me, data.rosterDriveId, config]);
  React.useEffect(load, [load]);


  const readFile = async (f: File): Promise<void> => {
    setFile(f);
    setSet(undefined);
    setParseErr(undefined);
    setDateMap({});
    setOff({});
    setFocus(undefined);
    setStatus({});
    setPhase('edit');
    setRemindResult(undefined);
    setParsing(true);
    try {
      const wb = await loadWorkbook(f.name, await f.arrayBuffer());
      const r = parseChangeWorkbook(
        wb.worksheets.map((w) => ({ name: w.name, rows: sheetToRows(w), hidden: w.state === 'hidden' || w.state === 'veryHidden' })),
        base
      );
      if (!r.changes.length) throw new Error(r.warnings.join(' ') || '바뀐 수업을 찾지 못했습니다.');
      setSet(r);
    } catch (e) {
      setParseErr(friendlyError(e));
    } finally {
      setParsing(false);
    }
  };

  const now = new Date();
  const todayKey = dateKey(now);
  const offDays = data.settings.duty && data.settings.duty.offDays;
  const changes = React.useMemo(() => (set ? remapDates(set.changes, dateMap) : []), [set, dateMap]);
  /**
   * 수업변경 시간표의 선생님 블록이 다루는 그 주 날짜(그날 바뀐 칸이 없어도 '그날 변경 없음'). 날짜를 손으로 고쳤으면 파일의 주를 믿을 수
   * 없어 쓰지 않는다(바뀐 칸이 있는 날만 보는 예전 동작)
   */
  const weeks = React.useMemo(
    () => (set && set.weeks && !Object.keys(dateMap).some((d) => dateMap[d] !== d) ? set.weeks : undefined),
    [set, dateMap]
  );

  const recipients: IRecipient[] = React.useMemo(() => {
    if (!set || !teachers) return [];
    // 담임 명단에 같은 글자('김영수')로 이메일이 다른 담임이 둘 이상이면(두 김영수 모두 담임) 담임 몫은 이메일로 따로 묶는다(C3: 이름으로 합치지 않기)
    const { hrName, hrLabel, dupBases } = homeroomLabeler(data.homerooms);
    let notices = buildNotices(changes, hrName).map((n) => (hrLabel[n.name] ? { ...n, ...hrLabel[n.name] } : n));
    // 같은 이름 선생님(괄호만 다름): 괄호 이름은 담임 명단 이메일·연결표로.
    // 기본 이름만 적힌 칸은 놓치지 않게 같은 이름 선생님 모두(학교 계정 목록의 같은 기본 이름 계정 + 아는 계정)에게 보낸다.
    // 계정을 못 찾은 분은 받는 사람 표에 '계정 연결 필요'로 남긴다(말없이 빠지지 않게, C1)
    const hom = appHomonyms(data, notices.filter((n) => !n.email).map((n) => n.name));
    dupBases.forEach((b) => hom.indexOf(b) < 0 && hom.push(b));
    const known = homonymKnown(data);
    const links = known.links;
    /** 담임 몫 안내: 그 반 담임 줄의 이메일(이름 규칙과 상관없이, C6) */
    const hrMail = (n: INotice): string | undefined => {
      if (n.roles.indexOf('homeroom') < 0) return undefined;
      if (n.email) return n.email;
      const h = data.homerooms.find((x) => x.teacherName.trim() === n.name && !!(x.teacherEmail || '').trim());
      return h ? h.teacherEmail!.trim().toLowerCase() : undefined;
    };
    for (const n of notices.slice()) {
      if (n.email || !ambiguousName(n.name, hom) || hrMail(n)) continue;
      const sh = sharedEmails(n.name, hom, known.names.concat(notices.filter((x) => !x.email).map((x) => x.name)), data.homerooms, links, [], teachers);
      const targets: SharedTarget[] = sh.emails.map((m, i) =>
        nameParen(sh.names[i]) ? { name: nameKey(sh.names[i]), email: m } : { name: `${nameBase(n.name)}(${m})`, email: m, greet: nameBase(n.name) }
      );
      sh.missing.forEach((k) => targets.push(k));
      if (targets.length) notices = splitSharedNotice(notices, n, targets, { sent: sh.emails.length, missing: sh.missing.length });
    }
    return notices.map((notice): IRecipient => {
      if (notice.email && !hrMail(notice)) {
        const t = teachers.find((x) => x.email.toLowerCase() === notice.email);
        return { notice, teacher: t, ambiguous: false, note: !t ? '계정을 찾지 못함' : sharedNote(notice) || undefined };
      }
      const hm = hrMail(notice);
      const hk = homonymEmail(notice.name, hom, data.homerooms, links);
      if (hm && (notice.email || hk.kind !== 'email')) {
        const t = teachers.find((x) => x.email.toLowerCase() === hm);
        // 담임 몫만이면 그 이메일로. 수업 변경 몫이 섞였으면(같은 이름 다른 분일 수 있음) 꺼 둔 채 확인 뒤 켜게
        const mixed = !notice.email && hk.kind === 'unknown' && notice.roles.some((r) => r !== 'homeroom');
        return {
          notice,
          teacher: t,
          ambiguous: !!t && mixed,
          note: !t
            ? '계정을 찾지 못함'
            : mixed
              ? `같은 이름 선생님 — 담임 명단 이메일 ${t.email}(으)로 찾았습니다. 수업 변경 몫도 이 분이 맞는지 확인한 뒤 켜 주세요`
              : notice.email
                ? `같은 이름 담임 — 담임 명단 이메일 ${t.email}(으)로 반별로 따로 보냅니다`
                : sharedNote(notice) || undefined
        };
      }
      if (hk.kind !== 'normal') {
        const t = hk.kind === 'email' ? teachers.find((x) => x.email.toLowerCase() === hk.email) : undefined;
        return {
          notice,
          teacher: t,
          ambiguous: false,
          note: t
            ? sharedNote(notice) || undefined
            : hk.kind === 'email'
              ? '계정을 찾지 못함'
              : ambiguousName(notice.name, hom)
                ? HOMONYM_CELL_MSG
                : notice.shared
                  ? `${homonymMissingMsg(1)} — 관리 › 같은 이름 선생님에서 계정 연결 필요`
                  : '같은 이름 선생님, 관리 › 같은 이름 선생님에서 계정 연결 필요'
        };
      }
      const h = data.homerooms.find((x) => x.teacherName.trim() === notice.name);
      const byHr = h ? matchHomeroom(h, teachers) : undefined;
      const same = teachers.filter((t) => t.name === notice.name);
      const teacher = byHr || same[0];
      const ambiguous = !!teacher && same.length > 1;
      return {
        notice,
        teacher,
        ambiguous,
        note: !teacher
          ? '계정을 찾지 못함'
          : ambiguous
            ? `같은 이름 ${same.length}명 — ${teacher.email} 이 맞는지 확인한 뒤 켜 주세요`
            : undefined
      };
    });
  }, [set, teachers, changes, data.homerooms]);
  // 같은 이름 선생님이 여럿이면 엉뚱한 분께 가지 않도록 처음에는 꺼 둔다(확인 후 직접 켬)
  React.useEffect(() => {
    const amb = recipients.filter((r) => r.ambiguous && off[r.notice.name] === undefined);
    if (amb.length) setOff((prev) => Object.assign({}, prev, ...amb.map((r) => ({ [r.notice.name]: true }))));
  }, [recipients]);
  // 보내기 전에 날짜·문구를 고치거나 받는 분을 바꾼 것이 있으면 처음 화면으로 갈 때 묻는다(앱이 스스로 꺼 둔 같은 이름 선생님은 세지 않음, R4B-5)
  const fixed =
    texts.head !== texts0.head ||
    texts.foot !== texts0.foot ||
    (!!set &&
      (Object.keys(dateMap).some((d) => dateMap[d] !== d) ||
        recipients.some((r) => off[r.notice.name] !== undefined && off[r.notice.name] !== !!r.ambiguous)));
  useLeaveGuard(phase === 'edit' && fixed && 'dirty', 'classChange');

  if (loadErr)
    return (
      <MessageBar messageBarType={MessageBarType.error} isMultiline>
        {loadErr} <Link onClick={load}>다시 시도</Link>
      </MessageBar>
    );
  if (!teachers || (!base && !baseErr)) return <Spinner size={SpinnerSize.large} label="선생님 목록과 시간표를 불러오는 중..." />;

  const busy = phase === 'sending';
  const isMe = (r: IRecipient): boolean => !!r.teacher && r.teacher.id === myId;
  const chosen = recipients.filter((r) => !off[r.notice.name] && r.teacher);
  const chatTargets = chosen.filter((r) => !isMe(r));
  const focused = recipients.find((r) => r.notice.name === focus) || chosen[0] || recipients[0];
  const dates = set ? changeDates(set.changes) : [];
  /**
   * 당일 알림은 변경된 선생님과 담임만(수업이 빠지기만 하는 원래 선생님은 제외). 오늘 날짜부터.
   * at = '보내기'를 누른 시각. 아침 알림 시각(7:30)에 가까우면 오늘 알림은 다시 보내지 않는다(quietDates)
   */
  const remindDates = (n: INotice, at: Date): string[] => {
    const day = dateKey(at);
    return n.roles.indexOf('changed') >= 0 || n.roles.indexOf('homeroom') >= 0 ? Object.keys(n.byDate).filter((d) => d >= day) : [];
  };
  /**
   * 3회차 C3: 7:20 뒤 오늘 날짜는 알림을 새로 보내지 않는다(지금 보내는 채팅이 곧 그날 안내).
   * 다만 '오늘 한눈에 · 바뀐 수업'이 최신이 되게 오늘 항목의 내용은 고치고(보냄 상태 유지), 없으면 보냄 = 예로 적는다
   */
  const quietDates = (at: Date): string[] => (todayTooLate(at) ? [dateKey(at)] : []);
  /** 실제로 아침 알림이 갈 날짜(quiet 날짜 뺌) */
  const alertDates = (n: INotice, at: Date): string[] => {
    const q = quietDates(at);
    return remindDates(n, at).filter((d) => q.indexOf(d) < 0);
  };

  /**
   * 이미 걸린 수업 변경 알림(같은 사람·같은 날이면 새로 더하지 않고 고쳐 쓴다). 7:20 뒤면 오늘 보낸 것도.
   * 예약 목록을 읽지 못하면 오류를 던진다(저장은 이미 걸린 알림을 못 본 채 또 걸어 두 통 가는 것을 막고, 확인 창은 못 읽었다고 알린다)
   */
  const readQueued = async (at: Date): Promise<IQueued[]> => new RemindQueue(graph, config).pending(dateKey(at), 0, quietDates(at)[0]);
  /**
   * 당일 알림 계획(2회차 C1): 같은 결강 선생님(출처)의 옛 줄은 새 줄로 바꾸고 다른 결강 건 줄은 둔다.
   * 흐름이 3번 실패해 멈춘 알림에는 합치지 않고 새로 건다. prune이면 이번 엑셀에서 빠진 분의 같은 출처 옛 줄도 지운다
   */
  /** 이번 엑셀에 있지만 받는 사람에서 끈 분(그분 알림은 덜어 내지 않고, 남은 취소된 수업만 알린다) */
  const protectItems = (): { notice: INotice; email: string }[] =>
    recipients.filter((r) => r.teacher && off[r.notice.name]).map((r) => ({ notice: r.notice, email: r.teacher!.email }));
  /** 받는 사람에서 끈 분의 알림에 남은 취소된 수업·바뀐 변경·알림 없는 날(덜어 내기와 같은 날짜·출처, 처음 보낼 때만) */
  const protectGoneOf = (queued: IQueued[], at: Date): IProtectGone[] =>
    protectedGoneReminders(
      queued,
      protectItems(),
      changeSources(changes, weeks),
      coveredDates(changes, weeks).filter((d) => d >= dateKey(at)),
      quietDates(at)
    );
  const remindPlan = (list: IRecipient[], at: Date, queued: IQueued[], prune: boolean, pruneOnly?: string[]): IRemindPlan => {
    const day = dateKey(at);
    return planReminders({
      items: list.filter((r) => r.teacher).map((r) => ({ notice: r.notice, email: r.teacher!.email, dates: remindDates(r.notice, at) })),
      queued,
      sources: changeSources(changes, weeks),
      slots: knownCoverSlots(changes),
      sender: myName,
      link: ccLink,
      quiet: quietDates(at),
      prune:
        prune || (pruneOnly && pruneOnly.length)
          ? {
              dates: coveredDates(changes, weeks).filter((d) => d >= day),
              // 이번 엑셀에 있지만 받는 사람에서 끈 분의 알림은 건드리지 않는다
              protect: protectItems().map((x) => x.email),
              // 이번 엑셀의 받는 분 전원(원래 선생님처럼 당일 알림 대상이 아닌 분도): 그분 예전 알림에 그대로 있는 맞는 줄은 덜어 내지 않는다
              present: recipients.filter((r) => r.teacher).map((r) => ({ notice: r.notice, email: r.teacher!.email })),
              // R22F-1: 7:20 뒤 오늘 날짜가 이번 엑셀에 아예 없으면 그날 이미 간 줄만 '직접 알려 주세요'로(아직 안 간 줄은 '남은 예전 알림').
              // 수업변경 시간표(weeks)는 오늘이 그 주 안이면 위 날짜로 덜어 내고, 그 주 밖(다음 주 파일 등)이면 오늘 것을 말하지 않는 파일이라 비움
              sentDates: weeks ? [] : quietDates(at).filter((d) => changeDates(changes).indexOf(d) < 0),
              // R19C-2: 다시 걸기는 덜어 내기에 실패한 알림만 다시(다른 분 알림은 처음 보낼 때 이미 고침)
              ...(prune ? {} : { only: pruneOnly })
            }
          : undefined
    });
  };

  /** 엑셀을 내 OneDrive에 올리고 받는 선생님들께만 공유 */
  const prepareAttachment = async (targets: ITeacher[]): Promise<IChatAttachment[]> => {
    if (!attach || !file) return [];
    setStepText('엑셀 파일 올리는 중...');
    const driveId = await graph.myDriveId();
    const item = await graph.upload(driveId, `${CHAT_FOLDER}/${file.name}`, await file.arrayBuffer(), 'rename');
    const id = attachmentId(item.eTag);
    if (!id) throw new Error('첨부 정보를 만들지 못했습니다.');
    setStepText('받는 선생님들께 파일 공유하는 중...');
    await graph.shareWith(driveId, item.id, targets.map((t) => t.email));
    return [{ id, url: item.webUrl, name: item.name }];
  };

  /**
   * 당일 알림: SharePoint 목록에 적어 두면 Power Automate 흐름이 그날 아침 보낸다.
   * 같은 선생님·같은 날 알림이 이미 있으면 새로 더하지 않고 고쳐 쓴다(같은 결강 선생님의 옛 줄은 새 내용으로,
   * 다른 결강의 줄은 그대로. 같은 엑셀을 다시 올리면 바뀌는 것이 없다).
   */
  const saveReminders = async (list: IRecipient[], at: Date, prune: boolean, pruneOnly?: string[], carry?: IRemindCarry): Promise<void> => {
    const items = list.filter((r) => r.teacher && remindDates(r.notice, at).length);
    /** R20U-2: 다시 걸기면 앞 결과의 다시 하지 않는 할 일을 이어 붙인다(다시 걸기로 해결된 줄만 빠짐) */
    const show = (r: NonNullable<typeof remindResult>): void => {
      setRemindResult(withCarry(r, carry));
      setRemindVer((v) => v + 1);
    };
    if (!items.length && !prune && !(pruneOnly && pruneOnly.length)) {
      // 자정이 지나 다시 걸 날이 모두 지났어도 앞 결과의 할 일(직접 알릴 분 등)은 남긴다(막대가 통째로 사라지지 않게)
      if (carry && remindHasNews(carry)) show({ ok: 0 });
      return;
    }
    setStepText('당일 알림 예약하는 중...');
    /** 다시 하지 않는 덜어 내기 결과(목록에 없음·이미 안내받은 분). 목록 열기 등에서 멈춰도 오류 막대에 남긴다 */
    const leftFailed: IPruneFail[] = [];
    try {
      const queued = await readQueued(at);
      const plan = remindPlan(items, at, queued, prune, pruneOnly);
      const stale = prune ? staleReminders(queued, changes, undefined, weeks) : [];
      // 이번 계획을 쓴 뒤의 줄로 '함께 적힌 알림'을 가린다
      const goneSrc = prune ? goneSourceReminders(queued, changes, dateKey(at), { weeks, update: plan.update }) : [];
      const protectGone = prune ? protectGoneOf(queued, at) : [];
      const quiet = quietDates(at);
      const etagOf = (id: string): string | undefined => (queued.find((q) => q.id === id) || { etag: undefined }).etag;
      /** 읽을 때의 내용: 고치다 412가 나면 내용이 그대로인지(흐름이 실패 표시만 고침) 견준다(R13C-9) */
      const msgOf = (id: string): string | undefined => (queued.find((q) => q.id === id) || { message: undefined }).message;
      /** 다시 걸기의 덜어 내기 열쇠 가운데 계획에 들지 않은 것: 이미 고쳐짐 / 목록에 없음(그사이 갔으면 직접 알림) */
      const left: { already: string[]; gone: string[] } = pruneOnly && pruneOnly.length ? pruneRetryLeft(pruneOnly, queued, plan) : { already: [], gone: [] };
      const whoOf = (k: string): string => {
        const f = (carry && carry.pruneFailed ? carry.pruneFailed : []).find((x) => x.key === k);
        return f ? f.who : k.split('|')[0];
      };
      leftFailed.push(...left.gone.map((k) => ({ who: whoOf(k), cause: PRUNE_GONE_MSG, retry: false, key: k })));
      // R21C-1: 오늘 수업이 이번 엑셀에서 빠진 분이 그 수업을 이미 안내받음(7:20 뒤). 지우지 않고 '그분께 직접 알려 주세요'로(다시 걸기도 같은 글)
      // R23C-1·R23F-1: 다른 날 엑셀일 수 있는 줄·이번 엑셀에 없는 수업 변경의 줄은 참고(경고 아님)로
      const sentToday = plan.sentPruned.map((x) => sentTodayFail(`${x.name} ${dateLabel(x.date)}`, remindKey(x.email, x.date), x));
      leftFailed.push(...sentToday);
      /** R22C-2: 빠진 줄에 (취소) 표시를 붙일 이미 간 알림(메시지만 고침) */
      const marks = plan.sentPruned.filter((x) => !!x.message);
      if (!plan.add.length && !plan.update.length && !plan.remove.length && !plan.same && !marks.length) {
        setStepText('');
        const r: NonNullable<typeof remindResult> = {
          ok: 0,
          stale: stale.length ? stale : undefined,
          goneSrc: goneSrc.length ? goneSrc : undefined,
          protectGone: protectGone.length ? protectGone : undefined,
          pruneAlready: left.already.length || undefined,
          pruneFailed: leftFailed.length ? leftFailed : undefined
        };
        // 알릴 것(이번 것이나 이어 갈 할 일)이 있을 때만. 이어 붙이기는 show가 한 번만 한다
        if (remindHasNews(withCarry(r, carry))) show(r);
        return;
      }
      const siteId = await graph.getSiteId(config.siteUrl);
      const l = await openRemindList(graph, siteId, config);
      const queue = new RemindQueue(graph, config);
      let ok = 0;
      let updated = 0;
      let removed = 0;
      let todayFixed = 0;
      /** 덜어 내기로 지우거나 그 수업 줄만 뺀 알림(결과 막대에 이름·날짜로, '고쳤습니다'·'맞췄습니다'에는 세지 않음) */
      const prunedDone: IPrunedRemind[] = [];
      const failed: IFailedRemind[] = [];
      const badEmails: string[] = [];
      /** 이번 엑셀에서 빠진 분의 알림 덜어 내기(prune)에 실패한 알림(R20U-1: '못 건 알림'과 따로), 그 가운데 다시 걸기가 다시 할 열쇠(R19C-2) */
      const pruneFailed: IPruneFail[] = [...leftFailed];
      const pruneRetry: string[] = [];
      const note = (name: string, email: string, d: string, e: unknown): void => {
        // 까닭은 짧게(R16U-5). 같은 까닭끼리 묶어 한 번만 적는다(R18U-1: 앞 알림이 간 분·아직 안 간 분을 가려 읽게)
        failed.push({ who: `${name} ${dateLabel(d)}`, cause: shortCause(e) });
        if (badEmails.indexOf(email.toLowerCase()) < 0) badEmails.push(email.toLowerCase());
      };
      // 조용히 적는 줄은 보낸 시각(SentAt)에 '보내지 않음'을 남긴다(R10X-4). 열이 없던 목록이면 먼저 더해 보고, 그래도 안 되면
      // (담당자가 열을 만들 권한이 없음 등) SentAt 대신 못 보냄(SendError) 칸에 '보내지 않음'을 적는다: 기록 화면이 '보냄'으로 보이지 않게(R11F-8)
      if (plan.add.some((a) => a.quiet)) await ensureRemindColumns(graph, siteId, l.id).catch(() => undefined);
      for (const a of plan.add) {
        try {
          await graph.addListItem(siteId, l.id, a.fields).catch((e) => {
            if (!a.quiet || !isStatus(e, 400)) throw e;
            // 실패 횟수(Tries) 열도 없는 아주 옛 목록이면 그 칸도 빼고 한 번 더
            return graph.addListItem(siteId, l.id, quietWithoutSentAt(a.fields)).catch((e2) => {
              if (!isStatus(e2, 400)) throw e2;
              return graph.addListItem(siteId, l.id, quietWithoutSentAt(a.fields, false));
            });
          });
          if (a.quiet) todayFixed++;
          else ok++;
        } catch (e) {
          note(a.notice.name, a.email, a.date, e);
        }
      }
      for (const u of plan.update) {
        try {
          // 읽은 판(If-Match)으로: 그사이 흐름이 보낸 줄에 새 내용을 덮어쓰지 않게(12회차)
          await queue.update(u.id, u.fields, etagOf(u.id), msgOf(u.id));
          if (u.pruned) prunedDone.push({ name: u.name, date: u.date });
          else {
            // 받는 분 알림에서 수업 변경의 줄이 빠짐(통째로 또는 일부): 덜어 낸 알림처럼 이름·날짜로(빠지기만 했으면 '고쳤습니다'·'맞췄습니다'에 세지 않음)
            if (u.dropped) prunedDone.push({ name: u.name, date: u.date });
            if (u.dropped !== 'only') {
              if (quiet.indexOf(u.date) >= 0) todayFixed++;
              else updated++;
            }
          }
        } catch (e) {
          if (u.pruned) {
            // R19C-2: 이번 엑셀에서 빠진 분(items에 없음)의 알림 고치기. 받는 분 다시 걸기 목록(retry)에 들지 않으니 열쇠로 따로 모아
            // '못 건 알림 다시 걸기'가 이 알림을 다시 읽어 다시 덜어 내게 한다(그사이 보낸 알림은 다시 할 것이 없어 직접 알리라고 함)
            const f = pruneFailCause(e);
            const key = remindKey(u.email, u.date);
            pruneFailed.push({ who: `${u.name} ${dateLabel(u.date)}`, cause: f.cause, retry: f.retry, key });
            if (f.retry) pruneRetry.push(key);
          } else note(u.name, u.email, u.date, e);
        }
      }
      /** 지우려던 알림을 그사이 흐름이 이미 보냄(옛 선생님께 이미 감, R13C-1) */
      let sentBefore = 0;
      /** 지우지 못한 알림(아직 갈 수 있음). 새로 못 건 알림(failed)과 섞지 않는다(R14U-3) */
      const notRemoved: INotRemoved[] = [];
      for (const x of plan.remove) {
        const who = `${x.name} ${dateLabel(x.date)}`;
        try {
          // 412면 다시 읽어 보냈는지·아직 안 갔는지 가린다. 안 갔고 내용이 읽을 때 그대로면 새 판으로 다시 지우고,
          // 못 지우면(그사이 다른 화면이 새로 고침 등, R14C-2) '지우지 못함'으로 알린다(R13C-1)
          const q = queued.find((y) => y.id === x.id);
          const r = await queue.remove(x.id, etagOf(x.id), { to: x.email, notifyDate: x.date, message: msgOf(x.id), failed: q && q.failed, tries: q && q.tries });
          if (r === 'removed') {
            removed++;
            prunedDone.push({ name: x.name, date: x.date, removed: true });
          }
          else if (r === 'sent') sentBefore++;
          else if (isKept(r)) notRemoved.push({ who, why: r });
        } catch (e) {
          notRemoved.push({ who, why: 'unread', err: shortCause(e) });
        }
      }
      // R22C-2: 이미 간 알림은 지우지 않고 빠진 줄에만 (취소) 표시(메시지 한 칸만, 보냄 = 예 그대로라 흐름이 다시 보내지 않음).
      // 표시하지 못해도(그사이 다시 걸림·바뀜·오류) '그분께 직접 알려 주세요' 줄은 그대로 남는다.
      // 표시는 늘 7:20 뒤 오늘 줄이라 아침 채팅 맞추기(refreshDigests: 7:20 뒤에는 내일부터)와 상관없다(그 대상에 넣지 않음)
      for (const x of marks) {
        const q = queued.find((y) => y.id === x.id);
        try {
          if (await queue.markSent(x.id, x.message!, etagOf(x.id), msgOf(x.id), q && q.failed)) {
            const f = sentToday.find((y) => y.key === remindKey(x.email, x.date));
            if (f) f.marked = true;
          }
        } catch {
          // 표시만 못 함: 직접 알림 줄은 이미 들어 있다
        }
      }
      const isBad = (r: IRecipient): boolean => badEmails.indexOf(r.teacher!.email.toLowerCase()) >= 0;
      const retry = items.filter(isBad);
      const done = items.filter((r) => !isBad(r));
      show({
        ok,
        updated,
        removed,
        sentBefore,
        today: todayFixed,
        same: plan.same,
        url: l.webUrl,
        stale: stale.length ? stale : undefined,
        goneSrc: goneSrc.length ? goneSrc : undefined,
        protectGone: protectGone.length ? protectGone : undefined,
        pruned: prunedDone.length ? prunedDone : undefined,
        failed: failed.length ? failed : undefined,
        notRemoved: notRemoved.length ? notRemoved : undefined,
        retry: retry.length ? retry : undefined,
        pruneRetry: pruneRetry.length ? pruneRetry : undefined,
        pruneFailed: pruneFailed.length ? pruneFailed : undefined,
        pruneAlready: left.already.length || undefined
      });
      // 오늘 한눈에 아침 채팅을 신청한 분은 그날 것에 바뀐 수업을 다시 넣는다
      const emails: string[] = [];
      const days: string[] = [];
      done.forEach((r) => {
        emails.push(r.teacher!.email);
        alertDates(r.notice, at).forEach((d) => days.indexOf(d) < 0 && days.push(d));
      });
      [...plan.update, ...plan.remove].forEach((x: { email: string; date: string }) => {
        const k = remindKey(x.email, x.date);
        if (badEmails.indexOf(x.email.toLowerCase()) >= 0 || pruneFailed.some((f) => f.key === k)) return;
        if (emails.indexOf(x.email) < 0) emails.push(x.email);
        if (days.indexOf(x.date) < 0) days.push(x.date);
      });
      if (emails.length) refreshDigests({ graph, config, data, link: ccLink }, { emails, dates: days }).catch(() => undefined);
    } catch (e) {
      show({
        ok: 0,
        error: isStatus(e, 403)
          ? `'${REMIND_LIST}' 목록을 만들거나 쓸 권한이 없습니다. 관리자에게 목록을 먼저 만들어 달라고 해 주세요.`
          : friendlyError(e),
        retry: items,
        // 목록을 읽은 뒤 멈췄으면 이미 안내받은 분께 직접 알리라는 줄도 남긴다(다시 걸기는 같은 열쇠로 이 줄을 대신함)
        ...(leftFailed.length ? { pruneFailed: leftFailed } : {}),
        // R19C-2: 쓰기 전에 멈췄다(목록 읽기·열기). 처음 보낼 때였으면 다시 걸 때 빠진 분 알림 덜어 내기도 처음처럼 다시 한다
        ...(prune ? { pruneAll: true } : {}),
        ...(pruneOnly && pruneOnly.length ? { pruneRetry: pruneOnly } : {})
      });
    }
  };

  /**
   * 못 건 당일 알림만 다시 걸기(이미 걸린 것은 바꿔 쓰므로 두 번 걸리지 않는다). 이번 엑셀에서 빠진 분의 알림 덜어 내기에 실패한 알림도
   * 그 알림만 다시 읽어 다시 덜어 낸다(R19C-2). 아무것도 못 한 채 멈췄던 처음 보내기면 덜어 내기도 처음처럼(받는 분 목록이 같음)
   */
  const retryReminders = async (): Promise<void> => {
    if (!remindResult || (!remindResult.retry && !remindResult.pruneRetry)) return;
    const list = remindResult.retry || [];
    const pruneAll = !!remindResult.pruneAll;
    const pruneOnly = remindResult.pruneRetry;
    // R20U-2: 다시 하지 않는 할 일(직접 알릴 분·지우지 못한 알림·남은 예전 알림)은 새 결과에 이어 붙인다
    const carry = remindCarry(remindResult);
    setPhase('sending');
    setRemindResult(undefined);
    await saveReminders(list, new Date(), pruneAll, pruneAll ? undefined : pruneOnly, carry);
    setStepText('');
    setPhase('done');
  };

  const send = async (names?: string[]): Promise<void> => {
    // 보내기·당일 알림 걸기는 수업 변경 담당자·관리자만(C-20: 기능을 모든 선생님에게 열어도 아무나 안내를 보내거나 알림 목록에 쓰지 않게)
    if (!canManage) return;
    const retry = !!names;
    const list = names ? chosen.filter((r) => names.indexOf(r.notice.name) >= 0) : chosen;
    const targets = list.filter((r) => !isMe(r));
    if (!list.length) return;
    const n = targets.length;
    // 7:20 판정·오늘 날짜는 '보내기'를 누른 시각으로 다시 계산한다(화면을 오래 열어 둔 경우)
    const at = new Date();
    const remindList = remind && !retry ? list.filter((r) => r.teacher && remindDates(r.notice, at).length) : [];
    const remindCount = remindList.filter((r) => alertDates(r.notice, at).length).length;
    let already = 0;
    let replaced = 0;
    let same = 0;
    let stale: { name: string; date: string }[] = [];
    let goneSrc: { name: string; date: string; from: string[]; mixed?: boolean }[] = [];
    let sentPruned: IRemindPlan['sentPruned'] = [];
    let pruned: IPrunedRemind[] = [];
    // 끈 분 몫(못 읽음 한 줄 또는 견준 결과)은 한 덩어리로 확인 창에 넘긴다(confirmProtect)
    let protect = confirmProtect(false, 0, () => []);
    if (remind && !retry) {
      // 확인 창은 예약 목록을 못 읽어도 연다(저장은 엄격하게 다시 읽어 멈춘다). 못 읽었으면 끈 분 알림은 견주지 않고 한 줄로만 알린다
      let unread = false;
      const queued = await readQueued(at).catch(() => {
        unread = true;
        return [] as IQueued[];
      });
      const plan = remindPlan(remindList, at, queued, true);
      // 덜어 내기(지움·그 수업 줄만 뺌, 받는 분 알림에서 빠지는 수업 변경 줄 포함)는 '바꿉니다'와 나눠 이름·날짜로 보인다
      ({ already, replaced, pruned } = planConfirmCounts(plan));
      protect = confirmProtect(unread, protectItems().length, () => protectGoneOf(queued, at));
      same = plan.same;
      stale = staleReminders(queued, changes, undefined, weeks);
      goneSrc = goneSourceReminders(queued, changes, dateKey(at), { weeks, update: plan.update });
      sentPruned = plan.sentPruned;
    }
    const hasToday = changes.some((c) => c.date === dateKey(at));
    const nShared = list.filter((r) => r.notice.shared && r.teacher).length;
    /** 다시 보내기 전 상태: 다시 보내지 못했을 때 이미 받은 분·'이미 받았을 수 있음' 표시를 잃지 않게 */
    const before = status;
    const wasMaybe = (nm: string): boolean => retry && !!(before[nm] && before[nm].maybe);
    const unsure = targets.filter((r) => wasMaybe(r.notice.name)).map((r) => r.notice.name);
    const ok = await ask(
      sendConfirmText({
        n,
        attach: !!(attach && file && n),
        remindCount,
        already,
        replaced,
        appendOnly: !changeSources(changes, weeks).length,
        same,
        pruned,
        ...protect,
        goneSrc,
        stale,
        sentPruned,
        todaySkipped: remind && !retry && hasToday && todayTooLate(at),
        coverOf: set && set.format === 'cover' ? set.absent : undefined
      }) + (nShared ? `\n• 같은 이름 선생님 ${nShared}분께는 칸에 기본 이름만 적혀 함께 보냅니다(메시지 끝에 안내 한 줄).` : '') + (unsure.length ? `\n• ⚠ ${maybeAskText(unsure)}` : ''),
      unsure.length ? '그래도 보내기' : n ? `${n}명께 보내기` : '알림만 예약하기'
    );
    if (!ok) return;
    const sentAt = new Date();
    setPhase('sending');
    setSendErr(undefined);
    setStatus((s) => {
      const next = { ...s };
      list.forEach((r) => (next[r.notice.name] = { state: isMe(r) ? 'skip' : 'wait' }));
      return next;
    });
    let att: IChatAttachment[] = [];
    if (n) {
      try {
        att = await prepareAttachment(targets.map((r) => r.teacher!));
      } catch (e) {
        setSendErr(`엑셀 파일을 올리지 못해 ${retry ? '다시 ' : ''}보내지 않았습니다: ${friendlyError(e)}`);
        // 다시 보내기였으면 앞 상태로. 이미 받은 분은 ✅ 그대로라 다시 보내기 대상이 되지 않는다
        setStatus(retry ? before : {});
        setPhase(retry ? 'done' : 'edit');
        return;
      }
    }
    let okCount = 0;
    for (let i = 0; i < targets.length; i++) {
      const r = targets[i];
      const nm = r.notice.name;
      setStepText(`보내는 중 (${i + 1}/${n}) ${nm} 선생님`);
      setStatus((s) => ({ ...s, [nm]: { state: 'sending' } }));
      try {
        await graph.sendOneOnOne(myId, r.teacher!.id, noticeHtml(r.notice, withManager(texts.head), withManager(texts.foot), props.appName, ccLink), att);
        okCount++;
        setStatus((s) => ({ ...s, [nm]: { state: 'ok' } }));
      } catch (e) {
        setStatus((s) => ({ ...s, [nm]: { state: 'fail', error: chatFailText(e), maybe: wasMaybe(nm) || mayHaveArrived(e) } }));
      }
    }
    audit('classChange', retry ? '수업 변경 안내 다시 보냄' : '수업 변경 안내 보냄', okCount, file ? file.name : undefined);
    if (remind && !retry) await saveReminders(list, sentAt, true);
    setTexts0(texts);
    // 고친 머리말·맺음말은 앱 설정 폴더에 저장해 다른 담당자·다른 컴퓨터에서도 그대로 쓴다
    const prev = data.settings.classChangeTexts;
    if (!prev || prev.head !== texts.head || prev.foot !== texts.foot) {
      const next: IAppSettings = { ...data.settings, classChangeTexts: texts };
      saveSettingsAs(graph, data, next, 'classChangeTexts', myName)
        .then((saved) => props.onSettings(saved))
        .catch(() => undefined);
    }
    setStepText('');
    setPhase('done');
  };

  const names = Object.keys(status);
  const okNames = names.filter((k) => status[k].state === 'ok');
  const failNames = names.filter((k) => status[k].state === 'fail');
  /** 확실히 못 받은 분 / 이미 받았을 수 있어 확인이 필요한 분 */
  const sureNames = failNames.filter((k) => !status[k].maybe);
  const maybeNames = failNames.filter((k) => status[k].maybe);
  const sentCount = names.filter((k) => status[k].state !== 'skip').length;
  const doneCount = okNames.length + failNames.length;

  const reset = (): void => {
    setFile(undefined);
    setSet(undefined);
    setStatus({});
    setPhase('edit');
    setRemindResult(undefined);
  };

  const statusIcon = (nm: string): string => {
    const st = status[nm];
    if (!st) return '';
    return { ok: '✅ 보냄', fail: '❌ 실패', sending: '⏳ 보내는 중', wait: '…', skip: '나(채팅 없음)' }[st.state];
  };

  const tagClass: { [r in Role]: string } = { original: styles.roleOriginal, changed: styles.roleChanged, homeroom: styles.roleHomeroom };
  const card = (r: IRecipient): React.ReactElement => {
    const nm = r.notice.name;
    const on = !off[nm] && !!r.teacher;
    return (
      <div
        key={nm}
        className={`${styles.ccCard} ${on ? styles.ccOn : styles.ccOff} ${focused === r ? styles.ccFocus : ''}`}
        onClick={() => setFocus(nm)}
      >
        <div className={styles.ccHead}>
          <Checkbox
            checked={on}
            disabled={!r.teacher || phase !== 'edit'}
            onChange={(_, c) => setOff({ ...off, [nm]: !c })}
            ariaLabel={`${nm} 선생님 받기`}
          />
          <b>{nm}</b>
          {isMe(r) && <span className={styles.muted}>(나)</span>}
          {(['original', 'changed', 'homeroom'] as Role[])
            .filter((x) => r.notice.roles.indexOf(x) >= 0)
            .map((x) => (
              <span key={x} className={`${styles.roleTag} ${tagClass[x]}`}>
                {({ original: '원래', changed: '변경', homeroom: '담임' } as { [k in Role]: string })[x]}
              </span>
            ))}
          {r.note && <span className={`${styles.roleTag} ${styles.tagWrap}`}>⚠️ {r.note}</span>}
          <span className={styles.ccStatus} title={status[nm]?.error}>
            {statusIcon(nm)}
          </span>
        </div>
        <div className={styles.ccLines}>
          {Object.keys(r.notice.byDate)
            .sort()
            .map((d) => (
              <div key={d}>
                <b>{dateLabel(d)}</b> {r.notice.byDate[d].join(' / ')}
              </div>
            ))}
        </div>
      </div>
    );
  };

  return (
    <div>
      <FeatureTitle feature="classChange" icon="📅" name="수업 변경·시험 감독 안내" />
      <FeatureIntro feature="classChange" />
      <div className={styles.ccSummary} style={{ marginTop: 0 }}>
        <span className={styles.muted}>담당:</span>
        {managers.map((p) => (
          <span key={p.email || p.name} className={styles.roleTag}>
            {p.name} 선생님
          </span>
        ))}
        {managers.length === 0 && <span className={styles.muted}>담당자 없음(관리자만 사용)</span>}
        {canManage && <DefaultButton
          text="👤 담당자 바꾸기"
          onClick={() => {
            setMgrEdit(managers.slice());
          }}
        />}
        {handover && <span className={styles.muted}>{handover}</span>}
      </div>
      {(mgrPending || mgrDenied) && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          {mgrPending ? ACCOUNTS_LOADING_MSG : mgrDenyText()}
        </MessageBar>
      )}
      <FeaturePivot feature="classChange" selected={tab} onSelect={pickTab} keeps={['classChange']} show={{ exam: canManage }} icons={{ change: 'Calendar', exam: 'EditNote' }} />
      {tab === 'exam' && canManage && (
        <ExamView data={data} graph={graph} config={config} appName={props.appName} appLink={props.appLink} onSettings={props.onSettings} />
      )}
      {(tab !== 'exam' || !canManage) && (
      <React.Fragment>
      <Guide id="classChange" manager={canManage} />

      {canManage && (
        <div id={REMIND_QUEUE_ANCHOR}>
          <RemindQueueView graph={graph} config={config} data={data} link={ccLink} refreshKey={remindVer} />
          {/* 10회차: 수업 변경 당일 알림의 예약 확인·보낸 기록(이 종류만) */}
          <RemindLog
            graph={graph}
            config={config}
            what="당일 알림"
            feature="classChange"
            cancelNote="같은 수업 변경을 다시 올리면 다시 걸립니다. 계속 빼려면 올리는 엑셀에서 그 선생님 줄을 빼 주세요."
            match={isClassChangeRow}
            refreshKey={remindVer}
            teachers={teachers}
            canEdit
          />
        </div>
      )}

      {baseErr && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          학기 시간표를 읽지 못했습니다({baseErr}). 보강수업 현황은 그대로 쓸 수 있지만, 수업변경 시간표는 비교할 수 없습니다.
        </MessageBar>
      )}

      <div className={styles.chatSplit}>
        {/* ---------------- 왼쪽: 엑셀과 받는 사람 ---------------- */}
        <div className={styles.pickPanel}>
          <div className={styles.panelTitle}>
            <span className={styles.badge}>1</span> 수업 변경 엑셀 올리기
          </div>
          <div
            className={`${styles.drop} ${styles.dropSmall} ${dragOver ? styles.active : ''}`}
            role="button"
            tabIndex={0}
            onClick={() => !busy && inputRef.current?.click()}
            onKeyDown={(e) => (e.key === 'Enter' || e.key === ' ') && !busy && inputRef.current?.click()}
            onDragOver={(e) => {
              e.preventDefault();
              setDragOver(true);
            }}
            onDragLeave={() => setDragOver(false)}
            onDrop={(e) => {
              e.preventDefault();
              setDragOver(false);
              const f = e.dataTransfer.files[0];
              if (f && !busy) readFile(f).catch(() => undefined);
            }}
          >
            {file ? `📄 ${file.name} (다른 파일로 바꾸려면 누르세요)` : '📊 엑셀 파일을 끌어다 놓거나 눌러서 고르세요'}
            <input
              ref={inputRef}
              type="file"
              accept=".xlsx"
              hidden
              onChange={(e) => {
                const f = e.target.files && e.target.files[0];
                e.target.value = '';
                if (f) readFile(f).catch(() => undefined);
              }}
            />
          </div>
          {parsing && <Spinner label="엑셀을 읽는 중..." styles={{ root: { marginTop: 10 } }} />}
          {parseErr && (
            <MessageBar messageBarType={MessageBarType.error} isMultiline styles={{ root: { marginTop: 10 } }}>
              {parseErr}
            </MessageBar>
          )}

          {set && (
            <>
              <div className={styles.ccSummary}>
                <span className={styles.roleTag}>{set.format === 'cover' ? '보강수업 현황' : '수업변경 시간표'}</span>
                {set.absent && <span>결강: <b>{set.absent}</b> 선생님</span>}
                <span className={styles.muted}>바뀐 수업 {set.changes.filter((c) => c.kind !== 'out' || !c.other).length}건</span>
              </div>
              {set.warnings.length > 0 && (
                <MessageBar messageBarType={MessageBarType.warning} isMultiline>
                  {set.warnings.map((w) => (
                    <div key={w}>{w}</div>
                  ))}
                </MessageBar>
              )}

              <div className={styles.panelTitle} style={{ marginTop: 12 }}>
                <span className={styles.badge}>2</span> 날짜 확인
              </div>
              <div className={styles.ccDates}>
                {dates.map((d) => {
                  const now = dateMap[d] || d;
                  const offNote = offDayNote(now, offDays);
                  return (
                    <label
                      key={d}
                      className={`${styles.ccDate} ${now < todayKey || offNote ? styles.ccPast : ''}`}
                      title={now < todayKey ? '지난 날짜입니다' : offNote ? `${offNote}입니다` : ''}
                    >
                      {dateLabel(now)}
                      {offNote && <span className={styles.ccOffNote}>{offNote}</span>}
                      <input
                        type="date"
                        value={now}
                        disabled={busy || phase === 'done'}
                        onChange={(e) => e.target.value && setDateMap({ ...dateMap, [d]: e.target.value })}
                        aria-label={`${dateLabel(d)} 날짜 고치기`}
                      />
                    </label>
                  );
                })}
              </div>

              {dates.some((d) => (dateMap[d] || d) < todayKey) && (
                <p className={styles.muted} style={{ margin: '0 0 4px' }}>
                  노란 날짜는 이미 지난 날입니다. 지난 날은 당일 알림이 가지 않습니다.
                </p>
              )}
              {dates.some((d) => (dateMap[d] || d) >= todayKey && offDayNote(dateMap[d] || d, offDays)) && (
                <p className={styles.muted} style={{ margin: '0 0 4px' }}>
                  주말·공휴일로 표시된 날입니다. 이 날에도 당일 알림이 그대로 가니 날짜가 맞는지 확인해 주세요.
                </p>
              )}
              <div className={styles.panelTitle} style={{ marginTop: 12 }}>
                <span className={styles.badge}>3</span> 받는 선생님 <b>{chosen.length}명</b>
                <span className={styles.spacer} />
                {phase === 'edit' && (
                  <>
                    <Link onClick={() => setOff(Object.assign({}, ...recipients.filter((r) => r.ambiguous).map((r) => ({ [r.notice.name]: true }))))}>
                      모두 고르기
                    </Link>
                    <Link onClick={() => setOff(Object.assign({}, ...recipients.map((r) => ({ [r.notice.name]: true }))))}>모두 끄기</Link>
                  </>
                )}
              </div>
              <div className={styles.ccCards}>
                {GROUPS.map((g) => {
                  const list = recipients.filter((r) => noticeGroup(r.notice) === g.key);
                  if (!list.length) return null;
                  const able = list.filter((r) => r.teacher);
                  const onCount = able.filter((r) => !off[r.notice.name]).length;
                  return (
                    <div key={g.key} className={`${styles.ccGroup} ${styles[`ccGroup_${g.key}`]}`}>
                      <div className={styles.ccGroupHead}>
                        <Checkbox
                          checked={able.length > 0 && onCount === able.length}
                          indeterminate={onCount > 0 && onCount < able.length}
                          disabled={!able.length || phase !== 'edit'}
                          onChange={(_, c) => setOff({ ...off, ...Object.assign({}, ...able.map((r) => ({ [r.notice.name]: !c || !!r.ambiguous }))) })}
                          ariaLabel={`${g.label} 모두 받기`}
                        />
                        <b>{g.label}</b>
                        <span className={styles.muted}>
                          {onCount}/{list.length}명 · {g.desc}
                        </span>
                      </div>
                      {list.map((r) => card(r))}
                    </div>
                  );
                })}
              </div>
            </>
          )}
        </div>

        {/* ---------------- 오른쪽: 안내 문구 ---------------- */}
        <div className={styles.composePanel}>
          <div className={styles.panelTitle}>
            <span className={styles.badge}>4</span> 안내 문구
            <span className={styles.spacer} />
            {phase === 'edit' && <Link onClick={() => setTexts(defaultTexts(myName))}>처음 문구로 되돌리기</Link>}
          </div>
          <TextField
            label="머리말"
            multiline
            autoAdjustHeight
            rows={2}
            value={texts.head}
            onChange={(_, v) => setTexts({ ...texts, head: v || '' })}
            disabled={phase !== 'edit'}
          />
          <p className={styles.muted} style={{ margin: '6px 0' }}>
            머리말과 맺음말 사이에 날짜별 바뀐 수업이 들어갑니다. <b>{'{이름}'}</b>은 받는 선생님 이름, <b>{'{담당자}'}</b>는 담당 선생님 이름(
            {managerNames})으로 바뀝니다.
          </p>
          <TextField
            label="맺음말"
            multiline
            autoAdjustHeight
            rows={2}
            value={texts.foot}
            onChange={(_, v) => setTexts({ ...texts, foot: v || '' })}
            disabled={phase !== 'edit'}
          />
          <div className={styles.ccOpts}>
            <Checkbox
              label={file ? `엑셀 파일(${file.name}) 함께 보내기` : '엑셀 파일 함께 보내기'}
              checked={attach}
              disabled={phase !== 'edit'}
              onChange={(_, c) => setAttach(!!c)}
            />
            <Checkbox
              label="변경 당일 아침 7:30에 다시 알림 (변경된 선생님·담임만, Workflows)"
              checked={remind}
              disabled={phase !== 'edit'}
              onChange={(_, c) => setRemind(!!c)}
            />
          </div>

          {focused && (
            <>
              <div className={styles.muted} style={{ marginTop: 12 }}>
                미리보기 ({focused.notice.name} 선생님이 받는 모습, 왼쪽 카드를 누르면 바뀝니다)
              </div>
              <div className={styles.chatBubble}>
                <div className={styles.chatFrom}>
                  <span className={styles.avatar}>{myName.slice(0, 1)}</span>
                  {myName} → {focused.notice.name}
                </div>
                <div dangerouslySetInnerHTML={{ __html: noticeHtml(focused.notice, withManager(texts.head), withManager(texts.foot), props.appName, ccLink) }} />
                {attach && file && <div className={styles.attPreview}>📄 {file.name}</div>}
              </div>
            </>
          )}
          {!set && <p className={styles.muted}>왼쪽에 엑셀을 올리면 미리보기가 나타납니다.</p>}

          {sendErr && (
            <MessageBar messageBarType={MessageBarType.error} isMultiline styles={{ root: { marginTop: 10 } }}>
              {sendErr}
            </MessageBar>
          )}
          {phase === 'sending' && (
            <ProgressIndicator
              label={stepText || '준비 중...'}
              percentComplete={sentCount ? doneCount / sentCount : undefined}
              styles={{ root: { marginTop: 12 } }}
            />
          )}
          {phase === 'done' && (
            <MessageBar messageBarType={failNames.length ? MessageBarType.warning : MessageBarType.success} isMultiline styles={{ root: { marginTop: 12 } }}>
              {okNames.length}명께 보냈습니다.
              {sureNames.length > 0 && ` ${sureNames.length}명은 보내지 못했습니다: ${sureNames.map((k) => `${k}(${status[k].error})`).join(', ')}`}
              {maybeNames.length > 0 && (
                <>
                  <br />⚠ {maybeNames.join(', ')} 선생님은 응답이 끊겨 이미 받았을 수 있습니다. Teams 채팅에서 확인한 뒤 보내 주세요.
                </>
              )}
            </MessageBar>
          )}
          {remindResult && (
            <MessageBar
              messageBarType={
                remindResult.error
                  ? MessageBarType.error
                  : remindResult.failed || pruneWarns(remindResult.pruneFailed) || remindResult.notRemoved || remindResult.sentBefore || tellWarns(remindResult)
                  ? MessageBarType.warning
                  : MessageBarType.info
              }
              isMultiline
              styles={{ root: { marginTop: 8 } }}
            >
              {remindResult.error ? (
                <>
                  당일 알림을 예약하지 못했습니다: {remindResult.error}
                  {remindResult.sentBefore ? ` ${sentBeforeText(remindResult.sentBefore)}` : ''}
                  {remindResult.pruned && remindResult.pruned.length ? ` ${prunedRemindText(remindResult.pruned, true)}` : ''}
                  {remindResult.pruneFailed && ` ${pruneFailText(remindResult.pruneFailed, 10, lateToday(new Date()), !(remindResult.goneSrc && remindResult.goneSrc.length))}`}
                </>
              ) : (
                (() => {
                  const head = [
                    remindResultText(remindResult),
                    remindResult.failed ? `못 건 알림 ${remindResult.failed.length}건. ${failedGroupText(remindResult.failed, 10)}` : '',
                    // '다른 엑셀로 나눠 올린 것이면 그대로'는 한 번만(아래 아직 안 간 알림 줄 끝에)
                    remindResult.pruneFailed ? pruneFailText(remindResult.pruneFailed, 10, lateToday(new Date()), !(remindResult.goneSrc && remindResult.goneSrc.length)) : ''
                  ]
                    .filter((t) => !!t)
                    .join(' ');
                  // 첫 줄에 적을 것이 없으면(끈 분 줄만 있는 등) 빈 줄로 시작하지 않게 아무것도 두지 않는다
                  if (!head && !remindResult.url) return undefined;
                  return (
                    <>
                      {head}
                      {head && remindResult.url ? ' ' : ''}
                      {remindResult.url && (
                        <ExternalFluentLink href={remindResult.url}>
                          예약 목록 열기
                        </ExternalFluentLink>
                      )}
                    </>
                  );
                })()
              )}
              {remindResult.notRemoved && (
                <div style={{ marginTop: 4 }}>
                  {notRemovedText(remindResult.notRemoved)}{' '}
                  {canManage && <Link onClick={scrollToQueue}>예약된 당일 알림 보기</Link>}
                </div>
              )}
              {remindResult.stale && (
                <div style={{ marginTop: 4 }}>
                  이 엑셀에 없는 날 예전 알림 {remindResult.stale.length}건({staleExamples(remindResult.stale)})이 남아 있습니다. 필요하면 지워 주세요.{' '}
                  {canManage && <Link onClick={scrollToQueue}>예약된 당일 알림 보기</Link>}
                </div>
              )}
              {remindResult.goneSrc && (
                <div style={{ marginTop: 4 }}>
                  {goneSourceRemindText(remindResult.goneSrc)}{' '}
                  {canManage && <Link onClick={scrollToQueue}>예약된 당일 알림 보기</Link>}
                </div>
              )}
              {remindResult.protectGone &&
                protectGoneLines(remindResult.protectGone, false).map((t, i, all) => (
                  <div key={i} style={{ marginTop: 4 }}>
                    {t}
                    {i === protectGoneLinkAt(all) && canManage && (
                      <>
                        {' '}
                        <Link onClick={scrollToQueue}>예약된 당일 알림 보기</Link>
                      </>
                    )}
                  </div>
                ))}
              {(remindResult.retry || remindResult.pruneRetry) && phase === 'done' && (
                <>
                  {' '}
                  <Link onClick={() => retryReminders().catch(() => undefined)}>못 건 알림 다시 걸기</Link>
                </>
              )}
            </MessageBar>
          )}

          <div className={styles.composeSend}>
            {phase === 'edit' && (
              <PrimaryButton
                iconProps={{ iconName: 'Send' }}
                text={chatTargets.length ? `${chatTargets.length}명께 보내기` : '보내기'}
                disabled={!chosen.length || parsing || !canManage}
                onClick={() => send()}
              />
            )}
            {phase === 'edit' && !canManage && !mgrPending && (
              <span className={styles.muted}>안내 보내기는 수업 변경 담당자{managers.length ? `(${managers.map((p) => p.name).join(', ')})` : ''}와 관리자만 할 수 있습니다. 시간표 비교는 그대로 볼 수 있습니다.</span>
            )}
            {phase === 'done' && sureNames.length > 0 && (
              <PrimaryButton iconProps={{ iconName: 'Refresh' }} text={`실패한 ${sureNames.length}명께 다시 보내기`} disabled={!canManage} onClick={() => send(sureNames)} />
            )}
            {phase === 'done' && maybeNames.length > 0 && (
              <DefaultButton iconProps={{ iconName: 'Refresh' }} text={`확인이 필요한 ${maybeNames.length}명께 보내기`} disabled={!canManage} onClick={() => send(maybeNames)} />
            )}
            {phase === 'done' && <DefaultButton text="새 엑셀 올리기" onClick={reset} />}
          </div>
        </div>
      </div>
      </React.Fragment>
      )}
      {mgrEdit && (
        <ManagerPicker
          graph={graph}
          data={data}
          config={config}
          appName={props.appName}
          appLink={props.appLink}
          settingsKey="classChangeManagers"
          role="수업 변경·시험 감독 안내 담당자"
          current={mgrEdit}
          who={mgrWho}
          apply={(st, list) => ({ ...st, classChangeManagers: list })}
          onSettings={props.onSettings}
          onNotified={(r) => setHandover(`새 담당자 ${r.sent}명께 알렸습니다.${r.failed.length ? ` (못 보냄: ${r.failed.join(', ')})` : ''}`)}
          onDismiss={() => setMgrEdit(undefined)}
        />
      )}
      {confirmEl}
    </div>
  );
}
