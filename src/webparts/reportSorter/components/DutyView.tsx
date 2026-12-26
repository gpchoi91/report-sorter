/* eslint-disable max-lines */
import * as React from 'react';
import { refreshDigests } from '../services/todayDigest';
import { IStoredCal, storedCalLoader } from '../services/schoolCal';
import { readJson } from '../services/store';
import {
  Checkbox,
  ChoiceGroup,
  DefaultButton,
  Dialog,
  DialogFooter,
  DialogType,
  Dropdown,
  IComboBoxOption,
  Link,
  MessageBar,
  MessageBarType,
  PrimaryButton,
  Spinner,
  SpinnerSize,
  Toggle,
  TextField
} from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { useStay } from './useStay';
import { reorder, useDragSort } from './DragSort';
import { AppComboBox } from './Combo';
import { CountPanel, Draft, KindTeachersButton, OffDayCell, PlanExcelTools, mergeNames, useNeisEvents, useNeisOff } from './DutyPlanTools';
import { offDayOf, WORK_DAY } from '../services/holidays';
import { DEFAULT_CONFIG, IAppConfig, IAppData, IAppSettings, IPerson, firstDenial, isAdmin, managerWho, peekSettings, saveSettingsAs } from '../services/config';
import { Graph } from '../services/graph';
import { allNames, shortName } from '../services/classify';
import { ITeacher, dutyTeacherSource, loadTeacherList, teacherSource } from '../services/teachers';
import { dutyManagerDenied, dutyManagerPending } from '../services/dutyPoolSync';
import { useSchoolAccounts } from './useSchoolAccounts';
import { ACCOUNTS_LOADING, ACCOUNTS_LOADING_MSG, ISchoolAccounts, accountsReady, denyMessage, managerDenyMsg, HOMONYM_ME_MSG, HOMONYM_SHARED_MSG, HOMONYM_TAG, IMyName, ISharedTo, ambiguousName, homonymMissingMsg, mineOf, sharedEmails, appTeacherNames, homonymKnown, myTeacherName, sameName } from '../services/names';
import { featureLink } from '../services/enrollment';
import { fitEnd, isoDate, isoMonth } from '../services/dates';
import { audit } from '../services/audit';
import { saveBlob, XLSX_TYPE } from '../services/download';
import {
  DUTY_KINDS,
  DutyStore,
  IDutyBook,
  IDutyDay,
  IDutyKind,
  IDutyRequest,
  IDutySlot,
  IMyDuty,
  addDays,
  dayLabel,
  decisionHtml,
  dowOf,
  dutiesOf,
  dutyManagers,
  dutyPool,
  emailOf,
  entriesOf,
  isNoDuty,
  NO_DUTY,
  isDutyManager,
  kindOf,
  lastBefore,
  monthRange,
  newRequestId,
  nextWeek,
  noticeHtml,
  copyHtml,
  requestHtml,
  rotate,
  schoolDaysBefore,
  shiftMonth,
  shortDay,
  sk,
  slotsOf,
  splitNames,
  weekdays,
  overlappingRequests,
  requestStillValid,
  doubleBooked,
  AUTO_BY,
  autoAcceptOn,
  autoInfoHtml,
  isOpenRequest,
  shownAnswer,
  claimStale,
  claimInfo,
  claimWaitText,
  requestProgress,
  requestCells,
  autoFinishBlock,
  ApplyState,
  removableRequest,
  rosterNames,
  DutyConflictError,
  cellLabel,
  ISlotRename,
  SlotRenameError,
  renameClashes,
  IDraftStore,
  draftAfterSave,
  draftAfterSlots,
  keepPlanDraft,
  keptPlanCount,
  planDraftKey,
  restorePlanDraft
} from '../services/duty';
import { friendlyError } from '../services/graph';
import { chatFailText, failName, mayHaveArrived, maybeAskText } from '../services/limits';
import { buildMonthSheet } from '../services/dutyBook';
import { DutyFilesMaker, DutyOpenLink } from './DutyFiles';
import { myDutiesView } from '../services/today';
import { RemindLog } from './RemindLog';
import { dutyRowMatch, logStatus } from '../services/remindLog';
import { BEFORE_CHOICES, DutyReminders, IRemindEntry, IRemindFields, IRemindItem, KeptCounts, alreadySent, claimedItem, isKept, keptSentence, stuckItem, beforeLabel, dedupedNote, firstNotifyDay, scheduleAdds, notifyWindow, outdatedWeekendReminders, planReminders, reconcileReminders, REMIND_NOTICE_SAVED, replaceText, sameDayClosed, shownNotifyDays, staleReminders, uncheckedReminders, withSentNote } from '../services/dutyRemind';
import { ManagerPicker } from './ManagerPicker';
import { Segment } from './LookupView';
import { FeatureIntro, FeaturePivot, Guide, useFirstTab, useFirstTabAfterCheck, FeatureTitle } from './Guide';
import { useConfirm } from './Confirm';
import { stayWhy, useCloseGuard, useLeaveGuard } from './useLeaveGuard';
import { useFollow } from './follow';
import { mergeRows, mergeSlots } from '../services/settingsLists';

interface IProps {
  data: IAppData;
  graph: Graph;
  config: IAppConfig;
  appName: string;
  appLink?: string;
  onSettings: (s: IAppSettings) => void;
}

type Tab = 'mine' | 'table' | 'requests' | 'plan' | 'notice';

/** 이 화면에서 함께 쓰는 값 */
interface ICtx extends IProps {
  store: DutyStore;
  reminders: DutyReminders;
  book: IDutyBook;
  teachers: ITeacher[] | undefined;
  /** 내 이름(같은 이름 선생님이 있으면 괄호까지. 누구인지 모르면 기본 이름이라 어느 칸과도 같지 않음) */
  myName: string;
  /** 같은 이름 선생님 기본 이름(당번 명단 + 시간표·담임 명단): 이름 비교에 함께 넘긴다 */
  hom: string[];
  /** 나는 누구인가(보기용 내 당번: 기본 이름만 적힌 같은 이름 칸도 두 분 모두에게 보임) */
  who: IMyName;
  admin: boolean;
  /** 내가 맡은 지도(관리자는 모두) */
  myKinds: IDutyKind[];
  today: string;
  refresh: () => void;
  /** 지도의 자리(담당자가 정한 것) */
  slots: (k: IDutyKind) => IDutySlot[];
  /** 이름(·이메일) → 앱 선생님 명단의 선생님 */
  findTeacher: (name: string, email?: string) => ITeacher | undefined;
  /** 기본 이름만 적힌 같은 이름 칸의 받는 분들(자동·일괄 알림: 같은 이름 선생님 모두에게, 학교 계정 목록·연결표 등으로 찾은 분) + 못 찾은 분 */
  sharedMails: (name: string) => ISharedTo;
  /** 1:1 채팅(나 자신이면 건너뜀). 보냈으면 true */
  chat: (name: string, email: string | undefined, html: string) => Promise<boolean>;
  /** 당번이 바뀐 날의 예약 알림을 지금 당번표대로 다시 건다. 다시 건 수·계정을 못 찾아 알림을 못 건 분 */
  reschedule: (kind: IDutyKind, dates: string[], by?: string) => Promise<IRescheduled>;
  /** 당번 없는 날(공휴일·NEIS 휴업일·담당자가 정한 쉬는 날)인지: 알림 날을 셀 때 건너뜀 */
  offDay: (date: string) => boolean;
  /** NEIS 휴업일을 다 읽을 때까지 기다린다(읽지 못하면 공휴일·정한 날로만). 알림을 걸거나 읽기 전에 */
  offReady?: () => Promise<void>;
  /** NEIS 휴업일을 읽지 못했으면 그 안내 */
  offMsg?: string;
  link?: string;
  /** 선생님 명단을 읽지 못한 까닭(있으면 채팅·예약을 막음, D-11) */
  teacherErr?: string;
}

const now = (): string => {
  const d = new Date();
  const p = (n: number): string => String(n).padStart(2, '0');
  return `${isoDate(d)} ${p(d.getHours())}:${p(d.getMinutes())}`;
};

/** 예약 알림 다시 걸기 결과. level·text = 화면에 보일 안내(replaceText, ok면 text 없음) */
interface IRescheduled {
  n: number;
  missing: string[];
  level: 'ok' | 'warn' | 'err';
  text: string;
}

/** 알림 막대 모양: 성공·주의(된 일은 있지만 확인할 것)·실패(R1U-1: 저장된 뒤의 주의는 빨간 오류로 보이지 않게) */
type BarMsg = { ok: boolean; text: string; warn?: boolean };
const barType = (m: BarMsg): MessageBarType => (m.ok ? MessageBarType.success : m.warn ? MessageBarType.warning : MessageBarType.error);

const descOf = (slots: IDutySlot[], name: string): string => {
  const s = slots.find((x) => x.name === name);
  return (s && s.desc) || '';
};

/** 창 안 저장소(막힌 브라우저면 없음) */
function draftStore(): IDraftStore | undefined {
  try {
    return typeof window !== 'undefined' && window.sessionStorage ? window.sessionStorage : undefined;
  } catch {
    return undefined;
  }
}
const draftKeyOf = (ctx: Pick<ICtx, 'data'>): string => planDraftKey(ctx.data.me.userPrincipalName || ctx.data.me.mail || ctx.data.me.id || '');

export function DutyView(props: IProps): React.ReactElement {
  const { data, graph, config } = props;
  const store = React.useMemo(() => new DutyStore(graph, data.settingsLoc, data.settings.files && data.settings.files.duty), [graph, data.settingsLoc, data.settings.files && data.settings.files.duty]);
  // 같은 이름 선생님 판정에 시간표·담임 명단·연결표 이름도 쓴다
  store.setExtraNames(appTeacherNames(data));
  const reminders = React.useMemo(() => new DutyReminders(graph, config), [graph, config]);
  const [book, setBook] = React.useState<IDutyBook | null | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  const [teachers, setTeachers] = React.useState<ITeacher[] | undefined>();
  // 나는 누구인가(같은 이름 선생님이면 담임 명단 이메일·연결표로 괄호 이름을 정함), 당번 명단까지 본다
  const dutyNames: string[] = [];
  if (book) {
    dutyNames.push(...rosterNames(book.days), ...book.teachers.map((t) => t.name));
    for (const k of Object.keys(book.kindTeachers)) (book.kindTeachers[k] || []).forEach((t) => dutyNames.push(t.name));
  }
  // 당번 '선생님' 시트의 괄호 이름+이메일도 '나' 정하기에 쓴다(C7: 담임 명단 → 당번 시트 → 연결표 → 표시 이름)
  const dutyPeople = book ? book.teachers.concat(...Object.keys(book.kindTeachers).map((k) => book.kindTeachers[k] || [])) : [];
  const who = myTeacherName(data, dutyNames, dutyPeople);
  // 학교 계정 목록: 처음 화면이 앱 시작 때 읽은 것과 같은 것(화면마다 판정이 달라지지 않게, I1·C2). 처음 화면 밖이면 이 화면이 읽은 것
  const school = useSchoolAccounts();
  const ownSchool: ISchoolAccounts = school || (teachers === undefined ? ACCOUNTS_LOADING : accountsReady(teachers));
  /** 학교 계정 목록(읽었을 때만): 함께 받을 분 찾기에 쓴다 */
  const accounts = ownSchool.status === 'ready' ? ownSchool.list : teachers && teachers.length ? teachers : undefined;
  // 담당자 판정(권한)은 보기와 같은 자료(당번표 이름·당번 선생님 시트 이메일) + 연결표·학교 계정 목록까지 보고 엄격하게(I1·C7).
  // 당번표·계정 목록을 읽는 중에는 이름만 적힌 담당자를 열지 않는다(잠깐 열렸다 닫히지 않게)
  const judgeSchool: ISchoolAccounts = book === undefined && !err ? { status: 'loading', list: ownSchool.list } : ownSchool;
  const mgrWho = managerWho(data, { names: dutyNames, people: dutyPeople, school: judgeSchool });
  const isMgr = DUTY_KINDS.some((k) => isDutyManager(config, data, shortName(data.me.displayName), k.key, mgrWho));
  const firstTab = useFirstTab('duty', { requests: isMgr, plan: isMgr, notice: isMgr }) as Tab;
  const [tab, setTab] = React.useState<Tab>(firstTab);
  // 당번 정하기 탭은 한 번 연 뒤에는 다른 탭으로 가도 숨겨만 둔다: 저장하지 않은 칸이 사라지지 않게(D-26)
  const planOpened = React.useRef(false);
  if (tab === 'plan') planOpened.current = true;
  // 이름만 적힌 담당자: 확인(당번표·계정 목록 읽기)이 끝나면 한 번 처음 탭으로(사용자가 탭을 누르지 않았으면, 4회차 I2)
  const pickTab = useFirstTabAfterCheck(firstTab, judgeSchool.status === 'loading', tab, (t) => setTab(t as Tab));
  const [editKind, setEditKind] = React.useState<IDutyKind | undefined>();
  const [note, setNote] = React.useState<string | undefined>();
  const myName = shortName(data.me.displayName);
  const admin = isAdmin(config, data);
  const myKinds = DUTY_KINDS.filter((k) => isDutyManager(config, data, myName, k.key, mgrWho));
  const mgrDenied = !admin && !myKinds.length && dutyManagerDenied(config, data, myName, mgrWho);
  const mgrPending = !admin && !myKinds.length && dutyManagerPending(config, data, myName, mgrWho);
  /** 담당자 안내(까닭에 맞는 조치 하나, C8) */
  const mgrDenyText = (): string => {
    const names: string[] = [];
    DUTY_KINDS.forEach((k) => dutyManagers(data.settings, k.key).forEach((p) => !(p.email || '').trim() && names.push(p.name)));
    const d = firstDenial(names, mgrWho!);
    return d && d.check.why !== 'homonym' ? denyMessage(d.check, d.name, 'manager') : managerDenyMsg('지도 당번');
  };
  const today = isoDate();
  // 같은 이름 선생님인데 괄호 없이 기본 이름만 적힌 칸(오늘부터): 이름별로 묶고 날짜는 쉼표로
  const bareBy: { name: string; dates: string[] }[] = [];
  if (book)
    for (const d of book.days) {
      if (d.date < today) continue;
      for (const k of Object.keys(d.cells)) {
        const v = d.cells[k];
        if (!ambiguousName(v, who.homonyms)) continue;
        const g = bareBy.find((x) => x.name === v) || (bareBy[bareBy.push({ name: v, dates: [] }) - 1]);
        const md = `${Number(d.date.slice(5, 7))}/${Number(d.date.slice(8, 10))}`;
        if (g.dates.indexOf(md) < 0) g.dates.push(md);
      }
    }
  const bareText = bareBy.map((g) => `${g.name} — ${g.dates.length > 12 ? `${g.dates.slice(0, 12).join(', ')} 외 ${g.dates.length - 12}일` : g.dates.join(', ')}`).join(' / ');

  // NEIS 휴업일(재량휴업일·방학): 당번 정하기 표처럼 알림에서도 쉬는 날로 본다
  const neisOff = useNeisOff(data.settings.neis, today);

  const load = React.useCallback(() => {
    setErr(undefined);
    // 지도 파일 하나를 읽지 못해도 읽은 지도는 보여 주고, 못 읽은 지도만 알린다(D-13)
    store
      .loadSome()
      .then((b) => setBook(b || null))
      .catch((e: unknown) => setErr(friendlyError(e)));
  }, [store]);
  React.useEffect(load, [load]);
  /** 선생님 명단을 읽지 못함(D-11: 빈 명단으로 넘기면 모든 분이 '계정 못 찾음'으로 빠진 채 예약·발송된다) */
  const [teacherErr, setTeacherErr] = React.useState<string | undefined>();
  const [teacherVer, setTeacherVer] = React.useState(0);
  React.useEffect(() => {
    setTeacherErr(undefined);
    loadTeacherList(graph, teacherSource(config, data.settings, DEFAULT_CONFIG.teacherGroupMail), data.me.userPrincipalName)
      .then(setTeachers)
      .catch((e) => {
        setTeachers([]);
        setTeacherErr(friendlyError(e));
      });
  }, [graph, config, data.settings.teacherSource, teacherVer]);

  const findTeacher = (name: string, email?: string, list: ITeacher[] = teachers || []): ITeacher | undefined => {
    const known = homonymKnown(data);
    const hom = who.homonyms;
    const mail = (email || (book ? emailOf(name, book.teachers, list, hom, known) : '') || '').toLowerCase();
    if (mail) {
      const t = list.find((x) => x.email.toLowerCase() === mail);
      if (t) return t;
    }
    // 같은 이름 선생님인데 기본 이름만이면 누구인지 모르므로 찾지 않는다
    if (ambiguousName(name, hom)) return undefined;
    const same = list.filter((x) => sameName(name, x.name, hom));
    return same.length === 1 ? same[0] : undefined;
  };
  const sharedMails = (name: string): ISharedTo => {
    if (!ambiguousName(name, who.homonyms)) return { emails: [], names: [], missing: [] };
    const known = homonymKnown(data);
    return sharedEmails(name, who.homonyms, known.names.concat(dutyNames), known.homerooms, known.links, dutyPeople, accounts);
  };
  const chat = async (name: string, email: string | undefined, html: string): Promise<boolean> => {
    const t = findTeacher(name, email);
    if (!t) throw new Error(`${name} 선생님 계정을 찾지 못했습니다`);
    if (t.id === data.me.id) return false;
    await graph.sendOneOnOne(data.me.id, t.id, html);
    return true;
  };
  const slots = (k: IDutyKind): IDutySlot[] => slotsOf(data.settings, k);
  const offDay = (d: string): boolean => !!offDayOf(d, data.settings.duty && data.settings.duty.offDays, neisOff.events());
  const link = featureLink(props.appLink, 'duty');
  const notice = (k: IDutyKind): string =>
    (data.settings.duty && data.settings.duty.remindNotices && data.settings.duty.remindNotices[k.key]) ||
    (data.settings.duty && data.settings.duty.notices && data.settings.duty.notices[k.key]) ||
    '';

  /** 예약 알림 줄 만들기(지금 당번표·안내 문구·자리 설명으로) */
  const planFor = (
    kind: IDutyKind,
    dates: string[],
    befores: number[],
    cc: { name: string; email: string }[],
    by: string = myName,
    notifyFrom: string = firstNotifyDay(today),
    accountsNow?: ITeacher[]
  ): ReturnType<typeof planReminders> => {
    const b = store.book!;
    const ss = slots(kind);
    const days = dates.map((date) => ({
      date,
      entries: entriesOf(
        b.days.find((d) => d.date === date),
        kind,
        ss
      ).map((e) => {
        const t = findTeacher(e.name, undefined, accountsNow);
        const sh = t ? undefined : sharedMails(e.name);
        return { ...e, email: t ? t.email : undefined, emails: sh && sh.emails, sharedMissing: sh && sh.missing, desc: descOf(ss, e.slot) };
      })
    }));
    return planReminders({
      kind,
      days,
      befores,
      cc,
      today: notifyFrom,
      off: offDay,
      // 저녁 9시가 지나 당번표를 저장하면 오늘의 '당일 아침' 알림은 새로 걸지 않는다(R10X-8)
      sameDay: { today, now: new Date() },
      sender: by,
      html: (e, date, before, notifyDate) =>
        noticeHtml({ kind, name: e.name, duties: [{ date, slot: e.slot, desc: e.desc }], notice: notice(kind), by, appName: props.appName, appLink: link, before, notifyDate }),
      ccHtml: (date, before, entries, notifyDate) => copyHtml({ kind, date, entries, notice: notice(kind), before, appName: props.appName, appLink: link, notifyDate })
    });
  };

  /**
   * 예약 알림 다시 걸기(당번이 바뀐 뒤). 바뀐 선생님 몫만 바꿔 끼운다(reconcileReminders):
   * 바뀌지 않은 분 알림은 그대로 두고, 오늘 보낼 차례이거나 다시 보내기 기다리는 오늘 알림은 바꿔 끼울 때만 지운다.
   * 새 알림을 먼저 건 다음 옛 알림을 지운다(도중에 끊겨도 알림이 사라지지 않게). n = 새로 건 알림 수
   */
  const reschedule = async (kind: IDutyKind, dates: string[], by?: string): Promise<IRescheduled> => {
    const b = store.book;
    const missing: string[] = [];
    const none: IRescheduled = { n: 0, missing, level: 'ok', text: '' };
    if (!b) return none;
    await neisOff.ready();
    // 이미 보낸 알림도 함께 읽는다: 바뀌지 않은 분께 오늘 이미 간 알림을 다시 걸지 않게(D-18, reconcileReminders)
    const items = (await reminders.itemsOn(notifyWindow(dates, today, 5, offDay))).filter((x) => x.kind === kind.key && dates.indexOf(x.date) >= 0);
    // 걸린 알림이 하나도 없던 날(예약하지 않은 날)은 손대지 않는다
    if (!items.length) return none;
    // 선생님 명단을 아직 읽는 중이거나 읽지 못했으면 다시 읽는다. 그래도 안 되면 모든 분이 '계정 없음'이 되어
    // 걸려 있던 알림까지 지워지므로, 알림은 건드리지 않고 멈춘다(R6C-1)
    let accountsNow = teachers && !teacherErr ? teachers : undefined;
    if (!accountsNow)
      accountsNow = await loadTeacherList(graph, teacherSource(config, data.settings, DEFAULT_CONFIG.teacherGroupMail), data.me.userPrincipalName).catch((e) => {
        throw new Error(`선생님 명단을 읽지 못함: ${friendlyError(e)}`);
      });
    if (!accountsNow.length) throw new Error('선생님 명단이 비어 있음');
    const first = firstNotifyDay(today);
    const adds: IRemindFields[] = [];
    const removes: string[] = [];
    for (const date of dates) {
      const mine = items.filter((x) => x.date === date);
      if (!mine.length) continue;
      const befores = mine.map((x) => x.before).filter((v, i, a) => a.indexOf(v) === i);
      const cc = mine
        .filter((x) => x.cc)
        .map((x) => x.rest)
        .filter((v, i, a) => a.indexOf(v) === i)
        .map((email) => ({ name: email, email }));
      // 오늘 알림도 계획에 넣어 두고(바꿔 끼울 때만 쓰임) 맞춰 본다
      const plan = planFor(kind, [date], befores, cc, by || myName, today, accountsNow);
      plan.missing.forEach((m) => missing.indexOf(m) < 0 && missing.push(m));
      // 내일 이후 알림은 글이 바뀌었으면(앱 예전 버전 문구 등) 새 글로 바꿔 끼운다(R3F-11). 오늘 알림은 그대로
      // 저녁 9시가 지났으면 오늘의 '당일 아침' 알림은 계획에서 빠지므로 그날 걸린 당일 알림은 지우지 않는다(R11C-3)
      const r = reconcileReminders(mine, plan.items, first, addDays(today, 1), sameDayClosed() ? today : undefined);
      adds.push(...r.add);
      removes.push(...r.remove);
    }
    if (!adds.length && !removes.length) return none;
    // 바꿔 끼운 뒤 다시 읽어 다른 기기가 같은 때 건 같은 알림을 하나로(R4F-6). 이 기기가 이번에 건 알림만 지운다(R5C-2).
    // 오늘 알림 날은 이번에 건 오늘 알림이 겹칠 때만 그것을 지우고, 예전부터 있던 오늘 알림은 건드리지 않는다(R5F-6)
    const done = await reminders.replace(adds, removes, { dedupeFrom: addDays(today, 1), dedupeToday: today });
    const t = replaceText(done, '안내 보내기 탭에서 다시 예약해 주세요.');
    // 겹쳐서 지운 이번 알림은 빼고 센다(R6U-7)
    return { n: done.stopped ? 0 : Math.max(0, done.added - (done.deduped || 0)), missing, level: t.level, text: t.text };
  };
  if (err)
    return (
      <MessageBar messageBarType={MessageBarType.error} isMultiline>
        당번표를 읽지 못했습니다: {err} <Link onClick={load}>다시 시도</Link>
      </MessageBar>
    );
  if (book === undefined) return <Spinner size={SpinnerSize.large} label="당번표를 불러오는 중..." />;

  const head = (
    <div className={styles.lookupHead}>
      <div style={{ flex: 1, minWidth: 0 }}>
        <FeatureTitle feature="duty" icon="🦺" name="지도 당번" />
        <FeatureIntro feature="duty" />
        <div className={styles.dutyKindCards}>
          {DUTY_KINDS.map((k) => {
            const m = dutyManagers(data.settings, k.key);
            return (
              <div key={k.key} className={styles.dutyKindCard} style={{ borderTopColor: k.color }}>
                {myKinds.indexOf(k) >= 0 ? (
                  <button type="button" className={styles.dutyKindMgrBtn} style={{ borderColor: k.color }} onClick={() => setEditKind(k)}>
                    {k.icon} {k.name} 담당자 바꾸기
                  </button>
                ) : (
                  <b>
                    {k.icon} {k.name}
                  </b>
                )}
                <div>
                  담당 <b>{m.length ? m.map((p) => p.name).join(', ') : '관리자'}</b>
                  <span className={styles.muted}> · 자리 {slots(k).length}명</span>
                </div>
                {book && myKinds.length > 0 && <DutyOpenLink kind={k} url={book.files[k.key] && book.files[k.key]!.webUrl} />}
              </div>
            );
          })}
        </div>
      </div>
      <div className={styles.detailBtns}>
        <button type="button" className={styles.pillBtn} onClick={load}>
          🔄 새로 고침
        </button>
      </div>
    </div>
  );

  if (book === null)
    return (
      <div>
        {head}
        <DutyFilesMaker store={store} teachers={teachers} teacherErr={teacherErr} missing={DUTY_KINDS} canMake={myKinds} full onCreated={load} />
      </div>
    );

  const ctx: ICtx = {
    ...props,
    store,
    reminders,
    book,
    teachers,
    myName: who.name,
    hom: who.homonyms,
    who,
    admin,
    myKinds,
    today,
    // 엑셀에 쓴 뒤 저장소가 가진 최신 내용으로 다시 그린다
    refresh: () => setBook(store.book ? { ...store.book } : null),
    slots,
    findTeacher,
    sharedMails,
    chat,
    reschedule,
    offDay,
    offReady: neisOff.ready,
    offMsg: neisOff.msg,
    link,
    teacherErr
  };
  const pending = book.requests.filter((r) => isOpenRequest(r) && myKinds.some((k) => kindOf(r.kind) === k));
  // 지난번에 저장하지 않고 나간 당번 정하기 칸(당번 정하기 탭을 열면 다시 불러온다)
  const kept = !planOpened.current && myKinds.length ? keptPlanCount(draftStore(), draftKeyOf(ctx)) : undefined;
  const keptPlan = kept && myKinds.some((k) => k.key === kept.kind) ? kept : undefined;

  return (
    <div>
      {head}
      {note && (
        <MessageBar messageBarType={MessageBarType.info} onDismiss={() => setNote(undefined)}>
          {note}
        </MessageBar>
      )}
      {(who.unknown || bareBy.length > 0 || mgrDenied || mgrPending) && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          {who.unknown && <div>{HOMONYM_ME_MSG}</div>}
          {mgrPending && <div>{ACCOUNTS_LOADING_MSG}</div>}
          {mgrDenied && <div>{mgrDenyText()}</div>}
          {bareBy.length > 0 && (
            <div>
              기본 이름만 적힌 칸: {bareText}. {HOMONYM_SHARED_MSG}
            </div>
          )}
        </MessageBar>
      )}
      {store.failed.length > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          {store.failed.map((f) => `${f.kind.name} 당번표를 읽지 못했습니다(${f.why}).`).join(' ')} 나머지 지도만 보입니다. <Link onClick={load}>다시 시도</Link>
        </MessageBar>
      )}
      {teacherErr && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          선생님 명단을 읽지 못했습니다({teacherErr}). 지금은 안내 채팅·예약 알림을 보낼 수 없습니다. <Link onClick={() => setTeacherVer((v) => v + 1)}>다시 시도</Link>
        </MessageBar>
      )}
      <DutyFilesMaker store={store} teachers={teachers} teacherErr={teacherErr} missing={store.missing()} canMake={myKinds} full={false} onCreated={load} />
      {keptPlan && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          당번 정하기에 저장하지 않은 {keptPlan.n}칸이 남아 있습니다({kindOf(keptPlan.kind) ? kindOf(keptPlan.kind)!.name : keptPlan.kind}, {keptPlan.month.slice(0, 4)}년 {Number(keptPlan.month.slice(5, 7))}월).{' '}
          <Link onClick={() => pickTab('plan')}>당번 정하기에서 이어서 저장하기</Link>
        </MessageBar>
      )}
      <Guide id="duty" manager={myKinds.length > 0} />
      <FeaturePivot
        feature="duty"
        selected={tab}
        onSelect={(k) => pickTab(k)}
        show={{ requests: myKinds.length > 0, plan: myKinds.length > 0, notice: myKinds.length > 0 }}
        keeps={['dutyPlan']}
        counts={{ requests: pending.length || undefined }}
        headersOnly
      />
      <div style={{ marginTop: 12 }}>
        {tab === 'mine' && <MineTab {...ctx} />}
        {tab === 'table' && <TableTab {...ctx} />}
        {tab === 'requests' && myKinds.length > 0 && <RequestsTab {...ctx} />}
        {planOpened.current && myKinds.length > 0 && (
          <div style={tab === 'plan' ? undefined : { display: 'none' }}>
            <PlanTab {...ctx} />
          </div>
        )}
        {tab === 'notice' && myKinds.length > 0 && <NoticeTab {...ctx} />}
      </div>
      {editKind && (
        <ManagerPicker
          graph={graph}
          data={data}
          config={config}
          appName={props.appName}
          appLink={props.appLink}
          settingsKey={`duty.managers.${editKind.key}`}
          role={`${editKind.name} 담당자`}
          current={dutyManagers(data.settings, editKind.key)}
          who={mgrWho}
          apply={(s, l) => ({ ...s, duty: { ...(s.duty || {}), managers: { ...((s.duty && s.duty.managers) || {}), [editKind.key]: l } } })}
          onSettings={props.onSettings}
          onNotified={(r) => setNote(`새로 들어온 ${r.sent}명께 채팅으로 알렸습니다.${r.failed.length ? ` (못 보냄: ${r.failed.join(', ')})` : ''}`)}
          onDismiss={() => setEditKind(undefined)}
        />
      )}
    </div>
  );
}

// ---------------------------------------------------------------- 내 당번

function statusTag(s: string, r?: Pick<IDutyRequest, 'answer'>, nowMs: number = Date.now()): React.ReactElement {
  // '처리 중'이 오래 그대로면 창을 닫는 등으로 멈춘 것
  const stuck = s === '처리 중' && !!r && claimStale(r, nowMs);
  const c = stuck ? styles.roleChanged : s === '대기' || s === '처리 중' ? styles.roleOriginal : s === '수락' ? styles.roleHomeroom : s === '확인 필요' ? styles.roleChanged : '';
  return <span className={`${styles.roleTag} ${c}`}>{s === '대기' ? '처리 기다리는 중' : stuck ? '처리가 멈췄습니다' : s === '처리 중' ? '처리하는 중' : s}</span>;
}

function howText(r: Pick<IDutyRequest, 'to' | 'swapDate'>): string {
  if (!r.to) return '담당자가 정함';
  return r.swapDate ? `${r.to} 선생님 ${dayLabel(r.swapDate)} 당번과 맞바꾸기` : `${r.to} 선생님이 대신`;
}

/** 겹치는 대기 요청 한 줄 설명: '12월 15일(월) 아침 B 선생님 → A 선생님 12월 17일(수) 당번과 맞바꾸기' */
function overlapText(x: IDutyRequest): string {
  return `${dayLabel(x.date)} ${x.slot} ${x.from} 선생님 → ${howText(x)}`;
}

function MineTab(ctx: ICtx): React.ReactElement {
  const { book, myName, today } = ctx;
  const [ask, askEl] = useConfirm();
  const [target, setTarget] = React.useState<IMyDuty | undefined>();
  const [msg, setMsg] = React.useState<BarMsg | undefined>();
  // 보기: 기본 이름만 적힌 같은 이름 칸도 놓치지 않게 보인다(⚠ 같은 이름, 그 칸은 변경 요청 불가)
  const mine = myDutiesView(book.days, ctx.who, today, ctx.hom);
  const past = myDutiesView(book.days, ctx.who, undefined, ctx.hom).filter((d) => d.date < today && !d.shared);
  const mail = (ctx.data.me.mail || ctx.data.me.userPrincipalName || '').toLowerCase();
  const myReqs = book.requests
    .filter((r) => (r.fromEmail ? r.fromEmail.toLowerCase() === mail : sameName(r.from, myName, ctx.hom)))
    .slice()
    .reverse();
  const pendingOf = (d: IMyDuty): IDutyRequest | undefined => myReqs.find((r) => isOpenRequest(r) && r.date === d.date && r.slot === d.slot && kindOf(r.kind) === d.kind);
  const tick = useMinuteTick();
  const [busyId, setBusyId] = React.useState<string | undefined>();
  useLeaveGuard(!!busyId);
  // 내 기기에서 돌던 자동 허락이 멈춘 요청: 처음 자동 허락과 같은 조건(설정·날짜·겹침·두 자리)이 맞으면 내가 마무리할 수 있다
  const stuckAuto = (r: IDutyRequest): boolean => r.status === '처리 중' && r.by === AUTO_BY && claimStale(r, tick);
  const finishBlock = (r: IDutyRequest): string => autoFinishBlock(r, book.days, book.requests, ctx.data.settings, today);
  const canFinish = (r: IDutyRequest): boolean => stuckAuto(r) && !finishBlock(r);
  /** 마무리할 수 없는 멈춘 자동 허락의 이유 안내(없으면 '') */
  const blockLine = (r: IDutyRequest): string => {
    const why = stuckAuto(r) ? finishBlock(r) : '';
    return why ? `자동 허락으로 마무리할 수 없습니다: ${why} [요청 취소]를 눌러 주세요.` : '';
  };
  /** 처리 중(아직 멈추기 전) 요청의 안내 */
  const waitLine = (r: IDutyRequest): string => {
    const who = r.by === AUTO_BY ? '자동 허락이' : `${r.by} 선생님이`;
    const wait = claimWaitText(r, tick).replace('이어서 처리할 수 있습니다.', r.by === AUTO_BY ? '마무리하거나 취소할 수 있습니다.' : '취소할 수 있습니다.');
    return `${who} 처리하는 중입니다. 멈췄다면 ${wait}`;
  };

  const finish = async (r: IDutyRequest): Promise<void> => {
    if (!(await ask(`${dayLabel(r.date)} ${r.kind} 변경 요청을 자동 허락으로 마무리할까요?\n• 당번표에서 아직 안 바뀐 칸을 마저 바꾸고, 바뀐 선생님께 채팅으로 알립니다.`, '수락 마무리', { cancelText: '닫기' }))) return;
    setBusyId(r.id);
    try {
      // 처음 자동 허락과 같은 조건을 최신 설정·요청·당번표로 다시 본다. 안 맞으면 마무리하지 않고 [요청 취소] 안내
      const latest = await peekSettings(ctx.graph, ctx.data.settingsLoc).catch(() => undefined);
      // 최신 설정(자동 허락이 켜져 있는지)을 모르면 마무리하지 않는다(옛 설정으로 판단하지 않게)
      if (!latest) {
        setMsg({ ok: false, warn: true, text: '설정을 읽지 못해 마무리하지 않았습니다. 잠시 뒤 다시 눌러 주세요.' });
        return;
      }
      const rk = kindOf(r.kind);
      await (rk ? ctx.store.loadFor([rk]) : ctx.store.load());
      const cur = ctx.store.book || book;
      const r2 = cur.requests.find((x) => x.id === r.id) || r;
      const why = autoFinishBlock(r2, cur.days, cur.requests, latest, today);
      if (why) {
        setMsg({ ok: false, text: `자동 허락으로 마무리할 수 없습니다: ${why} [요청 취소]를 눌러 주세요.` });
        ctx.refresh();
        return;
      }
      const done = await ctx.store.accept(r2, AUTO_BY, now(), '');
      audit('duty', '변경 자동 허락(마무리)');
      setMsg({ ok: true, text: await notifyAutoDone(ctx, done, dutyManagers(ctx.data.settings, (kindOf(r.kind) || { key: '' }).key)) });
      ctx.refresh();
    } catch (e) {
      setMsg({ ok: false, text: friendlyError(e) });
      ctx.store.load().then(ctx.refresh, () => undefined);
    } finally {
      setBusyId(undefined);
    }
  };

  const cancel = async (r: IDutyRequest): Promise<void> => {
    const stuck = r.status === '처리 중' && claimStale(r);
    const lines = [`${dayLabel(r.date)} ${r.kind} 변경 요청을 취소할까요?`];
    if (stuck)
      lines.push(
        hasUnknown(r, book.days)
          ? '• 처리가 멈춘 요청입니다. 바뀐 칸을 알 수 없어 당번표는 그대로 두고 취소합니다.'
          : '• 처리가 멈춘 요청입니다. 이 요청으로 바뀐 당번표 칸은 원래대로 되돌린 뒤 취소합니다.'
      );
    if (!(await ask(lines.join('\n'), '요청 취소하기', { cancelText: '닫기' }))) return;
    setBusyId(r.id);
    try {
      const done = await ctx.store.cancel(r, myName, now());
      audit('duty', '변경 요청 취소');
      if (done.reverted || done.checkDates) refreshToday(ctx, requestDates(done));
      setMsg({ ok: !done.checkDates, warn: true, text: closedText('요청을 취소했습니다.', done) });
      ctx.refresh();
    } catch (e) {
      setMsg({ ok: false, text: friendlyError(e) });
      ctx.store.load().then(ctx.refresh, () => undefined);
    } finally {
      setBusyId(undefined);
    }
  };

  // 대기·취소·거절 요청만 지울 수 있다(수락·처리 중은 기록으로 남김). 지우기 직전에 저장소가 상태를 다시 확인한다
  const removeReq = async (r: IDutyRequest): Promise<void> => {
    const lines = [`${dayLabel(r.date)} ${r.kind} 변경 요청을 지울까요?`];
    if (r.status === '대기') lines.push('• 아직 처리되지 않은 요청이라 담당자 목록에서도 사라집니다.');
    if (busyId || !(await ask(lines.join('\n'), '지우기'))) return;
    // 두 번 눌러 지우기가 두 번 나가지 않게 처리하는 동안 단추를 막는다(D-6)
    setBusyId(r.id);
    try {
      await ctx.store.removeRequest(r);
      audit('duty', '변경 요청 지움');
      setMsg({ ok: true, text: '요청을 지웠습니다.' });
      ctx.refresh();
    } catch (e) {
      setMsg({ ok: false, text: friendlyError(e) });
      ctx.store.load().then(ctx.refresh, () => undefined);
    } finally {
      setBusyId(undefined);
    }
  };

  return (
    <div>
      {askEl}
      {msg && (
        <MessageBar messageBarType={barType(msg)} onDismiss={() => setMsg(undefined)} isMultiline>
          {msg.text}
        </MessageBar>
      )}
      <div className={styles.section}>
        <h3 className={styles.h3}>앞으로 설 당번 {mine.length > 0 && <span className={styles.countPill}>{mine.length}</span>}</h3>
        {!mine.length && <p className={styles.muted}>앞으로 잡힌 당번이 없습니다.</p>}
        {mine.some((d) => d.shared) && (
          <p className={styles.muted} style={{ margin: '4px 0 8px' }}>
            {HOMONYM_TAG} 칸은 괄호로 과목을 적은 뒤 변경 요청할 수 있습니다.
          </p>
        )}
        <div className={styles.ccCards} style={{ maxHeight: 'none' }}>
          {mine.map((d) => {
            const p = pendingOf(d);
            const desc = descOf(ctx.slots(d.kind), d.slot);
            return (
              <div key={`${d.date}-${d.kind.key}-${d.slot}`} className={styles.ccCard} style={{ cursor: 'default', borderLeft: `4px solid ${d.kind.color}` }}>
                <div className={styles.ccHead}>
                  <b>{dayLabel(d.date)}</b>
                  {d.date === today && <span className={`${styles.roleTag} ${styles.roleChanged}`}>오늘</span>}
                  <span>
                    {d.kind.icon} {d.kind.name}
                  </span>
                  <span className={styles.roleTag}>{d.slot}</span>
                  {desc && <span className={styles.muted}>{desc}</span>}
                  {d.shared && (
                    <span className={styles.roleTag} title={HOMONYM_SHARED_MSG}>
                      {HOMONYM_TAG}
                    </span>
                  )}
                  <span className={styles.ccStatus}>
                    {d.shared && !p ? null : p ? (
                      <>
                        {statusTag(p.status, p, tick)}{' '}
                        {canFinish(p) && (
                          <button type="button" className={styles.dutyBtn} disabled={!!busyId} onClick={() => finish(p)} title="멈춘 자동 허락을 마저 처리합니다">
                            수락 마무리
                          </button>
                        )}
                        {(p.status === '대기' || claimStale(p, tick)) && (
                          <button type="button" className={styles.dutyBtn} disabled={!!busyId} onClick={() => cancel(p)}>
                            요청 취소
                          </button>
                        )}
                      </>
                    ) : (
                      <button type="button" className={styles.pillBtn} onClick={() => setTarget(d)}>
                        🔁 변경 요청
                      </button>
                    )}
                  </span>
                </div>
                {p && blockLine(p) && (
                  <MessageBar messageBarType={MessageBarType.warning} isMultiline>
                    {blockLine(p)}
                  </MessageBar>
                )}
              </div>
            );
          })}
        </div>
        {past.length > 0 && <p className={styles.muted}>지난 당번: {past.length}번</p>}
      </div>
      {myReqs.length > 0 && (
        <div className={styles.section}>
          <h3 className={styles.h3}>내가 보낸 변경 요청</h3>
          <div className={styles.tableWrap}>
            <table className={`${styles.table} ${styles.dutyMineTable}`}>
              <thead>
                <tr>
                  <th>당번</th>
                  <th>바꾸는 방법</th>
                  <th>상태</th>
                  <th>답변</th>
                  <th />
                </tr>
              </thead>
              <tbody>
                {myReqs.slice(0, 20).map((r) => (
                  <tr key={r.id}>
                    <td className={styles.dutyMineWhat}>
                      {dayLabel(r.date)} {r.kind} ({r.slot})
                    </td>
                    <td>{howText(r)}</td>
                    <td>
                      {statusTag(r.status, r, tick)}
                      {r.status === '처리 중' && !claimStale(r, tick) && <div className={styles.muted}>{waitLine(r)}</div>}
                      {blockLine(r) && <div className={styles.checkText}>{blockLine(r)}</div>}
                      {r.by && r.status !== '대기' && (
                        <div className={styles.muted}>
                          {r.by === AUTO_BY ? (r.status === '거절' ? '자동 거절' : AUTO_BY) : `${r.by} 선생님`} · {r.byAt}
                        </div>
                      )}
                    </td>
                    <td>{shownAnswer(r)}</td>
                    <td className={styles.dutyMineBtns}>
                      {canFinish(r) && (
                        <button type="button" className={styles.dutyBtn} disabled={!!busyId} onClick={() => finish(r)} title="멈춘 자동 허락을 마저 처리합니다">
                          수락 마무리
                        </button>
                      )}
                      {r.status === '처리 중' && claimStale(r, tick) && (
                        <button type="button" className={styles.dutyBtn} disabled={!!busyId} onClick={() => cancel(r)} title="처리가 멈춘 요청을 취소합니다(바뀐 칸은 되돌림)">
                          요청 취소
                        </button>
                      )}
                      {removableRequest(r) && (
                        <button type="button" className={styles.dutyBtn} disabled={!!busyId} onClick={() => removeReq(r)} title="요청 줄을 지웁니다">
                          지우기
                        </button>
                      )}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}
      {target && (
        <RequestDialog
          ctx={ctx}
          duty={target}
          onDismiss={() => setTarget(undefined)}
          onDone={(text) => {
            setTarget(undefined);
            setMsg({ ok: true, text });
            ctx.refresh();
          }}
        />
      )}
    </div>
  );
}

/** 이름 고르기 목록. 지도를 주면 그 지도 선생님 시트(있으면)만, 없으면 앱 선생님 명단 + 엑셀 '선생님' 시트 */
function nameOptions(ctx: ICtx, except?: string, kind?: IDutyKind): IComboBoxOption[] {
  const names: string[] = [];
  const own = kind ? ctx.book.kindTeachers[kind.key] : undefined;
  if (own && own.length) own.forEach((t) => names.indexOf(t.name) < 0 && names.push(t.name));
  else {
    dutyPool(ctx.teachers || []).forEach((t) => names.indexOf(t.name) < 0 && names.push(t.name));
    dutyPool(ctx.book.teachers).forEach((t) => names.indexOf(t.name) < 0 && names.push(t.name));
  }
  return names
    .filter((n) => !except || !sameName(n, except, ctx.hom))
    .sort((a, b) => a.localeCompare(b, 'ko'))
    .map((n) => ({ key: n, text: n }));
}

function RequestDialog(p: { ctx: ICtx; duty: IMyDuty; onDismiss: () => void; onDone: (text: string) => void }): React.ReactElement {
  const { ctx, duty } = p;
  const [mode, setMode] = React.useState<'pick' | 'manager'>('pick');
  const [to, setTo] = React.useState<string>('');
  const [swap, setSwap] = React.useState<string>('');
  const [reason, setReason] = React.useState('');
  const [busy, setBusy] = React.useState(false);
  const [err, setErr] = React.useState<string | undefined>();
  const theirs = to ? dutiesOf(ctx.book.days, to, ctx.today, ctx.hom).filter((d) => d.kind === duty.kind && d.date !== duty.date) : [];
  // 요청 채팅은 이 지도 담당자에게만(관리자에게는 보내지 않음). 담당자가 없으면 채팅 없이 기록만
  const receivers: IPerson[] = dutyManagers(ctx.data.settings, duty.kind.key);
  const fresh = useFreshRequests(ctx);
  // 자동 허락은 이 기기에서 돈다: 도중에 창을 닫으면 처리가 멈춘다
  useLeaveGuard(busy);
  const auto = mode === 'pick' && autoAcceptOn(ctx.data.settings, duty.kind.key);
  const [agreed, setAgreed] = React.useState(false);
  // 같은 선생님·같은 날을 건드리는, 처리 기다리는 다른 요청(예: B→A 맞바꾸기 대기 중에 C도 A의 같은 날을 요청)
  const overlap =
    mode === 'pick' && to
      ? overlappingRequests({ kind: duty.kind.name, date: duty.date, slot: duty.slot, from: ctx.myName, to, swapDate: swap }, ctx.book.requests)
      : [];
  // 자동 허락은: 바꿀 선생님을 고르고, 미리 이야기했고, 오늘 당번이 아니고, 겹치는 대기 요청이 없을 때만
  const toKnown = !!to && !!ctx.findTeacher(to);
  const autoWhyNot = !auto || !to
    ? ''
    : duty.date <= ctx.today || (!!swap && swap <= ctx.today)
      ? '오늘 당번'
      : !toKnown
        ? '명단에 없는 이름'
        : overlap.length
          ? '다른 요청과 겹침'
          : '';
  const canAuto = auto && !!to && agreed && !autoWhyNot;
  const busyDay = (date: string): boolean =>
    overlappingRequests({ kind: duty.kind.name, date, slot: '', from: '', to, swapDate: '' }, ctx.book.requests).length > 0;
  // 공휴일·쉬는 날로 정해진 날(경고만, 요청은 보낼 수 있음)
  const offNotes = offNotesOf(ctx, [duty.date, mode === 'pick' ? swap : '']);

  const submit = async (): Promise<void> => {
    if (mode === 'pick' && !to) {
      setErr('바꿀 선생님을 골라 주세요.');
      return;
    }
    if (mode === 'pick' && sameName(to, ctx.myName, ctx.hom) && sameName(ctx.myName, to, ctx.hom)) {
      setErr('본인과는 바꿀 수 없습니다. 다른 선생님을 골라 주세요.');
      return;
    }
    setBusy(true);
    setErr(undefined);
    try {
      const toT = mode === 'pick' ? ctx.findTeacher(to) : undefined;
      const r = await ctx.store.addRequest({
        id: newRequestId(),
        at: now(),
        kind: duty.kind.name,
        date: duty.date,
        slot: duty.slot,
        from: ctx.myName,
        fromEmail: ctx.data.me.mail || ctx.data.me.userPrincipalName,
        to: mode === 'pick' ? to : '',
        toEmail: toT ? toT.email : '',
        swapDate: mode === 'pick' ? swap : '',
        reason: reason.trim(),
        status: '대기',
        by: '',
        byAt: '',
        answer: ''
      });
      audit('duty', '변경 요청');
      // 자동 허락: 바꿀 선생님을 정한 요청은 바로 반영. 겹치는 대기 요청·오늘 당번·같은 날 두 자리·설정이 그사이 꺼짐이면 담당자 확인으로
      let autoNote = '';
      if (canAuto) {
        // 설정을 읽지 못해도 요청은 이미 저장됐다: 오류로 보이지 않게 하고, 자동 허락만 하지 않는다(D-9)
        const latest = await peekSettings(ctx.graph, ctx.data.settingsLoc).catch(() => undefined);
        // 창을 열어 둔 사이 들어온 요청도 보도록 한 번 더 읽는다
        await ctx.store.load().catch(() => undefined);
        const cur = ctx.store.book || ctx.book;
        const dbl = doubleBooked(r, cur.days, r.to);
        const lateOverlap = overlappingRequests(r, cur.requests);
        let done: IDutyRequest | undefined;
        if (!latest) autoNote = ' 설정을 읽지 못해 자동 허락은 하지 않았고, 담당자 확인을 기다립니다.';
        else if (!autoAcceptOn(latest, duty.kind.key)) autoNote = ' 자동 허락이 그사이 꺼져 담당자 확인을 기다립니다.';
        else if (lateOverlap.length) autoNote = ' 그사이 다른 요청과 겹쳐 담당자 확인을 기다립니다.';
        else if (dbl.length) autoNote = ` ${dbl.join(' ')} 그래서 담당자 확인을 기다립니다.`;
        else
          try {
            done = await ctx.store.accept(r, AUTO_BY, now(), '');
          } catch (e) {
            // 실패 이유를 그대로(그사이 담당자가 처리함·당번표가 바뀜·일부만 바뀜 등). 처리되지 않았으면 담당자가 확인한다
            autoNote = ` 자동으로 반영하지 못했습니다: ${friendlyError(e)}`;
            await ctx.store.load().catch(() => undefined);
            const now2 = ctx.store.book && ctx.store.book.requests.find((x) => x.id === r.id);
            if (!now2 || isOpenRequest(now2)) autoNote += ' 담당자 확인을 기다립니다.';
          }
        if (done) {
          audit('duty', '변경 자동 허락');
          p.onDone(await notifyAutoDone(ctx, done, receivers));
          return;
        }
      }
      const html = requestHtml(r, { appName: ctx.appName, appLink: ctx.link });
      const failed: string[] = [];
      for (const m of receivers) {
        try {
          await ctx.chat(m.name, m.email, html);
        } catch (e) {
          failed.push(failName(m.name, e));
        }
      }
      p.onDone(
        (receivers.length
          ? `변경 요청을 보냈습니다. ${receivers.map((m) => m.name).join(', ')} 선생님이 확인하면 결과를 채팅으로 알려 드립니다.`
          : `변경 요청을 기록했습니다. ${duty.kind.name} 담당자가 아직 정해지지 않아 채팅은 보내지 않았습니다. 처리되면 결과를 채팅으로 알려 드립니다.`) +
          autoNote +
          (failed.length ? ` (채팅을 못 보낸 분: ${failed.join(', ')}. 직접 알려 주세요)` : '')
      );
    } catch (e) {
      setErr(friendlyError(e));
      setBusy(false);
    }
  };

  return (
    <Dialog
      hidden={false}
      onDismiss={() => !busy && p.onDismiss()}
      dialogContentProps={{ type: DialogType.normal, title: '당번 변경 요청', subText: `${dayLabel(duty.date)} ${duty.kind.icon} ${duty.kind.name} (${duty.slot})` }}
      minWidth={420}
      modalProps={{ isBlocking: true }}
    >
      <ChoiceGroup
        selectedKey={mode}
        options={[
          { key: 'pick', text: '바꿀 선생님을 정했습니다' },
          { key: 'manager', text: '담당자에게 맡깁니다' }
        ]}
        onChange={(_, o) => o && setMode(o.key as 'pick' | 'manager')}
      />
      {mode === 'pick' && (
        <>
          <AppComboBox
            label="대신 서거나 맞바꿀 선생님"
            allowFreeform
            autoComplete="on"
            options={nameOptions(ctx, ctx.myName, duty.kind)}
            selectedKey={to || null}
            text={to}
            onChange={(_, o, __, v) => {
              setTo(o ? String(o.key) : (v || '').trim());
              setSwap('');
              setAgreed(false);
            }}
          />
          {to && (
            <Dropdown
              label="맞바꿀 날짜"
              selectedKey={swap}
              options={[{ key: '', text: '맞바꾸지 않음(대신 서 주심)' }, ...theirs.map((d) => ({ key: d.date, text: `${dayLabel(d.date)} ${d.slot}${busyDay(d.date) ? ' ⏳ 요청 대기' : ''}` }))]}
              onChange={(_, o) => setSwap(o ? String(o.key) : '')}
            />
          )}
          {to && !theirs.length && (
            <p className={styles.muted}>
              {to} 선생님은 앞으로 잡힌 {duty.kind.name} 당번이 없어 대신 서기만 고를 수 있습니다.
            </p>
          )}
          {overlap.length > 0 && (
            <MessageBar messageBarType={MessageBarType.warning} isMultiline>
              <b>처리를 기다리는 다른 요청과 겹칩니다.</b>
              <ul className={styles.overlapList}>
                {overlap.map((x) => (
                  <li key={x.id}>{overlapText(x)}</li>
                ))}
              </ul>
              보낼 수는 있지만, 먼저 처리된 요청대로 당번표가 바뀝니다. 그 때문에 이 요청을 처리할 수 없게 되면 자동 거절되고 채팅으로 알려 드립니다.
            </MessageBar>
          )}
          <p className={styles.muted}>바꿀 선생님과 먼저 이야기해 두시면 담당자가 빨리 처리할 수 있습니다.</p>
        </>
      )}
      <TextField label="사유(선택)" multiline rows={2} value={reason} disabled={busy} onChange={(_, v) => setReason(v || '')} />
      {auto && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline>
          {autoWhyNot ? (
            <>
              <b>자동 허락</b>이 켜진 지도지만 {autoWhyNot === '오늘 당번' ? '오늘 당번이 걸린 요청은' : autoWhyNot === '명단에 없는 이름' ? '선생님 명단에 없는 이름은' : '다른 요청과 겹치는 요청은'}{' '}
              담당자가 확인합니다.
            </>
          ) : (
            <>
              <b>자동 허락</b>이 켜진 지도입니다. 바꿀 선생님과 미리 이야기했다고 체크하면 보내자마자 당번표에 반영되고 바꿀 선생님께 채팅으로 알립니다. 체크하지 않으면 담당자가 확인합니다.
            </>
          )}
        </MessageBar>
      )}
      {auto && !!to && !autoWhyNot && (
        <Checkbox label={`${to} 선생님과 미리 이야기했습니다`} checked={agreed} onChange={(_, c) => setAgreed(!!c)} styles={{ root: { marginTop: 8 } }} />
      )}
      {canAuto ? null : receivers.length ? (
        <p className={styles.muted}>
          요청은 {duty.kind.name} 담당자 {receivers.map((m) => m.name).join(', ')} 선생님께만 1:1 채팅으로 갑니다.
        </p>
      ) : (
        <MessageBar messageBarType={MessageBarType.warning}>
          {duty.kind.name} 담당자가 아직 정해지지 않았습니다. 요청은 앱에 기록되고 채팅은 가지 않습니다. 관리자께 담당자 지정을 부탁해 주세요(⚙️ 관리 › 담당자·권한).
        </MessageBar>
      )}
      {offNotes.length > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          {offNotes.join(' ')} 당번이 없는 날일 수 있으니 담당자께 확인해 주세요.
        </MessageBar>
      )}
      {err && <MessageBar messageBarType={MessageBarType.error}>{err}</MessageBar>}
      <DialogFooter>
        <PrimaryButton
          text={busy ? '보내는 중...' : !fresh ? '확인 중...' : canAuto ? '바로 바꾸기' : '요청 보내기'}
          disabled={busy || !fresh}
          onClick={submit}
        />
        <DefaultButton text="닫기" disabled={busy} title={busy ? '처리가 끝날 때까지 기다려 주세요' : undefined} onClick={p.onDismiss} />
      </DialogFooter>
    </Dialog>
  );
}

// ---------------------------------------------------------------- 당번표(달별)

function MonthNav(p: { month: string; onChange: (m: string) => void }): React.ReactElement {
  const [y, m] = p.month.split('-');
  return (
    <span className={styles.ccSummary} style={{ margin: 0 }}>
      <button type="button" className={styles.tinyBtn} onClick={() => p.onChange(shiftMonth(p.month, -1))} aria-label="지난달">
        ◀
      </button>
      <b style={{ minWidth: 92, textAlign: 'center' }}>
        {y}년 {Number(m)}월
      </b>
      <button type="button" className={styles.tinyBtn} onClick={() => p.onChange(shiftMonth(p.month, 1))} aria-label="다음 달">
        ▶
      </button>
      <button type="button" className={styles.dutyBtn} onClick={() => p.onChange(isoMonth())}>
        이번 달
      </button>
    </span>
  );
}

function TableTab(ctx: ICtx): React.ReactElement {
  const { book, today } = ctx;
  const [month, setMonth] = React.useState(isoMonth());
  const [kind, setKind] = React.useState<string>('all');
  const kinds = (kind === 'all' ? DUTY_KINDS : DUTY_KINDS.filter((k) => k.key === kind)).map((k) => ({ kind: k, slots: ctx.slots(k) }));
  const { from, to } = monthRange(month);
  const days = book.days.filter((d) => d.date >= from && d.date <= to);
  const download = async (): Promise<void> => {
    const [y, m] = month.split('-');
    const title = `${y}년 ${Number(m)}월 ${kind === 'all' ? '지도 당번표' : `${kinds[0].kind.name} 당번표`}`;
    saveBlob(new Blob([await buildMonthSheet(title, kinds, days)], { type: XLSX_TYPE }), `${title}.xlsx`);
    audit('duty', '인쇄용 당번표 내려받기');
  };
  return (
    <div>
      <div className={styles.filterRow}>
        <MonthNav month={month} onChange={setMonth} />
        <Segment items={[{ key: 'all', text: '전체' }, ...DUTY_KINDS.map((k) => ({ key: k.key, text: k.short }))]} value={kind} onChange={setKind} />
        <button type="button" className={styles.pillBtn} onClick={download} disabled={!days.length}>
          📥 인쇄용 엑셀
        </button>
      </div>
      {!days.length ? (
        <p className={styles.muted}>이 달에는 당번이 아직 없습니다.</p>
      ) : (
        <div className={styles.tableWrap}>
          <table className={`${styles.table} ${styles.dutyTable}`}>
            <thead>
              <tr>
                <th rowSpan={2}>날짜</th>
                {kinds.map((k) => (
                  <th key={k.kind.key} colSpan={Math.max(1, k.slots.length)} style={{ borderTop: `3px solid ${k.kind.color}` }}>
                    {k.kind.icon} {k.kind.name}
                  </th>
                ))}
                <th rowSpan={2}>비고</th>
              </tr>
              <tr>
                {kinds.map((k) =>
                  k.slots.length ? (
                    k.slots.map((s) => (
                      <th key={`${k.kind.key}/${s.name}`} title={s.desc} className={styles.dutySlotHead}>
                        {s.name}
                      </th>
                    ))
                  ) : (
                    <th key={k.kind.key} className={styles.muted}>
                      자리 없음
                    </th>
                  )
                )}
              </tr>
            </thead>
            <tbody>
              {days.map((d) => (
                <tr key={d.date} className={`${d.date === today ? styles.dutyToday : ''} ${dowOf(d.date) === '월' ? styles.dutyMon : ''} ${d.date < today ? styles.dutyPast : ''}`}>
                  <td>{shortDay(d.date)}</td>
                  {kinds.map((k) =>
                    k.slots.length ? (
                      k.slots.map((s) => {
                        const v = d.cells[sk(k.kind.key, s.name)];
                        return (
                          <td key={s.name} className={v && mineOf(v, ctx.who, ctx.hom) ? styles.dutyMine : ''} title={v && mineOf(v, ctx.who, ctx.hom) === 'shared' ? HOMONYM_SHARED_MSG : undefined}>
                            {v || <span className={styles.muted}>·</span>}
                          </td>
                        );
                      })
                    ) : (
                      <td key={k.kind.key} />
                    )
                  )}
                  <td className={styles.muted}>{d.note}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
    </div>
  );
}

// ---------------------------------------------------------------- 변경 요청 처리

function RequestsTab(ctx: ICtx): React.ReactElement {
  const { book, myKinds } = ctx;
  const waiting = (k: IDutyKind): number => book.requests.filter((r) => isOpenRequest(r) && kindOf(r.kind) === k).length;
  // 지도마다 따로 본다(처리할 요청이 있는 지도부터)
  const [kindKey, setKindKey] = React.useState(() => (myKinds.find((k) => waiting(k) > 0) || myKinds[0]).key);
  const kind = myKinds.find((k) => k.key === kindKey) || myKinds[0];
  const all = book.requests.filter((r) => kindOf(r.kind) === kind);
  const pending = all.filter(isOpenRequest).sort((a, b) => (a.date < b.date ? -1 : 1));
  // 상태 칸에 앱이 모르는 글자가 적힌 요청(엑셀에서 직접 고친 경우)
  const odd = all.filter((r) => r.status === '확인 필요');
  const done = all
    .filter((r) => !isOpenRequest(r) && r.status !== '확인 필요')
    .reverse()
    .slice(0, 30);
  const [act, setAct] = React.useState<{ r: IDutyRequest; accept: boolean } | undefined>();
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const tick = useMinuteTick();
  return (
    <div>
      {myKinds.length > 1 && (
        <div style={{ marginBottom: 10 }}>
          <Segment
            items={myKinds.map((k) => ({ key: k.key, text: `${k.icon} ${k.short}${waiting(k) ? ` (${waiting(k)})` : ''}` }))}
            value={kind.key}
            onChange={setKindKey}
          />
        </div>
      )}
      {msg && (
        <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.warning} onDismiss={() => setMsg(undefined)} isMultiline>
          {msg.text}
        </MessageBar>
      )}
      <AutoAcceptToggle ctx={ctx} kind={kind} />
      {odd.length > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          엑셀 &apos;변경 요청&apos; 시트의 상태 칸을 알아볼 수 없는 요청이 {odd.length}건 있습니다:{' '}
          {odd.map((r) => `${dayLabel(r.date)} ${r.from} 선생님('${r.rawStatus}')`).join(', ')}. 엑셀에서 상태를 대기·수락·거절·취소 중 하나로 고쳐 주세요.
        </MessageBar>
      )}
      <div className={styles.section}>
        <h3 className={styles.h3}>{kind.icon} {kind.name} 처리할 요청 {pending.length > 0 && <span className={styles.countPill}>{pending.length}</span>}</h3>
        {!pending.length && <p className={styles.muted}>{kind.short} 처리할 변경 요청이 없습니다.</p>}
        <div className={styles.ccCards} style={{ maxHeight: 'none' }}>
          {pending.map((r) => {
            const k = kindOf(r.kind);
            const ov = overlappingRequests(r, pending);
            const past = r.date < ctx.today;
            const stuck = r.status === '처리 중' && claimStale(r, tick);
            // 멈춘 요청: 당번표가 요청대로 얼마나 바뀌었는지 칸별로 판정
            const state: ApplyState = stuck ? requestProgress(r, book.days, ctx.hom) : 'none';
            const picked = claimInfo(r).to;
            // 칸 정보가 없어 맞바꿀 날 칸이 바뀌었는지 모름: 거절해도 칸은 되돌리지 않는다
            const unsure = stuck && hasUnknown(r, book.days);
            // 아직 멈추지 않은 다른 분의 처리 중: 기다려야 하므로 단추를 끈다
            const working = r.status === '처리 중' && !stuck && r.by !== ctx.myName;
            const waitTitle = working ? `${r.by === AUTO_BY ? AUTO_BY : `${r.by} 선생님`}이 처리하고 있습니다. 멈췄다면 ${claimWaitText(r, tick)}` : undefined;
            const offStyle: React.CSSProperties | undefined = working ? { opacity: 0.45, cursor: 'not-allowed' } : undefined;
            return (
              <div key={r.id} className={styles.ccCard} style={{ cursor: 'default', borderLeft: `4px solid ${k ? k.color : '#999'}` }}>
                <div className={styles.ccHead}>
                  <b>{dayLabel(r.date)}</b>
                  <span>
                    {k && k.icon} {r.kind}
                  </span>
                  <span className={styles.roleTag}>{r.slot}</span>
                  {past && <span className={`${styles.roleTag} ${styles.roleOriginal}`}>지난 날짜</span>}
                  {r.status === '처리 중' && (
                    <span className={`${styles.roleTag} ${styles.roleChanged}`}>
                      {stuck ? '처리가 멈췄습니다' : `${r.by === AUTO_BY ? AUTO_BY : `${r.by} 선생님`} 처리 중 · ${claimWaitText(r, tick)}`}
                    </span>
                  )}
                  {r.status === '대기' && r.rawStatus === '' && <span className={styles.roleTag}>상태 칸 비어 있음</span>}
                  {ov.length > 0 && <span className={`${styles.roleTag} ${styles.roleChanged}`}>겹침 {ov.length}건</span>}
                  <span className={styles.ccStatus}>
                    <button type="button" className={styles.pillBtn} disabled={working} title={waitTitle} style={offStyle} onClick={() => setAct({ r, accept: true })}>
                      {stuck ? (state !== 'none' ? '✅ 수락 마무리' : '✅ 다시 수락') : '✅ 수락'}
                    </button>
                    <button type="button" className={styles.pillBtn} disabled={working} title={waitTitle} style={offStyle} onClick={() => setAct({ r, accept: false })}>
                      {state !== 'none' && !unsure ? '↩️ 되돌리고 거절' : '↩️ 거절'}
                    </button>
                  </span>
                </div>
                {stuck && (
                  <MessageBar messageBarType={MessageBarType.warning} isMultiline>
                    {progressText(state)}{' '}
                    {unsure
                      ? `맞바꿀 날 칸은 바뀌었는지 알 수 없습니다. ${state !== 'none' ? '[수락 마무리]를' : '[다시 수락]을'} 누르거나, [거절]하면 칸은 그대로 두니 거절한 뒤 당번표를 직접 확인해 주세요.`
                      : state === 'full'
                        ? '[수락 마무리]로 기록·알림을 마치거나 [되돌리고 거절]을 눌러 주세요.'
                        : state === 'partial'
                          ? '[수락 마무리]로 나머지 칸을 마저 바꾸거나 [되돌리고 거절]을 눌러 주세요.'
                          : '[다시 수락]이나 [거절]을 눌러 주세요.'}
                    {state !== 'none' && picked && !r.to ? ` (담당자가 고른 선생님: ${picked})` : ''}
                  </MessageBar>
                )}
                <div className={styles.ccLines} style={{ marginLeft: 4 }}>
                  요청: <b>{r.from}</b> 선생님 ({r.at}) · 방법: <b>{howText(r)}</b>
                  {ov.map((x) => (
                    <span key={x.id} className={styles.overlapLine}>
                      겹침: {overlapText(x)}
                    </span>
                  ))}
                  {r.reason && (
                    <>
                      <br />
                      사유: {r.reason}
                    </>
                  )}
                </div>
              </div>
            );
          })}
        </div>
      </div>
      {done.length > 0 && (
        <div className={styles.section}>
          <h3 className={styles.h3}>{kind.short} 처리한 요청(최근 30건)</h3>
          <div className={styles.tableWrap}>
            <table className={styles.table}>
              <thead>
                <tr>
                  <th>당번</th>
                  <th>요청</th>
                  <th>방법</th>
                  <th>결과</th>
                  <th>답변</th>
                </tr>
              </thead>
              <tbody>
                {done.map((r) => (
                  <tr key={r.id}>
                    <td>
                      {dayLabel(r.date)} {r.kind} ({r.slot})
                    </td>
                    <td>{r.from}</td>
                    <td>{howText(r)}</td>
                    <td>
                      {statusTag(r.status, r)}{' '}
                      <span className={styles.muted}>
                        {r.by} · {r.byAt}
                      </span>
                    </td>
                    <td>{shownAnswer(r)}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}
      {act && (
        <DecideDialog
          ctx={ctx}
          r={act.r}
          accept={act.accept}
          onDismiss={() => setAct(undefined)}
          onDone={(m) => {
            setAct(undefined);
            setMsg(m);
            ctx.refresh();
          }}
        />
      )}
    </div>
  );
}

/** 공휴일·쉬는 날로 정해진 날 안내('12월 25일(금)은 성탄절입니다.') */
function offNotesOf(ctx: ICtx, dates: string[]): string[] {
  const offDays = ctx.data.settings.duty && ctx.data.settings.duty.offDays;
  const out: string[] = [];
  for (const d of dates) {
    if (!d) continue;
    const o = offDayOf(d, offDays);
    if (o) out.push(`${dayLabel(d)}은(는) ${o.note}(쉬는 날)로 정해진 날입니다.`);
  }
  return out;
}

const AUTO_REJECT = '먼저 처리된 다른 요청 때문에 당번표가 바뀌어 이 요청은 처리할 수 없게 되었습니다. 필요하면 당번표를 확인하고 다시 요청해 주세요.';

/** 요청 창·처리 창을 열 때 엑셀의 최신 요청·당번표를 다시 읽는다(화면을 오래 열어 둔 사이 들어온 요청도 겹침 안내에 넣기) */
function useFreshRequests(ctx: ICtx): boolean {
  const [ready, setReady] = React.useState(false);
  React.useEffect(() => {
    let live = true;
    // 다 읽을 때까지 보내기·수락 단추를 잠근다(읽기가 쓰기 뒤에 끝나 화면이 되돌아가는 일 방지). 실패해도 지금 화면으로 진행
    const done = (): void => {
      if (!live) return;
      ctx.refresh();
      setReady(true);
    };
    ctx.store.load().then(done, done);
    return () => {
      live = false;
    };
  }, []);
  return ready;
}

/** 자동 허락으로 수락한 뒤: 예약 알림·겹친 요청 정리, 바뀐 선생님과 담당자께 채팅. 결과 문구를 돌려준다 */
async function notifyAutoDone(ctx: ICtx, done: IDutyRequest, receivers: IPerson[]): Promise<string> {
  const managerName = receivers.length ? receivers[0].name : undefined;
  const after = await afterAccept(ctx, done, AUTO_BY, managerName);
  const failed2 = after.failed.slice();
  const o = { accept: true, by: AUTO_BY, appName: ctx.appName, appLink: ctx.link };
  const informed = receivers.filter((m) => !sameName(m.name, ctx.myName, ctx.hom) && !sameName(m.name, done.to, ctx.hom));
  const sends: { name: string; email?: string; html: string }[] = [
    { name: done.to, email: done.toEmail, html: decisionHtml(done, { ...o, forTo: true }) },
    // 담당자께는 참고로(요청한 본인·바꿀 선생님이 담당자면 빼기)
    ...informed.map((m) => ({ name: m.name, email: m.email, html: autoInfoHtml(done, o) }))
  ];
  for (const t of sends) {
    try {
      await ctx.chat(t.name, t.email || undefined, t.html);
    } catch (e) {
      failed2.push(failName(t.name, e));
    }
  }
  return (
    `자동 허락으로 당번표에 반영했습니다(${howText(done)}). ${done.to} 선생님${informed.length ? '과 담당자' : ''}께 채팅으로 알렸습니다.` +
    after.text +
    (failed2.length ? ` (채팅을 못 보낸 분: ${failed2.join(', ')}. 직접 알려 주세요)` : '')
  );
}

/** 처리 중 표에 칸 정보가 없어 바뀌었는지 알 수 없는 칸(맞바꿀 날)이 있나: 이때 거절·취소는 칸을 되돌리지 않는다 */
function hasUnknown(r: IDutyRequest, days: IDutyDay[]): boolean {
  return requestCells(r, days).some((c) => c.state === 'unknown');
}

/** 멈춘 요청을 거절·취소한 결과 문구(되돌린 칸·직접 확인할 날짜) */
function closedText(plain: string, done: IDutyRequest): string {
  if (done.checkDates && done.checkDates.length)
    return `${plain} 바뀐 칸을 알 수 없어 당번표는 그대로 두었습니다. 당번표 ${done.checkDates.map(dayLabel).join('·')} 칸을 직접 확인해 주세요.`;
  return done.reverted ? `당번표를 원래대로 되돌리고 ${plain}` : plain;
}

/** 1분마다 다시 그리기('처리 중' 남은 분·멈춤 표시가 새로 고치지 않아도 바뀌게) */
function useMinuteTick(): number {
  const [t, setT] = React.useState(() => Date.now());
  React.useEffect(() => {
    const id = window.setInterval(() => setT(Date.now()), 60 * 1000);
    return () => window.clearInterval(id);
  }, []);
  return t;
}

/** 멈춘 요청의 당번표 상태 안내(칸별 판정) */
function progressText(state: ApplyState): string {
  return state === 'full' ? '당번표는 이미 요청대로 바뀌어 있습니다.' : state === 'partial' ? '당번표 일부만 바뀌었습니다.' : '당번표는 그대로입니다.';
}

/** 당번이 바뀐 날의 오늘 한눈에 아침 채팅(신청한 분)의 당번 줄도 맞춘다(저장·수락·되돌림 모두, R7C-1) */
function refreshToday(ctx: ICtx, dates: string[]): void {
  refreshDigests({ graph: ctx.graph, config: ctx.config, data: ctx.data, link: featureLink(ctx.appLink, 'today') }, { dates }).catch(() => undefined);
}

/** 요청이 바꾸는 날(맞바꾸기면 두 날) */
function requestDates(r: IDutyRequest): string[] {
  return r.swapDate && r.swapDate !== r.date ? [r.date, r.swapDate] : [r.date];
}

/**
 * 수락(담당자·자동 허락) 뒤 공통: 예약 알림 다시 걸기, 이번 수락으로 처리할 수 없게 된 겹치는 대기 요청 자동 거절·알림
 */
async function afterAccept(
  ctx: ICtx,
  done: IDutyRequest,
  byName: string,
  remindBy?: string
): Promise<{ text: string; failed: string[]; ok: boolean }> {
  let text = '';
  const failed: string[] = [];
  let ok = true;
  const kind = kindOf(done.kind);
  if (kind) {
    try {
      const re = await ctx.reschedule(kind, done.swapDate ? [done.date, done.swapDate] : [done.date], remindBy);
      if (re.n && re.level === 'ok') text += ` 예약 알림 ${re.n}건도 바뀐 당번대로 다시 걸었습니다.`;
      if (re.level !== 'ok') {
        text += byName === AUTO_BY && re.level === 'err' ? ' 예약 알림은 다시 걸지 못했습니다(담당자께 알려 주세요).' : ` ${re.text}`;
        ok = false;
      }
      if (re.missing.length) {
        text += ` ${re.missing.join(', ')} 선생님 계정을 찾지 못해 예약 알림을 걸지 못했습니다(직접 알려 주세요).`;
        ok = false;
      }
    } catch (e) {
      text +=
        byName === AUTO_BY
          ? ' 예약 알림은 다시 걸지 못했습니다(담당자께 알려 주세요).'
          : ` 예약 알림을 다시 걸지 못했습니다(${friendlyError(e)}). 옛 알림은 그대로입니다. 안내 보내기 탭에서 다시 예약해 주세요.`;
      ok = false;
    }
  }
  const cur = ctx.store.book || ctx.book;
  const stale = overlappingRequests(done, cur.requests).filter((x) => !requestStillValid(x, cur.days));
  let n = 0;
  const autoFailed: string[] = [];
  const days = requestDates(done);
  for (const x of stale) {
    try {
      const y = await ctx.store.reject(x, byName, now(), AUTO_REJECT);
      n++;
      if (y.reverted || y.checkDates) days.push(...requestDates(y).filter((d) => days.indexOf(d) < 0));
      try {
        await ctx.chat(y.from, y.fromEmail || undefined, decisionHtml(y, { accept: false, by: byName, answer: AUTO_REJECT, appName: ctx.appName, appLink: ctx.link }));
      } catch (e) {
        failed.push(failName(y.from, e));
      }
    } catch {
      // 이미 처리됐거나 연결 오류: 목록에 남아 있으니 담당자가 직접 거절
      autoFailed.push(x.from);
    }
  }
  refreshToday(ctx, days);
  if (n) text += ` 겹치던 요청 ${n}건은 당번표가 바뀌어 처리할 수 없어 자동 거절했습니다.`;
  if (autoFailed.length) {
    text += ` 자동 거절하지 못한 요청(${autoFailed.join(', ')} 선생님)은 담당자가 목록에서 직접 거절해야 합니다.`;
    ok = false;
  }
  return { text, failed, ok };
}

/** 지도별 자동 허락 켜기·끄기(담당자·관리자) */
function AutoAcceptToggle(p: { ctx: ICtx; kind: IDutyKind }): React.ReactElement {
  const { ctx, kind } = p;
  const on = autoAcceptOn(ctx.data.settings, kind.key);
  const [busy, setBusy] = React.useState(false);
  useLeaveGuard(busy);
  const [err, setErr] = React.useState<string | undefined>();
  const save = async (v: boolean): Promise<void> => {
    setBusy(true);
    setErr(undefined);
    try {
      const s = ctx.data.settings;
      const duty = { ...(s.duty || {}), autoAccept: { ...((s.duty && s.duty.autoAccept) || {}), [kind.key]: v } };
      ctx.onSettings(await saveSettingsAs(ctx.graph, ctx.data, { ...s, duty }, 'duty.autoAccept', ctx.myName));
      audit('duty', v ? '자동 허락 켬' : '자동 허락 끔');
    } catch (e) {
      setErr(friendlyError(e));
    } finally {
      setBusy(false);
    }
  };
  return (
    <div className={styles.section}>
      <Toggle
        label={`${kind.icon} ${kind.short} 당번 바꾸기 자동 허락`}
        checked={on}
        disabled={busy}
        onText="켜짐"
        offText="꺼짐"
        onChange={(_, v) => {
          save(!!v).catch(() => undefined);
        }}
      />
      <p className={styles.muted} style={{ margin: '2px 0 0' }}>
        {on
          ? '바꿀 선생님을 정한 요청은 담당자 확인 없이 바로 반영하고 채팅으로 알립니다. 담당자에게 맡긴 요청, 오늘 당번, 다른 요청과 겹치거나 같은 날 두 자리가 되는 요청, 켜기 전에 와 있던 요청은 여기서 처리합니다.'
          : '켜면 바꿀 선생님을 정한 요청이 담당자 확인 없이 바로 반영됩니다.'}
      </p>
      {err && <MessageBar messageBarType={MessageBarType.error}>{err}</MessageBar>}
    </div>
  );
}

function DecideDialog(p: { ctx: ICtx; r: IDutyRequest; accept: boolean; onDismiss: () => void; onDone: (m: { ok: boolean; text: string }) => void }): React.ReactElement {
  const { ctx, r, accept } = p;
  const tick = useMinuteTick();
  const stuck = r.status === '처리 중' && claimStale(r, tick);
  // 아직 멈추기 전의 '처리 중'(다른 분·자동 허락이 하고 있음): 기다려야 한다
  const working = r.status === '처리 중' && !stuck;
  // 수락 도중 멈춘 경우 칸별 판정: full = 모두 바뀜(수락은 기록·알림만), partial = 일부만(수락은 나머지 칸 쓰기), 거절은 바뀐 칸을 되돌린 뒤
  const state: ApplyState = stuck ? requestProgress(r, ctx.book.days, ctx.hom) : 'none';
  const changed = state !== 'none';
  // 칸 정보가 없어 맞바꿀 날 칸이 바뀌었는지 모름: 거절은 칸을 되돌리지 않고 직접 확인 안내
  const unsure = stuck && hasUnknown(r, ctx.book.days);
  const revert = changed && !unsure;
  // 담당자에게 맡긴 요청: 칸이 바뀌었으면 멈춘 처리가 고른 선생님으로만 마무리, 그대로면 다시 고를 수 있다
  const picked = claimInfo(r);
  const [to, setTo] = React.useState(r.to || (changed ? picked.to || '' : ''));
  const [answer, setAnswer] = React.useState('');
  const [notify, setNotify] = React.useState(true);
  const [busy, setBusy] = React.useState(false);
  const [err, setErr] = React.useState<string | undefined>();
  const needPick = accept && !r.to && !changed;
  const applied = state === 'full';
  const stillValid = changed || requestStillValid(r, ctx.book.days, ctx.hom);
  const doubles = accept && to ? doubleBooked(r, ctx.book.days, to) : [];
  // 담당자에게 맡긴 요청은 담당자가 고른 선생님 기준으로 본다
  const others = overlappingRequests({ ...r, to }, ctx.book.requests);
  const fresh = useFreshRequests(ctx);
  const [ask, askEl] = useConfirm();
  // 수락·거절 도중 창을 닫으면 처리가 멈춘다
  useLeaveGuard(busy);
  const pastDay = [r.date, r.swapDate].filter((d) => !!d && d < ctx.today);
  const offNotes = accept ? offNotesOf(ctx, [r.date, r.swapDate]) : [];
  const unknownTo = accept && !!to && !ctx.findTeacher(to);
  const go = async (): Promise<void> => {
    if (accept && !to) {
      setErr('대신 설 선생님을 골라 주세요.');
      return;
    }
    if (accept && sameName(to, r.from, ctx.hom) && sameName(r.from, to, ctx.hom)) {
      setErr('요청한 선생님과 같은 분입니다. 다른 선생님을 골라 주세요.');
      return;
    }
    if (
      accept &&
      pastDay.length > 0 &&
      !changed &&
      !(await ask(`${pastDay.map(dayLabel).join(', ')} 당번 변경을 수락할까요?\n• 이미 지난 날짜라 지난 당번 기록과 횟수가 바뀝니다.`, '그래도 수락'))
    )
      return;
    setBusy(true);
    setErr(undefined);
    try {
      let done: IDutyRequest;
      if (accept) {
        const t = needPick ? ctx.findTeacher(to) : undefined;
        // 칸이 바뀐 멈춘 요청(맡긴 요청)은 저장소가 표에 적힌 선생님으로 마무리한다
        done = await ctx.store.accept(r, ctx.myName, now(), answer.trim(), needPick ? { name: to, email: t ? t.email : '' } : undefined);
      } else {
        done = await ctx.store.reject(r, ctx.myName, now(), answer.trim());
      }
      audit('duty', accept ? '변경 수락' : '변경 거절');
      if (!accept && (done.reverted || done.checkDates)) refreshToday(ctx, requestDates(done));
      const after = accept ? await afterAccept(ctx, done, ctx.myName) : { text: '', failed: [], ok: true };
      const failed: string[] = after.failed.slice();
      if (notify) {
        const o = { accept, by: ctx.myName, answer: answer.trim(), appName: ctx.appName, appLink: ctx.link };
        const targets: { name: string; email?: string; html: string }[] = [{ name: done.from, email: done.fromEmail, html: decisionHtml(done, o) }];
        if (accept && done.to) targets.push({ name: done.to, email: done.toEmail, html: decisionHtml(done, { ...o, forTo: true }) });
        for (const t of targets) {
          try {
            await ctx.chat(t.name, t.email || undefined, t.html);
          } catch (e) {
            failed.push(failName(t.name, e));
          }
        }
      }
      p.onDone({
        ok: !failed.length && after.ok,
        text:
          (accept
            ? applied
              ? `수락을 마무리했습니다. 당번표는 이미 바뀌어 있었습니다(${dayLabel(done.date)} ${done.slot}: ${done.from} → ${done.to}).`
              : state === 'partial'
                ? `수락을 마무리했습니다. 당번표의 나머지 칸도 바꿨습니다(${dayLabel(done.date)} ${done.slot}: ${done.from} → ${done.to}).`
                : `수락했습니다. 당번표를 바꿨습니다(${dayLabel(done.date)} ${done.slot}: ${done.from} → ${done.to}).`
            : done.checkDates
              ? closedText('거절했습니다.', done)
              : done.reverted
                ? '당번표를 원래대로 되돌린 뒤 거절했습니다.'
                : '거절했습니다. 당번은 그대로입니다.') +
          after.text +
          (failed.length ? ` 채팅을 못 보낸 분: ${failed.join(', ')}(직접 알려 주세요)` : notify ? ' 결과를 채팅으로 알렸습니다.' : '')
      });
    } catch (e) {
      setErr(friendlyError(e));
      setBusy(false);
      // 그사이 바뀐 요청·당번표를 다시 읽어 목록을 맞춘다
      ctx.store.load().then(ctx.refresh, () => undefined);
    }
  };
  return (
    <Dialog
      hidden={false}
      onDismiss={() => !busy && p.onDismiss()}
      dialogContentProps={{
        type: DialogType.normal,
        title: accept ? '변경 요청 수락' : revert ? '변경 요청 되돌리고 거절' : '변경 요청 거절',
        subText: `${r.from} 선생님 · ${dayLabel(r.date)} ${r.kind} (${r.slot})`
      }}
      minWidth={420}
      modalProps={{ isBlocking: true }}
    >
      {askEl}
      {accept && (
        <>
          {needPick ? (
            <AppComboBox
              label="대신 설 선생님"
              allowFreeform
              autoComplete="on"
              options={nameOptions(ctx, r.from, kindOf(r.kind))}
              selectedKey={to || null}
              text={to}
              onChange={(_, o, __, v) => setTo(o ? String(o.key) : (v || '').trim())}
            />
          ) : null}
          {to && (
            <ul style={{ fontSize: 13 }}>
              <li>
                {dayLabel(r.date)} {r.slot}: {r.from} → <b>{to}</b>
              </li>
              {r.swapDate && (
                <li>
                  {dayLabel(r.swapDate)}: {to} → <b>{r.from}</b>
                </li>
              )}
            </ul>
          )}
        </>
      )}
      {working && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          {r.by === AUTO_BY ? '자동 허락' : `${r.by} 선생님`}이 이 요청을 처리하고 있습니다. 멈췄다면 {claimWaitText(r, tick)}
        </MessageBar>
      )}
      {stuck && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          처리가 멈췄습니다(누군가 수락하다 창을 닫은 것으로 보입니다). {progressText(state)}{' '}
          {unsure && !accept
            ? '맞바꿀 날 칸은 바뀌었는지 알 수 없어, 거절하면 당번표는 그대로 두고 거절만 합니다. 거절한 뒤 당번표를 직접 확인해 주세요.'
            : state === 'full'
            ? accept
              ? '눌러서 기록·알림을 마무리해 주세요.'
              : '거절하면 바뀐 칸을 원래대로 되돌린 뒤 거절합니다.'
            : state === 'partial'
              ? accept
                ? '[수락 마무리]를 누르면 나머지 칸을 마저 바꿉니다.'
                : '거절하면 바뀐 칸을 원래대로 되돌린 뒤 거절합니다.'
              : '이어서 처리해 주세요.'}
          {changed && picked.to && !r.to ? ` 대신 설 선생님: ${picked.to}` : ''}
        </MessageBar>
      )}
      {accept && !stillValid && !working && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline>
          그사이 당번표가 바뀌어 이 요청대로 바꿀 수 없습니다. 거절해 주세요.
        </MessageBar>
      )}
      {accept && stillValid && !changed && doubles.map((d) => (
        <MessageBar key={d} messageBarType={MessageBarType.warning} isMultiline>
          {d} 그래도 수락하면 그날 두 자리를 서게 됩니다.
        </MessageBar>
      ))}
      {accept && stillValid && others.length > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          같은 날짜가 겹치는 다른 요청이 {others.length}건 있습니다. 수락하면 처리할 수 없게 되는 요청은 자동 거절하고 알립니다.
        </MessageBar>
      )}
      {accept && stillValid && pastDay.length > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          이미 지난 날짜({pastDay.map(dayLabel).join(', ')})입니다. 수락하면 지난 기록과 횟수가 바뀝니다.
        </MessageBar>
      )}
      {accept && offNotes.length > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          {offNotes.join(' ')} 당번이 없는 날일 수 있습니다.
        </MessageBar>
      )}
      {unknownTo && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          {to} 선생님은 앱 선생님 명단에 없는 이름이라 채팅·예약 알림이 가지 않습니다. 직접 알려 주세요.
        </MessageBar>
      )}
      {!accept && !changed && <p style={{ fontSize: 13 }}>당번표는 그대로 두고, 요청한 선생님께 거절했다고 알립니다.</p>}
      <TextField label="답변(선택)" multiline rows={2} value={answer} disabled={busy} onChange={(_, v) => setAnswer(v || '')} />
      <Checkbox label="요청한 선생님(과 바뀌는 선생님)께 채팅으로 알리기" checked={notify} onChange={(_, c) => setNotify(!!c)} styles={{ root: { marginTop: 8 } }} />
      {err && <MessageBar messageBarType={MessageBarType.error}>{err}</MessageBar>}
      <DialogFooter>
        <PrimaryButton
          text={busy ? '처리 중...' : !fresh ? '확인 중...' : accept ? (changed ? '수락 마무리' : '수락') : revert ? '되돌리고 거절' : '거절'}
          disabled={busy || !fresh || working || (accept && !stillValid)}
          onClick={go}
        />
        <DefaultButton text="닫기" disabled={busy} title={busy ? '처리가 끝날 때까지 기다려 주세요' : undefined} onClick={p.onDismiss} />
      </DialogFooter>
    </Dialog>
  );
}

/** 선생님 명단을 못 읽었을 때 보내기·예약 단추 옆 안내(R2U-11) */
const TEACHER_ERR_HINT = "선생님 명단을 다시 읽은 뒤 누를 수 있습니다(위 '다시 시도').";

// ---------------------------------------------------------------- 당번 정하기


interface ISlotRow {
  name: string;
  desc: string;
  /** 저장된 자리 이름(새로 더한 자리는 없음) */
  orig?: string;
}
const slotRows = (slots: IDutySlot[]): ISlotRow[] => slots.map((s) => ({ name: s.name, desc: s.desc || '', orig: s.name }));
/** 적던 자리 표를 바뀐 자리 설정에 맞춘다: 내가 손댄 줄은 그대로, 나머지는 새 설정대로 */
function followSlotRows(rows: ISlotRow[], was: IDutySlot[], now: IDutySlot[]): ISlotRow[] {
  return mergeRows(
    rows,
    slotRows(was),
    slotRows(now),
    (r) => r.orig || r.name.trim(),
    (m, b, l) => ({ name: b && m.name === b.name ? l.name : m.name, desc: b && m.desc === b.desc ? l.desc : m.desc, orig: l.orig })
  );
}

/** 위쪽 자리 설정 표: 인원(자리 수)과 자리 이름·위치를 담당자가 정한다 */
function SlotEditor(p: { ctx: ICtx; kind: IDutyKind; onSaved: (renamed: ISlotRename[], slots: IDutySlot[]) => void }): React.ReactElement {
  const { ctx, kind } = p;
  const [ask, askEl] = useConfirm();
  const saved = ctx.slots(kind);
  const init = (): ISlotRow[] => slotRows(saved);
  const [rows, setRows] = React.useState(init);
  const [busy, setBusy] = React.useState(false);
  useLeaveGuard(busy, 'dutyPlan');
  const [msg, setMsg] = React.useState<{ level: 'ok' | 'warn' | 'err'; text: string } | undefined>();
  // 지도를 바꾸면 새로 채우고, 이 지도 자리 설정이 바뀌면(다른 분이 저장한 것이 함께 옴) 적던 자리만 남기고 따라간다
  useFollow({ key: kind.key, slots: saved }, (was, now) => setRows((x) => (was.key !== now.key ? init() : followSlotRows(x, was.slots, now.slots))));
  const dirty = JSON.stringify(rows.map((r) => [r.name.trim(), r.desc.trim()])) !== JSON.stringify(saved.map((s) => [s.name, s.desc || '']));
  const set = (i: number, patch: Partial<{ name: string; desc: string }>): void => setRows((x) => x.map((r, j) => (j === i ? { ...r, ...patch } : r)));
  const ds = useDragSort();
  const moveTo = (a: number, b: number): void => setRows((x) => reorder(x, a, b));
  const futureCount = (slot: string): number => ctx.book.days.filter((d) => d.date >= ctx.today && d.cells[sk(kind.key, slot)]).length;

  /** 이름 바꾸기가 중간에 멈춘 것(이어서 하기) 또는 엑셀은 바꿨는데 자리 설정 저장이 남은 것.
   *  지도마다 따로 둔다: 다른 지도로 옮겨 누르면 그 지도 자리가 바뀌고, 버리면 돌아와서 마저 끝낼 수 없다(R4D-2) */
  const [lefts, setLefts] = React.useState<{ [kind: string]: { steps: ISlotRename[]; slots: IDutySlot[]; n: number; pairs: ISlotRename[]; base: IDutySlot[] } | undefined }>({});
  const left = lefts[kind.key];
  useLeaveGuard((dirty || !!left) && 'dirty', 'dutyPlan');
  const setLeft = (x: typeof left): void => setLefts((l) => ({ ...l, [kind.key]: x }));
  // 앞 지도의 결과 글이 다른 지도 자리에 붙지 않게
  React.useEffect(() => setMsg(undefined), [kind.key]);

  /** 엑셀 자리 이름을 바꾼 뒤(steps) 자리 설정을 저장한다. 엑셀을 먼저 바꾸고 설정을 나중에 저장해, 엑셀이 멈추면 설정은 예전 그대로다(D-16) */
  const apply = async (steps: ISlotRename[], want: IDutySlot[], before: number, pairs: ISlotRename[], base: IDutySlot[]): Promise<void> => {
    let renamed = before;
    // 멈춘 사이 다른 분의 자리 설정이 들어왔으면 그 위에 내가 바꾼 자리만 얹는다(R5D-2)
    const next = mergeSlots(want, base, saved);
    try {
      renamed += await ctx.store.renameSlots(kind, steps);
    } catch (e) {
      if (e instanceof SlotRenameError) {
        setLeft({ steps: e.left, slots: next, n: renamed + e.done, pairs, base: saved });
        setMsg({
          level: 'warn',
          text: `${e.message} 자리 설정은 아직 바꾸지 않았습니다. 아래 '이름 바꾸기 이어서 하기'를 누르면 남은 칸을 마저 바꾸고 자리 설정도 저장합니다.`
        });
        ctx.refresh();
        return;
      }
      throw e;
    }
    // 엑셀은 다 바꿨다. 이제 자리 설정 저장(실패하면 '자리 설정 다시 저장'으로 이것만 다시)
    setLeft({ steps: [], slots: next, n: renamed, pairs, base: saved });
    const s = ctx.data.settings;
    const duty = {
      ...(s.duty || {}),
      slots: { ...((s.duty && s.duty.slots) || {}), [kind.key]: next }
    };
    let saved2: IAppSettings;
    try {
      saved2 = await saveSettingsAs(ctx.graph, ctx.data, { ...s, duty }, 'duty.slots', ctx.myName);
    } catch (e) {
      setMsg({ level: 'err', text: `엑셀 자리 이름은 바꿨지만 자리 설정을 저장하지 못했습니다(${friendlyError(e)}). 아래 '자리 설정 다시 저장'을 눌러 주세요.` });
      return;
    }
    // 저장한 자리를 '원래 자리'로: 다른 분 것과 합친 설정이 오면 화면이 그대로 따라간다
    setRows(slotRows(next));
    ctx.onSettings(saved2);
    setLeft(undefined);
    const now = slotsOf(saved2, kind);
    audit('duty', '자리 설정', now.length);
    setMsg({ level: 'ok', text: `${kind.name} 자리를 ${now.length}개로 저장했습니다.${renamed ? ` 엑셀의 자리 이름 ${renamed}칸도 바꿨습니다.` : ''}` });
    // 바뀐 자리 이름으로 당번표를 다시 그리고, 저장 안 한 칸은 새 이름으로 옮긴다
    if (pairs.length) ctx.refresh();
    p.onSaved(pairs, now);
  };

  const run = async (fn: () => Promise<void>): Promise<void> => {
    setBusy(true);
    setMsg(undefined);
    try {
      await fn();
    } catch (e) {
      setMsg({ level: 'err', text: friendlyError(e) });
    } finally {
      setBusy(false);
    }
  };

  const save = async (): Promise<void> => {
    const list = rows.map((r) => ({ ...r, name: r.name.trim(), desc: r.desc.trim() }));
    if (list.some((r) => !r.name)) return setMsg({ level: 'err', text: '자리 이름을 모두 적어 주세요.' });
    if (list.some((r, i) => list.findIndex((x) => x.name === r.name) !== i)) return setMsg({ level: 'err', text: '같은 자리 이름이 두 번 있습니다.' });
    if (list.some((r) => r.name.indexOf('/') >= 0)) return setMsg({ level: 'err', text: "자리 이름에는 '/'를 쓸 수 없습니다." });
    const pairs = list.filter((r) => r.orig && r.orig !== r.name).map((r) => ({ from: r.orig!, to: r.name }));
    // 새 이름이 엑셀에 남아 있는 다른 자리(지운 자리 기록 등)와 같으면 두 자리 기록이 합쳐진다
    const clash = renameClashes(ctx.book.days, kind, pairs);
    if (clash.length)
      return setMsg({
        level: 'err',
        text: `${clash.map((c) => `'${c.slot}'(${c.cells}칸)`).join(', ')}은(는) 엑셀 당번표에 이미 있는 자리 이름입니다(전에 지운 자리의 기록 등). 이 이름으로 바꾸면 두 자리 기록이 하나로 합쳐집니다. 다른 이름을 쓰거나, 먼저 계획 탭에서 그 자리 칸을 비워 주세요.`
      });
    const removed = saved.filter((s) => !list.some((r) => r.orig === s.name));
    const busyRemoved = removed.map((s) => ({ s, n: futureCount(s.name) })).filter((x) => x.n > 0);
    if (
      busyRemoved.length &&
      !(await ask(
        `${busyRemoved.map((x) => `'${x.s.name}'`).join(', ')} 자리를 지울까요?\n${busyRemoved
          .map((x) => `• '${x.s.name}' 자리에 앞으로 ${x.n}일 배정이 있습니다.`)
          .slice(0, 3)
          .join('\n')}\n• 자리 설정과 당번표 화면에서 빠집니다. 엑셀에 적힌 이 자리 당번 칸은 지우지 않으므로 예약 알림·안내에는 계속 들어갑니다.\n• 알림도 멈추려면 먼저 계획 탭에서 그 날들의 칸을 비워 주세요.`,
        '자리 지우기'
      ))
    )
      return;
    const next = list.map((r) => (r.desc ? { name: r.name, desc: r.desc } : { name: r.name }));
    await run(() => apply(pairs, next, 0, pairs, saved));
  };
  /** 멈춘 이름 바꾸기를 이어서(임시 이름 → 새 이름) 끝내고 자리 설정도 저장 */
  const resume = (): Promise<void> => (left ? run(() => apply(left.steps, left.slots, left.n, left.pairs, left.base)) : Promise.resolve());
  /**
   * 이번 고치기 그만두기(R2U-10): 이어서 하기가 계속 실패해도 화면에 갇히지 않게. 엑셀은 지금 상태로 두고
   * 자리 설정은 예전 그대로, 표는 저장된 자리로 되돌린다. 임시 이름 칸이 남았으면 엑셀에서 직접 고치도록 알린다
   */
  const giveUp = async (): Promise<void> => {
    if (!left) return;
    const temp = left.steps.filter((x) => x.from.indexOf('~바꾸는 중') === 0);
    const ok = await ask(
      `자리 이름 바꾸기를 여기서 그만둘까요?\n• 엑셀 당번표는 지금 상태로 두고, 자리 설정은 예전 그대로 둡니다.${
        temp.length ? `\n• 엑셀에 임시 이름 칸이 남습니다: ${temp.map((x) => `'${x.from}' → '${x.to}'`).join(', ')}. 엑셀에서 직접 고쳐 주세요.` : ''
      }${left.n ? `\n• 이미 바꾼 엑셀 칸 ${left.n}개는 새 이름 그대로입니다. 자리 이름을 다시 맞춰 저장해 주세요.` : ''}`,
      '그만두기',
      { cancelText: '닫기' }
    );
    if (!ok) return;
    setLeft(undefined);
    setRows(init());
    setMsg({
      level: 'warn',
      text: `자리 이름 바꾸기를 그만뒀습니다. 엑셀 당번표는 지금 상태 그대로이고 자리 설정은 예전 그대로입니다.${
        temp.length ? ` 엑셀에 남은 임시 이름 칸(${temp.map((x) => `'${x.from}' → '${x.to}'`).join(', ')})은 직접 고쳐 주세요.` : ''
      }${left.n ? ` 이미 새 이름으로 바뀐 엑셀 칸 ${left.n}개에 맞게 자리 이름을 다시 저장해 주세요.` : ''}`
    });
    ctx.refresh();
  };

  return (
    <div className={styles.section} style={{ marginTop: 0 }}>
      {askEl}
      <h3 className={styles.h3}>
        {kind.icon} {kind.name} 자리 <span className={styles.countPill}>하루 {rows.length}명</span>
      </h3>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        자리를 더하거나 빼서 인원을 바꾸고, 자리마다 어디를 맡는지 적어 주세요. 위치·할 일은 안내와 예약 알림에 함께 나갑니다. 순서는 줄 왼쪽 손잡이를 끌어서 바꿉니다.
      </p>
      <div className={styles.tableWrap}>
        <table className={styles.table} style={{ width: 'auto', minWidth: 520 }}>
          <thead>
            <tr>
              <th style={{ width: 70 }}>순서</th>
              <th>자리 이름</th>
              <th>위치·시간·할 일</th>
              <th />
            </tr>
          </thead>
          <tbody>
            {rows.map((r, i) => (
              <tr key={i} ref={ds.rowRef('slots', i)} className={ds.rowClass('slots', i)}>
                <td>
                  {ds.handle('slots', i, rows.length, r.name || `${i + 1}번째 자리`, moveTo)}
                </td>
                <td>
                  <input className={styles.dutyInput} style={{ width: 130 }} value={r.name} disabled={busy} placeholder="예: 정문, 감독 1" onChange={(e) => set(i, { name: e.target.value })} />
                  {r.orig && r.orig !== r.name.trim() && <div className={styles.muted}>원래 &lsquo;{r.orig}&rsquo;</div>}
                </td>
                <td>
                  <input
                    className={styles.dutyInput}
                    style={{ width: 300 }}
                    value={r.desc}
                    disabled={busy}
                    placeholder="예: 본관 1층 복도, 07:50~08:20"
                    onChange={(e) => set(i, { desc: e.target.value })}
                  />
                </td>
                <td>
                  <button type="button" className={styles.dutyBtn} disabled={busy} onClick={() => setRows((x) => x.filter((_, j) => j !== i))}>
                    빼기
                  </button>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <div className={styles.ccSummary}>
        <button type="button" className={styles.pillBtn} style={{ marginLeft: 0 }} disabled={busy} onClick={() => setRows((x) => x.concat({ name: `${kind.short === '정문지도' ? '자리' : kind.defaults[0].replace(/\s*\d+$/, '')} ${x.length + 1}`, desc: '' }))}>
          ＋ 자리 더하기
        </button>
        <PrimaryButton text={busy ? '저장 중...' : '자리 저장'} disabled={busy || !dirty || !!left} onClick={save} />
        <DefaultButton text="되돌리기" disabled={busy || !dirty || !!left} onClick={() => setRows(init())} />
        {dirty && !msg && <span className={styles.muted}>저장하지 않은 변경이 있습니다.</span>}
        {msg && msg.level === 'ok' && <span className={styles.okText}>{msg.text}</span>}
        {msg && msg.level === 'err' && !left && <span className={styles.badText}>{msg.text}</span>}
        {msg && msg.level === 'warn' && !left && <span className={styles.trWarnText}>{msg.text}</span>}
      </div>
      {left && (
        <MessageBar messageBarType={msg && msg.level === 'err' ? MessageBarType.error : MessageBarType.warning} isMultiline>
          <div>{msg ? msg.text : '자리 이름 바꾸기가 끝나지 않았습니다.'}</div>
          <PrimaryButton
            style={{ marginTop: 6 }}
            text={busy ? '처리 중...' : left.steps.length ? '이름 바꾸기 이어서 하기' : '자리 설정 다시 저장'}
            disabled={busy}
            onClick={resume}
          />
          <DefaultButton style={{ marginTop: 6, marginLeft: 8 }} text="그만두기" disabled={busy} onClick={giveUp} />
          {left.steps.some((x) => x.from.indexOf('~바꾸는 중') === 0) && (
            <details style={{ marginTop: 6 }}>
              <summary>그래도 안 될 때(엑셀에서 직접)</summary>
              엑셀 당번표의 &apos;자리&apos; 열에서 임시 이름을 바꿔 주세요:{' '}
              {left.steps
                .filter((x) => x.from.indexOf('~바꾸는 중') === 0)
                .map((x) => `'${x.from}' → '${x.to}'`)
                .join(', ')}
              . 그다음 위 &lsquo;이름 바꾸기 이어서 하기&rsquo;를 눌러 주세요(바꿀 칸이 없으면 자리 설정만 저장합니다).
            </details>
          )}
        </MessageBar>
      )}
    </div>
  );
}

/** 취소 사이에 흐름이 보냈거나 이미 없어져 건드리지 않은 알림 안내(다시 읽어 보냄이었던 것만 센다, R13C-1) */
const sentMeanwhile = (n: number): string => (n > 0 ? ` 그사이 자동 보내기가 보냈거나 이미 없어진 ${n}건은 건드리지 않았습니다.` : '');

/** 취소 결과(R13C-1). kept = 지우지 못한 수(아직 갈 수 있음), why = 그 까닭별 수(R15U-5). why가 없으면 모두 '그사이 바뀜' */
export interface ICancelTally {
  removed: number;
  sent: number;
  kept: number;
  why?: KeptCounts;
}

const whyOf = (r: Pick<ICancelTally, 'kept' | 'why'>): KeptCounts => r.why || { changed: r.kept };

/** 취소하지 못한 알림 안내(R13C-1). 까닭 낱말은 모든 예약 알림 화면과 같다(R15U-5: 그사이 바뀜·다른 화면이 바꾸는 중·확인하지 못함) */
const keptNote = (r: Pick<ICancelTally, 'kept' | 'why'>, then: string = '예약 현황을 다시 읽었으니 남은 것을 다시 취소해 주세요.'): string =>
  r.kept > 0 ? `${keptSentence(whyOf(r))} ${then}` : '';

/**
 * 당번 없는 날로 정하며 그날 예약 알림을 취소한 결과 글(R14U-7). 하나도 못 지웠으면 '0건도 취소했습니다'를 쓰지 않고
 * '이 날 예약 알림 n건은 …'으로 바로 말한다
 */
export function offDayCancelNote(r: ICancelTally): string {
  // 확인하지 못한 알림은 이미 지워졌을 수도 있어 '남아 있으면'(R16U-6: keptNote 기본 글·다른 화면과 같게)
  const then = '안내 보내기 탭의 예약 현황에서 남아 있으면 취소해 주세요.';
  if (r.removed) return ` 이 날 예약 알림 ${r.removed}건도 취소했습니다.${sentMeanwhile(r.sent)}${keptNote(r, then)}`;
  return (
    (r.sent ? ` 이 날 예약 알림 ${r.sent}건은 그사이 자동 보내기가 보냈거나 이미 없어져 건드리지 않았습니다.` : '') +
    (r.kept ? ` 이 날 예약 알림${keptSentence(whyOf(r))} ${then}` : '')
  );
}

/**
 * 당번 없는 날로 정한 날의 당번 선생님 알림 가운데 이미 간 것(R15U-10). 이미 간 알림은 취소할 수 없어 당번 선생님께 따로 알려야 한다.
 * 담당자 사본·3번 실패해 멈춘 줄·앱이 잡은 줄은 세지 않는다(실제로 당번 선생님께 간 알림만)
 */
export function offDayGone(all: IRemindItem[]): IRemindItem[] {
  return all.filter((x) => !x.cc && x.sent && !stuckItem(x) && !claimedItem(x));
}

/** 그 안내 글. names = 받는 분 이름(같은 분은 한 번) */
export function offDayGoneNote(names: string[]): string {
  const u = names.filter((v, i, a) => a.indexOf(v) === i);
  // 이름은 10명까지 + ' 외 n명'(R16U-6: R15U-11 규칙. 지도 여러 개가 겹치는 날에도 막대가 길어지지 않게)
  return u.length ? ` 이 날 당번 알림 ${names.length}건(${allNames(u, '명', 10)})은 이미 갔습니다. 당번이 없다고 따로 알려 주세요.` : '';
}

function PlanTab(ctx: ICtx): React.ReactElement {
  const { book, myKinds } = ctx;
  const [ask, askEl] = useConfirm();
  // 당번 화면을 떠났다 돌아오면 저장하지 않았던 칸을 다시 불러온다(그사이 엑셀에서 바뀐 칸은 버림)
  const draftKey = draftKeyOf(ctx);
  const [restored] = React.useState(() =>
    restorePlanDraft(
      draftStore(),
      draftKey,
      myKinds.map((k) => k.key),
      (d, k) => {
        const day = book.days.find((x) => x.date === d);
        return (day && day.cells[k]) || '';
      }
    )
  );
  const [kindKey, setKindKey] = React.useState(restored ? restored.kind : myKinds[0].key);
  const kind = myKinds.find((k) => k.key === kindKey) || myKinds[0];
  const slots = ctx.slots(kind);
  // '지도 당번 선생님' 탭에서 정한 명단(그룹 + 더한 분 − 뺀 분). 정하지 않았으면 앱 선생님 명단
  const src = ctx.data.settings.duty && ctx.data.settings.duty.pool && ctx.data.settings.duty.pool[kind.key];
  const [poolList, setPoolList] = React.useState<{ name: string; email: string }[] | undefined>();
  React.useEffect(() => {
    setPoolList(undefined);
    if (!src || (!src.groups.length && !(src.include || []).length)) return;
    let live = true;
    loadTeacherList(
      ctx.graph,
      dutyTeacherSource(src),
      ctx.data.me.userPrincipalName || ctx.data.me.mail || ''
    )
      .then((l) => live && setPoolList(dutyPool(l).map((t) => ({ name: t.name, email: t.email }))))
      .catch(() => undefined);
    return () => {
      live = false;
    };
  }, [kind.key, JSON.stringify(src || null)]);
  const keys = slots.map((s) => sk(kind.key, s.name));
  const [month, setMonth] = React.useState(restored ? restored.month : isoMonth());
  const [draft, setDraft] = React.useState<Draft>(restored ? restored.draft : {});
  const [busy, setBusy] = React.useState(false);
  const [msg, setMsg] = React.useState<BarMsg | undefined>(() =>
    restored
      ? {
          ok: false,
          warn: true,
          text: (
            (restored.n ? `저장하지 않았던 ${restored.n}칸을 다시 불러왔습니다. '저장'을 눌러야 엑셀에 들어갑니다. 필요 없으면 '되돌리기'로 버릴 수 있습니다.` : '') +
            (restored.dropped ? ` 그사이 엑셀에서 바뀐 ${restored.dropped}칸은 덮어쓰지 않게 불러오지 않았습니다.` : '')
          ).trim()
        }
      : undefined
  );
  const [showRotate, setShowRotate] = React.useState(false);
  const { from, to } = monthRange(month);
  const dayMap: { [d: string]: IDutyDay } = {};
  book.days.forEach((d) => (dayMap[d.date] = d));
  const dates = weekdays(from, to);
  book.days.forEach((d) => d.date >= from && d.date <= to && dates.indexOf(d.date) < 0 && dates.push(d.date));
  dates.sort();
  // 공휴일·당번 없는 날(빗금, 순번 채우기·엑셀에서 빠짐)
  const offDays = (ctx.data.settings.duty && ctx.data.settings.duty.offDays) || {};
  const calSet = ctx.data.settings.schoolCal;
  const neis = useNeisEvents(ctx.data.settings.neis, calSet, from, to, storedCalLoader((rel) => readJson<IStoredCal>(ctx.graph, ctx.data.settingsLoc, rel), calSet && calSet.file));
  const offOf = (d: string): ReturnType<typeof offDayOf> => offDayOf(d, offDays, neis.ev);
  const workDates = dates.filter((d) => !offOf(d));
  const known = nameOptions(ctx, undefined, kind).map((o) => String(o.key));
  const cur = (d: string, k: string): string => (dayMap[d] && dayMap[d].cells[k]) || '';
  const val = (d: string, k: string): string => (draft[d] && draft[d][k] !== undefined ? draft[d][k] : cur(d, k));
  const changes: Draft = {};
  for (const d of Object.keys(draft))
    for (const k of Object.keys(draft[d])) {
      const v = draft[d][k].trim();
      if (v !== cur(d, k)) {
        changes[d] = changes[d] || {};
        changes[d][k] = v;
      }
    }
  const nChanged = Object.keys(changes).reduce((n, d) => n + Object.keys(changes[d]).length, 0);
  // 같은 이름 선생님인데 기본 이름만 적은 칸도 누구인지 모르는 칸
  const unknown = (v: string): boolean => !!v.trim() && !isNoDuty(v) && (ambiguousName(v.trim(), ctx.hom) || !known.some((n) => sameName(v.trim(), n, ctx.hom)));
  const [showCounts, setShowCounts] = React.useState(true);
  /** 지금 표와 같은 칸은 '적어 둔 칸'으로 남기지 않는다: 그사이 다른 분이 바꾸면 옛 이름으로 되돌리는 칸이 된다(R2C-3).
   *  저장하는 동안은 표가 곧 바뀌므로 적은 대로 남긴다 */
  const fillDraft = (fill: Draft): void =>
    setDraft((x) => {
      const next = { ...x };
      for (const d of Object.keys(fill)) {
        next[d] = { ...(next[d] || {}), ...fill[d] };
        for (const k of Object.keys(fill[d])) if (!busy && fill[d][k] === cur(d, k)) delete next[d][k];
      }
      return next;
    });
  const set = (d: string, k: string, v: string): void => fillDraft({ [d]: { [k]: v } });

  const setOff = async (date: string, note: string | undefined): Promise<void> => {
    const s = ctx.data.settings;
    const next = { ...((s.duty && s.duty.offDays) || {}) };
    if (note === undefined) delete next[date];
    else next[date] = note;
    try {
      const saved = await saveSettingsAs(ctx.graph, ctx.data, { ...s, duty: { ...(s.duty || {}), offDays: next } }, 'duty.offDays', ctx.myName);
      ctx.onSettings(saved);
      audit('duty', note === undefined ? '당번 없는 날 되돌림' : note === WORK_DAY ? '쉬는 날 당번 서기' : '당번 없는 날', 1, date);
      const has = keys.filter((k) => !!val(date, k).trim()).length;
      // 당번 없는 날로 정하면 그날 당번의 걸어 둔 예약 알림(모든 지도)을 취소할지 묻는다(D-27: 쉬는 날에 알림이 가지 않게)
      let remindNote = '';
      /** 취소하지 못해 아직 갈 수 있는 알림 수(R13C-1) */
      let remindKept = 0;
      /** 취소를 끝까지 함(R14U-7: 글로 가리지 않음) */
      let remindDone = false;
      /** 취소하는 사이 자동 보내기가 보낸 알림 수(R15U-10) */
      let remindSentMeanwhile = 0;
      /** 이 날 당번 선생님께 이미 간 알림(R15U-10: 취소할 수 없어 따로 알려야 함) */
      let goneNote = '';
      if (note !== undefined && note !== WORK_DAY && date >= ctx.today) {
        let waiting: IRemindItem[] | undefined;
        const who = (x: IRemindItem): string => {
          const t = (ctx.teachers || []).find((y) => y.email.toLowerCase() === (x.to || '').toLowerCase());
          return t ? t.name : x.to;
        };
        if (ctx.offReady) await ctx.offReady();
        const dayItems = async (): Promise<IRemindItem[]> =>
          (await ctx.reminders.itemsOn(notifyWindow([date], ctx.today, 5, ctx.offDay))).filter((x) => x.date === date);
        try {
          const all = await dayItems();
          waiting = all.filter((x) => !x.sent);
          goneNote = offDayGoneNote(offDayGone(all).map(who));
        } catch (e) {
          remindNote = ` 이 날 걸린 예약 알림은 확인하지 못했습니다(${friendlyError(e)}). 안내 보내기 탭의 예약 현황에서 확인해 주세요.`;
        }
        if (
          waiting &&
          waiting.length &&
          (await ask(`${dayLabel(date)} 당번의 예약 알림 ${waiting.length}건(보내기 전)이 걸려 있습니다. 당번 없는 날이니 취소할까요?`, '예약 알림 취소하기', { cancelText: '그대로 두기' }))
        ) {
          let n = 0;
          try {
            // 읽은 판(If-Match)으로: 확인 창을 보는 사이 흐름이 보낸 알림은 지우지 않는다(보낸 기록이 사라지면 다시 걸림, R12C-10).
            // 412는 '흐름이 한 번 못 보내 실패 횟수만 올림(아직 안 감)'일 수도 있어 다시 읽어 가리고, 안 갔으면 새 판으로 다시 지운다(R13C-1)
            const r = await cancelEach(ctx.reminders, waiting, () => n++);
            remindNote = offDayCancelNote(r);
            remindKept = r.kept;
            // 확인 창을 보는 사이 자동 보내기가 보낸 알림도 이미 간 것(R15U-10: 초록 막대로 보이지 않게)
            remindSentMeanwhile = r.sent;
            remindDone = true;
            // 확인 창을 보는 사이 보낸 알림도 이름과 함께 '이미 갔습니다… 따로 알려 주세요'에 넣는다(R16F-7). 다시 못 읽으면 그 말만 붙임
            if (r.sent) {
              try {
                goneNote = offDayGoneNote(offDayGone(await dayItems()).map(who));
              } catch {
                goneNote += ' 그사이 간 알림이 있으면 그 당번 선생님께 당번이 없다고 따로 알려 주세요.';
              }
            }
          } catch (e) {
            remindNote = ` 예약 알림 ${waiting.length}건 중 ${n}건만 취소하고 멈췄습니다(${friendlyError(e)}). 안내 보내기 탭의 예약 현황에서 남은 것을 취소해 주세요.`;
            remindKept = waiting.length - n;
          }
          if (n) audit('duty', '예약 알림 취소', n, date);
        } else if (waiting && waiting.length) remindNote = ` 이 날 예약 알림 ${waiting.length}건은 그대로 두었습니다.`;
      }
      setMsg({
        // 이미 간 알림이 있으면(앞서 갔거나 취소하는 사이 감) 초록이 아닌 노란 막대(R15U-10)
        ok: !remindKept && !goneNote && !remindSentMeanwhile && (!remindNote || remindDone),
        warn: true,
        text:
          (note === WORK_DAY
            ? `${dayLabel(date)}은 쉬는 날이지만 당번 서는 날로 정했습니다.`
            : note === undefined
            ? `${dayLabel(date)}을 처음 상태로 되돌렸습니다.`
            : `${dayLabel(date)}을 당번 없는 날(${note})로 정했습니다.${has ? ` 이미 적힌 ${has}칸은 직접 비우고 저장해 주세요.` : ''}`) +
          remindNote +
          goneNote
      });
    } catch (e) {
      setMsg({ ok: false, text: `저장하지 못했습니다(${friendlyError(e)}).` });
    }
  };
  const switchTo = async (fn: () => void): Promise<void> => {
    if (nChanged && !(await ask(`저장하지 않은 ${nChanged}칸을 버리고 넘어갈까요?`, '버리기'))) return;
    setDraft({});
    fn();
  };

  const save = async (): Promise<void> => {
    const bad: string[] = [];
    for (const d of Object.keys(changes)) for (const k of Object.keys(changes[d])) if (unknown(changes[d][k]) && bad.indexOf(changes[d][k]) < 0) bad.push(changes[d][k]);
    if (bad.length && !(await ask(`당번표를 저장할까요?\n• 선생님 명단에 없는 이름이 있습니다: ${bad.join(', ')}`, '그래도 저장'))) return;
    setBusy(true);
    setMsg(undefined);
    try {
      // 고치기 시작할 때 본 값(화면의 당번표). 저장 직전에 엑셀을 다시 읽어 그사이 다른 분이 같은 칸을 고쳤는지 본다
      const base: Draft = {};
      for (const d of Object.keys(changes)) for (const k of Object.keys(changes[d])) (base[d] = base[d] || {})[k] = cur(d, k);
      let saved: { n: number; warnings: string[] };
      try {
        saved = await ctx.store.setCells(changes, base);
      } catch (e) {
        if (!(e instanceof DutyConflictError)) throw e;
        // 최신 표를 보이고, 바뀐 칸을 알려 드린 뒤 덮어쓸지 묻는다(묻지 않고 덮어쓰지 않음)
        ctx.refresh();
        const lines = e.conflicts
          .slice(0, 6)
          .map((c) => `• ${cellLabel(c.date, c.key)}: 처음 ${c.old || '빈칸'} → 지금 ${c.now || '빈칸'} (내가 적은 값 ${c.mine || '빈칸'})`);
        const more = e.conflicts.length > 6 ? `\n• 그 밖에 ${e.conflicts.length - 6}칸` : '';
        const ok = await ask(
          `고치는 동안 다른 분이 당번표의 같은 칸을 바꿨습니다. 아직 아무것도 저장하지 않았습니다.\n${lines.join('\n')}${more}\n내가 적은 값으로 덮어쓸까요?`,
          '내 값으로 덮어쓰기'
        );
        if (!ok) {
          setMsg({ ok: false, warn: true, text: `다른 분이 바꾼 칸이 있어 저장하지 않았습니다(${e.conflicts.length}칸). 표를 최신으로 바꿨으니 확인한 뒤 다시 저장해 주세요. 적어 둔 값은 남아 있습니다.` });
          return;
        }
        const again: Draft = {};
        for (const d of Object.keys(base)) again[d] = { ...base[d] };
        for (const c of e.conflicts) (again[c.date] = again[c.date] || {})[c.key] = c.now;
        saved = await ctx.store.setCells(changes, again);
      }
      const n = saved.n;
      audit('duty', '당번 저장', n);
      // 예약 알림이 걸린 날이면 바뀐 당번대로 다시 건다
      let re = 0;
      let reMissing: string[] = [];
      let reNote = '';
      try {
        const x = await ctx.reschedule(
          kind,
          Object.keys(changes).filter((d) => d >= ctx.today)
        );
        re = x.level === 'ok' ? x.n : 0;
        reMissing = x.missing;
        reNote = x.text;
      } catch (e) {
        // 저장은 끝났다. 걸린 알림을 읽지 못해 아무것도 바꾸지 않았음을 알린다
        reNote = `예약 알림은 다시 걸지 못했습니다(${friendlyError(e)}). 옛 알림은 그대로이니 안내 보내기 탭에서 다시 예약해 주세요.`;
      }
      refreshToday(ctx, Object.keys(changes));
      // 저장하는 동안 이어서 적은 칸은 남긴다
      setDraft((x) => draftAfterSave(x, draft));
      // 저장은 됐다: 주의할 것이 있어도 빨간 오류가 아니라 주의로 보인다(R1U-1)
      setMsg({
        ok: !saved.warnings.length && !reNote && !reMissing.length,
        warn: true,
        text:
          `${n}칸을 당번표 엑셀에 저장했습니다.${re ? ` 예약 알림 ${re}건도 바뀐 당번대로 다시 걸었습니다.` : ''}` +
          (reMissing.length ? ` ${reMissing.join(', ')} 선생님 계정을 찾지 못해 예약 알림을 걸지 못했습니다.` : '') +
          (reNote ? ` ${reNote}` : '') +
          (saved.warnings.length ? ` ${saved.warnings.join(' ')}` : '')
      });
      ctx.refresh();
    } catch (e) {
      setMsg({ ok: false, text: friendlyError(e) });
    } finally {
      setBusy(false);
    }
  };
  // 저장하지 않은 칸이 있으면 창을 닫거나 새로 고칠 때 한 번 묻는다(D-26)
  // 적던 칸은 앱 안에서 옮겨도 남아 있다(아래 keepPlanDraft)
  useCloseGuard(nChanged > 0);
  useLeaveGuard(busy, 'dutyPlan');
  const [stay, stayEl] = useStay();
  // 달을 옮겨도 위 자리 설정에 적던 것은 남는다: 저장하는 중일 때만 막는다
  const changeMonth = (m: string): void => {
    const go = (): Promise<void> => switchTo(() => setMonth(m));
    if (stayWhy() === 'busy') stay(go);
    else go().catch(() => undefined);
  };
  // 앱 안에서 다른 기능·처음 화면으로 나가도 저장하지 않은 칸이 사라지지 않게 창 안에 적어 둔다(돌아오면 다시 불러옴)
  const changesKey = JSON.stringify(changes);
  React.useEffect(() => keepPlanDraft(draftStore(), draftKey, kind.key, month, changes, cur), [changesKey, kind.key, month, draftKey]);

  return (
    <div>
      {askEl}
      {stayEl}
      <datalist id="duty-names">
        <option value={NO_DUTY} />
        {known.map((n) => (
          <option key={n} value={n} />
        ))}
      </datalist>
      {myKinds.length > 1 && (
        <div className={styles.filterRow}>
          <Segment items={myKinds.map((k) => ({ key: k.key, text: `${k.icon} ${k.name}` }))} value={kindKey} onChange={(v) => stay(() => switchTo(() => setKindKey(v)))} />
        </div>
      )}
      <SlotEditor ctx={ctx} kind={kind} onSaved={(renamed, list) => setDraft((x) => draftAfterSlots(x, kind.key, renamed, list))} />
      <div className={styles.filterRow}>
        <MonthNav month={month} onChange={changeMonth} />
      </div>
      {msg && (
        <MessageBar messageBarType={barType(msg)} onDismiss={() => setMsg(undefined)} isMultiline>
          {msg.text}
        </MessageBar>
      )}
      <div className={styles.ccSummary}>
        <PrimaryButton text={busy ? '저장 중...' : nChanged ? `저장 (${nChanged}칸)` : '저장'} disabled={busy || !nChanged} onClick={save} />
        <DefaultButton
          text="되돌리기"
          disabled={busy || !nChanged}
          onClick={async () => {
            // 저장하지 않은 칸은 창을 떠나도 남아 있어 잃기 쉽다: 버리기 전에 묻는다(R3U-14)
            if (!(await ask(`저장하지 않은 ${nChanged}칸을 버릴까요? 엑셀에는 들어가지 않은 칸입니다.`, '버리기', { cancelText: '그대로 두기' }))) return;
            setDraft({});
            setMsg(undefined);
          }}
        />
        <DefaultButton text={showRotate ? '순번 채우기 닫기' : '🔁 순번대로 채우기'} disabled={!slots.length} onClick={() => setShowRotate(!showRotate)} />
        <KindTeachersButton
          key={kind.key}
          kind={kind}
          pool={poolList || dutyPool(ctx.teachers || []).map((t) => ({ name: t.name, email: t.email }))}
          // 그룹 없이 더한 분만 정해 둔 지도는 지금 시트에 있는 분도 보인다(예전에는 모두 들어갔으므로, 저장할 때 말없이 한꺼번에 빠지지 않게, R6C-2)
          poolOnly={!!poolList && !!src && src.groups.length > 0}
          // 실행기의 명단 맞추기가 켜져 있으면 관리에서 정한 명단으로 돌아간다(R7A-1)
          fixed={!!src && (src.groups.length > 0 || !!(src.include || []).length)}
          admin={ctx.admin}
          current={book.kindTeachers[kind.key]}
          onSave={async (list, before) => {
            // 창을 열어 둔 사이 다른 분이 고친 시트를 되돌리지 않게, 다시 읽어 내가 더하고 뺀 분만 얹는다(R5D-2)
            // 다른 지도 파일을 못 읽는 동안에도 이 지도는 저장된다(R6C-3)
            const fresh = await ctx.store.loadFor([kind]);
            const cur = (fresh && fresh.kindTeachers[kind.key]) || [];
            const next = cur.length
              ? mergeNames(
                  list.map((t) => t.name),
                  before,
                  cur.map((t) => t.name)
                ).map((n) => list.concat(cur).filter((t) => t.name === n)[0])
              : list;
            await ctx.store.writeKindTeachers(kind, next);
            audit('duty', `${kind.short} 선생님 명단`, next.length);
            ctx.refresh();
            return next;
          }}
        />
      </div>
      <div className={styles.muted}>한 자리만 쉬는 날은 그 칸에 &lsquo;없음&rsquo;을 적어 주세요(알림·횟수·순번 채우기에서 빠집니다). 하루 전체가 쉬면 비고의 &lsquo;없음&rsquo;을 눌러 주세요.</div>
      {neis.msg && <div className={styles.muted}>{neis.msg}</div>}
      <PlanExcelTools
        kind={kind}
        slots={slots}
        month={month}
        dates={workDates}
        val={val}
        cur={cur}
        unknown={unknown}
        known={known}
        busy={busy}
        ask={ask}
        onFill={fillDraft}
        onMsg={setMsg}
        showCounts={showCounts}
        onToggleCounts={() => setShowCounts(!showCounts)}
        afterUpload={
          <DefaultButton
            text="📥 이 달 표 엑셀로 받기"
            disabled={busy || nChanged > 0}
            title={nChanged > 0 ? '저장한 뒤 받을 수 있습니다' : '저장된 이 달 당번표를 지금 보이는 표 모양 그대로 엑셀로 받습니다'}
            onClick={async () => {
              const [y, m] = month.split('-');
              const title = `${y}년 ${Number(m)}월 ${kind.name} 당번표`;
              // 당번 정하기 표처럼 이 달 평일을 모두(빈 날도)
              const days = weekdays(from, to).map((date) => book.days.find((d) => d.date === date) || { date, cells: {}, rows: {}, note: '' });
              saveBlob(new Blob([await buildMonthSheet(title, [{ kind, slots }], days)], { type: XLSX_TYPE }), `${title}.xlsx`);
              audit('duty', '당번 정하기 표 엑셀 받기');
            }}
          />
        }
      />
      {showRotate && (
        <RotatePanel
          key={kind.key}
          ctx={ctx}
          kind={kind}
          slots={slots}
          from={from}
          to={to}
          value={val}
          skip={(d) => !!offOf(d)}
          onApply={(fill) => {
            fillDraft(fill);
            setShowRotate(false);
          }}
        />
      )}
      {!slots.length ? (
        <p className={styles.muted}>위 표에서 자리를 하나 이상 더해 주세요.</p>
      ) : (
        <div className={styles.planSplit}>
          <div className={styles.tableWrap}>
          <table className={`${styles.table} ${styles.dutyTable}`} style={{ width: 'auto', minWidth: 420 }}>
            <thead>
              <tr>
                <th>날짜</th>
                {slots.map((s) => (
                  <th key={s.name} style={{ borderTop: `3px solid ${kind.color}` }} title={s.desc}>
                    {s.name}
                    {s.desc && <div className={styles.dutySlotDesc}>{s.desc}</div>}
                  </th>
                ))}
                <th>비고</th>
              </tr>
            </thead>
            <tbody>
              {dates.map((d) => (
                <tr key={d} className={`${d === ctx.today ? styles.dutyToday : ''} ${dowOf(d) === '월' ? styles.dutyMon : ''} ${offOf(d) ? styles.dutyOffRow : ''}`}>
                  <td style={{ whiteSpace: 'nowrap' }}>{dayLabel(d)}</td>
                  {keys.map((k, i) => {
                    const v = val(d, k);
                    const dirty = v.trim() !== cur(d, k);
                    const off = !!offOf(d);
                    return (
                      <td key={k}>
                        <input
                          className={`${styles.dutyInput} ${dirty ? styles.dutyDirty : ''} ${unknown(v) ? styles.dutyUnknown : ''} ${isNoDuty(v) ? styles.dutyNone : ''}`}
                          list="duty-names"
                          value={v}
                          disabled={off && !v}
                          placeholder={off ? '없음' : ''}
                          onChange={(e) => set(d, k, e.target.value)}
                          aria-label={`${dayLabel(d)} ${slots[i].name}`}
                        />
                      </td>
                    );
                  })}
                  <td>
                    <OffDayCell
                      date={d}
                      off={offOf(d)}
                      event={neis.ev[d]}
                      forcedWork={offDays[d] === WORK_DAY}
                      note={dayMap[d] ? dayMap[d].note : ''}
                      busy={busy}
                      onSet={setOff}
                    />
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
          </div>
          {showCounts && (
            <CountPanel kind={kind} slots={slots} month={month} allDates={book.days.map((d) => d.date).concat(Object.keys(draft))} val={val} known={known} dirty={nChanged > 0} />
          )}
        </div>
      )}
    </div>
  );
}

function RotatePanel(p: {
  ctx: ICtx;
  kind: IDutyKind;
  slots: IDutySlot[];
  from: string;
  to: string;
  value: (d: string, k: string) => string;
  /** 공휴일·당번 없는 날(건너뜀) */
  skip: (d: string) => boolean;
  onApply: (fill: Draft) => void;
}): React.ReactElement {
  const { ctx, kind, slots } = p;
  const keys = slots.map((s) => sk(kind.key, s.name));
  // 지금까지 이 지도에 선 순서대로 이름을 미리 채운다
  const used: string[] = [];
  ctx.book.days.forEach((d) => entriesOf(d, kind, slots).forEach((e) => used.indexOf(e.name) < 0 && used.push(e.name)));
  const [names, setNames] = React.useState(used.join(', '));
  const [days, setDays] = React.useState<number[]>([1, 2, 3, 4, 5]);
  const [onlyEmpty, setOnlyEmpty] = React.useState(true);
  const [cont, setCont] = React.useState(true);
  const last = lastBefore(ctx.book.days, kind, slots, p.from);
  const list = splitNames(names);
  const apply = (): void => {
    const dates = weekdays(p.from, p.to, days).filter((d) => !p.skip(d));
    const current: Draft = {};
    dates.forEach((d) => {
      current[d] = {};
      keys.forEach((k) => {
        const v = p.value(d, k);
        if (v) current[d][k] = v;
      });
    });
    p.onApply(rotate(dates, keys, list, current, onlyEmpty, cont ? last : undefined));
  };
  return (
    <div className={styles.section}>
      <h3 className={styles.h3}>
        {kind.icon} {kind.name} 순번대로 채우기
      </h3>
      <p className={styles.muted}>
        하루에 {slots.length}명({slots.map((s) => s.name).join(', ')})씩, 적은 순서대로 돌아가며 이 달의 고른 요일을 채웁니다. 채운 뒤 표에서 고치고 <b>저장</b>을 눌러 주세요.
      </p>
      <TextField label={`순서(이름을 쉼표나 줄바꿈으로) · ${list.length}명`} multiline rows={3} value={names} onChange={(_, v) => setNames(v || '')} />
      <div className={styles.ccSummary}>
        <button type="button" className={styles.pillBtn} style={{ marginLeft: 0 }} onClick={() => setNames(nameOptions(ctx, undefined, kind).map((o) => o.text).join(', '))}>
          이 지도 선생님 전체(가나다순)
        </button>
        {['월', '화', '수', '목', '금'].map((t, i) => (
          <Checkbox key={t} label={t} checked={days.indexOf(i + 1) >= 0} onChange={(_, c) => setDays((x) => (c ? x.concat(i + 1).sort() : x.filter((y) => y !== i + 1)))} />
        ))}
      </div>
      <Checkbox label="빈 칸만 채우기(이미 적힌 칸은 그대로)" checked={onlyEmpty} onChange={(_, c) => setOnlyEmpty(!!c)} />
      <Checkbox
        label={last ? `지난번에 이어서(지난번 마지막: ${last} 선생님 다음부터)` : '지난번에 이어서(이전 당번 없음 → 처음부터)'}
        checked={cont}
        onChange={(_, c) => setCont(!!c)}
        styles={{ root: { marginTop: 6 } }}
      />
      <div className={styles.ccSummary}>
        <PrimaryButton text="이 달에 채우기" disabled={!list.length || !days.length} onClick={apply} />
      </div>
    </div>
  );
}

// ---------------------------------------------------------------- 안내 보내기·예약 알림

/**
 * 당번 예약 알림 여러 줄 취소(R13C-1). 줄마다 읽은 판으로 지우고, 412면 다시 읽어 보냈으면 sent, 아직 안 갔으면 새 판으로 다시 지운다.
 * 지우지 못한 줄은 kept(화면이 '취소 못 함'으로 알림), 그 까닭별 수는 why(R15U-5). onRemoved는 하나 지울 때마다(도중에 멈춰도 몇 건까지 됐는지 알게)
 */
async function cancelEach(store: Pick<DutyReminders, 'cancel'>, list: IRemindItem[], onRemoved: () => void = () => undefined): Promise<ICancelTally> {
  const out: ICancelTally = { removed: 0, sent: 0, kept: 0, why: {} };
  for (const x of list) {
    // 읽을 때의 내용(x)도 넘겨, 그사이 다른 화면이 새로 고친 알림은 지우지 않는다(R14C-2)
    const r = await store.cancel(x.id, x.etag, x);
    if (isKept(r)) {
      out.kept++;
      out.why![r] = (out.why![r] || 0) + 1;
    } else out[r]++;
    if (r === 'removed') onRemoved();
  }
  return out;
}

/** 지도 당번 예약 취소 확인 창에 덧붙이는 말(R11F-7·R11C-10): 취소해도 당번표를 다시 저장하거나 예약하면 다시 걸린다 */
const RECANCEL_NOTE = "당번표를 다시 저장하거나 '예약하기'를 누르면 다시 걸립니다. 계속 빼려면 '받는 선생님'에서 그 선생님 체크를 끄고 예약해 주세요.";


function NoticeTab(ctx: ICtx): React.ReactElement {
  const { book, myKinds, data, graph } = ctx;
  const [ask, askEl] = useConfirm();
  // 보내거나 예약하는 중에 지도를 바꾸면 결과가 다른 지도에 붙는다
  const [stay, stayEl] = useStay(['dutyPlan']);
  const [kindKey, setKindKey] = React.useState(myKinds[0].key);
  const kind = myKinds.find((k) => k.key === kindKey) || myKinds[0];
  const slots = ctx.slots(kind);
  const wk = nextWeek(ctx.today);
  const [from, setFrom] = React.useState(wk.from);
  const [to, setTo] = React.useState(wk.to);
  const saved = (data.settings.duty && data.settings.duty.notices && data.settings.duty.notices[kind.key]) || '';
  const [text, setText] = React.useState<string | undefined>();
  const notice = text !== undefined ? text : saved;
  // 예약 알림 안내 문구(비우면 위 안내 문구)
  const rSaved = (data.settings.duty && data.settings.duty.remindNotices && data.settings.duty.remindNotices[kind.key]) || '';
  const [rText, setRText] = React.useState<string | undefined>();
  const rNotice = rText !== undefined ? rText : rSaved;
  const remindNotice = rNotice.trim() ? rNotice : notice;
  const [rMsg, setRMsg] = React.useState<string | undefined>();
  const saveRText = async (): Promise<void> => {
    const d = data.settings.duty || {};
    const duty = { ...d, remindNotices: { ...(d.remindNotices || {}), [kind.key]: rNotice } };
    try {
      ctx.onSettings(await saveSettingsAs(graph, data, { ...data.settings, duty }, 'duty.remindNotices', ctx.myName));
      // 저장하는 동안 이어서 적은 글은 남긴다(R4B-3)
      setRText((x) => (x === rNotice ? undefined : x));
      setRMsg(REMIND_NOTICE_SAVED);
    } catch (e) {
      setRMsg(`저장하지 못했습니다: ${friendlyError(e)}`);
    }
  };
  const remindSaved = (data.settings.duty && data.settings.duty.remind && data.settings.duty.remind[kind.key]) || { days: [1], cc: true };
  const [befores, setBefores] = React.useState<number[]>(remindSaved.days);
  const [cc, setCc] = React.useState<boolean>(remindSaved.cc);
  const [off, setOff] = React.useState<string[]>([]);
  const [busy, setBusy] = React.useState(false);
  /** 이미 보내거나 예약에 쓴 안내 문구(저장하지 않았어도 떠날 때 묻지 않음) */
  const [used, setUsed] = React.useState<string[]>([]);
  const typed = (v: string, was: string): boolean => v !== was && used.indexOf(v) < 0;
  useLeaveGuard(busy ? 'busy' : (typed(notice, saved) || typed(rNotice, rSaved)) && 'dirty');
  /** '예약하기'를 누른 뒤 확인 창 전에 걸린 알림을 읽는 중(아직 예약하지 않음, R3U-16) */
  const [checking, setChecking] = React.useState(false);
  const [result, setResult] = React.useState<BarMsg | undefined>();
  const [saveMsg, setSaveMsg] = React.useState<string | undefined>();
  const [items, setItems] = React.useState<IRemindItem[] | string | undefined>();
  React.useEffect(() => {
    setText(undefined);
    setRText(undefined);
    setRMsg(undefined);
    setOff([]);
    setBefores(remindSaved.days);
    setCc(remindSaved.cc);
  }, [kind.key]);

  const rangeDays = book.days.filter((d) => d.date >= from && d.date <= to);
  // 기간 안 이 지도 당번 선생님별 날짜
  const people: { name: string; duties: { date: string; slot: string; desc: string }[] }[] = [];
  for (const d of rangeDays)
    for (const e of entriesOf(d, kind, slots)) {
      let p = people.find((x) => x.name === e.name || sameName(e.name, x.name, ctx.hom));
      if (!p) people.push((p = { name: e.name, duties: [] }));
      p.duties.push({ date: d.date, slot: e.slot, desc: descOf(slots, e.slot) });
    }
  const chosen = people.filter((p) => off.indexOf(p.name) < 0);
  const managers = dutyManagers(data.settings, kind.key);
  const ccPeople: { name: string; email: string }[] = (managers.length ? managers : [{ name: ctx.myName, email: data.me.mail || data.me.userPrincipalName }])
    .map((m) => {
      const t = ctx.findTeacher(m.name, m.email);
      return { name: m.name, email: (m.email || (t ? t.email : '')).toLowerCase() };
    })
    .filter((m) => !!m.email);
  const html = (p: { name: string; duties: { date: string; slot: string; desc: string }[] }): string =>
    noticeHtml({ kind, name: p.name, duties: p.duties, notice, by: ctx.myName, appName: ctx.appName, appLink: ctx.link });

  /** 예약 확인·보낸 기록을 다시 읽게(예약·취소 뒤). 처음 열 때는 기록이 스스로 읽으므로 세지 않음 */
  const [logVer, setLogVer] = React.useState(0);
  const loadedOnce = React.useRef(false);
  const itemsNo = React.useRef(0);
  const loadItems = React.useCallback(() => {
    // 지도·기간을 바로 바꾸면 늦게 온 앞 목록은 버린다(다른 지도의 예약을 보고 취소하지 않게)
    const no = ++itemsNo.current;
    setItems(undefined);
    if (loadedOnce.current) setLogVer((v) => v + 1);
    loadedOnce.current = true;
    const dates = weekdays(from, to);
    (ctx.offReady ? ctx.offReady() : Promise.resolve())
      .then(() => ctx.reminders.itemsOn(notifyWindow(dates, ctx.today, 5, ctx.offDay)))
      .then((list) => no === itemsNo.current && setItems(list.filter((x) => x.kind === kind.key && x.date >= from && x.date <= to)))
      .catch((e) => no === itemsNo.current && setItems(friendlyError(e)));
  }, [from, to, kind.key]);
  React.useEffect(loadItems, [loadItems]);

  const saveText = async (): Promise<void> => {
    const duty = { ...(data.settings.duty || {}), notices: { ...((data.settings.duty && data.settings.duty.notices) || {}), [kind.key]: notice } };
    try {
      const next = await saveSettingsAs(graph, data, { ...data.settings, duty }, 'duty.notices', ctx.myName);
      ctx.onSettings(next);
      // 저장하는 동안 이어서 적은 글은 남긴다(R4B-3)
      setText((x) => (x === notice ? undefined : x));
      setSaveMsg('안내 문구를 저장했습니다. 이 지도 담당자가 함께 씁니다.');
    } catch (e) {
      setSaveMsg(`저장하지 못했습니다: ${friendlyError(e)}`);
    }
  };

  /** 같은 안내를 앞서 보낸 결과(받는 분 이메일|글): ok = 받음(같은 이름 선생님 가운데 일부만 간 때), cut = 응답이 끊겨 이미 받았을 수 있음(R3G-1) */
  const before = React.useRef<{ [k: string]: 'ok' | 'cut' }>({});
  const mark = (k: string, v: 'ok' | 'cut'): void => {
    before.current[k] = v;
  };
  const sendNow = async (): Promise<void> => {
    if (!chosen.length) return;
    if (ctx.teacherErr) return setResult({ ok: false, text: `선생님 명단을 읽지 못해 보낼 수 없습니다(${ctx.teacherErr}). 위 '다시 시도'를 눌러 주세요.` });
    // 같은 이름 선생님인데 기본 이름만 적힌 칸: 같은 이름 선생님 모두에게 보낸다(메시지 끝에 사람 수에 맞춘 한 줄)
    const none: ISharedTo = { emails: [], names: [], missing: [] };
    const both = (p: { name: string }): ISharedTo => (ctx.findTeacher(p.name) ? none : ctx.sharedMails(p.name));
    const nBoth = chosen.filter((p) => both(p).emails.length > 0).length;
    const nLost = chosen.reduce((a, p) => a + both(p).missing.length, 0);
    /** 이 선생님 칸으로 갈 채팅(계정 이메일과 글). 이메일이 없으면 이름으로 찾아 보낸다 */
    const goes = (p: typeof chosen[0]): { mail?: string; html: string; key: string }[] => {
      const sh = both(p);
      if (!sh.emails.length) return [{ html: html(p), key: `${p.name}|${html(p)}` }];
      const text = withSentNote(html(p), sh.emails.length, sh.missing.length);
      return sh.emails.map((mail) => ({ mail, html: text, key: `${mail}|${text}` }));
    };
    const cut = chosen.filter((p) => goes(p).some((x) => before.current[x.key] === 'cut')).map((p) => p.name);
    if (
      !(await ask(
        `${kind.name} 당번 ${chosen.length}명께 지금 1:1 채팅으로 안내를 보낼까요?${nBoth ? `\n• 같은 이름 선생님 칸 ${nBoth}곳은 기본 이름만 적혀 같은 이름 선생님께 함께 보냅니다.` : ''}${nLost ? `\n• ${homonymMissingMsg(nLost)}.` : ''}${cut.length ? `\n• ⚠ ${maybeAskText(cut)}` : ''}`,
        cut.length ? '그래도 보내기' : '보내기'
      ))
    )
      return;
    setBusy(true);
    setResult(undefined);
    const ok: string[] = [];
    /** 계정을 찾지 못한 분 / 연결 문제 등으로 못 보낸 분(다시 보내면 됨)과 그 까닭 */
    const noAccount: string[] = [];
    const failed: string[] = [];
    let why = '';
    let lost = 0;
    for (const p of chosen) {
      const sh = both(p);
      if (!sh.emails.length && !ctx.findTeacher(p.name)) {
        noAccount.push(p.name);
        continue;
      }
      lost += sh.missing.length;
      const go = goes(p);
      let bad: unknown;
      for (const x of go) {
        // 같은 이름 선생님 가운데 앞서 받은 분께는 다시 보내지 않는다
        if (before.current[x.key] === 'ok') continue;
        try {
          await ctx.chat(p.name, x.mail, x.html);
          mark(x.key, 'ok');
        } catch (e) {
          if (bad === undefined || mayHaveArrived(e)) bad = e;
          if (mayHaveArrived(e)) mark(x.key, 'cut');
        }
      }
      if (bad === undefined) {
        ok.push(go.length > 1 ? `${p.name}(${go.length}분)` : p.name);
        // 다 간 안내는 잊는다(같은 안내를 일부러 한 번 더 보낼 수 있게)
        go.forEach((x) => delete before.current[x.key]);
      } else {
        failed.push(failName(p.name, bad));
        if (!mayHaveArrived(bad)) why = why || chatFailText(bad);
      }
    }
    audit('duty', '당번 안내 보내기', ok.length);
    if (ok.length) setUsed((l) => l.concat(notice));
    setResult({
      ok: !failed.length && !noAccount.length && !lost,
      warn: ok.length > 0,
      text: `채팅 ${ok.length}명 보냄.${noAccount.length ? ` 계정을 찾지 못한 분: ${noAccount.join(', ')}.` : ''}${
        failed.length ? ` 보내지 못한 분: ${failed.join(', ')}. ${why ? `${why.replace(/\.?$/, '.')} ` : ''}잠시 뒤 이분들만 골라 다시 보내 주세요.` : ''
      }${lost ? ` ${homonymMissingMsg(lost)}.` : ''}`
    });
    setBusy(false);
  };

  const planWith = (dates: string[]): ReturnType<typeof planReminders> => {
    const days = dates.map((date) => ({
      date,
      entries: entriesOf(
        book.days.find((d) => d.date === date),
        kind,
        slots
      )
        .filter((e) => off.indexOf(e.name) < 0)
        .map((e): IRemindEntry => {
          const t = ctx.findTeacher(e.name);
          const sh = t ? undefined : ctx.sharedMails(e.name);
          return { ...e, email: t ? t.email : undefined, emails: sh && sh.emails, sharedMissing: sh && sh.missing, desc: descOf(slots, e.slot) };
        })
    }));
    return planReminders({
      kind,
      days,
      befores,
      cc: cc ? ccPeople : [],
      today: firstNotifyDay(ctx.today),
      off: ctx.offDay,
      sameDay: { today: ctx.today, now: new Date() },
      sender: ctx.myName,
      html: (e, date, before, notifyDate) =>
        noticeHtml({ kind, name: e.name, duties: [{ date, slot: e.slot, desc: e.desc }], notice: remindNotice, by: ctx.myName, appName: ctx.appName, appLink: ctx.link, before, notifyDate }),
      ccHtml: (date, before, entries, notifyDate) => copyHtml({ kind, date, entries, notice: remindNotice, before, appName: ctx.appName, appLink: ctx.link, notifyDate })
    });
  };
  /** 이 기간 알림이 걸려 있을 수 있는 날(새로 걸 날 + 예전에 다른 '며칠 전'으로 건 날) */
  const remindDays = (dates: string[], plan: ReturnType<typeof planReminders>): string[] =>
    notifyWindow(dates, ctx.today, 5, ctx.offDay)
      .concat(plan.items.map((x) => x.NotifyDate))
      .filter((v, i, a) => a.indexOf(v) === i)
      .sort();
  /** 이번에 뺀(체크를 끈) 선생님이 당번표에 적힌 'YYYY-MM-DD|자리' */
  const offSlotsOf = (dates: string[]): string[] => {
    const out: string[] = [];
    for (const date of dates)
      for (const e of entriesOf(
        book.days.find((d) => d.date === date),
        kind,
        slots
      ))
        if (off.indexOf(e.name) >= 0) out.push(`${date}|${e.slot}`);
    return out;
  };
  /** 새로 걸 알림: 이미 보낸 것·그대로 둘 같은 알림(오늘 알림, 글이 같은 내일 이후 알림)은 빼고(R4C-6·R4U-7) */
  const addsOf = (existing: IRemindItem[], plan: ReturnType<typeof planReminders>): ReturnType<typeof scheduleAdds> =>
    scheduleAdds(plan.items, existing, addDays(ctx.today, 1));
  /**
   * 지울 옛 알림: 바꿔 끼울 것 + 쉬는 날이 된 날 + 예전에 고른 다른 '며칠 전'(R2C-5, D-47).
   * 뺀 선생님 칸은 받는 분까지 같은 알림만 바꿔 끼운다(같은 칸을 나눈 분의 알림을 '그대로 두기'에도 지우지 않게, R4C-6)
   */
  const staleOf = (existing: IRemindItem[], dates: string[], plan: ReturnType<typeof planReminders>): ReturnType<typeof staleReminders> =>
    staleReminders(existing, {
      kind: kind.key,
      dates,
      plan: plan.items,
      adds: addsOf(existing, plan).adds,
      off: ctx.offDay,
      firstDay: firstNotifyDay(ctx.today),
      offSlots: offSlotsOf(dates)
    });
  /** 이번에 뺀 선생님 자리에 예전에 걸어 둔 알림(보내기 전). 묻고 나서만 지운다. 같은 칸을 나눈 체크한 분 몫은 빼고(받는 분으로 견줌, R4C-6) */
  const uncheckedOf = (existing: IRemindItem[], dates: string[], skip: string[], plan: ReturnType<typeof planReminders>): IRemindItem[] =>
    off.length ? uncheckedReminders(existing, { kind: kind.key, offSlots: offSlotsOf(dates), firstDay: firstNotifyDay(ctx.today), skip, plan: plan.items }) : [];
  /**
   * 알림 한 건이 누구 알림인지: 그 날·자리에 적힌 선생님 가운데 받는 분 이메일이 맞는 분(같은 칸을 나눈 경우도 맞게).
   * 이메일로 못 찾으면 그 칸의 뺀 선생님이 한 분일 때 그분, 아니면 받는 분 이메일
   */
  const uncheckedWho = (x: IRemindItem): string => {
    const es = entriesOf(
      book.days.find((d) => d.date === x.date),
      kind,
      slots
    ).filter((y) => y.slot === x.rest);
    const to = (x.to || '').toLowerCase();
    for (const e of es) {
      const t = ctx.findTeacher(e.name);
      const mails = t ? [t.email] : ctx.sharedMails(e.name).emails;
      if (mails.some((m) => (m || '').toLowerCase() === to)) return e.name;
    }
    const offHere = es.filter((e) => off.indexOf(e.name) >= 0);
    return offHere.length === 1 ? offHere[0].name : x.to;
  };
  const uncheckedNames = (list: IRemindItem[]): string[] => {
    const out: string[] = [];
    for (const x of list) {
      const n = uncheckedWho(x);
      if (out.indexOf(n) < 0) out.push(n);
    }
    return out;
  };
  const schedule = async (): Promise<void> => {
    if (!befores.length) return;
    if (ctx.teacherErr) return setResult({ ok: false, text: `선생님 명단을 읽지 못해 예약할 수 없습니다(${ctx.teacherErr}). 위 '다시 시도'를 눌러 주세요.` });
    const dates = rangeDays.map((d) => d.date);
    if (ctx.offReady) {
      setBusy(true);
      setChecking(true);
      await ctx.offReady();
    }
    const plan = planWith(dates);
    // 당번 날이 쉬는 날(공휴일·NEIS 휴업일·담당자가 정한 쉬는 날)이면 알림을 걸지 않는다(D-17)
    const offNote = plan.offDays.length ? ` 당번 날이 쉬는 날이라 건너뛴 날: ${plan.offDays.map(dayLabel).join(', ')}(당번표에서 비워 주세요).` : '';
    // 이미 걸린 알림을 먼저 읽어 지울 옛 알림(쉬는 날이 된 날·예전에 고른 '며칠 전')을 확인 창에 함께 보인다
    setBusy(true);
    setChecking(true);
    setResult(undefined);
    let first: ReturnType<typeof staleReminders>;
    let firstUnchecked: IRemindItem[];
    try {
      const existing0 = await ctx.reminders.itemsOn(remindDays(dates, plan));
      first = staleOf(existing0, dates, plan);
      firstUnchecked = uncheckedOf(existing0, dates, first.ids, plan);
    } catch (e) {
      setBusy(false);
      setChecking(false);
      setResult({ ok: false, text: `예약하지 못했습니다(${friendlyError(e)}). 옛 알림은 그대로입니다. 잠시 뒤 다시 해 주세요.` });
      return;
    }
    setBusy(false);
    setChecking(false);
    const nOff = first.offDay.length;
    const nOther = first.otherBefore.length;
    if (!plan.items.length && !nOff && !firstUnchecked.length) {
      setResult({
        ok: false,
        warn: true,
        text: (plan.past ? '고른 알림 날이 모두 지났습니다. 기간이나 며칠 전을 바꿔 주세요.' : '이 기간에 예약할 당번이 없습니다.') + offNote
      });
      return;
    }
    const nTeacher = plan.items.filter((x) => x.Title.indexOf('당번|') === 0).length;
    const nCopy = plan.items.length - nTeacher;
    const nToday = plan.items.filter((x) => x.NotifyDate === ctx.today).length;
    const offDates = first.offDay.map((x) => x.date).filter((v, i, a) => a.indexOf(v) === i).sort();
    const staleLines =
      (nOff ? `\n• 쉬는 날이 된 ${offDates.map(dayLabel).join(', ')}에 걸려 있던 알림 ${nOff}건(보내기 전)은 지웁니다.` : '') +
      (nOther ? `\n• 예전에 다른 '며칠 전'으로 걸어 둔 알림 ${nOther}건(보내기 전)은 지웁니다. 이번에 고른 것만 갑니다.` : '');
    if (
      (plan.items.length || nOff) &&
      !(await ask(
        (plan.items.length
          ? `${dayLabel(from)}~${dayLabel(to)} ${kind.name} 당번 알림 ${nTeacher}건${nCopy ? `과 담당자 사본 ${nCopy}건` : ''}을 예약할까요? \n• ${befores
              .slice()
              .sort((a, b) => b - a)
              .map(beforeLabel)
              .join(', ')} · 알림 날 아침 알림 시간(7시 30분)에 갑니다.`
          : `${dayLabel(from)}~${dayLabel(to)} ${kind.name} 당번은 새로 걸 알림이 없습니다. 쉬는 날이 된 날의 옛 알림만 지울까요?`) +
          `${nToday ? `\n• 알림 날이 오늘인 ${nToday}건은 곧(10분 안에) 갑니다. 오늘 이미 간 같은 알림은 다시 걸지 않습니다.` : ''}${
            plan.offDays.length ? `\n• 당번 날이 쉬는 날이라 건너뜀: ${plan.offDays.map(dayLabel).join(', ')}` : ''
          }${staleLines}${plan.shared ? `\n• 같은 이름 선생님 칸 ${plan.shared}곳은 기본 이름만 적혀 같은 이름 선생님께 함께 보냅니다(메시지 끝에 안내 한 줄).` : ''}${plan.missing.length ? `\n• 계정을 찾지 못해 빠지는 분: ${plan.missing.join(', ')}` : ''}`,
        plan.items.length ? '예약하기' : '옛 알림 지우기'
      ))
    )
      return;
    // 이번에 뺀 선생님께 예전에 걸어 둔 알림: 그대로 가게 둘지, 함께 지울지 따로 묻는다.
    // 기본(주 단추·처음 포커스)은 '그대로 두기'라 Enter 한 번에 지워지지 않는다(R4U-6). 줄마다 누구 알림인지 적는다
    let dropIds: string[] = [];
    if (firstUnchecked.length) {
      const names = uncheckedNames(firstUnchecked);
      const lines = firstUnchecked
        .slice()
        .sort((a, b) => (a.date + a.rest + a.notifyDate).localeCompare(b.date + b.rest + b.notifyDate))
        .slice(0, 8)
        .map((x) => `\n• ${dayLabel(x.date)} ${x.rest} · ${uncheckedWho(x)} · ${beforeLabel(x.before)}(${dayLabel(x.notifyDate.slice(0, 10))}에 감)`)
        .join('');
      const more = firstUnchecked.length > 8 ? `\n• 그 밖에 ${firstUnchecked.length - 8}건` : '';
      const drop = await ask(
        `받는 선생님에서 체크를 끈 ${names.join('·')} 선생님께 예전에 걸어 둔 ${kind.name} 당번 알림 ${firstUnchecked.length}건(아직 안 감)이 남아 있습니다. 그대로 두면 예전 안내대로 갑니다.${lines}${more}\n이 알림도 함께 지울까요?`,
        '함께 지우기',
        { cancelText: '그대로 두기', safe: true }
      );
      if (drop) dropIds = firstUnchecked.map((x) => x.id);
      else if (!plan.items.length && !nOff) {
        // 새로 걸 알림도 지울 알림도 없음: 말없이 끝나지 않게 결과를 알린다
        setResult({
          ok: true,
          text: `새로 걸 알림이 없습니다. 체크를 끈 선생님께 예전에 건 알림 ${firstUnchecked.length}건은 그대로 둡니다(아래 예약 현황에서 취소할 수 있음).${offNote}`
        });
        return;
      }
    }
    setBusy(true);
    setResult(undefined);
    try {
      // 확인 창을 보는 사이 흐름이 보냈을 수 있어 다시 읽는다.
      // 같은 알림이 이미 있으면(보내기 전) 새로 바꿔 끼운다. 새 알림을 모두 건 뒤에 옛 알림을 지운다(도중에 끊겨도 알림이 사라지지 않게)
      const existing = await ctx.reminders.itemsOn(remindDays(dates, plan));
      // 이미 보낸 같은 알림(오늘 아침에 간 것 등)은 다시 걸지 않는다(두 번 가지 않게, D-18).
      // 이미 걸린 같은 알림은 오늘 것이면 그대로, 내일 이후는 글이 같을 때만 그대로 둔다(R4U-7)
      const picked = addsOf(existing, plan);
      const adds = picked.adds;
      const skipped = plan.items.filter((f) => alreadySent(f, existing)).length;
      const stale = staleOf(existing, dates, plan);
      // 확인 창에 보인 것 가운데 아직 보내기 전인 것만 지운다(그사이 보냈거나 새로 생긴 것은 건드리지 않음)
      const dropNow = uncheckedOf(existing, dates, stale.ids, plan).filter((x) => dropIds.indexOf(x.id) >= 0);
      // 바꿔 끼운 뒤 다시 읽어 다른 기기가 같은 때 건 같은 알림을 하나로(R4F-6). 이 기기가 이번에 건 알림만 지운다(R5C-2).
      // 오늘 알림 날은 이번에 건 오늘 알림이 겹칠 때만 그것을 지우고, 예전부터 있던 오늘 알림은 건드리지 않는다(R5F-6)
      const r = await ctx.reminders.replace(adds, stale.ids.concat(dropNow.map((x) => x.id)), { dedupeFrom: addDays(ctx.today, 1), dedupeToday: ctx.today });
      const t = replaceText(r, "다시 '예약하기'를 눌러 주세요.");
      // 새 알림이 하나라도 남았으면(다 됐거나 일부만) 고른 '며칠 전'·사본 설정도 저장한다(R1U-2)
      if (plan.items.length && !(r.stopped && !r.leftover)) {
        setUsed((l) => l.concat(remindNotice));
        const duty = { ...(data.settings.duty || {}), remind: { ...((data.settings.duty && data.settings.duty.remind) || {}), [kind.key]: { days: befores, cc } } };
        saveSettingsAs(graph, data, { ...data.settings, duty }, 'duty.remind', ctx.myName)
          .then(ctx.onSettings)
          .catch(() => undefined);
      }
      if (r.added - (r.deduped || 0) > 0) audit('duty', '예약 알림', r.added - (r.deduped || 0));
      const nGone = stale.offDay.length + stale.otherBefore.length + dropNow.length;
      if (!r.stopped && nGone) audit('duty', '예약 알림 취소', nGone);
      const goneNote = r.stopped
        ? ''
        : (stale.offDay.length ? ` 쉬는 날이 된 날의 옛 알림 ${stale.offDay.length}건을 지웠습니다.` : '') +
          (stale.otherBefore.length ? ` 예전에 다른 '며칠 전'으로 건 알림 ${stale.otherBefore.length}건을 지웠습니다.` : '') +
          (dropNow.length ? ` 이번에 뺀 선생님 알림 ${dropNow.length}건을 지웠습니다.` : '') +
          (picked.same ? ` 이미 걸려 있는 같은 알림 ${picked.same}건은 그대로 둡니다(오늘 갈 알림은 글이 바뀌어도 그대로).` : '') +
          (r.deduped ? ` ${dedupedNote(r.deduped)}` : '') +
          (firstUnchecked.length && !dropIds.length ? ` 이번에 뺀 선생님께 예전에 건 알림 ${firstUnchecked.length}건은 그대로 둡니다(아래 예약 현황에서 취소할 수 있음).` : '');
      if (t.level === 'err') setResult({ ok: false, text: t.text });
      else if (t.level === 'warn') setResult({ ok: false, warn: true, text: t.text + offNote });
      else {
        // 겹쳐서 지운 이번 알림은 빼고 센다(R6U-7)
        const nC = Math.max(0, adds.length - adds.filter((x) => x.Title.indexOf('당번|') === 0).length - (r.dedupedCopies || 0));
        const nT = Math.max(0, adds.length - (r.deduped || 0) - nC);
        setResult({
          ok: !plan.missing.length && !plan.offDays.length,
          warn: true,
          text:
            (nT + nC ? `예약했습니다: 당번 알림 ${nT}건${nC ? `, 담당자 사본 ${nC}건` : ''}.` : !nGone && !r.deduped ? '새로 걸 알림이 없습니다.' : '') +
            (skipped ? ` 이미 보낸 같은 알림 ${skipped}건은 다시 걸지 않았습니다.` : '') +
            (plan.past ? ` 이미 지난 알림 ${plan.past}건은 건너뛰었습니다.` : '') +
            (plan.shared ? ` 같은 이름 선생님 칸 ${plan.shared}곳은 같은 이름 선생님께 함께 보냅니다.` : '') +
            (plan.missing.length ? ` 계정을 찾지 못해 빠진 분: ${plan.missing.join(', ')}` : '') +
            goneNote +
            offNote
        });
      }
      loadItems();
    } catch (e) {
      // 걸려 있는 알림을 읽지 못함: 아무것도 바꾸지 않았다
      setResult({ ok: false, text: `예약하지 못했습니다(${friendlyError(e)}). 옛 알림은 그대로입니다. 잠시 뒤 다시 해 주세요.` });
      loadItems();
    } finally {
      setBusy(false);
    }
  };
  const [pickedRows, setPickedRows] = React.useState<string[]>([]);
  /**
   * 확인 창을 보는 사이 흐름이 보냈거나 다른 화면이 지웠을 수 있어 다시 읽고, 아직 보내기 전인 줄만 지운다(R11C-1).
   * 보낸 줄을 지우면 보낸 기록이 사라져 당번표 저장·예약하기가 같은 알림을 다시 건다
   */
  const stillOpen = async (list: IRemindItem[]): Promise<IRemindItem[]> => {
    const days = list.map((x) => (x.notifyDate || '').slice(0, 10)).filter((d, i, a) => !!d && a.indexOf(d) === i);
    const fresh = await ctx.reminders.itemsOn(days);
    // 다시 읽은 줄(그 판 eTag)로 지운다
    return fresh.filter((f) => !f.sent && list.some((x) => x.id === f.id));
  };
  /**
   * 다시 읽은 판(If-Match)을 걸어 지운다. 그 짧은 사이 흐름이 보낸 줄(412)은 지우지 않는다(R12C-10).
   * 412가 '한 번 못 보냄(아직 안 감)'이면 새 판으로 다시 지우고, 그래도 못 지우면 kept로 센다(R13C-1)
   */
  const removeOpen = (open: IRemindItem[]): Promise<ICancelTally> => cancelEach(ctx.reminders, open);
  /** 취소 결과 글 */
  const cancelText = (asked: number, open: number, r: ICancelTally): string =>
    `예약 알림 ${r.removed}건을 취소했습니다.${sentMeanwhile(asked - open + r.sent)}${keptNote(r)}`;
  const cancelAll = async (): Promise<void> => {
    if (!Array.isArray(items)) return;
    const waiting = items.filter((x) => !x.sent);
    if (!waiting.length) return;
    if (!(await ask(`이 기간 ${kind.name} 예약 알림 ${waiting.length}건(보내기 전)을 모두 취소할까요?\n• ${RECANCEL_NOTE}`, '예약 알림 취소하기', { cancelText: '닫기' }))) return;
    setBusy(true);
    try {
      const open = await stillOpen(waiting);
      const r = await removeOpen(open);
      audit('duty', '예약 알림 취소', r.removed);
      setResult({ ok: !r.kept, text: cancelText(waiting.length, open.length, r) });
      loadItems();
    } catch (e) {
      setResult({ ok: false, text: `취소하다 멈췄습니다(${friendlyError(e)}). 목록을 다시 읽었으니 남은 것을 확인해 주세요.` });
      loadItems();
    } finally {
      setBusy(false);
    }
  };

  // 예약 현황: 당번 날 → 알림 날·받는 사람
  const byDate: { [d: string]: IRemindItem[] } = {};
  if (Array.isArray(items)) items.forEach((x) => (byDate[x.date] = (byDate[x.date] || []).concat(x)));
  /** 한 줄(당번 날·며칠 전)의 아직 안 보낸 알림 */
  const rowItems = (key: string): IRemindItem[] => {
    const [d, b] = key.split('|');
    return (byDate[d] || []).filter((x) => String(x.before) === b && !x.sent);
  };
  const rowKeys = Object.keys(byDate).reduce(
    (acc: string[], d) => acc.concat(byDate[d].map((x) => `${d}|${x.before}`).filter((v, i, a) => a.indexOf(v) === i)),
    []
  );
  const openRows = rowKeys.filter((k) => rowItems(k).length > 0);
  // 앱의 예전 버전이 앞 평일로 당겨 건 주말 당번 당일 알림(10회차부터는 당번 날 아침에 감)
  // 오늘 갈 알림은 '예약하기'로도 바꾸지 않으므로(두 번 가지 않게) 막대에 세지 않는다
  const outdated = Array.isArray(items) ? outdatedWeekendReminders(items).filter((x) => (x.notifyDate || '').slice(0, 10) > ctx.today) : [];
  const pickedNow = pickedRows.filter((k) => openRows.indexOf(k) >= 0);
  /**
   * '날마다 받는 분 보기' 펼침(R13U-8). 선생님이 펼치거나 접으면 그대로 기억해 취소 뒤 다시 읽어도 유지하고,
   * 정하지 않았으면 다시 시도 중·못 보냄·확인 필요·안 감 줄이 있을 때 펼친다
   */
  const [showRows, setShowRows] = React.useState<boolean | undefined>(undefined);
  // 요약 한 줄과 같은 판정(R14U-9): 한두 번 실패한 뒤 간 줄('보냄')만 있으면 펼치지 않는다
  const needsLook = Array.isArray(items) && dutyNeedsLook(items, ctx.today);
  const rowsOpen = showRows === undefined ? needsLook : showRows;
  const cancelPicked = async (): Promise<void> => {
    const list = pickedNow.reduce((acc: IRemindItem[], k) => acc.concat(rowItems(k)), []);
    if (!list.length) return;
    if (!(await ask(`고른 ${pickedNow.length}줄의 ${kind.name} 예약 알림 ${list.length}건(보내기 전)을 취소할까요?\n• ${RECANCEL_NOTE}`, '고른 알림 취소하기', { cancelText: '닫기' }))) return;
    setBusy(true);
    try {
      const open = await stillOpen(list);
      const r = await removeOpen(open);
      audit('duty', '예약 알림 골라 취소', r.removed);
      setResult({ ok: !r.kept, text: cancelText(list.length, open.length, r) });
      setPickedRows([]);
      loadItems();
    } catch (e) {
      setResult({ ok: false, text: `취소하다 멈췄습니다(${friendlyError(e)}). 목록을 다시 읽었으니 남은 것을 확인해 주세요.` });
      loadItems();
    } finally {
      setBusy(false);
    }
  };

  return (
    <div>
      {askEl}
      {stayEl}
      <div className={styles.filterRow}>
        {myKinds.length > 1 && (
          <Segment items={myKinds.map((k) => ({ key: k.key, text: `${k.icon} ${k.short}` }))} value={kindKey} onChange={(k) => stay(() => setKindKey(k))} />
        )}
        <span className={styles.ccDate}>
          <input
            type="date"
            value={from}
            onChange={(e) => {
              // 시작을 끝보다 뒤로 바꾸면 끝도 시작과 같게(10회차)
              const f = e.target.value;
              setFrom(f);
              setTo((t) => fitEnd(f, t));
            }}
            aria-label="시작 날짜"
          />{' '}
          ~
          <input type="date" value={to} min={from || undefined} onChange={(e) => setTo(e.target.value)} onBlur={() => setTo((t) => fitEnd(from, t))} aria-label="끝 날짜" />
        </span>
        <button
          type="button"
          className={styles.dutyBtn}
          onClick={() => {
            setFrom(addDays(ctx.today, 1));
            setTo(addDays(ctx.today, 1));
          }}
        >
          내일
        </button>
        <button
          type="button"
          className={styles.dutyBtn}
          onClick={() => {
            setFrom(wk.from);
            setTo(wk.to);
          }}
        >
          다음 주
        </button>
        <button
          type="button"
          className={styles.dutyBtn}
          onClick={() => {
            const r = monthRange(shiftMonth(isoMonth(), 1));
            setFrom(r.from);
            setTo(r.to);
          }}
        >
          다음 달
        </button>
      </div>
      {result && (
        <MessageBar messageBarType={barType(result)} onDismiss={() => setResult(undefined)} isMultiline>
          {result.text}
        </MessageBar>
      )}
      <div className={styles.chatSplit}>
        <div className={styles.section} style={{ marginTop: 0 }}>
          <h3 className={styles.h3}>
            받는 선생님 {chosen.length}/{people.length}
          </h3>
          {!people.length && <p className={styles.muted}>이 기간에 {kind.name} 당번이 없습니다.</p>}
          {people.map((p) => {
            const t = ctx.findTeacher(p.name);
            return (
              <div key={p.name} style={{ display: 'flex', gap: 8, alignItems: 'flex-start', marginBottom: 6 }}>
                <Checkbox checked={off.indexOf(p.name) < 0} onChange={(_, c) => setOff((x) => (c ? x.filter((y) => y !== p.name) : x.concat(p.name)))} ariaLabel={p.name} />
                <div style={{ fontSize: 13 }}>
                  <b>{p.name}</b> {!t && ctx.teachers && <span className={`${styles.roleTag} ${styles.roleOriginal}`}>계정 못 찾음</span>}
                  <div className={styles.muted}>{p.duties.map((d) => `${shortDay(d.date)} ${d.slot}`).join(' · ')}</div>
                </div>
              </div>
            );
          })}
        </div>
        <div>
        <div className={styles.section} style={{ marginTop: 0 }}>
          <h3 className={styles.h3}>안내 문구</h3>
          <TextField
            multiline
            rows={4}
            value={notice}
            placeholder="당번 선생님께 드릴 안내(시간, 할 일 등)를 적어 주세요. 비워 두면 날짜와 자리(위치)만 보냅니다."
            onChange={(_, v) => setText(v || '')}
          />
          <div className={styles.ccSummary}>
            <DefaultButton text="안내 문구 저장" disabled={text === undefined || text === saved} onClick={saveText} />
            {saveMsg && <span className={styles.muted}>{saveMsg}</span>}
          </div>
          {chosen[0] && (
            <>
              <div className={styles.muted}>미리 보기({chosen[0].name} 선생님)</div>
              <div className={styles.chatBubble}>
                <div dangerouslySetInnerHTML={{ __html: html(chosen[0]) }} />
              </div>
            </>
          )}
          <div className={styles.ccSummary}>
            <PrimaryButton text={busy ? '보내는 중...' : `지금 ${chosen.length}명께 보내기`} disabled={busy || !chosen.length || !!ctx.teacherErr} onClick={sendNow} />
            {ctx.teacherErr && <span className={styles.muted}>{TEACHER_ERR_HINT}</span>}
          </div>
        </div>
      <div className={styles.section} style={{ marginTop: 12 }}>
        <h3 className={styles.h3}>⏰ 예약 알림</h3>
        <ul className={styles.muted} style={{ marginTop: 0, paddingLeft: 18 }}>
          <li>당번 날 며칠 전 아침(7시 30분)에 그날 당번 선생님께 1:1 채팅으로 안내가 갑니다.</li>
          <li>&lsquo;며칠 전&rsquo;은 주말·쉬는 날을 세지 않습니다(월요일 당번의 1일 전 = 금요일). 당번 날이 쉬는 날이면 알림을 걸지 않습니다.</li>
          {ctx.offMsg && <li>{ctx.offMsg}</li>}
          <li>알림 날이 오늘이면 밤 11시 40분까지 건 알림은 곧(10분 안에) 가고, 그 뒤에 건 오늘 알림은 걸리지 않습니다. 단 &lsquo;당일 아침&rsquo;(오늘 당번입니다) 알림은 저녁 9시가 지나면 오늘 것을 걸지 않습니다(밤늦게 가지 않게).</li>
        </ul>
        <details className={styles.muted} style={{ marginBottom: 6 }}>
          <summary>주말 당번·다시 예약할 때</summary>
          <ul style={{ margin: '4px 0', paddingLeft: 18 }}>
            <li>토요 등교 같은 주말 당번의 당일 알림은 그날(토·일) 아침에 &lsquo;오늘 당번입니다&rsquo;로 갑니다(예약 알림은 주말에도 갑니다).</li>
            <li>다시 예약하면 이 기간에 예전에 다른 &lsquo;며칠 전&rsquo;으로 건 알림과 쉬는 날이 된 날의 알림(보내기 전)은 지우고 이번에 고른 것만 남깁니다.</li>
            <li>이번에 뺀 선생님께 예전에 건 알림이 있으면 함께 지울지 따로 묻습니다.</li>
            <li>안내 문구를 바꾼 뒤 같은 기간으로 &lsquo;예약하기&rsquo;를 한 번 더 누르면 내일 이후 알림이 새 문구로 바뀝니다(취소할 필요 없음). 당번표를 고쳐 저장한 날도 내일 이후 알림이 저절로 새 문구로 바뀝니다. 오늘 갈 알림은 어느 쪽이든 그대로 갑니다.</li>
          </ul>
        </details>
        <TextField
          label="예약 알림 안내 문구"
          multiline
          rows={3}
          value={rNotice}
          placeholder="예약 알림에만 넣을 안내를 적어 주세요. 비워 두면 위의 안내 문구가 그대로 갑니다."
          onChange={(_, v) => setRText(v || '')}
        />
        <div className={styles.ccSummary}>
          <DefaultButton text="예약 알림 문구 저장" disabled={rText === undefined || rText === rSaved} onClick={saveRText} />
          {rMsg && <span className={styles.muted}>{rMsg}</span>}
        </div>
        <div className={styles.ccSummary}>
          <b style={{ fontSize: 13 }}>언제</b>
          {BEFORE_CHOICES.map((c) => (
            <Checkbox
              key={c.days}
              label={c.label}
              checked={befores.indexOf(c.days) >= 0}
              onChange={(_, on) => setBefores((x) => (on ? x.concat(c.days) : x.filter((y) => y !== c.days)))}
            />
          ))}
        </div>
        <Checkbox
          label={`담당자에게도 같은 안내 사본 보내기(${ccPeople.map((m) => m.name).join(', ') || '받을 사람 없음'}, 그날 당번 명단과 함께 한 통)`}
          checked={cc}
          onChange={(_, c) => setCc(!!c)}
        />
        <div className={styles.ccSummary}>
          <PrimaryButton
            text={checking ? '걸린 알림 확인 중...' : busy ? '예약 중...' : `${shortDay(from)}~${shortDay(to)} 예약하기`}
            disabled={busy || !befores.length || !chosen.length || !!ctx.teacherErr}
            onClick={schedule}
          />
          {ctx.teacherErr && <span className={styles.muted}>{TEACHER_ERR_HINT}</span>}
          <DefaultButton
            text={pickedNow.length ? `고른 ${pickedNow.length}줄 취소` : '고른 것 취소'}
            disabled={busy || !pickedNow.length}
            onClick={cancelPicked}
            title="아래 ‘날마다 받는 분 보기’를 펼쳐 체크한 줄만 취소합니다"
          />
          <DefaultButton text="이 기간 예약 모두 취소" disabled={busy || !Array.isArray(items) || !items.some((x) => !x.sent)} onClick={cancelAll} />
        </div>
        <h4 style={{ margin: '12px 0 6px' }}>이 기간 예약 현황</h4>
        {/* 요약 한 줄 + 날마다 표는 펼쳐 보기(R11U-13·R12U-13). 실제 보낸 시각·다시 보내기는 아래 기록에서 */}
        {Array.isArray(items) && items.length > 0 && (
          <p className={styles.muted} style={{ margin: '0 0 6px' }} data-duty-remind-summary="">
            {dutyRemindSummary(items, ctx.today)} 실제 보낸 시각·다시 보내기는 아래 &lsquo;📋 예약 확인·보낸 기록&rsquo;에서 알림 날로 봅니다.
          </p>
        )}
        {items === undefined && <Spinner size={SpinnerSize.small} label="예약 알림을 읽는 중..." />}
        {typeof items === 'string' && <MessageBar messageBarType={MessageBarType.warning}>예약 알림을 읽지 못했습니다: {items}</MessageBar>}
        {Array.isArray(items) && !items.length && <p className={styles.muted}>예약된 알림이 없습니다.</p>}
        {outdated.length > 0 && (
          <MessageBar messageBarType={MessageBarType.warning} isMultiline>
            앱의 예전 버전이 걸어 둔 주말 당번 알림 {outdated.length}건이 당번 날 아침이 아니라 앞 평일에 가도록 걸려 있습니다(이제 예약 알림은 주말에도 갑니다). 같은 기간으로 위
            &lsquo;예약하기&rsquo;를 한 번 더 눌러 주세요(내일 이후 알림을 당번 날 아침 알림으로 바꿔 끼웁니다. 오늘 갈 알림은 그대로).
          </MessageBar>
        )}
        {Array.isArray(items) && items.length > 0 && (
          <details
            open={rowsOpen}
            onToggle={(e) => {
              // 처음에 저절로 펼친 것(open 속성)이 보내는 toggle은 사용자의 선택이 아니니 기억하지 않는다(R14C-10)
              const open = (e.currentTarget as HTMLDetailsElement).open;
              if (open !== rowsOpen) setShowRows(open);
            }}
          >
          <summary className={styles.muted}>날마다 받는 분 보기·골라 취소하기</summary>
          <div className={styles.tableWrap}>
            <table className={styles.table}>
              <thead>
                <tr>
                  <th style={{ width: 32 }}>
                    <Checkbox
                      ariaLabel="모두 고르기"
                      disabled={!openRows.length}
                      checked={openRows.length > 0 && pickedNow.length === openRows.length}
                      onChange={(_, c) => setPickedRows(c ? openRows.slice() : [])}
                    />
                  </th>
                  <th>당번 날</th>
                  <th>알림</th>
                  <th>받는 선생님</th>
                  <th>담당자 사본</th>
                </tr>
              </thead>
              <tbody>
                {Object.keys(byDate)
                  .sort()
                  .map((d) =>
                    byDate[d]
                      .map((x) => x.before)
                      .filter((v, i, a) => a.indexOf(v) === i)
                      .sort((a, b) => b - a)
                      .map((b) => {
                        const list = byDate[d].filter((x) => x.before === b);
                        const teach = list.filter((x) => !x.cc);
                        const copies = list.filter((x) => x.cc);
                        // 실제로 받는 사람(계정) 이름으로 보여 준다
                        const nameOf = (x: IRemindItem): string => {
                          const t = (ctx.teachers || []).find((y) => y.email.toLowerCase() === x.to.toLowerCase());
                          return t ? shortName(t.name) : x.to;
                        };
                        return (
                          <tr key={`${d}-${b}`}>
                            <td>
                              <Checkbox
                                ariaLabel={`${dayLabel(d)} ${beforeLabel(b)} 고르기`}
                                disabled={!rowItems(`${d}|${b}`).length}
                                title={rowItems(`${d}|${b}`).length ? undefined : '이미 보낸 알림입니다'}
                                checked={pickedNow.indexOf(`${d}|${b}`) >= 0}
                                onChange={(_, c) =>
                                  setPickedRows((x) => (c ? x.filter((y) => y !== `${d}|${b}`).concat(`${d}|${b}`) : x.filter((y) => y !== `${d}|${b}`)))
                                }
                              />
                            </td>
                            <td>{dayLabel(d)}</td>
                            <td>
                              {beforeLabel(b)}{' '}
                              {shownNotifyDays(list, schoolDaysBefore(d, b, ctx.offDay)).map((n) => (
                                <span key={n} className={styles.muted}>
                                  ({shortDay(n)} 아침){ctx.offDay(n) && !list.every((x) => x.sent) && <b> 쉬는 날에 걸린 옛 알림이라 가지 않을 수 있습니다.</b>}{' '}
                                </span>
                              ))}
                            </td>
                            <td>
                              {teach.map((x) => (
                                <span
                                  key={x.id}
                                  className={`${styles.roleTag} ${x.failed && !sentOk(x) ? styles.roleFailed : x.sent ? styles.roleHomeroom : ''}`}
                                  style={{ marginRight: 4 }}
                                  title={
                                    !x.failed
                                      ? undefined
                                      : logStatus(x).unsure
                                        ? '앱이 이 예약을 바꾸다 멈춰 갔는지 알 수 없습니다. 받는 분께 확인해 주세요.'
                                        : '자동 보내기가 이 알림을 보내지 못했습니다. 계속되면 관리자에게 알려 주세요.'
                                  }
                                >
                                  {x.rest} {nameOf(x)}
                                  {chipMark(x)}
                                </span>
                              ))}
                            </td>
                            <td className={styles.muted}>{copies.map((x) => `${nameOf(x)}${chipMark(x)}`).join(', ')}</td>
                          </tr>
                        );
                      })
                  )}
              </tbody>
            </table>
          </div>
          </details>
        )}
      </div>
      {/* 10회차: 이 지도 당번 알림의 예약 확인·보낸 기록(알림 날로 보기, 못 보낸 분께 다시 보내기) */}
      <RemindLog
        graph={graph}
        config={ctx.config}
        what={`${kind.name} 당번 알림`}
        feature="duty"
        subtitle="알림 날로 봅니다(당번 날이 아니라 채팅이 가는 날)."
        cancelNote={RECANCEL_NOTE}
        match={dutyRowMatch(kind.key)}
        matchKey={kind.key}
        refreshKey={logVer}
        teachers={ctx.teachers}
        canEdit
      />
        </div>
      </div>
    </div>
  );
}

/**
 * '이 기간 예약 현황' 요약 한 줄(R11U-13·R12U-13): 모두·예약 중·보냄·다시 시도 중·못 보냄·확인 필요·안 감(예약 확인·보낸 기록과 같은 말).
 * today를 주면 지난 날인데 보내기 전인 줄을 '안 감'으로 센다(오늘 줄은 시각을 몰라 아래 기록에 맡김, R12F-5)
 */
export function dutyRemindSummary(items: IRemindItem[], today?: string): string {
  let sent = 0;
  let failed = 0;
  let unsure = 0;
  let retry = 0;
  let missed = 0;
  items.forEach((x) => {
    const st = logStatus(x);
    if (st.state === 'sent' || st.state === 'quiet') sent++;
    else if (st.state === 'failed' && st.unsure) unsure++;
    else if (st.state === 'failed') failed++;
    else if (today && !x.sent && x.notifyDate && x.notifyDate.slice(0, 10) < today) missed++;
    else if (x.failed || x.tries) retry++;
  });
  const waiting = items.length - sent - failed - unsure - retry - missed;
  const parts = [`예약 중 ${waiting}건`, `보냄 ${sent}건`];
  if (retry) parts.push(`⚠ 다시 시도 중 ${retry}건`);
  if (failed) parts.push(`⚠ 못 보냄 ${failed}건`);
  if (unsure) parts.push(`⚠ 확인 필요 ${unsure}건`);
  if (missed) parts.push(`⚠ 안 감 ${missed}건`);
  return `알림 ${items.length}건: ${parts.join(' · ')}.`;
}

/**
 * '날마다 받는 분 보기'를 처음부터 펼칠지(R14U-9): 요약(dutyRemindSummary)에 ⚠가 붙는 줄(다시 시도 중·못 보냄·확인 필요·안 감)이 있을 때만.
 * 한두 번 실패한 뒤 간 줄은 '보냄'이라 펼치지 않는다
 */
export function dutyNeedsLook(items: IRemindItem[], today?: string): boolean {
  return items.some((x) => {
    const st = logStatus(x);
    if (st.state === 'sent' || st.state === 'quiet') return false;
    if (st.state === 'failed') return true;
    if (today && !x.sent && x.notifyDate && x.notifyDate.slice(0, 10) < today) return true;
    return !!(x.failed || x.tries);
  });
}

/** 한두 번 실패한 뒤 간 알림(보냄) */
function sentOk(x: IRemindItem): boolean {
  return logStatus(x).state === 'sent';
}

/** 예약 현황 칸의 상태 표시: 보냄 ✓ / 다시 시도 중 / 못 보냄(3번 실패해 멈춤, 예약 확인·보낸 기록과 같은 말) */
function chipMark(x: IRemindItem): string {
  const st = logStatus(x);
  if (st.state === 'sent') return ' ✓';
  if (st.state === 'failed' && st.unsure) return ' ⚠ 확인 필요';
  if (st.state === 'failed') return ' ⚠ 못 보냄';
  return x.failed || x.tries ? ` ⚠ 다시 시도 중(${st.failures || 1}/3)` : '';
}

/** 동작 시험용: 탭 하나를 가짜 ctx로 그려 본다(화면에는 쓰지 않음) */
export const DutyViewParts = { MineTab, RequestsTab, SlotEditor, PlanTab, NoticeTab, useMinuteTick };
