import * as React from 'react';
import { ITextFieldStyleProps, ITextFieldStyles, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, TextField, Link } from '@fluentui/react';
import { AppComboBox } from './Combo';
import { useStay } from './useStay';
import { restText } from './follow';
import { ACCOUNT_SEP, BLANK_CELL, PHOTO_HEAD, msCopyDone, senCopy } from '../services/accountCells';
import { GroupChatButtons, GroupChatNote, TeamAddButton } from './CourseTeamTools';
import { noStudentTeamIds } from '../services/teamMembers';
import { PhotoCell, PhotoContext, usePhotoCtx } from './StudentPhoto';
import { classPhotoColumn, photoRowOk } from '../services/studentPhotos';
import styles from './ReportSorter.module.scss';
import { DEFAULT_CONFIG, FILE_LABEL, IAppConfig, IAppData, fileLink, myClasses, yearBlankWarning } from '../services/config';
import { EnrollmentStore, isNoYearSheet } from '../services/enrollment';
import { addDays } from '../services/duty';
import { ACCOUNTS_LOADING_MSG, appHomonyms, homonymLinks, permissionWho, appTeacherNames } from '../services/names';
import { homeroomNotes } from '../services/access';
import { useSchoolAccounts } from './useSchoolAccounts';
import { BlockBadge, Segment } from './LookupView';
import { Graph, friendlyError } from '../services/graph';
import { chatFailText, mayHaveArrived, maybeAskText } from '../services/limits';
import { josa } from '../services/roleGuard';
import { pool } from '../services/circular';
import { IHomeroom, classKey, shortName, toStudentId } from '../services/classify';
import { HomeroomView } from './HomeroomView';
import { ChatPreview } from './MyClassPreview';
import { FeatureIntro, FeaturePivot, FeatureTitle, Guide, useFirstTab, useFirstTabAfterCheck, useTabName } from './Guide';
import { copyText, useConfirm, useCopyFallback } from './Confirm';
import { Sheet, useSheetClose } from './Sheet';
import { WeekTable } from './ScheduleView';
import { ISchedule, IScheduleRow, blockList, parseClassSlot } from '../services/schedule';
import { loadSchedule } from '../services/scheduleSource';
import { COMMON_BLOCK, ITimetable } from '../services/timetable';
import { ITeacher, loadTeacherList, teacherSource } from '../services/teachers';
import {
  COUNSEL_KINDS,
  removeOneCounsel,
  reopenStudent,
  IClassStudent,
  IClubRow,
  ICounsel,
  IClassTeacher,
  IStudentDetail,
  classRow,
  classTeachers,
  dayLabel,
  mergeClassStudents,
  IRosterChange,
  applyEnrollment,
  foundKey,
  guessStudentUpn,
  withFoundAccounts,
  unmatchedMoves,
  isActive,
  rosterRecordYearOf,
  IEnrollMove,
  sameStudent,
  cleanCellText,
  STUDENT_EDIT_KEYS,
  STUDENT_EDIT_LABEL,
  STUDENT_MARK_CHOICES,
  StudentEditKey,
  StudentEditValues,
  studentEditShown,
  planStudentEdit,
  studentEditOf,
  studentLines,
  telHref,
  textHtml,
  upcomingBirthdays
} from '../services/myClass';
import { COUNSEL_GONE_STOP, DetailRead, needsDetailReload, readClubs, readDetail, readDetailForSave, saveDetail, textWorkbook } from '../services/myClassStore';
import { safeUrl } from '../services/safeUrl';
import { rosterYearFor, studentClubRoster } from '../services/clubRoster';
import { RESOLVE_NOTE, resolveTeacher } from '../services/myClassSend';
import { audit } from '../services/audit';
import { isoDate } from '../services/dates';
import { MyClassNotify } from './MyClassNotify';
import { MyClassAttend } from './MyClassAttend';
import { attendOpen } from '../services/attend';
import { MyClassAsks } from './MyClassAsks';
import { MyClassVolunteer } from './MyClassVolunteer';
import { MyClassPassword } from './MyClassPassword';
import { MyClassSeating } from './MyClassSeating';
import { MyClassDirect } from './MyClassDirect';
import { useLeaveGuard } from './useLeaveGuard';
import { ISubOpen, ISubState, SubAdminNote, SubPaused } from './SubFeature';
import { saveBlob } from '../services/download';
import { sameStudentName } from '../services/studentName';
import { clubsOfStudent } from '../services/clubView';
import { AccountText, ClubText } from './ClubText';
import { ExternalLink } from './ExternalLink';

/**
 * 학생을 못 찾아 잠긴(readOnly) 글 칸을 흐리게(R15U-11): 고칠 수 있는 칸과 겉모습이 같으면 눌러 써도 안 되는 까닭을 모른다.
 * disabled가 아니라 readOnly(골라 복사할 수 있게, R14C-4)라 Fluent가 흐리게 그리지 않으므로 테마 색(semanticColors)만 써서 흐리게 한다(다크·고대비 유지)
 */
export function lockedFieldStyles(p: ITextFieldStyleProps): Partial<ITextFieldStyles> {
  const c = p.theme.semanticColors;
  return { fieldGroup: { background: c.disabledBackground, borderColor: c.disabledBorder }, field: { color: c.disabledText, background: 'transparent' } };
}

export interface IMyClassProps {
  data: IAppData;
  graph: Graph;
  config: IAppConfig;
  appName: string;
  appLink?: string;
  /** 바로가기 뒤 글: 'volunteer'면 봉사활동 탭으로 */
  openArg?: string;
  /** 보고서 탭 상태(관리 › 기능 켜기·끄기의 '보고서 확인하기', 1.90.2부터 이 탭) */
  reports?: ISubState;
  /** 처음 열 탭(예전 '보고서 확인하기' 바로가기·관리 화면에서 열 때) */
  openTab?: ISubOpen;
  /** 봉사활동 탭 상태(관리 › 기능 켜기·끄기의 '봉사활동 기록하기'를 따라 보임) */
  volunteer?: ISubState;
  /** 처음 화면 봉사활동 칸에서 열 때 */
  openVolunteer?: ISubOpen;
}

type Tab = 'timetable' | 'students' | 'seats' | 'reports' | 'volunteer' | 'teachers' | 'notify' | 'asks' | 'password' | 'chat';

/** 우리 반 화면들이 함께 쓰는 자료 */
export interface IMyClassCtx extends IMyClassProps {
  hr: IHomeroom;
  year: number;
  clubs: IClubRow[];
  tt?: ITimetable;
  sched?: ISchedule;
  schedErr?: string;
  /** 반 학생(계정 명단 + 상세 + 학적변동, 빠진 학생 제외) */
  students: IClassStudent[];
  /** 학생 탭용: 빠진 학생·들어올 학생까지 모두 */
  allStudents: IClassStudent[];
  /** 출결·학적 알림에서 고를 수 있는 학생(반 학생 + 최근 14일 안에 학적변동으로 빠진 학생: 전출 알림용) */
  notifyStudents: IClassStudent[];
  /** notifyStudents 기준 선생님 목록(빠진 학생의 선생님 포함) */
  classListAll: IClassTeacher[];
  /** 학적변동 엑셀 읽기: undefined = 읽는 중, 'none' = 연결 안 됨 */
  enrollState?: 'ok' | 'none' | 'noYear' | 'staleRoster' | string;
  /** 학적변동 기록(읽기 전·실패면 undefined) */
  moves?: IEnrollMove[];
  detailErr?: string;
  retryEnroll: () => void;
  detail?: DetailRead;
  teachers?: ITeacher[];
  /** 선생님 계정 목록을 읽지 못한 이유 */
  teacherErr?: string;
  needTeachers: () => void;
  /**
   * 저장(latest = 저장 직전에 다시 읽은 파일: 그 판일 때만 덮어씀). 다른 시트는 그대로 두고,
   * keepStudents면 학생 시트를 읽은 그대로 다시 쓴다(상담 기록만 저장할 때: 학생 시트에 읽지 못한 줄이 있어도 지우지 않게)
   */
  saveStudents: (list: IStudentDetail[], counsels: ICounsel[], latest: Exclude<DetailRead, { state: 'denied' }>, keepStudents?: boolean) => Promise<void>;
  /**
   * 학생 정보 파일을 다시 읽어 화면 자료(detail)를 바꾼다(R10X-5). 읽는 동안에도 화면을 비우지 않아 열어 둔 창(상담 기록 등)이
   * 닫히지 않는다. 저장이 '파일이 화면보다 모자람'으로 멈췄을 때 창의 '파일 다시 읽기'가 부른다
   */
  refreshDetail: () => Promise<void>;
  myName: string;
  /** 학급 시간표의 우리 반 줄 */
  row?: IScheduleRow;
  /** 시간표 교사 이름들(같은 이름 판단) */
  teacherNames: string[];
  /** 우리 반에 들어오는 교과·동아리 선생님(수강 명단 + 반 시간표 보충 + 동아리) */
  classList: IClassTeacher[];
  /** 동아리 편성을 읽지 못한 이유 */
  clubErr?: string;
  /** 시간표·동아리 다시 읽기 */
  retry: () => void;
  /** 주소가 없는 학생 옆에 붙일 말(찾는 중·MS 계정 없음) */
  acctNote: (st: IClassStudent) => string;
}

/** 선생님 계정 목록(처음 필요할 때 한 번) */
export function useTeacherList(p: IMyClassProps): [ITeacher[] | undefined, () => void, string | undefined] {
  const [list, setList] = React.useState<ITeacher[] | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  const [want, setWant] = React.useState(0);
  React.useEffect(() => {
    if (!want || list) return;
    let alive = true;
    setErr(undefined);
    loadTeacherList(p.graph, teacherSource(p.config, p.data.settings, DEFAULT_CONFIG.teacherGroupMail), p.data.me.userPrincipalName)
      .then((l) => alive && setList(l))
      .catch((e) => alive && setErr(friendlyError(e)));
    return () => {
      alive = false;
    };
  }, [want]);
  // 실패했으면 다시 부를 때 다시 읽는다
  return [list, () => setWant((n) => (list ? n : n + 1)), err];
}

/** 이 학생의 상담 기록인지(같은 학번이라도 이름이 다르면 예전 다른 학생 기록이라 보이지 않음) */
function counselOf(c: ICounsel, s: { id: string; name: string; formalName?: string }): boolean {
  return c.id === s.id && (!c.name || sameStudentName(s, c.name));
}

function escHtml(s: string): string {
  return (s || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/** 채팅 보내기에 적던 글의 문 이름 */
const CHAT_TEXT = 'classChatText';

export function MyClassView(props: IMyClassProps): React.ReactElement {
  const { data, graph } = props;
  const school = useSchoolAccounts();
  const who = React.useMemo(() => permissionWho(data, school ? { school } : {}), [data, school]);
  const classes = React.useMemo(() => myClasses(data.homerooms, data.me, undefined, who), [data.homerooms, data.me, who]);
  const hrNotes = React.useMemo(() => homeroomNotes(data.homerooms, who, classes), [data.homerooms, who, classes]);
  const [picked, setPicked] = React.useState<string | undefined>();
  const hr = classes.find((h) => classKey(h.grade, h.cls) === picked) || classes[0];
  // 명단이 어느 학년도 것인지: 2월에 새 학년도로 미리 바꿨으면 새 학년도, 3월이 됐는데 아직 안 바꿨으면 stale
  // (새 학년도 바꾸기 기록과 학생 통합 자료 수강 시트의 학년도로 정함)
  const ry = rosterYearFor(data);
  // 자리표·학생 정보·출결을 읽고 쌓을 학년도: 명단이 아직 지난 학년도 것이면 그 학년도
  const year = rosterRecordYearOf(ry);
  const isHr = !!hr;
  const rp: ISubState = props.reports || { state: 'open' };
  const vp: ISubState = props.volunteer || { state: 'hidden' };
  const show: { [k: string]: boolean } = { timetable: isHr, students: isHr, seats: isHr, reports: isHr && rp.state !== 'hidden', volunteer: isHr && vp.state !== 'hidden', teachers: isHr, notify: isHr, asks: isHr, password: isHr, chat: isHr };
  const rpName = useTabName('myclass', 'reports');
  const vpName = useTabName('myclass', 'volunteer');
  const toVol = props.openArg === 'volunteer' || !!props.openVolunteer;
  const first = useFirstTab('myclass', show) as Tab;
  const [tab, setTab] = React.useState<Tab>(props.openTab && show.reports ? 'reports' : toVol && show.volunteer ? 'volunteer' : first);
  React.useEffect(() => {
    if (props.openTab && show.reports) setTab('reports');
  }, [props.openTab && props.openTab.n, show.reports]);
  React.useEffect(() => {
    if (show[tab] === false) setTab(first);
  }, [isHr, first]);
  // 이름만 적힌 담임은 학교 계정 확인이 끝난 뒤에야 담임으로 잡힌다: 그때 처음 탭(시간표)으로 옮김
  const pickTab = useFirstTabAfterCheck(first, hrNotes.pending.length > 0, tab, (t) => setTab(t as Tab));
  // 채팅 바로가기·처음 화면 칸으로 열었으면 봉사활동 탭으로(담임 확인이 늦게 끝나도 그때 한 번)
  const volMoved = React.useRef(0);
  const volN = props.openVolunteer ? props.openVolunteer.n : 1;
  React.useEffect(() => {
    if (!toVol || !show.volunteer || volMoved.current === volN) return;
    volMoved.current = volN;
    setTab('volunteer');
  }, [toVol, show.volunteer, volN]);
  const [stay, stayEl] = useStay([CHAT_TEXT]);
  const myName = shortName(data.me.displayName);

  // 동아리 편성(모든 선생님 읽기)
  const [clubs, setClubs] = React.useState<IClubRow[]>([]);
  const [clubErr, setClubErr] = React.useState<string | undefined>();
  const [retryN, setRetryN] = React.useState(0);
  React.useEffect(() => {
    let alive = true;
    setClubErr(undefined);
    readClubs(graph, data.settingsLoc, year, studentClubRoster(graph, props.config, data), { applyPending: 'try' })
      .then((r) => alive && setClubs(r ? r.list : []))
      .catch((e) => {
        if (!alive) return;
        setClubs([]);
        setClubErr(friendlyError(e));
      });
    return () => {
      alive = false;
    };
  }, [graph, data.settingsLoc, year, retryN]);

  // 학생 상세
  const [detail, setDetail] = React.useState<DetailRead | undefined>();
  const [detailErr, setDetailErr] = React.useState<string | undefined>();
  const detailSeq = React.useRef(0);
  const loadDetail = React.useCallback(() => {
    const my = ++detailSeq.current;
    setDetail(undefined);
    setDetailErr(undefined);
    if (!hr) return;
    // 반을 빨리 바꾸면 앞 반 응답이 늦게 와도 버린다(다른 반 학생 정보가 섞이지 않게)
    readDetail(graph, data.settingsLoc, year, hr.grade, hr.cls)
      .then((d) => my === detailSeq.current && setDetail(d))
      .catch((e) => my === detailSeq.current && setDetailErr(friendlyError(e)));
  }, [graph, data.settingsLoc, year, hr && hr.grade, hr && hr.cls]);
  React.useEffect(loadDetail, [loadDetail]);
  const refreshDetail = React.useCallback(async (): Promise<void> => {
    if (!hr) return;
    const my = ++detailSeq.current;
    const d = await readDetail(graph, data.settingsLoc, year, hr.grade, hr.cls);
    if (my === detailSeq.current) setDetail(d);
  }, [graph, data.settingsLoc, year, hr && hr.grade, hr && hr.cls]);

  // 시간표(시간표·출결 탭에서)
  const [sched, setSched] = React.useState<ISchedule | undefined>();
  const [schedErr, setSchedErr] = React.useState<string | undefined>();
  // 시간표는 반 시간표·출결 알림, 그리고 선생님 목록 보충(1학년·전입생)에 쓴다
  const needSched = isHr && tab !== 'students' && tab !== 'seats' && tab !== 'reports' && tab !== 'asks' && tab !== 'password';
  React.useEffect(() => {
    if (!needSched || sched) return;
    setSchedErr(undefined);
    let alive = true;
    loadSchedule(graph, props.config, data)
      .then((v) => alive && setSched(v))
      .catch((e) => alive && setSchedErr(friendlyError(e)));
    return () => {
      alive = false;
    };
  }, [needSched, retryN]);

  const [teachers, needTeachers, teacherErr] = useTeacherList(props);

  // 학적변동 엑셀(전입·전출 등)을 읽어 우리 반 명단에 자동 반영(1.70.0)
  const [moves, setMoves] = React.useState<IEnrollMove[] | undefined>();
  const [enrollState, setEnrollState] = React.useState<string | undefined>();
  const [enrollN, setEnrollN] = React.useState(0);
  React.useEffect(() => {
    if (!isHr) return;
    const link = fileLink(props.config, data.settings, 'enroll');
    setMoves(undefined);
    if (!link) {
      setEnrollState('none');
      return;
    }
    // 명단이 아직 지난 학년도면(3월인데 새 학년도 바꾸기 전) 올해 학적변동을 반영하면 안 된다
    if (ry.stale) {
      setEnrollState('staleRoster');
      return;
    }
    let alive = true;
    setEnrollState(undefined);
    new EnrollmentStore(graph, link)
      // 올해 학년도 시트만 읽는다: 새 학년도 초에 옛 시트(작년 학생)를 올해 반에 반영하면 안 됨
      .load(undefined, { year })
      .then((b) => {
        if (!alive) return;
        setMoves(b.rows.map((r) => ({ kind: r.kind, id: r.id, name: r.name, outDate: r.outDate, inDate: r.inDate })));
        setEnrollState('ok');
      })
      .catch((e) => {
        if (!alive) return;
        if (isNoYearSheet(e)) {
          setMoves(undefined);
          setEnrollState('noYear');
        } else {
          setMoves(undefined);
          setEnrollState(friendlyError(e));
        }
      });
    return () => {
      alive = false;
    };
  }, [isHr, enrollN, year, ry.stale, fileLink(props.config, data.settings, 'enroll')]);
  const today = isoDate();
  const baseStudents = React.useMemo(
    () =>
      hr
        ? applyEnrollment(mergeClassStudents(data.students, detail && detail.state === 'ok' ? detail.students : undefined, hr.grade, hr.cls), moves, hr.grade, hr.cls, today)
        : [],
    [data.students, detail, hr && hr.grade, hr && hr.cls, moves, today]
  );
  // 학생 통합 자료('학생' 시트)에 계정이 없는 학생(전입생 등)은 학교 계정에서 찾아 붙인다(찾으면 채팅·비밀번호·1:1 대화에서 고를 수 있음)
  const [found, setFound] = React.useState<{ [key: string]: string }>({});
  const [noAcct, setNoAcct] = React.useState<{ [key: string]: boolean }>({});
  /** 계정 찾기가 오류로 끝난 학생(C-4: '계정 찾는 중'으로 멈춰 보이지 않게) */
  const [acctErr, setAcctErr] = React.useState<{ [key: string]: boolean }>({});
  const lookFor = baseStudents.filter((s) => !s.email && !s.left && !s.staleOf && !s.mismatch);
  const lookKey = lookFor.map((s) => foundKey(s.id, s.name)).join(',');
  React.useEffect(() => {
    if (!lookFor.length) return;
    let alive = true;
    const known = data.students.filter((x) => !!x.email).map((x) => ({ id: toStudentId(x), email: x.email }));
    // 한꺼번에 부르지 않고 3개씩(C-4: 전입생이 많은 반에서 429 제한에 걸리지 않게)
    pool(lookFor, 3, (s) =>
      graph
        .findStudentAccount(s.id, s.name, guessStudentUpn(known, s.id), s.formalName)
        .then((mail) => ({ k: foundKey(s.id, s.name), mail, err: false }))
        .catch(() => ({ k: foundKey(s.id, s.name), mail: undefined as string | undefined, err: true }))
    ).then((rs) => {
      if (!alive) return;
      const f: { [key: string]: string } = {};
      const none: { [key: string]: boolean } = {};
      const bad: { [key: string]: boolean } = {};
      rs.forEach((r) => {
        if (r.mail) f[r.k] = r.mail;
        else if (r.err) bad[r.k] = true;
        else none[r.k] = true;
      });
      setFound((o) => ({ ...o, ...f }));
      setNoAcct((o) => ({ ...o, ...none }));
      setAcctErr((o) => ({ ...o, ...bad }));
    }, () => undefined);
    return () => {
      alive = false;
    };
  }, [lookKey, data.students]);
  const allStudents = React.useMemo(() => withFoundAccounts(baseStudents, found), [baseStudents, found]);
  const acctNote = (st: IClassStudent): string =>
    st.email ? '' : noAcct[foundKey(st.id, st.name)] ? 'MS 계정 없음' : acctErr[foundKey(st.id, st.name)] ? '계정 확인 실패(다시 열면 다시 찾음)' : '계정 찾는 중';
  // 빠진 학생·들어올 학생·이름 다른 상세 줄은 학생 탭에서만 보여 주고 알림·채팅·선생님 목록에서는 뺌
  const students = React.useMemo(() => allStudents.filter(isActive), [allStudents]);
  const since = addDays(today, -14);
  const notifyStudents = React.useMemo(
    () => allStudents.filter((s) => isActive(s) || (!!s.left && !s.staleOf && (s.left.src === '담임' || !s.left.date || s.left.date >= since))),
    [allStudents, since]
  );

  const saveStudents = async (list: IStudentDetail[], counsels: ICounsel[], latest: Exclude<DetailRead, { state: 'denied' }>, keepStudents?: boolean): Promise<void> => {
    if (!hr) return;
    const my = detailSeq.current;
    const ok = latest.state === 'ok' ? latest : undefined;
    const raw = keepStudents && ok ? ok.raw : undefined;
    const it = await saveDetail(graph, data.settingsLoc, year, hr.grade, hr.cls, list, counsels, ok && ok.item, ok ? { others: ok.others, raw } : undefined);
    // 저장 뒤에도 읽은 경고·읽지 못한 줄 안내는 그대로 둔다(C-19: 학생 시트를 그대로 다시 쓴 경우 그 줄은 아직 남아 있음)
    if (my === detailSeq.current)
      setDetail(
        ok
          ? { ...ok, students: list, counsels, item: it, ...(raw ? {} : { warnings: [], unread: ok.counselUnread || 0, studentUnread: 0, unreadWhere: undefined }) }
          : { state: 'ok', students: list, counsels, item: it, warnings: [] }
      );
  };
  const row = React.useMemo(() => (hr && sched ? classRow(sched.cls, hr.grade, hr.cls) : undefined), [sched, hr && hr.grade, hr && hr.cls]);
  const teacherNames = React.useMemo(() => (sched && sched.teacher ? sched.teacher.rows.map((r) => r.name) : []), [sched]);
  // 학번과 이름을 함께 넘긴다(수강·동아리의 같은 번호가 다른 학생이면 그 선생님을 넣지 않게, R5B-2)
  const classList = React.useMemo(() => classTeachers(data.timetable, students, clubs, row, teacherNames), [data.timetable, students, clubs, row, teacherNames]);
  const classListAll = React.useMemo(() => classTeachers(data.timetable, notifyStudents, clubs, row, teacherNames), [data.timetable, notifyStudents, clubs, row, teacherNames]);

  const denyNotes = hrNotes.notes.filter((t) => t !== ACCOUNTS_LOADING_MSG);

  const ctx: IMyClassCtx | undefined = hr
    ? { ...props, hr, year, clubs, clubErr, tt: data.timetable, sched, schedErr, students, allStudents, notifyStudents, classListAll, enrollState, moves, detailErr, retryEnroll: () => setEnrollN((n) => n + 1), detail, teachers, teacherErr, needTeachers, saveStudents, refreshDetail, myName, row, teacherNames, classList, retry: () => setRetryN((n) => n + 1), acctNote }
    : undefined;

  return (
    <>
      <FeatureTitle feature="myclass" icon="🏫" name="우리 반" />
      <FeatureIntro feature="myclass" />
      <Guide id="myclass" />
      {hrNotes.pending.length > 0 && (
        <Spinner size={SpinnerSize.small} label={ACCOUNTS_LOADING_MSG} labelPosition="right" styles={{ root: { justifyContent: 'flex-start', margin: '6px 0' } }} />
      )}
      {denyNotes.length > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          {denyNotes.map((t) => (
            <div key={t}>{t}</div>
          ))}
        </MessageBar>
      )}
      {!hr && !hrNotes.pending.length && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline>
          우리 반은 담임 선생님이 쓰는 기능인데, 담임 반이 확인되지 않았습니다. 담임 선생님인데 이 안내가 보이면 관리자에게 담임 명단의 &apos;담임 이메일&apos;을 확인해 달라고 해 주세요.
        </MessageBar>
      )}
      {classes.length > 1 && hr && (
        <div className={styles.row} style={{ alignItems: 'center', flexWrap: 'wrap', gap: 8, marginBottom: 8 }}>
          <span className={styles.muted}>담임인 반이 {classes.length}개입니다. 볼 반:</span>
          <Segment items={classes.map((h) => ({ key: classKey(h.grade, h.cls), text: `${h.grade}학년 ${h.cls}반` }))} value={classKey(hr.grade, hr.cls)} onChange={(k) => stay(() => setPicked(k))} />
        </div>
      )}
      {stayEl}
      {hr && (
      <FeaturePivot
        feature="myclass"
        selected={tab}
        onSelect={pickTab}
        show={show}
        icons={{ timetable: 'Calendar', students: 'People', seats: 'GridViewMedium', reports: 'FolderList', volunteer: 'Heart', teachers: 'Education', notify: 'Ringer', asks: 'CheckList', password: 'Permissions', chat: 'Chat' }}
      />
      )}
      <div className={styles.lookupBody}>
        {ctx && detailErr && (
          <MessageBar messageBarType={MessageBarType.warning} isMultiline>
            학생 정보 파일을 읽지 못했습니다. {detailErr} <Link onClick={loadDetail}>다시 시도</Link>
          </MessageBar>
        )}
        {ctx && tab === 'timetable' && <TimetableTab ctx={ctx} />}
        {ctx && tab === 'students' && !detailErr && <StudentsTab ctx={ctx} reload={loadDetail} />}
        {ctx && tab === 'seats' && <MyClassSeating key={classKey(ctx.hr.grade, ctx.hr.cls)} ctx={ctx} />}
        {hr && tab === 'reports' && show.reports && (rp.state === 'paused' ? (
          <SubPaused name={rpName} note={rp.note} />
        ) : (
          <>
            {rp.adminView && <SubAdminNote name={rpName} view={rp.adminView} />}
            <HomeroomView key={classKey(hr.grade, hr.cls)} data={data} graph={props.graph} config={props.config} embedded={{ grade: hr.grade, cls: hr.cls }} />
          </>
        ))}
        {ctx && tab === 'volunteer' && show.volunteer && (vp.state === 'paused' ? (
          <SubPaused name={vpName} note={vp.note} />
        ) : (
          <>
            {vp.adminView && <SubAdminNote name={vpName} view={vp.adminView} />}
            <MyClassVolunteer key={classKey(ctx.hr.grade, ctx.hr.cls)} ctx={ctx} />
          </>
        ))}
        {ctx && tab === 'teachers' && <TeachersTab ctx={ctx} onChat={() => pickTab('chat')} />}
        {ctx && (tab === 'notify' || tab === 'chat') && <EnrollPending ctx={ctx} />}
        {ctx && tab === 'notify' && (attendOpen() ? <MyClassAttend key={classKey(ctx.hr.grade, ctx.hr.cls)} ctx={ctx} /> : <MyClassNotify ctx={ctx} />)}
        {ctx && tab === 'asks' && <MyClassAsks ctx={ctx} />}
        {ctx && tab === 'password' && <MyClassPassword ctx={ctx} />}
        {ctx && tab === 'chat' && <ChatTab ctx={ctx} />}
      </div>
    </>
  );
}

/** 반 시간표로 선생님을 보충하는 화면: 시간표를 읽는 중이거나 못 읽었으면 알린다(1학년·전입생 선생님이 빠질 수 있음) */
export function SchedNote({ ctx }: { ctx: IMyClassCtx }): React.ReactElement | null {
  if (ctx.schedErr)
    return (
      <MessageBar messageBarType={MessageBarType.warning} isMultiline>
        시간표를 읽지 못해 수강 명단에 없는 학생(1학년·전입생)의 수업 선생님이 빠졌을 수 있습니다. {ctx.schedErr} <Link onClick={ctx.retry}>다시 시도</Link>
      </MessageBar>
    );
  if (!ctx.sched) return <Spinner size={SpinnerSize.small} label="시간표를 불러오는 중... (반 시간표로 선생님을 채웁니다)" labelPosition="right" styles={{ root: { justifyContent: 'flex-start', margin: '4px 0' } }} />;
  return null;
}

// ---------------------------------------------------------------- 시간표

function TimetableTab({ ctx }: { ctx: IMyClassCtx }): React.ReactElement {
  const { sched, hr, tt } = ctx;
  const [open, setOpen] = React.useState<{ block: string; subject: string } | undefined>();
  if (ctx.schedErr)
    return (
      <MessageBar messageBarType={MessageBarType.error} isMultiline>
        시간표를 읽지 못했습니다: {ctx.schedErr} <Link onClick={ctx.retry}>다시 시도</Link>
      </MessageBar>
    );
  if (!sched) return <Spinner size={SpinnerSize.large} label="시간표를 불러오는 중..." />;
  const row = ctx.row;
  if (!sched.cls || !row)
    return (
      <MessageBar messageBarType={MessageBarType.warning} isMultiline>
        선생님 통합 자료의 학급 시간표에서 {hr.grade}학년 {hr.cls}반 시간표를 찾지 못했습니다. 관리자에게 선생님 통합 자료(⚙️ 관리 › 파일·연결)를 확인해 달라고 해 주세요.
      </MessageBar>
    );
  const teacherNames = ctx.teacherNames;
  const mine = tt ? tt.students.filter((s) => s.grade === hr.grade && s.cls === hr.cls) : [];
  /** 이 블록에서 우리 반 학생이 듣는 수업별 명단 */
  const blockCourses = (block: string): { subject: string; teacher: string; room: string; names: string[] }[] => {
    const bl = blockList(block);
    const by: { [k: string]: { subject: string; teacher: string; room: string; names: string[] } } = {};
    const out: { subject: string; teacher: string; room: string; names: string[] }[] = [];
    for (const s of mine)
      for (const c of s.courses) {
        if (bl.indexOf(c.block) < 0) continue;
        if (!by[c.key]) out.push((by[c.key] = { subject: c.subject, teacher: c.teacher, room: c.room, names: [] }));
        by[c.key].names.push(`${s.num} ${s.name}`);
      }
    return out.sort((a, b) => a.subject.localeCompare(b.subject, 'ko'));
  };
  return (
    <>
      <div className={styles.personCard}>
        <div className={styles.detailHead}>
          <div>
            <div className={styles.personName}>
              {hr.grade}학년 {hr.cls}반 시간표
            </div>
            <div className={styles.personSub}>
              주당 {row.slots.length}시간 · 선택(이동) 수업 칸을 누르면 우리 반 학생이 어디로 가는지 보입니다.
            </div>
          </div>
        </div>
        <WeekTable
          grid={sched.cls}
          row={row}
          cell={(t) => {
            const bare = /^[A-H](?:[/·,][A-H])*$/.test(t.trim());
            const s = bare ? { block: t.trim(), subject: '', teacher: undefined } : parseClassSlot(t, teacherNames);
            const inner = (
              <>
                <span className={styles.slotSubj}>
                  {blockList(s.block).map((b) => (
                    <BlockBadge key={b} block={b} />
                  ))}{' '}
                  {s.subject || <span className={styles.slotBlockText}>선택 수업</span>}
                </span>
                {s.teacher && <span className={styles.slotTeacher}>{s.teacher}</span>}
              </>
            );
            return s.block ? (
              <button type="button" className={`${styles.slot} ${styles.cellBtn}`} onClick={() => setOpen({ block: s.block!, subject: s.subject })} title="우리 반 학생이 듣는 수업 보기">
                {inner}
              </button>
            ) : (
              <div className={styles.slot}>{inner}</div>
            );
          }}
        />
      </div>
      {open && (
        <Sheet title={`${blockList(open.block).join('·')} 블록 — 우리 반 학생`} onClose={() => setOpen(undefined)} width={620}>
          {blockCourses(open.block).length === 0 ? (
            <p className={styles.muted}>수강 명단에서 이 블록 수업을 찾지 못했습니다.</p>
          ) : (
            <div className={styles.tableWrap}>
              <table className={styles.table}>
                <thead>
                  <tr>
                    <th>과목</th>
                    <th>선생님</th>
                    <th>강의실</th>
                    <th>우리 반 학생</th>
                  </tr>
                </thead>
                <tbody>
                  {blockCourses(open.block).map((c) => (
                    <tr key={`${c.subject}|${c.teacher}|${c.room}`}>
                      <td>
                        <b>{c.subject}</b>
                      </td>
                      <td>{c.teacher}</td>
                      <td>{c.room}</td>
                      <td>
                        {c.names.length}명: {c.names.join(', ')}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </Sheet>
      )}
    </>
  );
}

// ---------------------------------------------------------------- 학생

/** 학적변동 읽기에 실패했는가(읽는 중·미연결·시트 없음·명단 지난 학년도는 아님) */
export function enrollFailed(st?: string): boolean {
  return !!st && ['ok', 'none', 'noYear', 'staleRoster'].indexOf(st) < 0;
}

/** 알림·채팅 탭 위: 학적변동을 아직 못 읽었으면 빠진 학생이 목록에 남아 있을 수 있다고 알림 */
export function EnrollPending({ ctx }: { ctx: IMyClassCtx }): React.ReactElement | null {
  if (!ctx.detail && !ctx.detailErr) return <Spinner size={SpinnerSize.small} label="담임이 정한 명단(빼기·남기기)을 불러오는 중..." labelPosition="right" styles={{ root: { justifyContent: 'flex-start', margin: '4px 0' } }} />;
  if (ctx.enrollState === undefined) return <Spinner size={SpinnerSize.small} label="학적변동 엑셀에서 전입·전출을 확인하는 중..." labelPosition="right" styles={{ root: { justifyContent: 'flex-start', margin: '4px 0' } }} />;
  if (ctx.enrollState === 'none' || ctx.enrollState === 'noYear' || ctx.enrollState === 'staleRoster' || ctx.detailErr)
    return <p className={styles.muted} role="status">학적변동·담임 빼기가 반영되지 않아 전출한 학생이 목록에 있을 수 있습니다. 받는 학생을 확인해 주세요.</p>;
  if (enrollFailed(ctx.enrollState))
    return (
      <MessageBar messageBarType={MessageBarType.warning} isMultiline>
        학적변동 엑셀을 읽지 못해 전입·전출이 반영되지 않았습니다. 받는 학생을 한 번 더 확인해 주세요. <Link onClick={ctx.retryEnroll}>다시 시도</Link>
      </MessageBar>
    );
  return null;
}

const STUCK_SHORT = '학생 정보 파일에 앱이 읽지 못하는 줄이 있어 지금은 저장할 수 없습니다.';

/**
 * 학생 정보 파일에 앱이 읽지 못하는 줄이 있으면 무엇이 막히는지(R1U-8).
 * students = 학생 넣기·정보 고치기, counsel = 상담 기록(상담 시트 문제일 때만: 학생 시트는 그대로 다시 쓰므로)
 */
export function detailStuck(d: DetailRead | undefined): { text: string; url?: string; students: boolean; counsel: boolean } | undefined {
  if (!d || d.state !== 'ok' || !d.unread) return undefined;
  const students = !!d.unread;
  const counsel = d.counselUnread !== undefined ? d.counselUnread > 0 : true;
  const what = counsel ? '학생 넣기·정보 고치기·상담 기록 저장' : '학생 넣기·정보 고치기(상담 기록은 저장할 수 있음)';
  const where = d.unreadWhere && d.unreadWhere.length ? `: ${d.unreadWhere.join(', ')}` : '';
  return {
    text: `우리 반 학생 정보 파일(엑셀)에 앱이 읽지 못하는 줄이 ${d.unread}줄 있어, 그 줄이 지워지지 않도록 지금은 ${what}을 막았습니다${where}. 파일을 열어 그 줄을 고치거나 지운 뒤 다시 불러와 주세요.`,
    url: safeUrl(d.item.webUrl),
    students,
    counsel
  };
}

function StudentsTab({ ctx, reload }: { ctx: IMyClassCtx; reload: () => void }): React.ReactElement {
  const { detail, students, hr, clubs } = ctx;
  // 명단 학년도를 파일로 알 수 없어(수강 학년도 빈칸) 지난 명단으로 본 것인지
  const yearBlank = !ctx.data.rosterYear && (ctx.data.rosterWarnings || []).indexOf(yearBlankWarning(ctx.data.config || DEFAULT_CONFIG)) >= 0;
  const [showLeft, setShowLeft] = React.useState(false);
  const [adding, setAdding] = React.useState(false);
  const [edit, setEdit] = React.useState<IClassStudent | undefined>();
  const [counsel, setCounsel] = React.useState<IClassStudent | undefined>();
  const [msg, setMsg] = React.useState<{ type: MessageBarType; text: string } | undefined>();
  const [q, setQ] = React.useState('');
  // 학생 사진: 사진이 하나도 없으면 undefined(칸·안내 모두 없음)
  const photo = usePhotoCtx(ctx.graph, ctx.data);
  const counsels = detail && detail.state === 'ok' ? detail.counsels : [];
  // 열어 둔 창의 학생은 늘 지금 목록에서 다시 찾는다('파일 다시 읽기'로 이름이 바뀌었으면 새 값, 못 찾으면 저장을 막음, 11회차 R11U-2)
  const editNow = edit ? reopenStudent(ctx.allStudents, edit) : undefined;
  const counselNow = counsel ? reopenStudent(ctx.allStudents, counsel) : undefined;
  // 화면에는 '동아리(선생님)', 내려받기 칸에는 동아리 이름만
  const clubOf = (s: IClassStudent): string =>
    clubsOfStudent(clubs, s)
      .map((c) => c.club)
      .join(', ');
  if (!detail)
    return <Spinner size={SpinnerSize.large} label="학생 정보를 불러오는 중..." />;
  const has = detail.state === 'ok';
  // 학생 정보 파일이 아직 없어도 담임이 빼기·넣기는 할 수 있게(저장할 때 파일을 새로 만듦)
  const canEdit = has || detail.state === 'none';
  // 앱이 읽지 못하는 줄이 있으면 미리 알리고 막는다(R1U-8: 다 적고 저장을 눌러야 알던 것을 화면을 열 때)
  const stuck = detailStuck(detail);
  const unmatched = unmatchedMoves(ctx.allStudents, ctx.moves, hr.grade, hr.cls);
  const leftN = ctx.allStudents.filter((s) => !!s.left).length;
  const base = ctx.allStudents.filter((s) => showLeft || !s.left);
  const list = base.filter((s) => !q.trim() || s.name.indexOf(q.trim()) >= 0 || String(s.num) === q.trim());
  const soon = has ? upcomingBirthdays(students.filter((s) => !s.staleOf), new Date(), 7) : [];
  // 센스쿨 계정은 한 학생이라도 있을 때만 칸을 둔다(받기 전이면 칸 없음)
  const anySen = ctx.allStudents.some((s) => !!s.senAccount);
  // 사진 칸은 반 학생 가운데 한 명이라도 사진이 있을 때만(이름 앞). 검색으로 줄여도 칸이 생겼다 사라지지 않게 반 전체로 정하고,
  // 이름 다른 상세 줄·학생 명단에 없는 줄은 사진을 붙이지 않으니 세지 않는다
  const anyPhoto = !!photo && classPhotoColumn(photo.set.index, photo.ok, ctx.allStudents);
  // 생년월일·전화 칸은 반에 한 명이라도 값이 있을 때만. 찾기로 줄이기 전의 목록(base)으로 정해 찾는 동안 칸이 들락날락하지 않는다
  const col = (k: 'birth' | 'phone' | 'parentPhone'): boolean => has && base.some((s) => !!(s[k] || '').trim());
  const anyBirth = col('birth');
  const anyPhone = col('phone');
  const anyParent = col('parentPhone');
  const download = async (): Promise<void> => {
    const sen = students.some((s) => !!s.senAccount);
    const rows = [['번호', '이름', '학번', 'MS 계정', ...(sen ? ['센스쿨 계정'] : []), '생년월일', '학생 전화', '보호자 전화', '동아리', '비고']].concat(
      students.map((s) => [
        String(s.num),
        s.name,
        s.id,
        s.email || '',
        ...(sen ? [s.senAccount || ''] : []),
        s.birth || '',
        s.phone || '',
        s.parentPhone || '',
        clubOf(s),
        s.note || ''
      ])
    );
    const buf = await textWorkbook([{ name: `${hr.grade}-${hr.cls}`, rows, widths: [6, 10, 8, 26, ...(sen ? [16] : []), 13, 15, 15, 16, 24] }]);
    saveBlob(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), `${hr.grade}학년 ${hr.cls}반 학생 정보.xlsx`);
    audit('myclass', '학생 정보 내려받기', students.length, `${hr.grade}-${hr.cls}`);
  };
  return (
    <>
      {(anyBirth || anyPhone || anyParent) && (
        <p className={styles.muted} style={{ marginTop: 0 }}>
          {[anyBirth && '생년월일', (anyPhone || anyParent) && '전화'].filter(Boolean).join('·')}{anyPhone || anyParent ? '가' : '이'} 보이는 화면입니다. 화면을 학생과 함께 볼 때 조심해 주세요.
        </p>
      )}
      {ctx.enrollState === undefined && <Spinner size={SpinnerSize.small} label="학적변동 엑셀에서 전입·전출을 확인하는 중..." labelPosition="right" styles={{ root: { justifyContent: 'flex-start', margin: '4px 0' } }} />}
      {ctx.enrollState === 'noYear' && (
        <p className={styles.muted}>
          학적변동 엑셀에 &apos;{ctx.year}학년도 학적변동&apos; 시트가 아직 없어 전입·전출을 반영하지 않습니다. 필요하면 학적 담당 선생님께 시트를 만들어 달라고 해 주세요.
        </p>
      )}
      {ctx.enrollState === 'staleRoster' &&
        (yearBlank ? (
          <MessageBar messageBarType={MessageBarType.warning} isMultiline>
            {FILE_LABEL.roster} &apos;수강&apos; 시트 학년도 칸이 비어 학적변동을 반영하지 않고 있습니다. 관리자에게 학년도 칸을 채워 달라고 부탁해 주세요.
          </MessageBar>
        ) : (
          <p className={styles.muted}>학생 명단이 아직 지난 학년도 것이라 학적변동을 반영하지 않습니다. 관리자가 새 학년도 바꾸기를 마치면 반영됩니다.</p>
        ))}
      {enrollFailed(ctx.enrollState) && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          학적변동 엑셀을 읽지 못해 전입·전출이 명단에 반영되지 않았습니다. {ctx.enrollState} <Link onClick={ctx.retryEnroll}>다시 시도</Link>
        </MessageBar>
      )}
      {ctx.enrollState === 'none' && <p className={styles.muted}>학적변동 엑셀이 연결되지 않아 전입·전출을 자동으로 반영하지 않습니다. 필요하면 관리자에게 연결을 부탁해 주세요.</p>}
      {unmatched.length > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          학적변동 기록 {unmatched.length}건을 우리 반 학생과 이어 붙이지 못했습니다(번호는 같고 이름이 다름).
          {unmatched.map((m) => (
            <span key={`${m.id}|${m.name}|${m.kind}`} style={{ display: 'block' }}>
              • 학번 {m.id} {m.name || '(이름 없음)'} {m.kind}
            </span>
          ))}
          같은 학생인데 이름만 다르게 적혔다면 ✏️ 고치기에서 &apos;반에서 빼기&apos;를 눌러 주세요. 다른 학생이면 그대로 두셔도 됩니다.
        </MessageBar>
      )}
      {detail.state === 'none' && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline>
          학생 정보 파일이 아직 없어 번호·이름·MS 계정만 보입니다. 생년월일·전화는 관리자가 학생 정보를 올리면 나타납니다. 학생 빼기·넣기는 지금도 할 수 있습니다.{' '}
          <Link onClick={reload}>다시 시도</Link>
        </MessageBar>
      )}
      {detail.state === 'denied' && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          우리 반 학생 정보 파일을 열 권한이 없습니다. 관리자에게 앱 설정 폴더 › 우리 반 › 학생 정보 폴더의 권한 확인을 부탁해 주세요.
        </MessageBar>
      )}
      {stuck && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          {stuck.text}{' '}
          {stuck.url && (
            <ExternalLink href={stuck.url}>
              학생 정보 파일 열기
            </ExternalLink>
          )}{' '}
          <Link onClick={reload}>고친 뒤 다시 시도</Link>
        </MessageBar>
      )}
      {detail.state === 'ok' && detail.warnings.length > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          {detail.warnings.join(' ')}
        </MessageBar>
      )}
      {msg && (
        <MessageBar messageBarType={msg.type} isMultiline onDismiss={() => setMsg(undefined)}>
          {msg.text}
        </MessageBar>
      )}
      {soon.length > 0 && (
        <div className={styles.section} style={{ padding: '8px 12px' }}>
          🎂 <b>이번 주 생일</b>:{' '}
          {soon.map((b) => `${b.s.num}번 ${b.s.name} ${b.date.getMonth() + 1}/${b.date.getDate()}${b.inDays === 0 ? '(오늘)' : ''}`).join(', ')}
        </div>
      )}
      <div className={styles.filterRow}>
        <TextField placeholder="이름·번호로 찾기" value={q} onChange={(_, v) => setQ(v || '')} styles={{ root: { width: 200 } }} />
        {leftN > 0 && (
          <label className={styles.enCheck}>
            <input type="checkbox" checked={showLeft} onChange={(e) => setShowLeft(e.target.checked)} /> 빠진 학생 {leftN}명도 보기
          </label>
        )}
        <span className={styles.spacer} />
        {canEdit && (
          <button type="button" className={styles.folderBtn} onClick={() => setAdding(true)} disabled={!!stuck && stuck.students} title={stuck && stuck.students ? STUCK_SHORT : undefined}>
            ➕ 학생 넣기
          </button>
        )}
        <button type="button" className={styles.folderBtn} onClick={() => download().catch((e) => setMsg({ type: MessageBarType.error, text: friendlyError(e) }))}>
          📥 엑셀로 받기
        </button>
      </div>
      <MyClassAccountTools
        all={ctx.allStudents}
        title={`${hr.grade}학년 ${hr.cls}반`}
        graph={ctx.graph}
        me={ctx.data.me}
        settings={ctx.data.settings}
        onDone={(text) => setMsg({ type: MessageBarType.success, text })}
      />
      <PhotoContext.Provider value={photo}>
      <div className={styles.tableWrap}>
        <table className={`${styles.table} ${styles.myClassTable} ${styles.classListTable}`}>
          <thead>
            <tr>
              <th>번호</th>
              {anyPhoto && <th>{PHOTO_HEAD}</th>}
              <th>이름</th>
              <th className={styles.foldAcct}>MS 계정</th>
              {anySen && <th className={styles.foldAcct}>센스쿨 계정</th>}
              {anyBirth && <th>생년월일</th>}
              {anyPhone && <th>학생 전화</th>}
              {anyParent && <th>보호자 전화</th>}
              <th className={styles.foldClub}>동아리(선생님)</th>
              {has && <th className={styles.foldClub}>비고</th>}
              {(has || canEdit) && <th>{has && canEdit ? '상담·고치기' : has ? '상담' : '고치기'}</th>}
            </tr>
          </thead>
          <tbody>
            {list.map((s) => {
              const n = counsels.filter((c) => counselOf(c, s)).length;
              const myClubs = clubsOfStudent(clubs, s);
              return (
                <tr key={`${s.id}|${s.name}|${s.staleOf ? 'd' : ''}`} className={s.left || s.coming ? styles.rowOff : undefined}>
                  <td>{s.num}</td>
                  {anyPhoto && <PhotoCell id={s.id} name={s.name} off={!photoRowOk(s)} />}
                  <td>
                    <b>{s.name}</b>
                    {s.noRoster && !s.staleOf && !s.joined && !s.coming && <span className={styles.subLine}>학생 명단에 없음</span>}
                    {s.acctFound && <span className={styles.subLine}>명단엔 없어 학교 계정에서 찾음</span>}
                    <RosterTag s={s} />
                    {s.staleOf && <span className={styles.subLine}>상세 파일에만 있음(같은 학번 학생 명단 이름: {s.staleOf})</span>}
                    {s.mismatch && <span className={styles.subLine}>상세 파일 이름이 {s.mismatch}이라 정보를 붙이지 않았습니다</span>}
                    {/* 좁은 화면에서 숨긴 칸을 이름 아래에: 동아리·비고, 더 좁으면 계정도(휴대폰에서는 계정을 보이지 않음) */}
                    {myClubs.length > 0 && (
                      <span className={`${styles.subLine} ${styles.underClub}`}>
                        <ClubText clubs={myClubs} />
                      </span>
                    )}
                    {s.note && <span className={`${styles.subLine} ${styles.underClub}`}>{s.note}</span>}
                    {(s.email || s.senAccount) && (
                      <span className={`${styles.subLine} ${styles.underAcct}`}>
                        {s.email && <AccountText v={s.email} />}
                        {s.email && s.senAccount && <br />}
                        {s.senAccount && <AccountText v={s.senAccount} />}
                      </span>
                    )}
                  </td>
                  <td className={`${styles.foldAcct} ${styles.acctCell}`}>{s.email ? <AccountText v={s.email} /> : <span className={styles.muted}>—</span>}</td>
                  {anySen && <td className={`${styles.foldAcct} ${styles.senCell}`}>{s.senAccount ? <AccountText v={s.senAccount} /> : <span className={styles.muted}>{BLANK_CELL}</span>}</td>}
                  {anyBirth && <td>{s.birth || <span className={styles.muted}>—</span>}</td>}
                  {anyPhone && <td style={{ whiteSpace: 'nowrap' }}>{s.phone ? <a href={telHref(s.phone)}>{s.phone}</a> : <span className={styles.muted}>—</span>}</td>}
                  {anyParent && (
                    <td style={{ whiteSpace: 'nowrap' }}>{s.parentPhone ? <a href={telHref(s.parentPhone)}>{s.parentPhone}</a> : <span className={styles.muted}>—</span>}</td>
                  )}
                  <td className={`${styles.foldClub} ${styles.clubCell}`}>{myClubs.length ? <ClubText clubs={myClubs} /> : <span className={styles.muted}>—</span>}</td>
                  {has && <td className={`${styles.foldClub} ${styles.noteCell}`}>{s.note}</td>}
                  {(has || canEdit) && (
                    <td>
                      <div className={styles.rowActs}>
                        {has && (
                          <button type="button" className={styles.linkBtn} onClick={() => setCounsel(s)} disabled={!n && !!stuck && stuck.counsel} title={stuck && stuck.counsel ? STUCK_SHORT : undefined}>
                            📝 {n ? `${n}건` : '쓰기'}
                          </button>
                        )}
                        {canEdit &&
                          (s.mismatch ? (
                            <span className={styles.muted}>관리자 확인 필요</span>
                          ) : (
                            <button type="button" className={styles.linkBtn} onClick={() => setEdit(s)} disabled={!!stuck && stuck.students} title={stuck && stuck.students ? STUCK_SHORT : undefined}>
                              ✏️ 고치기
                            </button>
                          ))}
                      </div>
                    </td>
                  )}
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
      </PhotoContext.Provider>
      {edit && editNow && (
        <EditStudent
          ctx={ctx}
          s={editNow.s || edit}
          renamedFrom={editNow.renamed ? edit.name : undefined}
          gone={!editNow.s}
          onClose={() => setEdit(undefined)}
          onSaved={(t, info) => {
            setEdit(undefined);
            setMsg({ type: info ? MessageBarType.info : MessageBarType.success, text: t });
          }}
        />
      )}
      {counsel && counselNow && (
        <CounselSheet ctx={ctx} s={counselNow.s || counsel} renamedFrom={counselNow.renamed ? counsel.name : undefined} gone={!counselNow.s} onClose={() => setCounsel(undefined)} />
      )}
      {adding && (
        <AddStudent
          ctx={ctx}
          onClose={() => setAdding(false)}
          onSaved={(t) => {
            setAdding(false);
            setMsg({ type: MessageBarType.success, text: t });
          }}
        />
      )}
    </>
  );
}

/**
 * 우리 반 › 학생: 분반 명단과 같은 계정 복사·팀즈 단추(11회차 g4) — MS 계정 복사·센스쿨 계정 복사('; ' 구분, 같은 완료 안내),
 * 팀즈 단체 채팅 열기, 팀에 구성원 넣기(수업 팀만). 빠진 학생(전출 등)·들어올 학생·상세 파일에만 있는 줄은 뺀다(isActive, 알림·채팅과 같음).
 * '학생 넣기·엑셀로 받기' 줄 바로 아래 오른쪽에 두고, 좁은 화면에서는 줄을 바꿔 쌓인다
 */
export function MyClassAccountTools(props: {
  all: IClassStudent[];
  title: string;
  graph: Graph;
  me: Pick<IAppData['me'], 'id' | 'mail' | 'userPrincipalName'>;
  settings: IAppData['settings'];
  onDone: (text: string) => void;
}): React.ReactElement {
  const { title } = props;
  const [showCopy, copyEl] = useCopyFallback();
  const students = React.useMemo(() => props.all.filter(isActive), [props.all]);
  const mails = React.useMemo(() => students.map((s) => s.email), [students]);
  if (!students.length) return <></>;
  const myMail = props.me.mail || props.me.userPrincipalName;
  const ms = mails.filter((x): x is string => !!(x || '').trim()).map((x) => x.trim());
  const sen = senCopy(students);
  const copy = (head: string, text: string, done: string): void => {
    copyText(text)
      .then((ok) => (ok ? props.onDone(done) : showCopy(head, text)))
      .catch(() => showCopy(head, text));
  };
  return (
    <>
      <div className={styles.filterRow} data-class-tools="1" style={{ justifyContent: 'flex-end', marginTop: -2 }}>
        <button
          type="button"
          className={styles.folderBtn}
          disabled={!ms.length}
          title="빠진 학생을 뺀 우리 반 학생의 MS 계정을 세미콜론(;)으로 이어 복사합니다"
          onClick={() => copy(`${title} MS 계정`, ms.join(ACCOUNT_SEP), msCopyDone(ms.length, students.length - ms.length))}
        >
          📋 MS 계정 복사
        </button>
        {sen && (
          <button type="button" className={styles.folderBtn} onClick={() => copy(`${title} 센스쿨 계정`, sen.text, sen.done)}>
            📋 센스쿨 계정 복사
          </button>
        )}
        <GroupChatButtons emails={mails} me={myMail} meId={props.me.id} topic={title} folder graph={props.graph} />
        {!!props.me.id && ms.length > 0 && <TeamAddButton graph={props.graph} emails={mails} myId={props.me.id} title={title} blocked={noStudentTeamIds(props.settings)} feature="myclass" folder />}
      </div>
      <GroupChatNote emails={mails} me={myMail} topic={title} />
      {copyEl}
    </>
  );
}

/** 명단 상태 꼬리표(전입·전출·담임이 뺌 등) */
function RosterTag({ s }: { s: IClassStudent }): React.ReactElement | null {
  const d = (c: IRosterChange): string => (c.date ? ` ${dayLabel(c.date)}` : '');
  const from = (c: IRosterChange): string => (c.src === '학적변동' ? '(학적변동)' : '');
  if (s.left)
    return (
      <span className={`${styles.subLine} ${styles.badText}`}>
        {s.left.src === '담임' ? '반에서 뺌(담임)' : `빠짐: ${s.left.kind}${d(s.left)}${from(s.left)}`}
      </span>
    );
  if (s.coming) return <span className={styles.subLine}>🆕 {s.coming.kind} 예정{d(s.coming)}(그날부터 반 학생)</span>;
  if (s.leaving) return <span className={styles.subLine}>🚚 {s.leaving.kind} 예정{d(s.leaving)}</span>;
  if (s.joined) return <span className={styles.subLine}>🆕 {s.joined.kind}{d(s.joined)}{from(s.joined)}</span>;
  if (s.mark === '유지') return <span className={styles.subLine}>반에 남김(담임)</span>;
  return null;
}

/** 열어 둔 창의 학생이 다시 읽은 목록에서 이름이 바뀌었거나 없어졌을 때 안내(11회차 R11U-2) */
export function ReopenNote({ renamedFrom, gone, name }: { renamedFrom?: string; gone?: boolean; name: string }): React.ReactElement {
  if (gone)
    return (
      <MessageBar messageBarType={MessageBarType.error} isMultiline>
        다시 읽은 학생 정보에서 이 학생을 찾지 못했습니다(다른 곳에서 이름이나 학번이 바뀌었거나 빠졌을 수 있음). 잘못 저장되지 않게 막았으니 이 창을 닫고 표에서 학생을 다시 골라 주세요. 쓰던 내용은 닫기 전에 칸에서 골라 복사해 두세요.
      </MessageBar>
    );
  if (renamedFrom)
    return (
      <MessageBar messageBarType={MessageBarType.warning} isMultiline>
        창을 연 뒤 이 학생의 이름이 &apos;{renamedFrom}&apos;에서 &apos;{name}&apos;(으)로 바뀌었습니다(파일 다시 읽기). 새 이름으로 저장되니 맞는 학생인지 확인해 주세요.
      </MessageBar>
    );
  return <></>;
}

/**
 * 저장을 멈춘 오류(파일이 화면보다 모자람·지울 기록 없음) 아래 '파일 다시 읽기'(R10X-5).
 * 누르면 학생 정보 파일을 다시 읽어 화면 자료를 바꾸고, 결과를 onDone으로 알린다(창은 열어 둔 채)
 */
function ReloadNote({ ctx, err, onDone }: { ctx: IMyClassCtx; err?: string; onDone: (msg: string, ok: boolean) => void }): React.ReactElement {
  const [busy, setBusy] = React.useState(false);
  if (!needsDetailReload(err)) return <></>;
  const run = (): void => {
    setBusy(true);
    ctx
      .refreshDetail()
      .then(() => onDone('학생 정보 파일을 다시 읽었습니다. 목록을 확인한 뒤 다시 해 주세요.', true))
      .catch((e) => onDone(`파일을 다시 읽지 못했습니다(${friendlyError(e)}). 잠시 뒤 다시 눌러 주세요.`, false))
      .finally(() => setBusy(false));
  };
  return (
    <p style={{ margin: '4px 0 8px' }}>
      <Link onClick={run} disabled={busy}>
        {busy ? '파일을 다시 읽는 중...' : '🔄 파일 다시 읽기'}
      </Link>
    </p>
  );
}

/** 담임이 학생 한 명을 직접 넣기(학적변동 엑셀에 아직 없는 전입생 등): 학생 정보 파일에 줄을 더한다 */
function AddStudent(props: { ctx: IMyClassCtx; onClose: () => void; onSaved: (msg: string) => void }): React.ReactElement {
  const { ctx } = props;
  const [num, setNum] = React.useState('');
  const [name, setName] = React.useState('');
  const [email, setEmail] = React.useState('');
  const [busy, setBusy] = React.useState(false);
  useLeaveGuard(busy);
  const [err, setErr] = React.useState<string | undefined>();
  /** '파일 다시 읽기' 뒤 안내(R10X-5) */
  const [okNote, setOkNote] = React.useState<string | undefined>();
  const n = Number(num);
  const okNum = /^\d{1,2}$/.test(num.trim()) && n >= 1;
  const id = okNum ? toStudentId({ grade: ctx.hr.grade, cls: ctx.hr.cls, num: n }) : '';
  // 빠진 학생 번호는 새 전입생이 이어 쓸 수 있다
  const taken = okNum ? ctx.allStudents.find((x) => x.num === n && !x.staleOf && !x.left) : undefined;
  const wasLeft = okNum && !taken ? ctx.allStudents.find((x) => x.num === n && !!x.left) : undefined;
  const badMail = !!email.trim() && !/^[^@\s]+@[^@\s]+$/.test(email.trim());
  const save = async (): Promise<void> => {
    setBusy(true);
    setErr(undefined);
    setOkNote(undefined);
    try {
      // 권한이 없거나 앱이 읽지 못하는 줄이 있으면 저장하지 않음(그 줄이 지워지지 않게, C-2)
      // 화면에 있는 학생·상담 기록이 다시 읽은 파일에 빠져 있으면(방금 저장한 판이 아직 안 읽힘 등) 저장하지 않음
      const latest = await readDetailForSave(ctx.graph, ctx.data.settingsLoc, ctx.year, ctx.hr.grade, ctx.hr.cls, 'students', ctx.detail);
      const s: IClassStudent = { id, grade: ctx.hr.grade, cls: ctx.hr.cls, num: n, name: name.trim(), email: email.trim() || undefined };
      if (latest.state === 'ok' && latest.students.some((x) => x.id === id && x.name.replace(/\s+/g, '') === name.trim().replace(/\s+/g, ''))) throw new Error(`학생 정보 파일에 이미 ${id} ${name.trim()} 학생이 있습니다. 표에서 그 학생의 ✏️ 고치기를 써 주세요.`);
      const list = withStudent({ ...ctx, detail: latest }, s, {});
      // 파일이 아직 없으면 새로 만든다
      await ctx.saveStudents(list, latest.state === 'ok' ? latest.counsels : [], latest);
      audit('myclass', '학생 넣기', 1, `${ctx.hr.grade}-${ctx.hr.cls}`);
      props.onSaved(`${n}번 ${name.trim()} 학생을 우리 반 명단에 넣었습니다.`);
    } catch (e) {
      setErr(friendlyError(e));
    } finally {
      setBusy(false);
    }
  };
  const [close, closeEl] = useSheetClose(!!(name.trim() || email.trim()), props.onClose);
  return (
    <Sheet
      title="➕ 우리 반에 학생 넣기"
      onClose={close}
      busy={busy}
      width={420}
      footer={
        <>
          <button type="button" className={styles.folderBtn} onClick={close} disabled={busy}>
            닫기
          </button>
          <PrimaryButton text={busy ? '저장하는 중...' : '넣기'} onClick={() => save()} disabled={busy || !okNum || !name.trim() || !!taken || badMail} />
        </>
      }
    >
      {err && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline>
          {err}
        </MessageBar>
      )}
      {okNote && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline onDismiss={() => setOkNote(undefined)}>
          {okNote}
        </MessageBar>
      )}
      <ReloadNote ctx={ctx} err={err} onDone={(t, ok) => {
          setErr(ok ? undefined : t);
          setOkNote(ok ? t : undefined);
        }} />
      <p className={styles.muted} style={{ marginTop: 0 }}>
        학적변동 엑셀에 아직 적히지 않은 전입생을 먼저 넣을 때 씁니다. 학적변동에 적히면 그 기록을 따릅니다.
      </p>
      <TextField label="번호" disabled={busy} inputMode="numeric" value={num} onChange={(_, v) => setNum((v || '').replace(/\D/g, '').slice(0, 2))} styles={{ root: { width: 120 } }} />
      {taken && <p className={styles.badText}>{n}번은 이미 {taken.name} 학생의 번호입니다. 다른 번호를 적어 주세요.</p>}
      {okNum && !taken && (
        <p className={styles.muted}>
          학번: {id}
          {wasLeft ? ` (빠진 ${wasLeft.name} 학생의 번호를 이어 씁니다)` : ''}
        </p>
      )}
      <TextField label="이름" disabled={busy} value={name} onChange={(_, v) => setName((v || '').slice(0, 20))} />
      <TextField label="MS 계정(선택)" disabled={busy} value={email} onChange={(_, v) => setEmail((v || '').trim())} placeholder="학교 Microsoft 365 메일 주소" />
      {badMail && <p className={styles.badText}>MS 계정 주소 모양이 아닙니다.</p>}
      <p className={styles.muted}>센스쿨 계정은 관리자가 학기 중 다시 올리기로 넣습니다.</p>
      {closeEl}
    </Sheet>
  );
}

/** 지금 상세 목록에서 이 학생을 바꾼 새 목록(상세에 없던 학생이면 더함) */
function withStudent(ctx: IMyClassCtx, s: IClassStudent, patch: Partial<IStudentDetail>): IStudentDetail[] {
  const base = ctx.detail && ctx.detail.state === 'ok' ? ctx.detail.students.slice() : [];
  const i = base.findIndex((x) => sameStudent(x, s));
  const cur: IStudentDetail =
    i >= 0 ? base[i] : { id: s.id, grade: s.grade, cls: s.cls, num: s.num, name: s.name, email: s.email, birth: s.birth, phone: s.phone, parentPhone: s.parentPhone, note: s.note };
  const next: IStudentDetail = { ...cur, ...patch };
  (Object.keys(next) as (keyof IStudentDetail)[]).forEach((k) => {
    if (next[k] === '' || next[k] === undefined) delete next[k];
  });
  if (i >= 0) base[i] = next;
  else base.push(next);
  return base.sort((a, b) => a.num - b.num);
}

/** 칸 이름 여럿을 '·'로 잇기(조사는 끝 이름에 맞춰 부르는 쪽이 붙인다) */
const editLabels = (keys: StudentEditKey[]): string => keys.map((k) => STUDENT_EDIT_LABEL[k]).join('·');

/** 학생 정보 고치기. onSaved의 info가 참이면 저장하지 않은 알림이라 성공(초록)이 아닌 정보(파란) 막대로 보인다(13회차 R13U-1) */
export function EditStudent(props: {
  ctx: IMyClassCtx;
  s: IClassStudent;
  renamedFrom?: string;
  gone?: boolean;
  onClose: () => void;
  onSaved: (msg: string, info?: boolean) => void;
}): React.ReactElement {
  const { ctx, s } = props;
  // 창을 연 때(또는 마지막으로 맞춘 때)의 값: 저장할 때 바뀐 칸만 고르고, 그사이 다른 곳에서 고친 칸을 덮어쓰지 않게(12회차 R12U-4)
  const openRef = React.useRef<StudentEditValues>(studentEditOf(s));
  const [phone, setPhone] = React.useState(s.phone || '');
  const [parent, setParent] = React.useState(s.parentPhone || '');
  const [note, setNote] = React.useState(s.note || '');
  const [mark, setMark] = React.useState<string>(s.mark || '');
  const [busy, setBusy] = React.useState(false);
  useLeaveGuard(busy);
  const [err, setErr] = React.useState<string | undefined>();
  /** '파일 다시 읽기' 뒤 안내(R10X-5) */
  const [okNote, setOkNote] = React.useState<string | undefined>();
  /** 양쪽에서 고친 칸(다른 곳의 값). 있으면 저장을 멈추고 알린다(R12U-4) */
  const [clash, setClash] = React.useState<{ key: keyof StudentEditValues; theirs: string }[]>([]);
  /** 멈췄을 때 내가 고치지 않아 다른 곳의 값으로 다시 채운 칸(R13U-1: 실제로 채운 칸이 있을 때만 알림) */
  const [filled, setFilled] = React.useState<StudentEditKey[]>([]);
  /** 이 창에서 '양쪽에서 고침'으로 멈춘 적이 있는가(그 뒤 바뀐 칸이 없으면 '이미 저장돼 있음'으로 알림) */
  const clashedRef = React.useRef(false);
  const mineNow = (): StudentEditValues => studentEditOf({ phone, parentPhone: parent, note, mark });
  const setField = (k: keyof StudentEditValues, v: string): void => {
    if (k === 'phone') setPhone(v);
    else if (k === 'parentPhone') setParent(v);
    else if (k === 'note') setNote(v);
    else setMark(v);
  };
  /** 다른 곳의 새 값으로 맞춤: 내가 고치지 않은 칸은 새 값으로 다시 채우고, 고친 칸은 내 값을 둔 채 기준만 새 값으로 */
  const rebase = (fresh: StudentEditValues): StudentEditKey[] => {
    const mine = mineNow();
    const set: StudentEditKey[] = [];
    STUDENT_EDIT_KEYS.forEach((k) => {
      if (mine[k] === openRef.current[k] && fresh[k] !== mine[k]) {
        setField(k, fresh[k]);
        set.push(k);
      }
    });
    openRef.current = fresh;
    return set;
  };
  // '파일 다시 읽기'로 이 학생 값이 바뀌었으면(이름이 바뀐 경우 포함) 고치지 않은 칸을 새 값으로 다시 채운다(R12U-4)
  const freshKey = STUDENT_EDIT_KEYS.map((k) => studentEditOf(s)[k]).join('\u0001');
  React.useEffect(() => {
    const fresh = studentEditOf(s);
    if (STUDENT_EDIT_KEYS.some((k) => fresh[k] !== openRef.current[k])) rebase(fresh);
  }, [freshKey]);
  const save = async (): Promise<void> => {
    setBusy(true);
    setErr(undefined);
    setOkNote(undefined);
    setClash([]);
    setFilled([]);
    try {
      // 저장 직전 최신 파일을 다시 읽어 그사이 다른 기기에서 고친 것을 덮지 않게
      // 권한이 없거나 앱이 읽지 못하는 줄이 있으면 저장하지 않음(C-2)
      const latest = await readDetailForSave(ctx.graph, ctx.data.settingsLoc, ctx.year, ctx.hr.grade, ctx.hr.cls, 'students', ctx.detail);
      const row = latest.state === 'ok' ? latest.students.find((x) => sameStudent(x, s)) : undefined;
      const theirs = row ? studentEditOf(row) : undefined;
      // 내가 바꾼 칸만 저장한다. 같은 칸을 다른 곳에서도 다른 값으로 바꿨으면 아무것도 저장하지 않고 멈춘다(R12U-4)
      const plan = planStudentEdit(openRef.current, mineNow(), theirs);
      if (plan.conflicts.length) {
        setClash(plan.conflicts);
        clashedRef.current = true;
        // 다시 누르면('내 값으로 저장') 내 값으로 저장되게 기준을 파일 값으로 옮기고, 내가 고치지 않은 칸은 파일 값으로 채운다
        if (theirs) setFilled(rebase(theirs));
        return;
      }
      if (!plan.changed.length) {
        // 저장하지 않은 알림은 성공 막대로 보이지 않는다(R13U-1). 멈춘 뒤 다른 곳의 값으로 채웠다면 그 값은 이미 파일에 있다
        props.onSaved(
          clashedRef.current
            ? `${s.name} 학생 정보는 다른 곳에서 고친 값이 이미 저장돼 있어 따로 저장하지 않았습니다.`
            : `${s.name} 학생 정보에서 바뀐 칸이 없어 저장하지 않았습니다.`,
          true
        );
        return;
      }
      // 파일이 아직 없으면 새로 만든다(1.70.0부터 반별 권한을 걸지 않음)
      const fresh: IMyClassCtx = { ...ctx, detail: latest };
      const list = withStudent(fresh, s, plan.patch);
      await ctx.saveStudents(list, latest.state === 'ok' ? latest.counsels : [], latest);
      audit('myclass', '학생 정보 고치기', 1, `${ctx.hr.grade}-${ctx.hr.cls}`);
      props.onSaved(`${s.name} 학생 정보를 저장했습니다.`);
    } catch (e) {
      setErr(friendlyError(e));
    } finally {
      setBusy(false);
    }
  };
  /** 다른 곳에서 고친 값으로 칸 채우기(양쪽에서 고쳤을 때). 내가 고친 다른 칸이 남았으면 저장하라고, 없으면 저장할 것이 없다고 알린다 */
  const takeTheirs = (): void => {
    clash.forEach((c) => setField(c.key, c.theirs));
    const mine = { ...mineNow() };
    clash.forEach((c) => (mine[c.key] = c.theirs));
    const rest = STUDENT_EDIT_KEYS.filter((k) => mine[k] !== openRef.current[k]);
    setClash([]);
    setFilled([]);
    setOkNote(
      rest.length
        ? `다른 곳의 값으로 채웠습니다. 내가 고친 ${editLabels(rest)}${josa(editLabels(rest), '은', '는')} ‘저장’을 눌러야 저장됩니다.`
        : '다른 곳의 값으로 채웠습니다. 그 값은 이미 저장돼 있어 더 저장하지 않아도 됩니다.'
    );
  };
  /** 안내에 보일 값: 명단 칸은 선택지 이름, 빈 칸은 따옴표 없이 '빈칸'(R13U-1) */
  const quoted = (k: StudentEditKey, v: string): string => (k !== 'mark' && !v ? studentEditShown(k, v) : `‘${studentEditShown(k, v)}’`);
  const clashLabels = editLabels(clash.map((c) => c.key));
  // 학생을 찾지 못했으면 칸을 고칠 수 없게 하고, '다시 해 주세요' 안내는 감춘다(빨간 안내 하나만, R12U-5)
  const locked = !!props.gone;
  // 저장이 끝나면 닫히는 창이라, 저장하는 동안 적은 글이 사라지지 않게 칸을 잠근다(R4B-3)
  const fixed = locked || busy;
  const typed = mineNow();
  const [close, closeEl] = useSheetClose(!locked && STUDENT_EDIT_KEYS.some((k) => typed[k] !== openRef.current[k]), props.onClose);
  return (
    <Sheet
      title={`✏️ ${s.num}번 ${s.name}`}
      onClose={close}
      busy={busy}
      width={460}
      footer={
        <>
          <button type="button" className={styles.folderBtn} onClick={close} disabled={busy}>
            닫기
          </button>
          <PrimaryButton text={busy ? '저장하는 중...' : clash.length && !locked ? '내 값으로 저장' : '저장'} onClick={() => save()} disabled={busy || locked} />
        </>
      }
    >
      {err && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline>
          {err}
        </MessageBar>
      )}
      {okNote && !locked && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline onDismiss={() => setOkNote(undefined)}>
          {okNote}
        </MessageBar>
      )}
      <ReloadNote ctx={ctx} err={err} onDone={(t, ok) => {
          setErr(ok ? undefined : t);
          setOkNote(ok ? t : undefined);
        }} />
      <ReopenNote renamedFrom={props.renamedFrom} gone={props.gone} name={s.name} />
      {clash.length > 0 && !locked && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          <div>
            이 창을 연 뒤 다른 곳에서 {clashLabels}{josa(clashLabels, '을', '를')} 고쳐, 덮어쓰지 않도록 아무것도 저장하지 않았습니다.
          </div>
          <ul style={{ margin: '4px 0', paddingLeft: 18 }}>
            {clash.map((c) => (
              <li key={c.key}>
                {STUDENT_EDIT_LABEL[c.key]}: 다른 곳 {quoted(c.key, c.theirs)} · 내 값 {quoted(c.key, mineNow()[c.key])}
              </li>
            ))}
          </ul>
          <div>
            내 값을 쓰려면 ‘내 값으로 저장’을, 다른 곳의 값을 쓰려면 <Link onClick={takeTheirs}>다른 곳의 값으로 칸 채우기</Link>를 눌러 주세요.
          </div>
          {filled.length > 0 && (
            <div>
              내가 고치지 않은 {editLabels(filled)}{josa(editLabels(filled), '은', '는')} 다른 곳의 값으로 채웠습니다.
            </div>
          )}
        </MessageBar>
      )}
      <TextField label="MS 계정" value={s.email || BLANK_CELL} readOnly borderless />
      {!!s.senAccount && <TextField label="센스쿨 계정" value={s.senAccount} readOnly borderless />}
      {/* 잠긴 글 칸은 disabled가 아니라 readOnly(쓰던 글을 골라 복사할 수 있게, R14C-4). 화면 읽기에는 aria-disabled로 잠김을 알리고 저장 단추만 막는다 */}
      <TextField label="학생 전화" value={phone} readOnly={fixed} aria-disabled={fixed || undefined} onChange={(_, v) => setPhone(v || '')} placeholder={locked ? undefined : '010-0000-0000'} styles={locked ? lockedFieldStyles : undefined} />
      <TextField label="보호자 전화" value={parent} readOnly={fixed} aria-disabled={fixed || undefined} onChange={(_, v) => setParent(v || '')} placeholder={locked ? undefined : '010-0000-0000'} styles={locked ? lockedFieldStyles : undefined} />
      <TextField label="비고" value={note} readOnly={fixed} aria-disabled={fixed || undefined} onChange={(_, v) => setNote((v || '').slice(0, 200))} multiline autoAdjustHeight styles={locked ? lockedFieldStyles : undefined} />
      <fieldset disabled={fixed} style={{ marginTop: 10, border: 0, padding: 0, minWidth: 0 }}>
        {/* 묶음 이름을 legend로(화면 읽기에서 이름 없는 묶음이 되지 않게, R13U-6) */}
        <legend className={styles.sectionTitle} style={{ padding: 0 }}>
          우리 반 명단
        </legend>
        <Segment
          items={STUDENT_MARK_CHOICES}
          value={mark}
          onChange={setMark}
        />
        <p className={styles.muted} style={{ margin: '4px 0 0' }}>
          보통은 학적변동 엑셀의 전입·전출을 따릅니다. 엑셀에 아직 없거나 잘못 적혀 있을 때만 직접 정해 주세요. 빠진 학생은 출결 알림·채팅 받는 사람에서 빠집니다.
        </p>
      </fieldset>
      <p className={styles.muted}>MS 계정·센스쿨 계정·생년월일은 관리자가 올린 명단을 따릅니다.</p>
      {closeEl}
    </Sheet>
  );
}

function CounselSheet(props: { ctx: IMyClassCtx; s: IClassStudent; renamedFrom?: string; gone?: boolean; onClose: () => void }): React.ReactElement {
  const { ctx, s } = props;
  const loading = !ctx.detail;
  const all = ctx.detail && ctx.detail.state === 'ok' ? ctx.detail.counsels : [];
  const mine = all.filter((c) => counselOf(c, s));
  const stuckNow = detailStuck(ctx.detail);
  const counselStuck = !!stuckNow && stuckNow.counsel;
  const [date, setDate] = React.useState(isoDate());
  const [kind, setKind] = React.useState(COUNSEL_KINDS[0]);
  const [text, setText] = React.useState('');
  const [busy, setBusy] = React.useState(false);
  useLeaveGuard(busy);
  // 단추를 빨리 두 번 눌러도(화면이 busy로 다시 그려지기 전) 저장이 겹치지 않게
  const busyRef = React.useRef(false);
  const [err, setErr] = React.useState<string | undefined>();
  /** '파일 다시 읽기' 뒤 안내(R10X-5) */
  const [okNote, setOkNote] = React.useState<string | undefined>();
  const [ask, askEl] = useConfirm();
  const [close, closeEl] = useSheetClose(!!text.trim(), props.onClose);
  const write = async (fn: (latest: ICounsel[]) => ICounsel[], what: string, removing?: ICounsel): Promise<void> => {
    if (busyRef.current) {
      // 확인 창 뒤에 앞 저장이 아직 끝나지 않은 드문 경우도 화면에 알린다(R10X-13)
      const busyMsg = '앞의 저장이 끝나지 않았습니다. 잠시 뒤 다시 해 주세요.';
      setErr(busyMsg);
      throw new Error(busyMsg);
    }
    busyRef.current = true;
    setBusy(true);
    setErr(undefined);
    setOkNote(undefined);
    try {
      // 상담 시트에 앱이 읽지 못하는 줄이 있으면 저장하지 않음(C-2). 학생 시트는 읽은 그대로 다시 쓰므로 학생 줄 문제로는 막지 않는다(R1F-17)
      // 화면에 있는 기록(방금 쓴 것 포함)이 다시 읽은 파일에 빠져 있으면 저장하지 않음(옛 판을 받아 덮어써 기록이 사라지지 않게, 2.4.0 신고)
      // 지우기는 지울 기록도 넘긴다: 끝내 빠진 것이 그 기록뿐이면 '이미 지웠을 수 있음'으로 멈춘다(11회차 R11C-2, 이때도 아무것도 쓰지 않음)
      const latest = await readDetailForSave(ctx.graph, ctx.data.settingsLoc, ctx.year, ctx.hr.grade, ctx.hr.cls, 'counsel', ctx.detail, undefined, removing);
      if (latest.state !== 'ok') throw new Error('학생 정보 파일을 열지 못해 상담 기록을 저장하지 못했습니다.');
      await ctx.saveStudents(latest.students, fn(latest.counsels), latest, true);
      audit('myclass', what, 1, `${ctx.hr.grade}-${ctx.hr.cls}`);
    } catch (e) {
      setErr(friendlyError(e));
      throw e;
    } finally {
      // 이 저장이 잠근 것을 푼다(잠근 동안 다른 저장은 시작하지 않음)
      // eslint-disable-next-line require-atomic-updates
      busyRef.current = false;
      setBusy(false);
    }
  };
  const add = async (): Promise<void> => {
    if (!text.trim()) return;
    // 붙여 넣은 제어 문자는 저장 전에 뺀다(파일에는 남지 않아 다음 저장이 멈추던 것, 11회차 R11F-10)
    const c: ICounsel = { date, id: s.id, name: s.name, kind, text: cleanCellText(text.trim()), by: ctx.myName };
    await write((l) => [c].concat(l), '상담 기록 쓰기')
      // 저장하는 동안 이어 적은 글만 남긴다(R4B-3)
      .then(() => setText((t) => restText(t, text)))
      .catch(() => undefined);
  };
  const remove = async (c: ICounsel): Promise<void> => {
    if (busyRef.current) return;
    if (!(await ask('이 상담 기록을 지웁니다.\n• 지운 기록은 되살릴 수 없습니다.', '지우기'))) return;
    // 같은 기록이 둘 있어도 하나만 지운다. 파일에 그 기록이 없으면 아무것도 지우지 않고 알린다
    await write((l) => {
      const next = removeOneCounsel(l, c);
      if (!next) throw new Error(COUNSEL_GONE_STOP);
      return next;
    }, '상담 기록 지우기', c).catch(() => undefined);
  };
  return (
    <Sheet title={`📝 ${s.num}번 ${s.name} 상담 기록`} onClose={close} busy={busy} width={620}>
      {askEl}
      {closeEl}
      <p className={styles.muted} style={{ marginTop: 0 }}>
        상담 기록은 우리 반 학생 정보 파일(앱 설정 폴더)에 저장됩니다.
      </p>
      {err && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline>
          {err}
        </MessageBar>
      )}
      {okNote && !props.gone && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline onDismiss={() => setOkNote(undefined)}>
          {okNote}
        </MessageBar>
      )}
      <ReloadNote ctx={ctx} err={err} onDone={(t, ok) => {
          setErr(ok ? undefined : t);
          setOkNote(ok ? t : undefined);
        }} />
      <ReopenNote renamedFrom={props.renamedFrom} gone={props.gone} name={s.name} />
      <div className={styles.filterRow} style={{ alignItems: 'flex-end' }}>
        <TextField label="날짜" type="date" value={date} readOnly={!!props.gone} aria-disabled={!!props.gone || undefined} onChange={(_, v) => setDate(v || isoDate())} styles={props.gone ? (p) => ({ ...lockedFieldStyles(p), root: { width: 160 } }) : { root: { width: 160 } }} />
        <AppComboBox label="구분" disabled={!!props.gone} selectedKey={kind} options={COUNSEL_KINDS.map((k) => ({ key: k, text: k }))} onChange={(_, o) => o && setKind(String(o.key))} styles={{ root: { width: 140 } }} />
      </div>
      {/* 학생을 못 찾아도 써 둔 내용을 복사해 갈 수 있게 readOnly(R14C-4). 기록 더하기 단추만 막는다 */}
      <TextField label="내용" multiline rows={4} value={text} readOnly={!!props.gone} aria-disabled={!!props.gone || undefined} onChange={(_, v) => setText((v || '').slice(0, 2000))} styles={props.gone ? lockedFieldStyles : undefined} />
      <div style={{ marginTop: 8 }}>
        <PrimaryButton text={busy ? '저장하는 중...' : '기록 더하기'} disabled={busy || loading || !text.trim() || counselStuck || !!props.gone} onClick={() => add()} />
        {counselStuck && <p className={styles.badText}>{STUCK_SHORT} 위 안내의 줄을 고친 뒤 다시 불러와 주세요.</p>}
      </div>
      {loading && <Spinner size={SpinnerSize.small} label="학생 정보 파일을 불러오는 중..." labelPosition="right" styles={{ root: { justifyContent: 'flex-start', margin: '8px 0' } }} />}
      {!loading && <h4 className={styles.mySetHead}>지난 기록 {mine.length}건</h4>}
      {!loading && mine.length === 0 && <p className={styles.muted}>아직 기록이 없습니다.</p>}
      {mine.map((c, i) => (
        <div key={i} className={styles.section} style={{ padding: '8px 12px', marginBottom: 6 }}>
          <div style={{ display: 'flex', flexWrap: 'wrap', alignItems: 'center', gap: 8 }}>
            <b>{dayLabel(c.date)}</b>
            <span className={styles.tag}>{c.kind || '기타'}</span>
            <span className={styles.muted}>{c.by}</span>
            <span className={styles.spacer} />
            <button type="button" className={`${styles.folderBtn} ${styles.dangerLink}`} onClick={() => remove(c)} disabled={busy || counselStuck || !!props.gone}>
              🗑 지우기
            </button>
          </div>
          <div style={{ whiteSpace: 'pre-wrap', marginTop: 4 }}>{c.text}</div>
        </div>
      ))}
    </Sheet>
  );
}

// ---------------------------------------------------------------- 수강·선생님

function TeachersTab({ ctx, onChat }: { ctx: IMyClassCtx; onChat: () => void }): React.ReactElement {
  const { tt, students, clubs, hr } = ctx;
  const [view, setView] = React.useState<'teacher' | 'student'>('teacher');
  const [sid, setSid] = React.useState<string | undefined>();
  const list = ctx.classList;
  const nameOf = (id: string): string => {
    const s = students.find((x) => x.id === id);
    return s ? `${s.num} ${s.name}` : id;
  };
  const sel = sid ? students.find((s) => s.id === sid) : undefined;
  return (
    <>
      <SchedNote ctx={ctx} />
      {!tt && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          수업 명단(담당 수업·수강)을 읽지 못해 수업 선생님을 알 수 없습니다. {ctx.data.timetableError}
        </MessageBar>
      )}
      {ctx.clubErr && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          동아리 목록·편성을 읽지 못해 동아리 선생님이 빠졌습니다. {ctx.clubErr} <Link onClick={ctx.retry}>다시 시도</Link>
        </MessageBar>
      )}
      {clubs.length === 0 && !ctx.clubErr && (
        <p className={styles.muted} style={{ marginTop: 0 }}>
          동아리가 아직 정해지지 않았습니다({FILE_LABEL.roster} &apos;학생&apos; 시트 동아리 칸이 비어 있음). 관리자가 동아리를 넣으면 동아리 선생님도 보입니다.
        </p>
      )}
      <div className={styles.filterRow}>
        <Segment
          items={[
            { key: 'teacher', text: '🧑‍🏫 선생님별' },
            { key: 'student', text: '🎒 학생별' }
          ]}
          value={view}
          onChange={setView}
        />
        <span className={styles.spacer} />
        <button type="button" className={styles.folderBtn} onClick={onChat}>
          💬 선생님께 채팅
        </button>
      </div>
      {view === 'teacher' && (
        <div className={styles.tableWrap}>
          <table className={styles.table}>
            <thead>
              <tr>
                <th>선생님</th>
                <th>맡은 수업·동아리</th>
                <th>우리 반 학생</th>
              </tr>
            </thead>
            <tbody>
              {list.map((t) => (
                <tr key={`${t.name}|${t.email || ''}`}>
                  <td style={{ whiteSpace: 'nowrap' }}>
                    <b>{t.name}</b>
                  </td>
                  <td>
                    {t.duties.map((d, i) => (
                      <div key={i}>
                        {d.kind === 'club' ? '🎨 ' : ''}
                        <b>{d.subject}</b> <span className={styles.muted}>{d.label}</span>
                      </div>
                    ))}
                  </td>
                  <td>
                    {t.duties.map((d, i) => (
                      <div key={i}>
                        <b>{d.students.length}명</b>{' '}
                        <span className={styles.muted} style={{ fontSize: 12 }}>
                          {d.students.length === students.length
                            ? '(반 전체)'
                            : d.students.map((id, j) => (
                                <React.Fragment key={id}>
                                  {j > 0 && ', '}
                                  <span style={{ whiteSpace: 'nowrap' }}>{nameOf(id)}</span>
                                </React.Fragment>
                              ))}
                        </span>
                      </div>
                    ))}
                  </td>
                </tr>
              ))}
              {list.length === 0 && (
                <tr>
                  <td colSpan={3} className={styles.muted}>
                    우리 반 학생이 듣는 수업을 찾지 못했습니다.
                  </td>
                </tr>
              )}
            </tbody>
          </table>
        </div>
      )}
      {view === 'student' && (
        <>
          <div className={styles.pickChips}>
            {students.map((s) => (
              <button key={s.id} type="button" className={sid === s.id ? styles.pickOn : ''} onClick={() => setSid(s.id)}>
                <span className={styles.pickId}>{s.num}</span> {s.name}
              </button>
            ))}
          </div>
          {!sel && <p className={styles.muted}>학생을 누르면 그 학생이 듣는 수업과 선생님이 나옵니다.</p>}
          {sel && (
            <div className={styles.personCard}>
              <div className={styles.personName}>
                {sel.name} <span className={styles.muted}>{sel.id}</span>
              </div>
              <div className={styles.tableWrap}>
                <table className={styles.table}>
                  <thead>
                    <tr>
                      <th>블록</th>
                      <th>과목·동아리</th>
                      <th>선생님</th>
                      <th className={styles.hideSm}>강의실</th>
                    </tr>
                  </thead>
                  <tbody>
                    {studentLines(tt, sel, clubs).length === 0 && (
                      <tr>
                        <td colSpan={4} className={styles.muted}>
                          수강 명단에 이 학생 수업이 없거나 번호나 이름이 다릅니다(1학년·전입생은 반 시간표를 보세요).
                        </td>
                      </tr>
                    )}
                    {studentLines(tt, sel, clubs).map((l, i) => (
                      <tr key={i}>
                        <td>{l.kind === 'club' ? '🎨 동아리' : l.course ? <BlockBadge block={l.course.block} /> : ''}</td>
                        <td>
                          <b>{l.subject}</b> {l.kind === 'subject' && l.course && l.course.block !== COMMON_BLOCK && <span className={styles.muted}>{l.label}</span>}
                        </td>
                        <td>{l.teacher || <span className={styles.muted}>—</span>}</td>
                        <td className={`${styles.hideSm} ${styles.muted}`}>{l.room}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}
        </>
      )}
      <p className={styles.muted}>
        {hr.grade}학년 {hr.cls}반 학생 {students.length}명 기준입니다. 수업 정보는 통합 자료의 담당 수업·수강을 따르고, 편성에 없는 학생(1학년·전입생)은 반 시간표로 채웁니다.
      </p>
    </>
  );
}

// ---------------------------------------------------------------- 채팅 보내기(선생님·학생)

/** 밖으로 내는 것은 동작 시험용(maybeResend 시험) */
export function ChatTab({ ctx }: { ctx: IMyClassCtx }): React.ReactElement {
  const { data, graph, students, hr } = ctx;
  const [target, setTarget] = React.useState<'teacher' | 'student' | 'direct'>('teacher');
  const [off, setOff] = React.useState<{ [k: string]: boolean }>({});
  const [text, setText] = React.useState('');
  const [busy, setBusy] = React.useState<string | undefined>();
  const [result, setResult] = React.useState<{ type: MessageBarType; text: string } | undefined>();
  // 보내는 동안 창을 닫으려 하면 한 번 묻는다(C-8)
  useLeaveGuard(!!busy, 'classChat');
  // 적던 글은 다른 탭·처음 화면으로 가면 사라진다(R3I-2). 받는 분 종류나 반을 바꾸는 것으로는 남아 묻지 않는다
  useLeaveGuard(!!text.trim() && 'dirty', CHAT_TEXT);
  const [ask, askEl] = useConfirm();
  // 보내는 중에 받는 분 종류를 바꾸면 못 보낸 분 안내가, 1:1 대화를 떠나면 쓰던 글이 사라진다
  const [stay, stayEl] = useStay([CHAT_TEXT]);
  React.useEffect(() => {
    ctx.needTeachers();
  }, []);
  const tlist = ctx.classList;
  const hom = React.useMemo(() => appHomonyms(data, ctx.teacherNames), [data, ctx.teacherNames]);
  const names = React.useMemo(() => appTeacherNames(data).concat(ctx.teacherNames), [data, ctx.teacherNames]);
  const links = homonymLinks(data.settings);
  const myMail = (data.me.mail || data.me.userPrincipalName || '').toLowerCase();
  // 이 글로 이미 받은 계정(일부 실패 뒤 다시 누르면 못 받은 분께만)
  const [sentTo, setSentTo] = React.useState<{ [k: string]: boolean }>({});
  /** 응답이 끊겨 이미 받았을 수 있는 계정(다시 보내기 전에 묻는다, R3G-1) */
  const [maybeTo, setMaybeTo] = React.useState<{ [k: string]: boolean }>({});
  React.useEffect(() => {
    setSentTo({});
    setMaybeTo({});
  }, [text, hr.grade, hr.cls]);
  const resolved = tlist.map((t) => ({
    t,
    r: ctx.teachers ? resolveTeacher(t.name, t.email, { teachers: ctx.teachers, hom, names, homerooms: data.homerooms, links, allowShared: true }) : undefined
  }));
  const tKey = (n: string, e?: string): string => `t|${(e || n).toLowerCase()}`;
  const sKey = (id: string): string => `s|${id}`;
  const chosenT = resolved.filter((x) => !off[tKey(x.t.name, x.t.email)] && x.r && x.r.list.length);
  const chosenS = students.filter((s) => !off[sKey(s.id)] && !!s.email);
  // 받는 계정(본인·겹친 계정 빼고)
  const tAccounts: { id: string; name: string }[] = [];
  chosenT.forEach((x) =>
    x.r!.list.forEach((t) => t.email.toLowerCase() !== myMail && t.id !== data.me.id && !sentTo[`t|${t.id}`] && !tAccounts.some((y) => y.id === t.id) && tAccounts.push({ id: t.id, name: t.name }))
  );
  const sList = chosenS.filter((s) => !sentTo[`s|${s.id}`]);
  const count = target === 'teacher' ? tAccounts.length : sList.length;
  const setAll = (on: boolean): void => {
    const next = { ...off };
    if (target === 'teacher') tlist.forEach((t) => (next[tKey(t.name, t.email)] = !on));
    else students.forEach((s) => (next[sKey(s.id)] = !on));
    setOff(next);
  };
  const chatHtml = `${textHtml(text)}<br><br><i>※ ${hr.grade}학년 ${hr.cls}반 담임 ${escHtml(ctx.myName)} 선생님이 ${escHtml(ctx.appName)} 앱으로 보낸 메시지입니다.</i>`;
  const send = async (): Promise<void> => {
    if (!text.trim() || !count) return;
    const who = target === 'teacher' ? tAccounts.map((t) => t.name) : sList.map((s) => `${s.num} ${s.name}`);
    const unsure = target === 'teacher' ? tAccounts.filter((t) => maybeTo[`t|${t.id}`]).map((t) => t.name) : sList.filter((s) => maybeTo[`s|${s.id}`]).map((s) => s.name);
    const whoText = `${who.slice(0, 50).join(', ')}${who.length > 50 ? ` 외 ${who.length - 50}명` : ''}`;
    if (!(await ask(`${target === 'teacher' ? '선생님' : '학생'} ${count}명에게 1:1 채팅을 보냅니다.\n• 받는 분: ${whoText}\n• 한 명씩 따로 보내며, 보낸 뒤에는 되돌릴 수 없습니다.${unsure.length ? `\n• ⚠ ${maybeAskText(unsure, target === 'teacher' ? undefined : ' 학생')}` : ''}`, unsure.length ? '그래도 보내기' : '채팅 보내기'))) return;
    setBusy('보내는 중...');
    setResult(undefined);
    const html = chatHtml;
    let ok = 0;
    const failed: string[] = [];
    let cut = unsure.length > 0;
    /** 못 보낸 까닭. 메시지를 보내다 끊겼으면 '이미 받았을 수 있음'으로 적어 둔다 */
    const failText = (k: string, e: unknown, posting: boolean): string => {
      if (posting && mayHaveArrived(e)) {
        cut = true;
        setMaybeTo((cur) => ({ ...cur, [k]: true }));
      }
      return posting ? chatFailText(e) : friendlyError(e);
    };
    if (target === 'teacher') {
      for (const t of tAccounts) {
        setBusy(`보내는 중... (${ok + failed.length + 1}/${count})`);
        try {
          await graph.sendOneOnOne(data.me.id, t.id, html);
          setSentTo((cur) => ({ ...cur, [`t|${t.id}`]: true }));
          ok++;
        } catch (e) {
          failed.push(`${t.name}(${failText(`t|${t.id}`, e, true)})`);
        }
      }
    } else {
      for (const s of sList) {
        setBusy(`보내는 중... (${ok + failed.length + 1}/${count})`);
        let posting = false;
        try {
          const u = await graph.findUser(s.email);
          if (!u) throw new Error('계정을 찾지 못함');
          posting = true;
          await graph.sendOneOnOne(data.me.id, u.id, html);
          setSentTo((cur) => ({ ...cur, [`s|${s.id}`]: true }));
          ok++;
        } catch (e) {
          failed.push(`${s.name}(${failText(`s|${s.id}`, e, posting)})`);
        }
      }
    }
    audit('myclass', target === 'teacher' ? '선생님께 채팅' : '학생에게 채팅', ok, `${hr.grade}-${hr.cls}`);
    setBusy(undefined);
    setResult(
      failed.length
        ? { type: MessageBarType.warning, text: `${ok}명께 보냈습니다. 보내지 못한 분: ${failed.join(', ')}. 그대로 다시 누르면 못 받은 분께만 갑니다.${cut ? ' 이미 갔을 수 있는 분은 Teams 채팅에서 확인해, 받았으면 체크를 빼고 눌러 주세요.' : ''}` }
        : { type: MessageBarType.success, text: `${ok}명께 1:1 채팅으로 보냈습니다.` }
    );
    if (!failed.length) setText('');
  };
  return (
    <>
      {askEl}
      {stayEl}
      <div className={styles.filterRow}>
        <Segment<'teacher' | 'student' | 'direct'>
          items={[
            { key: 'teacher', text: '🧑‍🏫 우리 반 선생님' },
            { key: 'student', text: '🎒 우리 반 학생' },
            { key: 'direct', text: '💬 학생과 1:1 대화' }
          ]}
          value={target}
          onChange={(v) =>
            stay(() => {
              setTarget(v);
              setResult(undefined);
            })
          }
        />
      </div>
      {target === 'direct' ? (
        <MyClassDirect ctx={ctx} />
      ) : (
        <>
      <div className={styles.row} style={{ alignItems: 'center', gap: 12, marginTop: 8, flexWrap: 'nowrap' }}>
        <b style={{ whiteSpace: 'nowrap' }}>받는 분</b>
        <span className={styles.spacer} />
        <span className={styles.row} style={{ gap: 12, flexWrap: 'nowrap', whiteSpace: 'nowrap' }}>
          <button type="button" className={styles.linkBtn} onClick={() => setAll(true)}>
            모두 고르기
          </button>
          <button type="button" className={styles.linkBtn} onClick={() => setAll(false)}>
            모두 빼기
          </button>
        </span>
      </div>
      {target === 'teacher' && <SchedNote ctx={ctx} />}
      {target === 'teacher' && !ctx.teachers && !ctx.teacherErr && <Spinner size={SpinnerSize.small} label="선생님 계정을 찾는 중..." />}
      {target === 'teacher' && ctx.teacherErr && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline>
          선생님 계정 목록을 읽지 못했습니다. {ctx.teacherErr} <Link onClick={ctx.needTeachers}>다시 시도</Link>
        </MessageBar>
      )}
      <div className={styles.enPending}>
        {target === 'teacher' &&
          ctx.teachers &&
          resolved.map(({ t, r }) => {
            const k = tKey(t.name, t.email);
            const can = !!r && r.list.length > 0;
            return (
              <label key={k} className={styles.enCheck} style={{ flexWrap: 'wrap' }}>
                <input type="checkbox" checked={can && !off[k]} disabled={!can} onChange={(e) => setOff({ ...off, [k]: !e.target.checked })} />
                {t.name}{' '}
                <span className={styles.muted}>
                  · {t.duties.map((d) => d.subject).filter((x, i, a) => a.indexOf(x) === i).join(', ')}
                  {r && r.state !== 'ok' ? ` (${RESOLVE_NOTE[r.state]})` : ''}
                </span>
              </label>
            );
          })}
        {target === 'student' &&
          students.map((s) => (
            <label key={s.id} className={styles.enCheck}>
              <input type="checkbox" checked={!!s.email && !off[sKey(s.id)]} disabled={!s.email} onChange={(e) => setOff({ ...off, [sKey(s.id)]: !e.target.checked })} />
              {s.num} {s.name}
              {!s.email && <span className={styles.muted}> ({ctx.acctNote(s)})</span>}
            </label>
          ))}
      </div>
      <TextField label="메시지" multiline rows={5} disabled={!!busy} value={text} onChange={(_, v) => setText((v || '').slice(0, 4000))} placeholder="예: 다음 주 화요일 방과 후에 상담이 있습니다. 시간 되는 분은 답장 주세요." />
      {!text.trim() && <p className={styles.muted}>메시지를 적으면 미리 보기가 나오고 보내기 단추가 켜집니다.</p>}
      {text.trim() && count > 0 && (
        <ChatPreview
          from={ctx.myName}
          same
          student={target === 'student'}
          items={(target === 'teacher' ? tAccounts.map((t) => ({ key: t.id, name: t.name })) : sList.map((x) => ({ key: x.id, name: x.name }))).map((x) => ({ ...x, html: chatHtml }))}
          title="보낼 채팅 미리 보기"
        />
      )}
      {target === 'student' && <p className={styles.muted}>학생 계정으로 Teams 1:1 채팅이 갑니다. 보호자는 학교 계정이 없어 Teams로는 보낼 수 없습니다.</p>}
      {result && (
        <MessageBar messageBarType={result.type} isMultiline onDismiss={() => setResult(undefined)}>
          {result.text}
        </MessageBar>
      )}
      <div style={{ marginTop: 8 }}>
        <PrimaryButton text={busy || `💬 ${count}명에게 채팅 보내기`} disabled={!!busy || !text.trim() || !count || (target === 'teacher' && !ctx.sched && !ctx.schedErr)} onClick={() => send()} />
      </div>
        </>
      )}
    </>
  );
}

/** 시험용 */
export const MyClassViewParts = { ChatTab, CounselSheet };
