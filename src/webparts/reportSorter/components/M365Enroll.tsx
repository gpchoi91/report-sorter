import * as React from 'react';
import { Checkbox, ChoiceGroup, DefaultButton, Dropdown, MessageBar, MessageBarType, PrimaryButton, ProgressIndicator, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { useLeaveGuard } from './useLeaveGuard';
import { Graph, friendlyError } from '../services/graph';
import { IAppData } from '../services/config';
import { audit } from '../services/audit';
import { currentSchoolYear } from '../services/classify';
import { IN_KINDS, loadEnrollTodoRows, parseId, studentId } from '../services/enrollment';
import { IPrimaryPassword, convertLegacyPrimaryPassword, legacyPwFailText, loadPrimaryPasswordInfo, savePrimaryPassword } from '../services/primaryPassword';
import { IEnrollMark, IEnrollMarks, ignoredAliases, loadEnrollMarks, setBlockedManual, setEnrollMark, updateBlockedSeen } from '../services/enrollMarks';
import { useConfirm } from './Confirm';
import { DetailText } from './ViewBoundary';
import { readJson } from '../services/store';
import { ITaskConfig, TASK_FILE } from '../services/graphRunner';
import { clearEnrollTodoCache } from './EnrollTodoBox';
import { classOfGroupName, idOfUpn, isStudentUpn, skuName, splitKoreanName } from '../services/studentAccounts';
import { checkPassword } from '../services/classPassword';
import {
  ICApplyResult,
  ICGroup,
  ICRun,
  ICUser,
  INewUser,
  INewUserOpts,
  createCenterUsers,
  ensureCenterScopes,
  exchangeMemberScript,
  groupBlockReason,
  isMailOnlyGroup,
  licenseGroupsFor,
  loadGroupUserIds,
  newUserProblems
} from '../services/m365Center';
import {
  DELETE_WAIT_DAYS,
  EA_ACTION_TEXT,
  EaAction,
  IEaItem,
  IEaRow,
  IRosterCheck,
  classGroup,
  classGroupsToCheck,
  directSkus,
  enrollInIds,
  enrollKeys,
  aliasesOf,
  blockedSeenChanges,
  doneKey,
  enrollTodo,
  latestRows,
  rowItemKey,
  rowWho,
  sameName,
  isClassMail,
  rosterCheck,
  rosterKey,
  studentDomain,
  studentNameFormat,
  studentPrefix,
  studentPrefixNote,
  studentSku
} from '../services/enrollAccounts';
import { ConfirmRun, GroupMulti, IPwSavedBar, PasswordDialog, ScriptBox, Upn, legacyPwBar, pwBarClass, pwSavedBar } from './M365Parts';
import { MailRunBox, runnerUsable, useRunnerConfig } from './MailRun';
import { MailAfterCreate } from './M365MailAfter';
import { IMailOp, groupAllowed, isRunnerGroup } from '../services/exoRunner';
import { ChangeTab, IChangePreset, ITabProps, ResultBox } from './M365CenterView';
import { ClubInput, clubPlaceText, useClubDir } from './ClubInput';
import { cleanClubs } from '../services/clubEdit';
import { clubSaveCountText, clubSaveCounts, clubSaveText, clubSaveTone, editClubs } from '../services/myClassStore';
import { clubRosterOf } from '../services/clubRoster';
import { isNoStudentGroup, studentGroupBlock, studentUpnRe } from '../services/noStudentGroups';
import { ExternalButton } from './ExternalLink';

type Prefill = Omit<IChangePreset, 'n'>;

/** 학적변동 엑셀을 읽지 못해 목록이 빈 때(초록 '다 됨'이 아니라 정보 막대로, 단추 이름은 위 막대와 같게, R5U-10) */
export const EMPTY_AFTER_READ_ERR = "학적변동 목록을 읽지 못해 보일 기록이 없습니다. 위 '다시 시도'를 눌러 주세요.";

interface IProps extends ITabProps {
  graph: Graph;
  app: IAppData;
  runs: ICRun[];
  enrollLink?: string;
  /** 관리자·담당자 메일(대표 비밀번호 폴더 권한) */
  allowed: string[];
  onPrefill: (x: Prefill) => void;
}

interface IEdit {
  local?: string;
  display?: string;
  groupId?: string;
  surname?: string;
  givenName?: string;
}

type PwMode = 'same' | 'custom' | 'random';

/** 위 목록 한 줄(학적변동 엑셀 한 줄, 또는 명단 맞춰 보기에서 찾은 학생) */
interface IListRow {
  no: number;
  key: string;
  row?: IEaRow;
  item?: IEaItem;
  kind: string;
  id: string;
  name: string;
  date: string;
  latest: boolean;
  markKey?: string;
  mark?: IEnrollMark;
  user?: ICUser;
  /** 지난 학년도에서 넘어온 줄이면 그 학년도 */
  year?: number;
}

/**
 * 🔄 학적변동 계정(1.89.0, 1.90.0 새 모양): 위에는 학적변동 목록(번호·고르기·할 일·이미 처리함),
 * 아래에는 고른 학생에 맞는 칸(계정 만들기 / 막기·풀기·삭제)이 채워진다. 칸은 모두 고칠 수 있다.
 */
export function EnrollTab(p: IProps): React.ReactElement {
  const { data, app, graph } = p;
  const year = currentSchoolYear();
  const [rows, setRows] = React.useState<IEaRow[] | undefined>();
  const [rowsErr, setRowsErr] = React.useState<string | undefined>();
  /** 학적변동 엑셀 읽기 자체가 실패함(연결 안 됨·시트 없음과 구별) */
  const [rowsFailed, setRowsFailed] = React.useState(false);
  const [readN, setReadN] = React.useState(0);
  const [prevErr, setPrevErr] = React.useState<string | undefined>();
  React.useEffect(() => {
    let live = true;
    setRowsErr(undefined);
    setRowsFailed(false);
    setPrevErr(undefined);
    if (!p.enrollLink) {
      setRows([]);
      setRowsErr('학적변동 엑셀이 연결되어 있지 않습니다. ⚙️ 관리 › 파일·연결에서 학적변동 엑셀을 연결하면 전입·전출 학생이 여기에 저절로 뜹니다. 아래 「학생 명단과 맞춰 보기」는 그대로 쓸 수 있습니다.');
      return;
    }
    // 올해 시트 + 지난 학년도의 전출·자퇴·휴학(막기·삭제가 남은 것만 할 일로, 1.90.1)
    loadEnrollTodoRows(graph, p.enrollLink, year)
      .then((r) => {
        if (!live) return;
        setRows(r.rows);
        setPrevErr(r.prevErr);
        if (r.noSheet) setRowsErr(`학적변동 엑셀에 ${year}학년도 시트가 아직 없습니다. 학적변동 기능에서 올해 기록을 시작하면 여기에 뜹니다.${r.rows.length ? ` 지난 ${year - 1}학년도에 남은 로그인 막기·계정 삭제가 있으면 아래에 보입니다.` : ''}`);
      })
      .catch((e) => {
        if (!live) return;
        setRows([]);
        setRowsFailed(true);
        setRowsErr(`학적변동 엑셀을 읽지 못했습니다. ${friendlyError(e)}`);
      });
    return () => {
      live = false;
    };
  }, [graph, p.enrollLink, year, readN]);

  // '이미 처리함' 표시
  const [marks, setMarks] = React.useState<IEnrollMarks['marks'] | undefined>();
  /** 표시 파일에 따로 남긴 막은 날(user id → ISO). 관리센터 기록이 잘려도 30일 삭제 기다림을 지킨다 */
  const [blockedSeen, setBlockedSeen] = React.useState<IEnrollMarks['blocked'] | undefined>();
  /** 관리자가 직접 확인해 넣은 막은 날(넣은 분·때) */
  const [blockedManual, setBlockedManual2] = React.useState<IEnrollMarks['blockedManual']>();
  /** 표시 파일 읽기·저장을 한곳에서: 표시·막은 날·직접 넣은 막은 날 */
  const takeMarks = (m: IEnrollMarks): void => {
    setMarks(m.marks);
    setBlockedSeen(m.blocked || {});
    setBlockedManual2(m.blockedManual);
  };
  /** 막은 날을 표시 파일에 남기지 못함(쓰기 권한 없음·저장 실패) */
  const [blockSaveErr, setBlockSaveErr] = React.useState(false);
  // 실행기와 같은 학생 계정 판정(앱 모양 + 실행기 설정이 더한 모양, R15C-7). 설정을 못 읽으면 앱 모양만
  const [studentPattern, setStudentPattern] = React.useState<string | undefined>();
  React.useEffect(() => {
    let live = true;
    readJson<ITaskConfig>(graph, app.settingsLoc, TASK_FILE)
      .then((t) => live && setStudentPattern(t && typeof t.studentPattern === 'string' ? t.studentPattern : undefined))
      .catch(() => undefined);
    return () => {
      live = false;
    };
  }, [graph, app.settingsLoc]);
  // 앱의 학생 판정 한 곳(noStudentGroups.studentUpnRe, R16C-6)
  const isStudentAlias = React.useMemo(() => {
    const re = studentUpnRe(studentPattern);
    return (upn: string): boolean => re.test(String(upn || '').trim().toLowerCase());
  }, [studentPattern]);
  const [marksErr, setMarksErr] = React.useState<string | undefined>();
  React.useEffect(() => {
    let live = true;
    loadEnrollMarks(graph, app.settingsLoc)
      .then((m) => {
        if (!live) return;
        takeMarks(m);
        setMarksErr(undefined);
      })
      .catch((e) => {
        if (!live) return;
        setMarks({});
        setBlockedSeen(undefined);
        setMarksErr(`'이미 처리함' 표시를 읽지 못했습니다. 처리한 줄이 다시 할 일로 보일 수 있으니 '다시 시도'를 눌러 주세요. ${friendlyError(e)}`);
      });
    return () => {
      live = false;
    };
  }, [graph, app.settingsLoc, readN]);

  const myDomain = (app.me.userPrincipalName || '').split('@')[1] || '';
  const prefix = React.useMemo(() => studentPrefix(data.users, year), [data.users, year]);
  const prefixNote = React.useMemo(() => studentPrefixNote(data.users, year), [data.users, year]);
  const domain = React.useMemo(() => studentDomain(data.users, myDomain), [data.users, myDomain]);
  const nameFormat = React.useMemo(() => studentNameFormat(data.users), [data.users]);
  const aliases = React.useMemo(() => aliasesOf(marks, isStudentAlias), [marks, isStudentAlias]);
  /** 학생 계정 모양이 아니어서 할 일에 쓰지 않는 별칭(파일에는 남아 있음): 관리자가 직접 처리하게 보여 준다 */
  const badAliases = React.useMemo(() => ignoredAliases(marks, (u) => isStudentUpn(u) && isStudentAlias(u)), [marks, isStudentAlias]);
  // 전입생 반 그룹의 실제 회원(메일 그룹도 읽기는 됨): 계정은 있는데 반 그룹에 없으면 '반 그룹 넣기'로 남긴다(1.90.1)
  const [members, setMembers] = React.useState<{ [groupId: string]: string[] | undefined }>({});
  const [memberN, setMemberN] = React.useState(0);
  const [memberBusy, setMemberBusy] = React.useState(false);
  /** 방금 만든 계정(메일 그룹 자동 넣기를 바로 시작) */
  const [autoMail, setAutoMail] = React.useState<string | undefined>();
  const [memberErr, setMemberErr] = React.useState<string[]>([]);
  const usersRef = React.useRef<ICUser[] | undefined>();
  React.useEffect(() => {
    let live = true;
    const ids = rows ? classGroupsToCheck(rows, data.groups) : [];
    // 계정 목록이 바뀌었으면(만들기·바꾸기 뒤) 읽는 동안 회원 확인을 건너뛴다(옛 회원 목록 때문에 방금 넣은 학생이 '반 그룹 넣기'로 깜빡이지 않게).
    // '다시 시도'일 때는 앞 값을 둔 채 읽는다(안내가 닫혔다 열리지 않게)
    if (usersRef.current !== data.users) {
      usersRef.current = data.users;
      setMembers({});
    }
    setMemberErr([]);
    if (!ids.length) {
      setMembers({});
      return;
    }
    setMemberBusy(true);
    Promise.all(ids.map((id) => loadGroupUserIds(data.call, id).then((m) => [id, m] as const, () => [id, undefined] as const)))
      .then((list) => {
        if (!live) return;
        setMembers((old) => {
          const m: { [groupId: string]: string[] | undefined } = {};
          // 읽기에 실패한 그룹은 앞 값을 둔다
          list.forEach(([id, v]) => (m[id] = v || old[id]));
          return m;
        });
        setMemberErr(list.filter(([, v]) => !v).map(([id]) => (data.groupMap[id] ? data.groupMap[id].displayName : id)));
      })
      .catch(() => undefined)
      .then(() => live && setMemberBusy(false))
      .catch(() => undefined);
    return () => {
      live = false;
    };
  }, [rows, data.groups, data.users, memberN]);
  // roster: 학생 시트 비고의 정식 이름으로 적힌 학적변동 줄도 그 학생 계정으로 찾는다(10회차 R10F-6)
  const input = { users: data.users, groups: data.groups, runs: p.runs, prefix, domain, nameFormat, now: Date.now(), test: data.test, aliases, members, blockedSeen, blockedManual, roster: app.students };
  // 표시와 상관없이 모든 할 일(목록에 '직접 처리함'으로 보이게), 할 일 셈은 표시한 것을 뺀다
  const rawItems = React.useMemo(
    () => (rows ? enrollTodo({ ...input, rows }) : []),
    [rows, data.users, data.groups, p.runs, prefix, domain, nameFormat, data.test, aliases, members, blockedSeen, blockedManual, app.students]
  );
  // 막은 날을 표시 파일에 따로 남긴다(관리센터 기록은 최근 것만 남아, 잘리면 막은 날을 잃음). 같은 내용은 한 번만 시도
  const blockSaveTried = React.useRef('');
  React.useEffect(() => {
    if (!blockedSeen || marksErr || !rows) return;
    if (!data.canWrite) {
      // 쓰기 권한이 없으면 막은 날을 남길 수 없다(계속 '막은 날 모름'으로 남음)
      const ch0 = blockedSeenChanges(rawItems, { runs: p.runs, test: data.test, users: data.users, blockedSeen }, new Date().toISOString());
      setBlockSaveErr(Object.keys(ch0.add).length > 0);
      return;
    }
    const ch = blockedSeenChanges(rawItems, { runs: p.runs, test: data.test, users: data.users, blockedSeen }, new Date().toISOString());
    const sig = JSON.stringify([Object.keys(ch.add).sort(), ch.remove.slice().sort()]);
    if ((!Object.keys(ch.add).length && !ch.remove.length) || blockSaveTried.current === sig) return;
    blockSaveTried.current = sig;
    let live = true;
    // 지워진 계정(지금 목록에 없음)의 막은 날도 정리한다. 목록이 덜 읽혔을 수 있어 막은 지 60일이 넘은 것만
    const ids: { [id: string]: boolean } = {};
    data.users.forEach((u) => (ids[u.id] = true));
    const gone = Object.keys(blockedSeen).filter((id) => !ids[id] && Date.now() - Date.parse(blockedSeen[id]) > 60 * 86400e3);
    updateBlockedSeen(graph, app.settingsLoc, ch.add, ch.remove.concat(gone))
      .then((m) => {
        if (!live) return;
        takeMarks(m);
        setBlockSaveErr(false);
      })
      .catch(() => live && setBlockSaveErr(true));
    return () => {
      live = false;
    };
  }, [rawItems, blockedSeen, marksErr, data.canWrite]);
  const markOf = (x: IEaItem): IEnrollMark | undefined => (marks && x.mark && x.action !== 'wait' ? marks[doneKey(x)] : undefined);
  const items = React.useMemo(() => rawItems.filter((x) => !markOf(x)), [rawItems, marks]);
  // 주소 앞자리가 올해 학년도와 다르면(학생 계정 전환 전후) 만들기 전에 확인
  const yy = String(year % 100).padStart(2, '0');
  const prefixOff = !!prefix && prefix !== yy;
  const [prefixOk, setPrefixOk] = React.useState(false);

  // 명단 맞춰 보기
  const [roster, setRoster] = React.useState<IRosterCheck | undefined>();
  const [rosterBusy, setRosterBusy] = React.useState(false);
  const [rosterErr, setRosterErr] = React.useState<string | undefined>();
  const [rosterAll, setRosterAll] = React.useState(false);
  // 계정 목록을 다시 읽으면(만들기·바꾸기 뒤) 맞춰 본 결과는 옛것이라 지운다
  React.useEffect(() => setRoster(undefined), [data.users]);
  const checkRoster = async (): Promise<void> => {
    setRosterBusy(true);
    setRosterErr(undefined);
    setRosterAll(false);
    try {
      // 명단 맞춰 보기는 올해 기록만(지난 학년도 학번은 3월에 바뀌어 올해 계정과 섞이면 안 됨)
      const thisYear = (rows || []).filter((r) => !r.year);
      if (!app.students.length) throw new Error('학생 명단을 읽지 못했습니다(⚙️ 관리 › 파일·연결의 학생 명단을 확인해 주세요).');
      const keys: { [k: string]: ICGroup } = {};
      app.students.forEach((s) => {
        const g = classGroup(data.groups, s.grade, s.cls).group;
        if (g && !isMailOnlyGroup(g)) keys[g.id] = g;
      });
      const members: { [id: string]: string[] } = {};
      for (const id of Object.keys(keys)) members[id] = await loadGroupUserIds(data.call, id).catch(() => undefined as unknown as string[]);
      Object.keys(members).forEach((k) => !members[k] && delete members[k]);
      setRoster(rosterCheck(app.students, { ...input, rows: [] }, members, items.map((x) => rosterKey(x.id, x.name)).concat(enrollKeys(thisYear)), enrollInIds(thisYear)));
    } catch (e) {
      setRosterErr(friendlyError(e));
    } finally {
      setRosterBusy(false);
    }
  };
  // 명단과 크게 다르면(새 학년도 전환 전 등) 한꺼번에 목록에 넣지 않고 물어본다
  const ROSTER_AUTO = 20;
  const rosterAdd = React.useMemo(() => (roster && (roster.missing.length <= ROSTER_AUTO || rosterAll) ? roster.missing : []), [roster, rosterAll]);
  const all = React.useMemo(() => items.concat(rosterAdd), [items, rosterAdd]);
  const byAction = (a: EaAction): IEaItem[] => all.filter((x) => x.action === a);

  const [sel, setSel] = React.useState<string | undefined>();
  /**
   * 고른 '명단' 줄(6회차 R6D-1): 계정을 만들거나 바꾸면 계정 목록을 다시 읽으며 맞춰 본 결과가 지워지는데, 그때 이 줄까지 빠지면
   * 다른 줄이 골라지며 결과·오류 글이 사라진다. 고른 동안은 목록에 남긴다. upn = 이 화면에서 만든 주소(고쳐 만들어도 찾게)
   */
  const keepRow = React.useRef<{ item: IEaItem; upn?: string } | undefined>();
  React.useEffect(() => {
    const x = rosterAdd.find((y) => y.key === sel);
    if (x) keepRow.current = { item: x };
  }, [rosterAdd, sel]);
  // ① 위 목록: 학적변동 엑셀 순서 그대로(처리된 줄도 남김) + 명단에서 찾은 학생
  const list = React.useMemo((): IListRow[] => {
    const itemBy: { [k: string]: IEaItem } = {};
    rawItems.forEach((x) => (itemBy[x.key] = x));
    const last = latestRows(rows || [], app.students);
    const mk = (r: IEaRow, no: number): IListRow => {
      const k = rowItemKey(r, app.students);
      const latest = k.indexOf('bad:') === 0 || (!!last[k] && last[k].row === r.row && last[k].year === r.year);
      const id = String(r.id || '').trim();
      const name = String(r.name || '').trim();
      const user = data.users.find((u) => isStudentUpn(u.userPrincipalName) && idOfUpn(u.userPrincipalName) === id && sameName(u, rowWho(r, app.students)));
      const isIn = IN_KINDS.indexOf(String(r.kind).trim()) >= 0;
      const item = latest ? itemBy[k] : undefined;
      return {
        no,
        key: `row:${r.year ? `${r.year}-` : ''}${r.row !== undefined ? r.row : no}`,
        row: r,
        item,
        kind: String(r.kind).trim(),
        id,
        name,
        date: (isIn ? r.inDate || r.outDate : r.outDate || r.inDate) || '',
        latest,
        markKey: item && item.mark && item.action !== 'wait' ? doneKey(item) : undefined,
        mark: item ? markOf(item) : undefined,
        user,
        year: r.year
      };
    };
    const byRow = (a: IEaRow, b: IEaRow): number => (a.row || 0) - (b.row || 0);
    const valid = (rows || []).filter((r) => r.kind && String(r.name || '').trim());
    const out: IListRow[] = valid
      .filter((r) => !r.year)
      .sort(byRow)
      .map((r, i) => mk(r, i + 1));
    // 지난 학년도 줄: 막기·삭제가 남은 것만, 올해 목록 뒤에(처리하면 저절로 빠진다)
    valid
      .filter((r) => !!r.year)
      .sort(byRow)
      .forEach((r) => {
        const x = mk(r, out.length + 1);
        // '이미 처리함'으로 표시한 줄도 넣는다(처리한 것도 보기에서 표시를 지울 수 있게)
        if (x.item) out.push(x);
      });
    rosterAdd.forEach((x) => out.push({ no: out.length + 1, key: x.key, item: x, kind: '명단', id: x.id, name: x.name, date: '', latest: true, user: x.user }));
    const keep = keepRow.current;
    if (keep && keep.item.key === sel && !rosterAdd.some((x) => x.key === sel)) {
      const x = keep.item;
      const who = app.students.find((s) => studentId(s) === x.id) || x.name;
      const user = data.users.find((u) =>
        x.user ? u.id === x.user.id : u.userPrincipalName.toLowerCase() === keep.upn || (isStudentUpn(u.userPrincipalName) && idOfUpn(u.userPrincipalName) === x.id && sameName(u, who))
      );
      // 만들지 못했거나 아직 막혀 있으면 할 일 그대로(다시 누를 수 있게), 됐으면 '처리됨'
      const left = x.action === 'unblock' ? !user || user.accountEnabled === false : !user && !keep.upn;
      out.push({ no: out.length + 1, key: x.key, item: left ? { ...x, user } : undefined, kind: '명단', id: x.id, name: x.name, date: '', latest: true, user });
    }
    return out;
  }, [rows, rawItems, rosterAdd, marks, data.users, sel]);

  const anyBusyRef = React.useRef(false);
  const [anyBusyNow, setAnyBusyNow] = React.useState(false);
  // 처음엔 할 일이 있는 첫 줄을 골라 둔다
  React.useEffect(() => {
    if (sel && list.some((x) => x.key === sel)) return;
    // 실행 중에는 고른 줄을 바꾸지 않는다(끝난 뒤 다시 정함)
    if (anyBusyRef.current) return;
    // 이미 처리함·처리 끝난 줄은 고르지 않는다(고른 줄은 '처리한 것도 보기'를 꺼도 보이므로, 1.90.3)
    const first = list.find((x) => x.latest && !x.mark && x.item && x.item.action !== 'wait');
    setSel(first ? first.key : undefined);
  }, [list, anyBusyNow]);
  // 엑셀을 다시 읽으면 줄 번호가 밀릴 수 있어 고른 것을 비운다
  React.useEffect(() => setSel(undefined), [readN]);
  const cur = list.find((x) => x.key === sel);
  // 처리 끝난 줄(직접 처리함·처리됨·계정 없음·건너뜀)은 기본으로 숨긴다(1.90.1). 고른 줄은 끝나도 그대로 보인다
  const [showDone, setShowDone] = React.useState(false);
  const isOpen = (x: IListRow): boolean => x.latest && !x.mark && !!x.item;
  const doneN = list.filter((x) => !isOpen(x)).length;
  const shown = showDone ? list : list.filter((x) => isOpen(x) || x.key === sel);
  const it = cur && !cur.mark ? cur.item : undefined;

  // ② 계정 만들기 칸(고른 학생 한 명)
  const canCreate = !!it && (it.action === 'create' || (it.action === 'check' && !!it.local));
  const [edit, setEdit] = React.useState<{ [key: string]: IEdit }>({});
  const [sku, setSku] = React.useState<string | undefined>();
  const defSku = React.useMemo(() => studentSku(data.users, data.skus), [data.users, data.skus]);
  const skuNow = sku !== undefined ? sku : defSku || '';
  /** 반 그룹 말고 더 넣을 그룹(2.3.4): 고르기 전에는 학생 라이선스를 주는 그룹 */
  const [grp, setGrp] = React.useState<string[] | undefined>();
  const licGroups = React.useMemo(() => licenseGroupsFor(data.groups, skuNow, data.noStudentTeams || []), [data.groups, skuNow, data.noStudentTeams]);
  const grpNow = grp !== undefined ? grp : licGroups.map((g) => g.id);
  // 계정 바꾸기의 '넣을 그룹'과 같은 목록(메일 그룹은 만든 뒤 메일 그룹 실행기·명령으로 넣음)
  // 학생 계정이라 학생을 넣을 수 없는 팀(학교 전체 팀 등)은 고를 수 없게 뺀다(메일 그룹 등 다른 그룹은 그대로, 12회차 g1)
  const extraGroups = React.useMemo(() => data.groups.filter((g) => !g.membershipRule && !isNoStudentGroup(g.id, data.noStudentTeams)), [data.groups, data.noStudentTeams]);
  const isMailId = (id: string): boolean => !!data.groupMap[id] && isMailOnlyGroup(data.groupMap[id]);
  /** 만든 뒤 넣을 메일 그룹(만든 계정·그룹) */
  const [mailAfter, setMailAfter] = React.useState<{ upn: string; name: string; groups: ICGroup[] } | undefined>();
  const [pwInfo, setPwInfo] = React.useState<IPrimaryPassword | undefined>();
  const [pwLoaded, setPwLoaded] = React.useState(false);
  const savedPw = pwInfo ? pwInfo.password : '';
  const [pwMode, setPwMode] = React.useState<PwMode>('same');
  const [pwCustom, setPwCustom] = React.useState('');
  const [force, setForce] = React.useState(true);
  const [pwErr, setPwErr] = React.useState<string | undefined>();
  const [markNote, setMarkNote] = React.useState('');
  const [clubDone, setClubDone] = React.useState<{ tone: 'success' | 'warning' | 'error'; text: string } | undefined>();
  /** 만들 학생의 동아리(만든 뒤 학생 시트 동아리 칸이나 대기에 적음) */
  const [clubText, setClubText] = React.useState('');
  const clubs = useClubDir(graph, app, [prefix]);
  const [childBusy, setChildBusy] = React.useState(false);
  const [pwBar, setPwBar] = React.useState<IPwSavedBar | undefined>();
  React.useEffect(() => {
    let live = true;
    setPwErr(undefined);
    loadPrimaryPasswordInfo(graph, app.settingsLoc)
      .then(
        (v) => {
          if (!live) return;
          setPwInfo(v);
          setPwLoaded(true);
          // 예전 모양(글자 그대로) 파일: 관리자·담당자가 열면 가린 모양으로 바꾸고 예전 버전 기록을 지운다(폴더 잠김 확인 뒤)
          if (v && v.legacy && data.canWrite && !data.test)
            convertLegacyPrimaryPassword(graph, app.settingsLoc, v, p.allowed, app.me.mail || app.me.userPrincipalName || '')
              .then((r) => {
                if (!live) return;
                setPwInfo({ ...v, legacy: undefined });
                setPwBar(legacyPwBar(r));
                audit('m365', '학생 대표 비밀번호 예전 모양 고침', 1);
              })
              .catch((e) => live && setPwBar({ level: 'err', text: legacyPwFailText(e) }));
        },
        (e) => live && setPwErr(`저장한 대표 비밀번호를 읽지 못했습니다. ${friendlyError(e)}`)
      )
      .catch(() => undefined);
    return () => {
      live = false;
    };
  }, [graph, app.settingsLoc, readN]);

  const val = (x: IEaItem): Required<IEdit> => {
    const e = edit[x.key] || {};
    const sp = splitKoreanName(x.name);
    return {
      local: e.local !== undefined ? e.local : x.local || '',
      display: e.display !== undefined ? e.display : x.display || '',
      groupId: e.groupId !== undefined ? e.groupId : x.groupId || '',
      surname: e.surname !== undefined ? e.surname : sp.surname,
      givenName: e.givenName !== undefined ? e.givenName : sp.givenName
    };
  };
  const setVal = (key: string, k: keyof IEdit, v: string): void => setEdit((c) => ({ ...c, [key]: { ...(c[key] || {}), [k]: v } }));
  const chosen = canCreate && it ? [it] : [];
  const pwValue = pwMode === 'same' ? savedPw : pwMode === 'custom' ? pwCustom : '';
  const opts = (gid: string): INewUserOpts => ({ domain, licenses: skuNow ? [skuNow] : [], groups: (gid ? [gid] : []).concat(grpNow.filter((x) => x !== gid && !isMailId(x))), password: { mode: pwMode === 'random' ? 'random' : 'same', same: pwValue, force }, student: true });
  const asNew = (x: IEaItem): INewUser => ({
    name: val(x).display,
    local: val(x).local,
    department: `${x.grade}학년 ${x.cls}반`,
    jobTitle: '학생',
    surname: val(x).surname,
    givenName: val(x).givenName
  });
  const probs = newUserProblems(chosen.map(asNew), { ...opts(''), groups: grpNow.filter((x) => !isMailId(x)) }, data.users, data.skus, data.groupMap, data.noStudentTeams);
  const groupErr = (x: IEaItem): string | undefined => {
    const g = val(x).groupId ? data.groupMap[val(x).groupId] : undefined;
    // 학생 계정이라 학생을 넣을 수 없는 팀(그룹)도 막는다(12회차 g1)
    return g ? studentGroupBlock(g, data.noStudentTeams) || (!isMailOnlyGroup(g) ? groupBlockReason(g) : undefined) : undefined;
  };
  const pwEmpty = pwMode !== 'random' && !pwValue;
  const shownAll = probs.all.filter((m) => !(pwEmpty && m === checkPassword('')));
  const bad = !chosen.length || probs.all.length > 0 || (probs[0] || []).length > 0 || (!!it && !!groupErr(it)) || (prefixOff && !prefixOk);

  const [ask, setAsk] = React.useState(false);
  const [busy, setBusy] = React.useState<string | undefined>();
  const [progress, setProgress] = React.useState<{ done: number; total: number } | undefined>();
  const [note, setNote] = React.useState<string | undefined>();
  const [results, setResults] = React.useState<ICApplyResult[]>([]);
  const [pwShow, setPwShow] = React.useState<ICApplyResult['passwords'] | undefined>();
  const [scripts, setScripts] = React.useState<{ title: string; script: string }[]>([]);
  const lock = React.useRef(false);
  /** 만들 때의 '첫 로그인 때 바꾸기'(비밀번호 창 안내용) */
  const [ranForce, setRanForce] = React.useState(true);
  // 다른 학생을 고르면 지난 결과와 이 학생에게만 쓰던 값은 지운다
  React.useEffect(() => {
    if (busy) return;
    setResults([]);
    setScripts([]);
    setNote(undefined);
    setPwCustom('');
    setPwMode('same');
    setForce(true);
    setPrefixOk(false);
    setMarkNote('');
    setClubText('');
    setClubDone(undefined);
  }, [sel]);

  const create = async (): Promise<void> => {
    if (lock.current || !it) return;
    lock.current = true;
    setAsk(false);
    setNote(undefined);
    setResults([]);
    setScripts([]);
    setMailAfter(undefined);
    const x = it;
    try {
      setBusy('권한을 확인하는 중… (처음이면 동의 창이 뜹니다)');
      await ensureCenterScopes(data.call);
      setBusy('계정을 만드는 중… 끝날 때까지 이 화면을 닫지 마세요.');
      const g = val(x).groupId ? data.groupMap[val(x).groupId] : undefined;
      // 메일 그룹(201@ 같은 배포 목록)은 앱에서 못 넣어 Exchange 명령으로
      const gid = g && !isMailOnlyGroup(g) ? g.id : '';
      const r = await createCenterUsers(
        p.deps((d) => setProgress({ done: d, total: 1 })),
        [asNew(x)],
        opts(gid),
        { groups: data.groupMap, skus: data.skus }
      );
      // 학교 대표 비밀번호는 창에 다시 보이지 않는다(모두가 아는 값을 복사·엑셀로 퍼뜨리지 않게)
      const shown = pwMode === 'same' ? [] : r.passwords;
      setResults([{ ...r, passwords: shown }]);
      setRanForce(force);
      const ok = r.run.rows.some((row) => row.steps.length && (row.steps[0].result === 'ok' || row.steps[0].result === 'simulated'));
      if (shown.length) setPwShow(shown);
      const upn = `${val(x).local.trim().toLowerCase()}@${domain}`;
      if (ok && keepRow.current && keepRow.current.item.key === x.key) keepRow.current.upn = upn.toLowerCase();
      // 앱이 채운 주소와 다르게 만들었으면 앱이 계정을 못 찾으므로 '이미 처리함'으로 저절로 표시
      if (ok && x.mark && val(x).local.trim().toLowerCase() !== String(x.local || '').toLowerCase()) {
        const part = r.run.rows.some((row) => row.steps.some((st) => st.result === 'fail')) ? ' · 일부 단계(라이선스·그룹) 실패, 계정 바꾸기에서 확인' : '';
        // 학생 계정 모양(26_10101@)이 아닌 주소는 표시에 적지 않는다(나중 전출 때 막기·삭제 대상으로 잡지 않게, 직접 처리)
        const track = isStudentUpn(upn);
        const far = track ? '' : ' · 학생 계정 모양이 아닌 주소라 전출 때 앱이 찾지 않음(Microsoft 365 관리 센터에서 직접 처리)';
        await setEnrollMark(graph, app.settingsLoc, doneKey(x), { by: app.me.displayName, at: new Date().toISOString(), note: `${upn}(으)로 만듦${part}${far}`, upn: track ? upn : undefined })
          .then(takeMarks)
          .catch((e) =>
            setNote(`계정은 ${upn}(으)로 만들었지만 '이미 처리함' 표시를 저장하지 못했습니다. 같은 학생을 다시 만들지 않도록 목록에서 '이미 처리함'을 직접 체크해 주세요. ${friendlyError(e)}`)
          );
      }
      // 메일 그룹은 Graph로 못 넣는다: 목록이 다시 읽히면 이 학생이 '반 그룹 넣기'로 남고,
      // 자동 실행기가 있으면 그 자리에서 바로 넣기 시작(1.91.0), 없으면 관리 센터 안내가 뜬다
      // 명단에서 찾은 학생은 학적변동 줄이 없어 '반 그룹 넣기'로 남지 않으므로 아래 상자로 함께 넣는다(6회차 R6D-1)
      const byBox = x.source === 'roster' && !!g && isMailOnlyGroup(g) ? [g] : [];
      if (g && isMailOnlyGroup(g) && ok && !byBox.length) {
        setAutoMail(upn);
        setMemberN((n) => n + 1);
      }
      // 더 넣을 그룹 가운데 메일 그룹은 Graph로 못 넣어 아래 상자(메일 그룹 실행기·명령)로 넣는다
      const mailExtra = byBox.concat(grpNow.filter((id) => id !== gid && (!g || id !== g.id) && isMailId(id)).map((id) => data.groupMap[id]));
      setMailAfter(ok && mailExtra.length ? { upn, name: x.name, groups: mailExtra } : undefined);
      // 감사 기록에는 학번·이름을 남기지 않는다(E-32): 변동 구분과 반만
      audit('m365', `학적변동 계정 만들기${data.test ? '(테스트)' : ''}`, ok ? 1 : 0, `${x.kind} ${x.grade}-${x.cls}`);
      const want = cleanClubs([clubText]);
      if (ok && want.length) {
        setBusy('동아리를 적는 중…');
        await editClubs(graph, app.settingsLoc, clubs.year, [{ id: x.id, name: x.name.trim(), mode: 'set', clubs: want }], clubRosterOf(graph, app))
          .then((c) => {
            // 전입생은 학생 시트에 아직 줄이 없을 수 있다: 그때는 대기에 두고 줄이 생기면 저절로 넣는다(이번 학번만 센다)
            const extra = clubSaveText(c).join(' ');
            const cnt = clubSaveCounts(c, [x.id]);
            const tone = c.saved ? clubSaveTone(cnt) : 'warning';
            // 넣지 못했으면 입력 칸을 그대로 두어 고쳐 다시 넣게 한다
            if (tone !== 'error') setClubText('');
            setClubDone({
              tone,
              text: c.saved
                ? `${x.name}의 동아리(${want.join(', ')}): ${clubSaveCountText(cnt)}${c.newClubs.length ? `(동아리 목록에 새로 더함: ${c.newClubs.join(', ')})` : ''}.${extra ? ` ${extra}` : ''}`
                : `${x.name}의 동아리(${want.join(', ')})는 이미 같아 바꾸지 않았습니다.`
            });
            clubs.reload();
          })
          .catch((e) => setNote(`계정은 만들었지만 동아리를 적지 못했습니다. 계정 바꾸기의 동아리 칸에서 다시 적어 주세요. ${friendlyError(e)}`));
      }
    } catch (e) {
      setNote(friendlyError(e));
    } finally {
      await p.onDone().catch(() => undefined);
      clearEnrollTodoCache();
      setBusy(undefined);
      setProgress(undefined);
      // eslint-disable-next-line require-atomic-updates
      lock.current = false;
    }
  };

  // 🔑 대표 비밀번호 바꾸기(맨 위 칸)
  const [pwEdit, setPwEdit] = React.useState<string | undefined>();
  const [pwSaving, setPwSaving] = React.useState(false);
  const savePw = async (): Promise<void> => {
    if (pwEdit === undefined) return;
    const err = checkPassword(pwEdit);
    if (err) {
      setPwBar({ level: 'err', text: err });
      return;
    }
    setPwSaving(true);
    setPwBar(undefined);
    try {
      const r = await savePrimaryPassword(graph, app.settingsLoc, pwEdit, app.me.displayName, p.allowed, app.me.mail || app.me.userPrincipalName || '');
      setPwInfo({ password: pwEdit, by: app.me.displayName, at: new Date().toISOString() });
      setPwEdit(undefined);
      setPwMode('same');
      setPwBar(pwSavedBar('대표 비밀번호를 저장했습니다. 이제 계정을 만들 때 이 값이 채워집니다.', r));
      audit('m365', '학생 대표 비밀번호 저장', 1);
    } catch (e) {
      setPwBar({ level: 'err', text: friendlyError(e) });
    } finally {
      setPwSaving(false);
    }
  };

  // '이미 처리함' 표시하기·지우기
  const [markBusy, setMarkBusy] = React.useState<string | undefined>();
  useLeaveGuard(!!busy || pwSaving || !!markBusy);
  const toggleMark = async (x: IListRow, on: boolean, memo = ''): Promise<void> => {
    if (!x.markKey || markBusy) return;
    setMarkBusy(x.key);
    setNote(undefined);
    try {
      const m = await setEnrollMark(graph, app.settingsLoc, x.markKey, on ? { by: app.me.displayName, at: new Date().toISOString(), note: memo.trim() || undefined } : undefined);
      takeMarks(m);
      setMarkNote('');
      clearEnrollTodoCache();
      audit('m365', on ? '학적변동 계정 이미 처리함 표시' : '학적변동 계정 처리 표시 지움', 1, x.kind);
    } catch (e) {
      setNote(`'이미 처리함' 표시를 저장하지 못했습니다. ${friendlyError(e)}`);
    } finally {
      setMarkBusy(undefined);
    }
  };

  // 막은 날 넣기(R1F-18): 관리 센터 기록이 없어 '처음 본 날'부터 세는 계정에 실제 막은 날을 넣는다
  const [askConfirm, confirmEl] = useConfirm();
  const [manualDay, setManualDay] = React.useState('');
  const saveManualDay = async (x: IEaItem): Promise<void> => {
    if (!x.user || markBusy) return;
    const day = manualDay.trim();
    const ok = await askConfirm(
      `${x.name} 학생 계정(${x.user.userPrincipalName})의 막은 날을 ${day}(으)로 넣습니다.\nMicrosoft 365 관리 센터에서 실제로 막은 날을 확인했을 때만 넣어 주세요. 이 날부터 ${DELETE_WAIT_DAYS}일 뒤에 '삭제 가능'으로 바뀝니다. 넣은 분과 때를 함께 남깁니다.`,
      '막은 날 넣기'
    );
    if (!ok) return;
    setMarkBusy(x.key);
    setNote(undefined);
    try {
      takeMarks(await setBlockedManual(graph, app.settingsLoc, x.user.id, day, app.me.displayName));
      setManualDay('');
      clearEnrollTodoCache();
      audit('m365', '학적변동 계정 막은 날 직접 넣음', 1);
    } catch (e) {
      setNote(`막은 날을 넣지 못했습니다. ${friendlyError(e)}`);
    } finally {
      setMarkBusy(undefined);
    }
  };
  // 막은 날을 몰라(또는 처음 본 날부터 세어) 삭제를 미룬 계정: 한 번 설명을 보인다(닫으면 이 컴퓨터에서 다시 안 보임)
  const firstSeenN = rawItems.filter((x) => (x.action === 'wait' || x.action === 'delete') && (x.blockUnknown || x.blockFirstSeen)).length;
  const [firstSeenClosed, setFirstSeenClosed] = React.useState<boolean>(() => {
    try {
      return window.localStorage.getItem('rs.enrollFirstSeenNote') === '1';
    } catch {
      return false;
    }
  });
  const closeFirstSeen = (): void => {
    setFirstSeenClosed(true);
    try {
      window.localStorage.setItem('rs.enrollFirstSeenNote', '1');
    } catch {
      /* 이 창에서만 닫힘 */
    }
  };

  // 막기·풀기·삭제: 계정 바꾸기를 이 자리에(미리 보기·관리자 역할 확인·기록·되돌리기 그대로)
  const presetFor = (x: IEaItem): Prefill | undefined => {
    const u = x.user;
    if (!u) return undefined;
    if (x.action === 'block') {
      const lic = directSkus(u);
      return {
        targets: [u],
        on: { signIn: true, license: lic.length > 0 },
        t: { licRemove: lic },
        signIn: 'block',
        revoke: true,
        note: `로그인 막기와 라이선스 회수를 채웠습니다(자료는 남음). 막은 날부터 ${DELETE_WAIT_DAYS}일이 지나면 이 목록에서 '삭제 가능'으로 바뀝니다.`
      };
    }
    if (x.action === 'hold') return { targets: [u], on: { signIn: true }, signIn: 'block', revoke: true, note: '휴학이라 로그인만 막습니다(라이선스·자료는 그대로). 복학하면 계정 바꾸기 탭에서 로그인을 풀어 주세요.' };
    if (x.action === 'unblock') {
      const need = !(u.assignedLicenses || []).length && !!skuNow;
      return { targets: [u], on: { signIn: true, license: need }, t: { licAdd: need ? [skuNow] : [] }, signIn: 'allow', note: `로그인 풀기${need ? '와 학생 라이선스 주기' : ''}를 채웠습니다.` };
    }
    if (x.action === 'delete') return { targets: [u], on: { del: true }, note: `막은 지 ${DELETE_WAIT_DAYS}일이 지나 지울 수 있는 계정입니다.` };
    if (x.action === 'group') {
      const g = x.groupId ? data.groupMap[x.groupId] : undefined;
      // 메일 그룹은 아래 관리 센터 안내로(앱에서 회원을 바꿀 수 없음)
      if (!g || isMailOnlyGroup(g)) return undefined;
      return { targets: [u], on: { group: true }, t: { groupAdd: [g.id] }, note: `'${g.displayName}' 반 그룹에 넣기를 채웠습니다.` };
    }
    return undefined;
  };
  const anyBusy = !!busy || rosterBusy || childBusy || !!markBusy;
  React.useEffect(() => {
    p.onBusy(anyBusy);
    anyBusyRef.current = anyBusy;
    setAnyBusyNow(anyBusy);
  }, [anyBusy]);
  // 고른 줄이 바뀔 때만 새로 채운다(실행 뒤 할 일이 바뀌어도 결과를 그대로 보이게)
  const [chg, setChg] = React.useState<{ key: string; preset: IChangePreset } | undefined>();
  React.useEffect(() => {
    const x = it ? presetFor(it) : undefined;
    // 고른 줄 그대로인데 할 일이 끝나 빈 것이면(로그인 풀기 등) 방금 한 결과를 지우지 않는다(6회차 R6D-1)
    if (!it && chg && chg.key === sel && cur && !cur.mark) return;
    setChg(x && sel ? { key: sel, preset: { ...x, n: Date.now() } } : undefined);
  }, [sel, !!(cur && cur.mark), it && it.action === 'unblock' ? skuNow : '']);
  // 고른 채로 할 일이 새로 생겼을 때(회원 확인이 늦게 끝나 '반 그룹 넣기'가 됨 등)만 채운다. 있는 칸(실행 결과)은 지우지 않는다
  React.useEffect(() => {
    if (chg || !it || !sel) return;
    const x = presetFor(it);
    if (x) setChg({ key: sel, preset: { ...x, n: Date.now() } });
  }, [it ? it.action : '']);

  const prefillExtra = (users: ICUser[]): void =>
    p.onPrefill({ targets: users, on: { signIn: true }, signIn: 'block', revoke: true, note: `명단에 없는 학생 계정 ${users.length}개의 로그인 막기를 채웠습니다. 전출·졸업 학생이 맞는지 확인한 뒤 실행해 주세요.` });
  const prefillGroup = (g: ICGroup, users: ICUser[]): void =>
    p.onPrefill({ targets: users, on: { group: true }, t: { groupAdd: [g.id] }, note: `'${g.displayName}' 그룹에 빠진 학생 ${users.length}명 넣기를 채웠습니다.` });

  if (!rows || !marks) return <Spinner size={SpinnerSize.medium} label="학적변동 기록을 읽는 중…" />;

  const status = (x: IListRow): { cls: string; text: string } => {
    if (!x.latest) return { cls: styles.eaOk, text: '↪ 더 나중 기록이 있어 건너뜀' };
    if (x.mark) return { cls: styles.eaOk, text: '☑ 직접 처리함' };
    const a = x.item;
    if (!a && !x.user && x.row && IN_KINDS.indexOf(x.kind) < 0) return { cls: styles.eaOk, text: '✔ 계정 없음(지웠거나 다른 주소)' };
    if (!a) return { cls: styles.eaOk, text: `✔ 처리됨${x.user ? ` · ${x.user.userPrincipalName.split('@')[0]}` : ''}` };
    if (a.action === 'create') return { cls: styles.eaNew, text: '🆕 계정 만들기' };
    if (a.action === 'unblock') return { cls: styles.eaNew, text: '🔓 로그인 풀기' };
    if (a.action === 'group') return { cls: styles.eaNew, text: '👥 반 그룹 넣기' };
    if (a.action === 'block') return { cls: styles.eaBlk, text: '🔒 로그인 막기·라이선스 회수' };
    if (a.action === 'hold') return { cls: styles.eaHold, text: '🔒 로그인만 막기(휴학)' };
    if (a.action === 'delete') return { cls: styles.eaDel, text: `🗑 삭제 가능(막은 지 ${DELETE_WAIT_DAYS}일 지남)` };
    if (a.action === 'wait')
      return { cls: styles.eaWait, text: a.deleteFrom ? `⏳ ${a.deleteFrom}부터 삭제 가능` : a.blockUnknown ? '⏳ 막은 날 모름(삭제 미룸)' : `⏳ ${a.date || '날짜'} 뒤에 할 일` };
    return { cls: styles.eaBlk, text: '❗ 앱이 정하지 못함: 확인' };
  };
  const canMark = (x: IListRow): boolean => !!x.row && x.latest && !!x.markKey && !marksErr;
  const sum = (['check', 'create', 'unblock', 'group', 'block', 'hold', 'delete'] as EaAction[]).filter((a) => byAction(a).length).map((a) => `${EA_ACTION_TEXT[a]} ${byAction(a).length}`);
  const waitN = byAction('wait').length;
  // 다른 주소로 직접 만든 계정(표시에 적힌 주소)은 '명단에 없는 계정'으로 막자고 하지 않는다
  const aliasUpns = Object.keys(aliases).map((k) => aliases[k].toLowerCase());
  const extraNow = roster ? roster.extra.filter((x) => aliasUpns.indexOf(x.user.userPrincipalName.toLowerCase()) < 0) : [];
  const v = it && canCreate ? val(it) : undefined;
  const cands = it ? classGroupOptions(data.groups, it.grade, it.cls) : [];

  return (
    <div>
      {confirmEl}
      {/* 🔑 학교 대표 비밀번호 */}
      <div className={styles.eaPwBar}>
        <b>🔑 학교 대표 비밀번호</b>
        {pwEdit === undefined ? (
          <>
            {savedPw ? (
              <TextField type="password" canRevealPassword revealPasswordAriaLabel="대표 비밀번호 보기" ariaLabel="저장한 학교 대표 비밀번호" value={savedPw} readOnly styles={{ root: { width: 220 } }} />
            ) : (
              <span className={pwErr ? styles.mcErr : styles.muted}>{pwErr || (pwLoaded ? '아직 저장한 대표 비밀번호가 없습니다.' : '읽는 중…')}</span>
            )}
            <DefaultButton text={savedPw ? '바꾸기' : '저장하기'} disabled={!pwLoaded || !!pwErr || !data.canWrite} onClick={() => setPwEdit('')} />
            <span className={styles.muted}>
              {pwInfo && pwInfo.at ? `${pwInfo.at.slice(0, 10).replace(/-/g, '.')}. ${pwInfo.by || ''} 저장 · ` : ''}학년도마다 바꿔 저장해 두면 계정을 만들 때 저절로 채워집니다.
            </span>
          </>
        ) : (
          <>
            <TextField
              type="password"
              canRevealPassword
              revealPasswordAriaLabel="비밀번호 보기"
              ariaLabel="새 학교 대표 비밀번호"
              placeholder="새 대표 비밀번호"
              value={pwEdit}
              onChange={(_, x) => setPwEdit(x || '')}
              autoComplete="new-password"
              disabled={pwSaving}
              styles={{ root: { width: 220 } }}
            />
            <PrimaryButton text={pwSaving ? '저장하는 중…' : '저장'} disabled={pwSaving || !pwEdit} onClick={() => savePw().catch(() => undefined)} />
            <DefaultButton
              text="취소"
              disabled={pwSaving}
              onClick={() => {
                setPwEdit(undefined);
                setPwBar(undefined);
              }}
            />
            <span className={styles.muted}>
              8자 이상, 대문자·소문자·숫자·기호 가운데 3가지 이상.{' '}
              {data.test ? <b>테스트 주소라 잠그지 않은 테스트 설정 폴더에 저장됩니다. 실제 대표 비밀번호는 넣지 마세요.</b> : '관리자·담당자만 볼 수 있게 잠긴 것을 확인한 폴더에만 저장합니다(파일에서 바로 읽히지 않게 바꿔 두지만 암호화는 아닙니다. 잠김을 확인하지 못하면 저장하지 않음). 원래 값은 따로 안전하게 보관해 두세요.'}
            </span>
          </>
        )}
        {pwBar && (
          <div style={{ flexBasis: '100%' }}>
            <div className={pwBarClass(pwBar.level)} style={{ whiteSpace: 'pre-line' }}>
              {pwBar.level === 'ok' ? '✓ ' : ''}
              {pwBar.text}
            </div>
            {pwBar.sub && <div className={styles.muted}>{pwBar.sub}</div>}
          </div>
        )}
      </div>

      {sum.length > 0 && (
        <div className={styles.eaSum}>
          📌 지금 할 일: {sum.join(' · ')}
          {waitN ? <span className={styles.muted}> (날짜를 기다리는 {waitN}건 따로)</span> : null}
        </div>
      )}
      {marksErr && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { margin: '8px 0' }, text: { wordBreak: 'keep-all' } }} actions={<DefaultButton text="다시 시도" disabled={anyBusy} onClick={() => setReadN((n) => n + 1)} />}>
          {marksErr}
        </MessageBar>
      )}
      {blockSaveErr && !marksErr && (
        <MessageBar
          messageBarType={MessageBarType.warning}
          isMultiline
          styles={{ root: { margin: '8px 0' }, text: { wordBreak: 'keep-all' } }}
          actions={data.canWrite ? <DefaultButton text="다시 시도" disabled={anyBusy} onClick={() => setReadN((n) => n + 1)} /> : undefined}
        >
          {data.canWrite ? '막은 날을 남기지 못했습니다. 다시 시도를 눌러 주세요.' : '막은 날을 남기려면 관리자 기록 폴더에 쓸 수 있는 관리자·담당자가 이 화면을 열어야 합니다.'} 막은 날을 남기기 전까지 그 계정은 &apos;막은 날 모름&apos;으로 삭제를 미룹니다.
        </MessageBar>
      )}
      {firstSeenN > 0 && !firstSeenClosed && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline onDismiss={closeFirstSeen} dismissButtonAriaLabel="이 안내 닫기" styles={{ root: { margin: '8px 0' }, text: { wordBreak: 'keep-all' } }}>
          막은 날을 몰라 삭제를 미룬 계정이 {firstSeenN}개 있습니다. 이 앱 간편 관리센터의 실행 기록은 최근 것만 남고, Microsoft 365 관리 센터에서 직접 막은 계정은 이 앱에 기록이 없어서, 앱이 막힌 것을 처음 본 날부터 {DELETE_WAIT_DAYS}일을 셉니다(그래서 예전에 막은 계정도 {DELETE_WAIT_DAYS}일을 더 기다릴 수 있습니다). 실제 막은 날을 Microsoft 365 관리 센터에서 확인했으면 그 줄을 골라 날짜를 고른 뒤 &apos;막은 날 넣기&apos;를 눌러 주세요.
        </MessageBar>
      )}
      {badAliases.length > 0 && data.canWrite && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { margin: '8px 0' }, text: { wordBreak: 'keep-all' } }}>
          &apos;다른 주소로 만든 계정&apos; 표시 가운데 학생 계정 모양이 아닌 주소 {badAliases.length}개는 전출·자퇴 때 앱이 막기·삭제 대상으로 찾지 않습니다(표시는 그대로 남아 있음):{' '}
          {badAliases.slice(0, 10).map((a) => `${a.upn}(${a.at.slice(0, 10)} ${a.by})`).join(', ')}
          {badAliases.length > 10 ? ` 외 ${badAliases.length - 10}개` : ''}. 이 학생이 전출하면 Microsoft 365 관리 센터에서 직접 막아 주세요.
        </MessageBar>
      )}
      {prevErr && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { margin: '8px 0' }, text: { wordBreak: 'keep-all' } }} actions={<DefaultButton text="다시 시도" disabled={anyBusy} onClick={() => setReadN((n) => n + 1)} />}>
          {prevErr}
        </MessageBar>
      )}
      {memberErr.length > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { margin: '8px 0' }, text: { wordBreak: 'keep-all' } }} actions={<DefaultButton text="다시 시도" disabled={anyBusy || memberBusy} onClick={() => setMemberN((n) => n + 1)} />}>
          반 그룹({memberErr.join(', ')})의 회원을 읽지 못했습니다. 그래서 전입생이 반 그룹에 들어갔는지 알 수 없고, &apos;👥 반 그룹 넣기&apos; 할 일이 빠져 보일 수 있습니다.
        </MessageBar>
      )}
      {rowsErr && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { margin: '8px 0' }, text: { wordBreak: 'keep-all' } }} actions={p.enrollLink ? <DefaultButton text="다시 시도" disabled={anyBusy} onClick={() => setReadN((n) => n + 1)} /> : undefined}>
          {rowsErr}
        </MessageBar>
      )}

      <h4 className={styles.mySetHead}>
        ① {year}학년도 학적변동 목록{' '}
        <DefaultButton text="새로 고침" disabled={anyBusy || !p.enrollLink} onClick={() => setReadN((n) => n + 1)} styles={{ root: { height: 26, minWidth: 0, padding: '0 8px', marginLeft: 6, fontSize: 12 } }} />
      </h4>
      <div className={styles.muted} style={{ marginTop: -2, marginBottom: 6 }}>
        학적변동 엑셀에 적힌 순서입니다(번호도 엑셀 순서). 한 명을 고르면 아래 칸이 채워집니다.
      </div>
      {doneN > 0 && <Checkbox styles={{ root: { margin: '2px 0 8px' } }} label={`처리한 것도 보기 (${doneN})`} checked={showDone} onChange={(_, c) => setShowDone(!!c)} />}
      {!list.length ? (
        // 목록을 읽지 못해 빈 것이면 초록 '다 됨'처럼 보이지 않게(R5U-10)
        <MessageBar messageBarType={rowsErr ? MessageBarType.info : MessageBarType.success} isMultiline>
          {rowsFailed ? EMPTY_AFTER_READ_ERR : rowsErr ? '보일 학적변동 기록이 없습니다.' : '올해 학적변동 기록이 아직 없습니다. 학적변동 기능에 기록되면 여기에 뜹니다.'}
        </MessageBar>
      ) : !shown.length ? (
        memberBusy ? (
          <Spinner size={SpinnerSize.small} label="반 그룹 회원을 확인하는 중…" labelPosition="right" style={{ justifyContent: 'flex-start' }} />
        ) : prevErr || memberErr.length ? (
          <MessageBar messageBarType={MessageBarType.info} isMultiline>
            지금 보이는 할 일은 없습니다. 위 안내처럼 확인하지 못한 부분이 있으니 위 &apos;다시 시도&apos;를 눌러 확인해 주세요. 끝낸 학생은 &apos;처리한 것도 보기&apos;를 켜면 볼 수 있습니다.
          </MessageBar>
        ) : (
          <MessageBar messageBarType={MessageBarType.success} isMultiline>
            ✔ 남은 할 일이 없습니다. 끝낸 학생은 위 &apos;처리한 것도 보기&apos;를 켜면 볼 수 있습니다.
          </MessageBar>
        )
      ) : (
        <div className={styles.tableWrap}>
          <table className={`${styles.table} ${styles.eaList}`}>
            <thead>
              <tr>
                <th>번호</th>
                <th>구분</th>
                <th>학번</th>
                <th>이름</th>
                <th>날짜</th>
                <th>할 일</th>
                <th>이미 처리함</th>
              </tr>
            </thead>
            <tbody>
              {shown.map((x) => {
                const st = status(x);
                const pid = parseId(x.id);
                return (
                  <tr key={x.key} className={[x.key === sel ? styles.eaSel : '', isOpen(x) ? '' : styles.eaDone].filter((c) => !!c).join(' ') || undefined} onClick={() => !anyBusy && setSel(x.key)}>
                    <td className={styles.eaPickCell}>
                      <label className={styles.eaPickLab}>
                        <input type="radio" name="eaPick" aria-label={`${x.no}번 ${x.name} 고르기`} checked={x.key === sel} disabled={anyBusy} onChange={() => setSel(x.key)} className={styles.eaRadio} />
                        <span className={styles.eaNo}>{x.no}</span>
                      </label>
                    </td>
                    <td data-label="구분">
                      {x.kind}
                      {x.year && <div className={styles.muted}>지난 {x.year}학년도</div>}
                    </td>
                    <td data-label="학번" className={styles.eaNoWrap}>
                      {pid ? `${pid.grade}학년 ${pid.cls}반 ${pid.num}번` : x.id || '—'}
                      {pid && <span className={styles.muted}> ({x.id})</span>}
                    </td>
                    <td data-label="이름" className={styles.eaNoWrap}>
                      <b>{x.name}</b>
                    </td>
                    <td data-label="날짜" className={styles.eaNoWrap}>
                      {x.date ? x.date.replace(/-/g, '.') + '.' : '—'}
                    </td>
                    <td data-label="할 일">
                      <span className={`${styles.eaBadge} ${st.cls}`}>{st.text}</span>
                    </td>
                    <td onClick={(e) => e.stopPropagation()}>
                      {canMark(x) ? (
                        <Checkbox
                          label="이미 처리함"
                          ariaLabel={`${x.no}번 ${x.name} 이미 처리함`}
                          checked={!!x.mark}
                          disabled={anyBusy || !data.canWrite}
                          onChange={(_, c) => toggleMark(x, !!c).catch(() => undefined)}
                          title={x.mark ? `${x.mark.by} ${x.mark.at.slice(0, 10)}${x.mark.note ? ` · ${x.mark.note}` : ''}` : 'Microsoft 365 관리 센터에서 직접 했거나 해당이 없으면 체크'}
                        />
                      ) : (
                        <span className={styles.muted}>{x.item || !x.latest ? '—' : x.user ? '앱이 계정 찾음' : '—'}</span>
                      )}
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      )}
      {list.some(canMark) && (
        <div className={styles.muted} style={{ marginTop: 4 }}>
          ☐ 이미 처리함: Microsoft 365 관리 센터에서 직접 했거나 해당이 없으면 체크하세요. 그 할 일만 빠지고, 막기를 체크한 학생도 30일 뒤 삭제는 다시 뜹니다.
        </div>
      )}

      {cur && (
        <>
          <h4 className={styles.mySetHead}>
 ② 고른 학생: {cur.no}번 {cur.name} ({cur.kind}) — {cur.mark ? '직접 처리함' : it ? (canCreate ? '계정 만들기' : EA_ACTION_TEXT[it.action]) : '처리됨'}
          </h4>
          <div className={`${styles.eaPanel} ${it && it.action === 'delete' ? styles.eaPanelDanger : ''}`}>
            {!cur.latest && <p style={{ margin: 0 }}>이 학생은 목록 아래쪽의 더 나중 기록으로 처리합니다.</p>}
            {cur.latest && cur.mark && (
              <div>
                <p style={{ marginTop: 0, wordBreak: 'keep-all' }}>
                  ☑ {cur.mark.by}님이 {cur.mark.at.slice(0, 10).replace(/-/g, '.')}.에 &apos;이미 처리함&apos;으로 표시했습니다{cur.mark.note ? ` (${cur.mark.note})` : ''}.
                </p>
                <DefaultButton text="표시 지우기(다시 할 일로)" disabled={anyBusy || !data.canWrite} onClick={() => toggleMark(cur, false).catch(() => undefined)} />
              </div>
            )}
            {cur.latest && !cur.mark && !it && <p style={{ margin: 0 }}>✔ 할 일이 없습니다{cur.user ? `: ${cur.user.userPrincipalName} (${cur.user.accountEnabled === false ? '로그인 막힘' : '로그인 됨'})` : ''}.</p>}
            {it && it.problem && (
              <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginBottom: 8 }, text: { wordBreak: 'keep-all' } }}>
                {it.problem}
              </MessageBar>
            )}
            {it && it.note && !canCreate && <div className={styles.mcWarn}>⚠ {it.note}</div>}

            {it && canCreate && v && (
              <>
                {prefixOff && (
                  <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginBottom: 8 }, text: { wordBreak: 'keep-all' } }}>
                    지금 학생 계정 주소가 대부분 <b>{prefix}_</b>로 시작해, 올해({year}학년도) 앞자리 <b>{yy}_</b>와 다릅니다. 학생 계정 학년 전환 전후라면 전환을 먼저 마친 뒤 만드는 것이 맞습니다.
                    <Checkbox styles={{ root: { marginTop: 6 } }} label={`확인했습니다. 이대로 만듭니다`} checked={prefixOk} onChange={(_, c) => setPrefixOk(!!c)} />
                  </MessageBar>
                )}
                {!prefixOff && prefixNote && (
                  <MessageBar messageBarType={MessageBarType.info} isMultiline styles={{ root: { marginBottom: 8 }, text: { wordBreak: 'keep-all' } }}>
                    {prefixNote}
                  </MessageBar>
                )}
                <div className={styles.eaGrid}>
                  <span className={styles.eaLab}>성</span>
                  <TextField value={v.surname} ariaLabel="성" onChange={(_, t) => setVal(it.key, 'surname', t || '')} disabled={!!busy} />
                  <span className={styles.eaLab}>이름(성 빼고)</span>
                  <div>
                    <TextField value={v.givenName} ariaLabel="이름(성 빼고)" onChange={(_, t) => setVal(it.key, 'givenName', t || '')} disabled={!!busy} />
                    <div className={styles.muted}>성·이름은 명단 이름으로 미리 나눴습니다. 남궁·황보 같은 두 글자 성이나 네 글자 이름은 맞는지 확인해 주세요. 표시 이름은 성·이름을 고쳐도 저절로 바뀌지 않으니 따로 고칩니다.</div>
                  </div>
                  <span className={styles.eaLab}>표시 이름</span>
                  <TextField value={v.display} ariaLabel="표시 이름" onChange={(_, t) => setVal(it.key, 'display', t || '')} disabled={!!busy} />
                  <span className={styles.eaLab}>계정 아이디</span>
                  <div>
                    <TextField value={v.local} ariaLabel="계정 아이디" suffix={`@${domain}`} onChange={(_, t) => setVal(it.key, 'local', (t || '').trim())} disabled={!!busy} />
                    {(probs[0] || []).map((m, i) => (
                      <div key={i} className={styles.mcErr}>
                        {m}
                      </div>
                    ))}
                  </div>
                  <span className={styles.eaLab}>반 그룹</span>
                  <div>
                    <Dropdown
                      ariaLabel="반 그룹"
                      selectedKey={v.groupId}
                      options={[{ key: '', text: '넣지 않음' }].concat(cands.map((g) => ({ key: g.id, text: `${g.displayName}${g.mail ? ` (${g.mail})` : ''}` })))}
                      onChange={(_, o) => o && setVal(it.key, 'groupId', String(o.key))}
                      disabled={!!busy}
                      styles={{ dropdownItemsWrapper: { maxHeight: 300 } }}
                    />
                    {it.groupNote && !(edit[it.key] && edit[it.key].groupId !== undefined) && <div className={styles.mcWarn}>⚠ {it.groupNote}</div>}
                    {groupErr(it) && <div className={styles.mcErr}>{groupErr(it)}</div>}
                  </div>
                  <span className={styles.eaLab}>더 넣을 그룹</span>
                  <div>
                    <GroupMulti label="" groups={extraGroups} value={grpNow} onChange={setGrp} placeholder="반 그룹 말고 더 넣을 그룹(이름을 적어 찾기)" disabled={!!busy} />
                    {grp === undefined && licGroups.length > 0 && (
                      <div className={styles.muted}>학생 라이선스를 주는 그룹이라 미리 골랐습니다. 빼려면 목록에서 체크를 푸세요.</div>
                    )}
                  </div>
                  <span className={styles.eaLab}>라이선스</span>
                  <div>
                    <Dropdown
                      ariaLabel="학생 라이선스"
                      selectedKey={skuNow}
                      options={[{ key: '', text: '주지 않음' }].concat(data.skus.map((s) => ({ key: s.skuId, text: `${skuName(s)} (남은 ${Math.max(0, (s.enabled || 0) - (s.consumed || 0))}개)` })))}
                      onChange={(_, o) => o && setSku(String(o.key))}
                      disabled={!!busy}
                    />
                    {!data.skus.length && data.loadSkus && <DefaultButton style={{ marginTop: 6 }} text="권한 받고 라이선스 목록 읽기" onClick={() => data.loadSkus && data.loadSkus().catch((e) => setNote(friendlyError(e)))} />}
                  </div>
                  <span className={styles.eaLab}>동아리</span>
                  <div>
                    <ClubInput value={clubText} onChange={setClubText} dir={clubs.dir} disabled={!!busy} />
                    {clubs.err && <div className={styles.mcWarn}>⚠ {clubs.err}</div>}
                  </div>
                  <span className={styles.eaLab}>처음 비밀번호</span>
                  <div>
                    <ChoiceGroup
                      selectedKey={pwMode}
                      disabled={!!busy}
                      styles={{ flexContainer: { display: 'flex', flexWrap: 'wrap', columnGap: '16px' } }}
                      options={[
                        { key: 'same', text: '학교 대표 비밀번호' },
                        { key: 'custom', text: '직접 입력' },
                        { key: 'random', text: '임시 비밀번호(자동)' }
                      ]}
                      onChange={(_, o) => o && setPwMode(o.key as PwMode)}
                    />
                    {pwMode === 'same' &&
                      (savedPw ? (
                        <>
                          <TextField type="password" canRevealPassword revealPasswordAriaLabel="비밀번호 보기" ariaLabel="학교 대표 비밀번호" value={savedPw} readOnly />
                          <div className={styles.muted}>✔ 저장해 둔 대표 비밀번호입니다. 바꾸려면 맨 위 🔑 칸에서 바꾸고, 이 학생만 다르게 하려면 &apos;직접 입력&apos;을 고르세요.</div>
                        </>
                      ) : (
                        <div className={styles.mcWarn}>저장한 대표 비밀번호가 없습니다. 맨 위 🔑 칸에서 저장하거나 &apos;직접 입력&apos;을 고르세요.</div>
                      ))}
                    {pwMode === 'custom' && (
                      <>
                        <TextField type="password" canRevealPassword revealPasswordAriaLabel="비밀번호 보기" ariaLabel="이 학생 비밀번호" placeholder="이 학생에게만 쓸 비밀번호" value={pwCustom} onChange={(_, x) => setPwCustom(x || '')} disabled={!!busy} autoComplete="new-password" />
                        <div className={styles.muted}>이 학생에게만 씁니다(저장하지 않음). 8자 이상, 대문자·소문자·숫자·기호 가운데 3가지 이상.</div>
                      </>
                    )}
                    {pwMode === 'random' && <div className={styles.muted}>앱이 만든 임시 비밀번호를 만든 뒤 한 번만 보여 드립니다.</div>}
                  </div>
                  <span className={styles.eaSpacer} />
                  <Checkbox label="첫 로그인 때 학생이 원하는 비밀번호로 바꾸게 하기" checked={force} disabled={!!busy} onChange={(_, c) => setForce(!!c)} />
                </div>
                {it.note && <div className={styles.mcWarn}>⚠ {it.note}</div>}
                {shownAll.map((m, i) => (
                  <MessageBar key={i} messageBarType={MessageBarType.error} isMultiline styles={{ root: { marginTop: 6 } }}>
                    <DetailText text={m} />
                  </MessageBar>
                ))}
                <div className={styles.muted} style={{ marginTop: 6 }}>
                  칸은 학적변동 기록으로 저절로 채워지고, 모두 고칠 수 있습니다.
                </div>
                <div style={{ marginTop: 8, display: 'flex', gap: 8, flexWrap: 'wrap' }}>
                  <PrimaryButton text={`${it.name} 계정 만들기`} disabled={anyBusy || bad || pwEmpty || !data.canWrite} onClick={() => setAsk(true)} />
                </div>
                {pwEmpty && <div className={styles.muted}>처음 비밀번호를 정하면 누를 수 있습니다.</div>}
                {!pwEmpty && prefixOff && !prefixOk && <div className={styles.muted}>위 노란 칸의 &apos;확인했습니다&apos;를 체크하면 누를 수 있습니다.</div>}
              </>
            )}

            {chg && chg.key === sel && cur.latest && !cur.mark && <ChangeTab key={chg.key} data={data} deps={p.deps} onBusy={setChildBusy} onDone={p.onDone} preset={chg.preset} embedded runner={{ graph, app, allowed: p.allowed }} />}
            {it && !canCreate && !chg && it.action === 'wait' && <p style={{ margin: 0, wordBreak: 'keep-all' }}>{it.deleteFrom
                    ? `${it.deleteFrom}부터 삭제할 수 있습니다${it.since ? `(${it.since.slice(0, 10)}에 막음)` : ''}.`
                    : it.blockUnknown
                      ? `막은 날을 몰라 아직 지우지 않습니다. 막힌 것을 처음 본 날을 남기고 그날부터 ${DELETE_WAIT_DAYS}일 뒤에 지울 수 있습니다.`
                      : `${it.date}이(가) 되면 할 일이 뜹니다.`}</p>}
            {it && !canCreate && !chg && it.action === 'wait' && it.user && (it.blockUnknown || it.blockFirstSeen) && data.canWrite && (
              <div className={styles.eaMarkRow}>
                <TextField
                  type="date"
                  ariaLabel="Microsoft 365 관리 센터에서 확인한 막은 날"
                  value={manualDay}
                  max={new Date(Date.now() + 9 * 3600e3).toISOString().slice(0, 10)}
                  onChange={(_, x) => setManualDay(x || '')}
                  disabled={anyBusy}
                  styles={{ root: { width: 170 } }}
                />
                <DefaultButton text="막은 날 넣기" disabled={anyBusy || !manualDay} onClick={() => saveManualDay(it).catch(() => undefined)} />
                <span className={styles.muted}>Microsoft 365 관리 센터에서 실제로 막은 날을 확인했으면 넣어 주세요(넣은 분·때를 남김).</span>
              </div>
            )}
            {it && !canCreate && !chg && it.action === 'group' && it.groupId && data.groupMap[it.groupId] && isMailOnlyGroup(data.groupMap[it.groupId]) && (
              <MailGroupGuide
                key={`${it.key}|${it.user ? it.user.userPrincipalName : ''}`}
                graph={graph}
                app={app}
                group={it.groupId ? data.groupMap[it.groupId] : undefined}
                upn={it.user ? it.user.userPrincipalName : ''}
                name={it.name}
                busy={memberBusy}
                autoStart={!!it.user && autoMail === it.user.userPrincipalName.toLowerCase()}
                allowed={p.allowed}
                onRecheck={() => setMemberN((n) => n + 1)}
                onStarted={() => setAutoMail(undefined)}
              />
            )}
            {it && !canCreate && !chg && it.action === 'check' && <p className={styles.muted} style={{ margin: 0, wordBreak: 'keep-all' }}>앱이 정하지 못했습니다. 계정 바꾸기 탭에서 직접 처리하거나, 처리했으면 &apos;이미 처리함&apos;을 체크해 주세요.</p>}

            {canMark(cur) && !cur.mark && (
              <div className={styles.eaMarkRow}>
                <TextField placeholder="메모(선택) 예: 관리 센터에서 만듦" ariaLabel="이미 처리함 메모" value={markNote} onChange={(_, x) => setMarkNote(x || '')} disabled={anyBusy} styles={{ root: { width: 260, maxWidth: '100%' } }} />
                <DefaultButton text="☐ 이미 처리함(Microsoft 365 관리 센터에서 처리·해당 없음)" disabled={anyBusy || !data.canWrite} onClick={() => toggleMark(cur, true, markNote).catch(() => undefined)} />
              </div>
            )}
          </div>
        </>
      )}

      {busy && (
        <div style={{ marginTop: 8 }}>
          {progress ? <ProgressIndicator label={busy} description={`${progress.done} / ${progress.total}명`} percentComplete={progress.total ? progress.done / progress.total : 0} /> : <Spinner size={SpinnerSize.small} label={busy} labelPosition="right" style={{ justifyContent: 'flex-start' }} />}
        </div>
      )}
      {note && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline onDismiss={() => setNote(undefined)} styles={{ root: { marginTop: 8 } }}>
          <DetailText text={note} />
        </MessageBar>
      )}
      {clubDone && (
        <MessageBar
          messageBarType={clubDone.tone === 'success' ? MessageBarType.success : clubDone.tone === 'warning' ? MessageBarType.warning : MessageBarType.error}
          isMultiline
          onDismiss={() => setClubDone(undefined)}
          styles={{ root: { marginTop: 8 } }}
        >
          {clubDone.text}
        </MessageBar>
      )}
      {results.map((r, i) => (
        <ResultBox key={i} r={r} onShowPw={() => setPwShow(results.reduce((a, x) => a.concat(x.passwords), [] as ICApplyResult['passwords']))} />
      ))}
      {mailAfter && <MailAfterCreate key={mailAfter.upn} graph={graph} app={app} items={[mailAfter]} source="학적변동 계정" allowed={p.allowed} autoStart />}
      {scripts.map((s, i) => (
        <ScriptBox key={i} title={s.title} script={s.script} />
      ))}

      <h4 className={styles.mySetHead}>③ 📋 학생 명단과 맞춰 보기</h4>
      <p className={styles.muted} style={{ marginTop: 0, wordBreak: 'keep-all' }}>
        학적변동 기능에 기록하지 않은 경우도 찾도록, 지금 학생 명단과 학교 학생 계정을 한 번에 견줍니다(명단에 있는데 계정이 없음 · 계정이 있는데 명단에 없음 · 반 그룹이 다름). 계정이 없는 학생은 위 목록 끝에 &apos;명단&apos;으로 붙습니다.
      </p>
      <DefaultButton text={rosterBusy ? '맞춰 보는 중…' : roster ? '다시 맞춰 보기' : '학생 명단과 맞춰 보기'} disabled={anyBusy} onClick={() => checkRoster().catch(() => undefined)} />
      {rosterErr && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline styles={{ root: { marginTop: 6 } }}>
          <DetailText text={rosterErr} />
        </MessageBar>
      )}
      {roster && (
        <div style={{ marginTop: 8 }}>
          {!roster.missing.length && !extraNow.length && !roster.wrongGroup.length && <MessageBar messageBarType={MessageBarType.success}>명단과 학교 계정이 모두 맞습니다.</MessageBar>}
          {roster.missing.length > 0 && rosterAdd.length > 0 && <p style={{ wordBreak: 'keep-all' }}>명단에 있는데 계정이 없거나 막힌 학생 {roster.missing.length}명을 위 목록 끝에 붙였습니다.</p>}
          {roster.missing.length > 0 && !rosterAdd.length && (
            <MessageBar
              messageBarType={MessageBarType.warning}
              isMultiline
              styles={{ text: { wordBreak: 'keep-all' } }}
              actions={<DefaultButton text={`그래도 목록에 붙이기(${roster.missing.length}명)`} onClick={() => setRosterAll(true)} />}
            >
              계정이 없거나 막힌 학생이 {roster.missing.length}명입니다. 새 학년도라면 ⚙️ 관리 › 새 학년도·학생 자료 › 학생 계정에서 한꺼번에 하세요.
            </MessageBar>
          )}
          {extraNow.length > 0 && <ExtraList list={extraNow} disabled={anyBusy || !data.canWrite} onPrefill={prefillExtra} />}
          {roster.wrongGroup.length > 0 && (
            <div className={styles.mcTask} style={{ marginTop: 10 }}>
              <div className={styles.mcSub}>반 그룹에 빠진 학생 ({roster.wrongGroup.length}명)</div>
              {groupedWrong(roster.wrongGroup).map(({ group, users }) => (
                <div key={group.id} style={{ display: 'flex', gap: 8, alignItems: 'center', flexWrap: 'wrap', marginTop: 4 }}>
                  <span style={{ wordBreak: 'keep-all' }}>
                    <b>{group.displayName}</b>: {users.map((u) => u.displayName).join(', ')}
                  </span>
                  <DefaultButton text="반 그룹 넣기 준비 →" disabled={!!busy || !data.canWrite} onClick={() => prefillGroup(group, users)} />
                </div>
              ))}
            </div>
          )}
        </div>
      )}

      {ask && it && v && (
        <ConfirmRun
          title={`${it.name} 학생 계정을 만들까요?`}
          lines={[
            `${v.display} (${v.local.trim().toLowerCase()}@${domain})`,
            v.groupId && data.groupMap[v.groupId] ? `반 그룹: ${data.groupMap[v.groupId].displayName}` : '반 그룹에 넣지 않습니다.',
            ...(grpNow.filter((x) => x !== v.groupId).length
              ? [
                  `더 넣을 그룹: ${grpNow
                    .filter((x) => x !== v.groupId)
                    .map((id) => (data.groupMap[id] ? `${data.groupMap[id].displayName}${isMailId(id) ? '(메일 그룹: 만든 뒤 실행기로 바로 넣음)' : ''}` : id))
                    .join(', ')}`
                ]
              : []),
            skuNow ? `라이선스: ${skuName(data.skus.find((s) => s.skuId === skuNow) || { skuPartNumber: skuNow })}` : '라이선스는 주지 않습니다.',
            pwMode === 'same' ? '처음 비밀번호: 학교 대표 비밀번호' : pwMode === 'custom' ? '처음 비밀번호: 직접 적은 비밀번호' : '처음 비밀번호: 임시 비밀번호(만든 뒤 한 번만 보여 드림)',
            force ? '첫 로그인 때 학생이 원하는 비밀번호로 바꿉니다.' : '첫 로그인 때 비밀번호를 바꾸게 하지 않습니다.',
            ...(cleanClubs([clubText]).length ? [`동아리: ${cleanClubs([clubText]).join(', ')} (만든 뒤 ${clubPlaceText(clubs)}에 적음)`] : [])
          ]}
          okText="만들기"
          onOk={() => create().catch(() => undefined)}
          onDismiss={() => setAsk(false)}
        />
      )}
      {pwShow && <PasswordDialog list={pwShow} force={ranForce} onDismiss={() => setPwShow(undefined)} />}
    </div>
  );
}

/** 그 반의 그룹 후보(이름·메일로 찾은 것 먼저, 없으면 모든 그룹) */
function classGroupOptions(groups: ICGroup[], grade: number, cls: number): ICGroup[] {
  const cg = classGroup(groups, grade, cls).group;
  const near = groups.filter((g) => {
    const c = classOfGroupName(g.displayName);
    return isClassMail(g, grade, cls) || (!!c && c.grade === grade && c.cls === cls);
  });
  const list = (cg && near.indexOf(cg) < 0 ? [cg] : []).concat(near);
  return list.length ? list : groups.filter((g) => !g.membershipRule).sort((a, b) => a.displayName.localeCompare(b.displayName, 'ko'));
}

function groupedWrong(list: IRosterCheck['wrongGroup']): { group: ICGroup; users: ICUser[] }[] {
  const m: { [id: string]: { group: ICGroup; users: ICUser[] } } = {};
  list.forEach((x) => {
    (m[x.group.id] = m[x.group.id] || { group: x.group, users: [] }).users.push(x.user);
  });
  return Object.keys(m).map((k) => m[k]);
}

function ExtraList(p: { list: IRosterCheck['extra']; disabled: boolean; onPrefill: (users: ICUser[]) => void }): React.ReactElement {
  // 이름만 다른 계정은 기본으로 고르지 않는다(표시 이름만 틀린 재학생일 수 있음)
  const [off, setOff] = React.useState<{ [id: string]: boolean }>(() => {
    const o: { [id: string]: boolean } = {};
    p.list.forEach((x) => x.nameOnly && (o[x.user.id] = true));
    return o;
  });
  const chosen = p.list.filter((x) => !off[x.user.id]).map((x) => x.user);
  return (
    <div className={styles.mcTask} style={{ marginTop: 10 }}>
      <div className={styles.mcSub}>명단에 없는 학생 계정 ({p.list.length}개)</div>
      <div className={styles.tableWrap}>
        <table className={styles.table}>
          <tbody>
            {p.list.map((x) => (
              <tr key={x.user.id}>
                <td>
                  <Checkbox ariaLabel={`${x.user.displayName} 고르기`} checked={!off[x.user.id]} onChange={(_, c) => setOff((o) => ({ ...o, [x.user.id]: !c }))} />
                </td>
                <td style={{ wordBreak: 'keep-all' }}>
                  <b>{x.user.displayName}</b>
                </td>
                <td>
                  <Upn v={x.user.userPrincipalName} />
                </td>
                <td style={{ wordBreak: 'keep-all' }}>{x.why}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <DefaultButton style={{ marginTop: 6 }} text={`선택한 ${chosen.length}개 로그인 막기 준비 →`} disabled={!chosen.length || p.disabled} onClick={() => p.onPrefill(chosen)} />
    </div>
  );
}

/**
 * 메일 그룹(배포 목록) 반 그룹에 넣는 안내(1.90.1).
 * Microsoft가 웹 앱(Graph)에서 메일 그룹 회원을 바꾸지 못하게 막아 두어(전역 관리자도 같음),
 * 1.91.0부터 메일 그룹 자동 실행기가 설정돼 있으면 '앱에서 바로 넣기'(Azure 실행기), 아니면 관리 센터에서 넣고 앱은 회원을 읽어 확인한다.
 */
function MailGroupGuide(p: {
  graph: Graph;
  app: IAppData;
  group?: ICGroup;
  upn: string;
  name: string;
  busy: boolean;
  autoStart?: boolean;
  allowed?: string[];
  onRecheck: () => void;
  onStarted: () => void;
}): React.ReactElement {
  const [copied, setCopied] = React.useState<boolean | undefined>();
  const [added, setAdded] = React.useState(false);
  const { cfg } = useRunnerConfig(p.graph, p.app);
  const usable = runnerUsable(p.graph, cfg);
  const g = p.group;
  const gName = g ? `${g.displayName}${g.mail ? `(${g.mail})` : ''}` : '반 그룹';
  const pure = !!g && !!g.mail && isRunnerGroup(g) && groupAllowed(cfg, g.mail);
  const ops: IMailOp[] = pure && g && g.mail && p.upn ? [{ g: g.mail, m: p.upn, op: 'add', name: p.name, gName: g.displayName }] : [];
  const manual = (
    <>
      <ol style={{ margin: '0 0 8px', paddingLeft: 20 }}>
        <li>&apos;계정 주소 복사&apos;를 누릅니다.</li>
        <li>&apos;관리 센터 열기&apos;를 눌러 활성 사용자 목록에서 복사한 주소를 붙여 넣어 학생을 찾고, 이름을 누릅니다.</li>
        <li>
          &apos;계정&apos; 탭의 &apos;그룹 관리&apos; › &apos;멤버십 할당&apos;에서 <b>{g ? g.displayName : '반 그룹'}</b>을 체크하고 &apos;추가&apos;를 누릅니다.
        </li>
        <li>
          여기로 돌아와 &apos;넣었는지 다시 확인&apos;을 누릅니다. 들어간 것이 확인되면 이 줄은 목록에서 빠지고, &apos;처리한 것도 보기&apos;를 켜면 &apos;✔ 처리됨&apos;으로 보입니다. 반영에 보통 몇 분, 길면 30분쯤 걸립니다. 넣은 것이
          확실하면 &apos;이미 처리함&apos;을 체크해도 됩니다.
        </li>
      </ol>
      <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', alignItems: 'center' }}>
        <DefaultButton
          text={copied ? '복사함 ✓' : '계정 주소 복사'}
          disabled={!p.upn}
          onClick={() => {
            if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(p.upn).then(() => setCopied(true), () => setCopied(false));
            else setCopied(false);
          }}
        />
        <ExternalButton text="관리 센터 열기 ↗" href="https://admin.microsoft.com/#/users" />
        <PrimaryButton text={p.busy ? '확인하는 중…' : '넣었는지 다시 확인'} disabled={p.busy} onClick={p.onRecheck} />
      </div>
      {copied === false && <div className={styles.mcErr}>복사하지 못했습니다. 주소를 직접 골라 복사해 주세요: {p.upn}</div>}
    </>
  );
  const script = g ? exchangeMemberScript(g, [p.upn], true) : undefined;
  if (usable && pure) {
    return (
      <div style={{ wordBreak: 'keep-all' }}>
        <p style={{ marginTop: 0 }}>
          {added ? (
            <>
              <b>{gName}</b>에 넣었습니다. 1~2분 뒤 이 줄이 자동으로 사라집니다.
            </>
          ) : (
            <>
              계정(<Upn v={p.upn} />
              )은 있지만 <b>{gName}</b>에는 아직 들어 있지 않습니다. 메일 그룹이라 앱이 학교 Azure의 자동 실행기로 넣습니다.
            </>
          )}
        </p>
        <MailRunBox
          graph={p.graph}
          app={p.app}
          ops={ops}
          source="학적변동 계정"
          title={`${p.name} → ${g ? g.displayName : '반 그룹'} 넣기`}
          script={script}
          scriptTitle={g ? `'${g.displayName}'에 넣기(Exchange PowerShell)` : undefined}
          allowed={p.allowed}
          noConfirm
          compact
          autoStart={p.autoStart}
          onStarted={p.onStarted}
          onDone={(r) => {
            // Exchange에서 넣은 것이 Microsoft 365(Graph) 회원 목록에 보이기까지 잠깐 걸린다
            if (r.results && r.results.some((x) => x.r === 'ok' || x.r === 'already' || x.r === 'dry')) {
              setAdded(true);
              setTimeout(p.onRecheck, 15000);
            }
          }}
        />
        {added && (
        <div style={{ marginTop: 8, display: 'flex', gap: 8, flexWrap: 'wrap', alignItems: 'center' }}>
          <DefaultButton styles={{ root: { minHeight: 32 } }} text={p.busy ? '확인하는 중…' : '들어갔는지 다시 확인'} disabled={p.busy} onClick={p.onRecheck} />
        </div>
        )}
        <details style={{ marginTop: 8 }}>
          <summary>관리 센터에서 직접 넣기</summary>
          {manual}
        </details>
      </div>
    );
  }
  return (
    <div style={{ wordBreak: 'keep-all' }}>
      <p style={{ marginTop: 0 }}>
        계정(<Upn v={p.upn} />)은 있지만 <b>{gName}</b>에는 아직 들어 있지 않습니다.{' '}
        {pure
          ? "이 그룹은 앱에서 넣을 수 없어(Microsoft가 막아 둔 메일 그룹), Microsoft 365 관리 센터에서 직접 넣어 주셔야 합니다. 관리자가 '⚙️ 관리 › 실행기 자동 작업'을 한 번 설정하면 앱에서 단추 하나로 넣을 수 있습니다."
          : '이 그룹은 자동 실행기가 맡는 반 그룹 모양이 아니라서 Microsoft 365 관리 센터에서 직접 넣어 주셔야 합니다.'}
      </p>
      {manual}
      {g && script && (
        <details style={{ marginTop: 8 }}>
          <summary>여러 명을 한꺼번에 넣을 때(PowerShell)</summary>
          <ScriptBox title={`'${g.displayName}'에 넣기(Exchange PowerShell)`} script={script} />
        </details>
      )}
    </div>
  );
}
