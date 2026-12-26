import * as React from 'react';
import { loadPrimaryPassword, savePrimaryPassword } from '../services/primaryPassword';
import { IPwSavedBar, pwSavedBar } from './M365Parts';
import { useLeaveGuard } from './useLeaveGuard';
import type * as ExcelJSType from 'exceljs';
import { Checkbox, DefaultButton, Dropdown, MessageBar, MessageBarType, PrimaryButton, ProgressIndicator, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IAppData } from '../services/config';
import { Graph, friendlyError } from '../services/graph';
import { loadExcelJS, loadWorkbook, sheetToRows, visibleFirst } from '../services/excelSplit';
import { INyIssue, INyStudent, detectKind, nextSchoolYear, readStudents, checkStudents, hasErrors } from '../services/newYear';
import { saveBlob, XLSX_TYPE } from '../services/download';
import { readJson, writeJson } from '../services/store';
import { isTestEnv } from '../services/env';
import { audit } from '../services/audit';
import { useConfirm } from './Confirm';
import { Segment } from './LookupView';
import { AppComboBox } from './Combo';
import { AcctIntro, DropZone, More, StepTitle, SubTitle, TemplateBar, TemplateGroupPick } from './AccountShared';
import { MailRunBox } from './MailRun';
import { isRunnerGroup } from '../services/exoRunner';
import { noStudentTeamIds } from '../services/noStudentGroups';
import {
  IDirStudent,
  ISaGroup,
  ISaPerson,
  ISaPlan,
  ISaSku,
  ISaStudent,
  NameFormat,
  SaAction,
  SaProfileField,
  SA_PROFILE_LABEL,
  buildPlan,
  classKey,
  classOfGroup,
  domainProblem,
  groupProblem,
  groupViaExchange,
  guessDomain,
  guessNameFormat,
  groupLicenseNotes,
  groupLicensedSchool,
  hasPrevColumns,
  isTeamGroup,
  licLateText,
  licenseShort,
  matchGroups,
  passwordProblem,
  planCounts,
  restrictPlan,
  rosterLooksNew,
  skuLabel,
  withRosterName,
  yearMismatch
} from '../services/studentAccounts';
import {
  ISaDeps,
  ISaHistory,
  ISaRun,
  ACCOUNT_LIST_HEADERS,
  HAND_OUT_HEADERS,
  IAccountList,
  RESULT_HEADERS,
  SA_HISTORY_FILE,
  UPLOAD_HEADERS,
  UPLOAD_HELP,
  UPLOAD_NEW_COLS,
  UPLOAD_OPTIONAL,
  UPLOAD_SHEET,
  UPLOAD_SHEET_PART,
  SA_SCOPES,
  SaBusyError,
  SaCall,
  accountList,
  applySaPlan,
  exchangeScript,
  exchangeOps,
  loadAllGroups,
  loadGroupUserIds,
  loadClassGroups,
  loadDirPeople,
  loadMembers,
  loadSkus,
  needsPassword,
  recheckRun,
  resultRows,
  rollbackSaRun,
  rollbackTargetRun,
  unlicensedUpns
} from '../services/studentAccountsApply';

/**
 * 관리 › 새 학년도·학생 자료 › 🎓 학생 계정(M365)
 * 1 명단 올리기 → 2 학교 계정 읽기 → 3 미리 보기 확인 → 4 라이선스·비밀번호 → 5 한 명 먼저 → 모두 바꾸기 → (기록) 다시 확인·되돌리기
 */


/** 1단계 '지금 값을 채운 양식' 단추 글자(선생님 화면과 같은 자리) */
const FILLED_TEXT = '지금 학생 명단을 채운 양식';
interface IProps {
  data: IAppData;
  graph: Graph;
  /** 관리자·M365 간편 관리센터 담당자 메일(대표 비밀번호 폴더 권한) */
  allowed?: string[];
}

interface ISources {
  dir: IDirStudent[];
  groups: ISaGroup[];
  /** 학교의 모든 그룹('추가 그룹' 칸) */
  allGroups: ISaGroup[];
  skus: ISaSku[];
  members: { [id: string]: { id: string; userPrincipalName: string; displayName?: string }[] };
  /** 관리자(매니저) 칸을 찾을 학교 계정 */
  people?: ISaPerson[];
}

const ACTION_LABEL: Record<SaAction, string> = { conflict: '⚠ 확인 필요', unmatched: '❓ 못 찾음', create: '🆕 새로 만들기', rename: '✏️ 주소 바꾸기', keep: '✔ 그대로' };
const MAX_FILE = 30 * 1024 * 1024;

function isConsentError(e: unknown): boolean {
  const m = String((e as { message?: string }).message || e);
  return /consent|AADSTS65001|AADSTS90094|interaction_required|invalid_grant/i.test(m);
}
function isRoleError(e: unknown): boolean {
  const m = String((e as { message?: string }).message || e);
  return (e as { status?: number }).status === 403 || /Authorization_RequestDenied|Insufficient privileges/i.test(m);
}
/** 그룹 고르기 목록 글: 이름에 메일 주소가 없으면 함께(110@ 같은 반 메일 그룹 구분), 메일 그룹 표시 */
const groupText = (g: ISaGroup): string => `${g.displayName}${g.mail && g.displayName.indexOf(g.mail) < 0 ? ` (${g.mail})` : ''}${groupViaExchange(g) ? ' · 메일 그룹(명령 파일)' : ''}`;
const CONSENT_TEXT = "학생 계정을 바꾸는 권한이 아직 승인되지 않았습니다. 처음 한 번은 전역 관리자 계정으로 이 화면을 열어 동의 창에서 '조직을 대신하여 동의'에 표시하고 수락해 주세요(사용자 관리자 역할로는 동의할 수 없습니다). 창이 뜨지 않으면 Teams 대신 브라우저에서 앱을 열어 다시 해 주세요.";
const ROLE_TEXT = '이 계정에 학생 계정을 바꿀 역할이 없습니다. 사용자 관리자(또는 전역 관리자) 역할이 있는 계정으로 로그인해 주세요. 역할이 있는데도 이렇게 나오면 앱 권한 승인을 확인해 주세요.';

type ExcelBook = ExcelJSType.Workbook;

/** '학생 명단(올리기 양식)' 시트 + '작성 방법' 시트. rows가 비면 빈 양식 */
export function addUploadSheets(wb: ExcelBook, rows: string[][], part?: boolean): void {
  const ws = wb.addWorksheet(part ? UPLOAD_SHEET_PART : UPLOAD_SHEET);
  ws.addRow(UPLOAD_HEADERS);
  rows.forEach((r) => ws.addRow(r));
  // 학년·반·번호는 숫자로 적게 두고, 이름·학번·계정·참고는 글자(10101이 숫자로 바뀌지 않게)
  UPLOAD_HEADERS.forEach((_, i) => {
    if (i >= 3) ws.getColumn(i + 1).numFmt = '@';
  });
  [6, 5, 6, 12, 14, 24, 30, 10, 30, 26, 30, 30, 10, 12, 12, 14, 50].forEach((w, i) => (ws.getColumn(i + 1).width = w));
  const head = ws.getRow(1);
  head.font = { bold: true };
  head.eachCell((cell, col) => {
    // 새 학년도 값 칸(노랑), 바꿀 때만 적는 칸(연두), 지금 계정 칸(회색), 참고 칸(옅은 회색)을 색으로 나눈다
    const h = UPLOAD_HEADERS[col - 1];
    const color = col <= UPLOAD_NEW_COLS ? 'FFFFF2CC' : UPLOAD_OPTIONAL.indexOf(h) >= 0 ? 'FFE2EFDA' : col < UPLOAD_HEADERS.length ? 'FFE7E6E6' : 'FFF2F2F2';
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: color } };
  });
  ws.views = [{ state: 'frozen', ySplit: 1 }];
  const help = wb.addWorksheet('작성 방법');
  help.addRow(['학생 계정(M365) 새 학년도 학생 명단 작성 방법']).font = { bold: true };
  UPLOAD_HELP.forEach((t) => help.addRow([`• ${t}`]));
  help.getColumn(1).width = 120;
  help.getColumn(1).alignment = { wrapText: true, vertical: 'top' };
}

/** 빈 올리기 양식 */
export async function uploadTemplateBook(): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  addUploadSheets(wb, []);
  return (await wb.xlsx.writeBuffer()) as ArrayBuffer;
}

/**
 * 지금 학생 계정 명단(지급 명단): '전체'(관리자용, 모든 열) + 반별 시트(나눠 줄 열만: 로그인되는 학번 모양 계정). 비밀번호는 없음
 */
export async function accountListBook(list: IAccountList, part?: boolean): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  // 맨 앞 시트 = 올리기 양식(고쳐서 그대로 '2. 고쳐서 올리기'에 올림. 올릴 때 앱은 학생 명단 모양의 첫 시트를 읽음)
  addUploadSheets(wb, list.upload, part);
  const num = (v: string): number | string => (/^\d+$/.test(v) ? Number(v) : v);
  const thin = { style: 'thin' as const };
  const sheet = (name: string, headers: string[], rows: (string | number)[][], widths: number[], textCols: number[], handOut: boolean): void => {
    const ws = wb.addWorksheet(name, {
      pageSetup: { orientation: handOut ? 'portrait' : 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0, paperSize: 9, printTitlesRow: '1:1' }
    });
    if (handOut) ws.headerFooter = { oddHeader: `&C${name} 학생 계정 지급 명단`, oddFooter: '&C&P / &N' };
    ws.addRow(headers);
    ws.getRow(1).font = { bold: true };
    textCols.forEach((i) => (ws.getColumn(i + 1).numFmt = '@'));
    rows.forEach((r) => ws.addRow(r));
    ws.columns.forEach((c, i) => (c.width = widths[i] || 12));
    ws.views = [{ state: 'frozen', ySplit: 1 }];
    if (!handOut) ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: headers.length } };
    if (handOut)
      // 손으로 적는 칸이 종이에 보이게 테두리·줄 높이
      ws.eachRow((row) => {
        row.height = 24;
        row.eachCell({ includeEmpty: true }, (cell) => {
          cell.border = { top: thin, left: thin, bottom: thin, right: thin };
          cell.alignment = { vertical: 'middle' };
        });
      });
  };
  // 학년·반·번호는 숫자로(엑셀에서 정렬이 맞게), 나머지는 글자
  sheet(
    '계정 자세히(관리자용)',
    ACCOUNT_LIST_HEADERS,
    list.rows.map((r) => r.map((v, i) => (i < 3 ? num(v) : v))),
    [6, 5, 6, 8, 12, 30, 30, 22, 14, 30, 8, 12, 40],
    ACCOUNT_LIST_HEADERS.map((_, i) => i).filter((i) => i >= 3),
    false
  );
  list.sheets.forEach((sh) => sheet(sh.name, HAND_OUT_HEADERS, sh.rows.map((r) => r.map((v, i) => (i === 0 ? num(v) : v))), [6, 8, 12, 32, 22, 12, 14], [1, 2, 3, 4, 5, 6], true));
  return (await wb.xlsx.writeBuffer()) as ArrayBuffer;
}

/** 결과 엑셀: '전체' + 반별 시트(담임께 그 반만 나눠 줄 수 있게). 비밀번호는 넣지 않음 */
async function resultBook(plan: ISaPlan, run?: ISaRun): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  const rows = resultRows(plan, run);
  const add = (name: string, list: string[][]): void => {
    const ws = wb.addWorksheet(name);
    ws.addRow(RESULT_HEADERS);
    ws.getRow(1).font = { bold: true };
    RESULT_HEADERS.forEach((_, i) => (ws.getColumn(i + 1).numFmt = '@'));
    list.forEach((r) => ws.addRow(r));
    ws.columns.forEach((c, i) => (c.width = [6, 5, 6, 10, 30, 30, 12, 14, 50][i] || 12));
    ws.views = [{ state: 'frozen', ySplit: 1 }];
  };
  add('전체', rows);
  const classes = Array.from(new Set(rows.map((r) => `${r[0]}-${r[1]}`)));
  classes.forEach((k) => add(k, rows.filter((r) => `${r[0]}-${r[1]}` === k)));
  const guide = wb.addWorksheet('학생 안내');
  [
    '• 로그인은 새 계정 주소로만 됩니다(옛 주소는 메일을 받는 별칭).',
    '• 처음 로그인할 때 학교 대표 비밀번호를 넣고, 바로 자기 비밀번호로 바꿉니다.',
    '• 주소가 바뀐 학생의 OneDrive 공유 링크는 끊겨 다시 공유해야 합니다. 반영에 몇 시간 걸릴 수 있습니다.',
    '• OneNote 전자 필기장은 닫았다가 다시 열고, OneDrive 동기화 오류가 나면 동기화 앱을 다시 시작합니다.',
    '• 학교 PC·태블릿·휴대폰의 Teams·Office 앱은 로그아웃 뒤 새 주소로 다시 로그인합니다. Authenticator 앱에 등록한 계정은 지우고 다시 등록합니다.',
    '• 예전 메일 주소로 가입한 다른 사이트는 그 사이트에서 이메일을 새 주소로 바꿉니다.'
  ].forEach((t) => guide.addRow([t]));
  guide.getColumn(1).width = 110;
  return (await wb.xlsx.writeBuffer()) as ArrayBuffer;
}

const RECHECKING = '주소·메일 별칭을 다시 확인하는 중…';

export function AdminStudentAccounts(props: IProps): React.ReactElement {
  const { data, graph } = props;
  const test = isTestEnv();
  const defaultYear = nextSchoolYear();
  const [year, setYear] = React.useState(defaultYear);
  const [file, setFile] = React.useState<{ name: string; part?: boolean; list: INyStudent[]; moved: number[]; warns: string[] } | undefined>();
  /** 양식 받기: 지금 값을 채울 그룹(비면 전체) */
  const [tplGroup, setTplGroup] = React.useState('');
  const [tplGroups, setTplGroups] = React.useState<{ list?: ISaGroup[]; busy?: boolean; err?: string }>({});
  const [readErr, setReadErr] = React.useState<string[]>([]);
  const [busy, setBusy] = React.useState<string | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  const [msg, setMsg] = React.useState<string | undefined>();
  /** 대표 비밀번호 저장 결과(바꾸기 결과 막대와 따로 두어 덮어써지지 않게) */
  const [pwNote, setPwNote] = React.useState<IPwSavedBar | undefined>();
  const [src, setSrc] = React.useState<ISources | undefined>();
  const [domain, setDomain] = React.useState('');
  const [nameFormat, setNameFormat] = React.useState<NameFormat>('name');
  const [groupPick, setGroupPick] = React.useState<{ [k: string]: string }>({});
  const [manual, setManual] = React.useState<{ [id: string]: string }>({});
  /** 직접 고른 것 가운데 그대로 바꾸기를 끝낸 것(떠날 때 다시 묻지 않게) */
  const [manualDone, setManualDone] = React.useState<{ [id: string]: string }>({});
  const [createUnmatched, setCreateUnmatched] = React.useState(false);
  /** 지금 학생 계정 명단 받기 상태 */
  const [list, setList] = React.useState<{ busy?: string; err?: string; msg?: string }>({});
  const [acceptByName, setAcceptByName] = React.useState(false);
  const [skuId, setSkuId] = React.useState<string>('');
  /** 학생 라이선스를 그룹으로 주는 학교로 보임(새 계정 라이선스 기본 '넣지 않음') */
  const [groupLic, setGroupLic] = React.useState(false);
  const [password, setPassword] = React.useState('');
  // 저장해 둔 학교 대표 비밀번호(관리자 기록 폴더, 1.89.0)를 미리 채운다
  const [savedPw, setSavedPw] = React.useState('');
  const [keepPw, setKeepPw] = React.useState(false);
  React.useEffect(() => {
    let live = true;
    loadPrimaryPassword(graph, data.settingsLoc)
      .then((v) => {
        if (!live || !v) return;
        setSavedPw(v);
        setPassword((cur) => cur || v);
      })
      .catch(() => undefined);
    return () => {
      live = false;
    };
  }, [graph, data.settingsLoc]);
  const [resetPassword, setResetPassword] = React.useState(true);
  const [filter, setFilter] = React.useState<SaAction | 'all'>('all');
  const [trialId, setTrialId] = React.useState<string>('');
  const [trialDone, setTrialDone] = React.useState(false);
  const [skipTrial, setSkipTrial] = React.useState(false);
  const [progress, setProgress] = React.useState<{ done: number; total: number; text: string } | undefined>();
  // 못 찾은 학생마다 직접 고른 계정이 있으면(아직 바꾸지 않음) 떠나기 전에 묻는다
  useLeaveGuard(!!progress || busy === RECHECKING ? 'busy' : Object.keys(manual).some((id) => !!manual[id] && manual[id] !== manualDone[id]) && 'dirty');
  const [run, setRun] = React.useState<ISaRun | undefined>();
  const [runPlan, setRunPlan] = React.useState<ISaPlan | undefined>();
  const [history, setHistory] = React.useState<ISaHistory | undefined>();
  const [confirm, confirmEl] = useConfirm();

  const call: SaCall = React.useCallback(<T,>(m: string, p: string, b?: unknown) => graph.call<T>(m, p, b, undefined, SA_SCOPES), [graph]);
  const loadHistory = React.useCallback(
    (): Promise<ISaHistory | undefined> =>
      readJson<ISaHistory>(graph, data.settingsLoc, SA_HISTORY_FILE).then(
        // 기록 파일이 깨졌으면(직접 고침 등) 빈 기록으로 보고 새로 쓴다
        (h) => (h && Array.isArray(h.runs) ? h : undefined),
        (e) => {
          if (e instanceof SyntaxError) return undefined;
          throw e;
        }
      ),
    [graph, data.settingsLoc]
  );
  const deps = (onProgress?: ISaDeps['onProgress']): ISaDeps => ({
    call,
    loadHistory,
    saveHistory: (h) => writeJson(graph, data.settingsLoc, SA_HISTORY_FILE, h),
    me: { mail: data.me.mail || data.me.userPrincipalName, name: data.me.displayName },
    test,
    onProgress,
    noStudentTeams: noStudentTeamIds(data.settings)
  });

  React.useEffect(() => {
    loadHistory()
      .then(setHistory)
      .catch(() => undefined);
  }, [loadHistory]);

  const addFile = async (f: File): Promise<void> => {
    setReadErr([]);
    setSrc(undefined);
    setRun(undefined);
    setTrialDone(false);
    if (!/\.xls[xm]$/i.test(f.name)) return setReadErr([`${f.name}: 엑셀(.xlsx) 파일만 올릴 수 있습니다.`]);
    if (f.size > MAX_FILE) return setReadErr([`${f.name}: 파일이 너무 큽니다(30MB까지).`]);
    setBusy('파일을 읽는 중…');
    try {
      const wb = await loadWorkbook(f.name, await f.arrayBuffer());
      // 올리기 양식 시트가 있으면 그 시트만 읽는다(받은 명단의 '계정 자세히'·반별 시트는 지금 학년·반이라 잘못 바뀔 수 있음)
      // 엑셀이 '(2)'를 붙이는 등 이름이 조금 바뀌어도 앞부분으로 찾는다
      const named = visibleFirst(wb.worksheets).find((w) => w.name.replace(/\s/g, '').indexOf('학생명단(올리기') === 0);
      let rows: string[][] | undefined;
      // 1.94 양식은 '이름' 칸 없이 성·이름(성 빼고)·표시 이름으로 학생 이름을 만든다(예전 양식은 그대로)
      if (named) {
        rows = withRosterName(sheetToRows(named));
        if (detectKind(rows) !== 'student') {
          setReadErr([`${f.name}: '${UPLOAD_SHEET}' 시트의 머리글(학년·반·번호·성·이름(성 빼고)·표시 이름)을 찾지 못했습니다. 머리글 줄을 지우거나 이름을 바꾸지 않았는지 확인해 주세요.`]);
          return;
        }
      } else {
        for (const w of visibleFirst(wb.worksheets)) {
          const r = withRosterName(sheetToRows(w));
          if (detectKind(r) === 'student') {
            rows = r;
            break;
          }
        }
      }
      if (!rows) {
        setReadErr([`${f.name}: 학생 명단 시트(학번 또는 학년·반·번호, 이름 머리글)를 찾지 못했습니다.`]);
        return;
      }
      // 이 화면에서 받은 '계정 자세히'·반별 지급 명단·결과 시트를 올리기 양식 대신 올린 경우(지금 학년·반이 그대로라 막는다)
      const head = rows.slice(0, 30).find((r) => detectKind([r]) === 'student') || [];
      // 머리글 이름이 'MS 계정'으로 바뀐 뒤의 시트와 예전에 받은 시트('계정(로그인 주소)')를 모두 알아본다
      if (head.some((h) => /^(확인할점|기본메일|처음비밀번호|받은확인|할일|(ms)?계정로그인주소)/i.test(String(h).replace(/[\s()]/g, '')))) {
        setReadErr([`${f.name}: 이 시트는 '${FILLED_TEXT}'의 확인용 시트(계정 자세히·반별 지급 명단·결과)입니다. 첫 시트 '${UPLOAD_SHEET}'에 새 학년·반·번호를 채워 올려 주세요.`]);
        return;
      }
      const r = readStudents(rows);
      // 'MS 계정이 없는 학생' 알림은 명단 엑셀용이라 뺀다(이 화면은 '새 계정' 칸이나 학번으로 주소를 정함)
      const issues: INyIssue[] = r.issues.concat(checkStudents(r.list)).filter((i) => !(i.level === 'warn' && /^MS 계정이 없는 학생/.test(i.text)));
      // 줄 번호는 줄이지 않고 이어진 것은 '2~340'처럼 묶어 모두 보인다
      const ranges = (rs: number[]): string => {
        const out: string[] = [];
        rs.slice().sort((x, y) => x - y).forEach((n) => {
          const last = out[out.length - 1];
          const m = last ? /^(\d+)(?:~(\d+))?$/.exec(last) : undefined;
          const end = m ? Number(m[2] || m[1]) : NaN;
          if (m && n === end + 1) out[out.length - 1] = `${m[1]}~${n}`;
          else if (!(m && n === end)) out.push(String(n));
        });
        return out.join(', ');
      };
      const rowText = (i: INyIssue): string => `${i.text}${i.rows && i.rows.length ? ` (엑셀 ${ranges(i.rows)}번째 줄)` : ''}`;
      if (hasErrors(issues) || !r.list.length) {
        const errs = issues.filter((i) => i.level === 'error').map(rowText);
        // 받은 명단을 새 학년·반·번호를 다 채우지 않고 올린 경우
        const blankHint = errs.some((t) => /비었거나/.test(t)) && head.some((h) => String(h).replace(/\s/g, '') === '지난학번') ? [`받은 명단 파일이면 모든 줄에 새 학년·반·번호를 빠짐없이 채우고, 졸업생·전출생 줄은 지운 뒤 다시 올려 주세요.`] : [];
        const nameHint = errs.some((t) => /이름/.test(t)) && head.some((h) => String(h).replace(/\s/g, '') === '표시이름') ? [`이 양식에는 따로 '이름' 칸이 없습니다. 모든 학생 줄에 성·이름(성 빼고)이나 표시 이름 중 하나를 적어 주세요.`] : [];
        setReadErr(errs.concat(blankHint, nameHint, r.list.length || errs.length ? [] : ['학생 줄이 없습니다.']));
        return;
      }
      // 전출·자퇴·휴학 등으로 적힌 줄은 기본으로 하지 않는다(직접 고르면 진행)
      const movedIssue = issues.find((i) => i.level === 'warn' && /전출·자퇴·휴학/.test(i.text));
      setFile({ name: f.name, part: !!named && /일부/.test(named.name), list: r.list, moved: (movedIssue && movedIssue.rows) || [], warns: issues.filter((i) => i.level === 'warn').map(rowText) });
      setManual({});
      setManualDone({});
    } catch (e) {
      setReadErr([`${f.name}: 읽지 못했습니다(${friendlyError(e)}). 암호가 걸린 파일이면 암호를 풀고 올려 주세요.`]);
    } finally {
      setBusy(undefined);
    }
  };

  /** keepResult: 바꾼 뒤 다시 읽을 때 결과·고른 그룹은 그대로 둔다 */
  const load = async (keepResult?: boolean): Promise<void> => {
    if (!keepResult) {
      setErr(undefined);
      setRun(undefined);
    }
    try {
      setBusy('권한을 확인하는 중…(처음이면 동의 창이 뜹니다)');
      await call('GET', '/me?$select=id');
      setBusy('학교 학생 계정·반 그룹·라이선스를 읽는 중…');
      const [{ students: dir, people }, allGroups, skus] = await Promise.all([loadDirPeople(call), loadAllGroups(call), loadSkus(call).catch(() => [] as ISaSku[])]);
      const groups = allGroups.filter((g) => !!classOfGroup(g));
      const auto = matchGroups(groups);
      const pick: { [k: string]: string } = {};
      Object.keys(auto).forEach((k) => {
        // 회원을 바꿀 수 있는 그룹(앱이 직접 또는 메일 그룹 명령 파일)이 하나뿐이면 그것. 여럿이면 직접 고르게(동적·동기화 그룹은 빼고)
        const ok = auto[k].filter((g) => !groupProblem(g));
        if (ok.length === 1) pick[k] = ok[0].id;
        else if (!ok.length && auto[k].length === 1) pick[k] = auto[k][0].id;
      });
      setBusy('반 그룹의 지금 회원을 읽는 중…');
      const members = await loadMembers(call, groups.map((g) => g.id));
      setSrc({ dir, groups, allGroups, skus, members, people });
      if (!keepResult) setGroupPick(pick);
      setDomain((d) => d || guessDomain(data.students, dir, data.me.userPrincipalName));
      setNameFormat(guessNameFormat(dir));
      // 그룹으로 라이선스를 주는 학교면 '넣지 않음'(새 계정은 그룹에서 받음), 아니면 학생용 라이선스. 없으면 '넣지 않음'으로 두고 직접 고르게
      const viaGroup = groupLicensedSchool(dir);
      setGroupLic(viaGroup);
      if (!skuId) setSkuId(viaGroup ? '' : skus[0] && /STUDENT|STUUSE/.test(skus[0].skuPartNumber) ? skus[0].skuId : '');
    } catch (e) {
      setErr(isConsentError(e) ? CONSENT_TEXT : isRoleError(e) ? ROLE_TEXT : `읽지 못했습니다: ${friendlyError(e)}`);
    } finally {
      setBusy(undefined);
    }
  };

  const rosterIsNew = !!file && rosterLooksNew(file.list, data.students);
  const domainErr = src ? domainProblem(domain) : undefined;
  const plan: ISaPlan | undefined = React.useMemo(() => {
    if (!file || !src || domainProblem(domain)) return undefined;
    const byId: { [id: string]: ISaGroup } = {};
    src.groups.forEach((g) => (byId[g.id] = g));
    const groupOf: { [k: string]: ISaGroup | undefined } = {};
    Object.keys(groupPick).forEach((k) => {
      if (groupPick[k] && byId[groupPick[k]]) groupOf[k] = byId[groupPick[k]];
    });
    return buildPlan({
      year,
      domain: domain.trim().toLowerCase(),
      nameFormat,
      list: file.list,
      current: data.students,
      dir: src.dir,
      groupOf,
      members: src.members,
      manual,
      createUnmatched,
      acceptByName,
      rosterIsNew,
      partial: file.part || undefined,
      excludeRows: file.moved,
      allGroups: src.groups,
      extraGroups: src.allGroups,
      skus: src.skus,
      people: src.people,
      newSku: skuId || undefined,
      unlicensed: unlicensedUpns(history),
      noStudentTeams: noStudentTeamIds(data.settings)
    });
  }, [file, src, domain, groupPick, year, nameFormat, manual, createUnmatched, acceptByName, rosterIsNew, data.students, data.settings, skuId, history]);
  /** 바뀌는 학생(주소·새 계정, 또는 주소 그대로라도 계정 정보·반 그룹·라이선스가 바뀌는 학생) */
  const touched: { [id: string]: string } = {};
  if (plan) {
    const uidToSid: { [uid: string]: string } = {};
    plan.students.forEach((s) => {
      if (s.userId) uidToSid[s.userId] = s.id;
      if (s.action === 'rename') touched[s.id] = '주소 바꾸기';
      else if (s.action === 'create') touched[s.id] = '새로 만들기';
    });
    (plan.profiles || []).forEach((x) => (touched[x.id] = touched[x.id] || '주소 그대로 · 계정 정보'));
    (plan.managers || []).forEach((x) => (touched[x.id] = touched[x.id] || '주소 그대로 · 관리자(매니저)'));
    (plan.licenses || []).forEach((x) => (touched[x.id] = touched[x.id] || '주소 그대로 · 라이선스'));
    plan.groups.forEach((g) =>
      g.add.concat(g.remove).forEach((m) => {
        const sid = m.userId ? uidToSid[m.userId] : undefined;
        if (sid) touched[sid] = touched[sid] || '주소 그대로 · 반 그룹';
      })
    );
  }
  const touchedCount = Object.keys(touched).length;
  // '추가 그룹' 칸의 그룹은 회원을 아직 안 읽었으면 읽는다(이미 든 학생은 넣기에서 빼려고)
  const extraIds = plan ? plan.groups.map((g) => g.groupId).filter((id) => src && !src.members[id]) : [];
  const extraKey = extraIds.join(',');
  React.useEffect(() => {
    if (!extraIds.length || !src) return undefined;
    let live = true;
    loadMembers(call, extraIds)
      .then((m) => live && setSrc((x) => (x ? { ...x, members: { ...x.members, ...m } } : x)))
      .catch(() => {
        // 못 읽으면 빈 목록으로 두고 넣기만 함(이미 든 학생은 '이미 있음'으로 끝남)
        if (!live) return;
        setSrc((x) => {
          if (!x) return x;
          const m = { ...x.members };
          extraIds.forEach((id) => (m[id] = m[id] || []));
          return { ...x, members: m };
        });
      });
    return () => {
      live = false;
    };
  }, [extraKey]);
  const counts = plan ? planCounts(plan) : undefined;
  const short = plan && src ? licenseShort(plan, src.skus, skuId || undefined) : [];
  const licGroupNotes = plan && src ? groupLicenseNotes(plan, src.dir, src.allGroups, skuId || undefined, src.members) : [];
  /** 앱이 바꾸는 그룹에서 빠지고 메일 그룹(명령 파일)으로 들어가는 학생 수 */
  const mixedMove = plan
    ? (() => {
        const exAdd: { [k: string]: boolean } = {};
        plan.groups.filter((g) => g.exchange).forEach((g) => g.add.forEach((m) => (exAdd[m.userId || m.upn] = true)));
        const ids: { [k: string]: boolean } = {};
        plan.groups.filter((g) => !g.exchange).forEach((g) => g.remove.forEach((m) => exAdd[m.userId] && (ids[m.userId] = true)));
        return Object.keys(ids).length;
      })()
    : 0;
  const teamClasses = plan && src ? plan.groups.filter((g) => src.groups.some((x) => x.id === g.groupId && isTeamGroup(x))).map((g) => `${g.grade}-${g.cls}`) : [];
  const prevCols = file ? hasPrevColumns(file.list) : undefined;
  const sku = src && src.skus.find((s) => s.skuId === skuId);
  const needPw = !!plan && needsPassword(plan, resetPassword);
  const pwProblem = needPw ? passwordProblem(password) : undefined;
  const classKeys = file
    ? Array.from(new Set(file.list.map((s) => classKey(s.grade, s.cls)))).sort((a, b) => {
        const [ag, ac] = a.split('-').map(Number);
        const [bg, bc] = b.split('-').map(Number);
        return ag - bg || ac - bc;
      })
    : [];
  const unpicked = classKeys.filter((k) => !groupPick[k]).length;
  const rbTarget = rollbackTargetRun(history);
  const ym = plan ? yearMismatch(plan) : undefined;
  const historyTrial = !!history && history.runs.some((r) => r.trial && !r.rolledBackAt && r.year === year && r.status === 'done' && r.items.some((x) => x.status === 'done' || x.status === 'simulated'));
  const trialOk = trialDone || historyTrial || skipTrial;

  const doRun = async (trial: boolean, force?: boolean): Promise<void> => {
    if (!plan || !counts) return;
    const p = trial ? restrictPlan(plan, trialId) : plan;
    const c = planCounts(p);
    if (!c.create && !c.rename && !c.groupAdd && !c.groupRemove && !c.license && !c.profile && !c.manager) return setErr(c.exAdd || c.exRemove ? "앱이 바로 바꿀 것은 없습니다. 메일 그룹은 아래 '📬 메일 그룹 회원 바꾸기'에서 바꿔 주세요." : '바꿀 것이 없습니다.');
    const pwNeeded = needsPassword(p, resetPassword);
    if (pwNeeded && passwordProblem(password)) return setErr(`학교 대표 비밀번호: ${passwordProblem(password)}`);
    if (!force) {
      if (c.create && sku && sku.enabled - sku.consumed < c.create && !(await confirm(`남은 라이선스(${Math.max(0, sku.enabled - sku.consumed)}개)가 새로 만들 계정(${c.create}개)보다 적습니다.\n모자란 계정은 라이선스 없이 만들어져 메일·Teams를 못 씁니다. 졸업생 라이선스를 먼저 회수하는 것을 권합니다.\n그래도 계속할까요?`, '계속'))) return;
      const who = trial && p.students[0] ? `${p.students[0].id} ${p.students[0].name} 학생 한 명만 먼저 바꿉니다.` : `${year}학년도 학생 계정을 바꿉니다.`;
      const pwTargets = [c.create ? `새 계정 ${c.create}개` : '', resetPassword && c.rename ? `주소 바꾸는 학생 ${c.rename}명` : ''].filter((x) => x).join('와 ');
      const lines = [
        who,
        c.rename ? `• 계정 주소 바꾸기 ${c.rename}명${c.byName ? ` (이 가운데 이름으로만 찾은 학생 ${c.byName}명)` : ''}` : '',
        c.create ? `• 새 계정 만들기 ${c.create}명${c.transfer ? ` (못 찾아 새로 만드는 2·3학년 ${c.transfer}명)` : ''} · 라이선스: ${sku ? skuLabel(sku) : '넣지 않음'}` : '',
        c.groupAdd || c.groupRemove ? `• 반 그룹 넣기 ${c.groupAdd}명 · 빼기 ${c.groupRemove}명` : '',
        c.profile ? `• 계정 정보(성·이름·직함 등) 바꾸기 ${c.profile}명` : '',
        c.manager ? `• 관리자(매니저) 바꾸기 ${c.manager}명${(p.managers || []).some((x) => !x.after) ? `(지우기 ${(p.managers || []).filter((x) => !x.after).length}명 포함)` : ''}` : '',
        c.license ? `• 라이선스 바꾸기 ${c.license}명 (넣기 ${p.licenses.reduce((t, l) => t + l.add.length, 0)}개 · 빼기 ${p.licenses.reduce((t, l) => t + l.remove.length, 0)}개)` : '',
        c.exAdd || c.exRemove ? `• 메일 그룹 넣기 ${c.exAdd}명 · 빼기 ${c.exRemove}명은 끝난 뒤 아래 '📬 메일 그룹 회원 바꾸기'에서 바꿉니다.` : '',
        !trial && short.length ? `• ⚠ 라이선스가 모자랍니다: ${short.map((x) => `${x.name} ${x.need - x.free}개`).join(', ')} (졸업생 라이선스를 먼저 회수해 주세요)` : '',
        !trial && counts.unmatched + counts.conflict ? `• 못 찾음·확인 필요 ${counts.unmatched + counts.conflict}명은 건너뜁니다.` : '',
        !trial && unpicked ? `• 그룹을 정하지 않은 반 ${unpicked}개는 그룹 작업을 하지 않습니다.` : '',
        ym ? `• ⚠ 지금 계정 주소가 대부분 ${ym.seen}로 시작합니다. ${year}학년도가 맞는지 확인해 주세요(보통 ${ym.expected}).` : '',
        pwNeeded ? `\n⚠ 되돌릴 수 없음: ${pwTargets}의 비밀번호가 학교 대표 비밀번호가 됩니다. 주소는 학번으로 짐작할 수 있어, 학생이 처음 로그인해 바꾸기 전까지는 다른 학생이 들어갈 수 있습니다. 배부 직전(개학 전날·당일)에 하는 것을 권합니다.` : '',
        !trial && !trialDone && !historyTrial ? '\n⚠ 한 명 먼저 해 보지 않고 바로 합니다.' : '',
        test ? '\n테스트 주소라 실제로는 바꾸지 않고 시험으로만 기록합니다.' : '\n주소·그룹·라이선스·만든 계정은 되돌릴 수 있습니다(비밀번호는 제외).'
      ].filter((x) => x);
      if (!(await confirm(lines.join('\n'), trial ? '한 명 바꾸기' : `${touchedCount}명 바꾸기`))) return;
    }
    setErr(undefined);
    setMsg(undefined);
    setPwNote(undefined);
    if (pwNeeded && keepPw && password !== savedPw) {
      await savePrimaryPassword(graph, data.settingsLoc, password, data.me.displayName, props.allowed || [], data.me.mail || data.me.userPrincipalName || '').then(
        (r) => {
          setSavedPw(password);
          // 예전 모양(글자 그대로) 파일을 새 모양으로 바꿨으면 알린다(휴지통에 남았으면 비우는 '남은 일'을 노랑으로, R2U-21·R3F-17)
          if (r && r.converted) setPwNote(pwSavedBar('대표 비밀번호를 저장했습니다.', r));
        },
        // 저장 실패는 성공(초록) 막대가 아니라 노랑으로: 계정 바꾸기는 이어서 하므로 다음에 다시 저장하도록
        (e) => setPwNote({ level: 'warn', text: `대표 비밀번호를 저장하지 못했습니다(${friendlyError(e)}). 계정 바꾸기는 이어서 합니다. 다음에 다시 저장해 주세요.` })
      );
    }
    setProgress({ done: 0, total: 1, text: '시작하는 중…' });
    try {
      const r = await applySaPlan(
        deps((done, total, text) => setProgress({ done, total, text })),
        p,
        { password: pwNeeded ? password : undefined, resetPassword: resetPassword && c.rename > 0, skuId: skuId || undefined, usageLocation: 'KR', force },
        trial
      );
      setRun(r);
      setRunPlan(p);
      if (trial) setTrialDone(r.status === 'done' || !!r.test);
      const bad = r.items.filter((x) => x.status === 'failed').map((x) => x.label.split(' ')[0]);
      const used: { [id: string]: string } = { ...manualDone };
      p.students.forEach((x) => manual[x.id] && bad.indexOf(x.id) < 0 && (used[x.id] = manual[x.id]));
      setManualDone(used);
      audit('admin', `학생 계정 바꾸기${trial ? '(한 명 먼저)' : ''}${test ? '(시험)' : ''}`, r.items.filter((x) => x.status === 'done').length, r.status);
      setHistory(await loadHistory());
      // 끝난 뒤 다시 읽어 미리 보기를 새로(남은 것만 보이게)
      if (!test) await load(true);
    } catch (e) {
      if (e instanceof SaBusyError && e.mine) {
        setProgress(undefined);
        if (await confirm(e.message, '계속')) await doRun(trial, true);
        return;
      }
      setErr(e instanceof SaBusyError ? e.message : isConsentError(e) ? CONSENT_TEXT : isRoleError(e) ? ROLE_TEXT : `바꾸지 못했습니다: ${friendlyError(e)}`);
    } finally {
      setProgress(undefined);
      // 모두 바꾸기 뒤에는 성공·실패와 상관없이 대표 비밀번호를 화면에서도 지운다
      if (!trial) setPassword('');
    }
  };

  const doRollback = async (r: ISaRun): Promise<void> => {
    const n = (k: string): number => r.items.filter((x) => x.kind === k && (x.status === 'done' || x.status === 'todo')).length;
    const created = r.items.filter((x) => x.kind === 'create' && !x.adopted && (x.status === 'done' || x.status === 'todo')).length;
    const days = Math.floor((Date.now() - Date.parse(r.at)) / 86400000);
    const lines = [
      `${new Date(r.at).toLocaleString()}에 바꾼 것을 되돌립니다.`,
      days >= 3 ? `⚠ 바꾼 지 ${days}일이 지났습니다. 학생들이 이미 새 주소로 쓰고 있으면 다시 혼란스러울 수 있습니다.` : '',
      `• 계정 주소 ${n('rename')}명을 옛 주소로(그사이 다시 바뀐 계정은 건너뜀)`,
      `• 반 그룹: 넣은 ${n('groupAdd')}명 빼고, 뺀 ${n('groupRemove')}명 다시 넣기`,
      n('profile') ? `• 계정 정보(성·이름·직함 등) ${n('profile')}명을 바꾸기 전 값으로(그사이 다시 바뀐 칸은 그대로)` : '',
      n('manager') ? `• 관리자(매니저) ${n('manager')}명을 예전 값으로(그사이 다시 바뀐 학생은 그대로)` : '',
      created ? `• 이번에 만든 계정 ${created}개 지우기 — 학생이 이미 쓰기 시작했다면 그 학생의 메일·파일도 함께 사라집니다(30일 안에는 관리 센터에서 복구 가능)` : '',
      '• 비밀번호 초기화는 되돌릴 수 없습니다.',
      '• 되돌린 학생은 다시 옛 주소로 로그인해야 합니다. 새 주소는 그 학생 계정에 남아, 같은 주소를 다른 학생에게 주려면 학교 전산 담당자의 정리가 필요할 수 있습니다.'
    ].filter((x) => x);
    if (!(await confirm(lines.join('\n'), '되돌리기'))) return;
    setErr(undefined);
    setMsg(undefined);
    setProgress({ done: 0, total: 1, text: '되돌리는 중…' });
    try {
      const out = await rollbackSaRun(deps((done, total, text) => setProgress({ done, total, text })), r.at, { deleteCreated: created > 0 });
      const bad = out.rolledBackAt ? [] : out.items.filter((x) => x.error && (x.status === 'done' || x.status === 'todo' || x.status === 'failed'));
      audit('admin', '학생 계정 바꾸기 되돌림', undefined, bad.length ? `실패 ${bad.length}` : undefined);
      setHistory(await loadHistory());
      setRun(undefined);
      setTrialDone(false);
      if (bad.length) setErr(`되돌리지 못한 항목이 ${bad.length}개 있습니다. 잠시 뒤 다시 되돌리기를 눌러 주세요. 예: ${bad.slice(0, 3).map((x) => `${x.label} — ${x.error}`).join(' / ')}`);
      else setMsg('되돌렸습니다.');
      await load(true);
    } catch (e) {
      setErr(e instanceof SaBusyError ? e.message : `되돌리지 못했습니다: ${friendlyError(e)}`);
    } finally {
      setProgress(undefined);
    }
  };

  const doRecheck = async (r: ISaRun): Promise<void> => {
    setBusy(RECHECKING);
    try {
      const out = await recheckRun(deps(), r.at);
      setHistory(await loadHistory());
      if (run && run.at === out.at) setRun(out);
      const list = out.items.filter((x) => x.kind === 'rename' && x.status === 'done');
      setMsg(`다시 확인했습니다. ${list.slice(0, 3).map((x) => `${x.label}: ${x.note || ''}`).join(' / ') || '주소 바꾼 계정이 없습니다.'}${list.length > 3 ? ` 외 ${list.length - 3}명` : ''}`);
    } catch (e) {
      setErr(`다시 확인하지 못했습니다: ${friendlyError(e)}`);
    } finally {
      setBusy(undefined);
    }
  };

  /** 메일 그룹 자동 실행기(1.91.0)로 보낼 건: 명령 파일과 같은 계획·주소 */
  const mailPlan = run && runPlan && !run.trial ? runPlan : plan;
  const mailOps = React.useMemo(() => {
    if (!mailPlan || !src) return undefined;
    const byId: { [id: string]: ISaGroup } = {};
    src.allGroups.forEach((g) => (byId[g.id] = g));
    return exchangeOps(mailPlan, mailPlan === runPlan ? run : undefined, (id) => !!byId[id] && isRunnerGroup(byId[id]));
  }, [mailPlan, runPlan, run, src]);
  /** 만들거나 주소를 바꿀 학생이 있으면 '모두 바꾸기'(시험 아닌 실행)가 끝난 뒤에만 */
  const mailWait = !!plan && !!counts && counts.create + counts.rename > 0 && !(run && !run.trial && run.status !== 'running');
  const mailKey = `${mailPlan ? mailPlan.year : ''}|${run ? run.at : ''}`;

  /** 메일 그룹(배포 목록) 명령 파일: 실행한 뒤면 그 결과의 실제 주소로 */
  const downloadScript = (): void => {
    const usePlan = run && runPlan && !run.trial ? runPlan : plan;
    if (!usePlan) return;
    const text = exchangeScript(usePlan, usePlan === runPlan ? run : undefined);
    if (!text) return setErr('명령 파일로 바꿀 메일 그룹이 없습니다.');
    // 한글이 깨지지 않게 UTF-8 BOM
    saveBlob(new Blob(['\ufeff' + text], { type: 'text/plain;charset=utf-8' }), `학생 반 메일 그룹 바꾸기 ${usePlan.year}학년도.ps1`);
    audit('admin', '학생 반 메일 그룹 명령 파일 받기', usePlan.groups.filter((g) => g.exchange).length);
  };

  /** 양식 받기 그룹 목록(처음 펼칠 때 한 번 읽음) */
  const openTplGroups = (): void => {
    if (tplGroups.list || tplGroups.busy) return;
    setTplGroups({ busy: true });
    const read: SaCall = <T,>(m: string, p: string, b?: unknown): Promise<T> => graph.call<T>(m, p, b);
    loadAllGroups(read)
      .then((l) => setTplGroups({ list: l }))
      .catch((e) => setTplGroups({ err: `그룹 목록을 읽지 못했습니다(${friendlyError(e)})` }));
  };

  const downloadTemplate = async (): Promise<void> => {
    try {
      saveBlob(new Blob([await uploadTemplateBook()], { type: XLSX_TYPE }), '학생 계정 새 학년도 학생 명단 양식.xlsx');
    } catch (e) {
      setReadErr([`빈 양식을 만들지 못했습니다: ${friendlyError(e)}`]);
    }
  };

  /** 지금 학생 계정 명단 받기: 읽기 권한만 씀(쓰기 권한 동의 창 없음) */
  const downloadList = async (): Promise<void> => {
    const read: SaCall = <T,>(m: string, p: string, b?: unknown): Promise<T> => graph.call<T>(m, p, b);
    try {
      setList({ busy: '지금 학생 계정·반 그룹을 읽는 중…' });
      const [{ students: dirAll }, groups, skus] = await Promise.all([loadDirPeople(read), loadClassGroups(read), loadSkus(read, true).catch(() => [] as ISaSku[])]);
      // 그룹을 골랐으면 그 그룹 학생만(그룹 속 그룹까지)
      const pickName = tplGroup ? ((tplGroups.list || []).find((g) => g.id === tplGroup) || { displayName: '고른 그룹' }).displayName : '';
      let dir = dirAll;
      if (tplGroup) {
        setList({ busy: `'${pickName}' 그룹 사람을 읽는 중…` });
        const ids = await loadGroupUserIds(read, tplGroup);
        dir = dirAll.filter((u) => ids[u.id]);
        if (!dir.length) return setList({ err: `'${pickName}' 그룹에 학생 계정(학번 모양 주소)이 없습니다.` });
      }
      setList({ busy: '반 그룹 회원을 읽는 중…' });
      const members = await loadMembers(read, groups.map((g) => g.id));
      const dom = guessDomain(data.students, dir, data.me.userPrincipalName);
      const out = accountList(dir, groups, members, skus, dom);
      const rows = out.rows;
      if (!rows.length) return setList({ err: `학생 계정(학번 모양 주소, @${dom})을 찾지 못했습니다.` });
      const d = new Date();
      const stamp = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
      saveBlob(new Blob([await accountListBook(out, !!tplGroup)], { type: XLSX_TYPE }), `학생 계정 명단${tplGroup ? ` (${pickName.replace(/[\\/:*?"<>|]/g, ' ')})` : ''} ${stamp}.xlsx`);
      audit('admin', '학생 계정 명단 받기', rows.length);
      setList({
        msg: [
          dir.some((u) => u.manager === undefined) ? '관리자(매니저)를 읽지 못해 그 칸은 비어 있습니다(그대로 올리면 바뀌지 않음).' : '',
          tplGroup ? `'${pickName}' 그룹 학생만 담았습니다. 올리면 일부 학생 명단으로 읽어, 명단에 없는 학생은 반 그룹에서 빼지 않습니다.` : '',
          `@${dom} 학생 계정 ${rows.length}개를 받았습니다. 첫 시트 '${UPLOAD_SHEET}'는 아래 '2. 고쳐서 올리기'에 그대로 올리는 양식이라, 새 학년·반·번호를 채우고 졸업생 줄을 지운 뒤 그대로 올리면 됩니다(지금 학생 ${out.upload.length}명). '계정 자세히' 시트는 관리자용, 반별 시트는 담임께 나눠 줄 지급 명단입니다.`,
          out.prefixes.length ? `주소 학년도가 섞여 있어(${out.prefixes.map((x) => `${x}_`).join(', ')}) 반별 시트를 학년도마다 따로 만들었습니다(시트 이름 앞 두 자리).` : '',
          out.uploadOtherYear ? `가장 많은 주소 학년도(${out.uploadPrefix ? `${out.uploadPrefix}_` : '앞자리 없음'})가 아닌 계정 ${out.uploadOtherYear}개는 올리기 양식에서 뺐습니다(졸업생이거나 이미 새 주소로 바뀐 학생일 수 있음, '계정 자세히' 시트에는 있음). 그 학생이 계속 다니면 양식 맨 아래에 줄을 더해 '지난 계정'에 그 주소를 적어 주세요.` : '',
          !out.uploadPrefix ? '계정 주소에 학년도 앞자리(예: 26_)가 없어 반별 지급 명단 시트는 만들지 않았습니다.' : out.excluded ? `로그인이 막혔거나 학번 모양이 아닌 계정 ${out.excluded}개는 반별 지급 명단에서 뺐습니다('계정 자세히' 시트에는 있음).` : '',
          out.uploadGroupLic ? `라이선스를 그룹으로 받은 학생 ${out.uploadGroupLic}명은 그 라이선스가 '라이선스' 칸이 아니라 '참고' 칸 맨 앞에 적혀 있습니다(앱이 바꾸지 않음, 그대로 올리면 라이선스는 그대로).` : '',
          '비밀번호는 Microsoft 365에서 읽을 수 없어 들어 있지 않습니다.',
          skus.length ? '' : '라이선스 이름은 읽지 못해 개수만 적었습니다.',
          '개인정보이니 다 쓴 뒤 지워 주세요.'
        ]
          .filter((x) => x)
          .join(' ')
      });
    } catch (e) {
      const st = (e as { status?: number }).status;
      setList({ err: st === 401 || st === 403 ? '명단을 읽을 권한이 없습니다. 관리 › 점검·정보에서 앱 권한(User.Read.All, GroupMember.Read.All) 승인을 확인해 주세요.' : `읽지 못했습니다: ${friendlyError(e)}` });
    }
  };

  const download = async (): Promise<void> => {
    const p = run ? runPlan : plan;
    if (!p) return;
    saveBlob(new Blob([await resultBook(p, run)], { type: XLSX_TYPE }), `${year}학년도 학생 계정${run ? ' 결과' : ' 미리 보기'}.xlsx`);
  };

  const shown = plan ? plan.students.filter((s) => filter === 'all' || s.action === filter).sort((a, b) => a.grade - b.grade || a.cls - b.cls || a.num - b.num) : [];
  const trialOptions = plan ? plan.students.filter((s) => !!touched[s.id]).map((s) => ({ key: s.id, text: `${s.id} ${s.name} (${touched[s.id]})` })) : [];

  const pickCell = (s: ISaStudent): React.ReactNode => {
    if (s.action !== 'unmatched' && s.action !== 'conflict' && !manual[s.id]) return undefined;
    const opts = [
      { key: '', text: '자동' },
      { key: 'new', text: '새 계정 만들기' },
      { key: 'skip', text: '하지 않음' }
    ].concat((s.candidates || []).map((d) => ({ key: d.id, text: `이 계정: ${d.displayName} (${d.userPrincipalName})` })));
    return (
      <AppComboBox
        ariaLabel={`${s.name} 학생 계정 직접 고르기`}
        options={opts}
        selectedKey={manual[s.id] || ''}
        onChange={(_, o) => setManual((m) => ({ ...m, [s.id]: o ? String(o.key) : '' }))}
        styles={{ root: { minWidth: 280 } }}
      />
    );
  };

  const nowrap: React.CSSProperties = { whiteSpace: 'nowrap' };
  const stat = (icon: string, label: string, value: number, bad?: boolean): React.ReactElement => (
    <div className={styles.stat}>
      <span className={styles.statIcon} aria-hidden>
        {icon}
      </span>
      <div>
        <div className={bad && value ? styles.badText : undefined}>
          <span className={styles.statValue}>{value}</span>
        </div>
        <div className={styles.muted}>{label}</div>
      </div>
    </div>
  );
  const canAll = !!counts && !progress && !busy && (counts.create > 0 || counts.rename > 0 || counts.groupAdd > 0 || counts.groupRemove > 0 || counts.license > 0 || counts.profile > 0 || counts.manager > 0) && trialOk && !(needPw && pwProblem);

  return (
    <div>
      <AcctIntro
        what="새 학년도 학생 명단으로 신입생 계정 만들기, 재학생 계정 주소 바꾸기(양식의 '새 계정' 칸대로, 예: 26_10101 → 27_20101), 반 그룹·라이선스 옮기기를 한 번에 합니다. 계정을 지우지 않고 주소만 바꾸므로 메일·파일·Teams 기록은 그대로입니다."
        steps={['양식 받기', '고쳐서 올리기', '학교 계정 읽기', '미리 보기 확인', '라이선스·비밀번호', '바꾸기']}
      >
        <div>바꾼 내용은 기록에 남아 되돌릴 수 있습니다.</div>
      </AcctIntro>
      <More
        title="주소를 바꾸면 달라지는 점"
        items={[
          '로그인은 새 주소로만 됩니다. 옛 주소는 메일을 받는 별칭으로 남습니다.',
          '학생 OneDrive 주소가 바뀌어 예전에 공유한 링크·즐겨찾기가 끊깁니다. 반영에 몇 시간 걸릴 수 있어 방학 중(2월 말)에 하는 것이 좋습니다.',
          'OneNote 전자 필기장은 닫았다 다시 열어야 하고, OneDrive 동기화가 잠시 오류를 낼 수 있습니다.',
          "권장 순서: 이 화면에서 학생 계정을 먼저 바꾸고, 그다음 '새 학년도 한 번에 바꾸기'로 명단을 바꿉니다(새 명단의 MS 계정 칸은 새 주소로).",
          "학교 PC·태블릿의 Teams·Office 앱은 새 주소로 다시 로그인해야 하고, Authenticator 앱은 계정을 다시 등록해야 합니다. 결과 엑셀의 '학생 안내' 시트를 나눠 주세요.",
          "3월에 전입생·추가 입학생이 생기면 같은 화면에서 그 학생이 들어간 명단으로 다시 하면 됩니다(이미 된 학생은 '그대로')."
        ]}
      />
      <More
        title="이 기능을 쓰지 말아야 하는 경우"
        items={[
          'School Data Sync(SDS)로 학생 계정·반을 자동으로 맞추는 학교: SDS가 다시 덮어씁니다.',
          '교육청이 계정을 함께 관리하는 통합 테넌트: 교육청에 먼저 문의하세요.',
          "그룹으로 라이선스를 주는 학교: 앱이 그런 학교로 보면 '새 계정 라이선스'를 '넣지 않음'으로 둡니다. 라이선스를 주는 그룹이 반 그룹이 아니면 새 계정 줄의 '추가 그룹' 칸에 그 그룹을 적어 주세요(동적 그룹은 적지 않음).",
          '졸업생 계정은 지우지 않습니다. 정해진 기간 뒤 관리 센터에서 로그인 차단·삭제하고 라이선스를 회수해 주세요.'
        ]}
      />
      {test && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginBottom: 8 }, text: { wordBreak: 'keep-all' } }}>
          테스트 주소에서는 학생 계정·그룹을 실제로 바꾸지 않습니다. 미리 보기는 실제 자료로 만들고, 바꾸기는 &apos;시험(바꾸지 않음)&apos;으로만 기록합니다.
        </MessageBar>
      )}

      <StepTitle n={1}>양식 받기</StepTitle>
      <TemplateBar
        lead={
          <TemplateGroupPick
            groups={tplGroups.list}
            loading={tplGroups.busy}
            error={tplGroups.err}
            value={tplGroup}
            disabled={!!list.busy}
            onOpen={openTplGroups}
            onChange={setTplGroup}
          />
        }
        onBlank={() => downloadTemplate().catch(() => undefined)}
        onFilled={() => downloadList().catch(() => undefined)}
        filledText={tplGroup ? `'${((tplGroups.list || []).find((g) => g.id === tplGroup) || { displayName: '고른' }).displayName}' 그룹만 채운 양식` : FILLED_TEXT}
        busy={list.busy}
        busyText={list.busy}
        filledDisabled={!!busy || !!progress}
        note={`'${FILLED_TEXT}'에 새 학년·반·번호를 채우고 졸업생 줄을 지운 뒤 올립니다. '새 계정'에는 지금 주소가 들어 있어 그대로 두면 주소가 안 바뀌고, 비우면 앱이 새 학년도 주소로 정합니다. 그룹을 고르면 그 그룹 학생만 받습니다(일부 학생 명단). 비밀번호는 없습니다.`}
      />
      {list.err && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline onDismiss={() => setList({})} styles={{ root: { marginBottom: 8 }, text: { wordBreak: 'keep-all' } }}>
          {list.err}
        </MessageBar>
      )}
      {list.msg && (
        <MessageBar messageBarType={MessageBarType.success} isMultiline onDismiss={() => setList({})} styles={{ root: { marginBottom: 8 }, text: { wordBreak: 'keep-all' } }}>
          {list.msg}
        </MessageBar>
      )}

      <StepTitle n={2}>고쳐서 올리기</StepTitle>
      <div style={{ display: 'flex', gap: 8, alignItems: 'center', flexWrap: 'wrap', marginBottom: 8 }}>
        <span style={{ wordBreak: 'keep-all' }}>새 학년도</span>
        <Dropdown
          ariaLabel="새 학년도"
          selectedKey={year}
          options={[defaultYear - 1, defaultYear, defaultYear + 1].map((y) => ({ key: y, text: `${y}학년도` }))}
          onChange={(_, o) => o && setYear(Number(o.key))}
          styles={{ root: { width: 140 } }}
        />
      </div>
      {year !== defaultYear && (
        <p className={styles.badText} style={{ wordBreak: 'keep-all' }}>
          ⚠ 보통은 {defaultYear}학년도입니다. 새 주소 앞자리가 {String(year % 100).padStart(2, '0')}_로 만들어집니다.
        </p>
      )}
      <DropZone
        icon="🎓"
        title={file ? '다른 학생 명단 엑셀을 여기로 끌어 놓으세요' : '학생 명단 엑셀을 여기로 끌어 놓으세요'}
        hint="또는 눌러서 고르기 · .xlsx"
        label="학생 명단 엑셀 고르기"
        disabled={!!progress || !!busy}
        onFile={(f) => addFile(f).catch(() => undefined)}
        onMany={(n) => setReadErr([`파일을 ${n}개 놓았습니다. 학생 명단 엑셀 한 개만 놓아 주세요.`])}
      >
        {file && (
          <div style={{ marginTop: 4, wordBreak: 'keep-all' }}>
            📄 {file.name} · {file.list.length}명
          </div>
        )}
      </DropZone>
      <More
        title="올리는 엑셀에 있어야 할 열"
        items={[
          "위 1단계에서 받은 양식을 쓰면 열이 맞습니다.",
          '꼭 있어야 할 열: 학번(또는 학년·반·번호), 이름',
          "있으면 더 정확한 열: '지난 학번' 또는 '지난 계정'(재학생의 작년 계정을 정확히 찾음). 없으면 작년 한 학년 아래 같은 이름으로 찾지만, 다른 학생일 수 있어 확인 후에만 바꿉니다(재학생이 있으면 꼭 넣어 주세요)."
        ]}
      />
      {prevCols && !prevCols.id && !prevCols.mail && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline>
          &apos;지난 학번&apos;·&apos;지난 계정&apos; 열이 없어 이름으로 찾습니다. 이름으로만 찾은 학생은 미리 보기에서 꼭 확인해 주세요.
        </MessageBar>
      )}
      {rosterIsNew && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginTop: 8 } }}>
          앱 명단이 이미 이 명단으로 바뀌어 있습니다(새 학년도 바꾸기를 먼저 한 경우). 앱 명단으로는 작년 학생을 찾지 않고, MS 계정 주소(작년 학년도 앞자리)와 &apos;지난 학번·지난 계정&apos; 열로만 찾습니다.
        </MessageBar>
      )}
      {file && file.warns.length > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginTop: 8 } }}>
          {file.warns.map((t, i) => (
            <div key={i}>{t}</div>
          ))}
          {file.moved.length > 0 && <div>전출·자퇴·휴학 등으로 적힌 학생은 기본으로 하지 않습니다(학생 표에서 직접 고르면 진행).</div>}
        </MessageBar>
      )}
      {readErr.length > 0 && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline styles={{ root: { marginTop: 8 } }}>
          {readErr.map((t, i) => (
            <div key={i}>{t}</div>
          ))}
        </MessageBar>
      )}

      {file && (
        <>
          <StepTitle n={3}>학교 계정 읽기</StepTitle>
          <PrimaryButton text={src ? '다시 읽기' : '학교 계정 읽고 미리 보기'} onClick={() => load().catch(() => undefined)} disabled={!!busy || !!progress} />
          <span className={styles.muted} style={{ marginLeft: 8 }}>
            읽기만 합니다. 처음이면 권한 동의 창이 뜰 수 있습니다.
          </span>
        </>
      )}
      {busy && <Spinner size={SpinnerSize.medium} label={busy} styles={{ root: { margin: '12px 0' } }} />}
      {err && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline onDismiss={() => setErr(undefined)} styles={{ root: { marginTop: 8 }, text: { wordBreak: 'keep-all' } }}>
          {err}
        </MessageBar>
      )}
      {pwNote && (
        <MessageBar
          messageBarType={pwNote.level === 'warn' ? MessageBarType.warning : pwNote.level === 'err' ? MessageBarType.error : MessageBarType.success}
          isMultiline
          onDismiss={() => setPwNote(undefined)}
          styles={{ root: { marginTop: 8 }, text: { wordBreak: 'keep-all' } }}
        >
          {pwNote.text}
          {pwNote.sub && <div className={styles.muted}>{pwNote.sub}</div>}
        </MessageBar>
      )}
      {msg && (
        <MessageBar messageBarType={MessageBarType.success} isMultiline onDismiss={() => setMsg(undefined)} styles={{ root: { marginTop: 8 }, text: { wordBreak: 'keep-all' } }}>
          {msg}
        </MessageBar>
      )}

      {src && file && (
        <>
          <StepTitle n={4}>미리 보기 확인</StepTitle>
          <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
            <TextField label="계정 도메인" value={domain} onChange={(_, v) => setDomain(v || '')} errorMessage={domainErr} styles={{ root: { width: 240 } }} />
            <Dropdown
              label="새 계정 표시 이름"
              selectedKey={nameFormat}
              options={[
                { key: 'name', text: '이름만 (홍길동)' },
                { key: 'idName', text: '학번 이름 (10101 홍길동)' },
                { key: 'className', text: '[학년 반 번호]이름 ([1학년 1반 1번]홍길동, 성은 [1학년 1반])' }
              ]}
              onChange={(_, o) => o && setNameFormat(o.key as NameFormat)}
              styles={{ root: { width: 240 } }}
            />
          </div>
          {plan && plan.students[0] && (
            <p className={styles.muted}>
              새 주소 예: <code>{plan.students[0].toUpn}</code>
            </p>
          )}
        </>
      )}

      {plan && counts && src && (
        <>
          <div className={styles.stats} style={{ marginTop: 8 }}>
            {stat('🆕', '새로 만들기', counts.create)}
            {stat('✏️', '주소 바꾸기', counts.rename)}
            {stat('✔', '그대로', counts.keep)}
            {stat('❓', '못 찾음', counts.unmatched, true)}
            {stat('⚠', '확인 필요', counts.conflict, true)}
            {stat('👥', `반 그룹 넣기 (빼기 ${counts.groupRemove})`, counts.groupAdd)}
            {counts.exAdd + counts.exRemove > 0 && stat('📜', `메일 그룹 넣기 (빼기 ${counts.exRemove}, 명령 파일)`, counts.exAdd)}
            {counts.license > 0 && stat('🔑', '라이선스 바꾸기', counts.license)}
            {counts.profile > 0 && stat('🪪', '계정 정보 바꾸기', counts.profile)}
            {counts.manager > 0 && stat('👤', '관리자(매니저) 바꾸기', counts.manager)}
          </div>
          {counts.unmatched + counts.conflict > 0 && (
            <MessageBar messageBarType={MessageBarType.warning} isMultiline>
              못 찾음·확인 필요 학생 {counts.unmatched + counts.conflict}명은 바꾸지 않습니다. 아래 학생 표에서 확인하고 필요하면 직접 골라 주세요.
            </MessageBar>
          )}
          {(counts.byName > 0 || counts.byNameHeld > 0) && (
            <MessageBar messageBarType={acceptByName ? MessageBarType.warning : MessageBarType.info} isMultiline styles={{ root: { marginTop: 6 } }}>
              <div>
                지난해 계정을 이름으로만 찾은 학생이 {counts.byName + counts.byNameHeld}명 있습니다. 전입·전출로 같은 이름의 다른 학생일 수 있어 기본으로는 바꾸지 않습니다(학생 표에서 한 명씩 고를 수 있음).
              </div>
              <Checkbox styles={{ root: { marginTop: 6 } }} label="학생 표를 확인했고, 이름으로만 찾은 학생도 모두 바꾸기" checked={acceptByName} onChange={(_, v) => setAcceptByName(!!v)} />
            </MessageBar>
          )}
          {ym && (
            <MessageBar messageBarType={MessageBarType.severeWarning} isMultiline styles={{ root: { marginTop: 6 } }}>
              지금 계정 주소가 대부분 {ym.seen}로 시작합니다. 고른 {year}학년도라면 보통 {ym.expected}입니다. 학년도를 확인해 주세요.
            </MessageBar>
          )}
          {plan.students.some((s) => s.disabled) && (
            <MessageBar messageBarType={MessageBarType.warning} styles={{ root: { marginTop: 6 } }}>
              로그인이 막힌(사용 안 함) 계정이 {plan.students.filter((s) => s.disabled).length}개 있습니다. 주소는 바꾸지만 로그인은 막힌 그대로입니다.
            </MessageBar>
          )}

          <SubTitle>반 그룹</SubTitle>
          <div className={styles.tableWrap}>
            <table className={styles.table}>
              <thead>
                <tr>
                  <th style={nowrap}>반</th>
                  <th>그룹</th>
                  <th style={nowrap}>넣기</th>
                  <th style={nowrap}>빼기</th>
                </tr>
              </thead>
              <tbody>
                {classKeys.map((k) => {
                  const [g, c] = k.split('-').map(Number);
                  const op = plan.groups.find((x) => x.grade === g && x.cls === c);
                  const issue = plan.groupIssues.find((x) => x.grade === g && x.cls === c);
                  const cands = matchGroups(src.groups)[k] || [];
                  const opts = [{ key: '', text: cands.length > 1 ? '그룹을 골라 주세요' : '(그룹 작업 안 함)' }].concat((cands.length ? cands : src.groups).map((x) => ({ key: x.id, text: groupText(x) })));
                  return (
                    <tr key={k}>
                      <td style={nowrap}>
                        {g}학년 {c}반
                      </td>
                      <td>
                        <AppComboBox
                          ariaLabel={`${g}학년 ${c}반 그룹`}
                          options={opts}
                          selectedKey={groupPick[k] || ''}
                          onChange={(_, o) => setGroupPick((p) => ({ ...p, [k]: o ? String(o.key) : '' }))}
                          styles={{ root: { minWidth: 260 } }}
                        />
                        {cands.length > 1 && !groupPick[k] ? <div className={styles.badText}>같은 반 이름의 그룹이 {cands.length}개입니다. 하나를 골라 주세요.</div> : issue && <div className={styles.badText}>{issue.text}</div>}
                        {op && op.exchange && <div className={styles.muted}>📬 메일 그룹이라 아래 &apos;메일 그룹 회원 바꾸기&apos;에서 바꿉니다.</div>}
                      </td>
                      <td>{op ? op.add.length : 0}</td>
                      <td>{op ? op.remove.length : 0}</td>
                    </tr>
                  );
                })}
                {plan.groups
                  .filter((op) => classKeys.indexOf(classKey(op.grade, op.cls)) < 0 || groupPick[classKey(op.grade, op.cls)] !== op.groupId)
                  .map((op) => (
                    <tr key={op.groupId}>
                      <td style={nowrap}>
                        {groupPick[classKey(op.grade, op.cls)] === op.groupId && classKeys.indexOf(classKey(op.grade, op.cls)) < 0 ? (
                          <>
                            {op.grade}학년 {op.cls}반
                            <div className={styles.muted}>새 명단에 없는 반</div>
                          </>
                        ) : (
                          <>&apos;반 그룹&apos;·&apos;추가 그룹&apos; 칸에 적은 그룹(넣기만)</>
                        )}
                      </td>
                      <td>
                        {op.groupName}
                        {op.groupMail ? ` (${op.groupMail})` : ''}
                        {op.exchange && <div className={styles.muted}>📬 메일 그룹이라 아래 &apos;메일 그룹 회원 바꾸기&apos;에서 바꿉니다.</div>}
                      </td>
                      <td>{op.add.length}</td>
                      <td>{op.remove.length}</td>
                    </tr>
                  ))}
              </tbody>
            </table>
          </div>
          <p className={styles.muted}>선생님 등 학생 계정 모양(숫자로 시작)이 아닌 회원과, 새 명단에 없는 학년의 그룹은 건드리지 않습니다. 반 그룹이 Teams 팀이면 Teams에 반영되기까지 하루쯤 걸릴 수 있습니다.</p>
          {teamClasses.length > 0 && (
            <MessageBar messageBarType={MessageBarType.severeWarning} isMultiline styles={{ root: { marginTop: 6 } }}>
              Teams 팀에 연결된 반 그룹이 {teamClasses.length}개 있습니다({teamClasses.join(', ')}). 그대로 쓰면 새 학생이 작년 그 반의 게시물·파일·과제를 보게 됩니다. 작년 팀은 보관하고, 새 학년도 팀(그룹)을 만들어 위 표에서 골라 주세요.
            </MessageBar>
          )}

          {mixedMove > 0 && (
            <MessageBar messageBarType={MessageBarType.severeWarning} isMultiline styles={{ root: { marginTop: 6 } }}>
              앱이 바로 바꾸는 그룹에서 빠지고 메일 그룹으로 옮겨 가는 학생이 {mixedMove}명 있습니다. &apos;모두 바꾸기&apos;가 끝난 뒤 아래 메일 그룹 회원 바꾸기를 하기 전까지는 이 학생들이 어느 반 그룹에도 없습니다. 바꾼 뒤 바로 &apos;앱에서 바로 바꾸기&apos;(또는 명령 파일)로 바꿔 주세요.
            </MessageBar>
          )}
          {(counts.exAdd > 0 || counts.exRemove > 0) && mailOps && (
            <>
              {mailWait && (
                <div className={styles.muted} style={{ marginTop: 6, wordBreak: 'keep-all' }}>
                  📬 아래 &apos;앱에서 바로 바꾸기&apos;는 &apos;모두 바꾸기&apos;가 끝난 뒤 눌러 주세요(새 계정·새 주소가 있어야 넣을 수 있음). 찾을 수 없다는 실패가 나오면 30분쯤 뒤 &apos;실패한 것만 다시&apos;를 누릅니다.
                </div>
              )}
              <MailRunBox
                key={mailKey}
                graph={graph}
                app={data}
                allowed={props.allowed}
                ops={mailOps.ops}
                source="학생 계정 전환"
                title={`${(run && runPlan && !run.trial ? runPlan : plan).year}학년도 학생 반 메일 그룹 바꾸기`}
                fallback={<DefaultButton text="📜 메일 그룹 명령 파일 받기" onClick={() => downloadScript()} />}
                leftover={
                  mailOps.leftover.length
                    ? `${mailOps.leftover.join(', ')}은(는) 자동으로 바꿀 수 없는 그룹이라 명령 파일로 바꿔 주세요.`
                    : mailOps.skipped
                      ? `만들기에 실패한 계정 ${mailOps.skipped}개는 넣지 않습니다.`
                      : undefined
                }
                disabled={mailWait || !!busy}
              />
            </>
          )}

          {(plan.licLate || []).length > 0 && (
            <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginTop: 4 }, text: { wordBreak: 'keep-all' } }}>
              {licLateText(plan.licLate || [], !!skuId)}
            </MessageBar>
          )}
          {(plan.licenses.length > 0 || plan.columnIssues.length > 0 || short.length > 0 || licGroupNotes.length > 0) && (
            <>
              <SubTitle>라이선스·&apos;반 그룹&apos; 칸</SubTitle>
              {licGroupNotes.map((t) => (
                <MessageBar key={t} messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginTop: 4 }, text: { wordBreak: 'keep-all' } }}>
                  {t}
                </MessageBar>
              ))}
              {groupLic && src.allGroups.length > 0 && src.allGroups.every((g) => g.assignedLicenses === undefined) && (
                <p className={styles.muted}>그룹이 주는 라이선스를 읽지 못해 라이선스 그룹 알림은 건너뜁니다.</p>
              )}
              {plan.licenses.length > 0 && (
                <p style={{ margin: '4px 0', wordBreak: 'keep-all' }}>
                  라이선스 바꿀 재학생 {plan.licenses.length}명: 넣기 {plan.licenses.reduce((t, l) => t + l.add.length, 0)}개 · 빼기 {plan.licenses.reduce((t, l) => t + l.remove.length, 0)}개
                  {plan.licenses.some((l) => {
                    // 직접 받은 것을 모두 빼고 그룹으로 받은 라이선스도 없는 학생만(그룹으로 계속 받는 라이선스가 있으면 자료가 지워지지 않음)
                    const d = src.dir.find((x) => x.id === l.userId);
                    const own = (d && d.assignedLicenses) || [];
                    const keepsByGroup = !!d && (d.licenseAssignmentStates || []).some((t) => !!t.assignedByGroup);
                    return l.add.length === 0 && l.remove.length > 0 && !keepsByGroup && own.every((x) => l.remove.some((r) => r.toLowerCase() === x.skuId.toLowerCase()));
                  }) && (
                    <span className={styles.badText}> · 라이선스를 모두 빼는 학생이 있습니다(30일 뒤 메일·OneDrive 자료가 지워질 수 있음)</span>
                  )}
                </p>
              )}
              {short.map((x) => (
                <MessageBar key={x.skuId} messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginTop: 4 } }}>
                  {x.name}: 더 필요한 수 {x.need}개, 남은 수 {x.free}개라 모자랍니다. 모자란 학생은 라이선스를 넣지 못합니다(졸업생 라이선스를 먼저 회수해 주세요).
                </MessageBar>
              ))}
              {plan.columnIssues.length > 0 && (
                <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginTop: 4 } }}>
                  {plan.columnIssues.map((x, i) => (
                    <div key={i}>
                      {x.id} {x.name}: {x.text}
                    </div>
                  ))}
                </MessageBar>
              )}
            </>
          )}

          {(plan.profiles || []).length > 0 && (
            <>
              <SubTitle>계정 정보 바꾸기</SubTitle>
              <p style={{ margin: '4px 0', wordBreak: 'keep-all' }}>
                양식의 성·이름(성 빼고)·표시 이름·직함·부서·사무실·사무실 전화 칸을 적은 재학생과, 반이 바뀌어 표시 이름·성의 학년·반·번호와 반 부서를 새 값으로 고치는 재학생 {(plan.profiles || []).length}명의 값을 바꿉니다. 새 계정은 만들 때 적은 값으로 만듭니다. 칸에 &apos;-&apos;만 적으면 그 칸을 지웁니다(표시 이름은 지울 수 없음). 바꾼 뒤 기록에서 되돌릴 수 있습니다.
              </p>
              <details>
                <summary>바뀌는 값 보기 ({(plan.profiles || []).length}명)</summary>
                <ul style={{ margin: '4px 0', paddingLeft: 18, wordBreak: 'keep-all', maxHeight: 300, overflow: 'auto' }}>
                  {(plan.profiles || []).map((x) => (
                    <li key={x.id}>
                      {x.id} {x.name}
                      <ul style={{ margin: '2px 0 4px', paddingLeft: 16 }}>
                        {(Object.keys(x.after) as SaProfileField[]).map((f) => (
                          <li key={f}>
                            {SA_PROFILE_LABEL[f]}: {x.before[f] || '(빈 칸)'} → {x.after[f] || '(지움)'}
                          </li>
                        ))}
                      </ul>
                    </li>
                  ))}
                </ul>
              </details>
            </>
          )}

          {(plan.managers || []).length > 0 && (
            <>
              <SubTitle>관리자(매니저) 바꾸기</SubTitle>
              <p style={{ margin: '4px 0', wordBreak: 'keep-all', overflowWrap: 'anywhere' }}>
                양식의 &apos;관리자(매니저)&apos; 칸에 적은 메일의 선생님을 학생 {(plan.managers || []).length}명의 관리자(매니저)로 정합니다(새 계정은 만든 뒤). &apos;-&apos; 하나만 적으면 관리자(매니저)를 지웁니다. 바꾼 뒤 기록에서 되돌릴 수 있습니다.
              </p>
              <details>
                <summary style={{ wordBreak: 'keep-all', overflowWrap: 'anywhere' }}>
                  바뀌는 관리자(매니저) 펼쳐서 확인 ({(plan.managers || []).length}명{(plan.managers || []).some((x) => !x.after) ? `, 지우기 ${(plan.managers || []).filter((x) => !x.after).length}명` : ''})
                </summary>
                <ul style={{ margin: '4px 0', paddingLeft: 18, wordBreak: 'keep-all', overflowWrap: 'anywhere', maxHeight: 300, overflow: 'auto' }}>
                  {(plan.managers || []).map((x) => (
                    <li key={x.id}>
                      {x.id} {x.name}: {x.userId ? x.before || '(없음)' : '새 계정'} → {x.after ? `${x.afterName ? `${x.afterName} ` : ''}${x.after}` : '(지움)'}
                    </li>
                  ))}
                </ul>
              </details>
            </>
          )}

          <SubTitle>학생</SubTitle>
          <Segment
            items={[
              { key: 'all' as const, text: `전체 ${plan.students.length}` },
              { key: 'conflict' as const, text: `⚠ 확인 필요 ${counts.conflict}` },
              { key: 'unmatched' as const, text: `❓ 못 찾음 ${counts.unmatched}` },
              { key: 'create' as const, text: `🆕 새로 만들기 ${counts.create}` },
              { key: 'rename' as const, text: `✏️ 주소 바꾸기 ${counts.rename}` },
              { key: 'keep' as const, text: `✔ 그대로 ${counts.keep}` }
            ]}
            value={filter}
            onChange={(v) => setFilter(v as SaAction | 'all')}
          />
          <div className={styles.tableWrap} style={{ maxHeight: 420, overflow: 'auto', marginTop: 6 }}>
            <table className={styles.table}>
              <thead>
                <tr>
                  <th style={nowrap}>학번</th>
                  <th style={nowrap}>이름</th>
                  <th style={nowrap}>할 일</th>
                  <th>MS 계정(지금 → 새)</th>
                  <th>설명·직접 고르기</th>
                </tr>
              </thead>
              <tbody>
                {shown.slice(0, 500).map((s) => (
                  <tr key={s.id}>
                    <td>{s.id}</td>
                    <td style={nowrap}>{s.name}</td>
                    <td style={nowrap}>{ACTION_LABEL[s.action]}</td>
                    <td style={nowrap}>{s.action === 'rename' ? `${s.fromUpn} → ${s.toUpn}` : s.action === 'unmatched' || s.action === 'conflict' ? s.fromUpn || '' : s.toUpn}</td>
                    <td>
                      <div className={s.byName ? styles.badText : undefined}>{s.why || s.how || ''}</div>
                      {pickCell(s)}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          {shown.length > 500 && <p className={styles.muted}>500명까지만 보입니다. 전체는 미리 보기 엑셀로 받아 보세요.</p>}
          <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', marginTop: 6, alignItems: 'center' }}>
            <Checkbox label="못 찾은 2·3학년 학생도 새 계정 만들기(전입생, 같은 이름 계정이 있는 학생은 빼고)" checked={createUnmatched} onChange={(_, v) => setCreateUnmatched(!!v)} />
            <DefaultButton iconProps={{ iconName: 'Download' }} text="미리 보기 엑셀 받기" onClick={() => download().catch(() => undefined)} />
          </div>
          {file && (
            <div style={{ marginBottom: 6 }}>
              <Checkbox label="일부 학생 명단으로 읽기" checked={!!file.part} onChange={(_, v) => setFile({ ...file, part: !!v })} />
              <div className={styles.muted} style={{ wordBreak: 'keep-all', marginLeft: 28 }}>
                켜면 명단에 없는 학생은 반 그룹에서 빼지 않고 졸업·전출 목록도 만들지 않습니다(명단 학생이 옮겨 간 옛 반 그룹에서는 뺌). 그룹을 골라 받은 양식은 저절로 켜집니다.
              </div>
              {!file.part && plan.groups.reduce((n, g) => n + g.remove.length, 0) > Math.max(30, file.list.length) && (
                <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginTop: 4 }, text: { wordBreak: 'keep-all' } }}>
                  반 그룹에서 뺄 학생({plan.groups.reduce((n, g) => n + g.remove.length, 0)}명)이 올린 명단({file.list.length}명)보다 많습니다. 일부 학생만 올린 명단이면 위 &apos;일부 학생 명단으로 읽기&apos;를 켜 주세요.
                </MessageBar>
              )}
            </div>
          )}
          {plan.leaving.length > 0 && (
            <details style={{ marginTop: 8 }}>
              <summary>새 명단에 없는 학생 계정 {plan.leaving.length}개(졸업·전출 예상): 지우거나 막지 않음</summary>
              <p className={styles.muted}>반 그룹에서만 빠집니다. 신입생 라이선스가 모자라면 관리 센터에서 이 계정들의 라이선스를 먼저 회수해 주세요.</p>
              <div className={styles.tableWrap} style={{ maxHeight: 240, overflow: 'auto' }}>
                <table className={styles.table}>
                  <tbody>
                    {plan.leaving.slice(0, 500).map((l) => (
                      <tr key={l.userId}>
                        <td style={nowrap}>{l.displayName}</td>
                        <td style={nowrap}>{l.upn}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </details>
          )}

          <StepTitle n={5}>라이선스·비밀번호</StepTitle>
          <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', alignItems: 'flex-end' }}>
            <Dropdown
              label="새 계정 라이선스"
              selectedKey={skuId}
              options={[{ key: '', text: '넣지 않음' }].concat(src.skus.map((s) => ({ key: s.skuId, text: skuLabel(s) })))}
              onChange={(_, o) => o && setSkuId(String(o.key))}
              styles={{ root: { minWidth: 300 } }}
            />
            <TextField
              label="학교 대표 비밀번호"
              type="password"
              canRevealPassword
              revealPasswordAriaLabel="비밀번호 보기"
              value={password}
              onChange={(_, v) => setPassword(v || '')}
              autoComplete="new-password"
              errorMessage={needPw && password ? pwProblem : undefined}
              styles={{ root: { width: 260 } }}
            />
          </div>
          {!!password && password !== savedPw && (
            <Checkbox
              styles={{ root: { marginTop: 6 } }}
              label={savedPw ? '바꾼 비밀번호를 대표 비밀번호로 저장(다음에도 이 값으로 채움)' : '이 비밀번호를 대표 비밀번호로 저장(다음에도 자동으로 채움)'}
              checked={keepPw}
              onChange={(_, v) => setKeepPw(!!v)}
            />
          )}
          {src.skus.length === 0 && <p className={styles.badText}>라이선스 목록을 읽지 못했습니다. 새 계정은 라이선스 없이 만들어집니다(관리 센터에서 넣을 수 있음).</p>}
          {src.skus.length > 0 && !skuId && counts.create > 0 && groupLic && (
            <p className={styles.muted}>학생 라이선스를 그룹으로 주는 학교로 보여 &apos;넣지 않음&apos;으로 두었습니다. 새 계정은 라이선스를 주는 그룹에 들어가면 그 그룹에서 라이선스를 받습니다.</p>
          )}
          {src.skus.length > 0 && !skuId && counts.create > 0 && !groupLic && <p className={styles.badText}>학생용 라이선스를 찾지 못해 &apos;넣지 않음&apos;으로 두었습니다. 넣을 라이선스를 골라 주세요.</p>}
          <Checkbox styles={{ root: { marginTop: 8 } }} label={`주소 바꾸는 재학생 ${counts.rename}명의 비밀번호도 대표 비밀번호로 초기화하기`} checked={resetPassword} onChange={(_, v) => setResetPassword(!!v)} />
          <p className={styles.muted}>
            새 계정과 (고른 경우) 재학생 계정에 같은 대표 비밀번호를 넣고, 처음 로그인할 때 학생이 스스로 바꾸게 합니다. 저장해 둔 대표 비밀번호가 있으면 미리 채워집니다(관리자·담당자만 여는 ‘관리자 기록’ 폴더에 저장). 비밀번호는 8자 이상, 대문자·소문자·숫자·기호 중 3가지여야 합니다. 학교 이름·연도처럼 쉬운 말은 Microsoft가 거절할 수 있습니다.
          </p>

          <StepTitle n={6}>바꾸기</StepTitle>
          <div style={{ fontWeight: 600 }}>가. 한 명 먼저 바꿔 보기</div>
          <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', alignItems: 'flex-end' }}>
            <AppComboBox label="먼저 해 볼 학생" options={trialOptions} selectedKey={trialId} onChange={(_, o) => setTrialId(o ? String(o.key) : '')} styles={{ root: { minWidth: 300 } }} />
            <DefaultButton text="한 명만 바꾸기" disabled={!trialId || !!progress || !!busy} onClick={() => doRun(true).catch(() => undefined)} />
          </div>
          <p className={styles.muted}>바꾼 뒤 그 학생 계정으로 새 주소 로그인이 되는지, 옛 주소로 보낸 메일이 오는지 확인하고(아래 기록의 「다시 확인」), 괜찮으면 &apos;나. 모두 바꾸기&apos;로 넘어가세요.</p>
          <div style={{ fontWeight: 600, marginTop: 8 }}>나. 모두 바꾸기</div>
          <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', alignItems: 'center' }}>
            <PrimaryButton
              text={`모두 바꾸기 (${touchedCount}명)`}
              ariaLabel={`학생 ${counts.rename + counts.create}명 계정 모두 바꾸기`}
              disabled={!canAll}
              onClick={() => doRun(false).catch(() => undefined)}
            />
          </div>
          {!trialDone && !historyTrial && (
            <details style={{ marginTop: 6 }}>
              <summary className={styles.muted}>한 명 먼저 해 보지 않고 바로 하기(권장하지 않음)</summary>
              <Checkbox styles={{ root: { marginTop: 4 } }} label="한 명 먼저 해 보지 않고 바로 하기" checked={skipTrial} onChange={(_, v) => setSkipTrial(!!v)} />
            </details>
          )}
          {!trialOk && <p className={styles.muted}>먼저 &apos;가. 한 명 먼저 바꿔 보기&apos;로 한 명을 바꿔 보고 실패 없이 끝나면 &apos;모두 바꾸기&apos;가 켜집니다.</p>}
          {needPw && !password && <p className={styles.muted}>5단계에서 학교 대표 비밀번호를 입력해야 바꿀 수 있습니다.</p>}
        </>
      )}

      {progress && (
        <ProgressIndicator
          label={`처리 중… ${progress.done}/${progress.total}`}
          description={`${progress.text} · 창을 닫지 마세요(닫혀도 다시 미리 보기를 만들면 이어서 할 수 있습니다)`}
          percentComplete={progress.total ? progress.done / progress.total : undefined}
        />
      )}

      {run && (
        <>
          <StepTitle>결과{run.trial ? '(한 명 먼저)' : ''}</StepTitle>
          <MessageBar messageBarType={run.status === 'done' && !run.items.some((x) => x.warn) ? MessageBarType.success : MessageBarType.warning} isMultiline>
            {run.test ? '시험(바꾸지 않음): ' : ''}
            완료 {run.items.filter((x) => x.status === 'done').length} · 실패 {run.items.filter((x) => x.status === 'failed').length} · 덜 됨(라이선스·비밀번호) {run.items.filter((x) => x.warn).length} · 건너뜀{' '}
            {run.items.filter((x) => x.status === 'skipped').length}
            {run.test ? ` · 시험 ${run.items.filter((x) => x.status === 'simulated').length}` : ''}
            {run.items.some((x) => x.status === 'failed') && <div>실패한 것은 원인을 고친 뒤 위 &apos;다시 읽기&apos;로 미리 보기를 새로 만들면 남은 것만 다시 할 수 있습니다.</div>}
          </MessageBar>
          {run.saveFailed && (
            <MessageBar messageBarType={MessageBarType.severeWarning} isMultiline styles={{ root: { marginTop: 6 } }}>
              바꾸기는 끝났지만 기록 파일을 저장하지 못했습니다(앱 설정 폴더 연결 확인). 기록이 &apos;진행 중&apos;으로 남아 30분 동안 다른 바꾸기가 막힐 수 있습니다. 아래 결과 엑셀을 꼭 받아 두세요.
            </MessageBar>
          )}
          {run.items.filter((x) => x.status === 'failed' || x.warn || (x.kind === 'rename' && x.note)).length > 0 && (
            <div className={styles.tableWrap} style={{ maxHeight: 260, overflow: 'auto', marginTop: 6 }}>
              <table className={styles.table}>
                <tbody>
                  {run.items
                    .filter((x) => x.status === 'failed' || x.warn || (x.kind === 'rename' && x.note))
                    .slice(0, 200)
                    .map((x, i) => (
                      <tr key={i}>
                        <td style={nowrap}>
                          {x.label}
                          {x.who ? ` · ${x.who}` : ''}
                        </td>
                        <td className={x.status === 'failed' || x.warn ? styles.badText : undefined}>{x.error || x.note}</td>
                      </tr>
                    ))}
                </tbody>
              </table>
            </div>
          )}
          <DefaultButton styles={{ root: { marginTop: 6 } }} iconProps={{ iconName: 'Download' }} text="결과 엑셀 받기(반별 시트, 비밀번호 없음)" onClick={() => download().catch(() => undefined)} />
        </>
      )}

      {history && history.runs.length > 0 && (
        <>
          <StepTitle>바꾼 기록</StepTitle>
          <div className={styles.tableWrap}>
            <table className={styles.table}>
              <thead>
                <tr>
                  <th style={nowrap}>언제</th>
                  <th style={nowrap}>누가</th>
                  <th>무엇</th>
                  <th style={nowrap}>상태</th>
                  <th />
                </tr>
              </thead>
              <tbody>
                {history.runs.map((r) => (
                  <tr key={r.at}>
                    <td style={nowrap}>{new Date(r.at).toLocaleString()}</td>
                    <td style={nowrap}>{r.byName || r.by}</td>
                    <td>
                      {r.year}학년도{r.trial ? ' · 한 명 먼저' : ''}
                      {r.test ? ' · 시험' : ''} · 주소 바꿈 {r.items.filter((x) => x.kind === 'rename').length}명 · 새 계정 {r.items.filter((x) => x.kind === 'create').length}명 · 계정 정보 {r.items.filter((x) => x.kind === 'profile').length}명{r.items.some((x) => x.kind === 'manager') ? ` · 관리자(매니저) ${r.items.filter((x) => x.kind === 'manager').length}명` : ''} · 그룹 넣고 빼기 {r.items.filter((x) => x.kind === 'groupAdd' || x.kind === 'groupRemove').length}건
                    </td>
                    <td style={nowrap}>{r.rolledBackAt ? '되돌림' : r.status === 'running' ? '끝나지 않음' : r.status === 'done' ? '끝남' : '일부 실패'}</td>
                    <td style={nowrap}>
                      {!r.test && !r.rolledBackAt && r.items.some((x) => x.kind === 'rename' && x.status === 'done') && (
                        <DefaultButton text="다시 확인" disabled={!!progress || !!busy} onClick={() => doRecheck(r).catch(() => undefined)} styles={{ root: { marginRight: 6 } }} />
                      )}
                      {rbTarget && rbTarget.at === r.at && (
                        <DefaultButton
                          text="되돌리기"
                          iconProps={{ iconName: 'Undo' }}
                          disabled={!!progress || !!busy}
                          onClick={() => doRollback(r).catch(() => undefined)}
                          styles={{ root: { marginLeft: 12, borderColor: 'var(--rs-bad)', color: 'var(--rs-bad)' }, rootHovered: { color: 'var(--rs-bad)' } }}
                        />
                      )}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </>
      )}
      {confirmEl}
    </div>
  );
}
