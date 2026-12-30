import * as React from 'react';
import { Checkbox, DefaultButton, Dialog, DialogFooter, DialogType, Dropdown, Link, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { useLeaveGuard } from './useLeaveGuard';
import {
  FILE_LABEL,
  IAppConfig,
  IAppData,
  IAppSettings,
  IPerson,
  SHEET_FILE,
  adminList,
  classChangeManagers,
  configSheet,
  enrollManagers, caManagers, ttManagers,
  missingSheetText,
  peekSettings,
  sameSheetName,
  saveSettingsAs,
  settingsUnavailable,
  sheetOf,
  sheetOf as configSheetOf
} from '../services/config';
import { Graph, friendlyError, isStatus } from '../services/graph';
import { shortName } from '../services/classify';
import { IRosterYearData, planClubCells, readClubColumn, rosterFileYearFor } from '../services/clubRoster';
import { notEnrolled, rosterSheetYearOf } from '../services/myClass';
import { formalNameFromNote } from '../services/studentName';
import { loadWorkbook, sheetToRows, visibleFirst } from '../services/excelSplit';
import { parseHomerooms, parseStudents } from '../services/roster';
import { buildTimetable, enrollSheetYear, findLabelValue } from '../services/timetable';
import { parseGrid, parseSchedule } from '../services/schedule';
import { Steps } from './Steps';
import { HELP_SHEET, TEMPLATE_KINDS, NyTemplateKind, buildTemplate, defaultSemester, mergeHeaderInfo, templateFileName } from '../services/newYearTemplate';
import { saveBlob, XLSX_TYPE } from '../services/download';
import { clearScheduleCache } from '../services/scheduleSource';
import { GRID_REFERENCE_NOTE } from '../services/gridMerge';
import { DUTY_KINDS, dutyManagers } from '../services/duty';
import { audit } from '../services/audit';
import { useSchoolAccounts } from './useSchoolAccounts';
import { isoDate } from '../services/dates';
import {
  CLUB_LIST_FILE,
  CLUB_MEMBER_FILE,
  IClubKeep,
  DETAIL_FOLDER,
  INyIssue,
  INySheet,
  NY_LABEL,
  NyKind,
  beforeYearStart,
  checkClubs,
  checkCourses,
  checkHomerooms,
  checkSchedule,
  checkStudents,
  clubPlanRows,
  clubsForSameYear,
  clubsInStudentSheet,
  lostClubsText,
  formalCarryText,
  planSenCarry,
  senCarryText,
  clubKeepOf,
  clubUploadReplaced,
  keptClub,
  clubUploadReplacedText,
  droppedStudentColumns,
  putClubsInRecords,
  replacedClubs,
  replacedClubsText,
  readClubList,
  checkClubList,
  detailRows,
  detectKind,
  diffRoster,
  enrollTerm,
  getDetailWriter,
  hasErrors,
  homeroomRecords,
  nextSchoolYear,
  readClubs,
  readHomerooms,
  readStudents,
  rowsForSheet,
  rowsText,
  sheetRecords,
  studentRecords,
  targetHeader
} from '../services/newYear';
import { clubSnapshotMembers, readClubPendingList, readClubs as readAppClubs } from '../services/myClassStore';
import {
  INyFileRef,
  INyHistory,
  INyPlan,
  INyResult,
  INySheetPlan,
  NySheetKind,
  applyPlan,
  carryFrom,
  changedSince,
  staleUnfinished,
  unfinished,
  downloadRef,
  fileRef,
  historyOf,
  rollback,
  rollbackTarget,
  routeSheets,
  testBlocked,
  withHistory
} from '../services/newYearApply';
import { loadPhotoIndex, photoYearOf } from '../services/studentPhotos';
import { ICarryPair, IPhotoMoves, carryUnsure, carryWithNote, loadCarry, oldPhotoOf, planCarry, waitingPairs } from '../services/photoCarry';
import { ExternalFluentLink } from './ExternalLink';

/** 바꾸기 확인 창의 동아리 칸 수. column = 동아리 편성만 지금 '학생' 시트 동아리 칸에, withRoster = 학생 명단과 함께 */
interface IClubStats {
  mode: 'column' | 'withRoster';
  written: number;
  changed: number;
  cleared: number;
  pending: number;
}

/** 같은 때(at) 기록은 바꿔 넣고, 없으면 맨 앞에 */
/** 다른 관리자가 30분 안에 시작해 아직 '바꾸는 중'인 기록(그동안 바꾸기·되돌리기를 막는다) */
function othersRunning(list: INyHistory[], me: string, now: number = Date.now()): INyHistory | undefined {
  const h = list[0];
  if (!h || h.status !== 'running' || h.rolledBackAt || h.by === me) return undefined;
  return now - Date.parse(h.at) < 30 * 60 * 1000 ? h : undefined;
}
const runningText = (h: INyHistory): string =>
  `${h.by} 선생님이 ${isoDate(new Date(h.at))} ${new Date(h.at).toTimeString().slice(0, 5)}에 시작한 바꾸기가 아직 진행 중일 수 있습니다. 30분이 지나도 그대로면 끝나지 않은 것으로 보고 다시 할 수 있습니다.`;

function upsert(list: INyHistory[], h: INyHistory): INyHistory[] {
  return [h].concat(list.filter((x) => x.at !== h.at));
}

interface IProps {
  data: IAppData;
  graph: Graph;
  config: IAppConfig;
  onSettings: (s: IAppSettings) => void;
  /** 학기 중 다시 올리기에서 넘어왔을 때(1.73.0): 이 학년도로 시작하고 학기 중 안내를 보임 */
  initialYear?: number;
  midYear?: boolean;
}

interface IUpFile {
  name: string;
  buf: ArrayBuffer;
  sheets: INySheet[];
  /** 시간표 표(교사·학급 격자)가 있는 파일 */
  scheduleOk: boolean;
}

type Pick = NyKind | 'schedule' | 'none';
const PICK_OPTIONS: { key: Pick; text: string }[] = [
  { key: 'homeroom', text: NY_LABEL.homeroom },
  { key: 'student', text: NY_LABEL.student },
  { key: 'course', text: NY_LABEL.course },
  { key: 'enroll', text: NY_LABEL.enroll },
  { key: 'clubList', text: NY_LABEL.clubList },
  { key: 'club', text: NY_LABEL.club },
  { key: 'schedule', text: '시간표(교사·학급 시간표)' },
  { key: 'none', text: '쓰지 않음' }
];

/** 지금 두 통합 자료에서 읽은 시트(머리글 비교·미리 보기용). sheets·names는 학생 통합 자료, schedule*은 선생님 통합 자료 */
interface ITarget {
  /** 읽기 시작한 때 */
  at: number;
  ref: INyFileRef;
  sheets: { [name: string]: string[][] };
  names: string[];
  scheduleRef?: INyFileRef;
  scheduleSheets: { [name: string]: string[][] };
  scheduleNames: string[];
  scheduleError?: string;
}

const sheetKey = (fi: number, sheet: string): string => `${fi}|${sheet}`;
/** 학생 통합 자료 파일 → 시트마다 줄 */
async function readRoster(graph: Graph, ref: { driveId: string; id: string }): Promise<{ sheets: { [name: string]: string[][] }; names: string[] }> {
  const wb = await loadWorkbook('roster.xlsx', await downloadRef(graph, ref));
  const sheets: { [n: string]: string[][] } = {};
  wb.worksheets.forEach((w) => {
    sheets[w.name] = sheetToRows(w);
  });
  return { sheets, names: wb.worksheets.map((w) => w.name) };
}

/** 새 '학생' 줄 가운데 지금 수강 시트에 같은 번호·이름으로 없는 학생 수(수강 자료가 없는 학년은 세지 않음) */
function notInEnroll(course: string[][], enroll: string[][], records: ReturnType<typeof studentRecords>): number {
  try {
    const tt = buildTimetable(course, enroll, []);
    return records.filter((r) => notEnrolled(tt, { id: String(r.known.id || ''), name: String(r.known.name || ''), formalName: formalNameFromNote(r.raw['비고']) })).length;
  } catch {
    return 0; // 수강·담당 수업을 읽지 못하면 다른 검사가 알린다
  }
}

const MAX_FILE = 30 * 1024 * 1024;

export function NewYearTab(props: IProps): React.ReactElement {
  const { data, graph, config } = props;
  const accounts = useSchoolAccounts();
  const [year, setYear] = React.useState<number>(props.initialYear || nextSchoolYear());
  const [files, setFiles] = React.useState<IUpFile[]>([]);
  const [picks, setPicks] = React.useState<{ [k: string]: Pick }>({});
  const [target, setTarget] = React.useState<ITarget | undefined>();
  const [targetErr, setTargetErr] = React.useState<string | undefined>();
  const [busy, setBusy] = React.useState<string | undefined>();
  // 바꾸는 중에 화면을 옮기면 반별 학생 상세가 저장되지 않고 결과도 볼 수 없다
  useLeaveGuard(!!busy);
  useLeaveGuard(files.length > 0 && 'dirty', 'work', '올린 파일로 아직 바꾸지 않았습니다. 나가면 파일을 다시 올려야 합니다. 그래도 나갈까요?');
  const [readErr, setReadErr] = React.useState<string[]>([]);
  const [resetSubjects, setResetSubjects] = React.useState(false);
  const [showAllHr, setShowAllHr] = React.useState(false);
  const [ask, setAsk] = React.useState<'apply' | 'rollback' | undefined>();
  const [typed, setTyped] = React.useState('');
  const [result, setResult] = React.useState<INyResult | undefined>();
  /** 사진 옮기기가 실패했을 때 다시 옮길 것(짝은 이 화면에만 있다) */
  const [photoAgain, setPhotoAgain] = React.useState<{ moves: IPhotoMoves; warnings: string[] } | undefined>();
  const [rbMsg, setRbMsg] = React.useState<{ ok: boolean; lines: string[] } | undefined>();
  const [dragOver, setDragOver] = React.useState(false);
  const inputRef = React.useRef<HTMLInputElement>(null);
  const busyRef = React.useRef<HTMLDivElement>(null);
  const runLock = React.useRef(false);
  const [tplBusy, setTplBusy] = React.useState<NyTemplateKind | undefined>();
  const [tplErr, setTplErr] = React.useState<string | undefined>();
  const [tplMsg, setTplMsg] = React.useState<string | undefined>();
  const resultRef = React.useRef<HTMLDivElement>(null);

  // 지금 두 통합 자료(바꿀 대상)를 읽는다. 선생님 통합 자료는 담당 수업 시트만 읽고, 못 읽으면 담당 수업·시간표만 막는다
  const loadTarget = React.useCallback(async (): Promise<void> => {
    setTargetErr(undefined);
    try {
      const at = Date.now();
      const ref = await fileRef(graph, config, data, 'roster');
      const { sheets, names } = await readRoster(graph, ref);
      let scheduleRef: INyFileRef | undefined;
      let scheduleError: string | undefined;
      const scheduleSheets: { [n: string]: string[][] } = {};
      let scheduleNames: string[] = [];
      try {
        scheduleRef = await fileRef(graph, config, data, 'schedule');
        const courseName = configSheet(config, 'course');
        const swb = await loadWorkbook('teacher.xlsx', await downloadRef(graph, scheduleRef), (n) => sameSheetName(n, courseName));
        swb.worksheets.forEach((w) => {
          scheduleSheets[w.name] = sheetToRows(w);
        });
        scheduleNames = swb.worksheets.map((w) => w.name);
      } catch (e) {
        scheduleError = friendlyError(e);
      }
      setTarget({ at, ref, sheets, names, scheduleRef, scheduleSheets, scheduleNames, scheduleError });
    } catch (e) {
      setTargetErr(`지금 ${FILE_LABEL.roster} 파일을 읽지 못했습니다. ${friendlyError(e)} (⚙️ 관리 › 파일·연결에서 ${FILE_LABEL.roster} 연결을 확인해 주세요.)`);
    }
  }, [graph, config, data.rosterDriveId, data.settings.files]);
  React.useEffect(() => {
    loadTarget().catch(() => undefined);
  }, [loadTarget]);

  // 끝나지 않은 앞 바꾸기(연결 끊김 등)가 있으면 지금 '학생' 시트는 이미 새 명단이거나 반쯤 바뀐 것이다. 학생 명단을 다시 올리면
  // 그때 만든 보관본(바꾸기 전 명단)과 견주어야 지난 학번을 찾아 사진·센스쿨 계정을 옮기고 동아리도 맞는 학년도로 간다
  const [half, setHalf] = React.useState<{ id: string; sheets?: { [name: string]: string[][] }; names: string[]; gone?: boolean } | undefined>();
  const halfRef = React.useMemo(() => {
    const h = carryFrom(historyOf(data.settings));
    return target && h ? h.backups.filter((b) => b.kind === 'roster' && !b.rolledBackAt && b.target.id === target.ref.id)[0] : undefined;
  }, [data.settings, target]);
  const halfId = halfRef && halfRef.id;
  React.useEffect(() => {
    // 바꾸는 동안에는 이번 바꾸기의 기록이므로 읽지 않는다
    if (busy || !halfRef || (half && half.id === halfRef.id && half.sheets)) return undefined;
    let live = true;
    // 끊긴 동안 읽지 못했으면 파일을 다시 읽거나 올릴 때 다시 해 본다
    setHalf(undefined);
    const id = halfRef.id;
    readRoster(graph, halfRef).then(
      (r) => live && setHalf({ id, ...r }),
      (e) => live && setHalf({ id, names: [], gone: isStatus(e, 404) })
    );
    return () => {
      live = false;
    };
  }, [graph, halfId, target, !!busy]);
  const studentUp = Object.keys(picks).some((k) => picks[k] === 'student');
  const halfNow = studentUp && half && half.id === halfId ? half : undefined;
  /** 앞 바꾸기의 보관본을 아직 읽는 중(다 읽기 전에는 바꾸기를 막는다). 바꾸는 동안의 기록은 이번 것이라 읽지 않으므로 보이지 않는다(R7D-1) */
  const halfLoading = !busy && studentUp && !!halfRef && !halfNow;
  /** 올린 명단과 견줄 지금 명단: 학생 통합 자료 파일에서 읽은 것(이 창을 연 뒤 바꾸거나 되돌렸어도 맞게). 읽기 전에는 앱을 열 때 읽은 것 */
  const base = React.useMemo(() => {
    const from = halfNow && halfNow.sheets ? { sheets: halfNow.sheets, names: halfNow.names } : target;
    const rowsOf = (k: 'student' | 'enroll' | 'homeroom'): string[][] | undefined => {
      const at = from && configSheetOf(config, k, from.names);
      return at && from ? from.sheets[at] : undefined;
    };
    const read = <T,>(k: 'student' | 'homeroom', parse: (rows: string[][]) => T[]): T[] => {
      const rows = rowsOf(k);
      try {
        return rows ? parse(rows) : [];
      } catch {
        return [];
      }
    };
    const students = read('student', parseStudents);
    const homerooms = read('homeroom', parseHomerooms);
    const enroll = rowsOf('enroll');
    const now: IRosterYearData = target && students.length ? { settings: data.settings, rosterYear: enroll && enrollSheetYear(enroll), students, loadedAt: target.at } : data;
    return {
      now,
      /** 지금 '학생' 시트 줄 */
      rows: rowsOf('student'),
      students: students.length ? students : data.students,
      homerooms: homerooms.length ? homerooms : data.homerooms
    };
  }, [target, halfNow, config, data.settings, data.rosterYear, data.students, data.homerooms, data.loadedAt]);
  /** 지금 '학생' 시트가 담고 있는 학년도(MS 계정, 새 학년도 바꾸기 기록, 학생 통합 자료 수강 시트의 학년도로 정함) */
  const sheetYear = React.useMemo(() => rosterSheetYearOf(rosterFileYearFor(base.now)), [base]);
  // 지금 '학생' 시트가 지난 학년도 명단이면 새 학년도 동아리는 앱 설정 폴더에 있다(미리 보기에서 올린 값이 바꾸는 학생을 알리려고 읽는다)
  // all: 파일 + 대기(새 '학생' 시트에 채울 것), file: 파일만(동아리 편성만 올리면 이 파일을 통째로 바꿈). 다 읽기 전에는 바꾸기를 막는다
  const [appClubs, setAppClubs] = React.useState<{ all: IClubKeep; file: IClubKeep } | undefined>();
  const [appClubsState, setAppClubsState] = React.useState<'none' | 'loading' | 'ready' | 'error'>('none');
  React.useEffect(() => {
    setAppClubs(undefined);
    if (sheetYear === year) {
      setAppClubsState('none');
      return;
    }
    setAppClubsState('loading');
    let live = true;
    (async () => {
      const cur = await readAppClubs(graph, data.settingsLoc, year, null);
      const pend = await readClubPendingList(graph, data.settingsLoc, year).catch(() => []);
      const file = (cur && cur.members) || [];
      if (live) {
        setAppClubs({ all: clubKeepOf(file.concat(pend)), file: clubKeepOf(file) });
        setAppClubsState('ready');
      }
    })().catch(() => {
      if (live) setAppClubsState('error');
    });
    return () => {
      live = false;
    };
  }, [graph, data.settingsLoc, year, sheetYear]);

  // 새 학년도 '학생' 시트로 바꾸면 지난 학년도 동아리(동아리 칸 + 앱 설정 폴더 파일에만 있는 학생)를 앱 설정 폴더에 옮겨 둔다: 그 수를 미리 보인다
  const [snapInfo, setSnapInfo] = React.useState<{ members: number; fileOnly: number } | 'error' | undefined>();
  const snapRows = React.useMemo(() => {
    if (!target || sheetYear === year) return undefined;
    const c = base.rows ? readClubColumn(base.rows) : undefined;
    return c ? c.list : undefined;
  }, [target, base, sheetYear, year]);
  React.useEffect(() => {
    setSnapInfo(undefined);
    if (!snapRows) return;
    let live = true;
    clubSnapshotMembers(graph, data.settingsLoc, sheetYear, snapRows).then(
      (r) => live && setSnapInfo({ members: r.members.length, fileOnly: r.fileOnly }),
      () => live && setSnapInfo('error')
    );
    return () => {
      live = false;
    };
  }, [graph, data.settingsLoc, sheetYear, snapRows]);

  const addFiles = async (list: File[]): Promise<void> => {
    const errs: string[] = [];
    const out: IUpFile[] = [];
    setBusy('올린 파일을 읽는 중…');
    for (const f of list) {
      if (!/\.xls[xm]$/i.test(f.name)) {
        errs.push(`${f.name}: 엑셀(.xlsx) 파일만 올릴 수 있습니다(.xls는 엑셀에서 '다른 이름으로 저장 › .xlsx'로 바꿔 주세요).`);
        continue;
      }
      if (f.size > MAX_FILE) {
        errs.push(`${f.name}: 파일이 너무 큽니다(30MB까지).`);
        continue;
      }
      try {
        const buf = await f.arrayBuffer();
        const wb = await loadWorkbook(f.name, buf);
        // 숨긴 옛 시트보다 보이는 시트를 먼저(넣을 때의 gridMerge와 같은 순서)
        const sheets = visibleFirst(wb.worksheets).map((w) => ({ file: f.name, sheet: w.name, rows: sheetToRows(w) }));
        let scheduleOk = false;
        try {
          const s = parseSchedule(sheets.map((x) => ({ name: x.sheet, rows: x.rows })));
          scheduleOk = !!(s.teacher || s.cls);
        } catch {
          scheduleOk = false;
        }
        out.push({ name: f.name, buf, sheets, scheduleOk });
      } catch (e) {
        errs.push(`${f.name}: 읽지 못했습니다(${friendlyError(e)}). 암호가 걸린 파일이면 암호를 풀고 올려 주세요.`);
      }
    }
    setBusy(undefined);
    setReadErr(errs);
    setResult(undefined);
    const prev = files;
    const next = prev.filter((p) => !out.some((o) => o.name === p.name)).concat(out);
    // 종류 알아보기: 시트마다(통합 자료의 시트 이름도 본다). 시간표 표(교사·학급 격자)가 있는 파일은 첫 격자 시트를 시간표로.
    // 전에 올린 파일은 고른 종류를 그대로 두고, 같은 종류가 이미 있으면 새 시트는 '쓰지 않음'(사용자가 바꿀 수 있음)
    const np: { [k: string]: Pick } = {};
    const used: { [k: string]: true } = {};
    next.forEach((f, fi) => {
      const oi = prev.indexOf(f);
      if (oi < 0) return;
      f.sheets.forEach((s) => {
        const pick = picks[sheetKey(oi, s.sheet)] || 'none';
        np[sheetKey(fi, s.sheet)] = pick;
        if (pick !== 'none') used[pick] = true;
      });
    });
    next.forEach((f, fi) => {
      if (prev.indexOf(f) >= 0) return;
      const kinds = f.sheets.map((s) => detectKind(s.rows, s.sheet));
      const firstGrid = f.scheduleOk ? f.sheets.findIndex((s, si) => !kinds[si] && !!parseGrid(s.sheet, s.rows)) : -1;
      f.sheets.forEach((s, si) => {
        let pick: Pick = si === firstGrid ? 'schedule' : kinds[si] || 'none';
        if (pick !== 'none' && used[pick]) pick = 'none';
        if (pick !== 'none') used[pick] = true;
        np[sheetKey(fi, s.sheet)] = pick;
      });
    });
    setPicks(np);
    setFiles(next);
  };

  // 같은 학년도 명단을 다시 올릴 때: 올해 처음 바꾸며 남긴 짝 목록(확정 명단에 적힌 지난해 학번을 지금 학번과 잇는다)
  const [lastPairs, setLastPairs] = React.useState<ICarryPair[] | undefined>();
  React.useEffect(() => {
    setLastPairs(undefined);
    if (sheetYear !== year) return undefined;
    let live = true;
    loadCarry(graph, data.rosterDriveId, year)
      .then((f) => live && setLastPairs(f && f.pairs))
      .catch(() => undefined);
    return () => {
      live = false;
    };
  }, [graph, data.rosterDriveId, sheetYear, year, photoAgain]);

  // ----- 고른 자료 읽기·검사 -----
  const model = React.useMemo(() => {
    const issues: INyIssue[] = [];
    const sheetOf = (k: Pick): INySheet | undefined => {
      for (let fi = 0; fi < files.length; fi++) for (const s of files[fi].sheets) if (picks[sheetKey(fi, s.sheet)] === k) return s;
      return undefined;
    };
    const dup = PICK_OPTIONS.filter((o) => o.key !== 'none').filter((o) => Object.keys(picks).filter((k) => picks[k] === o.key).length > 1);
    dup.forEach((o) => issues.push({ level: 'error', kind: 'all', text: `'${o.text}'으로 고른 시트가 둘 이상입니다. 하나만 남기고 '쓰지 않음'으로 바꿔 주세요.` }));
    let scheduleFile: IUpFile | undefined;
    let scheduleAt = -1;
    files.forEach((f, fi) => {
      if (f.sheets.some((s) => picks[sheetKey(fi, s.sheet)] === 'schedule')) {
        scheduleFile = f;
        scheduleAt = fi;
      }
    });
    const hrS = sheetOf('homeroom');
    const stS = sheetOf('student');
    const coS = sheetOf('course');
    const enS = sheetOf('enroll');
    const clS = sheetOf('club');
    const cdS = sheetOf('clubList');
    const hr0 = hrS ? readHomerooms(hrS.rows) : undefined;
    const st0 = stS ? readStudents(stS.rows) : undefined;
    const cl0 = clS ? readClubs(clS.rows) : undefined;
    const cd0 = cdS ? readClubList(cdS.rows) : undefined;
    // 줄이 하나도 없는 파일은 그 자료를 바꾸지 않는다는 것을 알린다(빈 양식을 그대로 올린 경우, 디자이너 3회차)
    const none = (k: NyKind, label: string, n: number | undefined): void => {
      if (n === 0) issues.push({ level: 'warn', kind: k, text: `${label}에 줄이 하나도 없어 지금 ${label}은 그대로 둡니다. 빈 양식을 그대로 올리지 않았는지 확인해 주세요.` });
    };
    none('homeroom', '반·담임', hr0 && hr0.list.length);
    none('student', '학생 명단', st0 && st0.list.length);
    none('clubList', '동아리 목록', cd0 && cd0.list.length);
    none('club', '학생 동아리 편성', cl0 && cl0.list.length);
    if (hr0) issues.push(...hr0.issues);
    if (st0) issues.push(...st0.issues);
    if (cl0) issues.push(...cl0.issues);
    if (cd0) issues.push(...cd0.issues);
    // 빈 파일은 바꾸지 않으므로 미리 보기·확인창 계산에서도 뺀다(디자이너·확인자 4회차)
    const hr = hr0 && hr0.list.length ? hr0 : undefined;
    const st = st0 && st0.list.length ? st0 : undefined;
    const cl = cl0 && cl0.list.length ? cl0 : undefined;
    const cd = cd0 && cd0.list.length ? cd0 : undefined;
    if (hr) issues.push(...checkHomerooms(hr.list, st ? st.list : undefined));
    if (st) issues.push(...checkStudents(st.list));
    // 편성에 적힌 정식 이름은 지금 '학생' 시트 비고에서 이어받을 정식 이름과도 견준다(실제로 넣을 때와 같게)
    const formalOf = cl && st && target && base.rows ? planSenCarry(base.rows, st.list, sheetYear === year, lastPairs).formalOf : undefined;
    if (cl) issues.push(...checkClubs(cl.list, st ? st.list : undefined, cd ? cd.list : undefined, undefined, formalOf));
    const ttStudents = st ? st.list : base.students;
    // 담당 수업·수강 가운데 하나만 올렸으면 지금 통합 자료의 다른 시트와 함께 읽어 본다(올린 시트만 바꿈)
    const curCourse = target ? configSheetOf(config, 'course', target.scheduleNames) : undefined;
    const curEnroll = target ? configSheetOf(config, 'enroll', target.names) : undefined;
    const current: { course?: string[][]; enroll?: string[][]; error?: string } = target
      ? { course: curCourse ? target.scheduleSheets[curCourse] : undefined, enroll: curEnroll ? target.sheets[curEnroll] : undefined, error: target.scheduleError }
      : { error: targetErr || '지금 통합 자료를 아직 읽는 중입니다' };
    const co = checkCourses(coS && coS.rows, enS && enS.rows, ttStudents, current);
    issues.push(...co.issues);
    const sc: ReturnType<typeof checkSchedule> = scheduleFile ? checkSchedule(scheduleFile.sheets.map((s) => ({ name: s.sheet, rows: s.rows }))) : { issues: [] };
    issues.push(...sc.issues);
    // 시간표 파일에서는 교사·학급 격자만 선생님 통합 자료에 넣는다. 다른 시트(연락망 등)는 넣지 않고, 선생님 통합 자료의 다른 시트는 그대로 둔다
    const gridSheets: string[] = [];
    const dropSheets: string[] = [];
    if (scheduleFile) {
      const sf: IUpFile = scheduleFile;
      sf.sheets.forEach((x) => {
        if (parseGrid(x.sheet, x.rows)) gridSheets.push(x.sheet);
        // 빈 양식에 들어 있는 '작성 방법' 시트와 다른 자료로 고른 시트는 조용히 뺀다(점검자·확인자 1회차)
        else if (x.sheet.trim() !== HELP_SHEET && (picks[sheetKey(scheduleAt, x.sheet)] || 'none') === 'none' && x.rows.some((r) => r.some((v) => v))) dropSheets.push(x.sheet);
      });
      if (!/\.xlsx$/i.test(scheduleFile.name))
        issues.push({ level: 'error', kind: 'schedule', text: `시간표는 .xlsx 파일만 넣을 수 있습니다('${scheduleFile.name}'). 엑셀에서 '다른 이름으로 저장 › Excel 통합 문서(.xlsx)'로 바꿔 주세요.` });
      if (dropSheets.length)
        issues.push({ level: 'warn', kind: 'schedule', text: `시간표 파일의 ${dropSheets.map((x) => `'${x}'`).join(', ')} 시트는 시간표 표가 아니라서 넣지 않습니다(교사·학급 시간표 시트만 바꿉니다).` });
    }
    const coYear = coS ? findLabelValue(coS.rows, '학년도') : undefined;
    if (coYear && coYear !== year)
      issues.push({ level: 'warn', kind: 'course', text: `담당 수업 맨 윗줄의 학년도가 ${coYear}입니다(바꿀 학년도 ${year}). 맞는 파일인지 확인해 주세요.` });
    const term = enS ? enrollTerm(enS.rows) : undefined;
    if (term && Number(term.slice(0, 4)) !== year)
      issues.push({ level: 'warn', kind: 'enroll', text: `수강(학생편성현황)의 학년도가 ${term.slice(0, 4)}입니다(바꿀 학년도 ${year}). 맞는 파일인지 확인해 주세요.` });
    // 학교 계정에 없는 담임 이메일
    const known: { [m: string]: true } = {};
    const ready = !!accounts && accounts.status === 'ready';
    if (ready)
      accounts!.list.forEach((a) => {
        if (a.email) known[a.email.toLowerCase()] = true;
        if (a.upn) known[a.upn.toLowerCase()] = true;
      });
    if (hr && ready) {
      const gone = hr.list.filter((h) => h.teacherEmail && !known[h.teacherEmail.toLowerCase()]);
      if (gone.length)
        issues.push({ level: 'warn', kind: 'homeroom', text: `학교 계정에서 찾지 못한 담임 이메일: ${gone.map((h) => `${h.grade}-${h.cls} ${h.teacherEmail}`).join(', ')}. 오타인지 확인해 주세요.`, rows: gone.map((h) => h.row) });
    }
    if (cd) issues.push(...checkClubList(cd.list, ready ? known : undefined));
    const diff = diffRoster(base.homerooms, base.students, hr && hr.list, st && st.list);
    return { issues, hr, st, stS, cl, cd, co, sc, coS, enS, scheduleFile, gridSheets, dropSheets, diff, ready, known, current };
  }, [files, picks, base, accounts, year, target, targetErr, config, sheetYear, lastPairs]);

  // ----- 통합 자료 시트에 쓸 계획(담당 수업은 선생님 통합 자료, 나머지는 학생 통합 자료) -----
  const namesIn = (t: ITarget, k: NySheetKind): string[] => (SHEET_FILE[k] === 'schedule' ? t.scheduleNames : t.names);
  const rowsIn = (t: ITarget, k: NySheetKind, sheet: string): string[][] | undefined => (SHEET_FILE[k] === 'schedule' ? t.scheduleSheets : t.sheets)[sheet];
  const photoFrom = React.useMemo(() => photoYearOf(base.now), [base]);
  const photoOk = photoFrom !== undefined && (sheetYear === year ? photoFrom === year : photoFrom < year);
  const plan = React.useMemo(() => {
    const issues: INyIssue[] = [];
    const sheets: (INySheetPlan & { before: number; blank: string[]; pii: string[] })[] = [];
    /** 새 명단으로 이어지는 학생의 지난 학번 → 새 학번(학생 사진 옮기기). 같은 학년도 명단이면 번호가 바뀐 학생만 */
    let pairs: ICarryPair[] = [];
    /** 번호가 바뀐 같은 학생인지 알 수 없어 사진을 옮기지 않는 학생(같은 학년도 명단일 때만) */
    let unsure: ICarryPair[] = [];
    if (!target) return { issues, sheets, clubsInStudent: false, clubStats: undefined as IClubStats | undefined, pairs, unsure };
    const want: { kind: NySheetKind; sheet?: string; records?: ReturnType<typeof studentRecords> }[] = [];
    const at = (k: NySheetKind): string | undefined => sheetOf(config, k, namesIn(target, k));
    if (model.hr && model.hr.list.length) want.push({ kind: 'homeroom', sheet: at('homeroom'), records: homeroomRecords(model.hr.list) });
    let clubsInStudent = false;
    /** 바꾸기 확인 창에 보일 동아리 칸 수(동아리 칸에 쓸 때만) */
    let clubStats: IClubStats | undefined;
    if (model.st && model.st.list.length) {
      const cur = at('student');
      // 올린 학생 줄의 동아리 칸이 비었으면(열이 없거나 칸이 빔) 지금 '학생' 시트의 동아리 칸을 같은 학번·이름 학생에게 그대로 남긴다
      // (지금 시트가 같은 학년도 명단일 때만: 지난 학년도 동아리가 새 학년도로 넘어가지 않게)
      // 반·번호가 바뀐 학생은 센스쿨 계정·사진과 같은 짝으로 새 학번에 이어받는다
      const same = base.rows && sheetYear === year ? clubsForSameYear(base.rows, model.st.list, lastPairs) : undefined;
      const keep = same && same.keep;
      // 센스쿨 계정: 올린 칸이 빈 학생은 지금 값을 이어받는다(3월에 받은 아이디가 지워지지 않게).
      // 같은 학년도면 학번·이름, 그다음 '지난 학번'·'지난 계정' 열, MS 계정, 다른 학년도면 이름과 지난 학년으로 같은 학생을 찾는다(검토 6회차 G1)
      const sen = planSenCarry(base.rows, model.st.list, sheetYear === year, lastPairs);
      // 정식 이름(비고 '정식 이름: …'): 올린 비고에 없으면 같은 학생의 지금 값을 이어받는다(9회차 R9F-3).
      // 올린 이름이 지금 정식 이름이면 학생 시트 이름(부르는 이름)을 그대로 둔다(10회차 R10C-2)
      const records = studentRecords(model.st.list, keep, sen.senOf, sen.formalOf, sen.nameOf);
      pairs = planCarry(base.rows, model.st.list, sen.nameOf, sheetYear === year, lastPairs);
      if (sheetYear === year) unsure = carryUnsure(base.rows, model.st.list, pairs);
      if (halfNow && !halfNow.sheets)
        issues.push({
          level: halfNow.gone ? 'warn' : 'error',
          kind: 'student',
          text: halfNow.gone
            ? '끝나지 않은 앞 바꾸기의 보관본이 없어 반쯤 바뀐 지금 시트와 견줍니다. 재학생 사진·센스쿨 계정·동아리를 이어받지 못할 수 있습니다.'
            : "끝나지 않은 앞 바꾸기의 보관본을 읽지 못했습니다. 인터넷 연결을 확인하고 파일을 다시 올리거나, 위의 '바꾸기 전으로 되돌리기'를 먼저 눌러 주세요."
        });
      const senText = senCarryText(sen);
      if (senText) issues.push({ level: 'warn', kind: 'student', text: senText });
      const formalText = formalCarryText(sen);
      if (formalText) issues.push({ level: 'warn', kind: 'student', text: formalText });
      // 같은 학년도 명단을 다시 올릴 때 동아리 칸이 빈 학생은 지금 동아리를 그대로 둔다(검토 4회차 D11)
      if (keep) {
        const kept = model.st.list.filter((x) => !x.club && !!keptClub(keep, x.id, x.name)).length;
        if (kept) issues.push({ level: 'warn', kind: 'club', text: `동아리 칸이 빈 학생 ${kept}명은 지금 동아리를 그대로 둡니다.` });
      }
      const lostText = same && !(model.cl && model.cl.list.length) ? lostClubsText(same.lost) : undefined;
      if (lostText) issues.push({ level: 'warn', kind: 'club', text: lostText });
      const app = sheetYear === year ? keep : appClubs && appClubs.all;
      // 학생 동아리 편성을 함께 올렸으면 그 편성을 '학생' 시트 동아리 칸에 넣는다
      const members = model.cl && model.cl.list.length ? clubPlanRows(model.cl.list, undefined).members : undefined;
      if (members && members.length) {
        const c = putClubsInRecords(records, members);
        clubsInStudent = true;
        // 올린 명단에 줄이 없는 학번은 대기로(이름만 다른 학번은 넣지 않음)
        const known = records.map((r) => String(r.known.id || ''));
        clubStats = {
          mode: 'withRoster',
          written: records.filter((r) => !!r.known.club).length,
          changed: 0,
          cleared: 0,
          pending: c.missing.filter((id) => known.indexOf(id) < 0).length
        };
        if (c.missing.length)
          issues.push({
            level: 'warn',
            kind: 'club',
            text: `올린 학생 명단에서 찾지 못해 동아리 칸에 넣지 못한 학번이 ${c.missing.length}개 있습니다(${c.missing.slice(0, 5).join(', ')}${c.missing.length > 5 ? ' 외' : ''}). 학번과 이름을 확인해 주세요.`
          });
      }
      // 올린 동아리 값이 앱에서 넣어 둔 동아리를 바꾸는 학생 수와 학번(검토 2회차 Y11)
      const rt = replacedClubsText(replacedClubs(records, app, clubsInStudent));
      if (rt) issues.push({ level: 'warn', kind: 'club', text: rt });
      // 올린 학생 명단에만 있는 열('메모' 등)은 '학생' 시트에 넣지 않는다(검토 3회차 Z10)
      const tRows = cur ? target.sheets[cur] : undefined;
      const th = tRows ? targetHeader(tRows, 'student') : -1;
      const dropped = model.stS && tRows && th >= 0 ? droppedStudentColumns(model.stS.rows, tRows[th]) : [];
      if (dropped.length)
        issues.push({
          level: 'warn',
          kind: 'student',
          text: `올린 학생 명단의 ${dropped.map((x) => `'${x}'`).join(', ')} 열은 지금 ${FILE_LABEL.roster} '${cur}' 시트에 같은 이름 열이 없어 넣지 않습니다. 남기려면 '${cur}' 시트에 그 열을 먼저 더해 주세요.`
        });
      // 번호가 바뀐 명단만 올리고 수강은 그대로면 그 학생들의 선택 과목 선생님을 알 수 없다(R5B-2)
      if (sheetYear === year && !model.enS && model.current.course && model.current.enroll) {
        const n = notInEnroll(model.current.course, model.current.enroll, records);
        if (n)
          issues.push({
            level: 'warn',
            kind: 'enroll',
            text: `지금 '수강' 시트에서 번호와 이름이 맞는 줄을 찾지 못한 학생이 ${n}명 있습니다. 수강(학생편성현황)도 새 번호로 올려 주세요. 그 전에는 출결 알림에서 이 학생들의 선택 과목 선생님이 빠집니다.`
          });
      }
      want.push({ kind: 'student', sheet: cur, records });
    } else if (model.cl && model.cl.list.length) {
      // 학생 동아리 편성만 올림: 지금 그 학년도 동아리(학생 시트 동아리 칸이나 앱 설정 폴더 파일)를 올린 편성으로 통째로 바꾼다.
      // 바뀌거나 비워지는 학생 수와 학번을 알린다(검토 3회차 Z3)
      const members = clubPlanRows(model.cl.list, undefined).members;
      const cur = at('student');
      const keep = sheetYear === year ? (cur && target.sheets[cur] ? clubsInStudentSheet(target.sheets[cur]) : undefined) : appClubs && appClubs.file;
      const where = sheetYear === year ? `지금 '학생' 시트 동아리 칸` : `앱 설정 폴더 ${year}학년도 학생 동아리 편성`;
      const rt = members && members.length ? clubUploadReplacedText(clubUploadReplaced(keep, members), where) : undefined;
      if (rt) issues.push({ level: 'warn', kind: 'club', text: rt });
      // 동아리 칸에 쓰면(그 학년도가 지금 '학생' 시트 학년도) 바뀌는·비워지는·대기로 가는 학생 수를 확인 창에 보인다
      const col = sheetYear === year && cur && target.sheets[cur] ? readClubColumn(target.sheets[cur]) : undefined;
      if (col && members && members.length) {
        const cell = (v: unknown): string => (v === undefined || v === null ? '' : String(v).trim());
        const p = planClubCells(
          col.list,
          members.map((m) => ({ id: cell(m[0]), name: cell(m[1]), club: cell(m[2]) })).filter((m) => m.id && m.club)
        );
        const uniq = (l: string[]): number => l.filter((x, i, a) => a.indexOf(x) === i).length;
        clubStats = {
          mode: 'column',
          written: 0,
          changed: uniq(p.changes.filter((c) => !!c.text).map((c) => c.row.id)),
          cleared: uniq(p.changes.filter((c) => !c.text).map((c) => c.row.id)),
          pending: uniq(p.missing.map((m) => m.id))
        };
      }
    }
    // 담당 수업·수강은 올린 것만 바꾼다(하나만 올렸으면 다른 하나는 지금 시트 그대로)
    if ((model.coS || model.enS) && !hasErrors(model.co.issues)) {
      if (model.coS) want.push({ kind: 'course', sheet: at('course'), records: sheetRecords(model.coS.rows, 'course') });
      if (model.enS) want.push({ kind: 'enroll', sheet: at('enroll'), records: sheetRecords(model.enS.rows, 'enroll') });
    }
    want.forEach((w) => {
      const label = { homeroom: NY_LABEL.homeroom, student: NY_LABEL.student, course: NY_LABEL.course, enroll: NY_LABEL.enroll }[w.kind];
      const file = SHEET_FILE[w.kind];
      if (file === 'schedule' && !target.scheduleRef) {
        issues.push({ level: 'error', kind: w.kind, text: `지금 ${FILE_LABEL.schedule} 파일을 읽지 못해 ${label}을(를) 바꿀 수 없습니다. ${target.scheduleError || ''}` });
        return;
      }
      const rows = w.sheet ? rowsIn(target, w.kind, w.sheet) : undefined;
      if (!w.sheet || !rows) {
        issues.push({ level: 'error', kind: w.kind, text: `${label}을(를) 넣을 곳이 없습니다. ${missingSheetText(file, configSheet(config, w.kind), namesIn(target, w.kind))}` });
        return;
      }
      const h = targetHeader(rows, w.kind);
      if (h < 0) {
        issues.push({ level: 'error', kind: w.kind, text: `지금 ${FILE_LABEL[file]} '${w.sheet}' 시트에서 머리글 줄을 찾지 못했습니다. 머리글 이름을 확인해 주세요.` });
        return;
      }
      const full = rows[h];
      const first = Math.max(0, full.findIndex((v) => v.trim() !== ''));
      const header = full.slice(first);
      while (header.length && !header[header.length - 1].trim()) header.pop();
      const r = rowsForSheet(header, w.records || []);
      const before = rows.slice(h + 1).filter((x) => x.some((v) => v.trim())).length;
      // 담당 수업은 머리글 위 '학년도'·'학기' 칸도 올린 파일 값으로 바꾼다(앱이 이 칸으로 학기를 안다)
      let labels: { label: string; value: string }[] | undefined;
      if (w.kind === 'course' && model.coS) {
        labels = [];
        for (const l of ['학년도', '학기']) {
          const v = findLabelValue(model.coS.rows, l);
          if (v !== undefined) labels.push({ label: l, value: String(v) });
        }
      }
      if (labels && labels.length < 2)
        issues.push({
          level: 'warn',
          kind: 'course',
          text: `올린 담당 수업에서 ${['학년도', '학기'].filter((l) => !labels!.some((x) => x.label === l)).join('·')} 칸을 찾지 못해, ${FILE_LABEL.schedule} '${w.sheet}' 시트의 그 칸은 지금 값 그대로 둡니다. 수업 조회 화면 제목이 지난 학기로 보일 수 있으니 엑셀에서 직접 고쳐 주세요.`
        });
      sheets.push({ kind: w.kind, sheet: w.sheet, header, rows: r.rows, before, blank: r.blank, pii: r.pii, labels });
      if (r.blank.length)
        issues.push({ level: 'warn', kind: w.kind, text: `'${w.sheet}' 시트의 ${r.blank.map((b) => `'${b}'`).join(', ')} 열은 올린 파일에 같은 이름 열이 없거나 모든 줄이 비어 있어 비워집니다.` });
      if (r.pii.length) issues.push({ level: 'warn', kind: w.kind, text: `'${w.sheet}' 시트의 ${r.pii.join(', ')} 열은 개인정보라 ${FILE_LABEL[file]}에는 넣지 않고 비웁니다.` });
    });
    if (model.scheduleFile && !target.scheduleRef) issues.push({ level: 'error', kind: 'schedule', text: `지금 ${FILE_LABEL.schedule} 파일을 찾지 못해 시간표를 바꿀 수 없습니다. ${target.scheduleError || ''}` });
    const withStudent = clubsInStudent && sheets.some((x) => x.kind === 'student');
    return { issues, sheets, clubsInStudent: withStudent, clubStats: clubStats && (clubStats.mode === 'column' || withStudent) ? clubStats : undefined, pairs, unsure };
  }, [target, model, config, sheetYear, year, appClubs, lastPairs, base, halfNow]);

  // 학생 사진: 지난 학년도 사진 가운데 새 학번으로 옮길 것이 몇 장인지(사진을 쓰지 않는 학교면 아무 말도 하지 않음)
  const photoMoves: IPhotoMoves | undefined = plan.pairs.length && photoFrom !== undefined && photoOk ? { from: photoFrom, to: year, pairs: plan.pairs } : undefined;
  const [photoCount, setPhotoCount] = React.useState<{ go: number; ask: number; unsure: number } | undefined>();
  React.useEffect(() => {
    setPhotoCount(undefined);
    if ((!plan.pairs.length && !plan.unsure.length) || photoFrom === undefined || !photoOk) return undefined;
    let live = true;
    loadPhotoIndex(graph, data.rosterDriveId, photoFrom)
      .then((index) => {
        if (!live) return;
        const have = oldPhotoOf(index);
        // 앞 바꾸기에서 아직 확인하거나 옮기지 않은 학생(지난 학년도 사진)도 함께 센다
        const withPhoto = (l: ICarryPair[]): ICarryPair[] => l.filter((x) => !!have(x)).concat(waitingPairs(l.filter((x) => !have(x)), lastPairs));
        const mine = withPhoto(plan.pairs);
        const unsure = withPhoto(plan.unsure).length;
        if (mine.length || unsure) setPhotoCount({ go: mine.filter((x) => !x.ask).length, ask: mine.filter((x) => !!x.ask).length, unsure });
      })
      .catch(() => undefined);
    return () => {
      live = false;
    };
  }, [graph, data.rosterDriveId, plan.pairs, plan.unsure, photoFrom, photoOk, lastPairs]);

  // 바꾼 뒤 다시 읽을 때 나와야 할 수(앱과 같은 방법으로 센다)
  const expect = React.useMemo(() => {
    const as = (k: NySheetKind): string[][] | undefined => {
      const s = plan.sheets.find((x) => x.kind === k);
      return s ? [s.header].concat(s.rows) : undefined;
    };
    const e: { homerooms?: number; students?: number; courses?: number } = {};
    try {
      const h = as('homeroom');
      if (h) e.homerooms = parseHomerooms(h).length;
      const s = as('student');
      const stList = s ? parseStudents(s) : base.students;
      if (s) e.students = stList.length;
      // 하나만 바꾸면 다른 하나는 지금 시트로 센다(바꾼 뒤 다시 읽을 때도 그렇게 셈)
      const c = as('course') || model.current.course;
      const n = as('enroll') || model.current.enroll;
      if ((as('course') || as('enroll')) && c && n) e.courses = buildTimetable(c, n, stList).courses.length;
    } catch {
      /* 아래 검사에서 막힌다 */
    }
    return e;
  }, [plan, base, model.current]);

  const details = React.useMemo(() => {
    const st = model.st;
    if (!st || !st.list.some((s) => s.birth || s.phone || s.parentPhone)) return undefined;
    const classes: { grade: number; cls: number; rows: string[][] }[] = [];
    st.list.forEach((s) => {
      if (!classes.some((c) => c.grade === s.grade && c.cls === s.cls)) classes.push({ grade: s.grade, cls: s.cls, rows: [] });
    });
    classes.sort((a, b) => a.grade - b.grade || a.cls - b.cls).forEach((c) => (c.rows = detailRows(st.list, c.grade, c.cls)));
    return classes;
  }, [model.st]);

  // 설정 확인 목록: 학교 계정에 없는 관리자·담당자
  const staleSettings = React.useMemo(() => {
    if (!model.ready) return [] as { role: string; p: IPerson }[];
    const out: { role: string; p: IPerson }[] = [];
    const add = (role: string, list: IPerson[]): void =>
      list.forEach((p) => {
        if (p.email && !model.known[p.email.toLowerCase()]) out.push({ role, p });
      });
    add('관리자', adminList(config, data.settings));
    add('수업 변경 담당', classChangeManagers(config, data.settings));
    add('학적변동 담당', enrollManagers(data.settings));
    add('시간표 짜기 담당', ttManagers(data.settings));
    add('반 배정 담당', caManagers(data.settings));
    DUTY_KINDS.forEach((k) => add(`${k.name} 담당`, dutyManagers(data.settings, k.key)));
    (data.settings.homonyms || []).forEach((h) => {
      if (h.email && !model.known[h.email.toLowerCase()]) out.push({ role: '같은 이름 선생님 연결', p: { name: h.name, email: h.email } });
    });
    return out;
  }, [model.ready, model.known, data.settings, config]);

  // 올린 시간표 파일에 있는 격자만 바꾼다(없는 종류는 지금 시트 그대로)
  const gridKinds = model.sc.kinds || [];
  const gridText =
    gridKinds.length === 1 ? `${gridKinds[0] === 'teacher' ? '교사' : '학급'} 시간표 시트(${gridKinds[0] === 'teacher' ? '학급' : '교사'} 시간표는 지금 것 그대로)` : '교사·학급 시간표 시트';
  const gridCount = [
    gridKinds.indexOf('teacher') >= 0 ? `교사 ${model.sc.teachers || 0}명` : '',
    gridKinds.indexOf('class') >= 0 ? `학급 ${model.sc.classes || 0}개` : ''
  ]
    .filter((x) => x)
    .join(', ');
  const allIssues = model.issues.concat(plan.issues);
  const errors = allIssues.filter((i) => i.level === 'error');
  const warns = allIssues.filter((i) => i.level === 'warn');
  const writer = getDetailWriter();
  const hasWork = plan.sheets.length > 0 || !!model.scheduleFile || !!(model.cl && model.cl.list.length) || !!(model.cd && model.cd.list.length) || (!!details && !!writer);
  const history = historyOf(data.settings);
  const last = rollbackTarget(history);
  const me0 = shortName(data.me.displayName);
  const interrupted = unfinished(history);
  const runningOther = othersRunning(history, me0);
  const routed = routeSheets(plan.sheets);
  /** 동아리 칸에 쓰면 학생 통합 자료도 바꾸고 보관해 둔다(되돌리기 대상) */
  const clubColumn = !!plan.clubStats;
  const testWhy = target
    ? testBlocked([routed.roster.length || clubColumn ? target.ref : undefined, model.scheduleFile || routed.schedule.length ? target.scheduleRef : undefined])
    : undefined;
  /** 보관본을 만들고 이 화면에서 되돌릴 수 있는 바꾸기인가(앱 설정 폴더 동아리 파일만 쓰면 아님) */
  const undoable = plan.sheets.length > 0 || !!model.scheduleFile || clubColumn;
  const settingsWhy = settingsUnavailable() ? '앱 설정 파일을 읽지 못한 상태라 바꾸기 기록을 남길 수 없습니다. 앱을 닫았다 다시 연 뒤 다시 해 주세요.' : undefined;
  const stale = staleUnfinished(history);
  const runningWhy = runningOther
    ? runningText(runningOther)
    : stale
      ? `${isoDate(new Date(stale.at))}에 시작한 바꾸기가 끝나지 않은 채 하루가 지났습니다. 반쯤 바뀐 파일을 새 보관본으로 삼지 않도록, 먼저 위의 '바꾸기 전으로 되돌리기'를 눌러 주세요.`
      : undefined;
  // 앱 설정 폴더 새 학년도 동아리를 읽는 중이면(바뀌는 학생 알림이 아직 없음) 바꾸기를 막는다
  const canApply = hasWork && !errors.length && !!target && !busy && !testWhy && !settingsWhy && !runningWhy && appClubsState !== 'loading' && !halfLoading;
  /** 동아리만 바꾼 결과(학생 명단·시간표·담당 수업을 바꾸지 않음) */
  const clubsOnlyResult = !!result && result.ok && !!result.history && result.history.parts.length > 0 && result.history.parts.every((x) => x === '동아리');
  const [since, setSince] = React.useState<{ name: string; when?: string; by?: string }[] | undefined>();
  const openRollback = (): void => {
    setSince(undefined);
    setAsk('rollback');
    if (last) changedSince(graph, last).then(setSince, () => setSince([]));
  };

  const buildPlan = async (): Promise<INyPlan> => {
    const p: INyPlan = { year };
    // 시트마다 들어 있는 파일로 나눈다(SHEET_FILE)
    const r = routeSheets(plan.sheets.map(({ kind, sheet, header, rows, labels }) => ({ kind, sheet, header, rows, labels })));
    if (r.roster.length && target) p.roster = { ref: target.ref, sheets: r.roster, expect, ...(halfNow && halfNow.sheets && r.roster.some((x) => x.kind === 'student') ? { from: halfNow.id } : {}) };
    if (expect.courses !== undefined) p.expectCourses = expect.courses;
    if ((model.scheduleFile || r.schedule.length) && target && target.scheduleRef) {
      p.schedule = { ref: target.scheduleRef, expect: {} };
      if (r.schedule.length) p.schedule.sheets = r.schedule;
      // 올린 시간표 파일은 그대로 넘기고, 바꿀 때 교사·학급 격자 시트만 골라 지금 파일에 넣는다
      if (model.scheduleFile) {
        p.schedule.buf = model.scheduleFile.buf;
        // 올린 파일에 있는 격자 종류만 바꾸고 센다(없는 종류는 지금 시트 그대로라 세지 않음)
        p.schedule.expect = {
          ...(model.sc.teachers !== undefined ? { teachers: model.sc.teachers } : {}),
          ...(model.sc.classes !== undefined ? { classes: model.sc.classes } : {})
        };
      }
    }
    if ((model.cl && model.cl.list.length) || (model.cd && model.cd.list.length)) {
      const people = accounts && accounts.status === 'ready' ? accounts.list.map((a) => ({ name: a.name, email: a.email })) : [];
      const c = clubPlanRows(model.cl ? model.cl.list : undefined, model.cd ? model.cd.list : undefined, people);
      if (c.dir && c.dir.length) p.clubList = c.dir;
      if (c.members && c.members.length) p.clubMembers = c.members;
      if (p.clubMembers && plan.clubsInStudent) p.clubsInStudent = true;
    }
    if (details && writer) p.details = details;
    return p;
  };

  /** 빈 양식 내려받기. 지금 통합 자료 머리글을 따라 만들어 열이 그대로 옮겨지게 한다(담임·학생은 개인정보 열 빼고 덧붙임) */
  const TPL_SHEET: { [k: string]: true } = { homeroom: true, student: true, course: true, enroll: true };
  const headerLoading = !target && !targetErr;
  const downloadTemplate = async (kind: NyTemplateKind): Promise<void> => {
    setTplErr(undefined);
    setTplMsg(undefined);
    setTplBusy(kind);
    try {
      let header: string[] | undefined;
      let fallback = false;
      if (TPL_SHEET[kind]) {
        const k = kind as 'homeroom' | 'student' | 'course' | 'enroll';
        const sheet = target ? sheetOf(config, k, namesIn(target, k)) : undefined;
        const rows = target && sheet ? rowsIn(target, k, sheet) : undefined;
        const h = rows ? targetHeader(rows, k) : -1;
        if (rows && h >= 0) header = rows[h];
        else fallback = true;
      }
      const dropped = header && (kind === 'homeroom' || kind === 'student') ? mergeHeaderInfo(kind, header).dropped : [];
      const semester = defaultSemester(year);
      const name = templateFileName(kind, year);
      const buf = await buildTemplate(kind, year, header, semester);
      saveBlob(new Blob([buf], { type: XLSX_TYPE }), name);
      setTplMsg(
        [
          `내려받기 폴더에 '${name}' 파일이 생겼습니다.`,
          kind === 'course' ? `학기 칸은 ${semester}학기로 적어 두었습니다. 다르면 파일 맨 윗줄에서 고쳐 주세요.` : '',
          fallback
            ? headerLoading
              ? '지금 통합 자료를 아직 읽는 중이라 기본 머리글로 만들었습니다. 지금 시트에만 있는 열은 올릴 때 비워질 수 있습니다.'
              : '지금 통합 자료에서 같은 시트를 찾지 못해 기본 머리글로 만들었습니다. 지금 시트에만 있는 열은 올릴 때 비워질 수 있습니다.'
            : '',
          dropped.length
            ? `지금 시트의 ${dropped.map((x) => `'${x}'`).join(', ')} 열은 개인정보이거나 이 양식에서 쓰지 않아 뺐습니다. 지금 시트 줄을 통째로 복사해 붙이면 칸이 밀리니 열을 맞춰 붙여 주세요.`
            : ''
        ]
          .filter((x) => x)
          .join(' ')
      );
    } catch (e) {
      setTplErr(`양식을 만들지 못했습니다. ${friendlyError(e)}`);
    } finally {
      setTplBusy(undefined);
    }
  };

  const run = async (): Promise<void> => {
    // Enter를 여러 번 눌러도 한 번만
    if (runLock.current) return;
    runLock.current = true;
    setAsk(undefined);
    setTyped('');
    setResult(undefined);
    setPhotoAgain(undefined);
    setRbMsg(undefined);
    setBusy('바꾸는 중…');
    const me = shortName(data.me.displayName);
    // 시작 직전에 설정을 새로 읽어 다른 관리자가 바꾸는 중인지 보고, 그 최신 기록 위에 이어서 쓴다
    const fresh = await peekSettings(graph, data.settingsLoc);
    const cur = { s: fresh || data.settings };
    const other = othersRunning(historyOf(cur.s), me);
    const stop = !fresh
      ? '앱 설정 파일을 새로 읽지 못해 시작하지 않았습니다(아무것도 바꾸지 않음). 잠시 뒤 다시 해 주세요.'
      : other
        ? runningText(other)
        : staleUnfinished(historyOf(cur.s))
          ? "끝나지 않은 채 하루가 지난 바꾸기가 있습니다. 먼저 '바꾸기 전으로 되돌리기'를 눌러 주세요."
          : undefined;
    if (stop) {
      setResult({ ok: false, done: [], warnings: [], error: stop });
      setBusy(undefined);
      // eslint-disable-next-line require-atomic-updates
      runLock.current = false;
      return;
    }
    const carry = carryFrom(historyOf(cur.s));
    const saveH = async (h: INyHistory, extra?: (x: IAppSettings) => IAppSettings): Promise<void> => {
      const base = historyOf(cur.s).filter((x) => !h.carriedAt || x.at !== h.carriedAt);
      let next = withHistory(cur.s, upsert(base, h));
      if (extra) next = extra(next);
      const saved = await saveSettingsAs(graph, data, next, 'newYear', me);
      // 저장은 차례로 한 번씩만 한다(중간 기록 → 끝 기록)
      // eslint-disable-next-line require-atomic-updates
      cur.s = saved;
      props.onSettings(saved);
    };
    try {
      // 시트 학년도는 미리 볼 때 읽은 파일과 방금 새로 읽은 설정의 기록으로 정한다(화면을 연 뒤 다른 관리자가 바꾼 기록까지 보게)
      const r = await applyPlan(graph, config, { ...data, ...base.now, settings: cur.s }, await buildPlan(), me, (t) => setBusy(t), (h) => saveH(h), carry);
      if (r.history) {
        const h = r.history;
        // 끝 기록은 꼭 남긴다(못 남기면 다음에 '끝나지 않음'으로 보임): 세 번까지
        const extra = r.ok && resetSubjects
          ? (x: IAppSettings): IAppSettings => {
              const y = { ...x };
              delete y.subjectGroups;
              return y;
            }
          : undefined;
        let saved = false;
        let lastErr: unknown;
        for (let i = 0; i < 3 && !saved; i++) {
          try {
            await saveH(h, extra);
            saved = true;
          } catch (e) {
            lastErr = e;
            await new Promise((resolve) => setTimeout(resolve, 1500));
          }
        }
        if (!saved)
          r.warnings.push(
            `${r.ok ? '바꾸기는 끝났지만 ' : ''}끝난 기록을 설정 파일에 남기지 못했습니다(다음에 열면 '끝나지 않음'으로 보일 수 있음). 보관본은 보관 폴더에 있습니다. ${friendlyError(lastErr)}`
          );
      }
      audit('admin', r.ok ? `새 학년도 바꾸기(${year}학년도: ${r.history ? r.history.parts.join('·') : ''})` : '새 학년도 바꾸기 실패', undefined, r.error);
      if (r.ok) clearScheduleCache();
      // 학생 사진은 명단을 바꾼 뒤에 옮긴다. 사진이 실패해도 바꾸기는 끝난 것이고, 관리 › 학생 사진이나 이 결과 화면에서 이어서 옮길 수 있다
      if (r.ok && photoMoves) {
        setBusy('학생 사진을 새 학번으로 옮기는 중…');
        const c = await carryWithNote(graph, data.rosterDriveId, photoMoves, (t) => setBusy(t));
        r.done.push(...c.done);
        r.warnings.push(...c.warnings);
        if (c.again) setPhotoAgain({ moves: photoMoves, warnings: c.warnings });
      }
      setResult(r);
      if (r.ok) {
        setFiles([]);
        setPicks({});
      }
      await loadTarget();
    } catch (e) {
      setResult({ ok: false, done: [], warnings: [], error: friendlyError(e) });
    } finally {
      setBusy(undefined);
      // eslint-disable-next-line require-atomic-updates
      runLock.current = false;
    }
  };

  /** 바꾸기는 끝났는데 사진 옮기기만 실패했을 때 */
  const retryPhotos = async (): Promise<void> => {
    if (!photoAgain || runLock.current) return;
    runLock.current = true;
    setBusy('학생 사진을 새 학번으로 옮기는 중…');
    const c = await carryWithNote(graph, data.rosterDriveId, photoAgain.moves, (t) => setBusy(t));
    setResult((r) => r && { ...r, done: r.done.concat(c.done), warnings: r.warnings.filter((t) => photoAgain.warnings.indexOf(t) < 0).concat(c.warnings) });
    setPhotoAgain(c.again ? { moves: photoAgain.moves, warnings: c.warnings } : undefined);
    setBusy(undefined);
    // eslint-disable-next-line require-atomic-updates
    runLock.current = false;
  };

  const runRollback = async (h: INyHistory): Promise<void> => {
    setAsk(undefined);
    setTyped('');
    setRbMsg(undefined);
    setResult(undefined);
    setPhotoAgain(undefined);
    if (runLock.current) return;
    runLock.current = true;
    setBusy('되돌리는 중…');
    const me = shortName(data.me.displayName);
    try {
      const fresh = await peekSettings(graph, data.settingsLoc);
      if (!fresh) {
        setRbMsg({ ok: false, lines: ['앱 설정 파일을 새로 읽지 못해 되돌리지 않았습니다. 잠시 뒤 다시 해 주세요.'] });
        return;
      }
      const other = othersRunning(historyOf(fresh), me);
      if (other) {
        setRbMsg({ ok: false, lines: [runningText(other)] });
        return;
      }
      const now = rollbackTarget(historyOf(fresh));
      if (!now || now.at !== h.at) {
        setRbMsg({ ok: false, lines: ['그사이 다른 바꾸기·되돌리기가 있었습니다. 앱을 닫았다 다시 연 뒤 다시 확인해 주세요.'] });
        return;
      }
      const r = await rollback(graph, h, (t) => setBusy(t), { cfg: config, loc: data.settingsLoc });
      if (r.done.length) {
        try {
          const nh = { ...r.history, rolledBackBy: r.history.rolledBackAt ? me : undefined };
          props.onSettings(await saveSettingsAs(graph, data, withHistory(fresh, upsert(historyOf(fresh), nh)), 'newYear', me));
        } catch (e) {
          r.warnings.push(`되돌린 기록을 남기지 못했습니다. ${friendlyError(e)}`);
        }
        audit('admin', `새 학년도 바꾸기 되돌림(${h.year}학년도)`);
        clearScheduleCache();
      }
      setRbMsg({ ok: !r.warnings.length, lines: r.done.concat(r.warnings) });
      await loadTarget();
    } catch (e) {
      setRbMsg({ ok: false, lines: [friendlyError(e)] });
    } finally {
      setBusy(undefined);
      // eslint-disable-next-line require-atomic-updates
      runLock.current = false;
    }
  };

  const early = beforeYearStart(year) && plan.sheets.some((x) => x.kind === 'homeroom' || x.kind === 'student');
  const stepNow = !files.length ? 0 : errors.length || !hasWork ? 1 : canApply ? 3 : 2;
  const disabledWhy = !hasWork
    ? '바꿀 내용이 없습니다.'
    : errors.length
      ? "위 '고쳐야 바꿀 수 있습니다'를 먼저 고쳐 주세요."
      : !target
        ? `지금 ${FILE_LABEL.roster}·${FILE_LABEL.schedule}를 읽지 못했습니다(위 오류 참고).`
        : busy
          ? '처리하는 중입니다.'
          : testWhy || settingsWhy || runningWhy || '';
  const changedHr = model.diff.homerooms.filter((h) => h.before !== h.after);
  React.useEffect(() => {
    if (busy && busyRef.current && busyRef.current.scrollIntoView) busyRef.current.scrollIntoView({ block: 'center', behavior: 'smooth' });
  }, [!!busy]);
  React.useEffect(() => {
    if (result && resultRef.current && resultRef.current.scrollIntoView) resultRef.current.scrollIntoView({ block: 'center', behavior: 'smooth' });
  }, [result]);
  const studentsBefore = model.diff.counts.reduce((n, c) => n + c.studentsBefore, 0);
  const studentsAfter = model.diff.counts.reduce((n, c) => n + c.studentsAfter, 0);
  const yearOk = typed.replace(/\D/g, '') === String(year);

  return (
    <div>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        새 학년도(또는 새 학기) 엑셀 파일을 올리면 앱이 쓰는 학생 통합 자료·선생님 통합 자료의 해당 시트를 한 번에 바꿉니다. 바꾸기 전 지금 파일은 <b>보관</b> 폴더에 복사해 두고, 바꾼 뒤 다시 읽어 확인하며, 언제든 되돌릴 수 있습니다. 필요한 것만 올려도 됩니다(예: 2학기에는 수업 자료·시간표만).
      </p>
      {props.midYear && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline styles={{ root: { marginBottom: 8 }, text: { wordBreak: 'keep-all' } }}>
          <b>학기 중 바꾸기({year}학년도)</b>: 바뀐 자료의 파일만 올리면 그 자료만 바뀌고 나머지는 그대로입니다.
          <div>• 선택 과목·이동 수업이 바뀌면(예: 2학기): 담당 수업과 나이스 학생편성현황(수강) 두 파일을 함께 올립니다.</div>
          <div>• 시간표가 바뀌면: 교사·학급 시간표 파일을 올립니다(선생님 통합 자료의 두 시간표 시트만 바뀌고 다른 시트는 그대로).</div>
          <div>• 담임이 바뀌면: 반·담임 파일을 올립니다.</div>
          <div>• 학생 명단 파일은 전체 학생 명단을 통째로 바꿉니다. 전입생 몇 명만 넣을 때는 올리지 말고 학적변동 엑셀에 적어 주세요(우리 반에 자동 반영).</div>
          <div>• 학생 몇 명의 생년월일·전화·수강·동아리만 바뀌면 여기 말고 &apos;🏫 학기 중 다시 올리기&apos;에서 그 학생만 올립니다(다른 학생은 그대로).</div>
          <div>필요한 빈 양식은 아래 &apos;📥 빈 양식 받기&apos;에 있습니다.</div>
        </MessageBar>
      )}
      <Steps steps={['파일 올리기', '검사', '미리 보기', '바꾸기']} current={stepNow} />

      {interrupted && !busy && (
        <MessageBar messageBarType={MessageBarType.severeWarning} isMultiline styles={{ root: { marginBottom: 8 } }}>
          <b>{isoDate(new Date(interrupted.at))} {interrupted.by} 선생님이 시작한 바꾸기가 끝나지 않았습니다</b>(창 닫힘·연결 끊김 등). 명단·시간표가 일부만 바뀌었을 수 있습니다. 보관본:{' '}
          {interrupted.backups.map((b) => b.name).join(', ') || '없음'}. 아래 되돌리기로 바꾸기 전으로 돌리거나, 같은 파일을 다시 올려 바꾸기를 다시 해 주세요.
        </MessageBar>
      )}

      {last && (
        <div style={{ marginBottom: 12, padding: 12, border: '1px solid var(--rs-grid, #d6d6e7)', borderRadius: 14 }}>
          <b>마지막으로 바꾼 것</b>: {isoDate(new Date(last.at))} {last.by} · {last.year}학년도 · {last.parts.join(', ') || '없음'}
          <div className={styles.muted}>
            보관본:{' '}
            {last.backups.map((b, i) => (
              <span key={b.id}>
                {i > 0 && ', '}
                <ExternalFluentLink href={b.webUrl}>
                  {b.name}
                </ExternalFluentLink>
              </span>
            ))}
          </div>
          {last.backups.length > 0 && (
            <DefaultButton text="바꾸기 전으로 되돌리기" iconProps={{ iconName: 'Undo' }} disabled={!!busy} onClick={openRollback} styles={{ root: { marginTop: 8 } }} />
          )}
        </div>
      )}
      {/* 다 되돌리면 위 '마지막으로 바꾼 것' 칸이 없어지므로 결과는 그 밖에 보인다 */}
      {rbMsg && (
        <MessageBar messageBarType={rbMsg.ok ? MessageBarType.success : MessageBarType.warning} isMultiline styles={{ root: { marginBottom: 12 } }}>
          {rbMsg.lines.map((l, i) => (
            <div key={i}>{l}</div>
          ))}
          {rbMsg.ok && <div>앱을 닫았다 다시 열면 되돌린 명단이 보입니다.</div>}
        </MessageBar>
      )}

      {targetErr && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline styles={{ root: { marginBottom: 8 } }}>
          {targetErr}
        </MessageBar>
      )}

      <div style={{ display: 'flex', gap: 12, alignItems: 'flex-end', flexWrap: 'wrap', marginBottom: 8 }}>
        <Dropdown
          label="바꿀 학년도"
          selectedKey={year}
          options={[year - 1, nextSchoolYear() - 1, nextSchoolYear(), nextSchoolYear() + 1]
            .filter((y, i, a) => a.indexOf(y) === i)
            .sort()
            .map((y) => ({ key: y, text: `${y}학년도` }))}
          onChange={(_, o) => o && setYear(Number(o.key))}
          styles={{ root: { width: 160 } }}
        />
        {files.length > 0 && <DefaultButton text="올린 파일 모두 빼기" disabled={!!busy} onClick={() => {
              setFiles([]);
              setPicks({});
              setReadErr([]);
              setResult(undefined);
            }} />}
      </div>

      <div
        className={`${styles.drop} ${dragOver ? styles.active : ''}`}
        role="button"
        tabIndex={0}
        aria-label="새 학년도 엑셀 파일 고르기"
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
          if (!busy) addFiles(Array.from(e.dataTransfer.files)).catch(() => undefined);
        }}
      >
        <div className={styles.dropIcon}>{dragOver ? '📥' : '🎓'}</div>
        <div>
          <b>새 학년도 엑셀 파일들을 여기로 끌어 놓으세요</b>
        </div>
        <div className={styles.muted}>또는 눌러서 고르기 · .xlsx 여러 개 한꺼번에 가능</div>
        <div className={styles.muted}>반·담임 · 학생 · 담당 수업 · 나이스 학생편성현황(수강) · 교사·학급 시간표 · 동아리 목록 · 학생 동아리 편성</div>
      </div>
      <div style={{ display: 'flex', flexWrap: 'wrap', gap: 6, alignItems: 'center', marginTop: 8 }}>
        <span className={styles.muted} style={{ whiteSpace: 'nowrap' }}>
          📥 빈 양식 받기({year}학년도):
        </span>
        {TEMPLATE_KINDS.map((k) => (
          <DefaultButton
            key={k}
            text={NY_LABEL[k]}
            disabled={!!tplBusy}
            onClick={() => downloadTemplate(k).catch(() => undefined)}
            ariaLabel={`${NY_LABEL[k]} 빈 양식 내려받기`}
            styles={{ root: { minWidth: 0, padding: '0 10px', height: 28 }, label: { whiteSpace: 'nowrap', fontWeight: 400 } }}
          />
        ))}
        {tplBusy && <Spinner size={SpinnerSize.xSmall} label="만드는 중…" labelPosition="right" />}
      </div>
      <div className={styles.muted} style={{ marginTop: 4 }}>
        직접 만들어 올릴 때 쓰는 빈 엑셀입니다. 담임·학생·수업 양식은 지금 통합 자료의 열 순서를 따르고, 적는 방법은 파일 안 &apos;작성 방법&apos; 시트에 있습니다.
      </div>
      {tplMsg && (
        <MessageBar messageBarType={MessageBarType.success} isMultiline onDismiss={() => setTplMsg(undefined)} styles={{ root: { marginTop: 6 }, text: { wordBreak: 'keep-all' } }}>
          {tplMsg}
        </MessageBar>
      )}
      {tplErr && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline styles={{ root: { marginTop: 6 } }}>
          {tplErr}
        </MessageBar>
      )}
      <input
        ref={inputRef}
        type="file"
        multiple
        accept=".xlsx,.xlsm"
        style={{ display: 'none' }}
        onChange={(e) => {
          const l = e.target.files ? Array.from(e.target.files) : [];
          e.target.value = '';
          if (l.length) addFiles(l).catch(() => undefined);
        }}
      />
      {readErr.length > 0 && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline styles={{ root: { marginTop: 8 } }}>
          {readErr.map((t, i) => (
            <div key={i}>{t}</div>
          ))}
        </MessageBar>
      )}
      {busy && !hasWork && <Spinner size={SpinnerSize.medium} label={busy} styles={{ root: { margin: '12px 0' } }} />}

      {files.length > 0 && (
        <>
          <h4>1. 올린 자료</h4>
          <p className={styles.muted} style={{ marginTop: 0 }}>
            앱이 첫 줄(머리글)을 보고 종류를 알아봤습니다. 틀렸으면 종류를 바꿔 주세요.
          </p>
          <div className={styles.tableWrap}>
            <table className={styles.table}>
              <thead>
                <tr>
                  <th>파일 · 시트</th>
                  <th>종류</th>
                </tr>
              </thead>
              <tbody>
                {files.map((f, fi) =>
                  f.sheets.map((s) => (
                    <tr key={sheetKey(fi, s.sheet)}>
                      <td style={{ wordBreak: 'keep-all', overflowWrap: 'anywhere', minWidth: 140 }}>
                        <div>{f.name}</div>
                        <div className={styles.muted}>
                          {s.sheet} 시트 · {s.rows.filter((r) => r.some((v) => v)).length}줄
                        </div>
                      </td>
                      <td style={{ minWidth: 150, width: '45%' }}>
                        <Dropdown
                          ariaLabel={`${f.name} ${s.sheet} 종류`}
                          selectedKey={picks[sheetKey(fi, s.sheet)] || 'none'}
                          options={PICK_OPTIONS.filter((o) => o.key !== 'schedule' || f.scheduleOk)}
                          onChange={(_, o) => o && setPicks({ ...picks, [sheetKey(fi, s.sheet)]: o.key as Pick })}
                        />
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>

          <h4>2. 검사</h4>
          {!errors.length && !warns.length && <MessageBar messageBarType={MessageBarType.success}>문제를 찾지 못했습니다.</MessageBar>}
          {errors.length > 0 && (
            <MessageBar messageBarType={MessageBarType.error} isMultiline styles={{ root: { marginBottom: 6 } }}>
              <b>고쳐야 바꿀 수 있습니다({errors.length}개)</b>
              <IssueList list={errors} />
            </MessageBar>
          )}
          {warns.length > 0 && (
            <MessageBar messageBarType={MessageBarType.warning} isMultiline>
              <b>확인해 주세요({warns.length}개)</b>
              <IssueList list={warns} />
            </MessageBar>
          )}

          {!hasWork && details && !writer && (
            <MessageBar messageBarType={MessageBarType.info} isMultiline styles={{ root: { marginTop: 8 } }}>
              생년월일·전화번호만 있는 파일입니다. 담임용 &apos;우리 반&apos; 기능이 아직 없어 지금은 저장할 곳이 없습니다(통합 자료에는 넣지 않습니다).
            </MessageBar>
          )}
          {hasWork && (
            <>
              <h4>3. 미리 보기: 바뀌는 것</h4>
              {(model.hr || model.st) && (
                <div className={styles.tableWrap}>
                  <table className={styles.table}>
                    <thead>
                      <tr>
                        <th>학년</th>
                        <th>반 수(지금 → 새)</th>
                        <th>학생 수(지금 → 새)</th>
                      </tr>
                    </thead>
                    <tbody>
                      {model.diff.counts.map((c) => (
                        <tr key={c.grade}>
                          <td>{c.grade}학년</td>
                          <td>
                            {c.classesBefore} → <b>{c.classesAfter}</b>
                          </td>
                          <td>
                            {c.studentsBefore} → <b>{c.studentsAfter}</b>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              )}
              {model.st && (
                <p>
                  학생(MS 계정으로 비교): 이어지는 학생 <b>{model.diff.kept}</b>명 · 새로 들어오는 학생 <b>{model.diff.added}</b>명 · 빠지는 학생(졸업·전출) <b>{model.diff.removed}</b>명
                  {model.diff.unknown > 0 && ` · 메일이 없어 비교 못 함 ${model.diff.unknown}명`}
                </p>
              )}
              {photoCount && photoCount.go + photoCount.ask > 0 && (
                <p>
                  🖼️ 재학생 사진도 새 학번으로 함께 옮깁니다(따로 누를 것 없음): <b>{photoCount.go}</b>장
                  {photoCount.ask > 0 && (
                    <>
                      {' '}
                      · 같은 학생인지 확인할 학생 <b>{photoCount.ask}</b>명(바꾼 뒤 관리 › 학생 사진에서 확인. 새 명단에 &lsquo;지난 학번&rsquo;을 적으면 확인할 학생이 줄어듭니다)
                    </>
                  )}
                </p>
              )}
              {photoCount && photoCount.unsure > 0 && (
                <p className={styles.badText}>
                  🖼️ 이름은 같은데 번호가 바뀐 학생 {photoCount.unsure}명은 같은 학생인지 알 수 없어 사진을 옮기지 못합니다. 새 명단에서 그 학생의 &lsquo;지난 학번&rsquo;에 지금 &lsquo;학생&rsquo; 시트의 학번을 적어 다시 올리면 함께 옮깁니다.
                </p>
              )}
              {model.hr && (
                <>
                  <p style={{ marginBottom: 4 }}>
                    {changedHr.length ? (
                      <>
                        담임이 바뀌는 반 <b>{changedHr.length}</b>개
                      </>
                    ) : (
                      '담임이 바뀌는 반이 없습니다.'
                    )}
                  </p>
                  {(showAllHr ? model.diff.homerooms : changedHr).length > 0 && (
                  <div className={styles.tableWrap}>
                    <table className={styles.table}>
                      <thead>
                        <tr>
                          <th>반</th>
                          <th>지금 담임</th>
                          <th>새 담임</th>
                        </tr>
                      </thead>
                      <tbody>
                        {(showAllHr ? model.diff.homerooms : changedHr).map((h) => (
                          <tr key={`${h.grade}-${h.cls}`}>
                            <td>
                              {h.grade}-{h.cls}
                            </td>
                            <td>{h.before || <span className={styles.muted}>(없음)</span>}</td>
                            <td>{h.after ? h.before !== h.after ? <b>{h.after}</b> : h.after : <span className={styles.badText}>(없어짐)</span>}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                  )}
                  {changedHr.length !== model.diff.homerooms.length && (
                    <div style={{ marginTop: 4 }}>
                      <Link onClick={() => setShowAllHr(!showAllHr)}>{showAllHr ? '바뀌는 반만 보기' : `바뀌지 않는 반까지 모두 보기(${model.diff.homerooms.length}개)`}</Link>
                    </div>
                  )}
                </>
              )}
              <ul>
                {plan.sheets.map((s) => (
                  <li key={s.kind}>
                    {FILE_LABEL[SHEET_FILE[s.kind as NySheetKind]]} <b>&apos;{s.sheet}&apos;</b> 시트: 지금 {s.before}줄 → 새 <b>{s.rows.length}줄</b>로 통째로 바꿈(머리글·서식·다른 시트는 그대로)
                  </li>
                ))}
                {model.scheduleFile && (
                  <li>
                    {FILE_LABEL.schedule}의 <b>{gridText}</b>만 &apos;{model.scheduleFile.name}&apos; 내용으로 바꿈({gridCount}, 다른 시트는 그대로)
                    <div className={styles.muted}>{GRID_REFERENCE_NOTE}</div>
                  </li>
                )}
                {plan.sheets.some((x) => x.kind === 'student') && sheetYear !== year && snapInfo && (
                  <li>
                    {snapInfo === 'error' ? (
                      <span className={styles.badText}>
                        지난 {sheetYear}학년도 동아리를 앱 설정 폴더에 옮겨 둘 수를 미리 세지 못했습니다(바꾸기 때 다시 해 보고, 못 하면 시작하지 않습니다).
                      </span>
                    ) : snapInfo.members ? (
                      <>
                        지난 <b>{sheetYear}학년도 동아리</b> {snapInfo.members}줄
                        {snapInfo.fileOnly ? `(그 가운데 동아리 칸이 빈 학생 ${snapInfo.fileOnly}명은 앱 설정 폴더 파일에만 있던 것)` : ''} → 앱 설정 폴더 › {DETAIL_FOLDER} › {sheetYear}
                        학년도 › {CLUB_MEMBER_FILE}(있던 파일과 다르면 그 파일은 다른 이름으로 남겨 둠)
                      </>
                    ) : (
                      <>지금 &apos;학생&apos; 시트 동아리 칸이 비어 있어 앱 설정 폴더의 {sheetYear}학년도 동아리 파일은 그대로 둡니다.</>
                    )}
                  </li>
                )}
                {model.cd && model.cd.list.length > 0 && (
                  <li>
                    <b>동아리 목록</b> {model.cd.list.length}개 → 앱 설정 폴더 › {DETAIL_FOLDER} › {year}학년도 › {CLUB_LIST_FILE}
                  </li>
                )}
                {model.cl && model.cl.list.length > 0 && (
                  <li>
                    <b>학생 동아리 편성</b> {model.cl.list.length}줄 →{' '}
                    {plan.clubsInStudent
                      ? `${FILE_LABEL.roster} '학생' 시트 동아리 칸(학생 명단과 함께)`
                      : sheetYear === year
                        ? `${FILE_LABEL.roster} '학생' 시트 동아리 칸(같은 학번·이름 학생, 편성에 없는 학생은 비움)`
                        : `앱 설정 폴더 › ${DETAIL_FOLDER} › ${year}학년도 › ${CLUB_MEMBER_FILE}`}
                    {!model.cd && model.cl.list.some((c) => !!c.teacher) && ' (옛 한 파일 모양이라 지도 교사 칸으로 동아리 목록도 만듦)'}
                  </li>
                )}
                {details && (
                  <li>
                    <b>생년월일·전화번호</b>: {details.length}개 반{' '}
                    {getDetailWriter() ? (
                      <>→ 반별 학생 상세 파일(그 반 담임·관리자만 열 수 있음). 통합 자료에는 넣지 않습니다.</>
                    ) : (
                      <span className={styles.muted}>→ 담임용 &apos;우리 반&apos; 기능이 아직 없어 이번에는 저장하지 않습니다(통합 자료에도 넣지 않음).</span>
                    )}
                  </li>
                )}
                {undoable && (
                  <li>
                    바꾸기 전 지금 {[routed.roster.length || clubColumn ? FILE_LABEL.roster : '', routed.schedule.length || model.scheduleFile ? FILE_LABEL.schedule : ''].filter((x) => x).join('·')}은(는) 같은 폴더의 <b>보관</b> 폴더에 &apos;원래 이름({year}학년도 바꾸기 전 날짜 시각).xlsx&apos;로 복사해 둡니다.
                    {plan.clubStats && ' 동아리 대기가 바뀌면 바꾸기 전 대기도 함께 복사해 두고, 되돌리면 함께 되돌립니다.'}
                  </li>
                )}
              </ul>

              {data.settings.subjectGroups && data.settings.subjectGroups.length > 0 && (model.coS || model.scheduleFile) && (
                <Checkbox
                  label="채팅 보내기의 교과 묶음(관리자가 직접 정한 것)을 지우고 새 시간표로 자동으로 만들기"
                  checked={resetSubjects}
                  onChange={(_, v) => setResetSubjects(!!v)}
                  styles={{ root: { margin: '8px 0' } }}
                />
              )}
              {staleSettings.length > 0 && (
                <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { margin: '8px 0' } }}>
                  <b>학교 계정에 없는 분이 설정에 남아 있습니다</b>(전근 등). 자동으로 지우지 않으니 ⚙️ 관리 › 담당자·권한, 같은 이름 선생님 탭에서 확인해 주세요:{' '}
                  {staleSettings.map((x) => `${x.p.name}(${x.role})`).join(', ')}
                </MessageBar>
              )}

              <h4>4. 바꾸기</h4>
              {early && (
                <MessageBar messageBarType={MessageBarType.severeWarning} isMultiline styles={{ root: { marginBottom: 8 } }}>
                  ⚠ 아직 {year}학년도(3월 1일) 전입니다. 지금 바꾸면 남은 {year - 1}학년도 보고서도 새 반·새 담임으로 나뉩니다. 2월 말이나 3월 1일 이후에 바꾸는 것을 권합니다.
                </MessageBar>
              )}
              {halfLoading && <Spinner size={SpinnerSize.small} label="끝나지 않은 앞 바꾸기의 보관본을 읽는 중…" labelPosition="right" styles={{ root: { justifyContent: 'flex-start', marginTop: 6 } }} />}
              {appClubsState === 'loading' && (
                <div role="status" style={{ marginBottom: 8 }}>
                  <Spinner size={SpinnerSize.small} label={`앱 설정 폴더의 ${year}학년도 동아리를 읽는 중…(다 읽으면 바꿀 수 있습니다)`} labelPosition="right" styles={{ root: { justifyContent: 'flex-start' } }} />
                </div>
              )}
              {appClubsState === 'error' && (
                <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginBottom: 8 } }}>
                  앱 설정 폴더의 {year}학년도 동아리를 읽지 못해, 올린 동아리 값이 바꾸는 학생을 미리 알리지 못했습니다. 바꾸기 결과에서 동아리를 확인해 주세요.
                </MessageBar>
              )}
              {early ? (
                <DefaultButton text={`그래도 ${year}학년도로 바꾸기`} iconProps={{ iconName: 'Sync' }} disabled={!canApply} onClick={() => setAsk('apply')} />
              ) : (
                <PrimaryButton text={`${year}학년도로 바꾸기`} iconProps={{ iconName: 'Sync' }} disabled={!canApply} onClick={() => setAsk('apply')} />
              )}
              {busy && (
                <div ref={busyRef} role="status" style={{ marginTop: 10 }}>
                  <Spinner size={SpinnerSize.medium} label={busy} labelPosition="right" styles={{ root: { justifyContent: 'flex-start' } }} />
                  <div className={styles.badText} style={{ marginTop: 4 }}>
                    끝날 때까지 이 창을 닫거나 새로 고치지 마세요(보통 1~3분).
                  </div>
                </div>
              )}
              {!canApply && disabledWhy && <div className={styles.muted} style={{ marginTop: 6 }}>{disabledWhy}</div>}
            </>
          )}
        </>
      )}

      {result && (
        <div ref={resultRef} style={{ marginTop: 12 }}>
          <MessageBar messageBarType={result.ok ? MessageBarType.success : MessageBarType.error} isMultiline role={result.ok ? 'status' : 'alert'}>
            <b>{result.ok ? (clubsOnlyResult ? '동아리 편성을 바꿨습니다.' : `${year}학년도로 바꿨습니다.`) : result.error}</b>
            {result.ok === false && result.restored && <div>바꾸던 파일은 바꾸기 전 내용으로 되돌렸습니다.</div>}
            {result.ok === false && <div style={{ marginTop: 4 }}>까닭을 고친 뒤 다시 바꾸면 됩니다. 아래 &apos;확인해 주세요&apos;에 따로 할 일이 있으면 먼저 해 주세요.</div>}
            {result.done.map((t, i) => (
              <div key={`d${i}`}>✓ {t}</div>
            ))}
            {result.ok && (
              <div style={{ marginTop: 8 }}>
                <b>다음에 할 일</b>(선생님들은 앱을 새로 열면 새 명단을 씁니다)
                <ol style={{ margin: '2px 0 0', paddingLeft: 20 }}>
                  <li>
                    이 화면을 <Link onClick={() => window.location.reload()}>새로 고침</Link>해 바뀐 명단을 확인
                  </li>
                  {!clubsOnlyResult && <li>학적변동 › 입력의 &apos;기록하는 시트&apos;에서 {year}학년도 시트 만들기</li>}
                </ol>
              </div>
            )}
          </MessageBar>
          {result.warnings.length > 0 && (
            <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginTop: 6 } }}>
              <b>확인해 주세요</b>
              {result.warnings.map((t, i) => (
                <div key={`w${i}`}>{t}</div>
              ))}
              {photoAgain && <DefaultButton text="사진 다시 옮기기" disabled={!!busy} onClick={() => retryPhotos().catch(() => undefined)} styles={{ root: { marginTop: 6 } }} />}
            </MessageBar>
          )}
        </div>
      )}

      <Dialog
        hidden={!ask}
        onDismiss={() => setAsk(undefined)}
        dialogContentProps={{ type: DialogType.normal, title: ask === 'rollback' ? '바꾸기 전으로 되돌리기' : `${year}학년도로 바꾸기` }}
        modalProps={{ isBlocking: true }}
        minWidth={360}
      >
        {ask === 'apply' && (
          <div style={{ lineHeight: 1.55, wordBreak: 'keep-all' }}>
            <div>
              <b>모든 선생님 앱에 바로 적용됩니다.</b> 아래 내용을 {year}학년도 것으로 바꿉니다.
            </div>
            <ul style={{ paddingLeft: 18 }}>
              {plan.sheets.map((s) => (
                <li key={s.kind}>
                  &apos;{s.sheet}&apos; 시트 {s.before}줄 → {s.rows.length}줄{s.rows.length === 0 && s.before > 0 && <b> · 비워집니다</b>}
                </li>
              ))}
              {model.st && (
                <li>
                  학생 {studentsBefore}명 → {studentsAfter}명(이어지는 학생 {model.diff.kept}명, 새로 {model.diff.added}명, 빠지는 학생 {model.diff.removed}명)
                </li>
              )}
              {model.hr && <li>담임이 바뀌는 반 {changedHr.length}개</li>}
              {model.scheduleFile && (
                <li>
                  {FILE_LABEL.schedule}의 {gridText}를 &apos;{model.scheduleFile.name}&apos; 내용으로 교체({gridCount})
                  {!model.sc.teachers && !model.sc.classes && <b> · 시간표가 비워집니다</b>}
                </li>
              )}
              {plan.sheets
                .filter((s) => s.blank && s.blank.length)
                .map((s) => (
                  <li key={`blank-${s.kind}`}>
                    &apos;{s.sheet}&apos; 시트의 {s.blank!.map((b) => `'${b}'`).join(', ')} 열이 비워집니다
                  </li>
                ))}
              {model.cd && model.cd.list.length > 0 && <li>동아리 목록 {model.cd.list.length}개 저장</li>}
              {model.cl && model.cl.list.length > 0 && (
                <li>
                  학생 동아리 편성 {model.cl.list.length}줄{' '}
                  {plan.clubStats
                    ? plan.clubStats.mode === 'column'
                      ? `→ 동아리 칸 바뀜 ${plan.clubStats.changed}명, 비워짐 ${plan.clubStats.cleared}명, 대기 ${plan.clubStats.pending}명`
                      : `→ 동아리 칸에 적힘 ${plan.clubStats.written}명, 대기 ${plan.clubStats.pending}명`
                    : `→ 앱 설정 폴더 ${year}학년도 학생 동아리 편성 파일에 저장`}
                </li>
              )}
              {resetSubjects && data.settings.subjectGroups && data.settings.subjectGroups.length > 0 && <li>채팅 교과 묶음을 지우고 새 시간표로 다시 만듦</li>}
            </ul>
            {early && (
              <MessageBar messageBarType={MessageBarType.severeWarning} isMultiline styles={{ root: { marginBottom: 8 } }}>
                아직 {year}학년도(3월 1일) 전입니다. 지금 바꾸면 남은 {year - 1}학년도 보고서도 새 반·새 담임으로 나뉩니다.
              </MessageBar>
            )}
            {undoable ? (
              <div>바꾸기 전 파일{plan.clubStats ? '(동아리 대기 포함)' : ''}은 보관 폴더에 남고, 이 화면에서 되돌릴 수 있습니다.</div>
            ) : (
              <div>앱 설정 폴더의 동아리 파일만 바꿉니다. 보관본을 따로 만들지 않아 이 화면에서 되돌릴 수 없으니, 되돌리려면 그 파일의 SharePoint &apos;버전 기록&apos;을 써 주세요.</div>
            )}
            <TextField
              label={`확인을 위해 ${year}을(를) 입력해 주세요`}
              value={typed}
              onChange={(_, v) => setTyped(v || '')}
              autoFocus
              errorMessage={typed.trim() && !yearOk ? `${year}을(를) 입력해 주세요.` : undefined}
              onKeyDown={(e) => {
                if (e.key === 'Enter' && yearOk) run().catch(() => undefined);
              }}
            />
          </div>
        )}
        {ask === 'rollback' && last && (
          <div style={{ lineHeight: 1.55, wordBreak: 'keep-all' }}>
            <div>
              {isoDate(new Date(last.at))}에 바꾼 {last.backups.map((b) => (b.queue ? `${FILE_LABEL[b.kind]}·동아리 대기` : FILE_LABEL[b.kind])).join('·')}을(를) 바꾸기 전 내용으로 되돌립니다.
            </div>
            <div className={styles.muted}>되돌릴 보관본: {last.backups.map((b) => b.name).join(', ')}</div>
            {since === undefined && <Spinner size={SpinnerSize.small} label="바꾼 뒤 고친 사람이 있는지 확인하는 중…" styles={{ root: { margin: '6px 0' } }} />}
            {since && since.length > 0 && (
              <MessageBar messageBarType={MessageBarType.severeWarning} isMultiline styles={{ root: { margin: '6px 0' } }}>
                바꾼 뒤 누군가 고친 파일이 있습니다: {since.map((x) => `${x.name}${x.when ? `(${isoDate(new Date(x.when))}${x.by ? ` ${x.by}` : ''})` : ''}`).join(', ')}
              </MessageBar>
            )}
            <div>바꾼 뒤 이 파일에서 고친 내용(다른 시트 포함)은 사라집니다. 지금 내용은 &apos;되돌리기 전&apos; 보관본으로 남깁니다.</div>
            <TextField
              label="확인을 위해 '되돌리기'를 입력해 주세요"
              value={typed}
              onChange={(_, v) => setTyped(v || '')}
              autoFocus
              onKeyDown={(e) => {
                if (e.key === 'Enter' && typed.trim() === '되돌리기') runRollback(last).catch(() => undefined);
              }}
            />
          </div>
        )}
        <DialogFooter>
          {ask === 'apply' && <PrimaryButton text={`${year}학년도로 바꾸기`} disabled={!yearOk} onClick={() => run().catch(() => undefined)} />}
          {ask === 'rollback' && last && <PrimaryButton text="되돌리기" disabled={typed.trim() !== '되돌리기'} onClick={() => runRollback(last).catch(() => undefined)} />}
          <DefaultButton
            text="닫기"
            onClick={() => {
              setAsk(undefined);
              setTyped('');
            }}
          />
        </DialogFooter>
      </Dialog>
    </div>
  );
}

function IssueList({ list }: { list: INyIssue[] }): React.ReactElement {
  return (
    <ul style={{ margin: '4px 0 0', paddingLeft: 18 }}>
      {list.map((i, n) => (
        <li key={n}>
          {i.kind !== 'all' && <b>[{NY_LABEL[i.kind]}] </b>}
          {i.text}
          {i.rows && i.rows.length > 0 && <span> (엑셀 {rowsText(i.rows)}번째 줄)</span>}
        </li>
      ))}
    </ul>
  );
}
