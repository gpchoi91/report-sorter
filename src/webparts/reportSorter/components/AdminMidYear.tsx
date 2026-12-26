import * as React from 'react';
import { Checkbox, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { useLeaveGuard } from './useLeaveGuard';
import { PagedRows, pageFirst } from './Pager';
import { FILE_LABEL, IAppConfig, IAppData, IAppSettings, configSheet, enrollSheetOf, missingSheetText, peekSettings, saveSettingsAs, settingsUnavailable, sheetOf } from '../services/config';
import { Graph, friendlyError } from '../services/graph';
import { shortName } from '../services/classify';
import { sameStudentName } from '../services/studentName';
import { audit } from '../services/audit';
import { useConfirm } from './Confirm';
import { loadWorkbook, sheetToRows } from '../services/excelSplit';
import { saveBlob, XLSX_TYPE } from '../services/download';
import { clearScheduleCache } from '../services/scheduleSource';
import { enrollSheetYear } from '../services/timetable';
import { buildMidYearTemplate, midYearTemplateFileName } from '../services/newYearTemplate';
import { targetHeader } from '../services/newYear';
import { INyFileRef, INyHistory, INyPlan, applyPlan, applySenColumn, downloadRef, fileRef, historyOf, rollbackTarget, testBlocked, unfinished, withHistory } from '../services/newYearApply';
import { IClubData, IMergeDetailResult, clubSaveCountText, clubSaveCounts, clubSaveText, importClubFile, mergeClubs, mergeDetails, readClubs } from '../services/myClassStore';
import { idList } from '../services/clubRoster';
import { studentClubRoster } from '../services/clubRoster';
import {
  IClubChange,
  IClubDirChange,
  IEnrollMerge,
  IMidUpload,
  ISenPlan,
  MidKind,
  SEN_KIND_TEXT,
  clubReplacedText,
  enrollKeepsOthers,
  enrollLabel,
  enrollUndoText,
  mergeEnrollSheet,
  midEnrollBlock,
  midSenCheck,
  msAccountYear,
  planSenColumn,
  uploadEnrollYears,
  readMidUpload,
  senCountText
} from '../services/midYear';

/**
 * ⚙️ 관리 › 새 학년도·학생 자료 › 학기 중 다시 올리기 › 학생 몇 명만 올리기(1.77.0).
 * 한 파일(시트 '학생'·'수강'·'학생 동아리'·'동아리 목록')에 적은 학생만 더하거나 고친다. 파일에 없는 학생은 그대로(사용자: 'N명 빠짐' 없이).
 * 수강은 학생 통합 자료의 '수강' 시트를 바꾸므로 새 학년도 바꾸기와 같은 방법(보관본 → 바꾸는 중 기록 → 바꾸기 → 다시 읽어 확인, 실패 시 자동 복구)으로 한다.
 */

interface IRoster {
  ref: INyFileRef;
  sheet?: string;
  rows?: string[][];
}

/** 다른 관리자가 30분 안에 시작해 아직 '바꾸는 중'인 기록(새 학년도 바꾸기와 같은 규칙) */
function othersRunning(list: INyHistory[], me: string, now: number = Date.now()): INyHistory | undefined {
  const h = list[0];
  if (!h || h.status !== 'running' || h.rolledBackAt || h.by === me) return undefined;
  return now - Date.parse(h.at) < 30 * 60 * 1000 ? h : undefined;
}

/** 끝나지 않은(중단·실패 후 복구 못 한) 바꾸기가 있으면 반쯤 바뀐 시트 위에 합치게 되므로 막는다(확인자 2회차) */
const UNFINISHED =
  "수강: 끝나지 않은 명단 바꾸기가 있어(중단됐거나 자동 복구를 못 함) 바꾸지 않았습니다. '🗓️ 새 학년도 한 번에 바꾸기' 화면 맨 위의 '바꾸기 전으로 되돌리기'를 먼저 눌러 주세요.";

const KIND_TEXT: Record<MidKind, string> = { add: '새로 넣음', update: '고침', same: '바뀌는 것 없음', conflict: '건너뜀' };
const work = (k: MidKind): boolean => k === 'add' || k === 'update';

/** 센스쿨 계정 저장 전 확인에서 멈춤(까닭은 이미 결과 줄에 적음) */
class SenGateStop extends Error {
  constructor() {
    super('stop');
    Object.setPrototypeOf(this, SenGateStop.prototype);
  }
}

export function AdminMidYear(props: {
  data: IAppData;
  graph: Graph;
  config: IAppConfig;
  year: number;
  rosterYear: number;
  /** 학년도는 바뀌었는데 '학생' 시트가 아직 지난 학년도 명단이면 그 학년도(rosterYearFor().stale, 검토 7회차 H5) */
  rosterStale?: number;
  /** rosterStale이 짐작뿐인가(3~4월, 기록·수강 학년도 없음): 센스쿨 계정은 막지 않고 확인받음(검토 8회차 I1) */
  rosterGuess?: boolean;
  /** 앱에서 '학생 명단'을 rosterYear로 바꾼 기록이 있는가(MS 계정 앞자리가 지난해여도 센스쿨 계정을 막지 않음, 검토 11회차 L6) */
  rosterSwitched?: boolean;
  onSettings?: (s: IAppSettings) => void;
  /** 저장하는 동안 위 학년도 고르기를 막게 알림 */
  onBusy?: (b: boolean) => void;
}): React.ReactElement {
  const { data, graph, config, year } = props;
  const [ask, askEl] = useConfirm();
  const input = React.useRef<HTMLInputElement>(null);
  const [busy, setBusy] = React.useState<string | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  const [up, setUp] = React.useState<(IMidUpload & { names: string[] }) | undefined>();
  const [details, setDetails] = React.useState<IMergeDetailResult[] | undefined>();
  const [clubs, setClubs] = React.useState<{ changes: IClubChange[]; dirChanges: IClubDirChange[]; notes: string[] } | string | undefined>();
  const [enroll, setEnroll] = React.useState<{ m: IEnrollMerge; roster: IRoster } | string | undefined>();
  /** 센스쿨 계정 미리 보기(학생 시트 센스쿨 계정 칸만 바뀜), 못 하면 까닭 */
  const [sen, setSen] = React.useState<{ plan: ISenPlan; sheet: string; warn?: string } | string | undefined>();
  /** 짐작 stale일 때 센스쿨 계정 저장 전에 고르는 확인란(검토 8회차 I1) */
  const [senOk, setSenOk] = React.useState(false);
  const [checking, setChecking] = React.useState(false);
  const [result, setResult] = React.useState<{ ok: boolean; warn?: boolean; lines: string[] } | undefined>();
  const seq = React.useRef(0);
  const lock = React.useRef(false);
  // 저장 중(확인창 포함)이면 아래 동아리 칸으로 가져오기를, 가져오는 중이면 저장을 막는다(같은 동아리 칸을 함께 쓰지 않게)
  const [saving, setSaving] = React.useState(false);
  useLeaveGuard(saving);
  const [importing, setImporting] = React.useState(false);
  const setLock = (v: boolean): void => {
    lock.current = v;
    setSaving(v);
    if (props.onBusy) props.onBusy(v);
  };
  /** 학교 명단(계정)에 있는 학번 → 이름 */
  const rosterName = React.useMemo(() => {
    const m: { [id: string]: string } = {};
    data.students.forEach((x) => (m[`${x.grade}${x.cls < 10 ? '0' : ''}${x.cls}${x.num < 10 ? '0' : ''}${x.num}`] = x.name));
    return m;
  }, [data.students]);
  const sameNameElsewhere = (id: string, name: string): string[] =>
    data.students
      .filter((x) => sameStudentName(x, name))
      .map((x) => `${x.grade}${x.cls < 10 ? '0' : ''}${x.cls}${x.num < 10 ? '0' : ''}${x.num}`)
      .filter((x) => x !== id);

  const ry = { year: props.rosterYear, stale: props.rosterStale, guess: props.rosterGuess, switched: props.rosterSwitched };
  const enrollPrefix = configSheet(config, 'enroll');
  /** 지금 학생 통합 자료와 그 안 수강 시트 */
  const loadRoster = async (): Promise<IRoster> => {
    const ref = await fileRef(graph, config, data, 'roster');
    const wb = await loadWorkbook('roster.xlsx', await downloadRef(graph, ref));
    const at = enrollSheetOf(config, wb.worksheets.map((w) => w.name));
    const ws = at ? wb.getWorksheet(at) : undefined;
    return { ref, sheet: ws ? ws.name : undefined, rows: ws ? sheetToRows(ws) : undefined };
  };
  /** 지금 학생 통합 자료 '학생' 시트로 센스쿨 계정 칸 미리 보기 */
  const loadSen = async (u: IMidUpload): Promise<{ plan: ISenPlan; sheet: string; warn?: string } | string> => {
    const ref = await fileRef(graph, config, data, 'roster');
    const block = testBlocked([ref]);
    if (block) return block;
    const wb = await loadWorkbook('roster.xlsx', await downloadRef(graph, ref));
    const names = wb.worksheets.map((w) => w.name);
    const at = sheetOf(config, 'student', names);
    if (!at) return `${missingSheetText('roster', configSheet(config, 'student'), names)} ⚙️ 관리 › 파일·연결을 확인해 주세요.`;
    const rows = sheetToRows(wb.getWorksheet(at)!);
    // '학생' 시트 학년도: 바꾸기 기록·수강 학년도에 더해 MS 계정 앞 두 자리로도 본다(확실할 때만 막음)
    const chk = midSenCheck(year, ry, msAccountYear(rows));
    if (chk.block) return chk.block;
    const plan = planSenColumn(rows, u.sen);
    if (plan.header < 0) return `${FILE_LABEL.roster} '${at}' 시트에서 학년·반·번호·이름 머리글을 찾지 못했습니다.`;
    if (plan.col < 0) return `${FILE_LABEL.roster} '${at}' 시트에 '센스쿨 계정' 열이 없습니다. 'MS 계정' 열 오른쪽에 '센스쿨 계정' 열을 더한 뒤 다시 올려 주세요.`;
    return { plan, sheet: at, ...(chk.warn ? { warn: chk.warn } : {}) };
  };
  const knownRoom = (g: number, room: string): boolean => {
    const tt = data.timetable;
    if (!tt) return true;
    const r = room.replace(/\s/g, '');
    return tt.courses.some((c) => c.grade === g && c.room.replace(/\s/g, '') === r);
  };
  // 수강은 '학생' 시트가 지난 학년도여도 막지 않는다(학년도만 맞춤, 검토 8회차 I1)
  // 다만 stale이 확실하고 지금 '수강' 시트(sheet)가 그 지난 학년도이면 막는다(검토 9회차 J1)
  const enrollWhy = (rows: string[][], sheet?: string[][]): string | undefined =>
    midEnrollBlock(year, ry, uploadEnrollYears(rows), sheet ? enrollSheetYear(sheet) : undefined);

  const reset = (): void => {
    seq.current++;
    setUp(undefined);
    setDetails(undefined);
    setClubs(undefined);
    setEnroll(undefined);
    setSen(undefined);
    setSenOk(false);
    setChecking(false);
  };
  // 학년도를 바꾸면 고른 파일을 버린다(다른 학년도 파일에 합쳐지지 않게)
  React.useEffect(() => {
    reset();
    setResult(undefined);
    setErr(undefined);
  }, [year]);

  const preview = async (u: IMidUpload & { names: string[] }): Promise<void> => {
    const my = ++seq.current;
    setUp(u);
    setDetails(undefined);
    setClubs(undefined);
    setEnroll(undefined);
    setSen(undefined);
    setSenOk(false);
    setChecking(true);
    const live = (): boolean => my === seq.current;
    try {
      const jobs: Promise<void>[] = [];
      if (u.details.length)
        jobs.push(
          mergeDetails({ graph, loc: data.settingsLoc, year, list: u.details, dryRun: true, roster: data.students }).then((r) => {
            if (live()) setDetails(r);
          })
        );
      if (u.clubs.length || u.clubList.length)
        jobs.push(
          mergeClubs(graph, data.settingsLoc, year, u.clubs, studentClubRoster(graph, config, data), true, u.clubList).then(
            (r) => {
              if (live()) {
                const rt = clubReplacedText(r.changes);
                setClubs({ changes: r.changes, dirChanges: r.dirChanges, notes: (rt ? [rt] : []).concat(clubSaveText(r)) });
              }
            },
            (e) => {
              if (live()) setClubs(`지금 동아리 목록·편성을 읽지 못했습니다. ${friendlyError(e)}`);
            }
          )
        );
      if (u.enroll) {
        const why = enrollWhy(u.enroll.rows);
        if (why) setEnroll(why);
        else
          jobs.push(
            loadRoster().then(
              (roster) => {
                if (!live()) return;
                const block = testBlocked([roster.ref]);
                if (block) return setEnroll(block);
                if (unfinished(historyOf(data.settings))) return setEnroll(UNFINISHED.replace('수강: ', '').replace('바꾸지 않았습니다', '지금은 수강을 바꿀 수 없습니다'));
                if (!roster.rows) return setEnroll(`${missingSheetText('roster', enrollPrefix, [])} ⚙️ 관리 › 파일·연결을 확인해 주세요.`);
                const staleWhy = enrollWhy(u.enroll!.rows, roster.rows);
                if (staleWhy) return setEnroll(staleWhy);
                try {
                  setEnroll({ m: mergeEnrollSheet(roster.rows, u.enroll!.rows, knownRoom, year), roster });
                } catch (e) {
                  setEnroll(friendlyError(e));
                }
              },
              (e) => {
                if (live()) setEnroll(`지금 학생 통합 자료를 읽지 못했습니다. ${friendlyError(e)}`);
              }
            )
          );
      }
      if (u.sen.length) {
        // 고른 학년도가 다르면 읽기 전에 막는다. 시트가 지난 학년도인지는 읽은 뒤 MS 계정과 함께 본다(loadSen)
        const senWhy = midSenCheck(year, ry, ry.year).block;
        if (senWhy) setSen(senWhy);
        else
          jobs.push(
            loadSen(u).then(
              (r) => {
                if (live()) setSen(r);
              },
              (e) => {
                if (live()) setSen(`지금 학생 통합 자료를 읽지 못했습니다. ${friendlyError(e)}`);
              }
            )
          );
      }
      await Promise.all(jobs);
    } finally {
      if (live()) setChecking(false);
    }
  };

  const pick = async (list: File[]): Promise<void> => {
    if (!list.length) return;
    setErr(undefined);
    setResult(undefined);
    reset();
    try {
      const big = list.find((f) => f.size > 30 * 1024 * 1024);
      if (big) throw new Error(`'${big.name}' 파일이 너무 큽니다(30MB 넘음).`);
      const bad = list.find((f) => !/\.xlsx$/i.test(f.name));
      if (bad) throw new Error(`'${bad.name}'은(는) 엑셀(.xlsx) 파일이 아닙니다. .xls 파일은 엑셀에서 .xlsx로 다시 저장해 올려 주세요.`);
      const files = await Promise.all(list.map(async (f) => ({ name: f.name, buf: await f.arrayBuffer() })));
      const u = await readMidUpload(files);
      if (!u.details.length && !u.clubs.length && !u.clubList.length && !u.enroll && !u.sen.length)
        throw new Error(
          `올린 파일에서 학생 정보·수강·동아리·센스쿨 계정 줄을 찾지 못했습니다. 양식의 '학생'·'수강'·'학생 동아리'·'동아리 목록'·'센스쿨 계정' 시트에 줄을 적었는지 확인해 주세요.${u.warnings.length ? ` (${u.warnings.join(' ')})` : ''}`
        );
      await preview({ ...u, names: list.map((f) => f.name) });
    } catch (e) {
      reset();
      setErr(friendlyError(e));
    }
  };

  const downloadTemplate = async (): Promise<void> => {
    setBusy('양식 만드는 중…');
    setErr(undefined);
    try {
      let header: string[] | undefined;
      try {
        const r = await loadRoster();
        const h = r.rows ? targetHeader(r.rows, 'enroll') : -1;
        if (r.rows && h >= 0) header = r.rows[h];
      } catch {
        header = undefined;
      }
      const name = midYearTemplateFileName(year);
      saveBlob(new Blob([await buildMidYearTemplate(year, header)], { type: XLSX_TYPE }), name);
      setResult({ ok: true, lines: [`내려받기 폴더에 '${name}' 파일이 생겼습니다. 적는 방법은 파일 안 '작성 방법' 시트에 있습니다.${header ? '' : ' 지금 학생 통합 자료를 읽지 못해 수강 시트는 기본 머리글로 만들었습니다.'}`] });
    } catch (e) {
      setErr(`양식을 만들지 못했습니다. ${friendlyError(e)}`);
    } finally {
      setBusy(undefined);
    }
  };

  // ---- 미리 보기 요약
  const dChanges = (details || []).reduce<IMergeDetailResult['changes']>((a, r) => a.concat(r.changes), []);
  /** 학생 정보 표의 줄: 반 파일을 읽지 못한 반은 그 까닭 한 줄, 나머지는 학생마다 한 줄 */
  const dRows = (details || []).reduce<{ r: IMergeDetailResult; c?: IMergeDetailResult['changes'][0] }[]>((a, r) => a.concat(r.ok ? r.changes.map((c) => ({ r, c })) : [{ r }]), []);
  const cChanges = clubs && typeof clubs !== 'string' ? clubs.changes : [];
  const dirChanges = clubs && typeof clubs !== 'string' ? clubs.dirChanges.filter((c) => c.kind !== 'same') : [];
  const eChanges = enroll && typeof enroll !== 'string' ? enroll.m.changes : [];
  const count = (l: { kind: MidKind }[], k: MidKind): number => l.filter((x) => x.kind === k).length;
  const dWork = dChanges.filter((c) => work(c.kind)).length;
  const cWork = cChanges.filter((c) => work(c.kind)).length;
  const eWork = eChanges.filter((c) => work(c.kind)).length;
  /** 짐작 stale 경고가 있는데 확인란을 아직 고르지 않음: 센스쿨 계정은 저장하지 않는다(검토 8회차 I1) */
  const senWaiting = !!(sen && typeof sen !== 'string' && sen.warn && !senOk);
  const senPlan = sen && typeof sen !== 'string' && !senWaiting ? sen.plan : undefined;
  const sWork = senPlan ? senPlan.changes.length : 0;
  const anyWork = dWork + cWork + eWork + sWork + dirChanges.length > 0;
  const summary = (l: { kind: MidKind }[]): string =>
    (['add', 'update', 'same', 'conflict'] as MidKind[])
      .filter((k) => count(l, k))
      .map((k) => `${KIND_TEXT[k]} ${count(l, k)}명`)
      .join(', ');

  /**
   * 학생 통합 자료를 바꾸기 전 확인(수강·센스쿨 계정 같이): 앱 설정을 새로 읽어 다른 분이 바꾸는 중이거나 끝나지 않은 바꾸기가 있으면 멈춘다.
   * 통과하면 바꾸기 기록을 설정 파일에 남기는 함수(saveH)와 끝난 기록을 몇 번 다시 해 보며 남기는 함수(saveFinal)를 준다(검토 5회차 F4)
   */
  const historyGate = async (
    label: string,
    lines: string[]
  ): Promise<{ me: string; saveH: (h: INyHistory) => Promise<void>; saveFinal: (h: INyHistory, warnings: string[]) => Promise<void> } | undefined> => {
    const me = shortName(data.me.displayName);
    if (settingsUnavailable()) {
      lines.push(`${label}: 앱 설정 파일을 읽지 못한 상태라 바꾸기 기록을 남길 수 없어 바꾸지 않았습니다. 앱을 닫았다 다시 연 뒤 다시 해 주세요.`);
      return undefined;
    }
    const fresh = await peekSettings(graph, data.settingsLoc);
    if (!fresh) {
      lines.push(`${label}: 앱 설정 파일을 새로 읽지 못해 바꾸지 않았습니다. 잠시 뒤 다시 해 주세요.`);
      return undefined;
    }
    const list = historyOf(fresh);
    const other = othersRunning(list, me);
    if (other) {
      lines.push(`${label}: ${other.by} 선생님이 명단 바꾸기를 하는 중이라 바꾸지 않았습니다. 30분 뒤 다시 해 주세요.`);
      return undefined;
    }
    if (unfinished(list)) {
      lines.push(UNFINISHED);
      return undefined;
    }
    const cur = { s: fresh };
    const upsert = (l: INyHistory[], h: INyHistory): INyHistory[] => [h].concat(l.filter((x) => x.at !== h.at));
    const saveH = async (h: INyHistory): Promise<void> => {
      const base = historyOf(cur.s).filter((x) => !h.carriedAt || x.at !== h.carriedAt);
      const saved = await saveSettingsAs(graph, data, withHistory(cur.s, upsert(base, h)), 'newYear', me);
      // 저장은 차례로 한 번씩만 한다
      // eslint-disable-next-line require-atomic-updates
      cur.s = saved;
      if (props.onSettings) props.onSettings(saved);
    };
    const saveFinal = async (h: INyHistory, warnings: string[]): Promise<void> => {
      for (let i = 0; i < 3; i++) {
        try {
          await saveH(h);
          return;
        } catch {
          await new Promise((resolve) => setTimeout(resolve, 1500));
        }
      }
      warnings.push('바꾸기 기록을 설정 파일에 남기지 못했습니다(보관본은 보관 폴더에 있음).');
    };
    return { me, saveH, saveFinal };
  };

  const runEnroll = async (lines: string[]): Promise<{ ok: boolean; stop: boolean; backup?: string }> => {
    const gate = await historyGate('수강', lines);
    if (!gate) return { ok: false, stop: false };
    const { me, saveH } = gate;
    // 바꾸기 직전에 학생 통합 자료를 새로 읽어 다시 합친다(미리 본 뒤 누가 고쳤어도 그 내용 위에 합침)
    setBusy('수강: 지금 학생 통합 자료를 다시 읽는 중…');
    const roster = await loadRoster();
    const block = testBlocked([roster.ref]);
    if (block) {
      lines.push(`수강: ${block}`);
      return { ok: false, stop: false };
    }
    if (!roster.rows || !roster.sheet) {
      lines.push("수강: 지금 학생 통합 자료에서 '수강' 시트를 찾지 못해 바꾸지 않았습니다.");
      return { ok: false, stop: false };
    }
    const staleWhy = enrollWhy(up!.enroll!.rows, roster.rows);
    if (staleWhy) {
      lines.push(`수강: 저장하지 않았습니다. ${staleWhy}`);
      return { ok: false, stop: false };
    }
    const m = mergeEnrollSheet(roster.rows, up!.enroll!.rows, knownRoom, year);
    if (!m.changes.some((c) => work(c.kind))) {
      lines.push('수강: 바뀌는 학생이 없습니다.');
      return { ok: true, stop: false };
    }
    if (!enrollKeepsOthers(m, roster.rows)) {
      lines.push('수강: 다른 학생 줄이 빠지는 것으로 계산되어 바꾸지 않았습니다(앱 오류). 관리자에게 알려 주세요.');
      return { ok: false, stop: false };
    }
    const plan: INyPlan = { year: props.rosterYear, roster: { ref: roster.ref, sheets: [{ kind: 'enroll', sheet: roster.sheet, header: m.header, rows: m.rows }], expect: {} } };
    const r = await applyPlan(graph, config, data, plan, me, (t) => setBusy(`수강: ${t}`), saveH);
    if (r.history) await gate.saveFinal(r.history, r.warnings);
    audit('admin', r.ok ? '학기 중 다시 올리기: 수강' : '학기 중 다시 올리기: 수강 실패', m.changes.filter((c) => work(c.kind)).length);
    const backup = r.history && r.history.backups.length ? r.history.backups[0].name : undefined;
    if (r.ok) {
      clearScheduleCache();
      lines.push(
        `수강: ${m.changes
          .filter((c) => work(c.kind))
          .map((c) => enrollLabel(c))
          .join(', ')} 학생의 수강을 바꿨습니다(다른 학생 줄 그대로, 학생 통합 자료 보관본 있음). ${enrollUndoText(backup, false)}`
      );
    } else lines.push(`수강: ${r.error || '바꾸지 못했습니다.'}${r.restored ? ' 학생 통합 자료는 바꾸기 전으로 되돌렸습니다.' : ''}`);
    r.warnings.forEach((w) => lines.push(`수강: ${w}`));
    // 쓰다가 실패했는데 자동으로 되돌리지 못함: 학생 통합 자료가 반쯤 바뀌었을 수 있다
    const half = !r.ok && !!r.history && r.history.restored === false;
    if (half) lines.push("수강: 학생 통합 자료가 일부만 바뀌었을 수 있습니다. '🗓️ 새 학년도 한 번에 바꾸기' 화면 맨 위의 '바꾸기 전으로 되돌리기'를 눌러 주세요.");
    return { ok: r.ok, stop: half, backup };
  };

  const save = async (): Promise<void> => {
    if (!up || lock.current || importing) return;
    // 확인창이 떠 있는 동안에도 파일 고르기·학년도 바꾸기를 막는다(끝난 뒤 다른 파일 미리 보기를 덮지 않게)
    setLock(true);
    const my = seq.current;
    const many = dWork + cWork + eWork > 30;
    const senSkip = senPlan ? senPlan.skipped.length : 0;
    const unknown = eChanges.filter((c) => work(c.kind) && c.unknownRooms).map((c) => enrollLabel(c));
    const failedCls = (details || []).filter((r) => !r.ok);
    const skipped = count(dChanges, 'conflict') + count(cChanges, 'conflict') + count(eChanges, 'conflict') + failedCls.length;
    const parts = [
      dWork ? `• 학생 정보: ${summary(dChanges.filter((c) => work(c.kind)))}` : '',
      eWork ? `• 수강: ${eWork}명. 학생 통합 자료의 '수강' 시트에서 이 학생 줄만 바꾸고, 바꾸기 전 보관본을 남깁니다.` : '',
      unknown.length ? `• ${unknown.join(', ')}: 지금 수업 목록에 없는 강의실이 있어 수업 선생님이 연결되지 않습니다.` : '',
      cWork ? `• 학생 동아리: ${cWork}명` : '',
      sWork && senPlan ? `• 센스쿨 계정: ${senCountText(senPlan)}. 학생 통합 자료 '학생' 시트의 센스쿨 계정 칸만 바꾸고, 바꾸기 전 보관본을 남깁니다.` : '',
      senWaiting ? '• 센스쿨 계정: 확인란을 고르지 않아 이번에는 저장하지 않습니다.' : '',
      dirChanges.length ? `• 동아리 목록: ${dirChanges.length}개(${dirChanges.map((c) => c.club).slice(0, 5).join(', ')}${dirChanges.length > 5 ? ' 등' : ''})` : '',
      skipped ? `• 건너뜀 ${skipped}건은 저장하지 않습니다.` : '',
      senSkip ? `• 센스쿨 계정 ${senSkip}명은 학생 시트에서 찾지 못하거나 이름이 달라 넣지 않습니다.` : '',
      many ? `• 바뀌는 학생이 ${dWork + cWork + eWork}명입니다. 학교 전체 파일을 올린 것이 아닌지 확인해 주세요.` : '',
      '• 파일에 적지 않은 학생과 담임이 적은 전화·비고·상담 기록은 그대로 둡니다.'
    ].filter((x) => x);
    if (!(await ask(`${year}학년도 자료에 올린 학생만 저장합니다.\n${parts.join('\n')}`, '올린 학생만 저장하기'))) {
      setLock(false);
      return;
    }
    setBusy('저장하는 중…');
    setResult(undefined);
    const lines: string[] = [];
    let ok = true;
    let warn = false;
    let stop = false;
    try {
      // 미리 보기에서 읽지 못했거나 막힌 부분도 결과에 남긴다(조용히 건너뛰지 않게)
      if (up.enroll && typeof enroll === 'string') {
        ok = false;
        lines.push(`수강: 저장하지 않았습니다. ${enroll}`);
      }
      if (up.sen.length && typeof sen === 'string') {
        ok = false;
        lines.push(`센스쿨 계정: 저장하지 않았습니다. ${sen}`);
      }
      if (senWaiting) {
        ok = false;
        lines.push("센스쿨 계정: 확인란을 고르지 않아 저장하지 않았습니다. '학생' 시트가 새 학년도 명단인지 확인한 뒤 다시 저장해 주세요.");
      }
      if ((up.clubs.length || up.clubList.length) && typeof clubs === 'string') {
        ok = false;
        lines.push(`동아리: 저장하지 않았습니다. ${clubs}`);
      }
      failedCls.forEach((r) => lines.push(`학생 정보 ${r.grade}-${r.cls}반: ${r.error}`));
      if (skipped) {
        ok = false;
        lines.push(`건너뛴 ${skipped}건(미리 보기 표의 '건너뜀')은 저장하지 않았습니다. 고쳐서 그 학생만 다시 올려 주세요.`);
      }
      let enrollBackup: string | undefined;
      if (eWork && up.enroll) {
        try {
          const r = await runEnroll(lines);
          enrollBackup = r.backup;
          ok = r.ok && ok;
          stop = r.stop;
        } catch (e) {
          ok = false;
          lines.push(`수강: 바꾸지 못했습니다. ${friendlyError(e)}`);
        }
      }
      if (stop) lines.push('학생 통합 자료를 먼저 확인해야 하므로 센스쿨 계정·학생 정보·동아리는 저장하지 않았습니다.');
      if (sWork && senPlan && !stop) {
        setBusy('센스쿨 계정 저장하는 중…');
        try {
          // 수강과 같은 확인(다른 분이 바꾸는 중·끝나지 않은 바꾸기)을 하고, 바꾸기 기록을 남겨 '바꾸기 전으로 되돌리기'로 되돌릴 수 있게 한다
          const gate = await historyGate('센스쿨 계정', lines);
          if (!gate) throw new SenGateStop();
          const r = await applySenColumn(graph, config, data, props.rosterYear, up.sen, (t) => setBusy(`센스쿨 계정: ${t}`), {
            by: gate.me,
            saveRunning: gate.saveH
          });
          if (r.history) await gate.saveFinal(r.history, r.warnings);
          // 센스쿨 계정 기록이 가장 최근이 되면 되돌리기 단추는 센스쿨 계정만 되돌리므로 앞의 수강 안내를 고친다
          if (r.history && rollbackTarget([r.history])) lines.forEach((l, i) => (lines[i] = l.replace(enrollUndoText(enrollBackup, false), enrollUndoText(enrollBackup, true))));
          if (r.ok) {
            const n = r.plan ? senCountText(r.plan) : '';
            lines.push(
              n
                ? `센스쿨 계정: ${n}. 학생 통합 자료 보관본(보관 › ${r.backup})을 남겼습니다. 되돌리려면 '🗓️ 새 학년도 한 번에 바꾸기' 화면 맨 위의 '바꾸기 전으로 되돌리기'를 누릅니다.`
                : '센스쿨 계정: 바뀌는 학생이 없습니다.'
            );
            if (r.plan && r.plan.skipped.length) {
              warn = true;
              lines.push(`센스쿨 계정: ${r.plan.skipped.length}명은 학생 시트에서 찾지 못하거나 이름이 달라 넣지 않았습니다(${r.plan.skipped.slice(0, 5).map((x) => x.id).join(', ')}${r.plan.skipped.length > 5 ? ' 외' : ''}).`);
            }
          } else {
            ok = false;
            // 오류 글에 바뀐 칸 없음·보관본으로 되돌림·보관본 이름이 들어 있다(검토 6회차 G4)
            lines.push(`센스쿨 계정: ${r.error || '저장하지 못했습니다.'}`);
            if (r.restored === false) stop = true;
          }
          r.warnings.forEach((w) => lines.push(`센스쿨 계정: ${w}`));
          audit('admin', r.ok ? '학기 중 다시 올리기: 센스쿨 계정' : '학기 중 다시 올리기: 센스쿨 계정 실패', r.plan ? r.plan.changes.length : 0);
        } catch (e) {
          ok = false;
          if (!(e instanceof SenGateStop)) lines.push(`센스쿨 계정: 저장하지 못했습니다. ${friendlyError(e)}`);
        }
      }
      if (dWork && !stop) {
        setBusy('학생 정보 저장하는 중…');
        const res = await mergeDetails({ graph, loc: data.settingsLoc, year, list: up.details, roster: data.students, onStep: (i, n) => setBusy(`학생 정보 저장하는 중… (${i}/${n}반)`) });
        const done = res.reduce((a, r) => a + (r.ok ? r.changes.filter((c) => work(c.kind)).length : 0), 0);
        const bad = res.filter((r) => !r.ok);
        if (done) lines.push(`학생 정보: ${done}명을 저장했습니다.`);
        bad.forEach((r) => lines.push(`학생 정보 ${r.grade}-${r.cls}반: ${r.error}`));
        if (bad.length) ok = false;
        audit('admin', bad.length ? '학기 중 다시 올리기: 학생 정보(일부 실패)' : '학기 중 다시 올리기: 학생 정보', done);
      }
      if ((cWork || dirChanges.length) && !stop) {
        setBusy('동아리 저장하는 중…');
        try {
          const r = await mergeClubs(graph, data.settingsLoc, year, up.clubs, studentClubRoster(graph, config, data), false, up.clubList);
          const n = r.changes.filter((c) => work(c.kind)).length;
          const nd = r.dirChanges.filter((c) => c.kind !== 'same').length;
          // 넣거나 바꾼 학번만 나눠 센다(동아리 칸에 적음·대기·못 넣음)
          const cnt = clubSaveCounts(r, r.changes.filter((c) => c.kind === 'add' || c.kind === 'update').map((c) => c.id));
          lines.push(
            r.saved
              ? `동아리: ${[n ? `학생 ${n}명(${clubSaveCountText(cnt)})` : '', nd ? `동아리 목록 ${nd}개` : ''].filter((x) => x).join(', ')}을 저장했습니다.`
              : '동아리: 바뀌는 것이 없습니다.'
          );
          // 학생 시트에 아직 줄이 없는 학생(전입생)은 대기, 학번·이름이 다른 학생은 넣지 않음(나머지는 저장함)
          clubSaveText(r).forEach((t) => lines.push(`동아리: ${t}`));
          if (r.skipped.length) ok = false;
          else if (r.pending.length) warn = true;
          audit('admin', '학기 중 다시 올리기: 동아리', n);
        } catch (e) {
          ok = false;
          lines.push(`동아리: 저장하지 못했습니다. ${friendlyError(e)}`);
          audit('admin', '학기 중 다시 올리기: 동아리 실패', 0);
        }
      }
      if (ok) lines.push('선생님들이 앱을 새로 열면 반영됩니다.');
      setResult({ ok, warn, lines });
      // 그사이 다른 파일을 골랐으면(막았지만 혹시) 그 미리 보기는 건드리지 않는다
      if (my === seq.current) {
        if (ok) reset();
        else await preview(up);
      }
    } finally {
      setBusy(undefined);
      setLock(false);
    }
  };

  const kindCell = (k: MidKind, extra?: string): React.ReactElement => (
    <span className={k === 'conflict' ? styles.badText : k === 'same' ? styles.muted : styles.okText}>
      {KIND_TEXT[k]}
      {extra ? ` ${extra}` : ''}
    </span>
  );

  return (
    <div>
      {askEl}
      <p style={{ margin: '0 0 4px', fontWeight: 600 }}>파일에 적은 학생만 바뀌고, 적지 않은 학생은 그대로 남습니다.</p>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        전입생이 오거나 몇몇 학생의 생년월일·전화·수강(선택 과목 블록)·동아리가 바뀌었을 때 그 학생만 적어 올립니다. 비워 둔 칸은 지금 값을 지우지 않습니다. 학기 초에 센스쿨 아이디를 받으면 학번·센스쿨 계정 두 칸만 있는 파일을 올립니다.
      </p>
      <div className={styles.filterRow}>
        <button type="button" className={styles.folderBtn} disabled={!!busy || checking} onClick={() => downloadTemplate().catch(() => undefined)}>
          📥 빈 양식 내려받기(엑셀)
        </button>
        <input
          ref={input}
          type="file"
          accept=".xlsx"
          multiple
          style={{ display: 'none' }}
          onChange={(e) => {
            const fs = e.target.files ? Array.from(e.target.files) : [];
            e.target.value = '';
            pick(fs).catch(() => undefined);
          }}
        />
        <button type="button" className={styles.folderBtn} disabled={!!busy} onClick={() => input.current && input.current.click()}>
          📂 작성한 엑셀 올리기
        </button>
      </div>
      <p className={styles.muted}>양식의 &apos;학생&apos;·&apos;수강&apos;·&apos;학생 동아리&apos;·&apos;동아리 목록&apos;·&apos;센스쿨 계정&apos; 시트 중 쓰는 시트만 채웁니다. 동아리 담당 교사·수업 위치는 &apos;동아리 목록&apos; 시트에 동아리마다 한 줄로 적습니다. 나이스 학생편성현황에서 그 학생 줄만 복사해 &apos;수강&apos; 시트에 붙여도 됩니다.</p>
      {year === props.rosterYear && <ClubFileImport graph={graph} data={data} config={config} year={year} disabled={!!busy || checking || saving} onBusy={setImporting} />}
      {err && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline onDismiss={() => setErr(undefined)}>
          {err}
        </MessageBar>
      )}
      {result && (
        <MessageBar
          messageBarType={result.ok ? (result.warn ? MessageBarType.warning : MessageBarType.success) : MessageBarType.error}
          isMultiline
          onDismiss={() => setResult(undefined)}
          styles={{ text: { wordBreak: 'keep-all' } }}
        >
          {result.lines.map((l, i) => (
            <div key={i}>{l}</div>
          ))}
        </MessageBar>
      )}
      {busy && <Spinner size={SpinnerSize.small} label={busy} labelPosition="right" styles={{ root: { justifyContent: 'flex-start', marginTop: 6 } }} />}
      {up && (
        <div className={styles.section}>
          <b>{up.names.join(', ')}</b>
          <ul className={styles.muted} style={{ margin: '4px 0' }}>
            {up.used.map((u) => (
              <li key={u}>{u}</li>
            ))}
          </ul>
          {up.warnings.length > 0 && (
            <MessageBar messageBarType={MessageBarType.warning} isMultiline>
              {up.warnings.join(' ')}
            </MessageBar>
          )}

          {up.details.length > 0 && (
            <>
              <h4 className={styles.midSub}>👥 학생 정보 {details ? `(${summary(dChanges)})` : ''}</h4>
              {!details ? (
                <span className={styles.muted}>지금 반 파일과 맞춰 보는 중…</span>
              ) : (
                <PagedRows rows={pageFirst(dRows, (x) => !x.c || x.c.kind === 'conflict' || (x.c.kind === 'add' && !rosterName[x.c.s.id]))} label="학생 정보 쪽 번호">
                  {(rows) => (
                    <div className={styles.tableWrap}>
                      <table className={styles.table}>
                        <thead>
                          <tr>
                            <th>학생</th>
                            <th>결과</th>
                          </tr>
                        </thead>
                        <tbody>
                          {rows.map(({ r, c }) =>
                            !c ? (
                              <tr key={`${r.grade}-${r.cls}`}>
                                <td>
                                  {r.grade}-{r.cls}반
                                </td>
                                <td className={styles.badText}>{r.error}</td>
                              </tr>
                            ) : (
                              <tr key={`${c.s.id}-${c.s.name}`}>
                                <td>{enrollLabel(c.s)}</td>
                                <td>
                                  {kindCell(
                                    c.kind,
                                    c.kind === 'conflict'
                                      ? `: 이 학번에 다른 학생(${c.other})이 있어 저장하지 않습니다. 학번을 고쳐 다시 올려 주세요.`
                                      : c.kind === 'add' && !rosterName[c.s.id]
                                        ? '(확인 필요)'
                                        : c.fields.length
                                          ? `(${c.fields.join('·')})`
                                          : ''
                                  )}
                                  {c.kind === 'add' && !rosterName[c.s.id] && (
                                    <div className={styles.badText}>
                                      학교 명단(MS 계정)에 없는 학생입니다. 저장은 되지만, 학적변동 엑셀에 전입을 적거나 학생 명단에 MS 계정을 넣어야 채팅·보고서 분류·수업 선생님 화면에 나옵니다.
                                    </div>
                                  )}
                                  {c.kind === 'add' && sameNameElsewhere(c.s.id, c.s.name).length > 0 && (
                                    <div className={styles.muted}>
                                      같은 이름 학생이 {sameNameElsewhere(c.s.id, c.s.name).join(', ')}에도 있습니다. 반을 옮긴 학생이면 옛 반 줄이 남으니 옛 반 담임이 우리 반 › 학생 정보에서 &apos;빠짐&apos;으로 적어 주세요.
                                    </div>
                                  )}
                                  {c.kind !== 'add' && c.kind !== 'conflict' && c.s.mark === '빠짐' && (
                                    <div className={styles.muted}>이 학생은 담임이 명단에서 &apos;빠짐&apos;으로 뺀 상태입니다. 다시 보이게 하려면 담임이 우리 반 › 학생 정보에서 바꿔 주세요.</div>
                                  )}
                                </td>
                              </tr>
                            )
                          )}
                        </tbody>
                      </table>
                    </div>
                  )}
                </PagedRows>
              )}
            </>
          )}

          {up.enroll && (
            <>
              <h4 className={styles.midSub}>📚 수강(선택 과목) {eChanges.length ? `(${summary(eChanges)})` : ''}</h4>
              {enroll === undefined ? (
                <span className={styles.muted}>지금 학생 통합 자료와 맞춰 보는 중…</span>
              ) : typeof enroll === 'string' ? (
                <MessageBar messageBarType={MessageBarType.warning} isMultiline>
                  {enroll} 수강은 저장하지 않습니다.
                </MessageBar>
              ) : (
                <>
                  {enroll.m.warnings.length > 0 && (
                    <MessageBar messageBarType={MessageBarType.warning} isMultiline>
                      {enroll.m.warnings.join(' ')}
                    </MessageBar>
                  )}
                  <PagedRows rows={pageFirst(enroll.m.changes, (c) => c.kind === 'conflict' || !!c.unknownRooms)} label="수강 쪽 번호">
                    {(rows) => (
                      <div className={styles.tableWrap}>
                        <table className={styles.table}>
                          <thead>
                            <tr>
                              <th>학생</th>
                              <th>지금</th>
                              <th>바뀐 뒤</th>
                              <th>결과</th>
                            </tr>
                          </thead>
                          <tbody>
                            {rows.map((c) => (
                              <tr key={`${c.grade}-${c.cls}-${c.num}-${c.name}`}>
                                <td>{enrollLabel(c)}</td>
                                <td>{c.before.length ? c.before.join(', ') : <span className={styles.muted}>없음</span>}</td>
                                <td>{c.after.join(', ')}</td>
                                <td>
                                  {kindCell(c.kind, c.kind === 'conflict' ? `: ${c.other}. 고쳐서 다시 올려 주세요.` : c.unknownRooms && work(c.kind) ? '(확인 필요)' : '')}
                                  {c.unknownRooms && (
                                    <div className={styles.badText}>{c.unknownRooms.join(', ')} 강의실은 지금 수업 목록에 없어 담당 선생님이 연결되지 않습니다. 저장은 되지만 강의실 이름을 확인해 주세요.</div>
                                  )}
                                  {c.elsewhere && <div className={styles.muted}>같은 이름 학생 줄이 {c.elsewhere.join(', ')}에도 있습니다. 반을 옮긴 학생이면 옛 줄이 남습니다.</div>}
                                </td>
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </div>
                    )}
                  </PagedRows>
                  <p className={styles.muted}>학생 통합 자료 &apos;{enroll.roster.sheet}&apos; 시트 {enroll.m.before}줄 중 위 학생 줄만 바뀌고 나머지는 그대로입니다.</p>
                </>
              )}
            </>
          )}

          {up.clubList.length > 0 && clubs && typeof clubs !== 'string' && (
            <>
              <h4 className={styles.midSub}>📋 동아리 목록 {dirChanges.length ? `(바뀜 ${dirChanges.length}개)` : '(바뀌는 것 없음)'}</h4>
              {dirChanges.length > 0 && (
                <div className={styles.tableWrap}>
                  <table className={styles.table}>
                    <thead>
                      <tr>
                        <th>동아리</th>
                        <th>지금</th>
                        <th>바뀐 뒤</th>
                      </tr>
                    </thead>
                    <tbody>
                      {dirChanges.map((c) => (
                        <tr key={c.club}>
                          <td>{c.club}</td>
                          <td>{c.before || <span className={styles.muted}>{c.kind === 'add' ? '새 동아리' : '없음'}</span>}</td>
                          <td>{c.after}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              )}
            </>
          )}

          {(up.clubs.length > 0 || (up.clubList.length > 0 && typeof clubs !== 'object')) && (
            <>
              <h4 className={styles.midSub}>🎨 학생 동아리 {cChanges.length ? `(${summary(cChanges)})` : ''}</h4>
              {clubs === undefined ? (
                <span className={styles.muted}>지금 동아리 목록·편성과 맞춰 보는 중…</span>
              ) : typeof clubs === 'string' ? (
                <MessageBar messageBarType={MessageBarType.warning} isMultiline>
                  {clubs}
                </MessageBar>
              ) : (
                <PagedRows rows={pageFirst(clubs.changes, (c) => c.kind === 'conflict')} label="학생 동아리 쪽 번호">
                  {(rows) => (
                    <div className={styles.tableWrap}>
                      <table className={styles.table}>
                        <thead>
                          <tr>
                            <th>학생</th>
                            <th>지금</th>
                            <th>바뀐 뒤</th>
                            <th>결과</th>
                          </tr>
                        </thead>
                        <tbody>
                          {rows.map((c) => (
                            <tr key={`${c.id}-${c.name}`}>
                              <td>
                                {c.id} {c.name}
                              </td>
                              <td>{c.before || <span className={styles.muted}>없음</span>}</td>
                              <td>{c.after}</td>
                              <td>{kindCell(c.kind, c.kind === 'conflict' ? `: ${c.other}. 학번을 고쳐 다시 올려 주세요.` : '')}</td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                      {clubs.notes.map((t, i) => (
                        <div key={i} className={styles.mcWarn} style={{ fontSize: 12 }}>
                          {t}
                        </div>
                      ))}
                    </div>
                  )}
                </PagedRows>
              )}
            </>
          )}

          {up.sen.length > 0 && (
            <>
              <h4 className={styles.midSub}>🔑 센스쿨 계정 {sen && typeof sen !== 'string' ? `(${senCountText(sen.plan) || '바뀌는 것 없음'})` : ''}</h4>
              {sen === undefined ? (
                <span className={styles.muted}>지금 학생 통합 자료와 맞춰 보는 중…</span>
              ) : typeof sen === 'string' ? (
                <MessageBar messageBarType={MessageBarType.warning} isMultiline>
                  {sen} 센스쿨 계정은 저장하지 않습니다.
                </MessageBar>
              ) : (
                <>
                  {sen.warn && (
                    <MessageBar messageBarType={MessageBarType.warning} isMultiline>
                      {sen.warn}
                      <Checkbox
                        label={`'학생' 시트가 ${year}학년도 명단입니다. 센스쿨 계정을 저장합니다.`}
                        checked={senOk}
                        disabled={!!busy || saving}
                        onChange={(_, v) => setSenOk(!!v)}
                        styles={{ root: { marginTop: 6 } }}
                      />
                    </MessageBar>
                  )}
                  {sen.plan.changes.length > 0 && (
                    <PagedRows rows={pageFirst(sen.plan.changes, (c) => c.kind === 'clear')} label="센스쿨 계정 쪽 번호">
                      {(rows) => (
                        <div className={styles.tableWrap}>
                          <table className={styles.table}>
                            <thead>
                              <tr>
                                <th>학생</th>
                                <th>지금</th>
                                <th>바뀐 뒤</th>
                                <th>결과</th>
                              </tr>
                            </thead>
                            <tbody>
                              {rows.map((c) => (
                                <tr key={c.id}>
                                  <td>
                                    {c.id} {c.name}
                                  </td>
                                  <td>{c.before || <span className={styles.muted}>없음</span>}</td>
                                  <td>{c.after || <span className={styles.muted}>지움</span>}</td>
                                  <td>
                                    <span className={c.kind === 'clear' ? styles.badText : styles.okText}>{SEN_KIND_TEXT[c.kind]}</span>
                                  </td>
                                </tr>
                              ))}
                            </tbody>
                          </table>
                        </div>
                      )}
                    </PagedRows>
                  )}
                  {sen.plan.skipped.length > 0 && (
                    <div className={styles.mcWarn} style={{ fontSize: 12 }}>
                      넣지 않는 학생 {sen.plan.skipped.length}명: {sen.plan.skipped.slice(0, 10).map((x) => `${x.id}(${x.why})`).join(', ')}
                      {sen.plan.skipped.length > 10 ? ' 외' : ''}
                    </div>
                  )}
                  <p className={styles.muted}>
                    학생 통합 자료 &apos;{sen.sheet}&apos; 시트의 센스쿨 계정 칸만 바뀝니다. 비워 둔 칸과 파일에 없는 학생은 지금 값 그대로입니다{sen.plan.same ? `(같은 값 ${sen.plan.same}명)` : ''}.
                  </p>
                </>
              )}
            </>
          )}

          <p className={styles.muted} style={{ marginBottom: 0 }}>
            아직 저장 전입니다.
            {(() => {
              const n = count(dChanges, 'conflict') + count(cChanges, 'conflict') + count(eChanges, 'conflict') + (details || []).filter((r) => !r.ok).length;
              return n ? ` 건너뜀 ${n}건은 저장되지 않습니다.` : '';
            })()}
          </p>
          <div className={styles.row} style={{ marginTop: 6 }}>
            <PrimaryButton
              text={checking ? '지금 자료와 맞춰 보는 중…' : busy || '💾 올린 학생만 저장하기'}
              disabled={!!busy || checking || !anyWork || importing}
              onClick={() => save().catch(() => undefined)}
            />
            <button type="button" className={styles.folderBtn} disabled={!!busy} onClick={() => reset()}>
              올린 파일 지우기
            </button>
          </div>
          {!checking && !anyWork && !senWaiting && <p className={styles.muted}>바뀌는 학생이 없습니다.</p>}
        </div>
      )}
    </div>
  );
}

/**
 * 지금 명단 학년도 동아리는 학생 시트 동아리 칸에 둔다. 통합 자료로 바꾸기 전 앱 설정 폴더 학생 동아리 편성 파일에만 있는
 * 학생(동아리 칸이 빈 학생)이 있으면 알리고, 한 번에 동아리 칸으로 가져온다(파일은 그대로 둠).
 * 한 번 가져오면 같은 파일로는 다시 알리지 않는다. 학생 시트에 줄이 없는 학생은 수만 알리고 단추는 없다
 */
function ClubFileImport(p: {
  graph: Graph;
  data: IAppData;
  config: IAppConfig;
  year: number;
  disabled?: boolean;
  onBusy?: (busy: boolean) => void;
}): React.ReactElement | null {
  const [info, setInfo] = React.useState<IClubData | undefined>();
  const [busy, setBusyState] = React.useState(false);
  useLeaveGuard(busy);
  const [msg, setMsg] = React.useState<{ ok: boolean; muted?: boolean; text: string } | undefined>();
  const [n, setN] = React.useState(0);
  const [takeDiff, setTakeDiff] = React.useState(false);
  // 두 번 눌러도 한 번만(상태는 다음 그리기에야 바뀌므로 ref로 막음)
  const lock = React.useRef(false);
  const setBusy = (v: boolean): void => {
    lock.current = v;
    setBusyState(v);
    if (p.onBusy) p.onBusy(v);
  };
  React.useEffect(() => {
    let live = true;
    readClubs(p.graph, p.data.settingsLoc, p.year, studentClubRoster(p.graph, p.config, p.data))
      .then((d) => live && setInfo(d))
      .catch(() => undefined);
    return () => {
      live = false;
    };
  }, [p.graph, p.data.settingsLoc, p.config, p.data.settings, p.data.rosterYear, p.year, n]);
  const only = (info && info.fileOnly) || [];
  const absent = (info && info.fileOnlyAbsent) || 0;
  const diff = (info && info.fileDiff) || [];
  if (!only.length && !diff.length && !msg) return null;
  const students = only.map((m) => m.id).filter((x, i, a) => a.indexOf(x) === i).length;
  const diffStudents = diff.map((m) => m.id).filter((x, i, a) => a.indexOf(x) === i).length;
  const run = async (): Promise<void> => {
    if (lock.current || p.disabled) return;
    setBusy(true);
    setMsg(undefined);
    try {
      const r = await importClubFile(p.graph, p.data.settingsLoc, p.year, studentClubRoster(p.graph, p.config, p.data), takeDiff);
      if (!r.added && !r.replaced && !r.skipped.length && !r.absent) {
        setMsg({ ok: true, muted: true, text: '가져올 동아리가 없습니다.' });
        setN((x) => x + 1);
        return;
      }
      setMsg({
        ok: !r.skipped.length,
        text: `동아리 ${r.added}줄을 학생 시트 동아리 칸으로 가져왔습니다.${r.replaced ? ` 칸과 파일이 다른 학생 ${r.replaced}명은 파일 값으로 바꿨습니다.` : ''}${
          r.skipped.length ? ` 학생 시트에 줄이 없거나 이름이 다른 학생(학번 ${idList(r.skipped)})은 가져오지 않았습니다. 학번과 이름을 확인해 주세요.` : ''
        }${r.dupIds.length ? ` 학생 시트에 이름이 다른 두 줄 이상으로 있는 학번: ${r.dupIds.slice(0, 5).join(', ')}.` : ''}${
          r.absent ? ` 학생 시트에 줄이 없는 학생 ${r.absent}명의 동아리는 가져올 수 없어 파일에만 남겨 두었습니다.` : ''
        } 같은 파일로는 다시 알리지 않습니다.`
      });
      audit('admin', '동아리 파일 가져오기', r.added);
      setN((x) => x + 1);
    } catch (e) {
      setMsg({ ok: false, text: `가져오지 못했습니다. ${friendlyError(e)}` });
    } finally {
      setBusy(false);
    }
  };
  return (
    <div className={styles.section}>
      {(only.length > 0 || diff.length > 0) && (
        <>
          <div className={styles.mcWarn} style={{ wordBreak: 'keep-all' }}>
            앱 설정 폴더의 {p.year}학년도 학생 동아리 편성 파일에 학생 시트 동아리 칸이 빈 학생 {students}명의 동아리가 있습니다
            {diffStudents ? `(칸과 파일이 다른 학생 ${diffStudents}명)` : ''}. 앱은 학생 시트 동아리 칸만 읽습니다. 한 번만 가져오며, 가져온 뒤 비운 칸은 다시 채우지 않습니다.
            {absent ? ` 학생 시트에 줄이 없는 학생 ${absent}명은 가져올 수 없습니다.` : ''}
          </div>
          {diffStudents > 0 && (
            <Checkbox
              label={`칸과 파일이 다른 학생 ${diffStudents}명도 파일 값으로 바꾸기(고르지 않으면 빈 칸만 채움)`}
              checked={takeDiff}
              disabled={busy || p.disabled}
              onChange={(_, v) => setTakeDiff(!!v)}
              styles={{ root: { marginTop: 6 } }}
            />
          )}
          <PrimaryButton text="동아리 칸으로 가져오기" disabled={busy || p.disabled || (!only.length && !takeDiff)} onClick={() => run().catch(() => undefined)} styles={{ root: { marginTop: 6 } }} />
        </>
      )}
      {busy && <Spinner size={SpinnerSize.small} label="가져오는 중…" labelPosition="right" styles={{ root: { justifyContent: 'flex-start', marginTop: 6 } }} />}
      {msg && msg.muted && (
        <div className={styles.muted} style={{ marginTop: 6 }}>
          {msg.text}
        </div>
      )}
      {msg && !msg.muted && (
        <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.warning} isMultiline onDismiss={() => setMsg(undefined)} styles={{ root: { marginTop: 6 } }}>
          {msg.text}
        </MessageBar>
      )}
    </div>
  );
}
