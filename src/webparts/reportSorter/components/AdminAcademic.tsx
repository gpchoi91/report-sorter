/**
 * 관리 › 학사력 일정 넣기(1.75.0): NEIS 학사일정 또는 엑셀 → 학사력 지금 일정과 견준 미리 보기 → 고른 것만 넣기 → 넣은 기록·되돌리기.
 * 학사력은 학부모에게 공개되므로 넣기·되돌리기 모두 확인 창을 거친다.
 */
import * as React from 'react';
import { Checkbox, DefaultButton, Dropdown, Link, MessageBar, MessageBarType, PrimaryButton, ProgressIndicator, Spinner, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IAppData, IAppSettings, saveSettingsAs } from '../services/config';
import { Graph, friendlyError } from '../services/graph';
import { shortName } from '../services/classify';
import { audit } from '../services/audit';
import { backupBrokenFile, isBrokenJson, readJson, updateJson, writeJson } from '../services/store';
import { hasNeis, neisRows } from '../services/neis';
import { loadExcelJS, loadWorkbook, sheetToRows } from '../services/excelSplit';
import { saveBlob, XLSX_TYPE } from '../services/download';
import { isTestEnv } from '../services/env';
import { useConfirm } from './Confirm';
import { useLeaveGuard } from './useLeaveGuard';
import { fitEnd } from '../services/dates';
import { Segment } from './LookupView';
import {
  ICalTarget,
  ICalendarInfo,
  IPlanRow,
  ISyncBatch,
  ISyncItem,
  ISyncLog,
  SYNC_LOG_FILE,
  TEST_CAL_NAME,
  cleanLog,
  createEvents,
  defaultSchoolYear,
  excelTemplateRows,
  workbookToItems,
  hasTarget,
  listCalendars,
  loadExisting,
  looksLikeMail,
  neisToItems,
  newBatchId,
  planRows,
  resolveTarget,
  schoolYearRange,
  syncError,
  undoBatch,
  undoBlocked,
  clearDirectCache,
  removeBatch,
  checkConnection,
  ICheckResult,
  MOVE_WINDOW,
  addDays,
  upsertBatch,
  OWN_CAL_SCOPES,
  SHARED_CAL_SCOPES
} from '../services/academicSync';

interface IProps {
  data: IAppData;
  graph: Graph;
  onSettings: (s: IAppSettings) => void;
}

type Msg = { ok: boolean; text: string } | undefined;

const STATE_TEXT: { [k: string]: string } = { new: '✓ 새 일정', exists: '학사력에 있음', moved: '⚠ 날짜가 다름', similar: '⚠ 비슷한 일정 있음' };
const KIND_TEXT: { [k: string]: string } = { holiday: '공휴일', off: '휴업일·방학', event: '' };
const WEEK = ['일', '월', '화', '수', '목', '금', '토'];

function dayLabel(d: string): string {
  const x = new Date(`${d}T00:00:00`);
  return `${x.getMonth() + 1}.${x.getDate()}(${WEEK[x.getDay()]})`;
}

export function rangeLabel(a: string, b: string): string {
  if (a === b) return `${a.slice(0, 4)}. ${dayLabel(a)}`;
  return `${a.slice(0, 4)}. ${dayLabel(a)} ~ ${b.slice(0, 4) !== a.slice(0, 4) ? `${b.slice(0, 4)}. ` : ''}${dayLabel(b)}`;
}

function Note(p: { msg: Msg }): React.ReactElement | null {
  if (!p.msg) return null;
  return (
    <MessageBar messageBarType={p.msg.ok ? MessageBarType.success : MessageBarType.error} isMultiline styles={{ root: { marginTop: 8 } }}>
      {p.msg.text}
    </MessageBar>
  );
}

/** 10분 안에 시작했고 되돌리지 않은 넣기 묶음(다른 관리자·다른 창이 하는 중일 수 있음, N-9). test: 테스트 묶음끼리만 견준다 */
export function recentRun(log: ISyncLog, test: boolean | undefined, now: number): ISyncBatch | undefined {
  return log.batches.find((b) => !!b.test === !!test && !b.undoneAt && now - Date.parse(b.at) < 10 * 60000 && now - Date.parse(b.at) >= -60000);
}

export function AdminAcademic(props: IProps): React.ReactElement {
  const { data, graph } = props;
  const test = isTestEnv();
  const cur = data.settings.academicSync;
  const [confirm, confirmEl] = useConfirm();
  const [done, setDone] = React.useState<{ ok: boolean; text: string; fails?: string[] } | undefined>();
  const [log, setLog] = React.useState<ISyncLog | undefined>();
  const [logErr, setLogErr] = React.useState<string | undefined>();
  /** 기록 파일이 깨졌음(JSON이 아님): '기록 복구' 단추를 보인다(N-8) */
  const [logBroken, setLogBroken] = React.useState(false);
  const [logFixBusy, setLogFixBusy] = React.useState(false);
  const [undoMsg, setUndoMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const reloadLog = React.useCallback((): void => {
    setLogErr(undefined);
    readJson<ISyncLog>(graph, data.settingsLoc, SYNC_LOG_FILE)
      .then((l) => {
        setLog(cleanLog(l));
        setLogBroken(false);
      })
      .catch((e) => {
        const broken = isBrokenJson(e);
        setLogBroken(broken);
        setLogErr(broken ? '기록 파일이 손상되어 읽을 수 없습니다. 고치기 전까지 일정 넣기를 시작하지 않습니다.' : friendlyError(e));
      });
  }, [graph, data.settingsLoc]);
  /** 깨진 기록 파일을 '.bak'으로 따로 보관하고 빈 기록으로 새로 시작한다(N-8) */
  const fixLog = async (): Promise<void> => {
    if (
      !(await confirm(
        '손상된 넣은 기록 파일을 따로 보관하고(이름 끝 .bak) 빈 기록으로 새로 시작합니다.\n• 학사력에 이미 넣은 일정은 그대로입니다.\n• 다만 예전에 넣은 묶음은 이 화면의 되돌리기 목록에서 빠집니다. 되돌려야 하면 학사력에서 직접 지우거나, 보관한 파일을 관리자가 살펴보세요.',
        '기록 복구'
      ))
    )
      return;
    setLogFixBusy(true);
    try {
      const bak = await backupBrokenFile(graph, data.settingsLoc, SYNC_LOG_FILE);
      await writeJson(graph, data.settingsLoc, SYNC_LOG_FILE, { batches: [] });
      audit('admin', '학사력 넣은 기록 복구', undefined, bak);
      setUndoMsg({ ok: true, text: `손상된 기록을 ${bak ? `‘${bak}’로 ` : ''}보관하고 새 기록으로 시작했습니다.` });
      reloadLog();
    } catch (e) {
      setUndoMsg({ ok: false, text: `기록을 고치지 못했습니다(손상된 파일은 그대로 두었습니다). ${friendlyError(e)}` });
    } finally {
      setLogFixBusy(false);
    }
  };
  React.useEffect(() => reloadLog(), [reloadLog]);

  // ---- 학사력 계정 정하기
  const [mail, setMail] = React.useState('');
  const [cals, setCals] = React.useState<ICalendarInfo[] | undefined>();
  const [calId, setCalId] = React.useState<string | undefined>();
  const [findBusy, setFindBusy] = React.useState(false);
  const [targetMsg, setTargetMsg] = React.useState<Msg>();
  /** 일정 목록을 찾은 메일(찾는 사이 칸을 고쳐도 이 메일로 저장) */
  const [calsMail, setCalsMail] = React.useState('');
  const mailRef = React.useRef('');
  mailRef.current = mail.trim().toLowerCase();
  const [editTarget, setEditTarget] = React.useState(!hasTarget(cur));
  const [check, setCheck] = React.useState<ICheckResult | 'busy' | undefined>();
  const runCheck = async (): Promise<void> => {
    if (!cur || !hasTarget(cur)) return;
    setCheck('busy');
    try {
      setCheck(await checkConnection(graph, cur));
    } catch (e) {
      setCheck({ ok: false, lines: [{ ok: false, text: syncError(e) }] });
    }
  };

  const findCalendars = async (): Promise<void> => {
    const m = mail.trim().toLowerCase();
    if (!looksLikeMail(m)) return;
    setFindBusy(true);
    setTargetMsg(undefined);
    setCals(undefined);
    try {
      const list = await listCalendars(graph, m);
      // 찾는 사이 메일 칸을 고쳤으면 옛 결과는 버린다
      if (mailRef.current !== m) return;
      if (!list.length) throw new Error('이 계정에서 볼 수 있는 일정이 없습니다. 학사력 계정이 일정을 공유했는지 확인해 주세요.');
      setCals(list);
      setCalsMail(m);
      const editable = list.filter((c) => c.canEdit !== false);
      const def = editable.find((c) => c.isDefaultCalendar) || editable[0];
      setCalId(def ? def.id : undefined);
    } catch (e) {
      setTargetMsg({ ok: false, text: syncError(e) });
    } finally {
      setFindBusy(false);
    }
  };

  const saveTarget = async (clear?: boolean): Promise<void> => {
    if (clear && !(await confirm('학사력 계정 설정을 지웁니다.\n• 넣은 일정과 기록은 그대로 남습니다.', '지우기'))) return;
    setFindBusy(true);
    try {
      const next: IAppSettings = { ...data.settings };
      if (clear) delete next.academicSync;
      else {
        const c = (cals || []).find((x) => x.id === calId);
        if (!c || c.canEdit === false || !calsMail) return;
        next.academicSync = { mailbox: calsMail, calendarId: c.isDefaultCalendar ? undefined : c.id, calendarName: c.name };
      }
      props.onSettings(await saveSettingsAs(graph, data, next, 'academicSync', shortName(data.me.displayName)));
      audit('admin', clear ? '학사력 계정 지움' : '학사력 계정 정함', 1, clear ? undefined : calsMail);
      setTargetMsg({ ok: true, text: clear ? '학사력 계정 설정을 지웠습니다.' : '학사력 계정을 저장했습니다.' });
      setCals(undefined);
      setMail('');
      setEditTarget(!!clear);
    } catch (e) {
      setTargetMsg({ ok: false, text: `저장하지 못했습니다. ${friendlyError(e)}` });
    } finally {
      setFindBusy(false);
    }
  };

  // ---- 불러오기
  const [source, setSource] = React.useState<'neis' | 'excel'>('neis');
  const [year, setYear] = React.useState<number>(defaultSchoolYear());
  const yr = schoolYearRange(year);
  const [from, setFrom] = React.useState(yr.from);
  const [to, setTo] = React.useState(yr.to);
  React.useEffect(() => {
    const r = schoolYearRange(year);
    setFrom(r.from);
    setTo(r.to);
  }, [year]);
  const [loadBusy, setLoadBusy] = React.useState(false);
  const [loadMsg, setLoadMsg] = React.useState<Msg>();
  const [excelErrors, setExcelErrors] = React.useState<{ row: number; msg: string }[]>([]);
  const [plan, setPlan] = React.useState<{ rows: IPlanRow[]; target: ICalTarget; source: 'neis' | 'excel'; from: string; to: string } | undefined>();
  const [picked, setPicked] = React.useState<{ [k: string]: boolean }>({});
  const fileRef = React.useRef<HTMLInputElement>(null);

  const rangeBad = !from || !to || from > to ? '시작 날짜가 끝 날짜보다 늦습니다.' : Date.parse(to) - Date.parse(from) > 400 * 86400000 ? '한 번에 1년 넘게는 불러올 수 없습니다.' : undefined;
  const ready = test || hasTarget(cur);

  /** 학사력 지금 일정과 견주어 미리 보기를 만든다 */
  const makePlan = async (items: ISyncItem[], src: 'neis' | 'excel'): Promise<void> => {
    const target = await resolveTarget(graph, cur);
    const ds = items.map((i) => i.start).concat(items.map((i) => i.end)).sort();
    const a = ds[0];
    const b = ds[ds.length - 1];
    const existing = await loadExisting(graph, target, addDays(a, -MOVE_WINDOW), addDays(b, MOVE_WINDOW));
    const rows = planRows(items, existing);
    const p: { [k: string]: boolean } = {};
    rows.forEach((r) => (p[r.key] = r.pick));
    setPicked(p);
    setPlan({ rows, target, source: src, from: a, to: b });
  };

  const loadNeis = async (): Promise<void> => {
    if (rangeBad) return;
    setLoadBusy(true);
    setLoadMsg(undefined);
    setExcelErrors([]);
    setPlan(undefined);
    setDone(undefined);
    try {
      let rows: { [k: string]: string }[];
      try {
        rows = await neisRows(data.settings.neis || {}, 'SchoolSchedule', { AA_FROM_YMD: from.replace(/-/g, ''), AA_TO_YMD: to.replace(/-/g, '') });
      } catch (e) {
        throw new Error(`NEIS 학사일정을 불러오지 못했습니다. ${friendlyError(e)}`);
      }
      const items = neisToItems(rows);
      if (!items.length) throw new Error(`NEIS에 ${from} ~ ${to} 학사일정이 아직 없습니다. 학교에서 NEIS에 학사일정을 입력한 뒤 다시 불러오거나, 엑셀로 올려 주세요.`);
      await makePlan(items, 'neis');
    } catch (e) {
      setLoadMsg({ ok: false, text: /[가-힣]/.test((e as Error).message || '') && !(e as { status?: number }).status ? (e as Error).message : syncError(e) });
    } finally {
      setLoadBusy(false);
    }
  };

  const loadExcel = async (f: File): Promise<void> => {
    setLoadBusy(true);
    setLoadMsg(undefined);
    setExcelErrors([]);
    setPlan(undefined);
    setDone(undefined);
    try {
      if (!/\.(xlsx|xlsm)$/i.test(f.name)) throw new Error('엑셀(.xlsx) 파일만 올릴 수 있습니다. .xls나 한글 파일이면 엑셀에서 .xlsx로 저장해 주세요.');
      if (f.size > 10 * 1024 * 1024) throw new Error('파일이 너무 큽니다(10MB까지).');
      let wb;
      try {
        wb = await loadWorkbook(f.name, await f.arrayBuffer());
      } catch {
        throw new Error('엑셀 파일을 열지 못했습니다. 암호가 걸렸거나 손상된 파일인지 확인해 주세요.');
      }
      if (!wb.worksheets.length) throw new Error('엑셀에 시트가 없습니다.');
      const shown = wb.worksheets.filter((ws) => ws.state !== 'hidden' && ws.state !== 'veryHidden');
      const res = workbookToItems((shown.length ? shown : wb.worksheets).map((ws) => ({ name: ws.name, rows: sheetToRows(ws) })), year);
      setExcelErrors(res.errors);
      if (!res.items.length) throw new Error(res.errors.length && res.headerRow === undefined ? res.errors[0].msg : '엑셀에서 넣을 일정을 찾지 못했습니다. 아래 읽지 못한 줄을 확인해 주세요.');
      await makePlan(res.items, 'excel');
      const notes = [
        res.names ? `시트 ${res.names.length}장('${res.names.join("', '")}')의 일정을 함께 읽었습니다.` : '',
        res.dupes ? `엑셀에 똑같은 줄 ${res.dupes}개가 있어 하나로 쳤습니다.` : ''
      ].filter((t) => !!t);
      if (notes.length) setLoadMsg({ ok: true, text: notes.join(' ') });
    } catch (e) {
      setLoadMsg({ ok: false, text: /[가-힣]/.test((e as Error).message || '') && !(e as { status?: number }).status ? (e as Error).message : syncError(e) });
    } finally {
      setLoadBusy(false);
    }
  };

  const downloadTemplate = async (): Promise<void> => {
    try {
      const ExcelJS = await loadExcelJS();
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('학사일정');
      excelTemplateRows(year).forEach((r) => ws.addRow(r));
      // 날짜 칸은 글자 서식(3.10이 숫자 3.1로 바뀌지 않게)
      [1, 2].forEach((c) => (ws.getColumn(c).numFmt = '@'));
      ws.getRow(1).font = { bold: true };
      ws.columns = [{ width: 14 }, { width: 14 }, { width: 30 }, { width: 12 }];
      const help = wb.addWorksheet('작성 방법');
      [
        ['시작 날짜', '2027-03-02, 3/2, 3월 2일처럼 적습니다. 3.10처럼 점으로 적으면 엑셀이 숫자 3.1로 바꿀 수 있으니 2027-03-10이나 3/10을 권합니다. 연도가 없으면 위에서 고른 학년도로 봅니다(1·2월은 다음 해).'],
        ['끝 날짜', '여러 날 일정(시험·방학)만 적습니다. 하루 일정이면 비워 둡니다. 시작 날짜 칸에 3/2~3/4처럼 적어도 됩니다.'],
        ['일정 이름', '학사력에 보일 이름입니다. 학부모님께 공개되므로 내부 메모는 적지 마세요.'],
        ['대상', '비워도 됩니다. 적으면 이름 뒤에 (3학년)처럼 붙습니다.']
      ].forEach((r) => help.addRow(r));
      help.columns = [{ width: 12 }, { width: 90 }];
      const buf = await wb.xlsx.writeBuffer();
      saveBlob(new Blob([buf as ArrayBuffer], { type: XLSX_TYPE }), `학사력 일정 넣기 양식(${year}학년도).xlsx`);
    } catch (e) {
      setLoadMsg({ ok: false, text: `양식을 만들지 못했습니다. ${friendlyError(e)}` });
    }
  };

  // ---- 넣기
  const [run, setRun] = React.useState<{ done: number; total: number; label: string } | undefined>();
  const stopRef = React.useRef(false);
  useLeaveGuard(!!run || logFixBusy || findBusy);

  const pickedRows = plan ? plan.rows.filter((r) => picked[r.key]) : [];

  const insert = async (): Promise<void> => {
    if (!plan || !pickedRows.length) return;
    const similar = pickedRows.filter((r) => r.state !== 'new').length;
    const holiday = pickedRows.filter((r) => r.kind === 'holiday').length;
    const sample = pickedRows.slice(0, 3).map((r) => `'${r.name}'`).join(', ');
    const lines = [
      `${plan.target.label}에 일정 ${pickedRows.length}개를 넣습니다.`,
      `• 보일 이름: ${sample}${pickedRows.length > 3 ? ' 등' : ''}`,
      plan.target.test ? '• 테스트 주소라 실제 학사력이 아니라 내 일정에 넣습니다.' : '• 학사력은 학부모님께 공개되어 넣는 즉시 보입니다.',
      '• 하루 종일 일정으로, 이름과 날짜만 넣습니다(알림 없음).',
      similar ? `• 이미 있거나 비슷한 일정 ${similar}개도 골라져 있어 두 번 보일 수 있습니다.` : '',
      holiday ? `• 공휴일 ${holiday}개가 골라져 있습니다.` : '',
      "• 잘못 넣었으면 아래 '넣은 기록'에서 되돌릴 수 있습니다."
    ].filter((x) => x);
    if (!(await confirm(lines.join('\n'), `${pickedRows.length}개 넣기`))) return;
    // 방금(10분 안) 다른 관리자나 다른 창이 넣기를 시작한 기록이 있으면 한 번 더 묻는다(같은 일정이 두 번 들어가지 않게, N-9)
    const latestLog = await readJson<ISyncLog>(graph, data.settingsLoc, SYNC_LOG_FILE).then(cleanLog, () => undefined);
    const recent = latestLog && recentRun(latestLog, plan.target.test, Date.now());
    const myMailNow = (data.me.mail || data.me.userPrincipalName || '').toLowerCase();
    if (
      recent &&
      !(await confirm(
        `${recent.byMail && recent.byMail.toLowerCase() === myMailNow ? '내가 다른 창(또는 기기)에서' : recent.by ? `${recent.by} 선생님이` : '다른 분이'} ${shortStampOf(recent.at)}에 학사력 넣기를 시작한 기록이 있습니다(아직 하는 중일 수 있음). 지금 넣으면 같은 일정이 두 번 들어갈 수 있습니다. 그래도 넣을까요?`,
        '그래도 넣기'
      ))
    )
      return;
    stopRef.current = false;
    setDone(undefined);
    setRun({ done: 0, total: pickedRows.length, label: '학사력의 지금 일정을 다시 확인하는 중…' });
    const batch: ISyncBatch = {
      id: newBatchId(),
      at: new Date().toISOString(),
      by: shortName(data.me.displayName),
      source: plan.source,
      target: plan.target.label,
      base: plan.target.base,
      test: plan.target.test,
      byMail: (data.me.mail || data.me.userPrincipalName || '').toLowerCase(),
      events: []
    };
    let saveFail: string | undefined;
    // 판(eTag)을 보고 쓴다: 다른 관리자(또는 다른 창)가 같이 넣어도 서로의 묶음 기록을 지우지 않는다(N-9)
    const saveLog = async (events: ISyncBatch['events']): Promise<void> => {
      await updateJson<ISyncLog>(graph, data.settingsLoc, SYNC_LOG_FILE, (cur) => upsertBatch(cleanLog(cur), { ...batch, events }));
    };
    try {
      // 미리 본 뒤 다른 선생님이 넣었을 수 있으니 넣기 직전에 한 번 더 견준다
      const fresh = planRows(pickedRows, await loadExisting(graph, plan.target, addDays(plan.from, -MOVE_WINDOW), addDays(plan.to, MOVE_WINDOW)));
      const nowExists = fresh.filter((r) => r.state === 'exists' && pickedRows.some((p) => p.key === r.key && p.state === 'new'));
      const items = pickedRows.filter((p) => !nowExists.some((x) => x.key === p.key));
      if (!items.length) {
        setDone({ ok: true, text: '그사이 학사력에 같은 일정이 모두 생겨 넣을 것이 없습니다.' });
        return;
      }
      // 넣기 전에 묶음을 먼저 기록해 둔다(중간에 창이 닫혀도 앱 표시로 찾아 되돌릴 수 있게)
      try {
        await saveLog([]);
      } catch (e) {
        if (isBrokenJson(e)) {
          reloadLog();
          throw new Error('넣은 기록 파일이 손상되어 시작하지 않았습니다. 아래 ‘넣은 기록’의 ‘기록 복구’를 누른 뒤 다시 넣어 주세요.');
        }
        throw new Error(`넣은 기록 파일을 저장하지 못해 시작하지 않았습니다. ${friendlyError(e)}`);
      }
      setRun({ done: 0, total: items.length, label: '넣는 중' });
      const res = await createEvents(graph, plan.target, items, batch.id, {
        onProgress: (d, t) => setRun({ done: d, total: t, label: '넣는 중' }),
        onChunk: (created) => saveLog(created),
        stop: () => stopRef.current
      });
      for (let t = 0; t < 3; t++) {
        try {
          if (!res.created.length) {
            // 한 개도 넣지 못했으면 미리 적어 둔 묶음을 지운다
            await updateJson<ISyncLog>(graph, data.settingsLoc, SYNC_LOG_FILE, (cur) => removeBatch(cleanLog(cur), batch.id));
          } else await saveLog(res.created);
          saveFail = undefined;
          break;
        } catch (e) {
          saveFail = friendlyError(e);
          await new Promise((resolve) => setTimeout(resolve, 1500 * (t + 1)));
        }
      }
      // 이 기기의 '이번 주 학사일정'이 바로 새 일정을 읽게
      if (res.created.length) clearDirectCache();
      audit('admin', '학사력 일정 넣기', res.created.length, plan.target.label);
      const text = [
        `${res.created.length}개를 넣었습니다.${res.created.length ? " 잘못 넣었으면 아래 '넣은 기록'에서 되돌릴 수 있습니다." : ''}`,
        nowExists.length ? `그사이 학사력에 생긴 같은 일정 ${nowExists.length}개는 넣지 않았습니다.` : '',
        res.skipped ? `멈춰서 ${res.skipped}개는 넣지 않았습니다(골라 둔 채로 남겨 두었습니다).` : '',
        res.failed.length ? `${res.failed.length}개는 넣지 못했습니다.` : '',
        saveFail ? `넣은 일정 목록을 기록에 다 적지 못했습니다(${saveFail}). 되돌리기는 앱 표시로 찾아서 할 수 있습니다.` : '',
        res.created.length ? "학부모 공개 화면과 처음 화면의 '이번 주 학사일정'에는 반영까지 시간이 걸릴 수 있습니다." : ''
      ]
        .filter((x) => x)
        .join('\n');

      setDone({
        ok: !res.failed.length && !saveFail,
        text,
        fails: res.failed.slice(0, 20).map((f) => `${rangeLabel(f.item.start, f.item.end)} ${f.item.name}: ${f.msg}`)
      });
      // 넣은 것(과 그사이 생긴 것)만 미리 보기에서 '학사력에 있음'으로 바꾸고 고르기를 푼다. 실패·멈춤은 골라 둔 채로
      const made = res.created.map((c) => `${c.start}|${c.end}|${c.name}`);
      const doneKeys = pickedRows.filter((r) => made.indexOf(`${r.start}|${r.end}|${r.name}`) >= 0).map((r) => r.key).concat(nowExists.map((r) => r.key));
      if (doneKeys.length) {
        setPlan((p) => (p ? { ...p, rows: p.rows.map((r) => (doneKeys.indexOf(r.key) >= 0 ? { ...r, state: 'exists', match: r.name } : r)) } : p));
        setPicked((p) => {
          const n = { ...p };
          doneKeys.forEach((k) => (n[k] = false));
          return n;
        });
      }
      reloadLog();
    } catch (e) {
      setDone({ ok: false, text: `넣지 못했습니다. ${syncError(e)}` });
    } finally {
      setRun(undefined);
    }
  };

  // ---- 넣은 기록·되돌리기
  const myMail = (data.me.mail || data.me.userPrincipalName || '').toLowerCase();
  // 테스트 주소에서는 내가 넣은 테스트 기록만(남의 '내 일정'은 내게 보이지 않아 되돌릴 수 없음)
  const batches = ((log && log.batches) || []).filter((b) => !!b.test === test && (!test || !b.byMail || b.byMail.toLowerCase() === myMail));

  const undo = async (b: ISyncBatch): Promise<void> => {
    const blocked = undoBlocked(b, test, myMail);
    if (blocked) {
      setUndoMsg({ ok: false, text: blocked });
      return;
    }
    if (
      !(await confirm(
        `${shortStampOf(b.at)}에 넣은 일정 ${b.events.length}개를 ${b.target}에서 지웁니다.\n• 앱이 넣은 그대로인 일정만 지웁니다.\n• 그 뒤 선생님이 이름·날짜를 고친 일정은 남겨 둡니다.\n• 학부모님이 구독한 달력에는 지운 뒤에도 얼마 동안 남아 보일 수 있습니다.`,
        '되돌리기'
      ))
    )
      return;
    setUndoMsg(undefined);
    setRun({ done: 0, total: b.events.length, label: '되돌리는 중' });
    let res: Awaited<ReturnType<typeof undoBatch>>;
    try {
      res = await undoBatch(graph, b, b.test ? OWN_CAL_SCOPES : SHARED_CAL_SCOPES, (d, t) => setRun({ done: d, total: t, label: '되돌리는 중' }));
    } catch (e) {
      setUndoMsg({ ok: false, text: `되돌리지 못했습니다. 아무것도 지우지 않았습니다. ${syncError(e)}` });
      setRun(undefined);
      return;
    }
    // 지우지 못한 것(기록에 없던 것 포함)은 다시 되돌릴 수 있게 남긴다
    const remain = res.failed.map((f) => f.ev).filter((e, i, a) => !!e.id && a.findIndex((x) => x.id === e.id) === i);
    const keepOpen = remain.length > 0 || !!res.markSearchFailed;
    const text = [
      `${res.deleted}개를 지웠습니다.`,
      res.gone ? `${res.gone}개는 이미 지워져 있었습니다.` : '',
      res.kept.length ? `선생님이 고친 일정 ${res.kept.length}개(${res.kept.slice(0, 3).map((k) => k.name).join(', ')}${res.kept.length > 3 ? ' 등' : ''})는 남겨 두었습니다.` : '',
      res.failed.length ? `${res.failed.length}개는 지우지 못했습니다. 다시 되돌리기를 누르면 남은 것만 지웁니다. (${res.failed[0].msg})` : '',
      res.markSearchFailed ? '기록에 없는 일정을 앱 표시로 찾지 못해 기록에 있는 것만 지웠습니다. 잠시 뒤 다시 되돌리기를 누르면 한 번 더 찾습니다.' : ''
    ]
      .filter((x) => x)
      .join(' ');
    if (res.deleted) clearDirectCache();
    audit('admin', '학사력 일정 되돌리기', res.deleted, b.target);
    try {
      const undoneAt = keepOpen ? undefined : new Date().toISOString();
      await updateJson<ISyncLog>(graph, data.settingsLoc, SYNC_LOG_FILE, (cur) =>
        upsertBatch(cleanLog(cur), { ...b, events: remain, undoneAt, kept: (b.kept || 0) + res.kept.length })
      );
      setUndoMsg({ ok: !keepOpen, text });
    } catch (e) {
      setUndoMsg({ ok: false, text: `${text} 다만 기록을 고치지 못해 이 줄이 그대로 보입니다. 다시 되돌리기를 눌러도 이미 지운 것은 건너뜁니다. (${friendlyError(e)})` });
    } finally {
      setRun(undefined);
      reloadLog();
    }
  };

  const yearOptions = [year - 1, year, year + 1].filter((y, i, a) => a.indexOf(y) === i).map((y) => ({ key: y, text: `${y}학년도` }));
  const count = (st: string): number => (plan ? plan.rows.filter((r) => r.state === st).length : 0);
  const busy = loadBusy || !!run || findBusy;
  const selCal = cals && cals.find((c) => c.id === calId);
  /** 불러오기가 안 되는 까닭(버튼 아래 한 줄) */
  const loadWhy = !ready
    ? '먼저 ① 학사력 계정을 정해 주세요.'
    : source === 'neis' && !hasNeis(data.settings.neis)
    ? "NEIS 인증키가 없습니다. ⚙️ 관리 › 파일·연결의 'NEIS 학사일정·급식 연결'에서 먼저 넣어 주세요."
    : source === 'neis' && rangeBad
    ? rangeBad
    : undefined;

  return (
    <div>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        NEIS 학사일정이나 엑셀을 학교 학사력(Outlook 일정)에 한꺼번에 넣습니다. 잘못 넣으면 아래 &lsquo;넣은 기록&rsquo;에서 되돌릴 수 있습니다.
      </p>
      {test && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginBottom: 8 } }}>
          테스트 주소에서는 실제 학사력 대신 내 Outlook 일정의 &lsquo;{TEST_CAL_NAME}&rsquo;에 넣습니다(없으면 만듭니다). 학부모님께 보이지 않습니다.
        </MessageBar>
      )}

      <div className={styles.personCard}>
        <h4 style={{ marginTop: 0 }}>① 학사력 계정</h4>
        <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', alignItems: 'center' }}>
          <span>
            지금:{' '}
            {hasTarget(cur) ? (
              <b>
                {cur!.mailbox}
                {cur!.calendarName ? ` › ${cur!.calendarName}` : ''}
              </b>
            ) : (
              <span className={styles.checkText}>정하지 않음</span>
            )}
          </span>
          {hasTarget(cur) && !editTarget && <DefaultButton text="바꾸기" disabled={busy} onClick={() => setEditTarget(true)} />}
          {hasTarget(cur) && !editTarget && !test && <DefaultButton text="연결 점검" disabled={busy || check === 'busy'} onClick={runCheck} />}
        </div>
        {check === 'busy' && <Spinner label="점검하는 중…(아무것도 바꾸지 않습니다)" styles={{ root: { marginTop: 6, justifyContent: 'flex-start' } }} />}
        {check && check !== 'busy' && (
          <ul style={{ margin: '6px 0 0', paddingLeft: 18 }}>
            {check.lines.map((l, i) => (
              <li key={i} className={l.ok ? undefined : styles.badText}>
                {l.ok ? '✓ ' : '✗ '}
                {l.text}
              </li>
            ))}
          </ul>
        )}
        {editTarget && (
          <>
            <p className={styles.muted} style={{ margin: '6px 0' }}>
              학사력 계정의 메일 주소를 넣고 &lsquo;일정 찾기&rsquo;를 누르세요. 학사력 계정이 로그인한 선생님께 일정을 &lsquo;편집 가능&rsquo;으로 공유해 두어야 합니다.
            </p>
            <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap', alignItems: 'flex-end' }}>
              <TextField
                placeholder="학사력 계정 메일 주소"
                ariaLabel="학사력 계정 메일 주소"
                value={mail}
                disabled={findBusy}
                onChange={(_, v) => {
                  setMail(v || '');
                  setCals(undefined);
                }}
                onKeyDown={(e) => {
                  if (e.key === 'Enter') findCalendars().catch(() => undefined);
                }}
                errorMessage={mail.trim() && !looksLikeMail(mail) ? '메일 주소 모양이 아닙니다.' : undefined}
                styles={{ root: { minWidth: 240, flex: '1 1 240px', maxWidth: 420 } }}
              />
              <DefaultButton text="일정 찾기" disabled={busy || !looksLikeMail(mail)} onClick={findCalendars} />
              {hasTarget(cur) && <DefaultButton text="설정 지우기" disabled={busy} onClick={() => saveTarget(true)} />}
              {hasTarget(cur) && (
                <DefaultButton
                  text="취소"
                  disabled={busy}
                  onClick={() => {
                    setEditTarget(false);
                    setCals(undefined);
                    setMail('');
                  }}
                />
              )}
            </div>
          </>
        )}
        {findBusy && <Spinner label="확인하는 중…" styles={{ root: { marginTop: 6, justifyContent: 'flex-start' } }} />}
        {cals && (
          <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap', alignItems: 'flex-end', marginTop: 8 }}>
            <Dropdown
              label="넣을 일정"
              selectedKey={calId}
              options={cals.map((c) => ({ key: c.id, text: `${c.name}${c.isDefaultCalendar ? ' (기본 일정)' : ''}${c.canEdit === false ? ' — 편집 권한 없음' : ''}`, disabled: c.canEdit === false }))}
              onChange={(_, o) => o && setCalId(String(o.key))}
              styles={{ root: { minWidth: 240 }, title: ['rsWrap', { whiteSpace: 'normal', height: 'auto', minHeight: 32, lineHeight: 18, paddingTop: 6, paddingBottom: 6 }], dropdownOptionText: { whiteSpace: 'normal', overflow: 'visible' } }}
            />
            <PrimaryButton text="이 일정으로 저장" disabled={busy || !selCal || selCal.canEdit === false} onClick={() => saveTarget()} />
          </div>
        )}
        {cals && cals.every((c) => c.canEdit === false) && (
          <div className={styles.badText} style={{ marginTop: 6 }}>
            이 계정의 일정을 볼 수는 있지만 편집 권한이 없습니다. 학사력 계정에서 이 선생님께 &lsquo;편집 가능&rsquo;으로 공유해 주세요.
          </div>
        )}
        <Note msg={targetMsg} />
      </div>

      <div className={styles.personCard} style={{ marginTop: 12 }}>
        <h4 style={{ marginTop: 0 }}>② 넣을 일정 불러오기</h4>
        <div style={{ marginBottom: 8 }}>
          <Segment
            items={[
              { key: 'neis', text: '🏫 NEIS 학사일정' },
              { key: 'excel', text: '📄 엑셀 파일' }
            ]}
            value={source}
            onChange={(k) => {
              setSource(k as 'neis' | 'excel');
              setLoadMsg(undefined);
              setExcelErrors([]);
            }}
          />
        </div>
        <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap', alignItems: 'flex-end', marginBottom: 6 }}>
          <Dropdown label="학년도" selectedKey={year} options={yearOptions} onChange={(_, o) => o && setYear(Number(o.key))} styles={{ root: { width: 130 } }} disabled={busy} />
          {source === 'neis' && (
            <>
              <DefaultButton text="1학기" disabled={busy} onClick={() => { setFrom(`${year}-03-01`); setTo(`${year}-08-31`); }} />
              <DefaultButton text="2학기" disabled={busy} onClick={() => { setFrom(`${year}-09-01`); setTo(schoolYearRange(year).to); }} />
              <DefaultButton text="학년도 전체" disabled={busy} onClick={() => { setFrom(schoolYearRange(year).from); setTo(schoolYearRange(year).to); }} />
            </>
          )}
        </div>
        {source === 'neis' ? (
          <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap', alignItems: 'flex-end' }}>
            <TextField
              label="시작일"
              type="date"
              value={from}
              onChange={(_, v) => {
                // 시작일을 끝나는 날보다 뒤로 바꾸면 끝나는 날도 시작일로(10회차)
                const f = v || '';
                setFrom(f);
                setTo((t) => fitEnd(f, t));
              }}
              styles={{ root: { width: 160 } }}
            />
            <TextField
              label="끝나는 날"
              type="date"
              value={to}
              min={from || undefined}
              onChange={(_, v) => setTo(v || '')}
              onBlur={() => setTo((t) => fitEnd(from, t))}
              styles={{ root: { width: 160 } }}
            />
            <PrimaryButton text="불러오기" disabled={busy || !!loadWhy} onClick={loadNeis} />
          </div>
        ) : (
          <>
            <p className={styles.muted} style={{ margin: '0 0 6px' }}>
              엑셀 첫 줄에 칸 이름을 적어 주세요: <b>시작 날짜, 끝 날짜, 일정 이름, 대상</b>(끝 날짜·대상은 없어도 됩니다). 날짜에 연도가 없으면 고른 학년도로 봅니다(1·2월은 다음 해).
            </p>
            <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap', alignItems: 'center' }}>
              <input
                ref={fileRef}
                type="file"
                accept=".xlsx,.xlsm"
                style={{ display: 'none' }}
                onChange={(e) => {
                  const f = e.target.files && e.target.files[0];
                  e.target.value = '';
                  if (f) loadExcel(f).catch(() => undefined);
                }}
              />
              <DefaultButton text="⬇️ 빈 양식 받기" disabled={busy} onClick={downloadTemplate} />
              <PrimaryButton text="📤 파일 고르기" disabled={busy || !!loadWhy} onClick={() => fileRef.current && fileRef.current.click()} />
            </div>
          </>
        )}
        {loadWhy && !busy && <div className={styles.checkText} style={{ marginTop: 6, fontWeight: 400 }}>{loadWhy}</div>}
        {loadBusy && <Spinner label="불러와서 학사력과 견주는 중…" styles={{ root: { marginTop: 8, justifyContent: 'flex-start' } }} />}
        <Note msg={loadMsg} />
        {excelErrors.length > 0 && (
          <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginTop: 8 } }}>
            읽지 못한 줄 {excelErrors.length}개는 빼고 보여 줍니다.
            <ul style={{ margin: '4px 0 0', paddingLeft: 18 }}>
              {excelErrors.slice(0, 15).map((er, i) => (
                <li key={i}>
                  {er.row ? `${er.row}번째 줄: ` : ''}
                  {er.msg}
                </li>
              ))}
              {excelErrors.length > 15 && <li>그 밖에 {excelErrors.length - 15}개</li>}
            </ul>
          </MessageBar>
        )}
      </div>

      {plan && (
        <div className={styles.personCard} style={{ marginTop: 12 }}>
          <h4 style={{ marginTop: 0 }}>③ 미리 보고 넣기 — {plan.target.label}</h4>
          {!plan.target.test && <div className={styles.checkText} style={{ marginBottom: 6 }}>⚠ 넣으면 학부모님께도 바로 보입니다. 일정 이름을 한 번 더 확인해 주세요.</div>}
          <div style={{ marginBottom: 4 }}>
            모두 {plan.rows.length}개 · 새 일정 <b>{count('new')}</b>개 · 학사력에 있음 {count('exists')}개{count('moved') ? ` · 날짜가 다름 ${count('moved')}개` : ''}
            {count('similar') ? ` · 비슷한 일정 ${count('similar')}개` : ''}
          </div>
          <ul className={styles.muted} style={{ margin: '0 0 8px', paddingLeft: 18 }}>
            <li>새 일정: 학사력에 없어 넣을 수 있습니다. 처음부터 골라 두었습니다(공휴일은 빼 두었습니다).</li>
            <li>학사력에 있음: 같은 날짜에 같은 이름이 이미 있어 넣지 않습니다.</li>
            <li>날짜가 다름·비슷한 일정: 학사력에 같은 이름이나 비슷한 일정이 있습니다. 직접 보고 골라 주세요. 학사력의 옛 일정은 Outlook에서 고쳐 주세요.</li>
          </ul>
          <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap', marginBottom: 8 }}>
            <DefaultButton
              text="새 일정만 고르기"
              disabled={busy}
              onClick={() => {
                const p: { [k: string]: boolean } = {};
                plan.rows.forEach((r) => (p[r.key] = r.state === 'new' && r.kind !== 'holiday'));
                setPicked(p);
              }}
            />
            <DefaultButton text="모두 빼기" disabled={busy} onClick={() => setPicked({})} />
          </div>
          <div className={styles.tableWrap}>
            <table className={styles.table}>
              <thead>
                <tr>
                  <th style={{ width: 52 }}>넣을 것</th>
                  <th>일정</th>
                  <th>학사력 확인</th>
                </tr>
              </thead>
              <tbody>
                {plan.rows.map((r) => (
                  <tr key={r.key}>
                    <td>
                      <Checkbox checked={!!picked[r.key]} disabled={busy} ariaLabel={`${r.name} 넣기`} onChange={(_, c) => setPicked((p) => ({ ...p, [r.key]: !!c }))} />
                    </td>
                    <td>
                      <div style={{ fontWeight: 600 }}>{r.name}</div>
                      <div className={styles.muted}>
                        {rangeLabel(r.start, r.end)}
                        {KIND_TEXT[r.kind] ? ` · ${KIND_TEXT[r.kind]}` : ''}
                        {r.row ? ` · 엑셀 ${r.row}번째 줄` : ''}
                      </div>
                    </td>
                    <td>
                      <span className={r.state === 'new' ? styles.okText : r.state === 'exists' ? undefined : styles.checkText} style={{ margin: 0 }}>
                        {STATE_TEXT[r.state]}
                      </span>
                      {r.state === 'moved' && r.matchStart && <div className={styles.muted}>학사력: {rangeLabel(r.matchStart, r.matchEnd || r.matchStart)}</div>}
                      {r.state === 'similar' && r.match && <div className={styles.muted}>학사력: {r.match}</div>}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap', alignItems: 'center', marginTop: 10 }}>
            <PrimaryButton text={pickedRows.length ? `학사력에 ${pickedRows.length}개 넣기` : '넣을 일정을 골라 주세요'} disabled={busy || !pickedRows.length} onClick={insert} />
            {run && run.label === '넣는 중' && <DefaultButton text="멈추기" onClick={() => (stopRef.current = true)} />}
          </div>
          {run && run.label !== '되돌리는 중' && (
            <ProgressIndicator label={run.label} description={run.total ? `${run.done} / ${run.total}` : undefined} percentComplete={run.total ? run.done / run.total : undefined} styles={{ root: { marginTop: 10 } }} />
          )}
          {done && (
            <MessageBar messageBarType={done.ok ? MessageBarType.success : MessageBarType.warning} isMultiline styles={{ root: { marginTop: 8 } }}>
              <div style={{ whiteSpace: 'pre-line' }}>{done.text}</div>
              {done.fails && done.fails.length > 0 && (
                <ul style={{ margin: '4px 0 0', paddingLeft: 18 }}>
                  {done.fails.map((f, i) => (
                    <li key={i}>{f}</li>
                  ))}
                </ul>
              )}
            </MessageBar>
          )}
        </div>
      )}

      <div className={styles.personCard} style={{ marginTop: 12 }}>
        <h4 style={{ marginTop: 0 }}>🧾 넣은 기록</h4>
        {logErr && (
          <div className={styles.badText}>
            기록을 읽지 못했습니다. {logErr} <Link onClick={reloadLog}>다시 시도</Link>
            {logBroken && (
              <>
                {' · '}
                <Link disabled={logFixBusy || !!run} onClick={() => fixLog().catch(() => undefined)}>
                  기록 복구
                </Link>
              </>
            )}
          </div>
        )}
        {!logErr && !log && <Spinner label="기록을 읽는 중…" styles={{ root: { justifyContent: 'flex-start' } }} />}
        {log && !batches.length && <div className={styles.muted}>아직 넣은 일정이 없습니다.</div>}
        {batches.length > 0 && (
          <div className={styles.tableWrap}>
            <table className={styles.table}>
              <thead>
                <tr>
                  <th>넣은 날</th>
                  <th>넣은 일정</th>
                  <th />
                </tr>
              </thead>
              <tbody>
                {batches.map((b) => (
                  <tr key={b.id}>
                    <td>
                      <div>{shortStampOf(b.at)}</div>
                      <div className={styles.muted}>
                        {b.by} · {b.source === 'neis' ? 'NEIS' : '엑셀'}
                      </div>
                    </td>
                    <td>
                      {b.undoneAt ? (
                        <span className={styles.muted}>
                          되돌림({shortStampOf(b.undoneAt)}){b.kept ? ` · 남긴 것 ${b.kept}개` : ''}
                        </span>
                      ) : (
                        <>
                          <div>
                            {b.events.length}개{b.kept ? <span className={styles.muted}> · 남긴 것 {b.kept}개</span> : null}
                          </div>
                          {b.events.length > 0 && <div className={styles.muted}>{rangeLabel(b.events.map((e) => e.start).sort()[0], b.events.map((e) => e.end).sort().slice(-1)[0])}</div>}
                        </>
                      )}
                      <div className={styles.muted}>넣은 곳: {b.target}</div>
                    </td>
                    <td>{!b.undoneAt && <DefaultButton text="되돌리기" disabled={busy} onClick={() => undo(b)} />}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
        {run && run.label === '되돌리는 중' && (
          <ProgressIndicator label={run.label} description={`${run.done} / ${run.total}`} percentComplete={run.total ? run.done / run.total : undefined} styles={{ root: { marginTop: 10 } }} />
        )}
        <Note msg={undoMsg} />
      </div>
      {confirmEl}
    </div>
  );
}

function shortStampOf(iso: string): string {
  const d = new Date(iso);
  if (isNaN(d.getTime())) return iso;
  return `${d.getMonth() + 1}.${d.getDate()} ${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
}

