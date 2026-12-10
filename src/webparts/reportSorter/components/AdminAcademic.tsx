/**
 * 관리 › 학사력 일정 넣기(1.74.0): NEIS 학사일정 또는 엑셀 → 학사력 지금 일정과 견준 미리 보기 → 고른 것만 넣기 → 넣은 기록·되돌리기.
 * 학사력은 학부모에게 공개되므로 넣기·되돌리기 모두 확인 창을 거친다.
 */
import * as React from 'react';
import { Checkbox, DefaultButton, Dropdown, Link, MessageBar, MessageBarType, PrimaryButton, ProgressIndicator, Spinner, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IAppData, IAppSettings, saveSettingsAs } from '../services/config';
import { Graph, friendlyError } from '../services/graph';
import { shortName } from '../services/classify';
import { audit } from '../services/audit';
import { readJson, writeJson } from '../services/store';
import { hasNeis, neisRows } from '../services/neis';
import { loadExcelJS, loadWorkbook, sheetToRows } from '../services/excelSplit';
import { saveBlob, XLSX_TYPE } from '../services/download';
import { isTestEnv } from '../services/env';
import { useConfirm } from './Confirm';
import { useLeaveGuard } from './useLeaveGuard';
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
  excelToItems,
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

const STATE_TEXT: { [k: string]: string } = { new: '새 일정', exists: '이미 있음', similar: '비슷한 일정 있음' };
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

export function AdminAcademic(props: IProps): React.ReactElement {
  const { data, graph } = props;
  const test = isTestEnv();
  const cur = data.settings.academicSync;
  const [confirm, confirmEl] = useConfirm();
  const [done, setDone] = React.useState<{ ok: boolean; text: string; fails?: string[] } | undefined>();
  const [log, setLog] = React.useState<ISyncLog | undefined>();
  const [logErr, setLogErr] = React.useState<string | undefined>();
  const [undoMsg, setUndoMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const reloadLog = React.useCallback((): void => {
    setLogErr(undefined);
    readJson<ISyncLog>(graph, data.settingsLoc, SYNC_LOG_FILE)
      .then((l) => setLog(cleanLog(l)))
      .catch((e) => setLogErr(friendlyError(e)));
  }, [graph, data.settingsLoc]);
  React.useEffect(() => reloadLog(), [reloadLog]);

  // ---- 학사력 계정 정하기
  const [mail, setMail] = React.useState('');
  const [cals, setCals] = React.useState<ICalendarInfo[] | undefined>();
  const [calId, setCalId] = React.useState<string | undefined>();
  const [findBusy, setFindBusy] = React.useState(false);
  const [targetMsg, setTargetMsg] = React.useState<Msg>();

  const findCalendars = async (): Promise<void> => {
    const m = mail.trim().toLowerCase();
    if (!looksLikeMail(m)) return;
    setFindBusy(true);
    setTargetMsg(undefined);
    setCals(undefined);
    try {
      const list = await listCalendars(graph, m);
      if (!list.length) throw new Error('이 계정에서 볼 수 있는 일정이 없습니다. 학사력 계정이 일정을 공유했는지 확인해 주세요.');
      setCals(list);
      const def = list.find((c) => c.isDefaultCalendar) || list[0];
      setCalId(def.id);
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
        if (!c) return;
        next.academicSync = { mailbox: mail.trim().toLowerCase(), calendarId: c.isDefaultCalendar ? undefined : c.id, calendarName: c.name };
      }
      props.onSettings(await saveSettingsAs(graph, data, next, 'academicSync', shortName(data.me.displayName)));
      audit('admin', clear ? '학사력 계정 지움' : '학사력 계정 정함', 1, clear ? undefined : mail.trim());
      setTargetMsg({ ok: true, text: clear ? '학사력 계정 설정을 지웠습니다.' : '학사력 계정을 저장했습니다.' });
      setCals(undefined);
      setMail('');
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
    const existing = await loadExisting(graph, target, a, b);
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
      let best: ReturnType<typeof excelToItems> | undefined;
      wb.eachSheet((ws) => {
        if (best && best.items.length) return;
        const r = excelToItems(sheetToRows(ws), year);
        if (!best || r.items.length > best.items.length || (best.headerRow === undefined && r.headerRow !== undefined)) best = r;
      });
      if (!best) throw new Error('엑셀에 시트가 없습니다.');
      const res = best as ReturnType<typeof excelToItems>;
      setExcelErrors(res.errors);
      if (!res.items.length) throw new Error(res.errors.length && res.headerRow === undefined ? res.errors[0].msg : '엑셀에서 넣을 일정을 찾지 못했습니다. 아래 읽지 못한 줄을 확인해 주세요.');
      await makePlan(res.items, 'excel');
      if (res.dupes) setLoadMsg({ ok: true, text: `엑셀에 똑같은 줄 ${res.dupes}개가 있어 하나로 쳤습니다.` });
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
      ws.getRow(1).font = { bold: true };
      ws.columns = [{ width: 14 }, { width: 14 }, { width: 30 }, { width: 12 }];
      const help = wb.addWorksheet('작성 방법');
      [
        ['시작 날짜', '2027-03-02, 3/2, 3월 2일처럼 적습니다. 연도가 없으면 위에서 고른 학년도로 봅니다(1·2월은 다음 해).'],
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
  useLeaveGuard(!!run);

  const pickedRows = plan ? plan.rows.filter((r) => picked[r.key]) : [];

  const insert = async (): Promise<void> => {
    if (!plan || !pickedRows.length) return;
    const similar = pickedRows.filter((r) => r.state !== 'new').length;
    const holiday = pickedRows.filter((r) => r.kind === 'holiday').length;
    const lines = [
      `${plan.target.label}에 일정 ${pickedRows.length}개를 넣습니다.`,
      plan.target.test ? '• 테스트 주소라 실제 학사력이 아니라 내 일정에 넣습니다.' : '• 학사력은 학부모님께 공개되어 넣는 즉시 보입니다.',
      '• 하루 종일 일정으로, 이름과 날짜만 넣습니다(알림 없음).',
      similar ? `• 이미 있거나 비슷한 일정 ${similar}개도 골라져 있어 두 번 보일 수 있습니다.` : '',
      holiday ? `• 공휴일 ${holiday}개가 골라져 있습니다.` : '',
      "• 잘못 넣었으면 아래 '넣은 기록'에서 되돌릴 수 있습니다."
    ].filter((x) => x);
    if (!(await confirm(lines.join('\n'), `${pickedRows.length}개 넣기`))) return;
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
      events: []
    };
    let saveFail: string | undefined;
    const saveLog = async (events: ISyncBatch['events']): Promise<void> => {
      const log = cleanLog(await readJson<ISyncLog>(graph, data.settingsLoc, SYNC_LOG_FILE));
      await writeJson(graph, data.settingsLoc, SYNC_LOG_FILE, upsertBatch(log, { ...batch, events }));
    };
    try {
      // 미리 본 뒤 다른 선생님이 넣었을 수 있으니 넣기 직전에 한 번 더 견준다
      const fresh = planRows(pickedRows, await loadExisting(graph, plan.target, plan.from, plan.to));
      const nowExists = fresh.filter((r) => r.state === 'exists' && pickedRows.some((p) => p.key === r.key && p.state === 'new'));
      const items = pickedRows.filter((p) => !nowExists.some((x) => x.key === p.key));
      setRun({ done: 0, total: items.length, label: '넣는 중' });
      const res = await createEvents(graph, plan.target, items, batch.id, {
        onProgress: (d, t) => setRun({ done: d, total: t, label: '넣는 중' }),
        onChunk: (created) => saveLog(created),
        stop: () => stopRef.current
      });
      if (res.created.length) {
        try {
          await saveLog(res.created);
        } catch (e) {
          saveFail = friendlyError(e);
        }
      }
      audit('admin', '학사력 일정 넣기', res.created.length, plan.target.label);
      const text = [
        `${res.created.length}개를 넣었습니다.`,
        nowExists.length ? `그사이 학사력에 생긴 같은 일정 ${nowExists.length}개는 넣지 않았습니다.` : '',
        res.skipped ? `멈춰서 ${res.skipped}개는 넣지 않았습니다.` : '',
        res.failed.length ? `${res.failed.length}개는 넣지 못했습니다.` : '',
        saveFail ? `넣은 기록을 저장하지 못해 이번 것은 앱에서 되돌릴 수 없습니다(${saveFail}).` : ''
      ]
        .filter((x) => x)
        .join(' ');
      const failedKeys = res.failed.map((f) => `${f.item.start}|${f.item.end}`);
      setDone({
        ok: !res.failed.length && !saveFail,
        text,
        fails: res.failed.slice(0, 20).map((f) => `${rangeLabel(f.item.start, f.item.end)} ${f.item.name}: ${f.msg}`)
      });
      // 넣은 것은 미리 보기에서 '이미 있음'으로
      if (res.created.length) {
        const made = res.created.map((c) => `${c.start}|${c.end}|${c.name}`);
        setPlan((p) =>
          p
            ? {
                ...p,
                rows: p.rows.map((r) => (made.indexOf(`${r.start}|${r.end}|${r.name}`) >= 0 ? { ...r, state: 'exists', match: r.name } : r))
              }
            : p
        );
        setPicked((p) => {
          const n = { ...p };
          pickedRows.forEach((r) => {
            if (failedKeys.indexOf(`${r.start}|${r.end}`) < 0) n[r.key] = false;
          });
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
  const batches = ((log && log.batches) || []).filter((b) => !!b.test === test);

  const undo = async (b: ISyncBatch): Promise<void> => {
    if (!(await confirm(`${shortStampOf(b.at)}에 넣은 일정 ${b.events.length}개를 학사력에서 지웁니다.\n• 앱이 넣은 그대로인 일정만 지웁니다.\n• 그 뒤 선생님이 이름·날짜를 고친 일정은 남겨 둡니다.`, '되돌리기'))) return;
    setUndoMsg(undefined);
    setRun({ done: 0, total: b.events.length, label: '되돌리는 중' });
    try {
      const res = await undoBatch(graph, b, b.test ? OWN_CAL_SCOPES : SHARED_CAL_SCOPES, (d, t) => setRun({ done: d, total: t, label: '되돌리는 중' }));
      const keptIds = res.kept.map((k) => k.id);
      const failIds = res.failed.map((f) => f.ev.id);
      const remain = b.events.filter((e) => failIds.indexOf(e.id) >= 0);
      const fresh = cleanLog(await readJson<ISyncLog>(graph, data.settingsLoc, SYNC_LOG_FILE));
      await writeJson(
        graph,
        data.settingsLoc,
        SYNC_LOG_FILE,
        upsertBatch(fresh, { ...b, events: remain, undoneAt: remain.length ? undefined : new Date().toISOString(), kept: (b.kept || 0) + keptIds.length })
      );
      audit('admin', '학사력 일정 되돌리기', res.deleted, b.target);
      setUndoMsg({
        ok: !res.failed.length,
        text: [
          `${res.deleted}개를 지웠습니다.`,
          res.gone ? `${res.gone}개는 이미 지워져 있었습니다.` : '',
          res.kept.length ? `선생님이 고친 일정 ${res.kept.length}개(${res.kept.slice(0, 3).map((k) => k.name).join(', ')}${res.kept.length > 3 ? ' 등' : ''})는 남겨 두었습니다.` : '',
          res.failed.length ? `${res.failed.length}개는 지우지 못했습니다: ${res.failed[0].msg}` : ''
        ]
          .filter((x) => x)
          .join(' ')
      });
      reloadLog();
    } catch (e) {
      setUndoMsg({ ok: false, text: `되돌리지 못했습니다. ${syncError(e)}` });
    } finally {
      setRun(undefined);
    }
  };

  const yearOptions = [year - 1, year, year + 1].filter((y, i, a) => a.indexOf(y) === i).map((y) => ({ key: y, text: `${y}학년도` }));
  const count = (st: string): number => (plan ? plan.rows.filter((r) => r.state === st).length : 0);
  const busy = loadBusy || !!run || findBusy;

  return (
    <div>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        NEIS 학사일정이나 엑셀을 불러와 학교 학사력(Outlook 일정)에 한꺼번에 넣습니다. 학사력에 이미 있는 일정은 빼고 보여 주며, 넣은 일정은 &lsquo;넣은 기록&rsquo;에서 되돌릴 수 있습니다.
      </p>
      {test && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginBottom: 8 } }}>
          테스트 주소에서는 실제 학사력 대신 내 Outlook 일정의 &lsquo;{TEST_CAL_NAME}&rsquo;에 넣습니다(없으면 만듭니다). 학부모님께 보이지 않습니다.
        </MessageBar>
      )}

      <div className={styles.personCard}>
        <h4 style={{ marginTop: 0 }}>📆 학사력 계정</h4>
        <div>
          지금:{' '}
          {hasTarget(cur) ? (
            <b>
              {cur!.mailbox}
              {cur!.calendarName ? ` › ${cur!.calendarName}` : ''}
            </b>
          ) : (
            <span className={styles.badText}>정하지 않음</span>
          )}
        </div>
        <p className={styles.muted} style={{ margin: '6px 0' }}>
          학사력 계정의 메일 주소를 넣고 &lsquo;일정 찾기&rsquo;를 누르세요. 앱 권한 Calendars.ReadWrite.Shared와, 학사력 계정이 로그인한 선생님께 일정 &lsquo;편집&rsquo; 권한을 공유해 두었어야 합니다.
        </p>
        <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap', alignItems: 'flex-end' }}>
          <TextField
            placeholder="학사력 계정 메일 주소"
            value={mail}
            onChange={(_, v) => {
              setMail(v || '');
              setCals(undefined);
            }}
            onKeyDown={(e) => {
              if (e.key === 'Enter') findCalendars().catch(() => undefined);
            }}
            errorMessage={mail.trim() && !looksLikeMail(mail) ? '메일 주소 모양이 아닙니다.' : undefined}
            styles={{ root: { minWidth: 260, flex: '1 1 260px', maxWidth: 420 } }}
          />
          <DefaultButton text="일정 찾기" disabled={busy || !looksLikeMail(mail)} onClick={findCalendars} />
          {hasTarget(cur) && <DefaultButton text="설정 지우기" disabled={busy} onClick={() => saveTarget(true)} />}
        </div>
        {findBusy && <Spinner label="확인하는 중…" styles={{ root: { marginTop: 6, justifyContent: 'flex-start' } }} />}
        {cals && (
          <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap', alignItems: 'flex-end', marginTop: 8 }}>
            <Dropdown
              label="넣을 일정"
              selectedKey={calId}
              options={cals.map((c) => ({ key: c.id, text: `${c.name}${c.isDefaultCalendar ? ' (기본 일정)' : ''}${c.canEdit === false ? ' — 편집 권한 없음' : ''}`, disabled: c.canEdit === false }))}
              onChange={(_, o) => o && setCalId(String(o.key))}
              styles={{ root: { minWidth: 260 }, title: { whiteSpace: 'normal', height: 'auto', minHeight: 32 }, dropdownOptionText: { whiteSpace: 'normal', overflow: 'visible' } }}
            />
            <PrimaryButton text="이 일정으로 저장" disabled={busy || !calId || cals.every((c) => c.canEdit === false)} onClick={() => saveTarget()} />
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
        <h4 style={{ marginTop: 0 }}>📥 넣을 일정 불러오기</h4>
        <div style={{ display: 'flex', gap: 10, flexWrap: 'wrap', alignItems: 'flex-end', marginBottom: 8 }}>
          <Segment
            items={[
              { key: 'neis', text: '🏫 NEIS 학사일정' },
              { key: 'excel', text: '📄 엑셀 올리기' }
            ]}
            value={source}
            onChange={(k) => {
              setSource(k as 'neis' | 'excel');
              setLoadMsg(undefined);
              setExcelErrors([]);
            }}
          />
          <Dropdown label="학년도" selectedKey={year} options={yearOptions} onChange={(_, o) => o && setYear(Number(o.key))} styles={{ root: { width: 130 } }} disabled={busy} />
        </div>
        {!ready && <div className={styles.badText}>먼저 위에서 학사력 계정을 정해 주세요.</div>}
        {source === 'neis' ? (
          <>
            {!hasNeis(data.settings.neis) && (
              <div className={styles.badText} style={{ marginBottom: 6 }}>
                NEIS 인증키가 없습니다. ⚙️ 관리 › 파일·연결의 &lsquo;NEIS 학사일정·급식 연결&rsquo;에서 먼저 넣어 주세요.
              </div>
            )}
            <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap', alignItems: 'flex-end' }}>
              <TextField label="시작" type="date" value={from} onChange={(_, v) => setFrom(v || '')} styles={{ root: { width: 160 } }} />
              <TextField label="끝" type="date" value={to} onChange={(_, v) => setTo(v || '')} errorMessage={from && to ? rangeBad : undefined} styles={{ root: { width: 160 } }} />
              <DefaultButton text="1학기" disabled={busy} onClick={() => { setFrom(`${year}-03-01`); setTo(`${year}-08-31`); }} />
              <DefaultButton text="2학기" disabled={busy} onClick={() => { setFrom(`${year}-09-01`); setTo(schoolYearRange(year).to); }} />
              <DefaultButton text="학년도 전체" disabled={busy} onClick={() => { setFrom(schoolYearRange(year).from); setTo(schoolYearRange(year).to); }} />
              <PrimaryButton text="불러오기" disabled={busy || !ready || !!rangeBad || !hasNeis(data.settings.neis)} onClick={loadNeis} />
            </div>
          </>
        ) : (
          <>
            <p className={styles.muted} style={{ margin: '0 0 6px' }}>
              머리글: <b>시작 날짜 · 끝 날짜 · 일정 이름 · 대상</b>(끝 날짜·대상은 없어도 됨). 날짜에 연도가 없으면 고른 학년도로 봅니다(1·2월은 다음 해).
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
              <PrimaryButton text="📤 엑셀 올리기" disabled={busy || !ready} onClick={() => fileRef.current && fileRef.current.click()} />
            </div>
          </>
        )}
        {loadBusy && <Spinner label="불러와서 학사력과 견주는 중…" styles={{ root: { marginTop: 8, justifyContent: 'flex-start' } }} />}
        <Note msg={loadMsg} />
        {excelErrors.length > 0 && (
          <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginTop: 8 } }}>
            읽지 못한 줄 {excelErrors.length}개는 빼고 보여 줍니다.
            <ul style={{ margin: '4px 0 0', paddingLeft: 18 }}>
              {excelErrors.slice(0, 15).map((er, i) => (
                <li key={i}>{er.row ? `${er.row}번째 줄: ` : ''}{er.msg}</li>
              ))}
              {excelErrors.length > 15 && <li>그 밖에 {excelErrors.length - 15}개</li>}
            </ul>
          </MessageBar>
        )}
      </div>

      {plan && (
        <div className={styles.personCard} style={{ marginTop: 12 }}>
          <h4 style={{ marginTop: 0 }}>👀 미리 보기 — {plan.target.label}</h4>
          <div style={{ marginBottom: 6 }}>
            모두 {plan.rows.length}개 · 새 일정 <b>{count('new')}</b>개 · 이미 있음 {count('exists')}개 · 비슷한 일정 있음 {count('similar')}개
          </div>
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
                  <th style={{ width: 44 }}>넣기</th>
                  <th>날짜</th>
                  <th>일정 이름</th>
                  <th>학사력 확인</th>
                </tr>
              </thead>
              <tbody>
                {plan.rows.map((r) => (
                  <tr key={r.key}>
                    <td>
                      <Checkbox
                        checked={!!picked[r.key]}
                        disabled={busy}
                        ariaLabel={`${r.name} 넣기`}
                        onChange={(_, c) => setPicked((p) => ({ ...p, [r.key]: !!c }))}
                      />
                    </td>
                    <td style={{ whiteSpace: 'nowrap' }}>{rangeLabel(r.start, r.end)}</td>
                    <td>
                      {r.name}
                      {KIND_TEXT[r.kind] && <span className={styles.muted}> · {KIND_TEXT[r.kind]}</span>}
                      {r.row && <span className={styles.muted}> · {r.row}번째 줄</span>}
                    </td>
                    <td>
                      <span className={r.state === 'new' ? styles.okText : r.state === 'exists' ? styles.muted : styles.badText}>{STATE_TEXT[r.state]}</span>
                      {r.match && r.state === 'similar' && <span className={styles.muted}> ({r.match})</span>}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap', alignItems: 'center', marginTop: 10 }}>
            <PrimaryButton text={`학사력에 ${pickedRows.length}개 넣기`} disabled={busy || !pickedRows.length} onClick={insert} />
            {run && <DefaultButton text="멈추기" onClick={() => (stopRef.current = true)} />}
          </div>
        </div>
      )}

      {run && (
        <ProgressIndicator label={run.label} description={run.total ? `${run.done} / ${run.total}` : undefined} percentComplete={run.total ? run.done / run.total : undefined} styles={{ root: { marginTop: 10 } }} />
      )}
      {done && (
        <MessageBar messageBarType={done.ok ? MessageBarType.success : MessageBarType.warning} isMultiline styles={{ root: { marginTop: 8 } }}>
          {done.text}
          {done.fails && done.fails.length > 0 && (
            <ul style={{ margin: '4px 0 0', paddingLeft: 18 }}>
              {done.fails.map((f, i) => (
                <li key={i}>{f}</li>
              ))}
            </ul>
          )}
        </MessageBar>
      )}

      <div className={styles.personCard} style={{ marginTop: 12 }}>
        <h4 style={{ marginTop: 0 }}>🧾 넣은 기록</h4>
        {logErr && (
          <div className={styles.badText}>
            기록을 읽지 못했습니다. {logErr} <Link onClick={reloadLog}>다시 읽기</Link>
          </div>
        )}
        {!logErr && !log && <Spinner label="기록을 읽는 중…" styles={{ root: { justifyContent: 'flex-start' } }} />}
        {log && !batches.length && <div className={styles.muted}>아직 넣은 일정이 없습니다.</div>}
        {batches.length > 0 && (
          <div className={styles.tableWrap}>
            <table className={styles.table}>
              <thead>
                <tr>
                  <th>넣은 때</th>
                  <th>넣은 분</th>
                  <th>가져온 곳</th>
                  <th>일정</th>
                  <th />
                </tr>
              </thead>
              <tbody>
                {batches.map((b) => (
                  <tr key={b.id}>
                    <td style={{ whiteSpace: 'nowrap' }}>{shortStampOf(b.at)}</td>
                    <td>{b.by}</td>
                    <td>{b.source === 'neis' ? 'NEIS' : '엑셀'}</td>
                    <td>
                      {b.undoneAt ? (
                        <span className={styles.muted}>되돌림({shortStampOf(b.undoneAt)}){b.kept ? ` · 남긴 것 ${b.kept}개` : ''}</span>
                      ) : (
                        <>
                          {b.events.length}개
                          {b.events.length > 0 && <span className={styles.muted}> ({rangeLabel(b.events.map((e) => e.start).sort()[0], b.events.map((e) => e.end).sort().slice(-1)[0])})</span>}
                          {b.kept ? <span className={styles.muted}> · 남긴 것 {b.kept}개</span> : null}
                        </>
                      )}
                    </td>
                    <td>{!b.undoneAt && b.events.length > 0 && <DefaultButton text="되돌리기" disabled={busy} onClick={() => undo(b)} />}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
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

