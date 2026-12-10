import * as React from 'react';
import { Checkbox, DefaultButton, Dialog, DialogFooter, DialogType, Dropdown, Link, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { DEFAULT_CONFIG, IAppConfig, IAppData, IAppSettings, IPerson, adminList, classChangeManagers, enrollManagers, saveSettingsAs } from '../services/config';
import { Graph, friendlyError } from '../services/graph';
import { shortName } from '../services/classify';
import { loadWorkbook, sheetToRows } from '../services/excelSplit';
import { parseHomerooms, parseStudents } from '../services/roster';
import { buildTimetable } from '../services/timetable';
import { parseSchedule } from '../services/schedule';
import { clearScheduleCache } from '../services/scheduleSource';
import { DUTY_KINDS, dutyManagers } from '../services/duty';
import { audit } from '../services/audit';
import { useSchoolAccounts } from './useSchoolAccounts';
import { isoDate } from '../services/dates';
import {
  CLUB_FILE,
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
  clubRows,
  detailRows,
  detectKind,
  diffRoster,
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
import { INyFileRef, INyHistory, INyPlan, INyResult, INySheetPlan, NySheetKind, applyPlan, downloadRef, fileRef, historyOf, rollback, withHistory } from '../services/newYearApply';

interface IProps {
  data: IAppData;
  graph: Graph;
  config: IAppConfig;
  onSettings: (s: IAppSettings) => void;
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
  { key: 'club', text: NY_LABEL.club },
  { key: 'schedule', text: '시간표(파일 전체)' },
  { key: 'none', text: '쓰지 않음' }
];

/** 명단 엑셀에서 지금 읽은 시트(머리글 비교·미리 보기용) */
interface ITarget {
  ref: INyFileRef;
  sheets: { [name: string]: string[][] };
  names: string[];
  scheduleRef?: INyFileRef;
  scheduleError?: string;
}

const sheetKey = (fi: number, sheet: string): string => `${fi}|${sheet}`;
const MAX_FILE = 30 * 1024 * 1024;

export function NewYearTab(props: IProps): React.ReactElement {
  const { data, graph, config } = props;
  const accounts = useSchoolAccounts();
  const [year, setYear] = React.useState<number>(nextSchoolYear());
  const [files, setFiles] = React.useState<IUpFile[]>([]);
  const [picks, setPicks] = React.useState<{ [k: string]: Pick }>({});
  const [target, setTarget] = React.useState<ITarget | undefined>();
  const [targetErr, setTargetErr] = React.useState<string | undefined>();
  const [busy, setBusy] = React.useState<string | undefined>();
  const [readErr, setReadErr] = React.useState<string[]>([]);
  const [resetSubjects, setResetSubjects] = React.useState(false);
  const [showAllHr, setShowAllHr] = React.useState(false);
  const [ask, setAsk] = React.useState<'apply' | 'rollback' | undefined>();
  const [typed, setTyped] = React.useState('');
  const [result, setResult] = React.useState<INyResult | undefined>();
  const [rbMsg, setRbMsg] = React.useState<{ ok: boolean; lines: string[] } | undefined>();
  const [dragOver, setDragOver] = React.useState(false);
  const inputRef = React.useRef<HTMLInputElement>(null);

  // 지금 명단 엑셀(바꿀 대상)을 읽는다
  const loadTarget = React.useCallback(async (): Promise<void> => {
    setTargetErr(undefined);
    try {
      const ref = await fileRef(graph, config, data, 'roster');
      const wb = await loadWorkbook('roster.xlsx', await downloadRef(graph, ref));
      const sheets: { [n: string]: string[][] } = {};
      wb.worksheets.forEach((w) => {
        sheets[w.name] = sheetToRows(w);
      });
      let scheduleRef: INyFileRef | undefined;
      let scheduleError: string | undefined;
      try {
        scheduleRef = await fileRef(graph, config, data, 'schedule');
      } catch (e) {
        scheduleError = friendlyError(e);
      }
      setTarget({ ref, sheets, names: wb.worksheets.map((w) => w.name), scheduleRef, scheduleError });
    } catch (e) {
      setTargetErr(`지금 명단 엑셀을 읽지 못했습니다. ${friendlyError(e)} (⚙️ 관리 › 파일·연결에서 명단 엑셀 연결을 확인해 주세요.)`);
    }
  }, [graph, config, data.rosterDriveId, data.settings.files]);
  React.useEffect(() => {
    loadTarget().catch(() => undefined);
  }, [loadTarget]);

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
        const sheets = wb.worksheets.map((w) => ({ file: f.name, sheet: w.name, rows: sheetToRows(w) }));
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
    // 종류 알아보기: 시트마다. 시간표 표가 있고 다른 자료로 보이는 시트가 없는 파일은 시간표.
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
      const kinds = f.sheets.map((s) => detectKind(s.rows));
      const isSchedule = f.scheduleOk && kinds.every((k) => !k);
      f.sheets.forEach((s, si) => {
        let pick: Pick = isSchedule ? (si === 0 ? 'schedule' : 'none') : kinds[si] || 'none';
        if (pick !== 'none' && used[pick]) pick = 'none';
        if (pick !== 'none') used[pick] = true;
        np[sheetKey(fi, s.sheet)] = pick;
      });
    });
    setPicks(np);
    setFiles(next);
  };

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
    files.forEach((f, fi) => {
      if (f.sheets.some((s) => picks[sheetKey(fi, s.sheet)] === 'schedule')) scheduleFile = f;
    });
    const hrS = sheetOf('homeroom');
    const stS = sheetOf('student');
    const coS = sheetOf('course');
    const enS = sheetOf('enroll');
    const clS = sheetOf('club');
    const hr = hrS ? readHomerooms(hrS.rows) : undefined;
    const st = stS ? readStudents(stS.rows) : undefined;
    const cl = clS ? readClubs(clS.rows) : undefined;
    if (hr) issues.push(...hr.issues, ...checkHomerooms(hr.list, st ? st.list : undefined));
    if (st) issues.push(...st.issues, ...checkStudents(st.list));
    if (cl) issues.push(...cl.issues, ...checkClubs(cl.list, st ? st.list : undefined));
    const ttStudents = st ? st.list : data.students;
    const co = checkCourses(coS && coS.rows, enS && enS.rows, ttStudents);
    issues.push(...co.issues);
    const sc = scheduleFile ? checkSchedule(scheduleFile.sheets.map((s) => ({ name: s.sheet, rows: s.rows }))) : { issues: [] as INyIssue[] };
    issues.push(...sc.issues);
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
    const diff = diffRoster(data.homerooms, data.students, hr && hr.list, st && st.list);
    return { issues, hr, st, cl, co, sc, coS, enS, scheduleFile, diff, ready, known };
  }, [files, picks, data.homerooms, data.students, accounts]);

  // ----- 명단 엑셀 시트에 쓸 계획 -----
  const enrollSheetName = (t: ITarget): string | undefined => {
    const prefix = config.enrollSheetPrefix || DEFAULT_CONFIG.enrollSheetPrefix!;
    return t.names.find((n) => n.indexOf(prefix) === 0 && n.indexOf('보관') < 0);
  };
  const plan = React.useMemo(() => {
    const issues: INyIssue[] = [];
    const sheets: (INySheetPlan & { before: number; blank: string[]; pii: string[] })[] = [];
    if (!target) return { issues, sheets };
    const want: { kind: NySheetKind; sheet?: string; records?: ReturnType<typeof studentRecords> }[] = [];
    if (model.hr && model.hr.list.length) want.push({ kind: 'homeroom', sheet: config.homeroomSheet, records: homeroomRecords(model.hr.list) });
    if (model.st && model.st.list.length) want.push({ kind: 'student', sheet: config.studentSheet, records: studentRecords(model.st.list) });
    if (model.coS && model.enS && !hasErrors(model.co.issues)) {
      want.push({ kind: 'course', sheet: config.courseSheet || DEFAULT_CONFIG.courseSheet!, records: sheetRecords(model.coS.rows, 'course') });
      want.push({ kind: 'enroll', sheet: enrollSheetName(target), records: sheetRecords(model.enS.rows, 'enroll') });
    }
    want.forEach((w) => {
      const label = { homeroom: NY_LABEL.homeroom, student: NY_LABEL.student, course: NY_LABEL.course, enroll: NY_LABEL.enroll }[w.kind];
      const rows = w.sheet ? target.sheets[w.sheet] : undefined;
      if (!w.sheet || !rows) {
        issues.push({ level: 'error', kind: w.kind, text: `지금 명단 엑셀에 ${label}을(를) 넣을 시트${w.sheet ? ` '${w.sheet}'` : ''}가 없습니다.` });
        return;
      }
      const h = targetHeader(rows, w.kind);
      if (h < 0) {
        issues.push({ level: 'error', kind: w.kind, text: `지금 명단 엑셀 '${w.sheet}' 시트에서 머리글 줄을 찾지 못했습니다.` });
        return;
      }
      const full = rows[h];
      const first = Math.max(0, full.findIndex((v) => v.trim() !== ''));
      const header = full.slice(first);
      while (header.length && !header[header.length - 1].trim()) header.pop();
      const r = rowsForSheet(header, w.records || []);
      const before = rows.slice(h + 1).filter((x) => x.some((v) => v.trim())).length;
      sheets.push({ kind: w.kind, sheet: w.sheet, header, rows: r.rows, before, blank: r.blank, pii: r.pii });
      if (r.blank.length)
        issues.push({ level: 'warn', kind: w.kind, text: `'${w.sheet}' 시트의 ${r.blank.map((b) => `'${b}'`).join(', ')} 열은 올린 파일에 같은 이름 열이 없어 비워집니다.` });
      if (r.pii.length) issues.push({ level: 'warn', kind: w.kind, text: `'${w.sheet}' 시트의 ${r.pii.join(', ')} 열은 개인정보라 명단 엑셀에는 넣지 않고 비웁니다.` });
    });
    if (model.scheduleFile && !target.scheduleRef) issues.push({ level: 'error', kind: 'schedule', text: `지금 시간표 엑셀을 찾지 못해 바꿀 수 없습니다. ${target.scheduleError || ''}` });
    return { issues, sheets };
  }, [target, model, config]);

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
      const stList = s ? parseStudents(s) : data.students;
      if (s) e.students = stList.length;
      const c = as('course');
      const n = as('enroll');
      if (c && n) e.courses = buildTimetable(c, n, stList).courses.length;
    } catch {
      /* 아래 검사에서 막힌다 */
    }
    return e;
  }, [plan, data.students]);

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
    DUTY_KINDS.forEach((k) => add(`${k.name} 담당`, dutyManagers(data.settings, k.key)));
    (data.settings.homonyms || []).forEach((h) => {
      if (h.email && !model.known[h.email.toLowerCase()]) out.push({ role: '같은 이름 선생님 연결', p: { name: h.name, email: h.email } });
    });
    return out;
  }, [model.ready, model.known, data.settings, config]);

  const allIssues = model.issues.concat(plan.issues);
  const errors = allIssues.filter((i) => i.level === 'error');
  const warns = allIssues.filter((i) => i.level === 'warn');
  const hasWork = plan.sheets.length > 0 || !!model.scheduleFile || !!(model.cl && model.cl.list.length) || !!details;
  const canApply = hasWork && !errors.length && !!target && !busy;
  const history = historyOf(data.settings);
  const last = history.find((h) => !h.rolledBackAt);

  const buildPlan = (): INyPlan => {
    const p: INyPlan = { year };
    if (plan.sheets.length && target) p.roster = { ref: target.ref, sheets: plan.sheets.map(({ kind, sheet, header, rows }) => ({ kind, sheet, header, rows })), expect };
    if (model.scheduleFile && target && target.scheduleRef) {
      p.schedule = { ref: target.scheduleRef, buf: model.scheduleFile.buf, expect: { teachers: model.sc.teachers || 0, classes: model.sc.classes || 0 } };
    }
    if (model.cl && model.cl.list.length) p.clubs = clubRows(model.cl.list);
    if (details) p.details = details;
    return p;
  };

  const run = async (): Promise<void> => {
    setAsk(undefined);
    setTyped('');
    setResult(undefined);
    setBusy('바꾸는 중…');
    const me = shortName(data.me.displayName);
    try {
      const r = await applyPlan(graph, config, data, buildPlan(), me, (t) => setBusy(t));
      if (r.ok && r.history) {
        audit('admin', `새 학년도 바꾸기(${year}학년도: ${r.history.parts.join('·')})`);
        let next = withHistory(data.settings, [r.history].concat(history));
        if (resetSubjects) {
          next = { ...next };
          delete next.subjectGroups;
        }
        try {
          const saved = await saveSettingsAs(graph, data, next, 'newYear', me);
          props.onSettings(saved);
        } catch (e) {
          r.warnings.push(`바꾼 기록을 설정 파일에 남기지 못했습니다(되돌리기 단추가 안 보일 수 있음). 보관본은 보관 폴더에 있습니다. ${friendlyError(e)}`);
        }
        clearScheduleCache();
      } else audit('admin', '새 학년도 바꾸기 실패', undefined, r.error);
      setResult(r);
      if (r.ok) setFiles([]);
      await loadTarget();
    } catch (e) {
      setResult({ ok: false, done: [], warnings: [], error: friendlyError(e) });
    } finally {
      setBusy(undefined);
    }
  };

  const runRollback = async (h: INyHistory): Promise<void> => {
    setAsk(undefined);
    setTyped('');
    setRbMsg(undefined);
    setBusy('되돌리는 중…');
    const me = shortName(data.me.displayName);
    try {
      const r = await rollback(graph, h, (t) => setBusy(t));
      const ok = !r.warnings.length;
      if (r.done.length) {
        const list = history.map((x) => (x === h ? { ...x, rolledBackAt: new Date().toISOString(), rolledBackBy: me } : x));
        try {
          props.onSettings(await saveSettingsAs(graph, data, withHistory(data.settings, list), 'newYear', me));
        } catch (e) {
          r.warnings.push(`되돌린 기록을 남기지 못했습니다. ${friendlyError(e)}`);
        }
        audit('admin', `새 학년도 바꾸기 되돌림(${h.year}학년도)`);
        clearScheduleCache();
      }
      setRbMsg({ ok, lines: r.done.concat(r.warnings) });
      await loadTarget();
    } catch (e) {
      setRbMsg({ ok: false, lines: [friendlyError(e)] });
    } finally {
      setBusy(undefined);
    }
  };

  const early = beforeYearStart(year);
  const changedHr = model.diff.homerooms.filter((h) => h.before !== h.after);
  const yearOk = typed.replace(/\D/g, '') === String(year);

  return (
    <div>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        새 학년도(또는 새 학기) 담임 명단·학생 명단·수업 자료·시간표·동아리 명단을 올리면, 앱이 쓰는 명단 엑셀과 시간표 엑셀을 한 번에 바꿉니다. 바꾸기 전에 지금 파일을 <b>보관</b> 폴더에 복사해 두고, 바꾼 뒤 다시 읽어 확인합니다. 필요한 것만 올려도 됩니다(예: 2학기에는 수업 자료·시간표만).
      </p>

      {last && (
        <div className={styles.admin} style={{ marginBottom: 12 }}>
          <b>마지막으로 바꾼 것</b>: {isoDate(new Date(last.at))} {last.by} · {last.year}학년도 · {last.parts.join(', ') || '없음'}
          <div className={styles.muted}>
            보관본:{' '}
            {last.backups.map((b, i) => (
              <span key={b.id}>
                {i > 0 && ', '}
                <Link href={b.webUrl} target="_blank">
                  {b.name}
                </Link>
              </span>
            ))}
          </div>
          {last.backups.length > 0 && (
            <DefaultButton text="바꾸기 전으로 되돌리기" iconProps={{ iconName: 'Undo' }} disabled={!!busy} onClick={() => setAsk('rollback')} styles={{ root: { marginTop: 8 } }} />
          )}
          {rbMsg && (
            <MessageBar messageBarType={rbMsg.ok ? MessageBarType.success : MessageBarType.warning} isMultiline styles={{ root: { marginTop: 8 } }}>
              {rbMsg.lines.map((l, i) => (
                <div key={i}>{l}</div>
              ))}
              {rbMsg.ok && <div>앱을 새로 고침하면 되돌린 명단이 보입니다.</div>}
            </MessageBar>
          )}
        </div>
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
        <div className={styles.muted}>또는 눌러서 고르기 · .xlsx 여러 개 · 담임 명단, 학생 명단(학번·이름·계정, 생년월일·전화번호), 이동반 편성, 나이스 학생편성현황, 시간표, 동아리 명단</div>
      </div>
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
      {busy && <Spinner size={SpinnerSize.medium} label={busy} styles={{ root: { margin: '12px 0' } }} />}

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
                  <th>파일</th>
                  <th>시트</th>
                  <th>줄 수</th>
                  <th>종류</th>
                </tr>
              </thead>
              <tbody>
                {files.map((f, fi) =>
                  f.sheets.map((s) => (
                    <tr key={sheetKey(fi, s.sheet)}>
                      <td>{f.name}</td>
                      <td>{s.sheet}</td>
                      <td>{s.rows.filter((r) => r.some((v) => v)).length}</td>
                      <td style={{ minWidth: 200 }}>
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
                  학생(계정 메일로 비교): 이어지는 학생 <b>{model.diff.kept}</b>명 · 새로 들어오는 학생 <b>{model.diff.added}</b>명 · 빠지는 학생(졸업·전출) <b>{model.diff.removed}</b>명
                  {model.diff.unknown > 0 && ` · 메일이 없어 비교 못 함 ${model.diff.unknown}명`}
                </p>
              )}
              {model.hr && (
                <>
                  <p style={{ marginBottom: 4 }}>
                    담임이 바뀌는 반 <b>{changedHr.length}</b>개{' '}
                    <Link onClick={() => setShowAllHr(!showAllHr)}>{showAllHr ? '바뀌는 반만 보기' : '모든 반 보기'}</Link>
                  </p>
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
                </>
              )}
              <ul>
                {plan.sheets.map((s) => (
                  <li key={s.kind}>
                    명단 엑셀 <b>&apos;{s.sheet}&apos;</b> 시트: 지금 {s.before}줄 → 새 <b>{s.rows.length}줄</b>로 통째로 바꿈(머리글·서식·다른 시트는 그대로)
                  </li>
                ))}
                {model.scheduleFile && (
                  <li>
                    <b>시간표 엑셀</b>을 &apos;{model.scheduleFile.name}&apos; 내용으로 바꿈(교사 {model.sc.teachers || 0}명, 학급 {model.sc.classes || 0}개)
                  </li>
                )}
                {model.cl && model.cl.list.length > 0 && (
                  <li>
                    <b>동아리 명단</b> {model.cl.list.length}줄 → 앱 설정 폴더 › {DETAIL_FOLDER} › {year}학년도 › {CLUB_FILE}
                  </li>
                )}
                {details && (
                  <li>
                    <b>생년월일·전화번호</b>: {details.length}개 반{' '}
                    {getDetailWriter() ? (
                      <>→ 반별 학생 상세 파일(그 반 담임·관리자만 열 수 있음). 명단 엑셀에는 넣지 않습니다.</>
                    ) : (
                      <span className={styles.badText}>→ 담임용 &apos;우리 반&apos; 기능이 아직 없어 이번에는 저장하지 않습니다(명단 엑셀에도 넣지 않음).</span>
                    )}
                  </li>
                )}
                {plan.sheets.length > 0 && (
                  <li>
                    바꾸기 전 지금 명단 엑셀은 같은 폴더의 <b>보관</b> 폴더에 &apos;…({year - 1}학년도 보관 날짜).xlsx&apos;로 복사해 둡니다.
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
                <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginBottom: 8 } }}>
                  아직 {year}학년도(3월 1일) 전입니다. 지금 바꾸면 남은 {year - 1}학년도 보고서도 새 반·새 담임으로 나뉩니다. 2월 말이나 3월 1일 이후에 바꾸는 것을 권합니다.
                </MessageBar>
              )}
              <PrimaryButton text={`${year}학년도로 바꾸기`} iconProps={{ iconName: 'Sync' }} disabled={!canApply} onClick={() => setAsk('apply')} />
              {errors.length > 0 && <span className={styles.badText} style={{ marginLeft: 8 }}>위 &apos;고쳐야 바꿀 수 있습니다&apos;를 먼저 고쳐 주세요.</span>}
            </>
          )}
        </>
      )}

      {result && (
        <MessageBar messageBarType={result.ok ? (result.warnings.length ? MessageBarType.warning : MessageBarType.success) : MessageBarType.error} isMultiline styles={{ root: { marginTop: 12 } }}>
          <b>{result.ok ? `${year}학년도로 바꿨습니다.` : result.error}</b>
          {result.ok === false && result.restored && <div>바꾸던 파일은 바꾸기 전 내용으로 되돌렸습니다.</div>}
          {result.done.map((t, i) => (
            <div key={`d${i}`}>✓ {t}</div>
          ))}
          {result.warnings.map((t, i) => (
            <div key={`w${i}`}>⚠ {t}</div>
          ))}
          {result.ok && (
            <div style={{ marginTop: 6 }}>
              선생님들은 앱을 새로 열면 새 명단을 씁니다. 이 화면도{' '}
              <Link onClick={() => window.location.reload()}>새로 고침</Link>해 주세요. 학적변동은 학적변동 › 입력의 &apos;기록하는 시트&apos;에서 {year}학년도 시트를 만들어 주세요.
            </div>
          )}
        </MessageBar>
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
            <div>모든 선생님 앱에 바로 적용됩니다.</div>
            <ul style={{ paddingLeft: 18 }}>
              {plan.sheets.map((s) => (
                <li key={s.kind}>
                  &apos;{s.sheet}&apos; 시트 {s.before}줄 → {s.rows.length}줄
                </li>
              ))}
              {model.scheduleFile && <li>시간표 엑셀 내용 교체</li>}
              {model.cl && model.cl.list.length > 0 && <li>동아리 명단 {model.cl.list.length}줄 저장</li>}
            </ul>
            <div>바꾸기 전 파일은 보관 폴더에 남고, 이 화면에서 되돌릴 수 있습니다.</div>
            <TextField label={`확인을 위해 ${year}을(를) 입력해 주세요`} value={typed} onChange={(_, v) => setTyped(v || '')} autoFocus />
          </div>
        )}
        {ask === 'rollback' && last && (
          <div style={{ lineHeight: 1.55, wordBreak: 'keep-all' }}>
            <div>
              {isoDate(new Date(last.at))}에 바꾼 {last.backups.map((b) => (b.kind === 'roster' ? '명단 엑셀' : '시간표 엑셀')).join('·')}을(를) 바꾸기 전 내용으로 되돌립니다.
            </div>
            <div className={styles.badText}>그 뒤에 이 파일에서 고친 내용(다른 시트 포함)도 함께 되돌아갑니다. 지금 내용은 &apos;되돌리기 전&apos; 보관본으로 남깁니다.</div>
            <TextField label="확인을 위해 '되돌리기'를 입력해 주세요" value={typed} onChange={(_, v) => setTyped(v || '')} autoFocus />
          </div>
        )}
        <DialogFooter>
          {ask === 'apply' && <PrimaryButton text="바꾸기" disabled={!yearOk} onClick={() => run().catch(() => undefined)} />}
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
