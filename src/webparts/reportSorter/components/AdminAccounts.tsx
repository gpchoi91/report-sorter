import * as React from 'react';
import { Checkbox, DefaultButton, Dialog, DialogFooter, DialogType, Link, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { PagedRows, pageFirst } from './Pager';
import { IAppData } from '../services/config';
import { Graph, friendlyError, silentScopes } from '../services/graph';
import { shortName } from '../services/classify';
import { loadWorkbook, sheetToRows } from '../services/excelSplit';
import { HELP_SHEET } from '../services/newYearTemplate';
import { saveBlob, XLSX_TYPE } from '../services/download';
import { readJson, updateJson, writeJson } from '../services/store';
import { audit } from '../services/audit';
import { isTestEnv } from '../services/env';
import { isoDate } from '../services/dates';
import { useLeaveGuard } from './useLeaveGuard';
import { clearTeacherCache } from '../services/teachers';
import {
  ACCT_FIELDS,
  ACCT_HISTORY_FILE,
  AcctField,
  AcctValues,
  FIELD_LABEL,
  IAcctApplyResult,
  IAcctChange,
  IAcctDeps,
  IAcctHistory,
  IAcctIssue,
  IAcctParsed,
  IAcctPlan,
  IAcctRollbackResult,
  IAcctRun,
  IAcctUser,
  acctTemplateName,
  applyAcctPlan,
  buildAcctPlan,
  buildAcctTemplate,
  canRollback,
  ensureWriteScope,
  hasAcctErrors,
  loadAcctUsers,
  othersRunning,
  parseAcctSheets,
  needsAccess,
  rollbackAcctRun,
  runsOf,
  samePlan,
  staffAccounts
} from '../services/accountSync';
import { IAccessChange, IAccessData, MailOk, SKU_READ_SCOPES, accessEmpty, loadAccess } from '../services/m365Ops';
import { IMailOp, allowListed } from '../services/exoRunner';
import { MailRunBox, runnerUsable, useRunnerConfig } from './MailRun';
import { AcctIntro, DropZone, More, StepTitle, TemplateBar, TemplateGroupPick } from './AccountShared';
import { ISaGroup } from '../services/studentAccounts';
import { loadAllGroups, loadGroupUserIds } from '../services/studentAccountsApply';

interface IProps {
  data: IAppData;
  graph: Graph;
  /** 관리자·간편 관리센터 담당자 메일(메일 그룹 자동 실행기) */
  allowed?: string[];
}

const MAX_FILE = 10 * 1024 * 1024;

/** 바뀌는 칸별 사람 수(부서 2명 · 내선 3명 · 그룹 4명) */
function fieldSummary(list: IAcctChange[]): string {
  const parts = ACCT_FIELDS.map((f) => [FIELD_LABEL[f], list.filter((c) => f in c.after).length] as [string, number]);
  parts.push(['그룹', list.filter((c) => !!c.access && (c.access.groupsAdd.length + c.access.groupsRemove.length > 0)).length]);
  parts.push(['라이선스', list.filter((c) => !!c.access && (c.access.licAdd.length + c.access.licRemove.length > 0)).length]);
  return parts
    .filter((x) => x[1] > 0)
    .map((x) => `${x[0]} ${x[1]}명`)
    .join(' · ');
}

/** 실행기가 바꿀 선생님 메일 그룹 회원 변경 */
function teacherMailOps(list: IAcctChange[]): IMailOp[] {
  const out: IMailOp[] = [];
  list.forEach((c) => {
    const a = c.access;
    if (!a || !c.mail) return;
    (a.mailAdd || []).forEach((g) => g.mail && out.push({ g: g.mail, gName: g.name, m: c.mail, name: c.displayName, op: 'add' }));
    (a.mailRemove || []).forEach((g) => g.mail && out.push({ g: g.mail, gName: g.name, m: c.mail, name: c.displayName, op: 'remove' }));
  });
  return out;
}

const licRemovers = (list: IAcctChange[]): number => list.filter((c) => !!c.access && c.access.licRemove.length > 0).length;

/** 빠지는 그룹·라이선스별 사람 수(많은 순) */
function removals(list: IAcctChange[]): { label: string; n: number }[] {
  const n: { [k: string]: number } = {};
  list.forEach((c) => {
    if (!c.access) return;
    c.access.groupsRemove.concat(c.access.mailRemove || []).forEach((g) => (n[`그룹 '${g.name}'에서 빠짐`] = (n[`그룹 '${g.name}'에서 빠짐`] || 0) + 1));
    c.access.licRemove.forEach((l) => (n[`라이선스 '${l.name}' 빠짐`] = (n[`라이선스 '${l.name}' 빠짐`] || 0) + 1));
  });
  return Object.keys(n)
    .map((label) => ({ label, n: n[label] }))
    .sort((a, b) => b.n - a.n);
}

const MARK: { [k: string]: string } = { ok: '', simulated: ' 🧪', fail: ' ❌' };
const UMARK: { [k: string]: string } = { ok: ' ↩️', simulated: ' ↩️🧪', fail: ' ❌되돌리기', none: '' };

/** 그룹·라이선스 넣기·빼기 줄(+ 넣기, − 빼기) */
function AccessLines(p: { access?: IAccessChange }): React.ReactElement | null {
  const a = p.access;
  if (!a || accessEmpty(a)) return null;
  const item = (x: { name: string; r?: string; u?: string }): string => `${x.name}${x.r ? MARK[x.r] || '' : ''}${x.u ? UMARK[x.u] || '' : ''}`;
  const row = (label: string, add: { name: string; r?: string; u?: string }[], remove: { name: string; r?: string; u?: string }[]): React.ReactElement | null =>
    add.length || remove.length ? (
      <div style={{ wordBreak: 'keep-all', overflowWrap: 'anywhere' }}>
        <span className={styles.muted}>{label}</span>
        {add.length > 0 && (
          <span>
            {' '}
            <b style={{ color: 'var(--rs-ok, #107c10)' }}>
              <span aria-hidden="true">+ </span>넣기
            </b>{' '}
            {add.map(item).join(' · ')}
          </span>
        )}
        {remove.length > 0 && (
          <span>
            {' '}
            <b style={{ color: 'var(--rs-warn)' }}>
              <span aria-hidden="true">− </span>빼기
            </b>{' '}
            {remove.map(item).join(' · ')}
          </span>
        )}
      </div>
    ) : null;
  return (
    <>
      {row('그룹', a.groupsAdd, a.groupsRemove)}
      {row('라이선스', a.licAdd, a.licRemove)}
    </>
  );
}

const shown = (v: string | undefined): string => (v ? v : '(비어 있음)');
const when = (iso: string): string => {
  const d = new Date(iso);
  return isNaN(d.getTime()) ? iso : `${isoDate(d)} ${d.toTimeString().slice(0, 5)}`;
};

/** 바뀌는 항목 줄들(부서: 교무부 → 연구부) */
function ChangeLines(p: { before: AcctValues; after: Partial<AcctValues> }): React.ReactElement {
  return (
    <>
      {ACCT_FIELDS.filter((f) => f in p.after).map((f) => (
        <div key={f} style={{ wordBreak: 'keep-all', overflowWrap: 'anywhere' }}>
          <span className={styles.muted}>{FIELD_LABEL[f]}</span> {f === 'manager' ? p.before[f] || '(없음)' : shown(p.before[f])} → <b>{f === 'manager' ? p.after[f] || '(지움)' : shown(p.after[f])}</b>
        </div>
      ))}
    </>
  );
}

function Issues({ list }: { list: IAcctIssue[] }): React.ReactElement | null {
  const errors = list.filter((x) => x.level === 'error');
  const warns = list.filter((x) => x.level === 'warn');
  // 줄이 정해진 경고는 표의 그 줄에 보이므로 상자에는 줄 없는 경고(숨긴 줄 등)만
  const rowless = warns.filter((x) => !x.row);
  return (
    <>
      {errors.length > 0 && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline styles={{ root: { marginTop: 8 }, text: { wordBreak: 'keep-all' } }}>
          <b>아래 {errors.length}줄은 바꾸지 않습니다. 엑셀을 고쳐 다시 올리면 함께 바꿀 수 있습니다.</b>
          <ul style={{ margin: '4px 0 0', paddingLeft: 18 }}>
            {errors.map((x, i) => (
              <li key={i}>{x.text}</li>
            ))}
          </ul>
        </MessageBar>
      )}
      {warns.length > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginTop: 8 }, text: { wordBreak: 'keep-all' } }}>
          <b>확인이 필요한 곳 {warns.length}개</b>(바꾸기에는 포함됩니다)
          {rowless.length > 0 && (
            <ul style={{ margin: '4px 0 0', paddingLeft: 18 }}>
              {rowless.map((x, i) => (
                <li key={i}>{x.text}</li>
              ))}
            </ul>
          )}
          {rowless.length < warns.length && <div>아래 표의 ⚠ 표시를 확인해 주세요.</div>}
        </MessageBar>
      )}
    </>
  );
}

/**
 * ⚙️ 관리 › 새 학년도·학생 자료 › 선생님 계정 정보(1.76.0)
 * 엑셀로 선생님들의 Microsoft 365 부서·직책·내선·사무실을 한꺼번에 바꾼다(미리 보기 → 확인 → 반영, 되돌리기).
 */
export function AdminAccounts(props: IProps): React.ReactElement {
  const { data, graph } = props;
  const test = isTestEnv();
  const me = React.useMemo(
    () => ({ id: data.me.id, name: shortName(data.me.displayName), mail: (data.me.mail || data.me.userPrincipalName || '').toLowerCase() }),
    [data.me]
  );
  const [users, setUsers] = React.useState<IAcctUser[] | undefined>();
  const [usersErr, setUsersErr] = React.useState<string | undefined>();
  const [runs, setRuns] = React.useState<IAcctRun[] | undefined>();
  const [runsErr, setRunsErr] = React.useState<string | undefined>();
  const [file, setFile] = React.useState<{ name: string; parsed: IAcctParsed } | undefined>();
  const [readErr, setReadErr] = React.useState<string | undefined>();
  const [plan, setPlan] = React.useState<IAcctPlan | undefined>();
  const [off, setOff] = React.useState<{ [userId: string]: boolean }>({});
  const [busy, setBusy] = React.useState<string | undefined>();
  const [progress, setProgress] = React.useState<{ done: number; total: number } | undefined>();
  const [ask, setAsk] = React.useState<{ kind: 'apply' } | { kind: 'rollback'; run: IAcctRun } | undefined>();
  const [typed, setTyped] = React.useState('');
  const [note, setNote] = React.useState<{ ok: boolean; text: string } | undefined>();
  const [applied, setApplied] = React.useState<IAcctApplyResult | undefined>();
  const [undone, setUndone] = React.useState<IAcctRollbackResult | undefined>();
  const [open, setOpen] = React.useState<string | undefined>();
  const [blankClears, setBlankClears] = React.useState(false);
  const [showMissing, setShowMissing] = React.useState(false);
  const [reading, setReading] = React.useState(false);
  const [tplBusy, setTplBusy] = React.useState<'blank' | 'filled' | undefined>();
  /** 양식 받기: 지금 값을 채울 그룹(비면 전체) */
  const [tplGroup, setTplGroup] = React.useState('');
  const [tplGroups, setTplGroups] = React.useState<{ list?: ISaGroup[]; busy?: boolean; err?: string }>({});
  const openTplGroups = (): void => {
    if (tplGroups.list || tplGroups.busy) return;
    setTplGroups({ busy: true });
    loadAllGroups(<T,>(m: string, p: string, b?: unknown): Promise<T> => graph.call<T>(m, p, b))
      .then((l) => setTplGroups({ list: l }))
      .catch((e) => setTplGroups({ err: `그룹 목록을 읽지 못했습니다(${friendlyError(e)})` }));
  };
  const [tplMsg, setTplMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const [access, setAccess] = React.useState<IAccessData | undefined>();
  const [accessBusy, setAccessBusy] = React.useState(false);
  const [licOk, setLicOk] = React.useState(false);
  const resultRef = React.useRef<HTMLDivElement>(null);
  const lock = React.useRef(false);
  const working = !!busy && !reading;
  useLeaveGuard(working);

  const call = React.useCallback<IAcctDeps['call']>((m, p, b, h, s) => graph.call(m, p, b, h, s), [graph]);
  // 메일 그룹 자동 실행기에서 허용한 메일 그룹은 그룹 칸에서 바꿀 수 있다(실행 뒤 따로 바꿈)
  const runner = useRunnerConfig(graph, data);
  const mailOk = React.useMemo<MailOk | undefined>(
    // 선생님 화면은 관리자가 허용 그룹으로 고른 메일 그룹만(반 그룹 모양 110@ 등 학생 반 그룹은 담임이 들어 있어도 건드리지 않음)
    () => (runnerUsable(graph, runner.cfg) ? (g) => !!g.mail && allowListed(runner.cfg, g.mail) : undefined),
    [graph, runner.cfg]
  );
  /** 바꾸기 뒤 메일 그룹 자동 실행기로 바꿀 건 */
  const [mailOps, setMailOps] = React.useState<{ key: string; ops: IMailOp[] } | undefined>();
  const [mailDone, setMailDone] = React.useState(false);
  // 메일 그룹을 아직 바꾸지 않았는데 화면을 떠나면 상자가 사라진다
  useLeaveGuard(!!mailOps && !mailDone && 'dirty', 'mailOps', '메일 그룹을 아직 바꾸지 않았습니다. 나가면 바꿀 목록이 사라집니다. 그래도 나갈까요?');
  const loc = data.settingsLoc;

  const loadUsers = React.useCallback(async (): Promise<IAcctUser[]> => {
    setUsersErr(undefined);
    try {
      const u = await loadAcctUsers(call);
      setUsers(u);
      return u;
    } catch (e) {
      const msg = `Microsoft 365 계정 목록을 읽지 못했습니다. ${friendlyError(e)}`;
      setUsersErr(msg);
      throw new Error(msg);
    }
  }, [call]);

  const loadRuns = React.useCallback(async (): Promise<IAcctRun[]> => {
    setRunsErr(undefined);
    try {
      const h = await readJson<IAcctHistory>(graph, loc, ACCT_HISTORY_FILE);
      const r = runsOf(h);
      setRuns(r);
      return r;
    } catch (e) {
      setRunsErr(`바꾼 기록을 읽지 못했습니다. ${friendlyError(e)}`);
      throw e;
    }
  }, [graph, loc]);

  React.useEffect(() => {
    loadUsers().catch(() => undefined);
    loadRuns().catch(() => undefined);
  }, [loadUsers, loadRuns]);

  /** 엑셀에 적힌 선생님 계정 id(그룹을 읽을 사람) */
  const rowIds = React.useCallback((parsed: IAcctParsed, list: IAcctUser[]): string[] => {
    const by: { [m: string]: string } = {};
    list.forEach((u) => {
      [u.mail, u.userPrincipalName].forEach((m) => {
        if (m) by[m.toLowerCase()] = u.id;
      });
    });
    return parsed.rows.filter((r) => !!r.groups).map((r) => by[r.mail]).filter((x) => !!x);
  }, []);

  const accessReq = React.useRef(0);
  /** 그룹·라이선스 읽기. ask면 라이선스 권한 동의 창을 띄울 수 있다(단추를 눌렀을 때만). 늦게 온 옛 응답은 버린다 */
  const readAccess = React.useCallback(
    async (ids: string[], ask?: boolean): Promise<IAccessData> => {
      const n = ++accessReq.current;
      setAccessBusy(true);
      try {
        const a = await loadAccess(call, ids, ask && graph.canAskScopes ? SKU_READ_SCOPES : silentScopes(SKU_READ_SCOPES));
        if (n === accessReq.current) setAccess(a);
        return a;
      } finally {
        if (n === accessReq.current) setAccessBusy(false);
      }
    },
    [call, graph]
  );

  // 그룹·라이선스 칸이 있는 엑셀이면 그룹·라이선스를 읽는다
  React.useEffect(() => {
    if (file && users && needsAccess(file.parsed)) readAccess(rowIds(file.parsed, users)).catch(() => undefined);
  }, [file, users, readAccess, rowIds]);

  // 계정 목록이 늦게 오면(또는 다시 읽으면) 미리 보기를 다시 만든다
  React.useEffect(() => {
    if (!file || !users) return;
    if (needsAccess(file.parsed) && !access) return;
    setPlan(buildAcctPlan(file.parsed, users, { blankClears, access, meId: me.id, skipIds: off, mailOk }));
  }, [file, users, blankClears, access, me.id, off, mailOk]);

  const deps = (): IAcctDeps => ({
    call,
    loadHistory: () => readJson<IAcctHistory>(graph, loc, ACCT_HISTORY_FILE),
    saveHistory: (h) => writeJson(graph, loc, ACCT_HISTORY_FILE, h),
    updateHistory: (fn) => updateJson<IAcctHistory>(graph, loc, ACCT_HISTORY_FILE, fn),
    me,
    test,
    onProgress: (done, total) => setProgress({ done, total })
  });

  const readFile = async (f: File): Promise<void> => {
    setReadErr(undefined);
    setNote(undefined);
    setApplied(undefined);
    setUndone(undefined);
    if (!/\.xls[xm]$/i.test(f.name)) {
      setReadErr(`'${f.name}'은(는) 엑셀(.xlsx) 파일이 아닙니다. .xls 파일이면 엑셀에서 '다른 이름으로 저장 › Excel 통합 문서(.xlsx)'로 바꿔 올려 주세요.`);
      return;
    }
    if (f.size > MAX_FILE) {
      setReadErr(`'${f.name}'이(가) 너무 큽니다(10MB까지).`);
      return;
    }
    setBusy('엑셀을 읽는 중…');
    setReading(true);
    try {
      const wb = await loadWorkbook(f.name, await f.arrayBuffer());
      const sheets = wb.worksheets
        .filter((w) => w.name.trim() !== HELP_SHEET && w.state !== 'hidden' && w.state !== 'veryHidden')
        .map((w) => {
          const rows = sheetToRows(w);
          const hidden: number[] = [];
          rows.forEach((_, i) => {
            if (w.getRow(i + 1).hidden) hidden.push(i);
          });
          return { name: w.name, rows, hidden };
        });
      setOff({});
      setBlankClears(false);
      setShowMissing(false);
      setLicOk(false);
      accessReq.current++;
      setAccessBusy(false);
      setAccess(undefined);
      setPlan(undefined);
      setFile({ name: f.name, parsed: parseAcctSheets(sheets) });
    } catch (e) {
      setFile(undefined);
      setPlan(undefined);
      setReadErr(`'${f.name}'을(를) 읽지 못했습니다. 암호가 걸려 있거나 손상된 파일일 수 있습니다. 엑셀에서 열어 다시 저장한 뒤 올려 주세요. (${friendlyError(e)})`);
    } finally {
      setBusy(undefined);
      setReading(false);
    }
  };

  const picked = plan ? plan.changes.filter((c) => !off[c.userId]) : [];
  const runningOther = runs ? othersRunning(runs, me.mail) : undefined;
  const needCount = String(picked.length);
  const countOk = typed.replace(/\D/g, '') === needCount;

  const closeAsk = (): void => {
    setAsk(undefined);
    setTyped('');
    setLicOk(false);
  };

  const runApply = async (): Promise<void> => {
    if (lock.current || !file || !plan) return;
    lock.current = true;
    closeAsk();
    setNote(undefined);
    setApplied(undefined);
    setUndone(undefined);
    setMailOps(undefined);
    try {
      const withAccess = picked.some((c) => !accessEmpty(c.access));
      setBusy('Microsoft 365 사용자 정보 변경 권한을 확인하는 중… (처음이면 동의 창이 뜹니다)');
      await ensureWriteScope(call, withAccess);
      setBusy('지금 값을 다시 읽어 미리 보기와 맞는지 확인하는 중…');
      const freshUsers = await loadUsers();
      const freshAccess = needsAccess(file.parsed) ? await readAccess(rowIds(file.parsed, freshUsers)) : undefined;
      const fresh = buildAcctPlan(file.parsed, freshUsers, { blankClears, access: freshAccess, meId: me.id, skipIds: off, mailOk });
      const freshPicked = fresh.changes.filter((c) => !off[c.userId]);
      setPlan(fresh);
      if (!samePlan(picked, freshPicked)) {
        setNote({ ok: false, text: '미리 본 뒤 Microsoft 365 값이 바뀌어 미리 보기를 새로 만들었습니다. 아무것도 바꾸지 않았습니다. 새 미리 보기를 확인하고 다시 눌러 주세요.' });
        return;
      }
      setBusy('계정 정보를 바꾸는 중… 끝날 때까지 이 화면을 닫지 마세요.');
      const r = await applyAcctPlan(deps(), freshPicked);
      setApplied(r);
      // 계정 바꾸기가 실패했거나(권한 오류로 멈춰) 하지 않은 분은 메일 그룹도 바꾸지 않는다
      const done: { [id: string]: boolean } = {};
      r.run.items.forEach((it) => {
        if (it.result && it.result !== 'fail') done[it.userId] = true;
      });
      const mops = teacherMailOps(freshPicked.filter((c) => done[c.userId]));
      setMailDone(false);
      setMailOps(mops.length ? { key: r.run.at, ops: mops } : undefined);
      clearTeacherCache();
      audit('admin', `계정 정보 바꾸기${test ? '(테스트)' : ''}`, r.ok + r.simulated + r.unverified + r.partial, r.failed || r.partial ? `실패 ${r.failed}, 일부 ${r.partial}` : undefined);
      await Promise.all([loadRuns().catch(() => undefined), loadUsers().catch(() => undefined)]);
      setOpen(r.run.at);
    } catch (e) {
      setNote({ ok: false, text: friendlyError(e) });
      loadRuns().catch(() => undefined);
    } finally {
      setBusy(undefined);
      setProgress(undefined);
      // eslint-disable-next-line require-atomic-updates
      lock.current = false;
      setTimeout(() => resultRef.current?.scrollIntoView({ block: 'nearest', behavior: 'smooth' }), 50);
    }
  };

  const runRollback = async (run: IAcctRun): Promise<void> => {
    if (lock.current) return;
    lock.current = true;
    closeAsk();
    setNote(undefined);
    setApplied(undefined);
    setUndone(undefined);
    setMailOps(undefined);
    try {
      setBusy('권한을 확인하는 중…');
      await ensureWriteScope(
        call,
        run.items.some((i) => !!i.access && (i.access.groupsAdd.length + i.access.groupsRemove.length + i.access.licAdd.length + i.access.licRemove.length > 0))
      );
      setBusy('바꾸기 전 값으로 되돌리는 중… 끝날 때까지 이 화면을 닫지 마세요.');
      const r = await rollbackAcctRun(deps(), run.at);
      setUndone(r);
      clearTeacherCache();
      audit('admin', `계정 정보 되돌리기${test ? '(테스트)' : ''}`, r.ok + r.simulated, r.failed ? `실패 ${r.failed}` : undefined);
      await Promise.all([loadRuns().catch(() => undefined), loadUsers().catch(() => undefined)]);
      setOpen(run.at);
    } catch (e) {
      setNote({ ok: false, text: friendlyError(e) });
      loadRuns().catch(() => undefined);
    } finally {
      setBusy(undefined);
      setProgress(undefined);
      // eslint-disable-next-line require-atomic-updates
      lock.current = false;
      setTimeout(() => resultRef.current?.scrollIntoView({ block: 'nearest', behavior: 'smooth' }), 50);
    }
  };

  /** 그룹·라이선스 권한 받기(단추를 눌렀을 때만 동의 창) → 다시 읽기 */
  const grantAccess = (): void => {
    setNote(undefined);
    ensureWriteScope(call, true)
      .then(() => readAccess(file && users ? rowIds(file.parsed, users) : users ? staffAccounts(users).map((u) => u.id) : [], true))
      .then((a) => {
        if (!a.skuError && !a.groupError) setTplMsg({ ok: true, text: '그룹·라이선스를 읽을 수 있게 되었습니다. 지금 값을 채운 양식을 다시 받으면 그룹·라이선스 칸도 들어갑니다.' });
      })
      .catch((e) => setNote({ ok: false, text: friendlyError(e) }));
  };

  const downloadTemplate = async (filled: boolean): Promise<void> => {
    setTplMsg(undefined);
    setTplBusy(filled ? 'filled' : 'blank');
    try {
      let list = filled ? users || (await loadUsers()) : undefined;
      // 그룹을 골랐으면 그 그룹 사람만(그룹 속 그룹까지)
      const pickName = tplGroup ? ((tplGroups.list || []).find((g) => g.id === tplGroup) || { displayName: '고른 그룹' }).displayName : '';
      if (list && tplGroup) {
        const ids = await loadGroupUserIds(<T,>(m: string, p: string, b?: unknown): Promise<T> => graph.call<T>(m, p, b), tplGroup);
        list = list.filter((u) => ids[u.id]);
        if (!staffAccounts(list).length) throw new Error(`'${pickName}' 그룹에 선생님 계정이 없습니다.`);
      }
      // 지금 값 양식은 그룹·라이선스도 채운다(권한이 없으면 그 칸만 빼고, 아래 '권한 받기' 단추로 안내)
      // 올린 파일의 미리 보기용 읽기(access)는 건드리지 않는다
      const acc = list ? await loadAccess(call, staffAccounts(list).map((u) => u.id), silentScopes(SKU_READ_SCOPES)) : undefined;
      const buf = await buildAcctTemplate(list, acc, mailOk);
      saveBlob(new Blob([buf], { type: XLSX_TYPE }), acctTemplateName(filled));
      const lost = (acc ? [acc.groupError ? '그룹' : '', acc.skuError ? '라이선스' : ''] : []).concat(list && staffAccounts(list).some((u) => u.manager === undefined) ? ['관리자(매니저)'] : []).filter((x) => !!x);
      setTplMsg({
        ok: !lost.length,
        text: filled
          ? `${pickName ? `'${pickName}' 그룹 선생님 ${staffAccounts(list || []).length}명만 담았습니다. ` : ''}'${acctTemplateName(true)}'을(를) 내려받았습니다. 바꿀 칸만 고쳐 올리면 됩니다(그대로 둔 칸은 바뀌지 않음).${
              lost.length ? ` ${lost.join('·')} 칸을 읽지 못해 그 칸은 빠졌습니다. ${acc ? acc.skuError || acc.groupError || '' : ''}` : ''
            }`
          : `'${acctTemplateName(false)}'을(를) 내려받았습니다. 적는 방법은 파일 안 '작성 방법' 시트에 있습니다.`
      });
    } catch (e) {
      setTplMsg({ ok: false, text: `양식을 만들지 못했습니다. ${friendlyError(e)}` });
    } finally {
      setTplBusy(undefined);
    }
  };

  const clearCount = plan ? plan.changes.reduce((n, c) => n + Object.keys(c.after).filter((f) => c.after[f as AcctField] === '').length, 0) : 0;
  const allOn = !!plan && plan.changes.length > 0 && plan.changes.every((c) => !off[c.userId]);
  const errors = plan ? plan.issues.filter((x) => x.level === 'error').length : 0;

  return (
    <div>
      <AcctIntro
        what="엑셀로 선생님들의 Microsoft 365 계정 정보와 그룹·라이선스를 한꺼번에 바꿉니다. 바꿀 수 있는 정보: 성, 이름(성 빼고), 표시 이름, 부서, 직함, 사무실 전화, 사무실, 관리자(매니저). 부서 등은 Teams·Outlook 프로필에 보이는 값입니다."
        steps={['양식 받기', '고쳐서 올리기', '미리 보기 확인', '바꾸기']}
      >
        <div>바꾸기 전 값은 기록에 남아 되돌릴 수 있습니다.</div>
      </AcctIntro>
      <More
        title="그룹·라이선스 칸 적는 법"
        items={[
          '그룹은 Teams 팀·메일 모임 같은 묶음, 라이선스는 Office 프로그램 사용권입니다.',
          <>
            칸에는 그 선생님이 가질 <b>전체 목록</b>을 쉼표(,)로 나눠 적습니다. 새로 적은 것은 넣고, 지금 있는데 지운 것은 뺍니다. 모두 빼려면 하이픈( - ) 하나만 적습니다.
          </>,
          "양식을 받은 뒤 새로 들어간 그룹·라이선스는 빼지 않습니다(양식의 '처음 그룹'·'처음 라이선스' 칸으로 압니다).",
          "앱이 바꾸지 못하는 것(자동으로 채워지는 그룹, 학교 서버 그룹, 메일 그룹, 관리자 역할 그룹, Teams 수업 팀, 그룹으로 받은 라이선스)은 엑셀에 써도 바뀌지 않고 양식의 '참고' 칸에만 보입니다.",
          '라이선스를 빼면 메일·OneDrive 자료가 30일 뒤 지워질 수 있습니다. 30일 안에 되돌리면 그대로입니다.'
        ]}
      />
            {!graph.canAskScopes && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline styles={{ root: { marginBottom: 8 }, text: { wordBreak: 'keep-all' } }}>
          SharePoint 페이지에서는 미리 보기까지만 됩니다. 바꾸기는 Teams 앱(웹 버전)에서 합니다.
        </MessageBar>
      )}
      {test && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline styles={{ root: { marginBottom: 8 }, text: { wordBreak: 'keep-all' } }}>
          테스트 주소입니다. 내 계정({me.mail})만 실제로 바뀌고, 다른 선생님 계정은 바꾼 것처럼 기록만 남깁니다.
        </MessageBar>
      )}
      {runningOther && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginBottom: 8 }, text: { wordBreak: 'keep-all' } }}>
          {runningOther.by} 선생님이 {when(runningOther.at)}에 시작한 계정 정보 바꾸기가 아직 진행 중일 수 있습니다. 30분이 지나면 다시 할 수 있습니다.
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
            disabled={!!tplBusy}
            onOpen={openTplGroups}
            onChange={setTplGroup}
          />
        }
        busy={tplBusy}
        filledText={tplGroup ? `'${((tplGroups.list || []).find((g) => g.id === tplGroup) || { displayName: '고른' }).displayName}' 그룹만 채운 양식` : undefined}
        filledDisabled={!users && !usersErr}
        onBlank={() => downloadTemplate(false).catch(() => undefined)}
        onFilled={() => downloadTemplate(true).catch(() => undefined)}
        note={
          <>
            &apos;지금 값을 채운 양식&apos;에는 선생님 계정의 지금 값(그룹·라이선스 포함)이 들어 있어 바꿀 칸만 고치면 됩니다. 빈 칸은 지금 값 그대로 둡니다. 값을 지우려면 그 칸에 하이픈(<b> - </b>) 하나만 적어 주세요.
          </>
        }
      />
      {tplMsg && (
        <MessageBar
          messageBarType={tplMsg.ok ? MessageBarType.success : MessageBarType.warning}
          isMultiline
          onDismiss={() => setTplMsg(undefined)}
          styles={{ root: { marginBottom: 8 }, text: { wordBreak: 'keep-all' } }}
          actions={!tplMsg.ok && graph.canAskScopes ? <DefaultButton text="그룹·라이선스 권한 받기" disabled={!!busy || accessBusy} onClick={grantAccess} /> : undefined}
        >
          {tplMsg.text}
        </MessageBar>
      )}

      {usersErr && (
        <MessageBar
          messageBarType={MessageBarType.error}
          isMultiline
          styles={{ root: { marginBottom: 8 }, text: { wordBreak: 'keep-all' } }}
          actions={<DefaultButton text="다시 시도" onClick={() => loadUsers().catch(() => undefined)} />}
        >
          {usersErr}
        </MessageBar>
      )}

      <StepTitle n={2}>고쳐서 올리기</StepTitle>
      <DropZone
        icon="👩‍🏫"
        title="선생님 계정 정보 엑셀을 여기로 끌어 놓으세요"
        hint="또는 눌러서 고르기 · 메일 · 성 · 이름(성 빼고) · 표시 이름 · 부서 · 직함 · 사무실 전화 · 사무실 · 관리자(매니저) · 그룹 · 라이선스"
        label="선생님 계정 정보 엑셀 고르기"
        disabled={!!busy}
        onFile={(f) => {
          readFile(f).catch(() => undefined);
        }}
      />
      {readErr && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline styles={{ root: { marginTop: 8 }, text: { wordBreak: 'keep-all' } }}>
          {readErr}
        </MessageBar>
      )}

      {file && (
        <div>
          <StepTitle
            n={3}
            right={
              <>
                <span className={styles.muted} style={{ overflowWrap: 'anywhere' }}>
                  {file.name}
                </span>
                <DefaultButton
                  text="올린 파일 빼기"
                  disabled={!!busy}
                  onClick={() => {
                    setFile(undefined);
                    setPlan(undefined);
                    setOff({});
                    setBlankClears(false);
                    setNote(undefined);
                  }}
                  styles={{ root: { minWidth: 0, height: 28, padding: '0 10px' } }}
                />
              </>
            }
          >
            미리 보기 확인
          </StepTitle>
          {file.parsed.sheet && (
            <div className={styles.muted} style={{ wordBreak: 'keep-all' }}>
              &apos;{file.parsed.sheet}&apos; 시트 · 바꿀 칸: {file.parsed.fields.map((f) => FIELD_LABEL[f]).concat((file.parsed.access || []).map((k) => (k === 'groups' ? '그룹' : '라이선스'))).join('·') || '없음'}
            </div>
          )}
          {!plan && !usersErr && (
            <Spinner
              size={SpinnerSize.small}
              label={accessBusy ? '그룹·라이선스를 읽는 중…' : 'Microsoft 365 계정 목록을 읽는 중…'}
              labelPosition="right"
              styles={{ root: { justifyContent: 'flex-start', marginTop: 6 } }}
            />
          )}
          {access && (access.skuError || access.groupError) && file && needsAccess(file.parsed) && (
            <MessageBar
              messageBarType={MessageBarType.warning}
              isMultiline
              styles={{ root: { marginTop: 8 }, text: { wordBreak: 'keep-all' } }}
              actions={
                graph.canAskScopes ? (
                  <DefaultButton text="그룹·라이선스 권한 받기" disabled={!!busy || accessBusy} onClick={grantAccess} />
                ) : undefined
              }
            >
              {access.groupError ? `그룹을 읽지 못했습니다. ${access.groupError} ` : ''}
              {access.skuError ? `라이선스를 읽지 못했습니다. ${access.skuError}` : ''}
              {' '}처음 한 번은 권한 동의가 필요합니다(전역 관리자).
            </MessageBar>
          )}
          {plan && (
            <>
              <div style={{ marginTop: 6, wordBreak: 'keep-all' }}>
                바뀌는 선생님 <b>{plan.changes.length}명</b>
                {plan.changes.length > 0 && <>({fieldSummary(plan.changes)})</>} · 이미 같아 그대로 {plan.same}명
                {errors > 0 && <> · 엑셀에서 고칠 줄 {errors}줄</>}
              </div>
              <Issues list={plan.issues} />
              {(plan.keptBlank > 0 || blankClears) && (
                <div style={{ marginTop: 8 }}>
                  <div style={blankClears ? { background: 'var(--rs-warn-soft)', padding: '6px 8px', borderRadius: 14 } : undefined}>
                    <Checkbox label="빈 칸은 지우기" checked={blankClears} disabled={!!busy} onChange={(_, v) => setBlankClears(!!v)} />
                    <div className={styles.muted} style={{ fontSize: 12, marginLeft: 28, wordBreak: 'keep-all' }}>
                      {blankClears
                        ? `엑셀의 빈 칸 ${clearCount}개가 Microsoft 365에서도 지워집니다(표에서 '(비어 있음)'으로 바뀌는 줄). 하이픈( - )은 적은 칸만 지우고, 이 선택을 켜면 엑셀의 빈 칸 전부를 지웁니다. 그룹·라이선스 칸은 이 선택과 상관없이 빈 칸이면 그대로입니다.`
                        : `지금은 빈 칸이라 예전 값이 남는 칸이 ${plan.keptBlank}개입니다. 새 학년도에 부장에서 내려온 선생님 직함처럼 비워야 할 값이 있으면 켜 주세요('지금 값을 채운 양식'으로 전체를 맞출 때).`}
                    </div>
                  </div>
                </div>
              )}
              {plan.missing.length > 0 && (
                <MessageBar messageBarType={MessageBarType.info} isMultiline styles={{ root: { marginTop: 8 }, text: { wordBreak: 'keep-all' } }}>
                  엑셀에 없는 선생님 계정 {plan.missing.length}개는 바꾸지 않고 그대로 둡니다. 전출·휴직 선생님도 여기 들어갑니다.{' '}
                  <Link onClick={() => setShowMissing(!showMissing)} aria-expanded={showMissing}>
                    {showMissing ? '접기' : '목록 보기'}
                  </Link>
                  {showMissing && <div style={{ marginTop: 4 }}>{plan.missing.map((m) => `${m.name}(${m.mail})`).join(', ')}</div>}
                </MessageBar>
              )}
              {plan.changes.length > 0 && (
                <PagedRows rows={pageFirst(plan.changes, (c) => c.warnings.length > 0)} label="바꿀 선생님 쪽 번호" picked={(c) => !off[c.userId]}>
                  {(rows) => (
                    <div className={styles.tableWrap} style={{ marginTop: 8 }}>
                      <table className={styles.table}>
                        <thead>
                          <tr>
                            <th style={{ width: 36 }}>
                              <Checkbox
                                ariaLabel="모두 고르기"
                                checked={allOn}
                                indeterminate={!allOn && picked.length > 0}
                                disabled={!!busy}
                                onChange={(_, v) => {
                                  const next: { [k: string]: boolean } = {};
                                  if (!v) plan.changes.forEach((c) => (next[c.userId] = true));
                                  setOff(next);
                                }}
                              />
                            </th>
                            <th style={{ width: '40%' }}>선생님</th>
                            <th>바뀌는 내용(지금 → 바꿀 값)</th>
                          </tr>
                        </thead>
                        <tbody>
                          {rows.map((c: IAcctChange) => (
                            <tr key={c.userId} style={off[c.userId] ? { opacity: 0.6 } : undefined}>
                              <td>
                                <Checkbox
                                  ariaLabel={`${c.displayName} 바꾸기`}
                                  checked={!off[c.userId]}
                                  disabled={!!busy}
                                  onChange={(_, v) => setOff({ ...off, [c.userId]: !v })}
                                />
                              </td>
                              <td style={{ wordBreak: 'keep-all' }}>
                                <div>
                                  {c.displayName}
                                  {off[c.userId] && <span className={styles.muted}> · 안 바꿈</span>}
                                </div>
                                <div className={styles.muted} style={{ fontSize: 12, overflowWrap: 'anywhere' }}>
                                  {c.mail}
                                </div>
                                <div className={styles.muted} style={{ fontSize: 12 }}>
                                  엑셀 {c.row}줄
                                </div>
                                {c.warnings.map((w, i) => (
                                  <div key={i} style={{ fontSize: 12, color: 'var(--rs-warn)', wordBreak: 'keep-all' }}>
                                    ⚠ {w}
                                  </div>
                                ))}
                              </td>
                              <td>
                                <ChangeLines before={c.before} after={c.after} />
                                <AccessLines access={c.access} />
                              </td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  )}
                </PagedRows>
              )}
              {plan.changes.length === 0 && !hasAcctErrors(plan) && (
                <MessageBar messageBarType={MessageBarType.success} styles={{ root: { marginTop: 8 }, text: { wordBreak: 'keep-all' } }}>
                  엑셀의 값이 모두 지금 Microsoft 365 값과 같습니다. 바꿀 것이 없습니다.
                </MessageBar>
              )}
              {plan.changes.length > 0 && <StepTitle n={4}>바꾸기</StepTitle>}
              {plan.changes.length > 0 && (
                <div style={{ display: 'flex', flexWrap: 'wrap', gap: 8, alignItems: 'center' }}>
                  <PrimaryButton
                    text={`선생님 ${picked.length}명 계정 정보 바꾸기`}
                    disabled={!!busy || !picked.length || !!runningOther || !graph.canAskScopes}
                    onClick={() => {
                      setTyped('');
                      setLicOk(false);
                      setAsk({ kind: 'apply' });
                    }}
                  />
                  <span className={styles.muted} style={{ wordBreak: 'keep-all' }}>
                    {!graph.canAskScopes
                      ? 'Teams 앱에서 열어야 바꿀 수 있습니다.'
                      : !picked.length
                        ? '바꿀 선생님을 한 명 이상 골라 주세요.'
                        : '처음에는 1~2명만 골라 바꾸고 되돌리기까지 해 본 뒤 전체를 바꾸면 안전합니다. 처음 한 번은 Microsoft 권한 동의 창이 뜹니다.'}
                  </span>
                </div>
              )}
            </>
          )}
        </div>
      )}

      <div ref={resultRef}>
        {busy && (
          <div style={{ marginTop: 10 }} role="status" aria-live="polite">
            <Spinner size={SpinnerSize.small} label={progress && progress.total ? `${busy} (${progress.done}/${progress.total})` : busy} labelPosition="right" styles={{ root: { justifyContent: 'flex-start' }, label: { wordBreak: 'keep-all' } }} />
          </div>
        )}
        {note && (
          <MessageBar messageBarType={note.ok ? MessageBarType.success : MessageBarType.error} isMultiline styles={{ root: { marginTop: 10 }, text: { wordBreak: 'keep-all' } }}>
            {note.text}
          </MessageBar>
        )}
        {applied && (
          <MessageBar
            messageBarType={applied.failed || applied.unverified || applied.partial ? MessageBarType.warning : MessageBarType.success}
            isMultiline
            styles={{ root: { marginTop: 10 }, text: { wordBreak: 'keep-all' } }}
          >
            {applied.ok > 0 && <div>✅ {applied.ok}명의 계정 정보를 바꿨습니다.</div>}
            {mailOps && !mailDone && <div>📬 메일 그룹 {mailOps.ops.length}건은 아직 바뀌지 않았습니다. 아래 상자에서 &apos;앱에서 바로 바꾸기&apos;를 눌러야 끝납니다.</div>}
            {applied.simulated > 0 && <div>🧪 테스트 주소라 {applied.simulated}명은 바꾼 것처럼 기록만 남겼습니다(실제로는 그대로).</div>}
            {applied.partial > 0 && <div>⚠ {applied.partial}명은 일부만 바뀌었습니다(관리자(매니저)·그룹·라이선스 중 실패한 것). 아래 기록의 &apos;자세히&apos;에서 까닭을 볼 수 있습니다.</div>}
            {applied.unverified > 0 && <div>⏳ {applied.unverified}명은 바꿨지만 바로 확인되지 않았습니다. 몇 분 뒤 Microsoft 365 관리 센터에서 확인해 주세요.</div>}
            {applied.failed > 0 && <div>❌ {applied.failed}명은 바꾸지 못했습니다. 아래 기록의 &apos;자세히&apos;에서 까닭을 볼 수 있습니다.</div>}
            {applied.stoppedForRights && <div>권한 오류가 이어져 나머지는 하지 않았습니다. 로그인한 계정에 사용자 관리자(또는 전역 관리자) 역할이 있는지 확인해 주세요.</div>}
            <div className={styles.muted}>Teams·Outlook 프로필에는 반영까지 최대 하루 걸릴 수 있습니다. 다른 선생님 앱의 선생님 목록은 앱을 다시 열면 새 값으로 보입니다.</div>
          </MessageBar>
        )}
        {mailOps && (
          <MailRunBox
            key={mailOps.key}
            graph={graph}
            app={data}
            allowed={props.allowed}
            ops={mailOps.ops}
            source="선생님 계정 정보"
            title="📬 메일 그룹 회원 바꾸기"
            onDone={() => setMailDone(true)}
            fallback={
              <ol className={styles.muted} style={{ wordBreak: 'keep-all', margin: '6px 0 0', paddingLeft: 20 }}>
                <li>직접 바꾸기: Exchange 관리 센터(admin.exchange.microsoft.com)에서 그룹을 찾아 구성원을 넣고 뺍니다.</li>
                <li>앱에서 바꾸려면: ⚙️ 관리 › 실행기 자동 작업에서 이 그룹을 &apos;바꿔도 되는 메일 그룹&apos;으로 골라 둡니다.</li>
                <li>되돌리기: 메일 그룹은 계정 기록이 아니라 메일 그룹 실행 기록에서 되돌립니다.</li>
              </ol>
            }
          />
        )}
        {undone && (
          <MessageBar messageBarType={undone.failed ? MessageBarType.warning : MessageBarType.success} isMultiline styles={{ root: { marginTop: 10 }, text: { wordBreak: 'keep-all' } }}>
            {undone.ok > 0 && <div>↩️ {undone.ok}명의 계정 정보를 바꾸기 전 값으로 되돌렸습니다.</div>}
            {undone.simulated > 0 && <div>🧪 {undone.simulated}명은 테스트 기록이라 되돌린 것으로만 표시했습니다.</div>}
            {undone.skipped > 0 && <div>⏭️ {undone.skipped}명은 그사이 누가 다시 바꿔 두어 덮어쓰지 않았습니다.</div>}
            {undone.failed > 0 && <div>❌ {undone.failed}명은 되돌리지 못했습니다. 다시 되돌리기를 누르면 남은 분만 다시 합니다.</div>}
            {!undone.ok && !undone.simulated && !undone.skipped && !undone.failed && <div>되돌릴 것이 없었습니다(이미 바꾸기 전 값).</div>}
          </MessageBar>
        )}
      </div>

      <StepTitle>바꾼 기록</StepTitle>
      {runsErr && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline styles={{ text: { wordBreak: 'keep-all' } }} actions={<DefaultButton text="다시 시도" onClick={() => loadRuns().catch(() => undefined)} />}>
          {runsErr}
        </MessageBar>
      )}
      {!runs && !runsErr && <Spinner size={SpinnerSize.small} label="기록을 읽는 중…" labelPosition="right" styles={{ root: { justifyContent: 'flex-start' } }} />}
      {runs && runs.length === 0 && <div className={styles.muted}>아직 바꾼 기록이 없습니다.</div>}
      {runs && runs.length > 0 && (
        <div className={styles.tableWrap}>
          <table className={styles.table}>
            <thead>
              <tr>
                <th>일시</th>
                <th>실행한 분</th>
                <th>결과</th>
                <th>되돌리기</th>
              </tr>
            </thead>
            <tbody>
              {runs.map((r) => {
                const n = (k: string): number => r.items.filter((i) => i.result === k).length;
                const unfinished = r.status === 'running' && !othersRunning([r], me.mail) && !(busy && r.byMail === me.mail);
                return (
                  <React.Fragment key={r.at}>
                    <tr>
                      <td style={{ whiteSpace: 'nowrap' }}>
                        {when(r.at)}
                        {r.test && <div className={styles.muted}>🧪 테스트</div>}
                      </td>
                      <td style={{ whiteSpace: 'nowrap' }}>{r.by}</td>
                      <td style={{ wordBreak: 'keep-all' }}>
                        {r.status === 'running' ? (
                          unfinished ? (
                            <span>⚠ 끝나지 않음({r.items.length}명 중 일부만 바뀌었을 수 있음)</span>
                          ) : (
                            <span>바꾸는 중…</span>
                          )
                        ) : (
                          <span>
                            {r.items.length}명 중 {n('ok') + n('unverified')}명 바뀜
                            {n('partial') > 0 && `, ${n('partial')}명 일부만`}
                            {n('simulated') > 0 && `, ${n('simulated')}명 테스트`}
                            {n('fail') > 0 && `, ${n('fail')}명 실패`}
                            {r.items.some((i) => i.undo === 'skipped') && !r.rolledBackAt && ` · 되돌리기 건너뜀 ${r.items.filter((i) => i.undo === 'skipped').length}명`}
                          </span>
                        )}{' '}
                        <Link onClick={() => setOpen(open === r.at ? undefined : r.at)} aria-expanded={open === r.at}>
                          {open === r.at ? '접기' : '자세히'}
                        </Link>
                      </td>
                      <td style={{ wordBreak: 'keep-all' }}>
                        {r.rollingBack && !busy ? (
                          <span>⚠ 되돌리기가 끝나지 않음 </span>
                        ) : null}
                        {r.rolledBackAt ? (
                          <span className={styles.muted}>
                            {when(r.rolledBackAt)} {r.rolledBackBy} 되돌림
                          </span>
                        ) : canRollback(r) ? (
                          <DefaultButton
                            text="되돌리기"
                            disabled={!!busy || !!runningOther || (r.status === 'running' && !unfinished && r.byMail !== me.mail)}
                            onClick={() => {
                              setTyped('');
                              setAsk({ kind: 'rollback', run: r });
                            }}
                            styles={{ root: { minWidth: 0, height: 28, padding: '0 10px' } }}
                          />
                        ) : (
                          <span className={styles.muted}>없음</span>
                        )}
                      </td>
                    </tr>
                    {open === r.at && (
                      <tr>
                        <td colSpan={4}>
                          <RunDetail run={r} />
                        </td>
                      </tr>
                    )}
                  </React.Fragment>
                );
              })}
            </tbody>
          </table>
        </div>
      )}

      <Dialog
        hidden={!ask}
        onDismiss={closeAsk}
        dialogContentProps={{ type: DialogType.normal, title: ask && ask.kind === 'rollback' ? '계정 정보 되돌리기' : '선생님 계정 정보 바꾸기' }}
        modalProps={{ isBlocking: true }}
        minWidth={360}
      >
        {ask && ask.kind === 'apply' && (
          <div style={{ lineHeight: 1.55, wordBreak: 'keep-all' }}>
            <div>
              <b>선생님 {picked.length}명</b>의 Microsoft 365 계정 정보를 바꿉니다({fieldSummary(picked)}).
              {blankClears && clearCount > 0 && <b> &apos;빈 칸은 지우기&apos;가 켜져 있어 빈 칸 {clearCount}개가 지워집니다.</b>}
              {test ? ' 테스트 주소라 내 계정만 실제로 바뀝니다.' : ' Teams·Outlook 프로필에 바로 반영되기 시작합니다.'}
            </div>
            <div>바꾸기 전 값은 기록에 남아 &apos;되돌리기&apos;로 돌릴 수 있습니다.</div>
            {teacherMailOps(picked).length > 0 && (
              <div style={{ marginTop: 4 }}>
                📬 메일 그룹 {teacherMailOps(picked).length}건은 계정 정보를 바꾼 뒤 아래에 나오는 &apos;선생님 메일 그룹 회원 바꾸기&apos;에서 &apos;앱에서 바로 바꾸기&apos;를 눌러 따로 바꿉니다(되돌리기도 그 실행 기록에서).
              </div>
            )}
            {removals(picked).length > 0 && (
              <div id="acct-remove-box" style={{ background: 'var(--rs-warn-soft)', padding: '6px 8px', borderRadius: 14, margin: '6px 0' }}>
                <b>빠지는 것</b>
                <ul style={{ margin: '2px 0 6px', paddingLeft: 18 }}>
                  {removals(picked).map((x) => (
                    <li key={x.label}>
                      {x.label} — {x.n}명
                    </li>
                  ))}
                </ul>
                {licRemovers(picked) > 0 && <div style={{ fontSize: 12 }}>라이선스를 모두 빼면 30일 뒤 메일·OneDrive 자료가 지워질 수 있습니다(30일 안에 되돌리면 그대로).</div>}
                <Checkbox label="빠지는 그룹·라이선스와 사람 수를 확인했습니다" checked={licOk} onChange={(_, v) => setLicOk(!!v)} />
              </div>
            )}
            <TextField
              label={`확인을 위해 바꿀 선생님 수(${needCount})를 입력해 주세요`}
              placeholder={`예: ${needCount}`}
              value={typed}
              onChange={(_, v) => setTyped(v || '')}
              autoFocus
              errorMessage={
                typed.trim() && !countOk ? `${needCount}을(를) 입력해 주세요.` : countOk && removals(picked).length && !licOk ? '위의 확인 상자를 눌러 주세요.' : undefined
              }
              onKeyDown={(e) => {
                if (e.key === 'Enter' && countOk && (licOk || !removals(picked).length)) runApply().catch(() => undefined);
              }}
            />
          </div>
        )}
        {ask && ask.kind === 'rollback' && (
          <div style={{ lineHeight: 1.55, wordBreak: 'keep-all' }}>
            <div>
              {when(ask.run.at)}에 {ask.run.by} 선생님이 바꾼 {ask.run.items.length}명의 계정 정보를 바꾸기 전 값으로 되돌립니다.
            </div>
            {ask.run.items.some((i) => !!i.access && ((i.access.mailAdd || []).length > 0 || (i.access.mailRemove || []).length > 0)) && (
              <div style={{ marginTop: 6 }}>📬 메일 그룹 넣기·빼기는 여기서 되돌리지 않습니다. ⚙️ 관리 › 실행기 자동 작업의 실행 기록에서 되돌려 주세요.</div>
            )}
            <div style={{ marginTop: 6 }}>그사이 누가 다시 고친 항목은 덮어쓰지 않고 그대로 둡니다. 같은 분을 나중에 또 바꾼 기록이 있으면 나중 기록부터 되돌려 주세요.</div>
            {ask.run.items.some((i) => !!i.access && (i.access.groupsRemove.length > 0 || i.access.licRemove.length > 0)) && (
              <div style={{ marginTop: 6 }}>
                뺀 그룹·라이선스는 다시 넣습니다. Teams 팀에 다시 넣어도 비공개·공유 채널은 다시 넣어 주어야 합니다.
                {Date.now() - Date.parse(ask.run.at) > 30 * 24 * 3600 * 1000 && ask.run.items.some((i) => !!i.access && i.access.licRemove.length > 0) && (
                  <b> 라이선스를 뺀 지 30일이 지나 메일·OneDrive 자료는 이미 지워졌을 수 있습니다.</b>
                )}
              </div>
            )}
            <TextField
              label="확인을 위해 '되돌리기'를 입력해 주세요"
              value={typed}
              onChange={(_, v) => setTyped(v || '')}
              autoFocus
              onKeyDown={(e) => {
                if (e.key === 'Enter' && typed.trim() === '되돌리기') runRollback(ask.run).catch(() => undefined);
              }}
            />
          </div>
        )}
        <DialogFooter>
          {ask && ask.kind === 'apply' && <PrimaryButton text="바꾸기" disabled={!countOk || (removals(picked).length > 0 && !licOk)} onClick={() => runApply().catch(() => undefined)} />}
          {ask && ask.kind === 'rollback' && <PrimaryButton text="되돌리기" disabled={typed.trim() !== '되돌리기'} onClick={() => runRollback(ask.run).catch(() => undefined)} />}
          <DefaultButton text="닫기" onClick={closeAsk} />
        </DialogFooter>
      </Dialog>
    </div>
  );
}

const RESULT_TEXT: { [k: string]: string } = {
  ok: '✅ 바꿈',
  partial: '⚠ 일부만 바꿈',
  unverified: '⏳ 바꿈(반영 확인 못 함)',
  simulated: '🧪 테스트(그대로)',
  fail: '❌ 못 바꿈'
};
const UNDO_TEXT: { [k: string]: string } = {
  ok: '↩️ 되돌림',
  simulated: '🧪 되돌림(테스트)',
  skipped: '⏭️ 건너뜀',
  none: '— 되돌릴 것 없음',
  fail: '❌ 못 되돌림'
};

function RunDetail({ run }: { run: IAcctRun }): React.ReactElement {
  return (
    <PagedRows rows={pageFirst(run.items, (i) => i.result !== 'ok')} label="바꾼 내용 쪽 번호">
      {(rows) => (
        <div className={styles.tableWrap}>
          <table className={styles.table}>
            <thead>
              <tr>
                <th>선생님</th>
                <th>바꾼 내용(전 → 후)</th>
                <th>결과</th>
              </tr>
            </thead>
            <tbody>
              {rows.map((i) => (
                <tr key={i.userId}>
                  <td style={{ wordBreak: 'keep-all' }}>
                    <div>{i.name}</div>
                    <div className={styles.muted} style={{ fontSize: 12 }}>
                      {i.mail}
                    </div>
                  </td>
                  <td>
                    <ChangeLines before={i.before} after={i.after} />
                    <AccessLines access={i.access} />
                  </td>
                  <td style={{ wordBreak: 'keep-all' }}>
                    <div>{i.result ? RESULT_TEXT[i.result] : '❔ 모름(끝나지 않음)'}</div>
                    {i.error && <div className={styles.muted} style={{ fontSize: 12 }}>{i.error}</div>}
                    {i.undo && <div>{UNDO_TEXT[i.undo]}</div>}
                    {i.undoNote && <div className={styles.muted} style={{ fontSize: 12 }}>{i.undoNote}</div>}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
    </PagedRows>
  );
}
