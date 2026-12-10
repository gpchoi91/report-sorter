import * as React from 'react';
import { Checkbox, DefaultButton, Dropdown, MessageBar, MessageBarType, PrimaryButton, ProgressIndicator, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IAppData } from '../services/config';
import { Graph, friendlyError } from '../services/graph';
import { loadWorkbook, sheetToRows } from '../services/excelSplit';
import { INyStudent, detectKind, nextSchoolYear, readStudents, checkStudents, hasErrors } from '../services/newYear';
import { sheetBook } from '../services/newYearApply';
import { saveBlob, XLSX_TYPE } from '../services/download';
import { readJson, writeJson } from '../services/store';
import { isTestEnv } from '../services/env';
import { audit } from '../services/audit';
import { useConfirm } from './Confirm';
import { Segment } from './LookupView';
import { AppComboBox } from './Combo';
import {
  IDirStudent,
  ISaGroup,
  ISaPlan,
  ISaSku,
  ISaStudent,
  NameFormat,
  SaAction,
  buildPlan,
  classKey,
  groupEditable,
  guessDomain,
  guessNameFormat,
  hasPrevColumns,
  matchGroups,
  passwordProblem,
  planCounts,
  restrictPlan,
  rosterLooksNew,
  skuLabel
} from '../services/studentAccounts';
import {
  ISaDeps,
  ISaHistory,
  ISaRun,
  RESULT_HEADERS,
  SA_HISTORY_FILE,
  SA_SCOPES,
  SaCall,
  applySaPlan,
  loadClassGroups,
  loadDirStudents,
  loadMembers,
  loadSkus,
  resultRows,
  rollbackSaRun,
  rollbackTargetRun
} from '../services/studentAccountsApply';

/**
 * 관리 › 새 학년도·학생 자료 › 🎓 학생 계정(M365)
 * 새 학년도 학생 명단 → 미리 보기(새로 만들 계정·주소 바꿀 계정·반 그룹 넣기/빼기·못 찾은 학생) → 한 명 먼저 해 보기 → 모두 바꾸기 → 되돌리기
 */

interface IProps {
  data: IAppData;
  graph: Graph;
}

interface ISources {
  dir: IDirStudent[];
  groups: ISaGroup[];
  skus: ISaSku[];
  members: { [id: string]: { id: string; userPrincipalName: string; displayName?: string }[] };
}

const ACTION_LABEL: Record<SaAction, string> = { conflict: '⚠ 확인 필요', unmatched: '❓ 못 찾음', create: '🆕 새로 만들기', rename: '✏️ 주소 바꾸기', keep: '✔ 그대로' };
const MAX_FILE = 30 * 1024 * 1024;

const consentHelp =
  '학생 계정을 바꾸는 권한(User.ReadWrite.All, GroupMember.ReadWrite.All, LicenseAssignment.ReadWrite.All, User-PasswordProfile.ReadWrite.All)이 아직 승인되지 않았습니다. ' +
  "동의 창이 뜨면 '조직을 대신하여 동의'에 표시하고 수락해 주세요. 창이 뜨지 않으면 Entra 관리 센터 › 앱 등록 › 이 앱 › API 사용 권한에서 네 권한을 추가하고 '관리자 동의 허용'을 눌러 주세요. " +
  '사용자 관리자 이상의 역할이 있는 계정으로 로그인해야 합니다.';

function isConsentError(e: unknown): boolean {
  const m = String((e as { message?: string }).message || e);
  return /consent|AADSTS65001|AADSTS90094|interaction_required|invalid_grant|Authorization_RequestDenied|Insufficient privileges/i.test(m) || (e as { status?: number }).status === 403;
}

export function AdminStudentAccounts(props: IProps): React.ReactElement {
  const { data, graph } = props;
  const test = isTestEnv();
  const [year, setYear] = React.useState(nextSchoolYear());
  const [file, setFile] = React.useState<{ name: string; list: INyStudent[] } | undefined>();
  const [readErr, setReadErr] = React.useState<string[]>([]);
  const [busy, setBusy] = React.useState<string | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  const [src, setSrc] = React.useState<ISources | undefined>();
  const [domain, setDomain] = React.useState('');
  const [nameFormat, setNameFormat] = React.useState<NameFormat>('name');
  const [groupPick, setGroupPick] = React.useState<{ [k: string]: string }>({});
  const [manual, setManual] = React.useState<{ [id: string]: string }>({});
  const [createUnmatched, setCreateUnmatched] = React.useState(false);
  const [skuId, setSkuId] = React.useState<string>('');
  const [password, setPassword] = React.useState('');
  const [resetPassword, setResetPassword] = React.useState(true);
  const [filter, setFilter] = React.useState<SaAction | 'all'>('all');
  const [trialId, setTrialId] = React.useState<string>('');
  const [progress, setProgress] = React.useState<{ done: number; total: number; text: string } | undefined>();
  const [run, setRun] = React.useState<ISaRun | undefined>();
  const [runPlan, setRunPlan] = React.useState<ISaPlan | undefined>();
  const [history, setHistory] = React.useState<ISaHistory | undefined>();
  const [confirm, confirmEl] = useConfirm();
  const inputRef = React.useRef<HTMLInputElement>(null);

  const call: SaCall = React.useCallback(<T,>(m: string, p: string, b?: unknown) => graph.call<T>(m, p, b, undefined, SA_SCOPES), [graph]);
  const deps = (onProgress?: ISaDeps['onProgress']): ISaDeps => ({
    call,
    // 기록 파일이 깨졌으면(직접 고침 등) 빈 기록으로 보고 새로 쓴다
    loadHistory: () =>
      readJson<ISaHistory>(graph, data.settingsLoc, SA_HISTORY_FILE).then(
        (h) => (h && Array.isArray(h.runs) ? h : undefined),
        (e) => {
          if (e instanceof SyntaxError) return undefined;
          throw e;
        }
      ),
    saveHistory: (h) => writeJson(graph, data.settingsLoc, SA_HISTORY_FILE, h),
    me: { mail: data.me.mail || data.me.userPrincipalName, name: data.me.displayName },
    test,
    onProgress
  });

  React.useEffect(() => {
    readJson<ISaHistory>(graph, data.settingsLoc, SA_HISTORY_FILE)
      .then((h) => setHistory(h && Array.isArray(h.runs) ? h : undefined))
      .catch(() => undefined);
  }, [graph, data.settingsLoc]);

  const addFile = async (f: File): Promise<void> => {
    setReadErr([]);
    setSrc(undefined);
    setRun(undefined);
    if (!/\.xls[xm]$/i.test(f.name)) return setReadErr([`${f.name}: 엑셀(.xlsx) 파일만 올릴 수 있습니다.`]);
    if (f.size > MAX_FILE) return setReadErr([`${f.name}: 파일이 너무 큽니다(30MB까지).`]);
    setBusy('파일을 읽는 중…');
    try {
      const wb = await loadWorkbook(f.name, await f.arrayBuffer());
      const sheets = wb.worksheets.map((w) => sheetToRows(w));
      const rows = sheets.find((r) => detectKind(r) === 'student');
      if (!rows) {
        setReadErr([`${f.name}: 학생 명단 시트(학번 또는 학년·반·번호, 이름 머리글)를 찾지 못했습니다.`]);
        return;
      }
      const r = readStudents(rows);
      const issues = r.issues.concat(checkStudents(r.list));
      if (hasErrors(issues) || !r.list.length) {
        setReadErr(issues.filter((i) => i.level === 'error').map((i) => `${i.text}${i.rows ? ` (줄 ${i.rows.slice(0, 8).join(', ')}${i.rows.length > 8 ? '…' : ''})` : ''}`).concat(r.list.length ? [] : ['학생 줄이 없습니다.']));
        return;
      }
      setFile({ name: f.name, list: r.list });
      setManual({});
    } catch (e) {
      setReadErr([`${f.name}: 읽지 못했습니다(${friendlyError(e)}). 암호가 걸린 파일이면 암호를 풀고 올려 주세요.`]);
    } finally {
      setBusy(undefined);
    }
  };

  /** keepResult: 바꾼 뒤 다시 읽을 때 결과는 그대로 둔다 */
  const load = async (keepResult?: boolean): Promise<void> => {
    if (!keepResult) {
      setErr(undefined);
      setRun(undefined);
    }
    try {
      setBusy('권한을 확인하는 중…(처음이면 동의 창이 뜹니다)');
      await call('GET', '/me?$select=id');
      setBusy('학교 학생 계정·반 그룹·라이선스를 읽는 중…');
      const [dir, groups, skus] = await Promise.all([loadDirStudents(call), loadClassGroups(call), loadSkus(call).catch(() => [] as ISaSku[])]);
      const auto = matchGroups(groups);
      const pick: { [k: string]: string } = {};
      Object.keys(auto).forEach((k) => {
        // 회원을 바꿀 수 있는 그룹이 하나뿐이면 그것(메일 그룹·배포 목록은 빼고)
        const ok = auto[k].filter(groupEditable);
        if (ok.length === 1) pick[k] = ok[0].id;
        else if (!ok.length && auto[k].length === 1) pick[k] = auto[k][0].id;
      });
      setBusy('반 그룹의 지금 회원을 읽는 중…');
      const members = await loadMembers(call, groups.map((g) => g.id));
      setSrc({ dir, groups, skus, members });
      setGroupPick(pick);
      setDomain((d) => d || guessDomain(data.students, dir, data.me.userPrincipalName));
      setNameFormat(guessNameFormat(dir));
      if (!skuId && skus[0]) setSkuId(skus[0].skuId);
    } catch (e) {
      setErr(isConsentError(e) ? consentHelp : `읽지 못했습니다: ${friendlyError(e)}`);
    } finally {
      setBusy(undefined);
    }
  };

  const plan: ISaPlan | undefined = React.useMemo(() => {
    if (!file || !src || !domain) return undefined;
    const byId: { [id: string]: ISaGroup } = {};
    src.groups.forEach((g) => (byId[g.id] = g));
    const groupOf: { [k: string]: ISaGroup | undefined } = {};
    Object.keys(groupPick).forEach((k) => {
      if (groupPick[k] && byId[groupPick[k]]) groupOf[k] = byId[groupPick[k]];
    });
    return buildPlan({ year, domain: domain.trim().toLowerCase(), nameFormat, list: file.list, current: data.students, dir: src.dir, groupOf, members: src.members, manual, createUnmatched });
  }, [file, src, domain, groupPick, year, nameFormat, manual, createUnmatched, data.students]);
  const counts = plan ? planCounts(plan) : undefined;
  const prevCols = file ? hasPrevColumns(file.list) : undefined;
  const sku = src && src.skus.find((s) => s.skuId === skuId);
  const needPw = !!counts && (counts.create > 0 || (resetPassword && counts.rename > 0));
  const pwProblem = needPw ? passwordProblem(password) : undefined;
  const classKeys = file ? Array.from(new Set(file.list.map((s) => classKey(s.grade, s.cls)))).sort((a, b) => { const [ag, ac] = a.split('-').map(Number); const [bg, bc] = b.split('-').map(Number); return ag - bg || ac - bc; }) : [];
  const rbTarget = rollbackTargetRun(history);

  const doRun = async (trial: boolean): Promise<void> => {
    if (!plan || !counts) return;
    const p = trial ? restrictPlan(plan, trialId) : plan;
    const c = planCounts(p);
    if (!c.create && !c.rename && !c.groupAdd && !c.groupRemove) return setErr('바꿀 것이 없습니다.');
    if (needPw && pwProblem) return setErr(`대표 비밀번호: ${pwProblem}`);
    if (c.create && sku && sku.enabled - sku.consumed < c.create && !(await confirm(`남은 라이선스(${Math.max(0, sku.enabled - sku.consumed)}개)가 새로 만들 계정(${c.create}개)보다 적습니다. 모자란 계정은 라이선스 없이 만들어집니다. 계속할까요?`, '계속'))) return;
    const lines = [
      trial ? `${p.students[0] ? `${p.students[0].id} ${p.students[0].name}` : ''} 학생 한 명만 먼저 바꿉니다.` : `${year}학년도 학생 계정을 바꿉니다.`,
      c.rename ? `• 계정 주소 바꾸기 ${c.rename}명(옛 주소는 별칭으로 남음, OneDrive 공유 링크는 끊김)` : '',
      c.create ? `• 새 계정 만들기 ${c.create}명${sku ? `(${skuLabel(sku)})` : '(라이선스 없음)'}` : '',
      c.groupAdd || c.groupRemove ? `• 반 그룹 넣기 ${c.groupAdd}명 · 빼기 ${c.groupRemove}명` : '',
      resetPassword && c.rename ? `• 주소 바꾸는 학생 ${c.rename}명의 비밀번호를 대표 비밀번호로 초기화(되돌릴 수 없음)` : '',
      c.create || (resetPassword && c.rename) ? '• 학생은 처음 로그인할 때 비밀번호를 스스로 바꿉니다.' : '',
      test ? '\n테스트 주소라 실제로는 바꾸지 않고 시험으로만 기록합니다.' : '\n주소·그룹·만든 계정은 되돌릴 수 있습니다. 비밀번호 초기화는 되돌릴 수 없습니다.'
    ].filter((x) => x);
    if (!(await confirm(lines.join('\n'), trial ? '한 명 먼저 바꾸기' : '모두 바꾸기'))) return;
    setErr(undefined);
    setProgress({ done: 0, total: 1, text: '시작하는 중…' });
    try {
      const r = await applySaPlan(deps((done, total, text) => setProgress({ done, total, text })), p, { password: needPw ? password : undefined, resetPassword, skuId: skuId || undefined, usageLocation: 'KR' }, trial);
      setRun(r);
      setRunPlan(p);
      audit('admin', `학생 계정 바꾸기${trial ? '(한 명 먼저)' : ''}${test ? '(시험)' : ''}`, r.items.filter((x) => x.status === 'done').length, r.status);
      setHistory(await deps().loadHistory());
      // 끝난 뒤 다시 읽어 미리 보기를 새로(남은 것만 보이게)
      if (!test) await load(true);
    } catch (e) {
      setErr(isConsentError(e) ? consentHelp : `바꾸지 못했습니다: ${friendlyError(e)}`);
    } finally {
      setProgress(undefined);
    }
  };

  const doRollback = async (r: ISaRun): Promise<void> => {
    const n = (k: string): number => r.items.filter((x) => x.kind === k && x.status === 'done').length;
    const created = n('create');
    if (!(await confirm(`${new Date(r.at).toLocaleString()}에 바꾼 것을 되돌립니다.\n• 계정 주소 ${n('rename')}명을 옛 주소로(그사이 다시 바뀐 계정은 건너뜀)\n• 반 그룹 넣은 ${n('groupAdd')}명 빼고 뺀 ${n('groupRemove')}명 다시 넣기${created ? `\n• 만든 계정 ${created}개 지우기(삭제된 사용자에 30일 보관)` : ''}\n• 비밀번호 초기화는 되돌릴 수 없습니다.`, '되돌리기'))) return;
    setErr(undefined);
    setProgress({ done: 0, total: 1, text: '되돌리는 중…' });
    try {
      const out = await rollbackSaRun(deps((done, total, text) => setProgress({ done, total, text })), r.at, { deleteCreated: created > 0 });
      const bad = out.items.filter((x) => x.error && x.status === 'done').length;
      audit('admin', '학생 계정 바꾸기 되돌림', undefined, bad ? `실패 ${bad}` : undefined);
      setHistory(await deps().loadHistory());
      setRun(undefined);
      await load(true);
      setErr(bad ? `되돌리지 못한 항목이 ${bad}개 있습니다. 다시 되돌리기를 눌러 주세요: ${out.items.filter((x) => x.error && x.status === 'done').slice(0, 3).map((x) => `${x.label} ${x.error}`).join(' / ')}` : undefined);
    } catch (e) {
      setErr(`되돌리지 못했습니다: ${friendlyError(e)}`);
    } finally {
      setProgress(undefined);
    }
  };

  const download = async (): Promise<void> => {
    const p = runPlan || plan;
    if (!p) return;
    const buf = await sheetBook(RESULT_HEADERS, resultRows(p, run), '학생 계정');
    saveBlob(new Blob([buf], { type: XLSX_TYPE }), `${year}학년도 학생 계정${run ? ' 결과' : ' 미리 보기'}.xlsx`);
  };

  const shown = plan ? plan.students.filter((s) => filter === 'all' || s.action === filter).sort((a, b) => a.grade - b.grade || a.cls - b.cls || a.num - b.num) : [];
  const trialOptions = plan ? plan.students.filter((s) => s.action === 'rename' || s.action === 'create').map((s) => ({ key: s.id, text: `${s.id} ${s.name} (${s.action === 'rename' ? '주소 바꾸기' : '새로 만들기'})` })) : [];

  const pickCell = (s: ISaStudent): React.ReactNode => {
    if (s.action !== 'unmatched' && s.action !== 'conflict' && !manual[s.id]) return null;
    const opts = [{ key: '', text: '자동' }, { key: 'new', text: '새 계정 만들기' }, { key: 'skip', text: '하지 않음' }].concat(
      (s.candidates || []).map((d) => ({ key: d.id, text: `${d.displayName} (${d.userPrincipalName})` }))
    );
    return (
      <AppComboBox
        options={opts}
        selectedKey={manual[s.id] || ''}
        onChange={(_, o) => setManual((m) => ({ ...m, [s.id]: o ? String(o.key) : '' }))}
        styles={{ root: { minWidth: 220 } }}
      />
    );
  };

  return (
    <div>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        새 학년도 학생 명단을 올리면 신입생 계정 만들기, 재학생 계정 주소 바꾸기(예: 26_10101 → 27_20101), 반 그룹 넣고 빼기를 한 번에 합니다. 계정을 지우고 새로 만드는 것이 아니라 같은 계정의 주소만 바뀌어 메일·OneDrive·Teams 기록은 그대로이고, 옛 주소는 별칭으로 남습니다. 다만 학생 OneDrive 주소가 바뀌어 예전에 공유한 링크는 끊기고, 반영에 몇 시간 걸릴 수 있어 방학 중에 하는 것이 좋습니다.
      </p>
      {test && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginBottom: 8 } }}>
          테스트 주소에서는 학생 계정·그룹을 실제로 바꾸지 않습니다. 미리 보기는 실제 자료로 만들고, 바꾸기는 &apos;시험(바꾸지 않음)&apos;으로만 기록합니다.
        </MessageBar>
      )}

      <h4>1. 새 학년도 학생 명단</h4>
      <div style={{ display: 'flex', gap: 8, alignItems: 'flex-end', flexWrap: 'wrap' }}>
        <Dropdown label="학년도" selectedKey={year} options={[year - 1, year, year + 1].filter((v, i, a) => a.indexOf(v) === i).map((y) => ({ key: y, text: `${y}학년도` }))} onChange={(_, o) => o && setYear(Number(o.key))} styles={{ root: { width: 140 } }} />
        <DefaultButton iconProps={{ iconName: 'Upload' }} text={file ? '다른 명단 올리기' : '학생 명단 엑셀 올리기'} onClick={() => inputRef.current && inputRef.current.click()} disabled={!!progress} />
        {file && (
          <span>
            📄 {file.name} · {file.list.length}명
          </span>
        )}
      </div>
      <input
        ref={inputRef}
        type="file"
        accept=".xlsx,.xlsm"
        style={{ display: 'none' }}
        onChange={(e) => {
          const f = e.target.files && e.target.files[0];
          e.target.value = '';
          if (f) addFile(f).catch(() => undefined);
        }}
      />
      <p className={styles.muted}>
        학번(또는 학년·반·번호)·이름 열이 있어야 합니다. 재학생은 &apos;지난 학번&apos;이나 &apos;지난 계정&apos; 열이 있으면 그것으로 지난해 계정을 찾고, 없으면 &apos;계정&apos; 열(지금 계정)이나 지난해 한 학년 아래 같은 이름(한 명일 때만)으로 찾습니다.
      </p>
      {prevCols && !prevCols.id && !prevCols.mail && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline>
          &apos;지난 학번&apos;·&apos;지난 계정&apos; 열이 없어 이름으로 찾습니다. 같은 이름 학생은 아래에서 직접 골라야 할 수 있습니다.
        </MessageBar>
      )}
      {file && rosterLooksNew(file.list, data.students) && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline styles={{ root: { marginTop: 8 } }}>
          앱 명단이 이미 이 명단으로 바뀌어 있습니다(새 학년도 바꾸기를 먼저 한 경우). 이때는 &apos;지난 학번&apos;이나 &apos;지난 계정&apos; 열이 있어야 재학생 계정을 정확히 찾습니다.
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
          <h4>2. 학교 계정 읽고 미리 보기</h4>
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

      {plan && counts && src && (
        <>
          <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', marginTop: 10 }}>
            <TextField label="계정 도메인" value={domain} onChange={(_, v) => setDomain(v || '')} styles={{ root: { width: 220 } }} />
            <Dropdown
              label="새 계정 표시 이름"
              selectedKey={nameFormat}
              options={[
                { key: 'name', text: '이름만 (홍길동)' },
                { key: 'idName', text: '학번 이름 (10101 홍길동)' }
              ]}
              onChange={(_, o) => o && setNameFormat(o.key as NameFormat)}
              styles={{ root: { width: 220 } }}
            />
          </div>
          <p>
            새 주소 예: <code>{plan.students[0] ? plan.students[0].toUpn : ''}</code> · 🆕 새로 만들기 <b>{counts.create}</b> · ✏️ 주소 바꾸기 <b>{counts.rename}</b> · ✔ 그대로 {counts.keep} · ❓ 못 찾음{' '}
            <b className={counts.unmatched ? styles.badText : ''}>{counts.unmatched}</b> · ⚠ 확인 필요 <b className={counts.conflict ? styles.badText : ''}>{counts.conflict}</b> · 반 그룹 넣기 {counts.groupAdd} · 빼기 {counts.groupRemove}
          </p>
          {plan.students.some((s) => s.disabled) && (
            <MessageBar messageBarType={MessageBarType.warning}>로그인이 막힌(사용 안 함) 계정이 {plan.students.filter((s) => s.disabled).length}개 있습니다. 주소는 바꾸지만 로그인은 막힌 그대로입니다.</MessageBar>
          )}

          <h4>반 그룹</h4>
          <div className={styles.tableWrap}>
            <table className={styles.table}>
              <thead>
                <tr>
                  <th>반</th>
                  <th>그룹</th>
                  <th>넣기</th>
                  <th>빼기</th>
                </tr>
              </thead>
              <tbody>
                {classKeys.map((k) => {
                  const [g, c] = k.split('-').map(Number);
                  const op = plan.groups.find((x) => x.grade === g && x.cls === c);
                  const issue = plan.groupIssues.find((x) => x.grade === g && x.cls === c);
                  const cands = matchGroups(src.groups)[k] || [];
                  const opts = [{ key: '', text: '(그룹 작업 안 함)' }].concat((cands.length ? cands : src.groups).map((x) => ({ key: x.id, text: x.displayName })));
                  return (
                    <tr key={k}>
                      <td>
                        {g}학년 {c}반
                      </td>
                      <td>
                        <AppComboBox options={opts} selectedKey={groupPick[k] || ''} onChange={(_, o) => setGroupPick((p) => ({ ...p, [k]: o ? String(o.key) : '' }))} styles={{ root: { minWidth: 200 } }} />
                        {issue && !(cands.length > 1 && !groupPick[k]) && <div className={styles.badText}>{issue.text}</div>}
                        {cands.length > 1 && !groupPick[k] && <div className={styles.badText}>이 반 이름의 그룹이 {cands.length}개라 골라 주세요.</div>}
                      </td>
                      <td>{op ? op.add.length : 0}</td>
                      <td>{op ? op.remove.length : 0}</td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
          <p className={styles.muted}>그룹 안의 선생님 등 학생 계정 모양(숫자로 시작)이 아닌 회원은 건드리지 않습니다. 새 명단에 없는 학년의 그룹도 건드리지 않습니다.</p>

          <h4>학생</h4>
          <Segment
            items={[
              { key: 'all' as const, text: `전체 ${plan.students.length}` },
              { key: 'conflict' as const, text: `⚠ 확인 ${counts.conflict}` },
              { key: 'unmatched' as const, text: `❓ 못 찾음 ${counts.unmatched}` },
              { key: 'create' as const, text: `🆕 새로 ${counts.create}` },
              { key: 'rename' as const, text: `✏️ 바꾸기 ${counts.rename}` },
              { key: 'keep' as const, text: `✔ 그대로 ${counts.keep}` }
            ]}
            value={filter}
            onChange={(v) => setFilter(v as SaAction | 'all')}
          />
          <div className={styles.tableWrap} style={{ maxHeight: 420, overflow: 'auto', marginTop: 6 }}>
            <table className={styles.table}>
              <thead>
                <tr>
                  <th>학번</th>
                  <th>이름</th>
                  <th>할 일</th>
                  <th>지금 계정</th>
                  <th>새 계정</th>
                  <th>설명</th>
                  <th>직접 고르기</th>
                </tr>
              </thead>
              <tbody>
                {shown.slice(0, 500).map((s) => (
                  <tr key={s.id}>
                    <td>{s.id}</td>
                    <td style={{ whiteSpace: 'nowrap' }}>{s.name}</td>
                    <td style={{ whiteSpace: 'nowrap' }}>{ACTION_LABEL[s.action]}</td>
                    <td style={{ whiteSpace: 'nowrap' }}>{s.fromUpn || ''}</td>
                    <td style={{ whiteSpace: 'nowrap' }}>{s.action === 'unmatched' || s.action === 'conflict' ? '' : s.toUpn}</td>
                    <td>{s.why || s.how || ''}</td>
                    <td>{pickCell(s)}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          {shown.length > 500 && <p className={styles.muted}>500명까지만 보입니다. 전체는 미리 보기 엑셀로 받아 보세요.</p>}
          <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', marginTop: 6 }}>
            <Checkbox label="못 찾은 2·3학년 학생도 새 계정 만들기(전입생)" checked={createUnmatched} onChange={(_, v) => setCreateUnmatched(!!v)} />
            <DefaultButton iconProps={{ iconName: 'Download' }} text="미리 보기 엑셀 받기" onClick={() => download().catch(() => undefined)} />
          </div>
          {plan.leaving.length > 0 && (
            <details style={{ marginTop: 8 }}>
              <summary>새 명단에 없는 학생 계정 {plan.leaving.length}개(졸업·전출 예상, 지우지 않음)</summary>
              <p className={styles.muted}>앱은 이 계정을 지우거나 막지 않습니다. 반 그룹에서는 빠집니다. 정리는 관리 센터에서 해 주세요.</p>
              <div>{plan.leaving.slice(0, 300).map((l) => `${l.displayName}(${l.upn})`).join(', ')}</div>
            </details>
          )}

          <h4>3. 라이선스·비밀번호</h4>
          <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', alignItems: 'flex-end' }}>
            <Dropdown
              label="새 계정 라이선스"
              selectedKey={skuId}
              options={[{ key: '', text: '넣지 않음' }].concat(src.skus.map((s) => ({ key: s.skuId, text: skuLabel(s) })))}
              onChange={(_, o) => o && setSkuId(String(o.key))}
              styles={{ root: { minWidth: 280 } }}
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
              styles={{ root: { width: 240 } }}
            />
          </div>
          {src.skus.length === 0 && <p className={styles.badText}>라이선스 목록을 읽지 못했습니다. 새 계정은 라이선스 없이 만들어집니다(관리 센터에서 넣을 수 있음).</p>}
          <Checkbox
            styles={{ root: { marginTop: 8 } }}
            label={`주소 바꾸는 재학생 ${counts.rename}명의 비밀번호도 대표 비밀번호로 초기화하기`}
            checked={resetPassword}
            onChange={(_, v) => setResetPassword(!!v)}
          />
          <p className={styles.muted}>
            신입생 계정과 (고른 경우) 재학생 계정에 같은 대표 비밀번호를 넣고, 학생이 처음 로그인할 때 스스로 바꾸게 합니다. 대표 비밀번호는 어디에도 저장하지 않으니 바꿀 때마다 입력해 주세요. 8자 이상, 대문자·소문자·숫자·기호 중 3가지 이상.
          </p>

          <h4>4. 바꾸기</h4>
          <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', alignItems: 'flex-end' }}>
            <AppComboBox
              label="먼저 해 볼 학생"
              options={trialOptions}
              selectedKey={trialId}
              onChange={(_, o) => setTrialId(o ? String(o.key) : '')}
              styles={{ root: { minWidth: 280 } }}
            />
            <DefaultButton text="한 명만 먼저 바꾸기" disabled={!trialId || !!progress || !!busy} onClick={() => doRun(true).catch(() => undefined)} />
            <PrimaryButton text="모두 바꾸기" disabled={!!progress || !!busy || (!counts.create && !counts.rename && !counts.groupAdd && !counts.groupRemove)} onClick={() => doRun(false).catch(() => undefined)} />
          </div>
          <p className={styles.muted}>한 명만 먼저 바꾼 뒤 그 학생이 새 주소로 로그인되는지, 메일이 옛 주소로도 오는지 확인하고 모두 바꾸기를 누르는 것을 권합니다. 못 찾음·확인 필요 학생은 건너뜁니다.</p>
        </>
      )}

      {progress && <ProgressIndicator label={`바꾸는 중… ${progress.done}/${progress.total}`} description={`${progress.text} · 창을 닫지 마세요`} percentComplete={progress.total ? progress.done / progress.total : undefined} />}

      {run && (
        <>
          <h4>결과</h4>
          <MessageBar messageBarType={run.status === 'done' ? MessageBarType.success : MessageBarType.warning} isMultiline>
            {run.test ? '시험(바꾸지 않음): ' : ''}
            완료 {run.items.filter((x) => x.status === 'done').length} · 실패 {run.items.filter((x) => x.status === 'failed').length} · 건너뜀 {run.items.filter((x) => x.status === 'skipped').length}
            {run.test ? ` · 시험 ${run.items.filter((x) => x.status === 'simulated').length}` : ''}
          </MessageBar>
          {run.items.filter((x) => x.status === 'failed' || x.status === 'skipped' || x.note).slice(0, 50).map((x, i) => (
            <div key={i} className={x.status === 'failed' ? styles.badText : styles.muted}>
              {x.label}: {x.error || x.note}
            </div>
          ))}
          <DefaultButton styles={{ root: { marginTop: 6 } }} iconProps={{ iconName: 'Download' }} text="결과 엑셀 받기(담임 배부용, 비밀번호 없음)" onClick={() => download().catch(() => undefined)} />
        </>
      )}

      {history && history.runs.length > 0 && (
        <>
          <h4>바꾼 기록</h4>
          <div className={styles.tableWrap}>
            <table className={styles.table}>
              <thead>
                <tr>
                  <th>언제</th>
                  <th>누가</th>
                  <th>무엇</th>
                  <th>상태</th>
                  <th />
                </tr>
              </thead>
              <tbody>
                {history.runs.map((r) => (
                  <tr key={r.at}>
                    <td>{new Date(r.at).toLocaleString()}</td>
                    <td>{r.byName || r.by}</td>
                    <td>
                      {r.year}학년도{r.trial ? ' · 한 명 먼저' : ''}
                      {r.test ? ' · 시험' : ''} · 주소 {r.items.filter((x) => x.kind === 'rename').length} · 만들기 {r.items.filter((x) => x.kind === 'create').length} · 그룹 {r.items.filter((x) => x.kind === 'groupAdd' || x.kind === 'groupRemove').length}
                    </td>
                    <td>{r.rolledBackAt ? '되돌림' : r.status === 'running' ? '진행 중(끝나지 않음)' : r.status === 'done' ? '끝남' : '일부 실패'}</td>
                    <td>{rbTarget && rbTarget.at === r.at && <DefaultButton text="되돌리기" disabled={!!progress} onClick={() => doRollback(r).catch(() => undefined)} />}</td>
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
