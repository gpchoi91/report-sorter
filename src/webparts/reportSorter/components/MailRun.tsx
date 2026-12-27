import * as React from 'react';
import { DefaultButton, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { Graph, friendlyError } from '../services/graph';
import { IAppData } from '../services/config';
import { audit } from '../services/audit';
import { isTestEnv } from '../services/env';
import {
  IMailOp,
  IMailOpResult,
  IMailRunRec,
  IRunnerConfig,
  NEW_ACCOUNT_WAIT,
  canCreate,
  canDrop,
  combineRecs,
  creatingGroups,
  failedOps,
  groupAllowed,
  normalizeOps,
  stateText,
  summarize,
  undoOps
} from '../services/exoRunner';
import { loadRunLog, loadRunnerConfig, refreshRun, runMailOps, unfinishedRuns } from '../services/exoRunnerStore';
import { ConfirmRun, ScriptBox, Upn } from './M365Parts';
import { useLeaveGuard } from './useLeaveGuard';

/** 실행기 설정 읽기(없으면 undefined, 읽는 중이면 loading) */
export function useRunnerConfig(graph: Graph, app: Pick<IAppData, 'settingsLoc'>): { cfg?: IRunnerConfig; loading: boolean; error?: string } {
  const [state, setState] = React.useState<{ cfg?: IRunnerConfig; loading: boolean; error?: string }>({ loading: true });
  React.useEffect(() => {
    let alive = true;
    loadRunnerConfig(graph, app.settingsLoc)
      .then((cfg) => alive && setState({ cfg, loading: false }))
      .catch((e) => alive && setState({ loading: false, error: friendlyError(e) }));
    return () => {
      alive = false;
    };
  }, [graph, app.settingsLoc]);
  return state;
}

/**
 * 끝나지 않은 메일 그룹 실행 알림(E-17): 여러 묶음으로 나눈 실행에서 화면을 닫으면 남은 묶음이 시작되지 않아
 * 반만 반영된 채 남는다. 관리센터를 열 때 한 줄로 알려 이어서 하게 한다(실행기 기록을 못 읽으면 아무것도 안 그림)
 */
export function UnfinishedMailRuns(p: { graph: Graph; app: Pick<IAppData, 'settingsLoc'> }): React.ReactElement {
  const [list, setList] = React.useState<IMailRunRec[]>([]);
  React.useEffect(() => {
    let alive = true;
    loadRunnerConfig(p.graph, p.app.settingsLoc)
      .then((cfg) => (cfg ? loadRunLog(p.graph, p.app.settingsLoc) : undefined))
      .then((log) => alive && log && setList(unfinishedRuns(log)))
      .catch(() => undefined);
    return () => {
      alive = false;
    };
  }, [p.graph, p.app.settingsLoc]);
  if (!list.length) return <></>;
  return (
    <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { margin: '6px 0' }, text: { wordBreak: 'keep-all' } }}>
      끝나지 않은 메일 그룹 실행이 {list.length}건 있습니다(남은 묶음을 시작하지 않아 일부만 반영됨):{' '}
      {list
        .slice(0, 3)
        .map((r) => `${r.title}(${r.at.slice(0, 10)} ${r.by})`)
        .join(', ')}
      {list.length > 3 ? ` 외 ${list.length - 3}건` : ''}. ⚙️ 관리 › 실행기 자동 작업 › 실행 기록에서 &apos;남은 것 이어서 하기&apos;를 눌러 주세요.
    </MessageBar>
  );
}

/** 이 화면(웹 버전)에서 실행기를 쓸 수 있는지: Azure 권한 동의를 받을 수 있어야 함 */
export const runnerUsable = (graph: Graph, cfg?: IRunnerConfig): boolean => !!cfg && graph.canAskScopes;

/** 요약 글: 바꿈 3 · 이미 1 · 실패 1 */
export function summaryText(rec: Pick<IMailRunRec, 'ops' | 'results'>): string {
  const s = summarize(rec);
  const parts: string[] = [];
  if (s.ok) parts.push(`바꿈 ${s.ok}`);
  if (s.already) parts.push(`이미 되어 있음 ${s.already}`);
  if (s.dry) parts.push(`시험 ${s.dry}`);
  if (s.fail) parts.push(`실패 ${s.fail}`);
  if (s.skipped) parts.push(`건너뜀 ${s.skipped}`);
  if (s.pending) parts.push(`기다리는 중 ${s.pending}`);
  return parts.join(' · ');
}

/** 건별 표(그룹·계정·넣기/빼기·결과) */
export function MailOpsTable(p: { ops: IMailOp[]; results?: IMailOpResult[]; max?: number }): React.ReactElement {
  const [all, setAll] = React.useState(false);
  const by: { [i: number]: IMailOpResult } = {};
  (p.results || []).forEach((r) => (by[r.i] = r));
  const max = p.max || 8;
  // 실패한 건을 먼저(많을 때 바로 보이게)
  const idx = p.ops.map((_, i) => i).sort((a, b) => Number(!by[a] || by[a].r !== 'fail') - Number(!by[b] || by[b].r !== 'fail') || a - b);
  const shown = all ? idx : idx.slice(0, max);
  return (
    <div className={styles.tableWrap} style={{ marginTop: 6 }}>
      <table className={styles.table}>
        <thead>
          <tr>
            <th>메일 그룹</th>
            <th>MS 계정</th>
            <th>할 일</th>
            {p.results && <th>결과</th>}
          </tr>
        </thead>
        <tbody>
          {shown.map((i) => {
            const o = p.ops[i];
            const r = by[i];
            return (
              <tr key={i}>
                <td className={styles.mcMail}>
                  {o.gName && o.gName !== o.g ? (
                    <>
                      {o.gName}
                      <div className={styles.muted} style={{ fontSize: 12 }}>
                        <Upn v={o.g} />
                      </div>
                    </>
                  ) : (
                    <Upn v={o.g} />
                  )}
                </td>
                <td className={styles.mcMail}>
                  {o.name && <div>{o.name}</div>}
                  <div className={o.name ? styles.muted : undefined} style={o.name ? { fontSize: 12 } : undefined}>
                    <Upn v={o.m} />
                  </div>
                </td>
                <td style={{ whiteSpace: 'nowrap' }}>{o.op === 'add' ? '넣기' : o.op === 'remove' ? '빼기' : o.op === 'create' ? '그룹 만들기(소유자)' : o.op === 'drop' ? '그룹 지우기(되살릴 수 없음)' : '그룹 지우기'}</td>
                {p.results && (
                  <td style={{ wordBreak: 'keep-all' }} className={r && (r.r === 'fail' || r.r === 'skipped') ? styles.badText : undefined}>
                    {stateText(r)}
                  </td>
                )}
              </tr>
            );
          })}
        </tbody>
      </table>
      {idx.length > max && <DefaultButton style={{ marginTop: 4 }} text={all ? '접기' : `모두 보기 (${idx.length}건)`} onClick={() => setAll(!all)} />}
    </div>
  );
}

interface IBoxProps {
  graph: Graph;
  app: Pick<IAppData, 'settingsLoc' | 'me'>;
  /** 실행기로 바꿀 건(순수 메일 그룹만) */
  ops: IMailOp[];
  /** 기록에 남길 출처(학생 계정 전환·간편 관리센터·학적변동 계정) */
  source: string;
  /** 기록 제목 */
  title: string;
  /** 관리자·담당자 메일(설정·기록 파일을 다른 분이 고쳤는지 확인) */
  allowed?: string[];
  /** 실행기를 못 쓸 때(또는 직접 하고 싶을 때) 보여 줄 PowerShell 명령 */
  script?: string;
  scriptTitle?: string;
  /** 명령 파일 받기처럼 따로 있는 대안(있으면 script 대신) */
  fallback?: React.ReactNode;
  /** 실행기로 못 하는 건(메일 사용 보안 그룹 등)이 있다는 알림 */
  leftover?: string;
  disabled?: boolean;
  /** 화면이 열리자마자 실행(학적변동 계정 만들기 직후) */
  autoStart?: boolean;
  /** 확인 창 없이 실행(한 건짜리) */
  noConfirm?: boolean;
  /** 한 건짜리: 제목·표 없이 단추와 결과만 */
  compact?: boolean;
  onStarted?: () => void;
  /** 실행 중 알림(다른 탭으로 못 가게 할 때) */
  onBusy?: (busy: boolean) => void;
  onDone?: (rec: IMailRunRec) => void;
  /** 상자 제목(기본 '메일 그룹 회원 바꾸기') */
  heading?: string;
  /** 실행 단추 글(기본 '앱에서 바로 바꾸기 (N건)') */
  runText?: string;
  /** 실행 확인 창 설명(기본: 넣기·빼기 안내) */
  confirmLines?: string[];
}

const errText = (e: unknown): string => friendlyError(e);

/**
 * 메일 그룹 회원 바꾸기 상자(1.91.0): 실행기가 설정돼 있으면 '앱에서 바로 바꾸기' 단추,
 * 아니면 예전처럼 PowerShell 명령. 결과·실패한 것만 다시·되돌리기를 그 자리에서.
 */
export function MailRunBox(p: IBoxProps): React.ReactElement | null {
  const { cfg, loading } = useRunnerConfig(p.graph, p.app);
  const usable = runnerUsable(p.graph, cfg);
  const [busy, setBusy] = React.useState<string | undefined>();
  const [ask, setAsk] = React.useState<'run' | 'retry' | 'undo' | undefined>();
  /** 이 상자에서 한 기록(처음 + 실패한 것만 다시…) */
  const [recs, setRecs] = React.useState<IMailRunRec[]>([]);
  const [undoRec, setUndoRec] = React.useState<IMailRunRec | undefined>();
  /** 아직 끝나지 않은 기록(결과 다시 읽기) */
  const [pendingRec, setPendingRec] = React.useState<{ rec: IMailRunRec; resumable?: boolean } | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  const [warn, setWarn] = React.useState<string[]>([]);
  const lock = React.useRef(false);
  const started = React.useRef(false);
  const all = React.useMemo(() => normalizeOps(p.ops), [p.ops]);
  // 실행기가 맡는 그룹 모양(예: 110@)에 맞는 것만. 나머지는 명령으로
  // 그룹 만들기(1.95.0): 실행기 v5부터. 만드는 그룹에 넣는 건은 그 그룹을 함께 만들 때만
  const creating = React.useMemo(() => creatingGroups(all), [all]);
  const ops = React.useMemo(
    () => all.filter((o) => (o.op === 'drop' ? canDrop(cfg) : o.op === 'create' || o.op === 'delete' ? canCreate(cfg) : groupAllowed(cfg, o.g) || (canCreate(cfg) && !!creating[o.g.toLowerCase()]))),
    [all, cfg, creating]
  );
  const outside = all.length - ops.length;
  const needUpgrade = !!cfg && ((Object.keys(creating).length > 0 && !canCreate(cfg)) || (all.some((o) => o.op === 'drop') && !canDrop(cfg)));
  // 실행 중 창을 닫으면 결과를 못 받고(묶음이 여럿이면 남은 묶음이 시작되지 않음)
  useLeaveGuard(busy ? 'busy' : !!pendingRec && 'dirty', 'mailRun', '메일 그룹을 바꾼 결과를 아직 다 받지 못했습니다. 나가면 이 화면에서 되돌리거나 이어서 할 수 없습니다(실행 기록에는 남음). 그래도 나갈까요?');
  const onBusy = p.onBusy;
  // 결과를 아직 다 받지 못한 기록이 있을 때도 '바쁨'(그동안 상자를 새로 만들면 되돌리기 정보가 사라짐)
  React.useEffect(() => {
    if (onBusy) onBusy(!!busy || !!pendingRec);
  }, [!!busy, !!pendingRec]);
  React.useEffect(
    () => () => {
      if (onBusy) onBusy(false);
    },
    []
  );
  const me = { by: p.app.me.displayName, email: (p.app.me.mail || p.app.me.userPrincipalName || '').toLowerCase() };

  const put = (rec: IMailRunRec, isUndo: boolean): void => {
    if (isUndo) setUndoRec(rec);
    else setRecs((prev) => (prev.some((r) => r.id === rec.id) ? prev.map((r) => (r.id === rec.id ? rec : r)) : prev.concat([rec])));
  };
  const finish = (rec: IMailRunRec): void => {
    if (!p.onDone) return;
    try {
      p.onDone(rec);
    } catch {
      // 화면 쪽 후속 처리 오류는 결과 표시를 막지 않는다
    }
  };

  const run = async (list: IMailOp[], kind: 'run' | 'retry' | 'undo'): Promise<void> => {
    if (lock.current || !cfg || !list.length) return;
    lock.current = true;
    setAsk(undefined);
    setErr(undefined);
    setWarn([]);
    setBusy('Azure 권한을 확인하는 중… (처음이면 동의 창이 뜹니다)');
    if (p.onStarted) p.onStarted();
    try {
      const out = await runMailOps(
        p.graph,
        p.app.settingsLoc,
        cfg,
        list,
        {
          ...me,
          source: kind === 'undo' ? `${p.source} 되돌리기` : p.source,
          title: (kind === 'undo' ? `되돌리기: ${p.title}` : kind === 'retry' ? `다시: ${p.title}` : p.title).slice(0, 160),
          undoOf: kind === 'undo' ? recs.map((r) => r.id) : undefined,
          retryOf: kind === 'retry' && recs.length ? recs[0].id : undefined
        },
        { allowed: p.allowed, onTick: (t) => setBusy(t) }
      );
      put(out.rec, kind === 'undo');
      setPendingRec(out.pending ? { rec: out.rec, resumable: out.resumable } : undefined);
      setWarn(out.warnings);
      audit('m365', kind === 'undo' ? '메일 그룹 자동 실행 되돌리기' : '메일 그룹 자동 실행', list.length, p.source);
      if (!out.pending) finish(out.rec);
    } catch (e) {
      setErr(errText(e));
    } finally {
      // eslint-disable-next-line require-atomic-updates
      lock.current = false;
      setBusy(undefined);
    }
  };

  const reread = async (resume: boolean): Promise<void> => {
    if (lock.current || !cfg || !pendingRec) return;
    lock.current = true;
    setErr(undefined);
    setBusy('결과를 다시 읽는 중…');
    try {
      const out = await refreshRun(p.graph, p.app.settingsLoc, cfg, pendingRec.rec, { allowed: p.allowed, resume, onTick: (t) => setBusy(t) });
      const isUndo = !!pendingRec.rec.undoOf;
      put(out.rec, isUndo);
      setPendingRec(out.pending ? { rec: out.rec, resumable: out.resumable } : undefined);
      setWarn(out.warnings);
      if (!out.pending) finish(out.rec);
    } catch (e) {
      setErr(errText(e));
    } finally {
      // eslint-disable-next-line require-atomic-updates
      lock.current = false;
      setBusy(undefined);
    }
  };

  React.useEffect(() => {
    if (p.autoStart && usable && !started.current && ops.length && !p.disabled) {
      started.current = true;
      run(ops, 'run').catch(() => undefined);
    }
  }, [p.autoStart, usable, ops.length]);

  if (!all.length && !p.script && !p.fallback) return null;
  const comb = recs.length ? combineRecs(recs) : undefined;
  const rec = comb ? { ops: comb.ops, results: comb.results } : undefined;
  const last = recs.length ? recs[recs.length - 1] : undefined;
  const s = rec ? summarize(rec) : undefined;
  const pending = !!pendingRec;
  const undoList =
    comb && last && !last.simulated && !undoRec ? undoOps({ ops: comb.ops, results: comb.ops.map((_, i) => ({ i, r: comb.changed[i] ? ('ok' as const) : ('already' as const) })) }) : [];
  const retryList = rec && !undoRec ? failedOps(rec) : [];
  const fallback = p.fallback || (p.script ? <ScriptBox title={p.scriptTitle || '메일 그룹 회원 바꾸기(PowerShell)'} script={p.script} /> : null);
  const compact = !!p.compact && ops.length === 1;
  const btn = { root: { minHeight: 32 } };

  return (
    <div className={compact ? undefined : styles.mcScript} style={compact ? { marginTop: 6 } : { background: 'var(--rs-card)' }}>
      {!compact && (
        <b style={{ wordBreak: 'keep-all' }}>
          📬 {p.heading || '메일 그룹 회원 바꾸기'}
          {Object.keys(creating).length ? (all.length > 1 ? ` (처음 회원 ${all.length - 1}명)` : '') : all.length ? ` (${all.length}건)` : ''}
        </b>
      )}
      {!compact && ops.length > 0 && <MailOpsTable ops={rec ? rec.ops : ops} results={rec ? rec.results : undefined} />}
      {p.leftover && <div className={styles.mcWarn}>⚠ {p.leftover}</div>}
      {!loading && usable && needUpgrade && (
        <div className={styles.mcWarn}>
          ⚠ 실행기가 예전 버전이라 메일 그룹을 {all.some((o) => o.op === 'drop') ? '지우지' : '만들지'} 못합니다. 구독 소유자가 &apos;⚙️ 관리 › 실행기 자동 작업&apos;에서 &apos;실행기 다시 설정하기&apos;를 한 번 누르면 앱에서 바로 할 수 있습니다. 지금은 아래 명령으로 해 주세요.
        </div>
      )}
      {!loading && usable && outside > 0 && !needUpgrade && (
        <div className={styles.mcWarn}>⚠ {outside}건은 자동 실행기가 바꿔도 되는 그룹(반 그룹 모양·관리에서 허용한 그룹)이 아니라서 아래 안내대로 직접 바꿔 주세요.</div>
      )}

      {loading && <Spinner size={SpinnerSize.small} label="자동 실행기 설정을 확인하는 중…" labelPosition="right" style={{ justifyContent: 'flex-start', marginTop: 6 }} />}

      {!loading && usable && ops.length > 0 && (
        <>
          {!rec && !busy && (
            <div style={{ marginTop: 8, display: 'flex', gap: 8, flexWrap: 'wrap', alignItems: 'center' }}>
              <PrimaryButton
                styles={btn}
                text={p.runText || (compact ? (ops[0].op === 'add' ? '앱에서 바로 넣기' : '앱에서 바로 빼기') : `앱에서 바로 바꾸기 (${ops.length}건)`)}
                disabled={!!busy || p.disabled}
                onClick={() => (p.noConfirm ? run(ops, 'run') : setAsk('run'))}
              />
              {isTestEnv() && <span className={styles.muted}>테스트 주소: 바꾸지 않고 시험 기록만 남깁니다.</span>}
            </div>
          )}
          {busy && <Spinner size={SpinnerSize.small} label={busy} labelPosition="right" style={{ justifyContent: 'flex-start', marginTop: 8 }} />}
          {err && (
            <MessageBar messageBarType={MessageBarType.error} isMultiline styles={{ root: { marginTop: 8 } }}>
              앱에서 바꾸지 못했습니다. 아래 안내대로 직접 바꿔 주세요.
              <details>
                <summary>자세한 오류</summary>
                {err}
              </details>
            </MessageBar>
          )}
          {rec && s && last && (
            <MessageBar
              messageBarType={pending ? MessageBarType.info : s.fail || s.skipped ? MessageBarType.warning : MessageBarType.success}
              isMultiline
              styles={{ root: { marginTop: 8 } }}
            >
              {pending
                ? `아직 끝나지 않았습니다(${summaryText(rec)}). Azure에서 계속 실행됩니다. 잠시 뒤 '결과 다시 읽기'를 눌러 주세요.`
                : `${last.simulated ? '시험으로 기록했습니다(테스트 주소). ' : s.fail || s.skipped ? '끝났지만 실패가 있습니다. ' : '끝났습니다. '}${summaryText(rec)}`}
              {!pending && compact && (s.fail > 0 || s.skipped > 0) && (
                <div>
                  {rec.results
                    .filter((x) => x.r === 'fail' || x.r === 'skipped')
                    .slice(0, 3)
                    .map((x) => (
                      <div key={x.i}>{stateText(x)}</div>
                    ))}
                </div>
              )}
              {!pending && last.error && (
                <details>
                  <summary>자세한 오류</summary>
                  {last.error}
                </details>
              )}
              {!pending && rec.results.some((x) => x.r === 'fail' && /couldn.?t be found|could not be found|couldn.?t find|ManagementObjectNotFound/i.test(x.e || '')) && <div>{NEW_ACCOUNT_WAIT}</div>}
            </MessageBar>
          )}
          {undoRec && !(pending && pendingRec && pendingRec.rec.id === undoRec.id) && (
            <MessageBar messageBarType={summarize(undoRec).fail ? MessageBarType.warning : MessageBarType.success} isMultiline styles={{ root: { marginTop: 8 } }}>
              되돌렸습니다: {summaryText(undoRec)}
              {summarize(undoRec).fail ? ' — 실패한 건은 관리 › 실행기 자동 작업 › 실행 기록에서 확인해 주세요.' : ''}
            </MessageBar>
          )}
          {warn.map((w, i) => (
            <div key={i} className={styles.mcWarn}>
              ⚠ {w}
            </div>
          ))}
          {pending && !busy && pendingRec && (
            <div style={{ marginTop: 8, display: 'flex', gap: 8, flexWrap: 'wrap' }}>
              <PrimaryButton styles={btn} text="결과 다시 읽기" onClick={() => reread(false).catch(() => undefined)} />
              {pendingRec.resumable && <DefaultButton styles={btn} text="남은 것 이어서 하기" onClick={() => reread(true).catch(() => undefined)} />}
            </div>
          )}
          {rec && !pending && !busy && (retryList.length > 0 || undoList.length > 0) && (
            <div style={{ marginTop: 8, display: 'flex', gap: 8, flexWrap: 'wrap' }}>
              {retryList.length > 0 && <PrimaryButton styles={btn} text={`실패한 것만 다시 (${retryList.length}건)`} disabled={p.disabled} onClick={() => setAsk('retry')} />}
              {undoList.length > 0 && <DefaultButton styles={btn} text={`되돌리기 (${undoList.length}건)`} disabled={p.disabled} onClick={() => setAsk('undo')} />}
            </div>
          )}
          {fallback && (err || outside > 0) && fallback}
          {fallback && !err && !outside && !compact && (
            <details style={{ marginTop: 8 }}>
              <summary>직접 바꾸는 방법</summary>
              {fallback}
            </details>
          )}
        </>
      )}

      {!loading && (!usable || !ops.length) && (
        <>
          {all.length > 0 && !usable && (
            <div className={styles.muted} style={{ marginTop: 6, wordBreak: 'keep-all' }}>
              {cfg
                ? '이 화면(SharePoint 페이지의 예전 웹 파트)에서는 자동 실행기를 쓸 수 없습니다. Teams 앱이나 앱 웹 주소로 열면 단추 하나로 바뀝니다. 지금은 아래 명령으로 바꿔 주세요.'
                : "관리자가 '⚙️ 관리 › 실행기 자동 작업'을 한 번 설정하면 앱에서 단추 하나로 바뀝니다. 지금은 아래 명령으로 바꿔 주세요."}
            </div>
          )}
          {fallback}
        </>
      )}

      {ask && (
        <ConfirmRun
          title={ask === 'undo' ? '메일 그룹 바꾼 것 되돌리기' : p.heading || '메일 그룹 회원 바꾸기'}
          lines={
            ask === 'undo'
              ? [
                  `이번에 실제로 바뀐 ${undoList.length}건을 반대로 되돌립니다(뺀 회원은 다시 넣고, 넣은 회원은 뺍니다${undoList.some((o) => o.op === 'delete') ? ', 만든 그룹은 지웁니다' : ''}).`,
                  '이미 그렇게 되어 있던 건은 건드리지 않습니다.'
                ]
              : (ask === 'run' || all.some((o) => o.op === 'drop')) && p.confirmLines
              ? p.confirmLines
              : [
                  `${ask === 'retry' ? retryList.length : ops.length}건을 지금 바꿉니다. 보통 1~3분(많으면 더) 걸리고, 끝나면 되돌릴 수 있습니다.`,
                  '넣기에 실패한 회원은 이번 작업에서 빼지도 않습니다(어느 그룹에도 없게 되지 않도록).'
                ]
          }
          okText={ask === 'undo' ? '되돌리기' : all.some((o) => o.op === 'drop') ? '지우기' : '바꾸기'}
          danger={ask === 'undo' || all.some((o) => o.op === 'drop')}
          onOk={() => run(ask === 'undo' ? undoList : ask === 'retry' ? retryList : ops, ask).catch(() => undefined)}
          onDismiss={() => setAsk(undefined)}
        />
      )}
    </div>
  );
}
