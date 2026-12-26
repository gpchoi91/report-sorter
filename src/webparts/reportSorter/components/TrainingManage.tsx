import * as React from 'react';
import { Checkbox, DefaultButton, MessageBar, MessageBarType, PrimaryButton, ProgressIndicator, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import { safeUrl } from '../services/safeUrl';
import styles from './ReportSorter.module.scss';
import { useStay } from './useStay';
import { useLeaveGuard } from './useLeaveGuard';
import { PagedRows } from './Pager';
import { friendlyError } from '../services/graph';
import { chatFailText, mayHaveArrived, maybeAskText } from '../services/limits';
import { IRoleStatus, roleStatus } from '../services/config';
import { isoDate } from '../services/dates';
import { audit } from '../services/audit';
import { saveBlob, safeFileName, XLSX_TYPE } from '../services/download';
import { loadExcelJS } from '../services/dutyBook';
import { buildZip } from '../services/zip';
import { dueLabel, pool } from '../services/circular';
import { CertStatus, ITrainDept, ITrainState, ITraining, ReviewFlag as TrainFlag, STATUS_LABEL, nameOnlyManagers, dday, deptManagers, isDeptManager, isExempt, isGone, isLate, isOverdue, isTarget, myDepts, needsAction, remindTargets, statusOf, submittedAt, trainingHtml, withManagers } from '../services/training';
import { Sheet, useSheetClose } from './Sheet';
import { useConfirm } from './Confirm';
import { ManagerPicker } from './ManagerPicker';
import { ICtx, IRow, lower, when, fmtSize, period, STATUS_ICON, StatusChip, registerable, Tag, userIdOf, rowsFor, HOLD_ICON, counts, ReasonSheet, showName, deptNameOf, writable, manageable, armReminders, rearmNote, todoRows } from './TrainingParts';
import { TrainingEditor } from './TrainingEditor';
import { RemindLog } from './RemindLog';
import { logStartDate, trainingRowMatch } from '../services/remindLog';
import { certHeldNote } from '../services/classFileLock';
import { ExternalLink, useExternalOpener } from './ExternalLink';

// ================================================================ 연수 관리(담당자)

/** 연수증 권한 맞추기를 마지막으로 해 본 때(연수 id → ms). 그 뒤 올라온 연수증도 잠기게 몇 분마다 다시 한다(R1F-16) */
const certLockTried: { [id: string]: number } = {};
const CERT_LOCK_EVERY = 5 * 60 * 1000;

/** 연수증 권한을 맞출 때가 됐는지(한 번도 안 했거나 몇 분 지남) */
export function certLockDue(id: string, now: number = Date.now()): boolean {
  const at = certLockTried[id];
  return at === undefined || now - at >= CERT_LOCK_EVERY;
}

/** 담당자를 바꾼 뒤에는 그 부서 연수를 다시 맞추게 표시를 지운다 */
function resetCertLock(ids: string[]): void {
  ids.forEach((id) => delete certLockTried[id]);
}

/** 연수증 권한 맞추기 실패 안내(R1U-13: 할 일을 늘 붙임) */
export function certLockFailText(error?: string, waiting?: boolean): string {
  // 권한 명단을 아직 믿을 수 없어 일부러 맞추지 않음(R2F-1): 실패가 아니라 기다림 안내
  if (waiting && error) return error;
  return `연수증 파일을 올린 분과 관리자·담당자만 보게 맞추지 못했습니다. 그동안은 이 연수 폴더의 연수증을 다른 선생님도 열 수 있습니다. ${error || 'SharePoint 사이트 소유자인 관리자가 이 연수를 한 번 열면 맞춰집니다.'}`.trim();
}

/**
 * 관리 탭을 열면 마감하지 않은 연수의 연수증 권한을 뒤에서 차례로 맞춘다(R1F-16: 상세를 열지 않은 연수·API로 낸 연수증도).
 * 사이트 소유자인 관리자만 되므로 관리자일 때만, 연수마다 몇 분에 한 번. 실패하면 첫 까닭을 돌려준다
 */
async function syncOpenCerts(ctx: ICtx, list: ITrainState[], alive: () => boolean): Promise<string | undefined> {
  let fail: string | undefined;
  for (const s of list) {
    if (!alive()) return undefined;
    if (s.t.closed || !s.t.folderId || !certLockDue(s.t.id)) continue;
    certLockTried[s.t.id] = Date.now();
    const r = await ctx.store.secureCerts(s.t).catch(() => undefined);
    if (r && !r.ok) {
      fail = certLockFailText(r.error, r.waiting);
      // 사이트 소유자가 아니면 다른 연수도 안 되므로 멈춘다
      break;
    }
  }
  return fail;
}

/** '다시 확인 필요' 표시(현황표 칸·범례가 같은 기호, R2U-7) */
export const RECHECK_ICON = '✔?';
/** '확인 보류' 기호(현황표 칸·범례·꼬리표가 같게, R3C-1. 선생님 화면과 같이 TrainingParts에 둠) */
export { HOLD_ICON };

/** 선생님×연수 현황표 칸 색: 낸 칸은 초록, 필수 미제출은 빨강, 다시 요청은 노랑 */
function cellClass(st: CertStatus, required: boolean): string {
  if (st === 'submitted' || st === 'ok') return styles.trCellOk;
  if (st === 'redo') return styles.trCellWarn;
  if (st === 'missing') return required ? styles.trCellBad : styles.trCellSoft;
  return styles.trCellSoft;
}

export function ManageTab({ ctx }: { ctx: ICtx }): React.ReactElement {
  // 숨긴 부서도 연수가 있으면 보인다(이미 있는 연수를 계속 관리하게, 새 등록만 막음)
  const depts = myDepts(ctx.settings, ctx.myEmail, ctx.admin, true).filter((x) => !x.hidden || ctx.list.some((s) => s.t.deptId === x.id));
  // 처음 고를 부서: 내가 맡은 부서 → 연수가 있는 부서 → 맨 앞
  const [dept, setDept] = React.useState<string>(() => {
    const own = depts.find((x) => isDeptManager(ctx.settings, x.id, ctx.myEmail));
    const used = depts.find((x) => ctx.list.some((s) => s.t.deptId === x.id));
    return (own || used || depts[0] || { id: '' }).id;
  });
  const [sel, setSel] = React.useState<string | undefined>();
  // 확인·마감·지우기를 하는 중에 다른 연수를 열면 결과 글이 사라진다
  const [stay, stayEl] = useStay();
  const [edit, setEdit] = React.useState<ITraining | 'new' | undefined>();
  const [view, setView] = React.useState<'list' | 'matrix'>('list');
  const [handover, setHandover] = React.useState<ITrainDept | undefined>();
  const items0 = ctx.list;
  const countOf = React.useMemo(() => {
    const m: { [id: string]: { done: number; total: number; ok: number } } = {};
    items0.forEach((s) => (m[s.t.id] = counts(ctx, s)));
    return m;
  }, [items0, ctx.teachers]);
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const [syncNote, setSyncNote] = React.useState<string | undefined>();
  const [syncN, setSyncN] = React.useState(0);
  React.useEffect(() => {
    if (!ctx.admin || !items0.length) return undefined;
    let live = true;
    syncOpenCerts(ctx, items0, () => live)
      .then((fail) => live && fail && setSyncNote(fail))
      .catch(() => undefined);
    return () => {
      live = false;
    };
  }, [ctx.admin, items0.length, syncN]);
  if (!depts.length)
    return (
      <div className={styles.empty}>
        <div className={styles.emptyIcon}>🗂️</div>
        <p>{ctx.admin ? '부서가 없습니다. 부서·담당자 탭에서 부서를 먼저 만들어 주세요.' : '맡은 부서가 없습니다.'}</p>
      </div>
    );
  const d = depts.find((x) => x.id === dept) || depts[0];
  const items = ctx.list.filter((s) => s.t.deptId === d.id).sort((a, b) => b.t.year - a.t.year || b.t.no - a.t.no);
  const cur = items.find((s) => s.t.id === sel);
  const canHandover = ctx.admin || isDeptManager(ctx.settings, d.id, ctx.myEmail);

  return (
    <div>
      {stayEl}
      <div className={styles.trDeptRow}>
        <div className={styles.trChoice} role="tablist" aria-label="부서">
          {depts.map((x) => (
            <button
              key={x.id}
              type="button"
              role="tab"
              aria-selected={x.id === d.id}
              className={`${styles.trChoiceBtn} ${x.id === d.id ? styles.trChoiceOn : ''}`}
              onClick={() =>
                stay(() => {
                  setDept(x.id);
                  setSel(undefined);
                })
              }
            >
              {x.name}
              {x.hidden ? ' (숨김)' : ''}
            </button>
          ))}
        </div>
      </div>
      <div className={styles.trMgrLine}>
        <span className={styles.muted}>담당: {deptManagers(ctx.settings, d.id).map((p) => p.name).join(', ') || '없음'}</span>
        {canHandover && (
          <button type="button" className={styles.pillBtn} onClick={() => setHandover(d)}>
            👥 담당자 변경
          </button>
        )}
      </div>
      {msg && (
        <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.error} isMultiline onDismiss={() => setMsg(undefined)} styles={{ root: { marginTop: 8 } }}>
          {msg.text}
        </MessageBar>
      )}
      {syncNote && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline onDismiss={() => setSyncNote(undefined)} styles={{ root: { marginTop: 8 } }}>
          {syncNote}
        </MessageBar>
      )}
      <div className={styles.trToolbar}>
        <div className={`${styles.trChoice} ${styles.trViewSwitch}`} role="radiogroup" aria-label="보기">
          <button type="button" role="radio" aria-checked={view === 'list'} className={`${styles.trChoiceBtn} ${view === 'list' ? styles.trChoiceOn : ''}`} onClick={() => stay(() => setView('list'))}>
            📋 연수별
          </button>
          <button type="button" role="radio" aria-checked={view === 'matrix'} className={`${styles.trChoiceBtn} ${view === 'matrix' ? styles.trChoiceOn : ''}`} onClick={() => stay(() => setView('matrix'))}>
            📊 선생님×연수 현황표
          </button>
        </div>
        <span className={styles.spacer} />
        {registerable(ctx) && !d.hidden && <PrimaryButton className={styles.trPrimary} text={ctx.thisYear ? '＋ 연수 등록' : `＋ ${ctx.year}학년도 연수 등록`} onClick={() => setEdit('new')} />}
      </div>
      {d.hidden && <p className={styles.muted}>숨긴 부서라 새 연수는 등록할 수 없습니다. 이미 있는 연수는 그대로 관리합니다.</p>}
      {items.length === 0 ? (
        <div className={styles.empty}>
          <div className={styles.emptyIcon}>📜</div>
          <p>{d.name}에 등록한 연수가 없습니다.{registerable(ctx) && !d.hidden ? ' ＋ 연수 등록을 눌러 주세요.' : ''}</p>
        </div>
      ) : view === 'matrix' ? (
        <DeptMatrix ctx={ctx} dept={d} items={items} onPick={(id) => {
          setSel(id);
          setView('list');
        }} />
      ) : (
        <div className={styles.lookupSplit}>
          <div className={styles.courseList}>
            {items.map((s) => {
              const c = countOf[s.t.id] || counts(ctx, s);
              const over = !s.t.closed && isOverdue(s.t, ctx.today);
              return (
                <button key={s.t.id} type="button" className={`${styles.courseItem} ${cur && cur.t.id === s.t.id ? styles.courseOn : ''}`} onClick={() => stay(() => setSel(s.t.id))}>
                  <span className={styles.courseMain}>
                    <b>
                      {s.t.no}. {s.t.title}
                      {s.t.year !== ctx.year && <span className={styles.trTag}>{s.t.year}학년도</span>}
                    </b>
                    <span className={styles.muted}>
                      {s.t.required ? '필수' : '선택'} · {period(s.t)}
                      {s.t.closed ? ' · 마감함' : over ? ` · ${dday(s.t.end, ctx.today)}` : ''}
                    </span>
                  </span>
                  <span className={styles.trCount}>
                    {c.done}/{c.total} 제출
                    <span className={styles.trBar}>
                      <span style={{ width: `${c.total ? (c.done / c.total) * 100 : 0}%` }} />
                    </span>
                  </span>
                </button>
              );
            })}
          </div>
          <div>
            {cur ? (
              <TrainingDetail
                key={cur.t.id}
                ctx={ctx}
                s={cur}
                onEdit={() => setEdit(cur.t)}
                onRemoved={(text) => {
                  setSel(undefined);
                  setMsg({ ok: true, text });
                }}
              />
            ) : (
              <p className={styles.muted}>연수를 고르면 선생님별 제출 현황을 봅니다.</p>
            )}
          </div>
        </div>
      )}
      {edit && (
        <TrainingEditor
          ctx={ctx}
          depts={depts.filter((x) => !x.hidden)}
          dept={d.id}
          orig={edit === 'new' ? undefined : edit}
          onClose={() => setEdit(undefined)}
          onSaved={(s, text) => {
            ctx.update(s);
            setDept(s.t.deptId);
            setSel(s.t.id);
            setView('list');
            setMsg({ ok: true, text });
          }}
        />
      )}
      {handover && (
        <ManagerPicker
          graph={ctx.graph}
          data={{ ...ctx.data, settings: ctx.settings }}
          config={ctx.config}
          appName={ctx.appName}
          appLink={ctx.appLink}
          settingsKey={`training.managers.${handover.id}`}
          role={`${handover.name} 연수 담당자`}
          current={deptManagers(ctx.settings, handover.id)}
          apply={(st, l) => withManagers(st, handover.id, l)}
          onSettings={(st) => {
            ctx.setSettings(st);
            // 담당자가 바뀌었으니 이 부서 연수증 권한을 새 담당자로 다시 맞춘다(R1F-16)
            resetCertLock(ctx.list.filter((x) => x.t.deptId === handover.id).map((x) => x.t.id));
            setSyncN((n) => n + 1);
          }}
          onNotified={(r) => setMsg({ ok: !r.failed.length, text: `새로 들어온 ${r.sent}명께 채팅으로 알렸습니다.${r.failed.length ? ` (못 보냄: ${r.failed.join(', ')})` : ''}` })}
          onDismiss={() => setHandover(undefined)}
        />
      )}
    </div>
  );
}

/** 본인 연수증 칸 안내(R2U-8: 눌리지 않는 단추 대신 보이는 글로) */
export const SELF_REVIEW_NOTE = '본인 연수증은 다른 담당자나 관리자가 확인합니다';

/** 연수증 zip 받기 결과(R2U-5): Teams 데스크톱 안내가 붙어도 성공 막대로 */
export function zipDoneText(count: number, hint?: string): string {
  return `연수증 ${count}개를 zip으로 묶어 내려받기를 시작했습니다.${hint ? ` ${hint}` : ''}`;
}

/**
 * 확인 표시 꼬리표(R1U-10): 예전 담당자 확인·명단 보호 전 확인(인정) / 확인 보류·다시 확인 필요(인정 안 함, '제출'로 보임, R3C-1).
 * '다시 확인 필요'는 할 일이라 빨강이 아니라 노랑(R2U-7)
 */
export function ReviewFlagNote({ flag, st }: { flag?: TrainFlag; st: CertStatus }): React.ReactElement {
  const done = st === 'ok' || st === 'redo';
  if (flag === 'past' && done) return <div className={styles.muted}>예전 담당자가 확인함</div>;
  if (flag === 'before' && done) return <div className={styles.muted}>명단 보호 전에 남긴 확인(보호를 시작할 때 담당자)</div>;
  if (flag === 'hold' && st === 'submitted') return <div className={styles.muted}>{HOLD_ICON} 확인 보류: 담당자 명단 확인 전이라 판정을 미룸</div>;
  if ((flag === 'recheck' || flag === 'early') && st === 'submitted')
    return (
      <div className={styles.trWarnText}>
        {RECHECK_ICON} 다시 확인 필요{flag === 'early' ? ' (명단 보호 전 표시, 남긴 분을 확인할 수 없음)' : ''}
      </div>
    );
  return <></>;
}

/**
 * 확인 보류 안내(R3C-1·R3U-11). 누가 무엇을 하면 풀리는지: 보호 전·믿지 못함 = 기본 관리자의 '명단 옮기기 확인',
 * 읽기 실패 = 잠시 뒤 다시 열기
 */
export function holdNoteText(count: number, kind: IRoleStatus['kind']): string {
  const head = `지금 담당자가 아닌 분이 남긴 연수증 확인 ${count}개는 '확인 보류'로 두고 확인 완료로 세지 않았습니다(그 선생님은 '제출'로 보입니다). `;
  const tail = '급하면 연수증을 보고 지금 다시 \'확인\'을 눌러도 됩니다.';
  if (kind === 'absent' || kind === 'untrusted')
    return `${head}관리자·담당자 명단(권한 명단) 보호를 시작하기 전이라 그때 담당자였는지 확인할 수 없기 때문입니다. 기본 관리자가 ⚙️ 관리 › 담당자·권한에서 '명단 옮기기 확인'을 누르면 다시 판정합니다. ${tail}`;
  return `${head}관리자·담당자 명단(권한 명단)이나 그 버전 기록을 잠깐 읽지 못했기 때문입니다. 잠시 뒤 이 화면을 다시 열어 주세요. ${tail}`;
}

/** 이름만 적힌 연수 담당자 안내(R3U-4: 연수 담당자는 이 화면의 '👥 담당자 변경'에서 바꿈) */
export function nameOnlyText(names: string[]): string {
  return `이 부서 연수 담당자 중 ${names.join(', ')} 선생님은 메일 없이 이름만 적혀 있어 확인 표시를 인정할 수 없습니다. 부서 이름 아래 '👥 담당자 변경'에서 메일이 있는 선생님으로 다시 골라 주세요(관리자·이 부서 담당자).`;
}

// ---------------------------------------------------------------- 연수 하나: 선생님별 현황

function TrainingDetail({ ctx, s, onEdit, onRemoved }: { ctx: ICtx; s: ITrainState; onEdit: () => void; onRemoved: (text: string) => void }): React.ReactElement {
  const t = s.t;
  const [only, setOnly] = React.useState<'all' | 'todo' | 'check'>('all');
  const [busy, setBusy] = React.useState(false);
  useLeaveGuard(busy);
  const [step, setStep] = React.useState<{ text: string; pct?: number } | undefined>();
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const [chat, setChat] = React.useState<'notice' | 'remind' | undefined>();
  const [ask, askEl] = useConfirm();
  const opener = useExternalOpener();
  const [reasonFor, setReasonFor] = React.useState<{ row: IRow; kind: 'redo' | 'exempt' } | undefined>();
  const rows = React.useMemo(() => rowsFor(ctx, s), [s, ctx.teachers]);
  const c = counts(ctx, s);
  // 확인·독촉·해당 없음: 마감 안 한 연수. 고치기·마감·지우기: 올해와 바로 지난 학년도
  const canEdit = writable(ctx, t);
  const canManage = manageable(ctx);
  const shown = rows
    .filter((r) => {
      const st = statusOf(s, r.email);
      return only === 'all' || (only === 'todo' ? needsAction(st) : st === 'submitted');
    })
    .sort((a, b) => {
      const ra = needsAction(statusOf(s, a.email)) ? 0 : 1;
      const rb = needsAction(statusOf(s, b.email)) ? 0 : 1;
      return ra - rb || (a.name < b.name ? -1 : a.name > b.name ? 1 : 0);
    });
  const todo = remindTargets(s, rows, ctx.myEmail);
  const label = (r: IRow): string => showName(r, rows);
  const holdCount = s.heldReviews || 0;
  const nameOnly = nameOnlyManagers(ctx.settings, t.deptId);
  // 연수증 파일을 올린 분·관리자·담당자만 보게 맞춘다(U-4, 사이트 소유자만 됨). 연수마다 이 화면을 열 때 한 번
  const [lockNote, setLockNote] = React.useState<string | undefined>();
  React.useEffect(() => {
    if (!canManage || !t.folderId || !certLockDue(t.id)) return undefined;
    certLockTried[t.id] = Date.now();
    let live = true;
    ctx.store
      .secureCerts(t)
      .then((r) => {
        if (live && r && !r.ok && ctx.admin) setLockNote(certLockFailText(r.error, r.waiting));
        else if (live && ctx.admin && certHeldNote(r)) setLockNote(certHeldNote(r));
      })
      .catch(() => undefined);
    return () => {
      live = false;
    };
  }, [t.id, t.folderId]);

  const fail = (e: unknown): void => {
    if (isGone(e)) {
      ctx.remove(t.id);
      onRemoved('그사이 다른 분이 이 연수를 지웠습니다.');
    } else setMsg({ ok: false, text: friendlyError(e) });
  };

  const openCert = async (r: IRow): Promise<void> => {
    // 팝업 막힘을 피하려고 누른 그때 연다(Teams 안은 주소가 나온 뒤 Teams에게, 12회차 g3)
    const w = opener.begin();
    try {
      const sub = await ctx.store.submissionOf(t, r.email);
      const first = sub && sub.files[0];
      const it = first ? await ctx.store.certItem(first.id) : undefined;
      if (!it) {
        w.cancel();
        setMsg({ ok: false, text: `${r.name} 선생님 연수증 파일을 찾지 못했습니다. SharePoint에서 지워졌을 수 있습니다. 폴더 열기로 확인해 주세요.` });
        return;
      }
      if (sub && sub.files.length > 1) setMsg({ ok: true, text: `${r.name} 선생님은 연수증 ${sub.files.length}장을 냈습니다. 첫 장을 열었고, 나머지는 폴더에서 볼 수 있습니다.` });
      await w.go(it.webUrl);
    } catch (e) {
      w.cancel();
      fail(e);
    }
  };

  const review = async (r: IRow, state: 'ok' | 'redo' | undefined, reason?: string): Promise<void> => {
    setBusy(true);
    setMsg(undefined);
    try {
      const seen = submittedAt(s, r.email);
      const next = await ctx.store.review(t, r.email, state, ctx.myName, reason, state ? seen : undefined, { email: ctx.myEmail, role: ctx.admin ? 'admin' : 'manager' });
      ctx.update(next);
      // 다시 내 달라고 했으면 예약 독촉을 다시 건다(낼 때까지 마감 전 알림을 받게)
      const rearm = state === 'redo' ? rearmNote(ctx, next.t, r) : Promise.resolve('');
      audit('training', state === 'ok' ? '연수증 확인' : state === 'redo' ? '연수증 다시 요청' : '연수증 확인 지움', 1, `${t.title.slice(0, 30)} ${r.name}`);
      if (state === 'redo' && r.id) {
        try {
          await ctx.graph.sendOneOnOne(ctx.data.me.id, r.id, trainingHtml({ t, kind: 'redo', name: r.name, from: ctx.myName, appName: ctx.appName, link: ctx.link(t.id), reason }));
          const note = await rearm;
          setMsg({ ok: !note, text: `${r.name} 선생님께 다시 내 달라고 채팅으로 알렸습니다.${note}` });
        } catch (e) {
          setMsg({ ok: false, text: `다시 제출 요청은 저장했지만 ${r.name} 선생님께 채팅을 보내지 못했습니다(${chatFailText(e)}).${await rearm}` });
        }
      } else {
        const note = await rearm;
        if (note) setMsg({ ok: false, text: `${r.name} 선생님께 다시 제출 요청을 저장했습니다.${note}` });
      }
    } catch (e) {
      const ch = e as { changed?: boolean; state?: ITrainState };
      if (ch && ch.changed && ch.state) {
        ctx.update(ch.state);
        setMsg({ ok: false, text: (e as Error).message });
      } else fail(e);
    } finally {
      setBusy(false);
    }
  };

  const setExempt = async (r: IRow, on: boolean, reason?: string): Promise<void> => {
    setBusy(true);
    setMsg(undefined);
    try {
      const next = await ctx.store.patch(t, (l) => {
        const has = isExempt(l, r.email);
        if (on === !!has) return undefined;
        const ex = (l.exempt || []).filter((x) => lower(x.email) !== r.email);
        return { ...l, exempt: on ? ex.concat({ email: r.email, name: r.name, reason: reason || '', by: ctx.myName, at: new Date().toISOString() }) : ex };
      });
      ctx.update(next);
      if (on && next.t.remindDates) ctx.reminders.clear(t.id, next.t.remindDates.filter((d) => d >= ctx.today), r.email).catch(() => setMsg({ ok: false, text: `'해당 없음'으로 표시했지만 ${r.name} 선생님께 걸어 둔 예약 독촉을 다 지우지 못했습니다. 마감 전 알림이 갈 수 있습니다.` }));
      // 다시 대상으로 돌렸고 아직 안 냈으면 예약 독촉을 다시 건다
      if (!on && needsAction(statusOf(next, r.email))) {
        const note = await rearmNote(ctx, next.t, r);
        if (note) setMsg({ ok: false, text: `${r.name} 선생님을 다시 대상으로 돌렸습니다.${note}` });
      }
    } catch (e) {
      fail(e);
    } finally {
      setBusy(false);
    }
  };

  const toggleClose = async (): Promise<void> => {
    const closing = !t.closed;
    if (closing && !(await ask(`'${t.title}' 제출을 마감할까요?\n• 선생님들이 더는 연수증을 내거나 취소할 수 없습니다.\n• 걸어 둔 예약 독촉도 지웁니다.`, '마감하기'))) return;
    setBusy(true);
    setMsg(undefined);
    try {
      const next = await ctx.store.patch(t, (l) => ({ ...l, closed: closing, updatedBy: ctx.myName, updatedAt: new Date().toISOString() }));
      ctx.update(next);
      const days = (next.t.remindDates || []).filter((d) => d > ctx.today);
      let note = '';
      if (closing && days.length) await ctx.reminders.clear(t.id, days).catch(() => (note = ' 예약 독촉은 다 지우지 못했습니다.'));
      // 마감을 풀면 남은 예약 독촉을 다시 건다(마감할 때 지웠으므로)
      if (!closing && days.length) {
        const r = await armReminders(ctx, next.t, todoRows(ctx, next));
        if (r.ok) note = ` 예약 독촉(${days.map((d) => dueLabel(d)).join(', ')})을 다시 걸었습니다.`;
        if (r.failed) note += ` 예약 독촉 ${r.failed}건은 걸지 못했습니다.`;
      }
      audit('training', closing ? '연수 마감' : '연수 마감 풂', 1, t.title.slice(0, 40));
      setMsg({ ok: !note.includes('못'), text: (closing ? '마감했습니다.' : '마감을 풀었습니다. 다시 낼 수 있습니다.') + note });
    } catch (e) {
      fail(e);
    } finally {
      setBusy(false);
    }
  };

  const remove = async (): Promise<void> => {
    if (
      !(await ask(
        `'${t.title}' 연수를 삭제할까요?\n• 앱 목록과 제출 기록이 지워집니다.\n• SharePoint의 연수증 폴더와 파일은 남겨 둡니다(실수로 연수증을 잃지 않게).\n• 걸어 둔 예약 독촉도 지웁니다.`,
        '연수 삭제'
      ))
    )
      return;
    setBusy(true);
    setMsg(undefined);
    try {
      // 다른 담당자가 그사이 독촉 날을 바꿨을 수 있어 최신 연수로 지운다
      const latest = (await ctx.store.reload(t).catch(() => undefined)) || s;
      const days = (latest.t.remindDates || []).filter((d) => d >= ctx.today);
      let cleared = true;
      if (days.length) await ctx.reminders.clear(t.id, days).catch(() => (cleared = false));
      if (!cleared && !(await ask('걸어 둔 예약 독촉을 지우지 못했습니다.\n• 그래도 지우면 선생님들께 독촉이 갈 수 있습니다.', '그래도 지우기', { cancelText: '그만두기' }))) {
        setBusy(false);
        return;
      }
      await ctx.store.remove(t);
      ctx.remove(t.id);
      audit('training', '연수 지움', 1, t.title.slice(0, 40));
      onRemoved(`'${t.title}' 연수를 지웠습니다. 연수증 폴더는 SharePoint에 남아 있습니다.`);
    } catch (e) {
      setMsg({ ok: false, text: friendlyError(e) });
      setBusy(false);
    }
  };

  const zip = async (): Promise<void> => {
    setBusy(true);
    setMsg(undefined);
    try {
      setStep({ text: '연수증 목록을 읽는 중...' });
      const files = await ctx.store.certFiles(t);
      if (!files.length) {
        setMsg({ ok: false, text: '연수증 폴더에 파일이 없습니다.' });
        return;
      }
      const total = files.reduce((n, f) => n + (f.size || 0), 0);
      if (total > 300 * 1024 * 1024 && !(await ask(`연수증이 모두 ${fmtSize(total)}라 내려받다가 멈출 수 있습니다.\n• 폴더 열기에서 SharePoint '다운로드'로 받는 것이 더 안전합니다.`, '그래도 zip 받기'))) return;
      let n = 0;
      const out = await pool(files, 3, async (f) => {
        const data = await ctx.store.download(f);
        n++;
        setStep({ text: `내려받는 중 (${n}/${files.length})`, pct: n / files.length });
        return { path: f.name, data };
      });
      setStep({ text: 'zip으로 묶는 중...' });
      const hint = saveBlob(await buildZip(out), `${safeFileName(`${t.year}학년도 ${t.deptName} ${t.no}. ${t.title} 연수증`)}.zip`, { note: false });
      setMsg({ ok: true, text: zipDoneText(out.length, hint) });
      audit('training', '연수증 zip 받음', out.length, t.title.slice(0, 40));
    } catch (e) {
      fail(e);
    } finally {
      setStep(undefined);
      setBusy(false);
    }
  };

  const excelNow = async (): Promise<void> => {
    const ExcelJS = await loadExcelJS();
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('제출 현황');
    ws.columns = [
      { header: '이름', key: 'name', width: 14 },
      { header: '부서', key: 'dept', width: 16 },
      { header: '이메일', key: 'email', width: 30 },
      { header: '상태', key: 'st', width: 14 },
      { header: '낸 때', key: 'at', width: 16 },
      { header: '비고', key: 'note', width: 24 }
    ];
    rows.forEach((r) => {
      const st = statusOf(s, r.email);
      const at = submittedAt(s, r.email);
      const ex = isExempt(t, r.email);
      ws.addRow({ name: label(r), dept: r.dept || '', email: r.email, st: STATUS_LABEL[st], at: at ? when(at) : '', note: ex ? ex.reason : isLate(t, at) ? '늦게 제출' : '' });
    });
    ws.getRow(1).font = { bold: true };
    ws.insertRow(1, [`${deptNameOf(ctx, t)} ${t.no}. ${t.title} — 제출 ${c.done}/${c.total}명 (${isoDate()} 기준)`]);
    ws.getRow(1).font = { bold: true, size: 13 };
    ws.mergeCells('A1:F1');
    const buf = await wb.xlsx.writeBuffer();
    saveBlob(new Blob([buf], { type: XLSX_TYPE }), `${safeFileName(`${t.year}학년도 연수증 제출 현황 - ${t.no}. ${t.title}`)}.xlsx`);
  };
  const excel = async (): Promise<void> => {
    setBusy(true);
    setMsg(undefined);
    try {
      await excelNow();
    } catch (e) {
      setMsg({ ok: false, text: `엑셀을 만들지 못했습니다: ${friendlyError(e)}` });
    } finally {
      setBusy(false);
    }
  };

  return (
    <div className={styles.trDetail}>
      {askEl}
      {opener.dialog}
      <div className={styles.trDetailHead}>
        <div>
          <h3 style={{ margin: 0 }}>
            {t.no}. {t.title} <Tag required={t.required} />
            {t.closed && <span className={styles.trTag}>마감</span>}
          </h3>
          <div className={styles.muted}>
            {deptNameOf(ctx, t)} · {period(t)} · {t.target === 'all' ? '모든 선생님' : `고른 선생님 ${(t.people || []).length}명`} · {t.by} 선생님 등록
          </div>
        </div>
      </div>
      <div className={styles.trProgress}>
        <b>
          제출 {c.done}/{c.total}명
        </b>{' '}
        {c.total > 0 && <span className={styles.muted}>({Math.round((c.done / c.total) * 100)}%) · 확인 완료 {c.ok}명</span>}
        <div className={styles.trBar}>
          <span style={{ width: `${c.total ? (c.done / c.total) * 100 : 0}%` }} />
        </div>
      </div>
      <div className={styles.trActions}>
        <div className={styles.trBtnRow}>
          {canEdit && (
            <button type="button" className={todo.length ? styles.trMainBtn : styles.pillBtn} disabled={busy || !todo.length} onClick={() => setChat('remind')}>
              ⏰ 미제출 {todo.length}명 독촉
            </button>
          )}
          {canEdit && (
            <button type="button" className={styles.pillBtn} disabled={busy} onClick={() => setChat('notice')}>
              📣 안내 채팅 보내기
            </button>
          )}
          {safeUrl(t.folderUrl) && (
            <ExternalLink className={styles.pillBtn} href={safeUrl(t.folderUrl) || ''}>
              📂 폴더 열기
            </ExternalLink>
          )}
          <button type="button" className={styles.pillBtn} disabled={busy} onClick={zip}>
            📦 zip 받기
          </button>
          <button type="button" className={styles.pillBtn} disabled={busy} onClick={excel}>
            📥 현황 엑셀로 받기
          </button>
        </div>
        {canManage && (
          <div className={`${styles.trBtnRow} ${styles.trDanger}`}>
            <button type="button" className={styles.pillBtn} disabled={busy} onClick={onEdit}>
              ✏️ 연수 수정
            </button>
            <button type="button" className={styles.pillBtn} disabled={busy} onClick={toggleClose}>
              {t.closed ? '🔓 마감 풀기' : '🔒 제출 마감하기'}
            </button>
            <button type="button" className={`${styles.pillBtn} ${styles.trDangerBtn}`} disabled={busy} onClick={remove}>
              🗑 연수 삭제
            </button>
          </div>
        )}
      </div>
      {step && <ProgressIndicator label={step.text} percentComplete={step.pct} />}
      {msg && (
        <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.error} isMultiline onDismiss={() => setMsg(undefined)} styles={{ root: { marginBottom: 8 } }}>
          {msg.text}
        </MessageBar>
      )}
      {lockNote && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline onDismiss={() => setLockNote(undefined)} styles={{ root: { marginBottom: 8 } }}>
          {lockNote}
        </MessageBar>
      )}
      {!!s.untrustedReviews && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginBottom: 8 } }}>
          연수증 &apos;확인&apos; 표시 {s.untrustedReviews}개는 관리자·이 부서 연수 담당자가 남긴 것인지 확인할 수 없어(본인이 남긴 표시, 남길 때 관리자·이 부서 담당자가 아니었던 분의 표시, 명단 보호 전 표시 중 남긴 분을 확인할 수 없는 것 등) 인정하지 않았습니다. 그 선생님은 &apos;제출&apos;에 &apos;다시 확인 필요&apos;로 보입니다. 연수증을 보고 다시 &apos;확인&apos;을 눌러 주세요.
        </MessageBar>
      )}
      {holdCount > 0 && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline styles={{ root: { marginBottom: 8 } }}>
          {holdNoteText(holdCount, roleStatus().kind)}
        </MessageBar>
      )}
      {nameOnly.length > 0 && (ctx.admin || canManage) && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginBottom: 8 } }}>
          {nameOnlyText(nameOnly.map((p) => p.name))}
        </MessageBar>
      )}
      {(t.remindDates || []).some((d) => d >= ctx.today) && !t.closed && (
        <p className={styles.muted}>⏰ 예약 독촉: {(t.remindDates || []).filter((d) => d >= ctx.today).map((d) => dueLabel(d)).join(', ')} 아침에 그때까지 안 낸 분께 갑니다.</p>
      )}
      <div className={styles.trChoice} role="radiogroup" aria-label="보기" style={{ marginBottom: 6 }}>
        {(
          [
            ['all', `모두 ${rows.length}`],
            ['todo', `미제출 ${rows.filter((r) => needsAction(statusOf(s, r.email))).length}`],
            ['check', `확인할 것 ${rows.filter((r) => statusOf(s, r.email) === 'submitted').length}`]
          ] as [typeof only, string][]
        ).map(([k, label]) => (
          <button key={k} type="button" role="radio" aria-checked={only === k} className={`${styles.trChoiceBtn} ${only === k ? styles.trChoiceOn : ''}`} onClick={() => setOnly(k)}>
            {label}
          </button>
        ))}
      </div>
      {!ctx.teachers && <Spinner size={SpinnerSize.small} label="선생님 목록을 불러오는 중..." />}
      <PagedRows rows={shown} label="제출 현황 쪽 번호" reset={`${t.id}|${only}`}>
        {(rows) => (
          <div className={styles.tableWrap}>
            <table className={`${styles.table} ${styles.trTable} ${styles.trDetailTable}`}>
              <thead>
                <tr>
                  <th>선생님</th>
                  <th>상태</th>
                  <th>낸 때</th>
                  <th>확인</th>
                </tr>
              </thead>
              <tbody>
                {rows.map((r) => {
                  const st = statusOf(s, r.email);
                  const at = submittedAt(s, r.email);
                  const ex = isExempt(t, r.email);
                  const target = isTarget(t, r.email, t.target === 'all' ? (ctx.teachers || []).map((x) => x.email) : undefined);
                  return (
                    <tr key={r.email}>
                      <td>
                        <span className={styles.trNowrap}>{label(r)}</span>
                        {r.dept && <div className={`${styles.muted} ${styles.trNowrap}`}>{r.dept}</div>}
                        {!target && <div className={styles.muted}>대상 아님(스스로 냄)</div>}
                      </td>
                      <td>
                        <StatusChip st={st} required={t.required} late={isLate(t, at)} />
                        {ex && ex.reason && <div className={styles.muted}>{ex.reason}</div>}
                        <ReviewFlagNote flag={s.reviewFlags && s.reviewFlags[r.email]} st={st} />
                      </td>
                      <td>
                        {at ? (
                          <button type="button" className={styles.linkBtn} onClick={() => openCert(r)} title="연수증 열기">
                            📄 {when(at)}
                          </button>
                        ) : (
                          <span className={styles.muted}>—</span>
                        )}
                      </td>
                      <td>
                        <div className={styles.trBtnRow}>
                          {canEdit && at && st !== 'ok' && lower(r.email) !== ctx.myEmail && (
                            <button type="button" className={styles.pillBtn} disabled={busy} onClick={() => review(r, 'ok')}>
                              ✅ 확인
                            </button>
                          )}
                          {canEdit && at && st !== 'ok' && lower(r.email) === ctx.myEmail && <span className={styles.muted}>{SELF_REVIEW_NOTE}</span>}
                          {canEdit && at && st !== 'redo' && (
                            <button type="button" className={styles.pillBtn} disabled={busy || !r.id} onClick={() => setReasonFor({ row: r, kind: 'redo' })} title={r.id ? undefined : '선생님 계정을 찾지 못해 채팅을 보낼 수 없습니다'}>
                              ↩️ 다시 제출 요청
                            </button>
                          )}
                          {canEdit && (st === 'ok' || st === 'redo') && (
                            <button type="button" className={styles.linkBtn} disabled={busy} onClick={() => review(r, undefined)}>
                              확인 지우기
                            </button>
                          )}
                          {canEdit && !at && !ex && (
                            <button type="button" className={styles.linkBtn} disabled={busy} onClick={() => setReasonFor({ row: r, kind: 'exempt' })} title="휴직·이미 이수 등으로 내지 않아도 되는 분">
                              해당 없음으로 표시
                            </button>
                          )}
                          {canEdit && ex && (
                            <button type="button" className={styles.linkBtn} disabled={busy} onClick={() => setExempt(r, false)}>
                              다시 대상으로
                            </button>
                          )}
                          {!canEdit && <span className={styles.muted}>—</span>}
                        </div>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}
      </PagedRows>
      {shown.length === 0 && <p className={styles.muted}>보일 선생님이 없습니다.</p>}
      {(t.remindDates || []).length > 0 && (
        // 10회차: 이 연수의 예약 독촉 확인·보낸 기록(처음 날짜 = 가장 최근에 간 독촉 날, 없으면 다음 독촉 날)
        <RemindLog
          graph={ctx.graph}
          config={ctx.config}
          what="예약 독촉"
          feature="training"
          cancelNote="그 선생님의 연수증을 취소하거나 다시 내 달라고 하거나 마감을 풀면 독촉이 다시 걸립니다."
          match={trainingRowMatch(t.id)}
          matchKey={t.id}
          initialDate={logStartDate(t.remindDates || [], ctx.today)}
          teachers={ctx.teachers}
          canEdit={canEdit}
        />
      )}
      {reasonFor && (
        <ReasonSheet
          title={reasonFor.kind === 'redo' ? `${label(reasonFor.row)} 선생님께 다시 제출 요청` : `${label(reasonFor.row)} 선생님 '해당 없음'`}
          label={reasonFor.kind === 'redo' ? '까닭(채팅에 함께 갑니다)' : '까닭(예: 휴직, 이미 이수)'}
          okText={reasonFor.kind === 'redo' ? '다시 요청하고 채팅 보내기' : '해당 없음으로 표시'}
          onClose={() => setReasonFor(undefined)}
          onOk={(reason) => {
            const r = reasonFor;
            setReasonFor(undefined);
            if (r.kind === 'redo') review(r.row, 'redo', reason).catch(() => undefined);
            else setExempt(r.row, true, reason).catch(() => undefined);
          }}
        />
      )}
      {chat && (
        <ChatSheet
          ctx={ctx}
          s={s}
          kind={chat}
          rows={chat === 'remind' ? todo : rows.filter((r) => lower(r.email) !== ctx.myEmail && statusOf(s, r.email) !== 'exempt')}
          allRows={chat === 'notice' && t.target === 'pick' ? (ctx.teachers || []).map((x) => ({ id: x.id, name: x.name, email: lower(x.email), dept: x.dept })).filter((r) => r.email !== ctx.myEmail) : undefined}
          onClose={() => setChat(undefined)}
        />
      )}
    </div>
  );
}

// ---------------------------------------------------------------- 안내·독촉 채팅

function ChatSheet(p: { ctx: ICtx; s: ITrainState; kind: 'notice' | 'remind'; rows: IRow[]; allRows?: IRow[]; onClose: () => void }): React.ReactElement {
  const { ctx, s, kind, onClose } = p;
  // 고른 선생님 대상 연수의 안내는 모든 선생님께도 보낼 수 있다(희망자를 받는 선택 연수)
  const [scope, setScope] = React.useState<'target' | 'all'>('target');
  const rows = scope === 'all' && p.allRows ? p.allRows : p.rows;
  const [picked, setPicked] = React.useState<string[]>(p.rows.map((r) => r.email));
  React.useEffect(() => setPicked(rows.map((r) => r.email)), [scope]);
  const [note, setNote] = React.useState('');
  const [busy, setBusy] = React.useState(false);
  useLeaveGuard(busy);
  const [step, setStep] = React.useState<{ text: string; pct?: number } | undefined>();
  /** maybe = 못 보낸 분 가운데 응답이 끊겨 이미 받았을 수 있는 분(이메일), why = 못 보낸 까닭 */
  const [result, setResult] = React.useState<{ ok: number; failed: IRow[]; maybe: string[]; why: { [email: string]: string } } | undefined>();
  const [ask, askEl] = useConfirm();
  const [close, closeEl] = useSheetClose(!!note.trim() && !result, onClose);
  const targets = rows.filter((r) => picked.indexOf(r.email) >= 0);
  const preview = targets[0];
  const isMaybe = (r: IRow): boolean => !!result && result.maybe.indexOf(r.email) >= 0;
  /** 확실히 못 받은 분 / 이미 받았을 수 있어 확인이 필요한 분 */
  const sureFailed = result ? result.failed.filter((r) => !isMaybe(r)) : [];
  const maybeFailed = result ? result.failed.filter(isMaybe) : [];

  const send = async (list: IRow[]): Promise<void> => {
    if (!list.length) return;
    if (!result && list.length > 30 && !(await ask(`${list.length}명께 1:1 채팅을 보냅니다.\n• 1분에 20명쯤 보내니 이 창을 닫지 말고 기다려 주세요.`, `${list.length}명께 보내기`))) return;
    // 지난번에 이미 갔을 수 있는 분께는 한 번 묻고 보낸다(R3G-1)
    const unsure = list.filter(isMaybe);
    if (unsure.length && !(await ask(maybeAskText(unsure.map((r) => r.name)), '그래도 보내기'))) return;
    setBusy(true);
    // 독촉은 보내기 직전 최신 제출 상태로(그사이 낸 분은 뺀다)
    let send = list;
    let fresh = s;
    if (kind === 'remind') {
      try {
        const r = await ctx.store.reload(s.t);
        if (r) {
          fresh = r;
          ctx.update(r);
          send = list.filter((x) => needsAction(statusOf(r, x.email)));
        }
      } catch {
        /* 읽지 못하면 화면 상태로 */
      }
    }
    const failed: IRow[] = [];
    const maybe: string[] = [];
    const why: { [email: string]: string } = {};
    for (let i = 0; i < send.length; i++) {
      const r = send[i];
      setStep({ text: `채팅 보내는 중 (${i + 1}/${send.length}) ${r.name} 선생님`, pct: (i + 1) / send.length });
      try {
        const id = r.id || (await userIdOf(ctx, r));
        if (!id) throw new Error('계정 없음');
        await ctx.graph.sendOneOnOne(ctx.data.me.id, id, trainingHtml({ t: { ...fresh.t, deptName: deptNameOf(ctx, fresh.t) }, kind, name: r.name, from: ctx.myName, appName: ctx.appName, link: ctx.link(fresh.t.id), note }));
      } catch (e) {
        failed.push(r);
        why[r.email] = chatFailText(e);
        if (isMaybe(r) || mayHaveArrived(e)) maybe.push(r.email);
      }
    }
    audit('training', kind === 'notice' ? '연수 안내 보냄' : '연수증 독촉 보냄', send.length - failed.length, s.t.title.slice(0, 40));
    // 이번에 다시 보내지 않은 분(확인이 필요한 분 등)은 그대로 남긴다
    const rest = result ? result.failed.filter((r) => list.indexOf(r) < 0) : [];
    setResult({
      ok: (result ? result.ok : 0) + send.length - failed.length,
      failed: rest.concat(failed),
      maybe: rest.filter(isMaybe).map((r) => r.email).concat(maybe),
      why: { ...(result ? result.why : {}), ...why }
    });
    setStep(undefined);
    setBusy(false);
  };

  return (
    <Sheet title={kind === 'notice' ? `📣 '${s.t.title}' 안내 채팅` : `⏰ '${s.t.title}' 미제출 독촉`} onClose={close} busy={busy} width={640}>
      {askEl}
      {closeEl}
      <p className={styles.muted} style={{ marginTop: 0 }}>
        {kind === 'notice' ? '연수 안내를 1:1 채팅으로 보냅니다(해당 없음인 분은 뺐습니다).' : '아직 내지 않았거나 다시 내 달라고 한 선생님께 보냅니다. 보내기 직전에 그사이 낸 분은 뺍니다.'}
      </p>
      {p.allRows && !result && (
        <div className={styles.trChoice} role="radiogroup" aria-label="받는 분" style={{ marginBottom: 8 }}>
          <button type="button" role="radio" aria-checked={scope === 'target'} disabled={busy} className={`${styles.trChoiceBtn} ${scope === 'target' ? styles.trChoiceOn : ''}`} onClick={() => setScope('target')}>
            대상 선생님 {p.rows.length}명
          </button>
          <button type="button" role="radio" aria-checked={scope === 'all'} disabled={busy} className={`${styles.trChoiceBtn} ${scope === 'all' ? styles.trChoiceOn : ''}`} onClick={() => setScope('all')}>
            모든 선생님 {p.allRows.length}명
          </button>
        </div>
      )}
      <div className={styles.trPickHead}>
        <b>받는 분 {targets.length}명</b>
        <span className={styles.spacer} />
        <button type="button" className={styles.linkBtn} disabled={busy} onClick={() => setPicked(rows.map((r) => r.email))}>
          모두 고르기
        </button>
        <button type="button" className={styles.linkBtn} disabled={busy} onClick={() => setPicked([])}>
          모두 빼기
        </button>
      </div>
      <div className={styles.trPickGrid}>
        {rows.map((r) => (
          <label key={r.email} className={styles.todayPickItem}>
            <input
              type="checkbox"
              checked={picked.indexOf(r.email) >= 0}
              disabled={busy}
              onChange={(e) => setPicked(e.target.checked ? picked.concat(r.email) : picked.filter((x) => x !== r.email))}
            />{' '}
            {showName(r, rows)}
          </label>
        ))}
      </div>
      <TextField label="덧붙일 말(선택)" multiline rows={2} value={note} maxLength={300} onChange={(_, v) => setNote(v || '')} disabled={busy} />
      {preview && (
        <>
          <div className={styles.muted} style={{ marginTop: 10 }}>
            미리 보기({preview.name} 선생님이 받는 채팅)
          </div>
          <div className={styles.chatBubble}>
            <div dangerouslySetInnerHTML={{ __html: trainingHtml({ t: { ...s.t, deptName: deptNameOf(ctx, s.t) }, kind, name: preview.name, from: ctx.myName, appName: ctx.appName, link: ctx.link(s.t.id), note }) }} />
          </div>
        </>
      )}
      {step && <ProgressIndicator label={step.text} percentComplete={step.pct} />}
      {result && (
        <MessageBar messageBarType={result.failed.length ? MessageBarType.warning : MessageBarType.success} isMultiline styles={{ root: { marginTop: 10 } }}>
          {result.ok}명께 보냈습니다.{sureFailed.length ? ` 못 보낸 분: ${sureFailed.map((r) => `${r.name}(${result.why[r.email]})`).join(', ')}` : ''}
          {maybeFailed.length > 0 && (
            <>
              <br />⚠ {maybeFailed.map((r) => r.name).join(', ')} 선생님은 응답이 끊겨 이미 받았을 수 있습니다. Teams 채팅에서 확인한 뒤 보내 주세요.
            </>
          )}
        </MessageBar>
      )}
      <div className={styles.composeSend}>
        {!result && <PrimaryButton text={`${targets.length}명께 보내기`} disabled={busy || !targets.length} onClick={() => send(targets)} />}
        {sureFailed.length > 0 && <PrimaryButton text={`못 보낸 ${sureFailed.length}명께 다시`} disabled={busy} onClick={() => send(sureFailed)} />}
        {maybeFailed.length > 0 && <DefaultButton text={`확인이 필요한 ${maybeFailed.length}명께 보내기`} disabled={busy} onClick={() => send(maybeFailed)} />}
        <DefaultButton text="닫기" disabled={busy} onClick={close} />
      </div>
    </Sheet>
  );
}

// ---------------------------------------------------------------- 부서 현황표(선생님 × 연수)

function DeptMatrix({ ctx, dept, items, onPick }: { ctx: ICtx; dept: ITrainDept; items: ITrainState[]; onPick: (id: string) => void }): React.ReactElement {
  const [onlyTodo, setOnlyTodo] = React.useState(false);
  const cols = React.useMemo(() => items.slice().sort((a, b) => a.t.year - b.t.year || a.t.no - b.t.no), [items]);
  // 다른 학년도 연수가 섞여 있으면(올해 보기에 넘어온 지난·다음 학년도 연수) 제목 앞에 학년도를 붙인다
  const colName = (s: ITrainState): string => `${s.t.year !== ctx.year ? `${s.t.year}학년도 ` : ''}${s.t.no}. ${s.t.title}`;
  // 연수마다 대상 줄을 한 번만 만든다(그릴 때마다 다시 세지 않게)
  const { all, sets, cnt } = React.useMemo(() => {
    const map: { [email: string]: IRow } = {};
    const st: { [id: string]: { [email: string]: true } } = {};
    const cn: { [id: string]: { done: number; total: number } } = {};
    cols.forEach((s) => {
      const rs = rowsFor(ctx, s);
      st[s.t.id] = {};
      rs.forEach((r) => {
        map[r.email] = map[r.email] || r;
        st[s.t.id][r.email] = true;
      });
      cn[s.t.id] = counts(ctx, s);
    });
    return {
      all: Object.keys(map)
        .map((k) => map[k])
        .sort((a, b) => (a.name < b.name ? -1 : a.name > b.name ? 1 : 0)),
      sets: st,
      cnt: cn
    };
  }, [cols, ctx.teachers]);
  let rows = all;
  const inCol = (s: ITrainState, r: IRow): boolean => !!sets[s.t.id][r.email];
  if (onlyTodo) rows = rows.filter((r) => cols.some((s) => inCol(s, r) && s.t.required && needsAction(statusOf(s, r.email))));

  const [err, setErr] = React.useState<string | undefined>();
  const [busy, setBusy] = React.useState(false);
  const excelNow = async (): Promise<void> => {
    const ExcelJS = await loadExcelJS();
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('현황표');
    ws.addRow(['선생님', '부서', ...cols.map((s) => `${colName(s)}(${s.t.required ? '필수' : '선택'})`)]);
    rows.forEach((r) => ws.addRow([showName(r, all), r.dept || '', ...cols.map((s) => (inCol(s, r) ? STATUS_LABEL[statusOf(s, r.email)] : ''))]));
    ws.getRow(1).font = { bold: true };
    ws.columns.forEach((c, i) => (c.width = i < 2 ? 14 : 18));
    const buf = await wb.xlsx.writeBuffer();
    saveBlob(new Blob([buf], { type: XLSX_TYPE }), `${safeFileName(`${ctx.year}학년도 ${dept.name} 연수증 현황표 ${isoDate()}`)}.xlsx`);
  };
  const excel = async (): Promise<void> => {
    setBusy(true);
    setErr(undefined);
    try {
      await excelNow();
    } catch (e) {
      setErr(`엑셀을 만들지 못했습니다: ${friendlyError(e)}`);
    } finally {
      setBusy(false);
    }
  };

  return (
    <div>
      <div className={styles.trToolbar}>
        <Checkbox label="필수 연수 미제출이 있는 선생님만" checked={onlyTodo} onChange={(_, c) => setOnlyTodo(!!c)} />
        <span className={styles.spacer} />
        <button type="button" className={styles.pillBtn} disabled={busy} onClick={excel}>
          📥 현황표 엑셀로 받기
        </button>
      </div>
      {err && <MessageBar messageBarType={MessageBarType.error}>{err}</MessageBar>}
      <div className={styles.tableWrap}>
        <table className={`${styles.table} ${styles.matrix}`}>
          <thead>
            <tr>
              <th className={styles.sticky}>선생님</th>
              {cols.map((s) => (
                <th key={s.t.id}>
                  <div className={styles.trMatHead}>
                    <button type="button" className={`${styles.linkBtn} ${styles.trDotted}`} onClick={() => onPick(s.t.id)} title="이 연수 현황 보기">
                      {s.t.no}. {s.t.title}
                    </button>
                    {s.t.year !== ctx.year && <span className={styles.trTag}>{s.t.year}학년도</span>}
                    <Tag required={s.t.required} />
                  </div>
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {rows.map((r) => (
              <tr key={r.email}>
                <td className={styles.sticky}>{showName(r, all)}</td>
                {cols.map((s) => {
                  if (!inCol(s, r))
                    return (
                      <td key={s.t.id} className={styles.no} title="대상 아님">
                        –
                      </td>
                    );
                  const st = statusOf(s, r.email);
                  const flag = st === 'submitted' && s.reviewFlags ? s.reviewFlags[r.email] : undefined;
                  const recheck = flag === 'recheck' || flag === 'early';
                  const hold = flag === 'hold';
                  return (
                    <td
                      key={s.t.id}
                      className={recheck ? styles.trCellWarn : cellClass(st, s.t.required)}
                      title={recheck ? `${STATUS_LABEL[st]} · 다시 확인 필요` : hold ? `${STATUS_LABEL[st]} · 확인 보류` : STATUS_LABEL[st]}
                    >
                      {recheck ? RECHECK_ICON : hold ? HOLD_ICON : needsAction(st) && !s.t.required ? '○' : STATUS_ICON[st]}
                    </td>
                  );
                })}
              </tr>
            ))}
          </tbody>
          <tfoot>
            <tr>
              <td className={styles.sticky}>제출</td>
              {cols.map((s) => {
                const c = cnt[s.t.id];
                return (
                  <td key={s.t.id}>
                    {c.done}/{c.total}
                  </td>
                );
              })}
            </tr>
          </tfoot>
        </table>
      </div>
      <p className={`${styles.muted} ${styles.trLegend}`}>
        <span className={styles.trLgOk}>✔ 제출</span> <span className={styles.trLgOk}>✅ 확인 완료</span> <span className={styles.trLgBad}>✖ 필수 미제출</span> <span>○ 선택 미제출</span>{' '}
        <span className={styles.trLgWarn}>↩️ 다시 요청</span> <span className={styles.trLgWarn}>{RECHECK_ICON} 다시 확인 필요</span> <span>{HOLD_ICON} 확인 보류</span> <span>➖ 해당 없음</span> <span>– 대상 아님</span>
        <span>연수 이름을 누르면 그 연수 현황으로 갑니다.</span>
      </p>
    </div>
  );
}

