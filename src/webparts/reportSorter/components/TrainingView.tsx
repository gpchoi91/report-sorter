import * as React from 'react';
import { Checkbox, DefaultButton, Link, MessageBar, MessageBarType, PrimaryButton, ProgressIndicator, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { DEFAULT_CONFIG, isAdmin, saveSettingsAs } from '../services/config';
import { friendlyError } from '../services/graph';
import { currentSchoolYear, shortName } from '../services/classify';
import { ITeacher, loadTeacherList, teacherSource } from '../services/teachers';
import { featureLink } from '../services/enrollment';
import { isoDate } from '../services/dates';
import { audit } from '../services/audit';
import { saveBlob, safeFileName, XLSX_TYPE } from '../services/download';
import { loadExcelJS } from '../services/dutyBook';
import { buildZip } from '../services/zip';
import { dueLabel } from '../services/circular';
import { homonymLinks } from '../services/names';
import { CERT_EXTS, CERT_FILES_MAX, IManagerRequest, ISubmission, ITrainDept, ITrainState, ITraining, STATUS_LABEL, TrainingStore, addManager, autoApproveOn, certFileName, certLabel, checkCertFile, dday, deptList, deptManagers, extOf, isDeptManager, isExempt, isGone, isLate, isOverdue, isTarget, myDepts, needsAction, newTrainingId, remindTargets, requestHtml, requestResultHtml, statusOf, submittedAt, trainingHtml, withManagers } from '../services/training';
import { TrainingReminders } from '../services/trainingRemind';

import { PersonPicker } from './PersonPicker';
import { Sheet } from './Sheet';
import { FeatureIntro, FeaturePivot, FeatureTitle, Guide, useFirstTab } from './Guide';
import { useConfirm } from './Confirm';
import { IProps, ICtx, IRow, Tab, lower, when, fmtSize, period, STATUS_ICON, StatusChip, Tag, userIdOf, chatAdmins, rowsFor, counts, ReasonSheet } from './TrainingParts';
import { TrainingEditor } from './TrainingEditor';
import { DeptTab } from './TrainingDepts';

export function TrainingView(props: IProps): React.ReactElement {
  const { data, graph, config } = props;
  const store = React.useMemo(() => new TrainingStore(graph, data.settingsLoc, data.driveId), [graph, data.settingsLoc, data.driveId]);
  const reminders = React.useMemo(() => new TrainingReminders(graph, config), [graph, config]);
  const myEmail = lower(data.me.mail || data.me.userPrincipalName);
  const myName = shortName(data.me.displayName);
  const admin = isAdmin(config, data);
  const settings = data.settings;
  const thisYear = currentSchoolYear();
  const [year, setYear] = React.useState(thisYear);
  const [years, setYears] = React.useState<number[]>([]);
  const [list, setList] = React.useState<ITrainState[] | undefined>();
  const [failed, setFailed] = React.useState(0);
  const [err, setErr] = React.useState<string | undefined>();
  const [teachers, setTeachers] = React.useState<ITeacher[] | undefined>();
  const manager = admin || myDepts(settings, myEmail, false).length > 0;
  const linkReq = props.openId && props.openId.indexOf('req:') === 0 ? props.openId.slice(4) : undefined;
  const linkTraining = props.openId && !linkReq ? props.openId : undefined;
  const firstTab = useFirstTab('training', { manage: manager, depts: admin }) as Tab;
  const [tab, setTab] = React.useState<Tab>(linkReq && admin ? 'depts' : firstTab);

  const load = React.useCallback(() => {
    setErr(undefined);
    setList(undefined);
    store
      .list(year)
      .then((r) => {
        setList(r.items);
        setFailed(r.failed);
      })
      .catch((e: Error) => setErr(friendlyError(e)));
  }, [store, year]);
  React.useEffect(load, [load]);
  React.useEffect(() => {
    store
      .years()
      .then(setYears)
      .catch(() => setYears([]));
  }, [store]);
  React.useEffect(() => {
    loadTeacherList(graph, teacherSource(config, settings, DEFAULT_CONFIG.teacherGroupMail), data.me.userPrincipalName)
      .then(setTeachers)
      .catch(() => setTeachers([]));
  }, [graph, config, settings.teacherSource]);

  if (err)
    return (
      <MessageBar messageBarType={MessageBarType.error} isMultiline>
        연수를 읽지 못했습니다: {err} <Link onClick={load}>다시 시도</Link>
      </MessageBar>
    );
  if (!list) return <Spinner size={SpinnerSize.large} label="연수를 불러오는 중..." />;

  const ctx: ICtx = {
    ...props,
    store,
    reminders,
    list,
    year,
    thisYear: year === thisYear,
    myEmail,
    myName,
    admin,
    settings,
    teachers,
    today: isoDate(),
    update: (s) => setList((l) => (l ? (l.some((x) => x.t.id === s.t.id) ? l.map((x) => (x.t.id === s.t.id ? s : x)) : l.concat(s)) : l)),
    remove: (id) => setList((l) => (l ? l.filter((x) => x.t.id !== id) : l)),
    reload: load,
    link: (arg) => featureLink(props.appLink, `training:${arg}`),
    setSettings: props.onSettings
  };
  const allEmails = teachers && teachers.length ? teachers.map((t) => t.email) : undefined;
  const todo = list.filter((s) => s.t.required && !s.t.closed && isTarget(s.t, myEmail, allEmails) && needsAction(statusOf(s, myEmail))).length;
  const shownYears = years.indexOf(thisYear) >= 0 ? years : [thisYear].concat(years);

  return (
    <div>
      <div className={styles.lookupHead}>
        <div>
          <FeatureTitle feature="training" icon="📜" name="연수증 제출" />
          <FeatureIntro feature="training" />
        </div>
        <div className={styles.detailBtns}>
          {shownYears.length > 1 && (
            <select className={styles.trSelect} value={year} onChange={(e) => setYear(Number(e.target.value))} aria-label="학년도">
              {shownYears.map((y) => (
                <option key={y} value={y}>
                  {y}학년도
                </option>
              ))}
            </select>
          )}
          <button type="button" className={styles.pillBtn} onClick={load}>
            🔄 새로 고침
          </button>
        </div>
      </div>
      <Guide id="training" manager={manager} />
      <FeaturePivot
        feature="training"
        selected={tab}
        onSelect={(k) => setTab(k as Tab)}
        show={{ manage: manager, depts: admin }}
        suffix={{ mine: todo ? ` (${todo})` : '' }}
        headersOnly
      />
      {!ctx.thisYear && (
        <MessageBar messageBarType={MessageBarType.info} styles={{ root: { marginTop: 10 } }}>
          {year}학년도 연수를 보고 있습니다. 지난 학년도는 보기만 할 수 있습니다.
        </MessageBar>
      )}
      {failed > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginTop: 10 } }}>
          연수 {failed}개를 읽지 못했습니다. <Link onClick={load}>다시 시도</Link>
        </MessageBar>
      )}
      <div style={{ marginTop: 12 }}>
        {tab === 'mine' && <MineTab ctx={ctx} openId={linkTraining} />}
        {tab === 'manage' && manager && <ManageTab ctx={ctx} />}
        {tab === 'depts' && admin && <DeptTab ctx={ctx} focusReq={linkReq} />}
      </div>
    </div>
  );
}

// ================================================================ 내 연수

function MineTab({ ctx, openId }: { ctx: ICtx; openId?: string }): React.ReactElement {
  const [others, setOthers] = React.useState(false);
  const [open, setOpen] = React.useState<string | undefined>(openId);
  const [askReq, setAskReq] = React.useState(false);
  const [note, setNote] = React.useState<string | undefined>();
  const allEmails = ctx.teachers && ctx.teachers.length ? ctx.teachers.map((t) => t.email) : undefined;
  const mineOf = (s: ITrainState): boolean => isTarget(s.t, ctx.myEmail, allEmails) || !!submittedAt(s, ctx.myEmail);
  const rank = (s: ITrainState): number => {
    const st = statusOf(s, ctx.myEmail);
    if (s.t.closed) return 3;
    return needsAction(st) ? (s.t.required ? 0 : 1) : 2;
  };
  const sortFn = (a: ITrainState, b: ITrainState): number => rank(a) - rank(b) || (a.t.end < b.t.end ? -1 : a.t.end > b.t.end ? 1 : 0);
  const mine = ctx.list.filter(mineOf).sort(sortFn);
  const rest = ctx.list.filter((s) => !mineOf(s)).sort(sortFn);
  const reqTodo = mine.filter((s) => s.t.required && !s.t.closed && needsAction(statusOf(s, ctx.myEmail))).length;
  const cur = ctx.list.find((s) => s.t.id === open);
  // 바로가기로 연 연수를 찾지 못하면 한 줄
  const missingLink = !!openId && open === openId && !cur;

  const rows = (items: ITrainState[]): React.ReactElement => (
    <div className={styles.tableWrap}>
      <table className={`${styles.table} ${styles.trTable}`}>
        <thead>
          <tr>
            <th>부서</th>
            <th>연수</th>
            <th>기간</th>
            <th>상태</th>
            <th>할 일</th>
          </tr>
        </thead>
        <tbody>
          {items.map((s) => {
            const st = statusOf(s, ctx.myEmail);
            const at = submittedAt(s, ctx.myEmail);
            const over = isOverdue(s.t, ctx.today);
            return (
              <tr key={s.t.id}>
                <td className={styles.trNowrap}>{s.t.deptName}</td>
                <td>
                  <b>
                    {s.t.no}. {s.t.title}
                  </b>{' '}
                  <Tag required={s.t.required} />
                  {s.t.closed && <span className={styles.trTag}>마감</span>}
                </td>
                <td className={styles.trNowrap}>
                  {period(s.t)}
                  <div className={over && needsAction(st) ? styles.badText : styles.muted}>{s.t.closed ? '마감됨' : dday(s.t.end, ctx.today)}</div>
                </td>
                <td className={styles.trNowrap}>
                  <StatusChip st={st} required={s.t.required} late={isLate(s.t, at)} />
                  {at && <div className={styles.muted}>{when(at)} 냄</div>}
                </td>
                <td className={styles.trNowrap}>
                  <button type="button" className={needsAction(st) && !s.t.closed && ctx.thisYear ? styles.trMainBtn : styles.pillBtn} onClick={() => setOpen(s.t.id)}>
                    {needsAction(st) && !s.t.closed && ctx.thisYear ? (st === 'redo' ? '📎 다시 올리기' : '📎 올리기') : '보기'}
                  </button>
                </td>
              </tr>
            );
          })}
        </tbody>
      </table>
    </div>
  );

  return (
    <div>
      {note && (
        <MessageBar messageBarType={MessageBarType.success} isMultiline onDismiss={() => setNote(undefined)} styles={{ root: { marginBottom: 10 } }}>
          {note}
        </MessageBar>
      )}
      {missingLink && (
        <MessageBar messageBarType={MessageBarType.warning} styles={{ root: { marginBottom: 10 } }}>
          채팅에서 연 연수를 찾지 못했습니다. 담당자가 지웠거나 지난 학년도 연수일 수 있습니다.
        </MessageBar>
      )}
      <div className={styles.trSummary}>
        {mine.length === 0 ? (
          <span>들어야 할 연수가 아직 없습니다.</span>
        ) : reqTodo ? (
          <span>
            📌 아직 내지 않은 <b className={styles.badText}>필수 연수 {reqTodo}개</b>가 있습니다. 연수를 들은 뒤 연수증을 올려 주세요.
          </span>
        ) : (
          <span>🎉 필수 연수 연수증을 모두 냈습니다.</span>
        )}
      </div>
      {mine.length > 0 && rows(mine)}
      {rest.length > 0 && (
        <div style={{ marginTop: 14 }}>
          <button type="button" className={styles.linkBtn} onClick={() => setOthers(!others)} aria-expanded={others}>
            {others ? '▾' : '▸'} 다른 연수 {rest.length}개 보기(대상은 아니지만 스스로 들은 연수를 낼 때)
          </button>
          {others && <div style={{ marginTop: 8 }}>{rows(rest)}</div>}
        </div>
      )}
      <div className={styles.trFootRow}>
        <span className={styles.muted}>부서에서 연수 담당을 맡으셨나요?</span>
        <button type="button" className={styles.pillBtn} onClick={() => setAskReq(true)}>
          🙋 연수 담당자 요청
        </button>
      </div>
      {cur && <SubmitSheet ctx={ctx} s={cur} onClose={() => setOpen(undefined)} />}
      {askReq && <RequestSheet ctx={ctx} onClose={() => setAskReq(false)} onDone={(t) => setNote(t)} />}
    </div>
  );
}

// ---------------------------------------------------------------- 연수증 올리기

function SubmitSheet({ ctx, s, onClose }: { ctx: ICtx; s: ITrainState; onClose: () => void }): React.ReactElement {
  const st = statusOf(s, ctx.myEmail);
  const [sub, setSub] = React.useState<ISubmission | undefined | null>(null);
  const [redo, setRedo] = React.useState<{ reason?: string; by?: string } | undefined>();
  const [files, setFiles] = React.useState<File[]>([]);
  const [mode, setMode] = React.useState<'replace' | 'add'>('replace');
  const [busy, setBusy] = React.useState(false);
  const [step, setStep] = React.useState<{ text: string; pct?: number } | undefined>();
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const [drag, setDrag] = React.useState(false);
  const [ask, askEl] = useConfirm();
  const input = React.useRef<HTMLInputElement>(null);
  const t = s.t;
  const canSend = ctx.thisYear && !t.closed;

  React.useEffect(() => {
    let alive = true;
    ctx.store
      .mySubmission(t, ctx.myEmail)
      .then((x) => alive && setSub(x))
      .catch(() => alive && setSub(undefined));
    if (st === 'redo')
      ctx.store
        .redoNote(t, ctx.myEmail)
        .then((x) => alive && setRedo(x))
        .catch(() => undefined);
    return () => {
      alive = false;
    };
  }, [t.id, s.subs.length, st]);

  const label = certLabel({ name: ctx.myName, email: ctx.myEmail }, ctx.teachers || [], homonymLinks(ctx.settings));
  const problems = files.map(checkCertFile).filter((x): x is string => !!x);
  const add = (l: FileList | File[] | null): void => {
    if (!l) return;
    const arr = Array.prototype.slice.call(l) as File[];
    setMsg(undefined);
    setFiles((f) => f.concat(arr.filter((x) => !f.some((y) => y.name === x.name && y.size === x.size))).slice(0, CERT_FILES_MAX));
  };

  const openFile = async (id: string): Promise<void> => {
    // 팝업 막힘을 피하려고 창을 먼저 연다
    const w = window.open('', '_blank');
    try {
      const it = await ctx.store.certItem(id);
      if (!it) {
        if (w) w.close();
        setMsg({ ok: false, text: '파일을 찾지 못했습니다. SharePoint에서 지워졌을 수 있습니다. 다시 올려 주세요.' });
        return;
      }
      if (w) w.location.href = it.webUrl;
      else window.open(it.webUrl, '_blank');
    } catch (e) {
      if (w) w.close();
      setMsg({ ok: false, text: friendlyError(e) });
    }
  };

  const send = async (): Promise<void> => {
    if (!files.length || problems.length) return;
    const over = isOverdue(t, ctx.today);
    if (over && !(await ask(`마감일(${dueLabel(t.end)})이 지났습니다. 그래도 낼까요?\n• '늦게 제출'로 표시됩니다.`, '그래도 내기'))) return;
    setBusy(true);
    setMsg(undefined);
    try {
      const datas: { name: string; data: ArrayBuffer }[] = [];
      for (const f of files) datas.push({ name: f.name, data: await f.arrayBuffer() });
      setStep({ text: '연수증 올리는 중...', pct: 0 });
      const r = await ctx.store.submit(t, { name: ctx.myName, email: ctx.myEmail, label }, datas, sub ? mode : 'replace', (d, n) =>
        setStep({ text: `연수증 올리는 중 (${d}/${n})`, pct: d / n })
      );
      ctx.update(r.state);
      setSub(r.sub);
      setFiles([]);
      audit('training', '연수증 냄', datas.length, t.title.slice(0, 40));
      // 걸어 둔 예약 독촉에서 나는 뺀다(실패해도 제출은 된 것)
      if (t.remindDates && t.remindDates.length) ctx.reminders.clear(t.id, t.remindDates.filter((d) => d >= ctx.today), ctx.myEmail).catch(() => undefined);
      setMsg({ ok: true, text: `'${t.title}' 연수증을 냈습니다. ${r.sub.files.map((f) => f.name).join(', ')}` });
    } catch (e) {
      if (isGone(e)) {
        ctx.remove(t.id);
        setMsg({ ok: false, text: '담당자가 그사이 이 연수를 지웠습니다.' });
      } else setMsg({ ok: false, text: `내지 못했습니다: ${friendlyError(e)}` });
    } finally {
      setStep(undefined);
      setBusy(false);
    }
  };

  const withdraw = async (): Promise<void> => {
    if (!(await ask(`'${t.title}' 연수증 제출을 취소할까요?\n• 올린 파일도 지워집니다.`, '제출 취소', { cancelText: '닫기' }))) return;
    setBusy(true);
    setMsg(undefined);
    try {
      const r = await ctx.store.withdraw(t, ctx.myEmail);
      if (r) ctx.update(r);
      setSub(undefined);
      audit('training', '연수증 제출 취소', 1, t.title.slice(0, 40));
      setMsg({ ok: true, text: '제출을 취소했습니다.' });
    } catch (e) {
      setMsg({ ok: false, text: friendlyError(e) });
    } finally {
      setBusy(false);
    }
  };

  const samples = files.map((f, i) => certFileName(label, t.title, extOf(f.name), (mode === 'add' && sub ? sub.files.length : 0) + i));

  return (
    <Sheet title={`📜 ${t.no}. ${t.title}`} onClose={onClose} busy={busy} width={640}>
      {askEl}
      <div className={styles.trMeta}>
        <Tag required={t.required} /> <b>{t.deptName}</b> · {period(t)} · {t.closed ? '마감됨' : dday(t.end, ctx.today)}
      </div>
      {t.desc && <div className={styles.circBody}>{t.desc}</div>}
      {(t.link || (t.files && t.files.length > 0)) && (
        <div className={styles.circFiles}>
          {t.link && (
            <a href={t.link} target="_blank" rel="noreferrer">
              🔗 연수 바로 가기
            </a>
          )}
          {(t.files || []).map((f) => (
            <a key={f.url} href={f.url} target="_blank" rel="noreferrer">
              📎 {f.name} <span className={styles.muted}>{fmtSize(f.size)}</span>
            </a>
          ))}
        </div>
      )}
      {isExempt(t, ctx.myEmail) && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline styles={{ root: { marginTop: 10 } }}>
          담당자가 &apos;해당 없음&apos;으로 표시했습니다{isExempt(t, ctx.myEmail)!.reason ? `(${isExempt(t, ctx.myEmail)!.reason})` : ''}. 내지 않아도 됩니다.
        </MessageBar>
      )}
      {st === 'redo' && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginTop: 10 } }}>
          담당자가 다시 내 달라고 요청했습니다.{redo && redo.reason ? ` 까닭: ${redo.reason}` : ''}
        </MessageBar>
      )}
      {st === 'ok' && (
        <MessageBar messageBarType={MessageBarType.success} styles={{ root: { marginTop: 10 } }}>
          담당자가 확인을 마쳤습니다.
        </MessageBar>
      )}

      <h4 className={styles.mySetHead}>내가 낸 연수증</h4>
      {sub === null ? (
        <Spinner size={SpinnerSize.small} label="확인 중..." />
      ) : !sub ? (
        <p className={styles.muted}>아직 내지 않았습니다.</p>
      ) : (
        <div className={styles.circFiles}>
          {sub.files.map((f) => (
            <button key={f.id} type="button" className={styles.linkBtn} onClick={() => openFile(f.id)}>
              📄 {f.name} <span className={styles.muted}>{fmtSize(f.size)}</span>
            </button>
          ))}
          <span className={styles.muted}>{when(sub.at)}에 냄</span>
        </div>
      )}

      {canSend && (
        <>
          <h4 className={styles.mySetHead}>{sub ? '연수증 바꾸기·더 내기' : '연수증 올리기'}</h4>
          {sub && (
            <div className={styles.trRadio} role="radiogroup" aria-label="올리는 방법">
              <label>
                <input type="radio" checked={mode === 'replace'} onChange={() => setMode('replace')} disabled={busy} /> 낸 파일을 지우고 새로 내기
              </label>
              <label>
                <input type="radio" checked={mode === 'add'} onChange={() => setMode('add')} disabled={busy} /> 낸 파일에 더 붙이기(연수증이 여러 장일 때)
              </label>
            </div>
          )}
          <div
            className={`${styles.drop} ${styles.dropSmall} ${drag ? styles.active : ''}`}
            role="button"
            tabIndex={0}
            onClick={() => !busy && input.current?.click()}
            onKeyDown={(e) => (e.key === 'Enter' || e.key === ' ') && !busy && input.current?.click()}
            onDragOver={(e) => {
              e.preventDefault();
              setDrag(true);
            }}
            onDragLeave={() => setDrag(false)}
            onDrop={(e) => {
              e.preventDefault();
              setDrag(false);
              if (!busy) add(e.dataTransfer.files);
            }}
          >
            📎 연수증 PDF(또는 휴대폰으로 찍은 사진)를 끌어다 놓거나 눌러서 골라 주세요
            <input
              ref={input}
              type="file"
              multiple
              hidden
              accept={CERT_EXTS.map((x) => `.${x}`).join(',')}
              onChange={(e) => {
                const l = e.target.files ? (Array.prototype.slice.call(e.target.files) as File[]) : [];
                e.target.value = '';
                add(l);
              }}
            />
          </div>
          {files.length > 0 && (
            <div className={styles.fileChips}>
              {files.map((f, i) => (
                <span key={`${f.name}|${f.size}`} className={`${styles.selChip} ${checkCertFile(f) ? styles.missChip : ''}`}>
                  📄 {f.name} → <b>{samples[i]}</b>
                  {!busy && (
                    <button type="button" onClick={() => setFiles(files.filter((x) => x !== f))} aria-label={`${f.name} 빼기`}>
                      ✕
                    </button>
                  )}
                </span>
              ))}
            </div>
          )}
          {problems.length > 0 && (
            <ul className={styles.errText}>
              {problems.map((p) => (
                <li key={p}>{p}</li>
              ))}
            </ul>
          )}
          <p className={styles.muted}>
            파일 이름은 &apos;{label}_{t.title}&apos;처럼 자동으로 바뀌어 {t.deptName} 연수 폴더에 저장됩니다.
          </p>
        </>
      )}
      {!canSend && !ctx.thisYear && <p className={styles.muted}>지난 학년도 연수는 낼 수 없습니다.</p>}
      {!canSend && ctx.thisYear && t.closed && <p className={styles.muted}>담당자가 마감한 연수입니다. 내야 하면 담당자에게 여쭤 주세요.</p>}
      {step && <ProgressIndicator label={step.text} percentComplete={step.pct} />}
      {msg && (
        <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.error} isMultiline styles={{ root: { marginTop: 10 } }}>
          {msg.text}
        </MessageBar>
      )}
      <div className={styles.composeSend}>
        {canSend && <PrimaryButton text={sub ? (mode === 'add' ? '더 내기' : '새로 내기') : '연수증 내기'} disabled={busy || !files.length || problems.length > 0} onClick={send} />}
        {canSend && sub && <DefaultButton text="제출 취소" disabled={busy} onClick={withdraw} />}
        <DefaultButton text="닫기" disabled={busy} onClick={onClose} />
      </div>
    </Sheet>
  );
}

// ---------------------------------------------------------------- 담당자 요청(선생님)

function RequestSheet({ ctx, onClose, onDone }: { ctx: ICtx; onClose: () => void; onDone: (text: string) => void }): React.ReactElement {
  const depts = deptList(ctx.settings);
  const [dept, setDept] = React.useState<string>('');
  const [note, setNote] = React.useState('');
  const [busy, setBusy] = React.useState(false);
  const [err, setErr] = React.useState<string | undefined>();
  const auto = autoApproveOn(ctx.settings);
  const d = depts.find((x) => x.id === dept);
  const already = !!d && isDeptManager(ctx.settings, d.id, ctx.myEmail);

  const send = async (): Promise<void> => {
    if (!d || already) return;
    setBusy(true);
    setErr(undefined);
    const r: IManagerRequest = {
      id: newTrainingId(ctx.myEmail),
      deptId: d.id,
      deptName: d.name,
      by: ctx.myName,
      byEmail: ctx.myEmail,
      byId: ctx.data.me.id,
      note: note.trim() || undefined,
      at: new Date().toISOString(),
      state: auto ? 'auto' : 'wait'
    };
    try {
      if (auto) {
        // 자동 허락: 학교 설정에 바로 넣는다(다른 분이 그사이 바꾼 칸은 saveSettings가 합친다)
        const next = await saveSettingsAs(ctx.graph, ctx.data, addManager(ctx.settings, d.id, { name: ctx.myName, email: ctx.myEmail }), 'training', ctx.myName);
        ctx.setSettings(next);
        r.doneBy = '자동 허락';
        r.doneAt = r.at;
      }
      await ctx.store.saveRequest(r);
      const c = await chatAdmins(ctx, requestHtml({ r, auto, appName: ctx.appName, link: ctx.link(`req:${r.id}`) }));
      audit('training', auto ? '연수 담당자 자동 허락' : '연수 담당자 요청', 1, d.name);
      onDone(
        auto
          ? `${d.name} 연수 담당자가 되었습니다. 연수 관리 탭에서 연수를 등록할 수 있습니다.${c.failed.length ? ` (관리자 ${c.failed.join(', ')} 선생님께는 알림을 못 보냈습니다)` : ''}`
          : `${d.name} 연수 담당자를 요청했습니다. 관리자가 허락하면 채팅으로 알려 드립니다.${c.failed.length ? ` (관리자 ${c.failed.join(', ')} 선생님께는 알림을 못 보냈습니다)` : ''}`
      );
      onClose();
    } catch (e) {
      setErr(friendlyError(e));
    } finally {
      setBusy(false);
    }
  };

  return (
    <Sheet title="🙋 연수 담당자 요청" onClose={onClose} busy={busy} width={520}>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        부서에서 연수 안내·연수증 확인을 맡으셨으면 요청해 주세요. {auto ? '지금은 요청하면 바로 담당자가 되고 관리자에게 알림이 갑니다.' : '관리자가 허락하면 담당자가 됩니다.'}
      </p>
      {depts.length === 0 ? (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          아직 관리자가 부서를 만들지 않았습니다. 관리자에게 부서를 만들어 달라고 알려 주세요.
        </MessageBar>
      ) : (
        <div className={styles.trChoice} role="radiogroup" aria-label="부서">
          {depts.map((x) => {
            const mineAlready = isDeptManager(ctx.settings, x.id, ctx.myEmail);
            return (
              <button
                key={x.id}
                type="button"
                role="radio"
                aria-checked={dept === x.id}
                className={`${styles.trChoiceBtn} ${dept === x.id ? styles.trChoiceOn : ''}`}
                disabled={busy || mineAlready}
                onClick={() => setDept(x.id)}
              >
                {x.name}
                {mineAlready ? ' (담당 중)' : ''}
              </button>
            );
          })}
        </div>
      )}
      <TextField label="한마디(선택)" placeholder="예: 연구부 연수 담당입니다." value={note} maxLength={200} onChange={(_, v) => setNote(v || '')} disabled={busy} />
      {err && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline styles={{ root: { marginTop: 10 } }}>
          {err}
        </MessageBar>
      )}
      <div className={styles.composeSend}>
        <PrimaryButton text={busy ? '보내는 중...' : auto ? '담당자 되기' : '요청 보내기'} disabled={busy || !d || already} onClick={send} />
        <DefaultButton text="닫기" disabled={busy} onClick={onClose} />
      </div>
    </Sheet>
  );
}

// ================================================================ 연수 관리(담당자)

function ManageTab({ ctx }: { ctx: ICtx }): React.ReactElement {
  const depts = myDepts(ctx.settings, ctx.myEmail, ctx.admin);
  // 처음 고를 부서: 내가 맡은 부서 → 연수가 있는 부서 → 맨 앞
  const [dept, setDept] = React.useState<string>(() => {
    const own = depts.find((x) => isDeptManager(ctx.settings, x.id, ctx.myEmail));
    const used = depts.find((x) => ctx.list.some((s) => s.t.deptId === x.id));
    return (own || used || depts[0] || { id: '' }).id;
  });
  const [sel, setSel] = React.useState<string | undefined>();
  const [edit, setEdit] = React.useState<ITraining | 'new' | undefined>();
  const [view, setView] = React.useState<'list' | 'matrix'>('list');
  const [handover, setHandover] = React.useState<ITrainDept | undefined>();
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  if (!depts.length)
    return (
      <div className={styles.empty}>
        <div className={styles.emptyIcon}>🗂️</div>
        <p>{ctx.admin ? '부서가 없습니다. 부서·담당자 탭에서 부서를 먼저 만들어 주세요.' : '맡은 부서가 없습니다.'}</p>
      </div>
    );
  const d = depts.find((x) => x.id === dept) || depts[0];
  const items = ctx.list.filter((s) => s.t.deptId === d.id).sort((a, b) => b.t.no - a.t.no);
  const cur = items.find((s) => s.t.id === sel);
  const canHandover = ctx.admin || isDeptManager(ctx.settings, d.id, ctx.myEmail);

  return (
    <div>
      <div className={styles.trDeptRow}>
        <div className={styles.trChoice} role="tablist" aria-label="부서">
          {depts.map((x) => (
            <button
              key={x.id}
              type="button"
              role="tab"
              aria-selected={x.id === d.id}
              className={`${styles.trChoiceBtn} ${x.id === d.id ? styles.trChoiceOn : ''}`}
              onClick={() => {
                setDept(x.id);
                setSel(undefined);
              }}
            >
              {x.name}
            </button>
          ))}
        </div>
        <span className={styles.spacer} />
        <span className={styles.muted}>담당: {deptManagers(ctx.settings, d.id).map((p) => p.name).join(', ') || '없음'}</span>
        {canHandover && (
          <button type="button" className={styles.pillBtn} onClick={() => setHandover(d)}>
            👥 담당자 바꾸기
          </button>
        )}
      </div>
      {msg && (
        <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.error} isMultiline onDismiss={() => setMsg(undefined)} styles={{ root: { marginTop: 8 } }}>
          {msg.text}
        </MessageBar>
      )}
      <div className={styles.trToolbar}>
        <div className={styles.trChoice} role="radiogroup" aria-label="보기">
          <button type="button" role="radio" aria-checked={view === 'list'} className={`${styles.trChoiceBtn} ${view === 'list' ? styles.trChoiceOn : ''}`} onClick={() => setView('list')}>
            📋 연수별
          </button>
          <button type="button" role="radio" aria-checked={view === 'matrix'} className={`${styles.trChoiceBtn} ${view === 'matrix' ? styles.trChoiceOn : ''}`} onClick={() => setView('matrix')}>
            📊 선생님×연수 현황표
          </button>
        </div>
        <span className={styles.spacer} />
        {ctx.thisYear && <PrimaryButton text="＋ 연수 등록" onClick={() => setEdit('new')} />}
      </div>
      {items.length === 0 ? (
        <div className={styles.empty}>
          <div className={styles.emptyIcon}>📜</div>
          <p>{d.name}에 등록한 연수가 없습니다. ＋ 연수 등록을 눌러 주세요.</p>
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
              const c = counts(ctx, s);
              return (
                <button key={s.t.id} type="button" className={`${styles.courseItem} ${cur && cur.t.id === s.t.id ? styles.courseOn : ''}`} onClick={() => setSel(s.t.id)}>
                  <span className={styles.courseMain}>
                    <b>
                      {s.t.no}. {s.t.title}
                    </b>
                    <span className={styles.muted}>
                      {s.t.required ? '필수' : '선택'} · {period(s.t)}
                      {s.t.closed ? ' · 마감' : ''}
                    </span>
                  </span>
                  <span className={styles.trCount}>
                    {c.done}/{c.total}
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
              <p className={styles.muted}>왼쪽에서 연수를 고르면 선생님별 제출 현황을 봅니다.</p>
            )}
          </div>
        </div>
      )}
      {edit && (
        <TrainingEditor
          ctx={ctx}
          depts={depts}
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
        <PersonPicker
          graph={ctx.graph}
          data={ctx.data}
          config={ctx.config}
          title={`${handover.name} 연수 담당자 바꾸기`}
          subText="선생님을 넣거나 빼서 인수인계할 수 있습니다. 관리자는 담당자가 없어도 모든 부서를 관리합니다."
          initial={deptManagers(ctx.settings, handover.id)}
          notifyLabel="새로 들어온 선생님께 채팅으로 알리기"
          warn={(l) => (!ctx.admin && !l.some((p) => lower(p.email) === ctx.myEmail) ? '선생님 자신이 빠져 있어 저장하면 이 부서 연수를 더는 관리할 수 없습니다.' : undefined)}
          onSave={async (l, notify) => {
            const before = deptManagers(ctx.settings, handover.id);
            const next = await saveSettingsAs(ctx.graph, ctx.data, withManagers(ctx.settings, handover.id, l.map((p) => ({ name: p.name, email: lower(p.email) }))), 'training', ctx.myName);
            ctx.setSettings(next);
            audit('training', '연수 담당자 바꿈', l.length, handover.name);
            if (notify) {
              const added = l.filter((p) => !before.some((b) => lower(b.email) === lower(p.email)));
              for (const p of added) {
                const id = await userIdOf(ctx, p).catch(() => undefined);
                if (id && id !== ctx.data.me.id)
                  await ctx.graph
                    .sendOneOnOne(
                      ctx.data.me.id,
                      id,
                      requestResultHtml({
                        r: { id: '', deptId: handover.id, deptName: handover.name, by: p.name, byEmail: p.email || '', byId: id, at: '', state: 'ok' },
                        ok: true,
                        appName: ctx.appName,
                        link: featureLink(ctx.appLink, 'training')
                      })
                    )
                    .catch(() => undefined);
              }
            }
          }}
          onDismiss={() => setHandover(undefined)}
        />
      )}
    </div>
  );
}

// ---------------------------------------------------------------- 연수 하나: 선생님별 현황

function TrainingDetail({ ctx, s, onEdit, onRemoved }: { ctx: ICtx; s: ITrainState; onEdit: () => void; onRemoved: (text: string) => void }): React.ReactElement {
  const t = s.t;
  const [only, setOnly] = React.useState<'all' | 'todo' | 'check'>('all');
  const [busy, setBusy] = React.useState(false);
  const [step, setStep] = React.useState<{ text: string; pct?: number } | undefined>();
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const [chat, setChat] = React.useState<'notice' | 'remind' | undefined>();
  const [ask, askEl] = useConfirm();
  const [reasonFor, setReasonFor] = React.useState<{ row: IRow; kind: 'redo' | 'exempt' } | undefined>();
  const rows = rowsFor(ctx, s);
  const c = counts(ctx, s);
  const canEdit = ctx.thisYear;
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

  const fail = (e: unknown): void => {
    if (isGone(e)) {
      ctx.remove(t.id);
      onRemoved('그사이 다른 분이 이 연수를 지웠습니다.');
    } else setMsg({ ok: false, text: friendlyError(e) });
  };

  const openCert = async (r: IRow): Promise<void> => {
    const w = window.open('', '_blank');
    try {
      const sub = await ctx.store.submissionOf(t, r.email);
      const first = sub && sub.files[0];
      const it = first ? await ctx.store.certItem(first.id) : undefined;
      if (!it) {
        if (w) w.close();
        setMsg({ ok: false, text: `${r.name} 선생님 연수증 파일을 찾지 못했습니다. SharePoint에서 지워졌을 수 있습니다. 폴더 열기로 확인해 주세요.` });
        return;
      }
      if (sub && sub.files.length > 1) setMsg({ ok: true, text: `${r.name} 선생님은 연수증 ${sub.files.length}장을 냈습니다. 첫 장을 열었고, 나머지는 폴더에서 볼 수 있습니다.` });
      if (w) w.location.href = it.webUrl;
      else window.open(it.webUrl, '_blank');
    } catch (e) {
      if (w) w.close();
      fail(e);
    }
  };

  const review = async (r: IRow, state: 'ok' | 'redo' | undefined, reason?: string): Promise<void> => {
    setBusy(true);
    setMsg(undefined);
    try {
      const next = await ctx.store.review(t, r.email, state, ctx.myName, reason);
      ctx.update(next);
      audit('training', state === 'ok' ? '연수증 확인' : state === 'redo' ? '연수증 다시 요청' : '연수증 확인 지움', 1, `${t.title.slice(0, 30)} ${r.name}`);
      if (state === 'redo' && r.id) {
        try {
          await ctx.graph.sendOneOnOne(ctx.data.me.id, r.id, trainingHtml({ t, kind: 'redo', name: r.name, from: ctx.myName, appName: ctx.appName, link: ctx.link(t.id), reason }));
          setMsg({ ok: true, text: `${r.name} 선생님께 다시 내 달라고 채팅으로 알렸습니다.` });
        } catch {
          setMsg({ ok: false, text: `다시 제출 요청은 저장했지만 ${r.name} 선생님께 채팅을 보내지 못했습니다.` });
        }
      }
    } catch (e) {
      fail(e);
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
      if (on && t.remindDates) ctx.reminders.clear(t.id, t.remindDates.filter((d) => d >= ctx.today), r.email).catch(() => undefined);
    } catch (e) {
      fail(e);
    } finally {
      setBusy(false);
    }
  };

  const toggleClose = async (): Promise<void> => {
    const closing = !t.closed;
    if (closing && !(await ask(`'${t.title}'을(를) 마감할까요?\n• 선생님들이 더는 연수증을 낼 수 없습니다.\n• 걸어 둔 예약 독촉도 지웁니다.`, '마감하기'))) return;
    setBusy(true);
    try {
      const next = await ctx.store.patch(t, (l) => ({ ...l, closed: closing, updatedBy: ctx.myName, updatedAt: new Date().toISOString() }));
      ctx.update(next);
      if (closing && t.remindDates) await ctx.reminders.clear(t.id, t.remindDates.filter((d) => d >= ctx.today)).catch(() => undefined);
      audit('training', closing ? '연수 마감' : '연수 마감 풂', 1, t.title.slice(0, 40));
      setMsg({ ok: true, text: closing ? '마감했습니다.' : '마감을 풀었습니다. 다시 낼 수 있습니다.' });
    } catch (e) {
      fail(e);
    } finally {
      setBusy(false);
    }
  };

  const remove = async (): Promise<void> => {
    if (
      !(await ask(
        `'${t.title}' 연수를 지울까요?\n• 앱 목록과 제출 기록이 지워집니다.\n• SharePoint의 연수증 폴더와 파일은 남겨 둡니다(실수로 연수증을 잃지 않게).\n• 걸어 둔 예약 독촉도 지웁니다.`,
        '연수 지우기'
      ))
    )
      return;
    setBusy(true);
    try {
      if (t.remindDates) await ctx.reminders.clear(t.id, t.remindDates.filter((d) => d >= ctx.today)).catch(() => undefined);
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
      const out: { path: string; data: ArrayBuffer }[] = [];
      for (let i = 0; i < files.length; i++) {
        setStep({ text: `내려받는 중 (${i + 1}/${files.length}) ${files[i].name}`, pct: (i + 1) / files.length });
        out.push({ path: files[i].name, data: await ctx.store.download(files[i]) });
      }
      setStep({ text: 'zip으로 묶는 중...' });
      saveBlob(await buildZip(out), `${safeFileName(`${t.deptName} ${t.no}. ${t.title} 연수증`)}.zip`);
      audit('training', '연수증 zip 받음', out.length, t.title.slice(0, 40));
    } catch (e) {
      fail(e);
    } finally {
      setStep(undefined);
      setBusy(false);
    }
  };

  const excel = async (): Promise<void> => {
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
      ws.addRow({ name: r.name, dept: r.dept || '', email: r.email, st: STATUS_LABEL[st], at: at ? when(at) : '', note: ex ? ex.reason : isLate(t, at) ? '늦게 제출' : '' });
    });
    ws.getRow(1).font = { bold: true };
    ws.insertRow(1, [`${t.deptName} ${t.no}. ${t.title} — 제출 ${c.done}/${c.total}명 (${isoDate()} 기준)`]);
    ws.getRow(1).font = { bold: true, size: 13 };
    ws.mergeCells('A1:F1');
    const buf = await wb.xlsx.writeBuffer();
    saveBlob(new Blob([buf], { type: XLSX_TYPE }), `${safeFileName(`연수증 제출 현황 - ${t.title}`)}.xlsx`);
  };

  return (
    <div className={styles.trDetail}>
      {askEl}
      <div className={styles.trDetailHead}>
        <div>
          <h3 style={{ margin: 0 }}>
            {t.no}. {t.title} <Tag required={t.required} />
            {t.closed && <span className={styles.trTag}>마감</span>}
          </h3>
          <div className={styles.muted}>
            {period(t)} · {t.target === 'all' ? '모든 선생님' : `고른 선생님 ${(t.people || []).length}명`} · {t.by} 선생님 등록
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
      <div className={styles.detailBtns} style={{ flexWrap: 'wrap', marginBottom: 8 }}>
        {t.folderUrl && (
          <a className={styles.pillBtn} href={t.folderUrl} target="_blank" rel="noreferrer">
            📂 폴더 열기
          </a>
        )}
        <button type="button" className={styles.pillBtn} disabled={busy} onClick={zip}>
          📦 zip 받기
        </button>
        <button type="button" className={styles.pillBtn} disabled={busy} onClick={excel}>
          📥 현황 엑셀
        </button>
        {canEdit && (
          <>
            <button type="button" className={styles.pillBtn} disabled={busy} onClick={() => setChat('notice')}>
              📣 안내 보내기
            </button>
            <button type="button" className={styles.pillBtn} disabled={busy || !todo.length || t.closed} onClick={() => setChat('remind')}>
              ⏰ 미제출 {todo.length}명 독촉
            </button>
            <button type="button" className={styles.pillBtn} disabled={busy} onClick={onEdit}>
              ✏️ 고치기
            </button>
            <button type="button" className={styles.pillBtn} disabled={busy} onClick={toggleClose}>
              {t.closed ? '🔓 마감 풀기' : '🔒 마감'}
            </button>
            <button type="button" className={styles.pillBtn} disabled={busy} onClick={remove}>
              🗑 지우기
            </button>
          </>
        )}
      </div>
      {step && <ProgressIndicator label={step.text} percentComplete={step.pct} />}
      {msg && (
        <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.error} isMultiline onDismiss={() => setMsg(undefined)} styles={{ root: { marginBottom: 8 } }}>
          {msg.text}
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
      <div className={styles.tableWrap}>
        <table className={`${styles.table} ${styles.trTable}`}>
          <thead>
            <tr>
              <th>선생님</th>
              <th>상태</th>
              <th>낸 때</th>
              <th>확인</th>
            </tr>
          </thead>
          <tbody>
            {shown.map((r) => {
              const st = statusOf(s, r.email);
              const at = submittedAt(s, r.email);
              const ex = isExempt(t, r.email);
              const target = isTarget(t, r.email, t.target === 'all' ? (ctx.teachers || []).map((x) => x.email) : undefined);
              return (
                <tr key={r.email}>
                  <td className={styles.trNowrap}>
                    {r.name}
                    {r.dept && <div className={styles.muted}>{r.dept}</div>}
                    {!target && <div className={styles.muted}>대상 아님(스스로 냄)</div>}
                  </td>
                  <td className={styles.trNowrap}>
                    <StatusChip st={st} required={t.required} late={isLate(t, at)} />
                    {ex && ex.reason && <div className={styles.muted}>{ex.reason}</div>}
                  </td>
                  <td className={styles.trNowrap}>
                    {at ? (
                      <button type="button" className={styles.linkBtn} onClick={() => openCert(r)} title="연수증 열기">
                        📄 {when(at)}
                      </button>
                    ) : (
                      <span className={styles.muted}>—</span>
                    )}
                  </td>
                  <td className={styles.trNowrap}>
                    {canEdit && at && st !== 'ok' && (
                      <button type="button" className={styles.pillBtn} disabled={busy} onClick={() => review(r, 'ok')}>
                        ✅ 확인
                      </button>
                    )}
                    {canEdit && at && st !== 'redo' && (
                      <button type="button" className={styles.pillBtn} disabled={busy || !r.id} onClick={() => setReasonFor({ row: r, kind: 'redo' })}>
                        ↩️ 다시 요청
                      </button>
                    )}
                    {canEdit && (st === 'ok' || st === 'redo') && (
                      <button type="button" className={styles.pillBtn} disabled={busy} onClick={() => review(r, undefined)}>
                        확인 지우기
                      </button>
                    )}
                    {canEdit && !at && !ex && (
                      <button type="button" className={styles.pillBtn} disabled={busy} onClick={() => setReasonFor({ row: r, kind: 'exempt' })}>
                        ➖ 해당 없음
                      </button>
                    )}
                    {canEdit && ex && (
                      <button type="button" className={styles.pillBtn} disabled={busy} onClick={() => setExempt(r, false)}>
                        다시 대상으로
                      </button>
                    )}
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
      {shown.length === 0 && <p className={styles.muted}>보일 선생님이 없습니다.</p>}
      {reasonFor && (
        <ReasonSheet
          title={reasonFor.kind === 'redo' ? `${reasonFor.row.name} 선생님께 다시 제출 요청` : `${reasonFor.row.name} 선생님 '해당 없음'`}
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
      {chat && <ChatSheet ctx={ctx} s={s} kind={chat} rows={chat === 'remind' ? todo : rows.filter((r) => lower(r.email) !== ctx.myEmail && statusOf(s, r.email) !== 'exempt')} onClose={() => setChat(undefined)} />}
    </div>
  );
}

// ---------------------------------------------------------------- 안내·독촉 채팅

function ChatSheet({ ctx, s, kind, rows, onClose }: { ctx: ICtx; s: ITrainState; kind: 'notice' | 'remind'; rows: IRow[]; onClose: () => void }): React.ReactElement {
  const [picked, setPicked] = React.useState<string[]>(rows.map((r) => r.email));
  const [note, setNote] = React.useState('');
  const [busy, setBusy] = React.useState(false);
  const [step, setStep] = React.useState<{ text: string; pct?: number } | undefined>();
  const [result, setResult] = React.useState<{ ok: number; failed: IRow[] } | undefined>();
  const [ask, askEl] = useConfirm();
  const targets = rows.filter((r) => picked.indexOf(r.email) >= 0);
  const preview = targets[0];

  const send = async (list: IRow[]): Promise<void> => {
    if (!list.length) return;
    if (!result && list.length > 30 && !(await ask(`${list.length}명께 1:1 채팅을 보냅니다.\n• 1분에 20명쯤 보내니 이 창을 닫지 말고 기다려 주세요.`, `${list.length}명께 보내기`))) return;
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
    for (let i = 0; i < send.length; i++) {
      const r = send[i];
      setStep({ text: `채팅 보내는 중 (${i + 1}/${send.length}) ${r.name} 선생님`, pct: (i + 1) / send.length });
      try {
        const id = r.id || (await userIdOf(ctx, r));
        if (!id) throw new Error('계정 없음');
        await ctx.graph.sendOneOnOne(ctx.data.me.id, id, trainingHtml({ t: fresh.t, kind, name: r.name, from: ctx.myName, appName: ctx.appName, link: ctx.link(fresh.t.id), note }));
      } catch {
        failed.push(r);
      }
    }
    audit('training', kind === 'notice' ? '연수 안내 보냄' : '연수증 독촉 보냄', send.length - failed.length, s.t.title.slice(0, 40));
    setResult({ ok: (result ? result.ok : 0) + send.length - failed.length, failed });
    setStep(undefined);
    setBusy(false);
  };

  return (
    <Sheet title={kind === 'notice' ? `📣 '${s.t.title}' 안내 보내기` : `⏰ '${s.t.title}' 미제출 독촉`} onClose={onClose} busy={busy} width={640}>
      {askEl}
      <p className={styles.muted} style={{ marginTop: 0 }}>
        {kind === 'notice' ? '대상 선생님께 연수 안내를 1:1 채팅으로 보냅니다(해당 없음인 분은 뺐습니다).' : '아직 내지 않았거나 다시 내 달라고 한 선생님께 보냅니다. 보내기 직전에 그사이 낸 분은 뺍니다.'}
      </p>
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
            {r.name}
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
            <div dangerouslySetInnerHTML={{ __html: trainingHtml({ t: s.t, kind, name: preview.name, from: ctx.myName, appName: ctx.appName, link: ctx.link(s.t.id), note }) }} />
          </div>
        </>
      )}
      {step && <ProgressIndicator label={step.text} percentComplete={step.pct} />}
      {result && (
        <MessageBar messageBarType={result.failed.length ? MessageBarType.warning : MessageBarType.success} isMultiline styles={{ root: { marginTop: 10 } }}>
          {result.ok}명께 보냈습니다.{result.failed.length ? ` 못 보낸 분: ${result.failed.map((r) => r.name).join(', ')}` : ''}
        </MessageBar>
      )}
      <div className={styles.composeSend}>
        {!result && <PrimaryButton text={`${targets.length}명께 보내기`} disabled={busy || !targets.length} onClick={() => send(targets)} />}
        {result && result.failed.length > 0 && <PrimaryButton text={`못 보낸 ${result.failed.length}명께 다시`} disabled={busy} onClick={() => send(result.failed)} />}
        <DefaultButton text="닫기" disabled={busy} onClick={onClose} />
      </div>
    </Sheet>
  );
}

// ---------------------------------------------------------------- 부서 현황표(선생님 × 연수)

function DeptMatrix({ ctx, dept, items, onPick }: { ctx: ICtx; dept: ITrainDept; items: ITrainState[]; onPick: (id: string) => void }): React.ReactElement {
  const [onlyTodo, setOnlyTodo] = React.useState(false);
  const cols = items.slice().sort((a, b) => a.t.no - b.t.no);
  // 모든 연수의 줄을 합친다(이메일 기준)
  const map: { [email: string]: IRow } = {};
  cols.forEach((s) => rowsFor(ctx, s).forEach((r) => (map[r.email] = map[r.email] || r)));
  let rows = Object.keys(map)
    .map((k) => map[k])
    .sort((a, b) => (a.name < b.name ? -1 : a.name > b.name ? 1 : 0));
  const inCol = (s: ITrainState, r: IRow): boolean => rowsFor(ctx, s).some((x) => x.email === r.email);
  if (onlyTodo) rows = rows.filter((r) => cols.some((s) => inCol(s, r) && s.t.required && needsAction(statusOf(s, r.email))));

  const excel = async (): Promise<void> => {
    const ExcelJS = await loadExcelJS();
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('현황표');
    ws.addRow(['선생님', '부서', ...cols.map((s) => `${s.t.no}. ${s.t.title}(${s.t.required ? '필수' : '선택'})`)]);
    rows.forEach((r) => ws.addRow([r.name, r.dept || '', ...cols.map((s) => (inCol(s, r) ? STATUS_LABEL[statusOf(s, r.email)] : ''))]));
    ws.getRow(1).font = { bold: true };
    ws.columns.forEach((c, i) => (c.width = i < 2 ? 14 : 18));
    const buf = await wb.xlsx.writeBuffer();
    saveBlob(new Blob([buf], { type: XLSX_TYPE }), `${safeFileName(`${dept.name} 연수증 현황표 ${isoDate()}`)}.xlsx`);
  };

  return (
    <div>
      <div className={styles.trToolbar}>
        <Checkbox label="필수 연수 미제출이 있는 선생님만" checked={onlyTodo} onChange={(_, c) => setOnlyTodo(!!c)} />
        <span className={styles.spacer} />
        <button type="button" className={styles.pillBtn} onClick={excel}>
          📥 현황표 엑셀
        </button>
      </div>
      <div className={styles.tableWrap}>
        <table className={`${styles.table} ${styles.matrix}`}>
          <thead>
            <tr>
              <th className={styles.sticky}>선생님</th>
              {cols.map((s) => (
                <th key={s.t.id}>
                  <button type="button" className={styles.linkBtn} onClick={() => onPick(s.t.id)} title="이 연수 현황 보기">
                    {s.t.no}. {s.t.title}
                  </button>
                  <div>
                    <Tag required={s.t.required} />
                  </div>
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {rows.map((r) => (
              <tr key={r.email}>
                <td className={styles.sticky}>{r.name}</td>
                {cols.map((s) => {
                  if (!inCol(s, r))
                    return (
                      <td key={s.t.id} className={styles.no}>
                        ·
                      </td>
                    );
                  const st = statusOf(s, r.email);
                  return (
                    <td key={s.t.id} className={needsAction(st) ? (s.t.required ? styles.trCellBad : styles.no) : styles.yes} title={STATUS_LABEL[st]}>
                      {STATUS_ICON[st]}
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
                const c = counts(ctx, s);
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
      <p className={styles.muted}>✔ 제출 · ✅ 확인 완료 · ✖ 미제출 · ↩️ 다시 요청 · ➖ 해당 없음 · · 대상 아님. 연수 이름을 누르면 그 연수 현황으로 갑니다.</p>
    </div>
  );
}

// 다른 화면(처음 화면 등)에서 쓰는 '아직 낼 필수 연수' 세기
export function requiredTodo(list: ITrainState[], email: string, allEmails?: string[]): ITrainState[] {
  return list.filter((s) => s.t.required && !s.t.closed && isTarget(s.t, email, allEmails) && needsAction(statusOf(s, email)));
}

