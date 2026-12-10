import * as React from 'react';
import { DefaultButton, Link, MessageBar, MessageBarType, PrimaryButton, ProgressIndicator, Spinner, SpinnerSize } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { DEFAULT_CONFIG, isAdmin } from '../services/config';
import { friendlyError } from '../services/graph';
import { currentSchoolYear, shortName } from '../services/classify';
import { ITeacher, loadTeacherList, teacherSource } from '../services/teachers';
import { featureLink } from '../services/enrollment';
import { isoDate } from '../services/dates';
import { audit } from '../services/audit';
import { dueLabel } from '../services/circular';
import { homonymLinks } from '../services/names';
import { CERT_EXTS, CERT_FILES_MAX, ISubmission, ITrainState, TrainingStore, certFileName, certLabel, checkCertFile, daysLeft, dday, extOf, isExempt, isGone, isLate, isOverdue, isTarget, myDepts, needsAction, statusOf, submittedAt } from '../services/training';
import { TrainingReminders } from '../services/trainingRemind';
import { Sheet } from './Sheet';
import { FeatureIntro, FeaturePivot, FeatureTitle, Guide, useFirstTab } from './Guide';
import { useConfirm } from './Confirm';
import { IProps, ICtx, Tab, lower, when, fmtSize, period, StatusChip, Tag, deptNameOf, writable, manageable, armReminders } from './TrainingParts';
import { DeptTab } from './TrainingDepts';
import { ManageTab } from './TrainingManage';
import { RequestSheet } from './ManagerRequests';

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
  const [teachersErr, setTeachersErr] = React.useState<string | undefined>();
  // 숨긴 부서 담당자도 그 부서 연수를 계속 관리한다(등록만 막음)
  const manager = admin || myDepts(settings, myEmail, false, true).length > 0;
  const linkReq = props.openId && props.openId.indexOf('req:') === 0 ? props.openId.slice(4) : undefined;
  // 채팅 링크로 연 연수는 한 번만 연다(탭을 오가도 다시 열리지 않게)
  const [linkTraining, setLinkTraining] = React.useState(props.openId && !linkReq ? props.openId : undefined);
  const firstTab = useFirstTab('training', { manage: manager, depts: admin }) as Tab;
  const [tab, setTab] = React.useState<Tab>(linkReq && admin ? 'depts' : firstTab);
  const [askReq, setAskReq] = React.useState(false);
  const seq = React.useRef(0);

  const load = React.useCallback(() => {
    // 학년도를 빨리 바꿔도 마지막 요청만 화면에 반영
    const n = ++seq.current;
    setErr(undefined);
    setList(undefined);
    store
      .list(year)
      .then((r) => {
        if (n !== seq.current) return;
        setList(r.items);
        setFailed(r.failed);
      })
      .catch((e: Error) => n === seq.current && setErr(friendlyError(e)));
  }, [store, year]);
  React.useEffect(load, [load]);
  React.useEffect(() => {
    store
      .years()
      .then(setYears)
      .catch(() => setYears([]));
  }, [store]);
  const loadTeachers = React.useCallback(() => {
    setTeachers(undefined);
    setTeachersErr(undefined);
    loadTeacherList(graph, teacherSource(config, settings, DEFAULT_CONFIG.teacherGroupMail), data.me.userPrincipalName)
      .then(setTeachers)
      .catch((e) => {
        setTeachersErr(friendlyError(e));
        setTeachers([]);
      });
  }, [graph, config, settings.teacherSource]);
  React.useEffect(loadTeachers, [loadTeachers]);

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
    teachersErr,
    reloadTeachers: loadTeachers,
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
          <button type="button" className={styles.pillBtn} onClick={load} aria-label="새로 고침" title="새로 고침">
            🔄<span className={styles.trHidePhone}> 새로 고침</span>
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
          {year}학년도 연수를 보고 있습니다. {manageable(ctx) ? '마감하지 않은 연수는 계속 내고 확인할 수 있습니다.' : '지난 학년도는 보기만 할 수 있습니다.'}
        </MessageBar>
      )}
      {teachersErr && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginTop: 10 } }}>
          선생님 명단을 읽지 못했습니다({teachersErr}). 대상·제출 현황이 맞지 않을 수 있습니다. <Link onClick={loadTeachers}>다시 읽기</Link>
        </MessageBar>
      )}
      {failed > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginTop: 10 } }}>
          연수 {failed}개를 읽지 못했습니다. <Link onClick={load}>다시 시도</Link>
        </MessageBar>
      )}
      <div style={{ marginTop: 12 }}>
        {tab === 'mine' && <MineTab ctx={ctx} openId={linkTraining} onOpened={() => setLinkTraining(undefined)} onAskManager={() => setAskReq(true)} />}
        {tab === 'manage' && manager && <ManageTab ctx={ctx} />}
        {tab === 'depts' && admin && <DeptTab ctx={ctx} focusReq={linkReq} />}
      </div>
      {askReq && <RequestSheet graph={graph} data={{ ...data, settings }} config={config} appName={props.appName} appLink={props.appLink} onSettings={props.onSettings} groups={['training']} onClose={() => setAskReq(false)} />}
    </div>
  );
}

// ================================================================ 내 연수

function MineTab({ ctx, openId, onOpened, onAskManager }: { ctx: ICtx; openId?: string; onOpened: () => void; onAskManager: () => void }): React.ReactElement {
  const [others, setOthers] = React.useState(false);
  const [open, setOpen] = React.useState<string | undefined>(openId);
  React.useEffect(() => {
    if (openId) onOpened();
  }, []);
  const allEmails = ctx.teachers && ctx.teachers.length ? ctx.teachers.map((t) => t.email) : undefined;
  const mineOf = (s: ITrainState): boolean => isTarget(s.t, ctx.myEmail, allEmails) || !!submittedAt(s, ctx.myEmail);
  // 고른 선생님 대상 연수는 대상이 아닌 분께 제목도 보이지 않는다(누가 대상인지 드러나지 않게). 모든 선생님 대상 연수만 '다른 연수'에
  const otherOf = (s: ITrainState): boolean => !mineOf(s) && s.t.target === 'all';
  const rank = (s: ITrainState): number => {
    const st = statusOf(s, ctx.myEmail);
    if (s.t.closed) return 3;
    return needsAction(st) ? (s.t.required ? 0 : 1) : 2;
  };
  const sortFn = (a: ITrainState, b: ITrainState): number => rank(a) - rank(b) || (a.t.end < b.t.end ? -1 : a.t.end > b.t.end ? 1 : 0);
  const mine = ctx.list.filter(mineOf).sort(sortFn);
  const rest = ctx.list.filter(otherOf).sort(sortFn);
  const reqTodo = mine.filter((s) => s.t.required && !s.t.closed && needsAction(statusOf(s, ctx.myEmail))).length;
  const cur = ctx.list.find((s) => s.t.id === open);
  // 바로가기로 연 연수를 찾지 못하면 한 줄
  const missingLink = !!openId && open === openId && !cur;

  const rows = (items: ITrainState[]): React.ReactElement => (
    <div className={styles.tableWrap}>
      <table className={`${styles.table} ${styles.trTable} ${styles.trMine}`}>
        <thead>
          <tr>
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
            const left = daysLeft(s.t.end, ctx.today);
            const can = writable(ctx, s.t);
            const act = needsAction(st) && can;
            return (
              <tr key={s.t.id}>
                <td className={styles.trTitleCell}>
                  <div className={styles.trTitleLine}>
                    <Tag required={s.t.required} />
                    <b>
                      {s.t.no}. {s.t.title}
                    </b>
                    {s.t.closed && <span className={styles.trTag}>마감</span>}
                  </div>
                  <div className={styles.muted}>{deptNameOf(ctx, s.t)}</div>
                </td>
                <td>
                  <span className={styles.trNowrap}>{period(s.t)}</span>
                  {!s.t.closed && (
                    <div className={needsAction(st) && left < 0 ? styles.badText : needsAction(st) && left <= 3 ? styles.trWarnText : styles.muted}>
                      {needsAction(st) && left >= 0 && left <= 3 ? '⚠️ ' : ''}
                      {dday(s.t.end, ctx.today)}
                    </div>
                  )}
                </td>
                <td>
                  <StatusChip st={st} required={s.t.required} late={isLate(s.t, at)} />
                  {at && <div className={styles.muted}>{when(at)} 냄</div>}
                </td>
                <td>
                  <button type="button" className={act ? styles.trMainBtn : styles.pillBtn} onClick={() => setOpen(s.t.id)}>
                    {act ? (st === 'redo' ? '📎 다시 올리기' : '📎 올리기') : '보기'}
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
            📌 아직 내지 않은 <b className={styles.badText}>필수 연수가 {reqTodo}개</b> 있습니다. 연수를 듣고 연수증을 올려 주세요.
          </span>
        ) : (
          <span>🎉 필수 연수 연수증을 모두 냈습니다.</span>
        )}
      </div>
      {mine.length > 0 && rows(mine)}
      {rest.length > 0 && (
        <div style={{ marginTop: 14 }}>
          <button type="button" className={styles.linkBtn} onClick={() => setOthers(!others)} aria-expanded={others}>
            {others ? '▾' : '▸'} 다른 연수 {rest.length}개 보기(대상이 아니어도 스스로 들은 연수를 낼 때)
          </button>
          {others && <div style={{ marginTop: 8 }}>{rows(rest)}</div>}
        </div>
      )}
      <div className={styles.trFootRow}>
        <span className={styles.muted}>부서에서 연수 담당을 맡으셨나요?</span>
        <button type="button" className={styles.pillBtn} onClick={onAskManager}>
          🙋 연수 담당자 요청
        </button>
      </div>
      {cur && <SubmitSheet ctx={ctx} s={cur} onClose={() => setOpen(undefined)} />}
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
  const canSend = writable(ctx, t);
  // 같은 이름 선생님 구분(파일 이름)에 명단이 필요하다. 읽는 중이면 기다린다(못 읽었으면 겹치는 이름은 저장할 때 번호를 붙여 피함)
  const listWait = !ctx.teachers;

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
    const room = CERT_FILES_MAX - (mode === 'add' && sub ? sub.files.length : 0);
    setFiles((f) => {
      const next = f.concat(arr.filter((x) => !f.some((y) => y.name === x.name && y.size === x.size)));
      if (next.length > room) setMsg({ ok: false, text: `연수증은 한 연수에 ${CERT_FILES_MAX}개까지 낼 수 있어 ${next.length - Math.max(room, 0)}개는 뺐습니다.` });
      return next.slice(0, Math.max(room, 0));
    });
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
      // 파일은 올릴 때 하나씩 읽는다(휴대폰에서 큰 파일 여러 개를 한꺼번에 메모리에 올리지 않게)
      const datas = files.map((f) => ({ name: f.name, data: () => f.arrayBuffer() }));
      setStep({ text: '연수증 올리는 중...', pct: 0 });
      const r = await ctx.store.submit(t, { name: ctx.myName, email: ctx.myEmail, label }, datas, sub ? mode : 'replace', (d, n) =>
        setStep({ text: `연수증 올리는 중 (${d}/${n})`, pct: d / n })
      );
      ctx.update(r.state);
      setSub(r.sub);
      setFiles([]);
      audit('training', '연수증 냄', datas.length, t.title.slice(0, 40));
      // 걸어 둔 예약 독촉에서 나는 뺀다(실패해도 제출은 된 것)
      const rd = r.state.t.remindDates || [];
      if (rd.length) ctx.reminders.clear(t.id, rd.filter((d) => d >= ctx.today), ctx.myEmail).catch(() => undefined);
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
      // 대상이면 예약 독촉을 다시 건다(취소한 뒤에도 마감 전 알림을 받게)
      const latest = r ? r.t : t;
      if (isTarget(latest, ctx.myEmail, ctx.teachers && ctx.teachers.length ? ctx.teachers.map((x) => x.email) : undefined) && !isExempt(latest, ctx.myEmail))
        armReminders(ctx, latest, [{ name: ctx.myName, email: ctx.myEmail, id: ctx.data.me.id }]).catch(() => undefined);
      audit('training', '연수증 제출 취소', 1, t.title.slice(0, 40));
      setMsg({ ok: true, text: '제출을 취소했습니다.' });
    } catch (e) {
      setMsg({ ok: false, text: isGone(e) ? '담당자가 그사이 이 연수를 지웠습니다.' : friendlyError(e) });
    } finally {
      setBusy(false);
    }
  };

  const samples = files.map((f, i) => certFileName(label, t.title, extOf(f.name), (mode === 'add' && sub ? sub.files.length : 0) + i));

  return (
    <Sheet title={`📜 ${t.no}. ${t.title}`} onClose={onClose} busy={busy} width={640}>
      {askEl}
      <div className={styles.trMeta}>
        <Tag required={t.required} /> <b>{deptNameOf(ctx, t)}</b> · {period(t)} · {t.closed ? '마감됨' : dday(t.end, ctx.today)}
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

      {sub === null ? (
        <Spinner size={SpinnerSize.small} label="확인 중..." />
      ) : !sub ? undefined : (
        <>
        <h4 className={styles.mySetHead}>내가 낸 연수증</h4>
        <div className={styles.circFiles}>
          {sub.files.map((f) => (
            <button key={f.id} type="button" className={styles.linkBtn} onClick={() => openFile(f.id)}>
              📄 {f.name} <span className={styles.muted}>{fmtSize(f.size)}</span>
            </button>
          ))}
          <span className={styles.muted}>{when(sub.at)}에 냄</span>
        </div>
        </>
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
            📎 연수증 PDF나 사진(jpg·png)을 끌어다 놓거나 눌러서 고르세요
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
            파일 이름은 &apos;{label}_{t.title}&apos;로 자동으로 바뀌어 {deptNameOf(ctx, t)} 연수 폴더에 저장됩니다. 담당자와 관리자가 연수증을 확인합니다.
          </p>
          {listWait && <p className={styles.muted}>선생님 명단을 확인하는 중입니다. 잠시 뒤 낼 수 있습니다.</p>}
        </>
      )}
      {!canSend && t.closed && <p className={styles.muted}>담당자가 마감한 연수입니다. 내야 하면 담당자에게 여쭤 주세요.</p>}
      {!canSend && !t.closed && <p className={styles.muted}>지난 학년도 연수는 낼 수 없습니다.</p>}
      {step && <ProgressIndicator label={step.text} percentComplete={step.pct} />}
      {msg && (
        <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.error} isMultiline styles={{ root: { marginTop: 10 } }}>
          {msg.text}
        </MessageBar>
      )}
      <div className={styles.composeSend}>
        {canSend && <PrimaryButton text={sub ? (mode === 'add' ? '더 내기' : '새로 내기') : '연수증 내기'} disabled={busy || listWait || !files.length || problems.length > 0} onClick={send} />}
        {canSend && !files.length && !busy && <span className={styles.muted}>파일을 고르면 누를 수 있습니다.</span>}
        {canSend && sub && <DefaultButton text="제출 취소" disabled={busy} onClick={withdraw} />}
        <DefaultButton text="닫기" disabled={busy} onClick={onClose} />
      </div>
    </Sheet>
  );
}

// 다른 화면(처음 화면 등)에서 쓰는 '아직 낼 필수 연수' 세기
export function requiredTodo(list: ITrainState[], email: string, allEmails?: string[]): ITrainState[] {
  return list.filter((s) => s.t.required && !s.t.closed && isTarget(s.t, email, allEmails) && needsAction(statusOf(s, email)));
}

