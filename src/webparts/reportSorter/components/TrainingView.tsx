import * as React from 'react';
import { DefaultButton, Link, MessageBar, MessageBarType, PrimaryButton, ProgressIndicator, Spinner, SpinnerSize } from '@fluentui/react';
import { safeUrl } from '../services/safeUrl';
import styles from './ReportSorter.module.scss';
import { useStay } from './useStay';
import { useLeaveGuard } from './useLeaveGuard';
import { DEFAULT_CONFIG, isAdmin } from '../services/config';
import { friendlyError } from '../services/graph';
import { currentSchoolYear, shortName } from '../services/classify';
import { ITeacher, loadTeacherList, teacherSource } from '../services/teachers';
import { featureLink } from '../services/enrollment';
import { isoDate } from '../services/dates';
import { audit } from '../services/audit';
import { dueLabel } from '../services/circular';
import { homonymLinks } from '../services/names';
import { CERT_EXTS, CERT_FILES_MAX, ISubmission, ITrainState, ITraining, TrainingStore, certFileName, certLabel, checkCertFile, daysLeft, dday, extOf, isExempt, isGone, isLate, isOverdue, isTarget, myDepts, needsAction, NOT_STARTED_MSG, startedBy, statusOf, submitOpen, submittedAt, yearChoices, yearKind } from '../services/training';
import { TrainingReminders } from '../services/trainingRemind';
import { Sheet } from './Sheet';
import { BlockedLink } from './BlockedLink';
import { FeatureIntro, FeaturePivot, FeatureTitle, Guide, useFirstTab } from './Guide';
import { useConfirm } from './Confirm';
import { IProps, ICtx, Tab, lower, when, fmtSize, period, StatusChip, Tag, deptNameOf, writable, manageable, rearmNote, heldForMe, HELD_MINE_NOTE, HOLD_ICON } from './TrainingParts';
import { DeptTab } from './TrainingDepts';
import { ManageTab } from './TrainingManage';
import { ExternalLink, useExternalOpener } from './ExternalLink';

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
  // 채팅 링크로 연 연수는 한 번만 연다(탭을 오가도 다시 열리지 않게)
  // 1.69의 담당자 요청 링크('req:…')는 기능이 없어져 무시한다
  const [linkTraining, setLinkTraining] = React.useState(props.openId && props.openId.indexOf('req:') !== 0 ? props.openId : undefined);
  const firstTab = useFirstTab('training', { manage: manager, depts: admin }) as Tab;
  const [tab, setTab] = React.useState<Tab>(firstTab);
  // 학년도를 바꾸거나 새로 고치면 화면을 모두 새로 그린다: 보내거나 저장하는 중이면 끝날 때까지
  const [stay, stayEl] = useStay();
  const seq = React.useRef(0);
  const linkRef = React.useRef<string | undefined>(props.openId && props.openId.indexOf('req:') !== 0 ? props.openId : undefined);

  const load = React.useCallback(() => {
    // 학년도를 빨리 바꿔도 마지막 요청만 화면에 반영
    const n = ++seq.current;
    setErr(undefined);
    setList(undefined);
    // 올해를 볼 때는 지난 학년도에 등록한 이번 학년도 마감 연수도 함께
    (year === thisYear ? store.listOpen(year) : store.list(year))
      .then(async (r) => {
        if (n !== seq.current) return;
        // 채팅 링크로 연 연수가 올해 목록에 없으면(지난 학년도에 마감한 연수 등) 지난 학년도에서 한 번 찾아 본다
        const want = linkRef.current;
        if (want && year === thisYear && !r.items.some((x) => x.t.id === want)) {
          const prev = await store.listCached(thisYear - 1).catch(() => undefined);
          if (n !== seq.current) return;
          // eslint-disable-next-line require-atomic-updates
          linkRef.current = undefined;
          if (prev && prev.items.some((x) => x.t.id === want)) {
            setYear(thisYear - 1);
            return;
          }
        }
        setList(r.items);
        setFailed(r.failed);
      })
      .catch((e: Error) => n === seq.current && setErr(friendlyError(e)));
  }, [store, year, thisYear]);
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
  const todo = list.filter((s) => s.t.required && !s.t.closed && startedBy(s.t, ctx.today) && isTarget(s.t, myEmail, allEmails) && needsAction(statusOf(s, myEmail))).length;
  // 다음 학년도(미리 등록)·올해·지난 학년도는 늘, 그 밖에는 연수가 있는 학년도만
  const shownYears = yearChoices(thisYear, years);
  const kind = yearKind(year, thisYear);

  return (
    <div>
      {stayEl}
      <div className={styles.lookupHead}>
        <div>
          <FeatureTitle feature="training" icon="📜" name="연수증 제출" />
          <FeatureIntro feature="training" />
        </div>
        <div className={styles.detailBtns}>
          <select className={styles.trSelect} value={year} onChange={(e) => {
              const y = Number(e.target.value);
              stay(() => setYear(y));
            }} aria-label="학년도" title="학년도를 고르면 그 학년도 연수와 연수증 폴더를 봅니다">
            {shownYears.map((y) => (
              <option key={y} value={y}>
                {y}학년도{y === thisYear ? '(올해)' : y > thisYear ? '(다음)' : ''}
              </option>
            ))}
          </select>
          <button type="button" className={styles.pillBtn} onClick={() => stay(load)} aria-label="새로 고침" title="새로 고침">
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
      {kind !== 'now' && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline styles={{ root: { marginTop: 10 } }}>
          {kind === 'next'
            ? `다음 학년도(${year}학년도) 연수를 보고 있습니다. ${manager ? `여기서 등록한 연수는 연수증 폴더 '${year}학년도' 아래에 따로 만들어집니다.` : '시작일이 되면 연수증을 낼 수 있습니다.'}`
            : `${year}학년도 연수를 보고 있습니다. ${manageable(ctx) ? (manager ? '마감하지 않은 연수는 계속 내고 확인할 수 있습니다.' : '마감하지 않은 연수는 계속 낼 수 있습니다.') : '지난 학년도라 보기만 할 수 있습니다.'}`}{' '}
          <Link onClick={() => stay(() => setYear(thisYear))}>올해({thisYear}학년도)로 돌아가기</Link>
        </MessageBar>
      )}
      {teachersErr && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginTop: 10 } }}>
          선생님 명단을 읽지 못했습니다({teachersErr}). 대상·제출 현황이 맞지 않을 수 있습니다. <Link onClick={loadTeachers}>다시 시도</Link>
        </MessageBar>
      )}
      {failed > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginTop: 10 } }}>
          연수 {failed}개를 읽지 못했습니다. <Link onClick={() => stay(load)}>다시 시도</Link>
        </MessageBar>
      )}
      <div style={{ marginTop: 12 }}>
        {tab === 'mine' && <MineTab ctx={ctx} openId={linkTraining} onOpened={() => setLinkTraining(undefined)} />}
        {tab === 'manage' && manager && <ManageTab ctx={ctx} />}
        {tab === 'depts' && admin && <DeptTab ctx={ctx} />}
      </div>
    </div>
  );
}

// ================================================================ 내 연수

function MineTab({ ctx, openId, onOpened }: { ctx: ICtx; openId?: string; onOpened: () => void }): React.ReactElement {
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
  const reqTodo = mine.filter((s) => s.t.required && !s.t.closed && startedBy(s.t, ctx.today) && needsAction(statusOf(s, ctx.myEmail))).length;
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
            const can = writable(ctx, s.t) && submitOpen(s.t, ctx.today);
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
                    {s.t.year !== ctx.year && <span className={styles.trTag}>{s.t.year}학년도</span>}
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
                  <StatusChip st={st} required={s.t.required} late={isLate(s.t, at)} held={heldForMe(s, ctx.myEmail, st)} />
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
      {!ctx.admin && <p className={`${styles.muted} ${styles.trFootRow}`}>부서에서 연수 담당을 맡으셨으면 관리자에게 담당자로 지정해 달라고 말씀해 주세요.</p>}
      {cur && <SubmitSheet ctx={ctx} s={cur} onClose={() => setOpen(undefined)} />}
    </div>
  );
}

// ---------------------------------------------------------------- 연수증 올리기

/**
 * 연수 안내의 바로 가기·첨부 파일. 열 수 없는 주소(javascript: 같은, safeUrl)는 단추 대신 흐린 글(BlockedLink, R2U-19: 채팅·회람과 같은 모양·같은 글)
 */
export function TrainingLinks({ t }: { t: Pick<ITraining, 'link' | 'files'> }): React.ReactElement {
  if (!t.link && !(t.files && t.files.length > 0)) return <></>;
  return (
    <div className={styles.circFiles}>
      {t.link &&
        (safeUrl(t.link) ? (
          <ExternalLink href={safeUrl(t.link) || ''}>
            🔗 연수 바로 가기
          </ExternalLink>
        ) : (
          <BlockedLink icon="🔗" name="연수 바로 가기" fontSize={13} />
        ))}
      {(t.files || []).map((f, i) =>
        safeUrl(f.url) ? (
          <ExternalLink key={`${i}${f.url}`} href={safeUrl(f.url) || ''}>
            📎 {f.name} <span className={styles.muted}>{fmtSize(f.size)}</span>
          </ExternalLink>
        ) : (
          <BlockedLink key={`${i}${f.url}`} icon="📎" name={f.name} extra={fmtSize(f.size)} fontSize={13} />
        )
      )}
    </div>
  );
}

function SubmitSheet({ ctx, s, onClose }: { ctx: ICtx; s: ITrainState; onClose: () => void }): React.ReactElement {
  const st = statusOf(s, ctx.myEmail);
  const [sub, setSub] = React.useState<ISubmission | undefined | null>(null);
  const [redo, setRedo] = React.useState<{ reason?: string; by?: string } | undefined>();
  const [files, setFiles] = React.useState<File[]>([]);
  const [mode, setMode] = React.useState<'replace' | 'add'>('replace');
  const [busy, setBusy] = React.useState(false);
  useLeaveGuard(busy);
  const [step, setStep] = React.useState<{ text: string; pct?: number } | undefined>();
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const [drag, setDrag] = React.useState(false);
  const [ask, askEl] = useConfirm();
  const opener = useExternalOpener();
  const input = React.useRef<HTMLInputElement>(null);
  const t = s.t;
  // 시작일 전에는 낼 수 없다(U-24). 내 제출 기록을 읽지 못했으면 덮어쓰지 않게 막는다(U-28)
  const notYet = !submitOpen(t, ctx.today);
  const [readErr, setReadErr] = React.useState<string | undefined>();
  const canSend = writable(ctx, t) && !notYet && !readErr;
  // 같은 이름 선생님 구분(파일 이름)에 명단이 필요하다. 읽는 중이면 기다린다(못 읽었으면 겹치는 이름은 저장할 때 번호를 붙여 피함)
  const listWait = !ctx.teachers;

  React.useEffect(() => {
    let alive = true;
    setReadErr(undefined);
    ctx.store
      .mySubmission(t, ctx.myEmail)
      .then((x) => alive && setSub(x))
      .catch((e) => {
        if (!alive) return;
        // 읽지 못했으면 '미제출'로 보이지 않게 오류로 알린다
        setSub(undefined);
        setReadErr(`낸 연수증 기록을 읽지 못했습니다. 잠시 뒤 다시 열어 주세요. (${friendlyError(e)})`);
      });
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
    // 팝업 막힘을 피하려고 누른 그때 연다(Teams 밖은 빈 창을 먼저, Teams 안은 주소가 나온 뒤 Teams에게, 12회차 g3)
    const w = opener.begin();
    try {
      const it = await ctx.store.certItem(id);
      if (!it) {
        w.cancel();
        setMsg({ ok: false, text: '파일을 찾지 못했습니다. SharePoint에서 지워졌을 수 있습니다. 다시 올려 주세요.' });
        return;
      }
      await w.go(it.webUrl);
    } catch (e) {
      w.cancel();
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
      // 걸어 둔 예약 독촉에서 나는 뺀다(실패해도 제출은 된 것). 한 번 더 해 보고, 그래도 못 하면 알린다(U-25)
      const rd = (r.state.t.remindDates || []).filter((d) => d >= ctx.today);
      let remindLeft = false;
      if (rd.length)
        remindLeft = await ctx.reminders
          .clear(t.id, rd, ctx.myEmail)
          .catch(() => ctx.reminders.clear(t.id, rd, ctx.myEmail))
          .then(() => false)
          .catch(() => true);
      setMsg({
        ok: true,
        text: `'${t.title}' 연수증을 냈습니다. ${r.sub.files.map((f) => f.name).join(', ')}${remindLeft ? ' (예약된 독촉 알림에서 빼지 못해 마감 전 알림 채팅이 갈 수 있습니다. 이미 냈으니 무시해 주세요.)' : ''}`
      });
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
      const due = isTarget(latest, ctx.myEmail, ctx.teachers && ctx.teachers.length ? ctx.teachers.map((x) => x.email) : undefined) && !isExempt(latest, ctx.myEmail);
      const note = due ? await rearmNote(ctx, latest, { name: ctx.myName, email: ctx.myEmail, id: ctx.data.me.id }) : '';
      audit('training', '연수증 제출 취소', 1, t.title.slice(0, 40));
      setMsg({ ok: true, text: `제출을 취소했습니다.${note}` });
    } catch (e) {
      setMsg({ ok: false, text: isGone(e) ? '담당자가 그사이 이 연수를 지웠습니다.' : friendlyError(e) });
    } finally {
      setBusy(false);
    }
  };

  // 파일을 골라 놓고 내지 않은 채 닫으면 낸 줄 알기 쉽다
  const close = (): void => {
    if (!files.length) return onClose();
    ask('고른 연수증을 아직 내지 않았습니다. 그래도 닫을까요?', '그래도 닫기', { cancelText: '머무르기', safe: true })
      .then((ok) => ok && onClose())
      .catch(() => undefined);
  };
  const samples = files.map((f, i) => certFileName(label, t.title, extOf(f.name), (mode === 'add' && sub ? sub.files.length : 0) + i));

  return (
    <Sheet title={`📜 ${t.no}. ${t.title}`} onClose={close} busy={busy} width={640}>
      {askEl}
      {opener.dialog}
      <div className={styles.trMeta}>
        <Tag required={t.required} /> <b>{deptNameOf(ctx, t)}</b> · {period(t)} · {t.closed ? '마감됨' : dday(t.end, ctx.today)}
      </div>
      {t.desc && <div className={styles.circBody}>{t.desc}</div>}
      <TrainingLinks t={t} />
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
      {heldForMe(s, ctx.myEmail, st) && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline styles={{ root: { marginTop: 10 } }}>
          {HOLD_ICON} 확인 보류: {HELD_MINE_NOTE}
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
      {!canSend && t.closed && <p className={styles.muted}>담당자가 마감한 연수입니다. 내야 하면 담당자에게 문의해 주세요.</p>}
      {readErr && <MessageBar messageBarType={MessageBarType.error}>{readErr}</MessageBar>}
      {!canSend && !t.closed && !readErr && <p className={styles.muted}>{notYet ? NOT_STARTED_MSG(t) : '지난 학년도 연수는 낼 수 없습니다.'}</p>}
      {canSend && st === 'ok' && sub && <p className={styles.muted}>담당자가 확인을 마친 연수증은 취소할 수 없습니다. 바꿔야 하면 새로 내 주세요.</p>}
      {step && <ProgressIndicator label={step.text} percentComplete={step.pct} />}
      {msg && (
        <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.error} isMultiline styles={{ root: { marginTop: 10 } }}>
          {msg.text}
        </MessageBar>
      )}
      <div className={styles.composeSend}>
        {canSend && <PrimaryButton text={sub ? (mode === 'add' ? '더 내기' : '새로 내기') : '연수증 내기'} disabled={busy || listWait || !files.length || problems.length > 0} onClick={send} />}
        {canSend && !files.length && !busy && <span className={styles.muted}>파일을 고르면 누를 수 있습니다.</span>}
        {canSend && sub && st !== 'ok' && <DefaultButton text="제출 취소" disabled={busy} onClick={withdraw} />}
        <DefaultButton text="닫기" disabled={busy} onClick={close} />
      </div>
    </Sheet>
  );
}


