import * as React from 'react';
import {
  Checkbox,
  DefaultButton,
  Link,
  MessageBar,
  MessageBarType,
  PrimaryButton,
  ProgressIndicator,
  Spinner,
  SpinnerSize,
  TextField
} from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { PagedRows } from './Pager';
import { DEFAULT_CONFIG, IAppConfig, IAppData, isAdmin } from '../services/config';
import { safeUrl } from '../services/safeUrl';
import { Graph, friendlyError } from '../services/graph';
import { shortName } from '../services/classify';
import { ITeacher, loadTeacherList, teacherSource } from '../services/teachers';
import { featureLink } from '../services/enrollment';
import { isoDate } from '../services/dates';
import { audit } from '../services/audit';
import { saveBlob, safeFileName, XLSX_TYPE } from '../services/download';
import { loadExcelJS } from '../services/dutyBook';
import {
  CircularStore,
  ICircular,
  ICircularFile,
  ICircularPerson,
  ICircularState,
  activeRecipients,
  circularHtml,
  excludeRecipient,
  remindTargets,
  includeRecipient,
  dueLabel,
  hasConfirmed,
  isGone,
  isOverdue,
  isRecipient,
  newCircularId,
  progressOf,
  randomTag,
  safeName,
  TITLE_MAX,
  linkedState
} from '../services/circular';
import { RecipientPicker, useSavedGroups } from './RecipientPicker';
import { useSubjects } from './useSubjects';
import { FeatureIntro, FeaturePivot, Guide, useFirstTab, FeatureTitle } from './Guide';
import { useConfirm } from './Confirm';
import { useLeaveWarning } from './useLeaveWarning';
import { useCloseGuard, useStayGate } from './useLeaveGuard';
import { useStay } from './useStay';
import { BlockedLink } from './BlockedLink';
import { IBarMsg, barType } from './barMsg';
import { BUSY_STOP_MSG, sendInTurn } from '../services/sendLoop';
import { MAX_ATTACH, mayHaveArrived } from '../services/limits';
import { ExternalLink } from './ExternalLink';

interface IProps {
  data: IAppData;
  graph: Graph;
  config: IAppConfig;
  appName: string;
  appLink?: string;
  /** 채팅의 바로가기로 열었을 때 그 회람 번호 */
  openId?: string;
  /** 선생님께 채팅 보내기 안의 탭으로 열림(제목·소개 없이) */
  embedded?: boolean;
}

type Tab = 'inbox' | 'sent' | 'new';
const PAGE = 30;

const p2 = (n: number): string => String(n).padStart(2, '0');
/** '12/7 14:05' */
function when(iso: string): string {
  if (!iso) return '';
  const d = new Date(iso);
  return `${d.getMonth() + 1}/${d.getDate()} ${p2(d.getHours())}:${p2(d.getMinutes())}`;
}
function fmtSize(n: number): string {
  return n < 1024 * 1024 ? `${Math.max(1, Math.round(n / 1024))}KB` : `${(n / 1024 / 1024).toFixed(1)}MB`;
}
/** 기본 확인 기한: 사흘 뒤(주말이면 월요일) */
function defaultDue(): string {
  const d = new Date();
  d.setDate(d.getDate() + 3);
  while (d.getDay() === 0 || d.getDay() === 6) d.setDate(d.getDate() + 1);
  return isoDate(d);
}

/** 모바일(목록 아래에 상세)에서 고르면 상세로 내려간다 */
function scrollToDetail(ref: React.RefObject<HTMLDivElement>): void {
  const el = ref.current;
  if (!el || typeof window === 'undefined' || !window.matchMedia || !window.matchMedia('(max-width: 760px)').matches) return;
  window.setTimeout(() => el.scrollIntoView({ behavior: 'smooth', block: 'start' }), 0);
}

/** 이 화면에서 함께 쓰는 값 */
interface ICtx extends IProps {
  store: CircularStore;
  list: ICircularState[];
  myEmail: string;
  myName: string;
  admin: boolean;
  today: string;
  teachers: ITeacher[] | undefined;
  /** 교사 명단을 읽지 못했을 때(빈 명단과 나눈다, M-42) */
  teachersErr: string | undefined;
  reloadTeachers: () => void;
  openId: string | undefined;
  /** 채팅 바로가기로 연 회람 번호(처음 값) */
  linkedId: string | undefined;
  setOpenId: (id: string | undefined) => void;
  update: (s: ICircularState) => void;
  remove: (id: string) => void;
  link: (id: string) => string | undefined;
}

/** 새 회람과, 이 화면이 채팅 보내기 안 탭일 때 그쪽에 적던 글은 여기서 옮겨도 남는다 */
const KEEPS = ['circular', 'chatBulk'];

export function CircularView(props: IProps): React.ReactElement {
  const { data, graph, config } = props;
  const store = React.useMemo(() => new CircularStore(graph, data.settingsLoc), [graph, data.settingsLoc]);
  const myEmail = (data.me.mail || data.me.userPrincipalName || '').toLowerCase();
  const myName = shortName(data.me.displayName);
  const admin = isAdmin(config, data);
  const [list, setList] = React.useState<ICircularState[] | undefined>();
  const [more, setMore] = React.useState(false);
  const [limit, setLimit] = React.useState(PAGE);
  const [err, setErr] = React.useState<string | undefined>();
  const [failed, setFailed] = React.useState(0);
  const firstTab = useFirstTab('circular') as Tab;
  const [tab, setTab] = React.useState<Tab>(firstTab);
  const [openId, setOpenId] = React.useState<string | undefined>(props.openId);
  const [teachers, setTeachers] = React.useState<ITeacher[] | undefined>();
  const [teachersErr, setTeachersErr] = React.useState<string | undefined>();
  const linked = React.useRef(false);
  /** 새 회람을 한 번 열었으면 다른 탭을 봐도 지우지 않고 숨겨 둔다(쓰던 글·보낸 결과가 사라지지 않게) */
  const composing = React.useRef(false);
  if (tab === 'new') composing.current = true;

  const load = React.useCallback(() => {
    setErr(undefined);
    // 나에게 온 회람·내가 보낸 회람이 limit개가 될 때까지 읽는다(다른 회람이 많아도 빠지지 않게, M-10).
    // 관리자는 '모든 선생님이 보낸 회람'을 보므로 거르지 않는다
    store
      .list(limit, admin ? undefined : (s) => isRecipient(s.c, myEmail) || s.c.byEmail === myEmail)
      .then((r) => {
        setList(r.items);
        setMore(r.more);
        setFailed(r.failed);
      })
      .catch((e: Error) => setErr(friendlyError(e)));
  }, [store, limit, admin, myEmail]);
  React.useEffect(load, [load]);

  const loadTeachers = React.useCallback(() => {
    setTeachersErr(undefined);
    setTeachers(undefined);
    loadTeacherList(graph, teacherSource(config, data.settings, DEFAULT_CONFIG.teacherGroupMail), data.me.userPrincipalName)
      .then(setTeachers)
      .catch((e) => {
        // 실패를 빈 명단으로 바꾸지 않는다: '받을 분 없음'처럼 보이지 않게(M-42)
        setTeachersErr(friendlyError(e));
        setTeachers([]);
      });
  }, [graph, config, data.settings.teacherSource]);
  React.useEffect(loadTeachers, [loadTeachers]);

  // 바로가기로 연 회람이 내가 보낸 것이면 '보낸 회람'으로
  React.useEffect(() => {
    if (!list || linked.current || !props.openId) return;
    linked.current = true;
    const s = list.find((x) => x.c.id === props.openId);
    if (s && !isRecipient(s.c, myEmail) && (s.c.byEmail === myEmail || admin)) setTab('sent');
  }, [list]);

  const errBar = err && (
    <MessageBar messageBarType={MessageBarType.error} isMultiline styles={props.embedded ? { root: { marginTop: 12 } } : undefined}>
      회람을 읽지 못했습니다: {err} <Link onClick={load}>다시 시도</Link>
    </MessageBar>
  );
  // 새로 고침만 실패했으면 아래 화면(쓰던 새 회람)은 그대로 두고 위에 알린다
  if (errBar && !list) return errBar;
  if (!list) return <Spinner size={SpinnerSize.large} label="회람을 불러오는 중..." style={props.embedded ? { marginTop: 16 } : undefined} />;

  const ctx: ICtx = {
    ...props,
    store,
    list,
    myEmail,
    myName,
    admin,
    today: isoDate(),
    teachers,
    teachersErr,
    reloadTeachers: loadTeachers,
    openId,
    linkedId: props.openId,
    setOpenId,
    update: (s) => setList((l) => (l ? (l.some((x) => x.c.id === s.c.id) ? l.map((x) => (x.c.id === s.c.id ? s : x)) : [s].concat(l)) : l)),
    remove: (id) => setList((l) => (l ? l.filter((x) => x.c.id !== id) : l)),
    link: (id) => featureLink(props.appLink, `circular:${id}`)
  };
  const waiting = list.filter((s) => isRecipient(s.c, myEmail) && !s.c.closed && !hasConfirmed(s, myEmail)).length;
  const sentCount = list.filter((s) => s.c.byEmail === myEmail).length;

  const refreshBtn = (
    <button type="button" className={styles.pillBtn} onClick={load}>
      🔄 새로 고침
    </button>
  );
  return (
    <div>
      {!props.embedded && (
        <div className={styles.lookupHead}>
          <div>
            <FeatureTitle feature="circular" icon="📢" name="회람 확인" />
            <FeatureIntro feature="circular" />
          </div>
          <div className={styles.detailBtns}>{refreshBtn}</div>
        </div>
      )}
      <Guide id="circular" />
      {/* 채팅 보내기 안 탭으로 열면 안쪽 탭 줄 오른쪽에 새로 고침 */}
      <div className={props.embedded ? styles.subTabRow : undefined}>
        <FeaturePivot
          feature="circular"
          selected={tab}
          onSelect={(k) => setTab(k as Tab)}
          keeps={KEEPS}
          suffix={{ inbox: waiting ? ` (${waiting}${more ? '+' : ''})` : '', sent: sentCount ? ` (${sentCount})` : '' }}
          headersOnly
        />
        {props.embedded && refreshBtn}
      </div>
      {errBar}
      {failed > 0 && tab !== 'new' && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginTop: 10 } }}>
          회람 {failed}개를 읽지 못했습니다. <Link onClick={load}>다시 시도</Link>
        </MessageBar>
      )}
      <div style={{ marginTop: 12 }}>
        {tab === 'inbox' && <InboxTab ctx={ctx} />}
        {tab === 'sent' && <SentTab ctx={ctx} />}
        {composing.current && (
          <div style={tab === 'new' ? undefined : { display: 'none' }}>
            <ComposeTab
              ctx={ctx}
              shown={tab === 'new'}
              onShow={(id) => {
                setOpenId(id);
                setTab('sent');
              }}
            />
          </div>
        )}
      </div>
      {more && tab !== 'new' && (
        <p className={styles.muted}>
          최근 회람 {limit}개만 보입니다. <Link onClick={() => setLimit(limit + PAGE)}>더 오래된 회람 보기</Link>
        </p>
      )}
    </div>
  );
}

// ---------------------------------------------------------------- 회람 내용

function CircularBody({ c }: { c: ICircular }): React.ReactElement {
  return (
    <>
      <div className={styles.circBody}>{c.body}</div>
      {c.files.length > 0 && (
        <div className={styles.circFiles}>
          {c.files.map((f, i) =>
            safeUrl(f.url) ? (
              <ExternalLink key={`${i}${f.url}`} href={safeUrl(f.url) || ''}>
                📎 {f.name} <span className={styles.muted}>{fmtSize(f.size)}</span>
              </ExternalLink>
            ) : (
              // 막힌 주소는 단추처럼 보이지 않게 흐린 글로만(R1U-14·R2U-19)
              <BlockedLink key={`${i}${f.url}`} icon="📎" name={f.name} extra={fmtSize(f.size)} fontSize={13} />
            )
          )}
          <span className={styles.muted}>첨부가 열리지 않으면 보낸 선생님께 알려 주세요.</span>
        </div>
      )}
    </>
  );
}

function metaLine(c: ICircular, today: string): string {
  return [`${c.by} 선생님`, `${when(c.at)} 보냄`, c.due ? `기한 ${dueLabel(c.due)}${isOverdue(c, today) ? ' (지남)' : ''}` : '기한 없음', c.closed ? '마감' : '']
    .filter(Boolean)
    .join(' · ');
}

// ---------------------------------------------------------------- 받은 회람

function InboxTab({ ctx }: { ctx: ICtx }): React.ReactElement {
  const [busy, setBusy] = React.useState(false);
  useLeaveWarning(busy);
  const [msg, setMsg] = React.useState<IBarMsg | undefined>();
  const detailRef = React.useRef<HTMLDivElement>(null);
  const mine = ctx.list
    .filter((s) => isRecipient(s.c, ctx.myEmail))
    .map((s) => ({ s, todo: !s.c.closed && !hasConfirmed(s, ctx.myEmail) }))
    .sort((a, b) => (a.todo !== b.todo ? (a.todo ? -1 : 1) : a.s.c.id < b.s.c.id ? 1 : -1));
  // 채팅 바로가기로 연 회람이 받은 목록에 없으면 까닭을 알린다(대상에서 제외됨 / 지워졌거나 받는 분이 아님)
  const linkState = ctx.openId && ctx.openId === ctx.linkedId ? linkedState(ctx.list, ctx.openId, ctx.myEmail) : undefined;
  const linkNotice = linkState && (
    <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginBottom: 10 } }}>
      {linkState === 'excluded'
        ? '채팅에서 연 회람은 대상에서 제외되어 받은 회람에 보이지 않습니다. 궁금하면 보낸 선생님께 여쭤 주세요.'
        : '채팅에서 연 회람을 찾지 못했습니다. 지워졌거나, 받는 분이 아니거나, 오래된 회람일 수 있습니다.'}
    </MessageBar>
  );
  if (!mine.length)
    return (
      <div>
        {linkNotice}
        <div className={styles.empty}>
          <div className={styles.emptyIcon}>📭</div>
          <p>받은 회람이 없습니다.</p>
        </div>
      </div>
    );
  const found = mine.find((x) => x.s.c.id === ctx.openId);
  const cur = found || mine[0];
  const s = cur.s;
  const done = hasConfirmed(s, ctx.myEmail);
  const myReceipt = s.receipts.find((r) => r.email === safeName(ctx.myEmail));

  const confirm = async (): Promise<void> => {
    setBusy(true);
    setMsg(undefined);
    try {
      const fresh = await ctx.store.confirm(s.c.id, { name: ctx.myName, email: ctx.myEmail });
      ctx.update(fresh);
      audit('circular', '회람 확인', 1, s.c.title.slice(0, 40));
      // 다음 확인할 회람으로(없으면 방금 확인한 회람을 그대로 보여 준다)
      const next = mine.find((x) => x.todo && x.s.c.id !== s.c.id);
      setMsg({ ok: true, text: `'${s.c.title}' 확인했습니다.${next ? ' 다음 회람을 열었습니다.' : ''}` });
      ctx.setOpenId(next ? next.s.c.id : s.c.id);
    } catch (e) {
      if (isGone(e)) {
        ctx.remove(s.c.id);
        ctx.setOpenId(undefined);
        setMsg({ ok: false, warn: true, text: `'${s.c.title}' 회람은 보낸 선생님이 지워서 확인을 남기지 못했습니다.` });
      } else setMsg({ ok: false, text: `확인을 저장하지 못했습니다: ${friendlyError(e)}` });
    } finally {
      setBusy(false);
    }
  };

  return (
    <div>
      {linkNotice}
      <div className={styles.lookupSplit}>
        <div className={styles.courseList}>
          {mine.map(({ s: x, todo }) => (
            <button
              key={x.c.id}
              type="button"
              className={`${styles.courseItem} ${x.c.id === s.c.id ? styles.courseOn : ''}`}
              onClick={() => {
                setMsg(undefined);
                ctx.setOpenId(x.c.id);
                scrollToDetail(detailRef);
              }}
            >
              {todo ? <span className={styles.circNew} aria-label="확인 안 함" /> : <span style={{ width: 8 }} />}
              <span className={styles.courseMain}>
                <b>{x.c.title}</b>
                <span className={styles.muted}>
                  {x.c.by} · {when(x.c.at)}
                  {x.c.due ? ` · 기한 ${dueLabel(x.c.due)}` : ''}
                </span>
              </span>
              {!todo && <span className={`${styles.roleTag} ${styles.roleHomeroom}`}>{x.c.closed && !hasConfirmed(x, ctx.myEmail) ? '마감' : '확인함'}</span>}
              {todo && isOverdue(x.c, ctx.today) && <span className={`${styles.roleTag} ${styles.roleOriginal}`}>기한 지남</span>}
            </button>
          ))}
        </div>
        <div ref={detailRef} className={`${styles.courseDetail} ${styles.section}`} style={{ marginTop: 0 }}>
          <h3 className={styles.h3} style={{ marginTop: 0 }}>
            {s.c.title}
          </h3>
          <div className={styles.muted}>{metaLine(s.c, ctx.today)}</div>
          <CircularBody c={s.c} />
          {msg && (
            <MessageBar messageBarType={barType(msg)} isMultiline styles={{ root: { marginBottom: 10 } }}>
              {msg.text}
            </MessageBar>
          )}
          {done ? (
            <p className={styles.okText} style={{ fontSize: 14 }}>
              ✅ 확인했습니다{myReceipt && myReceipt.at ? ` (${when(myReceipt.at)})` : ''}
            </p>
          ) : (
            <PrimaryButton text={busy ? '저장 중...' : '✅ 읽었고 확인했습니다'} disabled={busy} onClick={confirm} />
          )}
          {s.c.closed && !done && <p className={styles.muted}>보낸 선생님이 마감한 회람이지만 확인은 남길 수 있습니다.</p>}
        </div>
      </div>
    </div>
  );
}

// ---------------------------------------------------------------- 보낸 회람

function SentTab({ ctx }: { ctx: ICtx }): React.ReactElement {
  const [all, setAll] = React.useState(false);
  const [busy, setBusy] = React.useState(false);
  const [step, setStep] = React.useState('');
  const [msg, setMsg] = React.useState<IBarMsg | undefined>();
  const [showBody, setShowBody] = React.useState(false);
  const [manage, setManage] = React.useState(false);
  const [ask, askEl] = useConfirm();
  useLeaveWarning(busy);
  // 다시 알리는 중에 다른 회람을 열면 못 보낸 분 안내가 다른 회람에 붙는다
  const [stay, stayEl] = useStay(KEEPS);
  const detailRef = React.useRef<HTMLDivElement>(null);
  const mine = ctx.list.filter((s) => s.c.byEmail === ctx.myEmail || (ctx.admin && all)).sort((a, b) => (a.c.id < b.c.id ? 1 : -1));

  const head = ctx.admin && (
    <Checkbox label="모든 선생님이 보낸 회람 보기(관리자)" checked={all} onChange={(_, c) => stay(() => setAll(!!c))} styles={{ root: { marginBottom: 10 } }} />
  );
  if (!mine.length)
    return (
      <div>
        {stayEl}
        {head}
        <div className={styles.empty}>
          <div className={styles.emptyIcon}>📮</div>
          <p>보낸 회람이 없습니다. ✏️ 새 회람에서 보내 주세요.</p>
        </div>
      </div>
    );
  const s = mine.find((x) => x.c.id === ctx.openId) || mine[0];
  const { done, waiting, excluded } = progressOf(s);
  // 확인율 분모: 대상에서 제외된 분은 뺀다(1.62.0)
  const total = activeRecipients(s.c).length;
  const pct = total ? Math.round((done.length / total) * 100) : 0;
  const canEdit = s.c.byEmail === ctx.myEmail || ctx.admin;

  /** 저장하다 회람이 지워진 것을 알게 되면 목록에서 뺀다 */
  const onSaveError = (e: unknown): void => {
    if (isGone(e)) {
      ctx.remove(s.c.id);
      ctx.setOpenId(undefined);
      setMsg({ ok: false, warn: true, text: `'${s.c.title}' 회람은 그사이 지워졌습니다.` });
    } else setMsg({ ok: false, text: friendlyError(e) });
  };

  const remind = async (): Promise<void> => {
    const shownTargets = remindTargets(s, ctx.data.me.id);
    if (!shownTargets.length) return;
    const last = s.c.reminded && s.c.reminded.length ? s.c.reminded[s.c.reminded.length - 1] : '';
    const recent = !!last && Date.now() - new Date(last).getTime() < 60 * 60 * 1000;
    const lines = [`아직 확인하지 않은 ${shownTargets.length}명께 1:1 채팅으로 다시 알릴까요?`];
    if (recent) lines.push(`• 1시간 안에 이미 다시 알렸습니다(${when(last)}).`);
    if (shownTargets.length > 30) lines.push('• 1분에 20명쯤 보내니 이 화면을 닫지 말고 기다려 주세요.');
    if (!(await ask(lines.join('\n'), `${shownTargets.length}명께 다시 알리기`))) return;
    setBusy(true);
    setMsg(undefined);
    // 보내기 직전 회람을 다시 읽어 최신 받는 사람으로(그사이 확인한 분·대상에서 제외된 분은 뺌)
    let cur: ICircularState | undefined;
    try {
      cur = await ctx.store.reload(s.c.id);
    } catch (e) {
      setBusy(false);
      setMsg({ ok: false, text: friendlyError(e) });
      return;
    }
    if (!cur) {
      setBusy(false);
      ctx.remove(s.c.id);
      ctx.setOpenId(undefined);
      setMsg({ ok: false, warn: true, text: `'${s.c.title}' 회람은 그사이 지워졌습니다.` });
      return;
    }
    ctx.update(cur);
    const c = cur.c;
    const targets = remindTargets(cur, ctx.data.me.id);
    if (c.closed || !targets.length) {
      setBusy(false);
      setMsg({ ok: false, warn: true, text: c.closed ? '그사이 마감된 회람이라 다시 알리지 않았습니다.' : '그사이 모두 확인했거나 대상에서 빠져 다시 알릴 분이 없습니다.' });
      return;
    }
    const changed = targets.length !== shownTargets.length || targets.some((x) => !shownTargets.some((y) => y.email === x.email));
    let note = '';
    // 요청이 많다는 답이 잇달아 오면 남은 분께는 보내지 않고 멈춘다(M-30)
    const r = await sendInTurn(targets, async (p, i) => {
      setStep(`다시 알리는 중 (${i + 1}/${targets.length}) ${p.name} 선생님`);
      await ctx.graph.sendOneOnOne(ctx.data.me.id, p.id, circularHtml({ c, name: p.name, appName: ctx.appName, link: ctx.link(c.id), remind: true }));
    });
    const failed = r.failed.filter((f) => !mayHaveArrived(f.error)).map((f) => f.item.name);
    const unsure = r.failed.filter((f) => mayHaveArrived(f.error)).map((f) => f.item.name);
    if (unsure.length) note += ` 응답이 끊겨 이미 받았을 수 있는 분: ${unsure.join(', ')}`;
    if (r.skipped.length) note += ` ${BUSY_STOP_MSG} (보내지 않은 분 ${r.skipped.length}명)`;
    // 알리는 동안(수 분) 다른 화면이 마감했을 수 있으니 최신 회람에 '다시 알린 때'만 더한다
    const at = new Date().toISOString();
    try {
      // 같은 때를 두 번 붙이지 않는다(R15C-4: 저장 결과를 모른 채 다시 적용돼도 한 번만)
      const fresh = await ctx.store.patch(s.c.id, (c) => ((c.reminded || []).indexOf(at) >= 0 ? undefined : { ...c, reminded: (c.reminded || []).concat(at) }));
      ctx.update(fresh);
    } catch (e) {
      note += isGone(e) ? ' 그사이 회람이 지워졌습니다.' : ' 알린 기록은 저장하지 못했습니다.';
      if (isGone(e)) {
        ctx.remove(s.c.id);
        ctx.setOpenId(undefined);
      }
    }
    audit('circular', '회람 다시 알림', r.ok.length, s.c.title.slice(0, 40));
    setStep('');
    setBusy(false);
    setMsg({ ok: !failed.length && !note, warn: true, text: `${r.ok.length}명께 다시 알렸습니다.${changed ? ' (그사이 바뀐 받는 사람을 반영했습니다.)' : ''}${failed.length ? ` 못 보낸 분: ${failed.join(', ')}` : ''}${note}` });
  };

  const refresh = async (): Promise<void> => {
    setBusy(true);
    try {
      const fresh = await ctx.store.reload(s.c.id);
      if (fresh) ctx.update(fresh);
      else {
        ctx.remove(s.c.id);
        ctx.setOpenId(undefined);
        setMsg({ ok: false, warn: true, text: `'${s.c.title}' 회람은 그사이 지워졌습니다.` });
      }
    } catch (e) {
      setMsg({ ok: false, text: friendlyError(e) });
    } finally {
      setBusy(false);
    }
  };

  const toggleClose = async (): Promise<void> => {
    if (!s.c.closed && !(await ask(`'${s.c.title}' 회람을 마감할까요?\n• 받은 선생님의 목록에서 빨간 점이 사라집니다.\n• 다시 열 수 있습니다.`, '마감하기'))) return;
    setBusy(true);
    try {
      const want = !s.c.closed;
      let already = false;
      // 저장 직전 다시 읽어, 그사이 바뀐 다른 내용(다시 알림 등)을 지우지 않는다
      const fresh = await ctx.store.patch(s.c.id, (c, again) => {
        if (!!c.closed === want) {
          // 결과를 모른 앞 저장 뒤라면 내 마감이 들어간 것일 수 있다(R16C-8): '다른 화면에서 이미'라고 하지 않는다
          already = !again;
          return undefined;
        }
        return { ...c, closed: want };
      });
      ctx.update(fresh);
      setMsg({
        ok: true,
        text: already ? `그사이 다른 화면에서 이미 ${want ? '마감' : '다시 열기'}했습니다.` : want ? '마감했습니다.' : '다시 열었습니다.'
      });
    } catch (e) {
      onSaveError(e);
    } finally {
      setBusy(false);
    }
  };

  /** 받는 사람 한 분을 대상에서 제외하거나 다시 대상으로(회람.json patch: 저장 직전 다시 읽어 합침) */
  const setExcluded = async (p: ICircularPerson, exclude: boolean): Promise<void> => {
    const ok = exclude
      ? await ask(
          `${p.name} 선생님을 '${s.c.title}' 회람 대상에서 제외할까요?\n• 확인율 계산에서 빠지고, 그 선생님의 받은 회람 목록·빨간 점에서도 사라집니다.\n• 누가 언제 제외했는지 기록이 남고, '다시 대상으로'로 되돌릴 수 있습니다.`,
          '대상에서 제외'
        )
      : await ask(`${p.name} 선생님을 '${s.c.title}' 회람 대상으로 다시 넣을까요?\n• 그 선생님의 받은 회람 목록에 다시 보입니다.`, '다시 대상으로');
    if (!ok) return;
    setBusy(true);
    setMsg(undefined);
    try {
      let already = false;
      const fresh = await ctx.store.patch(s.c.id, (c, again) => {
        const next = exclude ? excludeRecipient(c, p.email, ctx.myName) : includeRecipient(c, p.email);
        // 결과를 모른 앞 저장 뒤의 다시 적용이면 이미 됨은 내 저장일 수 있다(R16C-8)
        if (!next) already = !again;
        return next;
      });
      ctx.update(fresh);
      audit('circular', exclude ? '회람 대상에서 제외' : '회람 다시 대상으로', 1, `${s.c.title.slice(0, 30)} · ${p.name}`);
      setMsg({
        ok: true,
        text: already
          ? `그사이 다른 화면에서 이미 ${exclude ? '제외' : '다시 대상으로'} 했습니다.`
          : exclude
            ? `${p.name} 선생님을 대상에서 제외했습니다.`
            : `${p.name} 선생님을 다시 대상으로 넣었습니다.`
      });
    } catch (e) {
      onSaveError(e);
    } finally {
      setBusy(false);
    }
  };

  const del = async (): Promise<void> => {
    if (!(await ask(`'${s.c.title}' 회람을 지울까요? 되돌릴 수 없습니다.\n• 첨부 파일과 확인 기록도 함께 지워집니다.`, '지우기'))) return;
    setBusy(true);
    try {
      await ctx.store.remove(s.c.id);
      audit('circular', '회람 지움', 1, s.c.title.slice(0, 40));
      ctx.remove(s.c.id);
      ctx.setOpenId(undefined);
      setMsg(undefined);
    } catch (e) {
      setMsg({ ok: false, text: friendlyError(e) });
    } finally {
      setBusy(false);
    }
  };

  const downloadXlsx = async (): Promise<void> => {
    const ExcelJS = await loadExcelJS();
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('확인 현황');
    ws.columns = [
      { header: '이름', key: 'name', width: 14 },
      { header: '이메일', key: 'email', width: 30 },
      { header: '확인', key: 'ok', width: 8 },
      { header: '확인 시각', key: 'at', width: 18 }
    ];
    done.forEach((p) => ws.addRow({ name: p.name, email: p.email, ok: 'O', at: when(p.at) }));
    waiting.forEach((p) => ws.addRow({ name: p.name, email: p.email, ok: '', at: '' }));
    excluded.forEach((p) => ws.addRow({ name: p.name, email: p.email, ok: '제외', at: `${p.by} 선생님 ${when(p.at)}` }));
    ws.getRow(1).font = { bold: true };
    ws.insertRow(1, [`${s.c.title} — 확인 ${done.length}/${total}명 (${isoDate()} 기준)`]);
    ws.getRow(1).font = { bold: true, size: 13 };
    ws.mergeCells('A1:D1');
    const buf = await wb.xlsx.writeBuffer();
    saveBlob(new Blob([buf], { type: XLSX_TYPE }), `${safeFileName(`회람 확인 현황 - ${s.c.title}`)}.xlsx`);
  };
  const download = (): void => {
    downloadXlsx().catch((e) => setMsg({ ok: false, text: `엑셀을 만들지 못했습니다: ${friendlyError(e)}` }));
  };

  return (
    <div>
      {askEl}
      {stayEl}
      {head}
      <div className={styles.lookupSplit}>
        <div className={styles.courseList}>
          {mine.map((x) => {
            const pr = progressOf(x);
            const n = activeRecipients(x.c).length;
            return (
              <button
                key={x.c.id}
                type="button"
                className={`${styles.courseItem} ${x.c.id === s.c.id ? styles.courseOn : ''}`}
                onClick={() =>
                  stay(() => {
                    setMsg(undefined);
                    setShowBody(false);
                    ctx.setOpenId(x.c.id);
                    scrollToDetail(detailRef);
                  })
                }
              >
                <span className={styles.courseMain}>
                  <b>{x.c.title}</b>
                  <span className={styles.muted}>
                    {x.c.byEmail !== ctx.myEmail ? `${x.c.by} · ` : ''}
                    {when(x.c.at)} · 확인 {pr.done.length}/{n}
                  </span>
                  <span className={styles.circBar}>
                    <span style={{ width: `${n ? (pr.done.length / n) * 100 : 0}%` }} />
                  </span>
                </span>
                {x.c.closed ? (
                  <span className={styles.roleTag}>마감</span>
                ) : isOverdue(x.c, ctx.today) && pr.waiting.length ? (
                  <span className={`${styles.roleTag} ${styles.roleOriginal}`}>기한 지남</span>
                ) : null}
              </button>
            );
          })}
        </div>
        <div ref={detailRef} className={`${styles.courseDetail} ${styles.section}`} style={{ marginTop: 0 }}>
          <div className={styles.detailHead}>
            <div>
              <h3 className={styles.h3} style={{ marginTop: 0 }}>
                {s.c.title}
              </h3>
              <div className={styles.muted}>{metaLine(s.c, ctx.today)}</div>
              {s.c.reminded && s.c.reminded.length > 0 && (
                <div className={styles.muted}>
                  다시 알림 {s.c.reminded.length}번 (마지막 {when(s.c.reminded[s.c.reminded.length - 1])})
                </div>
              )}
            </div>
            <div className={styles.detailBtns}>
              <button type="button" className={styles.pillBtn} onClick={() => setShowBody(!showBody)}>
                {showBody ? '내용 접기' : '📄 내용 보기'}
              </button>
              <button type="button" className={styles.pillBtn} onClick={refresh} disabled={busy}>
                🔄
              </button>
            </div>
          </div>
          {showBody && <CircularBody c={s.c} />}
          <div className={styles.stats}>
            <div className={styles.stat}>
              <span className={styles.statIcon}>✅</span>
              <div>
                <div className={styles.statValue}>
                  {done.length}/{total}
                </div>
                <div className={styles.muted}>확인 ({pct}%)</div>
              </div>
            </div>
            <div className={styles.stat}>
              <span className={styles.statIcon}>⏳</span>
              <div>
                <div className={styles.statValue}>{waiting.length}</div>
                <div className={styles.muted}>아직 확인 안 함</div>
              </div>
            </div>
          </div>
          {msg && (
            <MessageBar messageBarType={barType(msg)} isMultiline styles={{ root: { marginBottom: 10 } }}>
              {msg.text}
            </MessageBar>
          )}
          {busy && step && <ProgressIndicator label={step} />}
          <div className={styles.detailBtns} style={{ marginBottom: 12 }}>
            {canEdit && (
              <PrimaryButton
                text={`확인 안 한 ${waiting.filter((p) => p.id !== ctx.data.me.id).length}명께 다시 알리기`}
                disabled={busy || s.c.closed || !waiting.some((p) => p.id !== ctx.data.me.id)}
                onClick={remind}
              />
            )}
            <DefaultButton text="📥 확인 현황 엑셀" onClick={download} />
            {canEdit && <DefaultButton text={s.c.closed ? '다시 열기' : '마감하기'} disabled={busy} onClick={toggleClose} />}
            {canEdit && <DefaultButton text={manage ? '받는 사람 고치기 닫기' : '👥 받는 사람 고치기'} disabled={busy} onClick={() => setManage(!manage)} />}
            {canEdit && <DefaultButton text="회람 지우기" disabled={busy} onClick={del} />}
          </div>
          {canEdit && manage && (
            <PagedRows rows={[...waiting.map((p) => ({ p, at: '' })), ...done.map((p) => ({ p, at: p.at }))]} label="받는 사람 쪽 번호">
              {(rows) => (
            <div className={styles.tableWrap} style={{ marginBottom: 12 }}>
              <table className={styles.table}>
                <thead>
                  <tr>
                    <th>받는 사람</th>
                    <th>확인</th>
                    <th />
                  </tr>
                </thead>
                <tbody>
                  {rows.map(({ p, at }) => (
                    <tr key={p.email}>
                      <td>{p.name}</td>
                      <td className={styles.muted}>{at ? `확인함 ${when(at)}` : '아직'}</td>
                      <td>
                        <button type="button" className={styles.enBtn} disabled={busy} aria-label={`${p.name} 선생님 대상에서 제외`} onClick={() => setExcluded(p, true)}>
                          대상에서 제외
                        </button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
              )}
            </PagedRows>
          )}
          <h4 className={styles.h3}>⏳ 아직 확인 안 한 선생님 {waiting.length}명</h4>
          <div className={styles.circPeople}>
            {waiting.length ? (
              waiting.map((p) => (
                <span key={p.email} className={styles.roleTag}>
                  {p.name}
                </span>
              ))
            ) : (
              <span className={styles.okText}>모두 확인했습니다 🎉</span>
            )}
          </div>
          <h4 className={styles.h3}>✅ 확인한 선생님 {done.length}명</h4>
          <div className={styles.circPeople}>
            {done.map((p) => (
              <span key={p.email} className={`${styles.roleTag} ${styles.circDone}`} title={when(p.at)}>
                {p.name} <span className={styles.muted}>{when(p.at)}</span>
              </span>
            ))}
          </div>
          {excluded.length > 0 && (
            <>
              <h4 className={styles.h3}>🚫 대상에서 제외 {excluded.length}명</h4>
              <p className={styles.muted} style={{ margin: '0 0 6px' }}>
                확인율 계산에 넣지 않습니다.
              </p>
              <div className={styles.circPeople}>
                {excluded.map((p) => (
                  <span key={p.email} className={styles.roleTag} style={{ whiteSpace: 'normal' }}>
                    {p.name} <span className={styles.muted}>제외됨({p.by} 선생님 · {when(p.at)})</span>
                    {canEdit && (
                      <button type="button" className={styles.enBtn} style={{ marginLeft: 6 }} disabled={busy} aria-label={`${p.name} 선생님 다시 대상으로`} onClick={() => setExcluded(p, false)}>
                        다시 대상으로
                      </button>
                    )}
                  </span>
                ))}
              </div>
            </>
          )}
        </div>
      </div>
    </div>
  );
}

// ---------------------------------------------------------------- 새 회람

function ComposeTab({ ctx, shown, onShow }: { ctx: ICtx; /** 지금 이 탭을 보고 있는지(다른 탭을 보는 동안은 숨겨 둠) */ shown: boolean; onShow: (id: string) => void }): React.ReactElement {
  const { data } = ctx;
  const myId = data.me.id;
  const [selected, setSelected] = React.useState<string[]>([]);
  const [title, setTitle] = React.useState('');
  const [body, setBody] = React.useState('');
  const [due, setDue] = React.useState(defaultDue());
  const [noDue, setNoDue] = React.useState(false);
  const [files, setFiles] = React.useState<File[]>([]);
  const [dragOver, setDragOver] = React.useState(false);
  const inputRef = React.useRef<HTMLInputElement>(null);
  const [phase, setPhase] = React.useState<'edit' | 'sending' | 'done'>('edit');
  const [step, setStep] = React.useState('');
  const [pct, setPct] = React.useState<number | undefined>();
  /** maybe = failed 가운데 응답이 끊겨 이미 받았을 수 있는 분의 번호(id) */
  const [sent, setSent] = React.useState<{ c: ICircular; ok: number; failed: ICircularPerson[]; maybe: string[] } | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  const [ask, askEl] = useConfirm();
  const groups = useSavedGroups(myId);
  const subjects = useSubjects(ctx.graph, ctx.config, ctx.data, ctx.teachers);
  // 40명 넘으면 '외 N명'으로 줄이되 누르면 모두 펼친다(훅은 아래 return보다 먼저 불러야 한다)
  const [showAll, setShowAll] = React.useState(false);
  useCloseGuard(phase === 'sending');
  useStayGate('circular', phase === 'sending' ? 'busy' : phase === 'edit' && (title.trim() || body.trim() || files.length || selected.length) ? 'dirty' : undefined);

  const reset = (): void => {
    setPhase('edit');
    setSent(undefined);
    setErr(undefined);
    setTitle('');
    setBody('');
    setFiles([]);
    setSelected([]);
    setDue(defaultDue());
    setNoDue(false);
  };
  // 모두 잘 보낸 뒤 다른 탭으로 옮기면 다음에 새 회람을 빈 칸으로 연다(못 보낸 분이 있으면 다시 보내기를 남겨 둔다)
  React.useEffect(() => {
    if (!shown && phase === 'done' && sent && !sent.failed.length) reset();
  }, [shown]);

  if (!ctx.teachers) return <Spinner size={SpinnerSize.large} label="선생님 목록을 불러오는 중..." />;
  if (ctx.teachersErr)
    return (
      <MessageBar messageBarType={MessageBarType.error} isMultiline>
        선생님 명단을 읽지 못했습니다: {ctx.teachersErr} <Link onClick={ctx.reloadTeachers}>다시 시도</Link>
      </MessageBar>
    );
  if (!ctx.teachers.length)
    return <MessageBar messageBarType={MessageBarType.warning}>선생님 명단이 비어 있습니다. 관리 › 선생님 명단 설정과 앱 권한을 확인해 주세요.</MessageBar>;
  const byId: { [id: string]: ITeacher } = {};
  ctx.teachers.forEach((t) => (byId[t.id] = t));
  const sel = selected.filter((id) => byId[id] && id !== myId);
  const pastDue = !noDue && !!due && due < ctx.today;

  const addFiles = (list: FileList | File[] | null): void => {
    if (!list) return;
    const all = Array.prototype.slice.call(list) as File[];
    // 너무 큰 첨부는 받지 않는다(M-35)
    const big = all.filter((x) => x.size > MAX_ATTACH);
    const arr = all.filter((x) => x.size <= MAX_ATTACH);
    setErr(big.length ? `${big.map((x) => `'${x.name}'`).join(', ')}은(는) ${Math.round(MAX_ATTACH / 1024 / 1024)}MB보다 커서 뺐습니다. SharePoint 링크를 본문에 적어 주세요.` : undefined);
    setFiles((f) => f.concat(arr.filter((x) => !f.some((y) => y.name === x.name && y.size === x.size))));
  };

  const draft: ICircular = {
    id: 'preview',
    title: title.trim() || '(제목)',
    body: body.trim(),
    by: ctx.myName,
    byEmail: ctx.myEmail,
    byId: myId,
    at: new Date().toISOString(),
    due: noDue ? undefined : due,
    to: [],
    files: files.map((f) => ({ name: f.name, url: '#', size: f.size }))
  };

  /** 보내지 못한 분(실패 + 요청이 많아 멈춰 보내지 않은 분). maybe = 그 가운데 응답이 끊겨 이미 받았을 수 있는 분 */
  const chatTo = async (c: ICircular, people: ICircularPerson[]): Promise<{ failed: ICircularPerson[]; maybe: string[] }> => {
    const r = await sendInTurn(people, async (p, i) => {
      setStep(`채팅 보내는 중 (${i + 1}/${people.length}) ${p.name} 선생님`);
      setPct((i + 1) / people.length);
      await ctx.graph.sendOneOnOne(myId, p.id, circularHtml({ c, name: p.name, appName: ctx.appName, link: ctx.link(c.id) }));
    });
    if (r.stopped) setErr(`${BUSY_STOP_MSG} 아래 '다시 보내기'로 남은 분께 보낼 수 있습니다.`);
    return { failed: r.failed.map((f) => f.item).concat(r.skipped), maybe: r.failed.filter((f) => mayHaveArrived(f.error)).map((f) => f.item.id) };
  };

  const send = async (): Promise<void> => {
    const targets = sel.map((id) => byId[id]);
    if (!targets.length || !title.trim() || !body.trim()) return;
    if (
      !(await ask(
        [
          `'${title.trim()}' 회람을 ${targets.length}명께 보낼까요?`,
          '• 선생님마다 1:1 채팅으로 알림이 갑니다.',
          files.length ? `• 첨부 ${files.length}개를 함께 보냅니다.` : '',
          pastDue ? '• 확인 기한이 이미 지난 날짜입니다.' : ''
        ]
          .filter((x) => !!x)
          .join('\n'),
        pastDue ? `그래도 ${targets.length}명께 보내기` : `${targets.length}명께 보내기`
      ))
    )
      return;
    setPhase('sending');
    setErr(undefined);
    setPct(undefined);
    const id = newCircularId(ctx.myEmail, new Date(), randomTag());
    let c: ICircular;
    const up: ICircularFile[] = [];
    try {
      for (let i = 0; i < files.length; i++) {
        setStep(`첨부 올리는 중 (${i + 1}/${files.length}) ${files[i].name}`);
        up.push(await ctx.store.upload(id, files[i].name, await files[i].arrayBuffer()));
      }
      setStep('회람 저장 중...');
      c = {
        ...draft,
        id,
        title: title.trim(),
        at: new Date().toISOString(),
        to: targets.map((t) => ({ id: t.id, name: t.name, email: t.email.toLowerCase() })),
        files: up
      };
      await ctx.store.create(c);
    } catch (e) {
      // 올린 첨부가 남지 않게 이번에 만든 폴더를 지운다(M-35). 같은 번호가 이미 있던 경우는 남의 회람이니 두기
      if (up.length && !/같은 번호/.test(String((e as Error).message))) await ctx.store.remove(id).catch(() => undefined);
      setErr(`회람을 저장하지 못해 보내지 않았습니다: ${friendlyError(e)}`);
      setPhase('edit');
      setStep('');
      return;
    }
    ctx.update({ c, receipts: [] });
    const { failed, maybe } = await chatTo(c, c.to);
    audit('circular', '회람 보냄', c.to.length - failed.length, c.title.slice(0, 40));
    setSent({ c, ok: c.to.length - failed.length, failed, maybe });
    setStep('');
    setPhase('done');
  };

  const isMaybe = (p: ICircularPerson): boolean => !!sent && sent.maybe.indexOf(p.id) >= 0;
  /** 확실히 못 받은 분 / 이미 받았을 수 있어 확인이 필요한 분 */
  const sureFailed = sent ? sent.failed.filter((p) => !isMaybe(p)) : [];
  const maybeFailed = sent ? sent.failed.filter(isMaybe) : [];
  const retry = async (people: ICircularPerson[]): Promise<void> => {
    if (!sent) return;
    const unsure = people.filter(isMaybe);
    if (
      unsure.length &&
      !(await ask(
        `${unsure.map((p) => p.name).join(', ')} 선생님은 응답이 끊겨 이미 받았을 수 있습니다. Teams 채팅에서 확인한 뒤, 받지 못한 것이 맞으면 보내 주세요(두 번 갈 수 있음).`,
        '그래도 보내기'
      ))
    )
      return;
    setPhase('sending');
    setErr(undefined);
    setPct(undefined);
    const r = await chatTo(sent.c, people);
    const failed = sent.failed.filter((p) => people.indexOf(p) < 0).concat(r.failed);
    // 다시 보내기도 실패했으면 '이미 받았을 수 있음' 표시는 남긴다
    const maybe = failed.map((p) => p.id).filter((id) => sent.maybe.indexOf(id) >= 0 || r.maybe.indexOf(id) >= 0);
    setSent({ ...sent, ok: sent.ok + people.length - r.failed.length, failed, maybe });
    setStep('');
    setPhase('done');
  };

  const preview = sel.length ? byId[sel[0]] : undefined;
  const SHOW = 40;

  return (
    <div className={styles.chatSplit}>
      {askEl}
      {groups.el}
      <RecipientPicker
        teachers={ctx.teachers}
        homerooms={data.homerooms}
        myId={myId}
        selected={selected}
        onChange={setSelected}
        busy={phase !== 'edit'}
        saved={groups.saved}
        onRemoveSaved={groups.remove}
        showSubjects
        subjects={subjects}
        deptGroups={data.settings.deptGroups}
        title={
          <>
            <span className={styles.badge}>1</span> 받는 선생님 고르기
          </>
        }
      />
      <div className={styles.composePanel}>
        <div className={styles.panelTitle}>
          <span className={styles.badge}>2</span> 받는 사람 <b>{sel.length}명</b>
          <span className={styles.spacer} />
          {sel.length > 0 && phase === 'edit' && (
            <button type="button" className={styles.pillBtn} onClick={() => setSelected([])}>
              ✕ 모두 비우기
            </button>
          )}
        </div>
        {sel.length === 0 ? (
          <p className={styles.muted}>왼쪽에서 선생님을 골라 주세요.</p>
        ) : (
          <>
            {/* 펼치면 상자 높이 제한을 풀어 모두 보이게. 펼치기·접기 단추는 스크롤 상자 밖(아래)에 둔다 */}
            <div className={styles.selChips} style={showAll ? { maxHeight: 'none', overflowY: 'visible' } : undefined}>
              {(showAll ? sel : sel.slice(0, SHOW)).map((id) => (
                <span key={id} className={styles.selChip}>
                  {byId[id].name}
                  {phase === 'edit' && (
                    <button type="button" onClick={() => setSelected(selected.filter((x) => x !== id))} aria-label={`${byId[id].name} 빼기`}>
                      ✕
                    </button>
                  )}
                </span>
              ))}
            </div>
            {sel.length > SHOW && (
              <button type="button" className={styles.linkBtn} style={{ marginTop: 6 }} onClick={() => setShowAll(!showAll)} title={showAll ? undefined : '받는 사람을 모두 보여 줍니다'}>
                {showAll ? '접기' : `외 ${sel.length - SHOW}명 모두 보기`}
              </button>
            )}
          </>
        )}

        <div className={styles.panelTitle} style={{ marginTop: 14 }}>
          <span className={styles.badge}>3</span> 회람 내용
        </div>
        <TextField
          label="제목"
          placeholder="예: 12월 교직원 연수 안내"
          value={title}
          maxLength={TITLE_MAX}
          description={title.length >= TITLE_MAX ? `제목은 ${TITLE_MAX}자까지 쓸 수 있습니다.` : undefined}
          onChange={(_, v) => setTitle(v || '')}
          disabled={phase !== 'edit'}
        />
        <TextField
          label="내용"
          multiline
          rows={8}
          autoAdjustHeight
          placeholder="회람으로 돌릴 내용을 적어 주세요. 채팅에는 앞부분만 보이고, 전체 내용은 앱에서 봅니다."
          value={body}
          onChange={(_, v) => setBody(v || '')}
          disabled={phase !== 'edit'}
        />
        <div className={styles.filterRow} style={{ marginTop: 10 }}>
          <span>확인 기한</span>
          <span className={styles.ccDate}>
            <input type="date" value={due} min={ctx.today} disabled={noDue || phase !== 'edit'} onChange={(e) => setDue(e.target.value)} aria-label="확인 기한" />
          </span>
          <Checkbox label="기한 없음" checked={noDue} disabled={phase !== 'edit'} onChange={(_, c) => setNoDue(!!c)} />
        </div>
        {pastDue && phase === 'edit' && <p className={styles.circWarn}>확인 기한이 이미 지난 날짜입니다. 날짜를 확인해 주세요.</p>}

        <div
          className={`${styles.drop} ${styles.dropSmall} ${dragOver ? styles.active : ''}`}
          role="button"
          tabIndex={0}
          onClick={() => phase === 'edit' && inputRef.current?.click()}
          onKeyDown={(e) => (e.key === 'Enter' || e.key === ' ') && phase === 'edit' && inputRef.current?.click()}
          onDragOver={(e) => {
            e.preventDefault();
            setDragOver(true);
          }}
          onDragLeave={() => setDragOver(false)}
          onDrop={(e) => {
            e.preventDefault();
            setDragOver(false);
            if (phase === 'edit') addFiles(e.dataTransfer.files);
          }}
        >
          📎 첨부 파일을 끌어다 놓거나 눌러서 골라 주세요 (선택, 학교 사이트의 앱 설정 폴더에 저장)
          <input
            ref={inputRef}
            type="file"
            multiple
            hidden
            onChange={(e) => {
              const list = e.target.files ? (Array.prototype.slice.call(e.target.files) as File[]) : [];
              e.target.value = '';
              addFiles(list);
            }}
          />
        </div>
        {files.length > 0 && (
          <div className={styles.fileChips}>
            {files.map((f) => (
              <span key={`${f.name}|${f.size}`} className={styles.selChip}>
                📄 {f.name} <span className={styles.muted}>{fmtSize(f.size)}</span>
                {phase === 'edit' && (
                  <button type="button" onClick={() => setFiles(files.filter((x) => x !== f))} aria-label={`${f.name} 빼기`}>
                    ✕
                  </button>
                )}
              </span>
            ))}
          </div>
        )}

        {preview && title.trim() && body.trim() && (
          <>
            <div className={styles.muted} style={{ marginTop: 12 }}>
              미리 보기 ({preview.name} 선생님이 받는 채팅)
            </div>
            <div className={styles.chatBubble}>
              <div className={styles.chatFrom}>
                <span className={styles.avatar}>{ctx.myName.slice(0, 1)}</span>
                {ctx.myName} → {preview.name}
              </div>
              <div dangerouslySetInnerHTML={{ __html: circularHtml({ c: draft, name: preview.name, appName: ctx.appName, link: ctx.link('preview') }) }} />
            </div>
          </>
        )}

        {err && (
          <MessageBar messageBarType={MessageBarType.error} isMultiline styles={{ root: { marginTop: 10 } }}>
            {err}
          </MessageBar>
        )}
        {phase === 'sending' && <ProgressIndicator label={step || '준비 중...'} percentComplete={pct} styles={{ root: { marginTop: 12 } }} />}
        {phase === 'done' && sent && (
          <MessageBar messageBarType={sent.failed.length ? MessageBarType.warning : MessageBarType.success} isMultiline styles={{ root: { marginTop: 12 } }}>
            회람을 보냈습니다. 채팅 알림 {sent.ok}명.
            {sureFailed.length > 0 && ` 채팅을 못 보낸 분: ${sureFailed.map((p) => p.name).join(', ')} (회람에는 들어 있어 앱에서는 보입니다)`}
            {maybeFailed.length > 0 && (
              <>
                <br />⚠ {maybeFailed.map((p) => p.name).join(', ')} 선생님은 응답이 끊겨 이미 받았을 수 있습니다. Teams 채팅에서 확인한 뒤 보내 주세요.
              </>
            )}
          </MessageBar>
        )}

        <div className={styles.composeSend}>
          {phase === 'edit' && (
            <PrimaryButton
              iconProps={{ iconName: 'Send' }}
              text={sel.length ? `${sel.length}명께 회람 보내기` : '회람 보내기'}
              disabled={!sel.length || !title.trim() || !body.trim()}
              onClick={send}
            />
          )}
          {phase === 'done' && sureFailed.length > 0 && <PrimaryButton text={`채팅 못 보낸 ${sureFailed.length}명께 다시 보내기`} onClick={() => retry(sureFailed)} />}
          {phase === 'done' && maybeFailed.length > 0 && <DefaultButton text={`확인이 필요한 ${maybeFailed.length}명께 보내기`} onClick={() => retry(maybeFailed)} />}
          {phase === 'done' && sent && <DefaultButton text="확인 현황 보기" onClick={() => onShow(sent.c.id)} />}
          {phase === 'done' && <DefaultButton text="새 회람 쓰기" onClick={reset} />}
        </div>
      </div>
    </div>
  );
}
