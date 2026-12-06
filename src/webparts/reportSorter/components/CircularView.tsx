import * as React from 'react';
import {
  Checkbox,
  DefaultButton,
  Link,
  MessageBar,
  MessageBarType,
  Pivot,
  PivotItem,
  PrimaryButton,
  ProgressIndicator,
  Spinner,
  SpinnerSize,
  TextField
} from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { DEFAULT_CONFIG, IAppConfig, IAppData, isAdmin } from '../services/config';
import { Graph } from '../services/graph';
import { shortName } from '../services/classify';
import { ITeacher, loadSavedGroups, loadTeacherList, teacherSource } from '../services/teachers';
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
  circularHtml,
  dueLabel,
  hasConfirmed,
  isOverdue,
  isRecipient,
  newCircularId,
  progressOf
} from '../services/circular';
import { RecipientPicker } from './RecipientPicker';
import { Guide } from './Guide';
import { useConfirm } from './Confirm';

interface IProps {
  data: IAppData;
  graph: Graph;
  config: IAppConfig;
  appName: string;
  appLink?: string;
  /** 채팅의 바로가기로 열었을 때 그 회람 번호 */
  openId?: string;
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

/** 이 화면에서 함께 쓰는 값 */
interface ICtx extends IProps {
  store: CircularStore;
  list: ICircularState[];
  myEmail: string;
  myName: string;
  admin: boolean;
  today: string;
  teachers: ITeacher[] | undefined;
  openId: string | undefined;
  setOpenId: (id: string | undefined) => void;
  update: (s: ICircularState) => void;
  remove: (id: string) => void;
  link: (id: string) => string | undefined;
}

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
  const [tab, setTab] = React.useState<Tab>('inbox');
  const [openId, setOpenId] = React.useState<string | undefined>(props.openId);
  const [teachers, setTeachers] = React.useState<ITeacher[] | undefined>();
  const linked = React.useRef(false);

  const load = React.useCallback(() => {
    setErr(undefined);
    store
      .list(limit)
      .then((r) => {
        setList(r.items);
        setMore(r.more);
      })
      .catch((e: Error) => setErr(e.message));
  }, [store, limit]);
  React.useEffect(load, [load]);

  React.useEffect(() => {
    loadTeacherList(graph, teacherSource(config, data.settings, DEFAULT_CONFIG.teacherGroupMail), data.me.userPrincipalName)
      .then(setTeachers)
      .catch(() => setTeachers([]));
  }, [graph, config, data.settings.teacherSource]);

  // 바로가기로 연 회람이 내가 보낸 것이면 '보낸 회람'으로
  React.useEffect(() => {
    if (!list || linked.current || !props.openId) return;
    linked.current = true;
    const s = list.find((x) => x.c.id === props.openId);
    if (s && !isRecipient(s.c, myEmail) && (s.c.byEmail === myEmail || admin)) setTab('sent');
  }, [list]);

  if (err)
    return (
      <MessageBar messageBarType={MessageBarType.error} isMultiline>
        회람을 읽지 못했습니다: {err} <Link onClick={load}>다시 시도</Link>
      </MessageBar>
    );
  if (!list) return <Spinner size={SpinnerSize.large} label="회람을 불러오는 중..." />;

  const ctx: ICtx = {
    ...props,
    store,
    list,
    myEmail,
    myName,
    admin,
    today: isoDate(),
    teachers,
    openId,
    setOpenId,
    update: (s) => setList((l) => (l ? (l.some((x) => x.c.id === s.c.id) ? l.map((x) => (x.c.id === s.c.id ? s : x)) : [s].concat(l)) : l)),
    remove: (id) => setList((l) => (l ? l.filter((x) => x.c.id !== id) : l)),
    link: (id) => featureLink(props.appLink, `circular:${id}`)
  };
  const waiting = list.filter((s) => isRecipient(s.c, myEmail) && !s.c.closed && !hasConfirmed(s, myEmail)).length;
  const sentCount = list.filter((s) => s.c.byEmail === myEmail).length;

  return (
    <div>
      <div className={styles.lookupHead}>
        <div>
          <h2 className={styles.sectionTitle}>📢 회람 확인</h2>
          <p className={styles.muted}>공문·안내를 회람으로 돌리고, 누가 읽고 확인했는지 봅니다.</p>
        </div>
        <div className={styles.detailBtns}>
          <button type="button" className={styles.pillBtn} onClick={load}>
            🔄 새로 고침
          </button>
        </div>
      </div>
      <Guide title="회람 확인은 이렇게 씁니다">
        <ul>
          <li>
            <b>받은 회람</b>에서 내용을 읽고 <b>확인했습니다</b>를 누르세요. 확인하지 않은 회람에는 빨간 점이 붙습니다.
          </li>
          <li>
            <b>새 회람</b>에서 받는 선생님을 고르고 제목·내용·첨부 파일·확인 기한을 적어 보내면, 선생님마다 1:1 채팅으로 알림이 갑니다.
          </li>
          <li>
            <b>보낸 회람</b>에서 누가 확인했는지 보고, 아직 확인하지 않은 선생님께만 다시 알리거나 확인 현황을 엑셀로 내려받습니다.
          </li>
          <li>회람과 첨부 파일은 앱 설정 폴더의 &apos;회람&apos; 폴더에 저장됩니다.</li>
        </ul>
      </Guide>
      <Pivot selectedKey={tab} onLinkClick={(it) => it && setTab(it.props.itemKey as Tab)} headersOnly>
        <PivotItem itemKey="inbox" headerText={`받은 회람${waiting ? ` (${waiting})` : ''}`} />
        <PivotItem itemKey="sent" headerText={`보낸 회람${sentCount ? ` (${sentCount})` : ''}`} />
        <PivotItem itemKey="new" headerText="✏️ 새 회람" />
      </Pivot>
      <div style={{ marginTop: 12 }}>
        {tab === 'inbox' && <InboxTab ctx={ctx} />}
        {tab === 'sent' && <SentTab ctx={ctx} />}
        {tab === 'new' && (
          <ComposeTab
            ctx={ctx}
            onShow={(id) => {
              setOpenId(id);
              setTab('sent');
            }}
          />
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
          {c.files.map((f) => (
            <a key={f.url} href={f.url} target="_blank" rel="noreferrer">
              📎 {f.name} <span className={styles.muted}>{fmtSize(f.size)}</span>
            </a>
          ))}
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
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const mine = ctx.list
    .filter((s) => isRecipient(s.c, ctx.myEmail))
    .map((s) => ({ s, todo: !s.c.closed && !hasConfirmed(s, ctx.myEmail) }))
    .sort((a, b) => (a.todo !== b.todo ? (a.todo ? -1 : 1) : a.s.c.id < b.s.c.id ? 1 : -1));
  if (!mine.length)
    return (
      <div className={styles.empty}>
        <div className={styles.emptyIcon}>📭</div>
        <p>받은 회람이 없습니다.</p>
      </div>
    );
  const cur = mine.find((x) => x.s.c.id === ctx.openId) || mine[0];
  const s = cur.s;
  const done = hasConfirmed(s, ctx.myEmail);
  const myReceipt = s.receipts.find((r) => r.email === ctx.myEmail);

  const confirm = async (): Promise<void> => {
    setBusy(true);
    setMsg(undefined);
    try {
      await ctx.store.confirm(s.c.id, { name: ctx.myName, email: ctx.myEmail });
      const fresh = await ctx.store.reload(s.c.id).catch(() => undefined);
      ctx.update(fresh || { ...s, receipts: s.receipts.concat({ email: ctx.myEmail, at: new Date().toISOString() }) });
      audit('circular', '회람 확인', 1, s.c.title.slice(0, 40));
      // 다음 확인할 회람으로
      const next = mine.find((x) => x.todo && x.s.c.id !== s.c.id);
      setMsg({ ok: true, text: `'${s.c.title}' 확인했습니다.${next ? ' 다음 회람을 열었습니다.' : ''}` });
      if (next) ctx.setOpenId(next.s.c.id);
    } catch (e) {
      setMsg({ ok: false, text: `확인을 저장하지 못했습니다: ${(e as Error).message}` });
    } finally {
      setBusy(false);
    }
  };

  return (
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
      <div className={`${styles.courseDetail} ${styles.section}`} style={{ marginTop: 0 }}>
        <h3 className={styles.h3} style={{ marginTop: 0 }}>
          {s.c.title}
        </h3>
        <div className={styles.muted}>{metaLine(s.c, ctx.today)}</div>
        <CircularBody c={s.c} />
        {msg && (
          <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.error} isMultiline styles={{ root: { marginBottom: 10 } }}>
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
  );
}

// ---------------------------------------------------------------- 보낸 회람

function SentTab({ ctx }: { ctx: ICtx }): React.ReactElement {
  const [all, setAll] = React.useState(false);
  const [busy, setBusy] = React.useState(false);
  const [step, setStep] = React.useState('');
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const [showBody, setShowBody] = React.useState(false);
  const [ask, askEl] = useConfirm();
  const mine = ctx.list.filter((s) => s.c.byEmail === ctx.myEmail || (ctx.admin && all)).sort((a, b) => (a.c.id < b.c.id ? 1 : -1));

  const head = ctx.admin && (
    <Checkbox label="모든 선생님이 보낸 회람 보기(관리자)" checked={all} onChange={(_, c) => setAll(!!c)} styles={{ root: { marginBottom: 10 } }} />
  );
  if (!mine.length)
    return (
      <div>
        {head}
        <div className={styles.empty}>
          <div className={styles.emptyIcon}>📮</div>
          <p>보낸 회람이 없습니다. ✏️ 새 회람에서 보내 보세요.</p>
        </div>
      </div>
    );
  const s = mine.find((x) => x.c.id === ctx.openId) || mine[0];
  const { done, waiting } = progressOf(s);
  const total = s.c.to.length;
  const pct = total ? Math.round((done.length / total) * 100) : 0;
  const canEdit = s.c.byEmail === ctx.myEmail || ctx.admin;

  const remind = async (): Promise<void> => {
    const targets = waiting.filter((p) => p.id !== ctx.data.me.id);
    if (!targets.length) return;
    if (!(await ask(`아직 확인하지 않은 ${targets.length}명께 1:1 채팅으로 다시 알릴까요?`, `${targets.length}명께 다시 알리기`))) return;
    setBusy(true);
    setMsg(undefined);
    const failed: string[] = [];
    for (let i = 0; i < targets.length; i++) {
      const p = targets[i];
      setStep(`다시 알리는 중 (${i + 1}/${targets.length}) ${p.name} 선생님`);
      try {
        await ctx.graph.sendOneOnOne(ctx.data.me.id, p.id, circularHtml({ c: s.c, name: p.name, appName: ctx.appName, link: ctx.link(s.c.id), remind: true }));
      } catch {
        failed.push(p.name);
      }
    }
    const c: ICircular = { ...s.c, reminded: (s.c.reminded || []).concat(new Date().toISOString()) };
    await ctx.store.save(c).catch(() => undefined);
    ctx.update({ ...s, c });
    audit('circular', '회람 다시 알림', targets.length - failed.length, s.c.title.slice(0, 40));
    setStep('');
    setBusy(false);
    setMsg({ ok: !failed.length, text: `${targets.length - failed.length}명께 다시 알렸습니다.${failed.length ? ` 못 보낸 분: ${failed.join(', ')}` : ''}` });
  };

  const refresh = async (): Promise<void> => {
    setBusy(true);
    try {
      const fresh = await ctx.store.reload(s.c.id);
      if (fresh) ctx.update(fresh);
    } catch (e) {
      setMsg({ ok: false, text: (e as Error).message });
    } finally {
      setBusy(false);
    }
  };

  const toggleClose = async (): Promise<void> => {
    if (!s.c.closed && !(await ask(`'${s.c.title}' 회람을 마감할까요? 받은 선생님의 목록에서 빨간 점이 사라집니다. 다시 열 수 있습니다.`, '마감하기'))) return;
    setBusy(true);
    try {
      const c: ICircular = { ...s.c, closed: !s.c.closed };
      await ctx.store.save(c);
      ctx.update({ ...s, c });
      setMsg({ ok: true, text: c.closed ? '마감했습니다.' : '다시 열었습니다.' });
    } catch (e) {
      setMsg({ ok: false, text: (e as Error).message });
    } finally {
      setBusy(false);
    }
  };

  const del = async (): Promise<void> => {
    if (!(await ask(`'${s.c.title}' 회람을 지울까요? 첨부 파일과 확인 기록도 함께 지워지고 되돌릴 수 없습니다.`, '지우기'))) return;
    setBusy(true);
    try {
      await ctx.store.remove(s.c.id);
      audit('circular', '회람 지움', 1, s.c.title.slice(0, 40));
      ctx.remove(s.c.id);
      ctx.setOpenId(undefined);
      setMsg(undefined);
    } catch (e) {
      setMsg({ ok: false, text: (e as Error).message });
    } finally {
      setBusy(false);
    }
  };

  const download = async (): Promise<void> => {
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
    ws.getRow(1).font = { bold: true };
    ws.insertRow(1, [`${s.c.title} — 확인 ${done.length}/${total}명 (${isoDate()} 기준)`]);
    ws.getRow(1).font = { bold: true, size: 13 };
    ws.mergeCells('A1:D1');
    const buf = await wb.xlsx.writeBuffer();
    saveBlob(new Blob([buf], { type: XLSX_TYPE }), `${safeFileName(`회람 확인 현황 - ${s.c.title}`)}.xlsx`);
  };

  return (
    <div>
      {askEl}
      {head}
      <div className={styles.lookupSplit}>
        <div className={styles.courseList}>
          {mine.map((x) => {
            const pr = progressOf(x);
            const n = x.c.to.length;
            return (
              <button
                key={x.c.id}
                type="button"
                className={`${styles.courseItem} ${x.c.id === s.c.id ? styles.courseOn : ''}`}
                onClick={() => {
                  setMsg(undefined);
                  setShowBody(false);
                  ctx.setOpenId(x.c.id);
                }}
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
        <div className={`${styles.courseDetail} ${styles.section}`} style={{ marginTop: 0 }}>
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
            <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.warning} isMultiline styles={{ root: { marginBottom: 10 } }}>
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
            {canEdit && <DefaultButton text="회람 지우기" disabled={busy} onClick={del} />}
          </div>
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
        </div>
      </div>
    </div>
  );
}

// ---------------------------------------------------------------- 새 회람

function ComposeTab({ ctx, onShow }: { ctx: ICtx; onShow: (id: string) => void }): React.ReactElement {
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
  const [sent, setSent] = React.useState<{ c: ICircular; ok: number; failed: ICircularPerson[] } | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  const [ask, askEl] = useConfirm();
  const saved = React.useMemo(() => loadSavedGroups(myId), [myId]);

  if (!ctx.teachers) return <Spinner size={SpinnerSize.large} label="선생님 목록을 불러오는 중..." />;
  if (!ctx.teachers.length)
    return <MessageBar messageBarType={MessageBarType.warning}>선생님 목록을 읽지 못했습니다. 관리 › 선생님 명단 설정과 앱 권한을 확인해 주세요.</MessageBar>;
  const byId: { [id: string]: ITeacher } = {};
  ctx.teachers.forEach((t) => (byId[t.id] = t));
  const sel = selected.filter((id) => byId[id] && id !== myId);

  const addFiles = (list: FileList | File[] | null): void => {
    if (!list) return;
    const arr = Array.prototype.slice.call(list) as File[];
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

  const chatTo = async (c: ICircular, people: ICircularPerson[]): Promise<ICircularPerson[]> => {
    const failed: ICircularPerson[] = [];
    for (let i = 0; i < people.length; i++) {
      const p = people[i];
      setStep(`채팅 보내는 중 (${i + 1}/${people.length}) ${p.name} 선생님`);
      setPct((i + 1) / people.length);
      try {
        await ctx.graph.sendOneOnOne(myId, p.id, circularHtml({ c, name: p.name, appName: ctx.appName, link: ctx.link(c.id) }));
      } catch {
        failed.push(p);
      }
    }
    return failed;
  };

  const send = async (): Promise<void> => {
    const targets = sel.map((id) => byId[id]);
    if (!targets.length || !title.trim() || !body.trim()) return;
    if (
      !(await ask(
        `'${title.trim()}' 회람을 ${targets.length}명께 보냅니다. 선생님마다 1:1 채팅으로 알림이 갑니다.${files.length ? ` 첨부 ${files.length}개.` : ''}`,
        `${targets.length}명께 보내기`
      ))
    )
      return;
    setPhase('sending');
    setErr(undefined);
    setPct(undefined);
    const id = newCircularId(ctx.myEmail);
    let c: ICircular;
    try {
      const up: ICircularFile[] = [];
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
      await ctx.store.save(c);
    } catch (e) {
      setErr(`회람을 저장하지 못해 보내지 않았습니다: ${(e as Error).message}`);
      setPhase('edit');
      setStep('');
      return;
    }
    ctx.update({ c, receipts: [] });
    const failed = await chatTo(c, c.to);
    audit('circular', '회람 보냄', c.to.length - failed.length, c.title.slice(0, 40));
    setSent({ c, ok: c.to.length - failed.length, failed });
    setStep('');
    setPhase('done');
  };

  const retry = async (): Promise<void> => {
    if (!sent) return;
    setPhase('sending');
    const failed = await chatTo(sent.c, sent.failed);
    setSent({ ...sent, ok: sent.ok + sent.failed.length - failed.length, failed });
    setStep('');
    setPhase('done');
  };

  const reset = (): void => {
    setPhase('edit');
    setSent(undefined);
    setTitle('');
    setBody('');
    setFiles([]);
    setSelected([]);
    setDue(defaultDue());
    setNoDue(false);
  };

  const preview = sel.length ? byId[sel[0]] : undefined;
  const SHOW = 40;

  return (
    <div className={styles.chatSplit}>
      {askEl}
      <RecipientPicker
        teachers={ctx.teachers}
        homerooms={data.homerooms}
        myId={myId}
        selected={selected}
        onChange={setSelected}
        busy={phase !== 'edit'}
        saved={saved}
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
          <div className={styles.selChips}>
            {sel.slice(0, SHOW).map((id) => (
              <span key={id} className={styles.selChip}>
                {byId[id].name}
                {phase === 'edit' && (
                  <button type="button" onClick={() => setSelected(selected.filter((x) => x !== id))} aria-label={`${byId[id].name} 빼기`}>
                    ✕
                  </button>
                )}
              </span>
            ))}
            {sel.length > SHOW && <span className={styles.muted}>외 {sel.length - SHOW}명</span>}
          </div>
        )}

        <div className={styles.panelTitle} style={{ marginTop: 14 }}>
          <span className={styles.badge}>3</span> 회람 내용
        </div>
        <TextField label="제목" placeholder="예: 12월 교직원 연수 안내" value={title} onChange={(_, v) => setTitle(v || '')} disabled={phase !== 'edit'} />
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
            <input type="date" value={due} disabled={noDue || phase !== 'edit'} onChange={(e) => setDue(e.target.value)} aria-label="확인 기한" />
          </span>
          <Checkbox label="기한 없음" checked={noDue} disabled={phase !== 'edit'} onChange={(_, c) => setNoDue(!!c)} />
        </div>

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
          📎 첨부 파일을 끌어다 놓거나 눌러서 고르세요 (선택, 학교 사이트의 앱 설정 폴더에 저장)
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
            {sent.failed.length > 0 && ` 채팅을 못 보낸 분: ${sent.failed.map((p) => p.name).join(', ')} (회람에는 들어 있어 앱에서는 보입니다)`}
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
          {phase === 'done' && sent && sent.failed.length > 0 && <PrimaryButton text={`채팅 못 보낸 ${sent.failed.length}명께 다시 보내기`} onClick={retry} />}
          {phase === 'done' && sent && <DefaultButton text="확인 현황 보기" onClick={() => onShow(sent.c.id)} />}
          {phase === 'done' && <DefaultButton text="새 회람 쓰기" onClick={reset} />}
        </div>
      </div>
    </div>
  );
}
