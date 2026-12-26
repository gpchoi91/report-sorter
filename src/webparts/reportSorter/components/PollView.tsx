import * as React from 'react';
import { Checkbox, ChoiceGroup, DefaultButton, Link, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { SlideTabs } from './SlideTabs';
import { IAppConfig, IAppData, isAdmin } from '../services/config';
import { Graph, friendlyError, postCardMessage } from '../services/graph';
import { chatFailText } from '../services/limits';
import { shortName } from '../services/classify';
import { isoDate } from '../services/dates';
import { featureLink } from '../services/enrollment';
import { saveBlob, safeFileName } from '../services/download';
import { audit } from '../services/audit';
import { dueLabel } from '../services/circular';
import {
  IPollState,
  ANON_NOTE,
  POLL_GONE_MSG,
  PollStore,
  canSeeResults,
  isOpen,
  isOwner,
  isPollGone,
  isVoter,
  myVote,
  pollCard,
  pollCsv,
  pollHtml,
  pollRemindTargets,
  tally
} from '../services/poll';
import { useConfirm } from './Confirm';
import { useLeaveWarning } from './useLeaveWarning';
import { useStay } from './useStay';
import { IBarMsg, barType } from './barMsg';
import { BUSY_STOP_MSG, sendInTurn } from '../services/sendLoop';

interface IProps {
  graph: Graph;
  data: IAppData;
  config: IAppConfig;
  appLink?: string;
  /** 채팅의 '투표하기'로 열었을 때 그 투표 번호 */
  openId?: string;
  /** ⚙️ 관리 › 모든 투표: 모든 선생님의 투표를 본다(관리자) */
  allMode?: boolean;
}

type Filter = 'inbox' | 'mine' | 'all';
const PAGE = 30;
const p2 = (n: number): string => String(n).padStart(2, '0');
function when(iso: string): string {
  if (!iso) return '';
  const d = new Date(iso);
  return `${d.getMonth() + 1}/${d.getDate()} ${p2(d.getHours())}:${p2(d.getMinutes())}`;
}

/** 채팅 보내기 › 📊 투표 탭: 받은 투표에 투표하고, 만든 투표의 결과를 본다 */
export function PollView(props: IProps): React.ReactElement {
  const { graph, data, config } = props;
  const store = React.useMemo(() => new PollStore(graph, data.settingsLoc), [graph, data.settingsLoc]);
  const myEmail = (data.me.mail || data.me.userPrincipalName || '').toLowerCase();
  const admin = isAdmin(config, data);
  const [list, setList] = React.useState<IPollState[]>();
  const [more, setMore] = React.useState(false);
  const [failed, setFailed] = React.useState(0);
  /** 목록을 새로 읽은 횟수: 열린 투표도 함께 다시 읽게(M-36) */
  const [loadNo, setLoadNo] = React.useState(0);
  const [limit, setLimit] = React.useState(PAGE);
  const [err, setErr] = React.useState<string>();
  const [filter, setFilter] = React.useState<Filter>();
  const [openId, setOpenId] = React.useState<string | undefined>(props.openId);
  /** 저절로 열린 투표와 그 목록. 투표해 차례가 바뀌어도 그 투표를 그대로 열어 두어 '투표했습니다'가 보이게(R3G-4) */
  const [auto, setAuto] = React.useState<{ id: string; tab: Filter }>();
  const today = isoDate();
  // 다시 알리는 중에 다른 투표·목록·새로 고침을 누르면 못 보낸 분 안내가 사라진다
  // (여러 선생님께 보내기에 적던 글은 이 목록을 옮겨도 남는다)
  const [stay, stayEl] = useStay(['chatBulk']);

  const load = React.useCallback(() => {
    setErr(undefined);
    // 관리 화면이 아니면 나에게 온 투표·내가 만든 투표만 모은다(남의 투표가 많아도 빠지지 않게, M-10).
    // 목록에서는 내 응답만 내용까지 읽고, 남의 응답 내용은 투표를 열 때 읽는다(M-6)
    const opts = props.allMode ? undefined : { keep: (s: IPollState) => isVoter(s.p, myEmail) || isOwner(s.p, myEmail), me: myEmail };
    store
      .list(limit, opts)
      .then((r) => {
        setList(r.items);
        setMore(r.more);
        setFailed(r.failed);
        setLoadNo((n) => n + 1);
      })
      .catch((e: Error) => setErr(friendlyError(e)));
  }, [store, limit, props.allMode, myEmail]);
  React.useEffect(load, [load]);

  React.useEffect(() => setOpenId(props.openId), [props.openId]);

  if (err)
    return (
      <MessageBar messageBarType={MessageBarType.error} isMultiline>
        투표를 읽지 못했습니다: {err} <Link onClick={load}>다시 시도</Link>
      </MessageBar>
    );
  if (!list) return <Spinner size={SpinnerSize.large} label="투표를 불러오는 중..." />;

  const inbox = list.filter((s) => isVoter(s.p, myEmail));
  const mine = list.filter((s) => isOwner(s.p, myEmail));
  const todo = (s: IPollState): boolean => isVoter(s.p, myEmail) && isOpen(s.p, today) && !myVote(s, myEmail);
  // 처음 보일 목록: 바로가기로 연 투표가 있는 곳 → 아직 안 한 투표 → 내가 만든 투표
  const linked = openId ? list.find((s) => s.p.id === openId) : undefined;
  const cur: Filter = props.allMode
    ? 'all'
    : filter ||
    (linked ? (isVoter(linked.p, myEmail) ? 'inbox' : isOwner(linked.p, myEmail) ? 'mine' : 'inbox') : auto ? auto.tab : inbox.some(todo) || !mine.length ? 'inbox' : 'mine');
  const shown = (cur === 'inbox' ? inbox : cur === 'mine' ? mine : list).slice().sort((a, b) => {
    if (cur === 'inbox' && todo(a) !== todo(b)) return todo(a) ? -1 : 1;
    return a.p.id < b.p.id ? 1 : -1;
  });
  const open = shown.find((s) => s.p.id === openId) || shown.find((s) => !!auto && s.p.id === auto.id) || shown[0];
  const update = (s: IPollState): void => {
    setList((l) => (l ? l.map((x) => (x.p.id === s.p.id ? s : x)) : l));
    setAuto({ id: s.p.id, tab: cur });
  };
  const remove = (id: string): void => {
    setList((l) => (l ? l.filter((x) => x.p.id !== id) : l));
    setOpenId(undefined);
    setAuto(undefined);
  };
  const waiting = inbox.filter(todo).length;
  const missing = openId && !linked;

  return (
    <div>
      {stayEl}
      <div className={styles.pollTop}>
        {props.allMode ? (
          <span className={styles.muted}>모든 선생님이 만든 투표 {list.length}개{more ? '(최근 것부터)' : ''} · 결과를 보고 마감하거나 지울 수 있습니다.</span>
        ) : (
          <SlideTabs className={styles.segment} selected={cur} role="group" label="볼 투표">
            {(
              [
                ['inbox', `받은 투표${waiting ? ` (${waiting})` : ''}`],
                ['mine', `내가 만든 투표${mine.length ? ` (${mine.length})` : ''}`]
              ] as [Filter, string][]
            ).map(([k, t]) => (
              <button key={k} type="button" aria-pressed={cur === k} className={cur === k ? styles.segOn : ''} onClick={() => stay(() => setFilter(k))}>
                {t}
              </button>
            ))}
          </SlideTabs>
        )}
        <span className={styles.spacer} />
        <button type="button" className={styles.pillBtn} onClick={() => stay(load)}>
          🔄 새로 고침
        </button>
      </div>
      {failed > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginBottom: 10 } }}>
          투표 {failed}개를 읽지 못해 목록에서 뺐습니다. <Link onClick={() => stay(load)}>다시 시도</Link>
        </MessageBar>
      )}
      {missing && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginBottom: 10 } }}>
          연 투표를 찾지 못했습니다. 지워졌거나 오래된 투표일 수 있습니다.
        </MessageBar>
      )}
      {!shown.length ? (
        <div className={styles.empty}>
          <div className={styles.emptyIcon}>📊</div>
          <p>{cur === 'inbox' ? '받은 투표가 없습니다.' : '만든 투표가 없습니다.'}</p>
          <p className={styles.muted}>새 투표는 &lsquo;여러 선생님께 보내기&rsquo;나 &lsquo;1:1 대화&rsquo;의 입력 칸 아래 📊 단추로 만듭니다.</p>
        </div>
      ) : (
        <div className={styles.lookupSplit}>
          <div className={styles.courseList}>
            {shown.map((s) => {
              const t = todo(s);
              const opened = isOpen(s.p, today);
              return (
                <button
                  key={s.p.id}
                  type="button"
                  className={`${styles.courseItem} ${open && s.p.id === open.p.id ? styles.courseOn : ''}`}
                  onClick={() => stay(() => setOpenId(s.p.id))}
                >
                  {t ? <span className={styles.circNew} aria-label="투표 전" /> : <span style={{ width: 8 }} />}
                  <span className={styles.courseMain}>
                    <b>{s.p.question}</b>
                    <span className={styles.muted}>
                      {s.p.by} · {when(s.p.at)} · {tally(s).voters}/{s.p.to.length}명
                      {s.p.due ? ` · ${dueLabel(s.p.due)}까지` : ''}
                    </span>
                  </span>
                  {!opened && <span className={styles.roleTag}>마감</span>}
                  {opened && isVoter(s.p, myEmail) && myVote(s, myEmail) && <span className={`${styles.roleTag} ${styles.roleHomeroom}`}>투표함</span>}
                </button>
              );
            })}
          </div>
          {open && <PollDetail key={`${open.p.id}:${loadNo}`} {...props} store={store} s={open} admin={admin} myEmail={myEmail} onUpdate={update} onRemove={remove} />}
        </div>
      )}
      {more && (
        <p className={styles.muted}>
          최근 투표 {limit}개만 보입니다. <Link onClick={() => stay(() => setLimit(limit + PAGE))}>더 오래된 투표 보기</Link>
        </p>
      )}
    </div>
  );
}

// ---------------------------------------------------------------- 투표 하나

function PollDetail(
  props: IProps & { store: PollStore; s: IPollState; admin: boolean; myEmail: string; onUpdate: (s: IPollState) => void; onRemove: (id: string) => void }
): React.ReactElement {
  const { store, admin, myEmail, graph, data } = props;
  const [s, setS] = React.useState<IPollState>(props.s);
  const [loading, setLoading] = React.useState(!props.s.full);
  const [pick, setPick] = React.useState<number[]>([]);
  const [busy, setBusy] = React.useState('');
  const [msg, setMsg] = React.useState<IBarMsg>();
  const [change, setChange] = React.useState(false);
  /** 그사이 지워진 투표 */
  const [gone, setGone] = React.useState(false);
  /** 다시 알리기를 보내는 중(창 닫기 경고, M-29) */
  const [sending, setSending] = React.useState(false);
  /** 두 번 눌러 두 번 저장하지 않게(M-12 류: 상태가 바뀌기 전 빠른 두 번 누름) */
  const voting = React.useRef(false);
  const setVoting = (v: boolean): void => {
    voting.current = v;
  };
  const [ask, askEl] = useConfirm();
  useLeaveWarning(sending || !!busy);
  const today = isoDate();
  const myName = shortName(data.me.displayName);

  const reload = React.useCallback(async (): Promise<void> => {
    setLoading(true);
    try {
      const fresh = await store.reload(props.s.p.id);
      if (!fresh) {
        setGone(true);
        setMsg({ ok: false, warn: true, text: POLL_GONE_MSG });
      } else {
        setS(fresh);
        props.onUpdate(fresh);
        const v = myVote(fresh, myEmail);
        setPick(v && v.choices ? v.choices : []);
      }
    } catch (e) {
      setMsg({ ok: false, text: `다시 읽지 못했습니다: ${friendlyError(e)}` });
    } finally {
      setLoading(false);
    }
  }, [store, props.s.p.id, myEmail]);
  React.useEffect(() => {
    reload().catch(() => undefined);
  }, [reload]);

  const p = s.p;
  const owner = isOwner(p, myEmail);
  const manage = owner || admin;
  const voter = isVoter(p, myEmail);
  const opened = isOpen(p, today);
  const mine = myVote(s, myEmail);
  const seeResults = canSeeResults(s, myEmail, admin, today);
  const t = tally(s);
  const canVote = !gone && voter && opened && (!mine || change);

  const vote = async (): Promise<void> => {
    if (!pick.length || voting.current) return;
    setVoting(true);
    setBusy('투표를 저장하는 중...');
    setMsg(undefined);
    try {
      await store.vote(p, { name: myName, email: myEmail }, pick);
      audit('chat', mine ? '투표 바꿈' : '투표함', 1, p.question.slice(0, 40));
      setChange(false);
      await reload();
      setMsg({ ok: true, text: mine ? '투표를 바꿨습니다.' : '투표했습니다. 고맙습니다.' });
    } catch (e) {
      // 그사이 마감됐거나 지워졌을 수 있으니 최신 상태로
      setChange(false);
      if (isPollGone(e)) {
        setGone(true);
        setMsg({ ok: false, warn: true, text: POLL_GONE_MSG });
      } else {
        setMsg({ ok: false, text: `저장하지 못했습니다: ${friendlyError(e)}` });
        await reload().catch(() => undefined);
      }
    } finally {
      setVoting(false);
      setBusy('');
    }
  };

  const setClosed = async (closed: boolean): Promise<void> => {
    // 마감일이 지나 닫힌 투표를 다시 열 때는 마감일도 지운다(마감 칸만 풀면 그대로 닫혀 있다)
    const pastDue = !closed && !!p.due && p.due < today;
    if (pastDue && !(await ask(`마감일(${dueLabel(p.due!)})이 지났습니다. 다시 열면 마감일을 지우고 다시 투표를 받습니다.`, '다시 열기'))) return;
    setBusy(closed ? '마감하는 중...' : '다시 여는 중...');
    try {
      // 최신 투표.json에 마감 칸만 바꿔 저장(그사이 다른 분이 한 '다시 알림' 기록을 덮지 않게)
      const np = await store.update(p, () => (pastDue ? { closed, due: undefined } : { closed }));
      const ns = { ...s, p: np };
      setS(ns);
      props.onUpdate(ns);
      setMsg({ ok: true, text: closed ? '마감했습니다. 더는 투표를 받지 않습니다.' : pastDue ? '마감일을 지우고 다시 열었습니다.' : '다시 열었습니다.' });
    } catch (e) {
      if (isPollGone(e)) setGone(true);
      setMsg({ ok: false, text: friendlyError(e) });
    } finally {
      setBusy('');
    }
  };

  const remind = async (): Promise<void> => {
    const shownTargets = pollRemindTargets(s, myEmail);
    if (!shownTargets.length) return;
    if (!(await ask(`아직 투표하지 않은 ${shownTargets.length}명께 1:1 채팅으로 다시 알립니다.`, '보내기'))) return;
    // 보내기 직전 응답을 다시 읽어, 화면을 연 뒤 투표한 분·그사이 마감되거나 지워진 투표에는 보내지 않는다(회람과 같게)
    setBusy('응답을 다시 읽는 중...');
    setMsg(undefined);
    let cur: IPollState | undefined;
    try {
      cur = await store.reload(s.p.id);
    } catch (e) {
      setBusy('');
      setMsg({ ok: false, text: `응답을 다시 읽지 못해 알리지 않았습니다: ${friendlyError(e)}` });
      return;
    }
    if (!cur) {
      setBusy('');
      setGone(true);
      setMsg({ ok: false, warn: true, text: POLL_GONE_MSG });
      return;
    }
    setS(cur);
    props.onUpdate(cur);
    const p = cur.p;
    const targets = pollRemindTargets(cur, myEmail);
    const closed = !isOpen(p, isoDate());
    if (closed || !targets.length) {
      setBusy('');
      setMsg({ ok: false, warn: true, text: closed ? '그사이 마감된 투표라 다시 알리지 않았습니다.' : '그사이 모두 투표해 다시 알릴 분이 없습니다.' });
      return;
    }
    const link = featureLink(props.appLink, `chat:poll:${p.id}`);
    const card = pollCard(p, link, true);
    const html = pollHtml(p, link, true);
    setSending(true);
    // 요청이 많다는 답이 잇달아 오면 남은 분께는 보내지 않고 멈춘다(M-30)
    const r = await sendInTurn(targets, async (x, i) => {
      setBusy(`다시 알리는 중 (${i + 1}/${targets.length}) ${x.name}`);
      await postCardMessage(graph, await graph.oneOnOneChat(data.me.id, x.id), card, html);
    }).finally(() => setSending(false));
    const fail = r.failed.map((f) => `${f.item.name}(${chatFailText(f.error)})`);
    const sent = r.ok.length;
    const at = new Date().toISOString();
    const np = await store.update(p, (cur) => ({ reminded: (cur.reminded || []).concat(at) })).catch(() => ({ ...p, reminded: (p.reminded || []).concat(at) }));
    setS((x) => ({ ...x, p: np }));
    audit('chat', '투표 다시 알림', sent, p.question.slice(0, 40));
    setBusy('');
    // 응답 파일을 읽지 못한 분(이미 투표했을 수 있음)은 보내지 않았다고 알린다
    const unread = tally(cur).waiting.filter((w) => !!w.id && w.email.toLowerCase() !== myEmail).length - targets.length;
    const unreadNote = unread ? ` 응답을 읽지 못한 ${unread}명께는 보내지 않았습니다(이미 투표했을 수 있음).` : '';
    const skipped = r.skipped.length ? ` ${BUSY_STOP_MSG} (보내지 않은 분: ${r.skipped.map((x) => x.name).join(', ')})` : '';
    setMsg(
      fail.length || skipped || unreadNote
        ? { ok: false, warn: true, text: `${sent}명께 알렸습니다.${fail.length ? ` 못 보낸 분: ${fail.join(', ')}` : ''}${skipped}${unreadNote}` }
        : { ok: true, text: `${sent}명께 다시 알렸습니다.` }
    );
  };

  const del = async (): Promise<void> => {
    if (!(await ask(`'${p.question}' 투표와 응답을 모두 지웁니다. 되돌릴 수 없습니다.\n• 이미 보낸 채팅은 남습니다.`, '지우기'))) return;
    setBusy('지우는 중...');
    try {
      await store.remove(p.id);
      audit('chat', '투표 지움', 1, p.question.slice(0, 40));
      props.onRemove(p.id);
    } catch (e) {
      setMsg({ ok: false, text: friendlyError(e) });
      setBusy('');
    }
  };

  const download = (): void => {
    saveBlob(new Blob([pollCsv(s)], { type: 'text/csv;charset=utf-8' }), `${safeFileName(`투표 결과_${p.question}`).slice(0, 60)}.csv`);
  };

  const max = Math.max(1, ...t.counts);
  return (
    <div className={`${styles.courseDetail} ${styles.section}`} style={{ marginTop: 0 }}>
      <h3 className={styles.h3} style={{ marginTop: 0 }}>
        📊 {p.question}
      </h3>
      <div className={styles.muted}>
        {[
          `${p.by} 선생님`,
          `${when(p.at)} 만듦`,
          p.multi ? '여러 개 고르기' : '하나 고르기',
          p.anonymous ? '익명' : '',
          p.due ? `${dueLabel(p.due)}까지` : '',
          !opened ? '마감' : ''
        ]
          .filter(Boolean)
          .join(' · ')}
      </div>
      {loading && <Spinner size={SpinnerSize.small} label="응답을 읽는 중..." labelPosition="right" styles={{ root: { justifyContent: 'flex-start', marginTop: 8 } }} />}
      {msg && (
        <MessageBar messageBarType={barType(msg)} isMultiline styles={{ root: { marginTop: 10 } }} onDismiss={() => setMsg(undefined)}>
          {msg.text}
        </MessageBar>
      )}

      {/* 익명이라도 관리자는 저장 파일에서 볼 수 있음을 투표하는 분께도 알린다(R2U-9) */}
      {p.anonymous && voter && <p className={styles.muted}>{ANON_NOTE}</p>}

      {/* ---------------- 투표 ---------------- */}
      {canVote && !loading && (
        <div className={styles.pollVote}>
          {p.multi ? (
            p.options.map((o, i) => (
              <Checkbox
                key={i}
                label={o}
                checked={pick.indexOf(i) >= 0}
                onChange={(_, v) => setPick((x) => (v ? x.concat(i) : x.filter((k) => k !== i)))}
                disabled={!!busy}
                styles={{ root: { margin: '6px 0' } }}
              />
            ))
          ) : (
            <ChoiceGroup
              selectedKey={pick.length ? String(pick[0]) : undefined}
              options={p.options.map((o, i) => ({ key: String(i), text: o }))}
              onChange={(_, o) => o && setPick([Number(o.key)])}
              disabled={!!busy}
            />
          )}
          <div className={styles.actBtns} style={{ marginTop: 10 }}>
            <PrimaryButton text={mine ? '투표 바꾸기' : '🗳️ 투표하기'} disabled={!pick.length || !!busy} onClick={() => vote()} />
            {mine && <DefaultButton text="취소" disabled={!!busy} onClick={() => setChange(false)} />}
          </div>
        </div>
      )}
      {voter && mine && !change && (
        <p className={styles.okText} style={{ fontSize: 14 }}>
          ✅ 투표했습니다: {(mine.choices || []).map((c) => p.options[c]).filter(Boolean).join(', ') || '…'}
          {opened && (
            <>
              {' '}
              <Link onClick={() => setChange(true)}>바꾸기</Link>
            </>
          )}
        </p>
      )}
      {voter && !mine && !opened && <p className={styles.muted}>마감된 투표라 더는 투표할 수 없습니다.</p>}
      {s.full && s.votes.some((v) => v.unread) && (
        <p className={styles.muted}>
          ⚠ 응답 {s.votes.filter((v) => v.unread).length}개를 읽지 못해 결과에서 뺐습니다. <Link onClick={() => reload()}>다시 시도</Link>
        </p>
      )}
      {!voter && !manage && <p className={styles.muted}>이 투표를 받은 분만 투표할 수 있습니다.</p>}

      {/* ---------------- 결과 ---------------- */}
      {seeResults ? (
        <div className={styles.pollResults}>
          <div className={styles.txLabel}>
            결과 · 투표한 분 {t.voters}/{p.to.length}명{p.anonymous ? ' · 익명' : ''}
          </div>
          {p.options.map((o, i) => {
            const pct = t.voters ? Math.round((t.counts[i] / t.voters) * 100) : 0;
            return (
              <div key={i} className={styles.pollBarRow}>
                <div className={styles.pollBarHead}>
                  <span>
                    {mine && (mine.choices || []).indexOf(i) >= 0 ? '✔ ' : ''}
                    {o}
                  </span>
                  <b>
                    {t.counts[i]}표 <span className={styles.muted}>({pct}%)</span>
                  </b>
                </div>
                <div className={styles.pollBar}>
                  <div style={{ width: `${(t.counts[i] / max) * 100}%` }} />
                </div>
                {!p.anonymous && t.names[i].length > 0 && <div className={styles.muted}>{t.names[i].join(', ')}</div>}
              </div>
            );
          })}
          {manage && t.waiting.length > 0 && (
            <p className={styles.muted}>
              아직 안 한 분 ({t.waiting.length}명): {t.waiting.map((w) => w.name).join(', ')}
            </p>
          )}
        </div>
      ) : (
        <p className={styles.muted}>{p.showResults ? '투표하면 결과가 보입니다.' : '결과는 만든 분과 관리자만 봅니다(기명 투표면 누가 골랐는지도 보입니다).'}</p>
      )}

      {/* ---------------- 관리 ---------------- */}
      {manage && !gone && (
        <div className={styles.actBtns} style={{ marginTop: 12 }}>
          <DefaultButton text="🔄 새로 고침" disabled={!!busy || loading} onClick={() => reload()} />
          {opened && pollRemindTargets(s, myEmail).length > 0 && (
            <DefaultButton text={`⏰ 안 한 분께 다시 알리기`} disabled={!!busy || loading} onClick={() => remind()} />
          )}
          <DefaultButton text={!opened ? '🔓 다시 열기' : '🔒 마감하기'} disabled={!!busy} onClick={() => setClosed(opened)} />
          <DefaultButton text="📥 결과 내려받기" disabled={!!busy || loading} onClick={download} />
          <DefaultButton text="🗑️ 지우기" disabled={!!busy} onClick={() => del()} />
        </div>
      )}
      {manage && p.reminded && p.reminded.length > 0 && <p className={styles.muted}>다시 알린 때: {p.reminded.map(when).join(', ')}</p>}
      {busy && <Spinner size={SpinnerSize.small} label={busy} labelPosition="right" styles={{ root: { justifyContent: 'flex-start', marginTop: 8 } }} />}
      {askEl}
    </div>
  );
}
