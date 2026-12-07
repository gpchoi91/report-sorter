import * as React from 'react';
import { DefaultButton, Link, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import { ChatEditor, IChatEditorHandle } from './ChatEditor';
import styles from './ReportSorter.module.scss';
import { IAppConfig, IAppData } from '../services/config';
import { ChatImportance, Graph, isStatus, postCardMessage } from '../services/graph';
import { ITeacher } from '../services/teachers';
import { DirectChat, IChatCard, IChatMsg, IRecent, mergeMsgs, msgTime, plain } from '../services/directChat';
import { pollIdFromUrl } from '../services/poll';
import { IChatImage, prepareImage } from '../services/chatImage';
import { INotifyResult, MeetingSheet } from './MeetingSheet';
import { PollSheet } from './PollSheet';
import { safeChatHtml } from './safeHtml';
import { audit } from '../services/audit';

interface IProps {
  graph: Graph;
  data: IAppData;
  config: IAppConfig;
  appLink?: string;
  teachers: ITeacher[];
  /** 채팅 속 투표 카드의 '투표하기'를 앱 안에서 열기 */
  onOpenPoll?: (id: string) => void;
}

const POLL_MS = 15000;

function fmtSize(n: number): string {
  return n < 1024 * 1024 ? `${Math.max(1, Math.round(n / 1024))}KB` : `${(n / 1024 / 1024).toFixed(1)}MB`;
}

/** 권한 문제면 관리자가 할 일을 알려 준다 */
function errText(e: unknown): string {
  const m = (e as Error).message || String(e);
  if (isStatus(e, 403) || /consent|AADSTS65001|interaction_required|Forbidden|InsufficientPrivileges/i.test(m))
    return `대화 내용을 읽을 권한이 없습니다. 관리자가 웹 버전 Entra 앱에 Microsoft Graph 위임 권한 Chat.Read를 추가하고 '관리자 동의'를 눌러 주세요. 그 뒤 앱을 완전히 닫았다 다시 여세요. (${m})`;
  return m;
}

const dayKey = (iso: string): string => new Date(iso).toDateString();
function dayText(iso: string): string {
  const d = new Date(iso);
  return `${d.getFullYear()}년 ${d.getMonth() + 1}월 ${d.getDate()}일 (${['일', '월', '화', '수', '목', '금', '토'][d.getDay()]})`;
}

export function DirectChatView(props: IProps): React.ReactElement {
  const { graph, data } = props;
  const myId = data.me.id;
  const dc = React.useMemo(() => new DirectChat(graph, myId), [graph, myId]);
  const people = React.useMemo(() => props.teachers.filter((t) => t.id !== myId), [props.teachers, myId]);
  const byId = React.useMemo(() => {
    const m: { [id: string]: ITeacher } = {};
    people.forEach((t) => (m[t.id] = t));
    return m;
  }, [people]);

  const [recents, setRecents] = React.useState<IRecent[]>();
  const [q, setQ] = React.useState('');
  const [sel, setSel] = React.useState<ITeacher>();
  const [chatId, setChatId] = React.useState<string>();
  const [msgs, setMsgs] = React.useState<IChatMsg[]>([]);
  const [next, setNext] = React.useState<string>();
  const [loading, setLoading] = React.useState(false);
  const [err, setErr] = React.useState<string>();
  const [hasText, setHasText] = React.useState(false);
  const [pasted, setPasted] = React.useState<IChatImage[]>([]);
  const [importance, setImportance] = React.useState<ChatImportance>('normal');
  const editor = React.useRef<IChatEditorHandle>(null);
  const [files, setFiles] = React.useState<File[]>([]);
  const [step, setStep] = React.useState<string>();
  const [sendErr, setSendErr] = React.useState<string>();
  const addImages = (list: File[]): void => {
    Promise.all(list.map((f, i) => prepareImage(f, pasted.length + i + 1)))
      .then((x) => setPasted((cur) => cur.concat(x)))
      .catch((e) => setSendErr(`그림을 붙이지 못했습니다: ${(e as Error).message}`));
  };
  const [dragOver, setDragOver] = React.useState(false);
  const boxRef = React.useRef<HTMLDivElement>(null);
  const paneRef = React.useRef<HTMLDivElement>(null);
  const composeRef = React.useRef<HTMLDivElement>(null);
  const [msgH, setMsgH] = React.useState<number>();
  const fileRef = React.useRef<HTMLInputElement>(null);
  const images = React.useRef<{ [url: string]: Promise<string> }>({});
  const stick = React.useRef(true);
  const [sheet, setSheet] = React.useState<'meet' | 'poll'>();
  /** 투표 창을 열 때 입력 칸에 있던 메시지 */
  const [pollMsg, setPollMsg] = React.useState('');

  // 최근 대화(안 읽은 것 표시)
  const loadRecents = React.useCallback(() => {
    dc.recents()
      .then(setRecents)
      .catch((e) => {
        setRecents([]);
        setErr((x) => x || errText(e));
      });
  }, [dc]);
  React.useEffect(loadRecents, [loadRecents]);

  // 선생님을 고르면 그 1:1 채팅을 연다
  React.useEffect(() => {
    if (!sel) return undefined;
    let alive = true;
    setMsgs([]);
    setNext(undefined);
    setChatId(undefined);
    setErr(undefined);
    setLoading(true);
    stick.current = true;
    const known = recents && recents.find((r) => r.userId === sel.id);
    dc.chatWith(sel.id, known && known.chatId)
      .then(async (id) => {
        const r = await dc.messages(id);
        if (!alive) return;
        setChatId(id);
        setMsgs(mergeMsgs([], r.items));
        setNext(r.next);
      })
      .catch((e) => alive && setErr(errText(e)))
      .finally(() => alive && setLoading(false));
    return () => {
      alive = false;
    };
  }, [sel, dc]);

  // 새 메시지 확인(화면이 보일 때만)
  React.useEffect(() => {
    if (!chatId) return undefined;
    const t = setInterval(() => {
      if (document.visibilityState !== 'visible') return;
      dc.messages(chatId)
        .then((r) => setMsgs((m) => mergeMsgs(m, r.items)))
        .catch(() => undefined);
    }, POLL_MS);
    const r = setInterval(() => document.visibilityState === 'visible' && loadRecents(), POLL_MS * 4);
    return () => {
      clearInterval(t);
      clearInterval(r);
    };
  }, [chatId, dc, loadRecents]);

  // 대화 칸 높이를 화면에 맞춘다(제목 줄 + 대화 + 입력 칸이 한 화면에 들어오게)
  const fit = React.useCallback(() => {
    const pane = paneRef.current;
    const box = boxRef.current;
    if (!pane || !box) return;
    const others = Array.prototype.slice
      .call(pane.children)
      .filter((c: HTMLElement) => c !== box)
      .reduce((sum: number, c: HTMLElement) => sum + c.offsetHeight, 0) as number;
    const cs = window.getComputedStyle(pane);
    const pad = parseFloat(cs.paddingTop) + parseFloat(cs.paddingBottom);
    const h = Math.max(220, Math.floor(window.innerHeight - others - pad - 24));
    setMsgH((old) => (old === h ? old : h));
  }, []);
  React.useLayoutEffect(fit, [fit, sel, err, files.length, step, sendErr]);
  React.useEffect(() => {
    window.addEventListener('resize', fit);
    const RO = (window as unknown as { ResizeObserver?: typeof ResizeObserver }).ResizeObserver;
    const ro = RO && composeRef.current ? new RO(() => fit()) : undefined;
    if (ro && composeRef.current) ro.observe(composeRef.current);
    return () => {
      window.removeEventListener('resize', fit);
      if (ro) ro.disconnect();
    };
  }, [fit, sel]);
  // 선생님을 고르면(대화를 다 불러온 뒤) 대화 칸 전체가 화면에 보이게 내린다
  const wantScroll = React.useRef(false);
  React.useEffect(() => {
    wantScroll.current = !!sel;
  }, [sel]);
  React.useEffect(() => {
    const pane = paneRef.current;
    if (!wantScroll.current || loading || !pane || !msgH) return undefined;
    const t = window.setTimeout(() => {
      wantScroll.current = false;
      const r = pane.getBoundingClientRect();
      if (r.top < 0 || r.bottom > window.innerHeight + 2) pane.scrollIntoView({ block: 'start', behavior: 'smooth' });
    }, 60);
    return () => window.clearTimeout(t);
  }, [sel, loading, msgH]);

  // 아래쪽을 보고 있었으면 새 메시지가 오면 맨 아래로
  React.useLayoutEffect(() => {
    const el = boxRef.current;
    if (el && stick.current) el.scrollTop = el.scrollHeight;
  }, [msgs]);

  // 본문 속 그림은 로그인해서 받아 넣는다
  React.useEffect(() => {
    const el = boxRef.current;
    if (!el) return;
    (Array.prototype.slice.call(el.querySelectorAll('img[data-hosted]:not([src])')) as HTMLImageElement[]).forEach((img) => {
      const url = img.getAttribute('data-hosted') || '';
      if (!images.current[url]) images.current[url] = dc.image(url);
      images.current[url].then((src) => (img.src = src)).catch(() => (img.alt = '그림을 불러오지 못했습니다'));
    });
  }, [msgs, dc]);

  const older = async (): Promise<void> => {
    if (!next) return;
    const el = boxRef.current;
    const before = el ? el.scrollHeight - el.scrollTop : 0;
    stick.current = false;
    try {
      const r = await dc.messages('', next);
      setMsgs((m) => mergeMsgs(m, r.items));
      setNext(r.next);
      requestAnimationFrame(() => {
        if (el) el.scrollTop = el.scrollHeight - before;
      });
    } catch (e) {
      setErr(errText(e));
    }
  };

  const send = async (): Promise<void> => {
    const html = editor.current ? editor.current.getHtml() : '';
    if (!sel || !chatId || (!html && !files.length && !pasted.length) || step) return;
    setSendErr(undefined);
    try {
      const att = await dc.attach(files, sel.email, setStep);
      setStep('보내는 중...');
      const sentAs = await dc.send(chatId, html, att, importance, pasted);
      audit('chat', '1:1 대화 보냄', 1, sel.name);
      if (editor.current) editor.current.clear();
      setFiles([]);
      setPasted([]);
      setImportance('normal');
      if (importance === 'urgent' && sentAs !== 'urgent') setSendErr('긴급으로는 보낼 수 없어 중요 메시지로 보냈습니다.');
      stick.current = true;
      const r = await dc.messages(chatId);
      setMsgs((m) => mergeMsgs(m, r.items));
    } catch (e) {
      setSendErr(`보내지 못했습니다: ${(e as Error).message}`);
    } finally {
      setStep(undefined);
    }
  };

  /** 모임 안내·투표 카드를 보낸 뒤 대화 다시 읽기 */
  const refresh = async (): Promise<void> => {
    if (!chatId) return;
    stick.current = true;
    const r = await dc.messages(chatId);
    setMsgs((m) => mergeMsgs(m, r.items));
  };
  const notifyOne = async (make: (name: string) => string): Promise<INotifyResult> => {
    if (!sel || !chatId) return { ok: 0, fail: [] };
    await dc.send(chatId, make(sel.name));
    audit('chat', '1:1 대화 보냄', 1, sel.name);
    await refresh().catch(() => undefined);
    return { ok: 1, fail: [] };
  };
  const deliverOne = async (card: Record<string, unknown>, cardHtml: string, onStep: (s: string) => void, withMessage: boolean): Promise<INotifyResult> => {
    if (!sel || !chatId) return { ok: 0, fail: [] };
    if (withMessage) {
      // 입력 칸의 메시지·파일을 먼저 보내고 칸을 비운다
      const html = editor.current ? editor.current.getHtml() : '';
      const att = await dc.attach(files, sel.email, onStep);
      if (html || att.length || pasted.length) {
        onStep('메시지 보내는 중...');
        await dc.send(chatId, html, att, importance, pasted);
        audit('chat', '1:1 대화 보냄', 1, sel.name);
      }
      if (editor.current) editor.current.clear();
      setFiles([]);
      setPasted([]);
      setImportance('normal');
    }
    onStep('투표 보내는 중...');
    await postCardMessage(graph, chatId, card, cardHtml);
    await refresh().catch(() => undefined);
    return { ok: 1, fail: [] };
  };

  const cardEl = (c: IChatCard, key: string): React.ReactElement => (
    <div key={key} className={styles.pollCard}>
      {c.lines.map((l, i) => (i === 0 && (l.indexOf('📊') === 0 || l.indexOf('⏰') === 0) ? <div key={i} className={styles.pollCardKind}>{l}</div> : i === 1 ? <b key={i}>{l}</b> : <div key={i}>{l}</div>))}
      {c.links.map((a) => {
        const pid = pollIdFromUrl(a.url);
        return pid && props.onOpenPoll ? (
          <button key={a.url} type="button" className={styles.pollCardBtn} onClick={() => props.onOpenPoll && props.onOpenPoll(pid)}>
            {a.title}
          </button>
        ) : (
          <a key={a.url} className={styles.pollCardBtn} href={a.url} target="_blank" rel="noreferrer">
            {a.title}
          </a>
        );
      })}
    </div>
  );

  const addFiles = (list: FileList | File[] | null): void => {
    if (!list) return;
    const arr = Array.prototype.slice.call(list) as File[];
    setFiles((f) => f.concat(arr.filter((x) => !f.some((y) => y.name === x.name && y.size === x.size))));
  };

  const pick = (t: ITeacher): void => {
    if (sel && sel.id === t.id) return;
    if (editor.current) editor.current.clear();
    setImportance('normal');
    setFiles([]);
    setPasted([]);
    setSendErr(undefined);
    setSel(t);
    // 고른 선생님의 안 읽음 표시는 바로 지운다(Teams의 읽음 상태는 바뀌지 않음)
    setRecents((r) => r && r.map((x) => (x.userId === t.id ? { ...x, unread: false } : x)));
  };

  const term = q.trim().toLowerCase();
  const found = term
    ? people.filter((t) => `${t.name} ${t.displayName} ${t.dept} ${t.title} ${t.email}`.toLowerCase().indexOf(term) >= 0)
    : people;
  const recentList = (recents || []).filter((r) => byId[r.userId]).slice(0, 15);

  const row = (t: ITeacher, r?: IRecent): React.ReactElement => (
    <button
      key={`${r ? 'r' : 'a'}${t.id}`}
      type="button"
      className={`${styles.dmItem} ${sel && sel.id === t.id ? styles.dmOn : ''}`}
      onClick={() => pick(t)}
      title={t.email}
    >
      <span className={styles.avatar}>{t.name.slice(0, 1)}</span>
      <span className={styles.dmWho}>
        <span>
          <b>{t.name}</b> <span className={styles.muted}>{t.dept}</span>
        </span>
        {r && r.preview && (
          <span className={styles.dmPreview}>
            {r.fromMe ? '나: ' : ''}
            {r.preview}
          </span>
        )}
      </span>
      {r && r.at && <span className={styles.dmWhen}>{msgTime(r.at)}</span>}
      {r && r.unread && <span className={styles.circNew} title="안 읽은 메시지" />}
    </button>
  );

  let lastDay = '';
  return (
    <div className={`${styles.chatSplit} ${sel ? styles.dmPicked : ''}`}>
      <div className={`${styles.pickPanel} ${styles.dmListPanel}`}>
        <TextField placeholder="이름·부서로 찾기" value={q} onChange={(_, v) => setQ(v || '')} iconProps={{ iconName: 'Search' }} />
        <div className={styles.dmList}>
          {!term && (
            <>
              <div className={styles.dmGroup}>최근 대화</div>
              {!recents && <Spinner size={SpinnerSize.small} />}
              {recents && !recentList.length && <p className={styles.muted}>최근 1:1 대화가 없습니다.</p>}
              {recentList.map((r) => row(byId[r.userId], r))}
              <div className={styles.dmGroup}>모든 선생님 ({people.length}명)</div>
            </>
          )}
          {found.map((t) => row(t, term ? (recents || []).find((r) => r.userId === t.id) : undefined))}
          {term && !found.length && <p className={styles.muted}>찾는 선생님이 없습니다.</p>}
        </div>
      </div>

      <div className={`${styles.composePanel} ${styles.dmPane}`} ref={paneRef}>
        {!sel && (
          <div className={styles.empty}>
            <div className={styles.emptyIcon}>💬</div>
            <p>왼쪽에서 선생님을 고르면 그 선생님과 주고받은 1:1 대화가 보이고, 여기서 바로 답할 수 있습니다.</p>
          </div>
        )}
        {sel && (
          <>
            <div className={styles.dmHead}>
              <button type="button" className={`${styles.pillBtn} ${styles.dmBack}`} onClick={() => setSel(undefined)}>
                ← 목록
              </button>
              <span className={styles.avatar}>{sel.name.slice(0, 1)}</span>
              <b>{sel.name} 선생님</b>
              <span className={styles.muted}>
                {sel.dept} {sel.title}
              </span>
              <span className={styles.spacer} />
              <Link href={`https://teams.microsoft.com/l/chat/0/0?users=${encodeURIComponent(sel.email)}`} target="_blank">
                Teams에서 열기
              </Link>
            </div>
            {err && (
              <MessageBar messageBarType={MessageBarType.error} isMultiline onDismiss={() => setErr(undefined)}>
                {err}
              </MessageBar>
            )}
            <div
              className={styles.dmMsgs}
              ref={boxRef}
              style={msgH ? { height: msgH, flex: 'none' } : undefined}
              onScroll={(e) => {
                const el = e.currentTarget;
                stick.current = el.scrollHeight - el.scrollTop - el.clientHeight < 60;
              }}
            >
              {loading && <Spinner size={SpinnerSize.medium} label="대화를 불러오는 중..." />}
              {next && !loading && (
                <div style={{ textAlign: 'center' }}>
                  <DefaultButton text="이전 대화 더 보기" onClick={() => older()} />
                </div>
              )}
              {!loading && !err && !msgs.length && <p className={styles.muted} style={{ textAlign: 'center' }}>아직 주고받은 대화가 없습니다. 첫 메시지를 보내 보세요.</p>}
              {msgs.map((m) => {
                const day = dayKey(m.at);
                const sep = day !== lastDay ? <div className={styles.dmDay}>{dayText(m.at)}</div> : null;
                lastDay = day;
                if (m.system)
                  return (
                    <React.Fragment key={m.id}>
                      {sep}
                      <div className={styles.dmSystem}>{plain(m.html) || '대화 알림'}</div>
                    </React.Fragment>
                  );
                const mine = m.fromId === myId;
                return (
                  <React.Fragment key={m.id}>
                    {sep}
                    <div className={`${styles.dmRow} ${mine ? styles.dmMine : ''}`}>
                      <div className={styles.dmBubble}>
                        {!m.deleted && m.importance && <div className={styles.ceImpTag}>{m.importance === 'urgent' ? '🔔 긴급!' : '❗ 중요!'}</div>}
                        {m.deleted ? (
                          <i className={styles.muted}>삭제된 메시지입니다.</i>
                        ) : (
                          <div className={styles.dmBody} dangerouslySetInnerHTML={{ __html: safeChatHtml(m.html) }} />
                        )}
                        {!m.deleted && m.cards && m.cards.map((c, i) => cardEl(c, `${m.id}c${i}`))}
                        {!m.deleted &&
                          m.files.map((f) => (
                            <a key={f.url} className={styles.dmFile} href={f.url} target="_blank" rel="noreferrer">
                              📄 {f.name}
                            </a>
                          ))}
                      </div>
                      <div className={styles.dmTime}>{msgTime(m.at)}</div>
                    </div>
                  </React.Fragment>
                );
              })}
            </div>

            <div
              className={`${styles.dmCompose} ${dragOver ? styles.active : ''}`}
              ref={composeRef}
              onDragOver={(e) => {
                e.preventDefault();
                setDragOver(true);
              }}
              onDragLeave={() => setDragOver(false)}
              onDrop={(e) => {
                e.preventDefault();
                setDragOver(false);
                addFiles(e.dataTransfer.files);
              }}
            >
              {files.length > 0 && (
                <div className={styles.fileChips} style={{ marginTop: 0, marginBottom: 6 }}>
                  {files.map((f) => (
                    <span key={`${f.name}|${f.size}`} className={styles.selChip}>
                      📄 {f.name} <span className={styles.muted}>{fmtSize(f.size)}</span>
                      <button type="button" onClick={() => setFiles(files.filter((x) => x !== f))} aria-label={`${f.name} 빼기`}>
                        ✕
                      </button>
                    </span>
                  ))}
                </div>
              )}
              <ChatEditor
                ref={editor}
                placeholder={`${sel.name} 선생님께 메시지 (Enter 보내기, Shift+Enter 줄바꿈)`}
                disabled={!!step || !chatId}
                enterToSend
                onSend={() => send().catch(() => undefined)}
                onChange={(x) => setHasText(!!x.html)}
                importance={importance}
                onImportance={setImportance}
                images={pasted}
                onImages={addImages}
                onRemoveImage={(k) => setPasted((x) => x.filter((im) => im.key !== k))}
                tools={
                  <>
                    <button type="button" className={styles.ceBtn} title="파일 붙이기" aria-label="파일 붙이기" disabled={!!step} onClick={() => fileRef.current?.click()}>
                      📎
                    </button>
                    <button type="button" className={styles.ceBtn} title="모임 예약" aria-label="모임 예약" disabled={!!step || !chatId} onClick={() => setSheet('meet')}>
                      📅
                    </button>
                    <button type="button" className={styles.ceBtn} title="투표 만들기" aria-label="투표 만들기" disabled={!!step || !chatId}
                      onClick={() => {
                        setPollMsg(editor.current ? editor.current.getHtml() : '');
                        setSheet('poll');
                      }}
                    >
                      📊
                    </button>
                  </>
                }
                right={<PrimaryButton text="보내기" iconProps={{ iconName: 'Send' }} disabled={!!step || !chatId || (!hasText && !files.length && !pasted.length)} onClick={() => send()} />}
              />
              <input
                ref={fileRef}
                type="file"
                multiple
                hidden
                onChange={(e) => {
                  const list = e.target.files ? (Array.prototype.slice.call(e.target.files) as File[]) : [];
                  e.target.value = '';
                  addFiles(list);
                }}
              />
              {step && <div className={styles.muted}>{step}</div>}
              {sendErr && (
                <MessageBar messageBarType={MessageBarType.error} isMultiline onDismiss={() => setSendErr(undefined)}>
                  {sendErr}
                </MessageBar>
              )}
              <div className={styles.muted} style={{ marginTop: 4 }}>
                파일은 선생님 OneDrive의 &lsquo;Microsoft Teams 채팅 파일&rsquo; 폴더에 올라가고 {sel.name} 선생님께만 공유됩니다. 끌어다 놓아도 됩니다.
              </div>
            </div>
          </>
        )}
      </div>
      {sel && sheet === 'meet' && (
        <MeetingSheet graph={graph} data={data} config={props.config} attendees={[sel]} notify={(make) => notifyOne(make)} onClose={() => setSheet(undefined)} />
      )}
      {sel && sheet === 'poll' && (
        <PollSheet
          graph={graph}
          data={data}
          appLink={props.appLink}
          targets={[sel]}
          message={pollMsg}
          fileCount={files.length + pasted.length}
          deliver={deliverOne}
          onClose={() => setSheet(undefined)}
          onShow={props.onOpenPoll}
        />
      )}
    </div>
  );
}
