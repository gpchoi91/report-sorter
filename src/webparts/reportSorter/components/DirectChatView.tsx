import * as React from 'react';
import { DefaultButton, Link, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IAppData } from '../services/config';
import { Graph, isStatus } from '../services/graph';
import { ITeacher, messageHtml } from '../services/teachers';
import { DirectChat, IChatMsg, IRecent, mergeMsgs, msgTime, plain } from '../services/directChat';
import { safeChatHtml } from './safeHtml';
import { audit } from '../services/audit';

interface IProps {
  graph: Graph;
  data: IAppData;
  teachers: ITeacher[];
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
  const [text, setText] = React.useState('');
  const [files, setFiles] = React.useState<File[]>([]);
  const [step, setStep] = React.useState<string>();
  const [sendErr, setSendErr] = React.useState<string>();
  const [dragOver, setDragOver] = React.useState(false);
  const boxRef = React.useRef<HTMLDivElement>(null);
  const fileRef = React.useRef<HTMLInputElement>(null);
  const images = React.useRef<{ [url: string]: Promise<string> }>({});
  const stick = React.useRef(true);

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
    if (!sel || !chatId || (!text.trim() && !files.length) || step) return;
    setSendErr(undefined);
    try {
      const att = await dc.attach(files, sel.email, setStep);
      setStep('보내는 중...');
      await dc.send(chatId, text.trim() ? messageHtml(text.trim()) : '', att);
      audit('chat', '1:1 대화 보냄', 1, sel.name);
      setText('');
      setFiles([]);
      stick.current = true;
      const r = await dc.messages(chatId);
      setMsgs((m) => mergeMsgs(m, r.items));
    } catch (e) {
      setSendErr(`보내지 못했습니다: ${(e as Error).message}`);
    } finally {
      setStep(undefined);
    }
  };

  const addFiles = (list: FileList | File[] | null): void => {
    if (!list) return;
    const arr = Array.prototype.slice.call(list) as File[];
    setFiles((f) => f.concat(arr.filter((x) => !f.some((y) => y.name === x.name && y.size === x.size))));
  };

  const pick = (t: ITeacher): void => {
    if (sel && sel.id === t.id) return;
    setText('');
    setFiles([]);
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

      <div className={`${styles.composePanel} ${styles.dmPane}`}>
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
                        {m.deleted ? (
                          <i className={styles.muted}>삭제된 메시지입니다.</i>
                        ) : (
                          <div className={styles.dmBody} dangerouslySetInnerHTML={{ __html: safeChatHtml(m.html) }} />
                        )}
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
              <div className={styles.dmInputRow}>
                <DefaultButton text="📎" title="파일 붙이기" ariaLabel="파일 붙이기" disabled={!!step} onClick={() => fileRef.current?.click()} styles={{ root: { minWidth: 40, padding: 0 } }} />
                <TextField
                  multiline
                  autoAdjustHeight
                  rows={1}
                  resizable={false}
                  placeholder={`${sel.name} 선생님께 메시지 (Enter 보내기, Shift+Enter 줄바꿈)`}
                  value={text}
                  disabled={!!step || !chatId}
                  onChange={(_, v) => setText(v || '')}
                  onKeyDown={(e) => {
                    // 한글 입력 중(조합 중)의 Enter는 보내지 않는다
                    if (e.key === 'Enter' && !e.shiftKey && !(e.nativeEvent as KeyboardEvent).isComposing) {
                      e.preventDefault();
                      send().catch(() => undefined);
                    }
                  }}
                  styles={{ root: { flex: 1 }, field: { maxHeight: 160 } }}
                />
                <PrimaryButton text="보내기" iconProps={{ iconName: 'Send' }} disabled={!!step || !chatId || (!text.trim() && !files.length)} onClick={() => send()} />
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
              </div>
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
    </div>
  );
}
