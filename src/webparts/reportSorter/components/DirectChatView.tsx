import * as React from 'react';
import { safeUrl } from '../services/safeUrl';
import { friendlyError } from '../services/graph';
import { chatFailText, chatSizeProblem, mayHaveArrived } from '../services/limits';
import { DefaultButton, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import { ChatEditor, IChatEditorHandle } from './ChatEditor';
import styles from './ReportSorter.module.scss';
import { IAppConfig, IAppData } from '../services/config';
import { ChatImportance, Graph, isStatus, postCardMessage } from '../services/graph';
import { ITeacher } from '../services/teachers';
import { DirectChat, forwardHtml, IChatCard, IChatMsg, IRecent, ISavedMsg, mergeMsgs, messageLink, msgTime, plain, savedOf, toggleReaction } from '../services/directChat';
import { ForwardSheet, MsgAction, MsgActions, SavedList } from './ChatMsgMenu';
import { Sheet } from './Sheet';
import { copyText, useConfirm, useCopyFallback } from './Confirm';
import {
  SAVED_MAX,
  SavedMsgStore,
  addSaved,
  cleanLegacyVersions,
  clearLegacySaved,
  isNoOneDrive,
  legacyCleanResult,
  legacySaved,
  removeSaved as withoutSaved,
  trimLegacySaved,
  USER_VERSIONS_BUTTON
} from '../services/savedMsgs';
import { pollIdFromUrl } from '../services/poll';
import { IChatImage, prepareImage } from '../services/chatImage';
import { INotifyResult, MeetingSheet } from './MeetingSheet';
import { PollSheet } from './PollSheet';
import { safeChatHtml } from './safeHtml';
import { BlockedLink } from './BlockedLink';
import { audit } from '../services/audit';
import { ExternalFluentLink, ExternalLink, useExternalOpener } from './ExternalLink';
import { useCloseGuard, useStayGate } from './useLeaveGuard';

interface IProps {
  graph: Graph;
  data: IAppData;
  config: IAppConfig;
  appLink?: string;
  teachers: ITeacher[];
  /** 채팅 속 투표 카드의 '투표하기'를 앱 안에서 열기 */
  onOpenPoll?: (id: string) => void;
  /** 우리 반 › 학생과 1:1 대화(1.75.0): teachers 자리에 우리 반 학생을 넣고 말을 학생에 맞춤. 투표는 숨김 */
  student?: boolean;
}

const POLL_MS = 15000;

function fmtSize(n: number): string {
  return n < 1024 * 1024 ? `${Math.max(1, Math.round(n / 1024))}KB` : `${(n / 1024 / 1024).toFixed(1)}MB`;
}

/** 오류 글 안에서 관리자용 설명을 나누는 표시(선생님에게는 한 줄만, 관리자 설명은 접어 둠, R4U-17) */
const ADMIN_SPLIT = '\n관리자용: ';

const permissionProblem = (e: unknown): boolean => {
  const m = String((e as Error)?.message || e);
  return isStatus(e, 403) || /consent|AADSTS65001|interaction_required|Forbidden|InsufficientPrivileges/i.test(m);
};

/** 권한 문제면 선생님용 한 줄 + 관리자가 할 일(접어 둠). 영어 원문은 붙이지 않는다(R4U-17) */
export function errText(e: unknown): string {
  if (permissionProblem(e))
    return `대화 내용을 읽을 권한이 아직 없습니다. 관리자에게 알려 주세요.${ADMIN_SPLIT}웹 버전 Entra 앱에 Microsoft Graph 위임 권한 Chat.Read를 추가하고 '관리자 동의'를 누른 뒤, 앱을 완전히 닫았다 다시 열어 주세요.`;
  // 영어 원문 대신 쉬운 말로(M-31)
  return friendlyError(e);
}

/** 삭제 권한 문제면 선생님용 한 줄 + 관리자가 할 일(접어 둠, R4U-17) */
export function deleteErr(e: unknown): string {
  if (permissionProblem(e))
    return `삭제할 권한이 아직 없습니다. 관리자에게 알려 주세요.${ADMIN_SPLIT}웹 버전 Entra 앱에 Microsoft Graph 위임 권한 Chat.ReadWrite를 추가하고 '관리자 동의'를 눌러 주세요.`;
  return `삭제하지 못했습니다: ${friendlyError(e)}`;
}

/** 오류 글 보이기: 관리자용 설명은 접은 '관리자용 자세히' 안에(R4U-17) */
export function ErrLines({ text }: { text: string }): React.ReactElement {
  const at = text.indexOf(ADMIN_SPLIT);
  if (at < 0) return <>{text}</>;
  return (
    <>
      {text.slice(0, at)}
      <details>
        <summary>관리자용 자세히</summary>
        {text.slice(at + ADMIN_SPLIT.length)}
      </details>
    </>
  );
}

const dayKey = (iso: string): string => new Date(iso).toDateString();
function dayText(iso: string): string {
  const d = new Date(iso);
  return `${d.getFullYear()}년 ${d.getMonth() + 1}월 ${d.getDate()}일 (${['일', '월', '화', '수', '목', '금', '토'][d.getDay()]})`;
}

/** 저장한 메시지를 내 OneDrive에서 읽거나 쓰지 못했을 때 안내 */
function savedFailText(e: unknown, reading: boolean): string {
  if (isNoOneDrive(e))
    return '내 OneDrive가 아직 없어 저장한 메시지를 이 창에서만 보여 줍니다(다시 열면 사라짐). office.com에서 OneDrive를 처음 한 번 열어 주세요. 저장 취소는 그대로 됩니다.';
  return reading
    ? '저장한 메시지를 내 OneDrive에서 읽지 못했습니다. 지금 저장하는 메시지는 이 창에서만 보이고, 다시 열면 사라질 수 있습니다.'
    : '저장한 메시지를 내 OneDrive에 저장하지 못했습니다. 이 창에서만 보이고, 다시 열면 사라질 수 있습니다. 잠시 뒤 다시 해 주세요.';
}

export function DirectChatView(props: IProps): React.ReactElement {
  const stu = !!props.student;
  /** 부르는 이름: 선생님은 '김가 선생님', 학생은 '김가' */
  const callName = (n: string): string => (stu ? n : `${n} 선생님`);
  const toWhom = (n: string): string => (stu ? `${n}에게` : `${n} 선생님께`);
  const { graph, data } = props;
  const myId = data.me.id;
  const dc = React.useMemo(() => new DirectChat(graph, myId), [graph, myId]);
  const people = React.useMemo(() => props.teachers.filter((t) => t.id !== myId), [props.teachers, myId]);
  const byId = React.useMemo(() => {
    const m: { [id: string]: ITeacher } = {};
    people.forEach((t) => (m[t.id] = t));
    return m;
  }, [people]);

  const opener = useExternalOpener();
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
  /** 보내는 중(Enter를 빠르게 두 번 눌러도 한 번만, M-13) */
  const sending = React.useRef(false);
  const setSending = (v: boolean): void => {
    sending.current = v;
  };
  /** 지금 보고 있는 대화(늦게 온 응답이 다른 대화에 섞이지 않게, M-14) */
  const curChat = React.useRef<string>();
  /** 선생님마다 쓰던 글·첨부(다른 선생님을 골랐다 돌아와도 남게, M-34) */
  const drafts = React.useRef<{ [userId: string]: { html: string; files: File[]; pasted: IChatImage[] } }>({});
  const [restoreHtml, setRestoreHtml] = React.useState('');
  /** 지금 고른 선생님(보내는 사이 '← 목록'이나 다른 선생님을 눌렀는지) */
  const curSel = React.useRef<string>();
  /** 보내는 사이 다른 화면으로 옮긴 뒤 못 보낸 까닭: 그 선생님을 다시 고르면 보인다 */
  const failNotes = React.useRef<{ [userId: string]: string }>({});
  const addImages = (list: File[]): void => {
    Promise.all(list.map((f, i) => prepareImage(f, pasted.length + i + 1)))
      .then((x) => setPasted((cur) => cur.concat(x)))
      .catch((e) => setSendErr(`그림을 붙이지 못했습니다: ${friendlyError(e)}`));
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
  // 메시지 메뉴
  const [actFor, setActFor] = React.useState<string>();
  const [menuFor, setMenuFor] = React.useState<string>();
  const [quote, setQuote] = React.useState<IChatMsg>();
  const [fwd, setFwd] = React.useState<IChatMsg>();
  const [del, setDel] = React.useState<IChatMsg>();
  const [deleting, setDeleting] = React.useState(false);
  // 이 화면을 떠나면 쓰던 글이 사라지므로 묻는다
  useCloseGuard(!!step || deleting);
  useStayGate('direct', step || deleting ? 'busy' : (sel && (hasText || files.length || pasted.length)) || Object.keys(drafts.current).length ? 'dirty' : undefined);
  // 저장한 메시지는 본인 OneDrive의 정해진 폴더에 둔다(공용 설정 폴더의 옛 목록은 처음 열 때 옮기고 지움)
  const savedStore = React.useMemo(() => new SavedMsgStore(graph), [graph]);
  const [saved, setSaved] = React.useState<ISavedMsg[]>(() => legacySaved());
  /** 본인 OneDrive에 저장하지 못할 때 안내(그래도 공용 폴더에는 저장하지 않는다) */
  const [savedErr, setSavedErr] = React.useState<string>();
  /** 옛 공용 파일의 지난 버전을 본인이 지우지 못함(관리자 정리 필요) */
  const [cleanLeft, setCleanLeft] = React.useState(() => legacyCleanResult() === 'manual');
  /** 마지막 저장 요청 번호: 늦게 온 앞 요청의 응답이 뒤 화면 상태를 덮지 않게 */
  const saveSeq = React.useRef(0);
  const [confirmSaved, confirmSavedEl] = useConfirm();
  React.useEffect(() => {
    let alive = true;
    const legacy = legacySaved();
    const seq = saveSeq.current;
    savedStore
      .load(legacy)
      .then((r) => {
        if (!alive) return;
        // 그사이 저장·취소를 눌렀으면 그 응답이 더 새 목록이다
        if (seq === saveSeq.current) setSaved(r.items);
        setSavedErr(undefined);
        // 본인 폴더로 옮겼으니 공용 사용자 설정 파일에서 지우고, 그 파일의 지난 판도 지운다
        if (r.migrated) clearLegacySaved();
        cleanLegacyVersions(graph)
          .then((c) => alive && setCleanLeft(c === 'manual'))
          .catch(() => undefined);
      })
      .catch((e) => {
        if (alive) setSavedErr(savedFailText(e, true));
      });
    return () => {
      alive = false;
    };
  }, [savedStore]);
  const [showSaved, setShowSaved] = React.useState(false);
  const [jumpTo, setJumpTo] = React.useState<{ chatId: string; msgId: string }>();
  const [toast, setToast] = React.useState<string>();
  const [showCopy, copyEl] = useCopyFallback();
  const toastTimer = React.useRef<number>();
  const say = (t: string): void => {
    setToast(t);
    window.clearTimeout(toastTimer.current);
    toastTimer.current = window.setTimeout(() => setToast(undefined), 3500);
  };
  React.useEffect(() => () => window.clearTimeout(toastTimer.current), []);
  const closeMenu = React.useCallback((open: boolean) => {
    if (!open) setMenuFor(undefined);
  }, []);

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

  React.useEffect(() => {
    curChat.current = chatId;
  }, [chatId]);
  // 받은 그림(blob 주소)은 화면을 닫을 때 놓아준다
  React.useEffect(
    () => () => {
      const list = images.current;
      Object.keys(list).forEach((k) => list[k].then((u) => /^blob:/.test(u) && URL.revokeObjectURL(u)).catch(() => undefined));
    },
    []
  );

  // 새 메시지 확인(화면이 보일 때만)
  React.useEffect(() => {
    if (!chatId) return undefined;
    const t = setInterval(() => {
      if (document.visibilityState !== 'visible') return;
      dc.messages(chatId)
        .then((r) => curChat.current === chatId && setMsgs((m) => mergeMsgs(m, r.items)))
        .catch(() => undefined);
    }, POLL_MS);
    const r = setInterval(() => document.visibilityState === 'visible' && loadRecents(), POLL_MS * 4);
    return () => {
      clearInterval(t);
      clearInterval(r);
    };
  }, [chatId, dc, loadRecents]);

  // Teams에서도 읽음으로(안 읽음 숫자 지우기): 이 창을 보고 있고(포커스나 방금 만짐) 대화 맨 아래(새 메시지)를 보고 있을 때,
  // 상대가 보낸 새 메시지가 있을 때만. 권한이 없어 3번 실패하면 1분 동안 쉬었다 다시 해 본다
  const markedRef = React.useRef<string>('');
  const markFail = React.useRef<{ n: number; until: number }>({ n: 0, until: 0 });
  const lastTouch = React.useRef(0);
  const [seenTick, setSeenTick] = React.useState(0);
  React.useEffect(() => {
    const bump = (): void => setSeenTick((n) => n + 1);
    // 다른 창으로 옮기면 '방금 만짐'도 끝
    const leave = (): void => {
      lastTouch.current = 0;
    };
    const touch = (): void => {
      const was = Date.now() - lastTouch.current < 60000;
      lastTouch.current = Date.now();
      if (!was) bump();
    };
    window.addEventListener('focus', bump);
    window.addEventListener('blur', leave);
    document.addEventListener('visibilitychange', bump);
    ['pointerdown', 'keydown', 'wheel', 'touchstart'].forEach((t) => window.addEventListener(t, touch, { passive: true }));
    return () => {
      window.removeEventListener('focus', bump);
      window.removeEventListener('blur', leave);
      document.removeEventListener('visibilitychange', bump);
      ['pointerdown', 'keydown', 'wheel', 'touchstart'].forEach((t) => window.removeEventListener(t, touch));
    };
  }, []);
  // 다른 선생님 대화로 바꾸면 처음부터
  React.useEffect(() => {
    markedRef.current = '';
    markFail.current = { n: 0, until: 0 };
  }, [chatId]);
  React.useEffect(() => {
    // 휴대폰에서 '← 목록'으로 나와 대화를 안 보고 있으면 하지 않는다
    if (!sel || !chatId || !msgs.length || Date.now() < markFail.current.until) return;
    const last = msgs.filter((x) => !x.system && !x.deleted && x.fromId && x.fromId !== myId).pop();
    if (!last) return;
    const key = `${chatId}/${last.id}`;
    const looking = document.visibilityState === 'visible' && (document.hasFocus() || Date.now() - lastTouch.current < 60000);
    if (markedRef.current === key || !looking || !stick.current) return;
    markedRef.current = key;
    const done = (ok: boolean): void => {
      // 그사이 다른 대화로 바뀌었으면 아무것도 바꾸지 않는다
      if (markedRef.current !== key) return;
      if (ok) markFail.current = { n: 0, until: 0 };
      else {
        markedRef.current = '';
        const n = markFail.current.n + 1;
        markFail.current = n >= 3 ? { n: 0, until: Date.now() + 60000 } : { n, until: 0 };
      }
    };
    dc.markRead(chatId).then(done, () => done(false));
  }, [sel, chatId, msgs, dc, myId, seenTick]);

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
    const cid = chatId;
    try {
      const r = await dc.messages('', next);
      if (curChat.current !== cid) return;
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
    if (!sel || !chatId || (!html && !files.length && !pasted.length) || step || sending.current) return;
    const tooBig = chatSizeProblem(html, pasted, files);
    if (tooBig) {
      setSendErr(tooBig);
      return;
    }
    // 첫 await 전에 막는다: 그사이 두 번째 Enter가 같은 글을 또 보내지 않게
    setSending(true);
    setStep('보내는 중...');
    setSendErr(undefined);
    const cid = chatId;
    const to = sel;
    const sentFiles = files;
    const sentPasted = pasted;
    let posting = false;
    try {
      const att = await dc.attach(files, sel.email, setStep);
      setStep('보내는 중...');
      posting = true;
      let sentAs: ChatImportance = importance;
      if (quote) await dc.replyQuote(chatId, quote, html, att, importance, pasted);
      else sentAs = await dc.send(chatId, html, att, importance, pasted);
      audit('chat', '1:1 대화 보냄', 1, sel.name);
      // 보낸 것만 비운다(보내는 사이 다른 선생님을 골랐거나 더 쓴 글은 남긴다)
      if (curSel.current === to.id) {
        setQuote(undefined);
        if (editor.current && editor.current.getHtml() === html) editor.current.clear();
        setFiles((x) => x.filter((f) => sentFiles.indexOf(f) < 0));
        setPasted((x) => x.filter((im) => sentPasted.indexOf(im) < 0));
        setImportance('normal');
        if (importance === 'urgent' && sentAs !== 'urgent') setSendErr('긴급으로는 보낼 수 없어 중요 메시지로 보냈습니다.');
      }
      // 보내는 사이 '← 목록'이나 다른 선생님을 눌렀으면 그분 몫으로 둔 글에서도 보낸 것을 뺀다(다시 열어 또 보내지 않게)
      const d = drafts.current[to.id];
      if (d) {
        const left = { html: d.html === html ? '' : d.html, files: d.files.filter((f) => sentFiles.indexOf(f) < 0), pasted: d.pasted.filter((im) => sentPasted.indexOf(im) < 0) };
        if (left.html || left.files.length || left.pasted.length) drafts.current[to.id] = left;
        else delete drafts.current[to.id];
      }
    } catch (e) {
      const why =
        posting && mayHaveArrived(e)
          ? '응답이 끊겨 갔는지 알 수 없습니다. 대화에 메시지가 보이는지 확인한 뒤, 없을 때만 다시 보내 주세요.'
          : `보내지 못했습니다: ${friendlyError(e)}`;
      if (curSel.current === to.id) setSendErr(why);
      else {
        // 다른 선생님 화면에 보이지 않게, 보낸 분 화면에 남겨 두고 짧게 알린다
        failNotes.current[to.id] = why;
        say(`⚠️ ${toWhom(to.name)} 보낸 메시지가 가지 않았을 수 있습니다. 그 대화를 다시 열어 확인해 주세요.`);
      }
      setStep(undefined);
      setSending(false);
      return;
    }
    // 보내기는 끝났다. 대화를 새로 읽지 못해도 '보내지 못했다'고 하지 않는다(다시 써서 두 번 가는 일 방지)
    try {
      stick.current = true;
      const r = await dc.messages(cid);
      if (curChat.current === cid) setMsgs((m) => mergeMsgs(m, r.items));
    } catch {
      if (curSel.current === to.id) setSendErr('보냈습니다. 다만 대화를 새로 읽지 못했습니다. 잠시 뒤 저절로 다시 읽습니다.');
    } finally {
      setStep(undefined);
      setSending(false);
    }
  };

  /** 모임 안내·투표 카드를 보낸 뒤 대화 다시 읽기 */
  const refresh = async (): Promise<void> => {
    if (!chatId) return;
    const cid = chatId;
    stick.current = true;
    const r = await dc.messages(cid);
    if (curChat.current === cid) setMsgs((m) => mergeMsgs(m, r.items));
  };
  /** 입력 칸 메시지의 크기 문제(투표·모임을 만들기 전에 확인) */
  const messageProblem = (): string | undefined => chatSizeProblem(editor.current ? editor.current.getHtml() : '', pasted, files);
  /**
   * 투표 카드·모임 안내 보내기. withMessage면 입력 칸의 메시지·파일을 먼저 보내고, 메시지가 간 뒤에만 칸을 비운다
   * (메시지를 못 보냈으면 쓰던 글·첨부를 그대로 둔다).
   * 아무것도 보내기 전(크기·파일 올리기)에만 예외를 던지고, 보내다 실패하면 fail·retry로 돌려준다
   */
  const sendOne = async (post: (chatId: string, name: string) => Promise<void>, what: string, onStep: (s: string) => void, withMessage: boolean): Promise<INotifyResult> => {
    if (!sel || !chatId) return { ok: 0, fail: [] };
    const who = sel;
    const cid = chatId;
    const html = withMessage && editor.current ? editor.current.getHtml() : '';
    const imgs = withMessage ? pasted : [];
    const imp = importance;
    const files0 = files;
    const pasted0 = pasted;
    /** 메시지가 간 뒤: 입력 칸이 그때 보낸 그대로일 때만 비운다(다시 보내기 전 새로 쓴 글은 지키기) */
    const clearSent = (): void => {
      if (editor.current && editor.current.getHtml() === html) editor.current.clear();
      setFiles((cur) => (cur === files0 ? [] : cur));
      setPasted((cur) => (cur === pasted0 ? [] : cur));
      setImportance('normal');
      setQuote(undefined);
    };
    let att: Awaited<ReturnType<typeof dc.attach>> = [];
    if (withMessage) {
      const tooBig = chatSizeProblem(html, imgs, files);
      if (tooBig) throw new Error(tooBig);
      att = await dc.attach(files, who.email, onStep);
    }
    const run = async (needMsg: boolean, wasMaybe: boolean = false): Promise<INotifyResult> => {
      try {
        if (needMsg) {
          onStep('메시지 보내는 중...');
          await dc.send(cid, html, att, imp, imgs);
          audit('chat', '1:1 대화 보냄', 1, who.name);
          needMsg = false;
          clearSent();
        }
        onStep(`${what} 보내는 중...`);
        await post(cid, who.name);
        await refresh().catch(() => undefined);
        return { ok: 1, fail: [] };
      } catch (e) {
        await refresh().catch(() => undefined);
        const left = needMsg;
        const unsure = wasMaybe || mayHaveArrived(e);
        return { ok: 0, fail: [`${who.name}(${chatFailText(e)})`], maybe: unsure ? [who.name] : [], retry: () => run(left, unsure) };
      }
    };
    return run(withMessage && !!(html || att.length || imgs.length));
  };
  const notifyOne = (make: (name: string) => string, onStep: (s: string) => void, withMessage: boolean): Promise<INotifyResult> =>
    sendOne(async (id, name) => {
      await dc.send(id, make(name));
      audit('chat', '1:1 대화 보냄', 1, name);
    }, '모임 안내', onStep, withMessage);
  const deliverOne = (card: Record<string, unknown>, cardHtml: string, onStep: (s: string) => void, withMessage: boolean): Promise<INotifyResult> =>
    sendOne((id) => postCardMessage(graph, id, card, cardHtml).then(() => undefined), '투표', onStep, withMessage);

  const cardEl = (c: IChatCard, key: string): React.ReactElement => (
    <div key={key} className={styles.pollCard}>
      {c.lines.map((l, i) => (i === 0 && (l.indexOf('📊') === 0 || l.indexOf('⏰') === 0) ? <div key={i} className={styles.pollCardKind}>{l}</div> : i === 1 ? <b key={i}>{l}</b> : <div key={i}>{l}</div>))}
      {c.links.map((a) => {
        const pid = pollIdFromUrl(a.url);
        return pid && props.onOpenPoll ? (
          <button key={a.url} type="button" className={styles.pollCardBtn} onClick={() => props.onOpenPoll && props.onOpenPoll(pid)}>
            {a.title}
          </button>
        ) : safeUrl(a.url) ? (
          <ExternalLink key={a.url} className={styles.pollCardBtn} href={safeUrl(a.url) || ''}>
            {a.title}
          </ExternalLink>
        ) : (
          // 막힌 주소는 단추처럼 보이지 않게 흐린 글로만(R1U-14·R2U-19)
          <BlockedLink key={a.url} name={a.title} />
        );
      })}
    </div>
  );

  const isSaved = (m: IChatMsg): boolean => !!chatId && saved.some((x) => x.chatId === chatId && x.msgId === m.id);
  /**
   * 저장한 메시지 바꾸기: 화면에 바로 보이고, 본인 OneDrive에 저장(다른 기기에서 바꾼 것과 합침). 공용 폴더에는 새로 쓰지 않는다.
   * 옛 공용 목록에서는 빼기만 한다(OneDrive를 못 써도 저장 취소는 공용 파일에 반영, R1F-8). OneDrive에 저장했으면 true
   */
  const storeSaved = (fn: (list: ISavedMsg[]) => ISavedMsg[]): Promise<boolean> => {
    setSaved((list) => fn(list));
    trimLegacySaved(fn);
    const seq = ++saveSeq.current;
    return savedStore
      .update(fn)
      .then((list) => {
        if (seq === saveSeq.current) {
          setSaved(list);
          setSavedErr(undefined);
        }
        return true;
      })
      .catch((e) => {
        if (seq === saveSeq.current) setSavedErr(savedFailText(e, false));
        return false;
      });
  };
  const removeSaved = (s: ISavedMsg): void => {
    storeSaved((list) => withoutSaved(list, s.chatId, s.msgId))
      .then((ok) => !ok && say('⚠️ 저장 취소를 내 OneDrive에 반영하지 못했습니다. 다시 열면 다시 보일 수 있습니다.'))
      .catch(() => undefined);
  };
  /** OneDrive를 못 쓰는 분: 공용 파일에 남은 옛 저장 메시지를 모두 지운다 */
  const clearOld = async (): Promise<void> => {
    const n = legacySaved().length;
    if (!n || !(await confirmSaved(`예전에 공용 설정 파일에 저장해 둔 메시지 ${n}개를 모두 지울까요? 지우면 되살릴 수 없습니다.`, '모두 지우기'))) return;
    const keys = legacySaved().map((x) => `${x.chatId}\n${x.msgId}`);
    clearLegacySaved();
    setSaved((list) => list.filter((x) => keys.indexOf(`${x.chatId}\n${x.msgId}`) < 0));
    say('옛 저장 메시지를 지웠습니다.');
    cleanLegacyVersions(graph)
      .then((c) => setCleanLeft(c === 'manual'))
      .catch(() => undefined);
  };

  const react = (m: IChatMsg, emoji: string): void => {
    if (!chatId) return;
    const before = m.reactions;
    const mine = !!(before && before.some((r) => r.emoji === emoji && r.mine));
    const after = toggleReaction(before, emoji, data.me.displayName || '나');
    const put = (r: typeof before): void => setMsgs((list) => list.map((x) => (x.id === m.id ? { ...x, reactions: r && r.length ? r : undefined } : x)));
    put(after);
    setActFor(undefined);
    dc.react(chatId, m.id, emoji, !mine).catch((e) => {
      put(before);
      setSendErr(`반응을 ${mine ? '떼지' : '달지'} 못했습니다: ${friendlyError(e)}`);
    });
  };

  const onAction = (m: IChatMsg, a: MsgAction): void => {
    if (!chatId || !sel) return;
    setActFor(undefined);
    if (a === 'quote') {
      setQuote(m);
      if (editor.current) editor.current.focus();
    } else if (a === 'forward' && !stu) setFwd(m);
    else if (a === 'delete') setDel(m);
    else if (a === 'link') {
      const url = messageLink(chatId, m.id);
      copyText(url)
        .then((ok) => (ok ? say('🔗 링크를 복사했습니다. Teams에 붙여 넣으면 이 메시지로 바로 갑니다.') : showCopy('메시지 링크', url)))
        .catch(() => showCopy('메시지 링크', url));
    } else if (a === 'save') {
      // 알림은 내 OneDrive에 저장한 뒤에만 '저장했습니다'(실패하면 바로 알린다, R1U-7)
      if (isSaved(m)) {
        storeSaved((list) => withoutSaved(list, chatId, m.id))
          .then((ok) => say(ok ? '저장을 취소했습니다.' : '⚠️ 저장 취소를 내 OneDrive에 반영하지 못했습니다. 다시 열면 다시 보일 수 있습니다.'))
          .catch(() => undefined);
      } else {
        const s = savedOf(m, chatId, sel.id, sel.name);
        storeSaved((list) => addSaved(list, s, SAVED_MAX))
          .then((ok) =>
            say(
              ok
                ? '🔖 저장했습니다. 왼쪽 위 ‘저장한 메시지’에서 다시 볼 수 있습니다.'
                : '⚠️ 저장한 메시지를 내 OneDrive에 저장하지 못했습니다. 지금은 이 창에서만 보이고 다시 열면 사라질 수 있습니다.'
            )
          )
          .catch(() => undefined);
      }
    }
  };

  const doDelete = async (): Promise<void> => {
    if (!del || !chatId) return;
    setDeleting(true);
    try {
      await dc.remove(chatId, del.id);
      setMsgs((list) => list.map((x) => (x.id === del.id ? { ...x, deleted: true } : x)));
      audit('chat', '1:1 대화 메시지 삭제', 1, sel ? sel.name : '');
      setDel(undefined);
      say('메시지를 삭제했습니다.');
    } catch (e) {
      setDel(undefined);
      setSendErr(deleteErr(e));
    } finally {
      setDeleting(false);
    }
  };

  const forward = async (to: ITeacher[], note: string, onStep: (s: string) => void): Promise<{ ok: number; fail: string[] }> => {
    if (!fwd) return { ok: 0, fail: [] };
    const html = forwardHtml(fwd, note, msgTime(fwd.at));
    // 보내기 전에 크기를 본다(M-40): 모두에게 하나씩 실패하지 않게
    const tooBig = chatSizeProblem(html);
    if (tooBig) return { ok: 0, fail: [tooBig] };
    let ok = 0;
    const fail: string[] = [];
    for (let i = 0; i < to.length; i++) {
      const t = to[i];
      onStep(`보내는 중 (${i + 1}/${to.length}) ${t.name}`);
      try {
        const known = recents && recents.find((r) => r.userId === t.id);
        const id = await dc.chatWith(t.id, known && known.chatId);
        await dc.send(id, html);
        ok++;
      } catch (e) {
        fail.push(`${t.name}(${chatFailText(e)})`);
      }
    }
    if (ok) audit('chat', '1:1 대화 메시지 전달', ok, to.map((t) => t.name).join(', '));
    if (chatId && to.some((t) => sel && t.id === sel.id)) await refresh().catch(() => undefined);
    return { ok, fail };
  };

  // 저장한 메시지에서 연 대화: 그 메시지로 내려가 잠깐 표시
  React.useEffect(() => {
    if (!jumpTo || loading || chatId !== jumpTo.chatId || !boxRef.current) return undefined;
    const el = boxRef.current.querySelector(`[data-mid="${jumpTo.msgId.replace(/"/g, '')}"]`) as HTMLElement | null;
    if (!el) {
      if (msgs.length) {
        setJumpTo(undefined);
        say('저장한 메시지가 앞쪽 대화에 있습니다. ‘이전 대화 더 보기’를 눌러 찾아 주세요.');
      }
      return undefined;
    }
    stick.current = false;
    el.scrollIntoView({ block: 'center' });
    el.classList.add(styles.dmFlash);
    window.setTimeout(() => el.classList.remove(styles.dmFlash), 2400);
    setJumpTo(undefined);
    return undefined;
  }, [jumpTo, loading, msgs, chatId]);

  const addFiles = (list: FileList | File[] | null): void => {
    if (!list) return;
    const arr = Array.prototype.slice.call(list) as File[];
    setFiles((f) => f.concat(arr.filter((x) => !f.some((y) => y.name === x.name && y.size === x.size))));
  };

  /** 쓰던 글·첨부는 그 선생님 몫으로 두었다가, 다시 고르면 되살린다(확인 없이 지워지지 않게, M-34) */
  const keepDraft = (): void => {
    if (!sel) return;
    const html = editor.current ? editor.current.getHtml() : '';
    if (html || files.length || pasted.length) drafts.current[sel.id] = { html, files, pasted };
    else delete drafts.current[sel.id];
  };
  const pick = (t: ITeacher): void => {
    if (sel && sel.id === t.id) return;
    keepDraft();
    const d = drafts.current[t.id];
    delete drafts.current[t.id];
    // 편집기가 이미 있으면 바로 바꾸고, 새로 그려지면 처음 내용으로
    setRestoreHtml(d ? d.html : '');
    setHasText(!!(d && d.html));
    if (editor.current) editor.current.setHtml(d ? d.html : '');
    setImportance('normal');
    setFiles(d ? d.files : []);
    setPasted(d ? d.pasted : []);
    setSendErr(failNotes.current[t.id]);
    delete failNotes.current[t.id];
    setQuote(undefined);
    setMenuFor(undefined);
    setActFor(undefined);
    curSel.current = t.id;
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
      className={`${styles.dmItem} ${sel && (sel === t || (sel.id ? sel.id === t.id : !!sel.email && sel.email === t.email)) ? styles.dmOn : ''}`}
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
  // 학생 1:1 대화에서는 이 학생들과의 저장 메시지만(선생님 대화 저장분은 선생님 화면에서)
  const shownSaved = stu ? saved.filter((x) => !!byId[x.withId]) : saved;
  return (
    <div className={`${styles.chatSplit} ${styles.dmSplit} ${sel ? styles.dmPicked : ''}`}>
      <div className={`${styles.pickPanel} ${styles.dmListPanel}`}>
        <TextField placeholder={stu ? '이름·번호로 찾기' : '이름·부서로 찾기'} value={q} onChange={(_, v) => setQ(v || '')} iconProps={{ iconName: 'Search' }} />
        <button
          type="button"
          className={`${styles.pillBtn} ${styles.savedToggle} ${showSaved ? styles.on : ''}`}
          onClick={() => setShowSaved(!showSaved)}
          title={savedErr || undefined}
        >
          🔖 저장한 메시지 ({shownSaved.length}){savedErr ? ' ⚠️' : ''}
        </button>
        <div className={styles.dmList}>
          {showSaved && savedErr && <p className={styles.muted}>⚠️ {savedErr}</p>}
          {showSaved && savedErr && legacySaved().length > 0 && (
            <p className={styles.muted}>
              예전에 저장한 메시지 {legacySaved().length}개가 아직 공용 설정 파일에 있습니다(다른 선생님도 열 수 있는 곳).{' '}
              <button type="button" className={styles.linkBtn} onClick={() => clearOld().catch(() => undefined)}>
                옛 저장 메시지 모두 지우기
              </button>
            </p>
          )}
          {showSaved && cleanLeft && (
            <p className={styles.muted}>
              ⚠️ 옛 저장 메시지는 공용 설정 파일에서 지웠지만, 그 파일의 지난 버전(버전 기록)에는 남아 있습니다. 관리자에게 ⚙️ 관리 › 파일·연결의 ‘{USER_VERSIONS_BUTTON}’를
              부탁해 주세요. 정리되면 이 안내는 저절로 사라집니다.
            </p>
          )}
          {showSaved && (
            <SavedList
              items={shownSaved}
              linkOf={(x) => messageLink(x.chatId, x.msgId)}
              onRemove={removeSaved}
              onOpen={(x) => {
                const t = byId[x.withId];
                if (!t) {
                  // 목록에 없는 분과의 메시지는 Teams에서(Teams 안은 app.openLink, 12회차 g3)
                  opener.open(messageLink(x.chatId, x.msgId));
                  return;
                }
                setShowSaved(false);
                if (!sel || sel.id !== t.id) pick(t);
                setJumpTo({ chatId: x.chatId, msgId: x.msgId });
              }}
            />
          )}
          {!showSaved && !term && (
            <>
              <div className={styles.dmGroup}>최근 대화</div>
              {!recents && <Spinner size={SpinnerSize.small} />}
              {recents && !recentList.length && <p className={styles.muted}>최근 1:1 대화가 없습니다.</p>}
              {recentList.map((r) => row(byId[r.userId], r))}
              <div className={styles.dmGroup}>{stu ? '우리 반 학생' : '모든 선생님'} ({people.length}명)</div>
            </>
          )}
          {!showSaved && found.map((t) => row(t, term ? (recents || []).find((r) => r.userId === t.id) : undefined))}
          {!showSaved && term && !found.length && <p className={styles.muted}>찾는 {stu ? '학생' : '선생님'}이 없습니다.</p>}
        </div>
      </div>

      <div className={`${styles.composePanel} ${styles.dmPane}`} ref={paneRef}>
        {!sel && (
          <div className={styles.empty}>
            <div className={styles.emptyIcon}>💬</div>
            <p>{stu ? '왼쪽에서 학생을 고르면 그 학생과 주고받은 1:1 대화가 보이고, 여기서 바로 답할 수 있습니다.' : '왼쪽에서 선생님을 고르면 그 선생님과 주고받은 1:1 대화가 보이고, 여기서 바로 답할 수 있습니다.'}</p>
          </div>
        )}
        {sel && (
          <>
            <div className={styles.dmHead}>
              <button type="button" className={`${styles.pillBtn} ${styles.dmBack}`} onClick={() => {
                keepDraft();
                curSel.current = undefined;
                setSel(undefined);
              }}>
                ← 목록
              </button>
              <span className={styles.avatar}>{sel.name.slice(0, 1)}</span>
              <b>{callName(sel.name)}</b>
              <span className={styles.muted}>
                {sel.dept} {sel.title}
              </span>
              <span className={styles.spacer} />
              <ExternalFluentLink href={`https://teams.microsoft.com/l/chat/0/0?users=${encodeURIComponent(sel.email)}`}>
                팀즈에서 열기
              </ExternalFluentLink>
            </div>
            {err && (
              <MessageBar messageBarType={MessageBarType.error} isMultiline onDismiss={() => setErr(undefined)}>
                <ErrLines text={err} />
              </MessageBar>
            )}
            <div
              className={styles.dmMsgs}
              ref={boxRef}
              style={msgH ? { height: msgH, flex: 'none' } : undefined}
              onScroll={(e) => {
                const el = e.currentTarget;
                const atBottom = el.scrollHeight - el.scrollTop - el.clientHeight < 60;
                // 맨 아래(새 메시지)까지 내려오면 Teams 읽음 처리를 다시 살핀다
                if (atBottom && !stick.current) setSeenTick((n) => n + 1);
                stick.current = atBottom;
              }}
            >
              {loading && <Spinner size={SpinnerSize.medium} label="대화를 불러오는 중..." />}
              {next && !loading && (
                <div style={{ textAlign: 'center' }}>
                  <DefaultButton text="이전 대화 더 보기" onClick={() => older()} />
                </div>
              )}
              {!loading && !err && !msgs.length && <p className={styles.muted} style={{ textAlign: 'center' }}>아직 주고받은 대화가 없습니다. 첫 메시지를 보내 주세요.</p>}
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
                const keep = isSaved(m);
                return (
                  <React.Fragment key={m.id}>
                    {sep}
                    <div className={`${styles.dmRow} ${mine ? styles.dmMine : ''}`} data-mid={m.id}>
                      {!m.deleted && chatId && (
                        <MsgActions
                          mine={mine}
                          saved={keep}
                          open={actFor === m.id}
                          menuOpen={menuFor === m.id}
                          onMenu={(o) => (o ? setMenuFor(m.id) : closeMenu(false))}
                          onReact={(e) => react(m, e)}
                          onAction={(a) => onAction(m, a)}
                          noForward={stu}
                        />
                      )}
                      <div
                        className={styles.dmBubble}
                        onClick={(e) => {
                          // 터치 화면: 메시지를 누르면 반응·메뉴가 보인다(링크·단추를 누른 것은 빼고)
                          if ((e.target as HTMLElement).closest('a,button,img')) return;
                          setActFor(actFor === m.id ? undefined : m.id);
                        }}
                      >
                        {keep && <span className={styles.dmSavedMark} title="저장한 메시지">🔖</span>}
                        {!m.deleted && m.importance && <div className={styles.ceImpTag}>{m.importance === 'urgent' ? '🔔 긴급!' : '❗ 중요!'}</div>}
                        {!m.deleted &&
                          m.quotes &&
                          m.quotes.map((qq, i) => (
                            <div key={`q${i}`} className={styles.dmQuoted}>
                              <b>{qq.from}</b>
                              <div>{qq.text}</div>
                            </div>
                          ))}
                        {m.deleted ? (
                          <i className={styles.muted}>삭제된 메시지입니다.</i>
                        ) : (
                          <div className={styles.dmBody} dangerouslySetInnerHTML={{ __html: safeChatHtml(m.html) }} />
                        )}
                        {!m.deleted && m.cards && m.cards.map((c, i) => cardEl(c, `${m.id}c${i}`))}
                        {!m.deleted &&
                          m.files.map((f) =>
                            safeUrl(f.url) ? (
                              <ExternalLink key={f.url} className={styles.dmFile} href={safeUrl(f.url) || ''}>
                                📄 {f.name}
                              </ExternalLink>
                            ) : (
                              <BlockedLink key={f.url} icon="📄" name={f.name} />
                            )
                          )}
                      </div>
                      {!m.deleted && m.reactions && m.reactions.length > 0 && (
                        <div className={styles.dmReacts}>
                          {m.reactions.map((r) => (
                            <button
                              key={r.emoji}
                              type="button"
                              className={`${styles.dmReactChip} ${r.mine ? styles.on : ''}`}
                              title={r.names.length ? r.names.join(', ') : `${r.count}명`}
                              onClick={() => react(m, r.emoji)}
                            >
                              {r.emoji} {r.count}
                            </button>
                          ))}
                        </div>
                      )}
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
              {quote && (
                <div className={styles.dmQuoteBox}>
                  <span className={styles.dmQuoteText}>
                    ❝ <b>{quote.fromName}</b> · {msgTime(quote.at)} — {(plain(quote.html) || (quote.files[0] ? `📄 ${quote.files[0].name}` : '(카드·그림)')).slice(0, 120)}
                  </span>
                  <button type="button" className={styles.ceBtn} aria-label="회신 취소" title="회신 취소" onClick={() => setQuote(undefined)}>
                    ✕
                  </button>
                </div>
              )}
              <ChatEditor
                ref={editor}
                placeholder={quote ? '회신 쓰기 (Enter 보내기)' : `${toWhom(sel.name)} 메시지 (Enter 보내기, Shift+Enter 줄바꿈)`}
                disabled={!!step || !chatId}
                enterToSend
                onSend={() => send().catch(() => undefined)}
                onChange={(x) => setHasText(!!x.html)}
                importance={importance}
                onImportance={setImportance}
                images={pasted}
                onImages={addImages}
                onRemoveImage={(k) => setPasted((x) => x.filter((im) => im.key !== k))}
                onFiles={addFiles}
                initialHtml={restoreHtml}
                tools={
                  <>
                    <button type="button" className={styles.ceBtn} title="파일 붙이기" aria-label="파일 붙이기" disabled={!!step} onClick={() => fileRef.current?.click()}>
                      📎
                    </button>
                    {!stu && (
                    <button type="button" className={styles.ceBtn} title="모임 예약" aria-label="모임 예약" disabled={!!step || !chatId} onClick={() => {
                        setPollMsg(editor.current ? editor.current.getHtml() : '');
                        setSheet('meet');
                      }}>
                      📅
                    </button>
                    )}
                    {!stu && (
                    <button type="button" className={styles.ceBtn} title="투표 만들기" aria-label="투표 만들기" disabled={!!step || !chatId}
                      onClick={() => {
                        setPollMsg(editor.current ? editor.current.getHtml() : '');
                        setSheet('poll');
                      }}
                    >
                      📊
                    </button>
                    )}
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
                  <ErrLines text={sendErr} />
                </MessageBar>
              )}
              <div className={styles.muted} style={{ marginTop: 4 }}>
                파일은 선생님 OneDrive의 &lsquo;Microsoft Teams 채팅 파일&rsquo; 폴더에 올라가고 {stu ? `${sel.name} 학생에게만` : `${sel.name} 선생님께만`} 공유됩니다. 끌어다 놓아도 됩니다.
              </div>
            </div>
          </>
        )}
      </div>
      {toast && <div className={styles.dmToast} role="status">{toast}</div>}
      {copyEl}
      {confirmSavedEl}
      {fwd && !stu && <ForwardSheet msg={fwd} teachers={people} send={forward} onClose={() => setFwd(undefined)} />}
      {del && (
        <Sheet
          title="메시지 지우기"
          onClose={() => setDel(undefined)}
          busy={deleting}
          width={440}
          footer={
            <>
              <DefaultButton text="취소" disabled={deleting} onClick={() => setDel(undefined)} />
              <PrimaryButton text={deleting ? '지우는 중...' : '지우기'} disabled={deleting} onClick={() => doDelete()} />
            </>
          }
        >
          <p>이 메시지를 지웁니다. {sel ? callName(sel.name) : ''} 화면에서도 &lsquo;삭제된 메시지&rsquo;로 바뀝니다.</p>
          <div className={styles.fwdQuote}>
            <div className={styles.fwdText}>{(plain(del.html) || '(파일·카드·그림)').slice(0, 200)}</div>
          </div>
        </Sheet>
      )}
      {sel && !stu && sheet === 'meet' && (
        <MeetingSheet
          graph={graph}
          data={data}
          config={props.config}
          attendees={[sel]}
          message={pollMsg}
          fileCount={files.length + pasted.length}
          notify={notifyOne}
          messageProblem={messageProblem}
          onClose={() => setSheet(undefined)}
        />
      )}
      {sel && !stu && sheet === 'poll' && (
        <PollSheet
          graph={graph}
          data={data}
          appLink={props.appLink}
          targets={[sel]}
          message={pollMsg}
          fileCount={files.length + pasted.length}
          deliver={deliverOne}
          messageProblem={messageProblem}
          onClose={() => setSheet(undefined)}
          onShow={props.onOpenPoll}
        />
      )}
      {opener.dialog}
    </div>
  );
}
