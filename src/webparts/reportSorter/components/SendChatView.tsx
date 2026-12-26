import * as React from 'react';
import { chatFailText, chatSizeProblem, longestName, mayHaveArrived } from '../services/limits';
import {
  DefaultButton,
  Dialog,
  DialogFooter,
  DialogType,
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
import { DEFAULT_CONFIG, IAppConfig, IAppData } from '../services/config';
import { ChatImportance, Graph, IChatAttachment, friendlyError, isStatus, postCardMessage, postChatMessage } from '../services/graph';
import { shortName } from '../services/classify';
import {
  ISavedGroup,
  ITeacher,
  attachmentId,
  loadSavedGroups,
  loadTeacherList,
  teacherSource,
  storeSavedGroups
} from '../services/teachers';
import { RecipientPicker } from './RecipientPicker';
import { useSubjects } from './useSubjects';
import { FeatureIntro, FeaturePivot, Guide, useFirstTab, FeatureTitle, useTabName } from './Guide';
import { CircularView } from './CircularView';
import { ISubOpen, ISubState, SubAdminNote, SubPaused } from './SubFeature';
import { audit } from '../services/audit';
import { useConfirm } from './Confirm';
import { DirectChatView } from './DirectChatView';
import { ChatEditor, IChatEditorHandle } from './ChatEditor';
import { personalizeHtml, safeChatHtml } from './safeHtml';
import { INotifyResult, MeetingSheet } from './MeetingSheet';
import { PollSheet } from './PollSheet';
import { PollView } from './PollView';
import { IChatImage, prepareImage } from '../services/chatImage';
import { askStay, stayWhy, useStayGate } from './useLeaveGuard';

interface IProps {
  data: IAppData;
  graph: Graph;
  config: IAppConfig;
  appLink?: string;
  /** 채팅의 '투표하기'로 열었을 때 그 투표 번호 */
  openPoll?: string;
  /** 앱 이름(회람 알림 채팅에 씀) */
  appName?: string;
  /** 회람 확인 탭 상태(관리 › 기능 켜기·끄기의 '회람 확인') */
  circular?: ISubState;
  /** 처음 열 탭(바로가기·관리 화면에서 회람 확인을 열 때) */
  openTab?: ISubOpen;
  /** 회람 알림 바로가기로 열었을 때 그 회람 번호 */
  openCircular?: string;
}

type Mode = 'bulk' | 'direct' | 'circular' | 'poll';

/** skip = 중단해서 보내지 않음, maybe = 응답이 끊겨 이미 갔을 수 있음 */
type Status = { state: 'wait' | 'sending' | 'ok' | 'fail' | 'skip'; error?: string; maybe?: boolean };

/** 요청이 많다는 응답(429·503)이 이만큼 잇달아 오면 남은 분께는 보내지 않고 멈춘다 */
const THROTTLE_STOP = 3;
/** 한 분께 보내는 데 걸리는 대략의 시간(초): 확인창 안내용 */
const SEC_PER_PERSON = 1.5;

const CHAT_FOLDER = 'Microsoft Teams 채팅 파일';

/** 실패한 분을 이유별로 묶어 짧게: '김철수, 이영희(요청이 많아…) · 박구름(…)' */
function groupFails(list: { name: string; error: string }[]): string {
  const by: { [e: string]: string[] } = {};
  const order: string[] = [];
  list.forEach((x) => {
    if (!by[x.error]) {
      by[x.error] = [];
      order.push(x.error);
    }
    by[x.error].push(x.name);
  });
  return order.map((e) => `${by[e].join(', ')}${e ? `(${e})` : ''}`).join(' · ');
}

function fmtSize(n: number): string {
  return n < 1024 * 1024 ? `${Math.max(1, Math.round(n / 1024))}KB` : `${(n / 1024 / 1024).toFixed(1)}MB`;
}

export function SendChatView(props: IProps): React.ReactElement {
  const { data, graph } = props;
  const myId = data.me.id;
  const [teachers, setTeachers] = React.useState<ITeacher[] | undefined>();
  const [loadErr, setLoadErr] = React.useState<string | undefined>();
  const [selected, setSelected] = React.useState<string[]>([]);
  // 교과별 고르기: 교사 시간표를 읽어(한 번) 교과 › 과목 › 선생님으로
  const subjects = useSubjects(graph, props.config, data, teachers);
  const [saved, setSaved] = React.useState<ISavedGroup[]>(() => loadSavedGroups(myId));
  const [saveName, setSaveName] = React.useState<string | undefined>();

  const [text, setText] = React.useState('');
  const [html, setHtml] = React.useState('');
  const [importance, setImportance] = React.useState<ChatImportance>('normal');
  const editor = React.useRef<IChatEditorHandle>(null);
  const [files, setFiles] = React.useState<File[]>([]);
  const [images, setImages] = React.useState<IChatImage[]>([]);
  const [dragOver, setDragOver] = React.useState(false);
  const inputRef = React.useRef<HTMLInputElement>(null);

  const [status, setStatus] = React.useState<{ [id: string]: Status }>({});
  const [phase, setPhase] = React.useState<'edit' | 'sending' | 'done'>('edit');
  // 보내는 동안 창을 닫으려 하면 한 번 묻는다(일부 선생님께만 가는 일 방지)
  React.useEffect(() => {
    if (phase !== 'sending') return undefined;
    const warn = (e: BeforeUnloadEvent): string => {
      e.preventDefault();
      e.returnValue = '';
      return '';
    };
    window.addEventListener('beforeunload', warn);
    return () => window.removeEventListener('beforeunload', warn);
  }, [phase]);
  // 앱의 다른 화면으로 옮길 때 묻기(이 화면 안의 탭은 오가도 남는다)
  useStayGate('chatBulk', phase === 'sending' ? 'busy' : phase === 'edit' && (html || files.length || images.length) ? 'dirty' : undefined);
  const [stepText, setStepText] = React.useState('');
  const [sendErr, setSendErr] = React.useState<string | undefined>();
  const uploaded = React.useRef<{ key: string; att: IChatAttachment[] } | undefined>();
  const stopRef = React.useRef(false);
  const [ask, confirmEl] = useConfirm();
  const circ: ISubState = props.circular || { state: 'hidden' };
  const circName = useTabName('chat', 'circular');
  const show = { circular: circ.state !== 'hidden' };
  const firstMode = useFirstTab('chat', show) as Mode;
  const [mode, setMode] = React.useState<Mode>(props.openPoll ? 'poll' : props.openTab && show.circular ? 'circular' : firstMode);
  // 이미 열린 채팅 보내기에서 관리 화면 등으로 회람 확인을 다시 열 때
  React.useEffect(() => {
    if (props.openTab && show.circular) setMode('circular');
  }, [props.openTab && props.openTab.n]);
  // 회람 확인 탭이 숨겨지면(설정 바뀜) 첫 탭으로
  React.useEffect(() => {
    if (mode === 'circular' && !show.circular) setMode(firstMode);
  }, [show.circular]);
  // 알림 바로가기의 회람 번호는 처음 한 번만(탭을 오갈 때마다 다시 열지 않게)
  const circOpen = React.useRef(props.openCircular);
  React.useEffect(
    () => () => {
      // 회람 탭을 떠날 때 지운다(회람 화면이 목록을 다 읽은 뒤에도 번호를 써야 하므로 떠날 때)
      if (mode === 'circular') circOpen.current = undefined;
    },
    [mode]
  );
  const [pollOpen, setPollOpen] = React.useState<string | undefined>(props.openPoll);
  const [sheet, setSheet] = React.useState<'meet' | 'poll'>();

  const load = React.useCallback(() => {
    setLoadErr(undefined);
    setTeachers(undefined);
    const upn = data.me.userPrincipalName || data.me.mail || '';
    loadTeacherList(graph, teacherSource(props.config, data.settings, DEFAULT_CONFIG.teacherGroupMail), upn)
    .then(setTeachers)
      .catch((e) =>
        setLoadErr(
          isStatus(e, 403)
            ? `선생님 목록을 읽을 권한이 없습니다. 관리자가 앱 권한(User.Read.All, GroupMember.Read.All)을 승인했는지 확인해 주세요.`
            : friendlyError(e)
        )
      );
  }, [graph, data.me, props.config.teacherGroupMail, data.settings.teacherSource]);
  React.useEffect(load, [load]);

  /** 회람 쓰기·1:1 대화는 탭을 떠나면 적던 것이 사라지므로 먼저 묻는다(보내는 중이면 기다리게) */
  const leaveMode = async (go: () => void): Promise<void> => {
    // 투표처럼 여러 분께 보내는 중('sending')이면 결과를 볼 수 있게 기다린다
    const why = stayWhy('sending') || stayWhy(mode);
    if (!why) go();
    else if (why === 'busy') await ask('보내는 중입니다. 다 보낼 때까지 잠시 기다려 주세요.', '확인', { cancelText: '닫기' });
    else if (await askStay(ask, mode)) go();
  };

  // 회람 확인 탭은 선생님 목록 읽기와 따로(회람 화면이 스스로 읽음)
  const tabs = (
    <FeaturePivot
      feature="chat"
      selected={mode}
      onSelect={(k) => {
        if (k !== mode) leaveMode(() => setMode(k as Mode)).catch(() => undefined);
      }}
      show={show}
      icons={{ bulk: 'Group', direct: 'Chat', circular: 'Megaphone', poll: 'PollResults' }}
      headersOnly
    />
  );

  if (mode === 'circular' && show.circular)
    return (
      <div>
        <FeatureTitle feature="chat" icon="💬" name="선생님께 채팅 보내기" />
        <FeatureIntro feature="chat" />
        {tabs}
        {circ.state === 'paused' ? (
          <SubPaused name={circName} note={circ.note} />
        ) : (
          <>
            {circ.adminView && <SubAdminNote name={circName} view={circ.adminView} />}
            <CircularView data={data} graph={graph} config={props.config} appName={props.appName || ''} appLink={props.appLink} openId={circOpen.current} embedded />
          </>
        )}
        {confirmEl}
      </div>
    );

  if (loadErr)
    return (
      <MessageBar messageBarType={MessageBarType.error} isMultiline>
        {loadErr} <Link onClick={load}>다시 시도</Link>
      </MessageBar>
    );
  if (!teachers) return <Spinner size={SpinnerSize.large} label="선생님 목록을 불러오는 중..." />;

  const byId: { [id: string]: ITeacher } = {};
  teachers.forEach((t) => (byId[t.id] = t));
  const busy = phase === 'sending';
  const sel = selected.filter((id) => byId[id] && id !== myId);

  const toggle = (id: string, on?: boolean): void => {
    if (id === myId || busy) return;
    setSelected((s) => {
      const has = s.indexOf(id) >= 0;
      const want = on === undefined ? !has : on;
      if (want && !has) return s.concat(id);
      if (!want && has) return s.filter((x) => x !== id);
      return s;
    });
  };

  const addFiles = (list: FileList | File[] | null): void => {
    if (!list) return;
    const arr = Array.prototype.slice.call(list) as File[];
    setFiles((f) => f.concat(arr.filter((x) => !f.some((y) => y.name === x.name && y.size === x.size))));
    uploaded.current = undefined;
  };

  const insertName = (): void => {
    if (editor.current) editor.current.insertText('{이름}');
  };

  const saveGroup = (): void => {
    const name = (saveName || '').trim();
    if (!name || !sel.length) return;
    const next = saved.filter((g) => g.name !== name).concat({ name, ids: sel });
    setSaved(next);
    storeSavedGroups(myId, next);
    setSaveName(undefined);
  };
  const removeSaved = async (name: string): Promise<void> => {
    if (!(await ask(`저장한 묶음 '${name}'을(를) 지웁니다.`, '지우기'))) return;
    const next = saved.filter((g) => g.name !== name);
    setSaved(next);
    storeSavedGroups(myId, next);
  };

  /** 첨부 파일을 내 OneDrive에 올리고 받는 분들께 공유 */
  const prepareFiles = async (targets: ITeacher[]): Promise<IChatAttachment[]> => {
    if (!files.length) return [];
    const key = files.map((f) => `${f.name}|${f.size}`).join('/');
    const driveId = await graph.myDriveId();
    let att: IChatAttachment[];
    let items: { id: string }[];
    if (uploaded.current && uploaded.current.key === key) {
      att = uploaded.current.att;
      items = att.map((a) => ({ id: (a as IChatAttachment & { itemId: string }).itemId }));
    } else {
      att = [];
      items = [];
      for (let i = 0; i < files.length; i++) {
        const f = files[i];
        setStepText(`파일 올리는 중 (${i + 1}/${files.length}) ${f.name}`);
        const item = await graph.upload(driveId, `${CHAT_FOLDER}/${f.name}`, await f.arrayBuffer(), 'rename');
        const id = attachmentId(item.eTag);
        if (!id) throw new Error(`${f.name}: 첨부 정보를 만들지 못했습니다.`);
        att.push({ id, url: item.webUrl, name: item.name, itemId: item.id } as IChatAttachment);
        items.push({ id: item.id });
      }
      uploaded.current = { key, att };
    }
    setStepText('받는 선생님들께 파일 공유하는 중...');
    for (const it of items) await graph.shareWith(driveId, it.id, targets.map((t) => t.email));
    return att.map((a) => ({ id: a.id, url: a.url, name: a.name }));
  };

  const send = async (ids: string[]): Promise<void> => {
    const targets = ids.map((id) => byId[id]).filter((t) => t && t.id !== myId);
    const body = editor.current ? editor.current.getHtml() : html;
    if (!targets.length) return;
    if (!body && !images.length && !files.length) {
      // 편집기가 다시 그려져 내용이 빈 경우 등: 말없이 끝내지 않는다(M-12)
      setSendErr('보낼 내용이 없습니다. 메시지를 쓰거나 파일·그림을 붙여 주세요.');
      return;
    }
    // {이름}을 바꾸면 글이 길어지므로 가장 긴 이름으로 바꾼 글로 잰다
    const tooBig = chatSizeProblem(personalizeHtml(body, longestName(targets.map((t) => t.name))), images, files);
    if (tooBig) {
      setSendErr(tooBig);
      return;
    }
    const maybe = targets.filter((t) => status[t.id] && status[t.id].maybe);
    const mins = Math.round((targets.length * SEC_PER_PERSON) / 60);
    // 첫 줄 = 무엇을 하는지(되돌릴 수 없음 포함), 다음 줄부터 참고·경고를 '• '로 한 줄씩
    const askNotes = [
      maybe.length
        ? `⚠ ${maybe.map((t) => t.name).join(', ')} 선생님은 지난번에 응답이 끊겨 이미 받았을 수 있습니다. Teams 채팅에서 확인한 뒤 보내 주세요(두 번 갈 수 있음).`
        : '',
      files.length ? `파일 ${files.length}개를 함께 보냅니다.` : '',
      importance === 'urgent' ? '긴급 메시지라 받는 선생님께 20분 동안 2분마다 다시 알림이 갑니다.' : importance === 'high' ? '중요 메시지로 보냅니다.' : '',
      mins >= 1 ? `약 ${mins}분 걸립니다. 다 보낼 때까지 창을 닫지 말아 주세요.` : ''
    ].filter(Boolean);
    const ok = await ask(
      [`${targets.length}명의 선생님께 각각 1:1 채팅으로 보냅니다. 보낸 채팅은 되돌릴 수 없습니다.`, ...askNotes.map((n) => `• ${n}`)].join('\n'),
      maybe.length ? '그래도 보내기' : '보내기'
    );
    if (!ok) return;
    stopRef.current = false;
    /** 다시 보내기 전 상태: 다시 보내지 못했을 때 이미 받은 분·'이미 받았을 수 있음' 표시를 잃지 않게 */
    const before = status;
    const wasMaybe = (id: string): boolean => !!(before[id] && before[id].maybe);
    const again = Object.keys(before).length > 0;
    setPhase('sending');
    setSendErr(undefined);
    setStatus((s) => {
      const n = { ...s };
      targets.forEach((t) => (n[t.id] = { state: 'wait' }));
      return n;
    });
    let att: IChatAttachment[] = [];
    try {
      att = await prepareFiles(targets);
    } catch (e) {
      setSendErr(`${again ? '파일을 공유하지 못해 다시 보내지 않았습니다' : '파일을 올리지 못해 보내지 않았습니다'}: ${friendlyError(e)}`);
      // 올려 둔 파일이 OneDrive에서 지워졌으면 다음에는 새로 올린다
      if (isStatus(e, 404)) uploaded.current = undefined;
      // 이번에 보내려던 분만 앞 상태로. 이미 받은 분은 ✅ 그대로라 다시 보내기 대상이 되지 않는다
      setStatus((s) => {
        const n = { ...s };
        targets.forEach((t) => {
          if (before[t.id]) n[t.id] = before[t.id];
          else delete n[t.id];
        });
        return n;
      });
      setStepText('');
      setPhase(again ? 'done' : 'edit');
      return;
    }
    let okCount = 0;
    let downgraded = false;
    let throttled = 0;
    let stopped: 'user' | 'busy' | undefined;
    for (let i = 0; i < targets.length; i++) {
      const t = targets[i];
      if (stopRef.current || throttled >= THROTTLE_STOP) {
        stopped = stopRef.current ? 'user' : 'busy';
        const rest = targets.slice(i);
        setStatus((s) => {
          const n = { ...s };
          // 지난번에 이미 받았을 수 있는 분은 그 표시를 남긴다(다음에 묻지 않고 다시 보내지 않게)
          rest.forEach((x) => (n[x.id] = wasMaybe(x.id) ? before[x.id] : { state: 'skip', error: '보내지 않음' }));
          return n;
        });
        break;
      }
      setStepText(`보내는 중 (${i + 1}/${targets.length}) ${t.name} 선생님`);
      setStatus((s) => ({ ...s, [t.id]: { state: 'sending' } }));
      let stage: 'chat' | 'send' = 'chat';
      try {
        const chatId = await graph.oneOnOneChat(myId, t.id);
        stage = 'send';
        const sentAs = await postChatMessage(graph, chatId, personalizeHtml(body, t.name), att, importance, images);
        if (sentAs !== importance) downgraded = true;
        okCount++;
        throttled = 0;
        setStatus((s) => ({ ...s, [t.id]: { state: 'ok' } }));
      } catch (e) {
        throttled = isStatus(e, 429) || isStatus(e, 503) ? throttled + 1 : 0;
        const maybeSent = stage === 'send' && mayHaveArrived(e);
        setStatus((s) => ({ ...s, [t.id]: { state: 'fail', error: chatFailText(e, stage), maybe: maybeSent || wasMaybe(t.id) } }));
      }
    }
    // 관리자 기록에는 본문을 남기지 않는다(M-38)
    audit('chat', '채팅 보냄', okCount, `${text.trim().length}자`);
    const notes: string[] = [];
    if (downgraded) notes.push('긴급으로는 보낼 수 없어 중요 메시지로 보냈습니다.');
    if (stopped === 'busy') notes.push('요청이 많아 Microsoft 서버가 잠시 쉬어 가라고 해서 남은 분께는 보내지 않았습니다. 1~2분 뒤 아래 단추로 다시 보내 주세요.');
    if (notes.length) setSendErr(notes.join(' '));
    setStepText('');
    setPhase('done');
  };

  const sentIds = Object.keys(status);
  const okIds = sentIds.filter((id) => status[id].state === 'ok');
  const failIds = sentIds.filter((id) => status[id].state === 'fail');
  const skipIds = sentIds.filter((id) => status[id].state === 'skip');
  const maybeIds = failIds.filter((id) => status[id].maybe);
  /** 확실히 못 받은 분(중단해 안 보낸 분 포함) */
  const sureIds = failIds.filter((id) => !status[id].maybe).concat(skipIds);
  const doneCount = okIds.length + failIds.length + skipIds.length;

  const reset = (): void => {
    setPhase('edit');
    setStatus({});
    setText('');
    setHtml('');
    setImportance('normal');
    if (editor.current) editor.current.clear();
    setFiles([]);
    setImages([]);
    uploaded.current = undefined;
    setSendErr(undefined);
  };

  const preview = sel.length ? byId[sel[0]] : undefined;
  const targetsOf = (): ITeacher[] => sel.map((id) => byId[id]).filter((t) => !!t);

  /** 입력 칸 메시지의 크기 문제(투표·모임을 만들기 전에 확인) */
  const messageProblem = (): string | undefined =>
    chatSizeProblem(personalizeHtml(editor.current ? editor.current.getHtml() : html, longestName(targetsOf().map((t) => t.name))), images, files);

  /**
   * 고른 선생님마다 1:1 채팅으로 post를 보낸다. withMessage면 입력 칸의 메시지·파일을 먼저 보내고 칸을 비운다.
   * 아무에게도 보내기 전(크기·파일 올리기)에만 예외를 던지고, 보내다 실패한 분은 fail·retry로 돌려준다
   */
  const sendEach = async (post: (chatId: string, name: string) => Promise<void>, what: string, onStep: (s: string) => void, withMessage: boolean): Promise<INotifyResult> => {
    const list = targetsOf();
    const body = withMessage && editor.current ? editor.current.getHtml() : '';
    const imgs = withMessage ? images : [];
    const imp = importance;
    const memo = `${text.trim().length}자`;
    if (withMessage) {
      const tooBig = chatSizeProblem(personalizeHtml(body, longestName(list.map((t) => t.name))), imgs, files);
      if (tooBig) throw new Error(tooBig);
    }
    let att: IChatAttachment[] = [];
    if (withMessage && files.length) {
      onStep('파일 올리는 중...');
      att = await prepareFiles(list);
    }
    const withMsg = !!body || att.length > 0 || imgs.length > 0;
    /** maybe = 앞서 응답이 끊겨 이미 받았을 수 있음(다시 보내기가 또 실패해도 표시를 남긴다) */
    type Job = { t: ITeacher; needMsg: boolean; maybe?: boolean };
    const run = async (jobs: Job[]): Promise<INotifyResult> => {
      const fail: string[] = [];
      const maybe: string[] = [];
      const again: Job[] = [];
      let ok = 0;
      let msgs = 0;
      for (let i = 0; i < jobs.length; i++) {
        const t = jobs[i].t;
        let needMsg = jobs[i].needMsg;
        onStep(`${needMsg ? '메시지와 ' : ''}${what} 보내는 중 (${i + 1}/${jobs.length}) ${t.name}`);
        let stage: 'chat' | 'send' = 'chat';
        try {
          const chatId = await graph.oneOnOneChat(myId, t.id);
          stage = 'send';
          if (needMsg) {
            await postChatMessage(graph, chatId, personalizeHtml(body, t.name), att, imp, imgs);
            needMsg = false;
            msgs++;
          }
          await post(chatId, t.name);
          ok++;
        } catch (e) {
          fail.push(`${t.name}(${chatFailText(e, stage)})`);
          const unsure = !!jobs[i].maybe || (stage === 'send' && mayHaveArrived(e));
          if (unsure) maybe.push(t.name);
          again.push({ t, needMsg, maybe: unsure });
        }
      }
      if (msgs) audit('chat', '채팅 보냄', msgs, memo);
      return { ok, fail, maybe, retry: again.length ? () => run(again) : undefined };
    };
    const r = await run(list.map((t) => ({ t, needMsg: withMsg })));
    if (withMessage) {
      // 보낸 메시지는 입력 칸에서 지운다(받는 선생님 고른 것은 그대로). 못 보낸 분께 다시 보낼 내용은 retry가 기억한다
      if (editor.current) editor.current.clear();
      setText('');
      setHtml('');
      setImportance('normal');
      setFiles([]);
      setImages([]);
      uploaded.current = undefined;
    }
    return r;
  };
  /** 모임 안내: 고른 선생님마다 1:1 채팅으로. withMessage면 입력 칸의 메시지·파일을 먼저 보낸다 */
  const notifyEach = (make: (name: string) => string, onStep: (s: string) => void, withMessage: boolean): Promise<INotifyResult> =>
    sendEach((chatId, name) => postChatMessage(graph, chatId, make(name), []).then(() => undefined), '모임 안내', onStep, withMessage);
  /** 투표 카드: 고른 선생님마다 1:1 채팅으로. withMessage면 입력 칸의 메시지·파일을 먼저 보낸다 */
  const deliverEach = (card: Record<string, unknown>, cardHtml: string, onStep: (s: string) => void, withMessage: boolean): Promise<INotifyResult> =>
    sendEach((chatId) => postCardMessage(graph, chatId, card, cardHtml).then(() => undefined), '투표', onStep, withMessage);
  const showPoll = (id: string): void => {
    setSheet(undefined);
    setPollOpen(id);
    setMode('poll');
  };

  if (mode === 'direct')
    return (
      <div>
        <FeatureTitle feature="chat" icon="💬" name="선생님께 채팅 보내기" />
        <FeatureIntro feature="chat" />
        {tabs}
        <Guide id="chatDirect" />
        <DirectChatView graph={graph} data={data} config={props.config} appLink={props.appLink} teachers={teachers} onOpenPoll={(id) => leaveMode(() => showPoll(id)).catch(() => undefined)} />
        {confirmEl}
      </div>
    );

  if (mode === 'poll')
    return (
      <div>
        <FeatureTitle feature="chat" icon="💬" name="선생님께 채팅 보내기" />
        <FeatureIntro feature="chat" />
        {tabs}
        <Guide id="chatPoll" />
        <PollView graph={graph} data={data} config={props.config} appLink={props.appLink} openId={pollOpen} />
      </div>
    );

  return (
    <div>
      <FeatureTitle feature="chat" icon="💬" name="선생님께 채팅 보내기" />
        <FeatureIntro feature="chat" />
      {tabs}
      <Guide id="chat" />

      <div className={styles.chatSplit}>
        {/* ---------------- 받는 사람 ---------------- */}
        <RecipientPicker
          teachers={teachers}
          homerooms={data.homerooms}
          myId={myId}
          selected={selected}
          onChange={setSelected}
          busy={busy}
          saved={saved}
          onRemoveSaved={removeSaved}
          canSave
          showSubjects
          subjects={subjects}
          deptGroups={data.settings.deptGroups}
          title={
            <>
              <span className={styles.badge}>1</span> 받는 선생님 고르기
            </>
          }
        />

        {/* ---------------- 내용 ---------------- */}
        <div className={styles.composePanel}>
          <div className={styles.panelTitle}>
            <span className={styles.badge}>2</span> 받는 사람 <b>{sel.length}명</b>
            <span className={styles.spacer} />
            {sel.length > 0 && phase === 'edit' && (
              <>
                <button type="button" className={styles.pillBtn} onClick={() => setSaveName('')}>
                  📌 묶음으로 저장
                </button>
                <button type="button" className={styles.pillBtn} onClick={() => setSelected([])}>
                  ✕ 모두 비우기
                </button>
              </>
            )}
          </div>
          {sel.length === 0 ? (
            <p className={styles.muted}>왼쪽에서 선생님을 골라 주세요.</p>
          ) : (
            <div className={styles.selChips}>
              {sel.map((id) => {
                const st = status[id];
                return (
                  <span key={id} className={`${styles.selChip} ${st ? styles[`st_${st.state}`] : ''}`} title={st?.error || byId[id].dept}>
                    {st?.state === 'ok' ? '✅ ' : st?.state === 'fail' ? (st.maybe ? '❔ ' : '❌ ') : st?.state === 'sending' ? '⏳ ' : st?.state === 'skip' ? '⏸ ' : ''}
                    {byId[id].name}
                    {phase === 'edit' && (
                      <button type="button" onClick={() => toggle(id, false)} aria-label={`${byId[id].name} 빼기`}>
                        ✕
                      </button>
                    )}
                  </span>
                );
              })}
            </div>
          )}

          <div className={styles.panelTitle} style={{ marginTop: 14 }}>
            <span className={styles.badge}>3</span> 보낼 내용
          </div>
          <ChatEditor
            ref={editor}
            minHeight={130}
            placeholder={'예: {이름} 선생님, 내일 협의회 자료 보내 드립니다. 미리 읽어 봐 주세요.'}
            disabled={phase !== 'edit'}
            initialHtml={html}
            onChange={(x) => {
              setText(x.text);
              setHtml(x.html);
            }}
            onFiles={addFiles}
            importance={importance}
            onImportance={setImportance}
            images={images}
            onImages={(list) =>
              Promise.all(list.map((f, i) => prepareImage(f, images.length + i + 1)))
                .then((x) => setImages((cur) => cur.concat(x)))
                .catch((e) => setSendErr(`그림을 붙이지 못했습니다: ${friendlyError(e)}`))
            }
            onRemoveImage={(k) => setImages((x) => x.filter((im) => im.key !== k))}
            tools={
              <>
                <button
                  type="button"
                  className={styles.ceBtn}
                  title="고른 선생님들과 Teams 모임 예약"
                  aria-label="모임 예약"
                  disabled={phase !== 'edit' || !sel.length}
                  onClick={() => setSheet('meet')}
                >
                  📅
                </button>
                <button
                  type="button"
                  className={styles.ceBtn}
                  title="고른 선생님들께 투표 보내기"
                  aria-label="투표 만들기"
                  disabled={phase !== 'edit' || !sel.length}
                  onClick={() => setSheet('poll')}
                >
                  📊
                </button>
                <button
                  type="button"
                  className={styles.ceBtn}
                  style={{ width: 'auto', padding: '0 8px', fontSize: 13 }}
                  title="받는 선생님 이름으로 바뀝니다"
                  disabled={phase !== 'edit'}
                  onMouseDown={(e) => e.preventDefault()}
                  onClick={insertName}
                >
                  ＋ {'{이름}'} 넣기
                </button>
              </>
            }
          />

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
            📎 파일을 끌어다 놓거나 눌러서 골라 주세요(선택)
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
                    <button
                      type="button"
                      onClick={() => {
                        setFiles(files.filter((x) => x !== f));
                        uploaded.current = undefined;
                      }}
                      aria-label={`${f.name} 빼기`}
                    >
                      ✕
                    </button>
                  )}
                </span>
              ))}
            </div>
          )}

          {preview && (html || images.length > 0) && (
            <>
              <div className={styles.muted} style={{ marginTop: 12 }}>
                미리보기 ({preview.name} 선생님이 받는 모습)
              </div>
              <div className={styles.chatBubble}>
                <div className={styles.chatFrom}>
                  <span className={styles.avatar}>{shortName(data.me.displayName).slice(0, 1)}</span>
                  {shortName(data.me.displayName)} → {preview.name}
                </div>
                {importance !== 'normal' && <div className={styles.ceImpTag}>{importance === 'urgent' ? '🔔 긴급!' : '❗ 중요!'}</div>}
                <div className={styles.chatPreviewBody} dangerouslySetInnerHTML={{ __html: safeChatHtml(personalizeHtml(html, preview.name)) }} />
                {images.map((im) => (
                  <img key={im.key} src={im.url} alt={im.name} className={styles.chatPreviewImg} />
                ))}
                {files.map((f) => (
                  <div key={f.name} className={styles.attPreview}>
                    📄 {f.name}
                  </div>
                ))}
              </div>
            </>
          )}

          {sendErr && (
            <MessageBar messageBarType={MessageBarType.error} isMultiline styles={{ root: { marginTop: 10 } }}>
              {sendErr}
            </MessageBar>
          )}

          {phase === 'sending' && (
            <>
              <ProgressIndicator
                label={stepText || '준비 중...'}
                percentComplete={sentIds.length ? doneCount / sentIds.length : undefined}
                styles={{ root: { marginTop: 12 } }}
              />
              <DefaultButton text="그만 보내기" onClick={() => {
                  stopRef.current = true;
                }} styles={{ root: { marginTop: 6 } }} />
            </>
          )}

          {phase === 'done' && (
            <MessageBar
              messageBarType={failIds.length ? MessageBarType.warning : MessageBarType.success}
              isMultiline
              styles={{ root: { marginTop: 12 } }}
            >
              {okIds.length}명께 보냈습니다.
              {/* 응답이 끊긴 분(갔을 수 있음)은 아래 ⚠ 한 문장으로만 알린다(같은 분을 두 번 다르게 말하지 않기) */}
              {failIds.length - maybeIds.length > 0 && (
                <>
                  {' '}
                  {failIds.length - maybeIds.length}명은 보내지 못했습니다:{' '}
                  {groupFails(failIds.filter((id) => !status[id].maybe).map((id) => ({ name: byId[id].name, error: status[id].error || '' })))}
                </>
              )}
              {skipIds.length > 0 && ` ${skipIds.length}명께는 아직 보내지 않았습니다.`}
              {maybeIds.length > 0 && (
                <>
                  <br />⚠ {maybeIds.map((id) => byId[id].name).join(', ')} 선생님은 응답이 끊겨 이미 받았을 수 있습니다. Teams 채팅에서 확인한 뒤 보내 주세요.
                </>
              )}
            </MessageBar>
          )}

          <div className={styles.composeSend}>
            {phase === 'edit' && (
              <PrimaryButton
                iconProps={{ iconName: 'Send' }}
                text={sel.length ? `${sel.length}명께 보내기` : '보내기'}
                disabled={!sel.length || (!html && !images.length && !files.length)}
                onClick={() => send(sel)}
              />
            )}
            {phase === 'done' && sureIds.length > 0 && (
              <PrimaryButton iconProps={{ iconName: 'Refresh' }} text={`못 받은 ${sureIds.length}명께 다시 보내기`} onClick={() => send(sureIds)} />
            )}
            {phase === 'done' && maybeIds.length > 0 && (
              <DefaultButton iconProps={{ iconName: 'Refresh' }} text={`확인이 필요한 ${maybeIds.length}명께 보내기`} onClick={() => send(maybeIds)} />
            )}
            {phase === 'done' && <DefaultButton text="새 메시지 쓰기" onClick={reset} />}
          </div>
        </div>
      </div>

      <Dialog
        hidden={saveName === undefined}
        onDismiss={() => setSaveName(undefined)}
        dialogContentProps={{ type: DialogType.normal, title: '받는 사람 묶음 저장', subText: `지금 고른 ${sel.length}명을 묶음으로 저장합니다. 받는 선생님 고르기 › 저장한 묶음 탭에 나옵니다(나에게만 보임).` }}
      >
        <TextField
          label="묶음 이름"
          placeholder="예: 학년 협의회, 독서 행사 담당"
          value={saveName || ''}
          onChange={(_, v) => setSaveName(v || '')}
          onKeyDown={(e) => e.key === 'Enter' && saveGroup()}
          autoFocus
        />
        <DialogFooter>
          <PrimaryButton text="저장" disabled={!(saveName || '').trim()} onClick={saveGroup} />
          <DefaultButton text="취소" onClick={() => setSaveName(undefined)} />
        </DialogFooter>
      </Dialog>
      {sheet === 'meet' && (
        <MeetingSheet
          graph={graph}
          data={data}
          config={props.config}
          attendees={targetsOf()}
          message={html}
          fileCount={files.length + images.length}
          notify={notifyEach}
          messageProblem={messageProblem}
          onClose={() => setSheet(undefined)}
        />
      )}
      {sheet === 'poll' && (
        <PollSheet
          graph={graph}
          data={data}
          appLink={props.appLink}
          targets={targetsOf()}
          message={html}
          fileCount={files.length + images.length}
          deliver={deliverEach}
          messageProblem={messageProblem}
          onClose={() => setSheet(undefined)}
          onShow={showPoll}
        />
      )}
      {confirmEl}
    </div>
  );
}
