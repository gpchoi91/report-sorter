import * as React from 'react';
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
import { ChatImportance, Graph, IChatAttachment, isStatus, postCardMessage, postChatMessage } from '../services/graph';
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
import { loadSchedule } from '../services/scheduleSource';
import { ISubjectGroup, subjectTree, subjectTreeFromSetting } from '../services/subjects';
import { IScheduleGrid } from '../services/schedule';
import { FeatureIntro, FeaturePivot, Guide, useFirstTab, FeatureTitle } from './Guide';
import { audit } from '../services/audit';
import { useConfirm } from './Confirm';
import { DirectChatView } from './DirectChatView';
import { ChatEditor, IChatEditorHandle } from './ChatEditor';
import { personalizeHtml, safeChatHtml } from './safeHtml';
import { INotifyResult, MeetingSheet } from './MeetingSheet';
import { PollSheet } from './PollSheet';
import { PollView } from './PollView';
import { IChatImage, prepareImage } from '../services/chatImage';

interface IProps {
  data: IAppData;
  graph: Graph;
  config: IAppConfig;
  appLink?: string;
  /** 채팅의 '투표하기'로 열었을 때 그 투표 번호 */
  openPoll?: string;
}

type Mode = 'bulk' | 'direct' | 'poll';

type Status = { state: 'wait' | 'sending' | 'ok' | 'fail'; error?: string };

const CHAT_FOLDER = 'Microsoft Teams 채팅 파일';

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
  const [grid, setGrid] = React.useState<IScheduleGrid | null>();
  React.useEffect(() => {
    let live = true;
    loadSchedule(graph, props.config, data)
      .then((x) => live && setGrid(x.teacher || null))
      .catch(() => live && setGrid(null));
    return () => {
      live = false;
    };
  }, [graph]);
  const subjects = React.useMemo<{ groups: ISubjectGroup[]; missing: string[]; admin?: boolean } | null | undefined>(
    () => {
      if (!teachers) return undefined;
      const set = data.settings.subjectGroups;
      if (set && set.length) return subjectTreeFromSetting(set, teachers);
      return grid === undefined ? undefined : grid === null ? null : subjectTree(grid, teachers);
    },
    [grid, teachers, data.settings.subjectGroups]
  );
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
  const [stepText, setStepText] = React.useState('');
  const [sendErr, setSendErr] = React.useState<string | undefined>();
  const uploaded = React.useRef<{ key: string; att: IChatAttachment[] } | undefined>();
  const [ask, confirmEl] = useConfirm();
  const firstMode = useFirstTab('chat') as Mode;
  const [mode, setMode] = React.useState<Mode>(props.openPoll ? 'poll' : firstMode);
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
            : (e as Error).message
        )
      );
  }, [graph, data.me, props.config.teacherGroupMail, data.settings.teacherSource]);
  React.useEffect(load, [load]);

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
    if (!(await ask(`저장한 묶음 '${name}'을(를) 지울까요?`, '지우기'))) return;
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
    if (!targets.length || (!body && !images.length)) return;
    const ok = await ask(
      `${targets.length}명의 선생님께 각각 1:1 채팅으로 보냅니다.${files.length ? ` 파일 ${files.length}개를 함께 보냅니다.` : ''}${
        importance === 'urgent' ? ' 긴급 메시지라 받는 선생님께 20분 동안 2분마다 다시 알림이 갑니다.' : importance === 'high' ? ' 중요 메시지로 보냅니다.' : ''
      } 보낸 채팅은 되돌릴 수 없습니다.`,
      `${targets.length}명에게 보내기`
    );
    if (!ok) return;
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
      setSendErr(`파일을 올리지 못해 보내지 않았습니다: ${(e as Error).message}`);
      setPhase('edit');
      setStatus({});
      return;
    }
    let okCount = 0;
    let downgraded = false;
    for (let i = 0; i < targets.length; i++) {
      const t = targets[i];
      setStepText(`보내는 중 (${i + 1}/${targets.length}) ${t.name} 선생님`);
      setStatus((s) => ({ ...s, [t.id]: { state: 'sending' } }));
      try {
        const sentAs = await graph.sendOneOnOne(myId, t.id, personalizeHtml(body, t.name), att, importance, images);
        if (sentAs !== importance) downgraded = true;
        okCount++;
        setStatus((s) => ({ ...s, [t.id]: { state: 'ok' } }));
      } catch (e) {
        setStatus((s) => ({ ...s, [t.id]: { state: 'fail', error: (e as Error).message } }));
      }
    }
    audit('chat', '채팅 보냄', okCount, text.trim().slice(0, 40));
    if (downgraded) setSendErr('긴급으로는 보낼 수 없어 중요 메시지로 보냈습니다.');
    setStepText('');
    setPhase('done');
  };

  const sentIds = Object.keys(status);
  const okIds = sentIds.filter((id) => status[id].state === 'ok');
  const failIds = sentIds.filter((id) => status[id].state === 'fail');
  const doneCount = okIds.length + failIds.length;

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
  };

  const preview = sel.length ? byId[sel[0]] : undefined;
  const targetsOf = (): ITeacher[] => sel.map((id) => byId[id]).filter((t) => !!t);

  /** 고른 선생님마다 1:1 채팅으로 post를 보낸다. withMessage면 입력 칸의 메시지·파일을 먼저 보내고 칸을 비운다 */
  const sendEach = async (post: (chatId: string, name: string) => Promise<void>, what: string, onStep: (s: string) => void, withMessage: boolean): Promise<INotifyResult> => {
    const list = targetsOf();
    const fail: string[] = [];
    const body = withMessage && editor.current ? editor.current.getHtml() : '';
    let att: IChatAttachment[] = [];
    if (withMessage && files.length) {
      onStep('파일 올리는 중...');
      att = await prepareFiles(list);
    }
    const withMsg = !!body || att.length > 0 || (withMessage && images.length > 0);
    for (let i = 0; i < list.length; i++) {
      onStep(`${withMsg ? '메시지와 ' : ''}${what} 보내는 중 (${i + 1}/${list.length}) ${list[i].name}`);
      try {
        const chatId = await graph.oneOnOneChat(myId, list[i].id);
        if (withMsg) await postChatMessage(graph, chatId, personalizeHtml(body, list[i].name), att, importance, images);
        await post(chatId, list[i].name);
      } catch (e) {
        fail.push(`${list[i].name}(${(e as Error).message})`);
      }
    }
    if (withMsg) {
      audit('chat', '채팅 보냄', list.length - fail.length, text.trim().slice(0, 40));
      // 보낸 메시지는 입력 칸에서 지운다(받는 선생님 고른 것은 그대로)
      if (editor.current) editor.current.clear();
      setText('');
      setHtml('');
      setImportance('normal');
      setFiles([]);
      setImages([]);
      uploaded.current = undefined;
    }
    return { ok: list.length - fail.length, fail };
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

  const tabs = (
    <FeaturePivot feature="chat" selected={mode} onSelect={(k) => setMode(k as Mode)} icons={{ bulk: 'Group', direct: 'Chat', poll: 'PollResults' }} headersOnly />
  );

  if (mode === 'direct')
    return (
      <div>
        <FeatureTitle feature="chat" icon="💬" name="선생님께 채팅 보내기" />
        <FeatureIntro feature="chat" />
        {tabs}
        <Guide id="chatDirect" />
        <DirectChatView graph={graph} data={data} config={props.config} appLink={props.appLink} teachers={teachers} onOpenPoll={showPoll} />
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
                    {st?.state === 'ok' ? '✅ ' : st?.state === 'fail' ? '❌ ' : st?.state === 'sending' ? '⏳ ' : ''}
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
            onChange={(x) => {
              setText(x.text);
              setHtml(x.html);
            }}
            importance={importance}
            onImportance={setImportance}
            images={images}
            onImages={(list) =>
              Promise.all(list.map((f, i) => prepareImage(f, images.length + i + 1)))
                .then((x) => setImages((cur) => cur.concat(x)))
                .catch((e) => setSendErr(`그림을 붙이지 못했습니다: ${(e as Error).message}`))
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
            📎 파일을 끌어다 놓거나 눌러서 고르세요 (선택)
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
            <ProgressIndicator
              label={stepText || '준비 중...'}
              percentComplete={sentIds.length ? doneCount / sentIds.length : undefined}
              styles={{ root: { marginTop: 12 } }}
            />
          )}

          {phase === 'done' && (
            <MessageBar
              messageBarType={failIds.length ? MessageBarType.warning : MessageBarType.success}
              isMultiline
              styles={{ root: { marginTop: 12 } }}
            >
              {okIds.length}명에게 보냈습니다.
              {failIds.length > 0 && (
                <>
                  {' '}
                  {failIds.length}명은 보내지 못했습니다: {failIds.map((id) => `${byId[id].name}(${status[id].error})`).join(', ')}
                </>
              )}
            </MessageBar>
          )}

          <div className={styles.composeSend}>
            {phase === 'edit' && (
              <PrimaryButton
                iconProps={{ iconName: 'Send' }}
                text={sel.length ? `${sel.length}명에게 보내기` : '보내기'}
                disabled={!sel.length || (!html && !images.length)}
                onClick={() => send(sel)}
              />
            )}
            {phase === 'done' && failIds.length > 0 && (
              <PrimaryButton iconProps={{ iconName: 'Refresh' }} text={`실패한 ${failIds.length}명에게 다시 보내기`} onClick={() => send(failIds)} />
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
          onClose={() => setSheet(undefined)}
          onShow={showPoll}
        />
      )}
      {confirmEl}
    </div>
  );
}
