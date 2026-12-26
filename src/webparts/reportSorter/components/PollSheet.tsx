import * as React from 'react';
import { Checkbox, DefaultButton, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { Sheet, useSheetClose } from './Sheet';
import { safeChatHtml } from './safeHtml';
import { INotifyResult, RetryFailed } from './MeetingSheet';
import { useLeaveWarning } from './useLeaveWarning';
import { IAppData } from '../services/config';
import { Graph, friendlyError } from '../services/graph';
import { ITeacher } from '../services/teachers';
import { shortName } from '../services/classify';
import { isoDate } from '../services/dates';
import { featureLink } from '../services/enrollment';
import { audit } from '../services/audit';
import { IPoll, IPollDraft, MAX_OPTIONS, MAX_OPTION_LEN, MAX_QUESTION, PollStore, cleanOptions, draftProblem, makePoll, pollCard, pollHtml } from '../services/poll';

interface IProps {
  graph: Graph;
  data: IAppData;
  appLink?: string;
  targets: ITeacher[];
  /** 카드(안 되면 글)를 받는 분들께 보낸다. withMessage면 입력 칸의 메시지(·파일)를 먼저 보낸다 */
  deliver: (card: Record<string, unknown>, html: string, onStep: (s: string) => void, withMessage: boolean) => Promise<INotifyResult>;
  /** 입력 칸에 써 둔 메시지(HTML). 있으면 '함께 보내기'를 고를 수 있다 */
  message?: string;
  /** 입력 칸에 붙인 파일 수 */
  fileCount?: number;
  /** 입력 칸 메시지를 함께 보낼 때 크기 문제(있으면 투표를 만들기 전에 막는다) */
  messageProblem?: () => string | undefined;
  onClose: () => void;
  /** 보낸 뒤 '결과 보기' */
  onShow?: (id: string) => void;
}

export function PollSheet(props: IProps): React.ReactElement {
  const { data, targets } = props;
  const myEmail = (data.me.mail || data.me.userPrincipalName || '').toLowerCase();
  const [d, setD] = React.useState<IPollDraft>({
    question: '',
    options: ['', ''],
    multi: false,
    anonymous: false,
    showResults: true,
    includeMe: true
  });
  const [useDue, setUseDue] = React.useState(false);
  const hasMessage = !!props.message || !!props.fileCount;
  const [withMessage, setWithMessage] = React.useState(true);
  const [phase, setPhase] = React.useState<'edit' | 'sending' | 'done'>('edit');
  useLeaveWarning(phase === 'sending');
  const [retrying, setRetrying] = React.useState(false);
  const [step, setStep] = React.useState('');
  const [err, setErr] = React.useState<string>();
  const [done, setDone] = React.useState<{ poll: IPoll; sent: INotifyResult }>();
  const boxRef = React.useRef<HTMLDivElement>(null);
  const focusNext = React.useRef<number>();
  const focusOpt = (i: number): void => {
    const el = boxRef.current && (boxRef.current.querySelector(`input[aria-label="항목 ${i + 1}"]`) as HTMLInputElement | null);
    if (el) el.focus();
  };

  React.useEffect(() => {
    if (focusNext.current === undefined) return;
    const i = focusNext.current;
    focusNext.current = undefined;
    focusOpt(i);
  });

  const set = (patch: Partial<IPollDraft>): void => setD((x) => ({ ...x, ...patch }));
  const setOpt = (i: number, v: string): void => setD((x) => ({ ...x, options: x.options.map((o, k) => (k === i ? v : o)) }));
  const addOpt = (): void => {
    if (d.options.length >= MAX_OPTIONS) return;
    focusNext.current = d.options.length;
    setD((x) => ({ ...x, options: x.options.concat('') }));
  };
  const delOpt = (i: number): void => setD((x) => ({ ...x, options: x.options.filter((_, k) => k !== i) }));

  const dueDefault = (): string => {
    const t = new Date();
    t.setDate(t.getDate() + 2);
    return isoDate(t);
  };
  const draft: IPollDraft = { ...d, due: useDue ? d.due || dueDefault() : undefined };
  const problem = draftProblem(draft) || (useDue && draft.due && draft.due < isoDate() ? '마감일이 이미 지났습니다.' : undefined);

  const send = async (): Promise<void> => {
    if (problem || phase !== 'edit') return;
    const msgProblem = hasMessage && withMessage && props.messageProblem ? props.messageProblem() : undefined;
    if (msgProblem) {
      setErr(msgProblem);
      return;
    }
    setErr(undefined);
    setPhase('sending');
    const store = new PollStore(props.graph, data.settingsLoc);
    let saved: IPoll | undefined;
    try {
      setStep('투표를 저장하는 중...');
      const poll = makePoll(
        draft,
        { id: data.me.id, name: shortName(data.me.displayName), email: myEmail },
        targets.map((t) => ({ id: t.id, name: t.name, email: t.email }))
      );
      await store.save(poll);
      saved = poll;
      const link = featureLink(props.appLink, `chat:poll:${poll.id}`);
      setStep('채팅으로 보내는 중...');
      // deliver는 아무에게도 보내기 전(크기·파일 올리기)에만 예외를 던진다
      const sent = await props.deliver(pollCard(poll, link), pollHtml(poll, link), setStep, hasMessage && withMessage);
      audit('chat', '투표 보냄', sent.ok, poll.question.slice(0, 40));
      setDone({ poll, sent });
      setPhase('done');
    } catch (e) {
      // 아무에게도 가지 않은 투표는 지운다(다시 만들면 '내가 만든 투표'에 같은 것이 둘 남지 않게)
      const removed = saved ? await store.remove(saved.id).then(() => true, () => false) : true;
      setErr(`보내지 못했습니다: ${friendlyError(e)}${saved && !removed ? " 만든 투표가 '내가 만든 투표'에 남아 있을 수 있으니 지워 주세요." : ''}`);
      setPhase('edit');
    } finally {
      setStep('');
    }
  };

  const opts = cleanOptions(d.options);
  const [close, closeEl] = useSheetClose(phase === 'edit' && (!!d.question.trim() || opts.length > 0), props.onClose);
  const footer =
    phase === 'done' && done ? (
      <>
        {props.onShow && (
          <PrimaryButton text={done.poll.to.some((x) => x.email.toLowerCase() === myEmail) ? '🗳️ 내 투표·결과 보기' : '📊 결과 보기'} disabled={retrying} onClick={() => props.onShow && props.onShow(done.poll.id)} />
        )}
        <DefaultButton text="닫기" disabled={retrying} onClick={props.onClose} />
      </>
    ) : (
      <>
        <PrimaryButton
          text={phase === 'sending' ? '보내는 중...' : targets.length > 1 ? `📊 ${targets.length}명께 보내기` : '📊 보내기'}
          disabled={!!problem || phase !== 'edit'}
          onClick={() => send()}
        />
        <DefaultButton text="취소" disabled={phase === 'sending'} onClick={close} />
      </>
    );

  return (
    <Sheet title="📊 투표 만들기" onClose={close} busy={phase === 'sending' || retrying} width={620} footer={footer}>
      {phase === 'done' && done ? (
        <>
        <MessageBar messageBarType={done.sent.fail.length ? MessageBarType.warning : MessageBarType.success} isMultiline>
          &lsquo;{done.poll.question}&rsquo; 투표를{hasMessage && withMessage ? ' 메시지와 함께' : ''} {done.sent.ok}명께 보냈습니다.
          {done.poll.to.some((x) => x.email.toLowerCase() === myEmail) && ' 선생님 투표는 아래 「내 투표·결과 보기」에서 해 주세요.'}
          {done.sent.fail.length > 0 && ` 보내지 못한 분: ${done.sent.fail.join(', ')}`} 결과는 <b>투표</b> 탭에서 봅니다.
        </MessageBar>
        <RetryFailed
          sent={done.sent}
          onDone={(sent) => {
            audit('chat', '투표 보냄', sent.ok - done.sent.ok, done.poll.question.slice(0, 40));
            setDone({ ...done, sent });
          }}
          onBusy={setRetrying}
        />
        </>
      ) : (
        <div>
          <p className={styles.muted} style={{ marginTop: 0 }}>
            받는 분: <b>{targets.map((t) => t.name).join(', ')}</b> ({targets.length}명) · 투표하는 분{' '}
            <b>{d.includeMe ? `${targets.length + 1}명(나 포함)` : `${targets.length}명`}</b>
            <br />
            받는 분은 채팅의 <b>투표하기</b> 단추를 누르면 이 앱이 열려 투표합니다.
          </p>
          <TextField label="질문" placeholder="예: 다음 협의회는 언제가 좋을까요?" value={d.question} onChange={(_, v) => set({ question: v || '' })} disabled={phase !== 'edit'} maxLength={MAX_QUESTION} autoFocus />
          <div className={styles.pollOpts} ref={boxRef}>
            <div className={styles.txLabel}>항목 ({opts.length}/{MAX_OPTIONS})</div>
            {d.options.map((o, i) => (
              <div key={i} className={styles.pollOptRow}>
                <span className={styles.pollNo}>{i + 1}</span>
                <TextField
                  placeholder={`항목 ${i + 1}`}
                  value={o}
                  onChange={(_, v) => setOpt(i, v || '')}
                  maxLength={MAX_OPTION_LEN}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter' && !e.nativeEvent.isComposing) {
                      e.preventDefault();
                      if (i === d.options.length - 1) addOpt();
                      else focusOpt(i + 1);
                    }
                  }}
                  disabled={phase !== 'edit'}
                  styles={{ root: { flex: 1 } }}
                  ariaLabel={`항목 ${i + 1}`}
                />
                <button
                  type="button"
                  className={styles.ceBtn}
                  aria-label={`항목 ${i + 1} 빼기`}
                  title="빼기"
                  disabled={phase !== 'edit' || d.options.length <= 2}
                  onClick={() => delOpt(i)}
                >
                  ✕
                </button>
              </div>
            ))}
            {d.options.length < MAX_OPTIONS && (
              <button type="button" className={styles.pillBtn} disabled={phase !== 'edit'} onClick={addOpt}>
                ＋ 항목 더하기
              </button>
            )}
          </div>
          <div className={styles.pollChecks}>
            <Checkbox label="여러 개 고를 수 있게" checked={d.multi} onChange={(_, v) => set({ multi: !!v })} disabled={phase !== 'edit'} />
            <Checkbox label="익명 (앱 화면에서만 이름 숨김)" checked={d.anonymous} onChange={(_, v) => set({ anonymous: !!v })} disabled={phase !== 'edit'} />
            {d.anonymous && (
              <div className={styles.muted}>
                앱 화면에는 누가 골랐는지 보이지 않지만, 응답은 선생님마다 파일로 저장되어 앱 설정 폴더를 열 수 있는 분(관리자 등)은 누가 무엇을 골랐는지 알 수 있습니다. 비밀 투표가
                꼭 필요하면 Forms를 써 주세요.
              </div>
            )}
            <Checkbox label="투표한 분께도 결과 보이기" checked={d.showResults} onChange={(_, v) => set({ showResults: !!v })} disabled={phase !== 'edit'} />
            <div>
              <Checkbox label="나도 투표하기" checked={d.includeMe} onChange={(_, v) => set({ includeMe: !!v })} disabled={phase !== 'edit'} />
              {d.includeMe && <div className={styles.muted} style={{ marginLeft: 28 }}>나에게는 채팅이 가지 않습니다. 보낸 뒤 투표 탭 › 받은 투표에서 투표해 주세요.</div>}
            </div>
            {hasMessage && (
              <div>
                <Checkbox
                  label={`입력 칸에 쓴 메시지${props.fileCount ? `·파일 ${props.fileCount}개` : ''}도 함께 보내기 (메시지 다음에 투표가 갑니다)`}
                  checked={withMessage}
                  onChange={(_, v) => setWithMessage(!!v)}
                  disabled={phase !== 'edit'}
                />
                {withMessage && props.message && (
                  <div className={`${styles.chatPreviewBody} ${styles.pollMsg}`} dangerouslySetInnerHTML={{ __html: safeChatHtml(props.message) }} />
                )}
              </div>
            )}
            <div className={styles.pollDue}>
              <Checkbox label="마감일" checked={useDue} onChange={(_, v) => setUseDue(!!v)} disabled={phase !== 'edit'} />
              {useDue && (
                <TextField type="date" value={draft.due} onChange={(_, v) => set({ due: v || '' })} disabled={phase !== 'edit'} styles={{ root: { width: 160 } }} ariaLabel="마감일" />
              )}
              {useDue && <span className={styles.muted}>그날까지 투표를 받습니다.</span>}
            </div>
          </div>
          {problem && (d.question.trim() || opts.length > 0) && <p className={styles.badText}>{problem}</p>}
          {err && (
            <MessageBar messageBarType={MessageBarType.error} isMultiline styles={{ root: { marginTop: 10 } }}>
              {err}
            </MessageBar>
          )}
          {step && <Spinner size={SpinnerSize.small} label={step} labelPosition="right" styles={{ root: { marginTop: 10, justifyContent: 'flex-start' } }} />}
          {d.question.trim() && opts.length > 0 && (
            <div className={styles.pollPreview}>
              <div className={styles.muted}>채팅에 보이는 모습</div>
              <div className={styles.pollCard}>
                <div className={styles.pollCardKind}>📊 투표</div>
                <b>{d.question.trim()}</b>
                <div className={styles.muted}>
                  {shortName(data.me.displayName)} 선생님 · {d.multi ? '여러 개 고르기' : '하나 고르기'}
                  {d.anonymous ? ' · 익명' : ''}
                </div>
                {opts.map((o, i) => (
                  <div key={i}>
                    {i + 1}. {o}
                  </div>
                ))}
                <span className={styles.pollCardBtn}>🗳️ 투표하기</span>
              </div>
            </div>
          )}
        </div>
      )}
      {closeEl}
    </Sheet>
  );
}
