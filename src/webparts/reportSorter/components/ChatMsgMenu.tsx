import * as React from 'react';
import { safeUrl } from '../services/safeUrl';
import { Checkbox, PrimaryButton, DefaultButton, TextField, MessageBar, MessageBarType } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { useLeaveGuard } from './useLeaveGuard';
import { Sheet, useSheetClose } from './Sheet';
import { friendlyError } from '../services/graph';
import { ITeacher } from '../services/teachers';
import { IChatMsg, ISavedMsg, msgTime, plain, QUICK_REACTIONS } from '../services/directChat';
import { ExternalLink } from './ExternalLink';

/**
 * 1:1 대화의 메시지 메뉴(Teams처럼): 메시지 위에 올리면 빠른 반응과 ⋯ 메뉴가 보인다.
 * ⋯ 메뉴 = 따옴표로 회신·전달·링크 복사·이 메시지 저장·삭제(내 메시지만).
 */

export type MsgAction = 'quote' | 'forward' | 'link' | 'save' | 'delete';

export function MsgActions(props: {
  mine: boolean;
  saved: boolean;
  /** 눌러서 연 상태(터치 화면) */
  open: boolean;
  menuOpen: boolean;
  onMenu: (open: boolean) => void;
  onReact: (emoji: string) => void;
  onAction: (a: MsgAction) => void;
  /** 전달 메뉴 숨기기(학생 1:1 대화: 다른 학생에게 옮기지 않게) */
  noForward?: boolean;
}): React.ReactElement {
  const wrap = React.useRef<HTMLDivElement>(null);
  const { menuOpen, onMenu } = props;
  // 바깥을 누르면 메뉴를 닫는다
  React.useEffect(() => {
    if (!menuOpen) return undefined;
    const down = (e: MouseEvent): void => {
      if (wrap.current && !wrap.current.contains(e.target as Node)) onMenu(false);
    };
    const key = (e: KeyboardEvent): void => {
      if (e.key === 'Escape') onMenu(false);
    };
    document.addEventListener('mousedown', down);
    document.addEventListener('keydown', key);
    return () => {
      document.removeEventListener('mousedown', down);
      document.removeEventListener('keydown', key);
    };
  }, [menuOpen, onMenu]);
  const item = (a: MsgAction, icon: string, text: string, danger?: boolean): React.ReactElement => (
    <button
      type="button"
      role="menuitem"
      className={`${styles.dmMenuItem} ${danger ? styles.dmMenuDanger : ''}`}
      onClick={() => {
        onMenu(false);
        props.onAction(a);
      }}
    >
      <span className={styles.dmMenuIcon}>{icon}</span>
      {text}
    </button>
  );
  return (
    <div ref={wrap} className={`${styles.dmActs} ${props.open || menuOpen ? styles.dmActsOn : ''}`} onClick={(e) => e.stopPropagation()}>
      {QUICK_REACTIONS.map((e) => (
        <button key={e} type="button" className={styles.dmReactBtn} title={`${e} 반응`} aria-label={`${e} 반응`} onClick={() => props.onReact(e)}>
          {e}
        </button>
      ))}
      <button type="button" className={styles.dmReactBtn} title="더 보기" aria-label="메시지 메뉴" aria-expanded={menuOpen} onClick={() => onMenu(!menuOpen)}>
        ⋯
      </button>
      {menuOpen && (
        <div className={styles.dmMenu} role="menu">
          {item('quote', '❝', '따옴표로 회신')}
          {!props.noForward && item('forward', '↪', '전달')}
          {item('link', '🔗', '링크 복사')}
          {item('save', '🔖', props.saved ? '저장 취소' : '이 메시지 저장')}
          {props.mine && item('delete', '🗑', '삭제', true)}
        </div>
      )}
    </div>
  );
}

/** 메시지를 다른 선생님(여러 분)께 전달 */
export function ForwardSheet(props: {
  msg: IChatMsg;
  teachers: ITeacher[];
  send: (to: ITeacher[], note: string, onStep: (s: string) => void) => Promise<{ ok: number; fail: string[] }>;
  onClose: () => void;
}): React.ReactElement {
  const [q, setQ] = React.useState('');
  const [picked, setPicked] = React.useState<ITeacher[]>([]);
  const [note, setNote] = React.useState('');
  const [step, setStep] = React.useState<string>();
  useLeaveGuard(!!step, 'sending');
  const [done, setDone] = React.useState<{ ok: number; fail: string[] }>();
  const [err, setErr] = React.useState<string>();
  const [close, closeEl] = useSheetClose(!done && !!note.trim(), props.onClose);
  const term = q.trim().toLowerCase();
  const list = (term ? props.teachers.filter((t) => `${t.name} ${t.displayName} ${t.dept} ${t.email}`.toLowerCase().indexOf(term) >= 0) : props.teachers).slice(0, 60);
  const on = (t: ITeacher): boolean => picked.some((p) => p.id === t.id);
  const text = plain(props.msg.html) || (props.msg.files.length ? props.msg.files.map((f) => `📄 ${f.name}`).join(' ') : '(카드·그림)');
  const go = async (): Promise<void> => {
    setErr(undefined);
    setStep('보내는 중...');
    try {
      setDone(await props.send(picked, note.trim(), setStep));
    } catch (e) {
      setErr(friendlyError(e));
    } finally {
      setStep(undefined);
    }
  };
  return (
    <Sheet
      title="↪ 메시지 전달"
      onClose={close}
      busy={!!step}
      width={560}
      footer={
        done ? (
          <PrimaryButton text="닫기" onClick={props.onClose} />
        ) : (
          <>
            <DefaultButton text="취소" onClick={close} disabled={!!step} />
            <PrimaryButton text={picked.length ? `${picked.length}분께 전달` : '전달'} disabled={!picked.length || !!step} onClick={() => go()} />
          </>
        )
      }
    >
      {closeEl}
      <div className={styles.fwdQuote}>
        <div className={styles.muted}>
          {props.msg.fromName} · {msgTime(props.msg.at)}
        </div>
        <div className={styles.fwdText}>{text.length > 300 ? `${text.slice(0, 300)}…` : text}</div>
      </div>
      {done ? (
        <MessageBar messageBarType={done.fail.length ? MessageBarType.warning : MessageBarType.success} isMultiline>
          {done.ok}분께 전달했습니다.{done.fail.length ? ` 보내지 못함: ${done.fail.join(', ')}` : ''}
        </MessageBar>
      ) : (
        <>
          <TextField label="함께 보낼 말 (선택)" multiline autoAdjustHeight value={note} onChange={(_, v) => setNote(v || '')} disabled={!!step} />
          <TextField label="받을 선생님" placeholder="이름·부서로 찾기" value={q} onChange={(_, v) => setQ(v || '')} iconProps={{ iconName: 'Search' }} disabled={!!step} />
          {picked.length > 0 && (
            <div className={styles.fileChips}>
              {picked.map((t) => (
                <span key={t.id} className={styles.selChip}>
                  {t.name}
                  <button type="button" aria-label={`${t.name} 빼기`} onClick={() => setPicked(picked.filter((p) => p.id !== t.id))}>
                    ✕
                  </button>
                </span>
              ))}
            </div>
          )}
          <div className={styles.fwdList}>
            {list.map((t) => (
              <Checkbox
                key={t.id}
                label={`${t.name}  ${t.dept || ''}`}
                checked={on(t)}
                disabled={!!step}
                onChange={(_, v) => setPicked(v ? picked.concat(t) : picked.filter((p) => p.id !== t.id))}
              />
            ))}
            {!list.length && <p className={styles.muted}>찾는 선생님이 없습니다.</p>}
          </div>
          <p className={styles.muted}>
            각 선생님과의 1:1 대화로 &lsquo;전달된 메시지&rsquo;라고 적어 보냅니다. 본문 속 그림은 옮길 수 없어 [그림]으로 표시되고, 파일은 링크로 갑니다. 파일은 새로 받는 선생님께 따로 공유되지 않아(원래 공유 설정을 따름) 열리지 않을 수 있으니, 필요하면 파일을 직접 다시 보내 주세요.
          </p>
        </>
      )}
      {step && <div className={styles.muted}>{step}</div>}
      {err && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline>
          {err}
        </MessageBar>
      )}
    </Sheet>
  );
}

/** 저장한 메시지 목록(왼쪽 칸) */
export function SavedList(props: {
  items: ISavedMsg[];
  onOpen: (s: ISavedMsg) => void;
  onRemove: (s: ISavedMsg) => void;
  linkOf: (s: ISavedMsg) => string;
}): React.ReactElement {
  if (!props.items.length)
    return <p className={styles.muted}>저장한 메시지가 없습니다. 대화에서 메시지 위에 마우스를 올리고 ⋯ › 이 메시지 저장을 누르세요.</p>;
  return (
    <>
      {props.items.map((s) => (
        <div key={`${s.chatId}|${s.msgId}`} className={styles.savedItem}>
          <button type="button" className={styles.savedOpen} onClick={() => props.onOpen(s)} title="이 대화 열기">
            <span>
              <b>{s.withName}</b> <span className={styles.muted}>{s.fromName && s.fromName !== s.withName ? `· ${s.fromName} ` : ''}· {msgTime(s.at)}</span>
            </span>
            <span className={styles.savedText}>{s.text}</span>
          </button>
          <span className={styles.savedBtns}>
            {safeUrl(props.linkOf(s)) && (
              <ExternalLink href={safeUrl(props.linkOf(s)) || ''} title="팀즈에서 보기" ariaLabel="Teams에서 보기(새 창)">
                Teams
              </ExternalLink>
            )}
            <button type="button" className={styles.ceBtn} aria-label="저장 취소" title="저장 취소" onClick={() => props.onRemove(s)}>
              ✕
            </button>
          </span>
        </div>
      ))}
    </>
  );
}
