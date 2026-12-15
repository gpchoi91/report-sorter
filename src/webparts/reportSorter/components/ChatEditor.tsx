import * as React from 'react';
import { DefaultButton, PrimaryButton, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { ChatImportance } from '../services/graph';
import { editorHtml, textToHtml } from './safeHtml';
import { pastedImages } from '../services/chatImage';

/** 입력 칸을 밖에서 다룰 때 */
export interface IChatEditorHandle {
  /** Teams로 보낼 HTML(허용한 서식만) */
  getHtml(): string;
  getText(): string;
  clear(): void;
  /** 내용을 바꾼다(허용한 서식만 남긴다). 1:1 대화 상대를 바꿀 때 쓰던 글 되살리기 등 */
  setHtml(html: string): void;
  insertText(t: string): void;
  focus(): void;
}

interface IProps {
  placeholder?: string;
  disabled?: boolean;
  /** Enter로 보내기(Shift+Enter 줄바꿈). 목록 안에서는 줄바꿈 */
  enterToSend?: boolean;
  onSend?: () => void;
  onChange?: (s: { html: string; text: string }) => void;
  /** 입력 칸 최소 높이(px) */
  minHeight?: number;
  importance: ChatImportance;
  onImportance: (v: ChatImportance) => void;
  /** 아래 도구 줄 끝에 붙일 단추(📎 등) */
  tools?: React.ReactNode;
  /** 도구 줄 오른쪽(보내기 단추 등) */
  right?: React.ReactNode;
  /** 붙여 넣은 그림(입력 칸 안에 작게 보임) */
  images?: { key: string; url: string; name: string }[];
  /** 그림을 붙여 넣거나 끌어다 놓았을 때. 없으면 그림 붙여넣기를 막는다 */
  onImages?: (files: File[]) => void;
  onRemoveImage?: (key: string) => void;
  /** 그림이 아닌 파일을 끌어다 놓았을 때(첨부로). 없으면 바깥 끌어 놓기 칸으로 넘긴다 */
  onFiles?: (files: File[]) => void;
  /** 처음 내용(편집기가 다시 만들어져도 쓰던 글이 남게, M-12) */
  initialHtml?: string;
}

/** 한글 등 입력기로 글자를 조합하는 중인 키 입력인지(Safari는 isComposing이 늦게 바뀌어 keyCode 229도 본다, M-33) */
export function isComposingKey(e: { isComposing?: boolean; keyCode?: number }): boolean {
  return !!e.isComposing || e.keyCode === 229;
}

/** 이모지 창에서 화살표로 움직일 다음 칸(cols: 한 줄 칸 수) */
export function emojiMove(key: string, i: number, n: number, cols: number): number | undefined {
  const c = Math.max(1, cols);
  const to = key === 'ArrowRight' ? i + 1 : key === 'ArrowLeft' ? i - 1 : key === 'ArrowDown' ? i + c : key === 'ArrowUp' ? i - c : key === 'Home' ? 0 : key === 'End' ? n - 1 : undefined;
  if (to === undefined) return undefined;
  return Math.min(n - 1, Math.max(0, to));
}

const EMOJIS = [
  '😀', '😄', '😁', '😆', '😅', '😂', '🙂', '😊', '😉', '😍', '🥰', '😎', '🤗', '🤔', '😮', '😥', '😢', '😭', '😱', '😡',
  '👍', '👎', '👏', '🙏', '💪', '🙌', '👌', '✌️', '🤝', '👋', '🙇', '💁',
  '✅', '❌', '⭕', '❗', '❓', '⚠️', '📌', '📎', '📅', '⏰', '📝', '📢', '📚', '✏️', '📄', '📊', '🏫', '🎓',
  '🎉', '🎊', '🎁', '💐', '🌸', '🍀', '☀️', '🌧️', '❄️', '☕', '🍰', '❤️', '💙', '💚', '💛', '🔥', '⭐', '💯'
];

const IMPORTANCE: { key: ChatImportance; icon: string; text: string; tip: string }[] = [
  { key: 'normal', icon: '❕', text: '보통', tip: '보통 메시지' },
  { key: 'high', icon: '❗', text: '❗ 중요', tip: '받는 선생님 화면에 빨간 느낌표와 "중요!"가 붙습니다' },
  { key: 'urgent', icon: '🔔', text: '🔔 긴급', tip: '받는 선생님께 20분 동안 2분마다 다시 알립니다(Teams 긴급 메시지)' }
];

type Cmd = { cmd: string; arg?: string; label: string; title: string; style?: React.CSSProperties };
const FORMAT: Cmd[] = [
  { cmd: 'bold', label: '가', title: '굵게 (Ctrl+B)', style: { fontWeight: 700 } },
  { cmd: 'italic', label: '가', title: '기울임 (Ctrl+I)', style: { fontStyle: 'italic' } },
  { cmd: 'underline', label: '가', title: '밑줄 (Ctrl+U)', style: { textDecoration: 'underline' } },
  { cmd: 'strikeThrough', label: '가', title: '취소선', style: { textDecoration: 'line-through' } },
  { cmd: 'insertUnorderedList', label: '• 목록', title: '글머리 기호 목록' },
  { cmd: 'insertOrderedList', label: '1. 번호', title: '번호 목록' },
  { cmd: 'formatBlock', arg: 'blockquote', label: '❝ 인용', title: '인용' },
  { cmd: 'formatBlock', arg: 'pre', label: '</> 코드', title: '코드 블록' },
  { cmd: 'removeFormat', label: '서식 지우기', title: '고른 글의 서식 지우기' }
];

/** Teams 입력 칸처럼 서식·이모지·중요도를 고를 수 있는 입력 칸 */
export const ChatEditor = React.forwardRef<IChatEditorHandle, IProps>(function ChatEditor(p, ref) {
  const box = React.useRef<HTMLDivElement>(null);
  const range = React.useRef<Range | undefined>();
  const [empty, setEmpty] = React.useState(true);
  const [showFormat, setShowFormat] = React.useState(false);
  const [pop, setPop] = React.useState<'emoji' | 'link' | 'importance' | undefined>();
  const [link, setLink] = React.useState({ url: '', text: '' });
  const wrap = React.useRef<HTMLDivElement>(null);
  const emojiBox = React.useRef<HTMLDivElement>(null);
  // 이모지 창을 열면 첫 이모지로 초점(키보드로 고를 수 있게, M-34)
  React.useEffect(() => {
    if (pop !== 'emoji' || !emojiBox.current) return;
    const first = emojiBox.current.querySelector('button');
    if (first) (first as HTMLButtonElement).focus();
  }, [pop]);
  // 바깥을 누르면 열린 창을 닫는다
  React.useEffect(() => {
    if (!pop) return undefined;
    const h = (e: MouseEvent): void => {
      if (wrap.current && !wrap.current.contains(e.target as Node)) setPop(undefined);
    };
    document.addEventListener('mousedown', h);
    return () => document.removeEventListener('mousedown', h);
  }, [pop]);

  const report = (): void => {
    const el = box.current;
    if (!el) return;
    const text = el.innerText.replace(/ /g, ' ');
    setEmpty(!text.trim());
    if (p.onChange) p.onChange({ html: editorHtml(el.innerHTML), text });
  };
  // 처음 내용 되살리기(한 번만)
  React.useEffect(() => {
    if (p.initialHtml && box.current) {
      box.current.innerHTML = editorHtml(p.initialHtml);
      report();
    }
  }, []);
  /** 단추를 누르기 전 커서 자리를 기억해 둔다 */
  const keep = (): void => {
    const s = window.getSelection();
    if (s && s.rangeCount && box.current && box.current.contains(s.anchorNode)) range.current = s.getRangeAt(0).cloneRange();
  };
  const restore = (): void => {
    const el = box.current;
    if (!el) return;
    const s = window.getSelection();
    // 이미 입력 칸 안에 커서가 있으면 그대로 쓴다
    if (document.activeElement === el && s && s.rangeCount && el.contains(s.anchorNode)) return;
    el.focus();
    if (!s) return;
    if (range.current && el.contains(range.current.startContainer)) {
      s.removeAllRanges();
      s.addRange(range.current);
    } else {
      // 기억한 자리가 없으면 맨 끝
      const r = document.createRange();
      r.selectNodeContents(el);
      r.collapse(false);
      s.removeAllRanges();
      s.addRange(r);
    }
  };
  const exec = (cmd: string, arg?: string): void => {
    restore();
    if (cmd === 'formatBlock') {
      // 이미 인용·코드 안이면 보통 문단으로 되돌린다
      const cur = (document.queryCommandValue('formatBlock') || '').toLowerCase();
      document.execCommand('formatBlock', false, cur === arg ? 'div' : arg);
    } else document.execCommand(cmd, false, arg);
    keep();
    report();
  };

  React.useImperativeHandle(ref, () => ({
    getHtml: () => (box.current ? editorHtml(box.current.innerHTML) : ''),
    getText: () => (box.current ? box.current.innerText.replace(/ /g, ' ') : ''),
    clear: () => {
      if (box.current) box.current.innerHTML = '';
      range.current = undefined;
      report();
    },
    setHtml: (html: string) => {
      if (box.current) box.current.innerHTML = editorHtml(html);
      range.current = undefined;
      report();
    },
    insertText: (t: string) => {
      restore();
      document.execCommand('insertText', false, t);
      keep();
      report();
    },
    focus: () => restore()
  }));

  const insideList = (): boolean => {
    const s = window.getSelection();
    let n: Node | null = s && s.anchorNode;
    while (n && n !== box.current) {
      if (n.nodeName === 'LI' || n.nodeName === 'PRE') return true;
      n = n.parentNode;
    }
    return false;
  };

  const imp = IMPORTANCE.find((x) => x.key === p.importance) || IMPORTANCE[0];
  const btn = (label: React.ReactNode, title: string, onClick: () => void, on?: boolean): React.ReactElement => (
    <button
      type="button"
      className={`${styles.ceBtn} ${on ? styles.ceOn : ''}`}
      title={title}
      aria-label={title}
      aria-pressed={on}
      disabled={p.disabled}
      onMouseDown={(e) => {
        // 입력 칸의 고른 글(커서)을 잃지 않게
        e.preventDefault();
        keep();
      }}
      onClick={onClick}
    >
      {label}
    </button>
  );

  return (
    <div ref={wrap} className={`${styles.ceWrap} ${p.disabled ? styles.ceDisabled : ''} ${p.importance !== 'normal' ? styles.ceImportant : ''}`}>
      {p.importance !== 'normal' && (
        <div className={styles.ceImp}>
          {p.importance === 'urgent' ? '🔔 긴급 메시지로 보냅니다. 받는 선생님께 20분 동안 2분마다 다시 알립니다.' : '❗ 중요 메시지로 보냅니다.'}
          <button type="button" onClick={() => p.onImportance('normal')} aria-label="중요도 없애기">
            ✕
          </button>
        </div>
      )}
      {showFormat && (
        <div className={styles.ceBar} role="toolbar" aria-label="서식">
          {FORMAT.map((f) => (
            <button
              key={f.title}
              type="button"
              className={styles.ceBtn}
              style={f.style}
              title={f.title}
              aria-label={f.title}
              disabled={p.disabled}
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => {
                setPop(undefined);
                exec(f.cmd, f.arg);
              }}
            >
              {f.label}
            </button>
          ))}
          <button
            type="button"
            className={styles.ceBtn}
            title="링크 넣기"
            aria-label="링크 넣기"
            disabled={p.disabled}
            onMouseDown={(e) => {
              e.preventDefault();
              keep();
            }}
            onClick={() => {
              const s = window.getSelection();
              setLink({ url: '', text: s && range.current && !range.current.collapsed ? s.toString() : '' });
              setPop(pop === 'link' ? undefined : 'link');
            }}
          >
            🔗 링크
          </button>
        </div>
      )}
      <div className={styles.ceEditWrap}>
        {empty && <div className={styles.cePlaceholder}>{p.placeholder}</div>}
        <div
          ref={box}
          className={styles.ceEdit}
          style={{ minHeight: p.minHeight || 38 }}
          contentEditable={!p.disabled}
          suppressContentEditableWarning
          role="textbox"
          aria-multiline="true"
          aria-label={p.placeholder || '메시지'}
          onInput={() => {
            keep();
            report();
          }}
          onKeyUp={keep}
          onDrop={(e) => {
            const files = Array.prototype.slice.call(e.dataTransfer.files || []) as File[];
            if (!files.length) return;
            // 파일이 입력 칸 안에 그대로 들어가지 않게. 그림은 그림으로, 다른 파일은 바깥(첨부)으로 넘긴다
            e.preventDefault();
            const imgs = files.filter((f) => /^image\//.test(f.type));
            if (imgs.length === files.length && p.onImages) {
              e.stopPropagation();
              p.onImages(imgs);
            } else if (p.onFiles) {
              // 그림이 아닌 파일이 섞이면 버리지 않고 첨부로(M-32)
              e.stopPropagation();
              const others = p.onImages ? files.filter((f) => imgs.indexOf(f) < 0) : files;
              if (p.onImages && imgs.length) p.onImages(imgs);
              if (others.length) p.onFiles(others);
            }
          }}
          onMouseUp={keep}
          onBlur={keep}
          onPaste={(e) => {
            // 그림만 붙여 넣으면 입력 칸 아래에 작은 그림으로(Teams처럼)
            const imgs = pastedImages(e.clipboardData);
            if (imgs.length) {
              e.preventDefault();
              if (p.onImages) p.onImages(imgs);
              return;
            }
            // 웹·한글·워드에서 붙여 넣은 서식은 버리고 글만(줄바꿈은 살림)
            const t = e.clipboardData.getData('text/plain');
            if (!t) {
              // 글도 그림도 아닌 것(서식만 있는 조각 등)이 그대로 들어가지 않게
              e.preventDefault();
              return;
            }
            e.preventDefault();
            document.execCommand('insertText', false, t);
            report();
          }}
          onKeyDown={(e) => {
            const native = e.nativeEvent as KeyboardEvent;
            if (pop && pop !== 'link') setPop(undefined);
            if (p.enterToSend && e.key === 'Enter' && !e.shiftKey && !isComposingKey(native) && !insideList()) {
              e.preventDefault();
              if (p.onSend) p.onSend();
            }
          }}
        />
      </div>

      {pop === 'link' && (
        <div className={styles.cePop}>
          <TextField label="주소" placeholder="https://" value={link.url} onChange={(_, v) => setLink({ ...link, url: v || '' })} autoFocus />
          <TextField label="보일 글(선택)" value={link.text} onChange={(_, v) => setLink({ ...link, text: v || '' })} />
          <div className={styles.row} style={{ marginTop: 8 }}>
            <PrimaryButton
              text="넣기"
              disabled={!/^(https?:\/\/|mailto:)\S+/i.test(link.url.trim()) && !/^[\w.-]+\.[a-z]{2,}/i.test(link.url.trim())}
              onClick={() => {
                let url = link.url.trim();
                if (!/^(https?:|mailto:)/i.test(url)) url = `https://${url}`;
                const text = link.text.trim() || url;
                restore();
                const s = window.getSelection();
                if (s && !s.isCollapsed && s.toString() === text) document.execCommand('createLink', false, url);
                else document.execCommand('insertHTML', false, `<a href="${textToHtml(url)}">${textToHtml(text)}</a>&nbsp;`);
                setPop(undefined);
                keep();
                report();
              }}
            />
            <DefaultButton text="취소" onClick={() => setPop(undefined)} />
          </div>
        </div>
      )}
      {pop === 'emoji' && (
        <div
          ref={emojiBox}
          className={`${styles.cePop} ${styles.ceEmoji}`}
          role="listbox"
          aria-label="이모지 (화살표로 움직이고 Enter로 넣기, Esc 닫기)"
          onKeyDown={(e) => {
            const el = emojiBox.current;
            if (!el) return;
            if (e.key === 'Escape') {
              e.preventDefault();
              setPop(undefined);
              restore();
              return;
            }
            const bs = Array.prototype.slice.call(el.querySelectorAll('button')) as HTMLButtonElement[];
            const i = bs.indexOf(document.activeElement as HTMLButtonElement);
            const cols = bs.filter((b) => b.offsetTop === bs[0].offsetTop).length;
            const to = emojiMove(e.key, i < 0 ? 0 : i, bs.length, cols);
            if (to === undefined) return;
            e.preventDefault();
            bs[to].focus();
          }}
        >
          {EMOJIS.map((em) => (
            <button
              key={em}
              type="button"
              role="option"
              aria-selected={false}
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => {
                restore();
                document.execCommand('insertText', false, em);
                setPop(undefined);
                keep();
                report();
              }}
            >
              {em}
            </button>
          ))}
        </div>
      )}
      {pop === 'importance' && (
        <div className={styles.cePop} role="menu" aria-label="중요도">
          {IMPORTANCE.map((x) => (
            <button
              key={x.key}
              type="button"
              role="menuitemradio"
              aria-checked={p.importance === x.key}
              className={`${styles.ceMenuItem} ${p.importance === x.key ? styles.ceOn : ''}`}
              onClick={() => {
                p.onImportance(x.key);
                setPop(undefined);
              }}
            >
              <b>{x.text}</b>
              <span className={styles.muted}>{x.tip}</span>
            </button>
          ))}
        </div>
      )}

      {p.images && p.images.length > 0 && (
        <div className={styles.ceImages}>
          {p.images.map((im) => (
            <span key={im.key} className={styles.ceImage} title={im.name}>
              <img src={im.url} alt={im.name} />
              {p.onRemoveImage && !p.disabled && (
                <button type="button" aria-label={`${im.name} 빼기`} title="빼기" onClick={() => p.onRemoveImage && p.onRemoveImage(im.key)}>
                  ✕
                </button>
              )}
            </span>
          ))}
        </div>
      )}
      <div className={styles.ceTools}>
        {btn(<span className={styles.ceFmtIcon}>가</span>, showFormat ? '서식 닫기' : '서식', () => setShowFormat(!showFormat), showFormat)}
        {btn('😊', '이모지', () => setPop(pop === 'emoji' ? undefined : 'emoji'), pop === 'emoji')}
        {btn(imp.icon, `중요도: ${imp.text}`, () => setPop(pop === 'importance' ? undefined : 'importance'), pop === 'importance' || p.importance !== 'normal')}
        {p.tools}
        <span className={styles.spacer} />
        {p.right}
      </div>
    </div>
  );
});
