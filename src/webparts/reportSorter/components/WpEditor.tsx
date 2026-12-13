import * as React from 'react';
import styles from './ReportSorter.module.scss';
import { imageToDataUrl, sanitizeWp } from './wpHtml';

/** 주간 업무 계획 칸 하나의 입력 칸(굵게·색·형광펜·크기·정렬·목록·링크·표·그림) */
export interface IWpEditorHandle {
  getHtml(): string;
  setHtml(html: string): void;
}

const COLORS: { v: string; name: string }[] = [
  { v: '#000000', name: '검정' },
  { v: '#ff0000', name: '빨강' },
  { v: '#0070c0', name: '파랑' },
  { v: '#00b0f0', name: '하늘' },
  { v: '#00b050', name: '초록' },
  { v: '#ed7d31', name: '주황' },
  { v: '#7030a0', name: '보라' }
];
const MARKS: { v: string; name: string }[] = [
  { v: '#ffff00', name: '노랑' },
  { v: '#92d050', name: '연두' },
  { v: '#9dc3e6', name: '하늘' },
  { v: '#f8cbad', name: '분홍' },
  { v: 'transparent', name: '없음' }
];
const SIZES: { v: string; name: string }[] = [
  { v: '9pt', name: '작게' },
  { v: '11pt', name: '보통' },
  { v: '14pt', name: '크게' },
  { v: '18pt', name: '아주 크게' }
];

export const WpEditor = React.forwardRef<IWpEditorHandle, { initial: string; label: string; minHeight?: number; onChange?: () => void; disabled?: boolean }>(function WpEditor(p, ref) {
  const box = React.useRef<HTMLDivElement>(null);
  const range = React.useRef<Range | undefined>();
  const [pop, setPop] = React.useState<'color' | 'mark' | 'size' | 'link' | 'table' | undefined>();
  const [link, setLink] = React.useState('');
  const [tbl, setTbl] = React.useState({ r: 2, c: 3 });
  const [err, setErr] = React.useState<string | undefined>();
  const file = React.useRef<HTMLInputElement>(null);

  React.useImperativeHandle(ref, () => ({
    getHtml: () => sanitizeWp(box.current ? box.current.innerHTML : ''),
    setHtml: (h: string) => {
      if (box.current) box.current.innerHTML = sanitizeWp(h);
    }
  }));
  React.useEffect(() => {
    if (box.current) box.current.innerHTML = sanitizeWp(p.initial);
    // 처음 한 번만(이후에는 setHtml)
  }, []);

  const keep = (): void => {
    const s = window.getSelection();
    if (s && s.rangeCount && box.current && box.current.contains(s.anchorNode)) range.current = s.getRangeAt(0).cloneRange();
  };
  const restore = (): void => {
    const el = box.current;
    if (!el) return;
    el.focus();
    const s = window.getSelection();
    if (!s) return;
    if (range.current && el.contains(range.current.startContainer)) {
      s.removeAllRanges();
      s.addRange(range.current);
    } else if (!(s.rangeCount && el.contains(s.anchorNode))) {
      const r = document.createRange();
      r.selectNodeContents(el);
      r.collapse(false);
      s.removeAllRanges();
      s.addRange(r);
    }
  };
  const changed = (): void => {
    if (p.onChange) p.onChange();
  };
  const exec = (cmd: string, arg?: string): void => {
    restore();
    try {
      document.execCommand('styleWithCSS', false, 'true');
    } catch {
      /* 무시 */
    }
    document.execCommand(cmd, false, arg);
    setPop(undefined);
    keep();
    changed();
  };
  const fontSize = (v: string): void => {
    restore();
    document.execCommand('styleWithCSS', false, 'false');
    document.execCommand('fontSize', false, '7');
    const el = box.current;
    if (el) {
      el.querySelectorAll('font[size="7"]').forEach((f) => {
        const span = document.createElement('span');
        span.style.fontSize = v;
        while (f.firstChild) span.appendChild(f.firstChild);
        if (f.parentNode) f.parentNode.replaceChild(span, f);
      });
      // styleWithCSS가 켜진 브라우저는 font-size: xxx-large로 넣는다
      el.querySelectorAll<HTMLElement>('span[style*="xxx-large"], span[style*="-webkit-xxx-large"]').forEach((s) => (s.style.fontSize = v));
    }
    setPop(undefined);
    changed();
  };
  const insertHtml = (h: string): void => {
    restore();
    document.execCommand('insertHTML', false, h);
    setPop(undefined);
    changed();
  };
  const addImages = async (files: File[]): Promise<void> => {
    setErr(undefined);
    for (const f of files.filter((x) => /^image\//.test(x.type))) {
      try {
        const url = await imageToDataUrl(f);
        insertHtml(`<img src="${url}" alt="그림" style="width: ${Math.min(480, 480)}px">`);
      } catch (e) {
        setErr((e as Error).message);
      }
    }
  };
  const onPaste = (e: React.ClipboardEvent<HTMLDivElement>): void => {
    const cd = e.clipboardData;
    const imgs = Array.prototype.slice.call(cd.files || []).filter((f: File) => /^image\//.test(f.type)) as File[];
    const html = cd.getData('text/html');
    if (imgs.length && !html) {
      e.preventDefault();
      keep();
      addImages(imgs).catch(() => undefined);
      return;
    }
    if (html) {
      // Word·한글·엑셀에서 붙여 넣으면 허용한 서식만 남긴다(표·합친 칸 유지)
      e.preventDefault();
      const body = /<body[^>]*>([\s\S]*)<\/body>/i.exec(html);
      document.execCommand('insertHTML', false, sanitizeWp((body ? body[1] : html).replace(/<!--(StartFragment|EndFragment)-->/g, '')));
      changed();
    }
  };
  const btn = (label: React.ReactNode, title: string, on: () => void, st?: React.CSSProperties): React.ReactElement => (
    <button
      type="button"
      className={styles.ceBtn}
      title={title}
      aria-label={title}
      disabled={p.disabled}
      style={st}
      onMouseDown={(e) => e.preventDefault()}
      onClick={on}
    >
      {label}
    </button>
  );
  const toggle = (k: typeof pop): void => {
    keep();
    setPop(pop === k ? undefined : k);
  };
  return (
    <div className={styles.wpEditor}>
      <div className={styles.wpEdLabel}>{p.label}</div>
      <div className={styles.wpTools}>
        {btn('가', '굵게 (Ctrl+B)', () => exec('bold'), { fontWeight: 700 })}
        {btn('가', '기울임 (Ctrl+I)', () => exec('italic'), { fontStyle: 'italic' })}
        {btn('가', '밑줄 (Ctrl+U)', () => exec('underline'), { textDecoration: 'underline' })}
        {btn('가', '취소선', () => exec('strikeThrough'), { textDecoration: 'line-through' })}
        <span className={styles.wpSep} />
        {btn(<span style={{ borderBottom: '3px solid #ff0000' }}>A</span>, '글자 색', () => toggle('color'))}
        {btn(<span style={{ background: '#ffff00', padding: '0 3px' }}>A</span>, '형광펜', () => toggle('mark'))}
        {btn('가↕', '글자 크기', () => toggle('size'))}
        <span className={styles.wpSep} />
        {btn('⯇', '왼쪽 맞춤', () => exec('justifyLeft'))}
        {btn('≡', '가운데 맞춤', () => exec('justifyCenter'))}
        {btn('⯈', '오른쪽 맞춤', () => exec('justifyRight'))}
        {btn('•', '글머리 기호', () => exec('insertUnorderedList'))}
        {btn('1.', '번호 목록', () => exec('insertOrderedList'))}
        <span className={styles.wpSep} />
        {btn('🔗', '링크', () => toggle('link'))}
        {btn('▦', '표 넣기', () => toggle('table'))}
        {btn('🖼️', '그림 넣기(붙여 넣기도 됩니다)', () => {
          keep();
          if (file.current) file.current.click();
        })}
        {btn('⌫', '서식 지우기', () => exec('removeFormat'))}
        <input
          ref={file}
          type="file"
          accept="image/png,image/jpeg,image/gif"
          multiple
          hidden
          onChange={(e) => {
            const fs = Array.prototype.slice.call(e.target.files || []) as File[];
            e.target.value = '';
            addImages(fs).catch(() => undefined);
          }}
        />
      </div>
      {pop === 'color' && (
        <div className={styles.wpPop}>
          {COLORS.map((c) => (
            <button key={c.v} type="button" className={styles.wpSwatch} title={c.name} style={{ background: c.v }} onMouseDown={(e) => e.preventDefault()} onClick={() => exec('foreColor', c.v)} />
          ))}
        </div>
      )}
      {pop === 'mark' && (
        <div className={styles.wpPop}>
          {MARKS.map((c) => (
            <button
              key={c.v}
              type="button"
              className={styles.wpSwatch}
              title={c.name}
              style={{ background: c.v === 'transparent' ? 'repeating-linear-gradient(45deg,#fff,#fff 4px,#ddd 4px,#ddd 8px)' : c.v }}
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => exec('hiliteColor', c.v)}
            />
          ))}
        </div>
      )}
      {pop === 'size' && (
        <div className={styles.wpPop}>
          {SIZES.map((s) => (
            <button key={s.v} type="button" className={styles.folderBtn} style={{ fontSize: s.v }} onMouseDown={(e) => e.preventDefault()} onClick={() => fontSize(s.v)}>
              {s.name}
            </button>
          ))}
        </div>
      )}
      {pop === 'link' && (
        <div className={styles.wpPop}>
          <input className={styles.wpInput} placeholder="https://..." value={link} onChange={(e) => setLink(e.target.value)} autoFocus />
          <button
            type="button"
            className={styles.folderBtn}
            disabled={!/^https?:\/\/\S+$/i.test(link.trim())}
            onClick={() => {
              const u = link.trim();
              const s = range.current;
              if (s && !s.collapsed) exec('createLink', u);
              else insertHtml(`<a href="${u.replace(/"/g, '%22')}">${u.replace(/&/g, '&amp;').replace(/</g, '&lt;')}</a>&nbsp;`);
              setLink('');
            }}
          >
            넣기
          </button>
        </div>
      )}
      {pop === 'table' && (
        <div className={styles.wpPop}>
          줄
          <input className={styles.wpNum} type="number" min={1} max={20} value={tbl.r} onChange={(e) => setTbl({ ...tbl, r: Math.max(1, Math.min(20, Number(e.target.value) || 1)) })} />
          칸
          <input className={styles.wpNum} type="number" min={1} max={8} value={tbl.c} onChange={(e) => setTbl({ ...tbl, c: Math.max(1, Math.min(8, Number(e.target.value) || 1)) })} />
          <button
            type="button"
            className={styles.folderBtn}
            onClick={() => insertHtml(`<table><tbody>${`<tr>${'<td><br></td>'.repeat(tbl.c)}</tr>`.repeat(tbl.r)}</tbody></table><div><br></div>`)}
          >
            넣기
          </button>
          <span className={styles.muted}>칸 합치기는 Word·엑셀에서 만든 표를 붙여 넣으면 그대로 남습니다.</span>
        </div>
      )}
      <div
        ref={box}
        className={styles.wpBox}
        contentEditable={!p.disabled}
        suppressContentEditableWarning
        role="textbox"
        aria-multiline="true"
        aria-label={p.label}
        style={{ minHeight: p.minHeight || 90 }}
        onInput={changed}
        onKeyUp={keep}
        onMouseUp={keep}
        onBlur={keep}
        onPaste={onPaste}
        onDrop={(e) => {
          const fs = Array.prototype.slice.call(e.dataTransfer.files || []).filter((f: File) => /^image\//.test(f.type)) as File[];
          if (!fs.length) return;
          e.preventDefault();
          addImages(fs).catch(() => undefined);
        }}
      />
      {err && <div className={styles.wpErr}>{err}</div>}
    </div>
  );
});
