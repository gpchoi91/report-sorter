import * as React from 'react';
import styles from './ReportSorter.module.scss';
import { SlideTabs } from './SlideTabs';
import { imageToDataUrl, sanitizeWp } from './wpHtml';
import { cellsBetween, columnEdges, ensureCols, fixTableWidth } from './wpTable';
import { lostImages } from '../services/weeklyHtml';
import { friendlyError } from '../services/graph';
import { WP_SYMBOLS_FREQ, WP_SYMBOL_GROUPS, recentSymbols, rememberSymbol } from './wpSymbols';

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

export interface IWpEditorProps {
  initial: string;
  /** 칸 위 머리(빈 글이면 안 보임). 읽어 주는 이름으로도 씀 */
  label: string;
  minHeight?: number;
  onChange?: () => void;
  disabled?: boolean;
  /** false면 글자 도구 대신 '누르면 글자 도구가 나와요'(누른 칸만 도구가 보임). 안 주면 늘 보임 */
  active?: boolean;
  onFocus?: () => void;
  /** 있으면 도구 오른쪽에 'Copilot으로 다듬기' */
  onCopilot?: () => void;
  copilotBusy?: boolean;
  /** 빈 칸에 흐리게 보이는 안내 */
  placeholder?: string;
}

const SIZE_PT = ['9', '10', '11', '12', '14', '16', '18', '20'];

/** 글 칸 안에서 끄는 중인 것(그림이면 그 그림과, 끝나면 원래 칸에 바뀐 것을 알릴 함수) */
let dragging: { img?: HTMLElement; done: () => void } | undefined;

/** 놓은 자리(마우스 위치)의 글자 사이 위치 */
function rangeAt(x: number, y: number): Range | undefined {
  const d = document as unknown as {
    caretRangeFromPoint?: (x: number, y: number) => Range | null;
    caretPositionFromPoint?: (x: number, y: number) => { offsetNode: Node; offset: number } | null;
  };
  if (d.caretRangeFromPoint) return d.caretRangeFromPoint(x, y) || undefined;
  if (d.caretPositionFromPoint) {
    const pos = d.caretPositionFromPoint(x, y);
    if (!pos) return undefined;
    const r = document.createRange();
    r.setStart(pos.offsetNode, pos.offset);
    r.collapse(true);
    return r;
  }
  return undefined;
}

export const WpEditor = React.forwardRef<IWpEditorHandle, IWpEditorProps>(function WpEditor(p, ref) {
  const box = React.useRef<HTMLDivElement>(null);
  const range = React.useRef<Range | undefined>();
  const [pop, setPop] = React.useState<'color' | 'mark' | 'link' | 'table' | 'symbol' | undefined>();
  /** 기호 창: 기타 기호를 펼쳤는지, 고른 종류 */
  const [symMore, setSymMore] = React.useState(false);
  const [symCat, setSymCat] = React.useState(0);
  const [recent, setRecent] = React.useState<string[]>([]);
  const [link, setLink] = React.useState('');
  const [tbl, setTbl] = React.useState({ r: 2, c: 3 });
  const [err, setErr] = React.useState<string | undefined>();
  const file = React.useRef<HTMLInputElement>(null);
  /** 눌러서 고른 그림(크기 바꾸기 틀을 그 위에 띄운다) */
  const [img, setImg] = React.useState<HTMLImageElement | undefined>();
  /** 글쇠·누름이 들어간 표(칸 너비·줄 높이 손잡이를 띄운다) */
  const [tab, setTab] = React.useState<HTMLTableElement | undefined>();
  const [, setTick] = React.useState(0);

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

  // 다른 칸을 누르면 열어 둔 색·표·링크 창을 닫는다
  React.useEffect(() => {
    if (p.active === false) {
      setPop(undefined);
      setImg(undefined);
      setTab(undefined);
    }
  }, [p.active]);
  // 그림을 고른 동안 화면이 움직이면 틀 자리를 다시 잡는다
  React.useEffect(() => {
    if (!img && !tab) return undefined;
    const re = (): void => setTick((n) => n + 1);
    window.addEventListener('scroll', re, true);
    window.addEventListener('resize', re);
    return () => {
      window.removeEventListener('scroll', re, true);
      window.removeEventListener('resize', re);
    };
  }, [img, tab]);

  const keep = (): void => {
    const s = window.getSelection();
    if (s && s.rangeCount && box.current && box.current.contains(s.anchorNode)) {
      range.current = s.getRangeAt(0).cloneRange();
      // 글쇠가 표 안에 있으면 표 크기 손잡이를 띄운다
      const n = s.anchorNode;
      const e = n && (n.nodeType === 1 ? (n as Element) : n.parentElement);
      const t = e ? (e.closest('table') as HTMLTableElement | null) : null;
      setTab(t && box.current.contains(t) && !p.disabled ? t : undefined);
    }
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
  /** 아래첨자·윗첨자: <sub>/<sup>로 넣어야 저장·Word·PDF에 남는다(CSS 방식은 걸러짐) */
  const script = (cmd: 'subscript' | 'superscript'): void => {
    restore();
    document.execCommand('styleWithCSS', false, 'false');
    document.execCommand(cmd);
    const el = box.current;
    if (el) {
      el.querySelectorAll<HTMLElement>('span[style*="vertical-align"]').forEach((sp) => {
        const v = sp.style.verticalAlign;
        if (v !== 'sub' && v !== 'super') return;
        const t = document.createElement(v === 'sub' ? 'sub' : 'sup');
        while (sp.firstChild) t.appendChild(sp.firstChild);
        if (sp.parentNode) sp.parentNode.replaceChild(t, sp);
      });
    }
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
  /** 기호 넣기: 자주 쓰는 기호는 넣고 창을 닫고, 기타 기호 창은 여러 개를 이어 넣을 수 있게 열어 둔다 */
  const insertSymbol = (ch: string): void => {
    restore();
    document.execCommand('insertText', false, ch);
    keep();
    rememberSymbol(ch);
    setRecent(recentSymbols());
    if (!symMore) setPop(undefined);
    changed();
  };
  const insertHtml = (h: string): void => {
    restore();
    document.execCommand('insertHTML', false, h);
    // 넣은 뒤 자리를 적어 둔다: 그림 여러 장이 고른 차례대로 이어 들어간다(R2I-6)
    keep();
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
        setErr(friendlyError(e));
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
      const raw = (body ? body[1] : html).replace(/<!--(StartFragment|EndFragment)-->/g, '');
      const clean = sanitizeWp(raw);
      document.execCommand('insertHTML', false, clean);
      changed();
      // Word·한글의 그림(file:·cid: 주소)은 거르면 빠진다: 알림 없이 사라지지 않게 알린다(W-12)
      const lost = lostImages(raw, clean);
      setErr(lost ? `그림 ${lost}개는 함께 붙여 넣지 못했습니다. 그림은 하나씩 따로 복사해 붙여 넣거나 ‘이미지’ 단추로 넣어 주세요.` : undefined);
    }
  };
  /** 끌어서 고른 칸 합치기: 같은 줄에서 이어진 칸은 가로로, 같은 열에서 이어진 칸은 세로로 */
  const mergeCells = (): void => {
    setErr(undefined);
    const el = box.current;
    const r = range.current;
    let cells = el && r ? (Array.prototype.slice.call(el.querySelectorAll('td, th')) as HTMLTableCellElement[]).filter((c) => r.intersectsNode(c)) : [];
    if (cells.length < 2) {
      setErr('합칠 칸을 두 개 이상 끌어서 고른 뒤 눌러 주세요.');
      return;
    }
    const table = cells[0].closest('table');
    if (!table || cells.some((c) => c.closest('table') !== table)) {
      setErr('같은 표 안의 칸만 합칠 수 있어요.');
      return;
    }
    // 끌어서 고르면 위 칸과 아래 칸 사이의 옆 칸까지 잡힌다: 시작 칸과 끝 칸이 같은 열이면 그 열의 칸만 본다(R2I-3)
    const column = cellsBetween(table, cells[0], cells[cells.length - 1]);
    if (column) cells = column;
    const rows: Element[] = [];
    cells.forEach((c) => {
      if (c.parentElement && rows.indexOf(c.parentElement) < 0) rows.push(c.parentElement);
    });
    const first = cells[0];
    const moveIn = (c: HTMLTableCellElement): void => {
      const has = (x: HTMLElement): boolean => !!(x.textContent || '').trim() || !!x.querySelector('img, table');
      if (has(c)) {
        if (has(first)) first.appendChild(document.createElement('br'));
        while (c.firstChild) first.appendChild(c.firstChild);
      }
      if (c.parentNode) c.parentNode.removeChild(c);
    };
    if (rows.length === 1) {
      first.colSpan = cells.reduce((n, c) => n + (c.colSpan || 1), 0);
      cells.slice(1).forEach(moveIn);
    } else if (column) {
      first.rowSpan = cells.reduce((n, c) => n + (c.rowSpan || 1), 0);
      cells.slice(1).forEach(moveIn);
    } else {
      setErr('가로 한 줄이나 세로 한 열로 이어진 칸만 합칠 수 있어요.');
      return;
    }
    setPop(undefined);
    changed();
  };
  const tool = (label: React.ReactNode, title: string, on: () => void, st?: React.CSSProperties): React.ReactElement => (
    <button type="button" className={styles.wpTool} title={title} aria-label={title} disabled={p.disabled} style={st} onMouseDown={(e) => e.preventDefault()} onClick={on}>
      {label}
    </button>
  );
  const toggle = (k: typeof pop): void => {
    keep();
    setPop(pop === k ? undefined : k);
  };
  /** 고른 그림의 자리(편집기 테두리 기준) */
  const imgBox = ((): { left: number; top: number; width: number; height: number } | undefined => {
    const el = box.current;
    if (!img || !el || !el.contains(img) || !el.parentElement) return undefined;
    const o = el.parentElement.getBoundingClientRect();
    const r = img.getBoundingClientRect();
    return { left: r.left - o.left, top: r.top - o.top, width: r.width, height: r.height };
  })();
  /** 고른 표의 칸 경계·줄 경계(편집기 테두리 기준) */
  const tabBox = ((): { left: number; top: number; width: number; height: number; cols: number[]; rows: number[] } | undefined => {
    const el = box.current;
    if (!tab || !el || !el.contains(tab) || !el.parentElement || p.active === false) return undefined;
    const o = el.parentElement.getBoundingClientRect();
    const r = tab.getBoundingClientRect();
    return {
      left: r.left - o.left,
      top: r.top - o.top,
      width: r.width,
      height: r.height,
      cols: columnEdges(tab).map((x) => x - o.left),
      rows: (Array.prototype.slice.call(tab.rows) as HTMLTableRowElement[]).map((tr) => tr.getBoundingClientRect().bottom - o.top)
    };
  })();
  /** 칸 경계를 끌어 그 칸 너비를 바꾼다(표 전체 너비도 따라 바뀜) */
  const startColDrag = (i: number, e: React.PointerEvent<HTMLDivElement>): void => {
    if (!tab) return;
    e.preventDefault();
    e.stopPropagation();
    const t = tab;
    const cols = ensureCols(t);
    const col = cols[i];
    if (!col) return;
    const x0 = e.clientX;
    const w0 = parseFloat(col.style.width) || 40;
    const max = Math.max(200, (box.current ? box.current.clientWidth : 800) - 24);
    const move = (ev: PointerEvent): void => {
      const others = cols.reduce((a, c, k) => a + (k === i ? 0 : parseFloat(c.style.width) || 0), 0);
      col.style.width = `${Math.round(Math.max(20, Math.min(max - others, w0 + ev.clientX - x0)))}px`;
      fixTableWidth(t, cols);
      setTick((n) => n + 1);
    };
    const up = (): void => {
      window.removeEventListener('pointermove', move);
      window.removeEventListener('pointerup', up);
      changed();
    };
    window.addEventListener('pointermove', move);
    window.addEventListener('pointerup', up);
  };
  /** 줄 경계를 끌어 그 줄 높이를 바꾼다(글보다 낮게는 안 줄어듦) */
  const startRowDrag = (i: number, e: React.PointerEvent<HTMLDivElement>): void => {
    if (!tab) return;
    e.preventDefault();
    e.stopPropagation();
    const tr = tab.rows[i];
    if (!tr) return;
    const y0 = e.clientY;
    const h0 = tr.getBoundingClientRect().height;
    const move = (ev: PointerEvent): void => {
      tr.style.height = `${Math.round(Math.max(18, Math.min(800, h0 + ev.clientY - y0)))}px`;
      setTick((n) => n + 1);
    };
    const up = (): void => {
      window.removeEventListener('pointermove', move);
      window.removeEventListener('pointerup', up);
      changed();
    };
    window.addEventListener('pointermove', move);
    window.addEventListener('pointerup', up);
  };
  /** 글쇠 바로 뒤가 표인가(표 앞 띄어쓰기·엔터로 표를 글자처럼 민다) */
  const tableAfterCaret = (): HTMLTableElement | undefined => {
    const s = window.getSelection();
    if (!s || !s.rangeCount || !s.isCollapsed || !box.current) return undefined;
    const n = s.anchorNode;
    const off = s.anchorOffset;
    if (!n || !box.current.contains(n)) return undefined;
    let next: Node | null = null;
    if (n.nodeType === 3) next = off >= (n.textContent || '').length ? n.nextSibling : null;
    else next = n.childNodes[off] || null;
    while (next && next.nodeType === 3 && !(next.textContent || '').length) next = next.nextSibling;
    return next && next.nodeType === 1 && (next as Element).tagName === 'TABLE' ? (next as HTMLTableElement) : undefined;
  };
  const pushTable = (t: HTMLTableElement, what: 'space' | 'enter'): void => {
    const node = what === 'space' ? document.createTextNode('\u00a0') : document.createElement('br');
    if (t.parentNode) t.parentNode.insertBefore(node, t);
    const s = window.getSelection();
    if (s) {
      const r = document.createRange();
      r.setStartBefore(t);
      r.collapse(true);
      s.removeAllRanges();
      s.addRange(r);
    }
    keep();
    changed();
  };
  const maxImgW = (): number => {
    const el = box.current;
    return el ? Math.max(60, el.clientWidth - 24) : 480;
  };
  const setImgWidth = (w: number): void => {
    if (!img) return;
    img.style.width = `${Math.round(Math.max(40, Math.min(maxImgW(), w)))}px`;
    img.style.removeProperty('height');
    img.removeAttribute('height');
    img.removeAttribute('width');
    setTick((n) => n + 1);
  };
  const resizeImg = (w: number | 'orig'): void => {
    if (!img) return;
    setImgWidth(w === 'orig' ? img.naturalWidth || 480 : w);
    changed();
  };
  const startResize = (e: React.PointerEvent<HTMLSpanElement>): void => {
    if (!img) return;
    e.preventDefault();
    e.stopPropagation();
    const x0 = e.clientX;
    const w0 = img.getBoundingClientRect().width;
    const move = (ev: PointerEvent): void => setImgWidth(w0 + ev.clientX - x0);
    const up = (): void => {
      window.removeEventListener('pointermove', move);
      window.removeEventListener('pointerup', up);
      changed();
    };
    window.addEventListener('pointermove', move);
    window.addEventListener('pointerup', up);
  };

  return (
    <div className={styles.wpEditor}>
      {p.label && <div className={styles.wpEdLabel}>{p.label}</div>}
      {p.active === false ? (
        <div className={styles.wpToolsHint}>누르면 글자 도구가 나와요</div>
      ) : (
        <div className={styles.wpTools}>
          <select
            className={styles.wpSize}
            title="글자 크기"
            aria-label="글자 크기"
            disabled={p.disabled}
            value=""
            onMouseDown={keep}
            onChange={(e) => {
              if (e.target.value) fontSize(`${e.target.value}pt`);
            }}
          >
            <option value="">크기</option>
            {SIZE_PT.map((v) => (
              <option key={v} value={v}>
                {v}
              </option>
            ))}
          </select>
          {tool('가', '굵게 (Ctrl+B)', () => exec('bold'), {
            fontWeight: 700
          })}
          {tool('가', '기울임 (Ctrl+I)', () => exec('italic'), {
            fontStyle: 'italic'
          })}
          {tool('가', '밑줄 (Ctrl+U)', () => exec('underline'), {
            textDecoration: 'underline'
          })}
          {tool(
            <span>
              x<sub>2</sub>
            </span>,
            '아래첨자 (Ctrl+=)',
            () => script('subscript')
          )}
          {tool(
            <span>
              x<sup>2</sup>
            </span>,
            '윗첨자 (Ctrl+Shift+=)',
            () => script('superscript')
          )}
          {tool(<span style={{ color: '#e03131' }}>A색</span>, '글자 색', () => toggle('color'))}
          {tool('형광', '형광펜', () => toggle('mark'))}
          <span className={styles.wpSep} />
          {tool('왼쪽', '왼쪽 맞춤', () => exec('justifyLeft'))}
          {tool('가운데', '가운데 맞춤', () => exec('justifyCenter'))}
          {tool('• 목록', '글머리 기호', () => exec('insertUnorderedList'))}
          {tool('1. 번호', '번호 목록', () => exec('insertOrderedList'))}
          <span className={styles.wpSep} />
          {tool('표', '표 넣기', () => toggle('table'))}
          {tool('셀 합치기', '끌어서 고른 표 칸 합치기', mergeCells)}
          {tool('이미지', '그림 넣기(붙여 넣기·끌어 놓기도 됩니다)', () => {
            keep();
            if (file.current) file.current.click();
          })}
          {tool('링크', '링크', () => toggle('link'))}
          {tool('Ω 기호', '기호 넣기(※ ○ ① → ℃ 같은 특수문자)', () => {
            setRecent(recentSymbols());
            setSymMore(false);
            toggle('symbol');
          })}
          {tool('지우기', '서식 지우기', () => exec('removeFormat'))}
          {p.onCopilot && (
            <button type="button" className={`${styles.wpTool} ${styles.wpCopilotBtn}`} disabled={p.disabled || p.copilotBusy} onMouseDown={(e) => e.preventDefault()} onClick={p.onCopilot}>
              {p.copilotBusy ? 'Copilot이 다듬는 중...' : 'Copilot으로 다듬기'}
            </button>
          )}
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
      )}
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
              style={{
                background: c.v === 'transparent' ? 'repeating-linear-gradient(45deg,#fff,#fff 4px,#ddd 4px,#ddd 8px)' : c.v
              }}
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => exec('hiliteColor', c.v)}
            />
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
      {pop === 'symbol' && (
        <div className={`${styles.wpPop} ${styles.wpSymPop}`} onMouseDown={(e) => e.preventDefault()}>
          {!symMore ? (
            <>
              {recent.length > 0 && (
                <div className={styles.wpSymRow}>
                  <span className={styles.wpSymHead}>최근</span>
                  {recent.map((c) => (
                    <button key={`r${c}`} type="button" className={styles.wpSym} title={c} onClick={() => insertSymbol(c)}>
                      {c}
                    </button>
                  ))}
                </div>
              )}
              <div className={styles.wpSymGrid}>
                {WP_SYMBOLS_FREQ.map((c) => (
                  <button key={c} type="button" className={styles.wpSym} title={c} onClick={() => insertSymbol(c)}>
                    {c}
                  </button>
                ))}
              </div>
              <button type="button" className={styles.folderBtn} onClick={() => setSymMore(true)}>
                Ω 기타 기호...
              </button>
            </>
          ) : (
            <>
              <SlideTabs className={styles.wpSymTabs} selected={String(symCat)}>
                {WP_SYMBOL_GROUPS.map((g, i) => (
                  <button key={g.name} type="button" role="tab" aria-selected={i === symCat} className={i === symCat ? styles.wpSymTabOn : undefined} onClick={() => setSymCat(i)}>
                    {g.name}
                  </button>
                ))}
              </SlideTabs>
              <div className={styles.wpSymGrid}>
                {WP_SYMBOL_GROUPS[symCat].chars.map((c, i) => (
                  <button key={`${c}${i}`} type="button" className={styles.wpSym} title={c} onClick={() => insertSymbol(c)}>
                    {c}
                  </button>
                ))}
              </div>
              <span className={styles.muted}>누를 때마다 글 칸에 들어갑니다.</span>
              <button type="button" className={styles.folderBtn} onClick={() => setSymMore(false)}>
                자주 쓰는 기호
              </button>
              <button type="button" className={styles.folderBtn} onClick={() => setPop(undefined)}>
                닫기
              </button>
            </>
          )}
        </div>
      )}
      {pop === 'table' && (
        <div className={styles.wpPop}>
          줄
          <input
            className={styles.wpNum}
            type="number"
            min={1}
            max={20}
            value={tbl.r}
            onChange={(e) =>
              setTbl({
                ...tbl,
                r: Math.max(1, Math.min(20, Number(e.target.value) || 1))
              })
            }
          />
          칸
          <input
            className={styles.wpNum}
            type="number"
            min={1}
            max={8}
            value={tbl.c}
            onChange={(e) =>
              setTbl({
                ...tbl,
                c: Math.max(1, Math.min(8, Number(e.target.value) || 1))
              })
            }
          />
          <button type="button" className={styles.folderBtn} onClick={() => insertHtml(`<div><table><tbody>${`<tr>${'<td><br></td>'.repeat(tbl.c)}</tr>`.repeat(tbl.r)}</tbody></table></div><div><br></div>`)}>
            넣기
          </button>
          <span className={styles.muted}>표를 누르면 칸 경계를 끌어 너비·높이를 바꿀 수 있고, 표 바로 앞에서 띄어쓰기·엔터를 누르면 표가 글자처럼 옮겨집니다. 칸을 끌어서 고르고 ‘셀 합치기’를 누르면 합쳐집니다. Word·엑셀에서 붙여 넣은 표의 합친 칸도 그대로 남습니다.</span>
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
        data-placeholder={p.placeholder || ''}
        onFocus={p.onFocus}
        onInput={() => {
          if (tab) setTick((n) => n + 1);
          changed();
        }}
        onKeyUp={keep}
        onMouseUp={keep}
        onBlur={keep}
        onPaste={onPaste}
        onClick={(e) => {
          const t = e.target as HTMLElement;
          setImg(t && t.tagName === 'IMG' && !p.disabled ? (t as HTMLImageElement) : undefined);
          const tb = t ? (t.closest('table') as HTMLTableElement | null) : null;
          setTab(tb && box.current && box.current.contains(tb) && !p.disabled ? tb : undefined);
        }}
        onKeyDown={(e) => {
          if (img) setImg(undefined);
          // 표 바로 앞에서 띄어쓰기·엔터: 표를 글자처럼 오른쪽·아래로 민다
          if ((e.key === ' ' || e.key === 'Enter') && !e.ctrlKey && !e.metaKey && !e.altKey && !e.nativeEvent.isComposing) {
            const t = tableAfterCaret();
            if (t) {
              e.preventDefault();
              pushTable(t, e.key === ' ' ? 'space' : 'enter');
              return;
            }
          }
          // Word와 같은 단축키: Ctrl+= 아래첨자, Ctrl+Shift+= 윗첨자
          if ((e.ctrlKey || e.metaKey) && !e.altKey && (e.code === 'Equal' || e.key === '=' || e.key === '+')) {
            e.preventDefault();
            script(e.shiftKey ? 'superscript' : 'subscript');
          }
        }}
        onDragStart={(e) => {
          // 글 칸 안의 그림·고른 글(표 포함)을 끄는 것: 복사가 아니라 옮기기
          const t = e.target as HTMLElement;
          dragging = { img: t && t.tagName === 'IMG' ? t : undefined, done: changed };
          e.dataTransfer.effectAllowed = 'move';
        }}
        onDragEnd={() => {
          dragging = undefined;
        }}
        onDragOver={(e) => {
          if (dragging) e.dataTransfer.dropEffect = 'move';
        }}
        onDrop={(e) => {
          const d = dragging;
          if (d) {
            dragging = undefined;
            if (!d.img) {
              // 고른 글·표는 브라우저가 옮긴다(원래 자리에서 지움). 원래 칸에도 바뀐 것을 알린다
              setTimeout(() => {
                d.done();
                changed();
              }, 0);
              return;
            }
            e.preventDefault();
            const el = box.current;
            const r = rangeAt(e.clientX, e.clientY);
            if (el && r && el.contains(r.startContainer) && !d.img.contains(r.startContainer)) {
              r.insertNode(d.img);
              d.done();
              changed();
            }
            return;
          }
          const all = Array.prototype.slice.call(e.dataTransfer.files || []) as File[];
          if (!all.length) return;
          // 파일을 끌어 놓으면 브라우저가 그 파일을 열며 화면을 떠날 수 있어 늘 막는다(W-26)
          e.preventDefault();
          const fs = all.filter((f: File) => /^image\//.test(f.type));
          if (fs.length) addImages(fs).catch(() => undefined);
          if (fs.length < all.length) setErr('그림 파일만 넣을 수 있습니다. 다른 파일은 채널에 올릴 때 첨부로 붙여 주세요.');
        }}
      />
      {tabBox && (
        <>
          {tabBox.cols.map((x, i) => (
            <div
              key={`c${i}`}
              className={styles.wpColGrip}
              title="끌어서 칸 너비 바꾸기"
              style={{ left: x - 4, top: tabBox.top, height: tabBox.height }}
              onMouseDown={(e) => e.preventDefault()}
              onPointerDown={(e) => startColDrag(i, e)}
            />
          ))}
          {tabBox.rows.map((y, i) => (
            <div
              key={`r${i}`}
              className={styles.wpRowGrip}
              title="끌어서 줄 높이 바꾸기"
              style={{ left: tabBox.left, top: y - 4, width: tabBox.width }}
              onMouseDown={(e) => e.preventDefault()}
              onPointerDown={(e) => startRowDrag(i, e)}
            />
          ))}
        </>
      )}
      {imgBox && (
        <>
          <div className={styles.wpImgFrame} style={{ left: imgBox.left, top: imgBox.top, width: imgBox.width, height: imgBox.height }}>
            <span className={styles.wpImgHandle} title="끌어서 크기 바꾸기" onPointerDown={startResize} />
          </div>
          <div
            className={styles.wpImgBar}
            style={{ left: imgBox.left, top: Math.max(0, imgBox.top - 34) }}
            onMouseDown={(e) => e.preventDefault()}
            role="toolbar"
            aria-label="그림 크기"
          >
            <button type="button" onClick={() => resizeImg(160)}>
              작게
            </button>
            <button type="button" onClick={() => resizeImg(320)}>
              중간
            </button>
            <button type="button" onClick={() => resizeImg('orig')}>
              원래
            </button>
            <button type="button" onClick={() => setImg(undefined)} aria-label="크기 바꾸기 닫기">
              ✕
            </button>
          </div>
        </>
      )}
      {err && <div className={styles.wpErr}>{err}</div>}
    </div>
  );
});
