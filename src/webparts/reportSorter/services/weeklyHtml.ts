/**
 * 주간 업무 계획 칸(HTML)을 읽는 작은 해석기.
 * 화면(브라우저)·Word 만들기·피클 API(서버, DOM 없음)가 같은 규칙으로 읽도록 DOM 없이 직접 읽는다.
 * 앱이 저장할 때 이미 걸러 둔 HTML(허용한 태그·스타일만)을 다룬다고 보고, 모르는 태그는 벗겨 안의 글만 쓴다.
 */

export interface IHNode {
  /** 소문자 태그 이름. 글 조각이면 '#text' */
  tag: string;
  text?: string;
  attrs: { [k: string]: string };
  children: IHNode[];
}

const VOID = ['br', 'img', 'hr', 'col', 'wbr', 'input', 'meta', 'link'];
const ENT: { [k: string]: string } = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", nbsp: ' ', '#39': "'" };

export function decodeEntities(s: string): string {
  return s.replace(/&(#x[0-9a-f]+|#\d+|[a-z]+\d*);/gi, (m, k: string) => {
    if (k[0] === '#') {
      const n = k[1] === 'x' || k[1] === 'X' ? parseInt(k.slice(2), 16) : parseInt(k.slice(1), 10);
      if (!isFinite(n) || n <= 0 || n > 0x10ffff) return '';
      try {
        return String.fromCodePoint(n);
      } catch {
        return '';
      }
    }
    const v = ENT[k.toLowerCase()];
    return v !== undefined ? v : m;
  });
}

function parseAttrs(s: string): { [k: string]: string } {
  const out: { [k: string]: string } = {};
  const re = /([^\s=/"'<>]+)(?:\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s"'>]+)))?/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(s))) {
    const v = m[2] !== undefined ? m[2] : m[3] !== undefined ? m[3] : m[4] !== undefined ? m[4] : '';
    out[m[1].toLowerCase()] = decodeEntities(v);
  }
  return out;
}

/** HTML → 나무. 닫는 태그가 어긋나도 멈추지 않는다 */
export function parseHtml(html: string): IHNode {
  const root: IHNode = { tag: '#root', attrs: {}, children: [] };
  const stack: IHNode[] = [root];
  const re = /<!--[\s\S]*?-->|<(\/?)([a-zA-Z][a-zA-Z0-9]*)((?:[^>"']|"[^"]*"|'[^']*')*)>|([^<]+)|</g;
  let m: RegExpExecArray | null;
  const top = (): IHNode => stack[stack.length - 1];
  while ((m = re.exec(String(html || '')))) {
    if (m[0].indexOf('<!--') === 0) continue;
    if (m[4] !== undefined || m[0] === '<') {
      const t = decodeEntities(m[4] !== undefined ? m[4] : '<');
      if (t) top().children.push({ tag: '#text', text: t, attrs: {}, children: [] });
      continue;
    }
    const tag = m[2].toLowerCase();
    if (tag === 'script' || tag === 'style') {
      // 안의 내용까지 버린다
      const end = tag === 'script' ? /<\/script\s*>/i : /<\/style\s*>/i;
      const rest = String(html).slice(re.lastIndex);
      const e = end.exec(rest);
      re.lastIndex += e ? e.index + e[0].length : rest.length;
      continue;
    }
    if (m[1]) {
      // 닫는 태그: 같은 이름을 찾을 때까지 올라간다(없으면 무시)
      for (let i = stack.length - 1; i > 0; i--) {
        if (stack[i].tag === tag) {
          stack.length = i;
          break;
        }
      }
      continue;
    }
    const node: IHNode = { tag, attrs: parseAttrs(m[3] || ''), children: [] };
    top().children.push(node);
    if (VOID.indexOf(tag) < 0 && !/\/\s*$/.test(m[3] || '')) stack.push(node);
  }
  return root;
}

/** style="a: b; c: d" → { a: b, c: d } (소문자 이름) */
export function styleOf(n: IHNode): { [k: string]: string } {
  const out: { [k: string]: string } = {};
  String(n.attrs.style || '')
    .split(';')
    .forEach((d) => {
      const i = d.indexOf(':');
      if (i > 0) out[d.slice(0, i).trim().toLowerCase()] = d.slice(i + 1).trim();
    });
  return out;
}

const BLOCK = ['p', 'div', 'li', 'tr', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'blockquote', 'pre', 'table', 'ul', 'ol', 'hr'];

/** 칸 HTML → 글(줄바꿈 유지). 목록은 '- ', 번호 목록은 '1. ', 표 칸은 ' | '로 잇는다. 그림은 [그림] */
export function htmlToText(html: string): string {
  const lines: string[] = [];
  let cur = '';
  const flush = (): void => {
    lines.push(cur.replace(/[ \t ]+/g, ' ').trim());
    cur = '';
  };
  const walk = (n: IHNode, listKind: string[], idx: number[]): void => {
    if (n.tag === '#text') {
      cur += (n.text || '').replace(/\s+/g, ' ');
      return;
    }
    if (n.tag === 'br') {
      flush();
      return;
    }
    if (n.tag === 'img') {
      cur += '[그림]';
      return;
    }
    const block = BLOCK.indexOf(n.tag) >= 0;
    if (block && cur.trim()) flush();
    if (n.tag === 'li') {
      const k = listKind[listKind.length - 1];
      const depth = Math.max(0, listKind.length - 1);
      if (k === 'ol') idx[idx.length - 1] += 1;
      cur += `${'  '.repeat(depth)}${k === 'ol' ? `${idx[idx.length - 1]}. ` : '- '}`;
    }
    const nextKind = n.tag === 'ul' || n.tag === 'ol' ? listKind.concat(n.tag) : listKind;
    const nextIdx = n.tag === 'ul' || n.tag === 'ol' ? idx.concat(0) : idx;
    n.children.forEach((c, i) => {
      if ((n.tag === 'tr') && i > 0 && (c.tag === 'td' || c.tag === 'th')) cur += ' | ';
      walk(c, nextKind, nextIdx);
    });
    if (block && cur.trim()) flush();
  };
  walk(parseHtml(html), [], []);
  if (cur.trim()) flush();
  // 빈 줄은 하나로, 앞뒤 빈 줄 없앰
  const out: string[] = [];
  lines.forEach((l) => {
    if (!l && (!out.length || !out[out.length - 1])) return;
    out.push(l);
  });
  while (out.length && !out[out.length - 1]) out.pop();
  return out.join('\n');
}

/** 비어 있는 칸인지(글도 그림도 표도 없음) */
export function htmlEmpty(html: string | undefined): boolean {
  if (!html) return true;
  if (/<(img|table|hr)\b/i.test(html)) return false;
  return !htmlToText(html).trim();
}

/** 글 → 안전한 HTML(줄마다 문단) */
export function textToCellHtml(text: string): string {
  const esc = (s: string): string => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  return String(text || '')
    .split(/\r?\n/)
    .map((l) => `<div>${l.trim() ? esc(l) : '<br>'}</div>`)
    .join('');
}

/**
 * 붙여 넣은 HTML(raw)에서 거른 뒤(clean) 빠진 그림 수(W-12).
 * Word·한글은 그림을 file:·cid: 주소로 넣어 거르면 빠진다. 알림 없이 사라지지 않게 센다(주석 안의 VML 그림은 세지 않음).
 */
export function lostImages(raw: string, clean: string): number {
  const n = (h: string): number => (h.replace(/<!--[\s\S]*?-->/g, '').match(/<img\b/gi) || []).length;
  return Math.max(0, n(raw) - n(clean));
}
