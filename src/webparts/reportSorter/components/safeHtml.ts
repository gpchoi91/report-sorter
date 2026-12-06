/**
 * Teams 채팅 본문(HTML)을 화면에 넣기 전에 거른다.
 * 허용한 태그만 남기고 속성은 모두 지운다(링크 주소·그림 주소만 따로 확인해 남김).
 * 본문 속 그림(Graph hostedContents)은 로그인이 필요해 data-hosted에 두고 화면에서 따로 받아 넣는다.
 */

const KEEP = [
  'P', 'BR', 'B', 'STRONG', 'I', 'EM', 'U', 'S', 'STRIKE', 'DEL', 'SUB', 'SUP', 'UL', 'OL', 'LI', 'BLOCKQUOTE', 'PRE', 'CODE',
  'SPAN', 'DIV', 'A', 'IMG', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'TABLE', 'THEAD', 'TBODY', 'TR', 'TD', 'TH', 'HR'
];
const DROP = ['SCRIPT', 'STYLE', 'IFRAME', 'OBJECT', 'EMBED', 'FORM', 'INPUT', 'BUTTON', 'TEXTAREA', 'SELECT', 'LINK', 'META', 'ATTACHMENT', 'SVG', 'MATH', 'TEMPLATE'];

export const HOSTED_PREFIX = 'https://graph.microsoft.com/';

function clean(el: Element, doc: Document): void {
  for (const node of Array.prototype.slice.call(el.childNodes) as Node[]) {
    if (node.nodeType === 3) continue;
    if (node.nodeType !== 1) {
      el.removeChild(node);
      continue;
    }
    const c = node as Element;
    const tag = c.tagName.toUpperCase();
    if (DROP.indexOf(tag) >= 0) {
      el.removeChild(c);
      continue;
    }
    if (tag === 'EMOJI') {
      el.replaceChild(doc.createTextNode(c.getAttribute('alt') || c.textContent || ''), c);
      continue;
    }
    if (tag === 'AT') {
      const b = doc.createElement('b');
      b.textContent = `@${c.textContent || ''}`;
      el.replaceChild(b, c);
      continue;
    }
    clean(c, doc);
    if (KEEP.indexOf(tag) < 0) {
      // 모르는 태그는 벗기고 안의 글만 남긴다
      while (c.firstChild) el.insertBefore(c.firstChild, c);
      el.removeChild(c);
      continue;
    }
    const href = tag === 'A' ? (c.getAttribute('href') || '').trim() : '';
    const src = tag === 'IMG' ? (c.getAttribute('src') || '').trim() : '';
    const alt = tag === 'IMG' ? c.getAttribute('alt') || '' : '';
    for (const a of Array.prototype.slice.call(c.attributes) as Attr[]) c.removeAttribute(a.name);
    if (tag === 'A' && /^(https?:|mailto:)/i.test(href)) {
      c.setAttribute('href', href);
      c.setAttribute('target', '_blank');
      c.setAttribute('rel', 'noreferrer noopener');
    }
    if (tag === 'IMG') {
      if (src.indexOf(HOSTED_PREFIX) === 0) c.setAttribute('data-hosted', src);
      else if (/^https:/i.test(src)) c.setAttribute('src', src);
      c.setAttribute('alt', alt || '그림');
    }
  }
}

export function safeChatHtml(html: string): string {
  const doc = new DOMParser().parseFromString(`<div>${html}</div>`, 'text/html');
  const root = doc.body.firstElementChild;
  if (!root) return '';
  clean(root, doc);
  return root.innerHTML;
}
