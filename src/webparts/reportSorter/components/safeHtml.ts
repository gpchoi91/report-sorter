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
/** 이 앱이 붙여 보낸 그림(data: png·jpeg·gif, base64)만 그대로 보인다(svg 등은 뺀다) */
const SAFE_DATA_IMG = /^data:image\/(png|jpeg|gif);base64,[A-Za-z0-9+/=\s]+$/i;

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
      else if (SAFE_DATA_IMG.test(src)) c.setAttribute('src', src);
      else if (/^https:\/\//i.test(src)) {
        // 다른 사이트 그림은 열자마자 불러오지 않는다(M-21: 읽음 여부·IP를 알아내는 추적 그림 막기). 누르면 새 창으로 연다
        const a = doc.createElement('a');
        a.setAttribute('href', src);
        a.setAttribute('target', '_blank');
        a.setAttribute('rel', 'noreferrer noopener');
        a.textContent = `🖼 바깥 그림 열기${alt ? `(${alt})` : ''}`;
        el.replaceChild(a, c);
        continue;
      }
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

// ---------------------------------------------------------------- 보낼 글(입력 칸 → Teams)

const EDIT_KEEP = ['B', 'STRONG', 'I', 'EM', 'U', 'S', 'STRIKE', 'DEL', 'UL', 'OL', 'LI', 'A', 'BR', 'P', 'DIV', 'BLOCKQUOTE', 'PRE', 'CODE'];

function cleanEdit(el: Element): void {
  for (const node of Array.prototype.slice.call(el.childNodes) as Node[]) {
    if (node.nodeType === 3) continue;
    if (node.nodeType !== 1) {
      el.removeChild(node);
      continue;
    }
    const c = node as Element;
    const tag = c.tagName.toUpperCase();
    if (DROP.indexOf(tag) >= 0 || tag === 'IMG') {
      el.removeChild(c);
      continue;
    }
    cleanEdit(c);
    if (EDIT_KEEP.indexOf(tag) < 0) {
      while (c.firstChild) el.insertBefore(c.firstChild, c);
      el.removeChild(c);
      continue;
    }
    const href = tag === 'A' ? (c.getAttribute('href') || '').trim() : '';
    for (const a of Array.prototype.slice.call(c.attributes) as Attr[]) c.removeAttribute(a.name);
    if (tag === 'A') {
      if (/^(https?:|mailto:)/i.test(href)) c.setAttribute('href', href);
      else {
        while (c.firstChild) el.insertBefore(c.firstChild, c);
        el.removeChild(c);
      }
    }
  }
}

const blank = (n: Node | null): boolean =>
  !!n &&
  ((n.nodeType === 3 && !(n.textContent || '').replace(/\u00a0/g, ' ').trim()) ||
    (n.nodeType === 1 && ((n as Element).tagName === 'BR' || (/^(DIV|P)$/.test((n as Element).tagName) && !(n as Element).textContent!.replace(/\u00a0/g, ' ').trim() && !(n as Element).querySelector('img')))));

/** 입력 칸(contenteditable)의 HTML → Teams로 보낼 HTML. 허용한 서식만 남기고 앞뒤 빈 줄을 뗀다. 글이 없으면 '' */
export function editorHtml(html: string): string {
  const doc = new DOMParser().parseFromString(`<div>${html}</div>`, 'text/html');
  const root = doc.body.firstElementChild;
  if (!root) return '';
  cleanEdit(root);
  // 빈 목록 줄·빈 목록은 뺀다
  Array.prototype.slice.call(root.querySelectorAll('li')).forEach((li: Element) => {
    if (!(li.textContent || '').replace(/\u00a0/g, ' ').trim() && li.parentNode) li.parentNode.removeChild(li);
  });
  Array.prototype.slice.call(root.querySelectorAll('ul, ol')).forEach((l: Element) => {
    if (!l.querySelector('li') && l.parentNode) l.parentNode.removeChild(l);
  });
  while (blank(root.firstChild)) root.removeChild(root.firstChild!);
  while (blank(root.lastChild)) root.removeChild(root.lastChild!);
  if (!(root.textContent || '').replace(/\u00a0/g, ' ').trim()) return '';
  return root.innerHTML;
}

/** 글 → HTML(특수 문자만 바꿈) */
export function textToHtml(s: string): string {
  return s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c] as string);
}

/** 보낼 HTML 속 {이름}을 받는 선생님 이름으로 */
export function personalizeHtml(html: string, name: string): string {
  const safe = textToHtml(name);
  // 함수로 넘겨야 이름 속 $&·$' 같은 글자를 치환 기호로 오해하지 않는다
  return html.replace(/\{\s*이름\s*\}/g, () => safe);
}
