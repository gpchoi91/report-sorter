/**
 * 주간 업무 계획 칸 HTML 거르기(브라우저). 저장할 때와 화면에 그릴 때 모두 거친다.
 * 허용: 문단·줄바꿈·굵게/기울임/밑줄/취소선·색·형광펜·글자 크기·정렬·목록·링크·표(합친 칸)·그림(data: 또는 https)
 */

const KEEP = [
  'P',
  'DIV',
  'BR',
  'B',
  'STRONG',
  'I',
  'EM',
  'U',
  'S',
  'STRIKE',
  'DEL',
  'SUB',
  'SUP',
  'SPAN',
  'UL',
  'OL',
  'LI',
  'A',
  'IMG',
  'TABLE',
  'COLGROUP',
  'COL',
  'THEAD',
  'TBODY',
  'TR',
  'TD',
  'TH',
  'H1',
  'H2',
  'H3',
  'HR',
  'BLOCKQUOTE',
  'MARK'
];
const DROP = ['SCRIPT', 'STYLE', 'IFRAME', 'OBJECT', 'EMBED', 'FORM', 'INPUT', 'BUTTON', 'TEXTAREA', 'SELECT', 'LINK', 'META', 'SVG', 'MATH', 'TEMPLATE', 'TITLE', 'HEAD', 'XML'];
const STYLE_KEEP = ['color', 'background-color', 'font-size', 'font-weight', 'font-style', 'text-decoration', 'text-decoration-line', 'text-align', 'width', 'height', 'table-layout'];
const FONT_SIZES = ['', '8pt', '10pt', '11pt', '14pt', '18pt', '24pt', '36pt'];

function cleanStyle(el: HTMLElement, tag: string): string {
  const out: string[] = [];
  STYLE_KEEP.forEach((k) => {
    const v = el.style.getPropertyValue(k).trim();
    if (!v || /url\(|expression|javascript:/i.test(v)) return;
    if (k === 'width' && tag !== 'IMG' && tag !== 'TABLE' && tag !== 'COL') return;
    // 표 칸 너비·줄 높이(끌어서 바꾼 것)는 px만
    if (k === 'width' && tag !== 'IMG' && !/^\d{1,4}(\.\d+)?px$/.test(v)) return;
    if (k === 'height' && (['TR', 'TD', 'TH'].indexOf(tag) < 0 || !/^\d{1,4}(\.\d+)?px$/.test(v))) return;
    if (k === 'table-layout' && (tag !== 'TABLE' || v !== 'fixed')) return;
    if (k === 'text-align' && ['P', 'DIV', 'TD', 'TH', 'LI', 'H1', 'H2', 'H3'].indexOf(tag) < 0) return;
    // Word에서 붙여 넣은 '검은색·흰 배경'은 기본값이라 뺀다
    if (k === 'background-color' && /^(transparent|white|#fff(fff)?|rgb\(255,\s*255,\s*255\)|rgba\(0,\s*0,\s*0,\s*0\))$/i.test(v)) return;
    out.push(`${k}: ${v}`);
  });
  return out.join('; ');
}

function clean(el: Element, doc: Document): void {
  for (const node of Array.prototype.slice.call(el.childNodes) as Node[]) {
    if (node.nodeType === 3) continue;
    if (node.nodeType !== 1) {
      el.removeChild(node);
      continue;
    }
    let c = node as HTMLElement;
    let tag = c.tagName.toUpperCase();
    if (DROP.indexOf(tag) >= 0 || /:/.test(tag)) {
      // o:p 같은 Word 태그는 글만 남긴다
      if (/:/.test(tag) && DROP.indexOf(tag) < 0) {
        while (c.firstChild) el.insertBefore(c.firstChild, c);
      }
      el.removeChild(c);
      continue;
    }
    if (tag === 'FONT') {
      // execCommand가 만든 <font color size> → <span style>
      const span = doc.createElement('span');
      const color = c.getAttribute('color');
      const size = c.getAttribute('size');
      if (color) span.style.color = color;
      if (size && /^[1-7]$/.test(size)) span.style.fontSize = FONT_SIZES[Number(size)];
      if (c.getAttribute('style')) span.setAttribute('style', `${span.getAttribute('style') || ''};${c.getAttribute('style')}`);
      while (c.firstChild) span.appendChild(c.firstChild);
      el.replaceChild(span, c);
      c = span;
      tag = 'SPAN';
    }
    clean(c, doc);
    if (KEEP.indexOf(tag) < 0) {
      while (c.firstChild) el.insertBefore(c.firstChild, c);
      el.removeChild(c);
      continue;
    }
    const style = cleanStyle(c, tag);
    const href = tag === 'A' ? (c.getAttribute('href') || '').trim() : '';
    const src = tag === 'IMG' ? (c.getAttribute('src') || '').trim() : '';
    const cs = c.getAttribute('colspan');
    const rs = c.getAttribute('rowspan');
    for (const a of Array.prototype.slice.call(c.attributes) as Attr[]) c.removeAttribute(a.name);
    if (style) c.setAttribute('style', style);
    if (tag === 'A') {
      if (/^(https?:|mailto:)/i.test(href)) {
        c.setAttribute('href', href);
        c.setAttribute('target', '_blank');
        c.setAttribute('rel', 'noreferrer noopener');
      }
    }
    if (tag === 'IMG') {
      if (/^data:image\/(png|jpe?g|gif);base64,/i.test(src) || /^https:/i.test(src)) {
        c.setAttribute('src', src);
        c.setAttribute('alt', '그림');
      } else {
        el.removeChild(c);
        continue;
      }
    }
    if ((tag === 'TD' || tag === 'TH') && cs && /^\d{1,2}$/.test(cs) && cs !== '1') c.setAttribute('colspan', cs);
    if ((tag === 'TD' || tag === 'TH') && rs && /^\d{1,3}$/.test(rs) && rs !== '1') c.setAttribute('rowspan', rs);
    // 속성 없는 빈 span은 벗긴다
    if (tag === 'SPAN' && !c.attributes.length) {
      while (c.firstChild) el.insertBefore(c.firstChild, c);
      el.removeChild(c);
    }
  }
}

export function sanitizeWp(html: string): string {
  if (!html) return '';
  const doc = new DOMParser().parseFromString(`<div>${html}</div>`, 'text/html');
  const root = doc.body.firstElementChild;
  if (!root) return '';
  clean(root, doc);
  return root.innerHTML.trim();
}

/** 그림 파일 → 작게 줄인 data: 주소(긴 쪽 1200px, JPEG 0.85. PNG는 투명할 수 있어 그대로 PNG) */
export function imageToDataUrl(file: File, max: number = 1200): Promise<string> {
  return new Promise((resolve, reject) => {
    const url = URL.createObjectURL(file);
    const img = new Image();
    img.onload = () => {
      const s = Math.min(1, max / Math.max(img.width, img.height));
      const w = Math.max(1, Math.round(img.width * s));
      const h = Math.max(1, Math.round(img.height * s));
      const cv = document.createElement('canvas');
      cv.width = w;
      cv.height = h;
      const g = cv.getContext('2d');
      URL.revokeObjectURL(url);
      if (!g) return reject(new Error('그림을 읽지 못했습니다.'));
      const png = /png|gif/i.test(file.type);
      if (!png) {
        g.fillStyle = '#fff';
        g.fillRect(0, 0, w, h);
      }
      g.drawImage(img, 0, 0, w, h);
      resolve(cv.toDataURL(png ? 'image/png' : 'image/jpeg', 0.85));
    };
    img.onerror = () => {
      URL.revokeObjectURL(url);
      reject(new Error('그림 파일이 아닙니다.'));
    };
    img.src = url;
  });
}

/**
 * Copilot으로 글만 다듬을 때: 칸의 표·그림은 따로 떼어 두고(media) 나머지 글(text)만 넘긴다.
 * 바꿀 때는 다듬은 글 뒤에 media를 그대로 붙인다.
 */
export function splitMedia(html: string): { text: string; media: string } {
  const doc = new DOMParser().parseFromString(`<div id="r">${sanitizeWp(html)}</div>`, 'text/html');
  const root = doc.getElementById('r');
  if (!root) return { text: '', media: '' };
  const media: string[] = [];
  (Array.prototype.slice.call(root.querySelectorAll('table, img')) as Element[]).forEach((el) => {
    if (el.parentElement && el.parentElement.closest('table')) return;
    media.push(el.tagName === 'IMG' ? `<div>${el.outerHTML}</div>` : el.outerHTML);
  });
  (Array.prototype.slice.call(root.querySelectorAll('table, img')) as Element[]).forEach((el) => {
    if (el.parentNode) el.parentNode.removeChild(el);
  });
  root.querySelectorAll('br').forEach((b) => b.replaceWith('\n'));
  const lines: string[] = [];
  const walk = (n: Node): void => {
    if (n.nodeType === 3) {
      lines.push(n.textContent || '');
      return;
    }
    const el = n as Element;
    const block = /^(DIV|P|LI|H[1-6]|UL|OL)$/.test(el.tagName || '');
    if (block) lines.push('\n');
    if (el.tagName === 'LI') lines.push('- ');
    n.childNodes.forEach(walk);
    if (block) lines.push('\n');
  };
  root.childNodes.forEach(walk);
  const text = lines
    .join('')
    .split('\n')
    .map((l) => l.replace(/\u00a0/g, ' ').trimEnd())
    .filter((l, i, a) => l.trim() || (i > 0 && a[i - 1].trim()))
    .join('\n')
    .trim();
  return { text, media: media.join('') };
}
