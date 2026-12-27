/**
 * 주간 업무 계획 Word(.docx): 예전에 쓰던 통합 표 모양(A4, 여백 2.54cm, 2열 표 '요일 | 추 진 업 무', 마지막 줄 '기타').
 * 칸 HTML(굵게·색·크기·정렬·목록·링크·표(합친 칸)·그림)을 WordprocessingML로 직접 옮긴다(라이브러리 없이, jszip으로 묶음).
 */
import { loadJSZip } from './zip';
import { DOCX_TYPE, xmlText } from './handoverDoc';
import { IHNode, parseHtml, styleOf } from './weeklyHtml';
import { IWpDept, IWpEntry, combinedRows, dayLabel, schoolYearOf, weekRangeText, wpEventLine } from './weeklyPlan';

export { DOCX_TYPE };

const FONT = 'Arial Unicode MS';
const EA_FONT = '맑은 고딕';
/** 표 너비(twip): A4 11909 - 여백 1440*2 ≈ 8820(예전 파일 960/7860) */
const COL_DAY = 1400;
const COL_BODY = 7420;

interface IRunStyle {
  b?: boolean;
  i?: boolean;
  u?: boolean;
  s?: boolean;
  color?: string;
  fill?: string;
  /** 반 포인트 */
  sz?: number;
  link?: string;
  sup?: boolean;
  sub?: boolean;
}

interface IParaStyle {
  align?: string;
  indent?: number;
  hanging?: number;
  border?: boolean;
}

interface IMedia {
  name: string;
  bytes: Uint8Array;
  ext: string;
}

/** 문서 하나를 만드는 동안 모으는 관계(링크·그림) */
class Ctx {
  public rels: string[] = [];
  public media: IMedia[] = [];
  private next = 10;
  private pics = 1;
  public link(url: string): string {
    const id = `rId${this.next++}`;
    this.rels.push(`<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${xmlText(url)}" TargetMode="External"/>`);
    return id;
  }
  public image(bytes: Uint8Array, ext: string): { id: string; n: number } {
    const id = `rId${this.next++}`;
    const n = this.pics++;
    const name = `image${n}.${ext}`;
    this.media.push({ name, bytes, ext });
    this.rels.push(`<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${name}"/>`);
    return { id, n };
  }
}

// ---------------------------------------------------------------- 값 바꾸기

const NAMED: { [k: string]: string } = {
  black: '000000', white: 'FFFFFF', red: 'FF0000', blue: '0000FF', green: '008000', yellow: 'FFFF00', orange: 'FFA500',
  purple: '800080', gray: '808080', grey: '808080', navy: '000080', teal: '008080', maroon: '800000'
};

/** CSS 색 → 'RRGGBB'(모르면 undefined) */
export function hexColor(v: string | undefined): string | undefined {
  const s = String(v || '').trim().toLowerCase();
  if (!s || s === 'transparent' || s === 'inherit' || s === 'initial') return undefined;
  if (NAMED[s]) return NAMED[s];
  let m = /^#([0-9a-f]{6})$/.exec(s);
  if (m) return m[1].toUpperCase();
  m = /^#([0-9a-f]{3})$/.exec(s);
  if (m) return m[1].split('').map((c) => c + c).join('').toUpperCase();
  m = /^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*(?:,\s*([\d.]+)\s*)?\)$/.exec(s);
  if (m) {
    if (m[4] !== undefined && Number(m[4]) === 0) return undefined;
    return [m[1], m[2], m[3]].map((x) => Math.min(255, Number(x)).toString(16).padStart(2, '0')).join('').toUpperCase();
  }
  return undefined;
}

const FONT_KEYWORDS: { [k: string]: number } = { 'xx-small': 7, 'x-small': 8, small: 10, medium: 11, large: 14, 'x-large': 18, 'xx-large': 24 };
const FONT_TAG_SIZE = [0, 8, 10, 11, 14, 18, 24, 36];

/** CSS 글자 크기 → 반 포인트 */
export function halfPoints(v: string | undefined): number | undefined {
  const s = String(v || '').trim().toLowerCase();
  if (FONT_KEYWORDS[s]) return FONT_KEYWORDS[s] * 2;
  const m = /^([\d.]+)\s*(pt|px|em|rem)?$/.exec(s);
  if (!m) return undefined;
  const n = Number(m[1]);
  if (!isFinite(n) || n <= 0) return undefined;
  const pt = m[2] === 'px' ? n * 0.75 : m[2] === 'em' || m[2] === 'rem' ? n * 11 : n;
  return Math.max(10, Math.min(144, Math.round(pt * 2)));
}

function base64Bytes(b64: string): Uint8Array | undefined {
  try {
    const bin = typeof atob === 'function' ? atob(b64) : Buffer.from(b64, 'base64').toString('binary');
    const out = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out;
  } catch {
    return undefined;
  }
}

/** 그림 크기(픽셀): PNG·JPEG·GIF 머리에서 읽는다 */
export function imageSize(b: Uint8Array): { w: number; h: number } | undefined {
  if (b.length > 24 && b[0] === 0x89 && b[1] === 0x50) return { w: (b[16] << 24) | (b[17] << 16) | (b[18] << 8) | b[19], h: (b[20] << 24) | (b[21] << 16) | (b[22] << 8) | b[23] };
  if (b.length > 10 && b[0] === 0x47 && b[1] === 0x49) return { w: b[6] | (b[7] << 8), h: b[8] | (b[9] << 8) };
  if (b.length > 4 && b[0] === 0xff && b[1] === 0xd8) {
    let i = 2;
    while (i + 9 < b.length) {
      if (b[i] !== 0xff) {
        i++;
        continue;
      }
      const mk = b[i + 1];
      const len = (b[i + 2] << 8) | b[i + 3];
      if (mk >= 0xc0 && mk <= 0xcf && mk !== 0xc4 && mk !== 0xc8 && mk !== 0xcc) return { h: (b[i + 5] << 8) | b[i + 6], w: (b[i + 7] << 8) | b[i + 8] };
      i += 2 + len;
    }
  }
  return undefined;
}

// ---------------------------------------------------------------- 조각 쓰기

function rPr(st: IRunStyle): string {
  let x = '';
  if (st.b) x += '<w:b/><w:bCs/>';
  if (st.i) x += '<w:i/><w:iCs/>';
  if (st.s) x += '<w:strike/>';
  if (st.color) x += `<w:color w:val="${st.color}"/>`;
  if (st.sz) x += `<w:sz w:val="${st.sz}"/><w:szCs w:val="${st.sz}"/>`;
  if (st.u || st.link) x += '<w:u w:val="single"/>';
  if (st.fill) x += `<w:shd w:val="clear" w:color="auto" w:fill="${st.fill}"/>`;
  if (st.sup) x += '<w:vertAlign w:val="superscript"/>';
  else if (st.sub) x += '<w:vertAlign w:val="subscript"/>';
  return x ? `<w:rPr>${x}</w:rPr>` : '';
}

function textRun(t: string, st: IRunStyle): string {
  return `<w:r>${rPr(st)}<w:t xml:space="preserve">${xmlText(t)}</w:t></w:r>`;
}

function pXml(runs: string, ps: IParaStyle, keepEmpty = true): string {
  let pp = '';
  if (ps.border) pp += '<w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="999999"/></w:pBdr>';
  pp += '<w:spacing w:before="0" w:after="0" w:line="264" w:lineRule="auto"/>';
  if (ps.indent || ps.hanging) pp += `<w:ind w:left="${ps.indent || 0}"${ps.hanging ? ` w:hanging="${ps.hanging}"` : ''}/>`;
  if (ps.align) pp += `<w:jc w:val="${ps.align}"/>`;
  if (!runs && !keepEmpty) return '';
  return `<w:p><w:pPr>${pp}</w:pPr>${runs}</w:p>`;
}

const ALIGN: { [k: string]: string } = { left: 'left', start: 'left', center: 'center', right: 'right', end: 'right', justify: 'both' };

// ---------------------------------------------------------------- HTML → 문단

const BLOCKS = ['p', 'div', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'blockquote', 'pre', 'ul', 'ol', 'li', 'table', 'hr', 'section', 'article', 'header', 'footer'];

interface IConv {
  ctx: Ctx;
  /** 이 칸의 너비(twip): 그림·표 크기를 맞춘다 */
  width: number;
}

/** HTML 조각을 문단·표 XML 목록으로. prefix가 있으면 첫 문단 앞에 붙인다(부서 이름표) */
/** 표 앞 띄어쓰기(글자처럼 민 자리) 개수: 앞 형제가 공백 글뿐일 때만 */
export function leadSpaces(list: IHNode[], k: number): number {
  let n = 0;
  for (let i = k - 1; i >= 0; i--) {
    const x = list[i];
    if (x.tag !== '#text') break;
    const t = x.text || '';
    if (/[^\s\u00a0]/.test(t)) return 0;
    // 글 칸에서 띄어쓰기를 이어 누르면 &nbsp;와 공백이 섞여 들어간다(&nbsp;는 공백으로 풀릴 수 있다)
    n += (t.match(/[ \u00a0]/g) || []).length;
  }
  return n;
}
/** 띄어쓰기 한 칸 ≈ 4px = 60 twip */
const SPACE_TWIP = 60;

export function htmlToBlocks(html: string, conv: IConv, prefix?: string): string[] {
  const out: string[] = [];
  let tableIndent = 0;
  let runs = '';
  let pStyle: IParaStyle = {};
  let pending = prefix || '';
  let preMode = false;
  const flush = (force = false): void => {
    if (pending && runs) {
      runs = pending + runs;
      pending = '';
    }
    if (runs || force) out.push(pXml(runs, pStyle));
    runs = '';
  };
  /** 표·줄이 먼저 나오면 부서 이름표를 그 위에 따로 한 줄로(이름표가 표 아래에 찍혀 앞 부서 표로 보이지 않게) */
  const putTag = (): void => {
    if (!pending) return;
    out.push(pXml(pending, {}));
    pending = '';
  };
  const inline = (n: IHNode, st: IRunStyle): void => {
    if (n.tag === '#text') {
      let t = n.text || '';
      if (!preMode) t = t.replace(/[\s]+/g, ' ');
      if (!runs && !preMode) t = t.replace(/^ +/, '');
      if (!t) return;
      if (preMode && t.indexOf('\n') >= 0) {
        t.split('\n').forEach((part, i) => {
          if (i > 0) runs += '<w:r><w:br/></w:r>';
          if (part) runs += textRun(part, st);
        });
        return;
      }
      const r = textRun(t, st);
      runs += st.link ? `<w:hyperlink r:id="${conv.ctx.link(st.link)}">${r}</w:hyperlink>` : r;
      return;
    }
    if (n.tag === 'br') {
      runs += '<w:r><w:br/></w:r>';
      return;
    }
    if (n.tag === 'img') {
      runs += imageRun(n, conv);
      return;
    }
    const css = styleOf(n);
    const next: IRunStyle = { ...st };
    if (n.tag === 'b' || n.tag === 'strong' || /^(bold|[6-9]00)$/.test(css['font-weight'] || '')) next.b = true;
    if (css['font-weight'] === 'normal' || css['font-weight'] === '400') next.b = false;
    if (n.tag === 'i' || n.tag === 'em' || css['font-style'] === 'italic') next.i = true;
    if (n.tag === 'u' || /underline/.test(css['text-decoration'] || css['text-decoration-line'] || '')) next.u = true;
    if (n.tag === 's' || n.tag === 'strike' || n.tag === 'del' || /line-through/.test(css['text-decoration'] || css['text-decoration-line'] || '')) next.s = true;
    if (n.tag === 'sup') next.sup = true;
    if (n.tag === 'sub') next.sub = true;
    const color = hexColor(css.color || (n.tag === 'font' ? n.attrs.color : undefined));
    if (color) next.color = color;
    const fill = hexColor(css['background-color'] || css.background);
    if (fill && fill !== 'FFFFFF') next.fill = fill;
    if (n.tag === 'mark' && !fill) next.fill = 'FFFF00';
    const sz = halfPoints(css['font-size']) || (n.tag === 'font' && /^[1-7]$/.test(n.attrs.size || '') ? FONT_TAG_SIZE[Number(n.attrs.size)] * 2 : undefined);
    if (sz) next.sz = sz;
    if (n.tag === 'a' && /^(https?:|mailto:)/i.test(n.attrs.href || '')) next.link = n.attrs.href;
    // eslint-disable-next-line @typescript-eslint/no-use-before-define
    n.children.forEach((c) => (BLOCKS.indexOf(c.tag) >= 0 ? block(c, next, pStyle, 0) : inline(c, next)));
  };
  const block = (n: IHNode, st: IRunStyle, ps: IParaStyle, depth: number, listKind?: string, num?: number): void => {
    flush();
    const css = styleOf(n);
    const align = ALIGN[(css['text-align'] || n.attrs.align || '').toLowerCase()];
    const my: IParaStyle = { ...ps, ...(align ? { align } : {}) };
    if (n.tag === 'hr') {
      putTag();
      out.push(pXml('', { border: true }));
      return;
    }
    if (n.tag === 'table') {
      putTag();
      const avail = Math.max(1200, conv.width - (my.indent || 0));
      const ind = Math.min(Math.max(0, avail - 1200), tableIndent * SPACE_TWIP);
      tableIndent = 0;
      out.push(tableXml(n, conv, avail - ind, { indent: ind + (my.indent || 0), jc: ind ? undefined : my.align }));
      // 표 다음 문단이 표에 붙지 않게
      return;
    }
    if (n.tag === 'ul' || n.tag === 'ol') {
      let k = 0;
      n.children.forEach((c) => {
        if (c.tag === 'li') block(c, st, ps, depth + 1, n.tag, ++k);
        else if (c.tag === 'ul' || c.tag === 'ol') block(c, st, ps, depth + 1);
        else if (c.tag !== '#text' || (c.text || '').trim()) block({ tag: 'div', attrs: {}, children: [c] }, st, ps, depth);
      });
      return;
    }
    let runStyle = st;
    if (/^h[1-6]$/.test(n.tag)) runStyle = { ...st, b: true, sz: [0, 32, 28, 24, 22, 22, 22][Number(n.tag[1])] };
    if (n.tag === 'li') {
      const ind = 300 * depth;
      pStyle = { ...my, indent: (ps.indent || 0) + ind, hanging: 240 };
      runs = textRun(listKind === 'ol' ? `${num || 1}. ` : '• ', {});
    } else if (n.tag === 'blockquote') {
      pStyle = { ...my, indent: (ps.indent || 0) + 360 };
    } else pStyle = my;
    const keep = pStyle;
    const wasPre = preMode;
    if (n.tag === 'pre') preMode = true;
    const after = n.tag === 'li' ? { ...keep, hanging: 0 } : keep;
    /** first: 목록 항목의 첫 내용. 붙여 넣은 목록의 <li><p>글</p></li>는 점과 글이 한 줄이 되게 p·div를 풀어 이어 쓴다 */
    const kids = (list: IHNode[], first: boolean): void => {
      const at = first ? list.findIndex((c) => c.tag !== '#text' || !!(c.text || '').trim()) : -1;
      list.forEach((c, k) => {
        if (k < at) return;
        if (k === at && (c.tag === 'p' || c.tag === 'div')) {
          const al = ALIGN[(styleOf(c)['text-align'] || c.attrs.align || '').toLowerCase()];
          if (al) pStyle = { ...pStyle, align: al };
          kids(c.children, true);
          flush();
          pStyle = after;
          return;
        }
        if (c.tag === 'table') tableIndent = leadSpaces(list, k);
        if (BLOCKS.indexOf(c.tag) >= 0) {
          block(c, runStyle, after, depth);
          pStyle = after;
        } else inline(c, runStyle);
      });
    };
    kids(n.children, n.tag === 'li');
    preMode = wasPre;
    flush(n.tag === 'p' || n.tag === 'div' ? runs !== '' : false);
    pStyle = ps;
  };
  const root = parseHtml(html);
  root.children.forEach((c, k) => {
    if (c.tag === 'table') tableIndent = leadSpaces(root.children, k);
    if (BLOCKS.indexOf(c.tag) >= 0) block(c, {}, {}, 0);
    else inline(c, {});
  });
  flush();
  if (pending) out.unshift(pXml(pending, {}));
  return out;
}

function imageRun(n: IHNode, conv: IConv): string {
  const m = /^data:image\/(png|jpe?g|gif);base64,([A-Za-z0-9+/=\s]+)$/i.exec(n.attrs.src || '');
  if (!m) return textRun('[그림]', {});
  const bytes = base64Bytes(m[2].replace(/\s+/g, ''));
  if (!bytes) return textRun('[그림]', {});
  const ext = m[1].toLowerCase() === 'jpg' ? 'jpeg' : m[1].toLowerCase();
  const nat = imageSize(bytes) || { w: 400, h: 300 };
  const css = styleOf(n);
  const wantW = Number(String(css.width || n.attrs.width || '').replace(/px$/, '')) || nat.w;
  let w = wantW;
  let h = (nat.h * w) / Math.max(1, nat.w);
  // 칸 너비(twip → px: /15)를 넘지 않게
  const maxW = Math.max(60, Math.floor(conv.width / 15) - 10);
  if (w > maxW) {
    h = (h * maxW) / w;
    w = maxW;
  }
  const cx = Math.round(w * 9525);
  const cy = Math.round(h * 9525);
  const { id, n: k } = conv.ctx.image(bytes, ext);
  return (
    '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
    `<wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${k}" name="그림 ${k}"/>` +
    '<wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/></wp:cNvGraphicFramePr>' +
    '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    `<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${k}" name="image${k}.${ext}"/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="${id}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>` +
    '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'
  );
}

/** HTML 표 → Word 표(합친 칸: 가로 gridSpan, 세로 vMerge) */
function tableXml(n: IHNode, conv: IConv, width: number, o: { indent?: number; jc?: string } = {}): string {
  const rows: IHNode[] = [];
  const collect = (x: IHNode): void =>
    x.children.forEach((c) => {
      if (c.tag === 'tr') rows.push(c);
      else if (c.tag === 'thead' || c.tag === 'tbody' || c.tag === 'tfoot') collect(c);
    });
  collect(n);
  if (!rows.length) return pXml('', {});
  // 격자 채우기: grid[r][c] = { node, start, span } 또는 이어진 칸
  type Cell = { node: IHNode; span: number; rowspan: number; r: number; c: number };
  const grid: (Cell | { cont: Cell })[][] = [];
  rows.forEach((tr, r) => {
    grid[r] = grid[r] || [];
    let c = 0;
    tr.children
      .filter((x) => x.tag === 'td' || x.tag === 'th')
      .forEach((td) => {
        while (grid[r][c]) c++;
        const span = Math.max(1, Math.min(30, parseInt(td.attrs.colspan || '1', 10) || 1));
        const rowspan = Math.max(1, Math.min(rows.length - r, parseInt(td.attrs.rowspan || '1', 10) || 1));
        const cell: Cell = { node: td, span, rowspan, r, c };
        for (let dr = 0; dr < rowspan; dr++) {
          grid[r + dr] = grid[r + dr] || [];
          for (let dc = 0; dc < span; dc++) grid[r + dr][c + dc] = dr === 0 && dc === 0 ? cell : { cont: cell };
        }
        c += span;
      });
  });
  const cols = Math.max(1, ...grid.map((g) => g.length));
  // 끌어서 정한 칸 너비(<col style="width: px">): 1px = 15 twip, 칸 너비를 넘으면 비율대로 줄인다
  const cg = n.children.find((c) => c.tag === 'colgroup');
  const px = cg ? cg.children.filter((c) => c.tag === 'col').map((c) => parseFloat((styleOf(c).width || '').replace(/px$/, '')) || 0) : [];
  let ws: number[];
  if (px.length === cols && px.every((v) => v > 0)) {
    const tw = px.map((v) => Math.round(v * 15));
    const sum = tw.reduce((a, b) => a + b, 0);
    const k = sum > width ? width / sum : 1;
    ws = tw.map((v) => Math.max(200, Math.floor(v * k)));
  } else ws = new Array(cols).fill(Math.floor(width / cols));
  const spanW = (c: number, span: number): number => ws.slice(c, c + span).reduce((a, b) => a + b, 0);
  const total = ws.reduce((a, b) => a + b, 0);
  const border = '<w:tblBorders>' + ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((b) => `<w:${b} w:val="single" w:sz="4" w:space="0" w:color="808080"/>`).join('') + '</w:tblBorders>';
  const place = (o.jc && o.jc !== 'left' && o.jc !== 'both' ? `<w:jc w:val="${o.jc}"/>` : '') + (o.indent ? `<w:tblInd w:w="${Math.round(o.indent)}" w:type="dxa"/>` : '');
  let x = `<w:tbl><w:tblPr><w:tblW w:w="${total}" w:type="dxa"/>${place}${border}<w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="60" w:type="dxa"/><w:right w:w="60" w:type="dxa"/></w:tblCellMar></w:tblPr>`;
  x += `<w:tblGrid>${ws.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>`;
  grid.forEach((g, r) => {
    const h = parseFloat((styleOf(rows[r]).height || '').replace(/px$/, '')) || 0;
    x += h > 0 ? `<w:tr><w:trPr><w:trHeight w:val="${Math.round(Math.min(800, h) * 15)}" w:hRule="atLeast"/></w:trPr>` : '<w:tr>';
    let c = 0;
    while (c < cols) {
      const v = g[c];
      if (!v) {
        x += `<w:tc><w:tcPr><w:tcW w:w="${ws[c]}" w:type="dxa"/></w:tcPr><w:p/></w:tc>`;
        c++;
        continue;
      }
      const cell = 'cont' in v ? v.cont : v;
      const top = !('cont' in v);
      if ('cont' in v && cell.r === r) {
        // 같은 줄 가로 이어짐: 첫 칸이 gridSpan으로 차지
        c++;
        continue;
      }
      const css = styleOf(cell.node);
      const fill = hexColor(css['background-color'] || css.background);
      const cw = spanW(cell.c, cell.span);
      let pr = `<w:tcW w:w="${cw}" w:type="dxa"/>`;
      if (cell.span > 1) pr += `<w:gridSpan w:val="${cell.span}"/>`;
      if (cell.rowspan > 1) pr += top ? '<w:vMerge w:val="restart"/>' : '<w:vMerge/>';
      if (fill) pr += `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`;
      pr += '<w:vAlign w:val="center"/>';
      let body = '';
      if (top) {
        const inner = htmlToBlocks(cellInnerHtml(cell.node), { ctx: conv.ctx, width: cw - 120 });
        body = inner.join('');
        if (cell.node.tag === 'th') body = body.replace(/<w:r>(<w:rPr>)?/g, (m0, p1) => (p1 ? '<w:r><w:rPr><w:b/>' : '<w:r><w:rPr><w:b/></w:rPr>'));
      }
      // 칸은 문단으로 끝나야 한다
      if (!body || !/<\/w:p>$/.test(body)) body += '<w:p/>';
      x += `<w:tc><w:tcPr>${pr}</w:tcPr>${body}</w:tc>`;
      c += cell.span;
    }
    x += '</w:tr>';
  });
  return `${x}</w:tbl>`;
}

/** 나무를 다시 HTML로(표 칸 안을 같은 변환기에 넣으려고) */
function cellInnerHtml(n: IHNode): string {
  const esc = (s: string): string => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const attr = (a: { [k: string]: string }): string =>
    Object.keys(a)
      .map((k) => ` ${k}="${a[k].replace(/&/g, '&amp;').replace(/"/g, '&quot;')}"`)
      .join('');
  const out = (x: IHNode): string =>
    x.tag === '#text' ? esc(x.text || '') : ['br', 'img', 'hr'].indexOf(x.tag) >= 0 ? `<${x.tag}${attr(x.attrs)}>` : `<${x.tag}${attr(x.attrs)}>${x.children.map(out).join('')}</${x.tag}>`;
  return n.children.map(out).join('');
}

// ---------------------------------------------------------------- 문서

export interface IWpDocInput {
  monday: string;
  depts: IWpDept[];
  entries: { [id: string]: IWpEntry };
  /** 날짜(YYYY-MM-DD) → 학사 일정 이름들(종일 일정) */
  events?: { [date: string]: string[] };
}

function cell(width: number, body: string, o: { fill?: string; center?: boolean } = {}): string {
  return (
    `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${o.fill ? `<w:shd w:val="clear" w:color="auto" w:fill="${o.fill}"/>` : ''}<w:vAlign w:val="${o.center ? 'center' : 'top'}"/></w:tcPr>` +
    `${body || '<w:p/>'}</w:tc>`
  );
}

export function buildWeeklyXml(inp: IWpDocInput, ctx: Ctx = new Ctx()): string {
  const { monday } = inp;
  const rows = combinedRows(inp.depts, inp.entries);
  const bodyW = COL_BODY - 216;
  const deptBlocks = (items: typeof rows.note, lead: string[]): string => {
    const parts: string[] = lead.map((t) => pXml(textRun(t, { b: true, color: '1F4E79' }), {}));
    items.forEach((it, k) => {
      const tag = textRun(`<${it.tag}> `, { b: true });
      const blocks = htmlToBlocks(it.html, { ctx, width: bodyW }, tag);
      // 부서 사이 한 줄 띄움(예전 파일처럼)
      if (k > 0 || lead.length) parts.push(pXml('', {}));
      parts.push(...blocks);
    });
    return parts.join('');
  };
  const dayCell = (t: string): string => cell(COL_DAY, pXml(textRun(t, { b: true, sz: 26 }), { align: 'center' }), { center: true });
  let tbl =
    '<w:tbl><w:tblPr>' +
    `<w:tblW w:w="${COL_DAY + COL_BODY}" w:type="dxa"/><w:jc w:val="center"/>` +
    '<w:tblBorders>' + ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((b) => `<w:${b} w:val="single" w:sz="${b.indexOf('inside') === 0 ? 4 : 12}" w:space="0" w:color="000000"/>`).join('') + '</w:tblBorders>' +
    '<w:tblLayout w:type="fixed"/><w:tblCellMar><w:top w:w="57" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="57" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar>' +
    `</w:tblPr><w:tblGrid><w:gridCol w:w="${COL_DAY}"/><w:gridCol w:w="${COL_BODY}"/></w:tblGrid>`;
  tbl +=
    '<w:tr><w:trPr><w:tblHeader/></w:trPr>' +
    cell(COL_DAY, pXml(textRun('요일', { b: true, sz: 24 }), { align: 'center' }), { fill: 'D9D9D9', center: true }) +
    cell(COL_BODY, pXml(textRun('추 진 업 무', { b: true, sz: 24 }), { align: 'center' }), { fill: 'D9D9D9', center: true }) +
    '</w:tr>';
  for (let i = 0; i < 5; i++) {
    const date = (() => {
      const d = new Date(Number(monday.slice(0, 4)), Number(monday.slice(5, 7)) - 1, Number(monday.slice(8, 10)) + i);
      return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
    })();
    const line = wpEventLine(inp.events && inp.events[date]);
    const ev = line ? [line] : [];
    tbl += '<w:tr><w:trPr><w:cantSplit/></w:trPr>' + dayCell(dayLabel(monday, i)) + cell(COL_BODY, deptBlocks(rows.days[i], ev)) + '</w:tr>';
  }
  tbl += '<w:tr>' + dayCell('기타') + cell(COL_BODY, deptBlocks(rows.note, [])) + '</w:tr>';
  tbl += '</w:tbl>';

  const title = pXml(textRun('주간 업무 계획', { b: true, sz: 40 }), { align: 'center' });
  const sub =
    '<w:p><w:pPr><w:tabs><w:tab w:val="right" w:pos="8820"/></w:tabs><w:spacing w:before="120" w:after="120"/></w:pPr>' +
    textRun(`${schoolYearOf(monday)}학년도`, { b: true, sz: 22 }) +
    '<w:r><w:tab/></w:r>' +
    textRun(weekRangeText(monday), { b: true, sz: 22 }) +
    '</w:p>';
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
    'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    `<w:body>${title}${sub}${tbl}<w:p/>` +
    '<w:sectPr><w:pgSz w:w="11909" w:h="16834"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="851" w:footer="992" w:gutter="0"/></w:sectPr>' +
    '</w:body></w:document>'
  );
}

const STYLES =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
  `<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="${FONT}" w:hAnsi="${FONT}" w:eastAsia="${EA_FONT}" w:cs="${FONT}"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="ko-KR" w:eastAsia="ko-KR"/></w:rPr></w:rPrDefault>` +
  '<w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="264" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>' +
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' +
  '<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>' +
  '</w:styles>';

function contentTypes(exts: string[]): string {
  const img = exts
    .filter((e, i) => exts.indexOf(e) === i)
    .map((e) => `<Default Extension="${e}" ContentType="image/${e}"/>`)
    .join('');
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    img +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
    '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
    '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
    '</Types>'
  );
}

const ROOT_RELS =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
  '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
  '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
  '</Relationships>';

function docRels(extra: string[]): string {
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
    extra.join('') +
    '</Relationships>'
  );
}

function coreXml(title: string, at: Date): string {
  const iso = isNaN(at.getTime()) ? new Date(0).toISOString() : at.toISOString();
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
    `<dc:title>${xmlText(title)}</dc:title>` +
    `<dcterms:created xsi:type="dcterms:W3CDTF">${iso.replace(/\.\d+Z$/, 'Z')}</dcterms:created>` +
    '</cp:coreProperties>'
  );
}

/** docx 안 파일들(글 파일은 문자열, 그림은 바이트) */
export function weeklyParts(inp: IWpDocInput, at: Date = new Date()): { [path: string]: string | Uint8Array } {
  const ctx = new Ctx();
  const doc = buildWeeklyXml(inp, ctx);
  const parts: { [path: string]: string | Uint8Array } = {
    '[Content_Types].xml': contentTypes(ctx.media.map((m) => m.ext)),
    '_rels/.rels': ROOT_RELS,
    'word/_rels/document.xml.rels': docRels(ctx.rels),
    'word/document.xml': doc,
    'word/styles.xml': STYLES,
    'docProps/core.xml': coreXml(`주간 업무 계획 ${weekRangeText(inp.monday)}`, at)
  };
  ctx.media.forEach((m) => (parts[`word/media/${m.name}`] = m.bytes));
  return parts;
}

export async function buildWeeklyDocx(inp: IWpDocInput): Promise<ArrayBuffer> {
  const JSZip = await loadJSZip();
  const zip = new JSZip();
  const parts = weeklyParts(inp);
  for (const k of Object.keys(parts)) zip.file(k, parts[k]);
  return zip.generateAsync({ type: 'arraybuffer', mimeType: DOCX_TYPE, compression: 'DEFLATE' });
}
