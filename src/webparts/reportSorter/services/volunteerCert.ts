import { IStudent, pad2, toStudentId } from './classify';
import { loadJSZip } from './zip';
import { IVol, IVolStudent, addStudents, cleanName, okHours, tidyHours } from './volunteer';

/**
 * 봉사활동 확인서 읽기: 파일 → 표의 줄 → 활동 일시·장소·내용·학생 명부 → 학생 명단과 맞추기.
 * hwpx는 압축을 풀어 표를 바로 읽고, hwp·PDF·그림은 웹에만 있는 읽기 도구(web/certReaders.ts)를 쓴다.
 * 모두 선생님 브라우저 안에서 읽는다(파일이나 학생 정보를 밖으로 보내지 않음).
 */

export interface ICertCell {
  /** 표에서의 칸 번호(왼쪽부터) */
  c: number;
  text: string;
}
export type ICertRow = ICertCell[];

export interface ICertPerson {
  g?: number;
  cls?: number;
  num?: number;
  name: string;
  h?: number;
}

/** 확인서에서 읽은 것(못 읽은 칸은 비어 있음) */
export interface ICertRead {
  title?: string;
  from: string;
  to: string;
  /** 뒤에 다른 날이 더 적혀 있는데 읽지 못함(하루짜리로 보지 않는다) */
  more?: boolean;
  hours?: number;
  place: string;
  what: string;
  cat: string;
  people: ICertPerson[];
}

export interface ICertPage {
  rows: ICertRow[];
  /** 화면에 보여 줄 그림(PDF·사진) */
  image?: string;
}

export interface ICertFile {
  pages: ICertPage[];
  /** 글자를 그림에서 읽었는가(틀릴 수 있으니 꼭 견줘 보라고 안내) */
  ocr: boolean;
  /** 표를 찾지 못한 쪽(1부터) */
  noTable?: number[];
  /** 앞의 몇 쪽만 읽었을 때 그 파일의 모든 쪽 수 */
  total?: number;
}

/** 읽지 못한 쪽 안내(선생님께 보일 글). name: 여러 파일을 함께 올렸을 때 파일 이름 */
export function certSkips(f: ICertFile, name?: string): string[] {
  const out: string[] = [];
  if (f.noTable && f.noTable.length) out.push(`${f.noTable.join(', ')}쪽에서는 표를 찾지 못했습니다.`);
  if (f.total && f.total > f.pages.length) out.push(`${f.pages.length}쪽까지만 읽었습니다(모두 ${f.total}쪽).`);
  return name ? out.map((t) => `${name}: ${t}`) : out;
}

/** 웹 버전에만 넣는 무거운 읽기 도구 */
export interface ICertReaders {
  hwpToHwpx(data: ArrayBuffer): Promise<ArrayBuffer>;
  readPdf(data: ArrayBuffer, onStatus: (s: string) => void): Promise<ICertFile>;
  readImage(file: Blob, onStatus: (s: string) => void): Promise<ICertFile>;
  /** 확인서가 아닌 자료(시간표 짜기의 시수표 등): 표와 글을 있는 그대로 줄로 */
  readPlain?(file: File, pdf: boolean, onStatus: (s: string) => void): Promise<ICertFile>;
}

let loader: (() => Promise<ICertReaders>) | undefined;
export function setCertReaders(fn: (() => Promise<ICertReaders>) | undefined): void {
  loader = fn;
}
export const CERT_ACCEPT = '.hwpx,.hwp,.pdf,.png,.jpg,.jpeg';
const NO_TOOL = '이 화면(SharePoint 페이지)에서는 이 파일을 읽을 수 없습니다. Teams 앱이나 웹 주소에서 열거나 직접 적어 주세요.';
/** 읽지 못한 까닭(선생님께 보일 글) */
export class CertReadError extends Error {
  constructor(msg: string) {
    super(msg);
    Object.setPrototypeOf(this, CertReadError.prototype);
    this.name = 'CertReadError';
  }
}

/** 무거운 읽기 도구를 받아 온다 */
export async function loadCertReaders(): Promise<ICertReaders> {
  if (!loader) throw new CertReadError(NO_TOOL);
  try {
    return await loader();
  } catch {
    throw new CertReadError('읽는 도구를 받지 못했습니다. 인터넷 연결을 확인하고 다시 올리거나 직접 적어 주세요.');
  }
}

const extOf = (n: string): string => (/\.([a-z0-9]+)$/i.exec(n) || ['', ''])[1].toLowerCase();
export const isCertFile = (n: string): boolean => ['hwpx', 'hwp', 'pdf', 'png', 'jpg', 'jpeg'].indexOf(extOf(n)) >= 0;

const squash = (t: string): string => String(t || '').normalize('NFKC').replace(/\s+/g, '');

// ---------------------------------------------------------------- hwpx

const unesc = (t: string): string =>
  t
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#x([0-9a-f]+);/gi, (_, h: string) => String.fromCharCode(parseInt(h, 16)))
    .replace(/&#(\d+);/g, (_, d: string) => String.fromCharCode(Number(d)))
    .replace(/&amp;/g, '&');

/** 문단들의 글자(문단 사이는 줄바꿈) */
function paraText(xml: string): string {
  const out: string[] = [];
  xml.split(/<\/hp:p>/).forEach((p) => {
    const parts: string[] = [];
    const re = /<hp:t(?:\s[^>]*)?>([\s\S]*?)<\/hp:t>|<hp:(?:lineBreak|tab)\b[^>]*>/g;
    let m = re.exec(p);
    while (m) {
      parts.push(m[1] === undefined ? ' ' : unesc(m[1].replace(/<\/?hp:markpen[^>]*>/g, '').replace(/<[^>]+>/g, ' ')));
      m = re.exec(p);
    }
    if (parts.length) out.push(parts.join(''));
  });
  return out.join('\n').trim();
}

/** 같은 이름의 태그가 겹쳐 있어도 짝을 맞춰 바깥 것부터 자른다 */
function blocks(xml: string, tag: 'tbl' | 'tc'): { start: number; end: number; body: string }[] {
  const re = tag === 'tbl' ? /<(\/?)hp:tbl(?=[\s>/])[^>]*>/g : /<(\/?)hp:tc(?=[\s>/])[^>]*>/g;
  const out: { start: number; end: number; body: string }[] = [];
  let depth = 0;
  let start = 0;
  let m = re.exec(xml);
  while (m) {
    if (m[0].slice(-2) === '/>') {
      m = re.exec(xml);
      continue;
    }
    if (!m[1]) {
      if (!depth++) start = m.index;
    } else if (depth > 0 && !--depth) out.push({ start, end: re.lastIndex, body: xml.slice(start, re.lastIndex) });
    m = re.exec(xml);
  }
  return out;
}

/** hwpx 본문(section XML)의 표를 줄로. 표 밖의 문단은 한 칸짜리 줄로 넣는다. 칸 안에 든 표는 뒤에 따로 읽는다. span = 합친 칸의 글을 그 자리마다 되풀이하고 표 이름도 읽는다(시수표) */
export function hwpxRows(xml: string, span: boolean = false): ICertRow[] {
  const out: ICertRow[] = [];
  const text = (t: string): void => {
    paraText(t)
      .split('\n')
      .forEach((l) => l.trim() && out.push([{ c: 0, text: l.trim() }]));
  };
  let at = 0;
  blocks(xml, 'tbl').forEach((tb) => {
    text(xml.slice(at, tb.start));
    at = tb.end;
    const inner = tb.body.slice(tb.body.indexOf('>') + 1);
    const rows: { [r: number]: ICertRow } = {};
    const nested: string[] = [];
    if (span) text(inner.split(/<hp:tr[\s>]/)[0]);
    blocks(inner, 'tc').forEach((tc) => {
      let body = tc.body;
      blocks(body, 'tbl').forEach((n) => {
        nested.push(n.body);
        body = body.replace(n.body, '');
      });
      const m = /<hp:cellAddr[^>]*colAddr="(\d+)"[^>]*rowAddr="(\d+)"/.exec(body);
      if (!m) return;
      const r = Number(m[2]);
      const over = (k: string): number => (span ? Math.min(400, Number((new RegExp(`<hp:cellSpan[^>]*${k}="(\\d+)"`).exec(body) || [])[1]) || 1) : 1);
      const word = paraText(body);
      const [down, wide] = [over('rowSpan'), over('colSpan')];
      for (let i = 0; i < down; i++) for (let j = 0; j < wide; j++) (rows[r + i] = rows[r + i] || []).push({ c: Number(m[1]) + j, text: word });
    });
    Object.keys(rows)
      .map(Number)
      .sort((a, b) => a - b)
      .forEach((r) => out.push(rows[r].sort((a, b) => a.c - b.c)));
    nested.forEach((n) => hwpxRows(n, span).forEach((r) => out.push(r)));
  });
  text(xml.slice(at));
  return out;
}

async function readHwpx(data: ArrayBuffer, span: boolean): Promise<ICertFile> {
  const JSZip = await loadJSZip();
  let zip;
  try {
    zip = await JSZip.loadAsync(data);
  } catch {
    throw new CertReadError('hwpx 파일을 열지 못했습니다. 한글에서 열리는지 확인하고 다시 저장해 올려 주세요.');
  }
  const names = Object.keys(zip.files).filter((n) => /^Contents\/section\d+\.xml$/i.test(n)).sort((a, b) => Number(a.replace(/\D/g, '')) - Number(b.replace(/\D/g, '')));
  const list = zip.files['META-INF/manifest.xml'];
  const locked = !!list && (await list.async('string')).indexOf('encryption-data') >= 0;
  if (!names.length || locked) throw new CertReadError(locked ? '암호가 걸린 파일입니다. 암호를 풀어 다시 저장해 올려 주세요.' : 'hwpx 파일에서 본문을 찾지 못했습니다. 암호가 걸려 있으면 풀어서 다시 저장해 주세요.');
  const rows: ICertRow[] = [];
  for (const n of names) hwpxRows(await zip.files[n].async('string'), span).forEach((r) => rows.push(r));
  return { pages: [{ rows }], ocr: false };
}

/** 확인서 파일을 읽는다. 읽을 수 없는 파일이면 CertReadError(파일은 그대로 보관하고 직접 적게) */
export async function readCertFile(file: File, onStatus: (s: string) => void = () => undefined, span: boolean = false): Promise<ICertFile> {
  const ext = extOf(file.name);
  if (!isCertFile(file.name)) throw new CertReadError('hwp, hwpx, pdf, 사진(jpg, png)만 읽을 수 있습니다.');
  if (file.size > 40 * 1024 * 1024) throw new CertReadError('파일이 너무 큽니다(40MB까지). 확인서만 따로 스캔해 올려 주세요.');
  onStatus('확인서를 읽는 중...');
  if (ext === 'hwpx') return readHwpx(await file.arrayBuffer(), span);
  onStatus('읽는 도구를 준비하는 중...');
  const tool = await loadCertReaders();
  if (ext === 'hwp') {
    onStatus('한글 파일을 여는 중(처음에는 조금 걸립니다)...');
    let x: ArrayBuffer;
    try {
      x = await tool.hwpToHwpx(await file.arrayBuffer());
    } catch {
      throw new CertReadError('hwp 파일을 열지 못했습니다. 암호가 있으면 풀고, 한글에서 hwpx나 PDF로 저장해 다시 올려 주세요.');
    }
    return readHwpx(x, span);
  }
  if (ext === 'pdf') return tool.readPdf(await file.arrayBuffer(), onStatus);
  return tool.readImage(file, onStatus);
}

// ---------------------------------------------------------------- 표 → 내용

const iso = (y: number, m: number, d: number): string => {
  if (y < 2000 || y > 2099 || m < 1 || m > 12 || d < 1 || d > new Date(y, m, 0).getDate()) return '';
  return `${y}-${pad2(m)}-${pad2(d)}`;
};

/** 첫 날짜 뒤에 더 적힌 날 */
const MORE_DAY = [
  // 물결·쉼표·'부터' 다음의 '2026. 5. 14.', '14일', '5. 14.', '5/14', '14.', '14(목)'
  /(?:[~∼〜–—,、·ㆍ/&-]|및|와|과|부터)\s*['‘’]?(?:20\d{2}\s*(?:년|[./-])\s*\d{1,2}\s*[월./-]|\d{1,2}\s*[월일]|(?:1[0-2]|0?[1-9])\s*[./-]\s*(?:[12]\d|3[01]|0?[1-9])(?![\d:])|\d{1,2}\s*\.(?!\d)|\d{1,2}\s*\([월화수목금토일]\))/,
  /[,、]\s*\d{1,2}(?=\s*(?:[,、~∼〜]|$))/,
  // 줄만 바꿔 이어 적은 날
  /\d{1,2}\s*월\s*\d{1,2}\s*일/,
  /[\s)](?:1[0-2]|0?[1-9])\s*\.\s*(?:[12]\d|3[01]|0?[1-9])\s*\.(?!\d)/,
  // 첫 날짜 바로 뒤 '~13'
  /^\s*(?:\([월화수목금토일]\)\s*)?[~∼〜–—]\s*\d{1,2}(?!\d|\.\d)/
];
/** 첫 날짜 뒤에 다른 날이 더 적혀 있는지(시각·교시·시간·'1일'은 뺀다) */
const moreDays = (tail: string): boolean => {
  const t = tail
    .replace(/\d{1,2}\s*:\s*\d{2}|\d{1,2}\s*시(?!간)(?:\s*\d{1,2}\s*분)?/g, ' ')
    .replace(/(?:\d{1,2}\s*[,、·ㆍ~∼〜-]\s*)*\d{1,2}\s*교시|\d+(?:\.\d+)?\s*\)?\s*(?:시간|분|명|회)/g, ' ')
    .replace(/(^|[^\d~∼〜월\s])\s*1일/g, ' ');
  return MORE_DAY.some((re) => re.test(t));
};

/** '2026년 3월 9일 ~ 2026년 12월 18일 총 ( 10 또는 5 )시간' → 날짜·시간 */
export function readWhen(text: string): { from: string; to: string; more?: boolean; hours?: number } {
  const t = String(text || '').normalize('NFKC').replace(/\s+/g, ' ');
  // 스캔에서 읽은 글은 사이에 점이 끼거나 '일'이 다른 글자로 읽힐 수 있다(2026년 . 3월 . 9밀)
  const full = /(20\d{2})\s*(?:년|[.\-/])[\s.,]*(\d{1,2})\s*(?:월|[.\-/])[\s.,]*(\d{1,2})\s*(?:일|\.)?/g;
  const dates: string[] = [];
  let year = 0;
  let end = 0;
  let more = false;
  let m = full.exec(t);
  while (m) {
    const d = iso(Number(m[1]), Number(m[2]), Number(m[3]));
    if (d) {
      dates.push(d);
      year = Number(m[1]);
      end = full.lastIndex;
    }
    m = full.exec(t);
  }
  if (dates.length === 1) {
    // 뒤 날짜에 해가 없는 모양: 2026. 3. 9. ~ 12. 18. / ~ 18일 / ~ 13.(금) / 2026-03-09 ~ 03-13
    const tail = t.slice(end);
    const md =
      /^[^~∼〜-]*[~∼〜-]\s*(\d{1,2})\s*(?:월|[./])\s*(\d{1,2})(?!\d|\s*시간)/.exec(tail) || /^[^~∼〜-]*[~∼〜]\s*(\d{1,2})\s*-\s*(\d{1,2})(?!\d|\s*[:시교])/.exec(tail);
    const only = /^[^~∼〜-]*[~∼〜-]\s*(\d{1,2})\s*(?:일|\.?\s*\(\s*[월화수목금토일]\s*\))/.exec(tail) || /^[^~∼〜-]*[~∼〜]\s*(\d{1,2})\s*\.(?!\d)/.exec(tail);
    let d = '';
    if (md) {
      d = iso(year, Number(md[1]), Number(md[2]));
      if (d && d < dates[0]) d = iso(year + 1, Number(md[1]), Number(md[2]));
    } else if (only) d = iso(year, Number(dates[0].slice(5, 7)), Number(only[1]));
    // 앞 날짜보다 이르면('3월 28일 ~ 3일') 잘못 읽은 것이다
    if (d && d >= dates[0]) dates.push(d);
    else more = moreDays(tail);
  }
  // '10 또는 5'처럼 여럿이면 쓰지 않는다(학생마다 다름)
  // '1.5시간', '3시간 30분', '90분'은 읽지 않고 비워 둔다
  const bare = t.replace(/\d{1,2}\s*:\s*\d{2}/g, ' ').replace(/\d+\.\d+\s*\)?\s*시간|\d+\s*시간\s*\d+\s*분/g, ' ');
  const hm =
    /(?:총|합계|계)\s*:?\s*\(?\s*(\d{1,3})\s*\)?\s*시간/.exec(bare) || /\(\s*(\d{1,3})\s*\)?\s*시간/.exec(bare) || (/또는/.test(bare) ? null : /(?:^|[^\d])(\d{1,3})\s*시간/.exec(bare));
  const h = hm ? Number(hm[1]) : undefined;
  const list = dates.sort();
  return { from: list[0] || '', to: list.length > 1 ? list[list.length - 1] : '', ...(more ? { more } : {}), ...(okHours(h) ? { hours: h } : {}) };
}

const CATS: { name: string; re: RegExp }[] = [
  { name: '이웃돕기활동', re: /이웃[돕둡]기(?:활동)?\(([^)]{0,4})\)/ },
  { name: '환경보호활동', re: /환경보호(?:활동)?\(([^)]{0,4})\)/ },
  { name: '캠페인활동', re: /캠페인(?:활동)?\(([^)]{0,4})\)/ },
  { name: '기타', re: /기타(?:활동)?\(([^)]{0,4})\)/ }
];
/** '환경보호 활동 ( O )'처럼 표시한 활동 영역 */
export function readCat(text: string): string {
  const t = squash(text);
  return CATS.filter((c) => {
    const m = c.re.exec(t);
    return !!m && /[Oo0○◯●◎✓✔√Vv]/.test(m[1]);
  })
    .map((c) => c.name)
    .join(', ');
}

export type Col = 'g' | 'cls' | 'num' | 'id' | 'name' | 'h' | 'x';
/** 명부 제목 칸 → 무엇인지 */
export function colOf(text: string): Col {
  const t = squash(text);
  if (/학번/.test(t)) return 'id';
  if (/^학년$/.test(t)) return 'g';
  if (/^반$/.test(t)) return 'cls';
  if (/^번호?$/.test(t)) return 'num';
  if (/^(학생)?(성명|이름)$/.test(t)) return 'name';
  if (/시간/.test(t) && t.length <= 8) return 'h';
  return 'x';
}

/** 칸 수만 아는 표(제목을 못 읽음)의 짐작: 학교 양식은 학년·반·번호·성명·활동시간·활동평가가 좌우 두 벌 */
export const STANDARD: { [n: number]: Col[] } = {
  12: ['g', 'cls', 'num', 'name', 'h', 'x', 'g', 'cls', 'num', 'name', 'h', 'x'],
  10: ['g', 'cls', 'num', 'name', 'h', 'g', 'cls', 'num', 'name', 'h'],
  6: ['g', 'cls', 'num', 'name', 'h', 'x'],
  5: ['g', 'cls', 'num', 'name', 'h']
};

/** 숫자 칸(그림에서 읽을 때 O·l을 0·1로) */
const toNum = (t: string): number | undefined => {
  const s = squash(t).replace(/[OoQ]/g, '0').replace(/[lI|]/g, '1').replace(/[^\d]/g, '');
  return s ? Number(s) : undefined;
};
/** 시간 칸: 숫자가 한 덩이일 때만('2.5', '3시간 30분', '10(5)', '90분'은 비워 두고 선생님이 정하게) */
const toHours = (t: string): number | undefined => {
  const s = squash(t).replace(/[OoQ]/g, '0').replace(/[lI|]/g, '1');
  const m = s.match(/\d+/g);
  return m && m.length === 1 && m[0].length <= 3 && !/분/.test(s) ? Number(m[0]) : undefined;
};
/** 이름 칸: 한글(또는 영문)만 남긴다 */
const toName = (t: string): string => {
  const s = String(t || '').normalize('NFC').replace(/\s+/g, ' ').trim();
  const han = s.replace(/[^가-힣]/g, '');
  return han || (/[A-Za-z]{2}/.test(s) ? s.replace(/[^A-Za-z .'-]/g, '').trim() : '');
};

function peopleIn(row: ICertRow, cols: { [c: number]: Col }): ICertPerson[] {
  const out: ICertPerson[] = [];
  let cur: ICertPerson = { name: '' };
  let seen: Col[] = [];
  const push = (): void => {
    if (cur.name || (cur.g !== undefined && cur.cls !== undefined && cur.num !== undefined)) out.push(cur);
    cur = { name: '' };
    seen = [];
  };
  row.forEach((cell) => {
    const col = cols[cell.c];
    if (!col || col === 'x') return;
    // 같은 제목이 다시 나오면 오른쪽 명부
    if (seen.indexOf(col) >= 0) push();
    seen.push(col);
    if (col === 'name') cur.name = toName(cell.text);
    else if (col === 'id') {
      const s = squash(cell.text).replace(/\D/g, '');
      if (/^[1-3]\d{4}$/.test(s)) {
        cur.g = Number(s.charAt(0));
        cur.cls = Number(s.slice(1, 3));
        cur.num = Number(s.slice(3));
      }
    } else if (col === 'h') {
      const n = toHours(cell.text);
      if (okHours(n)) cur.h = n;
    } else {
      const n = toNum(cell.text);
      if (n !== undefined) cur[col as 'g' | 'cls' | 'num'] = n;
    }
  });
  push();
  return out;
}

/** 읽은 줄에서 확인서 내용을 뽑는다 */
export function interpretCert(pages: ICertPage[]): ICertRead {
  const out: ICertRead = { from: '', to: '', place: '', what: '', cat: '', people: [] };
  let cols: { [c: number]: Col } | undefined;
  let headLen = 0;
  const before: string[] = [];
  pages.forEach((pg) => {
    pg.rows.forEach((row) => {
      const texts = row.map((c) => c.text);
      const kinds = row.map((c) => colOf(c.text));
      // 명부 제목 줄
      if (kinds.indexOf('name') >= 0 && (kinds.indexOf('id') >= 0 || kinds.indexOf('num') >= 0 || kinds.indexOf('g') >= 0) && row.length >= 3) {
        const next: { [c: number]: Col } = {};
        row.forEach((c, i) => (next[c.c] = kinds[i]));
        // 그림에서 읽은 제목이 일부 틀렸으면 학교 양식과 맞춰 채운다
        const form = STANDARD[row.length];
        const good = kinds.filter((k) => k !== 'x').length;
        if (form && good >= 3 && form.every((k, i) => kinds[i] === 'x' || kinds[i] === k)) row.forEach((c, i) => (next[c.c] = form[i]));
        cols = next;
        headLen = row.length;
        return;
      }
      const std = STANDARD[row.length];
      if (std && row.length !== headLen) {
        // 제목을 못 읽었거나 다음 쪽의 칸 수가 다르지만 명부 모양인 줄(학년·반이 숫자, 이름이 한글)
        const g = toNum(row[0].text);
        if (g && g <= 3 && toNum(row[1].text) !== undefined && toName(row[3].text).length >= 2) {
          const guess: { [c: number]: Col } = {};
          row.forEach((c, i) => (guess[c.c] = std[i]));
          cols = guess;
          headLen = row.length;
        }
      }
      if (cols && row.length > 2 && row.length >= headLen - 2) {
        peopleIn(row, cols).forEach((p) => out.people.push(p));
        return;
      }
      if (cols && row.length === 1) return; // 명부 아래(제출 문장·제출일)는 보지 않는다
      before.push(texts.join(' '));
      let first = String(texts[0] || '').replace(/\s*활동\s*인원\s*명부[\s\S]*$/, '').trim();
      let rest = texts.slice(1).join(' ').replace(/\s+/g, ' ').trim();
      if (!rest) {
        // 이름과 값이 한 칸에 든 모양: '활동 장소: 대진고등학교', '활동 내용 학교 환경 …'
        const m = /^([^:：\n]{2,14})[:：]\s*([\s\S]+)$/.exec(first) || /^((?:활동|봉사)\s*(?:활동)?\s*(?:일시(?:\s*및\s*시간)?|기간|장소|내용))\s+([\s\S]+)$/.exec(first);
        if (!m) return;
        first = m[1];
        rest = m[2].replace(/\s+/g, ' ').trim();
      }
      const label = squash(first);
      const value = rest;
      if (!label) return;
      if (/^(활동)?(일시|일자|기간|날짜)|활동일시|활동기간|봉사기간|봉사일시/.test(label)) {
        const w = readWhen(value);
        if (!out.from) {
          out.from = w.from;
          out.to = w.to;
          out.more = w.more;
        }
        if (w.hours !== undefined && out.hours === undefined) out.hours = w.hours;
      } else if (/장소|주관기관|봉사기관|기관명/.test(label) && label.length <= 14) out.place = out.place || schoolName(value);
      else if (/(활동|봉사)(활동)?내용/.test(label) && label.length <= 12) out.what = out.what || value;
      else if (/^(활동명|봉사활동명|행사명|프로그램명?)/.test(label)) out.title = out.title || value;
    });
  });
  out.cat = readCat(before.join(' '));
  // 날짜 칸 이름을 못 읽었을 때: 명부 위에서 날짜가 있는 첫 줄
  if (!out.from) {
    for (const t of before) {
      const w = readWhen(t);
      if (w.from) {
        out.from = w.from;
        out.to = w.to;
        out.more = w.more;
        if (out.hours === undefined && w.hours !== undefined) out.hours = w.hours;
        break;
      }
    }
  }
  return out;
}

// ---------------------------------------------------------------- 학생 명단과 맞추기

export type MatchKind = 'ok' | 'fix' | 'ask';

export interface ICertMatch {
  p: ICertPerson;
  kind: MatchKind;
  /** ok·fix: 넣을 학생, ask: 가장 비슷한 학생(선생님이 정해야 함) */
  student?: IStudent;
  /** 무엇이 다른지 한 줄 */
  note: string;
}

const idText = (p: ICertPerson): string => `${p.g || '?'}-${p.cls || '?'} ${p.num || '?'}번`;

/** 두 이름이 한 글자만 다른가 */
function nearName(a: string, b: string): boolean {
  const x = cleanName(a);
  const y = cleanName(b);
  if (x.length < 2 || x.length !== y.length) return false;
  let diff = 0;
  for (let i = 0; i < x.length; i++) if (x.charAt(i) !== y.charAt(i)) diff++;
  return diff === 1;
}

export function matchPerson(p: ICertPerson, roster: IStudent[]): ICertMatch {
  const same = (s: IStudent): boolean => !!p.name && (cleanName(s.name) === cleanName(p.name) || (!!s.formalName && cleanName(s.formalName) === cleanName(p.name)));
  const agree = (s: IStudent): number => (s.grade === p.g ? 1 : 0) + (s.cls === p.cls ? 1 : 0) + (s.num === p.num ? 1 : 0);
  const byId = roster.filter((s) => agree(s) === 3)[0];
  if (byId && same(byId)) return { p, kind: 'ok', student: byId, note: '명단과 같음' };
  const named = roster.filter(same);
  const best = named.slice().sort((a, b) => agree(b) - agree(a));
  if (best.length && agree(best[0]) === 2 && (best.length === 1 || agree(best[1]) < 2)) {
    // 이름과 학번 두 칸이 맞는다: 한 칸만 잘못 적혔거나 잘못 읽음. 그 자리에 다른 학생이 있어도 이름이 다르므로 이름 쪽이 맞다
    const s = best[0];
    const wrote = s.num !== p.num ? `번호가 ${p.num === undefined ? '비어' : `${p.num}(으)로 적혀`}` : `학년·반이 ${p.g || '?'}-${p.cls || '?'}(으)로 적혀`;
    return { p, kind: 'fix', student: s, note: `${wrote} 있어 이름으로 찾아 ${s.grade}-${s.cls} ${s.num}번으로 맞춤` };
  }
  if (byId) {
    if (!p.name) return { p, kind: 'ask', student: byId, note: '이름을 못 읽음. 학번으로 찾은 학생입니다' };
    return { p, kind: 'ask', student: byId, note: nearName(byId.name, p.name) ? `이름이 '${p.name}'(으)로 읽힘` : `명단의 ${idText(p)}은 ${byId.name}인데 '${p.name}'(으)로 적힘` };
  }
  if (named.length === 1) return { p, kind: 'ask', student: named[0], note: `학번이 다름(적힌 학번 ${idText(p)})` };
  const near = roster.filter((s) => agree(s) === 2 && nearName(s.name, p.name));
  if (near.length === 1) return { p, kind: 'ask', student: near[0], note: `명단에 없는 이름 '${p.name}'. 비슷한 학생입니다` };
  return { p, kind: 'ask', note: named.length > 1 ? `'${p.name}' 학생이 ${named.length}명이라 골라야 함` : `명단에 없음(${idText(p)} ${p.name})` };
}

/** 명부 전체를 맞춘다. 같은 학생이 두 번 나오면 뒤의 것은 확인할 줄로 */
export function matchPeople(people: ICertPerson[], roster: IStudent[]): ICertMatch[] {
  const seen: { [id: string]: number } = {};
  return people.map((p) => {
    const m = matchPerson(p, roster);
    if (m.kind === 'ask' || !m.student) return m;
    const id = toStudentId(m.student);
    seen[id] = (seen[id] || 0) + 1;
    return seen[id] > 1 ? { ...m, kind: 'ask' as MatchKind, note: `${m.student.name} 학생이 명부에 두 번 있음` } : m;
  });
}

/** 선생님이 정한 것: 줄 번호 → 학번(넣기) 또는 ''(빼기). 정하지 않은 확인할 줄은 아직 */
export type CertPicks = { [i: number]: string };

/** 아직 정하지 않은 확인할 줄 수 */
export const undecided = (list: ICertMatch[], picks: CertPicks): number => list.filter((m, i) => m.kind === 'ask' && picks[i] === undefined).length;

/** 정한 대로 넣을 학생들 */
export function certStudents(list: ICertMatch[], picks: CertPicks, roster: IStudent[]): IVolStudent[] {
  const map: { [id: string]: IStudent } = {};
  roster.forEach((s) => (map[toStudentId(s)] = s));
  let out: IVolStudent[] = [];
  list.forEach((m, i) => {
    const s = picks[i] !== undefined ? map[picks[i]] : m.kind === 'ask' ? undefined : m.student;
    if (!s) return;
    const id = toStudentId(s);
    // 같은 학생이 두 번이고 앞에서 이미 넣었으면 시간은 앞의 것 그대로
    if (out.some((x) => x.id === id)) return;
    out = addStudents(out, [{ id, name: s.name, ...(okHours(m.p.h) ? { h: m.p.h } : {}) }]);
  });
  return out;
}

/** 그림에서 읽은 학교 이름이 한 글자 틀렸으면('내진고등학교') 바로잡는다 */
function schoolName(t: string): string {
  return nearName(t, '대진고등학교') ? '대진고등학교' : t;
}

/** 확인서로 채울 칸(이미 적은 칸은 그대로 두고, 다르면 알려 준다) */
export type CertKey = 'from' | 'to' | 'place' | 'what' | 'hours';
export function mergeCert(v: IVol, r: ICertRead, students: IVolStudent[], replace: boolean): { vol: IVol; filled: string[]; differ: { label: string; key: CertKey; now: string; cert: string }[]; note?: string } {
  const filled: string[] = [];
  const differ: { label: string; key: CertKey; now: string; cert: string }[] = [];
  let note: string | undefined;
  const next: IVol = { ...v };
  const put = (key: 'from' | 'to' | 'place' | 'what', label: string, val: string): void => {
    if (!val) return;
    const old = next[key];
    if (!old) {
      next[key] = val;
      filled.push(key);
    } else if (squash(old) !== squash(val)) differ.push({ label, key, now: old, cert: val });
  };
  put('from', '시작일자', r.from);
  // 하루짜리 확인서: 종료일자도 같은 날로(다른 날이 더 적혀 있는데 못 읽었으면 비워 두고 직접 적게)
  put('to', '종료일자', r.to || (!r.more && r.from && r.from === next.from ? r.from : ''));
  put('place', '장소', placeText(r.place));
  put('what', '봉사활동내용', r.what);
  if (r.cat) next.cat = r.cat;
  if (students.length) {
    next.students = replace || !v.students.length ? students : addStudents(v.students, students);
    if (students.some((s) => s.h !== undefined)) {
      // 명부에 시간이 있으면 학생마다의 시간이 맞다(위쪽 '총 ○시간'은 쓰지 않음)
      if (okHours(v.hours) && students.some((s) => s.h !== undefined && s.h !== v.hours)) note = `적어 둔 ${v.hours}시간 대신 확인서 명부의 학생별 시간을 넣었습니다.`;
      // 명부에 없는 학생은 적어 둔 시간을 그대로 둔다
      if (okHours(v.hours)) next.students = next.students.map((s) => (s.h === undefined && !students.some((x) => x.id === s.id) ? { ...s, h: v.hours } : s));
      next.hours = undefined;
      filled.push('hours');
    }
  }
  if (r.hours !== undefined && next.hours === undefined && !students.some((s) => s.h !== undefined)) {
    next.hours = r.hours;
    filled.push('hours');
  } else if (r.hours !== undefined && okHours(v.hours) && next.hours === v.hours && r.hours !== v.hours) differ.push({ label: '시간', key: 'hours', now: String(v.hours), cert: String(r.hours) });
  return { vol: tidyHours(next), filled, differ, ...(note ? { note } : {}) };
}

/** 장소: '대진고등학교' → '(학교)대진고등학교'(나이스 칸과 같게). 이미 괄호가 있으면 그대로 */
export function placeText(t: string): string {
  const s = String(t || '').replace(/\s+/g, ' ').trim();
  if (!s) return '';
  if (/^\(/.test(s)) return s;
  return /^대진고(등학교)?$/.test(s.replace(/\s/g, '')) || s.replace(/\s/g, '').indexOf('대진고등학교') === 0 ? `(학교)${s.replace(/^대진고(?!등)/, '대진고등학교')}` : s;
}
