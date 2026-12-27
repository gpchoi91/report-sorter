import { expandZip } from './zip';
import { pad2 } from './classify';
import { readPlainXlsx } from './plainXlsx';
import {
  IClassVol,
  IPutMark,
  IRosterName,
  IVol,
  IVolSig,
  IVolStudent,
  VolKind,
  addStudents,
  cleanName,
  clsLabel,
  endOf,
  hoursOf,
  missingOf,
  okHours,
  readHours,
  sameVolStudent,
  sigDiff,
  sigOf,
  spreadHours,
  tidyHours,
  hashText
} from './volunteer';
import { sameStudentName } from './studentName';

/**
 * 나이스 '봉사활동 누가기록' 엑셀로 우리 반 봉사활동 채우기(사용자 요청 2026-12-27).
 *  - 학생마다 한 줄인 표를 읽어 날짜·내용·장소가 같은 줄끼리 활동 하나로 묶는다.
 *  - 이미 나이스에 있는 기록이므로 '나이스에 넣음'으로 표시한다.
 *  - 담당 선생님이나 담임이 먼저 적은 것과 겹치면: 날짜·시간·내용·장소까지 같으면 넣지 않고, 같은 학생·같은 날짜면 선생님께 묻는다.
 * 파일은 화면 안에서만 읽는다(보관하지 않음, 편의 기능 API로 보내지 않음).
 */

export const NEIS_VOL_PATH = ['나이스', '학급담임', '학생생활', '창의적체험활동', '봉사활동실적관리', '출력'];

/** 엑셀 한 줄(학생 한 명의 봉사 하나) */
export interface INeisLine {
  num: number;
  name: string;
  from: string;
  /** 끝난 날(엑셀에서 비어 있으면 하루 활동) */
  to: string;
  h: number;
  what: string;
  /** 엑셀에 적힌 그대로('(학교)대진고등학교') */
  place: string;
  kind: VolKind;
  area: string;
}

/** 엑셀 파일 하나 */
export interface INeisFile {
  name: string;
  /** '1-4'. 엑셀에 없으면 없음 */
  cls?: string;
  year?: number;
  /** 조회한 기간 */
  span?: { from: string; to: string };
  /** 출력한 날 */
  printed?: string;
  lines: INeisLine[];
  /** 읽지 못한 줄(엑셀의 줄 번호) */
  bad: number[];
}

export class NeisVolError extends Error {
  constructor(message: string) {
    super(message);
    Object.setPrototypeOf(this, NeisVolError.prototype);
    this.name = 'NeisVolError';
  }
}

const flat = (t: string): string => String(t || '').normalize('NFKC').replace(/\s+/g, '');

/** 견줄 때 쓰는 글자: 띄어쓰기·문장부호와 앞의 (학교)/(개인)을 뺀다 */
export const sameText = (t: string): string =>
  String(t || '')
    .normalize('NFKC')
    .replace(/^\s*\(\s*(학교|개인)\s*\)/, '')
    .replace(/[\s,.·ㆍ・‧∙/()~'"‘’“”:;-]/g, '')
    .toLowerCase();

/** '2026.03.09.(월)' → 2026-03-09. 날짜가 아니면 '' */
export function neisDay(t: string): string {
  const m = /^(\d{4})[.\-/](\d{1,2})[.\-/](\d{1,2})(?!\d)/.exec(flat(t));
  if (!m) return '';
  const [y, mo, d] = [Number(m[1]), Number(m[2]), Number(m[3])];
  const at = new Date(Date.UTC(y, mo - 1, d));
  return at.getUTCMonth() === mo - 1 && at.getUTCDate() === d ? `${m[1]}-${pad2(mo)}-${pad2(d)}` : '';
}

type Col = 'num' | 'name' | 'from' | 'to' | 'area' | 'what' | 'place' | 'h' | 'sum';
const HEADS: { key: Col; re: RegExp }[] = [
  { key: 'num', re: /^(번호|번)$/ },
  { key: 'name', re: /^(성명|이름)$/ },
  { key: 'from', re: /^시작일(자)?$/ },
  { key: 'to', re: /^종료일(자)?$/ },
  { key: 'area', re: /^영역(구분)?$/ },
  { key: 'what', re: /^(봉사)?활동내용$/ },
  { key: 'place', re: /^장소/ },
  { key: 'h', re: /^(봉사)?시간$/ },
  { key: 'sum', re: /누계/ }
];
const NEED: Col[] = ['num', 'name', 'from', 'what', 'place', 'h'];

/** 제목 줄이면 칸마다 [시작, 다음 칸) 자리. 나이스 엑셀은 칸이 여러 열에 걸쳐 합쳐져 있기도 하다 */
function headOf(row: string[]): { [k in Col]?: [number, number] } | undefined {
  const at: { key: Col; i: number }[] = [];
  row.forEach((c, i) => {
    const t = flat(c);
    const h = t && HEADS.filter((x) => x.re.test(t) && !at.some((y) => y.key === x.key))[0];
    if (h) at.push({ key: h.key, i });
  });
  if (!NEED.every((k) => at.some((x) => x.key === k))) return undefined;
  const out: { [k in Col]?: [number, number] } = {};
  at.forEach((x, n) => (out[x.key] = [x.i, n + 1 < at.length ? at[n + 1].i : Math.max(row.length, x.i + 1)]));
  return out;
}

/** 엑셀 표(글자 2차원 배열) → 봉사 줄. 표를 찾지 못하면 undefined */
export function parseNeisVol(rows: string[][], file: string = ''): INeisFile[] | undefined {
  const out: INeisFile[] = [];
  let cur: INeisFile | undefined;
  let head: ReturnType<typeof headOf>;
  let who: { num: number; name: string } | undefined;
  let meta: Pick<INeisFile, 'cls' | 'year' | 'span' | 'printed'> = {};
  rows.forEach((row, i) => {
    const line = row.map((c) => String(c || '').trim());
    const text = line.filter((x) => x).join(' ');
    if (!text) return;
    const h = headOf(line);
    if (h) {
      head = h;
      // 여러 쪽이면 제목이 되풀이된다. 같은 반이면 이어서, 다른 반이면 따로
      const old = out.filter((x) => x.cls === meta.cls && x.year === meta.year)[0];
      const next = old || { name: file, ...meta, lines: [], bad: [] };
      // 쪽이 바뀌어도 같은 반이면 번호 없는 첫 줄은 앞쪽 마지막 학생의 것이다
      if (next !== cur) who = undefined;
      cur = next;
      if (!old) out.push(cur);
      return;
    }
    const get = (k: Col): string => {
      const at = head && head[k];
      return at ? line.slice(at[0], at[1]).filter((x) => x)[0] || '' : '';
    };
    // 봉사 줄이면 내용에 '2026학년도 1학년 4반 …'이 적혀 있어도 제목으로 보지 않는다
    const data = !!cur && (!!neisDay(get('from')) || (!!get('what') && okHours(readHours(get('h')))));
    const cls = !data && /(\d{4})\s*학년도\s*([1-3])\s*학년\s*(\d{1,2})\s*반/.exec(text);
    const span = !data && /조회일자\s*:?\s*(\S+)\s*[-~]\s*(\S+)/.exec(text);
    if (cls || span) {
      if (cls) meta = { ...meta, year: Number(cls[1]), cls: `${cls[2]}-${Number(cls[3])}` };
      if (span && neisDay(span[1]) && neisDay(span[2])) meta = { ...meta, span: { from: neisDay(span[1]), to: neisDay(span[2]) } };
      if (cls) head = undefined;
      return;
    }
    if (!head || !cur) {
      if (neisDay(text) && /^\S+$/.test(text)) meta = { ...meta, printed: neisDay(text) };
      return;
    }
    const [num, name, from] = [flat(get('num')), get('name'), get('from')];
    // 같은 학생의 둘째 줄부터는 번호와 성명이 비어 있다
    if (/^\d{1,2}$/.test(num) && name) who = { num: Number(num), name };
    const day = neisDay(from);
    const [what, hour] = [get('what').replace(/\s+/g, ' '), readHours(get('h'))];
    // 봉사가 없는 학생 줄, 쪽 아래 글, 합계 줄
    if (!from && !(what && hour !== undefined && !/계$/.test(flat(get('num') || get('name'))))) {
      if (/^\d{1,2}$/.test(num) && !name) who = undefined;
      return;
    }
    const end = get('to');
    const to = end ? neisDay(end) : day;
    // 번호 없이 다른 이름만 있는 줄은 누구인지 알 수 없다
    const odd = num ? !(/^\d{1,2}$/.test(num) && name) : !!name && !!who && sameText(name) !== sameText(who.name);
    if (odd || !who || !day || !to || to < day || !what || !okHours(hour)) {
      if (odd) who = undefined;
      cur.bad.push(i + 1);
      return;
    }
    const place = get('place').replace(/\s+/g, ' ');
    const kind = /^\(\s*(학교|개인)\s*\)/.exec(place.normalize('NFKC'));
    cur.lines.push({ ...who, from: day, to, h: hour, what, place, kind: kind ? (kind[1] as VolKind) : /학교/.test(place) || !place ? '학교' : '개인', area: get('area').replace(/\s+/g, ' ') });
  });
  return out.length ? out : undefined;
}

/** 엑셀 파일들을 읽는다 */
export async function readNeisVol(files: { name: string; data: ArrayBuffer; at?: number }[]): Promise<INeisFile[]> {
  const out: { f: INeisFile; at: number }[] = [];
  const books: { name: string; data: ArrayBuffer; at?: number }[] = [];
  for (const one of files) {
    if (!/\.zip$/i.test(one.name)) {
      books.push(one);
      continue;
    }
    // 압축해서 넣은 것도 받는다
    let inner: { name: string; data: ArrayBuffer; at?: number }[];
    try {
      inner = (await expandZip(one.name, one.data)).filter((x) => /\.xls[xm]?$/i.test(x.name));
    } catch {
      throw new NeisVolError(`‘${one.name}’ 압축 파일을 열지 못했습니다. 압축을 풀어 엑셀을 넣어 주세요.`);
    }
    if (!inner.length) throw new NeisVolError(`‘${one.name}’ 압축 파일 안에 엑셀이 없습니다.`);
    // 같은 날 두 번 받아 함께 압축한 엑셀도 나중 것을 알아보게, 압축 안에 적힌 시각을 쓴다
    inner.forEach((x) => books.push({ name: x.name, data: x.data, at: x.at || one.at }));
  }
  for (const one of books) {
    if (/\.xls$/i.test(one.name)) throw new NeisVolError(`‘${one.name}’ 파일은 예전 엑셀 형식(.xls)입니다. 엑셀에서 열어 .xlsx로 저장한 뒤 다시 넣어 주세요.`);
    if (!/\.xls[xm]$/i.test(one.name)) throw new NeisVolError(`‘${one.name}’ 파일은 엑셀이 아닙니다. 나이스에서 받은 엑셀(.xlsx)을 넣어 주세요.`);
    let sheets: Awaited<ReturnType<typeof readPlainXlsx>>;
    try {
      sheets = await readPlainXlsx(one.data);
    } catch {
      throw new NeisVolError(`‘${one.name}’ 파일을 열지 못했습니다. 암호가 걸려 있으면 풀어서, 아니면 나이스에서 다시 받아 넣어 주세요.`);
    }
    // 쪽마다 시트가 나뉜 엑셀이면 같은 반끼리 하나로 잇는다
    const got: INeisFile[] = [];
    sheets.forEach((s) =>
      (parseNeisVol(s.rows, one.name) || []).forEach((f) => {
        const same = got.filter((x) => x.cls === f.cls && x.year === f.year)[0];
        if (!same) {
          got.push(f);
          return;
        }
        same.lines = same.lines.concat(f.lines);
        same.bad = same.bad.concat(f.bad);
        if (same.span && f.span) same.span = { from: same.span.from < f.span.from ? same.span.from : f.span.from, to: same.span.to > f.span.to ? same.span.to : f.span.to };
      })
    );
    got.forEach((f) => out.push({ f, at: one.at || 0 }));
    if (!got.length) throw new NeisVolError(`‘${one.name}’에서 봉사활동 누가기록 표를 찾지 못했습니다. ${NEIS_VOL_PATH.join(' › ')}에서 받은 엑셀인지 봐 주세요.`);
  }
  // 먼저 받은 것부터(뒤에 받은 것이 이긴다)
  return out
    .map((x, i) => ({ ...x, i }))
    .sort((a, b) => ((a.f.printed || '') < (b.f.printed || '') ? -1 : (a.f.printed || '') > (b.f.printed || '') ? 1 : a.at - b.at || a.i - b.i))
    .map((x) => x.f);
}

/** 두 글이 얼마나 비슷한지(0~1, 두 글자씩 견줌) */
export function likeness(a: string, b: string): number {
  const [x, y] = [sameText(a), sameText(b)];
  if (!x || !y) return 0;
  if (x === y) return 1;
  if (Math.min(x.length, y.length) >= 2 && (x.indexOf(y) >= 0 || y.indexOf(x) >= 0)) return 0.9;
  const two = (t: string): string[] => t.split('').slice(1).map((c, i) => t.charAt(i) + c);
  const [p, q] = [two(x), two(y)];
  if (!p.length || !q.length) return 0;
  const rest = q.slice();
  let hit = 0;
  p.forEach((g) => {
    const i = rest.indexOf(g);
    if (i >= 0) {
      hit++;
      rest.splice(i, 1);
    }
  });
  return (2 * hit) / (p.length + q.length);
}
const LIKE = 0.5;

/** 우리 반 학생과 맞춘 한 줄 */
export interface INeisRow extends Omit<INeisLine, 'num'> {
  id: string;
  formalName?: string;
  /** 활동으로 묶는 열쇠(날짜·내용·장소·구분·영역) */
  key: string;
}

export interface INeisBook {
  rows: INeisRow[];
  /** 우리 반 명단에서 찾지 못한 학생(넣지 않음) */
  away: { num: number; name: string; count: number }[];
  /** 나이스에 똑같은 봉사가 두 번 들어 있는 학생(한 번만 넣음) */
  twice: { id: string; name: string; what: string; from: string }[];
  /** 나이스에 같은 날짜 봉사가 두 건 이상인 학생(모두 넣고 알려만 줌) */
  close: { id: string; name: string; from: string; to: string; what: string[] }[];
  /** 읽지 못한 줄 */
  bad: { file: string; lines: number[] }[];
  /** 더 나중에 받은 파일과 기간이 같아 쓰지 않은 파일 */
  old: string[];
  /** 다른 반 엑셀이라 쓰지 않은 파일 */
  other: { file: string; cls: string }[];
  /** 엑셀에서 조회한 기간들 */
  spans: { from: string; to: string }[];
}

const covers = (a: INeisFile, b: INeisFile): boolean => !!a.span && !!b.span && a.span.from <= b.span.from && a.span.to >= b.span.to;
const lineKey = (l: Pick<INeisLine, 'from' | 'to' | 'what' | 'place' | 'kind' | 'area'>): string => [l.from, l.to, sameText(l.what), l.kind, sameText(l.place), sameText(l.area)].join('|');
/** 나이스에 든 내용의 지문. 같은 엑셀을 다시 넣었을 때 이미 정한 줄을 알아본다 */
const lineHash = (l: Pick<INeisLine, 'from' | 'to' | 'what' | 'place' | 'kind' | 'area' | 'h'>): string => hashText(`${lineKey(l)}|${l.h}`);

/** 읽은 파일들을 우리 반 명단과 맞춘다. 다른 반·다른 학년도 엑셀이면 오류 */
export function neisBook(files: INeisFile[], cls: string, year: number, roster: IRosterName[]): INeisBook {
  const other = files.filter((f) => f.cls && f.cls !== cls);
  const mine = files.filter((f) => !f.cls || f.cls === cls);
  if (!mine.length) throw new NeisVolError(`이 엑셀은 ${other.map((f) => clsLabel(f.cls!)).filter((x, i, a) => a.indexOf(x) === i).join(', ')} 것입니다. ${clsLabel(cls)} 엑셀을 넣어 주세요.`);
  const past = mine.filter((f) => f.year && f.year !== year)[0];
  if (past) throw new NeisVolError(`이 엑셀은 ${past.year}학년도 것입니다. ${year}학년도로 조회해 받은 엑셀을 넣어 주세요.`);
  const use = mine.filter((f, i) => !mine.some((g, k) => k > i && covers(g, f)));
  const book: INeisBook = {
    rows: [],
    away: [],
    twice: [],
    close: [],
    bad: use.filter((f) => f.bad.length).map((f) => ({ file: f.name, lines: f.bad })),
    old: mine.filter((f) => use.indexOf(f) < 0).map((f) => f.name),
    other: other.map((f) => ({ file: f.name, cls: f.cls! })),
    spans: use.filter((f) => f.span).map((f) => f.span!)
  };
  const [g, c] = cls.split('-').map(Number);
  const exact = (l: { num: number; name: string }): IRosterName | undefined => roster.filter((r) => sameVolStudent({ id: `${g}${pad2(c)}${pad2(l.num)}`, name: l.name }, r))[0];
  const seen: { [k: string]: number } = {};
  use.forEach((f, i) => {
    const here = f.lines.map(exact);
    f.lines.forEach((l, k) => {
      // 기간이 겹치는 엑셀이 둘이면 그 기간은 나중에 받은 것만 본다
      if (use.some((x, n) => n > i && !!x.span && x.span.from <= l.from && l.from <= x.span.to)) return;
      let s = here[k];
      if (!s) {
        // 번호만 바뀐 학생: 이름이 우리 반에 하나뿐이면 그 학생. 그 학생이 이 엑셀에 제 번호로 따로 있으면 이름만 같은 다른 학생(전출 등)이다
        const same = roster.filter((r) => sameStudentName({ name: r.name, formalName: r.formalName }, l.name));
        if (same.length === 1 && here.indexOf(same[0]) < 0) s = same[0];
      }
      if (!s) {
        const a = book.away.filter((x) => x.num === l.num && x.name === l.name)[0];
        if (a) a.count++;
        else book.away.push({ num: l.num, name: l.name, count: 1 });
        return;
      }
      const { num: _n, ...rest } = l;
      const key = lineKey(l);
      const row: INeisRow = { ...rest, id: s.id, name: s.name, ...(s.formalName ? { formalName: s.formalName } : {}), key };
      const who = `${s.id}|${key}`;
      if (seen[`${who}|${l.h}`] !== undefined) {
        if (seen[`${who}|${l.h}`] === i) book.twice.push({ id: s.id, name: s.name, what: l.what, from: l.from });
        return;
      }
      seen[`${who}|${l.h}`] = i;
      // 시간만 다른 줄이 또 있으면 따로 묶는다(한 활동에 같은 학생이 두 번 들어갈 수 없음)
      const n = book.rows.filter((x) => x.id === s!.id && x.key.split('#')[0] === key).length;
      book.rows.push(n ? { ...row, key: `${key}#${n + 1}` } : row);
    });
  });
  book.rows.sort((a, b) => (a.id < b.id ? -1 : a.id > b.id ? 1 : a.from < b.from ? -1 : a.from > b.from ? 1 : 0));
  book.away.sort((a, b) => a.num - b.num);
  book.rows.forEach((r) => {
    const o = book.close.filter((x) => x.id === r.id && x.from === r.from && x.to === r.to)[0];
    if (o) o.what.push(r.what);
    else book.close.push({ id: r.id, name: r.name, from: r.from, to: r.to, what: [r.what] });
  });
  book.close = book.close.filter((x) => x.what.length > 1);
  return book;
}

const days = (from: string, to: string): number => Math.round((Date.parse(`${to}T00:00:00Z`) - Date.parse(`${from}T00:00:00Z`)) / 86400000) + 1;
const SHORT = 7;

/**
 * 두 기록이 같은 봉사일 수 있는지(같은 학생이라는 것은 부르는 쪽이 본다).
 * 날짜가 같으면 2 이상, 날짜가 겹치거나 아직 없고 내용이 비슷하면 1 이상 2 미만, 아니면 0
 */
function nearness(v: IVol, r: { from: string; to: string; what: string; name?: string }): number {
  const alike = !v.from || !r.from || (v.from <= r.to && endOf(v) >= r.from);
  // 날짜가 겹치지 않으면 글을 견줄 것도 없다(학교 활동이 많아도 빠르게)
  if (!alike && v.from !== r.from) return 0;
  const like = Math.max(likeness(v.name, r.what), likeness(v.what, r.what), r.name ? likeness(v.name, r.name) : 0, r.name ? likeness(v.what, r.name) : 0);
  const some = like >= LIKE ? 1 + like * 0.9 : 0;
  if (!v.from || !r.from) return some;
  if (v.from === r.from) {
    if (endOf(v) === r.to || (!v.to && !v.fixedAt)) return 2 + like;
    // 9. 8.과 9. 8. ~ 9. 9.처럼 짧은 활동은 끝난 날만 다르게 적었을 수 있다
    if (days(v.from, endOf(v)) <= SHORT && days(r.from, r.to) <= SHORT) return 1.9 + like * 0.05;
  }
  return alike ? some : 0;
}

export type NeisPick = 'same' | 'new';
export interface INeisPicks {
  [ask: string]: NeisPick | undefined;
}

/** 선생님이 정할 것: 앱의 기록과 엑셀 한 묶음이 같은 봉사인지 */
export interface INeisAsk {
  key: string;
  vol: IVol;
  row: INeisRow;
  list: { s: IVolStudent; h: number; app?: number }[];
  /** 날짜까지 같음(아니면 날짜는 다르지만 내용이 비슷함) */
  sameDay: boolean;
  /** 전에 엑셀로 넣은 기록인데 이번 엑셀에는 없음(나이스에서 날짜나 내용을 고친 것 같음) */
  moved: boolean;
}

interface INeisHit {
  row: INeisRow;
  vol: IVol;
  s: IVolStudent;
  /** 물어서 '같은 봉사'로 정한 것이면 그 물음의 열쇠 */
  ask?: string;
}

export interface INeisPlan {
  /** 이미 있는 것(넣지 않고 '나이스에 넣음'만 맞춤) */
  same: { vol: IVol; students: IVolStudent[] }[];
  /** 정한 것도 남겨 두어 바꿀 수 있게 한다 */
  asks: INeisAsk[];
  /** 아직 정하지 않은 물음 수 */
  left: number;
  /** 새로 넣을 줄 */
  fresh: INeisRow[];
  hits: INeisHit[];
  /** 전에 엑셀로 넣었는데 이번 엑셀에는 없고 비슷한 것도 없는 기록 */
  gone: { vol: IVol; s: IVolStudent }[];
  /** 활동에서 뺀 학생인데 나이스에는 아직 남아 있는 줄(다시 넣지 않고 '나이스에서 지워 주세요'를 그대로 둔다) */
  cut: { vol: IVol; row: INeisRow }[];
  /** 새로 넣을 줄인데, 다른 줄과 '같은 봉사'로 맞춘 기록과도 비슷함(한 활동을 나이스에 나눠 적었을 수 있음) */
  split: { vol: IVol; row: INeisRow }[];
  /** 새로 넣을 줄인데, 손으로 '넣었어요'를 누른 뒤 활동에서 뺀 기록과 날짜·시간이 같음(글이 달라 같은 봉사인지는 모름) */
  perhaps: { vol: IVol; row: INeisRow }[];
}

const realMark = (cv: IClassVol, vol: string, s: { id: string; name: string }): IPutMark | undefined => {
  const m = (cv.put[vol] || {})[s.id];
  return m && (!m.n || cleanName(m.n) === cleanName(s.name)) ? m : undefined;
};
/** 날짜·시간·내용·장소·구분이 모두 같음(띄어쓰기·문장부호는 보지 않음) */
const sameAll = (v: IVol, s: IVolStudent, r: INeisRow): boolean =>
  v.from === r.from && endOf(v) === r.to && hoursOf(v, s) === r.h && v.kind === r.kind && sameText(v.what) === sameText(r.what) && sameText(v.place) === sameText(r.place);

export const pairKey = (a: string, b: string): string => [a, b].sort().join('|');
/** 활동의 글이 엑셀 줄과 비슷함 */
const alike = (v: { name: string; what: string }, r: { what: string }): boolean => Math.max(likeness(v.name, r.what), likeness(v.what, r.what)) >= LIKE;
const sameWhen = (m: IPutMark, r: { from: string; to: string; h: number }): boolean => m.sig.f === r.from && m.sig.t === r.to && m.sig.h === r.h;
/** 이 표시가 엑셀의 이 줄을 넣은 것인지. 손으로 '넣었어요'를 누른 표시는 지문이 없어 날짜·시간이 같고 글이 비슷한지 본다 */
const markIs = (m: IPutMark, r: INeisRow, x: string): boolean => (m.x ? m.x === x : sameWhen(m, r) && alike({ name: m.v || '', what: m.sig.w }, r));

/**
 * 전에 엑셀로 넣은 뒤 번호가 바뀐 학생: 우리 반 활동의 학번과 '넣음' 표시를 새 번호로 옮긴다(옛 번호 것과 새 번호 것이 따로 남지 않게).
 * 같은 줄(지문)이 새 번호로 이번 엑셀에 있고, 옛 번호에 그 이름의 학생이 이제 없을 때만.
 * 새 번호 자리에 다른 학생(전출 등)이 남아 있어 옮길 수 없으면 옛 기록에서 빼 둔다(그 줄은 새 번호로 새로 들어간다).
 * 담당 선생님 활동은 명단을 고치지 않고, 담당이 이미 번호를 바로잡았을 때 표시만 옮긴다
 */
export function renumber(cv: IClassVol, rows: INeisRow[], roster: IRosterName[], school: IVol[] = []): IClassVol {
  const lines: { [x: string]: INeisRow[] } = {};
  rows.forEach((r) => {
    const x = lineHash(r);
    lines[x] = (lines[x] || []).concat([r]);
  });
  let out = cv;
  const sameName = (x: string, y: string): boolean => cleanName(x) === cleanName(y);
  Object.keys(cv.put).forEach((id) => {
    const put = cv.put[id];
    const act = cv.acts.filter((v) => v.id === id)[0];
    const vol = act || school.filter((v) => v.id === id)[0];
    const here = (k: string): boolean => !!vol && vol.students.some((s) => s.id === k && sameName(s.name, put[k].n || ''));
    const to: { [old: string]: INeisRow } = {};
    /** 옮기지 않고 지우기만 할 표시(나이스의 한 줄에 표시가 둘이 되지 않게) */
    const extra: { [old: string]: boolean } = {};
    Object.keys(put).forEach((k) => {
      const m = put[k];
      if (!m.x || !m.n || !lines[m.x] || roster.some((r) => sameVolStudent({ id: k, name: m.n! }, r))) return;
      const found = lines[m.x].filter((r) => r.id !== k && sameStudentName({ name: r.name, formalName: r.formalName }, m.n));
      if (found.length !== 1) return;
      // 새 번호 학생에게 같은 줄이 이미 표시돼 있으면, 남은 것은 이름만 같은 다른 학생(전출)의 옛 기록이거나 따로 남은 옛 표시다
      const other = Object.keys(out.put).some((v) => {
        const y = out.put[v][found[0].id];
        return !!y && y.x === m.x && sameStudentName({ name: found[0].name, formalName: found[0].formalName }, y.n);
      });
      if (here(k) ? !act || other : false) return;
      to[k] = found[0];
      extra[k] = other;
    });
    const olds = Object.keys(to);
    if (!olds.length) return;
    const now: typeof put = {};
    Object.keys(put).forEach((k) => !to[k] && (now[k] = put[k]));
    const seat: { [old: string]: string | undefined } = {};
    olds.forEach((k) => {
      const next = to[k].id;
      // 자리에 다른 학생이 남아 있음(그 학생도 함께 옮겨 가면 비는 자리)
      const full = here(k) && (vol!.students.some((s) => s.id === next && !(to[next] && here(next))) || olds.some((q) => seat[q] === next));
      seat[k] = full ? undefined : next;
      if (full || extra[k] || now[next]) return;
      const s = !here(k) && vol && vol.students.filter((y) => y.id === next && sameStudentName({ name: to[k].name, formalName: to[k].formalName }, y.name))[0];
      now[next] = s ? { ...put[k], n: s.name } : put[k];
    });
    const acts = !act
      ? out.acts
      : out.acts.map((x) =>
          x.id !== id
            ? x
            : {
                ...x,
                students: addStudents(
                  [],
                  x.students.filter((s) => !(to[s.id] && here(s.id) && !seat[s.id])).map((s) => (to[s.id] && here(s.id) ? { ...s, id: seat[s.id]! } : s))
                )
              }
        );
    const rest = { ...out.put };
    if (Object.keys(now).length) rest[id] = now;
    else delete rest[id];
    out = { ...out, acts, put: rest };
  });
  return out;
}

/**
 * 엑셀 줄마다 앱에 이미 있는지 본다. vols = 우리 반이 보는 활동(학교 활동 + 우리 반 활동).
 * roster를 주면 지금 명단에 없는 학생(전출)은 '이번 엑셀에 없음'으로 세지 않는다.
 * 앱의 기록 하나(활동·학생)에는 엑셀 한 줄만 맞춘다. '다른 봉사'로 정한 짝은 빼고 다시 맞춰, 그다음으로 비슷한 기록이 있으면 이어서 묻는다
 */
export function planNeis(rows: INeisRow[], vols: IVol[], cv: IClassVol, picks: INeisPicks = {}, spans: INeisBook['spans'] = [], roster?: IRosterName[]): INeisPlan {
  // 엑셀에 있는 학생이 든 활동만 추려 둔다(학교 활동마다 모든 학생을 줄마다 다시 훑지 않게)
  const ids: { [id: string]: boolean } = {};
  rows.forEach((r) => (ids[r.id] = true));
  const seats = new Map<IVol, { [id: string]: IVolStudent[] }>();
  vols.forEach((v) => {
    const at: { [id: string]: IVolStudent[] } = {};
    v.students.forEach((s) => ids[s.id] && (at[s.id] = (at[s.id] || []).concat([s])));
    if (Object.keys(at).length) seats.set(v, at);
  });
  const near = vols.filter((v) => seats.has(v));
  const inVol = (v: IVol, r: INeisRow): IVolStudent | undefined => ((seats.get(v) || {})[r.id] || []).filter((s) => sameVolStudent(s, r))[0];
  const plan: INeisPlan = { same: [], asks: [], left: 0, fresh: [], hits: [], gone: [], cut: [], split: [], perhaps: [] };
  const taken: { [k: string]: boolean } = {};
  const settled: boolean[] = rows.map(() => false);
  const slot = (v: IVol, r: { id: string }): string => `${v.id}|${r.id}`;
  const markOf = (v: IVol, r: INeisRow): IPutMark | undefined => {
    const s = inVol(v, r);
    return s && realMark(cv, v.id, s);
  };
  const hit = (i: number, v: IVol, ask?: string): void => {
    const s = inVol(v, rows[i])!;
    taken[slot(v, rows[i])] = true;
    settled[i] = true;
    plan.hits.push({ row: rows[i], vol: v, s, ...(ask ? { ask } : {}) });
    if (ask) return;
    let g = plan.same.filter((x) => x.vol === v)[0];
    if (!g) plan.same.push((g = { vol: v, students: [] }));
    g.students.push(s);
  };
  // 똑같은 것 먼저, 그다음 전에 '같은 봉사'로 정해 둔 줄
  const hash = new Map<INeisRow, string>();
  rows.forEach((r) => hash.set(r, lineHash(r)));
  const seen = (v: IVol, r: INeisRow): boolean => {
    const m = markOf(v, r);
    return !!m && !!m.x && m.x === hash.get(r);
  };
  [(v: IVol, r: INeisRow) => seen(v, r) && sameAll(v, inVol(v, r)!, r), (v: IVol, r: INeisRow) => sameAll(v, inVol(v, r)!, r), seen].forEach((ok) =>
    rows.forEach((r, i) => {
      const v = settled[i] ? undefined : near.filter((x) => !!inVol(x, r) && !taken[slot(x, r)] && ok(x, r))[0];
      if (v) hit(i, v);
    })
  );
  const spanned = (v: IVol): boolean => spans.some((x) => x.from <= v.from && v.from <= x.to);
  /** 전에 엑셀로 넣은 기록인데 이번 엑셀에 그 줄이 없음 */
  const lost = (v: IVol, r: { id: string }): boolean => !!v.from && !!((cv.put[v.id] || {})[r.id] || {}).x && !taken[slot(v, r)] && spanned(v);
  // 담당 선생님(또는 담임)이 활동에서 뺀 학생: 나이스에서 아직 지우지 않았을 뿐이니 새 활동으로 되살리지 않는다(표시 하나에 한 줄만)
  const cutOf: { [i: number]: IVol } = {};
  const used: { [k: string]: boolean } = {};
  const marked = vols.filter((v) => !!cv.put[v.id]);
  const cutBy = (r: INeisRow, ok: (m: IPutMark) => boolean): IVol | undefined =>
    marked.filter((x) => {
      const m = cv.put[x.id][r.id];
      return !!m && !used[slot(x, r)] && (!m.n || sameStudentName({ name: r.name, formalName: r.formalName }, m.n)) && !inVol(x, r) && ok(m);
    })[0];
  // 글까지 같은 줄 먼저, 그다음 비슷한 줄
  const exactly = (m: IPutMark, r: INeisRow): boolean => (m.x ? m.x === hash.get(r) : sameWhen(m, r) && (sameText(m.sig.w) === sameText(r.what) || sameText(m.v || '') === sameText(r.what)));
  [exactly, (m: IPutMark, r: INeisRow) => markIs(m, r, hash.get(r)!)].forEach((ok) =>
    rows.forEach((r, i) => {
      const v = settled[i] || cutOf[i] ? undefined : cutBy(r, (m) => ok(m, r));
      if (!v) return;
      cutOf[i] = v;
      used[slot(v, r)] = true;
    })
  );
  const known: { [memo: string]: number } = {};
  const pairs: { i: number; v: IVol; n: number; key: string; lost: boolean }[] = [];
  rows.forEach((r, i) => {
    if (settled[i]) return;
    near.forEach((v) => {
      const s = inVol(v, r);
      if (!s || taken[slot(v, r)]) return;
      // 뺀 줄인데 이 기록과는 '다른 봉사'라고 전에 골랐음
      if (cutOf[i] && (cv.apart || {})[pairKey(v.id, cutOf[i].id)]) return;
      // 줄의 이름은 학생 이름이라 활동 이름과 견주지 않는다. 같은 줄이 학생마다 있어 한 번 견준 것은 다시 쓴다
      const memo = `${v.id}|${r.from}|${r.to}|${r.what}`;
      let n = known[memo] === undefined ? (known[memo] = nearness(v, { from: r.from, to: r.to, what: r.what })) : known[memo];
      const gone = lost(v, r);
      if (!n && gone && likeness(v.what, r.what) >= LIKE) n = 1;
      if (n) pairs.push({ i, v, n: n + (hoursOf(v, s) === r.h ? 0.04 : 0), key: `${v.id}|${r.key}`, lost: gone });
    });
  });
  pairs.sort((a, b) => b.n - a.n || a.i - b.i);
  const show = (p: (typeof pairs)[0]): void => {
    let a = plan.asks.filter((x) => x.key === p.key)[0];
    if (!a) plan.asks.push((a = { key: p.key, vol: p.v, row: rows[p.i], list: [], sameDay: p.n >= 2, moved: p.lost && p.n < 2 }));
    const s = inVol(p.v, rows[p.i])!;
    a.list.push({ s, h: rows[p.i].h, app: hoursOf(p.v, s) });
  };
  const free = (p: (typeof pairs)[0]): boolean => !settled[p.i] && !taken[slot(p.v, rows[p.i])];
  pairs.forEach((p) => picks[p.key] === 'new' && show(p));
  // 가까운 짝부터 한 번에: 정한 물음이 다른 학생의 아직 정하지 않은 물음을 가져가지 않게
  pairs.forEach((p) => {
    if (picks[p.key] === 'new' || !free(p)) return;
    show(p);
    if (picks[p.key] === 'same') {
      hit(p.i, p.v, p.key);
      return;
    }
    settled[p.i] = true;
    taken[slot(p.v, rows[p.i])] = true;
  });
  plan.asks.sort((a, b) => (a.row.from < b.row.from ? -1 : a.row.from > b.row.from ? 1 : a.key < b.key ? -1 : 1));
  plan.left = plan.asks.filter((a) => !picks[a.key]).length;
  rows.forEach((r, i) => {
    if (settled[i] || !cutOf[i]) return;
    settled[i] = true;
    plan.cut.push({ vol: cutOf[i], row: r });
  });
  plan.fresh = rows.filter((_r, i) => !settled[i]);
  // 전에 '같은 봉사'로 정한 기록(내용이나 시간이 다름)과도 날짜가 겹치고 비슷한 줄.
  // 우리 반 활동은 방금 '같은 봉사'로 고르면 그 줄의 날짜와 시간으로 바뀌어, 남은 줄을 그대로 넣어야 합계가 맞는다
  plan.fresh.forEach((r) => {
    const h = plan.hits.filter((x) => x.row.id === r.id && (x.ask ? !x.vol.own : !sameAll(x.vol, x.s, x.row)) && alike(x.vol, r) && nearness(x.vol, { from: r.from, to: r.to, what: r.what }) >= 1)[0];
    if (h) plan.split.push({ vol: h.vol, row: r });
    const v = cutBy(r, (m) => !m.x && sameWhen(m, r));
    if (v) plan.perhaps.push({ vol: v, row: r });
  });
  vols.forEach((v) => v.students.forEach((s) => realMark(cv, v.id, s) && lost(v, s) && (!roster || roster.some((r) => sameVolStudent(s, r))) && plan.gone.push({ vol: v, s })));
  return plan;
}

/** 새로 넣을 활동 하나 */
export interface INeisGroup {
  key: string;
  row: INeisRow;
  students: IVolStudent[];
}

/** 새로 넣을 줄을 활동으로 묶는다(날짜 순) */
export function neisGroups(rows: INeisRow[]): INeisGroup[] {
  const by: { [key: string]: INeisGroup } = {};
  rows.forEach((r) => {
    const g = (by[r.key] = by[r.key] || { key: r.key, row: r, students: [] });
    g.students = addStudents(g.students, [{ id: r.id, name: r.name, h: r.h }]);
  });
  return Object.keys(by)
    .map((k) => by[k])
    .sort((a, b) => (a.row.from < b.row.from ? -1 : a.row.from > b.row.from ? 1 : a.row.what < b.row.what ? -1 : a.row.what > b.row.what ? 1 : 0));
}

const copyOf = (c: IClassVol): IClassVol => ({ ...c, acts: c.acts.slice(), put: { ...c.put } });
const dropMark = (cv: IClassVol, vol: string, id: string): void => {
  if (!cv.put[vol]) return;
  const rest = { ...cv.put[vol] };
  delete rest[id];
  if (Object.keys(rest).length) cv.put[vol] = rest;
  else delete cv.put[vol];
};
/** 활동이 없어질 때, 그 활동에서 전에 빼 둔 학생의 표시('나이스에서 지워 주세요')를 이어받을 활동으로 옮긴다 */
const passMarks = (cv: IClassVol, id: string, keep: IVol): void =>
  Object.keys(cv.put[id] || {}).forEach((k) => {
    const m = cv.put[id][k];
    dropMark(cv, id, k);
    if ((cv.put[keep.id] || {})[k]) return;
    const t = keep.students.filter((s) => s.id === k && (!m.n || cleanName(s.name) === cleanName(m.n)))[0];
    cv.put[keep.id] = { ...(cv.put[keep.id] || {}), [k]: { ...m, v: keep.name, ...(t ? { sig: { ...sigOf(keep, t), f: m.sig.f, t: m.sig.t, h: m.sig.h, k: m.sig.k } } : {}) } };
  });
/** 나이스의 한 줄은 한 활동에만 표시한다(지워진 활동에 남은 옛 표시가 '나이스에서 지워 주세요'로 보이지 않게) */
const putMark = (cv: IClassVol, vol: IVol, s: IVolStudent, sig: IVolSig, x: string, at: string): void => {
  Object.keys(cv.put).forEach((v) => v !== vol.id && cv.put[v][s.id] && cv.put[v][s.id].x === x && !!realMark(cv, v, s) && dropMark(cv, v, s.id));
  cv.put[vol.id] = { ...(cv.put[vol.id] || {}), [s.id]: { at, v: vol.name, n: s.name, sig, x } };
};

/** 미리 본 뒤 기록이 바뀌어 새로 정할 것이 생김 */
export class NeisMovedError extends NeisVolError {
  constructor() {
    super('그사이 앱의 봉사활동 기록이 바뀌어 다시 견줬습니다. 위 내용을 확인하고 다시 눌러 주세요. 아직 아무것도 저장하지 않았습니다.');
    Object.setPrototypeOf(this, NeisMovedError.prototype);
  }
}

export interface INeisApply {
  school: IVol[];
  rows: INeisRow[];
  spans?: INeisBook['spans'];
  /** 지금 우리 반 명단(번호가 바뀐 학생을 알아본다) */
  roster?: IRosterName[];
  picks: INeisPicks;
  /** 넣지 않기로 한 묶음 */
  skip: { [key: string]: boolean };
  /** 묶음마다 새 활동 id(다시 보내도 두 번 들어가지 않게 화면이 정해 둔다) */
  ids: { [key: string]: string };
  cls: string;
  by: IVol['by'];
  now: string;
}

export interface INeisDone {
  cv: IClassVol;
  /** 새로 만든 활동 */
  made: number;
  /** 학생을 더한 활동 */
  grown: number;
  /** 엑셀 줄이 들어간 활동(모두 '넣음'이 됐는지 화면이 본다) */
  vols: string[];
}

/** 지금 저장된 우리 반 기록(cv)에 엑셀 내용을 얹은 새 기록. 정하지 않은 물음이 있으면 멈춘다 */
export function applyNeis(old: IClassVol, o: INeisApply): INeisDone {
  const cv = copyOf(o.roster ? renumber(old, o.rows, o.roster, o.school) : old);
  const plan = planNeis(o.rows, o.school.concat(cv.acts), cv, o.picks, o.spans, o.roster);
  if (plan.left) throw new NeisMovedError();
  const actOf = (id: string): IVol | undefined => cv.acts.filter((x) => x.id === id)[0];
  const setAct = (a: IVol): void => {
    cv.acts = cv.acts.map((x) => (x.id === a.id ? a : x));
  };
  const edited = { at: o.now, name: o.by.name };
  const more: INeisRow[] = [];
  const placed: { id: string; vol: string }[] = [];
  /** 옛 활동 → 옮겨 간 줄(확인서 링크를 따라 옮긴다) */
  const from: { [act: string]: string } = {};
  /**
   * 활동이 없어졌거나 그 활동에서 빠진 학생에게 남아 있는 표시. 같은 줄이 다른 활동에 맞춰지면 지운다
   * (나이스에는 그 기록 하나뿐인데 '나이스에서 지워 주세요'로 보이지 않게). 나이스에 그 줄이 따로 남아 있으면 그대로 둔다
   */
  const strays: { vol: string; id: string; m: IPutMark }[] = [];
  Object.keys(cv.put).forEach((v) => {
    const a = o.school.concat(cv.acts).filter((y) => y.id === v)[0];
    Object.keys(cv.put[v]).forEach((id) => {
      const m = cv.put[v][id];
      if (!a || !a.students.some((y) => y.id === id && (!m.n || cleanName(y.name) === cleanName(m.n)))) strays.push({ vol: v, id, m });
    });
  });
  const kept: { [k: string]: boolean } = {};
  plan.cut.forEach((c) => (kept[`${c.vol.id}|${c.row.id}`] = true));
  const mark = (vol: IVol, s: IVolStudent, sig: IVolSig, row: INeisRow, at: string = o.now): void => {
    const x = lineHash(row);
    putMark(cv, vol, s, sig, x, at);
    strays.forEach((y) => {
      if ((cv.put[y.vol] || {})[y.id] !== y.m || (y.vol === vol.id && y.id === s.id) || kept[`${y.vol}|${y.id}`]) return;
      if (y.m.n ? !sameStudentName({ name: row.name, formalName: row.formalName }, y.m.n) : y.id !== s.id) return;
      // 번호가 다르면, 옛 번호가 이제 그 학생이 아닐 때만 같은 학생으로 본다
      if (y.id !== s.id && !(o.roster && !o.roster.some((r) => sameVolStudent({ id: y.id, name: y.m.n || '' }, r)))) return;
      const here = !y.m.x && sameWhen(y.m, row) && (alike({ name: y.m.v || '', what: y.m.sig.w }, vol) || alike({ name: y.m.v || '', what: y.m.sig.w }, { what: vol.name }));
      if (here || markIs(y.m, row, x)) dropMark(cv, y.vol, y.id);
    });
    placed.push({ id: s.id, vol: vol.id });
  };

  /** 적어 두기만 한 우리 반 활동을 그 자리에서 확정해도 되는지: 모든 학생이 엑셀의 같은 활동에 있고, 정하지 않은 학생이 없음 */
  const whole = (vol: IVol, key: string): boolean => {
    const mates = plan.hits.filter((h) => h.vol.id === vol.id);
    return !(vol.look || []).length && mates.length === vol.students.length && mates.every((h) => h.row.key === key);
  };
  /** 옛 기록에서 이 학생만 빼고 나이스 내용으로 새로 넣는다 */
  const move = (act: IVol, s: IVolStudent, row: INeisRow): void => {
    setAct({ ...act, students: act.students.filter((y) => y.id !== s.id), edited });
    dropMark(cv, act.id, s.id);
    from[act.id] = row.key;
    more.push(row);
  };

  plan.hits
    .filter((h) => !h.ask)
    .forEach(({ row, vol, s }) => {
      const mine = actOf(vol.id);
      if (mine && !vol.fixedAt && !whole(vol, row.key)) {
        move(mine, s, row);
        return;
      }
      const m = realMark(cv, vol.id, s);
      const same = m && m.x === lineHash(row);
      const changed = !!m && sigDiff(m.sig, sigOf(vol, s), !!m.x).length > 0;
      // 전에 '같은 봉사'로 정한 줄(시간이 다름)은 그때 적은 것을 둔다
      if (same && (!changed || !sameAll(vol, s, row))) placed.push({ id: s.id, vol: vol.id });
      // 전에 손으로 '넣었어요'를 누른 것이면 그날을 남긴다
      else mark(vol, s, sigOf(vol, s), row, m && !changed ? m.at : o.now);
      if (mine && !mine.fixedAt) {
        // 같은 활동에 '같은 봉사'로 정한 학생이 있으면 시간도 나이스대로
        const all = plan.hits.filter((h) => h.vol.id === vol.id);
        setAct(tidyHours({ ...mine, to: endOf(mine), hours: undefined, students: mine.students.map((y) => ({ ...y, h: all.filter((h) => h.s.id === y.id)[0].row.h })), edited, fixedAt: o.now }));
      }
    });

  const chosen = plan.hits.filter((h) => h.ask);
  chosen.forEach(({ row, vol, s }) => {
    const act = actOf(vol.id);
    if (!act) {
      // 담당 선생님 활동은 담임이 고치지 않는다. 날짜나 시간이 다르면 '나이스에서 고쳐 주세요'로 보인다(글씨만 다른 것은 같은 것으로 본다)
      // 아직 확정하지 않은 활동은 적다 만 글이라 견줄 것이 아니다(빈칸으로 두면 나중에 채워도 바뀐 것으로 보지 않는다. 학교/개인은 관리대장 합계가 갈리므로 나이스 것을 적어 둔다)
      mark(vol, s, { ...sigOf(vol, s), f: row.from, t: row.to, h: row.h, k: row.kind, ...(vol.fixedAt ? {} : { p: '', w: '', a: '' }) }, row);
      return;
    }
    const mates = plan.hits.filter((h) => h.vol.id === act.id);
    const alone = mates.length === vol.students.length && mates.every((h) => h.row.key === row.key);
    if (act.fixedAt && act.from === row.from && endOf(act) === row.to && (act.kind === row.kind || alone)) {
      // 학교/개인 구분은 관리대장 합계가 갈리므로 나이스대로(그때는 장소도)
      const wide = spreadHours(act.kind === row.kind ? act : { ...act, kind: row.kind, place: row.place });
      const next = tidyHours({ ...wide, students: wide.students.map((y) => (y.id === s.id ? { ...y, h: row.h } : y)), edited });
      setAct(next);
      mark(next, next.students.filter((y) => y.id === s.id)[0], sigOf(next, next.students.filter((y) => y.id === s.id)[0]), row);
      return;
    }
    if (!act.fixedAt && whole(vol, row.key)) {
      // 적어 두기만 한 활동이고 모든 학생이 엑셀의 같은 활동에 있음: 그 자리에서 나이스 내용으로 채워 확정
      const next = tidyHours({
        ...act,
        name: act.name,
        from: row.from,
        to: row.to,
        what: row.what,
        place: row.place,
        kind: row.kind,
        area: row.area || act.area,
        hours: undefined,
        students: act.students.map((y) => ({ ...y, h: mates.filter((h) => h.s.id === y.id)[0].row.h })),
        edited,
        fixedAt: o.now
      });
      setAct(next);
      mark(next, next.students.filter((y) => y.id === s.id)[0], sigOf(next, next.students.filter((y) => y.id === s.id)[0]), row);
      return;
    }
    // 날짜가 다르거나 이 학생만 나이스에 있음: 옛 기록에서 빼고 나이스 내용으로 넣는다
    move(act, s, row);
  });

  let made = 0;
  let grown = 0;
  const put = plan.fresh.filter((r) => !o.skip[r.key]).concat(more);
  const landed: { [key: string]: string } = {};
  neisGroups(put).forEach((g) => {
    const r = g.row;
    const twin = cv.acts.filter(
      (a) =>
        !!a.fixedAt &&
        a.from === r.from &&
        endOf(a) === r.to &&
        a.kind === r.kind &&
        sameText(a.area) === sameText(r.area) &&
        sameText(a.what) === sameText(r.what) &&
        sameText(a.place) === sameText(r.place) &&
        !a.students.some((s) => g.students.some((y) => y.id === s.id))
    )[0];
    let vol: IVol;
    if (twin) {
      const wide = spreadHours(twin);
      const { single: _s, ...many } = tidyHours({ ...wide, students: addStudents(wide.students, g.students), edited });
      vol = many;
      setAct(vol);
      grown++;
    } else {
      vol = tidyHours({
        id: o.ids[g.key],
        name: r.what.slice(0, 80).trim(),
        at: o.now,
        by: o.by,
        own: o.cls,
        ...(g.students.length === 1 ? { single: true } : {}),
        kind: r.kind,
        from: r.from,
        to: r.to,
        place: r.place,
        what: r.what,
        area: r.area,
        students: g.students,
        fixedAt: o.now
      });
      if (!vol.id || cv.acts.some((a) => a.id === vol.id)) throw new NeisMovedError();
      cv.acts = cv.acts.concat([vol]);
      made++;
    }
    landed[g.key] = vol.id;
    g.students.forEach((s) => {
      const me = vol.students.filter((y) => y.id === s.id)[0];
      mark(vol, me, sigOf(vol, me), put.filter((y) => y.id === s.id && y.key === g.key)[0]);
    });
  });

  // 학생이 모두 옮겨 간 활동은 지우고, 올려 둔 확인서는 옮겨 간 활동에 잇는다
  Object.keys(from).forEach((id) => {
    const a = actOf(id);
    if (!a || a.students.length || (a.look || []).length) return;
    const to = actOf(landed[from[id]]);
    if (to) passMarks(cv, id, to);
    if (to && (a.certs || []).length) setAct({ ...to, certs: (to.certs || []).concat(a.certs!.filter((c) => !(to.certs || []).some((y) => y.url === c.url))) });
    cv.acts = cv.acts.filter((x) => x.id !== id);
  });

  // 다시 묻지 않을 짝: '다른 봉사'로 고른 것, 엑셀에 서로 다른 줄로 함께 있는 것
  const now = o.school.concat(cv.acts);
  const apart = (a: IVol, b: IVol): void => {
    if (a.id === b.id || (a.own ? 0 : 1) + (b.own ? 0 : 1) > 1 || nearness(a, { from: b.from, to: endOf(b), what: b.what, name: b.name }) < 1) return;
    if (!(cv.apart || {})[pairKey(a.id, b.id)]) cv.apart = { ...(cv.apart || {}), [pairKey(a.id, b.id)]: true };
  };
  const volOf = (id: string): IVol | undefined => now.filter((x) => x.id === id)[0];
  placed.forEach((x, i) => placed.slice(i + 1).forEach((y) => x.id === y.id && volOf(x.vol) && volOf(y.vol) && apart(volOf(x.vol)!, volOf(y.vol)!)));
  plan.asks.forEach((a) => o.picks[a.key] === 'new' && volOf(landed[a.row.key]) && volOf(a.vol.id) && apart(volOf(a.vol.id)!, volOf(landed[a.row.key])!));
  // 활동에서 뺀 줄은 새로 들어가지 않으니, 그 줄을 빼 둔 활동과 짝을 적어 다시 묻지 않는다
  plan.cut.forEach((c) => plan.asks.forEach((a) => {
    if (o.picks[a.key] === 'new' && a.row.key === c.row.key && a.list.some((x) => x.s.id === c.row.id) && a.vol.id !== c.vol.id) cv.apart = { ...(cv.apart || {}), [pairKey(a.vol.id, c.vol.id)]: true };
  }));
  // 한 기록과는 '다른 봉사', 다른 기록과는 '같은 봉사'로 고른 줄: 두 기록도 서로 다른 봉사다
  plan.asks.forEach((a) => {
    if (o.picks[a.key] !== 'new') return;
    plan.hits.filter((h) => h.row.key === a.row.key && a.list.some((x) => x.s.id === h.row.id)).forEach((h) => volOf(h.vol.id) && volOf(a.vol.id) && apart(volOf(a.vol.id)!, volOf(h.vol.id)!));
  });
  return { cv, made, grown, vols: placed.map((x) => x.vol).filter((x, i, l) => l.indexOf(x) === i) };
}

// ---------------------------------------------------------------- 두 번 적힌 봉사

/** 같은 학생이 같은 날짜로 두 활동에 들어 있음. 담당 선생님 활동과 우리 반 활동이면 담당 선생님 것을 남긴다 */
export interface IDupPair {
  key: string;
  keep: IVol;
  drop: IVol;
  sameDay: boolean;
  list: { id: string; name: string; keep?: number; drop?: number }[];
  /** 둘 다 나이스에 넣었다고 표시한 학생이 있음(나이스에도 두 번 들어 있을 수 있음) */
  both: boolean;
}

/** 같은 봉사가 두 번 적힌 것 같은 짝. 확정된 것끼리만 본다(확정 전에는 할 일도 합계도 없음) */
export function dupPairs(vols: IVol[], cv: IClassVol, roster: IRosterName[]): IDupPair[] {
  const out: IDupPair[] = [];
  const who = (s: IVolStudent): IRosterName | undefined => roster.filter((r) => sameVolStudent(s, r))[0];
  const marks = (v: IVol): number => Object.keys(cv.put[v.id] || {}).length;
  const all = vols.filter((v) => !v.own && v.fixedAt).concat(cv.acts.filter((a) => a.fixedAt));
  all.forEach((a, i) =>
    all.slice(i + 1).forEach((b) => {
      if ((!a.own && !b.own) || (cv.apart || {})[pairKey(a.id, b.id)]) return;
      const n = nearness(a, { from: b.from, to: endOf(b), what: b.what, name: b.name });
      if (n < 1) return;
      // 우리 반 활동끼리면 확인서가 있는 것, 나이스에 넣은 것을 남긴다
      const worth = (v: IVol): number => (v.own ? 0 : 1000) + ((v.certs || []).length ? 100 : 0) + Math.min(marks(v), 50);
      // 같으면 먼저 만든 것(목록 차례에 기대지 않는다: 화면과 파일의 차례가 다를 수 있음)
      const first = a.at < b.at || (a.at === b.at && a.id < b.id);
      const [keep, drop] = worth(b) > worth(a) || (worth(b) === worth(a) && !first) ? [b, a] : [a, b];
      const list: IDupPair['list'] = [];
      let both = false;
      drop.students.forEach((s) => {
        const r = who(s);
        const t = r && keep.students.filter((y) => sameVolStudent(y, r))[0];
        if (!t) return;
        if (realMark(cv, drop.id, s) && realMark(cv, keep.id, t)) both = true;
        list.push({ id: s.id, name: s.name, keep: hoursOf(keep, t), drop: hoursOf(drop, s) });
      });
      if (list.length) out.push({ key: pairKey(a.id, b.id), keep, drop, sameDay: n >= 2, list, both });
    })
  );
  return out;
}

/** 같은 봉사: drop에서 그 학생들을 빼고 keep 하나로. 나이스에 넣은 표시는 옮긴다 */
export function mergeDup(old: IClassVol, d: IDupPair, by: string, now: string): IClassVol {
  const cv = copyOf(old);
  const act = cv.acts.filter((a) => a.id === d.drop.id)[0];
  if (!act) return old;
  d.list.forEach((x) => {
    const m = realMark(cv, act.id, x);
    const t = d.keep.students.filter((s) => s.id === x.id)[0];
    const k = t && realMark(cv, d.keep.id, t);
    dropMark(cv, act.id, x.id);
    if (!m || !t) return;
    const put = (y: IPutMark): void => {
      cv.put[d.keep.id] = { ...(cv.put[d.keep.id] || {}), [x.id]: y };
    };
    if (!k) put({ ...m, v: d.keep.name, n: t.name, sig: { ...sigOf(d.keep, t), f: m.sig.f, t: m.sig.t, h: m.sig.h, k: m.sig.k } });
    else if (m.x && (!k.x || (k.x !== m.x && m.at > k.at))) put({ ...k, x: m.x, sig: { ...k.sig, f: m.sig.f, t: m.sig.t, h: m.sig.h, k: m.sig.k } });
  });
  const left = act.students.filter((s) => !d.list.some((x) => x.id === s.id));
  // 활동이 없어지면, 전에 빼 둔 학생의 '나이스에서 지워 주세요'도 남길 활동으로 옮긴다
  if (!left.length)
    passMarks(cv, act.id, d.keep);
  cv.acts = left.length ? cv.acts.map((a) => (a.id === act.id ? tidyHours({ ...a, students: left, edited: { at: now, name: by } }) : a)) : cv.acts.filter((a) => a.id !== act.id);
  return cv;
}
