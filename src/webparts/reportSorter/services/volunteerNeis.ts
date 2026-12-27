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
      who = undefined;
      // 여러 쪽이면 제목이 되풀이된다. 같은 반이면 이어서, 다른 반이면 따로
      const old = out.filter((x) => x.cls === meta.cls && x.year === meta.year)[0];
      cur = old || { name: file, ...meta, lines: [], bad: [] };
      if (!old) out.push(cur);
      return;
    }
    const cls = /(\d{4})\s*학년도\s*([1-3])\s*학년\s*(\d{1,2})\s*반/.exec(text);
    const span = /조회일자\s*:?\s*(\S+)\s*[-~]\s*(\S+)/.exec(text);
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
    const get = (k: Col): string => {
      const r = head![k];
      return r ? line.slice(r[0], r[1]).filter((x) => x)[0] || '' : '';
    };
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
    if ((num && !(/^\d{1,2}$/.test(num) && name)) || !who || !day || !to || to < day || !what || !okHours(hour)) {
      if (num && !name) who = undefined;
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
  for (const one of files) {
    if (/\.xls$/i.test(one.name)) throw new NeisVolError(`‘${one.name}’은 예전 엑셀 형식(.xls)입니다. 엑셀에서 열어 .xlsx로 저장한 뒤 다시 넣어 주세요.`);
    if (!/\.xls[xm]$/i.test(one.name)) throw new NeisVolError(`‘${one.name}’은 엑셀 파일이 아닙니다. 나이스에서 받은 엑셀(.xlsx)을 넣어 주세요.`);
    let sheets: Awaited<ReturnType<typeof readPlainXlsx>>;
    try {
      sheets = await readPlainXlsx(one.data);
    } catch {
      throw new NeisVolError(`‘${one.name}’ 파일을 열지 못했습니다. 암호가 걸려 있으면 풀어서, 아니면 나이스에서 다시 받아 넣어 주세요.`);
    }
    let any = false;
    sheets.forEach((s) =>
      (parseNeisVol(s.rows, one.name) || []).forEach((f) => {
        any = true;
        out.push({ f, at: one.at || 0 });
      })
    );
    if (!any) throw new NeisVolError(`‘${one.name}’에서 봉사활동 누가기록 표를 찾지 못했습니다. ${NEIS_VOL_PATH.join(' › ')}에서 받은 엑셀인지 봐 주세요.`);
  }
  // 먼저 받은 것부터(뒤에 받은 것이 이긴다)
  return out
    .map((x, i) => ({ ...x, i }))
    .sort((a, b) => ((a.f.printed || '') < (b.f.printed || '') ? -1 : (a.f.printed || '') > (b.f.printed || '') ? 1 : a.at - b.at || a.i - b.i))
    .map((x) => x.f);
}

/** 견줄 때 쓰는 글자: 띄어쓰기·문장부호와 앞의 (학교)/(개인)을 뺀다 */
export const sameText = (t: string): string =>
  String(t || '')
    .normalize('NFKC')
    .replace(/^\s*\(\s*(학교|개인)\s*\)/, '')
    .replace(/[\s,.·ㆍ・‧∙/()~'"‘’“”:;-]/g, '')
    .toLowerCase();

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
  /** 활동으로 묶는 열쇠(날짜·내용·장소·영역) */
  key: string;
}

export interface INeisBook {
  rows: INeisRow[];
  /** 우리 반 명단에서 찾지 못한 학생(넣지 않음) */
  away: { num: number; name: string; count: number }[];
  /** 나이스에 똑같은 봉사가 두 번 들어 있는 학생(한 번만 넣음) */
  twice: { id: string; name: string; what: string; from: string }[];
  /** 읽지 못한 줄 */
  bad: { file: string; lines: number[] }[];
  /** 더 나중에 받은 파일과 기간이 같아 쓰지 않은 파일 */
  old: string[];
  span?: { from: string; to: string };
}

const covers = (a: INeisFile, b: INeisFile): boolean => !!a.span && !!b.span && a.span.from <= b.span.from && a.span.to >= b.span.to;
const lineKey = (l: Pick<INeisLine, 'from' | 'to' | 'what' | 'place' | 'area'>): string => [l.from, l.to, sameText(l.what), sameText(l.place), sameText(l.area)].join('|');
/** 나이스에 든 내용의 지문. 같은 엑셀을 다시 넣었을 때 이미 정한 줄을 알아본다 */
const lineHash = (l: Pick<INeisLine, 'from' | 'to' | 'what' | 'place' | 'area' | 'h'>): string => hashText(`${lineKey(l)}|${l.h}`);

/** 읽은 파일들을 우리 반 명단과 맞춘다. 다른 반·다른 학년도 엑셀이면 오류 */
export function neisBook(files: INeisFile[], cls: string, year: number, roster: IRosterName[]): INeisBook {
  const other = files.filter((f) => f.cls && f.cls !== cls);
  const mine = files.filter((f) => !f.cls || f.cls === cls);
  if (!mine.length) throw new NeisVolError(`이 엑셀은 ${other.map((f) => clsLabel(f.cls!)).filter((x, i, a) => a.indexOf(x) === i).join(', ')} 것입니다. ${clsLabel(cls)} 엑셀을 넣어 주세요.`);
  const past = mine.filter((f) => f.year && f.year !== year)[0];
  if (past) throw new NeisVolError(`이 엑셀은 ${past.year}학년도 것입니다. ${year}학년도로 조회해 받은 엑셀을 넣어 주세요.`);
  const use = mine.filter((f, i) => !mine.some((g, k) => k > i && covers(g, f)));
  const byLine: { [who: string]: { num: number; name: string; keys: { [key: string]: INeisLine[] } } } = {};
  const twice: { who: string; l: INeisLine }[] = [];
  use.forEach((f) => {
    const seen: { [k: string]: boolean } = {};
    f.lines.forEach((l) => {
      const who = `${l.num}|${sameText(l.name)}`;
      const p = (byLine[who] = byLine[who] || { num: l.num, name: l.name, keys: {} });
      const key = lineKey(l);
      // 기간이 겹치는 파일이 둘이면 나중에 받은 것으로 바꾼다
      if (!seen[`${who}|${key}`]) p.keys[key] = [];
      seen[`${who}|${key}`] = true;
      if (p.keys[key].some((x) => x.h === l.h)) twice.push({ who, l });
      else p.keys[key].push(l);
    });
  });
  const book: INeisBook = {
    rows: [],
    away: [],
    twice: [],
    bad: use.filter((f) => f.bad.length).map((f) => ({ file: f.name, lines: f.bad })),
    old: mine.filter((f) => use.indexOf(f) < 0).map((f) => f.name),
    span: use.length === 1 ? use[0].span : undefined
  };
  const [g, c] = cls.split('-').map(Number);
  const ids: { [who: string]: string } = {};
  Object.keys(byLine)
    .sort((a, b) => byLine[a].num - byLine[b].num)
    .forEach((who) => {
      const p = byLine[who];
      const id = `${g}${pad2(c)}${pad2(p.num)}`;
      let s: IRosterName | undefined = roster.filter((r) => sameVolStudent({ id, name: p.name }, r))[0];
      if (!s) {
        // 번호만 바뀐 학생: 이름이 우리 반에 하나뿐이면 그 학생
        const same = roster.filter((r) => sameStudentName({ name: r.name, formalName: r.formalName }, p.name));
        s = same.length === 1 ? same[0] : undefined;
      }
      const lines = Object.keys(p.keys).reduce((a: { key: string; l: INeisLine }[], k) => a.concat(p.keys[k].map((l, n) => ({ key: n ? `${k}#${n + 1}` : k, l }))), []);
      if (!s) {
        book.away.push({ num: p.num, name: p.name, count: lines.length });
        return;
      }
      ids[who] = s.id;
      const { id: sid, name } = s;
      lines.forEach(({ key, l }) => {
        const { num: _n, ...rest } = l;
        book.rows.push({ ...rest, id: sid, name, key });
      });
    });
  twice.forEach((t) => {
    const r = book.rows.filter((x) => x.id === ids[t.who])[0];
    if (r) book.twice.push({ id: r.id, name: r.name, what: t.l.what, from: t.l.from });
  });
  return book;
}

/** 두 기록이 같은 봉사일 수 있는지(같은 학생이라는 것은 부르는 쪽이 본다). 날짜가 같으면 2 넘게, 날짜가 겹치거나 아직 없고 내용이 비슷하면 1 넘게 */
function nearness(v: IVol, r: { from: string; to: string; what: string; name?: string }): number {
  const like = Math.max(likeness(v.name, r.what), likeness(v.what, r.what), r.name ? likeness(v.name, r.name) : 0);
  if (!v.from) return like >= LIKE ? 1 + like * 0.9 : 0;
  if (v.from === r.from && (endOf(v) === r.to || (!v.to && !v.fixedAt))) return 2 + like;
  return like >= LIKE && v.from <= r.to && endOf(v) >= r.from ? 1 + like * 0.9 : 0;
}

export type NeisPick = 'same' | 'new';

/** 선생님이 정할 것: 앱의 기록과 엑셀 한 묶음이 같은 봉사인지 */
export interface INeisAsk {
  key: string;
  vol: IVol;
  row: INeisRow;
  list: { s: IVolStudent; h: number; app?: number }[];
  /** 날짜까지 같음(아니면 날짜는 다르지만 내용이 비슷함) */
  sameDay: boolean;
}

export interface INeisPlan {
  /** 이미 있는 것(넣지 않고 '나이스에 넣음'만 맞춤) */
  same: { vol: IVol; students: IVolStudent[] }[];
  asks: INeisAsk[];
  /** 묻지 않고 새로 넣을 줄 */
  fresh: INeisRow[];
  hits: { row: INeisRow; vol: IVol; ask?: string }[];
}

const realMark = (cv: IClassVol, vol: string, s: { id: string; name: string }): IPutMark | undefined => {
  const m = (cv.put[vol] || {})[s.id];
  return m && (!m.n || sameText(m.n) === sameText(s.name)) ? m : undefined;
};

/** 엑셀 줄마다 앱에 이미 있는지 본다. vols = 우리 반이 보는 활동(학교 활동 + 우리 반 활동) */
export function planNeis(rows: INeisRow[], vols: IVol[], cv: IClassVol): INeisPlan {
  const plan: INeisPlan = { same: [], asks: [], fresh: [], hits: [] };
  const used: { [k: string]: boolean } = {};
  const inVol = (v: IVol, r: INeisRow): IVolStudent | undefined => v.students.filter((s) => s.id === r.id && sameText(s.name) === sameText(r.name))[0];
  const rest: INeisRow[] = [];
  rows.forEach((r) => {
    const hit = vols.filter((v) => {
      const s = inVol(v, r);
      if (!s || used[`${v.id}|${r.id}`]) return false;
      const m = realMark(cv, v.id, s);
      if (m && m.x === lineHash(r)) return true;
      return v.from === r.from && endOf(v) === r.to && hoursOf(v, s) === r.h && sameText(v.what) === sameText(r.what) && sameText(v.place) === sameText(r.place);
    })[0];
    if (!hit) {
      rest.push(r);
      return;
    }
    used[`${hit.id}|${r.id}`] = true;
    plan.hits.push({ row: r, vol: hit });
    let g = plan.same.filter((x) => x.vol === hit)[0];
    if (!g) plan.same.push((g = { vol: hit, students: [] }));
    g.students.push(inVol(hit, r)!);
  });
  rest.forEach((r) => {
    const near = vols
      .filter((v) => inVol(v, r) && !used[`${v.id}|${r.id}`])
      .map((v) => ({ v, n: nearness(v, r) + (hoursOf(v, inVol(v, r)!) === r.h ? 0.05 : 0) }))
      .filter((x) => x.n >= 1)
      .sort((a, b) => b.n - a.n)[0];
    if (!near) {
      plan.fresh.push(r);
      return;
    }
    const key = `${near.v.id}|${r.key}`;
    plan.hits.push({ row: r, vol: near.v, ask: key });
    let a = plan.asks.filter((x) => x.key === key)[0];
    if (!a) plan.asks.push((a = { key, vol: near.v, row: r, list: [], sameDay: near.n >= 2 }));
    const s = inVol(near.v, r)!;
    a.list.push({ s, h: r.h, app: hoursOf(near.v, s) });
  });
  return plan;
}

/** 새로 넣을 활동 하나 */
export interface INeisGroup {
  key: string;
  row: INeisRow;
  students: IVolStudent[];
}

/** 새로 넣을 줄을 활동으로 묶는다(날짜 순). picks에서 '다른 봉사'로 고른 것도 함께 */
export function neisGroups(plan: INeisPlan, picks: { [ask: string]: NeisPick | undefined }): INeisGroup[] {
  const by: { [key: string]: INeisGroup } = {};
  const add = (r: INeisRow): void => {
    const g = (by[r.key] = by[r.key] || { key: r.key, row: r, students: [] });
    g.students = addStudents(g.students, [{ id: r.id, name: r.name, h: r.h }]);
  };
  plan.fresh.forEach(add);
  plan.hits.forEach((x) => x.ask && picks[x.ask] === 'new' && add(x.row));
  return Object.keys(by)
    .map((k) => by[k])
    .sort((a, b) => (a.row.from < b.row.from ? -1 : a.row.from > b.row.from ? 1 : a.row.what < b.row.what ? -1 : a.row.what > b.row.what ? 1 : 0));
}

export const pairKey = (a: string, b: string): string => [a, b].sort().join('|');

const putMark = (cv: IClassVol, vol: IVol, s: { id: string; name: string }, sig: IVolSig, x: string, at: string): void => {
  cv.put[vol.id] = { ...(cv.put[vol.id] || {}), [s.id]: { at, v: vol.name, n: s.name, sig, x } };
};
const dropMark = (cv: IClassVol, vol: string, id: string): void => {
  if (!cv.put[vol]) return;
  const rest = { ...cv.put[vol] };
  delete rest[id];
  if (Object.keys(rest).length) cv.put[vol] = rest;
  else delete cv.put[vol];
};

export const NEIS_MOVED = '그사이 우리 반 봉사활동 기록이 바뀌었습니다. 엑셀을 다시 넣어 주세요. 아직 아무것도 저장하지 않았습니다.';

export interface INeisApply {
  school: IVol[];
  rows: INeisRow[];
  picks: { [ask: string]: NeisPick | undefined };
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
}

/** 지금 저장된 우리 반 기록(cv)에 엑셀 내용을 얹은 새 기록. 미리 본 것과 달라졌으면 멈춘다 */
export function applyNeis(old: IClassVol, o: INeisApply): INeisDone {
  const cv: IClassVol = { ...old, acts: old.acts.slice(), put: { ...old.put } };
  const mineOf = (): IVol[] => o.school.concat(cv.acts);
  const plan = planNeis(o.rows, mineOf(), cv);
  if (plan.asks.some((a) => !o.picks[a.key])) throw new NeisVolError(NEIS_MOVED);
  const setAct = (a: IVol): void => {
    cv.acts = cv.acts.map((x) => (x.id === a.id ? a : x));
  };
  const actOf = (id: string): IVol | undefined => cv.acts.filter((x) => x.id === id)[0];
  const edited = { at: o.now, name: o.by.name };
  const touched: { [id: string]: boolean } = {};
  const more: INeisRow[] = [];

  plan.hits.forEach(({ row, vol, ask }) => {
    const s = { id: row.id, name: row.name };
    const x = lineHash(row);
    if (!ask) {
      const v = actOf(vol.id) || vol;
      const me = v.students.filter((y) => y.id === row.id)[0];
      const m = realMark(cv, v.id, me);
      // 엑셀 줄이 앱 내용과 같으면 넣은 내용도 앱 내용. 전에 '같은 봉사'로 정한 줄이면 그때 적은 것을 그대로 둔다
      if (m && m.x === x) return;
      // 전에 손으로 '넣었어요'를 누른 것이면 그날을 남긴다
      putMark(cv, v, me, sigOf(v, me), x, m && !sigDiff(m.sig, sigOf(v, me)).length ? m.at : o.now);
      touched[v.id] = true;
      return;
    }
    if (o.picks[ask] === 'new') return;
    const act = actOf(vol.id);
    if (!act) {
      // 담당 선생님 활동은 담임이 고치지 않는다. 날짜나 시간이 다르면 '나이스에서 고쳐 주세요'로 보인다(글씨만 다른 것은 같은 것으로 본다)
      const me = vol.students.filter((y) => y.id === row.id)[0];
      putMark(cv, vol, s, { ...sigOf(vol, me), f: row.from, t: row.to, h: row.h }, x, o.now);
      return;
    }
    touched[act.id] = true;
    if (act.from && (act.from !== row.from || (endOf(act) !== row.to && !(!act.to && !act.fixedAt)))) {
      // 우리 반 활동인데 날짜가 다름: 옛 기록에서 빼고 나이스 내용으로 넣는다
      setAct({ ...act, students: act.students.filter((y) => y.id !== row.id), edited });
      dropMark(cv, act.id, row.id);
      more.push(row);
      return;
    }
    const base = act.fixedAt ? act : { ...act, from: row.from, to: row.to, what: row.what, place: row.place, area: row.area, kind: row.kind };
    const wide = spreadHours(base);
    const next = tidyHours({ ...wide, students: wide.students.map((y) => (y.id === row.id ? { ...y, h: row.h } : y)), edited });
    setAct(next);
    putMark(cv, next, s, sigOf(next, next.students.filter((y) => y.id === row.id)[0]), x, o.now);
  });

  let made = 0;
  let grown = 0;
  const groups = neisGroups({ ...plan, fresh: plan.fresh.concat(more) }, o.picks);
  const moved = more.map((r) => `${r.key}|${r.id}`);
  groups.forEach((g) => {
    // 체크를 끈 묶음은 넣지 않는다. 옛 기록을 바꾸기로 한 학생은 빠지지 않게 넣는다
    const list = o.skip[g.key] ? g.students.filter((s) => moved.indexOf(`${g.key}|${s.id}`) >= 0) : g.students;
    if (!list.length) return;
    const r = g.row;
    const twin = cv.acts.filter(
      (a) => !!a.fixedAt && a.from === r.from && endOf(a) === r.to && sameText(a.what) === sameText(r.what) && sameText(a.place) === sameText(r.place) && !a.students.some((s) => list.some((y) => y.id === s.id))
    )[0];
    let vol: IVol;
    if (twin) {
      const wide = spreadHours(twin);
      const { single: _s, ...many } = tidyHours({ ...wide, students: addStudents(wide.students, list), edited });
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
        ...(list.length === 1 ? { single: true } : {}),
        kind: r.kind,
        from: r.from,
        to: r.to,
        place: r.place,
        what: r.what,
        area: r.area,
        students: list,
        fixedAt: o.now
      });
      if (!vol.id || cv.acts.some((a) => a.id === vol.id)) throw new NeisVolError(NEIS_MOVED);
      cv.acts = cv.acts.concat([vol]);
      made++;
    }
    list.forEach((s) => {
      const row = o.rows.filter((y) => y.id === s.id && y.key === g.key)[0];
      putMark(cv, vol, s, sigOf(vol, vol.students.filter((y) => y.id === s.id)[0]), lineHash(row), o.now);
    });
    // '다른 봉사'로 고른 짝은 다시 묻지 않는다
    plan.hits.forEach((x) => {
      if (x.ask && o.picks[x.ask] === 'new' && x.row.key === g.key && list.some((s) => s.id === x.row.id)) cv.apart = { ...(cv.apart || {}), [pairKey(x.vol.id, vol.id)]: true };
    });
  });

  // 학생이 모두 옮겨 간 우리 반 활동은 지우고, 다 채워졌고 모두 나이스에 있는 활동은 확정한다
  cv.acts = cv.acts
    .filter((a) => a.students.length > 0 || !touched[a.id])
    .map((a) => (touched[a.id] && !a.fixedAt && !missingOf(a).length && a.students.every((s) => !!realMark(cv, a.id, s)) ? { ...a, to: endOf(a), fixedAt: o.now } : a));
  return { cv, made, grown };
}

// ---------------------------------------------------------------- 담당 선생님 활동과 겹침

/** 담당 선생님 활동과 우리 반 활동에 같은 학생이 같은 날짜로 들어 있음 */
export interface IDupPair {
  key: string;
  school: IVol;
  own: IVol;
  sameDay: boolean;
  list: { id: string; name: string; school?: number; own?: number }[];
  /** 둘 다 나이스에 넣었다고 표시한 학생이 있음(나이스에도 두 번 들어 있을 수 있음) */
  both: boolean;
}

/** 같은 봉사가 두 번 적힌 것 같은 짝. 확정된 것끼리만 본다(확정 전에는 할 일도 합계도 없음) */
export function dupPairs(vols: IVol[], cv: IClassVol, roster: IRosterName[]): IDupPair[] {
  const out: IDupPair[] = [];
  const here = (s: IVolStudent): boolean => roster.some((r) => sameVolStudent(s, r));
  vols
    .filter((v) => !v.own && v.fixedAt)
    .forEach((v) =>
      cv.acts
        .filter((a) => a.fixedAt && !(cv.apart || {})[pairKey(v.id, a.id)])
        .forEach((a) => {
          const n = nearness(v, { from: a.from, to: endOf(a), what: a.what, name: a.name });
          if (n < 1) return;
          const list: IDupPair['list'] = [];
          let both = false;
          a.students.filter(here).forEach((s) => {
            const t = v.students.filter((y) => y.id === s.id && sameText(y.name) === sameText(s.name))[0];
            if (!t) return;
            const [m, k] = [realMark(cv, a.id, s), realMark(cv, v.id, t)];
            // 엑셀에서 서로 다른 줄로 확인했으면 다른 봉사
            if (m && k && m.x && k.x && m.x !== k.x) return;
            if (m && k) both = true;
            list.push({ id: s.id, name: s.name, school: hoursOf(v, t), own: hoursOf(a, s) });
          });
          if (list.length) out.push({ key: pairKey(v.id, a.id), school: v, own: a, sameDay: n >= 2, list, both });
        })
    );
  return out;
}

/** 같은 봉사: 우리 반 활동에서 그 학생들을 빼고 담당 선생님 활동 하나로. 나이스에 넣은 표시는 옮긴다 */
export function mergeDup(old: IClassVol, d: IDupPair, by: string, now: string): IClassVol {
  const cv: IClassVol = { ...old, acts: old.acts.slice(), put: { ...old.put } };
  const act = cv.acts.filter((a) => a.id === d.own.id)[0];
  if (!act) return old;
  d.list.forEach((x) => {
    const m = realMark(cv, act.id, x);
    const t = d.school.students.filter((s) => s.id === x.id)[0];
    if (m && t && !realMark(cv, d.school.id, t))
      cv.put[d.school.id] = { ...(cv.put[d.school.id] || {}), [x.id]: { ...m, v: d.school.name, n: t.name, sig: { ...sigOf(d.school, t), f: m.sig.f, t: m.sig.t, h: m.sig.h } } };
    dropMark(cv, act.id, x.id);
  });
  const left = act.students.filter((s) => !d.list.some((x) => x.id === s.id));
  cv.acts = left.length ? cv.acts.map((a) => (a.id === act.id ? tidyHours({ ...a, students: left, edited: { at: now, name: by } }) : a)) : cv.acts.filter((a) => a.id !== act.id);
  return cv;
}
