import { DAYS } from './schedule';
import { ITtDraft, ITtJob, allSlots, gradesOf, hoursOfJob, isBlk, isJoin, jobsOf, newJobId, pairsOf, parseRange, rangeText, slotKey, slotOf, slotsText, sortJobs, teachersOf, withPeriods } from './ttMake';
import { ITtRow, ITtSheet, sheetName, shortFile } from './ttRead';
import { rowsPrompt, wishPrompt } from './ttAiGuide';

/**
 * 코파일럿으로 채우기·말로 고치기(사용자 요청 2026-12-27).
 * 코파일럿은 자료와 말을 정해진 줄(시수|…, 못함|…)로 바꾸는 일만 하고, 이 파일이 그 줄을 읽어 시수와 조건으로 만든다.
 * 선생님이 체크한 것만 들어가고, 시간표를 짜는 것은 앱의 계산(ttSolve)이 한다.
 * 보내는 글은 ttAiGuide.ts에 있다.
 */

// ---------------------------------------------------------------- 오류 글

export type TtAiKind = 'license' | 'consent' | 'popup' | 'login' | 'denied' | 'busy' | 'long' | 'slow' | 'offline' | 'unread' | 'empty' | 'other';
const ERR: { [k in TtAiKind]: string } = {
  license: '코파일럿 라이선스가 없어 쓸 수 없습니다. 관리자에게 라이선스를 요청해 주세요.',
  consent: '코파일럿을 쓰려면 권한 허락이 필요합니다. 다시 누르고 뜨는 창에서 허락해 주세요.',
  popup: '권한을 허락하는 창이 막혔습니다. 브라우저에서 팝업을 허용한 뒤 다시 눌러 주세요.',
  login: '로그인이 끝났습니다. 앱을 닫았다 다시 연 뒤 눌러 주세요.',
  denied: '이 계정은 코파일럿을 쓸 권한이 없습니다. 관리자에게 알려 주세요.',
  busy: '지금 코파일럿이 바쁩니다. 1~2분 뒤 다시 눌러 주세요.',
  long: '자료가 길어 끝까지 못 읽었습니다. 학년별로 나눠 올려 주세요.',
  slow: '코파일럿 답이 너무 늦어 멈췄습니다. 잠시 뒤 다시 눌러 주세요.',
  offline: '인터넷이 끊겼습니다. 연결을 확인하고 다시 눌러 주세요.',
  unread: '코파일럿 답을 읽지 못했습니다. 다시 한 번 눌러 주세요.',
  empty: '자료를 올리거나 원하는 내용을 적어 주세요.',
  other: '코파일럿이 답하지 못했습니다. 잠시 뒤 다시 눌러 주세요.'
};
/** 화면에는 늘 짧은 한 줄(message)만. raw는 관리자가 '자세히'를 열 때만 */
export class TtAiError extends Error {
  public kind: TtAiKind;
  public raw?: string;
  constructor(kind: TtAiKind, raw?: string) {
    super(ERR[kind]);
    Object.setPrototypeOf(this, TtAiError.prototype);
    this.name = 'TtAiError';
    this.kind = kind;
    this.raw = raw && raw !== ERR[kind] ? raw.slice(0, 300) : undefined;
  }
}
/** 어떤 오류든 짧은 한 줄로. 403은 라이선스가 없는 것인지 권한이 없는 것인지 여기서는 알 수 없어 denied로 둔다(askTt가 라이선스를 한 번 더 본다) */
export function ttAiError(e: unknown): TtAiError {
  if (e instanceof TtAiError) return e;
  const x = (e || {}) as { status?: number; message?: string; errorCode?: string; code?: string; name?: string };
  const m = String(x.message || e || '');
  const all = `${x.errorCode || ''} ${x.code || ''} ${x.name || ''} ${m}`;
  const kind = ((): TtAiKind => {
    if (/popup_window_error|empty_window_error|popup.*block|팝업/i.test(all)) return 'popup';
    if (/licen[sc]e|라이선스|라이센스/i.test(m)) return 'license';
    if (/user_cancelled|interaction_in_progress|consent|AADSTS65001|AADSTS90094|AADSTS90008|interaction_required/i.test(all)) return 'consent';
    if (x.status === 401) return 'login';
    if (x.status === 403) return 'denied';
    if (x.status === 429 || x.status === 503 || /TooManyRequests|throttl/i.test(all)) return 'busy';
    if (x.status === 413 || (x.status === 400 && /too (?:long|large|many)|length|limit|exceed|maximum|token/i.test(m))) return 'long';
    if (x.code === 'timeout' || x.status === 504 || x.status === 408) return 'slow';
    if (x.code === 'network') return 'offline';
    if (!x.status && /forbidden|unauthorized|accessdenied/i.test(all)) return 'denied';
    return 'other';
  })();
  return new TtAiError(kind, `${x.status ? `${x.status} ` : ''}${x.code || ''} ${m}`.trim());
}

// ---------------------------------------------------------------- 답 읽기

export interface IAiLine {
  kind: string;
  /** 칸들(종류 다음부터) */
  f: string[];
}
const KINDS = ['시수', '합계', '빼기', '못함', '나옴', '피하기', '이어서', '합반', '함께', '정해진', '규칙', '교시', '질문', '안됨'];
const strip = (s: string): string =>
  s
    .replace(/\[\^?\d+\^?\](?!\S*\|)/g, '')
    .replace(/<\/?[A-Za-z][^>]*>/g, '')
    .replace(/[\ue000-\uf8ff]+/g, '')
    .replace(/\*\*|`/g, '')
    .trim();
/** 코파일럿 답 → 줄들. 표나 목록으로 꾸며 와도 읽는다. end = '끝'까지 왔는지(아니면 답이 끊긴 것) */
export function readAnswer(answer: string): { lines: IAiLine[]; end: boolean } {
  const lines: IAiLine[] = [];
  let end = false;
  String(answer || '')
    .split(/\r?\n/)
    .forEach((l) => {
      const t = strip(l.replace(/｜/g, '|').replace(/\\\|/g, '|')).replace(/^[\s|>*•·-]+/, '').replace(/^\d+[.)]\s*/, '').replace(/\|\s*$/, '').trim();
      if (/^끝[.\s]*$/.test(t)) end = true;
      const f = t.split('|').map((x) => x.trim());
      const kind = f[0].replace(/\s/g, '');
      // 모양 설명('시수|선생님|학년|…')을 그대로 되돌려 준 줄은 뺀다
      if (f.length < 2 || KINDS.indexOf(kind) < 0 || /^(선생님|학년|부탁한 말|물어볼 말|곳 이름|이름|요일)$/.test(f[1])) return;
      lines.push({ kind, f: f.slice(1) });
    });
  return { lines, end };
}

const DAY = '[월화수목금]';
const DAYSET = `(?:매일|평일|${DAY}(?:요일)?(?:\\s*[·,/~\\-]?\\s*${DAY}(?:요일)?)*)`;
const TIME = '(?:오전|오후|종일|하루\\s*종일|하루|전체|모두|전부|첫\\s*교시|마지막\\s*교시|마지막|점심\\s*(?:전|앞|뒤|후)|\\d\\s*(?:교시)?(?:\\s*[~\\-·,/]\\s*\\d\\s*(?:교시)?)*(?:\\s*(?:이후|부터|이전|까지))?)';
/** '화 5-7, 수 오전', '월·수 종일', '매일 1교시' → 칸들. 알아볼 수 없는 글이 남으면 undefined */
export function readWhen(d: ITtDraft, text: string): string[] | undefined {
  const t = String(text || '').normalize('NFKC').replace(/[∼〜–—]/g, '-').replace(/에|만|은|는/g, ' ').trim();
  const re = new RegExp(`(${DAYSET})?\\s*(${TIME})?`, 'g');
  const out: { [s: string]: boolean } = {};
  let left = t;
  let hit = false;
  for (let m = re.exec(t); m && re.lastIndex <= t.length; m = re.exec(t)) {
    if (!m[0]) {
      if (re.lastIndex >= t.length) break;
      re.lastIndex++;
      continue;
    }
    if (!m[1] && !m[2]) continue;
    left = left.replace(m[0], ' ');
    hit = true;
    const days = daysIn(m[1]);
    const time = (m[2] || '').replace(/\s/g, '');
    days.forEach((q) => periodsIn(time, d.periods[q], d.lunch).forEach((p) => (out[slotKey(q, p)] = true)));
  }
  if (!hit || left.replace(/[\s,;/·및과와]/g, '')) return undefined;
  const ok = allSlots(d).filter((s) => out[s]);
  return ok.length ? ok : undefined;
}
function daysIn(t: string | undefined): number[] {
  const s = String(t || '').replace(/요일|\s/g, '');
  if (!s || /매일|평일/.test(s)) return [0, 1, 2, 3, 4];
  const out: number[] = [];
  const re = /([월화수목금])(?:[~-]([월화수목금]))?/g;
  for (let m = re.exec(s); m; m = re.exec(s)) {
    const a = DAYS.indexOf(m[1]);
    const b = m[2] ? DAYS.indexOf(m[2]) : a;
    for (let q = Math.min(a, b); q <= Math.max(a, b); q++) if (out.indexOf(q) < 0) out.push(q);
  }
  return out;
}
function periodsIn(t: string, n: number, lunch: number): number[] {
  const all = Array.from({ length: n }, (_, i) => i + 1);
  if (!t || /종일|하루|전체|모두|전부/.test(t)) return all;
  if (/오전|점심(전|앞)/.test(t)) return all.filter((p) => p <= lunch);
  if (/오후|점심(뒤|후)/.test(t)) return all.filter((p) => p > lunch);
  if (/첫/.test(t)) return [1];
  if (/마지막/.test(t)) return n ? [n] : [];
  const nums = t.replace(/교시|이후|부터|이전|까지/g, '');
  if (/이후|부터/.test(t)) return all.filter((p) => p >= Number(nums.charAt(0)));
  if (/이전|까지/.test(t) && nums.length === 1) return all.filter((p) => p <= Number(nums));
  const want = parseRange(nums.replace(/[·/]/g, ',').replace(/~/g, '-')) || [];
  return all.filter((p) => want.indexOf(p) >= 0);
}

const none = (s: string | undefined): boolean => !s || /^[-–—?xX]$|^없음$|^모름$/.test(s.trim());
const numOf = (s: string | undefined): number | undefined => {
  const m = /^(\d{1,2})(?:\.0)?\s*(?:시간|번|회|교시|개?\s*반)?$/.exec(String(s || '').trim());
  return m ? Number(m[1]) : undefined;
};
const gradeOf = (s: string | undefined): number => Number((/^([1-3])\s*(?:학년)?$/.exec(String(s || '').trim()) || [])[1]) || 0;
const nameOf = (s: string): string => s.replace(/\s+/g, '').replace(/(선생님|교사|쌤)$/, '');
const base = (t: string): string => t.replace(/\(.*\)$/, '');
const subOf = (s: string | undefined): string => (none(s) ? '' : String(s).replace(/[_\s]/g, '').slice(0, 12));
/** '1-4', '1,3반', '101', 'A,D', 'A묶음' → 반 또는 묶음 */
function unitsIn(g: number, s: string | undefined): { cls: number[]; blk: string[] } {
  const t = String(s || '').normalize('NFKC').toUpperCase().replace(/묶음|블록|블럭|타임/g, '').replace(/\d\s*학년/g, '').trim();
  if (none(t)) return { cls: [], blk: [] };
  if (/^[A-H](?:\s*[,·/\s]?\s*[A-H])*$/.test(t)) return { cls: [], blk: (t.match(/[A-H]/g) || []).filter((x, i, l) => l.indexOf(x) === i).sort() };
  if (/^[A-H]\s*[-~]\s*[A-H]$/.test(t)) {
    const [a, b] = [t.charCodeAt(0), t.charCodeAt(t.length - 1)];
    return { cls: [], blk: Array.from({ length: Math.max(0, b - a + 1) }, (_, i) => String.fromCharCode(a + i)) };
  }
  // 101, 203처럼 교실 번호로 온 것
  const l = parseRange(t.replace(new RegExp(`(?<!\\d)${g || '[1-3]'}(\\d{2})(?!\\d)`, 'g'), (_, c: string) => String(Number(c)))) || [];
  return { cls: l.filter((c) => c <= 20), blk: [] };
}

// ---------------------------------------------------------------- 묻기

/** 한 번에 보내는 자료 글자 수. 길면 답이 끊기거나 늦어져 나눠 묻는다 */
export const CHUNK = 3000;
export const MAX_CHUNKS = 16;

/** 어디서 읽은 줄인지(sheet가 -1이면 적은 말) */
export interface IAiGot {
  sheet: number;
  lines: IAiLine[];
}
export interface IAiRaw {
  got: IAiGot[];
  /** 끝내 못 읽은 부분 */
  failed: string[];
}
interface IPart {
  sheet: number;
  rows: ITtRow[];
  head: ITtRow[];
}

const letter = (c: number): string => (c < 26 ? '' : String.fromCharCode(64 + Math.floor(c / 26))) + String.fromCharCode(65 + (c % 26));
export const rowText = (r: ITtRow): string => `[${r.n}] ${r.cells.length === 1 && !r.cells[0].c ? r.cells[0].text : r.cells.map((c) => `${letter(c.c)}:${c.text}`).join(' | ')}`;

const firstCol = (rows: ITtRow[]): number => Math.min(...rows.filter((r) => r.cells.length > 1).map((r) => r.cells[0].c), 99);
/** 이어지는 덩이 앞에 붙일 줄: 머리글, 그리고 이름 칸이 빈 줄에서 시작하면 그 이름이 적힌 줄 */
function headFor(rows: ITtRow[], from: ITtRow, head: ITtRow[]): ITtRow[] {
  if (from.cells[0].c <= firstCol(rows)) return head;
  const above = rows.filter((r) => r.n < from.n && r.cells[0].c <= firstCol(rows)).pop();
  return above && head.indexOf(above) < 0 ? head.concat(above) : head;
}
/** 자료를 덩이로 나눈다. 이름 칸이 비지 않은 줄에서만 끊어 한 선생님이 두 덩이로 갈리지 않게 */
export function partsOf(sheets: ITtSheet[]): IPart[] {
  const out: IPart[] = [];
  sheets.forEach((s, sheet) => {
    const first = firstCol(s.rows);
    let cur: ITtRow[] = [];
    let size = 0;
    const head = s.rows.slice(0, 4);
    const push = (): void => {
      if (cur.length) out.push({ sheet, rows: cur, head: cur[0] === s.rows[0] ? [] : headFor(s.rows, cur[0], head) });
      cur = [];
      size = 0;
    };
    s.rows.forEach((r) => {
      const n = rowText(r).length + 1;
      if (size + n > CHUNK * 1.6 || (size + n > CHUNK && r.cells[0].c <= first)) push();
      cur.push(r);
      size += n;
    });
    push();
  });
  return out;
}

export interface IAskTt {
  /** 코파일럿에 한 번 묻기 */
  ask: (text: string) => Promise<string>;
  /** 내 계정에 코파일럿 라이선스가 있는지(모르면 undefined). 거절됐을 때만 본다 */
  licensed?: () => Promise<boolean | undefined>;
  draft: ITtDraft;
  sheets: ITtSheet[];
  wish: string;
  on?: (done: number, total: number) => void;
  stopped?: () => boolean;
}
const FATAL: TtAiKind[] = ['license', 'consent', 'popup', 'login', 'denied', 'offline'];

/** 자료와 말을 나눠 묻고 답을 모은다. 일부만 못 읽었으면 failed에 적고, 하나도 못 읽었으면 까닭을 던진다 */
export async function askTt(o: IAskTt): Promise<IAiRaw> {
  const parts: (IPart | undefined)[] = partsOf(o.sheets);
  if (parts.length > MAX_CHUNKS) throw new TtAiError('long');
  if (o.wish.trim()) parts.unshift(undefined);
  if (!parts.length) throw new TtAiError('empty');
  const got: IAiGot[] = [];
  const failed: string[] = [];
  let last: TtAiError | undefined;
  let done = 0;
  const label = (p: IPart): string => `${sheetName(o.sheets[p.sheet])} ${p.rows[0].n}~${p.rows[p.rows.length - 1].n}번째 줄`;
  const one = async (p: IPart | undefined, depth: number): Promise<void> => {
    if (o.stopped && o.stopped()) return;
    let err: TtAiError;
    try {
      const text = p ? rowsPrompt(o.draft, sheetName(o.sheets[p.sheet]), p.head.map(rowText), p.rows.map(rowText)) : wishPrompt(o.draft, o.wish);
      const answer = await o.ask(text);
      const r = readAnswer(answer);
      if (r.end || (!p && r.lines.length)) {
        got.push({ sheet: p ? p.sheet : -1, lines: r.lines });
        return;
      }
      if (!r.lines.length && /licen[sc]e|라이선스|라이센스/i.test(answer)) throw new TtAiError('license', answer);
      // 답이 중간에 끊겼거나 모양이 다르다
      err = new TtAiError('unread', answer);
    } catch (e) {
      err = ttAiError(e);
      if (err.kind === 'denied' && o.licensed && (await o.licensed().catch(() => undefined)) === false) err = new TtAiError('license', err.raw);
      if (FATAL.indexOf(err.kind) >= 0) throw err;
    }
    last = err;
    if (err.kind !== 'busy' && depth < 2) {
      if (p && p.rows.length > 1) {
        const half = Math.ceil(p.rows.length / 2);
        // 한 선생님이 갈리지 않게 이름이 적힌 줄에서 나눈다
        const near = p.rows.findIndex((r, i) => i >= half && r.cells[0].c <= firstCol(p.rows));
        const mid = near > 0 ? near : half;
        const top = p.head.length ? p.head : p.rows.slice(0, Math.min(4, mid));
        const head = headFor(p.rows, p.rows[mid], top);
        await one({ ...p, rows: p.rows.slice(0, mid) }, depth + 1);
        await one({ sheet: p.sheet, head, rows: p.rows.slice(mid) }, depth + 1);
        return;
      }
      if (err.kind === 'unread') return one(p, depth + 1);
    }
    failed.push(p ? label(p) : '적은 내용');
  };
  const step = async (p: IPart | undefined): Promise<void> => {
    await one(p, 0);
    done++;
    if (o.on) o.on(done, parts.length);
  };
  if (o.on) o.on(0, parts.length);
  // 첫 물음 하나로 권한·라이선스를 먼저 확인하고(창이 여러 번 뜨지 않게) 나머지는 둘씩
  await step(parts[0]);
  const rest = parts.slice(1);
  const lane = async (): Promise<void> => {
    while (rest.length && !(o.stopped && o.stopped())) await step(rest.shift());
  };
  await Promise.all([lane(), lane()]);
  if (!got.length && last) throw last;
  return { got, failed };
}

// ---------------------------------------------------------------- 답 → 채울 것

/** 자료에서 읽은 한 선생님 */
export interface IAiTeacher {
  id: string;
  t: string;
  /** 채우면 이 선생님의 수업이 이렇게 된다 */
  jobs: ITtJob[];
  state: 'new' | 'changed' | 'same';
  /** 바뀐 점 */
  tags: string[];
  /** 확인이 필요한 까닭(있으면 체크를 끈 채로 보여 준다) */
  doubts: string[];
  src: string;
}
/** 적은 말이나 자료에서 찾은 조건 하나 */
export interface IAiCond {
  id: string;
  label: string;
  text: string;
  /** 근거(적은 말이나 줄) */
  src: string;
  doubt?: string;
  apply: (d: ITtDraft) => ITtDraft;
}
export interface IAiAsk {
  id: string;
  text: string;
  options: string[];
  /** 고른 답을 적은 말에 붙여 다시 물어야 하는 것(코파일럿이 물은 것) */
  again?: boolean;
}
export interface IAiResult {
  teachers: IAiTeacher[];
  conds: IAiCond[];
  asks: IAiAsk[];
  /** 조건으로 바꾸지 못한 말 */
  cant: { text: string; why: string }[];
  notes: string[];
}
/** 물음 → 고른 답 번호 */
export type AiAnswers = { [id: string]: number };

interface IHour {
  t: string;
  g: number;
  sub: string;
  cls: number[];
  blk: string[];
  h: number;
  pair?: number;
  join?: boolean;
  sheet: number;
  n: number;
}
const unitKeys = (x: { g: number; sub: string; cls: number[]; blk: string[] }): string[] => (x.blk.length ? x.blk : x.cls.map(String)).map((u) => `${x.g}|${x.sub}|${u}`);
const jobSig = (j: ITtJob): string => unitKeys(j).map((k) => `${k}|${j.h}|${pairsOf(j)}|${isJoin(j) ? j.cls.join('.') : ''}`).sort().join(' ');
const sigOf = (l: ITtJob[]): string => l.map(jobSig).join(' ').split(' ').sort().join(' ');
const who = (j: ITtJob): string => (isBlk(j) ? `${j.blk.join(', ')} 묶음` : `${rangeText(j.cls)}반`);
export const jobName = (j: ITtJob): string => `${j.g}학년 ${j.sub} ${who(j)}${isJoin(j) ? ' 합반' : ''} ${j.h}시간${isJoin(j) || (j.cls.length + j.blk.length < 2) ? '' : '씩'}`;
const union = (a: string[], b: string[]): string[] => a.concat(b.filter((x) => a.indexOf(x) < 0));

/** 수업에서 반(묶음) 일부를 떼어 낸다 */
function cut(jobs: ITtJob[], hit: (j: ITtJob) => boolean, units?: { cls: number[]; blk: string[] }): ITtJob[] {
  const out: ITtJob[] = [];
  jobs.forEach((j) => {
    if (!hit(j)) {
      out.push(j);
      return;
    }
    if (!units || (!units.cls.length && !units.blk.length)) return;
    const cls = j.cls.filter((c) => units.cls.indexOf(c) < 0);
    const blk = j.blk.filter((b) => units.blk.indexOf(b) < 0);
    if (cls.length === j.cls.length && blk.length === j.blk.length) out.push(j);
    else if (cls.length || blk.length) out.push({ ...j, cls, blk, ...(cls.length < 2 ? { join: undefined } : {}) });
  });
  return out;
}

/** 모은 답을 화면에 보일 것으로. answers가 바뀔 때마다 다시 부른다(코파일럿을 다시 부르지 않음) */
export function buildAi(d: ITtDraft, raw: IAiRaw, sheets: ITtSheet[], answers: AiAnswers = {}): IAiResult {
  const asks: IAiAsk[] = [];
  const cant: IAiResult['cant'] = [];
  const notes: string[] = [];
  const conds: IAiCond[] = [];
  const have = teachersOf(d);
  const addAsk = (a: IAiAsk): void => {
    if (!asks.some((x) => x.id === a.id)) asks.push(a);
  };
  /** 이름 → 시수에 있는 이름. 같은 이름이 둘이면 과목으로 가리고, 안 되면 묻는다 */
  const known = (list: string[], name: string, sub?: string, g?: number): { t?: string; wait?: boolean } => {
    const n = nameOf(name);
    if (list.indexOf(n) >= 0) return { t: n };
    const same = list.filter((x) => base(x) === base(n));
    if (same.length === 1 && (base(n) === n || same[0] === base(n))) return { t: same[0] };
    if (same.length > 1 && base(n) === n) {
      const by = sub ? same.filter((x) => d.jobs.some((j) => j.t === x && j.sub === sub && (!g || j.g === g))) : [];
      if (by.length === 1) return { t: by[0] };
      const id = `name|${n}`;
      addAsk({ id, text: `‘${n}’ 선생님이 ${same.length === 2 ? '두' : same.length} 분입니다. 어느 분인가요?`, options: same });
      return answers[id] === undefined ? { wait: true } : { t: same[answers[id]] };
    }
    return {};
  };
  const lineAt = (sheet: number, n: number): ITtRow | undefined => (sheets[sheet] ? sheets[sheet].rows.find((r) => r.n === n) : undefined);
  const lineNo = (s: string | undefined): number => Number((/\d+/.exec(String(s || '')) || [])[0]) || 0;
  const srcOf = (sheet: number, s: string | undefined): string => (sheet < 0 ? (none(s) ? '적은 내용' : `“${String(s).replace(/^["“'‘]|["”'’]$/g, '')}”`) : `${sheetName(sheets[sheet])}${lineNo(s) ? ` ${lineNo(s)}번째 줄` : ''}`);

  // ---- 1. 자료에서 읽은 시수
  const hours: IHour[] = [];
  const sums: { [t: string]: number } = {};
  const cited: { [k: string]: boolean } = {};
  let broken = 0;
  raw.got.forEach(({ sheet, lines }) => {
    if (sheet < 0) return;
    lines.forEach(({ kind, f }) => {
      if (lineNo(f[f.length - 1])) cited[`${sheet}|${lineNo(f[f.length - 1])}`] = true;
      if (kind === '합계') {
        const h = numOf(f[1]);
        const t = known(have, f[0]).t || nameOf(f[0]);
        if (h) sums[t] = Math.max(sums[t] || 0, h);
        return;
      }
      if (kind !== '시수') return;
      const g = gradeOf(f[1]);
      const sub = subOf(f[2]);
      const u = unitsIn(g, f[3]);
      const h = numOf(f[4]);
      if (none(f[0]) || !g || !sub || !h || h > 15 || (!u.cls.length && !u.blk.length)) {
        broken++;
        return;
      }
      const w = known(have, f[0], sub, g);
      if (w.wait) return;
      const pair = numOf(f[5]);
      const join = /^([oO○ㅇ]|예|합반)$/.test(String(f[6] || '').trim()) && u.cls.length > 1;
      hours.push({ t: w.t || nameOf(f[0]), g, sub, ...u, h, ...(pair ? { pair: Math.min(pair, Math.floor(h / 2), 5) } : {}), ...(join ? { join } : {}), sheet, n: lineNo(f[7]) });
    });
  });
  if (broken) notes.push(`학년이나 반, 시간을 알아보지 못한 줄이 ${broken}개 있어 뺐습니다.`);

  const teachers: IAiTeacher[] = [];
  const names = hours.map((x) => x.t).filter((t, i, l) => l.indexOf(t) === i);
  const grades = hours.map((x) => x.g).filter((g, i, l) => l.indexOf(g) === i);
  const squash = (s: string): string => s.replace(/\s/g, '');
  const textOf = sheets.map((s) => squash(s.rows.map((r) => r.cells.map((c) => c.text).join(' ')).join(' ')));
  names.forEach((t) => {
    const mine = hours.filter((x) => x.t === t);
    const doubts: string[] = [];
    const doubt = (s: string): void => {
      if (doubts.indexOf(s) < 0) doubts.push(s);
    };
    if (mine.some((x) => textOf[x.sheet].indexOf(base(t)) < 0)) doubt('자료에서 이 이름을 찾지 못함');
    if (mine.some((x) => sheets[x.sheet].ocr)) doubt('사진에서 읽은 글자');
    // 같은 반의 같은 과목이 두 번: 자료마다 시간이 다르면 묻고, 같으면 하나만
    const seen: { [k: string]: IHour } = {};
    const jobs: ITtJob[] = [];
    const add = (x: IHour): void => {
      const like = !x.join && jobs.find((j) => j.g === x.g && j.sub === x.sub && j.h === x.h && !j.join && isBlk(j) === !!x.blk.length && (j.pair || 0) === (x.pair || 0));
      if (like) {
        like.cls = like.cls.concat(x.cls).sort((a, b) => a - b);
        like.blk = like.blk.concat(x.blk).sort();
      } else jobs.push({ id: newJobId(), t, sub: x.sub, g: x.g, cls: x.cls.slice(), blk: x.blk.slice(), h: x.h, ...(x.pair ? { pair: x.pair } : {}), ...(x.join ? { join: true } : {}) });
    };
    const clash: { [k: string]: { x: IHour; y: IHour } } = {};
    mine.forEach((x) => unitKeys(x).forEach((k) => {
      if (!seen[k]) seen[k] = x;
      else if (seen[k].h !== x.h && !clash[`${x.g}|${x.sub}`]) clash[`${x.g}|${x.sub}`] = { x: seen[k], y: x };
    }));
    Object.keys(clash).forEach((k) => {
      const { x, y } = clash[k];
      if (x.sheet === y.sheet) {
        doubt(`${x.g}학년 ${x.sub}이 같은 반에 두 번 적혀 있음`);
        return;
      }
      const id = `h|${t}|${k}`;
      addAsk({ id, text: `${t} 선생님 ${x.g}학년 ${x.sub} 시간이 자료마다 다릅니다.`, options: [`${x.h}시간 (${shortFile(sheets[x.sheet].file)})`, `${y.h}시간 (${shortFile(sheets[y.sheet].file)})`] });
      if (answers[id] === undefined) doubt('시간이 자료마다 다름');
    });
    const used: { [k: string]: boolean } = {};
    mine.forEach((x) => {
      const c = clash[`${x.g}|${x.sub}`];
      const pick = c && c.x.sheet !== c.y.sheet ? answers[`h|${t}|${x.g}|${x.sub}`] : undefined;
      if (c && pick !== undefined && x.sheet !== (pick ? c.y : c.x).sheet) return;
      const left = (x.blk.length ? x.blk : x.cls.map(String)).filter((u) => !used[`${x.g}|${x.sub}|${u}`]);
      left.forEach((u) => (used[`${x.g}|${x.sub}|${u}`] = true));
      if (!left.length) return;
      add({ ...x, cls: x.cls.filter((u) => left.indexOf(String(u)) >= 0), blk: x.blk.filter((u) => left.indexOf(u) >= 0) });
      const row = lineAt(x.sheet, x.n);
      if (row && !row.cells.some((q) => new RegExp(`(?<!\\d)${x.h}(?!\\d)`).test(q.text))) doubt(`${x.n}번째 줄에 ${x.h}시간이 안 보임`);
    });
    // 자료에 적히지 않은 것(이어서, 합반, 강의실)은 지금 있는 것을 잇는다
    const old = jobsOf(d, t);
    jobs.forEach((j) => {
      const was = old.find((o) => o.g === j.g && o.sub === j.sub && o.h === j.h && isBlk(o) === isBlk(j) && (isBlk(j) ? j.blk.join() === o.blk.join() : j.cls.join() === o.cls.join()));
      if (!was) {
        const near = old.find((o) => o.g === j.g && o.sub === j.sub && o.h === j.h && pairsOf(o) > 0);
        if (near && !j.pair) j.pair = near.pair;
        if (isBlk(j)) {
          j.rooms = {};
          old.filter((o) => o.g === j.g && o.sub === j.sub && o.rooms).forEach((o) => j.blk.forEach((b) => o.rooms![b] && (j.rooms![b] = o.rooms![b])));
        }
        return;
      }
      j.id = was.id;
      if (!j.pair && was.pair) j.pair = was.pair;
      if (!j.join && was.join) j.join = true;
      if (was.rooms) j.rooms = was.rooms;
      if (was.parts) j.parts = was.parts;
    });
    // 합계를 견주는 것은 자료에서 읽은 수업끼리
    const read = jobs.reduce((a, j) => a + hoursOfJob(j), 0);
    if (sums[t] && sums[t] !== read) doubt(`자료의 합계는 ${sums[t]}시간인데 읽은 것은 ${read}시간`);
    if (sums[t] && sums[t] === read) for (let i = doubts.length - 1; i >= 0; i--) if (/안 보임$/.test(doubts[i])) doubts.splice(i, 1);
    // 자료가 다루지 않은 학년의 수업은 그대로 둔다(1학년 시수표만 올렸을 때 2학년 수업이 사라지지 않게)
    const next = jobs.concat(old.filter((o) => grades.indexOf(o.g) < 0));
    const tags: string[] = [];
    jobs.forEach((j) => {
      const was = old.filter((o) => o.g === j.g && o.sub === j.sub);
      if (!was.length) tags.push(old.length ? `${j.g}학년 ${j.sub} 새로 들어감` : '');
      else if (was[0].h !== j.h) tags.push(`${j.sub} ${was[0].h}시간에서 바뀜`);
      else if (sigOf(was) !== sigOf(jobs.filter((x) => x.g === j.g && x.sub === j.sub))) tags.push(`${j.g}학년 ${j.sub} 바뀜`);
    });
    old.filter((o) => grades.indexOf(o.g) >= 0 && !jobs.some((j) => j.g === o.g && j.sub === o.sub)).forEach((o) => tags.push(`${o.g}학년 ${o.sub} 빠짐`));
    const src = mine.map((x) => srcOf(x.sheet, String(x.n || ''))).filter((x, i, l) => l.indexOf(x) === i);
    teachers.push({
      id: `t|${t}`,
      t,
      jobs: next,
      state: !old.length ? 'new' : sigOf(old) === sigOf(next) ? 'same' : 'changed',
      tags: tags.filter((x, i, l) => !!x && l.indexOf(x) === i),
      doubts,
      src: `${src[0]}${src.length > 1 ? ` 외 ${src.length - 1}곳` : ''}`
    });
  });
  const miss = have.filter((t) => names.indexOf(t) < 0);
  if (names.length && miss.length) notes.push(`자료에 없는 선생님 ${miss.length}명은 지금 시수 그대로 둡니다: ${miss.slice(0, 6).join(', ')}${miss.length > 6 ? ` 외 ${miss.length - 6}명` : ''}`);
  // 숫자가 있는데 쓰지 않은 줄(코파일럿이 빠뜨린 선생님이 있는지)
  sheets.forEach((s, i) => {
    const nums = Object.keys(cited).filter((k) => Number(k.split('|')[0]) === i).map((k) => Number(k.split('|')[1]));
    if (!nums.length || !hours.some((x) => x.sheet === i)) return;
    const from = Math.min(...nums);
    const lost = s.rows.filter((r) => r.n > from && !cited[`${i}|${r.n}`] && r.cells.some((c) => /^\d{1,2}(시간)?$/.test(c.text)) && !r.cells.some((c) => /계$|합계|총/.test(c.text)));
    if (lost.length) notes.push(`${sheetName(s)}에서 쓰지 않은 줄이 있습니다. 빠진 선생님이 없는지 봐 주세요: ${lost.slice(0, 8).map((r) => r.n).join(', ')}${lost.length > 8 ? ` 외 ${lost.length - 8}줄` : '번째 줄'}`);
  });

  // ---- 2. 조건과 적은 말. 자료의 시수를 다 채운 모습에서 이름과 과목을 찾는다
  const full = putTeachers(d, teachers);
  const all = teachersOf(full);
  const subs = full.jobs.map((j) => j.sub).filter((x, i, l) => l.indexOf(x) === i);
  const subLike = (s: string): string[] => (subs.indexOf(s) >= 0 ? [s] : subs.filter((x) => x.indexOf(s) === 0 || (s.length > 1 && s.indexOf(x) === 0 && x.length > 1)));
  const cond = (c: Omit<IAiCond, 'id'>): void => {
    // 번호가 아니라 글로 가려야 물음에 답해 목록이 달라져도 체크가 그대로 남는다
    const id = `c|${c.label}|${c.text}`;
    if (!conds.some((x) => x.id === id)) conds.push({ ...c, id });
  };
  const setNo = (t: string, slots: string[]) => (x: ITtDraft): ITtDraft => ({ ...x, no: { ...x.no, [t]: union(x.no[t] || [], slots) } });
  raw.got.forEach(({ sheet, lines }) =>
    lines.forEach(({ kind, f }) => {
      if (sheet >= 0 && (kind === '시수' || kind === '합계' || kind === '빼기')) return;
      const src = srcOf(sheet, f[f.length - 1]);
      const fail = (why: string): void => {
        const text = sheet < 0 && !none(f[f.length - 1]) ? String(f[f.length - 1]) : f.filter((x) => !none(x)).join(' ');
        if (!cant.some((x) => x.text === text && x.why === why)) cant.push({ text, why });
      };
      /** 선생님 칸. 못 찾으면 까닭을 적고 undefined */
      const teacher = (s: string, sub?: string, g?: number): string | undefined => {
        const w = known(all, s, sub, g);
        if (!w.t && !w.wait) fail(`시수에 ‘${nameOf(s)}’ 선생님이 없습니다.`);
        return w.t;
      };
      const g = (s: string | undefined): string => (gradeOf(s) ? `${gradeOf(s)}학년 ` : '');
      switch (kind) {
        case '못함':
        case '나옴': {
          const t = teacher(f[0]);
          if (!t) return;
          const at = readWhen(full, f[1]);
          if (!at) return fail(`‘${f[1] || ''}’가 언제인지 알아보지 못했습니다.`);
          const slots = kind === '못함' ? at : allSlots(full).filter((s) => at.indexOf(s) < 0);
          const more = slots.filter((s) => (full.no[t] || []).indexOf(s) < 0);
          if (!more.length) {
            notes.push(`${t} 선생님 ${slotsText(full, slots)}는 이미 못 하는 시간입니다.`);
            return;
          }
          cond({ label: '못 하는 시간', text: `${t} 선생님, ${slotsText(full, slots)}`, src, apply: setNo(t, slots) });
          return;
        }
        case '피하기': {
          const at = readWhen(full, f[2]);
          if (!at) return fail(`‘${f[2] || ''}’가 언제인지 알아보지 못했습니다.`);
          const ss = subLike(subOf(f[1]));
          const js = full.jobs.filter((j) => ss.indexOf(j.sub) >= 0 && (!gradeOf(f[0]) || j.g === gradeOf(f[0])));
          if (!js.length) return fail(`시수에 ${g(f[0])}${f[1]} 수업이 없습니다.`);
          // 반 수업은 그 과목만 피하게 한다
          js.filter((j) => !isBlk(j)).map((j) => `${j.g}|${j.sub}`).filter((x, i, l) => l.indexOf(x) === i).forEach((x) => {
            const gg = Number(x.charAt(0));
            const sub = x.slice(2);
            cond({
              label: '과목이 피할 시간',
              text: `${gg}학년 ${sub}, ${slotsText(full, at)}`,
              src,
              apply: (y) => {
                const same = (a: { g: number; sub: string }): boolean => a.g === gg && a.sub === sub;
                const was = (y.avoid || []).find(same);
                return { ...y, avoid: (y.avoid || []).filter((a) => !same(a)).concat({ g: gg, sub, slots: union(was ? was.slots : [], at) }) };
              }
            });
          });
          // 선택과목은 묶음이 통째로 움직이므로 맡은 선생님의 못 하는 시간으로 넣는다
          js.filter(isBlk).map((j) => j.t).filter((t, i, l) => l.indexOf(t) === i).forEach((t) => {
            const other = jobsOf(full, t).filter((j) => js.indexOf(j) < 0).map((j) => `${j.g}학년 ${j.sub}`).filter((x, i, l) => l.indexOf(x) === i);
            cond({ label: '못 하는 시간', text: `${t} 선생님, ${slotsText(full, at)}`, src, ...(other.length ? { doubt: `${other.join(', ')} 수업도 그 시간에 못 들어갑니다` } : {}), apply: setNo(t, at) });
          });
          return;
        }
        case '이어서': {
          const ss = subLike(subOf(f[1]));
          const t = none(f[2]) ? undefined : teacher(f[2], subOf(f[1]), gradeOf(f[0]));
          if (!none(f[2]) && !t) return;
          const hit = (j: ITtJob): boolean => ss.indexOf(j.sub) >= 0 && (!gradeOf(f[0]) || j.g === gradeOf(f[0])) && (!t || j.t === t);
          const js = full.jobs.filter(hit);
          if (!js.length) return fail(`시수에 ${g(f[0])}${f[1]} 수업이 없습니다.`);
          const n = numOf(f[3]);
          if (n !== 0 && js.every((j) => j.h < 2)) return fail(`${f[1]}은 한 주 1시간이라 이어서 할 수 없습니다.`);
          const pair = (j: ITtJob): number => (n === undefined ? Math.floor(j.h / 2) : Math.min(n, Math.floor(j.h / 2), 5));
          const k = js.map(pair).filter((x, i, l) => l.indexOf(x) === i);
          cond({
            label: '이어서',
            text: `${g(f[0])}${ss.join('·')}${t ? `(${t})` : ''}, ${n === 0 ? '이어서 하지 않음' : `일주일에 ${k.length > 1 ? `${Math.min(...k)}~${Math.max(...k)}` : k[0]}번 두 시간 이어서`}`,
            src,
            apply: (x) => ({ ...x, jobs: x.jobs.map((j) => (hit(j) && (n === 0 || j.h > 1) ? { ...j, pair: pair(j) || undefined } : j)) })
          });
          return;
        }
        case '합반': {
          const gg = gradeOf(f[0]);
          const ss = subLike(subOf(f[1]));
          const t0 = none(f[2]) ? undefined : teacher(f[2], subOf(f[1]), gg);
          if (!none(f[2]) && !t0) return;
          const cls = unitsIn(gg, f[3]).cls;
          const js = full.jobs.filter((j) => !isBlk(j) && ss.indexOf(j.sub) >= 0 && (!gg || j.g === gg) && (!t0 || j.t === t0) && (!cls.length || cls.some((c) => j.cls.indexOf(c) >= 0)));
          if (!js.length) return fail(`시수에 ${g(f[0])}${f[1]} 수업이 없습니다.`);
          const j0 = js[0];
          if (js.length > 1 && js.some((j) => j.t !== j0.t || j.g !== j0.g || j.sub !== j0.sub || j.h !== j0.h)) return fail('그 반들을 맡은 선생님이나 시간이 달라 하나로 묶지 못했습니다. 선생님 이름을 함께 적어 주세요.');
          const want = cls.length ? cls : js.reduce((a: number[], j) => a.concat(j.cls), []).sort((a, b) => a - b);
          if (want.length < 2) return fail('합반은 두 반부터 됩니다.');
          if (want.some((c) => !js.some((j) => j.cls.indexOf(c) >= 0))) return fail(`${j0.t} 선생님이 맡지 않은 반이 있습니다.`);
          cond({
            label: '합반',
            text: `${j0.g}학년 ${j0.sub} ${rangeText(want)}반을 한꺼번에(${j0.t})`,
            src,
            apply: (x) => {
              const same = (j: ITtJob): boolean => j.t === j0.t && j.g === j0.g && j.sub === j0.sub && !isBlk(j);
              const from = x.jobs.find((j) => same(j) && want.some((c) => j.cls.indexOf(c) >= 0));
              if (!from) return x;
              return { ...x, jobs: cut(x.jobs, same, { cls: want, blk: [] }).concat({ ...from, id: newJobId(), cls: want, join: true }) };
            }
          });
          return;
        }
        case '함께': {
          const max = numOf(f[2]);
          const list = String(f[1] || '').split(/[,·/;]/).map((x) => subOf(x)).filter((x) => !!x);
          const ss = list.reduce((a: string[], x) => union(a, subLike(x)), []);
          if (!max || none(f[0])) return fail('같은 시간에 몇 개 반까지인지 알아보지 못했습니다.');
          if (!ss.length) return fail(`시수에 ${f[1] || f[0]} 수업이 없습니다.`);
          const name = f[0].slice(0, 10);
          cond({
            label: '함께 쓰는 곳',
            text: `${name}(${ss.join(', ')}), 같은 시간에 ${max}개 반까지`,
            src,
            apply: (x) => {
              const i = x.rooms.findIndex((r) => r.name === name || r.subs.some((s) => ss.indexOf(s) >= 0));
              if (i < 0) return { ...x, rooms: x.rooms.concat({ name, subs: ss, max }) };
              return { ...x, rooms: x.rooms.map((r, k) => (k === i ? { ...r, max, subs: union(r.subs, ss) } : r)) };
            }
          });
          return;
        }
        case '정해진': {
          const at = readWhen(full, f[1]);
          const gs = none(f[2]) || /모든|전체|전/.test(f[2]) ? gradesOf(full) : (f[2].match(/[1-3]/g) || []).map(Number).filter((x, i, l) => l.indexOf(x) === i);
          if (none(f[0]) || !at || !gs.length) return fail('언제 하는 수업인지 알아보지 못했습니다.');
          if (at.length > 4) return fail('시간이 정해진 수업은 요일과 교시를 함께 적어 주세요.');
          const name = f[0].replace(/\s/g, '').slice(0, 10);
          cond({
            label: '정해진 수업',
            text: `${name}, ${slotsText(full, at)}(${gs.length === gradesOf(full).length ? '모든 반' : `${rangeText(gs)}학년`})`,
            src,
            apply: (x) => ({ ...x, fixed: x.fixed.filter((q) => !(q.name === name && q.grades.some((k) => gs.indexOf(k) >= 0))).concat(at.map((s) => ({ name, day: slotOf(s).d, period: slotOf(s).p, grades: gs }))) })
          });
          return;
        }
        case '규칙': {
          const w = String(f[0]).replace(/\s/g, '');
          const n = numOf(f[1]);
          if (w === '하루최대' || w === '연속최대') {
            if (!n || n > 7) return fail('몇 시간인지 알아보지 못했습니다.');
            const day = w === '하루최대';
            cond({ label: '지킬 것', text: `모든 선생님, ${day ? '하루에' : '쉬지 않고'} 많아도 ${n}시간`, src, apply: (x) => ({ ...x, rules: { ...x.rules, ...(day ? { maxDay: n } : { maxRun: n }) } }) });
          } else if (w === '하루한번') {
            const once = !/끔|아니|해제|off/i.test(f[1] || '');
            cond({ label: '지킬 것', text: once ? '한 반에 같은 과목은 하루 한 번만' : '한 반에 같은 과목을 하루 두 번 해도 됨', src, apply: (x) => ({ ...x, rules: { ...x.rules, once } }) });
          } else fail('정할 수 없는 규칙입니다.');
          return;
        }
        case '교시': {
          const n = numOf(f[1]);
          const qs = none(f[0]) ? [] : daysIn(f[0]);
          if (n === undefined || n > 8 || !qs.length) return fail('무슨 요일이 몇 교시까지인지 알아보지 못했습니다.');
          cond({ label: '교시 수', text: `${qs.length === 5 ? '매일' : `${qs.map((q) => DAYS[q]).join('·')}요일`} ${n}교시까지`, src, apply: (x) => qs.reduce((y, q) => withPeriods(y, q, n), x) });
          return;
        }
        case '시수': {
          const gg = gradeOf(f[1]);
          const sub = subOf(f[2]);
          const h = numOf(f[4]);
          const w = known(all, f[0], sub, gg);
          if (w.wait) return;
          const t = w.t || nameOf(f[0]);
          const u = unitsIn(gg, f[3]);
          const mine = full.jobs.filter((j) => j.t === t && (!gg || j.g === gg) && (!sub || j.sub === sub));
          const real = u.cls.length || u.blk.length ? u : undefined;
          if (none(f[0]) || (!mine.length && (!gg || !sub || !h || !real))) return fail('어느 선생님의 어느 수업인지 알아보지 못했습니다. 선생님, 학년, 과목, 반, 시간을 함께 적어 주세요.');
          const j0 = mine[0];
          if (!real && !h) return fail('몇 시간인지 알아보지 못했습니다.');
          if (!real && mine.some((j) => j.g !== j0.g || j.sub !== j0.sub)) return fail('어느 수업인지 하나로 정하지 못했습니다. 학년과 과목을 함께 적어 주세요.');
          const job: ITtJob = {
            id: newJobId(),
            t,
            g: gg || j0.g,
            sub: sub || j0.sub,
            h: h || j0.h,
            cls: real ? real.cls : [],
            blk: real ? real.blk : []
          };
          const pair = numOf(f[5]);
          if (pair) job.pair = Math.min(pair, Math.floor(job.h / 2), 5);
          if (/^([oO○ㅇ]|예|합반)$/.test(String(f[6] || '').trim()) && job.cls.length > 1) job.join = true;
          if (job.h > 15) return fail('한 주 시간은 15시간까지 넣을 수 있습니다.');
          const same = (j: ITtJob): boolean => j.t === t && j.g === job.g && j.sub === job.sub;
          const text = real ? jobName(job) : `${job.g}학년 ${job.sub} ${j0.h}시간 → ${job.h}시간`;
          cond({
            label: '시수',
            text: `${t} 선생님, ${text}`,
            src,
            ...(all.indexOf(t) < 0 ? { doubt: '시수에 없던 선생님' } : {}),
            apply: (x) => {
              if (!real) return { ...x, jobs: x.jobs.map((j) => (same(j) ? { ...j, h: job.h, parts: undefined, ...(pair ? { pair: job.pair } : {}) } : j)) };
              const was = x.jobs.find(same);
              const classes = { ...x.classes };
              job.cls.forEach((c) => (classes[job.g] = Math.max(classes[job.g] || 0, c)));
              return { ...x, classes, jobs: cut(x.jobs, same, real).concat({ ...job, ...(was && was.pair && !job.pair ? { pair: was.pair } : {}), ...(isBlk(job) ? { rooms: (was && was.rooms) || {} } : {}) }) };
            }
          });
          return;
        }
        case '빼기': {
          const gg = gradeOf(f[1]);
          const sub = subOf(f[2]);
          const t = teacher(f[0], sub, gg);
          if (!t) return;
          const u = unitsIn(gg, f[3]);
          const hit = (j: ITtJob): boolean => j.t === t && (!gg || j.g === gg) && (!sub || j.sub === sub);
          const js = full.jobs.filter((j) => hit(j) && ((!u.cls.length && !u.blk.length) || u.cls.some((c) => j.cls.indexOf(c) >= 0) || u.blk.some((b) => j.blk.indexOf(b) >= 0)));
          if (!js.length) return fail(`${t} 선생님이 맡은 그 수업을 찾지 못했습니다.`);
          const what = u.cls.length ? `${rangeText(u.cls)}반` : u.blk.length ? `${u.blk.join(', ')} 묶음` : '';
          cond({ label: '빼기', text: `${t} 선생님, ${js.map((j) => `${j.g}학년 ${j.sub}`).filter((x, i, l) => l.indexOf(x) === i).join(', ')} ${what || js.map(who).join(', ')} 빼기`, src, apply: (x) => ({ ...x, jobs: cut(x.jobs, hit, what ? u : undefined) }) });
          return;
        }
        case '질문': {
          const text = f[0];
          const options = String(f[1] || '').split(/[;/]/).map((x) => x.trim()).filter((x) => !none(x)).slice(0, 5);
          if (none(text)) return;
          if (options.length > 1) addAsk({ id: `q|${text}`, text, options, again: true });
          else cant.push({ text, why: '적은 내용에 더 자세히 적어 다시 정리해 주세요.' });
          return;
        }
        case '안됨':
          if (!none(f[0]) && !cant.some((x) => x.text === f[0])) cant.push({ text: f[0], why: none(f[1]) ? '이 화면에서는 정할 수 없습니다.' : f[1] });
          return;
        default:
      }
    })
  );
  raw.failed.forEach((x) => notes.push(`${x}은 읽지 못했습니다. 그 부분만 다시 올리거나 직접 넣어 주세요.`));
  return { teachers, conds, asks, cant, notes };
}

/** 자료의 시수를 넣은 초안(그 선생님들의 수업을 바꿔 끼움) */
function putTeachers(d: ITtDraft, l: IAiTeacher[]): ITtDraft {
  if (!l.length) return d;
  const classes = { ...d.classes };
  l.forEach((x) => x.jobs.forEach((j) => j.cls.forEach((c) => (classes[j.g] = Math.max(classes[j.g] || 0, c)))));
  const jobs = d.jobs.filter((j) => !l.some((x) => x.t === j.t)).concat(l.reduce((a: ITtJob[], x) => a.concat(x.jobs), []));
  return { ...d, classes, jobs };
}

/** 처음부터 체크해 둘 것: 확인이 필요한 것과 이미 같은 것은 뺀다 */
export function aiDefaults(r: IAiResult): { [id: string]: boolean } {
  const on: { [id: string]: boolean } = {};
  r.teachers.forEach((x) => (on[x.id] = x.state !== 'same' && !x.doubts.length));
  r.conds.forEach((x) => (on[x.id] = !x.doubt));
  return on;
}

/** 체크한 것만 넣은 초안. 조건만 바뀌면 짠 시간표는 남겨 둔다(다시 짜면 들어감) */
export function applyAi(d: ITtDraft, r: IAiResult, on: { [id: string]: boolean }): ITtDraft {
  const ts = r.teachers.filter((x) => on[x.id] && x.state !== 'same');
  let next = putTeachers(d, ts);
  r.conds.filter((x) => on[x.id]).forEach((x) => (next = x.apply(next)));
  next = { ...next, jobs: next.jobs.slice(), ...(ts.length ? { plan: undefined } : {}) };
  sortJobs(next);
  return next;
}
