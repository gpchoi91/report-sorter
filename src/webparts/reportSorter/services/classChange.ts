import { HOMONYM_SENT_BOTH, homonymSentNote, nameBase, nameKey, nameParen } from './names';
import { DAYS, IScheduleGrid } from './schedule';
import { holidayTableCovers, offDayOf } from './holidays';

/**
 * 수업 변경 안내: 김나상 선생님이 보내는 두 가지 엑셀을 읽어 '누가 언제 무엇이 바뀌는지'로 바꾼다.
 *  ① 보강수업 현황: 'OOOT 보강수업 현황' / 날짜(11.16) · 교시 · 학반(102) · 보강수업선생님
 *  ② 수업변경: '교사시간표' 시트에 바뀐 선생님의 그 주 시간표(이름 | 월(30) 화(1) …, 칸 '105\n국어')
 *     → 학기 시간표와 비교해 달라진 칸만 뽑는다
 */

type Cell = string | number | undefined | null;

export type ChangeKind = 'cover' | 'out' | 'in' | 'swap';

export interface IChange {
  /** YYYY-MM-DD */
  date: string;
  period: number;
  kind: ChangeKind;
  /** 시간표가 바뀌는 선생님 */
  teacher: string;
  /** 보강: cover면 결강 선생님, out이면 보강 선생님 */
  other?: string;
  /** 반 수업이면 학년·반 */
  grade?: number;
  cls?: number;
  /** 수업변경: 원래 칸 / 바뀐 칸 ('105 국어') */
  before?: string;
  after?: string;
}

export interface IChangeSet {
  format: 'cover' | 'diff';
  /** 보강 형식이면 결강 선생님 */
  absent?: string;
  changes: IChange[];
  warnings: string[];
  /**
   * 수업변경 시간표(주간)에서 학기 시간표와 견준 선생님 블록과 그 주 날짜(월~금). 블록은 그 선생님의 그 주 전체라, 그 주 어느 날에
   * 바뀐 칸이 없으면 '그날 그 선생님 변경 없음'이다(이 파일이 그날을 다루지 않는 것이 아님). 보강수업 현황에는 없다
   */
  weeks?: IWeekCover[];
}

/** 수업변경 시간표 한 선생님 블록이 다루는 날짜(그 주 월~금) */
export interface IWeekCover {
  teacher: string;
  dates: string[];
}

function str(v: Cell): string {
  return v === undefined || v === null ? '' : String(v).replace(/\s+/g, ' ').trim();
}

const pad = (n: number): string => (n < 10 ? `0${n}` : String(n));
export const dateKey = (d: Date): string => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;

export function parseKey(k: string): Date {
  const [y, m, d] = k.split('-').map(Number);
  return new Date(y, m - 1, d);
}

const dayNum = (k: string): number => Math.round(parseKey(k).getTime() / 86400000);

/** '12월 1일(화)' */
export function dateLabel(k: string): string {
  const d = parseKey(k);
  const w = d.getDay();
  return `${d.getMonth() + 1}월 ${d.getDate()}일(${w >= 1 && w <= 5 ? DAYS[w - 1] : '일월화수목금토'[w]})`;
}

/** 월·일만 있을 때 오늘에서 가장 가까운 해로 */
export function nearestDate(month: number, day: number, today: Date = new Date()): string {
  let best: Date | undefined;
  for (const y of [today.getFullYear() - 1, today.getFullYear(), today.getFullYear() + 1]) {
    const d = new Date(y, month - 1, day);
    if (d.getMonth() !== month - 1) continue;
    if (!best || Math.abs(d.getTime() - today.getTime()) < Math.abs(best.getTime() - today.getTime())) best = d;
  }
  return best ? dateKey(best) : '';
}

/** '102' → 1학년 2반, '110' → 1학년 10반, '1-2'·'1-10'·'1학년 2반'도 읽는다 */
export function parseRoomClass(s: string): { grade: number; cls: number } | undefined {
  const t = s.trim();
  const m = /^([123])(\d{2})$/.exec(t) || /^([123])\s*-\s*(\d{1,2})$/.exec(t) || /^([123])\s*학년\s*(\d{1,2})\s*반$/.exec(t);
  if (!m) return undefined;
  const c = Number(m[2]);
  return c >= 1 ? { grade: Number(m[1]), cls: c } : undefined;
}

/** 시간표 칸 '105 국어' → 반 수업이면 반(선택과목 블록 'A_…'은 반 수업이 아님) */
export function slotClass(text?: string): { grade: number; cls: number } | undefined {
  if (!text) return undefined;
  const m = /^(\S+)\s+(.+)$/.exec(text);
  if (!m || /^[A-H]_/.test(m[2])) return undefined;
  return parseRoomClass(m[1]);
}

function normSlot(v: Cell): string {
  return str(v);
}

// ---------------------------------------------------------------- ① 보강수업 현황

/** 제목에서 결강 선생님 이름으로 보면 안 되는 말 */
const NOT_NAME = /보강|수업|현황|학기|결강|변경|시간|교시|명단/;

/** 제목의 날짜: '12월 24일', '12.24', '2026년 12월 24일'·'2026. 12. 24.' */
const TITLE_DATE = /(?:(\d{4})\s*[년.\-/]\s*)?(\d{1,2})\s*(?:월\s*(\d{1,2})\s*일|[./]\s*(\d{1,2})(?!\d))/;

/** 결강 선생님 이름 자리에 있어도 이름으로 보면 안 되는 말(요일·때·결강 까닭·안내). 낱말 전체가 같을 때만('김연수'는 이름) */
const NOT_ABSENT_CELL =
  /^(?:[월화수목금토일](?:요일)?|오전|오후|종일|하루|금일|당일|익일|출장|연가|병가|조퇴|공가|외출|연수|휴가|합계|소계|비고|순번|번호|예시|없음|추가|긴급|자습|시험|방학|행사|미정|공강|교체|동아리|체험학습|교무부|학년부|대진고|수능|휴업|고사|창체|진로|자율|봉사|신규)$/;
const isExample = (t: string): boolean => /^\(?예\)|^예시/.test(t);

/**
 * 영문 이름으로 볼 수 있는지: 대소문자가 섞인 1~3낱말('John', 'John Smith').
 * 'AI'·'ICT'·'SW'처럼 전부 대문자인 낱말이 있으면 이름이 아니다(2회차 C12)
 */
function englishName(s: string): boolean {
  if (!/[a-z]/.test(s) || !/[A-Z]/.test(s)) return false;
  return s.split(' ').every((w) => !(w.replace(/[^A-Za-z]/g, '').length >= 2 && w === w.toUpperCase()));
}

/**
 * 제목 'OOOT 보강수업 현황'에서 결강 선생님 이름(한글 2~5자 또는 영문 세 낱말까지 'John Smith'). 못 찾으면 ''.
 * teachers(학기 시간표의 선생님 이름)가 있으면 같은 이름 선생님의 괄호('김영수(국어)T')까지 그대로 읽는다
 */
export function absentFromTitle(title: string, teachers?: string[]): string {
  // '고동현T 12월 24일 보강수업 현황'처럼 이름과 '보강' 사이의 날짜는 빼고 본다
  title = title.replace(TITLE_DATE, ' ').replace(/\s+/g, ' ');
  const squashed = title.replace(/\s/g, '');
  const paren = (teachers || []).find((n) => {
    if (!nameParen(n)) return false;
    const i = squashed.indexOf(n.replace(/\s/g, ''));
    return i === 0 || (i > 0 && !/[가-힣A-Za-z]/.test(squashed.charAt(i - 1)));
  });
  if (paren) return paren.trim();
  // 시간표에 없는 괄호('고동현(출장)T', '김영수(국어)T')는 떼고 본다
  title = title.replace(/([가-힣]{2,5})\s*\([^)]*\)\s*(?=T|선생님|교사)/g, '$1');
  const re = /(?:^|[\s(\[])([가-힣]{2,5}?|[A-Za-z][A-Za-z.'-]*(?: [A-Za-z][A-Za-z.'-]+){0,2})\s*(?:T|선생님|교사)?\s*(?:의\s*)?(?:보강|수업)/g;
  for (let m = re.exec(title); m; m = re.exec(title)) {
    const ok = /^[가-힣]/.test(m[1]) ? !NOT_NAME.test(m[1]) && !NOT_ABSENT_CELL.test(m[1]) : englishName(m[1]);
    if (ok) return m[1];
    re.lastIndex = m.index + 1;
  }
  // '고동현 선생님 출장 보강수업 현황'처럼 이름과 '보강' 사이에 다른 말이 끼면 'T'·'선생님'이 붙은 이름
  const named = /(?:^|[\s(\[])([가-힣]{2,5})\s*(?:T|선생님)(?=[\s)\]]|$)/.exec(title);
  return named && !NOT_NAME.test(named[1]) && !NOT_ABSENT_CELL.test(named[1]) ? named[1] : '';
}

/** 교시 칸: '3', '3교시' → [3], '3~4'·'3-4교시' → [3, 4], '3,4' → [3, 4]. 못 읽으면 [] */
export function parsePeriods(v: string): number[] {
  const t = v.replace(/교시/g, '').replace(/\s+/g, '');
  if (/^\d{1,2}$/.test(t)) return Number(t) ? [Number(t)] : [];
  const range = /^(\d{1,2})[~\-](\d{1,2})$/.exec(t);
  if (range) {
    const a = Number(range[1]);
    const b = Number(range[2]);
    if (a < 1 || b < a || b - a > 8) return [];
    const out: number[] = [];
    for (let p = a; p <= b; p++) out.push(p);
    return out;
  }
  if (/^\d{1,2}([,·/]\d{1,2})+$/.test(t)) return t.split(/[,·/]/).map(Number).filter((n) => n >= 1);
  return [];
}

const WEEKEND = ['일', '', '', '', '', '', '토'];

/** 주말·공휴일·학교가 쉬는 날이면 그 까닭(아니면 undefined) */
export function offDayNote(date: string, offDays?: { [date: string]: string }): string | undefined {
  const w = parseKey(date).getDay();
  if (w === 0 || w === 6) return `${WEEKEND[w]}요일`;
  const o = offDayOf(date, offDays);
  return o ? o.note : undefined;
}

/** 날짜마다 주말·공휴일 경고(학교가 쉬는 날의 수업 변경은 날짜를 잘못 읽었을 수 있다. 당일 알림은 흐름이 매일 돌아 이 날에도 간다) */
export function offDayWarnings(dates: string[], offDays?: { [date: string]: string }): string[] {
  const out: string[] = [];
  for (const d of dates) {
    const note = offDayNote(d, offDays);
    if (note) out.push(`${dateLabel(d)}은 ${note}입니다. 날짜가 맞는지 확인해 주세요(이 날에도 당일 알림이 그대로 갑니다).`);
    else if (!holidayTableCovers(d)) out.push(`${dateLabel(d)}: 앱의 공휴일 표에 없는 해라 공휴일인지 확인하지 못했습니다.`);
  }
  return out;
}

const changeKey = (c: IChange): string => [c.date, c.period, c.kind, c.teacher, c.other || '', c.before || '', c.after || '', c.grade || '', c.cls || ''].join('|');

/** 똑같은 변경(엑셀에 같은 줄이 두 번 등)은 하나로 */
export function dedupeChanges(changes: IChange[]): IChange[] {
  const seen: { [k: string]: boolean } = {};
  return changes.filter((c) => {
    const k = changeKey(c);
    if (seen[k]) return false;
    seen[k] = true;
    return true;
  });
}

/** 같은 선생님이 같은 날 같은 교시에 서로 다른 반·수업에 들어가면 경고 */
export function overlapWarnings(changes: IChange[]): string[] {
  const by: { [k: string]: string[] } = {};
  for (const c of changes) {
    if (c.kind === 'out') continue;
    const k = `${c.date}|${c.period}|${c.teacher}`;
    const what = c.grade ? `${c.grade}학년 ${c.cls}반` : c.after || '';
    const l = (by[k] = by[k] || []);
    if (l.indexOf(what) < 0) l.push(what);
  }
  return Object.keys(by)
    .filter((k) => by[k].length > 1)
    .sort()
    .map((k) => {
      const [date, period, teacher] = k.split('|');
      return `${teacher} 선생님이 ${dateLabel(date)} ${period}교시에 두 곳(${by[k].join(', ')})으로 겹칩니다. 확인해 주세요.`;
    });
}

/** 보강 선생님이 학기 시간표로는 그 시간에 자기 수업이 있으면 경고 */
export function coverConflictWarnings(changes: IChange[], base: IScheduleGrid | undefined): string[] {
  if (!base) return [];
  const out: string[] = [];
  for (const c of changes) {
    if (c.kind !== 'cover') continue;
    const w = parseKey(c.date).getDay();
    if (w < 1 || w > 5) continue;
    const row = base.rows.find((r) => r.name === c.teacher);
    const slot = row && row.slots.find((s) => s.day === w - 1 && s.period === c.period && s.text);
    if (!slot) continue;
    const msg = `${c.teacher} 선생님은 ${dateLabel(c.date)} ${c.period}교시에 원래 수업(${slot.text})이 있습니다. 보강이 맞는지 확인해 주세요.`;
    if (out.indexOf(msg) < 0) out.push(msg);
  }
  return out;
}

/** 보강수업 현황 표 하나(한 시트에 결강 선생님마다 표가 위아래·옆으로 여럿 있을 수 있다) */
interface ICoverBlock {
  /** 머리줄 */
  h: number;
  /** 날짜 칸(없으면 -1) · 교시 · 학반 · 보강 선생님 칸 */
  di: number;
  pi: number;
  ci: number;
  si: number;
  /** 이 표가 쓰는 칸 범위, 제목을 찾을 수 있는 칸 범위(옆 표 사이까지) */
  left: number;
  right: number;
  lo: number;
  hi: number;
}

const DATE_LIKE = /^\d{1,4}\s*[-./년월]\s*\d/;
/** 날짜 칸 머리: '날짜'·'날 짜'·'일자'·'일시'·'월/일'·'보강일'·'날짜(요일)'·'Date' */
const DATE_HEAD = /^(?:보강\s*|결강\s*)?(?:날\s*짜|일\s*자|일\s*시|월\s*\/?\s*일|일)(?:\s*\(.*\))?$|^date$/i;

/**
 * 시트에서 '교시 · 학반 · 보강…' 머리줄을 모두 찾는다(위에서 아래, 왼쪽에서 오른쪽).
 * 학반·보강 칸은 교시 칸 오른쪽(없으면 왼쪽)에서 가까운 것, 옆 표의 칸은 넘지 않는다. 날짜 칸은 '날짜'·'일자' 머리가 없으면
 * 표 왼쪽에서 아래 줄에 날짜가 적힌 칸, 그것도 없으면 표 바로 왼쪽 칸(제목이 날짜이고 이 칸에 결강 선생님 이름이 있는 양식).
 * 두 줄짜리 머리(세로 병합으로 같은 글이 두 번)는 한 머리로 본다.
 */
function coverBlocks(rows: Cell[][]): ICoverBlock[] {
  const out: ICoverBlock[] = [];
  for (let r = 0; r < rows.length; r++) {
    const raw = rows[r] || [];
    if (!raw.some((v) => typeof v === 'string' && v.indexOf('교시') >= 0)) continue;
    const t = raw.map(str);
    let prevRight = -1;
    for (let c = 0; c < t.length; c++) {
      if (t[c] !== '교시') continue;
      const rowLo = prevRight + 1;
      const lo = Math.max(0, c - 4, rowLo);
      let hi = t.length - 1;
      for (let k = c + 1; k <= hi; k++) if (t[k] === '교시') hi = k - 1;
      const find = (ok: (x: string) => boolean, taken: number[]): number => {
        for (let k = c + 1; k <= hi; k++) if (taken.indexOf(k) < 0 && ok(t[k])) return k;
        for (let k = c - 1; k >= rowLo; k--) if (taken.indexOf(k) < 0 && ok(t[k])) return k;
        return -1;
      };
      const ci = find((x) => x === '학반' || x === '반', []);
      const si = find((x) => x.indexOf('보강') >= 0, [ci]);
      if (ci < 0 || si < 0) continue;
      const first = Math.min(c, ci, si);
      let di = -1;
      for (let k = first - 1; k >= rowLo && di < 0; k--) if (DATE_HEAD.test(t[k])) di = k;
      if (di < 0) {
        for (let k = first - 1; k >= lo && di < 0; k--) {
          if (t[k] && !/결강|성명|이름/.test(t[k])) continue;
          for (let q = r + 1; q < Math.min(rows.length, r + 40); q++) {
            if (DATE_LIKE.test(str((rows[q] || [])[k]))) {
              di = k;
              break;
            }
          }
        }
      }
      for (let k = first - 1; k >= lo && di < 0; k--) if (!t[k] || /결강|성명|이름/.test(t[k])) di = k;
      const right = Math.max(c, ci, si);
      prevRight = right;
      const prev = out.find((o) => o.h === r - 1 && o.pi === c);
      if (prev) {
        // 두 줄짜리 머리: 아래 줄을 머리로
        prev.h = r;
        continue;
      }
      out.push({ h: r, di, pi: c, ci, si, left: Math.min(first, di >= 0 ? di : first), right, lo: rowLo, hi });
    }
  }
  // 제목 찾는 칸: 옆 표 사이(오른쪽 표의 왼쪽 칸 앞까지)
  for (const b of out) {
    const next = out.filter((o) => o.h === b.h && o.pi > b.pi).sort((x, y) => x.pi - y.pi)[0];
    b.hi = next ? next.left - 1 : Math.max(b.right, b.hi);
  }
  return out;
}

const overlaps = (a: ICoverBlock, b: ICoverBlock): boolean => a.left <= b.right && b.left <= a.right;

/** 칸 from..to 안의 제목 글('홍길동T 보강수업 현황'). 머리줄 글('보강수업선생님')은 제목이 아니다. 없으면 '' */
function titleIn(row: Cell[] | undefined, from: number, to: number): string {
  for (let k = from; k <= to; k++) {
    const t = str((row || [])[k]);
    if (/보강|수업/.test(t) && !/^보강\s*(수업)?\s*(선생님|교사|교원)$/.test(t)) return t;
  }
  return '';
}


/**
 * '(12/24 수업과 맞바꿈)'·'※ 12/24 …'처럼 날짜가 든 메모 줄(제목이 아님, R2C-4). '현황'으로 끝나면 늘 제목.
 * name = 그 글에서 읽은 결강 선생님 이름
 */
function isMemo(t: string, name: string): boolean {
  if (/현황\s*$/.test(t)) return false;
  return /^[※*]|^[(\[].*[)\]]$/.test(t) || (!name && !/보강/.test(t) && !/수업\s*(?:변경|안내|계획|명단)?\s*(?:\(.*\))?$/.test(t));
}

/** 보강수업 현황 제목에서 날짜(YYYY-MM-DD). 'OOOT 보강수업 현황'처럼 날짜가 없으면 '' */
export function dateFromTitle(title: string, today?: Date): string {
  const m = TITLE_DATE.exec(title);
  if (!m) return '';
  const month = Number(m[2]);
  const day = Number(m[3] || m[4]);
  if (month < 1 || month > 12 || day < 1 || day > 31) return '';
  if (m[1]) {
    const d = new Date(Number(m[1]), month - 1, day);
    return d.getMonth() === month - 1 ? dateKey(d) : '';
  }
  return nearestDate(month, day, today);
}


/** 결강 선생님 이름 칸에 있어도 '바로 위 선생님 그대로'로 볼 수 있는 글: '〃'·요일·때·결강 까닭 */
const SAME_ABSENT_CELL =
  /^(?:[〃"″'·\-~]+|상동|위와\s*같음|[월화수목금토일](?:요일)?|오전|오후|종일|하루|금일|당일|익일|출장|연가|병가|조퇴|공가|외출|연수|휴가)$/;
const sameAbsent = (t: string): boolean => SAME_ABSENT_CELL.test(t.replace(/[()[\]]/g, '').trim());

/**
 * 날짜 칸에 적힌 결강 선생님 이름('고동현', '고동현T', '고동현 선생님', '고동현(출장)'). 이름이 아니면 ''.
 * 괄호까지 든 이름('김영수(국어)')이 학기 시간표(teachers)에 그대로 있으면 괄호를 떼지 않는다(같은 이름 선생님 구분)
 */
function absentInCell(cell: string, teachers?: string[]): string {
  const whole = cell.replace(/\s/g, '').replace(/(?:T|선생님|교사)$/, '');
  const paren = (teachers || []).find((n) => !!nameParen(n) && n.replace(/\s/g, '') === whole);
  if (paren) return paren.trim();
  const t = cell.replace(/\s*[(\[][^)\]]*[)\]]\s*$/, '').trim();
  const m =
    /^([가-힣]{2,5}?)\s*(?:T|선생님|교사)?$/.exec(t) || /^([A-Za-z][A-Za-z.'-]*(?: [A-Za-z][A-Za-z.'-]+){0,2}?)\s*(?:T|선생님|교사)?$/.exec(t);
  if (!m) return '';
  if (/^[가-힣]/.test(m[1])) return NOT_NAME.test(m[1]) || NOT_ABSENT_CELL.test(m[1]) ? '' : m[1];
  return englishName(m[1]) ? m[1] : '';
}

/**
 * 보강수업 현황. 표마다 결강 선생님은 제목('홍길동T 보강수업 현황')에서, 날짜는 날짜 칸에서 읽는다.
 * 제목이 '12월 24일 보강수업 현황'처럼 날짜뿐이면 날짜는 제목에서, 결강 선생님은 날짜 칸에 적힌 이름('고동현')에서 읽는다.
 * 한 시트에 표가 여럿(위아래·옆)이면 표마다 따로 읽는다.
 * teachers(학기 시간표의 선생님 이름)가 있으면 날짜 칸의 이름은 그 안에 있을 때만 결강 선생님으로 본다.
 * guessed를 주면 연도 없이 적혀 가까운 해로 읽은 날짜를 담는다(R2C-1).
 */
export function parseCover(rows: Cell[][], today?: Date, teachers?: string[], guessed: string[] = []): IChangeSet | undefined {
  const blocks = coverBlocks(rows);
  if (!blocks.length) return undefined;
  const known = teachers && teachers.length ? teachers.map((n) => n.trim()) : undefined;
  const isTeacher = (n: string): boolean => !known || known.some((k) => k === n || nameBase(k) === n);
  const warnings: string[] = [];
  const changes: IChange[] = [];
  const absents: string[] = [];
  const ambiguous: string[] = [];
  /** 날짜 칸에 있던 날짜가 아닌 글('(목)'·'〃'·순번) — 앞 날짜를 이어 쓰고 경고는 한 줄만 */
  const carried: string[] = [];
  let noAbsent = false;
  let untitled = false;
  let dateTitled = false;
  /** 학기 시간표 없이 표 맨 왼쪽 칸에서 읽은 결강 선생님 / 시간표에 없어 결강 선생님으로 보지 않은 이름 */
  const fromCell: string[] = [];
  const notTeacher: { name: string; row: number }[] = [];
  /** 결강 선생님 칸에 글이 있는데 이름으로 읽지 못한 줄('고동현 국어') */
  const unreadCell: { text: string; row: number }[] = [];

  for (const b of blocks) {
    // 이 표의 줄: 머리줄 다음부터 칸이 겹치는 다음 머리줄 앞까지(그 사이 다음 표의 제목 줄에서 끝)
    let stop = rows.length;
    let top = 0;
    for (const o of blocks) {
      if (o === b || !overlaps(o, b)) continue;
      if (o.h > b.h) stop = Math.min(stop, o.h);
      if (o.h < b.h) top = Math.max(top, o.h + 1);
    }
    // 제목: 머리줄 위로 가며 표 칸 안(없으면 옆 표 사이 칸까지)에서 이름이나 날짜가 든 가장 가까운 것, 없으면 가장 가까운 것
    const findTitle = (from: number, to: number): string => {
      let near = '';
      for (let r = b.h - 1; r >= top; r--) {
        const t = titleIn(rows[r], from, to);
        if (!t) continue;
        const name = absentFromTitle(t, known);
        if ((name || dateFromTitle(t, today)) && !isMemo(t, name)) return t;
        if (!near) near = t;
      }
      return near;
    };
    let title = '';
    let absent = '';
    let weak = false;
    let titleDate = '';
    let curDate = '';
    /** 제목이 날짜('12월 24일 보강수업 현황')이고 결강 선생님이 없을 때 날짜 칸에 적힌 결강 선생님 */
    let rowAbsent = '';
    /** 결강 선생님 칸에 글이 있는데 누구인지 모르는 줄부터: 제목·바로 위 선생님의 수업으로 보지 않는다 */
    let absentLost = false;
    const useTitle = (t: string): void => {
      title = t;
      absent = title ? absentFromTitle(title, known) : '';
      // 제목의 이름이 학기 시간표에 없으면(제목에 낀 다른 말일 수 있음) 표 맨 왼쪽 칸의 이름을 먼저 쓴다
      weak = !!absent && !isTeacher(absent);
      // 제목의 날짜는 제목에 결강 선생님이 없거나 'O월 O일'로 적혔을 때만 쓴다('홍길동T 보강수업 현황 (1/2)'의 쪽 번호는 날짜가 아님)
      titleDate = title && (!absent || weak || /\d\s*월\s*\d{1,2}\s*일/.test(title)) ? dateFromTitle(title, today) : '';
      if (titleDate && !(TITLE_DATE.exec(title) || [])[1]) guessed.push(titleDate);
      curDate = titleDate;
      rowAbsent = '';
      absentLost = false;
    };
    useTitle(findTitle(b.left, b.right) || findTitle(b.lo, b.hi));
    /** 머리줄(교시·학반…) 없이 제목만 다시 적고 이어 쓴 줄이 다음 머리줄 앞에 있는지 */
    const moreRows = (from: number): boolean => rows.slice(from, stop).some((x) => !!str((x || [])[b.si]) && parsePeriods(str((x || [])[b.pi])).length > 0);
    for (let r = b.h + 1; r < stop; r++) {
      const row = rows[r] || [];
      // 아래 표의 제목 줄('김곤선T 보강수업 현황', 병합이면 옆 칸도 같은 글)에서 끝
      const tt = titleIn(row, b.left, b.right);
      if (
        tt &&
        (/현황\s*$/.test(tt) || absentFromTitle(tt, known) || dateFromTitle(tt, today)) &&
        [b.pi, b.ci, b.si].every((k) => !str(row[k]) || str(row[k]) === tt)
      ) {
        if (!moreRows(r + 1)) break;
        // 표 가운데 적은 메모는 건너뛰고 앞 날짜·결강 선생님을 그대로 이어 쓴다
        if (!isMemo(tt, absentFromTitle(tt, known))) useTitle(tt);
        continue;
      }
      // 예시 줄('예시', '(예) …')은 읽지 않는다
      if (isExample(b.di >= 0 ? str(row[b.di]) : '') || isExample(str(row[b.si]))) continue;
      const dv = b.di >= 0 ? row[b.di] : undefined;
      if (dv !== undefined && dv !== null && str(dv)) {
        const t = typeof dv === 'number' ? String(dv) : str(dv);
        const full = /^(\d{4})\s*[-./년]\s*(\d{1,2})\s*[-./월]\s*(\d{1,2})/.exec(t);
        const m = /^(\d{1,2})\s*[./월-]\s*(\d{1,2})/.exec(t);
        const who = !titleDate || (absent && !weak && !known) ? '' : absentInCell(t, known);
        if (full) {
          const d = new Date(Number(full[1]), Number(full[2]) - 1, Number(full[3]));
          curDate = d.getMonth() === Number(full[2]) - 1 ? dateKey(d) : '';
        } else if (m) {
          curDate = nearestDate(Number(m[1]), Number(m[2]), today);
          if (curDate) guessed.push(curDate);
          // 엑셀이 숫자로 저장하면 12.10이 12.1이 된다
          if (/^\d{1,2}\.[1-3]$/.test(t) && curDate && ambiguous.indexOf(t) < 0) {
            ambiguous.push(t);
            warnings.push(`'${t}'은(는) ${dateLabel(curDate)}로 읽었습니다. ${m[1]}월 ${m[2]}0일이면 아래 '날짜 확인'에서 고쳐 주세요.`);
          }
        } else if (DATE_LIKE.test(t)) {
          // 날짜처럼 생겼는데 못 읽은 값(13.40 등)은 앞 날짜를 쓰지 않는다
          curDate = '';
        } else if (who && isTeacher(who) && (who !== absent || weak)) {
          rowAbsent = who;
          absentLost = false;
          if (!known && fromCell.indexOf(who) < 0) fromCell.push(who);
        } else if (who && who !== absent && (!absent || weak || rowAbsent || absentLost)) {
          // 시간표에 없는 이름(새로 오신 분·오타): 바로 위 결강 선생님의 수업으로 읽지 않는다
          rowAbsent = '';
          absentLost = true;
          if (!notTeacher.some((x) => x.name === who)) notTeacher.push({ name: who, row: r + 1 });
        } else if (absent && (who === absent || t === absent || t.replace(/\s*(T|선생님)$/, '') === absent)) {
          // 결강 선생님 이름을 날짜 칸에도 적은 것
          rowAbsent = '';
          absentLost = false;
        } else if ((rowAbsent || absentLost) && !sameAbsent(t)) {
          // '고동현 국어'처럼 이름으로 읽지 못한 글: 누구의 수업인지 몰라 바로 위 선생님 것으로 보지 않는다
          rowAbsent = '';
          absentLost = true;
          if (!unreadCell.some((x) => x.text === t)) unreadCell.push({ text: t, row: r + 1 });
        } else if (curDate && carried.indexOf(t) < 0) carried.push(t);
      }
      const pv = str(row[b.pi]);
      const sub = str(row[b.si]).replace(/\s*(선생님|T)$/, '');
      const room = str(row[b.ci]);
      if (!sub) {
        if (room && parsePeriods(pv).length) warnings.push(`${r + 1}번째 줄: 보강수업선생님 칸이 비어 있어 건너뜁니다.`);
        continue;
      }
      const periods = parsePeriods(pv);
      if (!periods.length) {
        if (pv || room) warnings.push(`${r + 1}번째 줄(${sub} 선생님): 교시 '${pv}'를 읽지 못해 건너뜁니다.`);
        continue;
      }
      if (periods.length > 1) warnings.push(`${r + 1}번째 줄: '${pv}'를 ${periods.map((p) => `${p}교시`).join('·')}로 나눠 읽었습니다.`);
      if (!curDate) {
        warnings.push(`${r + 1}번째 줄: 날짜를 알 수 없어 건너뜁니다.`);
        continue;
      }
      const gc = parseRoomClass(room);
      if (!gc && room) warnings.push(`${r + 1}번째 줄: 반 '${room}'을(를) 읽지 못해 담임 선생님 안내가 빠집니다(예: 102, 1-2).`);
      const who = absentLost ? '' : rowAbsent || absent;
      if (who && absents.indexOf(who) < 0) absents.push(who);
      if (!who) {
        noAbsent = true;
        if (!title) untitled = true;
        if (titleDate) dateTitled = true;
      }
      for (const period of periods) {
        changes.push({ date: curDate, period, kind: 'cover', teacher: sub, other: who || undefined, ...(gc || {}) });
        if (who) changes.push({ date: curDate, period, kind: 'out', teacher: who, other: sub, ...(gc || {}) });
      }
    }
  }
  for (const n of notTeacher)
    warnings.push(
      `${n.row}번째 줄: 표 맨 왼쪽 칸의 '${n.name}'은(는) 학기 시간표에 없는 이름이라 결강 선생님으로 보지 않았습니다(다른 선생님의 수업으로도 읽지 않음). 원래 선생님께 직접 알려 주시고, 이름이 틀렸으면 고쳐서 다시 올려 주세요.`
    );
  for (const n of unreadCell)
    warnings.push(`${n.row}번째 줄: 표 맨 왼쪽 칸의 '${n.text}'에서 결강 선생님 이름을 읽지 못했습니다(다른 선생님의 수업으로도 읽지 않음). 이 칸에는 이름만 적어 주세요.`);
  for (const n of fromCell)
    warnings.push(`표 맨 왼쪽 칸의 '${n}'을(를) 결강 선생님으로 읽었습니다. 학기 시간표를 읽지 못해 선생님 이름인지 확인하지 못했습니다.`);
  if (noAbsent)
    warnings.unshift(
      absents.length
        ? '결강 선생님 이름을 찾지 못한 줄이 있습니다. 그 줄은 원래 선생님께 가는 안내가 빠집니다.'
        : dateTitled
        ? '결강 선생님 이름을 찾지 못했습니다. 제목에 이름을 넣거나(예: "홍길동T 보강수업 현황") 표 맨 왼쪽 칸에 이름을 적어 주세요. 원래 선생님께 가는 안내는 빠집니다.'
        : untitled
          ? '제목(예: "홍길동T 보강수업 현황")이 없어 결강 선생님을 알 수 없습니다. 원래 선생님께 가는 안내는 빠집니다.'
          : '제목에서 결강 선생님 이름을 찾지 못했습니다(예: "홍길동T 보강수업 현황"). 원래 선생님께 가는 안내는 빠집니다.'
    );
  if (carried.length)
    warnings.push(`날짜 칸의 '${carried.slice(0, 5).join("', '")}'${carried.length > 5 ? ' 등' : ''}은(는) 날짜가 아니어서 바로 위 날짜로 이어 읽었습니다.`);
  const uniq = dedupeChanges(changes);
  warnings.push(...overlapWarnings(uniq), ...offDayWarnings(changeDates(uniq)));
  return { format: 'cover', absent: absents.length ? absents.join(', ') : undefined, changes: uniq, warnings };
}

// ---------------------------------------------------------------- ② 수업변경(주간 시간표)

interface IWeekBlock {
  name: string;
  /** 요일(0=월) → 그 날 날짜(일) */
  dayNums: (number | undefined)[];
  /** [교시][요일] */
  cells: string[][];
}

function parseWeekBlocks(rows: Cell[][]): IWeekBlock[] {
  const out: IWeekBlock[] = [];
  for (let r = 0; r < rows.length; r++) {
    const row = rows[r] || [];
    const name = str(row[0]);
    const heads = [1, 2, 3, 4, 5].map((c) => /^([월화수목금])\s*\(\s*(\d{1,2})\s*\)$/.exec(str(row[c])));
    if (!name || heads.filter(Boolean).length < 3) continue;
    const dayNums: (number | undefined)[] = [undefined, undefined, undefined, undefined, undefined];
    heads.forEach((m) => m && (dayNums[DAYS.indexOf(m[1])] = Number(m[2])));
    const cells: string[][] = [];
    let i = r + 1;
    for (; i < rows.length; i++) {
      const pm = /^(\d+)\s*교시$/.exec(str((rows[i] || [])[0]));
      if (!pm) break;
      const p = Number(pm[1]);
      cells[p] = [1, 2, 3, 4, 5].map((c) => normSlot((rows[i] || [])[c]));
    }
    out.push({ name, dayNums, cells });
    r = i - 1;
  }
  return out;
}

/** 월요일 날짜(일)로 그 주 월요일 찾기(오늘에서 가장 가까운) */
function weekDates(dayNums: (number | undefined)[], today: Date = new Date()): (string | undefined)[] {
  const first = dayNums.findIndex((n) => n !== undefined);
  if (first < 0) return [];
  let best: Date | undefined;
  for (let off = -200; off <= 200; off++) {
    const d = new Date(today.getFullYear(), today.getMonth(), today.getDate() + off);
    if (d.getDay() === first + 1 && d.getDate() === dayNums[first]) {
      if (!best || Math.abs(off) < Math.abs((best.getTime() - today.getTime()) / 864e5)) best = d;
    }
  }
  if (!best) return [];
  const mon = new Date(best.getFullYear(), best.getMonth(), best.getDate() - first);
  return DAYS.map((_, i) => dateKey(new Date(mon.getFullYear(), mon.getMonth(), mon.getDate() + i)));
}

export function parseDiff(rows: Cell[][], base: IScheduleGrid | undefined, today?: Date): IChangeSet | undefined {
  const blocks = parseWeekBlocks(rows).filter((b) => !/^\d-\d+$/.test(b.name));
  if (!blocks.length) return undefined;
  const warnings: string[] = [];
  const changes: IChange[] = [];
  const weeks: IWeekCover[] = [];
  if (!base) warnings.push('학기 시간표를 읽지 못해 무엇이 바뀌었는지 비교할 수 없습니다.');
  for (const b of blocks) {
    const dates = weekDates(b.dayNums, today);
    const baseRow = base ? base.rows.find((r) => r.name === b.name) : undefined;
    if (base && !baseRow) warnings.push(`${b.name}: 학기 시간표에 없는 선생님이라 비교하지 못했습니다.`);
    if (!baseRow) continue;
    // 견준 블록만(학기 시간표에 없는 선생님은 무엇이 바뀌었는지 모르므로 넣지 않음), 머리에 요일이 적힌 날만
    const wd = dates.filter((d, i): d is string => !!d && b.dayNums[i] !== undefined);
    const w = weeks.find((x) => x.teacher === b.name);
    if (w) wd.forEach((d) => w.dates.indexOf(d) < 0 && w.dates.push(d));
    else if (wd.length) weeks.push({ teacher: b.name, dates: wd });
    for (let p = 1; p < b.cells.length; p++) {
      if (!b.cells[p]) continue;
      for (let d = 0; d < 5; d++) {
        const now = b.cells[p][d];
        const was = (baseRow.slots.find((s) => s.day === d && s.period === p) || { text: '' }).text;
        // 블록 머리에 없는 요일(휴업으로 월~목만 찍힌 주 등)은 그 칸이 비어 있어도 견주지 않는다(학기 수업을 모두 '빠짐'으로 읽지 않게)
        if (now === was || !dates[d] || b.dayNums[d] === undefined) continue;
        const kind: ChangeKind = was && now ? 'swap' : now ? 'in' : 'out';
        const gc = slotClass(now) || slotClass(was);
        changes.push({ date: dates[d]!, period: p, kind, teacher: b.name, before: was || undefined, after: now || undefined, ...(gc || {}) });
      }
    }
  }
  const uniq = dedupeChanges(changes);
  warnings.push(...offDayWarnings(changeDates(uniq)));
  weeks.forEach((w) => w.dates.sort());
  return { format: 'diff', changes: uniq, warnings, ...(weeks.length ? { weeks } : {}) };
}

/** 시트 이름 여러 개: "'24일', '28일'"(많으면 5개까지) */
const sheetNames = (list: { name: string }[]): string => `'${list.slice(0, 5).map((s) => s.name).join("', '")}'${list.length > 5 ? ` 등 ${list.length}장` : ''}`;

/** 같은 수업(같은 날·교시, 같은 결강 선생님. 결강을 모르면 같은 반)을 서로 다르게 적었는지: 고치기 전 사본 시트 등 */
function coverClash(a: IChange[], b: IChange[]): boolean {
  return b.some(
    (y) =>
      y.kind === 'cover' &&
      a.some(
        (x) =>
          x.kind === 'cover' &&
          x.date === y.date &&
          x.period === y.period &&
          (x.other && y.other ? x.other === y.other : !!x.grade && x.grade === y.grade && x.cls === y.cls) &&
          changeKey(x) !== changeKey(y)
      )
  );
}

/** 시트 하나에서 읽은 보강수업 현황. guessed = 연도 없이 적혀 가까운 해로 읽은 날짜 */
interface IReadCover {
  name: string;
  set: IChangeSet;
  guessed: string[];
}

/** '3월 5일'(어느 해인지 모르는 날짜라 요일 없이) */
const monthDay = (k: string): string => `${Number(k.slice(5, 7))}월 ${Number(k.slice(8))}일`;

/**
 * 시트마다 읽지 않을 날짜(R2C-1): 한 해 동안 시트를 쌓아 쓴 파일의 봄 시트처럼 지난 날짜인데 연도가 없어 앞으로 올 날짜로 읽힌 것일 수 있다.
 *  · 다음 학년도(3월 1일부터)로 읽힌 날짜: 이번 학년도 날짜가 함께 있으면 모두, 없으면 30일 넘게 남은 것만(2월에 올리는 3월 보강은 읽음)
 *  · 이번 학년도라도 90일 넘게 남은 날짜
 */
function oddDates(covers: IReadCover[], now: string): string[][] {
  const y = Number(now.slice(0, 4));
  const newYear = `${now.slice(5) < '03-01' ? y : y + 1}-03-01`;
  const left = (d: string): number => dayNum(d) - dayNum(now);
  const isOdd = (c: IReadCover, d: string, days: number): boolean => c.guessed.indexOf(d) >= 0 && left(d) > (d >= newYear ? days : 90);
  const sure = covers.some((c) => c.set.changes.some((x) => !isOdd(c, x.date, 0)));
  return covers.map((c) => changeDates(c.set.changes).filter((d) => isOdd(c, d, sure ? 0 : 30)));
}

/**
 * 보강수업 현황 시트가 여러 장(날짜·선생님마다 한 장)이면 모두 합친다. 읽지 않은 시트는 말없이 버리지 않고 이름을 알린다:
 *  · 지난 날짜만 든 시트(오늘 이후 시트가 있을 때. 한 파일에 시트를 쌓아 쓰는 경우)
 *  · 앞 시트와 같은 수업을 다르게 적은 시트(고치기 전 사본 등, 어느 것이 맞는지 알 수 없음)
 *  · 연도 없이 적혀 내년으로 읽힌 봄 날짜 등 지난 날짜일 수 있는 것(R2C-1. 시트 안의 그 날짜만)
 */
function mergeCovers(all: IReadCover[], today: Date | undefined, base: IScheduleGrid | undefined): IChangeSet | undefined {
  const found = all.filter((c) => c.set.changes.length);
  if (!found.length) return undefined;
  const now = dateKey(today || new Date());
  const odd = oddDates(found, now);
  /** whole = 시트에서 읽은 그대로, set = 읽지 않을 날짜(odd)를 뺀 것 */
  const covers = found
    .map((c, i) => ({ name: c.name, whole: c.set, odd: odd[i], set: { ...c.set, changes: c.set.changes.filter((x) => odd[i].indexOf(x.date) < 0) } }))
    .filter((c) => c.set.changes.length);
  const oddNames = ([] as string[]).concat(
    ...found.map((c, i) => (odd[i].length ? [`'${c.name}' 시트의 ${odd[i].slice(0, 5).map(monthDay).join('·')}${odd[i].length > 5 ? ' 등' : ''}`] : []))
  );
  const oddWarning = oddNames.length
    ? `${oddNames.slice(0, 5).join(', ')}${oddNames.length > 5 ? ` 등 시트 ${oddNames.length}장` : ''}은(는) 지난 날짜인지 앞으로 올 날짜인지 알 수 없어 읽지 않았습니다. 앞으로 할 보강이 맞으면 날짜를 연도까지(예: ${now.slice(0, 4)}년 12월 24일) 적어 다시 올려 주세요.`
    : '';
  if (!covers.length) return { format: 'cover', changes: [], warnings: [oddWarning] };
  const coming = covers.filter((c) => c.set.changes.some((x) => x.date >= now));
  const use = coming.length ? coming : covers.slice(0, 1);
  const past = covers.filter((c) => use.indexOf(c) < 0);
  const read: typeof covers = [];
  const clash: typeof covers = [];
  let changes: IChange[] = [];
  for (const c of use) {
    if (coverClash(changes, c.set.changes)) {
      clash.push(c);
      continue;
    }
    read.push(c);
    changes = dedupeChanges(changes.concat(c.set.changes));
  }
  const absents: string[] = [];
  changes.forEach((c) => c.kind === 'out' && absents.indexOf(c.teacher) < 0 && absents.push(c.teacher));
  const warnings: string[] = [];
  if (read.length > 1) warnings.push(`보강 시트 ${read.length}장(${sheetNames(read)})을 함께 읽었습니다.`);
  if (past.length) warnings.push(`${sheetNames(past)} 시트는 지난 날짜라 읽지 않았습니다.`);
  if (oddWarning) warnings.push(oddWarning);
  if (clash.length) warnings.push(`${sheetNames(clash)} 시트는 앞 시트와 같은 수업을 다르게 적어 읽지 않았습니다. 이 시트가 맞으면 이 시트만 남겨 다시 올려 주세요.`);
  // 합친 뒤 다시 보는 경고(겹침·쉬는 날)는 시트마다 두 번 나오지 않게 뺀다. 줄 번호가 든 경고에는 시트 이름을 붙인다
  const many = all.length > 1;
  const again = (c: IChangeSet): string[] => overlapWarnings(c.changes).concat(offDayWarnings(changeDates(c.changes)));
  read.forEach((c) => {
    const skip = again(c.whole);
    // 읽지 않은 날짜를 말하는 경고도 뺀다
    c.set.warnings.filter((w) => skip.indexOf(w) < 0 && !c.odd.some((d) => w.indexOf(dateLabel(d)) >= 0)).forEach((w) => warnings.push(many ? `[${c.name}] ${w}` : w));
  });
  all.filter((c) => !c.set.changes.length && c.set.warnings.length).forEach((c) => warnings.push(`'${c.name}' 시트는 읽지 못했습니다. ${c.set.warnings.join(' ')}`));
  warnings.push(...overlapWarnings(changes), ...offDayWarnings(changeDates(changes)), ...coverConflictWarnings(changes, base));
  return { format: 'cover', absent: absents.length ? absents.join(', ') : undefined, changes, warnings };
}

/** 엑셀의 모든 시트를 보고 형식을 알아낸다. hidden = 숨긴 시트(보강 시트가 보이는 시트에 있으면 읽지 않음) */
export function parseChangeWorkbook(sheets: { name: string; rows: Cell[][]; hidden?: boolean }[], base: IScheduleGrid | undefined, today?: Date): IChangeSet {
  const readCovers = (list: typeof sheets): IReadCover[] =>
    list
      .map((s) => {
        const guessed: string[] = [];
        return { name: s.name, set: parseCover(s.rows, today, base ? base.rows.map((r) => r.name) : undefined, guessed), guessed };
      })
      .filter((c): c is IReadCover => !!c.set);
  const shown = readCovers(sheets.filter((s) => !s.hidden));
  const cover = mergeCovers(shown, today, base) || mergeCovers(readCovers(sheets.filter((s) => s.hidden)), today, base);
  if (cover) return cover;
  const teacherSheet = sheets.find((s) => s.name.indexOf('교사') >= 0) || sheets[0];
  const ordered = teacherSheet ? [teacherSheet].concat(sheets.filter((s) => s !== teacherSheet)) : sheets;
  for (const s of ordered) {
    const d = parseDiff(s.rows, base, today);
    if (d) return d;
  }
  // 보강수업 현황 표는 찾았는데 읽은 줄이 없으면 그 까닭을 알린다(양식이 틀린 줄 알고 막히지 않게)
  if (shown.length) {
    const why = ([] as string[]).concat(...shown.map((c) => c.set.warnings.map((w) => (shown.length > 1 ? `[${c.name}] ${w}` : w))));
    const noDate = why.some((w) => w.indexOf('날짜를 알 수 없어') >= 0);
    return {
      format: 'cover',
      changes: [],
      warnings: [
        ...(noDate ? ["보강수업 현황 표는 찾았지만 날짜를 알 수 없습니다. 제목에 날짜를 '12월 24일 보강수업 현황'처럼 적어 다시 올려 주세요."] : []),
        ...(why.length ? why : ['보강수업 현황 표는 찾았지만 적힌 보강 수업이 없습니다.'])
      ]
    };
  }
  return { format: 'cover', changes: [], warnings: ['보강수업 현황이나 수업변경 시간표 모양을 찾지 못했습니다.'] };
}

// ---------------------------------------------------------------- 받는 사람별 안내

/** original: 수업을 비우는(원래) 선생님, changed: 수업이 새로 생기거나 바뀌는 선생님, homeroom: 그 반 담임 */
export type Role = 'original' | 'changed' | 'homeroom';

export const ROLE_LABEL: { [r in Role]: string } = { original: '원래 선생님', changed: '변경된 선생님', homeroom: '담임 선생님' };

/** 받는 선생님 목록에서 어느 칸에 넣을지: 원래 > 변경 > 담임 */
export function noticeGroup(n: INotice): Role {
  return n.roles.indexOf('original') >= 0 ? 'original' : n.roles.indexOf('changed') >= 0 ? 'changed' : 'homeroom';
}

export interface INotice {
  name: string;
  roles: Role[];
  /** 날짜 → 줄들 */
  byDate: { [date: string]: string[] };
  /** 날짜 → 바뀌는 반(학년*100+반) */
  classes?: { [date: string]: number[] };
  /** 같은 이름 선생님인데 엑셀·명단에 기본 이름만 적혀 같은 이름 선생님께 함께 보내는 안내(끝에 sharedNote) */
  shared?: boolean;
  /** 함께 받는 분 수·계정을 못 찾아 빠진 분 수(끝 문구를 사람 수에 맞게) */
  sharedCount?: number;
  sharedMissing?: number;
  /** 이미 있던 괄호 이름 안내에 기본 이름 칸 몫을 합친 것(그분 몫만 있는 안내가 아님) */
  sharedMerged?: boolean;
  /** 받는 계정이 정해진 안내(같은 이름 담임 두 분을 이메일로 따로, 학교 계정 목록으로 찾은 분) */
  email?: string;
  /** 안내 첫머리 '{이름}'에 넣을 이름(없으면 name) */
  greet?: string;
}

/** 같은 이름 칸을 함께 보낸 안내의 끝 한 줄(사람 수에 맞게, 합친 안내면 그 사실도). 붙일 말이 없으면 '' */
export function sharedNote(n: INotice): string {
  if (!n.shared) return '';
  const base = n.sharedCount === undefined ? HOMONYM_SENT_BOTH : homonymSentNote(n.sharedCount, n.sharedMissing || 0);
  if (!n.sharedMerged) return base;
  const inner = base.replace(/^\(|\)$/g, '').replace(/^같은 이름 선생님이 있어 /, '');
  return `(같은 이름 선생님 칸(기본 이름만 적힌 칸)의 안내가 함께 들어 있습니다${inner ? `. ${inner}` : ''})`;
}

/**
 * 수업 변경 담임 몫 받는 분 이름표(C3). 담임 명단에 같은 글자('김영수')로 이메일이 다른 담임이 둘 이상이면(두 김영수 모두 담임)
 * 담임 몫은 '김영수(이메일)'로 따로 묶어 이메일로 보낸다(이름으로 합치지 않기). 괄호 이름·이메일 없는 줄·한 분뿐이면 이름 그대로
 */
export function homeroomLabeler(homerooms: { grade: number; cls: number; teacherName: string; teacherEmail?: string }[]): {
  hrName: (g: number, c: number) => string | undefined;
  hrLabel: { [label: string]: { email: string; greet: string } };
  dupBases: string[];
} {
  const hrMailsOf = (name: string): string[] => {
    const out: string[] = [];
    homerooms.forEach((x) => {
      const m = (x.teacherEmail || '').trim().toLowerCase();
      if (m && nameKey(x.teacherName) === nameKey(name) && out.indexOf(m) < 0) out.push(m);
    });
    return out;
  };
  const hrLabel: { [label: string]: { email: string; greet: string } } = {};
  const dupBases: string[] = [];
  const hrName = (g: number, c: number): string | undefined => {
    const h = homerooms.find((x) => x.grade === g && x.cls === c);
    if (!h) return undefined;
    const name = h.teacherName.trim();
    const m = (h.teacherEmail || '').trim().toLowerCase();
    if (!m || nameParen(name) || hrMailsOf(name).length < 2) return name;
    const label = `${name}(${m})`;
    hrLabel[label] = { email: m, greet: name };
    if (dupBases.indexOf(nameBase(name)) < 0) dupBases.push(nameBase(name));
    return label;
  };
  return { hrName, hrLabel, dupBases };
}

/** 같은 이름 칸 안내를 나눌 받는 분: 괄호 이름(계정은 나중에 찾음) 또는 계정이 정해진 분 */
export type SharedTarget = string | { name: string; email?: string; greet?: string };

/**
 * 같은 이름 칸(기본 이름만) 안내를 괄호 이름별로 나눈다(두 분 모두에게, 과도기 안전).
 * 이미 그 괄호 이름의 안내가 있으면 줄·역할·반을 합친다. names = 받을 괄호 이름들
 */
export function splitSharedNotice(list: INotice[], n: INotice, names: SharedTarget[], counts?: { sent: number; missing: number }): INotice[] {
  const out = list.filter((x) => x !== n);
  for (const target of names) {
    const tg = typeof target === 'string' ? { name: target } : target;
    const name = tg.name;
    const mail = (tg.email || '').trim().toLowerCase();
    const i = out.findIndex((x) => x.name === name || (!!mail && (x.email || '').toLowerCase() === mail));
    const old = i >= 0 ? out[i] : undefined;
    // 원래 안내는 고치지 않고 새로 만든다
    const t: INotice = old
      ? { ...old, roles: old.roles.slice(), byDate: Object.keys(old.byDate).reduce((a, d) => ({ ...a, [d]: old.byDate[d].slice() }), {} as INotice['byDate']), classes: { ...(old.classes || {}) } }
      : { name, roles: [], byDate: {}, classes: {} };
    if (!old && mail) t.email = mail;
    if (!old && tg.greet) t.greet = tg.greet;
    if (i >= 0) out[i] = t;
    else out.push(t);
    // 이미 그분 몫 안내가 있으면(합침) 끝 문구에 '함께 들어 있음'을 적는다(그분 몫만 있는 안내처럼 보이지 않게)
    if (old && !old.shared) t.sharedMerged = true;
    t.shared = true;
    if (counts) {
      t.sharedCount = counts.sent;
      t.sharedMissing = counts.missing;
    }
    n.roles.forEach((r) => t!.roles.indexOf(r) < 0 && t!.roles.push(r));
    Object.keys(n.byDate).forEach((d) => {
      const l = (t!.byDate[d] = t!.byDate[d] || []);
      n.byDate[d].forEach((x) => l.indexOf(x) < 0 && l.push(x));
    });
    Object.keys(n.classes || {}).forEach((d) => {
      const c = (t!.classes![d] = ((t!.classes || {})[d] || []).slice());
      (n.classes || {})[d].forEach((x) => c.indexOf(x) < 0 && c.push(x));
    });
  }
  return out.sort((a, b) => a.name.localeCompare(b.name, 'ko'));
}

/** 반 목록을 '1학년 2반·5반, 2학년 3반'처럼 */
export function classSummary(codes: number[]): string {
  const sorted = codes.slice().sort((a, b) => a - b);
  const byGrade: { [g: number]: number[] } = {};
  sorted.forEach((c) => (byGrade[Math.floor(c / 100)] = byGrade[Math.floor(c / 100)] || []).push(c % 100));
  return Object.keys(byGrade)
    .map((g) => `${g}학년 ${byGrade[Number(g)].map((c) => `${c}반`).join('·')}`)
    .join(', ');
}

/** '12월 7일(월) 2학년 1반·2반, 12월 8일(화) 2학년 3반' 줄들 */
export function summaryLines(n: INotice, only?: string): string[] {
  const cl = n.classes || {};
  return Object.keys(cl)
    .filter((d) => !only || d === only)
    .sort()
    .filter((d) => cl[d].length)
    .map((d) => `${dateLabel(d)} ${classSummary(cl[d])}`);
}

const clsLabel = (c: IChange): string => (c.grade ? `${c.grade}학년 ${c.cls}반` : '');

/** 선생님 본인에게 보이는 한 줄 */
export function teacherLine(c: IChange): string {
  const at = `${c.period}교시`;
  switch (c.kind) {
    case 'cover':
      return `${at} · ${clsLabel(c) || '수업'} · ${c.other ? `${c.other} 선생님 수업 ` : ''}보강`;
    case 'out':
      return c.other ? `${at} · ${clsLabel(c)} 수업 → ${c.other} 선생님이 보강` : `${at} · ${c.before} 수업 빠짐`;
    case 'in':
      return `${at} · ${c.after} 수업 들어감`;
    default:
      return `${at} · ${c.before} → ${c.after}`;
  }
}

function subj(text?: string): string {
  const m = /^\S+\s+(.+)$/.exec(text || '');
  return m ? m[1] : text || '';
}

/** 담임에게 보낼 줄: 반마다 (보강 형식의 'out'은 cover와 같은 내용이라 빼고) */
export function homeroomEntries(c: IChange): { grade: number; cls: number; line: string }[] {
  const at = `${c.period}교시`;
  const out: { grade: number; cls: number; line: string }[] = [];
  const push = (gc: { grade: number; cls: number } | undefined, line: string): void => {
    if (gc) out.push({ grade: gc.grade, cls: gc.cls, line: `${at} · ${line}` });
  };
  const here = c.grade ? { grade: c.grade, cls: c.cls! } : undefined;
  if (c.kind === 'cover') push(here, `${c.other ? `${c.other} 선생님 → ` : ''}${c.teacher} 선생님 보강`);
  else if (c.kind === 'out' && !c.other) push(slotClass(c.before), `${c.teacher} 선생님 ${subj(c.before)} 빠짐`);
  else if (c.kind === 'in') push(slotClass(c.after), `${c.teacher} 선생님 ${subj(c.after)} 들어옴`);
  else if (c.kind === 'swap') {
    const a = slotClass(c.before);
    const b = slotClass(c.after);
    if (a && b && a.grade === b.grade && a.cls === b.cls) push(a, `${c.teacher} 선생님 ${subj(c.before)} → ${subj(c.after)}`);
    else {
      push(a, `${c.teacher} 선생님 ${subj(c.before)} 빠짐`);
      push(b, `${c.teacher} 선생님 ${subj(c.after)} 들어옴`);
    }
  }
  return out;
}

/**
 * 받는 사람별 안내 묶기
 * @param homeroomOf 학년·반 → 담임 이름
 */
export function buildNotices(changes: IChange[], homeroomOf: (g: number, c: number) => string | undefined): INotice[] {
  const map: { [name: string]: INotice } = {};
  const get = (name: string, role: Role): INotice => {
    const n = (map[name] = map[name] || { name, roles: [], byDate: {}, classes: {} });
    if (n.roles.indexOf(role) < 0) n.roles.push(role);
    return n;
  };
  const add = (n: INotice, date: string, line: string): void => {
    const l = (n.byDate[date] = n.byDate[date] || []);
    if (l.indexOf(line) < 0) l.push(line);
  };
  const addClass = (n: INotice, date: string, gc?: { grade: number; cls: number }): void => {
    if (!gc) return;
    const l = (n.classes![date] = n.classes![date] || []);
    const code = gc.grade * 100 + gc.cls;
    if (l.indexOf(code) < 0) l.push(code);
  };
  const sorted = changes.slice().sort((a, b) => a.date.localeCompare(b.date) || a.period - b.period);
  for (const c of sorted) {
    const t = get(c.teacher, c.kind === 'out' ? 'original' : 'changed');
    add(t, c.date, teacherLine(c));
    if (c.grade) addClass(t, c.date, { grade: c.grade, cls: c.cls! });
    else {
      addClass(t, c.date, slotClass(c.before));
      addClass(t, c.date, slotClass(c.after));
    }
    for (const e of homeroomEntries(c)) {
      const hr = homeroomOf(e.grade, e.cls);
      if (!hr) continue;
      const h = get(hr, 'homeroom');
      add(h, c.date, `${e.grade}학년 ${e.cls}반 ${e.line}`);
      addClass(h, c.date, e);
    }
  }
  return Object.keys(map)
    .map((k) => map[k])
    .sort((a, b) => a.name.localeCompare(b.name, 'ko'));
}

function esc(s: string): string {
  return s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c] as string);
}

export function fill(template: string, name: string): string {
  return template.replace(/\{\s*이름\s*\}/g, name);
}

/** 안내 채팅 HTML */
export function noticeHtml(n: INotice, head: string, foot: string, appName: string, link?: string): string {
  const parts: string[] = ['<b>📅 수업 변경 안내</b><br>'];
  if (head.trim()) parts.push(esc(fill(head.trim(), n.greet || n.name)).replace(/\r?\n/g, '<br>') + '<br>');
  const sum = summaryLines(n);
  if (sum.length) {
    parts.push('<br><b>📌 수업이 바뀌는 날과 반</b><br>');
    sum.forEach((l) => parts.push(`· ${esc(l)}<br>`));
  }
  Object.keys(n.byDate)
    .sort()
    .forEach((d) => {
      parts.push(`<br><b>${esc(dateLabel(d))}</b><br>`);
      n.byDate[d].forEach((l) => parts.push(`· ${esc(l)}<br>`));
    });
  if (foot.trim()) parts.push('<br>' + esc(fill(foot.trim(), n.greet || n.name)).replace(/\r?\n/g, '<br>') + '<br>');
  if (link) parts.push(`<br>👉 수업 당일에는 <a href="${esc(link)}">${esc(appName)} › 오늘 한눈에</a>에서 바뀐 수업을 다시 볼 수 있습니다.<br>`);
  parts.push(`<br><i style="color:#888">※ 이 메시지는 ${esc(appName)} 앱에서 자동으로 보낸 안내입니다. 답장하지 않으셔도 됩니다.</i>`);
  if (sharedNote(n)) parts.push(`<br>${esc(sharedNote(n))}`);
  return parts.join('');
}

/**
 * 이미 간(또는 앱이 조용히 적은) 오늘 알림에서 그 뒤 고친 엑셀로 빠진 수업 줄의 앞 표시(R22C-2).
 * 보낸 기록은 남기고 '오늘 한눈에'가 빠진 수업을 그대로 보이지 않게 그 줄만 이 표시로 고친다
 */
export const CANCEL_MARK = '(취소) ';
/** 앱이 (취소) 표시를 붙인 알림 메시지 끝의 안내(보낸 기록 '메시지 보기'에서 표시의 뜻을 읽게) */
export const CANCEL_NOTE = '※ (취소) 표시는 이 알림을 적은 뒤 고친 수업 변경 엑셀에서 빠진 수업에 앱이 붙인 것으로, 그분이 받은 채팅에는 없습니다.';
/** (취소) 표시가 붙은 줄인지 */
export const isCancelledLine = (l: string): boolean => l.indexOf(CANCEL_MARK) === 0;
/** (취소) 표시를 뗀 원래 줄 */
export const uncancelled = (l: string): string => (isCancelledLine(l) ? l.slice(CANCEL_MARK.length) : l);

/** 메시지 끝에 붙이는 (취소) 표시 안내 */
const cancelNoteHtml = (): string => `<br><i style="color:#888">${esc(CANCEL_NOTE)}</i>`;

/** 당일 아침 알림 HTML */
export function reminderHtml(n: INotice, date: string, sender: string, link?: string): string {
  return [
    `<b>⏰ 오늘(${esc(dateLabel(date))}) ${esc(classSummary((n.classes || {})[date] || []) || '수업')} 수업 변경이 있습니다</b><br>`,
    ...n.byDate[date].map((l) => `· ${esc(l)}<br>`),
    link ? `<br>👉 <a href="${esc(link)}">오늘 한눈에서 내 수업·바뀐 수업 보기</a><br>` : '',
    `<br><i style="color:#888">※ ${esc(sender)} 선생님이 보낸 수업 변경 안내의 당일 알림으로, 앱에서 자동으로 보낸 메시지입니다. 답장하지 않으셔도 됩니다.</i>`,
    sharedNote(n) ? `<br>${esc(sharedNote(n))}` : '',
    // R22C-2: 보낸 줄을 다시 쓸 때(7:20 뒤 내용만 고침) 앞서 붙인 (취소) 줄이 남으면 그 뜻도 남긴다
    n.byDate[date].some(isCancelledLine) ? cancelNoteHtml() : ''
  ].join('');
}

/**
 * 이미 간 알림 메시지(HTML)에서 lines 줄에만 (취소) 표시를 붙인다(R22C-2). 다른 글(머리줄·꼬리말·보낸 사람)은 그대로 두고,
 * 끝에 표시의 뜻(CANCEL_NOTE)을 한 번 붙인다. 이미 표시된 줄은 건너뛴다.
 * 고칠 줄이 없거나(모두 이미 표시) 줄 모양('· 줄<br>')을 찾지 못하면 undefined(고치지 않음: 알리기만 한다)
 */
export function cancelMarkedHtml(html: string | undefined, lines: string[]): string | undefined {
  if (!html) return undefined;
  let out = html;
  let changed = false;
  for (const l of lines) {
    const line = uncancelled(l);
    const marked = `· ${esc(CANCEL_MARK + line)}<br>`;
    if (out.indexOf(marked) >= 0) continue;
    const plain = `· ${esc(line)}<br>`;
    const i = out.indexOf(plain);
    if (i < 0) return undefined;
    out = out.slice(0, i) + marked + out.slice(i + plain.length);
    changed = true;
  }
  if (!changed) return undefined;
  return out.indexOf(esc(CANCEL_NOTE)) >= 0 ? out : out + cancelNoteHtml();
}

// ---------------------------------------------------------------- 날짜 고치기·당일 알림 목록

/** 엑셀의 '12.1'이 12월 10일일 수도 있어 화면에서 날짜를 바꿀 수 있게 한다 */
export function remapDates(changes: IChange[], map: { [from: string]: string }): IChange[] {
  return changes.map((c) => (map[c.date] && map[c.date] !== c.date ? { ...c, date: map[c.date] } : c));
}

export function changeDates(changes: IChange[]): string[] {
  const out: string[] = [];
  changes.forEach((c) => out.indexOf(c.date) < 0 && out.push(c.date));
  return out.sort();
}

/**
 * 이번 엑셀이 다루는 날짜: 바뀐 칸이 있는 날 + 수업변경 시간표면 블록이 다루는 그 주 날짜(weeks). 그 주 안에 바뀐 칸이 없는 날도
 * '그날 변경 없음'을 말하므로 덜어 내기·'이번 엑셀에 없는 수업 변경' 안내의 날짜로 쓴다. weeks가 없으면(보강수업 현황) changeDates와 같다
 */
export function coveredDates(changes: IChange[], weeks?: IWeekCover[]): string[] {
  const out = changeDates(changes);
  (weeks || []).forEach((w) => w.dates.forEach((d) => out.indexOf(d) < 0 && out.push(d)));
  return out.sort();
}

/**
 * 예약 알림을 적을 SharePoint 목록(수업 변경 당일 알림·지도 당번·오늘 한눈에·시험 감독이 함께 씀).
 * Power Automate 흐름 '예약 알림 보내기'가 매일(토·일 포함) 10분마다 읽어 보낸다.
 */
export const REMIND_LIST = '예약 알림';
/** 예전 목록 이름. 이름을 바꾸기 전의 목록도 찾는다 */
export const OLD_REMIND_LISTS = ['수업변경 알림'];

/** 목록 열: 내부 이름은 영어(흐름에서 쓰기 쉽게), 보이는 이름은 한글 */
export const REMIND_COLUMNS: Record<string, unknown>[] = [
  { name: 'NotifyDate', displayName: '알림 날짜', text: { maxLength: 10 }, indexed: true },
  /** 'HH:mm'. 비면 아침 7:30(흐름이 10분마다 돌 때 이 시각 이후에 보냄) */
  { name: 'NotifyTime', displayName: '알림 시간', text: { maxLength: 5 } },
  /** 채널 알림(배너)을 흐름의 Graph HTTP 요청으로 보낼 때의 요청 본문(JSON) */
  { name: 'Body', displayName: '게시 본문(JSON)', text: { allowMultipleLines: true, textType: 'plain', linesForEditing: 6 } },
  { name: 'ToEmail', displayName: '받는 사람 이메일', text: {} },
  { name: 'Message', displayName: '메시지', text: { allowMultipleLines: true, textType: 'plain', linesForEditing: 6 } },
  { name: 'Sent', displayName: '보냄', boolean: {} },
  /** 흐름이 보내지 못했을 때 적는 표시(비면 잘 감). 3번 실패해 멈추면 앱 예약 목록에 '못 보냄'으로 보인다 */
  { name: 'SendError', displayName: '못 보냄', text: {} },
  /** 흐름이 실패할 때마다 1씩 늘림. 3번이면 보냄 = 예로 바꾸고 멈춤(그 전에는 10분 뒤 다시 시도) */
  { name: 'Tries', displayName: '실패 횟수', number: {} },
  /** 10회차: 흐름이 실제로 보낸 한국 시각 'YYYY-MM-DD HH:mm'(성공 쪽 '항목 업데이트'가 채움). 비면 '—'(예전 줄·흐름에 아직 안 넣음) */
  { name: 'SentAt', displayName: '보낸 시각', text: { maxLength: 16 } },
  { name: 'Sender', displayName: '보낸 사람', text: {} }
];

/**
 * 앱이 '오늘 한눈에'에만 보이게 보냄 = 예로 적는 줄(아침 알림 시각이 지난 뒤 올린 오늘 항목. 채팅은 보내지 않음)의
 * 보낸 시각(SentAt) 표시(10회차 g6, R10X-4). 흐름은 보냄 = 예인 줄을 건드리지 않으므로 그대로 남아, 예약 확인·보낸 기록이
 * '보냄'이 아니라 '보내지 않음(오늘 한눈에만)'으로 보인다
 */
export const QUIET_SENT_AT = '보내지 않음';

/**
 * 목록에 보낸 시각(SentAt) 열이 없어 조용히 적는 줄을 그 칸 없이 적을 때(R11F-8): 못 보냄(SendError) 칸에 '보내지 않음'을 남긴다.
 * 흐름은 보냄 = 예인 줄을 건드리지 않고, 예약 확인·보낸 기록(remindLog.logStatus)과 관리 대기열(remindQueue)은 이 표시를 '보내지 않음'으로 읽는다
 */
export function quietWithoutSentAt(fields: Record<string, unknown>, withTries: boolean = true): Record<string, unknown> {
  // 실패 횟수 1: 2.4.1로 되돌려도 그 버전 기록 화면이 '못 보냄'(다시 보내기 대상)이 아니라 '보냄'으로 읽어
  // 일부러 채팅 없이 둔 오늘 수업 변경이 다시 보내기로 나가지 않는다(R12F-11). 이 버전은 '보내지 않음'으로 먼저 읽는다
  const rest: Record<string, unknown> = { ...fields, SendError: QUIET_SENT_AT, ...(withTries ? { Tries: 1 } : {}) };
  delete rest.SentAt;
  return rest;
}

/** 목록 한 줄 */
export function remindFields(n: INotice, email: string, date: string, sender: string, link?: string): Record<string, unknown> {
  return {
    Title: `${n.name} ${date}`,
    NotifyDate: date,
    ToEmail: email,
    Message: reminderHtml(n, date, sender, link),
    Sent: false,
    Sender: sender
  };
}

/** 당일 알림 머리줄 '1학년 2반·5반, 2학년 3반'에서 반 번호(학년*100+반)를 다시 읽는다 */
export function parseClassSummary(text: string): number[] {
  const out: number[] = [];
  text.replace(/(\d)학년\s*((?:\d{1,2}반·?)+)/g, (all: string, g: string, list: string) => {
    (list.match(/\d{1,2}(?=반)/g) || []).forEach((c) => {
      const code = Number(g) * 100 + Number(c);
      if (out.indexOf(code) < 0) out.push(code);
    });
    return all;
  });
  return out;
}

/** 줄 출처의 종류(3회차 I1·C6·C7): 보강표에서 온 줄 / 수업변경 시간표에서 온 줄 */
export type SourceKind = '보강' | '변경';

/** 출처 키(날짜 없이) '보강|임다상'·'변경|김라상' */
export const sourceKey = (kind: SourceKind, name: string): string => `${kind}|${name.trim()}`;

/**
 * 이번 엑셀의 출처 키 목록(3회차 I1): '날짜|종류|출처 선생님'.
 *  보강 형식 = (날짜, 보강, 결강 선생님), 수업변경 형식 = (날짜, 변경, 시간표가 바뀐 선생님).
 *  weeks(수업변경 시간표의 블록)를 주면 블록이 있는 선생님은 그 주 모든 날이 출처다(바뀐 칸이 없는 날 포함).
 * 같은 키의 옛 알림 줄만 새 내용으로 바꾼다. 결강 선생님을 모르는 보강 줄은 출처가 없다(바꾸지 않고 덧붙이기만).
 */
export function changeSources(changes: IChange[], weeks?: IWeekCover[]): string[] {
  const out: string[] = [];
  const push = (date: string, kind: SourceKind, s?: string): void => {
    const t = (s || '').trim();
    const k = `${date}|${sourceKey(kind, t)}`;
    if (t && out.indexOf(k) < 0) out.push(k);
  };
  changes.forEach((c) => {
    if (c.kind === 'cover') push(c.date, '보강', c.other);
    else if (c.kind === 'out' && c.other) push(c.date, '보강', c.teacher); // 보강 형식의 out = 결강 선생님 본인
    else push(c.date, '변경', c.teacher); // 수업변경 형식 = 시간표가 바뀐 선생님
  });
  // 수업변경 시간표의 블록은 그 선생님의 그 주 전체: 바뀐 칸이 없는 날도 그 선생님 출처다(그날 옛 줄은 이번 엑셀대로 '변경 없음'으로 바뀜)
  (weeks || []).forEach((w) => w.dates.forEach((d) => push(d, '변경', w.teacher)));
  return out;
}

/** 출처 키 목록에서 그 날짜의 '종류|선생님'만 */
function sourcesOn(sources: string[], date: string): string[] {
  const p = `${date}|`;
  return sources.filter((s) => s.indexOf(p) === 0).map((s) => s.slice(p.length));
}

/**
 * 알림 한 줄이 어느 출처에서 나왔는지 줄 모양으로 알아낸다: '보강|결강 선생님' 또는 '변경|시간표가 바뀐 선생님'. 모르면 undefined.
 *  보강 선생님: '3교시 · 1학년 2반 · 김○○ 선생님 수업 보강' → 보강|김○○
 *  결강 선생님 본인: '3교시 · 1학년 2반 수업 → 박○○ 선생님이 보강' → 보강|받는 분
 *  담임: '1학년 2반 3교시 · 김○○ 선생님 → 박○○ 선생님 보강' → 보강|김○○ / '… · 박○○ 선생님 보강'(결강 모름) → 모름
 *  수업변경 본인: '3교시 · 105 국어 수업 빠짐'·'… 들어감'·'105 국어 → 107 국어' → 변경|받는 분
 *  수업변경 담임: '1학년 5반 3교시 · 김○○ 선생님 국어 빠짐' → 변경|김○○
 */
export function lineSource(line: string, recipient: string): string | undefined {
  const l = line.trim();
  const hr = /^\d학년 \d{1,2}반 \d{1,2}교시 · (.+)$/.exec(l);
  if (hr) {
    const body = hr[1];
    const cover = /^(.+?) 선생님 → .+ 선생님 보강$/.exec(body);
    if (cover) return sourceKey('보강', cover[1]);
    if (/^.+ 선생님 보강$/.test(body)) return undefined;
    const diff = /^(.+?) 선생님 /.exec(body);
    return diff ? sourceKey('변경', diff[1]) : undefined;
  }
  if (!/^\d{1,2}교시 · /.test(l)) return undefined;
  const sub = / · ([^·]+?) 선생님 수업 보강$/.exec(l);
  if (sub) return sourceKey('보강', sub[1]);
  if (/ · (수업|.+ · )?보강$/.test(l)) return undefined;
  const me = recipient.trim();
  if (!me) return undefined;
  if (/수업 → .+ 선생님이 보강$/.test(l)) return sourceKey('보강', me);
  if (/수업 (빠짐|들어감)$/.test(l) || / → /.test(l)) return sourceKey('변경', me);
  return undefined;
}

/**
 * 보강 줄의 수업 자리('6|2|3' = 6교시 2학년 3반. 결강 선생님을 알든 모르든). 보강 줄이 아니거나 반이 없으면 undefined.
 *  보강 선생님: '6교시 · 2학년 3반 · 보강'·'6교시 · 2학년 3반 · 김○○ 선생님 수업 보강' / 담임: '2학년 3반 6교시 · … 선생님 보강'
 */
function coverSlot(line: string): string | undefined {
  const l = line.trim();
  const me = /^(\d{1,2})교시 · (\d)학년 (\d{1,2})반 · (?:.+ 선생님 수업 )?보강$/.exec(l);
  if (me) return `${me[1]}|${me[2]}|${me[3]}`;
  const hr = /^(\d)학년 (\d{1,2})반 (\d{1,2})교시 · .+ 선생님 보강$/.exec(l);
  return hr ? `${hr[3]}|${hr[1]}|${hr[2]}` : undefined;
}

/** 이번 엑셀에 결강 선생님까지 적힌 보강의 수업 자리('날짜|교시|학년|반', R2C-2) */
export function knownCoverSlots(changes: IChange[]): string[] {
  return changes.filter((c) => c.kind === 'cover' && !!c.other && !!c.grade).map((c) => `${c.date}|${c.period}|${c.grade}|${c.cls}`);
}

/** 결강 선생님을 모르는 채 적은 옛 보강 줄인데 같은 수업의 보강이 이번 엑셀에 결강 선생님까지 적혀 있음(이름을 고쳐 다시 올림): 새 줄로 바뀐 것 */
function isFixedCover(line: string, recipient: string, slots: string[]): boolean {
  const slot = coverSlot(line);
  return !!slot && slots.indexOf(slot) >= 0 && !lineSource(line, recipient);
}

const linePeriod = (line: string): number => {
  const p = /(\d{1,2})교시/.exec(line);
  return p ? Number(p[1]) : 99;
};

/** 줄에 적힌 반(학년*100+반): '1학년 2반', '105 국어' */
function lineClasses(line: string): number[] {
  const out: number[] = [];
  const push = (g: number, c: number): void => {
    if (c >= 1 && out.indexOf(g * 100 + c) < 0) out.push(g * 100 + c);
  };
  [/([123])학년 (\d{1,2})반/g, /(?:^|[\s·→])([123])(\d{2})(?=\s)/g].forEach((re) => {
    for (let m = re.exec(line); m; m = re.exec(line)) push(Number(m[1]), Number(m[2]));
  });
  return out;
}

/** 이미 걸린 알림(remindQueue의 IQueued와 같은 모양) */
export interface IPrevRemind {
  lines: string[];
  message?: string;
  sender?: string;
  /** 받는 분 이름(Title) */
  name?: string;
}

/**
 * 옛 줄 + 새 줄 → 합친 줄(교시순). 같은 출처 키(그날의 '종류|선생님')의 옛 줄만 빼고(새 줄로 바뀜),
 * 출처가 다르거나 출처를 모르는 옛 줄은 그대로 둔다(3회차 I1: 모르면 덧붙이기만).
 * 다만 결강을 모르던 보강 줄은 같은 수업(그날 slots)이 결강 선생님까지 적혀 다시 오면 바뀐 것으로 본다(R2C-2).
 * replaced = 새 내용으로 바뀌어 빠진 옛 줄 수. 바뀐 것이 없으면 undefined.
 */
function mergedLines(prev: IPrevRemind, recipient: string, add: string[], keys: string[], slots: string[] = []): { lines: string[]; replaced: number } | undefined {
  let replaced = 0;
  const kept = prev.lines.filter((l) => {
    // R22C-2: 앞서 (취소)로 표시한 줄이 다시 들어오면 표시된 줄은 빼고 새 줄만
    if (add.indexOf(l) >= 0 || (isCancelledLine(l) && add.indexOf(uncancelled(l)) >= 0)) return false;
    const src = lineSource(l, prev.name || recipient);
    if ((src && keys.indexOf(src) >= 0) || isFixedCover(l, prev.name || recipient, slots)) {
      replaced++;
      return false;
    }
    return true;
  });
  const all = kept.concat(add.filter((l, i) => add.indexOf(l) === i));
  const lines = all
    .map((l, i) => ({ l, i }))
    .sort((a, b) => linePeriod(a.l) - linePeriod(b.l) || a.i - b.i)
    .map((x) => x.l);
  const same = lines.length === prev.lines.length && lines.every((l) => prev.lines.indexOf(l) >= 0);
  return same ? undefined : { lines, replaced };
}

function mergedFields(name: string, date: string, sender: string, prev: IPrevRemind, lines: string[], codes: number[], link?: string, shared?: boolean): Record<string, unknown> {
  const prevSender = (prev.sender || '').trim();
  const who = !prevSender || prevSender === sender ? sender : prevSender.split('·').indexOf(sender) >= 0 ? prevSender : `${prevSender}·${sender}`;
  const cls: number[] = [];
  lines.forEach((l) => lineClasses(l).forEach((c) => cls.indexOf(c) < 0 && cls.push(c)));
  codes.forEach((c) => cls.indexOf(c) < 0 && cls.push(c));
  const merged: INotice = { name, roles: [], byDate: { [date]: lines }, classes: { [date]: cls }, ...(shared ? { shared } : {}) };
  return { Title: `${name} ${date}`, Message: reminderHtml(merged, date, who, link), Sender: who };
}

/**
 * 같은 선생님·같은 날 이미 걸린 당일 알림에 새 변경을 합친다(1회차 C2, 2회차 C1, 3회차 I1).
 * 이번 엑셀과 같은 출처 키(날짜·종류·출처 선생님)의 옛 줄은 새 줄로 바꾸고, 나머지 줄은 그대로 둔다.
 * 바뀌는 것이 없으면(같은 엑셀을 다시 올림) undefined → 고치지 않음.
 * @param prev 기존 알림: 줄(noticeLines)·원래 메시지·보낸 사람·받는 분 이름
 * @param sources changeSources()의 '날짜|종류|선생님' 목록
 */
export function mergeRemindFields(
  n: INotice,
  email: string,
  date: string,
  sender: string,
  prev: IPrevRemind,
  link?: string,
  sources: string[] = []
): Record<string, unknown> | undefined {
  const m = mergedLines(prev, n.name, n.byDate[date] || [], sourcesOn(sources, date));
  if (!m) return undefined;
  return mergedFields(n.name, date, sender, prev, m.lines, (n.classes || {})[date] || [], link);
}

/** 예약 알림 목록에서 읽은 줄(IQueued) 중 계획에 쓰는 것 */
export interface IQueuedRemind extends IPrevRemind {
  id: string;
  email: string;
  date: string;
  /** 흐름이 3번 실패해 멈춤: 고쳐 써도 다시 가지 않으므로 합치지 않고 새로 건다 */
  gaveUp?: boolean;
  /** 이미 보낸 알림(7:20 뒤 오늘 항목). 내용만 고치고 보냄 상태는 그대로 */
  sent?: boolean;
}

/** 당일 알림 하나를 가리키는 열쇠(받는 분 메일 소문자|날짜). planReminders의 prune.only와 같은 모양(R19C-2) */
export const remindKey = (email: string, d: string): string => `${email.toLowerCase()}|${d}`;

export interface IRemindPlan {
  /** quiet = 7:20 뒤 오늘 항목: 보냄 = 예·보낸 시각 = '보내지 않음'으로 적어 다시 보내지 않고 '오늘 한눈에'에만 보인다 */
  add: { notice: INotice; email: string; date: string; fields: Record<string, unknown>; quiet?: boolean }[];
  /** pruned = 이번 엑셀에서 빠진 분의 알림에서 빠진 수업만 덜어 내는 고치기(R19C-2: 실패하면 다시 걸기가 이 열쇠로 다시 함) */
  /**
   * dropped = 받는 분(이번 채팅을 받는 분)의 아직 안 간 알림에서 어떤 수업 변경의 줄이 그분 몫에서 빠짐(통째로, 또는 보충 둘 중 하나처럼 일부.
   * 앞서 보낸 채팅으로 안내받은 그 수업이 취소됨). 'only' = 빠지기만 함(확인 창·결과 막대는 덜어 낸 알림처럼 이름·날짜로, '바꿉니다'·'고쳤습니다'에는 세지 않음),
   * 'more' = 다른 줄도 바뀌거나 더해짐(이름·날짜와 '바꿉니다' 둘 다)
   */
  update: { id: string; name: string; email: string; date: string; fields: Record<string, unknown>; pruned?: boolean; dropped?: 'only' | 'more' }[];
  /** 이번 엑셀에서 빠져 줄이 하나도 안 남는 알림 */
  remove: { id: string; name: string; email: string; date: string }[];
  /** 이미 같은 내용으로 걸려 있는 알림 수 */
  same: number;
  /** 새 내용으로 바뀌어 빠지는 예전 줄 수(3회차 C7). 덜어 내기(remove·update pruned)로 빠지는 줄도 셈 */
  replaced: number;
  /** replaced 가운데 덜어 내기(받는 분 알림에서 빠지는 수업 변경 줄 포함)로 빠지는 줄 수(확인 창은 '바꿉니다'와 나눠 이름으로 보인다) */
  pruneReplaced?: number;
  /**
   * 오늘 수업이 이번 엑셀에서 빠졌는데 그 오늘 알림이 이미 감(7:20 뒤 quiet 날짜의 보냄 = 예 줄, R21C-1). 그분은 오늘 알림이나 앞서 보낸
   * 채팅으로 빠진 수업을 이미 안내받았고 이번 채팅(다른 날 것을 받더라도)에는 그 수업이 적히지 않으므로, 지우지 않고(보낸 기록을 남김)
   * '그분께 직접 알려 주세요'로 알린다(R22C-1).
   *  - message: 빠진 줄에만 (취소) 표시를 붙인 새 메시지(R22C-2: '오늘 한눈에'가 빠진 수업을 그대로 보이지 않게). 보냄·보낸 시각은 그대로 두고
   *    메시지만 고친다. 고칠 것이 없거나(이미 표시) 줄 모양을 찾지 못하면 없음(알리기만)
   *  - dayGone: 이번 엑셀에 오늘 날짜가 아예 없음(R22F-1). 그날 것이 취소됐는지 다른 날 엑셀만 올렸는지 알 수 없어 표시하지 않고 알리기만
   *  - otherDay: dayGone인데 고친 엑셀이라는 근거가 없음(R23C-1: 올리기 전 목록에 그 출처의 이번 엑셀 날짜 알림이 없음 = 앞 엑셀이 오늘과
   *    이번 날짜를 함께 담지 않았음). 여러 날 결강 중 다음 날 엑셀만 올리는 평소 작업이라 경고가 아닌 참고로 알린다
   *  - srcGone: 오늘 날짜는 이번 엑셀에 있는데 이 알림 줄의 출처(시간표가 바뀐 선생님, '변경|이름')가 이번 엑셀 어느 날에도 없음
   *    (R23F-1: 그 변경이 취소됐거나 다른 엑셀로 나눠 올림). 수업변경 시간표만(R24C-1: 보강수업 현황은 결강 한 분에 파일 하나라 다른
   *    결강이 없는 것이 평소 모습). 표시하지 않고 참고로 알리기만
   *  - (표시 없음·이번 채팅을 받는 분) 7:20 뒤 이미 간 오늘 알림을 이번 엑셀대로 고치는데 어떤 수업 변경의 줄이 그분 몫에서 빠짐(R25: 수업변경
   *    시간표에서 그 선생님 블록의 그날이 학기 시간표로 돌아감 등). 내용 고치기(update)는 그대로 하고, 이번 채팅에 그 수업이 적히지 않으니 알리기만
   */
  sentPruned: { id: string; name: string; email: string; date: string; message?: string; dayGone?: boolean; otherDay?: boolean; srcGone?: string[] }[];
}

/**
 * 당일 알림 계획(2회차 C1, 3회차 I1·C3): 새로 걸 것 / 고칠 것 / 지울 것 / 그대로인 것.
 * @param items 이번에 걸 알림(받는 분·날짜들)
 * @param queued 이미 걸린 수업 변경 알림(quiet 날짜는 이미 보낸 것도)
 * @param sources changeSources()의 '날짜|종류|선생님' 목록. 같은 키의 옛 줄만 바꾼다(수업변경 시간표는 블록 선생님의 그 주 모든 날, R25)
 * @param prune 이번 엑셀에 다시 없는 분의 같은 출처 옛 줄도 지울지(처음 보낼 때만. dates 날짜(화면은 coveredDates: 수업변경 시간표면 그 주),
 *   protect 이메일은 빼고).
 *   only를 주면 그 열쇠(remindKey)의 알림만(R19C-2: '못 건 알림 다시 걸기'가 덜어 내기에 실패한 알림만 다시 읽어 다시 함).
 *   sentDates = 이번 엑셀에 없는 quiet 날짜(7:20 뒤 오늘, R22F-1): 그날의 이미 간 줄만, 이번 엑셀의 출처(종류·선생님)가 어느 날이든 같으면
 *   sentPruned(dayGone)로 알린다. 아직 안 간 줄은 예전처럼 '이 엑셀에 없는 날 예전 알림'(staleReminders)이 알린다.
 *   처음 보낼 때(only 없음) quiet 날짜가 이번 엑셀에 있으면, 출처가 이번 엑셀에 통째로 없는 이미 간 줄도 sentPruned(srcGone)로 알린다(R23F-1,
 *   수업변경 시간표 줄만 R24C-1). 아직 안 간 그런 줄은 goneSourceReminders가 참고로 알린다
 * @param quiet 다시 보내지 않을 날짜(7:20 뒤 오늘): 있던 항목은 내용만 고치고, 없으면 보냄 = 예로 새로 적는다
 */
export function planReminders(o: {
  items: { notice: INotice; email: string; dates: string[] }[];
  queued: IQueuedRemind[];
  sources: string[];
  sender: string;
  link?: string;
  prune?: { dates: string[]; protect: string[]; only?: string[]; sentDates?: string[]; present?: { notice: INotice; email: string }[] };
  quiet?: string[];
  /** knownCoverSlots(): 결강 선생님을 모른 채 걸었던 같은 수업의 옛 보강 줄을 새 줄로 바꾼다(R2C-2) */
  slots?: string[];
}): IRemindPlan {
  const key = remindKey;
  const quiet = o.quiet || [];
  const have: { [k: string]: IQueuedRemind } = {};
  o.queued.forEach((x) => {
    const k = key(x.email, x.date);
    if (x.gaveUp || (x.sent && quiet.indexOf(x.date) < 0)) return;
    // 같은 사람·같은 날 줄이 둘이면 안 간 것을 고친다
    if (!have[k] || (have[k].sent && !x.sent)) have[k] = x;
  });
  const plan: IRemindPlan = { add: [], update: [], remove: [], same: 0, replaced: 0, pruneReplaced: 0, sentPruned: [] };
  const touched: { [k: string]: boolean } = {};
  /** 이번 채팅을 받는 분의 이미 간 오늘 알림에서 수업 변경의 줄이 빠진 것(아래 덜어 내기 뒤 sentPruned에 더함) */
  const sentTouched: IRemindPlan['sentPruned'] = [];
  for (const it of o.items) {
    for (const d of it.dates) {
      const k = key(it.email, d);
      touched[k] = true;
      const cur = have[k];
      if (!cur) {
        const fields = remindFields(it.notice, it.email, d, o.sender, o.link);
        if (quiet.indexOf(d) >= 0) plan.add.push({ notice: it.notice, email: it.email, date: d, fields: { ...fields, Sent: true, SentAt: QUIET_SENT_AT }, quiet: true });
        else plan.add.push({ notice: it.notice, email: it.email, date: d, fields });
        continue;
      }
      const keys = sourcesOn(o.sources, d);
      const slots = sourcesOn(o.slots || [], d);
      const m = mergedLines(cur, it.notice.name, it.notice.byDate[d] || [], keys, slots);
      if (m) {
        plan.replaced += m.replaced;
        // 아직 안 간 알림에서 이번 엑셀 출처(수업 변경·보강)의 줄이 이 분 몫에서 빠짐(통째로든 보충 둘 중 하나처럼 일부든): 이번 채팅에는 그 취소가
        // 적히지 않으니 덜어 낸 알림처럼 이름·날짜로 알린다(쓰기는 내용 고치기 그대로). 빠지는 줄은 '바꿉니다' 수에서 뺀다
        const cut = droppedLineCount(cur, it.notice.name, it.notice.byDate[d] || [], keys, slots);
        let dropped: 'only' | 'more' | undefined;
        if (cut && !cur.sent) {
          plan.pruneReplaced = (plan.pruneReplaced || 0) + cut;
          dropped = m.replaced > cut || m.lines.some((l) => cur.lines.indexOf(l) < 0) ? 'more' : 'only';
        }
        plan.update.push({
          id: cur.id,
          name: it.notice.name,
          email: it.email,
          date: d,
          fields: mergedFields(it.notice.name, d, o.sender, cur, m.lines, (it.notice.classes || {})[d] || [], o.link, it.notice.shared),
          ...(dropped ? { dropped } : {})
        });
        // 7:20 뒤 이미 간 오늘 알림인데 이번 엑셀 출처(수업 변경·보강)의 줄이 이 분 몫에서 빠짐: 이번 채팅에는 그 수업이 적히지
        // 않으니 직접 알리라고만 한다(쓰기는 위 내용 고치기 그대로, 표시 없음). 처음 보낼 때만(다시 걸기는 앞 결과를 이어 붙임)
        if (cur.sent && o.prune && !o.prune.only && cut) sentTouched.push({ id: cur.id, name: it.notice.name, email: it.email, date: d });
      } else plan.same++;
    }
  }
  if (o.prune && o.sources.length) {
    const protect = o.prune.protect.map((e) => e.toLowerCase());
    const sentDates = o.prune.sentDates || [];
    // R22F-1: 이번 엑셀에 없는 날은 날짜 없이 '종류|선생님'으로 견준다(staleReminders와 같은 방법)
    const anyDay: string[] = [];
    o.sources.forEach((s) => {
      const t = s.slice(s.indexOf('|') + 1);
      if (anyDay.indexOf(t) < 0) anyDay.push(t);
    });
    /**
     * R23C-1: 빠질 줄(gone)의 출처가 올리기 전 목록의 이번 엑셀 다른 날짜 알림(아직 안 간 줄)에도 있었는지 = 앞 엑셀이 오늘과 그날을 함께
     * 담았던 '고친 엑셀' 모양. 없으면 여러 날 결강 중 다음 날 엑셀만 처음 올린 것일 수 있다(오늘만 담던 엑셀을 고친 판은 다른 날이 없어
     * dayGone이 되지 않는다: 이번 엑셀의 다른 날에 같은 출처가 있어야 dayGone)
     */
    const spannedBefore = (gone: string[], recipient: string, day: string): boolean => {
      const src = gone.map((l) => lineSource(l, recipient)).filter((x): x is string => !!x);
      return o.queued.some(
        (x) => !x.gaveUp && !x.sent && x.date !== day && o.prune!.dates.indexOf(x.date) >= 0 && x.lines.some((l) => src.indexOf(lineSource(l, x.name || '') || '') >= 0)
      );
    };
    /**
     * 이번 엑셀의 그분·그날 줄(받는 분 전원: 수업이 빠지기만 하는 원래 선생님처럼 당일 알림 대상이 아닌 분도). 예전 알림에 그대로 있는 줄은
     * 이번 엑셀에도 맞는 변경이라 덜어 내지도 (취소)로 표시하지도 않는다(앞 판에서 '들어감'도 있던 분이 '빠짐'만 남은 날 등)
     */
    const stillOf = (email: string, date: string): string[] => {
      const out: string[] = [];
      (o.prune!.present || [])
        .filter((x) => x.email.toLowerCase() === email.toLowerCase())
        .forEach((x) => (x.notice.byDate[date] || []).forEach((l) => out.indexOf(l) < 0 && out.push(l)));
      return out;
    };
    Object.keys(have).forEach((k) => {
      const q = have[k];
      const inDates = o.prune!.dates.indexOf(q.date) >= 0;
      const dayGone = !inDates && !!q.sent && sentDates.indexOf(q.date) >= 0;
      if (touched[k] || (!inDates && !dayGone) || protect.indexOf(q.email.toLowerCase()) >= 0) return;
      if (o.prune!.only && o.prune!.only.indexOf(k) < 0) return;
      // 이미 간 줄은 앞서 붙인 (취소) 표시를 떼고 견준다(같은 엑셀을 다시 올려도 같은 분을 다시 알림, 표시는 한 번만)
      const base = q.sent ? { ...q, lines: q.lines.map(uncancelled) } : q;
      const still = dayGone ? [] : stillOf(q.email, q.date).filter((l) => base.lines.indexOf(l) >= 0);
      const m = mergedLines(base, q.name || '', still, dayGone ? anyDay : sourcesOn(o.sources, q.date), sourcesOn(o.slots || [], q.date));
      if (!m) return;
      const name = q.name || q.email;
      // R21C-1: 이미 간 오늘 알림(흐름이 보냄·앱이 조용히 적음 모두)은 지우지 않는다. 빠진 수업은 그분께 직접 알려야 한다.
      // R22C-2: 다만 빠진 줄에는 (취소) 표시를 붙여 메시지만 고친다(보냄 = 예·보낸 시각은 그대로라 흐름이 다시 보내지 않음).
      // R22F-1: 오늘 날짜가 엑셀에 아예 없으면 취소인지 알 수 없어 표시하지 않고 알리기만
      if (q.sent) {
        const gone = base.lines.filter((l) => m.lines.indexOf(l) < 0);
        const message = dayGone ? undefined : cancelMarkedHtml(q.message, gone);
        // R23C-1: 고친 엑셀이라는 근거(앞 엑셀이 오늘과 이번 엑셀 날짜를 함께 담음)가 없으면 다른 날 엑셀만 올린 평소 작업일 수 있어 참고로
        const otherDay = dayGone && !spannedBefore(gone, q.name || '', q.date);
        plan.sentPruned.push({ id: q.id, name, email: q.email, date: q.date, ...(message ? { message } : {}), ...(dayGone ? { dayGone } : {}), ...(otherDay ? { otherDay } : {}) });
        return;
      }
      plan.replaced += m.replaced;
      plan.pruneReplaced = (plan.pruneReplaced || 0) + m.replaced;
      if (!m.lines.length) plan.remove.push({ id: q.id, name, email: q.email, date: q.date });
      else plan.update.push({ id: q.id, name, email: q.email, date: q.date, fields: mergedFields(name, q.date, o.sender, q, m.lines, [], o.link), pruned: true });
    });
    // R23F-1: 오늘(quiet) 날짜는 이번 엑셀에 있는데 이미 간 줄의 출처가 이번 엑셀에 통째로 없음(그 변경 취소, 또는 다른 엑셀로 나눠 올림).
    // R24C-1: 수업변경 시간표 줄만(goneSourceKeys). 보강수업 현황은 결강 한 분에 파일 하나라 다른 결강이 없는 것이 평소 모습.
    // 가릴 수 없어 지우거나 고치거나 표시하지 않고 알리기만(쓰기 없음). 이번 채팅을 받는 분(touched)도 이번 채팅에는 그 수업이 적히지 않는다.
    // 다시 걸기(only)는 다시 하지 않는다(앞 결과의 줄을 이어 붙임). 위에서 이미 알린 줄은 한 번만
    if (!o.prune.only) {
      sentTouched.forEach((x) => plan.sentPruned.push(x));
      Object.keys(have).forEach((k) => {
        const q = have[k];
        if (!q.sent || quiet.indexOf(q.date) < 0 || o.prune!.dates.indexOf(q.date) < 0 || protect.indexOf(q.email.toLowerCase()) >= 0) return;
        if (plan.sentPruned.some((x) => key(x.email, x.date) === k)) return;
        const from = goneSourceKeys(q.lines, q.name || '', o.sources);
        if (from.length) plan.sentPruned.push({ id: q.id, name: q.name || q.email, email: q.email, date: q.date, srcGone: from });
      });
    }
  }
  return plan;
}

/**
 * '이번 엑셀에 없는 출처'를 세는 종류: 수업변경 시간표('변경')만(R24C-1). 보강수업 현황은 읽은 보강 시트 안의 결강 선생님
 * (보통 한 분, 표나 시트가 여럿이면 표마다)만 다루므로(parseCover·parseChangeWorkbook) 결강 선생님마다 파일이 따로 온다. 결강마다 따로 올리는 평소 작업에서 다른 결강이 이번 엑셀에
 * 없는 것은 늘 그런 것이라 취소의 근거가 아니다(그 결강의 취소는 같은 선생님 파일을 다시 올릴 때 덜어 내기·dayGone·stale이 다룬다)
 */
export const GONE_SOURCE_KIND = '변경';

/**
 * 받는 분 알림에서 이번 엑셀로 취소돼 빠지는 줄 수(수업변경 시간표 '변경|이름'·보강 엑셀 '보강|결강 선생님' 모두, 이번 엑셀 그날 출처(keys)의
 * 줄만: 같은 결강 선생님 파일이 고쳐져 보강 줄이 줄면 그 보강은 정말 없어진 것). 출처마다 '빠지는 옛 줄(새 줄에 글자 그대로 없음)'이
 * '새로 들어오는 줄(옛 줄에 없음)'보다 많은 만큼만 센다: 출처가 통째로 빠지면 그 출처의 옛 줄 전부, 보충·보강 둘 중 하나·같은 날 옮김의
 * '들어감'만 취소되면 그 줄, 교시만(또는 보강 선생님만) 바뀐 1↔1은 0('바꿉니다'). (취소) 표시 줄은 출처를 읽지 않으므로 세지 않는다.
 * 결강을 모르던 옛 보강 줄(slots)은 그분의 새 줄에 같은 수업의 보강이 없을 때만 센다(R2C-2)
 */
function droppedLineCount(prev: IPrevRemind, recipient: string, add: string[], keys: string[], slots: string[] = []): number {
  const who = prev.name || recipient;
  const left: { [src: string]: number } = {};
  const lost = prev.lines.filter((l) => add.indexOf(l) < 0 && isFixedCover(l, who, slots) && !add.some((x) => coverSlot(x) === coverSlot(l))).length;
  prev.lines.forEach((l) => {
    const src = add.indexOf(l) >= 0 ? undefined : lineSource(l, who);
    if (!src || keys.indexOf(src) < 0) return;
    left[src] = (left[src] || 0) + 1;
  });
  add.forEach((l, i) => {
    const src = add.indexOf(l) === i && prev.lines.indexOf(l) < 0 ? lineSource(l, who) : undefined;
    if (src && left[src]) left[src]--;
  });
  return Object.keys(left).reduce((n, k) => n + left[k], lost);
}

/**
 * 줄(lines) 가운데 출처('종류|이름')를 아는데 그 출처가 이번 엑셀(sources) 어느 날에도 없는 것의 출처 목록(R23F-1).
 * 수업변경 시간표 줄('변경|…')만, 이번 엑셀이 수업변경 시간표일 때만 센다(R24C-1, GONE_SOURCE_KIND). 보강 엑셀을 올렸다고 수업변경 엑셀에서 온
 * 줄을, 수업변경 엑셀을 올렸다고 보강 엑셀에서 온 줄을 '없음'으로 세지 않는다.
 * (취소) 표시가 붙은 줄은 출처를 읽지 않으므로(lineSource) 세지 않는다
 */
export function goneSourceKeys(lines: string[], recipient: string, sources: string[]): string[] {
  const anyDay = sources.map((s) => s.slice(s.indexOf('|') + 1));
  const kindOf = (s: string): string => s.split('|')[0];
  if (!anyDay.some((s) => kindOf(s) === GONE_SOURCE_KIND)) return [];
  const out: string[] = [];
  lines.forEach((l) => {
    const s = lineSource(l, recipient);
    if (!s || kindOf(s) !== GONE_SOURCE_KIND || anyDay.indexOf(s) >= 0 || out.indexOf(s) >= 0) return;
    out.push(s);
  });
  return out;
}

/** goneSourceKeys의 출처 목록 → '결강(선생C 선생님)'·'결강·수업 변경(선생C, 선생E 선생님)' */
export function goneSourceText(keys: string[]): string {
  const kinds: string[] = [];
  const names: string[] = [];
  keys.forEach((k) => {
    const i = k.indexOf('|');
    const kind = k.slice(0, i) === '변경' ? '수업 변경' : '결강';
    if (kinds.indexOf(kind) < 0) kinds.push(kind);
    const n = k.slice(i + 1);
    if (names.indexOf(n) < 0) names.push(n);
  });
  kinds.sort((a, b) => (a === '결강' ? -1 : b === '결강' ? 1 : 0));
  return `${kinds.join('·')}(${names.slice(0, 3).join(', ')}${names.length > 3 ? ' 등' : ''} 선생님)`;
}

/** goneSourceText의 앞 종류 부분만('결강'·'수업 변경'·'결강·수업 변경'): '그 결강이 취소됐으면' */
export const goneSourceKind = (keys: string[]): string => goneSourceText(keys).replace(/\(.*$/, '');

/**
 * 이 엑셀에 없는 날의 예전 알림(3회차 C2): 이번 엑셀의 출처(종류·선생님)에서 나온 줄이 있는 아직 안 간 알림 중
 * 엑셀에 없는 날짜(엑셀 날짜 앞뒤 days일 안)의 것. 자동으로 지우지 않고 확인창·결과에서 알리기만 한다.
 * weeks(수업변경 시간표의 블록)를 주면 그 주 날짜는 엑셀에 있는 날로 보고, 그 주 밖의 날은 세지 않는다(다른 주 파일이 건 맞는 알림).
 * 출처는 바뀐 칸의 선생님만(블록만 있는 선생님은 세지 않음)
 */
export function staleReminders(queued: IQueuedRemind[], changes: IChange[], days = 14, weeks?: IWeekCover[]): { id: string; name: string; email: string; date: string }[] {
  // 수업변경 시간표가 다루는 그 주 날은 이 엑셀에 있는 날이다(덜어 내기·goneSourceReminders가 다룸, 겹치지 않게)
  const dates = coveredDates(changes, weeks);
  if (!dates.length) return [];
  // 수업변경 주간 시간표는 그 주만 말한다: 그 주 밖의 날은 다른 주 파일의 몫이라 '이 엑셀에 없는 날'(빠진 것)로 세지 않는다
  const span = ([] as string[]).concat(...(weeks || []).map((w) => w.dates)).sort();
  const inSpan = (d: string): boolean => !span.length || (d >= span[0] && d <= span[span.length - 1]);
  const keys: string[] = [];
  changeSources(changes).forEach((s) => {
    const k = s.slice(s.indexOf('|') + 1);
    if (keys.indexOf(k) < 0) keys.push(k);
  });
  if (!keys.length) return [];
  const nums = dates.map(dayNum);
  return queued
    .filter((q) => !q.gaveUp && !q.sent && q.date && dates.indexOf(q.date) < 0 && inSpan(q.date))
    .filter((q) => nums.some((n) => Math.abs(n - dayNum(q.date)) <= days))
    .filter((q) =>
      q.lines.some((l) => {
        const s = lineSource(l, q.name || '');
        return !!s && keys.indexOf(s) >= 0;
      })
    )
    .map((q) => ({ id: q.id, name: q.name || q.email, email: q.email, date: q.date }));
}

/**
 * 이번 엑셀에 없는 수업변경 시간표 변경의 아직 안 간 예약 알림(R23F-1, R24C-1: 수업변경 시간표만): 이번 엑셀 날짜(from부터)의 알림인데 출처를
 * 아는 줄의 출처가 이번 엑셀 어느 날에도 없는 것(goneSourceKeys). 그 변경이 취소됐으면 그대로 두면 그날 아침 그 줄이 간다. 다른 엑셀로 나눠
 * 올렸을 수도 있어 자동으로 지우지 않고 확인 창·결과에서 참고로 알리기만 한다(이 엑셀에 없는 날은 staleReminders).
 * mixed = 그 알림에 다른 출처(또는 출처를 모르는) 줄도 함께 있음(R24U-2): 예약 목록의 지우기는 알림 한 건을 통째로 지워 그 줄도 가지 않으므로
 * '지워 주세요'로 안내하지 않는다. o.update = 이번 계획의 고치기(planReminders update): 이번 저장으로 바뀐 뒤의 줄로 견준다(같은 확인 창에
 * '덧붙입니다'와 그 알림을 '지워 주세요'가 함께 나오지 않게).
 * o.weeks = 수업변경 시간표의 블록: 그 주 날짜를 이번 엑셀 날짜로 보고(그날 다른 변경이 없어도), 블록이 있는 선생님은 '없음'으로 세지 않는다
 */
export function goneSourceReminders(
  queued: IQueuedRemind[],
  changes: IChange[],
  from: string,
  o: { weeks?: IWeekCover[]; update?: { id: string; pruned?: boolean }[] } = {}
): { id: string; name: string; email: string; date: string; from: string[]; mixed?: boolean }[] {
  const dates = coveredDates(changes, o.weeks).filter((d) => d >= from);
  const sources = changeSources(changes, o.weeks);
  if (!dates.length || !sources.length) return [];
  const out: { id: string; name: string; email: string; date: string; from: string[]; mixed?: boolean }[] = [];
  queued
    .filter((q) => !q.gaveUp && !q.sent && dates.indexOf(q.date) >= 0)
    .forEach((q) => {
      const keys = goneSourceKeys(q.lines, q.name || '', sources);
      if (!keys.length) return;
      // R25: 이번 계획을 쓴 뒤의 줄로 견준다. 받는 분 갈래(덜어 내기 아님)는 이번 엑셀 줄을 더하므로 늘 함께 적힘,
      // 덜어 내기는 그날 이번 엑셀 출처 줄을 뺀 나머지(planReminders와 같은 계산)
      const u = (o.update || []).find((x) => x.id === q.id);
      if (u && !u.pruned) {
        out.push({ id: q.id, name: q.name || q.email, email: q.email, date: q.date, from: keys, mixed: true });
        return;
      }
      const after = u ? mergedLines(q, q.name || '', [], sourcesOn(sources, q.date)) : undefined;
      const mixed = (after ? after.lines : q.lines).some((l) => {
        const s = lineSource(l, q.name || '');
        return !s || keys.indexOf(s) < 0;
      });
      out.push({ id: q.id, name: q.name || q.email, email: q.email, date: q.date, from: keys, ...(mixed ? { mixed } : {}) });
    });
  return out;
}

/** 다른 엑셀로 나눠 올린 것이면 할 일이 아님(R23F-1 참고 줄 끝. remindQueue SPLIT_OK_MSG와 같은 글) */
export const SPLIT_OK_TEXT = '다른 엑셀로 나눠 올린 것이면 그대로 두셔도 됩니다.';

/**
 * goneSourceReminders 결과 글(확인 창·결과 막대): '이번 엑셀에 없는 수업 변경(…)이 적힌 예약 알림 n건(…)은 그날 아침 그대로 갑니다. …'.
 * 다른 수업 안내도 함께 적힌 알림(mixed, R24U-2)은 따로 묶어 지우지 말고 직접 알리라고 한다. 끝에 나눠 올린 것이면 그대로(R24C-1, 7:20 뒤 글과 같은 수위).
 * splitOk = false면 끝 문장을 뺀다(같은 창·막대에 7:20 뒤 글이 함께 있어 그 끝에 한 번만 나올 때)
 */
export function goneSourceRemindText(list: { name: string; date: string; from: string[]; mixed?: boolean }[], splitOk = true): string {
  const keysOf = (g: { from: string[] }[]): string[] => {
    const keys: string[] = [];
    g.forEach((x) => x.from.forEach((k) => keys.indexOf(k) < 0 && keys.push(k)));
    return keys;
  };
  const only = list.filter((x) => !x.mixed);
  const mixed = list.filter((x) => x.mixed);
  const parts: string[] = [];
  if (only.length) {
    const k = keysOf(only);
    parts.push(
      `이번 엑셀에 없는 ${goneSourceText(k)}이 적힌 예약 알림 ${only.length}건(${staleExamples(only)})은 그날 아침 그대로 갑니다. 그 ${goneSourceKind(k)}이 취소됐으면 '📬 예약된 당일 알림'에서 지워 주세요.`
    );
  }
  if (mixed.length) {
    const k = keysOf(mixed);
    parts.push(
      `이번 엑셀에 없는 ${goneSourceText(k)}이 다른 수업 안내와 함께 적힌 예약 알림 ${mixed.length}건(${staleExamples(mixed)})${only.length ? '도' : '은'} 그날 아침 그대로 갑니다. 지우면 그 알림의 다른 수업 안내도 가지 않으니, 그 ${goneSourceKind(k)}이 취소됐으면 지우지 말고 그분께 직접 알려 주세요.`
    );
  }
  if (parts.length && splitOk) parts.push(SPLIT_OK_TEXT);
  return parts.join(' ');
}

/** '12/10 박하나, 12/11 김철수' (셋까지, 더 있으면 ' 등') */
export function staleExamples(list: { name: string; date: string }[]): string {
  const ex = list.slice(0, 3).map((x) => {
    const d = parseKey(x.date);
    return `${d.getMonth() + 1}/${d.getDate()} ${x.name}`;
  });
  return ex.join(', ') + (list.length > 3 ? ' 등' : '');
}

/**
 * 끈 분 줄의 예시: 사람으로 묶어 분마다 한 번, 날짜는 그분 이름 앞에 모아서('12/8·12/10 담임J, 12/11 담임K'). 한 분이 여러 날이어도 다른 분
 * 이름이 '등' 뒤로 숨지 않게. 앞 max분까지, 더 있으면 ' 외 n명'
 */
export function personExamples(list: { name: string; date: string }[], max = 5): string {
  const by: { name: string; dates: string[] }[] = [];
  list.forEach((x) => {
    let p = by.find((b) => b.name === x.name);
    if (!p) by.push((p = { name: x.name, dates: [] }));
    if (p.dates.indexOf(x.date) < 0) p.dates.push(x.date);
  });
  const md = (k: string): string => {
    const d = parseKey(k);
    return `${d.getMonth() + 1}/${d.getDate()}`;
  };
  const ex = by.slice(0, max).map((p) => `${p.dates.slice().sort().map(md).join('·')} ${p.name}`);
  return ex.join(', ') + (by.length > max ? ` 외 ${by.length - max}명` : '');
}

/** personExamples의 사람 수 */
function personCount(list: { name: string }[]): number {
  return list.map((x) => x.name).filter((v, i, a) => a.indexOf(v) === i).length;
}

/** 아침 알림 전(7:20 전) 덜어 내기로 지울(지운) 알림·그 수업 줄만 뺄(뺀) 알림 한 건. removed = 알림을 통째로 지움 */
export interface IPrunedRemind {
  name: string;
  date: string;
  removed?: boolean;
}

/** 덜어 낸 알림의 받는 분은 앞서 보낸 채팅으로 그 변경을 이미 안내받았다(이번 채팅에는 빠진 수업이 적히지 않음, 7:20 뒤 글과 같은 할 일) */
export const PRUNED_TELL_TEXT = '앞서 보낸 채팅으로 그 변경을 안내받은 분께는 취소됐다고 직접 알려 주세요.';

/** 확인 창 끝(이미 걸린 알림의 줄을 지우거나 바꾸거나 (취소)로 표시할 때 한 번): 앞 판을 올리면 그 뒤에 더해지거나 고쳐진 변경이 알림에서 빠진다 */
export const PRUNE_LATEST_TEXT =
  "이번 엑셀이 가장 최근에 받은 것이 아니면 '취소'를 누르세요. 앞 판을 올리면 그 뒤에 더해지거나 고쳐진 수업 변경이 알림에서 빠지거나 예전 내용으로 돌아가고, 이미 간 오늘 알림에는 (취소)로 표시됩니다.";

/** 보강수업 현황의 PRUNE_LATEST_TEXT: 결강 선생님마다 파일이 따로 와 다른 결강 선생님 파일을 뒤에 받은 것은 상관없다 */
export function coverLatestText(absent: string): string {
  return `같은 결강 선생님(${absent} 선생님)의 보강 엑셀을 이것보다 나중에 받았으면 '취소'를 누르세요(다른 결강 선생님 파일과는 상관없습니다). ${PRUNE_LATEST_TEXT.slice(PRUNE_LATEST_TEXT.indexOf('앞 판을'))}`;
}

/**
 * 확인 창에 보일 계획 수(화면·시험이 같은 계산을 쓰게): already = '바꿉니다'·'덧붙입니다'로 셀 받는 분 고치기(덜어 내기·빠지기만 하는 고치기 뺌),
 * replaced = 그 가운데 바뀌는 예전 줄 수, pruned = 지우거나 그 수업 줄만 뺄 알림(이름·날짜. 받는 분 알림에서 수업 변경의 줄이 빠지는 것 포함)
 */
export function planConfirmCounts(plan: IRemindPlan): { already: number; replaced: number; pruned: IPrunedRemind[] } {
  const pruned: IPrunedRemind[] = plan.remove.map((x) => ({ name: x.name, date: x.date, removed: true }));
  plan.update
    .filter((u) => u.pruned || u.dropped)
    .forEach((u) => !pruned.some((x) => x.name === u.name && x.date === u.date) && pruned.push({ name: u.name, date: u.date }));
  return {
    already: plan.update.filter((u) => !u.pruned && u.dropped !== 'only').length,
    replaced: plan.replaced - (plan.pruneReplaced || 0),
    pruned
  };
}

/**
 * 덜어 내기 글(확인 창 done = false, 결과 막대 done = true): '이번 엑셀에서 빠진 수업 변경이 적힌 예약 알림 n건(12/10 선생A …)을 지우고,
 * m건(…)에서는 그 수업 줄만 뺍니다.' + 직접 알릴 할 일. 누구의 어느 날 알림인지 이름·날짜로(예전 줄을 '바꿉니다'와 나눔)
 */
export function prunedRemindText(list: IPrunedRemind[], done: boolean): string {
  const rm = list.filter((x) => x.removed);
  const cut = list.filter((x) => !x.removed);
  if (!list.length) return '';
  const head = '이번 엑셀에서 빠진 수업 변경이 적힌 예약 알림';
  let s: string;
  if (rm.length && cut.length)
    s = `${head} ${rm.length}건(${staleExamples(rm)})을 ${done ? '지웠고' : '지우고'}, ${cut.length}건(${staleExamples(cut)})에서는 그 수업 줄만 ${done ? '뺐습니다' : '뺍니다'}.`;
  else if (rm.length) s = `${head} ${rm.length}건(${staleExamples(rm)})을 ${done ? '지웠습니다' : '지웁니다'}.`;
  else s = `${head} ${cut.length}건(${staleExamples(cut)})에서 그 수업 줄만 ${done ? '뺐습니다' : '뺍니다'}.`;
  return `${s} ${PRUNED_TELL_TEXT}`;
}

/**
 * 받는 사람에서 끈 분의 알림에 남은 취소된 수업(쓰기 없음, 알리기만). from = 그 알림에서 이번 엑셀로 취소된 수업 변경의 출처('종류|이름'),
 * sent = 7:20 뒤 이미 간 오늘 알림, only = 그 줄을 빼면 남는 줄이 없음(지워도 잃을 것이 없음).
 * changed = 켰으면 그 알림이 취소 말고도 바뀌었을 것(교시가 바뀌거나 줄이 더해짐). 그 가운데 keep = 예전 줄에 이번 엑셀과 맞는 줄도 남음
 * (지우면 맞는 안내도 가지 않음), addOnly = 예전 줄은 모두 맞고 이번 엑셀의 줄이 더해지기만 함(알림은 그대로 둠).
 * added = 이번 엑셀에 그분 수업 변경이 있는데 그날 알림이 없음(id는 '+받는 분|날짜'). told = 그 가운데 앞서 이 앱으로 그분 수업 변경이
 * 안내된 근거가 이미 읽은 예약 목록에 있음(당일 알림 대상이면 그분 알림이 다른 날에, 원래 선생님만이면 그분 이름의 줄이 어느 알림에)
 */
export interface IProtectGone {
  id: string;
  name: string;
  email: string;
  date: string;
  from: string[];
  sent?: boolean;
  only?: boolean;
  changed?: boolean;
  keep?: boolean;
  addOnly?: boolean;
  added?: boolean;
  told?: boolean;
  /** added인 분이 원래 선생님만(당일 알림 대상 아님): 켜고 보내도 채팅만 감 */
  chatOnly?: boolean;
}

/**
 * 받는 사람에서 끈 분(planReminders prune.protect: 이번 엑셀 줄을 그분께 걸지 않음)의 알림 가운데, 이번 엑셀 그날 출처(sources, 화면과 같은
 * 값)의 줄인데 그분 몫의 이번 엑셀 줄(notice.byDate)에는 그 출처가 하나도 없는 것(from) = 이번 엑셀에서 취소된 수업이 그대로 남아 감.
 * 켰으면 그 알림이 달리 바뀌었을 것(changed: 교시가 바뀜·줄이 더해짐·같은 분의 다른 줄이 빠짐)과, 당일 알림 대상(변경·담임)인 끈 분께 이번
 * 엑셀 수업 변경이 있는데 그날 알림이 없는 날(added)도 모은다. 그날은 채팅도 알림도 가지 않는다는 것이 늘 맞고(놓치지 않는 쪽), 앞서 이 앱으로
 * 이번 엑셀과 같은 출처의 수업 변경이 안내된 근거가 이미 읽은 목록에 있으면 told(직접 알릴 할 일), 없으면(처음부터 끈 담임 묶음, 다른 결강
 * 파일·다른 주 판으로만 알림이 걸린 분 등) 사실 안내만. 그날 그분 알림이 있어도 이번 엑셀 출처 줄이 하나도 없으면(다른 결강 파일의 보강 알림 등)
 * 이번 엑셀과 상관없는 알림이라 '알림 없는 날'과 같게 본다. 덜어 내기는 끈 분의 알림을
 * 건드리지 않으므로(쓰기를 늘리지 않음) 확인 창·결과 막대에서 알리기만 한다. dates = 덜어 내기 날짜(화면은 coveredDates, 오늘부터), quiet = 7:20 뒤 오늘(이미 간 오늘 알림도 봄)
 */
export function protectedGoneReminders(
  queued: IQueuedRemind[],
  items: { notice: INotice; email: string }[],
  sources: string[],
  dates: string[],
  quiet: string[] = []
): IProtectGone[] {
  const out: IProtectGone[] = [];
  if (!sources.length || !items.length) return out;
  /** 그날 그분 알림이지만 이번 엑셀 출처 줄이 없는 것(id) */
  const foreign: string[] = [];
  const remindRole = (n: INotice): boolean => n.roles.indexOf('changed') >= 0 || n.roles.indexOf('homeroom') >= 0;
  queued.forEach((q) => {
    if (q.gaveUp || dates.indexOf(q.date) < 0 || (q.sent && quiet.indexOf(q.date) < 0)) return;
    const mine = items.filter((it) => it.email.toLowerCase() === q.email.toLowerCase());
    if (!mine.length || out.some((x) => x.id === q.id)) return;
    const who = q.name || mine[0].notice.name;
    const keys = sourcesOn(sources, q.date);
    // 이번 엑셀 그날 출처의 줄이 하나도 없는 알림(다른 결강 파일의 보강 알림 등)은 이번 엑셀과 상관없음: 아래 '알림 없는 날'로 본다
    if (!q.lines.some((l) => keys.indexOf(lineSource(l, who) || '') >= 0)) {
      foreign.push(q.id);
      return;
    }
    const now: string[] = [];
    const lines: string[] = [];
    mine.forEach((it) =>
      (it.notice.byDate[q.date] || []).forEach((l) => {
        now.push(lineSource(l, who) || '');
        // 켰을 때 그분께 걸릴 줄: 당일 알림 대상(변경·담임)이면 이번 엑셀 줄 전부, 아니면(원래 선생님만) 예전 알림에 그대로 있는 줄만(덜어 내기와 같음)
        if (lines.indexOf(l) < 0 && (remindRole(it.notice) || q.lines.indexOf(l) >= 0)) lines.push(l);
      })
    );
    const from: string[] = [];
    q.lines.forEach((l) => {
      const src = lineSource(l, who);
      if (!src || keys.indexOf(src) < 0 || now.indexOf(src) >= 0 || from.indexOf(src) >= 0) return;
      from.push(src);
    });
    const m = mergedLines(q, who, lines, keys);
    const changed =
      !!m && (m.lines.some((l) => q.lines.indexOf(l) < 0) || q.lines.some((l) => m.lines.indexOf(l) < 0 && from.indexOf(lineSource(l, who) || '') < 0));
    if (!from.length && !changed) return;
    const only = !!from.length && q.lines.every((l) => from.indexOf(lineSource(l, who) || '') >= 0);
    // 켰을 때 그대로 남을 예전 줄(이번 엑셀과 맞는 안내): 모두 남으면 더해지기만, 일부만 남으면 맞는 줄과 바뀐 줄이 섞임
    const kept = m ? q.lines.filter((l) => m.lines.indexOf(l) >= 0).length : q.lines.length;
    const addOnly = changed && kept === q.lines.length;
    const keep = changed && !addOnly && kept > 0;
    out.push({
      id: q.id,
      name: q.name || q.email,
      email: q.email,
      date: q.date,
      from,
      ...(q.sent ? { sent: true } : {}),
      ...(only ? { only } : {}),
      ...(changed ? { changed } : {}),
      ...(keep ? { keep } : {}),
      ...(addOnly ? { addOnly } : {})
    });
  });
  // 원래 선생님만인 분(당일 알림 대상 아님)의 빠짐이 그날 예약 목록 어느 알림(담임·보강 선생님 몫)에도 아직 없음 = 이번 판에서 새로 나오거나
  // 옮겨진 빠짐(같은 판을 다시 올리면 담임 알림에 그 줄이 있어 나오지 않는다). 그분 이름·교시·반이 같은 줄이 있으면 이미 알려진 빠짐으로 본다
  const outKnown = (name: string, line: string, d: string): boolean => {
    const p = linePeriod(line);
    const cls = lineClasses(line);
    return queued.some(
      (q) =>
        q.date === d &&
        q.lines.some((m) => {
          const src = lineSource(m, q.name || '');
          return (
            !!src &&
            src.slice(src.indexOf('|') + 1) === name.trim() &&
            linePeriod(m) === p &&
            (!cls.length || lineClasses(m).some((c) => cls.indexOf(c) >= 0))
          );
        })
    );
  };
  // 앞서 이 앱으로 그분 수업 변경이 안내된 근거(이미 읽은 목록만, 새로 읽지 않음, 흐름이 멈춘 알림은 뺌): 이번 엑셀 출처(sources)의 줄이 그분 알림에
  // 있거나(당일 알림 대상: 앞 판에서 켜서 받음), 그분 이름이 출처인 줄이 어느 알림에 있음(앞 판에서 그분 빠짐이 안내됨: 원래 선생님만이던 분이 이번
  // 판에서 변경이 돼도 같음). 출처는 날짜를 떼고 견준다: 보강(결강 파일 하나 = 결강 선생님 한 분)은 고친 판에서 결강 날이 통째로 옮겨질 수 있어
  // 날짜와 상관없이 같은 결강 선생님이면, 수업변경 주간 판은 같은 주의 같은 선생님이면. 이번 엑셀 날짜가 아닌 알림은 이번 엑셀 날짜 앞뒤 14일 안의
  // 아직 안 간 알림과 7:20 뒤 오늘 이미 간 알림(아래 evidence). 다른 결강 파일·다른 주 판으로 걸린 알림만 있는 분(일부러 끈 담임 묶음이 보강을 맡은 경우 등)과
  // 처음부터 끈 분은 근거가 없다. 다른 분 알림 속 그분 이름 줄 가운데 그분이 수업을 받는 줄(담임 알림의 '… 선생님 국어 들어옴'·'… 국어 → 수학')이
  // 하나라도 있으면 그때 그분은 당일 알림 대상이라 켰으면 자기 알림이 있었을 것이므로, 다른 분 알림의 이름 줄은 근거로 쓰지 않고 그분 자기 알림만
  // 본다(처음부터 일부러 끈 바뀐 선생님이 같은 주 판을 다시 올릴 때마다 '앞서 안내된 분'이 되지 않게. 교환은 빠짐 줄도 함께 있어 사람 단위로 본다)
  // 출처 키는 알림의 '주'에만 달려 있으므로 한 번만 만들어 둔다(학교 전체 주간 판은 출처가 교사 수 × 5일이라 알림마다 만들면 화면이 굳음)
  const coverKeys = new Set<string>();
  const weekKeys: { [week: number]: Set<string> } = {};
  const weekOf = (d: string): number => dayNum(d) - ((parseKey(d).getDay() + 6) % 7);
  sources.forEach((s) => {
    const i = s.indexOf('|');
    const key = s.slice(i + 1);
    if (key.indexOf('보강|') === 0) coverKeys.add(key);
    else if (key.indexOf('변경|') === 0) {
      const w = weekOf(s.slice(0, i));
      (weekKeys[w] = weekKeys[w] || new Set<string>()).add(key);
    }
  });
  const near = dates.map(dayNum);
  /**
   * 근거로 볼 수 있는 알림과 그 알림과 견줄 이번 엑셀 출처('종류|선생님')(보강은 날짜와 상관없이, 수업변경은 같은 주). 범위 밖(이번 엑셀 날짜가
   * 아니면서 이미 간 알림 — 7:20 뒤 오늘 이미 간 알림은 넣음 — 이나 앞뒤 14일 밖)·흐름이 멈춘 알림은 뺌. srcs = 받는 분 이름이 적힌 알림의 줄 출처.
   * 오늘 7:30에 간 알림도 그분께 앞서 안내한 것이고, 7:20 뒤 예약 목록 읽기는 오늘 간 알림도 돌려주므로(quiet) 근거로 넣는다: 넣지 않으면 같은 판을
   * 7:30 앞에 올리면 노랑, 뒤에 올리면 파랑으로 색이 뒤집힌다(오늘 결강을 다른 날로 미룬 보강 고친 판 등). 지난날 간 알림은 목록 읽기에 없다
   */
  const evidence = queued
    .filter(
      (q) =>
        !q.gaveUp &&
        (dates.indexOf(q.date) >= 0 ||
          (!(q.sent && quiet.indexOf(q.date) < 0) && near.some((n) => Math.abs(n - dayNum(q.date)) <= 14)))
    )
    .map((q) => {
      const wk = weekKeys[weekOf(q.date)];
      const who = q.name;
      return {
        q,
        has: (key: string): boolean => coverKeys.has(key) || (!!wk && wk.has(key)),
        srcs: who ? q.lines.map((m) => lineSource(m, who)) : undefined
      };
    });
  /** 담임 알림에서 그 줄의 선생님이 수업을 받는 줄('… 선생님 국어 들어옴', 같은 반 '… 선생님 국어 → 수학'). 보강 줄은 뺌 */
  const takesClass = (line: string): boolean => {
    const hr = /^\d학년 \d{1,2}반 \d{1,2}교시 · (.+)$/.exec(line.trim());
    return !!hr && !/ 선생님 보강$/.test(hr[1]) && / (들어옴|→ .+)$/.test(hr[1]);
  };
  /** 그분 자기 줄 가운데 수업을 받는 줄('… 수업 들어감', '105 국어 → 107 국어'. 결강으로 '수업 → … 선생님이 보강'은 뺌) */
  const ownGain = (line: string): boolean => / 수업 들어감$/.test(line) || (/ → /.test(line) && !/ 선생님이 보강$/.test(line));
  /** 반 수업이 아닌 선택과목 블록('2 B_국어')에 들어가는 줄: 담임 줄이 생기지 않는다 */
  const blockGain = (line: string): boolean => /\s[A-H]_\S+ 수업 들어감$/.test(line) || /→ \S+ [A-H]_\S+$/.test(line);
  const first = dates.slice().sort()[0];
  const toldOf = (it: { notice: INotice; email: string }): boolean => {
    const role = remindRole(it.notice);
    const em = it.email.toLowerCase();
    const nm = it.notice.name.trim();
    let own = false;
    let named = false;
    let gain = false;
    evidence.forEach(({ q, has, srcs }) => {
      const mine = q.email.toLowerCase() === em;
      q.lines.forEach((m, i) => {
        const src = srcs ? srcs[i] : lineSource(m, mine ? nm : '');
        if (!src || !has(src)) return;
        const byName = src.slice(src.indexOf('|') + 1) === nm;
        if (mine && (role || byName)) own = true;
        else if (byName) {
          named = true;
          if (takesClass(m)) gain = true;
        }
      });
    });
    // 이번 엑셀에서 그분이 수업을 받는데 그 줄이 목록에 남을 수 없는 경우도 수업을 받는 분으로 본다: 받는 날이 이미 지남(그날 담임 알림은 가서
    // 목록에 없음), 반이 아닌 선택과목 블록(담임 줄이 없음), 그분이 들어가는 반의 담임도 처음부터 끈 분(교환 상대가 그 반 담임 등: 그 담임 알림이
    // 목록에 하나도 없음. 앞 판에서 켜서 알림이 있는 담임을 이번에 끈 것이면 그 줄은 이번 판에서 새로 생긴 것이라 보지 않음). 그 담임이 그분 자신
    // (담임이 자기 반 수업을 가져오는 교환)이어도 같다: 그 '들어옴' 줄은 그분 자기 담임 알림에 들어갈 이번 엑셀 출처 줄인데, 여기 오면 own이
    // 거짓 = 그분 알림 가운데 이번 엑셀 출처 줄이 있는 것이 근거 범위에 없음. 그래서 그분 자신은 메일 단위로 보지 않는다(R36C-1: 다른 결강 파일의
    // 보강·다른 주 판처럼 이번 엑셀과 상관없는 그분 알림이 있어도, 그 알림 날짜가 지났든 아니든 같은 판단)
    if (named && !gain) {
      gain = Object.keys(it.notice.byDate).some((d) =>
        it.notice.byDate[d].some((l) => ownGain(l) && ((!!first && d < first) || blockGain(l)))
      );
      if (!gain)
        gain = items.some(
          (o) =>
            (o === it || !evidence.some((e) => e.q.email.toLowerCase() === o.email.toLowerCase())) &&
            Object.keys(o.notice.byDate).some((d) =>
              o.notice.byDate[d].some((l) => takesClass(l) && lineSource(l, o.notice.name) === `변경|${nm}`)
            )
        );
    }
    return own || (named && !gain);
  };
  // 그날 알림이 없는 수업 변경: 당일 알림 대상인 끈 분 모두(앞서 채팅만 받았거나 알림을 지운 분, 처음 끈 분, 그날 알림이 이번 엑셀과 상관없는 분도).
  // 그날 이 앱으로 이번 엑셀 수업 변경은 아무것도 가지 않는다.
  // 원래 선생님만인 끈 분은 새 빠짐만(위 outKnown)
  items.forEach((it) => {
    const role = remindRole(it.notice);
    const em = it.email.toLowerCase();
    const told = toldOf(it);
    Object.keys(it.notice.byDate)
      .filter((d) => dates.indexOf(d) >= 0 && (it.notice.byDate[d] || []).length)
      .sort()
      .forEach((d) => {
        const id = `+${remindKey(em, d)}`;
        // 그날 그분 알림을 위에서 이미 말했으면(취소 남음·바뀜) 한 번만
        if (out.some((x) => x.id === id || (x.email.toLowerCase() === em && x.date === d))) return;
        if (
          role
            ? queued.some((q) => !q.gaveUp && q.email.toLowerCase() === em && q.date === d && foreign.indexOf(q.id) < 0)
            : it.notice.byDate[d].every((l) => outKnown(it.notice.name, l, d))
        )
          return;
        out.push({ id, name: it.notice.name, email: it.email, date: d, from: [], added: true, ...(told ? { told } : {}), ...(role ? {} : { chatOnly: true }) });
      });
  });
  return out;
}

/** 알림 없는 날 줄(앞서 안내된 분·사실 안내)의 공통 말 */
const NO_REMIND = '채팅으로도 당일 알림으로도 받지 않습니다';

/**
 * protectedGoneReminders 결과 글(확인 창 confirm = true, 결과 막대). 갈래마다 한 줄(확인 창은 '• ' 줄, 결과 막대는 줄 바꿈):
 *  - 아직 안 간 알림이 이번 엑셀과 다름(changed): 예전 내용 그대로 그날 아침 감. 맞는 줄이 하나도 안 남음 → 지우고 직접 알리기,
 *    맞는 줄이 섞임(keep) → 지우지 말고 바뀐 수업만 직접 알리기, 줄이 더해지기만 함(addOnly) → 알림은 두고 더해진 수업만 직접 알리기
 *  - 취소만 남은 아직 안 간 알림: 그날 아침 그대로 감 → 그 줄만 있는 알림은 지우고 앞서 채팅으로 안내받은 분께 취소를 알리기,
 *    다른 수업 안내도 적힌 알림은 직접 알리기
 *  - 7:20 뒤 이미 간 오늘 알림: 직접 알리기
 *  - 수업 변경이 있는데 그날 알림이 없음(added): 앞서 이 앱으로 안내된 근거가 있는 분(told)은 따로 맨 앞 줄에 이름·날짜를 다 적고 직접
 *    알리기(결과 막대 노랑). 근거가 없는 분은 사실만(채팅도 당일 알림도 받지 않음) + 앞서 안내한 분이면 직접 알리기: 받지 않게 일부러
 *    끈 분(담임 묶음 등)에게도 늘 나오므로 맨 끝에 두고, 결과 막대를 노랑으로 올리지 않는다(tellWarns)
 * 이름은 사람으로 묶어 분마다 한 번(personExamples). 확인 창은 아직 안 간 갈래(근거 없는 added 뺌) 끝에 '직접 하는 대신 받는 사람에서 켜고 보내면
 * 맞춥니다'를 한 번 붙인다(그 갈래가 모두 원래 선생님만인 분이면 '채팅이 갑니다'). 판단은 '예약된 알림과 다름·알림 없음'이라(앞 판과 견줄 기록은 없음) 같은 판을 다시 올리면 같은 줄이 다시 나온다
 */
export function protectGoneLines(
  list: { name: string; date: string; from: string[]; sent?: boolean; only?: boolean; changed?: boolean; keep?: boolean; addOnly?: boolean; added?: boolean; told?: boolean; chatOnly?: boolean }[],
  confirm: boolean
): string[] {
  const keysOf = (g: { from: string[] }[]): string[] => {
    const keys: string[] = [];
    g.forEach((x) => x.from.forEach((k) => keys.indexOf(k) < 0 && keys.push(k)));
    return keys;
  };
  const ex = personExamples;
  const head = '받는 사람에서 끈 선생님';
  const differ = list.filter((x) => x.changed && !x.sent && !x.keep && !x.addOnly);
  const differKeep = list.filter((x) => x.changed && !x.sent && x.keep);
  const differAdd = list.filter((x) => x.changed && !x.sent && x.addOnly);
  const told = list.filter((x) => x.added && x.told && !x.changed);
  const added = list.filter((x) => x.added && !x.told && !x.changed);
  const wait = list.filter((x) => !x.changed && !x.added && !x.sent && x.from.length);
  const sent = list.filter((x) => x.sent && (x.changed || x.from.length));
  const out: string[] = [];
  // 앞서 이 앱으로 안내된 분의 알림 없는 날: 할 일이 있으니 맨 앞에, 이름을 줄이지 않고 다 적는다(외 n명에 묻히지 않게)
  if (told.length)
    out.push(
      `${head} ${personCount(told)}명(${ex(told, personCount(told))})은 앞서 이 앱으로 수업 변경이 안내된 분인데, 적힌 날의 이번 엑셀 수업 변경은 ${NO_REMIND}. 그분께 직접 알려 주세요.`
    );
  if (differ.length)
    out.push(
      `${head}의 예약 알림 ${differ.length}건(${ex(differ)})은 이번 엑셀과 달라 예전 내용 그대로 그날 아침 7시 30분에 갑니다. 그 알림을 '📬 예약된 당일 알림'에서 지우고 그분께 직접 알려 주세요.`
    );
  if (differKeep.length)
    out.push(
      `${head}의 예약 알림 ${differKeep.length}건(${ex(differKeep)})에는 이번 엑셀과 맞는 줄과 달라진 줄이 함께 적혀 예전 내용 그대로 그날 아침 7시 30분에 갑니다. 지우면 맞는 안내도 가지 않으니 알림은 두고, 바뀐 수업은 알림과 다르다고 그분께 직접 알려 주세요.`
    );
  if (differAdd.length)
    out.push(
      `${head}의 예약 알림 ${differAdd.length}건(${ex(differAdd)})은 맞지만 이번 엑셀에서 더해진 수업 변경이 빠진 채 갑니다. 알림은 그대로 두고 더해진 수업만 그분께 직접 알려 주세요.`
    );
  if (wait.length) {
    const what = goneSourceText(keysOf(wait));
    const only = wait.filter((x) => x.only);
    const mixed = wait.filter((x) => !x.only);
    const split = !!only.length && !!mixed.length;
    // 그 줄만 있는 알림은 지워도 잃을 것이 없지만, 앞서 채팅으로 그 변경을 안내받은 분은 취소를 따로 들어야 한다(켜고 보낼 때와 같은 할 일)
    const todo = !mixed.length
      ? "그 알림은 '📬 예약된 당일 알림'에서 지우고, 앞서 채팅으로 이 변경을 안내받은 분이면 취소됐다고 그분께 직접 알려 주세요(이미 알렸으면 지우기만 하시면 됩니다)."
      : !only.length
      ? '그 알림에는 다른 수업 안내도 적혀 있어 지우면 함께 가지 않으니, 필요하면 그분께 직접 알려 주세요.'
      : `그 줄만 있는 ${only.length}건(${ex(only)})은 '📬 예약된 당일 알림'에서 지우고 앞서 채팅으로 안내받은 분이면 취소됐다고 직접 알려 주시고, 다른 수업 안내도 적힌 ${
          mixed.length
        }건(${ex(mixed)})은 지우면 그 안내도 가지 않으니 그분께 직접 알려 주세요.`;
    // 나눠 쓸 때는 앞 목록에 이름을 적지 않는다(같은 분이 한 줄에 두 번 나오지 않게)
    out.push(`${head}의 예약 알림 ${wait.length}건${split ? '' : `(${ex(wait)})`}에는 이번 엑셀에서 취소된 ${what}이 남아 그날 아침 그대로 갑니다. ${todo}`);
  }
  // 켜고 보내면: 원래 선생님만인 분(당일 알림 대상 아님)뿐이면 켜도 채팅만 가고 맞출 알림이 없다
  const chatOnly = told.every((x) => x.chatOnly) && !differ.length && !differKeep.length && !differAdd.length && !wait.length;
  if (confirm && out.length)
    out[out.length - 1] += chatOnly
      ? ' 직접 하는 대신 받는 사람에서 켜고 보내면 그분께 이번 엑셀대로 채팅이 갑니다.'
      : ' 직접 하는 대신 받는 사람에서 켜고 보내면 그분 알림을 이번 엑셀대로 맞춥니다(그분께 채팅도 갑니다).';
  if (sent.length) {
    const keys = keysOf(sent);
    const why = sent.every((x) => !x.changed) ? `이번 엑셀에서 취소된 ${goneSourceText(keys)}이 적힌 채` : '이번 엑셀과 다른 내용으로';
    out.push(`${head}의 오늘 알림 ${sent.length}건(${ex(sent)})은 ${why} 이미 갔습니다. 그분께 직접 알려 주세요.`);
  }
  // 알림 없는 날: 사실만 알리고, 할 일은 앞서 안내한 분일 때만(받지 않게 일부러 끈 분이면 할 일 없음)
  if (added.length)
    out.push(
      `${head} ${personCount(added)}명(${ex(added)})은 이번 엑셀의 수업 변경을 ${NO_REMIND}. 앞서 채팅으로 수업 변경을 안내한 분이면 바뀐 내용을 그분께 직접 알려 주세요.`
    );
  return out;
}

/**
 * 결과 막대에서 '예약된 당일 알림 보기'를 붙일 끈 분 줄: 📬에서 지우라는 줄이 있으면 그 가운데 마지막, 없으면 알림이 있는 갈래 줄 가운데 마지막.
 * 알림 없는 날 줄(앞서 안내된 분·사실 안내)만 있으면 목록에서 할 일이 없어 붙이지 않는다(-1)
 */
export function protectGoneLinkAt(lines: string[]): number {
  for (let i = lines.length - 1; i >= 0; i--) if (lines[i].indexOf("'📬 예약된 당일 알림'") >= 0) return i;
  for (let i = lines.length - 1; i >= 0; i--) if (lines[i].indexOf(NO_REMIND) < 0) return i;
  return -1;
}

/**
 * 확인 창의 끈 분 몫(화면이 sendConfirmText에 그대로 펼쳐 넘김): 예약 목록을 못 읽었으면(unread) 끈 분 알림을 견주지 않고 끈 분이 있을 때만
 * 한 줄(protectUnread), 읽었으면 견준 결과(gone은 그때만 부름)
 */
export function confirmProtect(unread: boolean, offCount: number, gone: () => IProtectGone[]): { protectUnread: boolean; protectGone: IProtectGone[] } {
  return { protectUnread: unread && offCount > 0, protectGone: unread ? [] : gone() };
}

/** 확인 창에서 예약 목록을 읽지 못했고 받는 사람에서 끈 분이 있을 때(끈 분 알림을 견주지 못함) */
export const PROTECT_UNREAD_TEXT =
  '예약 목록을 읽지 못해 받는 사람에서 끈 분의 알림을 확인하지 못했습니다. 끈 분께 바뀐 수업이 있으면 직접 알려 주세요.';

/** protectGoneLines를 한 문단으로(시험·이어 붙이기에서 한 글로 볼 때) */
export function protectGoneText(
  list: { name: string; date: string; from: string[]; sent?: boolean; only?: boolean; changed?: boolean; keep?: boolean; addOnly?: boolean; added?: boolean; told?: boolean; chatOnly?: boolean }[],
  confirm: boolean
): string {
  return protectGoneLines(list, confirm).join(' ');
}

/**
 * 당일 알림 결과 한 줄(2회차 C1·C13: 바뀐 게 없으면 '0건 예약' 대신 '이미 같은 내용').
 * R21U-2: 된 것은 없고 실패·할 일 줄(못 건 알림·덜어 내기 실패·지우지 못함·남은 예전 알림)만 있으면 빈 글:
 * '예약할 당일 알림이 없습니다'(할 일 없음)로 시작해 뒤의 할 일을 놓치지 않게 첫 문장을 뺀다
 */
export function remindResultText(r: {
  ok: number;
  updated?: number;
  removed?: number;
  sentBefore?: number;
  same?: number;
  today?: number;
  pruneAlready?: number;
  failed?: unknown[];
  pruneFailed?: unknown[];
  notRemoved?: unknown[];
  stale?: unknown[];
  goneSrc?: unknown[];
  protectGone?: unknown[];
  pruned?: IPrunedRemind[];
}): string {
  const parts: string[] = [];
  if (r.ok) parts.push(`당일 알림 ${r.ok}건을 예약했습니다.`);
  if (r.updated) parts.push(`이미 걸린 알림 ${r.updated}건을 새 내용으로 고쳤습니다.`);
  // 덜어 내기로 지우거나 줄을 뺀 알림은 이름·날짜와 직접 알릴 할 일로(건수만 적지 않음). 화면이 pruned를 주면 removed 줄은 쓰지 않는다
  if (r.pruned && r.pruned.length) parts.push(prunedRemindText(r.pruned, true));
  else if (r.removed) parts.push(`이번 엑셀에서 빠진 알림 ${r.removed}건을 지웠습니다.`);
  if (r.sentBefore) parts.push(sentBeforeText(r.sentBefore));
  if (r.today) parts.push(`오늘 한눈에 '바뀐 수업' ${r.today}건을 새 내용으로 맞췄습니다(알림은 다시 가지 않습니다).`);
  if (r.same) parts.push(`이미 같은 내용으로 예약돼 있습니다 ${r.same}건.`);
  // 다시 걸기로 덜어 내려던 알림이 그사이 이미 고쳐져 있음(빈 결과로 말없이 끝나지 않게)
  if (r.pruneAlready) parts.push(`이번 엑셀에서 빠진 수업은 이미 덜어 내져 있습니다 ${r.pruneAlready}건.`);
  if (parts.length) return parts.join(' ');
  const todo = [r.failed, r.pruneFailed, r.notRemoved, r.stale, r.goneSrc, r.protectGone].some((x) => !!x && x.length > 0);
  return todo ? '' : '예약할 당일 알림이 없습니다.';
}

/** 지우려던 알림을 그사이 자동 보내기가 먼저 보냄: 옛 안내가 이미 갔으니 필요하면 받은 분께 알린다(R13C-1). 다시 걸기가 멈춰도 이어 보인다 */
export function sentBeforeText(n: number): string {
  return `이번 엑셀에서 빠진 알림 ${n}건은 그사이 자동 보내기가 이미 보내 지우지 못했습니다(받은 분께 바뀐 것을 알려 주세요).`;
}

/**
 * '못 건 알림 다시 걸기'의 덜어 내기 열쇠(only) 가운데 이번 계획(plan)에 들지 않은 것을 가린다(참고: 빈 결과로 말없이 끝나지 않게).
 *  - already: 아직 안 간 알림이 목록에 있는데 덜어 낼 것이 없음(그사이 고쳐짐)
 *  - gone: 덜어 낼 알림이 목록에 없음(그사이 갔거나 지워짐: 빠진 수업이 적힌 알림이 갔을 수 있어 직접 알려야 함)
 */
export function pruneRetryLeft(only: string[], queued: IQueuedRemind[], plan: IRemindPlan): { already: string[]; gone: string[] } {
  // R21C-1: 이미 간 오늘 알림(sentPruned)은 화면이 '그분께 직접 알려 주세요'로 바꿔 알린다('목록에 없음'으로 잘못 세지 않게)
  const inPlan = [...plan.update, ...plan.remove, ...plan.sentPruned].map((x) => remindKey(x.email, x.date));
  const out = { already: [] as string[], gone: [] as string[] };
  only.forEach((k) => {
    if (inPlan.indexOf(k) >= 0) return;
    const live = queued.some((q) => remindKey(q.email, q.date) === k && !q.sent && !q.gaveUp);
    (live ? out.already : out.gone).push(k);
  });
  return out;
}

/** 아침 알림 시각(7:30)에 가까우면(7:20부터) 오늘 알림은 걸지 않는다. at = '보내기'를 누른 시각(C18) */
export function todayTooLate(at: Date): boolean {
  return at.getHours() * 60 + at.getMinutes() >= 7 * 60 + 20;
}

/** 7:20이 지났으면 오늘 날짜(그날 아침 알림이 이미 갔을 수 있음, R21C-1), 아니면 undefined */
export function lateToday(at: Date): string | undefined {
  return todayTooLate(at) ? dateKey(at) : undefined;
}

/**
 * 수업 변경 안내 보내기 확인 문구: 첫 줄 = 하는 일, 아래 '• ' 줄 = 참고.
 * already = 이미 걸린 알림 중 고칠 것(바꾸거나 지울 것), replaced = 바뀌는 예전 줄 수,
 * appendOnly = 출처(결강 선생님)를 몰라 덧붙이기만 함, same = 이미 같은 내용으로 걸린 것,
 * stale = 이 엑셀에 없는 날의 예전 알림(3회차 C2),
 * sentPruned = 오늘 수업이 이번 엑셀에서 빠졌는데 오늘 알림이나 앞서 보낸 채팅으로 이미 안내받은 분(7:20 뒤, R21C-1).
 *   그분이 다른 날 수업 때문에 이번 채팅을 받더라도 그 채팅에는 빠진 오늘 수업이 적히지 않으니 직접 알려야 한다(R22C-1·R22U-2).
 *   dayGone = 이번 엑셀에 오늘 날짜가 아예 없음(R22F-1: 취소인지 알 수 없어 '취소됐으면'). otherDay = 고친 엑셀이라는 근거가 없음(R23C-1:
 *   다음 날 엑셀만 올린 것이면 그대로 둬도 된다고 덧붙임). srcGone = 이번 엑셀에 없는 수업 변경의 이미 간 줄(R23F-1, 수업변경 시간표만 R24C-1).
 * goneSrc = 이번 엑셀에 없는 수업변경 시간표 변경의 아직 안 간 예약 알림(R23F-1·R24C-1, goneSourceReminders: 그대로 가니 취소됐으면 지워 달라고,
 *   다른 수업 안내도 적힌 알림은 지우지 말고 직접 알려 달라고 R24U-2)
 * pruned = 덜어 내기로 지우거나 그 수업 줄만 뺄 알림(이름·날짜, '바꿉니다' 줄과 따로. already·replaced에는 넣지 않는다, planConfirmCounts) +
 *   직접 알릴 할 일
 * protectGone = 받는 사람에서 끈 분의 알림에 남은 취소된 수업·바뀌거나 새로 더해진 변경(protectedGoneReminders, 쓰기 없음).
 *   protectUnread = 예약 목록을 읽지 못해 끈 분 알림을 견주지 못함(protectGone 대신 한 줄: 모든 끈 분을 '알림 없음'으로 늘어놓지 않음)
 * 끝에 '가장 최근 엑셀이 아니면 취소'(PRUNE_LATEST_TEXT)를 한 번: 덜어 내기·받는 분 알림의 예전 줄 바꿈·이미 간 오늘 알림 (취소) 표시 가운데 하나라도 있으면.
 * 보강수업 현황(coverOf = 결강 선생님)은 결강 선생님마다 파일이 따로 오므로 같은 결강 선생님의 더 최근 파일만 견준다(coverLatestText)
 */
export function sendConfirmText(o: {
  n: number;
  attach: boolean;
  remindCount: number;
  already: number;
  replaced?: number;
  appendOnly?: boolean;
  same?: number;
  stale?: { name: string; date: string }[];
  sentPruned?: { name: string; message?: string; dayGone?: boolean; otherDay?: boolean; srcGone?: string[] }[];
  goneSrc?: { name: string; date: string; from: string[]; mixed?: boolean }[];
  pruned?: IPrunedRemind[];
  protectGone?: { name: string; date: string; from: string[]; sent?: boolean; only?: boolean; changed?: boolean; keep?: boolean; addOnly?: boolean; added?: boolean; told?: boolean }[];
  /** 예약 목록을 읽지 못해 끈 분 알림을 견주지 못함(끈 분 이름을 늘어놓지 않고 한 줄로) */
  protectUnread?: boolean;
  todaySkipped: boolean;
  /** 보강수업 현황이면 결강 선생님(그 선생님 파일끼리만 '가장 최근'을 견준다) */
  coverOf?: string;
}): string {
  const lines = [
    o.n
      ? `${o.n}명의 선생님께 1:1 채팅으로 수업 변경을 안내합니다${o.attach ? '(엑셀 파일 첨부)' : ''}. 보낸 채팅은 되돌릴 수 없습니다.`
      : '당일 알림만 예약합니다.'
  ];
  if (o.remindCount) lines.push(`• 변경 당일 아침 7시 30분에 ${o.remindCount}명께 다시 알림이 갑니다.`);
  if (o.already) {
    if (o.appendOnly) lines.push(`• 결강 선생님을 알 수 없어 이미 걸린 알림 ${o.already}건에 새 줄을 덧붙입니다.`);
    else if (o.replaced) lines.push(`• 예전 줄 ${o.replaced}개를 새 내용으로 바꿉니다. 다른 변경 줄은 그대로 둡니다.`);
    else lines.push(`• 이미 걸린 알림 ${o.already}건에 새 변경을 덧붙입니다.`);
  } else if (o.same) lines.push(`• 이미 같은 내용으로 예약돼 있는 알림 ${o.same}건은 그대로 둡니다.`);
  if (o.pruned && o.pruned.length) lines.push(`• ${prunedRemindText(o.pruned, false)}`);
  if (o.protectUnread) lines.push(`• ${PROTECT_UNREAD_TEXT}`);
  else if (o.protectGone && o.protectGone.length) protectGoneLines(o.protectGone, true).forEach((t) => lines.push(`• ${t}`));
  if (o.stale && o.stale.length)
    lines.push(`• 이 엑셀에 없는 날 예전 알림 ${o.stale.length}건(${staleExamples(o.stale)})이 있습니다. 필요하면 예약 목록에서 지워 주세요.`);
  // '다른 엑셀로 나눠 올린 것이면 그대로'는 한 번만: 7:20 뒤 줄(srcGone)이 아래에 함께 있으면 그 끝에만
  const srcAlso = (o.sentPruned || []).some((x) => !x.dayGone && !!x.srcGone && x.srcGone.length > 0);
  if (o.goneSrc && o.goneSrc.length) lines.push(`• ${goneSourceRemindText(o.goneSrc, !srcAlso)}`);
  if (o.todaySkipped) lines.push("• 오늘 바뀐 수업은 이 채팅으로 안내합니다. 오늘 알림은 다시 보내지 않고 '오늘 한눈에' 내용만 고칩니다.");
  const who = (list: { name: string }[]): { n: number; ex: string } => {
    const names = list.map((x) => x.name).filter((v, i, a) => a.indexOf(v) === i);
    return { n: names.length, ex: names.slice(0, 3).join(', ') + (names.length > 3 ? ' 등' : '') };
  };
  const all = o.sentPruned || [];
  const out = all.filter((x) => !x.dayGone && !x.srcGone);
  const gone = all.filter((x) => x.dayGone && !x.otherDay);
  const goneRef = all.filter((x) => x.dayGone && x.otherDay);
  const src = all.filter((x) => !x.dayGone && x.srcGone);
  if (out.length) {
    // 채팅을 받는 분(다른 날 수업이 남음)과 안 받는 분 모두에게 맞는 글(R22C-1): 이번 채팅에는 빠진 오늘 수업이 적히지 않는다
    const w = who(out);
    lines.push(`• 오늘 수업이 이번 엑셀에서 빠진 ${w.n}명(${w.ex})은 오늘 알림이나 앞서 보낸 채팅으로 그 수업을 이미 안내받아 직접 알려야 합니다(이번 채팅에는 빠진 수업이 적히지 않습니다).`);
  }
  if (gone.length) {
    const w = who(gone);
    lines.push(`• 이번 엑셀에 오늘 날짜가 없습니다. 오늘 알림이나 앞서 보낸 채팅으로 오늘 수업 변경을 이미 안내받은 ${w.n}명(${w.ex})께는 오늘 것이 취소됐으면 직접 알려야 합니다.`);
  }
  if (goneRef.length) {
    // R23C-1: 여러 날 결강 중 다음 날 엑셀만 올린 평소 작업일 수 있음(할 일이 아님을 밝힘)
    const w = who(goneRef);
    lines.push(
      `• ${gone.length ? '' : '이번 엑셀에 오늘 날짜가 없습니다. '}오늘 알림이나 앞서 보낸 채팅으로 오늘 수업 변경을 이미 안내받은 ${w.n}명(${w.ex})께는 오늘 것이 취소됐으면 직접 알려야 합니다. 다른 날 엑셀만 올린 것이면 그대로 두셔도 됩니다.`
    );
  }
  if (src.length) {
    // R23F-1: 오늘 날짜는 있는데 그 수업 변경이 이번 엑셀에 통째로 없음(취소, 또는 다른 엑셀로 나눠 올림. 수업변경 시간표만 R24C-1)
    const keys: string[] = [];
    src.forEach((x) => (x.srcGone || []).forEach((k) => keys.indexOf(k) < 0 && keys.push(k)));
    const w = who(src);
    lines.push(
      `• 이번 엑셀에 없는 ${goneSourceText(keys)}의 오늘 수업 변경을 오늘 알림이나 앞서 보낸 채팅으로 이미 안내받은 ${w.n}명(${w.ex})께는 그 ${goneSourceKind(keys)}이 취소됐으면 직접 알려야 합니다. ${SPLIT_OK_TEXT}`
    );
  }
  // 이미 걸린 알림의 줄을 지우거나 바꾸거나 이미 간 오늘 알림에 (취소)를 표시하면 끝에 한 번: 앞 판을 올린 실수면 여기서 멈추게
  const rewrites = (o.pruned && o.pruned.length) || (o.already && o.replaced && !o.appendOnly) || all.some((x) => !!x.message);
  if (rewrites) lines.push(`• ${o.coverOf ? coverLatestText(o.coverOf) : PRUNE_LATEST_TEXT}`);
  return lines.join('\n');
}
