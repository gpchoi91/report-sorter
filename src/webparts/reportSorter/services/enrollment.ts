import { Graph, friendlyError, isStatus } from './graph';
import { IHomeroom, IStudent } from './classify';
import { sameStudentName } from './studentName';

/**
 * 학적변동(전입·전출·자퇴 등) 엑셀.
 *  - 입력 시트('2026학년도 학적변동'): B2 머리글, B3:L300 한 줄에 한 학생. 날짜 칸은 날짜 값(표시 2026.03.03.)
 *  - '학적변동 현황' 시트: 입력 시트를 수식으로 모아 보여 준다(J3 = 조회할 입력 시트 이름). 앱은 여기에 쓰지 않는다.
 * 엑셀 온라인(Workbook API)으로 읽고 써서 서식·수식을 그대로 둔다.
 */

export const KINDS = ['전입', '편입', '재입학', '전출', '자퇴', '휴학'] as const;
export type Kind = (typeof KINDS)[number];
export const IN_KINDS: string[] = ['전입', '편입', '재입학'];
export const OUT_KINDS: string[] = ['전출', '자퇴', '휴학'];
export const SCHOOL = '대진고';

export const FIELDS = ['kind', 'id', 'name', 'birth', 'from', 'to', 'outDate', 'inDate', 'reason', 'neis', 'teacher'] as const;
export type Field = (typeof FIELDS)[number];
export const FIELD_LABEL: Record<Field, string> = {
  kind: '구분',
  id: '학번',
  name: '성명',
  birth: '생년월일',
  from: '전',
  to: '현',
  outDate: '전출일자(자퇴일자)',
  inDate: '전입일자',
  reason: '세부사유',
  neis: '나이스 처리여부',
  teacher: '담임교사'
};
/** 날짜 칸 */
export const DATE_FIELDS: Field[] = ['birth', 'outDate', 'inDate'];

export interface IEnrollRow {
  /** 엑셀 행 번호(1부터) */
  row: number;
  kind: string;
  id: string;
  name: string;
  /** 날짜는 'YYYY-MM-DD'(비면 '') */
  birth: string;
  from: string;
  to: string;
  outDate: string;
  inDate: string;
  reason: string;
  neis: string;
  teacher: string;
}

export type IEnrollEntry = Omit<IEnrollRow, 'row'>;

export interface ISummaryTable {
  title: string;
  head: string[];
  rows: string[][];
}

export interface IEnrollBook {
  driveId: string;
  itemId: string;
  webUrl: string;
  sheet: string;
  /** 머리글 행, 첫 열(0=A) */
  headRow: number;
  firstCol: number;
  /** 데이터를 쓸 수 있는 마지막 행(수식 이름 범위가 B3:B300) */
  lastRow: number;
  rows: IEnrollRow[];
  /** 고를 수 있는 입력 시트(현황 시트를 뺀 시트들) */
  sheets: string[];
  /** 현황 시트의 '조회 시트' 칸 주소(예: J3). 이 칸을 바꾸면 현황 시트 수식이 그 시트를 본다 */
  pickCell?: string;
  /** 현황 시트의 집계 표들(읽지 못하면 빈 배열) */
  tables: ISummaryTable[];
  check?: string;
  /** 엑셀 머리글에 없는 칸(그 내용은 저장되지 않는다) */
  missingCols?: Field[];
}

// ---------------------------------------------------------------- 날짜

/** 엑셀 날짜 일련번호 → 'YYYY-MM-DD' */
export function serialToIso(n: number): string {
  // 시간이 붙은 값(46084.6 = 3/3 오후)도 그날로 읽는다
  const d = new Date(Date.UTC(1899, 11, 30) + Math.floor(n) * 86400000);
  return d.toISOString().slice(0, 10);
}

export function isoToSerial(iso: string): number {
  const m = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(iso);
  if (!m) return NaN;
  const t = Date.UTC(+m[1], +m[2] - 1, +m[3]);
  const d = new Date(t);
  // 없는 날짜(2.30 등)는 다음 달로 넘어가므로 왕복해서 걸러 낸다
  if (d.getUTCFullYear() !== +m[1] || d.getUTCMonth() !== +m[2] - 1 || d.getUTCDate() !== +m[3]) return NaN;
  return (t - Date.UTC(1899, 11, 30)) / 86400000;
}

/** 'YYYY-MM-DD'가 실제로 있는 날짜인지 */
export function isValidIso(iso: string): boolean {
  return !isNaN(isoToSerial(iso));
}

/** 엑셀 한 칸 글자 한도 */
export const CELL_MAX = 32767;

/** 칸 값(일련번호, '2026.03.03.', '2026-3-3' 등) → 'YYYY-MM-DD' */
export function toIso(v: unknown): string {
  if (v === null || v === undefined || v === '') return '';
  if (typeof v === 'number') return v > 1000 ? serialToIso(v) : '';
  const s = String(v).trim();
  const m = /^(\d{4})\s*[.\-/년]\s*(\d{1,2})\s*[.\-/월]\s*(\d{1,2})/.exec(s);
  if (m) return `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}`;
  if (/^\d{5}(\.\d+)?$/.test(s)) return serialToIso(Number(s));
  return s;
}

/** 'YYYY-MM-DD' → '2026.03.03.' */
export function dotDate(iso: string): string {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(iso);
  return m ? `${m[1]}.${m[2]}.${m[3]}.` : iso;
}

/** 알림 제목용 '2026. 11. 6.' */
export function koDate(d: Date): string {
  return `${d.getFullYear()}. ${d.getMonth() + 1}. ${d.getDate()}.`;
}

/** 줄의 기준 날짜(정렬용): 전입이면 전입일자, 아니면 전출일자 */
export function rowDate(r: IEnrollEntry): string {
  return IN_KINDS.indexOf(r.kind) >= 0 ? r.inDate || r.outDate : r.outDate || r.inDate;
}

/** 학년도 시트 이름 고르기: 'NNNN학년도 학적변동'이 있으면 그것, 없으면 'NNNN학년도…학적변동' 중 이름순 첫째. 없으면 undefined */
export function yearEnrollSheet(names: string[], year: number): string | undefined {
  const exact = names.find((n) => n.trim().replace(/\s+/g, ' ') === `${year}학년도 학적변동`);
  if (exact) return exact;
  const tight = (n: string): string => n.replace(/\s+/g, '');
  return names.filter((n) => tight(n).indexOf(`${year}학년도`) === 0 && tight(n).indexOf('학적변동') > 0).sort()[0];
}

/** 그 학년도 시트가 아직 없을 때(새 학년도 초 등). ES5 빌드라 Error 상속 대신 표시 칸으로 구분 */
export function noYearSheetError(year: number): Error {
  const e = new Error(`학적변동 엑셀에 '${year}학년도 학적변동' 시트가 아직 없습니다.`) as Error & { noYearSheet?: number };
  e.noYearSheet = year;
  return e;
}
export function isNoYearSheet(e: unknown): boolean {
  return !!e && typeof (e as { noYearSheet?: unknown }).noYearSheet === 'number';
}

/** 날짜 경고(막지는 않음): 없는 날짜, 오늘보다 30일 넘게 뒤, 시트 학년도(3/1~다음 해 2월 말) 밖, 전출·전입 순서 */
export function dateWarnings(e: IEnrollEntry, sheet: string, todayIso: string): string[] {
  const out: string[] = [];
  const m = /^(\d{4})학년도/.exec(sheet);
  const yr = m ? +m[1] : 0;
  const lim = new Date(Date.parse(todayIso + 'T00:00:00Z') + 30 * 86400000).toISOString().slice(0, 10);
  for (const f of DATE_FIELDS) {
    const v = e[f];
    if (!v) continue;
    const label = FIELD_LABEL[f];
    if (!isValidIso(v)) {
      out.push(`${label}(${v})가 없는 날짜입니다.`);
      continue;
    }
    if (f === 'birth') {
      if (v > todayIso) out.push(`${label}이 오늘보다 뒤입니다.`);
      continue;
    }
    if (v > lim) out.push(`${label}(${dotDate(v)})이 오늘보다 30일 넘게 뒤입니다.`);
    else if (yr && (v < `${yr}-03-01` || v >= `${yr + 1}-03-01`))
      out.push(`${label}(${dotDate(v)})이 '${sheet}' 시트의 학년도(${yr}.3.1.~${yr + 1}.2.말) 밖입니다.`);
  }
  if (e.outDate && e.inDate && IN_KINDS.indexOf(e.kind) >= 0 && e.outDate > e.inDate) out.push('전출일자가 전입일자보다 뒤입니다.');
  return out;
}

// ---------------------------------------------------------------- 학번

export function parseId(id: string): { grade: number; cls: number; num: number } | undefined {
  const m = /^([1-3])(\d{2})(\d{2})$/.exec(String(id).trim());
  if (!m) return undefined;
  const cls = +m[2];
  const num = +m[3];
  if (cls < 1 || num < 1) return undefined;
  return { grade: +m[1], cls, num };
}

export function classLabel(id: string): string {
  const p = parseId(id);
  return p ? `${p.grade}학년 ${p.cls}반` : '';
}

export function findStudent(students: IStudent[], id: string): IStudent | undefined {
  const p = parseId(id);
  return p ? students.find((s) => s.grade === p.grade && s.cls === p.cls && s.num === p.num) : undefined;
}

/** 성명이 같은 학생(앞뒤 빈칸·가운데 빈칸·영문 대소문자 무시, 학생 시트 비고의 정식 이름도 봄) */
export function studentsByName(students: IStudent[], name: string): IStudent[] {
  return students.filter((s) => sameStudentName(s, name));
}

/** 학생 → 5자리 학번 */
export function studentId(s: { grade: number; cls: number; num: number }): string {
  return `${s.grade}${String(s.cls).padStart(2, '0')}${String(s.num).padStart(2, '0')}`;
}

export function findHomeroom(homerooms: IHomeroom[], id: string): IHomeroom | undefined {
  const p = parseId(id);
  return p ? homerooms.find((h) => h.grade === p.grade && h.cls === p.cls) : undefined;
}

/** 엑셀 입력표가 분홍색으로 표시하는 '빠진 필수 항목' */
export function missingFields(e: IEnrollEntry): Field[] {
  const out: Field[] = [];
  // 구분이 비었거나 정해진 말(전입·전출 등)이 아니면 빠진 것으로 본다
  if ((KINDS as readonly string[]).indexOf(e.kind) < 0) out.push('kind');
  if (!e.id) out.push('id');
  if (!e.name) out.push('name');
  if (e.kind === '전출') {
    if (!e.to) out.push('to');
    if (!e.outDate) out.push('outDate');
  } else if (e.kind === '자퇴' || e.kind === '휴학') {
    if (!e.outDate) out.push('outDate');
  } else if (IN_KINDS.indexOf(e.kind) >= 0) {
    if (!e.inDate) out.push('inDate');
  }
  return out;
}

// ---------------------------------------------------------------- 시트 읽기(순수 함수, 시험용)

type Cell = string | number | boolean | null;

function str(v: Cell | undefined): string {
  if (v === null || v === undefined) return '';
  return String(v).trim();
}

/** '시트'!B1:V34 → 시작 행(1부터)과 열(0=A) */
export function rangeStart(address: string): { row: number; col: number } {
  const a = address.slice(address.lastIndexOf('!') + 1);
  const m = /^\$?([A-Z]+)\$?(\d+)/.exec(a);
  if (!m) return { row: 1, col: 0 };
  let col = 0;
  for (const ch of m[1]) col = col * 26 + (ch.charCodeAt(0) - 64);
  return { row: +m[2], col: col - 1 };
}

export function colName(col: number): string {
  let s = '';
  let n = col + 1;
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

/** 머리글 이름 → 필드 */
function headerField(h: string): Field | undefined {
  const t = h.replace(/\s/g, '');
  if (t === '구분') return 'kind';
  if (t === '학번') return 'id';
  if (t === '성명' || t === '이름') return 'name';
  if (t.indexOf('생년월일') >= 0) return 'birth';
  if (t === '전' || t === '전학교' || t === '전(학교)') return 'from';
  if (t === '현' || t === '현학교' || t === '현(학교)') return 'to';
  if (t.indexOf('전출일') >= 0 || t.indexOf('자퇴일') >= 0) return 'outDate';
  if (t.indexOf('전입일') >= 0) return 'inDate';
  if (t.indexOf('사유') >= 0) return 'reason';
  if (t.indexOf('나이스') >= 0) return 'neis';
  if (t.indexOf('담임') >= 0) return 'teacher';
  return undefined;
}

/**
 * 입력 시트의 usedRange 값(values) → 행 목록.
 * startRow/startCol은 usedRange의 왼쪽 위.
 */
export function parseInputSheet(
  values: Cell[][],
  startRow: number,
  startCol: number
): { headRow: number; firstCol: number; cols: Partial<Record<Field, number>>; rows: IEnrollRow[] } {
  let hr = -1;
  let cols: Partial<Record<Field, number>> = {};
  for (let r = 0; r < Math.min(values.length, 15) && hr < 0; r++) {
    const row = values[r] || [];
    const c0 = row.findIndex((v) => str(v) === '구분');
    if (c0 < 0) continue;
    const found: Partial<Record<Field, number>> = {};
    for (let c = c0; c < Math.min(row.length, c0 + 14); c++) {
      const f = headerField(str(row[c]));
      if (f && found[f] === undefined) found[f] = c;
      if (!str(row[c]) && c > c0 + 2) break;
    }
    if (found.id !== undefined && found.name !== undefined) {
      hr = r;
      cols = found;
    }
  }
  if (hr < 0) throw new Error("학적변동 시트에서 '구분·학번·성명' 머리글을 찾지 못했습니다.");
  const rows: IEnrollRow[] = [];
  for (let r = hr + 1; r < values.length; r++) {
    const row = values[r] || [];
    const get = (f: Field): Cell | undefined => (cols[f] !== undefined ? row[cols[f]!] : undefined);
    const e: IEnrollRow = {
      row: startRow + r,
      kind: str(get('kind')),
      id: str(get('id')),
      name: str(get('name')),
      birth: toIso(get('birth')),
      from: str(get('from')),
      to: str(get('to')),
      outDate: toIso(get('outDate')),
      inDate: toIso(get('inDate')),
      reason: str(get('reason')),
      neis: str(get('neis')),
      teacher: str(get('teacher'))
    };
    if (!e.kind && !e.id && !e.name) continue;
    rows.push(e);
  }
  return { headRow: startRow + hr, firstCol: startCol + (cols.kind !== undefined ? cols.kind : 0), cols, rows };
}

/** 현황 시트에서 집계 표(학년·계열 표, 학급별 현재인원 표)와 검증 문구를 찾는다 */
export function parseSummary(text: string[][]): { tables: ISummaryTable[]; check?: string } {
  const tables: ISummaryTable[] = [];
  let check: string | undefined;
  const find = (pred: (s: string, row: string[], c: number) => boolean): { r: number; c: number } | undefined => {
    for (let r = 0; r < text.length; r++) {
      const row = text[r] || [];
      for (let c = 0; c < row.length; c++) if (pred((row[c] || '').trim(), row, c)) return { r, c };
    }
    return undefined;
  };
  const grab = (title: string, at: { r: number; c: number } | undefined): void => {
    if (!at) return;
    const headRow = text[at.r];
    const head: string[] = [];
    for (let c = at.c; c < headRow.length && (headRow[c] || '').trim(); c++) head.push(headRow[c].trim());
    const rows: string[][] = [];
    for (let r = at.r + 1; r < text.length; r++) {
      const cells = head.map((_, i) => ((text[r] || [])[at.c + i] || '').trim());
      if (!cells.some((x) => x)) {
        if (rows.length) break;
        continue;
      }
      rows.push(cells);
      if (cells[0] === '계') break;
    }
    if (rows.length) tables.push({ title, head, rows });
  };
  grab('학년별 전출입 현황', find((s, row, c) => s === '학년' && (row[c + 1] || '').trim() === '계열'));
  grab('학급별 현재 인원', find((s) => s === '학급/학년'));
  const ck = find((s) => s.indexOf('검증') >= 0 && (s.indexOf('✔') >= 0 || s.indexOf('⚠') >= 0));
  if (ck) check = text[ck.r][ck.c].trim();
  return { tables, check };
}

/**
 * 한 줄을 엑셀 칸 값(B~L 순서)으로. 날짜는 일련번호, 학번은 숫자.
 * 앱이 모르는 열(비고 등)은 null: 그 칸은 쓰지 않는다(write가 null 칸을 건너뛴다).
 * '='·'+'·'-'·'@'로 시작하는 글은 수식으로 읽히지 않게 앞에 '를 붙인다.
 */
export function entryToCells(e: IEnrollEntry, cols: Partial<Record<Field, number>>, firstCol: number, width: number): (string | number | null)[] {
  const out: (string | number | null)[] = [];
  for (let i = 0; i < width; i++) out.push(null);
  for (const f of FIELDS) {
    const c = cols[f];
    if (c === undefined) continue;
    let v: string | number = (e as unknown as Record<string, string>)[f] || '';
    if (DATE_FIELDS.indexOf(f) >= 0 && v) {
      const n = isoToSerial(String(v));
      // 없는 날짜(2026-02-30)는 다른 날로 바꾸지 않고 글자 그대로 둔다
      v = isNaN(n) ? dotDate(String(v)) : n;
    } else if (f === 'id' && /^[1-9]\d{4}$/.test(String(v))) v = Number(v);
    else if (typeof v === 'string' && /^[=+\-@]/.test(v)) v = "'" + v;
    out[c - firstCol] = v;
  }
  return out;
}

/** 엑셀 한 칸 한도(32,767자, 앞에 붙는 ' 한 자 몫을 뺌)를 넘는 칸 */
export function tooLongFields(e: IEnrollEntry): Field[] {
  return FIELDS.filter((f) => String((e as unknown as Record<string, string>)[f] || '').length > CELL_MAX - 1);
}

/** 두 줄이 같은 내용인지(앞뒤 빈칸 무시) */
export function sameEntry(a: Partial<IEnrollEntry>, b: Partial<IEnrollEntry>, fields: readonly Field[] = FIELDS): boolean {
  const n = (x: unknown): string => String(x === null || x === undefined ? '' : x).trim();
  return fields.every((f) => n(a[f]) === n(b[f]));
}

/** 칸 비교용 값: 숫자처럼 보이면 숫자로('1.0' = '1'), 날짜처럼 보이면 'YYYY-MM-DD'로 */
function cellKey(v: unknown): string {
  const s = String(v === null || v === undefined ? '' : v).trim();
  if (/^-?\d+(\.\d+)?$/.test(s)) return String(Number(s));
  const iso = toIso(s);
  return /^\d{4}-\d{2}-\d{2}$/.test(iso) ? iso : s;
}

/**
 * 두 칸이 같은 값인지. 엑셀이 저장하며 모양을 바꾼 값도 같게 본다:
 * '1.0'↔'1', 날짜 일련번호↔'2026.3.2.'·'2026-03-02', 연도 없는 '3/2'↔그해 3월 2일 일련번호.
 */
export function sameCell(a: unknown, b: unknown): boolean {
  const x = cellKey(a);
  const y = cellKey(b);
  if (x === y) return true;
  const asDate = (k: string): string | undefined =>
    /^\d{4}-\d{2}-\d{2}$/.test(k) ? k : /^\d{5}$/.test(k) && +k > 20000 && +k < 80000 ? serialToIso(+k) : undefined;
  const monthDay = (raw: unknown): string | undefined => {
    const m = /^(\d{1,2})\s*[./\-월]\s*(\d{1,2})\s*일?\.?$/.exec(String(raw === null || raw === undefined ? '' : raw).trim());
    return m ? `${m[1].padStart(2, '0')}-${m[2].padStart(2, '0')}` : undefined;
  };
  const dx = asDate(x);
  const dy = asDate(y);
  if (dx && dy) return dx === dy;
  if (dx && monthDay(b)) return dx.slice(5) === monthDay(b);
  if (dy && monthDay(a)) return dy.slice(5) === monthDay(a);
  return false;
}

/** 엑셀에서 다시 읽은 줄이 화면이 알던 줄과 같은지(숫자·날짜는 모양이 바뀌어도 같은 값이면 같다) */
export function sameStoredEntry(a: Partial<IEnrollEntry>, b: Partial<IEnrollEntry>, fields: readonly Field[] = FIELDS): boolean {
  return fields.every((f) => sameCell(a[f], b[f]));
}

// ---------------------------------------------------------------- Graph(엑셀 온라인)

interface IUsedRange {
  address: string;
  values: Cell[][];
  text: string[][];
}

const STATUS_SHEET = '학적변동 현황';

/** Graph range의 formulas 칸이 수식인가('='로 시작) */
export function isFormulaCell(f: Cell | undefined): boolean {
  return typeof f === 'string' && f.trim().indexOf('=') === 0;
}

/**
 * 공개 범위가 '담당자만'인 칸(생년월일·세부사유)을 비운 줄(1.62 I3).
 * 일반 선생님 쪽에서는 읽자마자 값을 비워 화면 상태(목록·편집 창)에도 남지 않게 한다. 담당자는 hide가 비어 그대로
 */
export function redactRows(rows: IEnrollRow[], hide: readonly ('birth' | 'reason')[]): IEnrollRow[] {
  return hide.length ? rows.map((r) => maskEnrollRow(r, hide)) : rows;
}

/** 일반 선생님 화면 한 줄 안내: 어떤 칸을 담당자만 보는지(1.62 D) */
export function hiddenFieldsNote(hide: readonly ('birth' | 'reason')[]): string {
  if (!hide.length) return '';
  const names = (['birth', 'reason'] as const).filter((f) => hide.indexOf(f) >= 0).map((f) => (f === 'birth' ? '생년월일' : '세부사유'));
  const last = names[names.length - 1];
  const josa = last === '생년월일' ? '은' : '는';
  return `${names.join('·')}${josa} 담당자만 볼 수 있게 설정되어 있습니다.`;
}

export class EnrollmentStore {
  private cols: Partial<Record<Field, number>> = {};
  private width = 11;
  /** 줄 폭(firstCol부터) 안에서 '줄'로 보는 열(0부터): 앱이 아는 열 + 머리글이 적힌 모르는 열. 빈 머리글 열은 뺀다 */
  private rowCols: number[] = [];
  public book: IEnrollBook | undefined;
  /** 읽을 때 비울 칸(공개 범위 '담당자만'인데 일반 선생님일 때, 1.62 I3). 담당자는 빈 목록 */
  public hide: ('birth' | 'reason')[] = [];
  /** 한 창 안에서는 쓰기를 하나씩 차례로(저장 버튼 두 번 눌림 등) */
  private queue: Promise<unknown> = Promise.resolve();
  /** 쓰기 중 생긴 경고(시트 보호를 다시 걸지 못함, 열이 없어 못 쓴 칸 등). takeWarnings로 가져간다 */
  private warnings: string[] = [];
  /** 쓰고 나서 다시 읽어 확인하지 못한 줄(행 번호 → 쓴 내용): '확인 필요'로 보여 주고 다시 확인할 수 있게 (E-34) */
  private unverified: { [row: number]: IEnrollEntry } = {};
  /**
   * 쓰기 한 번(빈 줄 확인 → 쓰기 → 다시 읽어 확인) 동안 쓰는 엑셀 세션.
   * 세션 없이 보내면 요청마다 다른 서버 사본을 볼 수 있어, 방금 쓴 줄이 빈 줄로 읽혀
   * '겹쳤다'고 잘못 보고 다음 줄에 또 쓰는 일이 생긴다(1.90.1: 한 번 눌렀는데 같은 학생 3줄).
   */
  private session: string | undefined;
  /** 쓴 줄이 아직 빈 줄로 읽힐 때 다시 읽기 전 기다리는 시간(ms, 시험에서 줄임) */
  public readbackWait = 800;

  constructor(private graph: Graph, private shareUrl: string) {}

  /** 엑셀(workbook) 요청: 세션이 열려 있으면 그 세션으로 */
  private wb<T>(method: string, path: string, body?: unknown): Promise<T> {
    return this.session
      ? this.graph.call<T>(method, path, body, { 'workbook-session-id': this.session })
      : this.graph.call<T>(method, path, body);
  }

  /**
   * 바뀐 내용이 저장되는 엑셀 세션을 열고 fn을 실행한 뒤 닫는다(serial 안에서만 부른다).
   * 세션을 못 열면(권한·일시 오류) 예전처럼 세션 없이 하고, 동시에 고치면 겹칠 수 있다고 한 줄 알린다(E-35).
   */
  private async withSession<T>(fn: () => Promise<T>): Promise<T> {
    const b = this.book;
    if (this.session || !b) return fn();
    const id = await this.graph
      .call<{ id?: string }>('POST', `${this.base(b)}/createSession`, { persistChanges: true })
      .then((r) => (r && r.id) || undefined)
      .catch(() => {
        this.warnings.push('엑셀 편집 세션을 열지 못해 세션 없이 썼습니다. 다른 분이 같은 때 이 엑셀을 고치면 겹칠 수 있으니 저장된 줄을 한 번 확인해 주세요.');
        return undefined;
      });
    this.session = id;
    try {
      return await fn();
    } finally {
      this.session = undefined;
      if (id) await this.graph.call('POST', `${this.base(b)}/closeSession`, {}, { 'workbook-session-id': id }).catch(() => undefined);
    }
  }

  /** 쌓인 경고를 꺼내고 비운다 */
  public takeWarnings(): string[] {
    const w = Array.from(new Set(this.warnings));
    this.warnings = [];
    return w;
  }

  private serialSession<T>(fn: () => Promise<T>): Promise<T> {
    return this.serial(() => this.withSession(fn));
  }

  private serial<T>(fn: () => Promise<T>): Promise<T> {
    const run = this.queue.then(fn, fn);
    this.queue = run.catch(() => undefined);
    return run;
  }

  private base(b: { driveId: string; itemId: string }): string {
    return `/drives/${b.driveId}/items/${b.itemId}/workbook`;
  }

  private ws(b: { driveId: string; itemId: string }, sheet: string): string {
    // 경로 조각(/worksheets/이름)에는 작은따옴표를 겹쳐 쓰지 않는다(E-37: 겹치면 이름에 '가 있는 시트를 못 찾음)
    return `${this.base(b)}/worksheets/${encodeURIComponent(sheet)}`;
  }

  private async used(b: { driveId: string; itemId: string }, sheet: string): Promise<IUsedRange> {
    return this.graph.call<IUsedRange>('GET', `${this.ws(b, sheet)}/usedRange(valuesOnly=true)?$select=address,values,text`);
  }

  /**
   * opts.year(1.70.0, 우리 반 자동 반영): 그 학년도 시트('2027학년도 학적변동')만 읽는다.
   * 그 시트가 없으면 옛 학년도 시트를 읽지 않고 NoYearSheetError를 던진다(현황 시트 '조회 시트' 칸도 따르지 않음).
   */
  public async load(want?: string, opts?: { year?: number }): Promise<IEnrollBook> {
    const it = await this.graph.resolveShare(this.shareUrl);
    const b = { driveId: it.driveId, itemId: it.id };
    const sheets = await this.graph.call<{ value: { name: string }[] }>('GET', `${this.base(b)}/worksheets?$select=name`);
    const names = sheets.value.map((s) => s.name);

    // 조회 시트 이름: 현황 시트 '조회 시트' 아래 칸, 없으면 'NNNN학년도 학적변동' 중 가장 최근
    let sheet = '';
    let pickCell: string | undefined;
    let status: IUsedRange | undefined;
    if (names.indexOf(STATUS_SHEET) >= 0) {
      status = await this.used(b, STATUS_SHEET).catch(() => undefined);
      if (status) {
        const t = status.text;
        for (let r = 0; r < Math.min(t.length - 1, 10) && !sheet; r++)
          for (let c = 0; c < t[r].length; c++)
            if ((t[r][c] || '').trim().indexOf('조회 시트') === 0) {
              const st0 = rangeStart(status.address);
              pickCell = `${colName(st0.col + c)}${st0.row + r + 1}`;
              const v = (t[r + 1][c] || '').trim();
              if (v && names.indexOf(v) >= 0) sheet = v;
              r = 99;
              break;
            }
      }
    }
    if (want && names.indexOf(want) >= 0) sheet = want;
    if (opts && opts.year) {
      sheet = yearEnrollSheet(names, opts.year) || '';
      if (!sheet) throw noYearSheetError(opts.year);
    }
    if (!sheet) {
      const cand = names.filter((n) => /^\d{4}학년도.*학적변동/.test(n)).sort();
      sheet = cand[cand.length - 1] || names.find((n) => n !== STATUS_SHEET) || names[0];
    }
    if (!sheet) throw new Error('학적변동 엑셀에서 기록할 시트를 찾지 못했습니다. 관리자에게 엑셀 파일을 확인해 달라고 해 주세요.');

    const u = await this.used(b, sheet);
    const st = rangeStart(u.address);
    const p = parseInputSheet(u.values, st.row, st.col);
    // 사람이 볼 표시 값(생년월일 등)이 날짜가 아니라 글자로 들어간 칸도 있어서 values 기준으로 읽었다
    this.cols = {};
    for (const f of FIELDS) if (p.cols[f] !== undefined) this.cols[f] = st.col + p.cols[f]!;
    const knownLast = Math.max(...FIELDS.map((f) => (this.cols[f] !== undefined ? this.cols[f]! : 0)));
    // 아는 칸 뒤에 머리글이 있는 모르는 열(비고 등)도 줄 폭에 넣는다(빈 줄 판정·줄 지우기에 함께).
    // 줄 범위는 머리글이 적힌 열까지만: 머리글이 빈 열은 폭 안에 있어도 판정·지우기에서 뺀다
    const head = u.values[p.headRow - st.row] || [];
    const headed = (col: number): boolean => str(head[col - st.col]) !== '';
    let headLast = knownLast;
    head.forEach((v, i) => {
      if (str(v) && st.col + i > headLast && st.col + i - knownLast <= 5) headLast = st.col + i;
    });
    this.width = Math.max(knownLast, headLast) - p.firstCol + 1;
    const known = FIELDS.map((f) => this.cols[f]).filter((c) => c !== undefined) as number[];
    this.rowCols = [];
    for (let i = 0; i < this.width; i++) if (known.indexOf(p.firstCol + i) >= 0 || headed(p.firstCol + i)) this.rowCols.push(i);

    const summary = status ? parseSummary(status.text.map((r) => r.map((x) => String(x === null || x === undefined ? '' : x)))) : { tables: [] };
    const webUrl = await this.graph
      .call<{ webUrl: string }>('GET', `/drives/${b.driveId}/items/${b.itemId}?$select=webUrl`)
      .then((x) => x.webUrl)
      .catch(() => it.webUrl);
    this.book = {
      driveId: b.driveId,
      itemId: b.itemId,
      webUrl,
      sheet,
      headRow: p.headRow,
      firstCol: p.firstCol,
      // 입력표 끝: 기본 300줄, 이미 그보다 많이 썼으면 쓴 끝에서 100줄 더(E-36: 한 해 298건을 넘어도 이어 씀)
      lastRow: Math.max(p.headRow + 298, st.row + u.values.length - 1 + 100),
      rows: redactRows(p.rows, this.hide),
      sheets: names.filter((n) => n !== STATUS_SHEET),
      pickCell,
      tables: summary.tables,
      check: summary.check,
      missingCols: FIELDS.filter((f) => this.cols[f] === undefined)
    };
    return this.book;
  }

  /**
   * 기록할 시트 바꾸기: 현황 시트의 '조회 시트' 칸을 그 시트 이름으로 바꿔 엑셀 집계도 함께 따라가게 하고 다시 읽는다.
   */
  public async switchSheet(name: string): Promise<IEnrollBook> {
    const b = this.book!;
    if (b.pickCell) {
      const cell = b.pickCell;
      await this.serial(() =>
        this.withSession(() =>
          this.withUnprotected(STATUS_SHEET, () => this.wb('PATCH', `${this.ws(b, STATUS_SHEET)}/range(address='${cell}')`, { values: [[name]] }))
        )
      );
    }
    return this.load(name);
  }

  private address(row: number, c0?: number, c1?: number): string {
    const b = this.book!;
    const a = c0 === undefined ? b.firstCol : c0;
    const z = c1 === undefined ? b.firstCol + this.width - 1 : c1;
    return `${colName(a)}${row}:${colName(z)}${row}`;
  }

  /** 엑셀의 한 줄 전체를 읽는다(구분·학번·성명이 모두 비면 undefined) */
  private async readRow(row: number): Promise<IEnrollEntry | undefined> {
    return (await this.readRowFull(row)).e;
  }

  /**
   * 한 줄 읽기. any: 줄 범위(아는 칸 + 머리글이 적힌 모르는 칸) 가운데 하나라도 값이 있나(빈 줄 판정용).
   * 수식이 든 칸(연번 =ROW()-2 등)은 빈 줄에서도 값이 나오므로 판정에서 뺀다. formula: 열마다 수식 칸인지
   */
  private async readRowFull(row: number): Promise<{ e: IEnrollEntry | undefined; any: boolean; formula: boolean[] }> {
    const b = this.book!;
    const r = await this.wb<{ values: Cell[][]; formulas?: Cell[][] }>(
      'GET',
      `${this.ws(b, b.sheet)}/range(address='${this.address(row)}')?$select=values,formulas`
    );
    const vals = (r.values && r.values[0]) || [];
    const fs = (r.formulas && r.formulas[0]) || [];
    const formula = vals.map((_, i) => isFormulaCell(fs[i]));
    const any = this.rowCols.some((i) => !formula[i] && str(vals[i]) !== '');
    const at = (f: Field): Cell | undefined => (this.cols[f] !== undefined ? vals[this.cols[f]! - b.firstCol] : undefined);
    const e: IEnrollEntry = {
      kind: str(at('kind')),
      id: str(at('id')),
      name: str(at('name')),
      birth: toIso(at('birth')),
      from: str(at('from')),
      to: str(at('to')),
      outDate: toIso(at('outDate')),
      inDate: toIso(at('inDate')),
      reason: str(at('reason')),
      neis: str(at('neis')),
      teacher: str(at('teacher'))
    };
    return { e: e.kind || e.id || e.name ? e : undefined, any, formula };
  }

  /**
   * 시트 보호(암호 없음)가 걸려 있으면 잠깐 풀고 쓴 뒤 같은 옵션으로 다시 건다.
   * 입력 칸이 잠긴 채 보호된 시트는 엑셀 온라인 API로도 쓸 수 없기 때문이다.
   * 다시 걸기에 실패하면 오류 대신 경고를 남긴다(쓰기는 이미 끝났으므로).
   */
  private async withUnprotected<T>(sheet: string, fn: () => Promise<T>): Promise<T> {
    const b = this.book!;
    const getProt = (): Promise<{ protected: boolean; options?: Record<string, unknown> } | undefined> =>
      this.wb<{ protected: boolean; options?: Record<string, unknown> }>('GET', `${this.ws(b, sheet)}/protection`).catch(() => undefined);
    const prot = await getProt();
    if (!prot || !prot.protected) return fn();
    try {
      await this.wb('POST', `${this.ws(b, sheet)}/protection/unprotect`, {});
    } catch (e) {
      // 그사이 다른 분이 먼저 풀었으면 그대로 진행(끝나면 다시 건다)
      const again = await getProt();
      if (!again || again.protected) {
        const why = friendlyError(e);
        throw new Error(
          `'${sheet}' 시트가 보호되어 있어 쓸 수 없습니다. 보호에 암호가 걸려 있으면 엑셀에서 보호를 풀거나 입력 칸(B3:L300)의 잠금을 해제해 주세요.${
            /[가-힣]/.test(why) ? ` (${why})` : ''
          }`
        );
      }
    }
    try {
      return await fn();
    } finally {
      const url = `${this.ws(b, sheet)}/protection/protect`;
      const options = { ...(prot.options || {}) };
      const ok = await this.wb('POST', url, { options }).then(
        () => true,
        () =>
          this.wb('POST', url, {}).then(
            () => true,
            // 다른 분이 이미 다시 걸었으면 괜찮다
            () => getProt().then((now) => !!now && now.protected)
          )
      );
      if (!ok) this.warnings.push(`'${sheet}' 시트 보호를 다시 걸지 못했습니다. 엑셀에서 '시트 보호'를 다시 걸어 주세요.`);
    }
  }

  /**
   * 앱이 아는 칸만 쓴다(모르는 열은 건드리지 않도록 이어진 칸끼리 나눠 쓴다).
   * 지울 때(e 없음)는 그 줄 범위(아는 칸 + 머리글이 적힌 모르는 칸)를 비운다: 남은 비고가 다음 학생 줄에 붙지 않게.
   * 머리글이 빈 열과 수식이 든 칸은 지우지 않는다.
   */
  private async write(row: number, e: IEnrollEntry | undefined): Promise<void> {
    const b = this.book!;
    let cells: (string | number | null)[];
    if (e) cells = entryToCells(e, this.cols, b.firstCol, this.width);
    else {
      const { formula } = await this.readRowFull(row);
      cells = [];
      for (let i = 0; i < this.width; i++) cells.push(this.rowCols.indexOf(i) >= 0 && !formula[i] ? '' : null);
    }
    const parts: { c0: number; vals: (string | number)[] }[] = [];
    cells.forEach((v, i) => {
      if (v === null) return;
      const last = parts[parts.length - 1];
      if (last && last.c0 + last.vals.length === i) last.vals.push(v);
      else parts.push({ c0: i, vals: [v] });
    });
    await this.withUnprotected(b.sheet, async () => {
      for (const p of parts) {
        const addr = this.address(row, b.firstCol + p.c0, b.firstCol + p.c0 + p.vals.length - 1);
        await this.wb('PATCH', `${this.ws(b, b.sheet)}/range(address='${addr}')`, { values: [p.vals] });
      }
    });
    if (e) {
      const lost = FIELDS.filter((f) => this.cols[f] === undefined && (e as unknown as Record<string, string>)[f]);
      if (lost.length)
        this.warnings.push(
          `엑셀에 ${lost.map((f) => `'${FIELD_LABEL[f]}'`).join(', ')} 열이 없어 그 내용은 저장하지 못했습니다. 관리자에게 엑셀 머리글을 확인해 달라고 해 주세요.`
        );
    }
  }

  private checkLength(e: IEnrollEntry): void {
    const long = tooLongFields(e);
    if (long.length) throw new Error(`${long.map((f) => FIELD_LABEL[f]).join(', ')}이(가) 너무 깁니다. 엑셀 한 칸에는 ${CELL_MAX - 1}자까지 들어갑니다.`);
  }

  /**
   * 다음 빈 줄에 추가하고 그 행 번호를 돌려준다.
   * 다른 분이 같은 줄에 동시에 쓸 수 있으므로: 쓰기 바로 전에 빈 줄인지 보고, 쓴 직후 다시 읽어 내 것인지 확인한다.
   * 내 것이 아니면(덮어쓰였으면) 그 줄은 그분 것으로 두고 다음 빈 줄에 다시 쓴다.
   */
  public add(e: IEnrollEntry): Promise<number> {
    return this.serial(() => this.withSession(() => this.addNow(e)));
  }

  private async addNow(e: IEnrollEntry): Promise<number> {
    const b = this.book!;
    this.checkLength(e);
    const full = (): Error => new Error(`입력표가 가득 찼습니다(${b.lastRow}행까지). 관리자에게 엑셀 입력표를 늘려 달라고 해 주세요.`);
    const used = new Set(b.rows.map((r) => r.row));
    let row = b.headRow + 1;
    let clashes = 0;
    let denied = 0;
    for (;;) {
      while (used.has(row) && row <= b.lastRow) row++;
      if (row > b.lastRow) throw full();
      // 그사이 다른 분이 이 줄에 썼는지 본다(상한 없이 마지막 줄까지). 아는 칸·모르는 칸이 모두 비어야 빈 줄
      if ((await this.readRowFull(row)).any) {
        used.add(row);
        continue;
      }
      try {
        await this.write(row, e);
      } catch (err) {
        // 다른 분이 쓰는 사이 시트 보호가 다시 걸린 경우: 한 번만 다시(빈 줄 확인부터)
        if (isStatus(err, 403) && denied++ < 1) continue;
        throw err;
      }
      // 줄을 가리는 칸(구분·학번·성명) 가운데 엑셀에 있는 칸만 견준다
      const keyF = (['kind', 'id', 'name'] as const).filter((f) => this.cols[f] !== undefined);
      const mine = (c: IEnrollEntry | undefined): boolean => !!c && keyF.every((f) => c[f] === e[f].trim());
      // 남의 줄: 값이 있는 칸이 내 값과 다르다(빈 칸은 아직 덜 반영된 것으로 본다)
      const other = (c: IEnrollEntry | undefined): boolean => !!c && keyF.some((f) => c[f] !== '' && c[f] !== e[f].trim());
      // 확인 읽기가 실패해도 쓰기는 끝났다: '쓰지 못했습니다'로 끝내면 다시 눌러 두 줄이 된다(R10B-1)
      const look = (): Promise<IEnrollEntry | undefined> => this.readRow(row).catch(() => undefined);
      let cur = await look();
      // 방금 쓴 줄이 아직 비었거나 덜 보이면 엑셀 반영이 늦은 것: 잠깐 기다렸다 다시 본다.
      // 끝내 확인 못 해도 다른 줄에 또 쓰지 않는다(같은 학생이 여러 줄 생기는 것 막기). 남의 내용이 보일 때만 다음 줄로
      for (let i = 0; !mine(cur) && !other(cur) && i < 3; i++) {
        await new Promise((resolve) => setTimeout(resolve, this.readbackWait * (i + 1)));
        cur = await look();
      }
      if (mine(cur)) break;
      if (!other(cur)) {
        // 대개 실제로는 써져 있다: 다른 줄에 또 쓰지는 않고 '확인 필요'로 남긴다(화면의 '다시 확인'으로 확인)
        this.unverified[row] = { ...e };
        this.warnings.push(`확인 필요: 엑셀 ${row}행에 썼지만 저장됐는지 바로 확인하지 못했습니다. 잠시 뒤 '${row}행 다시 확인'을 눌러 주세요.`);
        break;
      }
      used.add(row);
      if (++clashes >= 5) throw new Error('다른 분과 동시에 입력이 겹쳐 저장하지 못했습니다. 새로 읽은 뒤 다시 해 주세요.');
    }
    b.rows.push({ ...e, row });
    return row;
  }

  /** 이 줄을 쓰고 나서 확인하지 못했는지 */
  public isUnverified(row: number): boolean {
    return !!this.unverified[row];
  }

  /** 확인하지 못한 줄에 쓴 내용(다시 확인에서 기록되지 않은 것으로 나오면 입력 칸을 다시 채우는 데 씀) */
  public unverifiedEntry(row: number): IEnrollEntry | undefined {
    const e = this.unverified[row];
    return e ? { ...e } : undefined;
  }

  /**
   * 확인하지 못한 줄을 다시 읽어 본다. 'ok' 내 내용이 있음, 'empty' 비어 있음(다시 기록해야 함),
   * 'other' 다른 내용이 있음(다른 분 줄: 내 것은 다시 기록해야 함), 'unknown' 아직 확인 못 함
   */
  public recheck(row: number): Promise<'ok' | 'empty' | 'other' | 'unknown'> {
    return this.serial(async () => {
      const e = this.unverified[row];
      if (!e) return 'ok';
      const keyF = (['kind', 'id', 'name'] as const).filter((f) => this.cols[f] !== undefined);
      let full: { e: IEnrollEntry | undefined; any: boolean };
      try {
        full = await this.readRowFull(row);
      } catch {
        return 'unknown';
      }
      const cur = full.e;
      const res: 'ok' | 'empty' | 'other' = cur && keyF.every((f) => cur[f] === e[f].trim()) ? 'ok' : !full.any ? 'empty' : 'other';
      delete this.unverified[row];
      // 내 줄이 아니면 화면이 아는 줄 목록에서도 뺀다(빈 줄이면 다음 기록이 이 줄을 쓸 수 있게)
      if (res !== 'ok' && this.book) this.book.rows = this.book.rows.filter((r) => r.row !== row);
      return res;
    });
  }

  /** 그 줄이 지금 화면이 알던 내용 그대로인지(앱이 아는 모든 칸 비교). 아니면 오류 */
  private async ensureSame(old: IEnrollRow): Promise<void> {
    const cur = await this.readRow(old.row);
    const known = FIELDS.filter((f) => this.cols[f] !== undefined);
    if (!cur || !sameStoredEntry(cur, old, known)) throw new Error('그사이 엑셀의 이 줄이 바뀌었습니다. 새로 읽은 뒤 다시 해 주세요.');
  }

  /** 기존 줄 고치기(e가 없으면 지우기). 그 줄이 그사이 바뀌었으면 오류 */
  public update(old: IEnrollRow, e: IEnrollEntry | undefined): Promise<void> {
    return this.serialSession(async () => {
      const b = this.book!;
      if (e) this.checkLength(e);
      await this.ensureSame(old);
      await this.write(old.row, e);
      b.rows = e ? b.rows.map((r) => (r.row === old.row ? { ...e, row: old.row } : r)) : b.rows.filter((r) => r.row !== old.row);
    });
  }

  /** 나이스 처리 표시만 바꾼다(그 칸 하나만 쓴다) */
  public setNeis(old: IEnrollRow, neis: string): Promise<void> {
    return this.serialSession(async () => {
      const b = this.book!;
      const c = this.cols.neis;
      if (c === undefined) throw new Error("엑셀에 '나이스 처리여부' 열이 없어 표시할 수 없습니다. 관리자에게 엑셀 머리글을 확인해 달라고 해 주세요.");
      await this.ensureSame(old);
      await this.withUnprotected(b.sheet, () =>
        this.wb('PATCH', `${this.ws(b, b.sheet)}/range(address='${this.address(old.row, c, c)}')`, { values: [[neis]] })
      );
      b.rows = b.rows.map((r) => (r.row === old.row ? { ...r, neis } : r));
    });
  }
}

/**
 * 학적변동 계정 할 일에 쓸 줄: 올해 시트 + 지난 학년도 시트(year 표시, 1.90.1).
 * 올해 시트가 없으면 noSheet. 지난 학년도 시트가 없으면 그냥 넘어가고, 못 읽으면 prevErr.
 */
export interface IEnrollTodoRow {
  kind: string;
  id: string;
  name: string;
  outDate: string;
  inDate: string;
  row?: number;
  /** 지난 학년도 시트에서 넘어온 줄이면 그 학년도 */
  year?: number;
}

export async function loadEnrollTodoRows(graph: Graph, link: string, year: number): Promise<{ rows: IEnrollTodoRow[]; noSheet: boolean; prevErr?: string }> {
  const pick = (b: IEnrollBook): IEnrollTodoRow[] => b.rows.map((r) => ({ kind: r.kind, id: r.id, name: r.name, outDate: r.outDate, inDate: r.inDate, row: r.row }));
  let prevErr: string | undefined;
  const [cur, prev] = await Promise.all([
    new EnrollmentStore(graph, link).load(undefined, { year }).then(
      (b) => ({ rows: pick(b), noSheet: false }),
      (e) => {
        if (isNoYearSheet(e)) return { rows: [] as IEnrollTodoRow[], noSheet: true };
        throw e;
      }
    ),
    new EnrollmentStore(graph, link)
      .load(undefined, { year: year - 1 })
      .then(pick)
      .catch((e) => {
        if (!isNoYearSheet(e)) prevErr = `지난 ${year - 1}학년도 학적변동 기록을 읽지 못했습니다. 그때 남은 '로그인 막기·계정 삭제' 할 일이 빠져 보일 수 있습니다. ${friendlyError(e)}`;
        return [] as IEnrollTodoRow[];
      })
  ]);
  // 지난 학년도 줄도 모두 넘긴다(재입학 등 '가장 나중 줄'을 바르게 고르려고). 할 일은 막기·삭제(와 기다림)만 남는다(enrollTodo)
  const carried: IEnrollTodoRow[] = prev.map((r) => ({ ...r, year: year - 1 }));
  return { rows: carried.concat(cur.rows), noSheet: cur.noSheet, prevErr };
}

// ---------------------------------------------------------------- Teams 채널 알림

export const CHANNEL_SCOPES = ['ChannelMessage.Send', 'Team.ReadBasic.All', 'Channel.ReadBasic.All'].map(
  (s) => `https://graph.microsoft.com/${s}`
);

/**
 * 채널 기능 단추를 누르자마자(PDF 만들기·첨부 올리기 같은 다른 await 전에) 채널 권한부터 받아 둔다(R4C-8).
 * 브라우저는 클릭과 떨어져 뜨는 창을 막으므로, 늦게 받으면 동의 창이 팝업 차단에 걸려 같은 단추를 다시 눌러도 또 막힐 수 있다.
 * 관리자가 미리 동의했거나 이미 받은 분은 창 없이 바로 끝난다.
 */
export async function askChannelConsent(graph: Pick<Graph, 'askScopes'>): Promise<void> {
  await graph.askScopes(CHANNEL_SCOPES);
}

export interface IChannelRef {
  teamId: string;
  channelId: string;
  teamName: string;
  channelName: string;
}

/** 목록을 다음 쪽(@odata.nextLink)까지 모두 읽는다(E-38: 팀·채널이 많아도 빠지지 않게). 채널 권한으로 읽는다 */
async function allPagesWithScopes<V>(graph: Pick<Graph, 'call'>, path: string): Promise<V[]> {
  const out: V[] = [];
  let next: string | undefined = path;
  for (let i = 0; next && i < 50; i++) {
    const page: { value?: V[]; '@odata.nextLink'?: string } = await graph.call('GET', next, undefined, undefined, CHANNEL_SCOPES);
    out.push(...((page && page.value) || []));
    next = page && page['@odata.nextLink'];
  }
  return out;
}

export async function listMyTeams(graph: Pick<Graph, 'call'>): Promise<{ id: string; displayName: string }[]> {
  const r = await allPagesWithScopes<{ id: string; displayName: string }>(graph, '/me/joinedTeams?$select=id,displayName');
  return r.sort((a, b) => a.displayName.localeCompare(b.displayName, 'ko'));
}

export async function listChannels(graph: Pick<Graph, 'call'>, teamId: string): Promise<{ id: string; displayName: string }[]> {
  return allPagesWithScopes<{ id: string; displayName: string }>(graph, `/teams/${teamId}/channels?$select=id,displayName`);
}

/**
 * 채널 글 올리기 400이 서식(배너·이미지) 때문인지(E-39). 권한·채널 문제로 보이면 서식을 바꿔 다시 올려도 같으니
 * 더 단순한 형식으로 내려가지 않고 그대로 알린다
 */
export function bannerRejected(e: unknown): boolean {
  if (!isStatus(e, 400)) return false;
  const m = `${(e as { code?: string }).code || ''} ${(e as { message?: string }).message || ''}`;
  return !/forbid|permission|unauthori|access.?denied|not.?found|archived|deleted|blocked|readonly|read-only|InvalidAuthenticationToken/i.test(m);
}

export interface IBannerImage {
  /** base64(머리 'data:' 없이) */
  base64: string;
  contentType: string;
  width: number;
  height: number;
}

export type PostResult = 'bannerImage' | 'banner' | 'bannerInlineImage' | 'plain';

/**
 * Teams '알림'(배너) 게시 본문. 배경 이미지가 있으면 uploadedImage(그림 두 장: 원본·잘라낸 것), 없으면 색 배너.
 * 예약 게시는 이 JSON을 목록에 적어 두고 흐름의 'Graph HTTP 요청'이 그대로 보낸다.
 */
export function announcementBody(
  html: string,
  o: { title: string; image?: IBannerImage; files?: { id: string; url: string; name: string }[] }
): Record<string, unknown> {
  const id = `ann${Date.now()}`;
  const files = o.files || [];
  const fileTags = files.map((f) => `<attachment id="${f.id}"></attachment>`).join('');
  const fileAtts = files.map((f) => ({ id: f.id, contentType: 'reference', contentUrl: f.url, name: f.name }));
  const img = o.image;
  const details = img
    ? {
        uploadedImageDetail: {
          originalImage: {
            source: '../hostedContents/1/$value',
            width: img.width,
            height: img.height,
            croppedWidth: img.width,
            croppedHeight: img.height,
            leftMargin: 0,
            topMargin: 0,
            imageContentType: img.contentType
          },
          croppedImage: { source: '../hostedContents/2/$value' }
        }
      }
    : { colorTheme: 'periwinkle' };
  const hosted = (n: string): unknown => ({ '@microsoft.graph.temporaryId': n, contentBytes: img!.base64, contentType: img!.contentType });
  return {
    body: { contentType: 'html', content: `<attachment id="${id}"></attachment>${html}${fileTags}` },
    attachments: [
      {
        id,
        contentType: 'application/vnd.microsoft.teams.messaging-announcementBanner',
        content: JSON.stringify({ title: o.title, cardImageType: img ? 'uploadedImage' : 'colorTheme', cardImageDetails: details })
      },
      ...fileAtts
    ],
    ...(img ? { hostedContents: [hosted('1'), hosted('2')] } : {})
  };
}

/**
 * 채널에 Teams '알림'(배너 공지) 형식으로 올린다. title이 배너 큰 제목이 된다.
 * 배너 형식은 공식 문서에 없는 방식이라, 거절(400)되면 차례로 더 단순한 형식으로 다시 올린다:
 *  배경 이미지 배너 → 색 배너(+이미지는 본문에) → 제목 있는 일반 게시
 */
export async function postToChannel(
  graph: Graph,
  ch: IChannelRef,
  html: string,
  opts?: { title?: string; image?: IBannerImage; files?: { id: string; url: string; name: string }[] }
): Promise<PostResult> {
  const o = opts || {};
  const url = `/teams/${ch.teamId}/channels/${encodeURIComponent(ch.channelId)}/messages`;
  const post = (body: unknown): Promise<unknown> => graph.call('POST', url, body, undefined, CHANNEL_SCOPES);
  const id = `ann${Date.now()}`;
  // 함께 붙일 파일(채널 파일 카드)
  const files = o.files || [];
  const fileTags = files.map((f) => `<attachment id="${f.id}"></attachment>`).join('');
  const fileAtts = files.map((f) => ({ id: f.id, contentType: 'reference', contentUrl: f.url, name: f.name }));
  const banner = (details: unknown, type: string, content: string, hosted?: unknown[]): unknown => ({
    body: { contentType: 'html', content: `<attachment id="${id}"></attachment>${content}${fileTags}` },
    attachments: [
      {
        id,
        contentType: 'application/vnd.microsoft.teams.messaging-announcementBanner',
        content: JSON.stringify({ title: o.title, cardImageType: type, cardImageDetails: details })
      },
      ...fileAtts
    ],
    ...(hosted ? { hostedContents: hosted } : {})
  });
  const hosted = (n: string): unknown => ({
    '@microsoft.graph.temporaryId': n,
    contentBytes: o.image!.base64,
    contentType: o.image!.contentType
  });
  const tryPost = async (body: unknown): Promise<boolean> => {
    try {
      await post(body);
      return true;
    } catch (e) {
      if (bannerRejected(e)) return false;
      throw e;
    }
  };

  if (o.title && o.image) {
    const img = o.image;
    const ok = await tryPost(
      banner(
        {
          uploadedImageDetail: {
            originalImage: {
              source: '../hostedContents/1/$value',
              width: img.width,
              height: img.height,
              croppedWidth: img.width,
              croppedHeight: img.height,
              leftMargin: 0,
              topMargin: 0,
              imageContentType: img.contentType
            },
            croppedImage: { source: '../hostedContents/2/$value' }
          }
        },
        'uploadedImage',
        html,
        [hosted('1'), hosted('2')]
      )
    );
    if (ok) return 'bannerImage';
    const ok2 = await tryPost(
      banner({ colorTheme: 'periwinkle' }, 'colorTheme', `<p><img src="../hostedContents/1/$value" style="max-width:100%"></p>${html}`, [hosted('1')])
    );
    if (ok2) return 'bannerInlineImage';
  }
  if (o.title && !o.image) {
    if (await tryPost(banner({ colorTheme: 'periwinkle' }, 'colorTheme', html))) return 'banner';
  }
  await post({
    ...(o.title ? { subject: o.title } : {}),
    body: { contentType: 'html', content: html + fileTags },
    ...(fileAtts.length ? { attachments: fileAtts } : {})
  });
  return 'plain';
}

/** 그림 파일을 배너 크기(가로 최대 1600px) JPEG로 줄인다 */
export async function prepareBannerImage(file: File): Promise<IBannerImage & { dataUrl: string }> {
  const url = URL.createObjectURL(file);
  try {
    const im = await new Promise<HTMLImageElement>((resolve, reject) => {
      const x = new Image();
      x.onload = () => resolve(x);
      x.onerror = () => reject(new Error('그림을 읽지 못했습니다.'));
      x.src = url;
    });
    const scale = Math.min(1, 1600 / im.naturalWidth);
    const w = Math.round(im.naturalWidth * scale);
    const h = Math.round(im.naturalHeight * scale);
    const c = document.createElement('canvas');
    c.width = w;
    c.height = h;
    const g = c.getContext('2d')!;
    g.fillStyle = '#ffffff';
    g.fillRect(0, 0, w, h);
    g.drawImage(im, 0, 0, w, h);
    const dataUrl = c.toDataURL('image/jpeg', 0.85);
    return { dataUrl, base64: dataUrl.slice(dataUrl.indexOf(',') + 1), contentType: 'image/jpeg', width: w, height: h };
  } finally {
    URL.revokeObjectURL(url);
  }
}

/** 공개 범위로 숨기는 칸을 비운 줄(일반 선생님 화면용, 1.62.0). 원래 줄은 바꾸지 않는다 */
export function maskEnrollRow<T extends IEnrollEntry>(r: T, hidden: readonly ('birth' | 'reason')[]): T {
  if (!hidden.length) return r;
  const out = { ...r };
  hidden.forEach((f) => (out[f] = ''));
  return out;
}

/** 구분별 건수 '전입 1명, 전출 2명' */
export function countLine(entries: IEnrollEntry[]): string {
  const n: Record<string, number> = {};
  for (const e of entries) n[e.kind || '기타'] = (n[e.kind || '기타'] || 0) + 1;
  const order = [...KINDS, '기타'];
  return order
    .filter((k) => n[k])
    .map((k) => `${k} ${n[k]}명`)
    .join(', ');
}

function esc(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/** 채널 글(날짜·건수만, 학생 이름·반은 넣지 않음) */
export function channelHtml(o: { head: string; entries: IEnrollEntry[]; extra?: string; appLink?: string; appName: string }): string {
  const parts = [`<p><b>📋 ${esc(o.head)}</b></p>`];
  const cnt = countLine(o.entries);
  if (cnt) parts.push(`<p>변동 내용: ${esc(cnt)}</p>`);
  if (o.extra && o.extra.trim()) parts.push(`<p>${esc(o.extra.trim()).replace(/\n/g, '<br>')}</p>`);
  parts.push(
    o.appLink
      ? `<p>👉 학생과 반 등 자세한 내용은 <a href="${esc(o.appLink)}">${esc(o.appName)} › 학적변동</a>에서 확인할 수 있습니다.</p>`
      : `<p>👉 학생과 반 등 자세한 내용은 Teams의 '${esc(o.appName)}' 앱 › 학적변동에서 확인할 수 있습니다.</p>`
  );
  parts.push(`<p><span style="color:#888888">이 글은 ${esc(o.appName)} 앱에서 올렸습니다.</span></p>`);
  return parts.join('');
}

/** 앱 바로가기에 '학적변동' 화면을 열도록 표시를 붙인다(Teams 딥링크 subEntityId) */
export function featureLink(appLink: string | undefined, feature: string): string | undefined {
  if (!appLink) return undefined;
  if (appLink.indexOf('teams.microsoft.com/l/entity/') >= 0) {
    const ctx = encodeURIComponent(JSON.stringify({ subEntityId: feature }));
    return `${appLink.split('?')[0]}?context=${ctx}`;
  }
  const u = appLink.split('#')[0];
  return `${u}${u.indexOf('?') >= 0 ? '&' : '?'}feature=${encodeURIComponent(feature)}`;
}

/**
 * '다시 확인'에서 기록되지 않은 것(빈 줄·남의 줄)으로 나왔을 때 입력 칸에 다시 채울 내용(E-34 다시 입력).
 * 입력 칸이 비어 있거나(구분·날짜 기본값만) 같은 학생을 적는 중이면 쓴 내용을 돌려주고,
 * 다른 학생을 적는 중이면 덮지 않게 undefined
 */
export function refillAfterRecheck(form: IEnrollEntry, wrote: IEnrollEntry | undefined, blank: IEnrollEntry): IEnrollEntry | undefined {
  if (!wrote) return undefined;
  const t = (x: string | undefined): string => String(x || '').trim();
  const typed = (Object.keys(form) as (keyof IEnrollEntry)[]).some((k) => k !== 'kind' && k !== 'inDate' && k !== 'to' && t(form[k]) !== t(blank[k]));
  if (!typed) return { ...wrote };
  return t(form.id) === t(wrote.id) && t(form.name) === t(wrote.name) ? { ...wrote, ...form } : undefined;
}
