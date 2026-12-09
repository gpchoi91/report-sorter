import { Graph, isStatus } from './graph';
import { IHomeroom, IStudent } from './classify';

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
}

// ---------------------------------------------------------------- 날짜

/** 엑셀 날짜 일련번호 → 'YYYY-MM-DD' */
export function serialToIso(n: number): string {
  const d = new Date(Date.UTC(1899, 11, 30) + Math.round(n) * 86400000);
  return d.toISOString().slice(0, 10);
}

export function isoToSerial(iso: string): number {
  const m = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(iso);
  if (!m) return NaN;
  return (Date.UTC(+m[1], +m[2] - 1, +m[3]) - Date.UTC(1899, 11, 30)) / 86400000;
}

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

/** 성명이 같은 학생(앞뒤 빈칸·가운데 빈칸 무시) */
export function studentsByName(students: IStudent[], name: string): IStudent[] {
  const n = name.replace(/\s/g, '');
  return n ? students.filter((s) => s.name.replace(/\s/g, '') === n) : [];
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

/** 한 줄을 엑셀 칸 값(B~L 순서)으로. 날짜는 일련번호, 학번은 숫자 */
export function entryToCells(e: IEnrollEntry, cols: Partial<Record<Field, number>>, firstCol: number, width: number): (string | number)[] {
  const out: (string | number)[] = [];
  for (let i = 0; i < width; i++) out.push('');
  for (const f of FIELDS) {
    const c = cols[f];
    if (c === undefined) continue;
    let v: string | number = (e as unknown as Record<string, string>)[f] || '';
    if (DATE_FIELDS.indexOf(f) >= 0 && v) {
      const n = isoToSerial(String(v));
      v = isNaN(n) ? String(v) : n;
    } else if (f === 'id' && /^\d{5}$/.test(String(v))) v = Number(v);
    out[c - firstCol] = v;
  }
  return out;
}

// ---------------------------------------------------------------- Graph(엑셀 온라인)

interface IUsedRange {
  address: string;
  values: Cell[][];
  text: string[][];
}

const STATUS_SHEET = '학적변동 현황';

export class EnrollmentStore {
  private cols: Partial<Record<Field, number>> = {};
  private width = 11;
  public book: IEnrollBook | undefined;

  constructor(private graph: Graph, private shareUrl: string) {}

  private base(b: { driveId: string; itemId: string }): string {
    return `/drives/${b.driveId}/items/${b.itemId}/workbook`;
  }

  private ws(b: { driveId: string; itemId: string }, sheet: string): string {
    return `${this.base(b)}/worksheets/${encodeURIComponent(sheet.replace(/'/g, "''"))}`;
  }

  private async used(b: { driveId: string; itemId: string }, sheet: string): Promise<IUsedRange> {
    return this.graph.call<IUsedRange>('GET', `${this.ws(b, sheet)}/usedRange(valuesOnly=true)?$select=address,values,text`);
  }

  public async load(want?: string): Promise<IEnrollBook> {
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
    const lastCol = Math.max(...FIELDS.map((f) => (this.cols[f] !== undefined ? this.cols[f]! : 0)));
    this.width = lastCol - p.firstCol + 1;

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
      lastRow: p.headRow + 298,
      rows: p.rows,
      sheets: names.filter((n) => n !== STATUS_SHEET),
      pickCell,
      tables: summary.tables,
      check: summary.check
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
      await this.withUnprotected(STATUS_SHEET, () =>
        this.graph.call('PATCH', `${this.ws(b, STATUS_SHEET)}/range(address='${cell}')`, { values: [[name]] })
      );
    }
    return this.load(name);
  }

  private address(row: number): string {
    const b = this.book!;
    return `${colName(b.firstCol)}${row}:${colName(b.firstCol + this.width - 1)}${row}`;
  }

  private async readRow(row: number): Promise<{ kind: string; id: string; name: string } | undefined> {
    const b = this.book!;
    const r = await this.graph.call<{ values: Cell[][] }>('GET', `${this.ws(b, b.sheet)}/range(address='${this.address(row)}')?$select=values`);
    const vals = (r.values && r.values[0]) || [];
    const at = (f: Field): string => (this.cols[f] !== undefined ? str(vals[this.cols[f]! - b.firstCol]) : '');
    const e = { kind: at('kind'), id: at('id'), name: at('name') };
    return e.kind || e.id || e.name ? e : undefined;
  }

  /**
   * 시트 보호(암호 없음)가 걸려 있으면 잠깐 풀고 쓴 뒤 같은 옵션으로 다시 건다.
   * 입력 칸이 잠긴 채 보호된 시트는 엑셀 온라인 API로도 쓸 수 없기 때문이다.
   */
  private async withUnprotected<T>(sheet: string, fn: () => Promise<T>): Promise<T> {
    const b = this.book!;
    const prot = await this.graph
      .call<{ protected: boolean; options?: Record<string, unknown> }>('GET', `${this.ws(b, sheet)}/protection`)
      .catch(() => undefined);
    if (!prot || !prot.protected) return fn();
    try {
      await this.graph.call('POST', `${this.ws(b, sheet)}/protection/unprotect`, {});
    } catch (e) {
      throw new Error(
        `'${sheet}' 시트가 보호되어 있어 쓸 수 없습니다. 보호에 암호가 걸려 있으면 엑셀에서 보호를 풀거나 입력 칸(B3:L300)의 잠금을 해제해 주세요. (${(e as Error).message})`
      );
    }
    try {
      return await fn();
    } finally {
      const options = { ...(prot.options || {}) };
      await this.graph.call('POST', `${this.ws(b, sheet)}/protection/protect`, { options }).catch(() =>
        this.graph.call('POST', `${this.ws(b, sheet)}/protection/protect`, {}).catch(() => undefined)
      );
    }
  }

  private async write(row: number, e: IEnrollEntry | undefined): Promise<void> {
    const b = this.book!;
    const values = e ? [entryToCells(e, this.cols, b.firstCol, this.width)] : [new Array(this.width).fill('')];
    await this.withUnprotected(b.sheet, () =>
      this.graph.call('PATCH', `${this.ws(b, b.sheet)}/range(address='${this.address(row)}')`, { values })
    );
  }

  /** 다음 빈 줄에 추가하고 그 행 번호를 돌려준다 */
  public async add(e: IEnrollEntry): Promise<number> {
    const b = this.book!;
    const used = new Set(b.rows.map((r) => r.row));
    let row = b.headRow + 1;
    while (used.has(row) && row <= b.lastRow) row++;
    if (row > b.lastRow) throw new Error(`입력표가 가득 찼습니다(${b.lastRow}행까지).`);
    // 그사이 다른 사람이 같은 줄에 썼는지 한 번 더 본다
    for (let tries = 0; tries < 20; tries++) {
      const cur = await this.readRow(row);
      if (!cur) break;
      used.add(row);
      while (used.has(row) && row <= b.lastRow) row++;
      if (row > b.lastRow) throw new Error(`입력표가 가득 찼습니다(${b.lastRow}행까지).`);
    }
    await this.write(row, e);
    b.rows.push({ ...e, row });
    return row;
  }

  /** 기존 줄 고치기. 그 줄이 그사이 바뀌었으면 오류 */
  public async update(old: IEnrollRow, e: IEnrollEntry | undefined): Promise<void> {
    const b = this.book!;
    const cur = await this.readRow(old.row);
    if (!cur || cur.id !== old.id || cur.name !== old.name)
      throw new Error('그사이 엑셀의 이 줄이 바뀌었습니다. 새로 고친 뒤 다시 해 주세요.');
    await this.write(old.row, e);
    b.rows = e ? b.rows.map((r) => (r.row === old.row ? { ...e, row: old.row } : r)) : b.rows.filter((r) => r.row !== old.row);
  }
}

// ---------------------------------------------------------------- Teams 채널 알림

export const CHANNEL_SCOPES = ['ChannelMessage.Send', 'Team.ReadBasic.All', 'Channel.ReadBasic.All'].map(
  (s) => `https://graph.microsoft.com/${s}`
);

export interface IChannelRef {
  teamId: string;
  channelId: string;
  teamName: string;
  channelName: string;
}

export async function listMyTeams(graph: Graph): Promise<{ id: string; displayName: string }[]> {
  const r = await graph.call<{ value: { id: string; displayName: string }[] }>('GET', '/me/joinedTeams?$select=id,displayName', undefined, undefined, CHANNEL_SCOPES);
  return r.value.sort((a, b) => a.displayName.localeCompare(b.displayName, 'ko'));
}

export async function listChannels(graph: Graph, teamId: string): Promise<{ id: string; displayName: string }[]> {
  const r = await graph.call<{ value: { id: string; displayName: string }[] }>(
    'GET',
    `/teams/${teamId}/channels?$select=id,displayName`,
    undefined,
    undefined,
    CHANNEL_SCOPES
  );
  return r.value;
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
      if (isStatus(e, 400)) return false;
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
