/**
 * 학사력 일정 넣기(1.75.0): NEIS 학사일정 또는 엑셀을 불러와 학교 '학사력' 계정의 Outlook 일정에 한꺼번에 넣는다.
 *  - 넣기 전에 학사력의 지금 일정과 견주어 같은 날·같은 이름은 '이미 있음'으로 뺀다(두 번 넣지 않기)
 *  - 앱이 넣은 일정에는 보이지 않는 표시(확장 속성)를 달고, 넣은 기록을 설정 폴더에 남겨 '되돌리기'로 앱이 넣은 것만 지운다
 *  - 학사력은 학부모에게 공개되므로 본문·메모는 넣지 않고 제목·날짜만, 하루 종일·알림 없음·'한가함'으로 넣는다
 * 다른 계정의 일정에 쓰려면 Graph 위임 권한 Calendars.ReadWrite.Shared와 넣는 사람의 학사력 편집 권한이 필요하다.
 * 테스트 주소에서는 실제 학사력 대신 로그인한 분의 '학사력(테스트)' 일정에 넣는다(testGuard도 남의 일정 쓰기를 막음).
 */
import type { Graph } from './graph';
import { isStatus, silentScopes } from './graph';
import { TEST_MARK, entraAppWhere, isTestEnv } from './env';

export interface IAcademicSyncSettings {
  /** 학사력 계정 메일 주소 */
  mailbox?: string;
  /** 그 계정의 일정 중 넣을 일정(비면 기본 일정) */
  calendarId?: string;
  calendarName?: string;
}

export const SHARED_CAL_SCOPES = ['https://graph.microsoft.com/Calendars.ReadWrite.Shared'];
export const OWN_CAL_SCOPES = ['https://graph.microsoft.com/Calendars.ReadWrite'];
export const KST = 'Korea Standard Time';
export const TEST_CAL_NAME = `학사력${TEST_MARK}`;
export const SYNC_LOG_FILE = '학사력 넣기 기록.json';
/** 앱이 넣은 일정 표시(확장 속성). 이 표시가 있는 일정만 되돌리기로 지운다 */
export const MARK_PROP = 'String {6f1c7a52-3b0e-4d6a-9a43-2f5d8c1e7b90} Name ReportSorterAcademicSync';
/** 일정 하나가 너무 길면(입력 실수) 막는다 */
export const MAX_SPAN_DAYS = 100;
const MAX_NAME = 200;

export type SyncSource = 'neis' | 'excel';
/** holiday = 공휴일(기본은 안 넣음), off = 휴업일·방학, event = 행사 */
export type SyncKind = 'holiday' | 'off' | 'event';

export interface ISyncItem {
  /** 시작일(YYYY-MM-DD) */
  start: string;
  /** 마지막 날(포함) */
  end: string;
  name: string;
  kind: SyncKind;
  source: SyncSource;
  /** 엑셀 줄 번호(1부터) */
  row?: number;
}

export interface IExisting {
  id?: string;
  start: string;
  end: string;
  name: string;
}

/** new = 새 일정, exists = 같은 날짜에 같은 이름이 이미 있음, moved = 같은 이름이 날짜만 다르게 있음, similar = 같은 날 비슷한 이름이 있음 */
export type PlanState = 'new' | 'exists' | 'moved' | 'similar';

export interface IPlanRow extends ISyncItem {
  key: string;
  state: PlanState;
  /** 이미 있는·비슷한 학사력 일정 이름 */
  match?: string;
  /** 날짜가 다른 같은 일정의 학사력 날짜(moved) */
  matchStart?: string;
  matchEnd?: string;
  /** 처음에 골라 둘지 */
  pick: boolean;
}

// ---------------------------------------------------------------- 날짜

const pad = (n: number): string => (n < 10 ? `0${n}` : String(n));

export function addDays(d: string, n: number): string {
  const x = new Date(`${d}T00:00:00`);
  x.setDate(x.getDate() + n);
  return `${x.getFullYear()}-${pad(x.getMonth() + 1)}-${pad(x.getDate())}`;
}

export function dayCount(a: string, b: string): number {
  return Math.round((Date.parse(`${b}T00:00:00Z`) - Date.parse(`${a}T00:00:00Z`)) / 86400000);
}

function validDay(y: number, m: number, d: number): string | undefined {
  if (!(y >= 2000 && y <= 2100 && m >= 1 && m <= 12 && d >= 1 && d <= 31)) return undefined;
  const x = new Date(Date.UTC(y, m - 1, d));
  if (x.getUTCMonth() !== m - 1 || x.getUTCDate() !== d) return undefined;
  return `${y}-${pad(m)}-${pad(d)}`;
}

/** 학년도의 달 → 연도(3~12월은 그해, 1~2월은 다음 해) */
export function yearOfMonth(schoolYear: number, month: number): number {
  return month >= 3 ? schoolYear : schoolYear + 1;
}

/** 지금 일정을 넣을 학년도: 11월부터는 다음 학년도, 1~2월은 그해 3월에 시작하는 학년도 */
export function defaultSchoolYear(now: Date = new Date()): number {
  const m = now.getMonth() + 1;
  return m >= 11 ? now.getFullYear() + 1 : m <= 2 ? now.getFullYear() : now.getFullYear();
}

/** 학년도 첫날·끝날 */
export function schoolYearRange(y: number): { from: string; to: string } {
  return { from: `${y}-03-01`, to: addDays(`${y + 1}-03-01`, -1) };
}

/**
 * 날짜 한 칸 읽기. 2027-03-02, 2027.3.2., 2027/3/2, 2027년 3월 2일(화), 3/2, 3.2, 3월 2일, 엑셀 날짜 숫자(46448).
 * 연도가 없으면 학년도로 정한다. base가 있으면 '4'(일만)도 base의 달로 읽는다(3.2~4).
 */
export function parseDay(raw: string, schoolYear: number, base?: string): string | undefined {
  let s = (raw || '').trim();
  if (!s) return undefined;
  // 요일·시간 꼬리 떼기: (화), 화요일, 09:00
  s = s
    .replace(/\(\s*[월화수목금토일]\s*\)/g, ' ')
    .replace(/[월화수목금토일]요일/g, ' ')
    .replace(/\s+\d{1,2}:\d{2}(:\d{2})?\s*$/, '')
    .trim();
  let iso = s.match(/^(\d{4})-(\d{2})-(\d{2})T/);
  if (iso) return validDay(+iso[1], +iso[2], +iso[3]);
  iso = s.match(/^(\d{4})(\d{2})(\d{2})$/);
  if (iso) return validDay(+iso[1], +iso[2], +iso[3]);
  if (/^\d{5}(\.\d+)?$/.test(s)) {
    const n = Math.floor(Number(s));
    if (n < 30000 || n > 80000) return undefined;
    const x = new Date(Date.UTC(1899, 11, 30) + n * 86400000);
    return validDay(x.getUTCFullYear(), x.getUTCMonth() + 1, x.getUTCDate());
  }
  let m = s.match(/^(\d{4})\s*[-./년]\s*(\d{1,2})\s*[-./월]\s*(\d{1,2})\s*[.일]?$/);
  if (m) return validDay(+m[1], +m[2], +m[3]);
  m = s.match(/^(\d{2})\s*[-./]\s*(\d{1,2})\s*[-./]\s*(\d{1,2})\.?$/);
  if (m) return validDay(2000 + +m[1], +m[2], +m[3]);
  m = s.match(/^(\d{1,2})\s*[-./월]\s*(\d{1,2})\s*[.일]?$/);
  if (m) return validDay(yearOfMonth(schoolYear, +m[1]), +m[1], +m[2]);
  m = s.match(/^(\d{1,2})\s*일?$/);
  if (m && base) {
    const by = +base.slice(0, 4);
    const bm = +base.slice(5, 7);
    const d = +m[1];
    // 3.30~2 처럼 끝 날이 더 작으면 다음 달
    const same = validDay(by, bm, d);
    if (same && same >= base) return same;
    const nm = bm === 12 ? 1 : bm + 1;
    return validDay(bm === 12 ? by + 1 : by, nm, d);
  }
  return undefined;
}

/** '3.2~3.4', '2027-03-02 ~ 03-04', '3/2-3/4' → [시작, 끝]. 물결·대시 앞뒤로 나눈다 */
export function parseRange(raw: string, schoolYear: number): { start?: string; end?: string; error?: string } {
  const s = (raw || '').trim();
  if (!s) return {};
  // '3/2-3/4'·'3.2-4'처럼 짧은 날짜끼리는 붙은 '-'도 범위로 본다(2027-03-02 같은 날짜는 그대로)
  const short = /^\d{1,2}\s*[./월]\s*\d{1,2}\s*일?\s*-\s*\d{1,2}(\s*[./월]\s*\d{1,2}\s*일?)?$/.test(s);
  const parts = s.split(short ? /\s*-\s*/ : /\s*(?:~|∼|〜|～|–|—)\s*|\s+-\s+/);
  if (parts.length > 2) return { error: `날짜 '${s}'를 읽지 못했습니다.` };
  const start = parseDay(parts[0], schoolYear);
  if (!start) return { error: `날짜 '${parts[0]}'를 읽지 못했습니다.` };
  if (parts.length === 1) return { start, end: start };
  const end = parseDay(parts[1], schoolYear, start) || parseDay(parts[1], schoolYear);
  if (!end) return { error: `끝 날짜 '${parts[1]}'를 읽지 못했습니다.` };
  return { start, end };
}

// ---------------------------------------------------------------- 이름

export function cleanName(s: string): string {
  const t = Array.from(s || '')
    .map((c) => (c.charCodeAt(0) < 32 || c.charCodeAt(0) === 127 ? ' ' : c))
    .join('')
    .replace(/\s+/g, ' ')
    .trim();
  return t.length > MAX_NAME ? `${t.slice(0, MAX_NAME - 1)}…` : t;
}

/** 견주기용: 띄어쓰기·괄호·문장 부호를 뺀 소문자 */
export function normName(s: string): string {
  return (s || '')
    .toLowerCase()
    .replace(/[\s()[\]{}<>〈〉《》「」『』【】·.,:;'"‘’“”!?~\-_/\\|*#]/g, '');
}

// ---------------------------------------------------------------- NEIS

/** NEIS 학년별 표시(ONE_GRADE_EVENT_YN…) → '(1·2학년)'. 모든 학년이거나 표시가 없으면 빈 글 */
export function gradeSuffix(r: { [k: string]: string }, name: string): string {
  if (/학년/.test(name)) return '';
  const keys = ['ONE_GRADE_EVENT_YN', 'TW_GRADE_EVENT_YN', 'THREE_GRADE_EVENT_YN'];
  const ys = keys.map((k) => (r[k] || '').trim().toUpperCase());
  const yes = ys.map((v, i) => (v === 'Y' ? i + 1 : 0)).filter((x) => x);
  if (!yes.length || yes.length === keys.length) return '';
  if (!ys.some((v) => v === 'N')) return '';
  return ` (${yes.join('·')}학년)`;
}

const isWeekend = (d: string): boolean => {
  const w = new Date(`${d}T00:00:00`).getDay();
  return w === 0 || w === 6;
};

const BRIDGE_NAME = /방학|휴업|연휴/;

/**
 * NEIS 학사일정 줄 → 넣을 일정. 토요휴업일은 뺀다.
 * 같은 이름이 이어지는 날(사이가 주말·공휴일뿐이면 이어진 것으로 봄)은 여러 날 일정 하나로 합친다(여름방학, 기말고사 등).
 */
export function neisToItems(rows: { [k: string]: string }[]): ISyncItem[] {
  const holidays: { [d: string]: boolean } = {};
  const seen: { [k: string]: ISyncItem } = {};
  for (const r of rows) {
    const ymd = (r.AA_YMD || '').trim();
    if (!/^\d{8}$/.test(ymd)) continue;
    const date = validDay(+ymd.slice(0, 4), +ymd.slice(4, 6), +ymd.slice(6, 8));
    if (!date) continue;
    const base = cleanName(r.EVENT_NM || '');
    if (!base || base === '토요휴업일') continue;
    const sub = r.SBTR_DD_SC_NM || '';
    const kind: SyncKind = /공휴일/.test(sub) ? 'holiday' : /휴업일/.test(sub) || /방학/.test(base) ? 'off' : 'event';
    if (kind === 'holiday') holidays[date] = true;
    const name = cleanName(base + gradeSuffix(r, base));
    const k = `${date}|${normName(name)}`;
    if (!seen[k]) seen[k] = { start: date, end: date, name, kind, source: 'neis' };
  }
  const days = Object.keys(seen).map((k) => seen[k]);
  // 이름별로 날짜순 → 이어지면 합치기
  days.sort((a, b) => (normName(a.name) < normName(b.name) ? -1 : normName(a.name) > normName(b.name) ? 1 : a.start < b.start ? -1 : 1));
  const out: ISyncItem[] = [];
  for (const d of days) {
    const last = out[out.length - 1];
    const joined = last && normName(last.name) === normName(d.name) && last.kind === d.kind && d.start > last.end;
    // 바로 다음 날이면 잇고, 주말·공휴일을 건너 잇는 것은 방학·휴업·연휴만(시험·상담은 주말에 보이지 않게 따로)
    if (joined && (dayCount(last.end, d.start) === 1 || (BRIDGE_NAME.test(d.name) && bridge(last.end, d.start, holidays)))) {
      last.end = d.start;
      continue;
    }
    out.push({ ...d });
  }
  return sortItems(out);
}

/** a 다음 날부터 b 전날까지가 모두 주말·공휴일이면(또는 바로 다음 날이면) 이어진 것 */
function bridge(a: string, b: string, holidays: { [d: string]: boolean }): boolean {
  const gap = dayCount(a, b);
  if (gap < 1 || gap > 5) return false;
  for (let d = addDays(a, 1); d < b; d = addDays(d, 1)) if (!isWeekend(d) && !holidays[d]) return false;
  return true;
}

export function sortItems<T extends ISyncItem>(list: T[]): T[] {
  return list.sort((a, b) => (a.start !== b.start ? (a.start < b.start ? -1 : 1) : a.end !== b.end ? (a.end < b.end ? -1 : 1) : a.name < b.name ? -1 : a.name > b.name ? 1 : 0));
}

// ---------------------------------------------------------------- 엑셀

export interface IExcelParse {
  items: ISyncItem[];
  /** 읽지 못한 줄(줄 번호는 엑셀 기준, 1부터) */
  errors: { row: number; msg: string }[];
  /** 같은 줄이 두 번 이상 있어 하나로 친 수 */
  dupes: number;
  /** 머리글 줄(1부터) */
  headerRow?: number;
}

export const EXCEL_HEADERS = ['시작 날짜', '끝 날짜', '일정 이름', '대상'];

const START_H = /시작|날짜|일자|일시|기간|^날$/;
const END_H = /끝|종료|마침|까지/;
const NAME_H = /일정|행사|제목|내용|학사|이름/;
const TARGET_H = /대상|학년/;
const KIND_H = /구분|종류/;

function findHeader(rows: string[][]): { row: number; start: number; end: number; name: number; target: number; kind: number } | undefined {
  for (let r = 0; r < Math.min(rows.length, 15); r++) {
    const cells = rows[r].map((c) => (c || '').replace(/\s+/g, ''));
    const end = cells.findIndex((c) => !!c && END_H.test(c));
    const start = cells.findIndex((c, i) => !!c && i !== end && START_H.test(c));
    const name = cells.findIndex((c, i) => !!c && i !== start && i !== end && NAME_H.test(c) && !START_H.test(c));
    if (start < 0 || name < 0) continue;
    const target = cells.findIndex((c, i) => !!c && i !== start && i !== end && i !== name && TARGET_H.test(c));
    const kind = cells.findIndex((c, i) => !!c && i !== start && i !== end && i !== name && i !== target && KIND_H.test(c));
    return { row: r, start, end, name, target, kind };
  }
  return undefined;
}

/** 엑셀 시트(셀 글 2차원 배열) → 넣을 일정. 머리글: 시작 날짜·끝 날짜(없어도 됨)·일정 이름·대상(없어도 됨) */
export function excelToItems(rows: string[][], schoolYear: number): IExcelParse {
  const h = findHeader(rows);
  if (!h) return { items: [], errors: [{ row: 0, msg: "머리글(날짜·일정 이름)을 찾지 못했습니다. '빈 양식 받기'의 모양대로 첫 줄에 머리글을 적어 주세요." }], dupes: 0 };
  const items: ISyncItem[] = [];
  const errors: { row: number; msg: string }[] = [];
  const keys: { [k: string]: boolean } = {};
  let dupes = 0;
  for (let r = h.row + 1; r < rows.length; r++) {
    const row = rows[r] || [];
    const at = (i: number): string => (i >= 0 ? (row[i] || '').trim() : '');
    const rawStart = at(h.start);
    const rawEnd = at(h.end);
    let name = cleanName(at(h.name));
    if (!rawStart && !rawEnd && !name) continue;
    const line = r + 1;
    if (!name) {
      errors.push({ row: line, msg: '일정 이름이 비어 있습니다.' });
      continue;
    }
    if (!rawStart) {
      errors.push({ row: line, msg: `'${name}'의 날짜가 비어 있습니다.` });
      continue;
    }
    const rg = parseRange(rawStart, schoolYear);
    if (rg.error || !rg.start) {
      errors.push({ row: line, msg: rg.error || '날짜를 읽지 못했습니다.' });
      continue;
    }
    let end = rg.end || rg.start;
    if (rawEnd) {
      const e = parseDay(rawEnd, schoolYear, rg.start) || parseDay(rawEnd, schoolYear);
      if (!e) {
        errors.push({ row: line, msg: `끝 날짜 '${rawEnd}'를 읽지 못했습니다.` });
        continue;
      }
      end = e;
    }
    if (end < rg.start) {
      errors.push({ row: line, msg: `'${name}'의 끝 날짜(${end})가 시작 날짜(${rg.start})보다 앞입니다.` });
      continue;
    }
    if (dayCount(rg.start, end) + 1 > MAX_SPAN_DAYS) {
      errors.push({ row: line, msg: `'${name}'이(가) ${dayCount(rg.start, end) + 1}일이나 됩니다. 날짜를 확인해 주세요(${MAX_SPAN_DAYS}일까지).` });
      continue;
    }
    const target = cleanName(at(h.target));
    if (target && !/^(전체|전교생?|공통|모두|전학년|전\s*학년|-)$/.test(target) && name.indexOf(target) < 0) name = cleanName(`${name} (${target})`);
    const kindText = at(h.kind);
    const kind: SyncKind = /공휴일/.test(kindText) ? 'holiday' : /휴업|방학/.test(kindText) || /방학|휴업일/.test(name) ? 'off' : 'event';
    const k = `${rg.start}|${end}|${normName(name)}`;
    if (keys[k]) {
      dupes++;
      continue;
    }
    keys[k] = true;
    items.push({ start: rg.start, end, name, kind, source: 'excel', row: line });
  }
  return { items: sortItems(items), errors, dupes, headerRow: h.row + 1 };
}

/**
 * 엑셀의 모든 시트 → 넣을 일정. 학기·달마다 시트를 나눈 파일이면 일정이 나온 시트를 모두 합친다(names = 합친 시트가 둘 이상이면 그 이름).
 * 머리글(날짜·일정 이름)이 없는 시트('작성 방법' 등)는 일정 시트가 아니라 넘어간다
 */
export function workbookToItems(sheets: { name: string; rows: string[][] }[], schoolYear: number): IExcelParse & { names?: string[] } {
  const all = sheets.map((s) => ({ name: s.name, r: excelToItems(s.rows, schoolYear) }));
  const used = all.filter((x) => x.r.headerRow !== undefined);
  const got = used.filter((x) => x.r.items.length);
  if (!used.length) return all.length ? all[0].r : { items: [], errors: [], dupes: 0 };
  if (used.length === 1) return used[0].r;
  const items: ISyncItem[] = [];
  const keys: { [k: string]: boolean } = {};
  let dupes = 0;
  used.forEach((x) => {
    dupes += x.r.dupes;
    x.r.items.forEach((it) => {
      const k = `${it.start}|${it.end}|${normName(it.name)}`;
      if (keys[k]) dupes++;
      else items.push(it);
      keys[k] = true;
    });
  });
  return {
    items: sortItems(items),
    errors: ([] as IExcelParse['errors']).concat(...used.map((x) => x.r.errors.map((e) => ({ row: e.row, msg: `[${x.name} 시트] ${e.msg}` })))),
    dupes,
    headerRow: used[0].r.headerRow,
    ...(got.length > 1 ? { names: got.map((x) => x.name) } : {})
  };
}

/** 빈 양식(작성 예시 몇 줄) */
export function excelTemplateRows(schoolYear: number): string[][] {
  const y = schoolYear;
  return [
    EXCEL_HEADERS,
    [`${y}-03-02`, '', '입학식·시업식', ''],
    [`${y}-03-02`, '', '1학기 개학', ''],
    [`${y}-04-27`, `${y}-04-30`, '1학기 중간고사', ''],
    [`${y}-05-01`, '', '재량휴업일', ''],
    [`${y}-06-04`, '', '모의고사', '3학년'],
    [`${y}-07-24`, `${y}-08-16`, '여름방학', '']
  ];
}

// ---------------------------------------------------------------- 견주기

/**
 * 넣을 일정과 학사력의 지금 일정을 견준다.
 * 같은 날짜에(겹치는 날) 이름이 같으면 이미 있음, 한쪽 이름이 다른 쪽을 품으면 비슷함.
 * 처음 고르기: 새 일정 중 공휴일이 아닌 것.
 */
export function planRows(items: ISyncItem[], existing: IExisting[]): IPlanRow[] {
  const rows: IPlanRow[] = [];
  const used: { [k: string]: boolean } = {};
  for (const it of sortItems(items.slice())) {
    const n = normName(it.name);
    const key = `${it.start}|${it.end}|${n}`;
    if (used[key]) continue;
    used[key] = true;
    const overlap = existing.filter((e) => e.start <= it.end && e.end >= it.start);
    const same = overlap.find((e) => normName(e.name) === n && e.start === it.start && e.end === it.end);
    // 같은 이름이 겹치는 날짜에, 또는 앞뒤 3주 안에 다른 날짜로 있으면 '날짜 다름'(일정이 바뀐 것일 수 있음)
    const moved = same
      ? undefined
      : existing.find((e) => normName(e.name) === n && Math.abs(dayCount(e.start, it.start)) <= 21);
    let state: PlanState = 'new';
    let match: string | undefined;
    let matchStart: string | undefined;
    let matchEnd: string | undefined;
    if (same) {
      state = 'exists';
      match = same.name;
    } else if (moved) {
      state = 'moved';
      match = moved.name;
      matchStart = moved.start;
      matchEnd = moved.end;
    } else {
      const sim = overlap.find((e) => {
        const m = normName(e.name);
        return m.length >= 2 && n.length >= 2 && (m.indexOf(n) >= 0 || n.indexOf(m) >= 0);
      });
      if (sim) {
        state = 'similar';
        match = sim.name;
      }
    }
    rows.push({ ...it, key, state, match, matchStart, matchEnd, pick: state === 'new' && it.kind !== 'holiday' });
  }
  return rows;
}

// ---------------------------------------------------------------- Graph 일정

export interface ICalTarget {
  /** '/users/{메일}/calendars/{id}' 또는 '/me/calendars/{id}' */
  base: string;
  /** 화면에 보일 이름 */
  label: string;
  test: boolean;
}

export function hasTarget(s: IAcademicSyncSettings | undefined): boolean {
  return !!(s && s.mailbox && s.mailbox.trim());
}

const enc = encodeURIComponent;

export function targetBase(s: IAcademicSyncSettings): string {
  const mb = enc((s.mailbox || '').trim().toLowerCase());
  return s.calendarId ? `/users/${mb}/calendars/${enc(s.calendarId)}` : `/users/${mb}/calendar`;
}

export function scopesFor(t: ICalTarget): string[] {
  return t.test ? OWN_CAL_SCOPES : SHARED_CAL_SCOPES;
}

export interface ICalendarInfo {
  id: string;
  name: string;
  canEdit?: boolean;
  isDefaultCalendar?: boolean;
}

type Caller = Pick<Graph, 'call'>;

/** 학사력 계정의 일정 목록(넣을 일정 고르기). 권한이 없으면 오류 */
export async function listCalendars(graph: Caller, mailbox: string): Promise<ICalendarInfo[]> {
  const r = await graph.call<{ value: ICalendarInfo[] }>(
    'GET',
    `/users/${enc(mailbox.trim().toLowerCase())}/calendars?$select=id,name,canEdit,isDefaultCalendar&$top=100`,
    undefined,
    undefined,
    SHARED_CAL_SCOPES
  );
  return (r.value || []).filter((c) => c && c.id);
}

/** 테스트 주소: 내 일정 중 '학사력(테스트)'(없으면 만든다) */
export async function ensureTestCalendar(graph: Caller): Promise<ICalTarget> {
  const r = await graph.call<{ value: ICalendarInfo[] }>('GET', '/me/calendars?$select=id,name&$top=100', undefined, undefined, OWN_CAL_SCOPES);
  let cal = (r.value || []).find((c) => c.name === TEST_CAL_NAME);
  if (!cal) cal = await graph.call<ICalendarInfo>('POST', '/me/calendars', { name: TEST_CAL_NAME }, undefined, OWN_CAL_SCOPES);
  return { base: `/me/calendars/${enc(cal.id)}`, label: `내 일정 '${TEST_CAL_NAME}'`, test: true };
}

/** 지금 환경에서 넣을 곳 */
export async function resolveTarget(graph: Caller, s: IAcademicSyncSettings | undefined): Promise<ICalTarget> {
  if (isTestEnv()) return ensureTestCalendar(graph);
  if (!s || !hasTarget(s)) throw new Error('학사력 계정이 아직 정해지지 않았습니다. 위에서 학사력 계정을 먼저 정해 주세요.');
  return { base: targetBase(s), label: `학사력(${s.mailbox}${s.calendarId && s.calendarName ? ` › ${s.calendarName}` : ''})`, test: false };
}

interface IGraphEvent {
  id: string;
  subject?: string;
  isAllDay?: boolean;
  isCancelled?: boolean;
  start?: { dateTime?: string };
  end?: { dateTime?: string };
  singleValueExtendedProperties?: { id: string; value: string }[];
  createdDateTime?: string;
  lastModifiedDateTime?: string;
  sensitivity?: string;
}

/** Graph 일정(한국 시간으로 받은 것) → 날짜 범위. 하루 종일은 끝이 다음 날 0시라 하루 뺀다 */
export function eventDays(e: IGraphEvent): IExisting | undefined {
  const s = e.start && e.start.dateTime;
  if (!s || e.isCancelled) return undefined;
  const start = s.slice(0, 10);
  const endRaw = (e.end && e.end.dateTime) || s;
  let end = endRaw.slice(0, 10);
  if ((e.isAllDay || endRaw.slice(11, 19) === '00:00:00') && end > start) end = addDays(end, -1);
  if (end < start) end = start;
  return { id: e.id, start, end, name: (e.subject || '').trim() };
}

/** '날짜가 다름'을 찾으려고 앞뒤 3주를 더 읽는다 */
export const MOVE_WINDOW = 21;

/** 학사력의 from~to 일정(되풀이 일정은 펼쳐서) */
export async function loadExisting(
  graph: Caller,
  t: ICalTarget,
  from: string,
  to: string,
  /** 학교 학사력 읽기(1.84.0): 동의 창 없이(silent), 비공개 일정 빼기 */
  opt: { scopes?: string[]; skipPrivate?: boolean } = {}
): Promise<IExisting[]> {
  const out: IExisting[] = [];
  const at = (d: string): string => enc(`${d}T00:00:00+09:00`);
  let next: string | undefined = `${t.base}/calendarView?startDateTime=${at(from)}&endDateTime=${at(addDays(to, 1))}&$select=id,subject,isAllDay,isCancelled,start,end${opt.skipPrivate ? ',sensitivity' : ''}&$top=500`;
  for (let i = 0; next; i++) {
    if (i >= 60) throw new Error('학사력 일정이 너무 많아 다 읽지 못했습니다. 불러올 기간을 줄여 주세요.');
    const page: { value?: IGraphEvent[]; '@odata.nextLink'?: string } = await graph.call('GET', next, undefined, { Prefer: `outlook.timezone="${KST}"` }, opt.scopes || scopesFor(t));
    for (const e of page.value || []) {
      // 비공개·기밀 일정은 공개 학사력(ICS)에도 제목이 나가지 않으므로 앱에서도 뺀다
      if (opt.skipPrivate && e.sensitivity && e.sensitivity !== 'normal') continue;
      const d = eventDays(e);
      if (d) out.push(d);
    }
    next = page['@odata.nextLink'];
  }
  return out;
}

/** 넣을 일정 본문: 하루 종일·알림 없음·한가함, 본문 없음, 앱 표시 */
export function eventPayload(it: ISyncItem, batch: string, index?: number): Record<string, unknown> {
  return {
    // 서버가 처리한 뒤 다시 보내도(503 재시도) 두 번 생기지 않게
    ...(index !== undefined ? { transactionId: `rs-${batch}-${index}` } : {}),
    subject: it.name,
    isAllDay: true,
    start: { dateTime: `${it.start}T00:00:00`, timeZone: KST },
    end: { dateTime: `${addDays(it.end, 1)}T00:00:00`, timeZone: KST },
    showAs: 'free',
    isReminderOn: false,
    responseRequested: false,
    singleValueExtendedProperties: [{ id: MARK_PROP, value: batch }]
  };
}

export interface ISyncedEvent {
  id: string;
  start: string;
  end: string;
  name: string;
}

export interface ISyncBatch {
  id: string;
  at: string;
  by: string;
  /** 넣은 분 메일(테스트 묶음은 본인만 되돌림) */
  byMail?: string;
  source: SyncSource;
  /** 넣은 곳(화면 표시) */
  target: string;
  base: string;
  test?: boolean;
  events: ISyncedEvent[];
  /** 되돌린 때 */
  undoneAt?: string;
  /** 되돌리기에서 남겨 둔 일정(선생님이 고친 것 등) */
  kept?: number;
}

export interface ISyncLog {
  batches: ISyncBatch[];
}

export const MAX_BATCHES = 100;

export function newBatchId(now: Date = new Date()): string {
  return `${now.getTime().toString(36)}-${Math.random().toString(36).slice(2, 8)}`;
}

/** 기록에 묶음 하나를 넣거나 바꾼다(최근 것이 앞, 오래된 것은 버림) */
/** 기록에서 묶음 하나를 뺀다(한 개도 넣지 못한 묶음) */
export function removeBatch(log: ISyncLog | undefined, id: string): ISyncLog {
  return { batches: ((log && Array.isArray(log.batches) ? log.batches : []) as ISyncBatch[]).filter((x) => x && x.id !== id) };
}

export function upsertBatch(log: ISyncLog | undefined, b: ISyncBatch): ISyncLog {
  const list = ((log && Array.isArray(log.batches) ? log.batches : []) as ISyncBatch[]).filter((x) => x && x.id !== b.id);
  return { batches: [b, ...list].slice(0, MAX_BATCHES) };
}

/** 읽은 기록이 이상한 모양이면 빈 기록으로 */
export function cleanLog(x: unknown): ISyncLog {
  const o = x as ISyncLog | undefined;
  if (!o || !Array.isArray(o.batches)) return { batches: [] };
  return {
    batches: o.batches.filter((b) => b && typeof b.id === 'string' && Array.isArray(b.events)).map((b) => ({ ...b, events: b.events.filter((e) => e && typeof e.id === 'string') }))
  };
}

export interface ICreateResult {
  created: ISyncedEvent[];
  failed: { item: ISyncItem; msg: string }[];
  /** 멈춤(stop)으로 넣지 않은 것 */
  skipped: number;
}

/**
 * 고른 일정을 넣는다. 동시에 2개씩(사서함 동시 요청 한도). 하나가 실패해도 나머지는 넣고, 권한 오류(403)면 바로 멈춘다(모두 같은 이유로 실패하므로).
 * onProgress는 넣을 때마다, onSaved는 10개마다 불러 기록을 저장하게 한다.
 */
export async function createEvents(
  graph: Caller,
  t: ICalTarget,
  items: ISyncItem[],
  batch: string,
  opt: { onProgress?: (done: number, total: number) => void; onChunk?: (created: ISyncedEvent[]) => Promise<void>; stop?: () => boolean } = {}
): Promise<ICreateResult> {
  const created: ISyncedEvent[] = [];
  const failed: { item: ISyncItem; msg: string }[] = [];
  let next = 0;
  let done = 0;
  const stopState: { fatal?: string } = {};
  let chain: Promise<void> = Promise.resolve();
  const halt = (msg: string): void => {
    stopState.fatal = msg;
  };
  let lastSaved = 0;
  const worker = async (): Promise<void> => {
    while (next < items.length && !stopState.fatal && !(opt.stop && opt.stop())) {
      const idx = next++;
      const it = items[idx];
      try {
        const r = await graph.call<{ id: string }>('POST', `${t.base}/events`, eventPayload(it, batch, idx), { Prefer: `outlook.timezone="${KST}"` }, scopesFor(t));
        created.push({ id: r.id, start: it.start, end: it.end, name: it.name });
      } catch (e) {
        const msg = syncError(e);
        failed.push({ item: it, msg });
        if (isStatus(e, 403) || isStatus(e, 401) || isStatus(e, 404)) halt(msg);
      }
      done++;
      if (opt.onProgress) opt.onProgress(done, items.length);
      if (opt.onChunk && created.length - lastSaved >= 10) {
        lastSaved = created.length;
        const snap = created.slice();
        // 저장은 한 줄로 세운다(늦게 끝난 옛 저장이 새 저장을 덮지 않게)
        chain = chain.then(() => (opt.onChunk ? opt.onChunk(snap) : undefined)).catch(() => undefined);
      }
    }
  };
  await Promise.all([worker(), worker()]);
  await chain;
  return { created, failed, skipped: items.length - done };
}

export interface IUndoResult {
  deleted: number;
  /** 이미 없던 것 */
  gone: number;
  /** 선생님이 이름·날짜를 고쳤거나 앱 표시가 없어 남겨 둔 것 */
  kept: ISyncedEvent[];
  failed: { ev: ISyncedEvent; msg: string }[];
  /** 앱 표시로 기록에 없는 일정을 찾지 못함(기록에 있는 것만 지움) */
  markSearchFailed?: boolean;
}

/** 이 묶음 표시가 달린 일정(기록에 없는 것까지 찾기: 기록 저장이 실패했을 때) */
export async function findMarked(graph: Caller, base: string, batch: string, scopes: string[]): Promise<IGraphEvent[]> {
  const f = enc(`singleValueExtendedProperties/any(ep: ep/id eq '${MARK_PROP}' and ep/value eq '${batch.replace(/'/g, "''")}')`);
  const out: IGraphEvent[] = [];
  let next: string | undefined = `${base}/events?$filter=${f}&$select=id,subject,isAllDay,start,end,createdDateTime,lastModifiedDateTime&$top=200`;
  for (let i = 0; next && i < 30; i++) {
    const page: { value?: IGraphEvent[]; '@odata.nextLink'?: string } = await graph.call('GET', next, undefined, { Prefer: `outlook.timezone="${KST}"` }, scopes);
    out.push(...(page.value || []));
    next = page['@odata.nextLink'];
  }
  return out;
}

/** 테스트 묶음은 내 일정('/me/calendars/…')만 되돌린다 */
export function undoBlocked(b: ISyncBatch, test: boolean, myMail: string): string | undefined {
  if (!test) return b.test ? '테스트 주소에서 넣은 기록입니다.' : undefined;
  if (!b.test || b.base.indexOf('/me/calendars/') !== 0) return '운영 학사력에 넣은 기록은 테스트 주소에서 되돌릴 수 없습니다.';
  if (b.byMail && myMail && b.byMail.toLowerCase() !== myMail.toLowerCase()) return '다른 선생님이 자기 일정에 넣은 테스트 기록입니다.';
  return undefined;
}

/**
 * 묶음 되돌리기: 앱 표시가 이 묶음이고 이름·날짜가 넣을 때 그대로인 일정만 지운다.
 * 먼저 일정(달력)에 닿는지 확인하고, 닿지 않으면 아무것도 바꾸지 않고 오류를 낸다(404를 '이미 지움'으로 세어 기록이 닫히는 것 막기).
 * 기록에 없는 일정도 표시로 찾아 지운다(만든 뒤 고치지 않은 것만).
 */
export async function undoBatch(graph: Caller, b: ISyncBatch, scopes: string[], onProgress?: (done: number, total: number) => void): Promise<IUndoResult> {
  const res: IUndoResult = { deleted: 0, gone: 0, kept: [], failed: [] };
  const calPath = b.base;
  await graph.call('GET', `${calPath}?$select=id`, undefined, undefined, scopes);
  const known = b.events.slice();
  let extra: IGraphEvent[] = [];
  try {
    extra = (await findMarked(graph, b.base, b.id, scopes)).filter((e) => !known.some((k) => k.id === e.id));
  } catch {
    // 표시로 찾기를 못 해도 기록에 있는 것은 되돌린다(화면에 알리고 묶음은 닫지 않음)
    res.markSearchFailed = true;
  }
  const total = known.length + extra.length;
  let i = 0;
  for (const ev of known) {
    i++;
    const path = `${b.base}/events/${enc(ev.id)}`;
    try {
      const cur = await graph.call<IGraphEvent>(
        'GET',
        `${path}?$select=id,subject,isAllDay,start,end&$expand=singleValueExtendedProperties($filter=id eq '${MARK_PROP}')`,
        undefined,
        { Prefer: `outlook.timezone="${KST}"` },
        scopes
      );
      const mark = (cur.singleValueExtendedProperties || []).find((p) => p.id.toLowerCase() === MARK_PROP.toLowerCase());
      const d = eventDays(cur);
      if (!mark || mark.value !== b.id || !d || d.start !== ev.start || d.end !== ev.end || normName(d.name) !== normName(ev.name)) {
        res.kept.push(ev);
      } else {
        await graph.call('DELETE', path, undefined, undefined, scopes);
        res.deleted++;
      }
    } catch (e) {
      if (isStatus(e, 404)) res.gone++;
      else {
        res.failed.push({ ev, msg: syncError(e) });
        if (isStatus(e, 403) || isStatus(e, 401)) {
          // 권한 문제면 나머지도 같으니 멈춘다
          for (const rest of known.slice(i)) res.failed.push({ ev: rest, msg: syncError(e) });
          if (onProgress) onProgress(total, total);
          return res;
        }
      }
    }
    if (onProgress) onProgress(i, total);
  }
  for (const e of extra) {
    i++;
    const d = eventDays(e);
    const ev: ISyncedEvent = { id: e.id, start: d ? d.start : '', end: d ? d.end : '', name: (e.subject || '').trim() };
    const c = Date.parse(e.createdDateTime || '');
    const m = Date.parse(e.lastModifiedDateTime || '');
    // 만든 뒤 10분 넘게 지나 고친 흔적이 있으면 선생님이 고친 것으로 보고 남긴다
    if (!isNaN(c) && !isNaN(m) && m - c > 10 * 60000) res.kept.push(ev);
    else
      try {
        await graph.call('DELETE', `${b.base}/events/${enc(e.id)}`, undefined, undefined, scopes);
        res.deleted++;
      } catch (er) {
        if (isStatus(er, 404)) res.gone++;
        else res.failed.push({ ev, msg: syncError(er) });
      }
    if (onProgress) onProgress(i, total);
  }
  return res;
}

/** 학사력 쓰기 오류를 관리자가 할 일로 바꾼다 */
export function syncError(e: unknown): string {
  const err = e as { status?: number; message?: string; code?: string };
  const m = (err && err.message) || String(e);
  const code = (err && err.code) || '';
  if (code === 'testGuard') return m;
  if (/user_cancelled|popup_window_error|BrowserAuthError/i.test(m)) return '권한 확인 창이 닫혀 진행하지 못했습니다. 다시 눌러 주세요.';
  if (/AADSTS65001|consent|interaction_required|AADSTS90094/i.test(m))
    return `학사력에 쓸 권한(Calendars.ReadWrite.Shared)이 아직 없습니다. ${entraAppWhere()}에 Microsoft Graph 위임 권한 Calendars.ReadWrite.Shared를 추가하고 '관리자 동의 허용'을 눌러 주세요. 그 뒤 앱을 완전히 닫았다 다시 열어 주세요.`;
  if (err && (err.status === 404 || /ErrorInvalidUser|MailboxNotEnabled|ResourceNotFound|ErrorItemNotFound/i.test(code)))
    return '학사력 계정이나 일정을 찾지 못했습니다. 메일 주소가 맞는지, 학사력 계정이 이 선생님께 일정 공유를 끊지 않았는지 확인해 주세요.';
  if (err && (err.status === 403 || err.status === 401 || /ErrorAccessDenied|AccessDenied/i.test(code)))
    return `학사력 일정에 쓸 권한이 없습니다. ① 앱 권한: ${entraAppWhere()}에 위임 권한 Calendars.ReadWrite.Shared 추가·'관리자 동의 허용', ② 학사력 계정이 이 선생님께 일정 '편집' 권한을 공유했는지 확인해 주세요.`;
  if (err && (err.status === 429 || err.status === 503 || err.status === 504)) return '요청이 많아 Microsoft 서버가 잠시 쉬어 가라고 합니다. 1~2분 뒤 다시 해 주세요.';
  if (err && err.status === 0) return '인터넷 연결이 끊겼습니다. 연결을 확인하고 다시 해 주세요.';
  if (err && typeof err.status === 'number' && err.status >= 500) return `Microsoft 서버에 잠시 문제가 생겼습니다. 잠시 뒤 다시 해 주세요. (오류 ${err.status})`;
  return /[가-힣]/.test(m) ? m : `일정을 처리하지 못했습니다. (${m})`;
}

/** 메일 주소 모양 */
export function looksLikeMail(s: string): boolean {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test((s || '').trim());
}

export interface ICheckResult {
  ok: boolean;
  lines: { ok: boolean; text: string }[];
}

/** 학사력 연결 점검(아무것도 쓰지 않음): 일정에 닿는지, 편집 권한, 앱 표시로 찾기가 되는지 */
export async function checkConnection(graph: Caller, s: IAcademicSyncSettings): Promise<ICheckResult> {
  const lines: { ok: boolean; text: string }[] = [];
  const base = targetBase(s);
  try {
    await graph.call('GET', `${base}?$select=id`, undefined, undefined, SHARED_CAL_SCOPES);
    lines.push({ ok: true, text: '학사력 일정에 연결됩니다.' });
  } catch (e) {
    lines.push({ ok: false, text: syncError(e) });
    return { ok: false, lines };
  }
  try {
    const list = await listCalendars(graph, s.mailbox || '');
    const c = s.calendarId ? list.find((x) => x.id === s.calendarId) : list.find((x) => x.isDefaultCalendar);
    if (c && c.canEdit === false) lines.push({ ok: false, text: "이 일정에 편집 권한이 없습니다. 학사력 계정에서 '편집 가능'으로 공유해 주세요." });
    else lines.push({ ok: true, text: '일정을 넣고 지울 수 있습니다.' });
  } catch (e) {
    lines.push({ ok: false, text: `일정 목록을 읽지 못했습니다. ${syncError(e)}` });
  }
  try {
    await findMarked(graph, base, `check-${Date.now()}`, SHARED_CAL_SCOPES);
    lines.push({ ok: true, text: '앱이 넣은 일정을 찾을 수 있습니다(되돌리기 준비됨).' });
  } catch (e) {
    lines.push({ ok: false, text: `앱이 넣은 일정을 찾지 못합니다. 되돌리기는 기록에 적힌 일정만 됩니다. (${syncError(e)})` });
  }
  return { ok: lines.every((l) => l.ok), lines };
}

// ---------------------------------------------------------------- 학교 학사력 바로 읽기(1.84.0)

/**
 * 학사력 계정 일정을 Graph로 바로 읽는다(이번 주 학사일정·당번 정하기 비고·아침 채팅).
 * 모든 선생님이 쓰므로 동의 창을 띄우지 않고(silent) Calendars.ReadWrite.Shared(학사력 일정 넣기와 같은 권한)로 읽는다.
 * 웹 버전(Teams 앱) 전용: SPFx 빌드는 추가 권한 토큰을 받지 못하므로 ReportSorter가 등록하지 않는다(예비만).
 * 결과는 이 기기·이 사용자 것으로 15분 보관하고, 권한·공유가 없어 실패하면 15분 동안 다시 묻지 않는다(그때는 ICS 주소·학사력.json으로).
 */
export const DIRECT_CACHE_PREFIX = 'rs.calg.';
const DIRECT_TTL = 15 * 60000;
const BLOCK_TTL = 15 * 60000;
type CalRow = { start: string; end: string; name: string };
const blockState: { v?: { key: string; msg: string; at: number } } = {};
const setBlocked = (v: { key: string; msg: string; at: number } | undefined): void => {
  blockState.v = v;
};
/** 같은 기간을 동시에 여러 화면이 부르면 Graph는 한 번만 */
const inflight = new Map<string, Promise<CalRow[]>>();
/** 보관분을 지운 차례: 지우기 전에 시작한 읽기가 늦게 끝나도 옛 값을 보관하지 않게 */
const era = { n: 0 };

export function directKey(s: IAcademicSyncSettings | undefined): string {
  return s && hasTarget(s) ? `${(s.mailbox || '').trim().toLowerCase()}|${s.calendarId || ''}` : '';
}

/** 잠시 다시 묻지 않을 실패(권한 없음·공유 없음·동의 필요). 401(토큰 만료 직후)·로그인 필요는 곧 풀리므로 넣지 않는다 */
export function permanentCalFail(e: unknown): boolean {
  const m = ((e as Error) && (e as Error).message) || String(e);
  return isStatus(e, 403) || isStatus(e, 404) || /AADSTS65001|consent|AADSTS90094/i.test(m);
}

/** 바로 읽기 실패 문구(읽기 기준, 관리 › 바로 읽기 확인에 나옴) */
export function calReadError(e: unknown): string {
  const err = e as { status?: number; message?: string; code?: string };
  const m = (err && err.message) || String(e);
  const code = (err && err.code) || '';
  if (/AADSTS65001|consent|AADSTS90094/i.test(m))
    return `앱이 학사력을 읽을 권한을 아직 받지 못했습니다. ${entraAppWhere()}에서 Calendars.ReadWrite.Shared를 추가하고 '관리자 동의 허용'을 눌러 주세요.`;
  if (/interaction_required|InteractionRequired|login_required|no_account/i.test(m) || (err && err.status === 401)) return '로그인이 만료되었습니다. 앱을 닫았다 다시 열어 주세요.';
  if (err && (err.status === 404 || /ErrorInvalidUser|MailboxNotEnabled|ResourceNotFound|ErrorItemNotFound/i.test(code)))
    return '학사력 계정이나 일정을 찾지 못했습니다. 메일 주소가 맞는지, 학사력 계정이 이 계정에 일정을 공유했는지 확인해 주세요.';
  if (err && (err.status === 403 || /ErrorAccessDenied|AccessDenied/i.test(code)))
    return "학사력 계정이 이 계정에 일정을 공유하지 않았습니다. 학사력 계정의 Outlook › 일정 › 공유에서 전 교직원(또는 이 분)에게 '보기' 이상 권한을 주세요.";
  return syncError(e);
}

function readCache(key: string, now: number): CalRow[] | undefined {
  try {
    const hit = window.localStorage.getItem(key);
    if (!hit) return undefined;
    const c = JSON.parse(hit) as { at: number; v: CalRow[] };
    if (c && typeof c.at === 'number' && Array.isArray(c.v) && now - c.at >= 0 && now - c.at < DIRECT_TTL) return c.v;
  } catch {
    // 캐시를 못 쓰면 그냥 읽는다
  }
  return undefined;
}

function cacheKeys(): string[] {
  const keys: string[] = [];
  try {
    const ls = window.localStorage;
    for (let i = 0; i < ls.length; i++) {
      const k = ls.key(i);
      if (k && k.indexOf(DIRECT_CACHE_PREFIX) === 0) keys.push(k);
    }
  } catch {
    // 없으면 넘어간다
  }
  return keys;
}

function writeCache(key: string, v: CalRow[], now: number): void {
  try {
    // 지난 보관분은 쓸 때 같이 지운다(아침 채팅 기간이 날마다 바뀌어 쌓이지 않게)
    cacheKeys().forEach((k) => {
      if (k !== key && !readCache(k, now)) window.localStorage.removeItem(k);
    });
    window.localStorage.setItem(key, JSON.stringify({ at: now, v }));
  } catch {
    // 저장 공간이 없으면 넘어간다
  }
}

/** 학사력을 넣거나 되돌린 뒤·바로 읽기 확인 뒤: 이 기기의 바로 읽기 보관분을 지운다 */
export function clearDirectCache(): void {
  setBlocked(undefined);
  inflight.clear();
  era.n++;
  try {
    cacheKeys().forEach((k) => window.localStorage.removeItem(k));
  } catch {
    // 없으면 넘어간다
  }
}

/** 시험용: 실패 기억·동시 읽기 지우기 */
export function resetDirectBlock(): void {
  setBlocked(undefined);
  inflight.clear();
}

/**
 * from~to 학사력 일정(하루 종일·여러 날 포함). fresh면 보관분·실패 기억을 무시하고 바로 읽고, 되면 이 기기 보관분을 모두 새로 받게 지운다(관리 › 바로 읽기 확인).
 * user(로그인한 분)를 보관 키에 넣어 같은 기기를 쓰는 다른 선생님에게 보이지 않게 한다. 학사력 계정이 정해지지 않았으면 오류.
 */
export async function readSchoolCalendar(
  graph: Caller,
  s: IAcademicSyncSettings | undefined,
  from: string,
  to: string,
  opt: { fresh?: boolean; now?: number; user?: string } = {}
): Promise<CalRow[]> {
  const key = directKey(s);
  if (!key) throw new Error('학사력 계정이 정해지지 않았습니다.');
  const now = opt.now !== undefined ? opt.now : Date.now();
  const blocked = blockState.v;
  if (!opt.fresh && blocked && blocked.key === key) {
    if (now - blocked.at >= 0 && now - blocked.at < BLOCK_TTL) throw new Error(blocked.msg);
    setBlocked(undefined);
  }
  const ck = `${DIRECT_CACHE_PREFIX}${(opt.user || '').trim().toLowerCase()}|${key}|${from}|${to}`;
  if (!opt.fresh) {
    const hit = readCache(ck, now);
    if (hit) return hit;
    const same = inflight.get(ck);
    if (same) return same;
  }
  const myEra = era.n;
  const job = (async (): Promise<CalRow[]> => {
    try {
      const list = await loadExisting(graph, { base: targetBase(s!), label: '', test: false }, from, to, { scopes: silentScopes(SHARED_CAL_SCOPES), skipPrivate: true });
      const v = list.filter((e) => !!e.name).map((e) => ({ start: e.start, end: e.end, name: e.name }));
      if (opt.fresh) clearDirectCache();
      if (opt.fresh || myEra === era.n) writeCache(ck, v, now);
      setBlocked(undefined);
      return v;
    } catch (e) {
      const msg = calReadError(e);
      if (permanentCalFail(e)) setBlocked({ key, msg, at: now });
      throw new Error(msg);
    }
  })();
  if (opt.fresh) return job;
  inflight.set(ck, job);
  const done = (): void => {
    if (inflight.get(ck) === job) inflight.delete(ck);
  };
  job.then(done, done);
  return job;
}
