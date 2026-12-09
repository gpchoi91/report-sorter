import { Graph, friendlyError } from './graph';
import { offDayOf } from './holidays';
import { IStoreLocation } from './store';
import { colName, isoToSerial, rangeStart, toIso } from './enrollment';
import { sameTeacher } from './timetable';
import { IAppConfig, IAppData, IAppSettings, IPerson, isAdmin } from './config';

/**
 * 지도 당번(경건반 감독·중식지도·아침 정문지도).
 *
 * 당번표는 앱 설정 폴더의 '지도 당번표.xlsx' 하나에 둔다.
 *  - '당번표' 시트: 한 줄 = 한 사람의 당번(날짜·요일·지도·자리·선생님·비고).
 *    자리(인원)는 담당자가 앱에서 늘리고 줄이므로 열을 바꿀 필요가 없도록 줄로 쌓는다.
 *    달별로 한눈에 보는 표는 앱에서 보고, 인쇄용 엑셀로 내려받는다.
 *  - '선생님' 시트: 이름·이메일(이름 고르기 목록) + 지도별 당번 횟수(수식)
 *  - '변경 요청' 시트: 선생님이 낸 변경 요청과 담당자의 수락·거절 기록
 */

export interface IDutySlot {
  name: string;
  /** 위치·시간·할 일(안내에 함께 나감) */
  desc?: string;
}

export interface IDutyKind {
  key: string;
  /** 화면·엑셀 '지도' 칸에 쓰는 이름 */
  name: string;
  short: string;
  icon: string;
  color: string;
  /** 담당자가 정하기 전 자리 */
  defaults: string[];
}

export const DUTY_KINDS: IDutyKind[] = [
  { key: 'chapel', name: '경건반 감독', short: '경건반', icon: '🙏', color: '#7c3aed', defaults: ['감독 1', '감독 2', '감독 3'] },
  { key: 'lunch', name: '중식지도', short: '중식지도', icon: '🍱', color: '#d97706', defaults: ['지도 1', '지도 2'] },
  { key: 'gate', name: '아침 정문지도', short: '정문지도', icon: '🚪', color: '#0891b2', defaults: ['정문', '상생문'] }
];

/** 1.40까지 쓰던 하나로 합친 당번표(나눠 옮길 때만 읽음) */
export const DUTY_FILE = '지도 당번표.xlsx';
/** 1.41부터 지도마다 따로: '경건반 당번표.xlsx'·'중식지도 당번표.xlsx'·'정문지도 당번표.xlsx' */
export const dutyFileOf = (k: IDutyKind): string => `${k.short} 당번표.xlsx`;
export const ROSTER_SHEET = '당번표';
export const ROSTER_HEADERS = ['날짜', '요일', '지도', '자리', '선생님', '비고'];
export const TEACHER_SHEET = '선생님';
/** 지도마다 들어가는 선생님 시트: '경건반 선생님'·'중식지도 선생님'·'정문지도 선생님' */
export const kindSheet = (k: IDutyKind): string => `${k.short} 선생님`;
export const KIND_SHEET_ROWS = 300;
export const REQUEST_SHEET = '변경 요청';
export const REQUEST_HEADERS = [
  '번호',
  '요청 일시',
  '지도',
  '날짜',
  '자리',
  '요청 선생님',
  '요청 이메일',
  '바꿀 선생님',
  '바꿀 이메일',
  '맞바꿀 날짜',
  '사유',
  '상태',
  '처리 선생님',
  '처리 일시',
  '답변'
];

export function kindOf(keyOrName: string): IDutyKind | undefined {
  const t = (keyOrName || '').trim();
  return DUTY_KINDS.find((k) => k.key === t || k.name === t || k.short === t);
}

/** 당번 칸 열쇠: '지도/자리' */
export function sk(kindKey: string, slot: string): string {
  return `${kindKey}/${slot}`;
}

export function splitKey(key: string): { kind: IDutyKind | undefined; slot: string } {
  const i = key.indexOf('/');
  return { kind: kindOf(key.slice(0, i)), slot: key.slice(i + 1) };
}

// ---------------------------------------------------------------- 설정·권한

/** 이 지도의 자리(담당자가 정한 것, 없으면 기본) */
export function slotsOf(settings: IAppSettings, kind: IDutyKind): IDutySlot[] {
  const s = settings.duty && settings.duty.slots && settings.duty.slots[kind.key];
  return s ? s : kind.defaults.map((name) => ({ name }));
}

export function slotDesc(settings: IAppSettings, kind: IDutyKind, slot: string): string {
  const s = slotsOf(settings, kind).find((x) => x.name === slot);
  return (s && s.desc) || '';
}

/** 지도별 담당자(없으면 빈 목록 → 관리자만) */
/** 자동 허락으로 처리한 요청의 '처리한 분' 칸 */
export const AUTO_BY = '자동 허락';

/** 이 지도에 자동 허락이 켜져 있나 */
export function autoAcceptOn(settings: IAppSettings, kind: string): boolean {
  return !!(settings.duty && settings.duty.autoAccept && settings.duty.autoAccept[kind]);
}

export function dutyManagers(settings: IAppSettings, kind: string): IPerson[] {
  return (settings.duty && settings.duty.managers && settings.duty.managers[kind]) || [];
}

function samePerson(p: IPerson, mail: string, myName: string): boolean {
  return p.email ? p.email.trim().toLowerCase() === mail : p.name.trim() === myName;
}

/** 이 지도를 맡을 수 있는지(관리자는 언제나). kind를 빼면 어느 지도든 하나라도 */
export function isDutyManager(cfg: IAppConfig, data: Pick<IAppData, 'me' | 'settings'>, myName: string, kind?: string): boolean {
  if (isAdmin(cfg, data)) return true;
  const mail = (data.me.mail || data.me.userPrincipalName || '').toLowerCase();
  const kinds = kind ? [kind] : DUTY_KINDS.map((k) => k.key);
  return kinds.some((k) => dutyManagers(data.settings, k).some((p) => samePerson(p, mail, myName)));
}

// ---------------------------------------------------------------- 날짜

const DOW = ['일', '월', '화', '수', '목', '금', '토'];

function parseIso(iso: string): Date {
  const [y, m, d] = iso.split('-').map(Number);
  return new Date(y, m - 1, d);
}

function iso(d: Date): string {
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}

export function dowOf(isoDate: string): string {
  return DOW[parseIso(isoDate).getDay()];
}

/** '12월 10일(수)' */
export function dayLabel(isoDate: string): string {
  const d = parseIso(isoDate);
  return `${d.getMonth() + 1}월 ${d.getDate()}일(${DOW[d.getDay()]})`;
}

/** '12/10(수)' */
export function shortDay(isoDate: string): string {
  const d = parseIso(isoDate);
  return `${d.getMonth() + 1}/${d.getDate()}(${DOW[d.getDay()]})`;
}

export function addDays(isoDate: string, n: number): string {
  const d = parseIso(isoDate);
  d.setDate(d.getDate() + n);
  return iso(d);
}

/** from~to(포함) 사이 평일(고른 요일만: 1=월 … 5=금) */
export function weekdays(from: string, to: string, days: number[] = [1, 2, 3, 4, 5]): string[] {
  const out: string[] = [];
  if (!from || !to || from > to) return out;
  for (let d = parseIso(from); iso(d) <= to; d.setDate(d.getDate() + 1)) if (days.indexOf(d.getDay()) >= 0) out.push(iso(d));
  return out;
}

/** 'YYYY-MM' → 그 달 첫날·마지막 날 */
export function monthRange(month: string): { from: string; to: string } {
  const [y, m] = month.split('-').map(Number);
  return { from: iso(new Date(y, m - 1, 1)), to: iso(new Date(y, m, 0)) };
}

export function shiftMonth(month: string, n: number): string {
  const [y, m] = month.split('-').map(Number);
  const d = new Date(y, m - 1 + n, 1);
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`;
}

/** 다음 주 월~금(오늘이 주말이면 바로 다음 월요일부터) */
export function nextWeek(today: string): { from: string; to: string } {
  const d = parseIso(today);
  const add = (8 - d.getDay()) % 7 || 7;
  const from = addDays(today, add);
  return { from, to: addDays(from, 4) };
}

/** 공휴일 표(holidays.ts)의 쉬는 날 */
const krOff = (d: string): boolean => !!offDayOf(d);

/**
 * 당번 날의 n일 전(주말·쉬는 날은 세지 않음: 월요일의 1일 전 = 금요일, 금요일이 공휴일이면 목요일). 0이면 그날.
 * off = 쉬는 날인지(기본: 공휴일 표). 담당자가 정한 쉬는 날까지 보려면 offDayOf(d, offDays)를 넘긴다
 */
export function schoolDaysBefore(date: string, n: number, off: (d: string) => boolean = krOff): string {
  let d = date;
  let left = n;
  // 쉬는 날이 길게 이어져도 끝나도록(한 달 넘게는 거슬러 가지 않음)
  for (let guard = 0; left > 0 && guard < 60; guard++) {
    d = addDays(d, -1);
    const w = parseIso(d).getDay();
    if (w !== 0 && w !== 6 && !off(d)) left--;
  }
  return d;
}

// ---------------------------------------------------------------- 엑셀 읽기

type Cell = string | number | boolean | null;

export interface IDutyDay {
  date: string;
  /** '지도/자리' → 선생님 이름 */
  cells: { [key: string]: string };
  /** '지도/자리' → 엑셀 행 번호(1부터) */
  rows: { [key: string]: number };
  note: string;
}

export interface IRosterLayout {
  headRow: number;
  firstCol: number;
  lastCol: number;
  lastRow: number;
  /** 0부터 센 열 번호 */
  date: number;
  dow?: number;
  kind: number;
  slot: number;
  teacher: number;
  note?: number;
}

const str = (v: Cell | undefined): string => (v === null || v === undefined ? '' : String(v)).trim();

/** '당번표' 시트 usedRange → 날짜별 당번 */
export function parseRoster(values: Cell[][], address: string): { days: IDutyDay[]; layout: IRosterLayout } {
  const st = rangeStart(address);
  let h = -1;
  for (let r = 0; r < Math.min(values.length, 6) && h < 0; r++) {
    const row = values[r].map((v) => str(v));
    if (row.indexOf('날짜') >= 0 && row.indexOf('선생님') >= 0) h = r;
  }
  if (h < 0) throw new Error(`'${ROSTER_SHEET}' 시트에서 '날짜'·'선생님' 머리글을 찾지 못했습니다.`);
  const head = values[h].map((v) => str(v));
  const at = (name: string): number | undefined => {
    const i = head.indexOf(name);
    return i >= 0 ? st.col + i : undefined;
  };
  for (const need of ['날짜', '지도', '자리', '선생님'])
    if (at(need) === undefined) throw new Error(`'${ROSTER_SHEET}' 시트에 '${need}' 머리글이 없습니다.`);
  const L: IRosterLayout = {
    headRow: st.row + h,
    firstCol: st.col,
    lastCol: st.col + head.length - 1,
    lastRow: st.row + values.length - 1,
    date: at('날짜')!,
    dow: at('요일'),
    kind: at('지도')!,
    slot: at('자리')!,
    teacher: at('선생님')!,
    note: at('비고')
  };
  const byDate: { [d: string]: IDutyDay } = {};
  for (let r = h + 1; r < values.length; r++) {
    const row = values[r];
    const cell = (c: number | undefined): Cell | undefined => (c === undefined ? undefined : row[c - st.col]);
    const date = toIso(cell(L.date));
    if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) continue;
    const day = byDate[date] || (byDate[date] = { date, cells: {}, rows: {}, note: '' });
    const note = str(cell(L.note));
    if (note && !day.note) day.note = note;
    const kind = kindOf(str(cell(L.kind)));
    const slot = str(cell(L.slot));
    if (!kind || !slot) continue;
    const key = sk(kind.key, slot);
    const name = str(cell(L.teacher));
    // 같은 자리가 두 줄이면 먼저 이름이 있는 줄
    if (day.rows[key] === undefined || (!day.cells[key] && name)) {
      day.rows[key] = st.row + r;
      if (name) day.cells[key] = name;
      else delete day.cells[key];
    }
  }
  const days = Object.keys(byDate)
    .sort()
    .map((d) => byDate[d]);
  return { days, layout: L };
}

export interface IDutyTeacher {
  name: string;
  email: string;
}

/** '선생님' 시트 → 이름·이메일 */
export function parseTeacherSheet(values: Cell[][]): IDutyTeacher[] {
  const out: IDutyTeacher[] = [];
  let start = 0;
  if (values.length && str(values[0][0]) === '이름') start = 1;
  for (let r = start; r < values.length; r++) {
    const name = str(values[r][0]);
    if (name) out.push({ name, email: str(values[r][1]) });
  }
  return out;
}

/**
 * 요청 상태. '처리 중' = 담당자(또는 자동 허락)가 수락하는 동안 잠깐 걸어 두는 표시(다른 분의 동시 처리 막기).
 * '확인 필요' = 엑셀 상태 칸에 앱이 모르는 글자가 적혀 있음(원래 글자는 rawStatus)
 */
export type RequestStatus = '대기' | '수락' | '거절' | '취소' | '처리 중' | '확인 필요';

const KNOWN_STATUS: string[] = ['대기', '수락', '거절', '취소', '처리 중'];

/** 아직 끝나지 않은 요청(겹침·중복 검사 대상) */
export function isOpenRequest(r: Pick<IDutyRequest, 'status'>): boolean {
  return r.status === '대기' || r.status === '처리 중';
}

/** 요청한 분이 지울 수 있는 요청(대기·취소·거절). 수락·처리 중·확인 필요는 기록으로 남긴다 */
export function removableRequest(r: Pick<IDutyRequest, 'status'>): boolean {
  return r.status === '대기' || r.status === '취소' || r.status === '거절';
}

/** 수락 중 표시(처리 중)의 답변 칸에 잠깐 넣는 표: '#처리중:시각-임의값' */
export const CLAIM_MARK = '#처리중:';
/** 이보다 오래된 '처리 중'은 멈춘 것으로 보고 다른 분이 이어서 처리할 수 있다 */
export const CLAIM_STALE_MS = 3 * 60 * 1000;
/** 기기 시계 차이 여유: 표의 시각은 건 사람 기기 시계라, 멈춤 판정에는 이만큼 더 기다린다(양보 판정은 그대로) */
export const CLAIM_CLOCK_SLACK_MS = 5 * 60 * 1000;
/** 화면 안내용: 몇 분 지나면 멈춘 것으로 보나 */
export const CLAIM_STUCK_MIN = Math.round((CLAIM_STALE_MS + CLAIM_CLOCK_SLACK_MS) / 60000);

function claimTime(r: Pick<IDutyRequest, 'answer'>): number {
  if (r.answer.indexOf(CLAIM_MARK) !== 0) return 0;
  return Number(r.answer.slice(CLAIM_MARK.length).split('-')[0]) || 0;
}

/** '처리 중' 표시가 멈춘 지 오래됐나(창을 닫는 등으로 끝나지 못함) */
export function claimStale(r: Pick<IDutyRequest, 'answer'>, now: number = Date.now()): boolean {
  const t = claimTime(r);
  const limit = CLAIM_STALE_MS + CLAIM_CLOCK_SLACK_MS;
  // 건 기기 시계가 많이 빠르면(표 시각이 한참 미래) 영영 잠기지 않게 같은 여유로 끊는다
  return !t || now - t > limit || t - now > limit;
}

/** 화면에 보일 답변(처리 중 표는 숨김) */
export function shownAnswer(r: Pick<IDutyRequest, 'answer'>): string {
  return r.answer.indexOf(CLAIM_MARK) === 0 ? '' : r.answer;
}

export interface IDutyRequest {
  row: number;
  id: string;
  at: string;
  /** 지도 이름(예: '아침 정문지도') */
  kind: string;
  date: string;
  slot: string;
  from: string;
  fromEmail: string;
  to: string;
  toEmail: string;
  swapDate: string;
  reason: string;
  status: RequestStatus;
  /** 상태 칸 원래 글자(비었으면 '', 모르는 글자면 그 글자) */
  rawStatus?: string;
  by: string;
  byAt: string;
  answer: string;
  /** 멈춘 '처리 중'을 취소·거절하면서 당번표를 원래대로 되돌린 칸 수(저장소가 돌려줄 때만) */
  reverted?: number;
}

export interface IRequestLayout {
  headRow: number;
  firstCol: number;
  /** 머리글 → 0부터 센 열 */
  cols: { [head: string]: number };
  lastRow: number;
}

export const REQ_FIELDS: { [head: string]: keyof IDutyRequest } = {
  번호: 'id',
  '요청 일시': 'at',
  지도: 'kind',
  날짜: 'date',
  자리: 'slot',
  '요청 선생님': 'from',
  '요청 이메일': 'fromEmail',
  '바꿀 선생님': 'to',
  '바꿀 이메일': 'toEmail',
  '맞바꿀 날짜': 'swapDate',
  사유: 'reason',
  상태: 'status',
  '처리 선생님': 'by',
  '처리 일시': 'byAt',
  답변: 'answer'
};

/** 엑셀이 날짜 숫자(46364.565…)로 바꿔 둔 일시 → 'YYYY-MM-DD HH:MM'. 글자면 그대로 */
export function stampOf(v: Cell): string {
  const n = typeof v === 'number' ? v : /^\d{5}(\.\d+)?$/.test(str(v)) ? Number(str(v)) : NaN;
  if (isNaN(n) || n < 1000) return str(v);
  const ms = Math.round((n - 25569) * 86400000);
  const d = new Date(ms);
  const p = (x: number): string => String(x).padStart(2, '0');
  return `${d.getUTCFullYear()}-${p(d.getUTCMonth() + 1)}-${p(d.getUTCDate())} ${p(d.getUTCHours())}:${p(d.getUTCMinutes())}`;
}

export function parseRequests(values: Cell[][], address: string): { requests: IDutyRequest[]; layout: IRequestLayout } {
  const st = rangeStart(address);
  let h = 0;
  for (let r = 0; r < Math.min(values.length, 6); r++)
    if (values[r].some((v) => str(v) === '번호')) {
      h = r;
      break;
    }
  const head = (values[h] || []).map((v) => str(v));
  const cols: { [head: string]: number } = {};
  head.forEach((x, i) => {
    if (REQ_FIELDS[x]) cols[x] = st.col + i;
  });
  const layout: IRequestLayout = { headRow: st.row + h, firstCol: st.col, cols, lastRow: st.row + values.length - 1 };
  const requests: IDutyRequest[] = [];
  for (let r = h + 1; r < values.length; r++) {
    const o: Record<string, string> = {};
    for (const x of Object.keys(cols)) {
      const v = values[r][cols[x] - st.col];
      const f = REQ_FIELDS[x];
      o[f] = f === 'date' || f === 'swapDate' ? toIso(v) : f === 'at' || f === 'byAt' ? stampOf(v) : str(v);
    }
    if (!o.id) continue;
    // 빈 상태는 대기로 읽되(예전 기록) 표시해 두고, 모르는 글자는 '확인 필요'로 따로 둔다
    const raw = o.status || '';
    const status: RequestStatus = !raw ? '대기' : KNOWN_STATUS.indexOf(raw) >= 0 ? (raw as RequestStatus) : '확인 필요';
    requests.push({
      row: st.row + r,
      id: o.id,
      at: o.at || '',
      kind: o.kind || '',
      date: o.date || '',
      slot: o.slot || '',
      from: o.from || '',
      fromEmail: o.fromEmail || '',
      to: o.to || '',
      toEmail: o.toEmail || '',
      swapDate: o.swapDate || '',
      reason: o.reason || '',
      status,
      rawStatus: raw,
      by: o.by || '',
      byAt: o.byAt || '',
      answer: o.answer || ''
    });
  }
  return { requests, layout };
}

// ---------------------------------------------------------------- 계산

export interface IMyDuty {
  date: string;
  kind: IDutyKind;
  slot: string;
}

const kindIndex = (k: IDutyKind | undefined): number => (k ? DUTY_KINDS.indexOf(k) : 99);

const parenOf = (n: string): string => {
  const m = /\(([^)]*)\)/.exec(n || '');
  return m ? m[1].replace(/\s/g, '') : '';
};
const baseOf = (n: string): string => (n || '').replace(/\(.*\)|선생님|\s/g, '');

/** 명단에 괄호(과목 등)만 다른 이름이 둘 이상 있는 기본 이름(예: 김영연(국어)·김영연(사회) → '김영연') */
export function homonymBases(names: string[]): string[] {
  const by: { [base: string]: string[] } = {};
  for (const n of names) {
    const b = baseOf(n);
    const p = parenOf(n);
    if (!b || !p) continue;
    const l = by[b] || (by[b] = []);
    if (l.indexOf(p) < 0) l.push(p);
  }
  return Object.keys(by).filter((b) => by[b].length >= 2);
}

/**
 * 내 이름(괄호 없음)으로는 누구 당번인지 가릴 수 없는가: 명단에 같은 기본 이름이 괄호만 달리 둘 이상 있을 때.
 * (동명이인 정책이 정해질 때까지 동작은 그대로 두고 화면에 안내만 한다)
 */
export function homonymAmbiguous(myName: string, names: string[]): boolean {
  if (!myName || parenOf(myName)) return false;
  return homonymBases(names).indexOf(baseOf(myName)) >= 0;
}

/** 당번표 칸에 적힌 이름 모두 */
export function rosterNames(days: IDutyDay[]): string[] {
  const out: string[] = [];
  for (const d of days) for (const k of Object.keys(d.cells)) if (out.indexOf(d.cells[k]) < 0) out.push(d.cells[k]);
  return out;
}

/**
 * 당번에서 같은 선생님인지. 보통은 sameTeacher처럼 느슨하게(괄호·띄어쓰기 무시) 보되,
 * 명단에 같은 기본 이름이 둘 이상 있으면(homonyms) 두 이름 모두 괄호가 있을 때 괄호까지 같아야 같은 분.
 * 한쪽에 괄호가 없으면(예: 내 이름 '김영연') 누구인지 가릴 수 없어 예전처럼 같은 분으로 본다.
 */
export function dutySameTeacher(cell: string, name: string, homonyms?: string[]): boolean {
  if (!sameTeacher(cell, name)) return false;
  const pa = parenOf(cell);
  const pb = parenOf(name);
  if (!pa || !pb || pa === pb || !homonyms || !homonyms.length) return true;
  return homonyms.indexOf(baseOf(cell)) < 0;
}

/** 이 선생님의 당번(날짜·지도순) */
export function dutiesOf(days: IDutyDay[], name: string, from?: string, homonyms: string[] = homonymBases(rosterNames(days))): IMyDuty[] {
  const out: IMyDuty[] = [];
  for (const d of days) {
    if (from && d.date < from) continue;
    const mine: IMyDuty[] = [];
    for (const key of Object.keys(d.cells)) {
      if (!dutySameTeacher(d.cells[key], name, homonyms)) continue;
      const { kind, slot } = splitKey(key);
      if (kind) mine.push({ date: d.date, kind, slot });
    }
    mine.sort((a, b) => kindIndex(a.kind) - kindIndex(b.kind));
    out.push(...mine);
  }
  return out;
}

/** 그날 이 지도의 당번(자리·이름), 담당자가 정한 자리 순서대로 + 정하지 않은 자리 */
export function entriesOf(day: IDutyDay | undefined, kind: IDutyKind, slots: IDutySlot[], withNone?: boolean): { slot: string; name: string }[] {
  if (!day) return [];
  const out: { slot: string; name: string }[] = [];
  const ok = (v: string | undefined): boolean => !!v && (withNone || !isNoDuty(v));
  for (const s of slots) {
    const v = day.cells[sk(kind.key, s.name)];
    if (ok(v)) out.push({ slot: s.name, name: v });
  }
  for (const key of Object.keys(day.cells)) {
    const x = splitKey(key);
    if (x.kind === kind && !slots.some((s) => s.name === x.slot) && ok(day.cells[key])) out.push({ slot: x.slot, name: day.cells[key] });
  }
  return out;
}

/** 칸에 '없음'을 적으면 그날 그 자리만 당번이 없다(알림·횟수·순번에서 빠짐) */
export const NO_DUTY = '없음';
export function isNoDuty(v: string | undefined): boolean {
  return !!v && v.trim() === NO_DUTY;
}

/** 이 이름이 그날 이 지도에 서는 자리(없으면 undefined) */
export function slotOf(day: IDutyDay | undefined, kind: IDutyKind, name: string, homonyms?: string[]): string | undefined {
  if (!day) return undefined;
  for (const key of Object.keys(day.cells)) {
    const x = splitKey(key);
    if (x.kind === kind && dutySameTeacher(day.cells[key], name, homonyms)) return x.slot;
  }
  return undefined;
}

type IReqDraft = Pick<IDutyRequest, 'kind' | 'date' | 'slot' | 'from' | 'to' | 'swapDate'> & { id?: string };

/** 요청이 건드리는 '선생님·날짜'(같은 지도 안): 요청한 분의 그날, 바꿀 분의 그날, 맞바꾸면 두 분의 맞바꿀 날 */
function touched(r: IReqDraft): string[] {
  const out: string[] = [];
  const add = (name: string, date: string): void => {
    // sameTeacher와 비슷하게: 괄호·'선생님'을 빼고, 붙여 쓴 전체 이름과 첫 낱말(예: '홍길동 영어' → 홍길동) 둘 다
    const clean = name.replace(/\(.*\)|선생님/g, ' ').trim();
    const first = clean.split(/[\s,/·]+/)[0];
    const full = clean.replace(/\s/g, '');
    if (!date) return;
    if (full) out.push(`${full}|${date}`);
    if (first && first !== full) out.push(`${first}|${date}`);
  };
  add(r.from, r.date);
  add(r.to, r.date);
  if (r.swapDate) {
    add(r.to, r.swapDate);
    add(r.from, r.swapDate);
  }
  return out;
}

/**
 * 처리 기다리는 다른 요청 중 이 요청과 겹치는 것(같은 지도에서 같은 선생님의 같은 날을 건드림).
 * 예: B→A 맞바꾸기가 대기 중일 때 C가 A의 같은 날로 맞바꾸기를 요청하면 겹친다.
 */
export function overlappingRequests(r: IReqDraft, requests: IDutyRequest[]): IDutyRequest[] {
  const mine = touched(r);
  const k = kindOf(r.kind);
  if (!k) return [];
  return requests.filter(
    (x) => isOpenRequest(x) && (!r.id || x.id !== r.id) && kindOf(x.kind) === k && touched(x).some((t) => mine.indexOf(t) >= 0)
  );
}

/** 같은 분이 보낸 요청인지(둘 다 이메일이 있으면 이메일로) */
function sameRequester(a: Pick<IDutyRequest, 'from' | 'fromEmail'>, b: Pick<IDutyRequest, 'from' | 'fromEmail'>): boolean {
  if (a.fromEmail && b.fromEmail) return a.fromEmail.trim().toLowerCase() === b.fromEmail.trim().toLowerCase();
  return sameTeacher(a.from, b.from) && sameTeacher(b.from, a.from);
}

/** 지금 당번표로 이 요청을 아직 처리할 수 있나(요청한 분이 그 자리에 그대로 있고, 맞바꿀 날에 상대가 그대로 있음) */
export function requestStillValid(r: IReqDraft, days: IDutyDay[], homonyms: string[] = homonymBases(rosterNames(days))): boolean {
  const kind = kindOf(r.kind);
  if (!kind) return false;
  const day = days.find((d) => d.date === r.date);
  if (!day || !dutySameTeacher(day.cells[sk(kind.key, r.slot)] || '', r.from, homonyms)) return false;
  if (r.swapDate) {
    const sd = days.find((d) => d.date === r.swapDate);
    if (!slotOf(sd, kind, r.to, homonyms)) return false;
  }
  return true;
}

/**
 * 당번표가 이미 이 요청대로 바뀌어 있나(수락 도중 멈춰 칸만 바뀐 경우): 그 칸이 바꿀 선생님이고 요청한 분이 아님.
 * 맞바꾸기면 맞바꿀 날에 요청한 분이 들어가 있어야 한다.
 */
export function requestApplied(r: IReqDraft, days: IDutyDay[], homonyms: string[] = homonymBases(rosterNames(days))): boolean {
  const kind = kindOf(r.kind);
  if (!kind || !r.to) return false;
  const day = days.find((d) => d.date === r.date);
  const cell = (day && day.cells[sk(kind.key, r.slot)]) || '';
  if (!cell || !dutySameTeacher(cell, r.to, homonyms) || dutySameTeacher(cell, r.from, homonyms)) return false;
  if (r.swapDate) {
    const sd = days.find((d) => d.date === r.swapDate);
    if (!slotOf(sd, kind, r.from, homonyms)) return false;
  }
  return true;
}

/** 수락하면 한 선생님이 같은 날 같은 지도에 두 자리를 서게 되는지(경고용) */
export function doubleBooked(r: IReqDraft, days: IDutyDay[], toName: string): string[] {
  const kind = kindOf(r.kind);
  if (!kind) return [];
  const hom = homonymBases(rosterNames(days));
  const out: string[] = [];
  const day = days.find((d) => d.date === r.date);
  const has = slotOf(day, kind, toName, hom);
  if (has && has !== r.slot) out.push(`${toName} 선생님은 ${dayLabel(r.date)}에 이미 ${kind.name} ${has} 당번이 있습니다.`);
  if (r.swapDate) {
    const sd = days.find((d) => d.date === r.swapDate);
    const mine = slotOf(sd, kind, r.from, hom);
    if (mine) out.push(`${r.from} 선생님은 ${dayLabel(r.swapDate)}에 이미 ${kind.name} ${mine} 당번이 있습니다.`);
  }
  return out;
}

/** 이름 목록(쉼표·줄바꿈) → 배열 */
export function splitNames(text: string): string[] {
  return text
    .split(/[,\n\r;、·]+/)
    .map((x) => x.trim())
    .filter((x) => !!x);
}

/**
 * 순번 돌리기: dates마다 keys(자리) 수만큼 names를 차례로 넣는다.
 * onlyEmpty면 이미 찬 칸은 두고(순번도 넘기지 않음) 빈 칸만 채운다.
 * startAfter = 이 이름 다음 사람부터(지난번에 이어서)
 */
export function rotate(
  dates: string[],
  keys: string[],
  names: string[],
  current: { [date: string]: { [key: string]: string } },
  onlyEmpty: boolean,
  startAfter?: string
): { [date: string]: { [key: string]: string } } {
  const out: { [date: string]: { [key: string]: string } } = {};
  if (!names.length) return out;
  let i = 0;
  if (startAfter) {
    const j = names.findIndex((n) => sameTeacher(startAfter, n));
    if (j >= 0) i = j + 1;
  }
  for (const d of dates) {
    const cur = current[d] || {};
    for (const s of keys) {
      if (isNoDuty(cur[s]) || (onlyEmpty && cur[s])) continue;
      out[d] = out[d] || {};
      out[d][s] = names[i % names.length];
      i++;
    }
  }
  return out;
}

/** 이 날짜 전에 이 지도에 마지막으로 선 사람(순번 이어 가기용) */
export function lastBefore(days: IDutyDay[], kind: IDutyKind, slots: IDutySlot[], before: string): string | undefined {
  for (let i = days.length - 1; i >= 0; i--) {
    const d = days[i];
    if (d.date >= before) continue;
    const e = entriesOf(d, kind, slots);
    if (e.length) return e[e.length - 1].name;
  }
  return undefined;
}

/** 이름 → 계정 이메일('선생님' 시트 → 앱 선생님 명단 순, 같은 이름이 여럿이면 찾지 않음) */
export function emailOf(name: string, sheet: IDutyTeacher[], teachers: { name: string; email: string }[]): string | undefined {
  const a = sheet.filter((t) => t.email && sameTeacher(name, t.name));
  if (a.length === 1) return a[0].email;
  const b = teachers.filter((t) => sameTeacher(name, t.name));
  return b.length === 1 ? b[0].email : undefined;
}

// ---------------------------------------------------------------- 채팅 문구

function esc(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function nl(s: string): string {
  return esc(s).replace(/\n/g, '<br>');
}

function linkLine(appName: string, link?: string, text?: string): string {
  return link ? `<p><a href="${esc(link)}">${esc(text || `${appName}에서 열기`)}</a></p>` : '';
}

const FOOT = '<p style="color:#888">이 메시지는 자동으로 보냈습니다.</p>';

function slotText(slot: string, desc?: string): string {
  return `${esc(slot)}${desc ? ` <span style="color:#666">— ${esc(desc)}</span>` : ''}`;
}

/** 변경 요청 → 담당자에게 */
export function requestHtml(r: Pick<IDutyRequest, 'kind' | 'date' | 'slot' | 'from' | 'to' | 'swapDate' | 'reason'>, o: { appName: string; appLink?: string }): string {
  const what = r.to
    ? r.swapDate
      ? `${esc(r.to)} 선생님의 ${esc(dayLabel(r.swapDate))} 당번과 맞바꾸기`
      : `${esc(r.to)} 선생님이 대신 서기`
    : '바꿀 선생님은 담당자가 정함';
  return (
    `<p>📋 <b>[지도 당번 변경 요청]</b> ${esc(r.from)} 선생님이 변경을 요청했습니다.</p>` +
    `<p>• 당번: <b>${esc(dayLabel(r.date))} ${esc(r.kind)} (${esc(r.slot)})</b><br>• 바꾸는 방법: ${what}` +
    (r.reason ? `<br>• 사유: ${nl(r.reason)}` : '') +
    '</p>' +
    linkLine(o.appName, o.appLink, '앱에서 수락·거절하기') +
    FOOT
  );
}

/** 수락·거절 결과 → 요청한 선생님(과 바꿀 선생님)에게 */
export function decisionHtml(
  r: Pick<IDutyRequest, 'kind' | 'date' | 'slot' | 'from' | 'to' | 'swapDate'>,
  o: { accept: boolean; by: string; answer?: string; forTo?: boolean; appName: string; appLink?: string }
): string {
  const auto = o.by === AUTO_BY && o.accept;
  const title = o.accept ? (auto ? '✅ <b>[지도 당번 변경 자동 허락]</b>' : '✅ <b>[지도 당번 변경 수락]</b>') : '↩️ <b>[지도 당번 변경 거절]</b>';
  const duty = `${esc(dayLabel(r.date))} ${esc(r.kind)} (${esc(r.slot)})`;
  let body: string;
  if (!o.accept) body = `${duty} 변경 요청이 받아들여지지 않아 당번은 그대로입니다.`;
  else if (o.forTo)
    body = r.swapDate
      ? `${esc(r.from)} 선생님과 당번을 맞바꿨습니다. 이제 <b>${duty}</b>에 서 주시고, ${esc(dayLabel(r.swapDate))} 당번은 ${esc(r.from)} 선생님이 섭니다.`
      : `${esc(r.from)} 선생님 대신 <b>${duty}</b>에 서 주시게 되었습니다.`;
  else
    body = r.swapDate
      ? `${duty} 당번을 ${esc(r.to)} 선생님과 맞바꿨습니다. 대신 <b>${esc(dayLabel(r.swapDate))}</b>에 서 주세요.`
      : `${duty} 당번을 ${esc(r.to)} 선생님이 대신 섭니다.`;
  return (
    `<p>${title}</p><p>${body}</p>` +
    (auto
      ? `<p>${o.answer ? `${nl(o.answer)}<br/>` : ''}처리: 자동 허락</p>`
      : o.by === AUTO_BY
        ? `<p>${o.answer ? nl(o.answer) : ''}</p>`
        : o.answer
        ? `<p>담당 ${esc(o.by)} 선생님: ${nl(o.answer)}</p>`
        : `<p>처리: ${esc(o.by)} 선생님</p>`) +
    linkLine(o.appName, o.appLink, '내 당번 보기') +
    FOOT
  );
}

/** 자동 허락으로 바뀐 내용을 담당자에게 참고로 */
export function autoInfoHtml(r: Pick<IDutyRequest, 'kind' | 'date' | 'slot' | 'from' | 'to' | 'swapDate'>, o: { appName: string; appLink?: string }): string {
  const what = r.swapDate
    ? `${esc(r.from)} 선생님 ${esc(dayLabel(r.date))} (${esc(r.slot)}) ↔ ${esc(r.to)} 선생님 ${esc(dayLabel(r.swapDate))} 맞바꾸기`
    : `${esc(dayLabel(r.date))} (${esc(r.slot)}) ${esc(r.from)} 선생님 대신 ${esc(r.to)} 선생님`;
  return `<p>ℹ️ <b>[${esc(r.kind)} 변경 자동 허락]</b></p><p>${what}</p><p>자동 허락이 켜져 있어 담당자 확인 없이 반영했습니다. 따로 처리할 일은 없습니다(참고용).</p>${linkLine(o.appName, o.appLink, '변경 요청 보기')}${FOOT}`;
}

export interface INoticeLine {
  date: string;
  slot: string;
  desc?: string;
}

/** 당번 안내 → 당번 선생님에게(지금 보내기·예약 알림) */
export function noticeHtml(o: {
  kind: IDutyKind;
  name: string;
  duties: INoticeLine[];
  notice: string;
  by: string;
  appName: string;
  appLink?: string;
  /** 예약 알림: 당번 날까지 남은 평일 수(0 = 당일 아침) */
  before?: number;
}): string {
  const lines = o.duties.map((d) => `• <b>${esc(dayLabel(d.date))}</b> ${slotText(d.slot, d.desc)}`).join('<br>');
  const head =
    o.before === undefined
      ? `${esc(o.name)} 선생님, ${esc(o.kind.name)} 당번 일정입니다.`
      : o.before === 0
        ? `${esc(o.name)} 선생님, 오늘 ${esc(o.kind.name)} 당번입니다.`
        : `${esc(o.name)} 선생님, ${esc(dayLabel(o.duties[0].date))} ${esc(o.kind.name)} 당번입니다.`;
  const tag = o.before === 0 ? '오늘 당번' : o.before !== undefined ? '당번 미리 알림' : '당번 안내';
  return (
    `<p>${o.kind.icon} <b>[${esc(o.kind.name)} ${tag}]</b> ${head}</p>` +
    `<p>${lines}</p>` +
    (o.notice.trim() ? `<p>${nl(o.notice.trim())}</p>` : '') +
    `<p style="color:#666">문의: ${esc(o.by)} 선생님</p>` +
    linkLine(o.appName, o.appLink, '내 당번 보기·변경 요청') +
    FOOT
  );
}

/** 예약 알림 사본 → 담당자에게(그날 그 지도 당번 전체) */
export function copyHtml(o: {
  kind: IDutyKind;
  date: string;
  entries: { slot: string; name: string; desc?: string }[];
  notice: string;
  before: number;
  appName: string;
  appLink?: string;
}): string {
  const when = o.before === 0 ? '오늘' : dayLabel(o.date);
  const lines = o.entries.map((e) => `• ${slotText(e.slot, e.desc)}: <b>${esc(e.name)}</b>`).join('<br>');
  return (
    `<p>${o.kind.icon} <b>[담당자 사본]</b> ${esc(when)} ${esc(o.kind.name)} 당번 선생님들께 안내를 보냈습니다.</p>` +
    `<p>${lines || '(당번 없음)'}</p>` +
    (o.notice.trim() ? `<p style="color:#666">보낸 안내: ${nl(o.notice.trim())}</p>` : '') +
    linkLine(o.appName, o.appLink, '당번표 보기') +
    FOOT
  );
}

// ---------------------------------------------------------------- 엑셀에 쓰기(Workbook API)

interface IUsed {
  address: string;
  values: Cell[][];
}

export interface IDutyBook {
  driveId: string;
  itemId: string;
  webUrl: string;
  /** 지도별 엑셀(없으면 undefined) */
  files: { [kind: string]: { webUrl: string } | undefined };
  days: IDutyDay[];
  layout: IRosterLayout;
  teachers: IDutyTeacher[];
  /** 지도별 선생님(시트가 없으면 undefined = 전체 선생님) */
  kindTeachers: { [kind: string]: IDutyTeacher[] | undefined };
  requests: IDutyRequest[];
  reqLayout?: IRequestLayout;
}

/** 이어진 행끼리 묶기(한 번에 쓰려고) */
export function runs(items: { row: number; value: string }[]): { row: number; values: string[] }[] {
  const sorted = items.slice().sort((a, b) => a.row - b.row);
  const out: { row: number; values: string[] }[] = [];
  for (const it of sorted) {
    const last = out[out.length - 1];
    if (last && last.row + last.values.length === it.row) last.values.push(it.value);
    else out.push({ row: it.row, values: [it.value] });
  }
  return out;
}

/** 당번표 엑셀 한 개 */
export class DutyFile {
  public book: IDutyBook | undefined;
  private ids: { driveId: string; itemId: string } | undefined;

  /** link = 관리 › 파일·연결에서 정한 공유 링크(있으면 설정 폴더 대신 이 파일) */
  constructor(private graph: Graph, private loc: IStoreLocation, public readonly file: string, public readonly link?: string) {}

  private base(): string {
    const b = this.ids!;
    return `/drives/${b.driveId}/items/${b.itemId}/workbook`;
  }

  private ws(sheet: string): string {
    return `${this.base()}/worksheets/${encodeURIComponent(sheet.replace(/'/g, "''"))}`;
  }

  private used(sheet: string): Promise<IUsed> {
    return this.graph.call<IUsed>('GET', `${this.ws(sheet)}/usedRange(valuesOnly=true)?$select=address,values`);
  }

  /** 당번표 파일(없으면 undefined) */
  public async findFile(): Promise<{ id: string; driveId: string; webUrl: string } | undefined> {
    if (this.link) {
      const s = await this.graph.resolveShare(this.link);
      const full = await this.graph.call<{ webUrl: string }>('GET', `/drives/${s.driveId}/items/${s.id}?$select=webUrl`).catch(() => undefined);
      return { id: s.id, driveId: s.driveId, webUrl: full ? full.webUrl : s.webUrl };
    }
    const it = this.loc.folderId
      ? await this.graph.childAt(this.loc.driveId, this.loc.folderId, this.file)
      : await this.graph.getItemByPath(this.loc.driveId, `${this.loc.path}/${this.file}`).catch(() => undefined);
    return it ? { id: it.id, driveId: this.loc.driveId, webUrl: it.webUrl } : undefined;
  }

  /** 서식으로 새 파일 만들기(이미 있으면 그대로) */
  public async create(file: ArrayBuffer): Promise<void> {
    const exists = await this.findFile();
    if (exists) return;
    if (this.loc.folderId) await this.graph.uploadAt(this.loc.driveId, this.loc.folderId, this.file, file);
    else await this.graph.upload(this.loc.driveId, `${this.loc.path}/${this.file}`, file, 'fail');
  }

  public async load(): Promise<IDutyBook | undefined> {
    const f = await this.findFile();
    if (!f) {
      this.book = undefined;
      return undefined;
    }
    this.ids = { driveId: f.driveId, itemId: f.id };
    const [roster, teachers, requests, ...kinds] = await Promise.all([
      this.used(ROSTER_SHEET),
      this.used(TEACHER_SHEET).catch(() => undefined),
      this.used(REQUEST_SHEET).catch(() => undefined),
      // 지도별 선생님 시트는 1.40의 합친 파일에만 있다
      ...(this.file === DUTY_FILE ? DUTY_KINDS.map((k) => this.used(kindSheet(k)).catch(() => undefined)) : [])
    ]);
    const kindTeachers: { [kind: string]: IDutyTeacher[] | undefined } = {};
    DUTY_KINDS.forEach((k, i) => {
      const u = kinds[i];
      kindTeachers[k.key] = u ? parseTeacherSheet(u.values) : undefined;
    });
    const r = parseRoster(roster.values, roster.address);
    const q = requests ? parseRequests(requests.values, requests.address) : undefined;
    this.book = {
      driveId: f.driveId,
      itemId: f.id,
      webUrl: f.webUrl,
      files: {},
      days: r.days,
      layout: r.layout,
      teachers: teachers ? parseTeacherSheet(teachers.values) : [],
      kindTeachers,
      requests: q ? q.requests : [],
      reqLayout: q && Object.keys(q.layout.cols).length ? q.layout : undefined
    };
    return this.book;
  }

  private async writeCells(sheet: string, row: number, col: number, values: (string | number)[][], numberFormat?: string[][]): Promise<void> {
    const addr = `${colName(col)}${row}:${colName(col + values[0].length - 1)}${row + values.length - 1}`;
    await this.graph.call('PATCH', `${this.ws(sheet)}/range(address='${addr}')`, numberFormat ? { values, numberFormat } : { values });
  }

  /** 한 열의 여러 칸 쓰기(이어진 행은 한 번에) */
  private async writeColumn(col: number, items: { row: number; value: string }[]): Promise<void> {
    for (const run of runs(items))
      await this.writeCells(
        ROSTER_SHEET,
        run.row,
        col,
        run.values.map((v) => [v])
      );
  }

  /**
   * 당번 칸 바꾸기. changes[날짜]['지도/자리'] = 이름('' = 비움).
   * 엑셀에 있는 칸은 선생님 칸만 고치고, 없는 칸은 맨 아래에 줄을 더한 뒤 날짜순으로 다시 정렬한다.
   */
  public async setCells(changes: { [date: string]: { [key: string]: string } }): Promise<number> {
    const b = this.book!;
    const L = b.layout;
    const edits: { row: number; value: string }[] = [];
    const add: { date: string; key: string; name: string }[] = [];
    for (const date of Object.keys(changes)) {
      const day = b.days.find((d) => d.date === date);
      for (const key of Object.keys(changes[date])) {
        const v = changes[date][key];
        if (day && day.rows[key] !== undefined) {
          if ((day.cells[key] || '') !== v) edits.push({ row: day.rows[key], value: v });
        } else if (v) add.push({ date, key, name: v });
      }
    }
    await this.writeColumn(L.teacher, edits);
    for (const date of Object.keys(changes)) {
      const day = b.days.find((d) => d.date === date);
      if (!day) continue;
      for (const key of Object.keys(changes[date]))
        if (day.rows[key] !== undefined) {
          if (changes[date][key]) day.cells[key] = changes[date][key];
          else delete day.cells[key];
        }
    }
    if (add.length) {
      add.sort((x, y) => (x.date < y.date ? -1 : x.date > y.date ? 1 : 0));
      const width = L.lastCol - L.firstCol + 1;
      const rows: (string | number)[][] = [];
      const fmt: string[][] = [];
      for (const a of add) {
        const { kind, slot } = splitKey(a.key);
        const row: (string | number)[] = new Array(width).fill('');
        const f: string[] = new Array(width).fill('General');
        row[L.date - L.firstCol] = isoToSerial(a.date);
        f[L.date - L.firstCol] = 'yyyy-mm-dd';
        if (L.dow !== undefined) row[L.dow - L.firstCol] = dowOf(a.date);
        row[L.kind - L.firstCol] = kind ? kind.name : '';
        row[L.slot - L.firstCol] = slot;
        row[L.teacher - L.firstCol] = a.name;
        rows.push(row);
        fmt.push(f);
      }
      // 그사이 다른 사람이 줄을 더했을 수 있어 마지막 줄을 다시 본다
      const fresh = await this.used(ROSTER_SHEET);
      const st = rangeStart(fresh.address);
      const start = Math.max(L.lastRow, st.row + fresh.values.length - 1) + 1;
      await this.writeCells(ROSTER_SHEET, start, L.firstCol, rows, fmt);
      const last = start + rows.length - 1;
      const maxOld = b.days.length ? b.days[b.days.length - 1].date : '';
      if (maxOld && add[0].date <= maxOld) {
        // 날짜순 정렬(머리글 아래 전체, 같은 날은 지도순. 같은 지도 안에서는 원래 순서 그대로)
        const addr = `${colName(L.firstCol)}${L.headRow + 1}:${colName(L.lastCol)}${last}`;
        await this.graph
          .call('POST', `${this.ws(ROSTER_SHEET)}/range(address='${addr}')/sort/apply`, {
            fields: [
              { key: L.date - L.firstCol, ascending: true },
              { key: L.kind - L.firstCol, ascending: true }
            ]
          })
          .catch(() => undefined);
      }
      await this.load();
    }
    return edits.length + add.length;
  }

  /** 자리 이름 바꾸기: 엑셀의 그 지도·자리 줄의 '자리' 칸을 모두 새 이름으로 */
  public async renameSlot(kind: IDutyKind, from: string, to: string): Promise<number> {
    const fresh = await this.used(ROSTER_SHEET);
    const p = parseRoster(fresh.values, fresh.address);
    const st = rangeStart(fresh.address);
    const L = p.layout;
    const items: { row: number; value: string }[] = [];
    for (let r = L.headRow - st.row + 1; r < fresh.values.length; r++) {
      const row = fresh.values[r];
      if (kindOf(str(row[L.kind - st.col])) === kind && str(row[L.slot - st.col]) === from) items.push({ row: st.row + r, value: to });
    }
    await this.writeColumn(L.slot, items);
    await this.load();
    return items.length;
  }

  /** '선생님' 시트 이름·이메일 다시 넣기(수식 열은 그대로) */
  public async writeTeachers(list: IDutyTeacher[]): Promise<void> {
    const b = this.book!;
    const old = b.teachers.length;
    const rows: string[][] = list.map((t) => [t.name, t.email]);
    for (let i = list.length; i < old; i++) rows.push(['', '']);
    if (!rows.length) return;
    await this.writeCells(TEACHER_SHEET, 2, 0, rows);
    b.teachers = list.slice();
  }

  /**
   * 지도별 선생님 시트에 이름·이메일을 넣는다. 시트가 없으면 만들고(머리글·이 지도 횟수 수식), 남는 줄은 비운다.
   */
  public async writeKindTeachers(kind: IDutyKind, list: IDutyTeacher[]): Promise<void> {
    const b = this.book!;
    const name = kindSheet(kind);
    const had = b.kindTeachers[kind.key];
    if (!had) {
      await this.graph.call('POST', `${this.base()}/worksheets/add`, { name });
      const L = b.layout;
      const K = `${ROSTER_SHEET}!$${colName(L.kind)}:$${colName(L.kind)}`;
      const T = `${ROSTER_SHEET}!$${colName(L.teacher)}:$${colName(L.teacher)}`;
      await this.writeCells(name, 1, 0, [['이름', '이메일', `${kind.short} 횟수`, '※ 이 지도에 들어가는 선생님만 적습니다. 앱의 당번 정하기 › 이 지도 선생님에서 고칠 수 있습니다.']]);
      const formulas: string[][] = [];
      for (let r = 2; r <= KIND_SHEET_ROWS + 1; r++) formulas.push([`=IF($A${r}="","",COUNTIFS(${K},"${kind.name}",${T},$A${r}))`]);
      await this.writeCells(name, 2, 2, formulas);
      await this.graph.call('PATCH', `${this.ws(name)}/range(address='A1:D1')/format/font`, { bold: true }).catch(() => undefined);
    }
    const old = had ? had.length : 0;
    const rows: string[][] = list.slice(0, KIND_SHEET_ROWS).map((t) => [t.name, t.email]);
    for (let i = rows.length; i < old; i++) rows.push(['', '']);
    if (rows.length) await this.writeCells(name, 2, 0, rows);
    b.kindTeachers[kind.key] = list.slice();
  }

  private async nextRequestRow(): Promise<{ row: number; layout: IRequestLayout; requests: IDutyRequest[] }> {
    const u = await this.used(REQUEST_SHEET);
    const q = parseRequests(u.values, u.address);
    if (!Object.keys(q.layout.cols).length) throw new Error(`'${REQUEST_SHEET}' 시트의 머리글을 찾지 못했습니다.`);
    return { row: Math.max(q.layout.lastRow, q.layout.headRow) + 1, layout: q.layout, requests: q.requests };
  }

  private requestRow(r: Partial<IDutyRequest>, L: IRequestLayout): { values: (string | number)[]; first: number } {
    const cols = Object.keys(L.cols).map((h) => L.cols[h]);
    const first = Math.min(...cols);
    const last = Math.max(...cols);
    const values: (string | number)[] = new Array(last - first + 1).fill('');
    for (const h of Object.keys(L.cols)) {
      const f = REQ_FIELDS[h];
      const v = r[f];
      values[L.cols[h] - first] = v === undefined || v === null ? '' : String(v);
    }
    return { values, first };
  }

  /** 엑셀은 잠금이 없어, 쓴 뒤 잠깐 기다렸다가 다시 읽어 다른 분이 덮어쓰지 않았는지 본다(테스트에서는 줄임) */
  public static settleMs: number = 300;
  private settle(): Promise<void> {
    return new Promise((resolve) => setTimeout(resolve, DutyFile.settleMs));
  }

  private async writeRequest(row: number, r: Partial<IDutyRequest>): Promise<void> {
    const v = this.requestRow(r, this.book!.reqLayout!);
    await this.writeCells(REQUEST_SHEET, row, v.first, [v.values]);
  }

  /**
   * 변경 요청 한 줄 더하기.
   * 같은 순간 두 분이 쓰면 같은 줄에 겹쳐 쓸 수 있어, 쓴 뒤 다시 읽어 내 번호가 아니면 다음 줄에 다시 쓴다(최대 4번).
   * 같은 분이 같은 당번에 처리를 기다리는 요청이 이미 있으면 받지 않는다(두 창·두 번 누름).
   */
  public async addRequest(r: Omit<IDutyRequest, 'row'>): Promise<IDutyRequest> {
    const kind = kindOf(r.kind);
    const sameDuty = (x: IDutyRequest): boolean =>
      x.id !== r.id && isOpenRequest(x) && kindOf(x.kind) === kind && x.date === r.date && x.slot === r.slot && sameRequester(x, r);
    const dupError = (): Error => new Error(`${dayLabel(r.date)} ${r.slot} 당번에는 이미 처리를 기다리는 요청이 있습니다. 새로 고쳐 확인해 주세요.`);
    for (let attempt = 0; attempt < 4; attempt++) {
      const { row, layout, requests } = await this.nextRequestRow();
      this.book!.reqLayout = layout;
      const had = requests.find((x) => x.id === r.id);
      if (had) {
        // 앞서 쓴 것이 남아 있음(줄이 밀린 경우). 다른 요청과 번호만 겹쳤으면 다시 보내게
        if (had.date !== r.date || had.slot !== r.slot || !sameRequester(had, r)) throw new Error('요청 번호가 다른 요청과 겹쳤습니다. 창을 닫고 다시 보내 주세요.');
        this.book!.requests = requests;
        return had;
      }
      if (requests.some(sameDuty)) throw dupError();
      await this.writeRequest(row, r);
      await this.settle();
      const back = await this.readRequest(row);
      if (!back || back.id !== r.id) continue; // 다른 분이 같은 줄에 썼다 → 다음 빈 줄에 다시
      // 두 창이 거의 같이 보내 둘 다 들어갔으면 먼저 적힌 줄만 남기고 내 줄은 취소로
      const after = await this.nextRequestRow();
      const mine = after.requests.find((x) => x.id === r.id);
      const at = mine ? mine.row : row;
      if (after.requests.some((x) => sameDuty(x) && x.row < at)) {
        await this.writeRequest(at, { ...r, status: '취소', answer: '같은 당번에 먼저 보낸 요청이 있어 취소됨' }).catch(() => undefined);
        this.book!.requests = after.requests;
        throw dupError();
      }
      const out = mine || { ...r, row };
      this.book!.requests = after.requests.some((x) => x.id === r.id) ? after.requests : after.requests.concat([out]);
      return out;
    }
    throw new Error('다른 분과 동시에 저장하느라 요청을 남기지 못했습니다. 잠시 뒤 다시 보내 주세요.');
  }

  private async readRequest(row: number): Promise<IDutyRequest | undefined> {
    const L = this.book!.reqLayout!;
    const cols = Object.keys(L.cols).map((h) => L.cols[h]);
    const first = Math.min(...cols);
    const last = Math.max(...cols);
    const r = await this.graph.call<{ values: Cell[][] }>(
      'GET',
      `${this.ws(REQUEST_SHEET)}/range(address='${colName(first)}${row}:${colName(last)}${row}')?$select=values`
    );
    // 머리글 줄은 이미 아는 열 위치로 만들어 붙인다
    const head: Cell[] = new Array(last - first + 1).fill('');
    for (const h of Object.keys(L.cols)) head[L.cols[h] - first] = h;
    const q = parseRequests([head, (r.values && r.values[0]) || []], `'${REQUEST_SHEET}'!${colName(first)}${row - 1}`);
    return q.requests[0];
  }

  /** 지금 처리할 수 있는 요청인지(대기, 또는 멈춘·내가 건 '처리 중'). 아니면 이유를 담은 오류 */
  private checkOpen(cur: IDutyRequest | undefined, r: IDutyRequest, byName: string): IDutyRequest {
    if (!cur || cur.id !== r.id) throw new Error('그사이 엑셀의 변경 요청 줄이 바뀌었습니다. 새로 고친 뒤 다시 해 주세요.');
    if (cur.status === '처리 중' && cur.by !== byName && !claimStale(cur))
      throw new Error(`${cur.by === AUTO_BY ? '자동 허락' : `${cur.by} 선생님`}이 지금 이 요청을 처리하고 있습니다. 잠시 뒤 새로 고쳐 확인해 주세요.`);
    if (cur.status !== '대기' && cur.status !== '처리 중')
      throw new Error(`이미 처리된 요청입니다(${cur.rawStatus || cur.status}${cur.by ? `, ${cur.by === AUTO_BY ? AUTO_BY : `${cur.by} 선생님`}` : ''}).`);
    return cur;
  }

  private async updateRequest(r: IDutyRequest, patch: Partial<IDutyRequest>, byName: string): Promise<IDutyRequest> {
    const cur = this.checkOpen(await this.readRequest(r.row), r, byName);
    const next: IDutyRequest = { ...cur, ...patch, rawStatus: patch.status || cur.rawStatus };
    await this.writeRequest(r.row, next);
    // 같은 순간 다른 분(수락 등)이 덮어쓰지 않았는지 확인
    await this.settle();
    const back = await this.readRequest(r.row);
    if (!back || back.id !== r.id || back.status !== next.status || back.by !== next.by)
      throw new Error('그사이 다른 분이 이 요청을 처리했습니다. 새로 고쳐 확인해 주세요.');
    this.book!.requests = this.book!.requests.map((x) => (x.row === r.row ? next : x));
    return next;
  }

  /**
   * 내가 보낸 변경 요청 지우기(엑셀 '변경 요청' 시트의 그 줄을 지운다).
   * 대기·취소·거절(자동 취소된 중복 요청 포함)만 지울 수 있고, 수락·처리 중은 기록으로 남긴다.
   */
  public async removeRequest(r: IDutyRequest): Promise<void> {
    const cur = await this.readRequest(r.row);
    if (!cur || cur.id !== r.id) throw new Error('그사이 엑셀의 변경 요청 줄이 바뀌었습니다. 새로 고친 뒤 다시 해 주세요.');
    if (!removableRequest(cur))
      throw new Error(
        cur.status === '처리 중'
          ? '담당자가 이 요청을 처리하고 있어 지울 수 없습니다. 처리가 멈췄으면 요청 취소를 눌러 주세요.'
          : `이미 처리된 요청(${cur.rawStatus || cur.status})이라 지울 수 없습니다. 처리 기록은 남겨 둡니다.`
      );
    await this.graph.call('POST', `${this.ws(REQUEST_SHEET)}/range(address='${r.row}:${r.row}')/delete`, { shift: 'Up' });
    this.book!.requests = this.book!.requests.filter((x) => x.id !== r.id).map((x) => (x.row > r.row ? { ...x, row: x.row - 1 } : x));
    if (this.book!.reqLayout) this.book!.reqLayout = { ...this.book!.reqLayout, lastRow: this.book!.reqLayout.lastRow - 1 };
  }

  public cancel(r: IDutyRequest, byName: string, at: string): Promise<IDutyRequest> {
    return this.close(r, { status: '취소', by: byName, byAt: at }, byName);
  }

  public reject(r: IDutyRequest, byName: string, at: string, answer: string): Promise<IDutyRequest> {
    return this.close(r, { status: '거절', by: byName, byAt: at, answer }, byName);
  }

  /**
   * 취소·거절. 요청이 멈춘(또는 내가 건) '처리 중'이면 수락 도중 당번표 칸만 바뀌었을 수 있어,
   * 내 표로 이어받은 뒤 당번표를 새로 읽어 칸이 요청대로 바뀌어 있으면 원래대로 되돌리고 마무리한다.
   */
  private async close(r: IDutyRequest, patch: Partial<IDutyRequest>, byName: string): Promise<IDutyRequest> {
    const first = this.checkOpen(await this.readRequest(r.row), r, byName);
    if (first.status !== '처리 중') return this.updateRequest(r, patch, byName);
    const b = this.book!;
    const { token, cur } = await this.claim(r, byName, patch.byAt || '');
    const mineClaim = (x: IDutyRequest | undefined): boolean => !!x && x.id === r.id && x.status === '처리 중' && x.answer === token;
    let reverted = 0;
    let p: { days: IDutyDay[]; layout: IRosterLayout } | undefined;
    try {
      const kind = kindOf(cur.kind);
      const fresh = await this.used(ROSTER_SHEET);
      p = parseRoster(fresh.values, fresh.address);
      const hom = this.homonyms(p.days);
      if (kind && requestApplied(cur, p.days, hom)) {
        const back: { date: string; key: string; row: number; value: string }[] = [];
        const day = p.days.find((d) => d.date === cur.date)!;
        const key = sk(kind.key, cur.slot);
        if (day.rows[key] !== undefined) back.push({ date: cur.date, key, row: day.rows[key], value: cur.from });
        if (cur.swapDate) {
          const sd = p.days.find((d) => d.date === cur.swapDate);
          const s2 = slotOf(sd, kind, cur.from, hom);
          // 맞바꿀 날 칸이 아직 바뀌지 않았으면(상대가 그대로) 건드리지 않는다
          if (sd && s2 && !slotOf(sd, kind, cur.to, hom)) {
            const k2 = sk(kind.key, s2);
            back.push({ date: cur.swapDate, key: k2, row: sd.rows[k2], value: cur.to });
          }
        }
        for (const c of back) {
          await this.writeCells(ROSTER_SHEET, c.row, p.layout.teacher, [[c.value]]);
          const d = p.days.find((x) => x.date === c.date);
          if (d) d.cells[c.key] = c.value;
          reverted++;
        }
      }
      const now = await this.readRequest(r.row);
      if (!mineClaim(now)) throw new Error(now && now.id === r.id ? this.whoMsg(now) : '그사이 엑셀의 변경 요청 줄이 바뀌었습니다. 새로 고친 뒤 다시 해 주세요.');
      const next: IDutyRequest = { ...now!, answer: '', ...patch, rawStatus: patch.status || now!.rawStatus };
      await this.writeRequest(r.row, next);
      if (p) {
        b.days = p.days;
        b.layout = p.layout;
      }
      b.requests = b.requests.map((x) => (x.row === r.row && x.id === r.id ? next : x));
      return { ...next, reverted };
    } catch (e) {
      await this.releaseClaim(r, token, cur);
      if (reverted)
        throw new Error(`당번표는 원래대로 되돌렸지만 요청 기록을 마무리하지 못했습니다. 요청은 처리 기다리는 중으로 돌렸습니다. (${friendlyError(e)})`);
      throw e;
    }
  }

  /** 내가 건 '처리 중' 표를 풀어 '대기'로(원래 바꿀 선생님 그대로). 다시 읽지 못하면 그대로 한 번 써 본다 */
  private async releaseClaim(r: IDutyRequest, token: string, orig: IDutyRequest): Promise<void> {
    const back: IDutyRequest = { ...orig, status: '대기', rawStatus: '대기', by: '', byAt: '', answer: '' };
    try {
      const x = await this.readRequest(r.row);
      if (x && x.id === r.id && x.status === '처리 중' && x.answer === token) await this.writeRequest(r.row, back);
      return;
    } catch {
      /* 다시 읽기가 실패: 아래에서 그대로 써 본다 */
    }
    try {
      // 내 표가 막 걸린 참이라(멈춤 판정 전) 그사이 다른 분이 이 줄을 처리했을 수 없다
      await this.writeRequest(r.row, back);
    } catch {
      /* 못 돌려도 멈춘 처리로 보이면 다른 분이 이어서 처리할 수 있다 */
    }
  }

  /** 이 파일 명단(선생님 시트·지도 선생님·당번표 칸)에서 괄호만 다른 같은 이름 */
  private homonyms(days: IDutyDay[]): string[] {
    const b = this.book!;
    const names = b.teachers.map((t) => t.name).concat(rosterNames(days));
    for (const k of Object.keys(b.kindTeachers)) (b.kindTeachers[k] || []).forEach((t) => names.push(t.name));
    return homonymBases(names);
  }

  /** 요청 줄을 '처리 중'(내 표)으로 걸고, 잠시 뒤 다시 읽어 내 표가 그대로인지 본다. 표를 돌려준다 */
  private async claim(r: IDutyRequest, byName: string, at: string, to?: { name: string; email: string }): Promise<{ token: string; cur: IDutyRequest }> {
    const cur = this.checkOpen(await this.readRequest(r.row), r, byName);
    const rand = Math.floor(Math.random() * 1679616)
      .toString(36)
      .padStart(4, '0');
    const token = `${CLAIM_MARK}${Date.now()}-${rand}`;
    // 담당자가 고른 선생님도 적어 둔다(멈췄을 때 이어서 하는 분이 칸이 바뀌었는지 알 수 있게)
    const mark: IDutyRequest = { ...cur, status: '처리 중', rawStatus: '처리 중', by: byName, byAt: at, answer: token, ...(to ? { to: to.name, toEmail: to.email } : {}) };
    await this.writeRequest(r.row, mark);
    let back: IDutyRequest | undefined;
    try {
      await this.settle();
      back = await this.readRequest(r.row);
    } catch (e) {
      // 다시 읽기만 실패: 걸어 둔 표를 풀어 둔다(안 그러면 멈춤 판정까지 아무도 처리 못 함)
      await this.releaseClaim(r, token, cur);
      throw e;
    }
    if (!back || back.id !== r.id || back.status !== '처리 중' || back.answer !== token)
      throw new Error(back && back.id === r.id ? this.whoMsg(back) : '그사이 엑셀의 변경 요청 줄이 바뀌었습니다. 새로 고친 뒤 다시 해 주세요.');
    return { token, cur };
  }

  private whoMsg(x: IDutyRequest): string {
    const who = x.by ? (x.by === AUTO_BY ? '자동 허락' : `${x.by} 선생님`) : '다른 분';
    return x.status === '처리 중' ? `${who}이 지금 이 요청을 처리하고 있습니다. 잠시 뒤 새로 고쳐 확인해 주세요.` : `그사이 이 요청이 처리되었습니다(${x.rawStatus || x.status}, ${who}). 새로 고쳐 확인해 주세요.`;
  }

  /**
   * 수락: 요청 줄을 먼저 '처리 중'으로 걸어 다른 분의 동시 처리를 막고, 당번표를 새로 읽어
   * 그 날짜·지도·자리에 아직 요청한 분이 있는지 확인한 뒤 칸을 바꾸고, 다시 읽어 확인한 다음 요청 줄을 '수락'으로.
   * 도중에 실패하면 바꾼 칸을 되돌리고 요청을 '대기'로 돌린다. 칸이 이미 요청대로 바뀌어 있으면 요청 줄만 마무리한다.
   * to를 넘기면(담당자가 정한 경우) 그 선생님으로.
   */
  public async accept(r: IDutyRequest, byName: string, at: string, answer: string, to?: IDutyTeacher): Promise<IDutyRequest> {
    const b = this.book!;
    const kind = kindOf(r.kind);
    const toName = to ? to.name : r.to;
    if (!toName) throw new Error('대신 설 선생님을 골라 주세요.');
    if (!kind) throw new Error(`'${r.kind}' 지도를 찾지 못했습니다.`);
    if (!b.reqLayout) throw new Error(`'${REQUEST_SHEET}' 시트의 머리글을 찾지 못했습니다.`);
    const key = sk(kind.key, r.slot);
    if (dutySameTeacher(toName, r.from, this.homonyms(b.days)) && dutySameTeacher(r.from, toName, this.homonyms(b.days)))
      throw new Error('요청한 선생님과 바꿀 선생님이 같습니다. 다른 선생님을 골라 주세요.');

    // 1) 요청 줄을 '처리 중'으로
    const { token, cur: orig } = await this.claim(r, byName, at, { name: toName, email: to ? to.email : r.toEmail });
    const mineClaim = (x: IDutyRequest | undefined): boolean => !!x && x.id === r.id && x.status === '처리 중' && x.answer === token;
    const release = async (): Promise<void> => {
      try {
        const x = await this.readRequest(r.row);
        // 원래 바꿀 선생님(담당자에게 맡긴 요청이면 빈 칸)으로 되돌린다
        if (x && mineClaim(x)) await this.writeRequest(r.row, { ...x, status: '대기', rawStatus: '대기', by: '', byAt: '', answer: '', to: orig.to, toEmail: orig.toEmail });
      } catch {
        /* 못 돌려도 멈춘 처리로 보이면 다른 분이 이어서 처리할 수 있다 */
      }
    };

    type Change = { date: string; key: string; row: number; value: string; old: string };
    const changes: Change[] = [];
    let L = b.layout;
    try {
      // 2) 같은 날·같은 분을 건드리는 다른 요청이 먼저 '처리 중'이면 양보
      const reqs = (await this.nextRequestRow()).requests;
      const rival = overlappingRequests({ ...r, to: toName }, reqs).find((x) => x.status === '처리 중' && !claimStale(x) && x.answer < token);
      if (rival) throw new Error(`같은 날 당번을 건드리는 다른 요청(${rival.from} 선생님)을 ${rival.by === AUTO_BY ? '자동 허락' : `${rival.by} 선생님`}이 처리하고 있습니다. 잠시 뒤 새로 고쳐 다시 해 주세요.`);

      // 3) 당번표를 새로 읽어 날짜·지도·자리·이름을 함께 확인(줄이 정렬·삽입돼도 맞는 줄을 찾는다)
      const fresh = await this.used(ROSTER_SHEET);
      const p = parseRoster(fresh.values, fresh.address);
      L = p.layout;
      const hom = this.homonyms(p.days);
      const day = p.days.find((d) => d.date === r.date);
      if (!day || day.rows[key] === undefined) throw new Error(`당번표에 ${dayLabel(r.date)} ${r.kind} ${r.slot} 줄이 없습니다. 새로 고쳐 확인해 주세요.`);
      const cur = day.cells[key] || '';
      // 칸이 이미 요청대로 바뀌어 있으면(앞서 칸만 쓰고 요청 줄 쓰기가 실패한 경우) 칸은 그대로 두고 마무리
      const already = !!cur && dutySameTeacher(cur, toName, hom) && !dutySameTeacher(cur, r.from, hom);
      if (!already && (!cur || !dutySameTeacher(cur, r.from, hom)))
        throw new Error(`당번표의 ${dayLabel(r.date)} ${r.slot} 칸이 그사이 '${cur || '빈 칸'}'(으)로 바뀌어 처리할 수 없습니다.`);
      if (!already) changes.push({ date: r.date, key, row: day.rows[key], value: toName, old: cur });
      if (r.swapDate) {
        const sd = p.days.find((d) => d.date === r.swapDate);
        const s2 = slotOf(sd, kind, toName, hom);
        if (sd && s2) {
          const k2 = sk(kind.key, s2);
          changes.push({ date: r.swapDate, key: k2, row: sd.rows[k2], value: r.from, old: sd.cells[k2] || '' });
        } else if (!already || !slotOf(sd, kind, r.from, hom))
          throw new Error(`${dayLabel(r.swapDate)}에 ${toName} 선생님의 ${kind.name} 당번이 없어 맞바꿀 수 없습니다.`);
      }
    } catch (e) {
      await release();
      throw e;
    }

    // 4) 칸 쓰기(칸마다). 중간에 실패하면 쓴 칸을 되돌린다
    const label = (c: Change): string => `${dayLabel(c.date)} ${splitKey(c.key).slot}`;
    const undo = async (list: Change[], onlyIfMine: boolean): Promise<Change[]> => {
      const left: Change[] = [];
      let now: IDutyDay[] | undefined;
      if (onlyIfMine)
        try {
          const u = await this.used(ROSTER_SHEET);
          now = parseRoster(u.values, u.address).days;
        } catch {
          now = undefined;
        }
      for (const c of list.slice().reverse()) {
        if (onlyIfMine) {
          const d = now ? now.find((x) => x.date === c.date) : undefined;
          // 다른 분이 이미 다른 이름으로 바꾼 칸은 건드리지 않는다
          if (!d || d.rows[c.key] !== c.row || (d.cells[c.key] || '') !== c.value) continue;
        }
        try {
          await this.writeCells(ROSTER_SHEET, c.row, L.teacher, [[c.old]]);
        } catch {
          left.push(c);
        }
      }
      return left;
    };
    const partial = (left: Change[]): string =>
      `당번표가 일부만 바뀌었습니다(${left.map((c) => `${label(c)}: ${c.value}`).join(', ')}). 당번표를 열어 확인하고 바로잡아 주세요.`;
    const written: Change[] = [];
    try {
      for (const c of changes) {
        await this.writeCells(ROSTER_SHEET, c.row, L.teacher, [[c.value]]);
        written.push(c);
      }
    } catch (e) {
      const left = await undo(written, false);
      if (!left.length) await release();
      throw new Error(left.length ? `${partial(left)} (${friendlyError(e)})` : `당번표를 바꾸지 못했습니다. 바꾼 칸은 되돌렸습니다. 잠시 뒤 다시 해 주세요. (${friendlyError(e)})`);
    }

    // 5) 잠시 뒤 다시 읽어 칸과 요청 줄이 그대로인지 확인(같은 칸을 동시에 고친 분, 그사이 취소·거절)
    let check: { days: IDutyDay[]; layout: IRosterLayout } | undefined;
    let fail: string | undefined;
    try {
      if (changes.length) await this.settle();
      const u = await this.used(ROSTER_SHEET);
      check = parseRoster(u.values, u.address);
      const days = check.days;
      const lost = changes.filter((c) => {
        const d = days.find((x) => x.date === c.date);
        return !d || (d.cells[c.key] || '') !== c.value;
      });
      const req = await this.readRequest(r.row);
      if (!mineClaim(req)) fail = req && req.id === r.id ? this.whoMsg(req) : '그사이 엑셀의 변경 요청 줄이 바뀌었습니다. 새로 고친 뒤 다시 해 주세요.';
      else if (lost.length) fail = `그사이 다른 분이 당번표의 ${lost.map(label).join(', ')} 칸을 바꿨습니다. 새로 고쳐 확인해 주세요.`;
    } catch (e) {
      fail = `당번표를 다시 확인하지 못했습니다. (${friendlyError(e)})`;
    }
    if (fail) {
      const left = await undo(changes, true);
      await release();
      throw new Error(left.length ? `${fail} ${partial(left)}` : `${fail}${changes.length ? ' 바꾼 칸은 되돌렸습니다.' : ''}`);
    }

    // 6) 요청 줄을 '수락'으로 마무리
    const cur = (await this.readRequest(r.row).catch(() => undefined)) || { ...r };
    const done: IDutyRequest = {
      ...cur,
      status: '수락',
      rawStatus: '수락',
      by: byName,
      byAt: at,
      answer,
      to: toName,
      toEmail: to ? to.email : r.toEmail
    };
    try {
      if (!mineClaim(cur)) throw new Error(this.whoMsg(cur));
      await this.writeRequest(r.row, done);
    } catch (e) {
      const left = await undo(changes, true);
      await release();
      throw new Error(left.length ? `${partial(left)} (${friendlyError(e)})` : `요청 기록을 마무리하지 못해 바꾼 칸을 되돌렸습니다. 다시 해 주세요. (${friendlyError(e)})`);
    }
    if (check) {
      b.days = check.days;
      b.layout = check.layout;
    }
    b.requests = b.requests.map((x) => (x.row === r.row && x.id === r.id ? done : x));
    return done;
  }
}

/**
 * 지도 당번 저장소: 지도마다 엑셀 한 개(경건반·중식지도·정문지도 당번표).
 * 화면에는 세 파일을 합친 book을 주고, 쓰기는 그 지도 파일로 보낸다.
 */
export class DutyStore {
  public book: IDutyBook | undefined;
  public readonly parts: { [kind: string]: DutyFile } = {};
  public readonly legacy: DutyFile;

  /** links = settings.files.duty(지도별 공유 링크, 없으면 설정 폴더의 기본 파일) */
  constructor(graph: Graph, loc: IStoreLocation, links?: { [kind: string]: string }) {
    DUTY_KINDS.forEach((k) => (this.parts[k.key] = new DutyFile(graph, loc, dutyFileOf(k), (links && links[k.key]) || undefined)));
    this.legacy = new DutyFile(graph, loc, DUTY_FILE);
  }

  private part(kind: IDutyKind | string | undefined): DutyFile {
    const k = typeof kind === 'string' ? kindOf(kind) : kind;
    const p = k && this.parts[k.key];
    if (!k || !p) throw new Error(`'${String(kind)}' 지도를 찾지 못했습니다.`);
    if (!p.book) throw new Error(`${p.file}이(가) 없습니다. 지도 당번 화면 위쪽에서 먼저 만들어 주세요.`);
    return p;
  }

  /** 지도 파일이 없는 지도 */
  public missing(): IDutyKind[] {
    return DUTY_KINDS.filter((k) => !this.parts[k.key].book);
  }

  /** 세 파일을 합친 화면용 book 다시 만들기 */
  private merge(): IDutyBook | undefined {
    const have = DUTY_KINDS.filter((k) => this.parts[k.key].book);
    if (!have.length) return (this.book = undefined);
    const first = this.parts[have[0].key].book!;
    const byDate: { [d: string]: IDutyDay } = {};
    const teachers: IDutyTeacher[] = [];
    const kindTeachers: { [kind: string]: IDutyTeacher[] | undefined } = {};
    const files: { [kind: string]: { webUrl: string } | undefined } = {};
    let requests: IDutyRequest[] = [];
    for (const k of DUTY_KINDS) {
      const b = this.parts[k.key].book;
      if (!b) continue;
      files[k.key] = { webUrl: b.webUrl };
      kindTeachers[k.key] = b.teachers.length ? b.teachers.slice() : undefined;
      b.teachers.forEach((t) => !teachers.some((x) => x.name === t.name) && teachers.push(t));
      requests = requests.concat(b.requests);
      for (const d of b.days) {
        const m = byDate[d.date] || (byDate[d.date] = { date: d.date, cells: {}, rows: {}, note: '' });
        // 다른 지도 줄은 이 지도 파일에 있어도 무시(지도마다 자기 파일만 믿는다)
        for (const key of Object.keys(d.cells)) if (key.indexOf(`${k.key}/`) === 0) m.cells[key] = d.cells[key];
        for (const key of Object.keys(d.rows)) if (key.indexOf(`${k.key}/`) === 0) m.rows[key] = d.rows[key];
        if (d.note) m.note = m.note ? `${m.note} · ${d.note}` : d.note;
      }
    }
    this.book = {
      driveId: first.driveId,
      itemId: first.itemId,
      webUrl: first.webUrl,
      files,
      days: Object.keys(byDate)
        .sort()
        .map((d) => byDate[d]),
      layout: first.layout,
      teachers,
      kindTeachers,
      requests: requests.sort((a, b) => (a.at < b.at ? -1 : a.at > b.at ? 1 : 0)),
      reqLayout: first.reqLayout
    };
    return this.book;
  }

  public async load(): Promise<IDutyBook | undefined> {
    // 한 파일이 실패해도 읽은 것끼리는 합쳐 두고(반쯤 섞인 상태 방지), 오류는 알린다
    const res = await Promise.all(DUTY_KINDS.map((k) => this.parts[k.key].load().then(() => undefined, (e: unknown) => e)));
    const book = this.merge();
    const bad = res.find((e) => e !== undefined);
    if (bad) throw bad;
    return book;
  }

  /** 1.40까지의 합친 파일이 있으면 그 내용(나눠 옮기기용) */
  public loadLegacy(): Promise<IDutyBook | undefined> {
    return this.legacy.load();
  }

  /** 지도 파일 만들기(이미 있으면 그대로) */
  public async create(kind: IDutyKind, file: ArrayBuffer): Promise<void> {
    await this.parts[kind.key].create(file);
    await this.parts[kind.key].load();
    this.merge();
  }

  public async setCells(changes: { [date: string]: { [key: string]: string } }): Promise<number> {
    const byKind: { [kind: string]: { [date: string]: { [key: string]: string } } } = {};
    for (const date of Object.keys(changes))
      for (const key of Object.keys(changes[date])) {
        const k = splitKey(key).kind;
        if (!k) continue;
        const c = byKind[k.key] || (byKind[k.key] = {});
        (c[date] || (c[date] = {}))[key] = changes[date][key];
      }
    let n = 0;
    try {
      for (const kk of Object.keys(byKind)) n += await this.part(kk).setCells(byKind[kk]);
    } finally {
      this.merge();
    }
    return n;
  }

  public async renameSlot(kind: IDutyKind, from: string, to: string): Promise<number> {
    const p = this.parts[kind.key];
    if (!p.book) return 0;
    const n = await p.renameSlot(kind, from, to);
    this.merge();
    return n;
  }

  /**
   * 선생님 명단이 바뀌었을 때: 각 지도 파일의 '선생님' 시트에서 명단에 없는 분은 빼고 이메일을 고친다.
   * 어느 지도에도 없던 새 선생님은 모든 지도에 넣는다.
   * fixed[지도] = 관리자·담당자가 '지도 당번 선생님'에서 정한 명단(그룹 − 뺀 분)이 있으면 그 지도는 그 명단으로.
   */
  public async writeTeachers(list: IDutyTeacher[], fixed: { [kind: string]: IDutyTeacher[] } = {}): Promise<void> {
    const known = (this.book ? this.book.teachers : []).map((t) => t.name);
    const fresh = list.filter((t) => known.indexOf(t.name) < 0);
    for (const k of DUTY_KINDS) {
      const p = this.parts[k.key];
      if (!p.book) continue;
      if (fixed[k.key]) {
        await p.writeTeachers(fixed[k.key].slice().sort((a, b) => a.name.localeCompare(b.name, 'ko')));
        continue;
      }
      const keep = p.book.teachers.length ? list.filter((t) => p.book!.teachers.some((x) => x.name === t.name)).concat(fresh) : list;
      await p.writeTeachers(keep.sort((a, b) => a.name.localeCompare(b.name, 'ko')));
    }
    this.merge();
  }

  /** 이 지도에 들어가는 선생님(그 지도 파일의 '선생님' 시트) */
  public async writeKindTeachers(kind: IDutyKind, list: IDutyTeacher[]): Promise<void> {
    await this.part(kind).writeTeachers(list.slice(0, KIND_SHEET_ROWS));
    this.merge();
  }

  private async after<T>(p: Promise<T>): Promise<T> {
    try {
      return await p;
    } finally {
      this.merge();
    }
  }

  public addRequest(r: Omit<IDutyRequest, 'row'>): Promise<IDutyRequest> {
    return this.after(this.part(r.kind).addRequest(r));
  }

  public removeRequest(r: IDutyRequest): Promise<void> {
    return this.after(this.part(r.kind).removeRequest(r));
  }

  public cancel(r: IDutyRequest, byName: string, at: string): Promise<IDutyRequest> {
    return this.after(this.part(r.kind).cancel(r, byName, at));
  }

  public reject(r: IDutyRequest, byName: string, at: string, answer: string): Promise<IDutyRequest> {
    return this.after(this.part(r.kind).reject(r, byName, at, answer));
  }

  public accept(r: IDutyRequest, byName: string, at: string, answer: string, to?: IDutyTeacher): Promise<IDutyRequest> {
    return this.after(this.part(r.kind).accept(r, byName, at, answer, to));
  }
}

/** 합친 파일(1.40까지)의 한 지도 줄·요청 → 새 지도 파일에 넣을 내용 */
export function legacyPart(old: IDutyBook, kind: IDutyKind): { teachers: IDutyTeacher[]; rows: { date: string; slot: string; name: string }[]; requests: IDutyRequest[] } {
  const rows: { date: string; slot: string; name: string }[] = [];
  for (const d of old.days)
    for (const key of Object.keys(d.cells)) {
      const s = splitKey(key);
      if (s.kind === kind && d.cells[key]) rows.push({ date: d.date, slot: s.slot, name: d.cells[key] });
    }
  const own = old.kindTeachers[kind.key];
  return {
    teachers: own && own.length ? own : old.teachers,
    rows,
    requests: old.requests.filter((r) => kindOf(r.kind) === kind)
  };
}

// ---------------------------------------------------------------- 당번을 서는 선생님

/** 지도 당번은 교사 계정(t000@…)만 선다. s000@… 등 다른 계정은 뺀다(사용자 2026-12-07). 이메일이 없으면 그대로 둔다 */
export function isDutyAccount(email?: string): boolean {
  return !email || /^t\d+@/i.test(email.trim());
}

export function dutyPool<T extends { email?: string }>(list: T[]): T[] {
  return list.filter((t) => isDutyAccount(t.email));
}

// ---------------------------------------------------------------- 당번 정하기: 횟수·엑셀 입력

/** 그 달이 든 학년도(3월 ~ 다음 해 2월) */
export function schoolYearRange(month: string): { from: string; to: string; label: string } {
  const [y, m] = month.split('-').map(Number);
  const sy = m >= 3 ? y : y - 1;
  return { from: `${sy}-03-01`, to: `${sy + 1}-02-31`, label: `${sy}학년도` };
}

export interface IDutyCount {
  name: string;
  /** 고른 기간(보통 이 달) */
  month: number;
  /** 학년도 전체 */
  year: number;
}

/**
 * 선생님별 당번 횟수. cells = [날짜, 이름] 목록(저장 전 고친 칸까지 반영한 값).
 * 명단(known)에 있는 선생님은 0번이어도 나오고, 이름은 명단 이름으로 맞춘다('김영연' = '김영연(사회)').
 * 적게 선 선생님부터(같으면 가나다순).
 */
export function dutyCounts(cells: { date: string; name: string }[], known: string[], month: { from: string; to: string }): IDutyCount[] {
  const by: { [name: string]: IDutyCount } = {};
  known.forEach((n) => (by[n] = by[n] || { name: n, month: 0, year: 0 }));
  for (const c of cells) {
    const v = c.name.trim();
    if (!v || isNoDuty(v)) continue;
    const name = known.find((k) => k === v) || known.find((k) => sameTeacher(v, k)) || v;
    const o = (by[name] = by[name] || { name, month: 0, year: 0 });
    o.year++;
    if (c.date >= month.from && c.date <= month.to) o.month++;
  }
  return Object.keys(by)
    .map((k) => by[k])
    .sort((a, b) => a.year - b.year || a.month - b.month || a.name.localeCompare(b.name, 'ko'));
}

export interface IPlanUpload {
  /** 날짜 → 자리 → 이름(빈 칸은 '' = 지우기) */
  cells: { [date: string]: { [slot: string]: string } };
  /** 표에 없는 자리 열(이 지도에 없는 자리) */
  extra: string[];
  /** 엑셀에 열이 없는 자리 */
  missing: string[];
  /** 날짜를 못 읽은 줄 수 */
  badDates: number;
}

/**
 * '당번 입력 양식' 엑셀(내려받은 양식) 읽기. 첫 열 근처의 '날짜' 머리글 줄을 찾고,
 * 머리글이 자리 이름인 열만 읽는다(요일·비고 등은 건너뜀).
 */
export function planFromRows(rows: string[][], slotNames: string[]): IPlanUpload {
  const norm = (x: string): string => (x || '').replace(/\s/g, '');
  const head = rows.findIndex((r) => r.some((c) => norm(c) === '날짜'));
  const out: IPlanUpload = { cells: {}, extra: [], missing: [], badDates: 0 };
  if (head < 0) {
    out.missing = slotNames.slice();
    return out;
  }
  const hr = rows[head];
  const dateCol = hr.findIndex((c) => norm(c) === '날짜');
  const cols: { col: number; slot: string }[] = [];
  hr.forEach((c, i) => {
    const h = norm(c);
    if (!h || i === dateCol || /^(요일|비고|메모)$/.test(h)) return;
    const slot = slotNames.find((s) => norm(s) === h);
    if (slot) cols.push({ col: i, slot });
    else out.extra.push(c.trim());
  });
  out.missing = slotNames.filter((s) => !cols.some((c) => c.slot === s));
  for (const r of rows.slice(head + 1)) {
    const raw = (r[dateCol] || '').trim();
    const vals = cols.map((c) => (r[c.col] || '').trim());
    if (!raw) {
      if (vals.some((v) => !!v)) out.badDates++;
      continue;
    }
    const date = toIso(/^\d+(\.\d+)?$/.test(raw) ? Number(raw) : raw);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) {
      out.badDates++;
      continue;
    }
    const day = (out.cells[date] = out.cells[date] || {});
    cols.forEach((c, i) => (day[c.slot] = vals[i]));
  }
  return out;
}

/** 요청 번호(시간 기반, 사람이 읽을 수 있게) */
export function newRequestId(now: Date = new Date()): string {
  const p = (n: number, w: number = 2): string => String(n).padStart(w, '0');
  // 끝의 임의 세 글자: 같은 0.1초에 두 분이 보내도 번호가 겹치지 않게
  const rand = Math.floor(Math.random() * 46656)
    .toString(36)
    .padStart(3, '0');
  return `R${now.getFullYear() % 100}${p(now.getMonth() + 1)}${p(now.getDate())}-${p(now.getHours())}${p(now.getMinutes())}${p(now.getSeconds())}${p(now.getMilliseconds(), 3).slice(0, 1)}-${rand}`;
}
