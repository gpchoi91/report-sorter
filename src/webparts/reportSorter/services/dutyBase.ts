import { IAppSettings, IPerson } from './config';
import { offDayOf } from './holidays';

/**
 * 지도 당번의 바탕: 지도·자리·파일 이름, 날짜 계산(duty.ts에서 나눔. duty.ts가 그대로 다시 내보낸다).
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

/** 칸에 '없음'을 적으면 그날 그 자리만 당번이 없다(알림·횟수·순번에서 빠짐) */
export const NO_DUTY = '없음';
export function isNoDuty(v: string | undefined): boolean {
  return !!v && v.trim() === NO_DUTY;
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
