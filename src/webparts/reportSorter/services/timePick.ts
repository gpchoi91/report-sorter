/**
 * 예약 시각 고르기(10회차): 시(00~23)·분(00·10·…·50)을 따로 고르고 'HH:MM' 한 값으로 저장한다.
 * 예약 알림 흐름이 10분마다 돌아서 분은 10분 단위만 고른다.
 */

const two = (n: number): string => (n < 10 ? `0${n}` : String(n));

/** 고를 수 있는 시: '00' ~ '23' */
export const PICK_HOURS: string[] = Array.from({ length: 24 }, (_, i) => two(i));
/** 고를 수 있는 분: '00', '10', … '50' */
export const PICK_MINUTES: string[] = ['00', '10', '20', '30', '40', '50'];
/** 고를 수 있는 예약 시각 전체(하루 종일 00:00 ~ 23:50, 10분 단위, 144개) */
export const RESERVE_TIMES: string[] = PICK_HOURS.reduce<string[]>((out, h) => out.concat(PICK_MINUTES.map((m) => `${h}:${m}`)), []);

/** 'HH:MM'(또는 'H:MM') → 하루의 몇 번째 분인지. 모양이 틀리면 -1 */
export function timeMinutes(v: string): number {
  const m = /^(\d{1,2}):(\d{2})$/.exec((v || '').trim());
  if (!m) return -1;
  const h = +m[1];
  const mm = +m[2];
  if (h > 23 || mm > 59) return -1;
  return h * 60 + mm;
}

/** 분 수 → 'HH:MM' */
const fromMinutes = (n: number): string => `${two(Math.floor(n / 60))}:${two(n % 60)}`;

/**
 * 저장된 'HH:MM'을 시·분 칸으로 나눈다. 예전에 저장한 값('07:30')은 그대로 읽고,
 * 10분 단위가 아닌 분은 그 앞 10분으로(목록에 있는 값으로) 보인다. 모양이 틀리면 fallback(기본 07:30).
 */
export function splitTime(v: string, fallback: string = '07:30'): { h: string; m: string } {
  let n = timeMinutes(v);
  if (n < 0) n = timeMinutes(fallback);
  if (n < 0) n = 0;
  const h = Math.floor(n / 60);
  const m = Math.floor((n % 60) / 10) * 10;
  return { h: two(h), m: two(m) };
}

/** 시·분 칸 → 'HH:MM' */
export function joinTime(h: string, m: string): string {
  return `${two(Math.min(23, Math.max(0, parseInt(h, 10) || 0)))}:${two(Math.min(59, Math.max(0, parseInt(m, 10) || 0)))}`;
}

/**
 * 오늘 예약을 걸 때 고를 수 있는 가장 이른 시각(10분 단위). 그 시각 10분 전까지만 걸 수 있다(흐름이 놓치지 않게).
 * 오늘 더 고를 시각이 없으면(23:40 이후) undefined.
 */
export function earliestReserve(now: Date = new Date()): string | undefined {
  // 예약 시각 t는 지금 + 10분보다 뒤여야 한다(t - 10 > 지금) → 지금 + 11분을 10분 단위로 올림
  const need = now.getHours() * 60 + now.getMinutes() + 11;
  const t = Math.ceil(need / 10) * 10;
  return t > 23 * 60 + 50 ? undefined : fromMinutes(t);
}

/**
 * 'HH:MM'을 말로: '14:20' → '14시 20분', '07:00' → '7시'(R12U-10: '14:20로'처럼 조사가 틀리지 않게 화면 글은 말로 쓴다).
 * 모양이 틀리면 그대로
 */
export function spokenTime(v: string): string {
  const n = timeMinutes(v);
  if (n < 0) return v;
  const m = n % 60;
  return `${Math.floor(n / 60)}시${m ? ` ${m}분` : ''}`;
}

/** spokenTime + '(으)로': '14시 20분으로', '7시로' */
export function spokenTimeRo(v: string): string {
  const w = spokenTime(v);
  return /분$/.test(w) ? `${w}으로` : /시$/.test(w) ? `${w}로` : `${w}(으)로`;
}

/** 오늘 더 고를 예약 시각이 없을 때(23:40 뒤 오늘 날짜) 시각 칸 옆 안내(R10X-9) */
export const NO_TIME_LEFT_TEXT = "오늘은 더 예약할 수 있는 시각이 없습니다(밤 11시 40분이 지남). '지금 바로 보내기'를 고르거나 다른 날을 골라 주세요.";

/**
 * 시험 감독 화면의 같은 안내를 한 번만, 고른 칸의 선택지 이름대로(R11U-4): 개인 채팅은 '지금 바로 보내기', 채널은 '지금 바로 올리기'
 */
export function noTimeLeftText(personal: boolean, channel: boolean): string {
  const now = personal && channel ? "개인 채팅은 '지금 바로 보내기', 채널은 '지금 바로 올리기'" : channel ? "'지금 바로 올리기'" : "'지금 바로 보내기'";
  return `오늘은 더 예약할 수 있는 시각이 없습니다(밤 11시 40분이 지남). ${now}를 고르거나 다른 날을 골라 주세요.`;
}

/**
 * 시험 감독 '예약할 수 없음' 오류 글(R12U-17): 예약으로 고른 칸(개인 채팅·채널)의 선택지 이름만 말한다(noTimeLeftText와 같게)
 */
export function reserveBlockedText(dayLabel: string, personal: boolean, channel: boolean): string {
  const now = personal && channel ? "개인 채팅은 '지금 바로 보내기', 채널은 '지금 바로 올리기'" : channel ? "'지금 바로 올리기'" : "'지금 바로 보내기'";
  return `${dayLabel} 예약은 걸 수 없습니다(이미 지났거나 예약 시각 10분 전이 지났습니다). 예약 시각을 늦추거나, ${now}를 고르거나, 다른 날을 골라 주세요.`;
}

/**
 * 시를 바꿨을 때 등, 고른 시각이 min보다 이르면 그 시의 고를 수 있는 첫 분(없으면 min 자체)으로 옮긴다.
 * min이 없으면 그대로.
 */
export function fitTime(v: string, min?: string): string {
  if (!min) return v;
  const n = timeMinutes(v);
  const lo = timeMinutes(min);
  if (n < 0 || lo < 0 || n >= lo) return v;
  return fromMinutes(lo);
}

/** 그 날·그 시각 예약을 지금 걸 수 있나: 그 시각 10분 전까지만(흐름이 놓치지 않게). 지난 날은 안 됨 */
export function canReserve(date: string, time: string, today: string, now: Date = new Date()): boolean {
  if (date > today) return true;
  if (date < today) return false;
  const t = timeMinutes(time);
  return t >= 0 && now.getHours() * 60 + now.getMinutes() < t - 10;
}
