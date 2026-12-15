import { Graph, getAllPages, isStatus } from './graph';
import { IAppConfig } from './config';
import { findRemindList } from './remindList';
import { ensureRemindColumns, sameDayClosed } from './dutyRemind';
import { isoDate } from './dates';
import { QUIET_SENT_AT } from './classChange';

/**
 * 예약 확인·보낸 기록(10회차): '예약 알림' 목록 한 날의 줄을 예약 중 / 보냄 / 못 보냄으로 나눠 보이고,
 * 못 보낸 줄은 다시 예약한다. 시험 감독·수업 변경·지도 당번·연수 독촉·오늘 한눈에가 함께 쓴다(화면마다 자기 종류만).
 *
 * 흐름 '예약 알림 보내기'가 목록에 적는 값:
 *  - 성공: 보냄(Sent) = 예, 보낸 시각(SentAt) = 'YYYY-MM-DD HH:mm'(10회차부터, 흐름에 넣은 뒤)
 *  - 실패: 실패 횟수(Tries) + 1, 못 보냄(SendError) = '실패 HH:mm', 3번째면 보냄 = 예(멈춤)
 * 그래서 보냄 = 예라도 3번 실패해 멈춘 줄은 '못 보냄'이고, 한두 번 실패한 뒤 간 줄은 '보냄'(Tries + 1번째 시도)이다.
 */

/** 흐름의 성공 쪽 '항목 업데이트'에서 보낸 시각(SentAt)에 넣을 식(관리 › 알림·자동화 안내) */
export const SENT_AT_EXPR = "formatDateTime(convertFromUtc(utcNow(),'Korea Standard Time'),'yyyy-MM-dd HH:mm')";

/** 흐름이 그만두는 실패 횟수 */
export const MAX_TRIES = 3;

/** 앱이 채팅 없이 '오늘 한눈에'에만 보이게 적은 줄의 보낸 시각 표시(classChange.ts, R10X-4) */
export { QUIET_SENT_AT };

/** 시각(NotifyTime)이 빈 줄은 흐름이 이 시각부터 보낸다 */
export const DEFAULT_NOTIFY_TIME = '07:30';

export type RemindKind = 'classChange' | 'duty' | 'dutyCc' | 'digest' | 'training' | 'exam' | 'examChannel' | 'other';

export const REMIND_KIND_LABEL: { [k in RemindKind]: string } = {
  classChange: '수업 변경',
  duty: '지도 당번',
  dutyCc: '당번 사본',
  digest: '오늘 한눈에',
  training: '연수 독촉',
  exam: '시험 감독',
  examChannel: '시험 감독(채널)',
  other: '기타'
};

/** 목록 제목으로 어떤 예약인지 */
export function remindKindOf(title: string | undefined): RemindKind {
  const t = (title || '').trim();
  if (/^당번사본\|/.test(t)) return 'dutyCc';
  if (/^당번\|/.test(t)) return 'duty';
  if (/^한눈에\|/.test(t)) return 'digest';
  if (/^연수\|/.test(t)) return 'training';
  if (/^감독채널\|/.test(t)) return 'examChannel';
  if (/^감독\|/.test(t)) return 'exam';
  // 수업 변경 당일 알림: '받는 분 이름 YYYY-MM-DD'
  if (t.indexOf('|') < 0 && /\d{4}-\d{2}-\d{2}$/.test(t)) return 'classChange';
  return 'other';
}

export interface IRemindLogRow {
  id: string;
  title: string;
  kind: RemindKind;
  /** 알림 날 'YYYY-MM-DD' */
  notifyDate: string;
  /** 예약 시각 'HH:mm'(비었으면 07:30) */
  time: string;
  /** 받는 분 이메일 또는 'channel|팀|채널' */
  to: string;
  channel: boolean;
  sent: boolean;
  /** 못 보냄(SendError) 표시 */
  failed?: string;
  /** 실패 횟수(Tries) */
  tries?: number;
  /** 흐름이 적은 실제 보낸 시각(SentAt). 예전 줄·흐름에 아직 안 넣었으면 없음 */
  sentAt?: string;
  message: string;
  sender?: string;
  /** 읽을 때의 판(eTag). 다시 보내기·취소 때 If-Match로 걸어 그사이 흐름·다른 화면이 고친 줄은 건드리지 않는다(R11C-1) */
  etag?: string;
}

export interface IRawRemind {
  id: string;
  eTag?: string;
  '@odata.etag'?: string;
  fields: {
    Title?: string;
    NotifyDate?: string;
    NotifyTime?: string;
    ToEmail?: string;
    Message?: string;
    Sent?: boolean;
    SendError?: string;
    Tries?: number;
    SentAt?: string;
    Sender?: string;
  };
}

const okTime = (v: string | undefined): string | undefined => {
  const m = /^(\d{1,2}):(\d{2})$/.exec((v || '').trim());
  if (!m || +m[1] > 23 || +m[2] > 59) return undefined;
  return `${m[1].length < 2 ? `0${m[1]}` : m[1]}:${m[2]}`;
};

export function toLogRow(x: IRawRemind): IRemindLogRow {
  const f = x.fields || {};
  const to = f.ToEmail || '';
  const row: IRemindLogRow = {
    id: x.id,
    title: (f.Title || '').trim(),
    kind: remindKindOf(f.Title),
    notifyDate: (f.NotifyDate || '').trim().slice(0, 10),
    time: okTime(f.NotifyTime) || DEFAULT_NOTIFY_TIME,
    to,
    channel: to.indexOf('channel|') === 0,
    sent: !!f.Sent,
    message: typeof f.Message === 'string' ? f.Message : ''
  };
  const failed = (f.SendError || '').trim();
  if (failed) row.failed = failed;
  if (Number(f.Tries) > 0) row.tries = Number(f.Tries);
  const at = (f.SentAt || '').trim();
  if (at) row.sentAt = at;
  if (f.Sender) row.sender = f.Sender;
  const etag = x.eTag || x['@odata.etag'];
  if (etag) row.etag = etag;
  return row;
}

// ---------------------------------------------------------------- 화면마다 자기 종류만

/** 시험 감독 화면: 개인 채팅·채널 게시 */
export const isExamRow = (r: Pick<IRemindLogRow, 'kind'>): boolean => r.kind === 'exam' || r.kind === 'examChannel';
/** 수업 변경 화면: 당일 알림 */
export const isClassChangeRow = (r: Pick<IRemindLogRow, 'kind'>): boolean => r.kind === 'classChange';
/** 지도 당번 › 안내 보내기: 이 지도(kindKey)의 당번 선생님 알림·담당자 사본. 제목 '당번|지도|날짜|며칠 전|자리' */
export function dutyRowMatch(kindKey: string): (r: Pick<IRemindLogRow, 'kind' | 'title'>) => boolean {
  return (r) => (r.kind === 'duty' || r.kind === 'dutyCc') && r.title.split('|')[1] === kindKey;
}
/** 연수 하나: 그 연수의 독촉. 제목 '연수|연수번호|이메일' */
export function trainingRowMatch(trainingId: string): (r: Pick<IRemindLogRow, 'kind' | 'title'>) => boolean {
  return (r) => r.kind === 'training' && r.title.split('|')[1] === trainingId;
}

/** 알림 날 목록에서 기록을 처음 열 날: 오늘까지 가장 최근 날, 없으면 다음 날, 그것도 없으면 오늘 */
export function logStartDate(dates: string[], today: string): string {
  const ok = dates.filter((d) => /^\d{4}-\d{2}-\d{2}$/.test(d)).sort();
  const past = ok.filter((d) => d <= today);
  return past.length ? past[past.length - 1] : ok[0] || today;
}

/**
 * quiet = 앱이 채팅 없이 '오늘 한눈에'에만 보이게 적은 줄(QUIET_SENT_AT)
 * missed = 보냄 = 아니요인데 예약 시각이 한참 지남(지난 날 줄, 오늘 예약 시각 + 20분이 지난 줄). 흐름이 꺼졌거나 연결이 끊겼을 수 있음(R11F-2)
 */
export type LogState = 'waiting' | 'sent' | 'failed' | 'quiet' | 'missed';

export interface ILogStatus {
  state: LogState;
  /** 보냄: 몇 번째 시도에 갔는지 */
  attempt?: number;
  /** 못 보냄: 실패 횟수 / 예약 중: 지금까지 실패 횟수 */
  failures?: number;
  /** 흐름이 적은 실패 표시(사유) */
  reason?: string;
  /** 보냄인데 흐름이 보낸 시각을 적지 않은 줄(예전 줄·흐름에 SentAt을 넣기 전, R11U-3) */
  noTime?: boolean;
}

/** 오늘 줄은 예약 시각 뒤 이만큼(흐름 두 번) 지나도 안 갔으면 '안 감(흐름 확인)'으로 본다 */
export const MISSED_AFTER_MIN = 20;

const hmMin = (v: string | undefined): number => {
  const m = /^(\d{1,2}):(\d{2})/.exec((v || '').trim());
  return m ? +m[1] * 60 + +m[2] : -1;
};

/** 보냄 = 아니요 줄이 예약 시각을 한참 넘겼는지(지난 날이거나 오늘 예약 시각 + 20분이 지남) */
export function overdue(r: { notifyDate?: string; time?: string }, now: Date): boolean {
  const d = (r.notifyDate || '').slice(0, 10);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(d)) return false;
  const today = isoDate(now);
  if (d < today) return true;
  if (d > today) return false;
  const t = hmMin(r.time || DEFAULT_NOTIFY_TIME);
  return t >= 0 && now.getHours() * 60 + now.getMinutes() >= t + MISSED_AFTER_MIN;
}

/**
 * 한 줄의 상태.
 *  - 보냄 = 아니요 → 예약 중(실패했으면 다시 시도 중). now를 주면 예약 시각이 한참 지난 줄은 안 감(흐름 확인)
 *  - 보낸 시각이나 못 보냄 칸이 '보내지 않음'이면 → 보내지 않음(앱이 '오늘 한눈에'에만 보이게 적은 줄, R10X-4·R11F-8)
 *  - 보낸 시각이 있으면 → 보냄(성공 쪽만 적음)
 *  - 못 보냄 표시가 있고 실패 횟수가 1~2 → 보냄(실패 쪽은 3번째에만 보냄 = 예로 바꾸므로, 그 전 보냄 = 예는 성공 쪽)
 *  - 못 보냄 표시가 있고 실패 3번 이상이거나 횟수를 모름 → 못 보냄
 *  - 그 밖 → 보냄(1번째 시도, 또는 실패 횟수 + 1). 보낸 시각이 없으면 noTime
 */
export function logStatus(
  r: Pick<IRemindLogRow, 'sent' | 'failed' | 'tries' | 'sentAt'> & { notifyDate?: string; time?: string },
  now?: Date
): ILogStatus {
  const tries = r.tries || 0;
  if (!r.sent) {
    const base: ILogStatus = r.failed || tries ? { state: 'waiting', failures: tries || 1, reason: r.failed } : { state: 'waiting' };
    return now && overdue(r, now) ? { ...base, state: 'missed' } : base;
  }
  if ((r.sentAt || '').trim() === QUIET_SENT_AT || (r.failed || '').trim() === QUIET_SENT_AT) return { state: 'quiet' };
  if (r.sentAt) return { state: 'sent', attempt: tries + 1 };
  if (r.failed && (tries <= 0 || tries >= MAX_TRIES)) return { state: 'failed', failures: tries || MAX_TRIES, reason: r.failed };
  return { state: 'sent', attempt: tries + 1, noTime: true };
}

/** 흐름이 3번 실패해 멈춘 줄(보냄 = 예로 바뀌었지만 실제로는 안 감) */
export function gaveUp(r: Pick<IRemindLogRow, 'sent' | 'failed' | 'tries' | 'sentAt'>): boolean {
  return logStatus(r).state === 'failed';
}

/** 흐름이 적은 실패 표시('실패 07:50')를 '마지막 07:50'으로(R11U-6: '실패'가 두 번 나오지 않게) */
export function failReason(reason: string | undefined): string {
  const v = (reason || '').trim();
  const m = /^실패\s*(\d{1,2}:\d{2})$/.exec(v);
  return m ? `마지막 ${m[1]}` : v;
}

/** 상태 칸 글 */
export function statusText(s: ILogStatus): string {
  if (s.state === 'waiting') return s.failures ? `예약 중 · 다시 시도 중(${s.failures}/${MAX_TRIES})` : '예약 중';
  if (s.state === 'missed') return `안 감(흐름 확인)${s.failures ? ` · 실패 ${s.failures}번` : ''}`;
  // 시도 횟수는 2번째 이상일 때만(R11U-3). 보낸 시각이 없는 줄은 정말 갔는지 확실하지 않음을 보인다
  if (s.state === 'sent') return `보냄${(s.attempt || 1) >= 2 ? ` · ${s.attempt}번째 시도` : ''}${s.noTime ? '(보낸 시각 기록 없음)' : ''}`;
  if (s.state === 'quiet') return '보내지 않음(오늘 한눈에만)';
  const why = failReason(s.reason);
  return `못 보냄 · ${s.failures || MAX_TRIES}번 실패${why ? `(${why})` : ''}`;
}

export type LogTab = 'all' | LogState;

export const LOG_TABS: { key: LogTab; text: string }[] = [
  { key: 'all', text: '전체' },
  { key: 'waiting', text: '예약 중' },
  { key: 'sent', text: '보냄' },
  { key: 'failed', text: '못 보냄' },
  /** 아래 둘은 화면에서 이 칸에 줄이 있을 때만 보인다 */
  { key: 'missed', text: '안 감(흐름 확인)' },
  { key: 'quiet', text: '보내지 않음' }
];

/** now를 주면 예약 시각이 한참 지난 줄을 missed로 센다 */
export function logCounts(rows: IRemindLogRow[], now?: Date): { [k in LogTab]: number } {
  const out = { all: rows.length, waiting: 0, sent: 0, failed: 0, quiet: 0, missed: 0 };
  rows.forEach((r) => out[logStatus(r, now).state]++);
  return out;
}

export function filterLog(rows: IRemindLogRow[], tab: LogTab, now?: Date): IRemindLogRow[] {
  return tab === 'all' ? rows.slice() : rows.filter((r) => logStatus(r, now).state === tab);
}

/**
 * 관리 › 알림·자동화 '오늘 예약 알림' 한 줄(R11C-5·R11U-5). '보내지 않음'(오늘 한눈에만) 줄은 보낼 알림 수에 넣지 않고 따로 적고,
 * '아직 안 보낸 것이 정상' 안내는 예약 시각 전 줄이 있을 때만 붙인다
 */
export function todayCountsText(c: { [k in LogTab]: number }): string {
  const total = c.all - c.quiet;
  if (!total) return c.quiet ? `오늘 보낼 알림이 없습니다(오늘 한눈에만 적은 줄 ${c.quiet}건).` : '오늘 보낼 알림이 없습니다.';
  return (
    `오늘 보낼 알림 ${total}건 중 ${c.sent}건 보냄` +
    (c.failed ? `, ⚠ ${c.failed}건 못 보냄(3번 실패, 흐름 실행 기록 확인)` : '') +
    (c.missed ? `, ⚠ 예약 시각이 지났는데 보낸 기록이 없는 ${c.missed}건(흐름이 도는지 확인)` : '') +
    (c.waiting ? `, 예약 중 ${c.waiting}건(예약 시각 전이면 정상)` : '') +
    (c.quiet ? `. 그 밖에 오늘 한눈에만 적은 줄 ${c.quiet}건` : '') +
    '.'
  );
}

/** 화면 순서: 예약 시각 → 채널 먼저 → 받는 곳 */
export function sortLog(rows: IRemindLogRow[]): IRemindLogRow[] {
  return rows.slice().sort((a, b) => (a.time < b.time ? -1 : a.time > b.time ? 1 : a.channel !== b.channel ? (a.channel ? -1 : 1) : a.to < b.to ? -1 : a.to > b.to ? 1 : 0));
}

/**
 * 실제 보낸 시각 칸: 없으면 '—'. 알림 날과 같은 날이면 'HH:mm', 다르면 'M/D HH:mm'.
 * 흐름 식이 아닌 다른 모양이면 그대로 보인다.
 */
export function sentAtLabel(r: Pick<IRemindLogRow, 'sentAt' | 'notifyDate'>): string {
  const v = (r.sentAt || '').trim();
  if (!v || v === QUIET_SENT_AT) return '—';
  const m = /^(\d{4})-(\d{2})-(\d{2})[ T](\d{2}):(\d{2})/.exec(v);
  if (!m) return v;
  const day = `${m[1]}-${m[2]}-${m[3]}`;
  return day === r.notifyDate ? `${m[4]}:${m[5]}` : `${+m[2]}/${+m[3]} ${m[4]}:${m[5]}`;
}

/** 받는 분 칸(채널이면 채널 게시, 수업 변경은 제목의 이름, 그 밖에는 명단 이름 → 이메일) */
export function recipientLabel(r: Pick<IRemindLogRow, 'to' | 'channel' | 'kind' | 'title'>, teachers?: { name: string; email: string }[]): string {
  if (r.channel) return '📢 채널 게시';
  const t = (teachers || []).find((y) => (y.email || '').toLowerCase() === r.to.toLowerCase());
  if (t) return t.name;
  if (r.kind === 'classChange') {
    const n = r.title.replace(/\s*\d{4}-\d{2}-\d{2}$/, '').trim();
    if (n) return n;
  }
  return r.to;
}

/** 같은 알림인지 견주는 열쇠: 종류·제목·받는 곳·알림 날(R10X-2) */
const resendKey = (r: IRemindLogRow): string => `${r.kind}\n${r.title}\n${r.to.toLowerCase()}\n${r.notifyDate}`;

/**
 * 다시 보내지 않는 까닭: past = 알림 날이 지남, pastAhead = 알림 날은 지났지만 당번 날은 아직(지금 보내기로 알릴 것, R11F-6),
 * late = 오늘 마지막 흐름(밤 11시 50분)이 지나 날을 옮겨야 함, night = 저녁 9시가 지난 '오늘 당번' 알림(R11C-3),
 * dup = 같은 알림이 따로 걸려 있거나 이미 감
 */
export type ResendSkip = 'past' | 'pastAhead' | 'late' | 'night' | 'dup';

export type ResendSkipCounts = { [k in ResendSkip]: number };

const emptySkips = (): ResendSkipCounts => ({ past: 0, pastAhead: 0, late: 0, night: 0, dup: 0 });

/** 당번 알림이면 당번 날(제목 '당번|지도|날짜|며칠 전|…'), 아니면 undefined */
const dutyDayOf = (r: Pick<IRemindLogRow, 'kind' | 'title'>): { date: string; before: number } | undefined => {
  if (r.kind !== 'duty' && r.kind !== 'dutyCc') return undefined;
  const p = r.title.split('|');
  return /^\d{4}-\d{2}-\d{2}$/.test(p[2] || '') ? { date: p[2], before: Number(p[3]) } : undefined;
};

/** 다시 보낼 수 있는 상태: 못 보냄(3번 실패해 멈춤), 안 감(예약 시각이 한참 지났는데 보낸 기록 없음, R11F-2) */
const resendable = (r: IRemindLogRow, now: Date): boolean => {
  const st = logStatus(r, now).state;
  return st === 'failed' || st === 'missed';
};

/**
 * 못 보낸 줄을 다시 보낼지(10회차 g6, 11회차). 두 번 가는 것보다 안 가고 화면에 보이는 쪽을 고른다.
 *  - 못 보냄(3번 실패해 멈춘 줄)·안 감(예약 시각이 한참 지났는데 보낸 기록 없음)만 대상
 *  - 알림 날이 오늘보다 앞이면 빼기(날을 옮기면 '오늘·내일' 글이 어긋남, R10X-7·R10X-11). 당번 날이 아직이면 pastAhead
 *  - 오늘 줄인데 지금 뒤 10분이 내일이면(23:50 뒤) 빼기: 알림 날을 옮기면 '오늘' 글이 내일 가고,
 *    연수 독촉은 연수증 제출·연수 지우기 때 그 줄을 찾지 못한다(R10X-11)
 *  - 지도 당번 '당일 아침'(오늘 당번입니다) 줄은 저녁 9시가 지나면 빼기(밤늦게 가지 않게, R11C-3)
 *  - 같은 종류·제목·받는 곳·알림 날의 다른 줄이 보내기 전·이미 감·보내지 않음(오늘 한눈에만)이면 빼기
 *    (수업 변경·시험 감독을 다시 보내 새 줄이 생긴 경우. 더 새로운 내용이 따로 있으니 옛 내용을 보내지 않음, R10X-2·R11C-4)
 *    못 보냄 줄끼리 같은 것이 여럿이면 하나(뒤 번호)만 다시 보낸다
 */
export function resendSkip(r: IRemindLogRow, rows: IRemindLogRow[], now: Date = new Date()): ResendSkip | undefined {
  if (!resendable(r, now)) return undefined;
  const today = isoDate(now);
  const duty = dutyDayOf(r);
  if (r.notifyDate < today) return duty && duty.date >= today ? 'pastAhead' : 'past';
  if (r.notifyDate === today && nextSlot(now).date !== today) return 'late';
  if (duty && duty.before === 0 && r.notifyDate === today && sameDayClosed(now)) return 'night';
  const k = resendKey(r);
  const same = rows.filter((x) => x.id !== r.id && resendKey(x) === k);
  if (same.some((x) => { const st = logStatus(x, now).state; return st === 'waiting' || st === 'sent' || st === 'quiet' || st === 'missed'; })) return 'dup';
  // 못 보냄 줄끼리 겹치면 번호가 가장 뒤인 줄만(하나만 가게)
  const idNum = (x: IRemindLogRow): number => Number(x.id) || 0;
  if (same.some((x) => logStatus(x, now).state === 'failed' && (idNum(x) > idNum(r) || (idNum(x) === idNum(r) && x.id > r.id)))) return 'dup';
  return undefined;
}

/** 다시 보낼 수 있는 줄인지 */
export function canResend(r: IRemindLogRow, rows: IRemindLogRow[], now: Date = new Date()): boolean {
  return resendable(r, now) && !resendSkip(r, rows, now);
}

/** 다시 보낼 줄과 빼는 줄 수(확인 창에 알림) */
export function resendPlan(rows: IRemindLogRow[], now: Date = new Date()): { targets: IRemindLogRow[]; skipped: ResendSkipCounts } {
  const skipped = emptySkips();
  const targets: IRemindLogRow[] = [];
  rows.forEach((r) => {
    if (!resendable(r, now)) return;
    const why = resendSkip(r, rows, now);
    if (why) skipped[why]++;
    else targets.push(r);
  });
  return { targets, skipped };
}

export function resendTargets(rows: IRemindLogRow[], now: Date = new Date()): IRemindLogRow[] {
  return resendPlan(rows, now).targets;
}

/**
 * 확인 창에서 '예'를 누른 뒤 목록을 다시 읽어(fresh) 다시 보낼 줄을 다시 고른다(R11C-1·R11C-9).
 * 확인 창에 보인 줄(planned) 가운데 지금도 다시 보낼 수 있는 줄만. 그사이 흐름·다른 화면이 보냈거나,
 * 같은 알림이 새로 걸렸거나, 시각이 지나 빠진 줄은 changed로 센다(두 번 가지 않게)
 */
export function recheckResend(planned: string[], fresh: IRemindLogRow[], now: Date = new Date()): { targets: IRemindLogRow[]; changed: number } {
  const targets = resendPlan(fresh, now).targets.filter((r) => planned.indexOf(r.id) >= 0);
  return { targets, changed: planned.length - targets.length };
}

/**
 * 확인 창에서 '예'를 누른 뒤 목록을 다시 읽어(fresh) 취소·지울 줄을 다시 고른다(R11C-1).
 *  - 이미 없는 줄(흐름·다른 화면이 지움)은 gone
 *  - 보내기 전으로 골랐는데 그사이 보냄 = 예가 된 줄은 지우지 않는다(changed): 보낸 기록이 사라지면 당번표 저장 등이 같은 알림을 다시 건다
 *  - 보낸 기록은 bulk(시험 감독) 화면에서만
 */
export function recheckCancel(picked: IRemindLogRow[], fresh: IRemindLogRow[], bulk: boolean): { targets: IRemindLogRow[]; gone: number; changed: number } {
  const targets: IRemindLogRow[] = [];
  let gone = 0;
  let changed = 0;
  for (const p of picked) {
    const f = fresh.find((x) => x.id === p.id);
    if (!f) gone++;
    else if ((!p.sent && f.sent) || (f.sent && !bulk)) changed++;
    else targets.push(f);
  }
  return { targets, gone, changed };
}

const two = (n: number): string => (n < 10 ? `0${n}` : String(n));

/** 지금 뒤 가장 가까운 10분(흐름이 도는 시각). 23:5x면 다음 날 00:00 */
export function nextSlot(now: Date = new Date()): { date: string; time: string } {
  const min = now.getHours() * 60 + now.getMinutes();
  const t = Math.floor(min / 10) * 10 + 10;
  if (t >= 24 * 60) {
    const d = new Date(now.getFullYear(), now.getMonth(), now.getDate() + 1);
    return { date: isoDate(d), time: '00:00' };
  }
  return { date: isoDate(now), time: `${two(Math.floor(t / 60))}:${two(t % 60)}` };
}

/**
 * 다시 보내기: 같은 줄을 '보내기 전'으로 되돌린다(새 줄을 더하지 않아 다른 화면의 겹침 검사·바꿔 끼우기와 어긋나지 않음).
 * 알림 날은 옮기지 않는다(10회차 g6: 지난 날·23:50 뒤 줄은 resendSkip이 뺀다). 시각이 아직 안 왔으면 그대로, 지났으면 가까운 다음 10분.
 * 실패 표시·실패 횟수는 지워 흐름이 다시 3번까지 시도한다.
 */
export function resendFields(r: IRemindLogRow, now: Date = new Date()): { fields: Record<string, unknown>; date: string; time: string; moved: boolean } {
  const today = isoDate(now);
  const nowHm = `${two(now.getHours())}:${two(now.getMinutes())}`;
  const later = r.notifyDate > today || (r.notifyDate === today && r.time > nowHm);
  const slot = nextSlot(now);
  // 날이 바뀌는 다음 10분(23:50 뒤)이면 옮기지 않는다(resendSkip이 이미 뺌. 여기 와도 날은 그대로)
  const at = later || slot.date !== r.notifyDate ? { date: r.notifyDate, time: r.time } : slot;
  return {
    fields: { Sent: false, SendError: '', Tries: 0, NotifyDate: r.notifyDate, NotifyTime: at.time },
    date: r.notifyDate,
    time: at.time,
    moved: !later && at === slot
  };
}

/** '예약 알림' 목록 한 날 읽기·지우기·다시 예약 */
export class RemindLogStore {
  private ref: Promise<{ siteId: string; listId: string } | undefined> | undefined;
  private cols: Promise<void> | undefined;
  /** 이 목록에 보낸 시각 열이 없어 빼고 읽었는지 */
  public noSentAt = false;

  constructor(
    private graph: Graph,
    private cfg: IAppConfig
  ) {}

  private list(): Promise<{ siteId: string; listId: string } | undefined> {
    if (!this.ref) {
      const p = (async () => {
        const siteId = await this.graph.getSiteId(this.cfg.siteUrl);
        const l = await findRemindList(this.graph, siteId, this.cfg);
        return l ? { siteId, listId: l.id } : undefined;
      })();
      this.ref = p;
      p.catch(() => {
        if (this.ref === p) this.ref = undefined;
      });
    }
    return this.ref;
  }

  /** 새로 생긴 열(보낸 시각 등)을 한 번 더해 본다(권한이 없으면 그냥 둠) */
  private ensure(siteId: string, listId: string): Promise<void> {
    if (!this.cols) this.cols = ensureRemindColumns(this.graph, siteId, listId).catch(() => undefined);
    return this.cols;
  }

  /** 이 알림 날의 줄(목록이 없으면 []) */
  public async rowsOn(date: string): Promise<IRemindLogRow[]> {
    const l = await this.list();
    if (!l || !/^\d{4}-\d{2}-\d{2}$/.test(date)) return [];
    await this.ensure(l.siteId, l.listId);
    const url = (sel: string): string =>
      `/sites/${l.siteId}/lists/${l.listId}/items?$expand=fields($select=${sel})&$filter=fields/NotifyDate eq '${date}'&$top=999`;
    const base = 'Title,NotifyDate,NotifyTime,ToEmail,Message,Sent,SendError,Tries,Sender';
    let r: { value: IRawRemind[] };
    try {
      r = await getAllPages<IRawRemind>(this.graph, url(`${base},SentAt`), { Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly' });
      this.noSentAt = false;
    } catch (e) {
      // 보낸 시각 열을 아직 못 더한 목록: 그 열만 빼고 다시 읽는다(보낸 시각은 '—')
      if (!isStatus(e, 400)) throw e;
      r = await getAllPages<IRawRemind>(this.graph, url(base), { Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly' });
      this.noSentAt = true;
    }
    return r.value.map(toLogRow).filter((x) => x.notifyDate === date);
  }

  /** 이 날 칸마다 건수(관리 화면 '오늘 예약 알림'). 목록이 없으면 undefined */
  public async countsOn(date: string, now: Date = new Date()): Promise<{ [k in LogTab]: number } | undefined> {
    if (!(await this.list())) return undefined;
    return logCounts(await this.rowsOn(date), now);
  }

  /**
   * 지우기. 이미 없으면(흐름·다른 화면이 먼저 지움) 지운 것으로 본다.
   * etag를 주면 If-Match로 걸어, 읽은 뒤 흐름·다른 화면이 고친 줄(412)은 지우지 않고 false를 돌려준다(R11C-1)
   */
  public async remove(id: string, etag?: string): Promise<boolean> {
    const l = await this.list();
    if (!l) return true;
    const url = `/sites/${l.siteId}/lists/${l.listId}/items/${id}`;
    try {
      await guarded(etag, (h) => this.graph.call('DELETE', url, undefined, h));
      return true;
    } catch (e) {
      if (isStatus(e, 412)) return false;
      if (!isStatus(e, 404)) throw e;
      return true;
    }
  }

  /**
   * 못 보낸 줄 다시 예약. r.etag가 있으면 If-Match로 걸어, 읽은 뒤 흐름이 보냈거나 다른 화면이 고친 줄(412)은
   * 건드리지 않고 changed를 돌려준다(R11C-1: 오래된 화면에서 다시 보내 두 번 가지 않게)
   */
  public async resend(r: IRemindLogRow, now: Date = new Date()): Promise<{ date: string; time: string; moved: boolean; changed?: boolean }> {
    const l = await this.list();
    if (!l) throw new Error('예약 알림 목록을 찾지 못했습니다.');
    const x = resendFields(r, now);
    try {
      await guarded(r.etag, (h) => this.graph.call('PATCH', `/sites/${l.siteId}/lists/${l.listId}/items/${r.id}/fields`, x.fields, h));
    } catch (e) {
      if (isStatus(e, 412)) return { date: x.date, time: x.time, moved: x.moved, changed: true };
      throw e;
    }
    return { date: x.date, time: x.time, moved: x.moved };
  }
}

/** If-Match를 걸어 부르고, If-Match를 받지 않는 환경(400)이면 걸지 않고 한 번 더(목록 줄은 대개 받는다) */
async function guarded<T>(etag: string | undefined, fn: (headers?: Record<string, string>) => Promise<T>): Promise<T> {
  if (!etag) return fn();
  try {
    return await fn({ 'If-Match': etag });
  } catch (e) {
    if (!isStatus(e, 400)) throw e;
    return fn();
  }
}
