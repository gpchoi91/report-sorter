import { Graph, getAllPages, isStatus, serverNowOf } from './graph';
import { IAppConfig } from './config';
import { findRemindList } from './remindList';
import {
  CLAIM_MARK,
  CancelResult,
  SAME_DAY_LAST_MIN,
  cancelRow,
  claimedItem,
  ensureRemindColumns,
  freshClaim,
  ifMatchCall,
  outcomeUnknown,
  pauseBeforeReread,
  readRowNow,
  sameDayClosed,
  sameEtag
} from './dutyRemind';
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

/** 기록 머리(모든 화면이 같은 이름, R12U-13). ⏰는 예약을 거는 곳에만 쓴다 */
export const REMIND_LOG_TITLE = '📋 예약 확인·보낸 기록';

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
  /**
   * 줄을 걸거나 마지막으로 고친 때(목록 항목의 lastModifiedDateTime, 없으면 createdDateTime. 1970년부터 ms).
   * 예약 시각이 지난 뒤 방금 건·다시 건 줄을 '안 감'으로 잘못 보이지 않게 쓴다(R12F-5). 흐름이 실패를 적어도 바뀐다
   */
  changedAt?: number;
  /**
   * 이 화면(시험 감독)이 잡았다 마무리를 확인하지 못한 줄(R17C-2, 목록에는 없고 화면이 붙임). 15분 안이라도 '다른 화면이 바꾸는 중'이
   * 아니라 '확인 필요'로 본다
   */
  mine?: boolean;
}

export interface IRawRemind {
  id: string;
  eTag?: string;
  '@odata.etag'?: string;
  createdDateTime?: string;
  lastModifiedDateTime?: string;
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
  const changed = Date.parse(x.lastModifiedDateTime || x.createdDateTime || '');
  if (!isNaN(changed)) row.changedAt = changed;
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
 * missed = 보냄 = 아니요인데 예약 시각이 한참 지남(지난 날 줄, 오늘 줄은 예약 시각과 건 때 가운데 늦은 쪽 뒤 흐름이 두 번 돌 만큼 지남).
 * 흐름이 꺼졌거나 연결이 끊겼을 수 있음(R11F-2·R12F-5)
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
  /** 예약 중인데 예약 시각이 이미 지남(방금 건 줄 등): 다음 흐름(10분 안)에 간다(R12F-5) */
  due?: boolean;
  /** 못 보냄: 앱이 옛 예약을 바꾸다 멈춰 갔는지 알 수 없는 줄(CLAIM_MARK, R12C-5) */
  unsure?: boolean;
  /** unsure 가운데 방금 잡힌 줄: 다른 화면이 지금 바꾸는 중(R15U-5, CLAIM_FRESH_MIN분 안). 지나면 '확인 필요' */
  busy?: boolean;
}

/** 흐름 '예약 알림 보내기'가 도는 간격(분). 매일 0~23시 10분마다 */
export const FLOW_EVERY_MIN = 10;

/** 오늘 줄은 보낼 차례가 된 뒤 흐름이 이만큼(두 번) 돌아도 안 갔으면 '안 감'으로 본다 */
export const MISSED_AFTER_MIN = 20;

const hmMin = (v: string | undefined): number => {
  const m = /^(\d{1,2}):(\d{2})/.exec((v || '').trim());
  return m ? +m[1] * 60 + +m[2] : -1;
};

/** 오늘 줄이 보낼 차례가 된 때(ms): 예약 시각과 줄을 걸거나 고친 때 가운데 늦은 쪽 뒤 첫 흐름(10분 단위). 날·시각이 틀리면 undefined */
function dueAt(r: { notifyDate?: string; time?: string; changedAt?: number }): number | undefined {
  const d = /^(\d{4})-(\d{2})-(\d{2})$/.exec((r.notifyDate || '').slice(0, 10));
  const t = hmMin(r.time || DEFAULT_NOTIFY_TIME);
  if (!d || t < 0) return undefined;
  const at = new Date(+d[1], +d[2] - 1, +d[3], Math.floor(t / 60), t % 60).getTime();
  const base = Math.max(at, r.changedAt || 0);
  const step = FLOW_EVERY_MIN * 60000;
  return Math.ceil(base / step) * step;
}

/**
 * 보냄 = 아니요 줄이 한참 늦었는지(R11F-2). 지난 날 줄은 늘(흐름은 오늘 줄만 보냄).
 * 오늘 줄은 '언제 걸었는지'도 본다(R12F-5): 예약 시각과 건·고친 때 가운데 늦은 쪽 뒤 첫 흐름부터 20분(흐름 두 번)이 지나야 안 감.
 * 낮에 방금 건 오늘 07:30 알림, 방금 다시 보낸 줄은 다음 흐름이 보낼 때까지 '예약 중'이다
 */
export function overdue(r: { notifyDate?: string; time?: string; changedAt?: number }, now: Date): boolean {
  const d = (r.notifyDate || '').slice(0, 10);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(d)) return false;
  const today = isoDate(now);
  if (d < today) return true;
  if (d > today) return false;
  const at = dueAt(r);
  return at !== undefined && now.getTime() >= at + MISSED_AFTER_MIN * 60000;
}

/**
 * 예약 시각이 지난 뒤에 걸거나 고친 줄인지(R13U-4: '곧 감' 줄의 설명은 이럴 때만 '지난 뒤 걸거나 다시 걸어'라고 말한다).
 * 고친 때(changedAt)를 모르면 false
 */
export function setAfterTime(r: { notifyDate?: string; time?: string; changedAt?: number }): boolean {
  const d = /^(\d{4})-(\d{2})-(\d{2})$/.exec((r.notifyDate || '').slice(0, 10));
  const t = hmMin(r.time || DEFAULT_NOTIFY_TIME);
  if (!d || t < 0 || !r.changedAt) return false;
  return r.changedAt > new Date(+d[1], +d[2] - 1, +d[3], Math.floor(t / 60), t % 60).getTime();
}

/** 예약 시각(또는 건 때)이 이미 지나 다음 흐름을 기다리는 오늘 줄(R12F-5: '예약 중 · 곧 감') */
function pastTime(r: { notifyDate?: string; time?: string }, now: Date): boolean {
  if ((r.notifyDate || '').slice(0, 10) !== isoDate(now)) return false;
  const t = hmMin(r.time || DEFAULT_NOTIFY_TIME);
  return t >= 0 && now.getHours() * 60 + now.getMinutes() >= t;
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
  r: Pick<IRemindLogRow, 'sent' | 'failed' | 'tries' | 'sentAt'> & { notifyDate?: string; time?: string; changedAt?: number; mine?: boolean },
  now?: Date
): ILogStatus {
  const tries = r.tries || 0;
  if (!r.sent) {
    const base: ILogStatus = r.failed || tries ? { state: 'waiting', failures: tries || 1, reason: r.failed } : { state: 'waiting' };
    if (!now) return base;
    if (overdue(r, now)) return { ...base, state: 'missed' };
    return pastTime(r, now) ? { ...base, due: true } : base;
  }
  if ((r.sentAt || '').trim() === QUIET_SENT_AT || (r.failed || '').trim() === QUIET_SENT_AT) return { state: 'quiet' };
  // 앱이 옛 예약을 바꾸다 멈춘 줄: 갔는지 알 수 없다(R12C-5)
  // now를 주면 방금 잡힌 줄은 '다른 화면이 바꾸는 중'으로(R15U-5: 그 몇 분 사이에 받는 분께 쓸데없이 묻지 않게). 판정은 시험 감독 보내기와 같은
  // freshClaim 하나(R16C-5: 고친 때를 모르면 바꾸는 중). now는 서버 시각으로 넘긴다(R16F-2)
  // 이 화면이 남긴 잡힌 줄(mine, R17C-2)은 다른 화면의 일이 아니다: 15분 안이라도 '확인 필요'
  if (claimedItem(r)) return { state: 'failed', failures: 0, reason: CLAIM_MARK, unsure: true, ...(now && !r.mine && freshClaim(r, now) ? { busy: true } : {}) };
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
  if (s.state === 'waiting')
    // '곧 감'만: '안 감'이 되기까지 흐름이 두 번 더 돌 수 있어 '10분 안'은 약속하지 않는다(R13U-4)
    return s.failures ? `예약 중 · 다시 시도 중(${s.failures}/${MAX_TRIES})` : s.due ? '예약 중 · 곧 감' : '예약 중';
  // 선생님 화면에도 보이므로 Power Automate '흐름' 대신 '자동 보내기'(R12U-14)
  if (s.state === 'missed') return `안 감(자동 보내기 확인)${s.failures ? ` · 실패 ${s.failures}번` : ''}`;
  if (s.state === 'failed' && s.unsure) return s.busy ? '다른 화면이 바꾸는 중' : '확인 필요(바꾸다 멈춤)';
  // 시도 횟수는 2번째 이상일 때만(R11U-3). 보낸 시각이 없는 줄은 정말 갔는지 확실하지 않음을 보인다
  if (s.state === 'sent') return `보냄${(s.attempt || 1) >= 2 ? ` · ${s.attempt}번째 시도` : ''}${s.noTime ? '(보낸 시각 기록 없음)' : ''}`;
  if (s.state === 'quiet') return '보내지 않음(오늘 한눈에만)';
  const why = failReason(s.reason);
  return `못 보냄 · ${s.failures || MAX_TRIES}번 실패${why ? `(${why})` : ''}`;
}

/**
 * 거르기 칸. unsure = 앱이 바꾸다 멈춘 줄(확인 필요, R13U-3): 못 보냄(3번 실패)과 따로 센다.
 * busy = 다른 화면이 지금 바꾸는 중인 줄(15분 안, R16U-2): 멈춘 줄('확인 필요')과 따로 센다(받는 분께 묻거나 경고하지 않게)
 */
export type LogTab = 'all' | LogState | 'unsure' | 'busy';

export const LOG_TABS: { key: LogTab; text: string }[] = [
  { key: 'all', text: '전체' },
  { key: 'waiting', text: '예약 중' },
  { key: 'sent', text: '보냄' },
  { key: 'failed', text: '못 보냄' },
  /** 아래 넷은 화면에서 이 칸에 줄이 있을 때만 보인다 */
  { key: 'missed', text: '안 감(자동 보내기 확인)' },
  { key: 'unsure', text: '확인 필요' },
  { key: 'busy', text: '다른 화면이 바꾸는 중' },
  { key: 'quiet', text: '보내지 않음' }
];

/** 한 줄이 들어갈 거르기 칸(확인 필요는 못 보냄과 따로, 바꾸는 중은 확인 필요와 따로) */
export function logTabOf(r: IRemindLogRow, now?: Date): Exclude<LogTab, 'all'> {
  const s = logStatus(r, now);
  return s.busy ? 'busy' : s.unsure ? 'unsure' : s.state;
}

/** now를 주면 예약 시각이 한참 지난 줄을 missed로, 방금 잡힌 줄을 busy로 센다(now는 서버 시각) */
export function logCounts(rows: IRemindLogRow[], now?: Date): { [k in LogTab]: number } {
  const out = { all: rows.length, waiting: 0, sent: 0, failed: 0, quiet: 0, missed: 0, unsure: 0, busy: 0 };
  rows.forEach((r) => out[logTabOf(r, now)]++);
  return out;
}

export function filterLog(rows: IRemindLogRow[], tab: LogTab, now?: Date): IRemindLogRow[] {
  return tab === 'all' ? rows.slice() : rows.filter((r) => logTabOf(r, now) === tab);
}

/**
 * 관리 › 알림·자동화 '오늘 예약 알림' 한 줄(R11C-5·R11U-5). '보내지 않음'(오늘 한눈에만) 줄은 보낼 알림 수에 넣지 않고 따로 적고,
 * '아직 안 보낸 것이 정상' 안내는 예약 시각 전 줄이 있을 때만 붙인다
 */
export function todayCountsText(c: { [k in Exclude<LogTab, 'unsure' | 'busy'>]: number } & { unsure?: number; busy?: number }): string {
  const total = c.all - c.quiet;
  if (!total) return c.quiet ? `오늘 보낼 알림이 없습니다(오늘 한눈에만 적은 줄 ${c.quiet}건).` : '오늘 보낼 알림이 없습니다.';
  return (
    `오늘 보낼 알림 ${total}건 중 ${c.sent}건 보냄` +
    (c.failed ? `, ⚠ ${c.failed}건 못 보냄(3번 실패, 흐름 실행 기록 확인)` : '') +
    // 앱이 옛 예약을 바꾸다 멈춘 줄은 흐름 잘못이 아니다(R13U-3): 따로 적고 받는 분께 확인하게
    (c.unsure ? `, ⚠ 앱이 바꾸다 멈춘 ${c.unsure}건(갔는지 모름, 받는 분께 확인)` : '') +
    // 다른 화면이 지금 바꾸는 중(15분 안)은 멈춘 것이 아니다(R16U-2): 받는 분께 묻게 하지 않고 다시 보라고만
    (c.busy ? `, 다른 화면이 바꾸는 중 ${c.busy}건(몇 분 뒤 다시 보기)` : '') +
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
 * late = 오늘 마지막 흐름(밤 11시 50분)이 지나 날을 옮겨야 함, night = 저녁 9시가 지나 오늘 아침·낮에 갈 알림(R11C-3·R12C-6),
 * dup = 같은 알림이 따로 걸려 있거나 이미 감, unsure = 앱이 바꾸다 멈춰 갔는지 알 수 없음(R12C-5)
 */
export type ResendSkip = 'past' | 'pastAhead' | 'late' | 'night' | 'dup' | 'unsure';

export type ResendSkipCounts = { [k in ResendSkip]: number };

const emptySkips = (): ResendSkipCounts => ({ past: 0, pastAhead: 0, late: 0, night: 0, dup: 0, unsure: 0 });

/** 당번 알림이면 당번 날(제목 '당번|지도|날짜|며칠 전|…'), 아니면 undefined */
const dutyDayOf = (r: Pick<IRemindLogRow, 'kind' | 'title'>): { date: string; before: number } | undefined => {
  if (r.kind !== 'duty' && r.kind !== 'dutyCc') return undefined;
  const p = r.title.split('|');
  return /^\d{4}-\d{2}-\d{2}$/.test(p[2] || '') ? { date: p[2], before: Number(p[3]) } : undefined;
};

/** 다시 보낼 수 있는 상태: 못 보냄(3번 실패해 멈춤), 안 감(예약 시각이 한참 지났는데 보낸 기록 없음, R11F-2) */
const resendable = (r: IRemindLogRow, now: Date): boolean => {
  const s = logStatus(r, now);
  // 다른 화면이 지금 바꾸는 중인 줄(15분 안)은 멈춘 줄이 아니다: 다시 보낼 대상도, '멈춰 갔는지 모름' 수도 아님(R16U-2)
  if (s.busy) return false;
  return s.state === 'failed' || s.state === 'missed';
};

/** 번호가 뒤인 줄(같은 알림이 여럿일 때 가장 새로 건 줄 하나만 다시 보낸다) */
const newer = (x: IRemindLogRow, r: IRemindLogRow): boolean => {
  const n = (y: IRemindLogRow): number => Number(y.id) || 0;
  return n(x) > n(r) || (n(x) === n(r) && x.id > r.id);
};

/**
 * 못 보낸 줄을 다시 보낼지(10회차 g6, 11회차, 12회차). 두 번 가는 것보다 안 가고 화면에 보이는 쪽을 고른다.
 *  - 못 보냄(3번 실패해 멈춘 줄)·안 감(예약 시각이 한참 지났는데 보낸 기록 없음)만 대상
 *  - 앱이 바꾸다 멈춘 줄(갔는지 모름)은 빼기(unsure, R12C-5)
 *  - 알림 날이 오늘보다 앞이면 빼기(날을 옮기면 '오늘·내일' 글이 어긋남, R10X-7·R10X-11). 당번 날이 아직이면 pastAhead
 *  - 오늘 줄인데 지금 뒤 10분이 내일이면(23:50 뒤) 빼기: 알림 날을 옮기면 '오늘' 글이 내일 가고,
 *    연수 독촉은 연수증 제출·연수 지우기 때 그 줄을 찾지 못한다(R10X-11)
 *  - 저녁 9시가 지나면 오늘 아침·낮(9시 전 예약 시각)에 갈 알림은 빼기(밤늦게 가지 않게). 지도 당번 '당일 아침'(R11C-3)뿐 아니라
 *    수업 변경·시험 감독·오늘 한눈에·연수 독촉도 같음(R12C-6). 며칠 전에 미리 알리는 당번 알림('내일 당번')은 그대로 다시 보낸다
 *  - 같은 종류·제목·받는 곳·알림 날의 다른 줄이 보내기 전·이미 감·보내지 않음(오늘 한눈에만)·바꾸다 멈춤이면 빼기
 *    (수업 변경·시험 감독을 다시 보내 새 줄이 생긴 경우. 더 새로운 내용이 따로 있으니 옛 내용을 보내지 않음, R10X-2·R11C-4)
 *  - 못 보냄·안 감 줄끼리 같은 것이 여럿이면 번호가 가장 뒤인 줄 하나만 다시 보낸다(R12C-4: 안 감끼리 서로 막아 하나도 안 가지 않게)
 */
export function resendSkip(r: IRemindLogRow, rows: IRemindLogRow[], now: Date = new Date()): ResendSkip | undefined {
  if (!resendable(r, now)) return undefined;
  if (claimedItem(r)) return 'unsure';
  const today = isoDate(now);
  const duty = dutyDayOf(r);
  if (r.notifyDate < today) return duty && duty.date >= today ? 'pastAhead' : 'past';
  if (r.notifyDate === today && nextSlot(now).date !== today) return 'late';
  if (r.notifyDate === today && sameDayClosed(now) && hmMin(r.time) < SAME_DAY_LAST_MIN && !(duty && duty.before > 0)) return 'night';
  const k = resendKey(r);
  const same = rows.filter((x) => x.id !== r.id && resendKey(x) === k);
  const blocks = (x: IRemindLogRow): boolean => {
    if (claimedItem(x)) return true;
    const st = logStatus(x, now).state;
    return st === 'waiting' || st === 'sent' || st === 'quiet';
  };
  if (same.some(blocks)) return 'dup';
  // 다시 보낼 후보(못 보냄·안 감)끼리 겹치면 번호가 가장 뒤인 줄만(하나만 가게, 읽은 순서와 상관없이)
  if (same.some((x) => resendable(x, now) && newer(x, r))) return 'dup';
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
export function recheckCancel(
  picked: IRemindLogRow[],
  fresh: IRemindLogRow[],
  bulk: boolean,
  now?: Date
): { targets: IRemindLogRow[]; gone: number; changed: number } {
  const targets: IRemindLogRow[] = [];
  let gone = 0;
  let changed = 0;
  for (const p of picked) {
    const f = fresh.find((x) => x.id === p.id);
    if (!f) gone++;
    else if ((!p.sent && f.sent) || (f.sent && !bulk)) changed++;
    // 확인 창을 보는 사이 다른 화면이 잡은 줄(바꾸는 중)은 지우지 않는다(R16U-1: 되돌릴 줄이 없어져 알림을 잃지 않게)
    else if (now && logStatus(f, now).busy) changed++;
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
  // 저녁 9시 전에 갈 알림을 9시 뒤 칸으로 옮길 때는 목록에 원래 시각을 그대로 둔다(R13C-2). 흐름은 시각이 지난 줄을 다음 회차에 보내므로
  // 가는 때는 같고, 다시 실패해도 밤 규칙(예약 시각 21시 전 오늘 줄은 21시 뒤 다시 보내지 않음)이 원래 시각으로 판정해 밤에 다시 가지 않는다
  const keep = at === slot && hmMin(slot.time) >= SAME_DAY_LAST_MIN && hmMin(r.time) >= 0 && hmMin(r.time) < SAME_DAY_LAST_MIN;
  return {
    fields: { Sent: false, SendError: '', Tries: 0, NotifyDate: r.notifyDate, NotifyTime: keep ? r.time : at.time },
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

  /** 이 날 칸마다 건수(관리 화면 '오늘 예약 알림'). 목록이 없으면 undefined. now를 주지 않으면 서버 시각(R16F-2) */
  public async countsOn(date: string, now?: Date): Promise<{ [k in LogTab]: number } | undefined> {
    if (!(await this.list())) return undefined;
    const rows = await this.rowsOn(date);
    return logCounts(rows, now || serverNowOf(this.graph));
  }

  /**
   * 지우기. 이미 없으면(흐름·다른 화면이 먼저 지움) 지운 것으로 본다.
   * etag를 주면 If-Match로 걸어, 읽은 뒤 흐름·다른 화면이 고친 줄(412)은 지우지 않고 false를 돌려준다(R11C-1)
   */
  public async remove(id: string, etag?: string): Promise<boolean> {
    const l = await this.list();
    if (!l) return true;
    const url = `/sites/${l.siteId}/lists/${l.listId}/items/${id}`;
    for (let i = 0; ; i++) {
      try {
        await ifMatchCall(this.graph, url, etag, (h, o) => this.graph.call('DELETE', url, undefined, h, undefined, undefined, o));
        return true;
      } catch (e) {
        if (isStatus(e, 412)) return false;
        if (isStatus(e, 404)) return true;
        // 결과를 모르는 실패(R14C-1): 다시 읽어 없으면 지운 것, 판이 그대로면 닿지 않은 것이라 한 번 더, 바뀌었으면 412처럼
        if (!etag || !outcomeUnknown(e) || i >= 2) throw e;
        await pauseBeforeReread();
        const now = await readRowNow(this.graph, url).catch(() => undefined);
        if (now === 'gone') return true;
        if (!now) throw e;
        if (!sameEtag(now.etag, etag)) return false;
      }
    }
  }

  /**
   * 보내기 전 예약 취소(R13C-1). 읽은 판으로 지우고, 412면 다시 읽어 흐름이 보냈으면 'sent'(보낸 기록은 남김),
   * 아직 안 갔으면(흐름이 한 번 못 보내 실패 횟수만 올림) 새 판으로 다시 지운다. 그래도 못 지우면 까닭('changed'·'busy'·'unread', 아직 갈 수 있음).
   * 읽을 때의 시각·실패 표시·횟수도 넘겨, 그사이 다른 화면이 '다시 보내기'로 다시 건 줄은 지우지 않는다(R15C-5)
   */
  public async cancel(
    id: string,
    etag?: string,
    expect?: Pick<IRemindLogRow, 'title' | 'to' | 'notifyDate' | 'message'> & Partial<Pick<IRemindLogRow, 'time' | 'failed' | 'tries'>>
  ): Promise<CancelResult> {
    const l = await this.list();
    if (!l) return 'removed';
    return cancelRow(this.graph, `/sites/${l.siteId}/lists/${l.listId}/items/${id}`, etag, expect);
  }

  /**
   * 못 보낸 줄 다시 예약. r.etag가 있으면 If-Match로 걸어, 읽은 뒤 흐름이 보냈거나 다른 화면이 고친 줄(412)은
   * 건드리지 않고 changed를 돌려준다(R11C-1: 오래된 화면에서 다시 보내 두 번 가지 않게).
   * 결과를 모르면(R14C-1) 잠깐 쉬고 다시 읽어 판이 그대로면 한 번 더. 그 뒤 412가 나도 앞 다시 걸기가 늦게 적용됐을 수 있어(R15C-1)
   * 다시 읽어 내가 건 모습(실패 표시 없음, 잡힌 줄 아님, 보내기 전이면 시각도 같음)이면 성공으로 본다
   */
  public async resend(r: IRemindLogRow, now: Date = new Date()): Promise<{ date: string; time: string; moved: boolean; changed?: boolean }> {
    const l = await this.list();
    if (!l) throw new Error('예약 알림 목록을 찾지 못했습니다.');
    const x = resendFields(r, now);
    const item = `/sites/${l.siteId}/lists/${l.listId}/items/${r.id}`;
    const changed = { date: x.date, time: x.time, moved: x.moved, changed: true };
    /** 내가 다시 건 모습인지: 실패 표시가 지워졌고(흐름이 그 뒤 보냈어도 같음) 잡힌 줄이 아님. 아직 보내기 전이면 시각도 내가 적은 값 */
    const mine = (cur: Exclude<Awaited<ReturnType<typeof readRowNow>>, 'gone'>): boolean =>
      !cur.failed && !claimedItem(cur) && (cur.sent || cur.time === undefined || (cur.time || '07:30').slice(0, 5) === String(x.fields.NotifyTime || '07:30').slice(0, 5));
    /** 앞 다시 걸기가 결과를 모르게 끝남(R15C-1) */
    let mayHave = false;
    for (let i = 0; ; i++) {
      try {
        await ifMatchCall(this.graph, item, r.etag, (h, o) => this.graph.call('PATCH', `${item}/fields`, x.fields, h, undefined, undefined, o));
        break;
      } catch (e) {
        // 412: 그사이 바뀜. 404: 그사이 지워짐(판을 쥐고 있을 때만 — 다시 걸지 않음)
        if (isStatus(e, 412) || (r.etag && isStatus(e, 404))) {
          if (!mayHave || !isStatus(e, 412)) return changed;
          const cur = await readRowNow(this.graph, item).catch(() => undefined);
          if (cur && cur !== 'gone' && mine(cur)) break;
          return changed;
        }
        // 결과를 모르는 실패(R14C-1): 다시 읽어 판이 그대로면 닿지 않은 것이라 한 번 더. 판이 바뀌었고 실패 표시가 지워졌으면
        // 내가 다시 건 것(그 뒤 흐름이 보냈어도 같음). 그 밖은 그사이 바뀐 것
        if (!r.etag || !outcomeUnknown(e) || i >= 2) throw e;
        mayHave = true;
        await pauseBeforeReread();
        const cur = await readRowNow(this.graph, item).catch(() => undefined);
        if (!cur) throw e;
        if (cur === 'gone') return changed;
        if (sameEtag(cur.etag, r.etag)) continue;
        if (mine(cur)) break;
        return changed;
      }
    }
    return { date: x.date, time: x.time, moved: x.moved };
  }
}
