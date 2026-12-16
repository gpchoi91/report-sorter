import { Graph, GraphError, ICallOpts, IN_UNIT_TEST, friendlyError, getAllPages, isStatus, outcomeUnknown } from './graph';
import { offDayOf } from './holidays';
import { homonymSentNote } from './names';
import { openRemindList } from './remindList';
import { IAppConfig } from './config';
import { REMIND_COLUMNS } from './classChange';
import { IDutyKind, addDays, schoolDaysBefore } from './duty';

/**
 * 지도 당번 예약 알림.
 * '예약 알림' SharePoint 목록에 적어 두면, Power Automate 흐름 '예약 알림 보내기'가 그날 아침 1:1 채팅으로 보낸다.
 * 제목으로 어떤 알림인지 구분한다:
 *  - 당번 선생님: '당번|지도|날짜|며칠 전|자리'
 *  - 담당자 사본: '당번사본|지도|날짜|며칠 전|이메일'
 */

export const BEFORE_CHOICES: { days: number; label: string }[] = [
  { days: 0, label: '당일 아침' },
  { days: 1, label: '1일 전' },
  { days: 2, label: '2일 전' },
  { days: 3, label: '3일 전' },
  { days: 5, label: '1주 전' }
];

export function beforeLabel(n: number): string {
  const c = BEFORE_CHOICES.find((x) => x.days === n);
  return c ? c.label : `${n}일 전`;
}

export interface IRemindKey {
  cc: boolean;
  kind: string;
  date: string;
  before: number;
  /** 당번 선생님 알림이면 자리, 사본이면 받는 이메일 */
  rest: string;
}

export function remindTitle(k: IRemindKey): string {
  return `${k.cc ? '당번사본' : '당번'}|${k.kind}|${k.date}|${k.before}|${k.rest}`;
}

export function parseRemindTitle(t: string): IRemindKey | undefined {
  const m = /^(당번|당번사본)\|([^|]+)\|(\d{4}-\d{2}-\d{2})\|(\d+)\|(.*)$/.exec(t || '');
  if (!m) return undefined;
  return { cc: m[1] === '당번사본', kind: m[2], date: m[3], before: Number(m[4]), rest: m[5] };
}

export interface IRemindItem extends IRemindKey {
  id: string;
  title: string;
  notifyDate: string;
  to: string;
  sent: boolean;
  /** 흐름이 보내지 못했으면 그 표시(SendError) */
  failed?: string;
  tries?: number;
  /** 걸 때 적은 메시지(Message). 읽지 않았으면 없음 */
  message?: string;
  /** 읽을 때의 판(eTag). 지울 때 If-Match로 걸어 그사이 흐름이 보낸 줄은 지우지 않는다(R12C-10) */
  etag?: string;
}

export interface IRemindFields {
  Title: string;
  NotifyDate: string;
  ToEmail: string;
  Message: string;
  Sent: boolean;
  Sender: string;
}

export interface IRemindEntry {
  slot: string;
  name: string;
  email?: string;
  desc?: string;
  /**
   * 같은 이름 선생님인데 칸에 기본 이름만 적힌 경우: 놓치지 않게 같은 이름 선생님 모두에게 보낸다(과도기 안전).
   * 메시지 끝에 사람 수에 맞춘 한 줄(homonymSentNote)이 붙는다
   */
  emails?: string[];
  /** 같은 이름 선생님 중 계정을 찾지 못해 못 보내는 분(괄호 이름). 결과의 missing에 들어간다(말없이 빠지지 않게) */
  sharedMissing?: string[];
}

/** 같은 이름 선생님께 함께 보내는 알림의 끝 한 줄(sent = 보낸 분 수, missing = 못 보낸 분 수). 붙일 말이 없으면 그대로 */
export function withSentNote(html: string, sent: number, missing: number = 0): string {
  const note = homonymSentNote(sent, missing);
  return note ? `${html}<p>${note}</p>` : html;
}

const isWeekend = (date: string): boolean => {
  const [y, m, d] = date.split('-').map(Number);
  const w = new Date(y, m - 1, d).getDay();
  return w === 0 || w === 6;
};

/**
 * 예약 알림 흐름이 마지막으로 도는 시각(23:50)보다 10분 앞. 이때까지 건 오늘 알림은 그날 간다.
 * 10회차: 흐름이 매일(토·일 포함) 0~23시(하루 종일) 도는 것을 기준으로 한다(예전 6~18시면 18:40).
 */
export const LAST_NOTIFY_MIN = 23 * 60 + 40;

/**
 * '당일 아침'(오늘 당번입니다) 알림을 오늘로 걸 수 있는 마지막 시각(10회차 g6, R10X-8): 저녁 9시.
 * 그 뒤에 당번표를 저장하거나 예약하면 오늘의 당일 알림은 새로 걸지 않는다(밤늦게 '오늘 당번입니다'가 가지 않게).
 * 야간 자율학습 감독처럼 저녁 당번도 있어 예전 마감(18:40)보다 늦게 둔다. '며칠 전' 알림은 LAST_NOTIFY_MIN 그대로
 */
export const SAME_DAY_LAST_MIN = 21 * 60;

/** 지금이 오늘의 '당일 아침' 알림을 걸 수 있는 마지막 시각(SAME_DAY_LAST_MIN)을 지났는지 */
export function sameDayClosed(now: Date = new Date()): boolean {
  return now.getHours() * 60 + now.getMinutes() >= SAME_DAY_LAST_MIN;
}

/**
 * 안내 보내기 › '예약 알림 안내 문구'를 저장한 뒤 보이는 글(4회차 인수인계, R4U-7).
 * 이미 걸린 알림은 예전 문구로 남는다. 같은 기간으로 '예약하기'를 다시 누르면 내일 이후 알림 가운데 글이 바뀐 것만
 * 새 알림으로 바꿔 끼우고(scheduleAdds·staleReminders, 취소할 필요 없음) 오늘 갈 알림은 그대로 둔다.
 * 같은 탭 아래 '예전 버전이 건 주말 당번 알림' 막대도 같은 일('예약하기' 한 번 더)을 시킨다.
 */
export const REMIND_NOTICE_SAVED =
  "예약 알림 안내 문구를 저장했습니다. 이미 걸어 둔 알림에 새 문구를 쓰려면 같은 기간으로 '예약하기'를 한 번 더 눌러 주세요(내일 이후 알림을 새 문구로 바꿔 끼웁니다. 오늘 갈 알림은 그대로)."

/**
 * 예약 알림을 걸 수 있는 첫날(D-18). 흐름 '예약 알림 보내기'는 매일(토·일 포함) 0~23시 10분마다 돌고,
 * 시각(NotifyTime)이 없는 당번 알림은 07:30부터 보낼 차례가 된다. 그래서 7시 30분이 지나 건 오늘 알림도
 * 다음 흐름(10분 안)에 간다. 마지막 흐름(23:50)에 못 미칠 만큼 늦으면 내일부터.
 */
export function firstNotifyDay(today: string, now: Date = new Date()): string {
  return now.getHours() * 60 + now.getMinutes() < LAST_NOTIFY_MIN ? today : addDays(today, 1);
}

const dayPart = (v: string): string => (v || '').slice(0, 10);

/**
 * 흐름이 3번 실패해 멈춘 알림(보냄 = 예로 바뀌었지만 실제로는 안 감. remindLog.gaveUp과 같은 규칙: 못 보냄 표시 + 실패 3번 이상이거나 횟수 모름).
 * 이 파일은 remindLog를 부르지 않으므로(remindLog가 이 파일을 부름) 여기 따로 둔다
 */
export function stuckItem(x: Pick<IRemindItem, 'sent' | 'failed' | 'tries'>): boolean {
  // 앱이 바꾸는 중인 줄(CLAIM_MARK, 실패 횟수 0)은 흐름이 멈춘 줄이 아니다(R13C-10: '3번 실패'로 세거나 다시 걸지 않게)
  return !!x.sent && !!x.failed && (!x.tries || x.tries >= 3) && !claimedItem(x);
}

/**
 * 앱이 옛 예약을 새 예약·지금 보내기로 바꾸는 동안 잡아 두는 표시(12회차 R12C-5).
 * 보냄 = 예 + 못 보냄(SendError) = 이 글: 흐름은 보냄 = 예인 줄을 집지 않아 바꾸는 사이에 옛 예약이 따로 가지 않는다.
 * 바꾸기가 끝나면 지우거나 '보냄'으로 적고, 못 하면 원래대로 되돌린다. 도중에 멈춰 남은 줄은 기록에서 '확인 필요'로 보이고
 * 다시 보내기에서 빠진다(갔는지 알 수 없어 두 번 보내지 않게)
 */
export const CLAIM_MARK = '앱이 바꾸는 중';

/** 앱이 바꾸다 멈춘 줄(CLAIM_MARK) */
export function claimedItem(x: { sent?: boolean; failed?: string }): boolean {
  return !!x.sent && (x.failed || '').trim() === CLAIM_MARK;
}

/** 판(eTag) 견주기: '"{guid},3"'·'W/"guid,3"' 모양 차이는 무시하고 guid와 판 번호로 */
export function sameEtag(a: string | undefined, b: string | undefined): boolean {
  const norm = (v: string | undefined): string => {
    const s = (v || '').trim();
    const m = /\{?([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})\}?\s*,\s*(\d+)/i.exec(s);
    return m ? `${m[1].toLowerCase()},${m[2]}` : s.replace(/^W\//, '').replace(/"/g, '');
  };
  return !!a && !!b && norm(a) === norm(b);
}

/** 판(If-Match)을 건 쓰기의 Graph 선택: 서버가 처리했을 수도 있는 실패에 저절로 다시 보내지 않는다(R14C-1) */
export const IF_MATCH_OPTS: ICallOpts = { noRetry: true };

/** 요청이 서버에 닿아 실제로 됐는지 알 수 없는 실패(시간 초과·연결 끊김·5xx, R13C-3·R14C-1). graph.ts로 옮김(R15C-2: 요청 과다는 뺌) */
export { outcomeUnknown };

/**
 * 결과를 모르는 쓰기 뒤 줄을 다시 읽기 전에 잠깐 쉰다(R15C-1·R15C-2). SharePoint가 쓰기를 늦게(응답을 준 뒤) 적용하면 곧바로 다시 읽은 판이
 * 그대로라 '닿지 않음'으로 보고 다시 쓰게 되고, 그 사이 늦은 쓰기가 적용돼 다시 쓴 것이 412가 된다. 쉬면 그런 일이 줄어든다(없어지지는 않아
 * 부른 쪽이 '내가 썼을 수도 있음'을 다음 바퀴까지 기억한다). 시험에서는 기다리지 않는다
 */
export const rereadPause = { ms: IN_UNIT_TEST ? 0 : 1500 };
export const pauseBeforeReread = (): Promise<void> =>
  rereadPause.ms > 0 ? new Promise((resolve) => setTimeout(resolve, rereadPause.ms)) : Promise.resolve();

/**
 * If-Match(읽은 판)를 걸어 목록 한 줄을 고치거나 지운다(R11C-1·R12C-10). 그사이 흐름·다른 화면이 고쳤으면 412.
 * If-Match가 400으로 거절되면(판 모양을 받지 않는 환경) 걸지 않고 바로 다시 보내지 않고, 그 줄의 지금 판을 다시 읽어
 * 읽은 판과 같을 때만 걸지 않고 한 번 더 보낸다. 다르거나 판을 알 수 없으면 412처럼(건드리지 않음) 던진다.
 * 줄이 이미 없으면 다시 읽기의 404를 그대로 던진다.
 * 판을 건 쓰기는 IF_MATCH_OPTS(저절로 다시 보내지 않음)로 보낸다: fn이 받은 opts를 graph.call에 넘겨야 한다. 결과를 모르는 실패
 * (outcomeUnknown)는 그대로 던지니, 부른 쪽이 줄을 다시 읽어 판이 그대로면 '닿지 않음', 바뀌었으면 내용으로 판정한다
 */
export async function ifMatchCall<T>(
  graph: Graph,
  itemPath: string,
  etag: string | undefined,
  fn: (headers?: Record<string, string>, opts?: ICallOpts) => Promise<T>
): Promise<T> {
  if (!etag) return fn();
  try {
    // 판을 건 쓰기는 Graph가 저절로 다시 보내지 않게(R14C-1): 처리된 뒤 502·끊김이면 다시 보낸 쓰기가 자기 판 때문에 412를 받는다
    return await fn({ 'If-Match': etag }, IF_MATCH_OPTS);
  } catch (e) {
    if (!isStatus(e, 400)) throw e;
    const cur = await graph.call<{ eTag?: string; '@odata.etag'?: string } | undefined>('GET', `${itemPath}?$select=id,eTag`);
    const now = cur && (cur.eTag || cur['@odata.etag']);
    if (!sameEtag(now, etag)) throw new GraphError(412, '그사이 다른 곳에서 이 줄을 고쳤습니다.');
    // 판 없이 보내는 대신 쓰기도 저절로 다시 보내지 않는다(R15C-2 덤: 결과를 모르면 부른 쪽이 다시 읽어 판정)
    return fn(undefined, IF_MATCH_OPTS);
  }
}

/**
 * 예약 알림 한 줄을 판을 걸어 지운 결과(R13C-1).
 *  - removed: 지웠다(이미 없던 줄 포함)
 *  - sent: 그사이 자동 보내기가 보냈다(보낸 기록이라 지우지 않고 둠. 알림은 이미 감)
 *  - 지우지 못함(아직 갈 수 있음, 화면이 '취소 못 함'으로 알린다). 까닭을 나눠 화면·문서가 같은 낱말로 알린다(R15U-5):
 *    - changed: 그사이 다른 곳에서 받는 분·날짜·시각·글을 바꿨거나 다시 보내기로 다시 걸었다(또는 계속 바뀜) → '그사이 바뀜'
 *    - busy: 다른 화면이 바꾸는 중(시험 감독 옛 예약을 잡은 줄) → '다른 화면이 바꾸는 중'
 *    - unread: 지웠는지 알 수 없다(결과를 모르는 실패가 이어지거나 다시 읽지 못함, R15C-2) → '확인하지 못함'
 */
export type CancelResult = 'removed' | 'sent' | KeptWhy;

/** 지우지 못한 까닭(R15U-5) */
export type KeptWhy = 'changed' | 'busy' | 'unread';

/** 지우지 못한 결과인지 */
export const isKept = (r: CancelResult): r is KeptWhy => r === 'changed' || r === 'busy' || r === 'unread';

/** 까닭의 짧은 판(괄호 안·목록 칸). 모든 예약 알림 화면·문서가 이 세 낱말을 쓴다(R15U-5) */
export const KEPT_SHORT: { [k in KeptWhy]: string } = {
  changed: '그사이 바뀜',
  busy: '다른 화면이 바꾸는 중',
  unread: '확인하지 못함'
};

/** 까닭별 수 */
export type KeptCounts = { [k in KeptWhy]?: number };

/**
 * 지우지 못한 알림의 문장 판(R15U-5). 앞에 빈칸 하나, 끝은 마침표. 없으면 ''.
 * 예: ' 2건은 그사이 바뀌어, 1건은 다른 화면이 바꾸는 중이라 취소하지 못했습니다(아직 갈 수 있음). 1건은 취소됐는지 확인하지 못했습니다.'
 * verb = '취소'(예약 취소) 또는 '지우기'(목록에서 지우기)
 */
export function keptSentence(c: KeptCounts, verb: '취소' | '지우기' = '취소'): string {
  const n = (k: KeptWhy): number => c[k] || 0;
  const not = verb === '취소' ? '취소하지' : '지우지';
  const parts: string[] = [];
  if (n('changed')) parts.push(`${n('changed')}건은 그사이 바뀌어`);
  if (n('busy')) parts.push(`${n('busy')}건은 다른 화면이 바꾸는 중이라`);
  const head = parts.length ? ` ${parts.join(', ')} ${not} 못했습니다(아직 갈 수 있음).` : '';
  const unread = n('unread') ? ` ${n('unread')}건은 ${verb === '취소' ? '취소됐는지' : '지워졌는지'} 확인하지 못했습니다.` : '';
  return head + unread;
}

/** 결과를 까닭별로 센다 */
export function countKept(list: CancelResult[]): KeptCounts {
  const out: KeptCounts = {};
  list.forEach((r) => {
    if (isKept(r)) out[r] = (out[r] || 0) + 1;
  });
  return out;
}

/** 까닭별 수의 합 */
export const keptTotal = (c: KeptCounts): number => (c.changed || 0) + (c.busy || 0) + (c.unread || 0);

/** 412 뒤 다시 읽은 줄의 지금 모습 */
export interface IRowNow {
  etag?: string;
  sent: boolean;
  failed?: string;
  tries?: number;
  title?: string;
  message?: string;
  to?: string;
  notifyDate?: string;
  /** 알림 시각(NotifyTime). 열이 없는 옛 목록이면 undefined(견주지 않음) */
  time?: string;
}

/**
 * 읽을 때의 줄 내용(R14C-2). 지우다 412가 나 다시 읽었을 때 이 내용이 그대로일 때만 새 판으로 다시 지운다:
 * 흐름은 실패 횟수·표시(Tries·SendError)만 바꾸므로, 제목·받는 곳·알림 날·메시지가 바뀌었으면 다른 화면이 새로 고친 알림이다
 * (오래된 화면이 더 새 알림을 지우지 않게). 준 칸만 견준다
 */
export interface IRowExpect {
  title?: string;
  to?: string;
  notifyDate?: string;
  message?: string;
  /** 알림 시각(R15C-5). 비면 07:30 */
  time?: string;
  /** 읽을 때의 실패 표시·횟수(R15C-5): 그 뒤 표시가 지워지거나 횟수가 줄었으면 다른 화면이 '다시 보내기'로 다시 건 것 */
  failed?: string;
  tries?: number;
}

/** 시각 견주기: 비면 07:30(흐름의 기본) */
const timePart = (v: string | undefined): string => ((v || '').trim() || '07:30').slice(0, 5);

/**
 * 다시 읽은 줄의 내용이 읽을 때(x)와 같은지(R14C-2). x가 없으면 견주지 않는다.
 * 흐름은 실패 표시를 적고 횟수를 올리기만 한다. 실패 표시가 지워졌거나(아직 안 감) 횟수가 줄었거나 시각이 바뀌었으면 다른 화면이
 * '다시 보내기'로 다시 건 것이라 내용이 바뀐 것으로 본다(R15C-5: 낡은 취소가 방금 다시 보낸 줄을 지우지 않게)
 */
export function sameContent(
  now: Pick<IRowNow, 'title' | 'to' | 'notifyDate' | 'message'> & Partial<Pick<IRowNow, 'time' | 'failed' | 'tries' | 'sent'>>,
  x?: IRowExpect
): boolean {
  if (!x) return true;
  if (x.title !== undefined && (now.title || '').trim() !== x.title.trim()) return false;
  if (x.to !== undefined && (now.to || '').trim().toLowerCase() !== x.to.trim().toLowerCase()) return false;
  if (x.notifyDate !== undefined && dayPart(now.notifyDate || '') !== dayPart(x.notifyDate)) return false;
  if (x.message !== undefined && now.message !== undefined && now.message !== x.message) return false;
  if (x.time !== undefined && now.time !== undefined && timePart(now.time) !== timePart(x.time)) return false;
  if ((x.failed || '').trim() && !(now.failed || '').trim() && !now.sent) return false;
  if ((x.tries || 0) > 0 && (now.tries || 0) < (x.tries || 0)) return false;
  return true;
}

/**
 * 한 줄의 지금 판·보냄·실패 표시를 다시 읽는다(없으면 'gone'). 다른 오류는 던진다.
 * 알림 시각(NotifyTime)도 읽는다(R15C-5). 그 열이 없는 옛 목록이라 400이면 시각 없이 다시 읽는다(시각은 견주지 않음)
 */
export async function readRowNow(graph: Graph, itemPath: string): Promise<IRowNow | 'gone'> {
  type F = { Title?: string; Message?: string; Sent?: boolean; SendError?: string; Tries?: number; ToEmail?: string; NotifyDate?: string; NotifyTime?: string };
  type R = { eTag?: string; '@odata.etag'?: string; fields?: F } | undefined;
  const base = 'Title,Message,Sent,SendError,Tries,ToEmail,NotifyDate';
  const get = (sel: string): Promise<R> => graph.call<R>('GET', `${itemPath}?$select=id,eTag&$expand=fields($select=${sel})`);
  let r: R;
  try {
    try {
      r = await get(`${base},NotifyTime`);
    } catch (e) {
      if (!isStatus(e, 400)) throw e;
      r = await get(base);
    }
  } catch (e) {
    if (isStatus(e, 404)) return 'gone';
    throw e;
  }
  if (!r || !r.fields) throw new GraphError(0, '예약 알림 줄을 다시 읽지 못했습니다.');
  const f = r.fields;
  return {
    etag: r.eTag || r['@odata.etag'],
    sent: !!f.Sent,
    failed: (f.SendError || '').trim() || undefined,
    tries: Number(f.Tries) || undefined,
    title: f.Title,
    message: typeof f.Message === 'string' ? f.Message : undefined,
    to: f.ToEmail,
    notifyDate: f.NotifyDate,
    // 열이 있으면(빈 칸이어도) 견준다. 빈 칸은 07:30
    ...('NotifyTime' in f ? { time: f.NotifyTime || '' } : {})
  };
}

/**
 * 다시 읽은 줄이 어떤 상태인지(R13C-1).
 * 흐름은 판을 보지 않고 보냄 = 예만 쓰는 게 아니다: 보내다 실패하면 보냄 = 아니요 그대로 실패 횟수·표시만 올리고,
 * 보낸 뒤에는 보낸 시각(SentAt)을 따로 한 번 더 고친다. 그래서 412는 '보냈다'일 수도, '한 번 못 보냈다(아직 안 감)'일 수도 있다.
 *  - claimed: 다른 화면이 바꾸는 중(CLAIM_MARK). 건드리지 않는다
 *  - sent: 보냄(흐름이 3번 실패해 멈춘 줄은 실제로 가지 않았으므로 open)
 *  - open: 아직 안 감
 */
export function rowNowState(x: Pick<IRowNow, 'sent' | 'failed' | 'tries'>): 'claimed' | 'sent' | 'open' {
  if (claimedItem(x)) return 'claimed';
  if (x.sent && !stuckItem(x)) return 'sent';
  return 'open';
}

/**
 * 예약 알림 한 줄을 읽은 판(If-Match)으로 지운다(R13C-1). 412가 나면 줄을 다시 읽어
 * 흐름이 보냈으면 'sent'(보낸 기록은 남김), 아직 안 갔고 내용(expect)이 그대로면(흐름이 실패 횟수만 올림) 새 판으로 다시 지운다.
 * 못 지우면 까닭을 돌려준다(R15U-5): 다른 화면이 바꾸는 중이면 'busy', 내용을 새로 고쳤거나(R14C-2·R15C-5) 세 번 해도 계속 바뀌면 'changed',
 * 다시 읽지 못했거나 결과를 모르는 실패만 이어졌으면 'unread'(R15C-2: 서버 문제를 '그사이 바뀜'으로 말하지 않게). 판이 없으면 그냥 지운다.
 * 결과를 모르는 실패(5xx·끊김·시간 초과, R14C-1)는 잠깐 쉬고 다시 읽어: 없으면 'removed', 판이 그대로면 닿지 않은 것이라 같은 판으로 다시 지운다.
 * 늦게 적용된 지우기(R15C-1)는 줄이 없어지므로 다음 바퀴의 404·다시 읽기에서 'removed'가 된다.
 * 이미 없으면 'removed'. 412·404·결과 모름 밖의 오류(요청 과다 포함)는 던진다
 */
export async function cancelRow(graph: Graph, itemPath: string, etag: string | undefined, expect?: IRowExpect): Promise<CancelResult> {
  let tag = etag;
  /** 마지막 바퀴가 결과 모름으로 끝남 */
  let lastUnknown = false;
  for (let i = 0; i < 3; i++) {
    let unknown = false;
    try {
      await ifMatchCall(graph, itemPath, tag, (h, o) => graph.call('DELETE', itemPath, undefined, h, undefined, undefined, o));
      return 'removed';
    } catch (e) {
      if (isStatus(e, 404)) return 'removed';
      if (!tag) throw e;
      unknown = outcomeUnknown(e);
      if (!unknown && !isStatus(e, 412)) throw e;
    }
    lastUnknown = unknown;
    if (unknown) await pauseBeforeReread();
    let now: IRowNow | 'gone';
    try {
      now = await readRowNow(graph, itemPath);
    } catch {
      return 'unread';
    }
    if (now === 'gone') return 'removed';
    // 결과를 모르는 실패 뒤 판이 그대로면 지우기가 닿지 않았다: 같은 판으로 한 번 더
    if (unknown && sameEtag(now.etag, tag)) continue;
    lastUnknown = false;
    const st = rowNowState(now);
    if (st === 'sent') return 'sent';
    if (st === 'claimed') return 'busy';
    if (!now.etag) return 'unread';
    if (!sameContent(now, expect)) return 'changed';
    tag = now.etag;
  }
  return lastUnknown ? 'unread' : 'changed';
}

/** 앱이 잡은 줄(CLAIM_MARK)을 '다른 화면이 바꾸는 중'으로 볼 시간(분). 그보다 오래되면 멈춘 줄('확인 필요')로 본다(R15F-1·R15U-5) */
export const CLAIM_FRESH_MIN = 15;

/**
 * 다른 화면이 지금 바꾸는 중인 잡힌 줄(R15F-1): CLAIM_MARK이고 마지막으로 고친 때(changedAt, ms)가 CLAIM_FRESH_MIN분 안.
 * 고친 때를 모르면 바꾸는 중으로 본다(두 번 가지 않게: 그 분께는 보내거나 걸지 않고 이름을 알림).
 * 시험 감독 보내기·예약 기록·관리 '오늘 예약 알림'이 모두 이 함수 하나로 판정한다(R16C-5). changedAt은 서버가 적은 시각이니
 * now도 서버 시각으로 넘긴다(serverNowOf(graph), R16F-2: PC 시계가 틀려도 15분 판정이 흔들리지 않게)
 */
export function freshClaim(x: { sent?: boolean; failed?: string; changedAt?: number }, now: Date = new Date()): boolean {
  if (!claimedItem(x)) return false;
  if (!x.changedAt) return true;
  return now.getTime() - x.changedAt < CLAIM_FRESH_MIN * 60000;
}

/** 잡힌 줄을 더는 '다른 화면이 바꾸는 중'으로 보지 않는 때(서버 시각 ms, R16U-3). 고친 때를 모르면 undefined */
export function claimFreeAt(x: { changedAt?: number }): number | undefined {
  return x.changedAt ? x.changedAt + CLAIM_FRESH_MIN * 60000 : undefined;
}

/**
 * 서버 시각(ms)을 이 PC 시계의 'HH:mm'으로(R16U-3: '08:42가 지나도 …'). skew = 서버 − PC(모르면 0).
 * 분은 올려서 적는다(그 시각이 지나면 확실히 풀림)
 */
export function claimUntilLabel(serverMs: number, skew?: number): string {
  const d = new Date(serverMs - (skew || 0) + 59999);
  const p = (n: number): string => (n < 10 ? `0${n}` : String(n));
  return `${p(d.getHours())}:${p(d.getMinutes())}`;
}

const sameKey = (x: IRemindItem, f: IRemindFields): boolean =>
  x.title === f.Title && x.to.toLowerCase() === (f.ToEmail || '').toLowerCase() && dayPart(x.notifyDate) === dayPart(f.NotifyDate);

/**
 * 이미 보낸 같은 알림(같은 제목·받는 분·알림 날)이 있으면 true: 다시 걸면 두 번 간다.
 * 흐름이 3번 실패해 멈춘 줄(stuckItem)은 실제로 가지 않았으므로 보낸 것으로 세지 않는다(R11F-6: '예약하기'로 다시 걸 수 있게)
 */
export function alreadySent(f: IRemindFields, existing: IRemindItem[]): boolean {
  return existing.some((x) => x.sent && !stuckItem(x) && sameKey(x, f));
}

/**
 * 예약할 목록 줄 만들기.
 * 알림 날이 오늘보다 앞이면 건너뛴다(past로 셈). 이메일을 못 찾은 선생님은 missing.
 */
export function planReminders(o: {
  kind: IDutyKind;
  days: { date: string; entries: IRemindEntry[] }[];
  befores: number[];
  cc: { name: string; email: string }[];
  today: string;
  sender: string;
  /** notify = 실제로 가는 날('며칠 전'이면 당번 날보다 앞. 당일 아침이면 당번 날과 같음) */
  html: (e: IRemindEntry, date: string, before: number, notify: string) => string;
  ccHtml: (date: string, before: number, entries: IRemindEntry[], notify: string) => string;
  /** 쉬는 날인지(알림 날을 셀 때 건너뜀). 없으면 공휴일 표만 */
  off?: (date: string) => boolean;
  /**
   * 오늘(today, 실제 오늘)과 지금 시각(R10X-8). 주면 저녁 9시(SAME_DAY_LAST_MIN)가 지난 뒤에는 오늘의 '당일 아침' 알림을 걸지 않는다(past로 셈).
   * o.today는 '알림을 걸 수 있는 첫날'이라 밤 11시 40분 뒤면 내일이므로 실제 오늘을 따로 받는다
   */
  sameDay?: { today: string; now: Date };
}): { items: IRemindFields[]; missing: string[]; past: number; shared: number; offDays: string[] } {
  const items: IRemindFields[] = [];
  const missing: string[] = [];
  let past = 0;
  /** 당번 날이 쉬는 날(공휴일·담당자가 정한 쉬는 날)이라 알림을 걸지 않은 날(D-17) */
  const offDays: string[] = [];
  /** 두 분께 함께 보내는 칸(같은 이름, 기본 이름만) */
  const sharedCells: string[] = [];
  const isOff = (date: string): boolean => (o.off ? o.off(date) : !!offDayOf(date));
  for (const d of o.days) {
    if (!d.entries.length) continue;
    if (isOff(d.date)) {
      if (offDays.indexOf(d.date) < 0) offDays.push(d.date);
      continue;
    }
    for (const before of o.befores) {
      // '며칠 전'은 학교 오는 날(평일·쉬는 날 아님)로 센다. 0(당일 아침)은 그날 그대로:
      // 10회차부터 흐름이 매일(토·일 포함) 돌아서 토요 등교 같은 주말 당번의 당일 알림도 그날 아침에 간다(예전에는 앞 평일로 당김, R2F-4)
      const notify = schoolDaysBefore(d.date, before, o.off);
      // 저녁 9시가 지나면 오늘의 '당일 아침' 알림은 걸지 않는다(당번이 이미 끝났는데 밤에 '오늘 당번입니다'가 가지 않게, R10X-8)
      const lateToday = !!o.sameDay && before === 0 && notify === o.sameDay.today && sameDayClosed(o.sameDay.now);
      if (notify < o.today || lateToday) {
        past++;
        continue;
      }
      for (const e of d.entries) {
        const lost = (!e.email && e.sharedMissing) || [];
        lost.forEach((n) => missing.indexOf(n) < 0 && missing.push(n));
        if (!e.email && e.emails && e.emails.length) {
          if (sharedCells.indexOf(`${d.date}|${e.slot}`) < 0) sharedCells.push(`${d.date}|${e.slot}`);
          const msg = withSentNote(o.html(e, d.date, before, notify), e.emails.length, lost.length);
          for (const m of e.emails)
            items.push({
              Title: remindTitle({ cc: false, kind: o.kind.key, date: d.date, before, rest: e.slot }),
              NotifyDate: notify,
              ToEmail: m,
              Message: msg,
              Sent: false,
              Sender: o.sender
            });
          continue;
        }
        if (!e.email) {
          if (!lost.length && missing.indexOf(e.name) < 0) missing.push(e.name);
          continue;
        }
        items.push({
          Title: remindTitle({ cc: false, kind: o.kind.key, date: d.date, before, rest: e.slot }),
          NotifyDate: notify,
          ToEmail: e.email,
          Message: o.html(e, d.date, before, notify),
          Sent: false,
          Sender: o.sender
        });
      }
      for (const m of o.cc)
        items.push({
          Title: remindTitle({ cc: true, kind: o.kind.key, date: d.date, before, rest: m.email.toLowerCase() }),
          NotifyDate: notify,
          ToEmail: m.email,
          Message: o.ccHtml(d.date, before, d.entries, notify),
          Sent: false,
          Sender: o.sender
        });
    }
  }
  return { items, missing, past, shared: sharedCells.length, offDays };
}

/**
 * 당번이 바뀐 뒤 이미 걸린 알림(old, 안 보낸 것)과 새 계획(plan)을 맞춰 본다.
 *  - 같은 제목(지도·날짜·며칠 전·자리)·같은 받는 분·같은 알림 날인 선생님 알림은 그대로 둔다(바뀌지 않은 분 몫은 손대지 않음).
 *  - 그 밖의 새 계획 줄은 더한다. 단 firstDay(오늘 걸 수 있는 첫날)보다 앞인 알림 날(오늘 아침 시각이 지난 날)은
 *    그날 같은 제목의 옛 알림이 걸려 있어 바꿔 끼울 때만 더한다(흐름이 아직 그 알림을 기다리는 중이라서).
 *  - 옛 알림은 firstDay 이후면 지운다(새 알림으로 바뀌었거나 당번이 없어짐).
 *    firstDay보다 앞(오늘 보낼 차례이거나 다시 보내기 기다리는 중)이면, 같은 제목의 새 알림으로 바꿔 끼울 때만 지운다.
 *  - 담당자 사본은 내용(그날 당번 명단)이 바뀌었으므로 늘 바꿔 끼운다.
 *  - 이미 보낸 같은 알림(같은 제목·받는 분·알림 날)은 다시 걸지 않는다(old에 보낸 알림도 넘기면 된다).
 *  - refreshFrom(보통 내일)을 주면, 그날 이후 알림은 제목·받는 분·날이 같아도 글(Message)이 다르면 바꿔 끼운다(R3F-11:
 *    예전 판이 건 주말 당번 '오늘' 문구 등). 오늘 알림은 흐름이 보내는 중일 수 있어 글만 다르면 그대로 둔다.
 * 지우기는 더하기가 끝난 뒤에 한다(DutyReminders.replace).
 */
export function reconcileReminders(
  old: IRemindItem[],
  plan: IRemindFields[],
  firstDay: string,
  refreshFrom?: string,
  /**
   * 저녁 9시(SAME_DAY_LAST_MIN)가 지나 저장할 때 실제 오늘(R11C-3). 오늘의 '당일 아침' 알림은 계획에서 빠지므로(planReminders sameDay),
   * 그날 걸린 당일 알림(보내기 전·멈춘 것)은 바뀐 것으로 보고 지우지 않고 그대로 둔다(방금 다시 보낸 줄·기록을 잃지 않게)
   */
  keepToday?: string
): { add: IRemindFields[]; remove: string[]; kept: number; refreshed?: number } {
  const day = (v: string): string => (v || '').slice(0, 10);
  const same = (x: IRemindItem, f: IRemindFields): boolean =>
    !x.cc && x.title === f.Title && x.to.toLowerCase() === (f.ToEmail || '').toLowerCase() && day(x.notifyDate) === day(f.NotifyDate);
  const pool = old.filter((x) => !x.sent);
  const add: IRemindFields[] = [];
  /** 글만 바뀌어 바꿔 끼우는 옛 알림(R3F-11) */
  const refresh: string[] = [];
  // 오늘 알림은 흐름이 지금 보내는 중일 수 있어 글이 달라도 그대로 둔다(두 번 가지 않게). refreshFrom은 firstDay보다 앞일 수 없다
  const from = refreshFrom && refreshFrom > firstDay ? refreshFrom : refreshFrom ? firstDay : undefined;
  let kept = 0;
  /** 오늘 갈(또는 이미 간) 앞 평일로 당겨 건 주말 당번 알림: 그대로 둔다(R10X-6). 오늘 = firstDay 이전(밤 11시 40분 뒤면 내일까지) */
  const keepPulled: string[] = [];
  const pulledBefore = refreshFrom && refreshFrom > firstDay ? refreshFrom : addDays(firstDay, 1);
  for (const f of plan) {
    // 이미 보낸 같은 알림(바뀌지 않은 분의 오늘 아침 알림 등)은 다시 걸지 않는다(두 번 가지 않게)
    if (alreadySent(f, old)) {
      kept++;
      continue;
    }
    const pulled = keptPulled(f, old, pulledBefore);
    if (pulled) {
      if (keepPulled.indexOf(pulled.id) < 0) keepPulled.push(pulled.id);
      kept++;
      continue;
    }
    const i = pool.findIndex((x) => same(x, f));
    // 흐름이 3번 실패해 멈춘 같은 알림만 있으면 당번표 저장만으로는 다시 걸지 않는다(묻지 않고 다시 보내지 않게.
    // 다시 보내기는 '예약 확인·보낸 기록'이나 '예약하기'로, R11F-6)
    if (i < 0 && old.some((x) => !x.cc && stuckItem(x) && sameKey(x, f))) {
      kept++;
      continue;
    }
    if (i >= 0) {
      const x = pool.splice(i, 1)[0];
      // 제목·받는 분·날이 같아도 글(예전 판의 '오늘 당번' 문구, 바뀐 자리 설명 등)이 다르면 새 글로 바꿔 끼운다(R3F-11)
      if (from && day(f.NotifyDate) >= from && x.message !== undefined && messageKey(x.message) !== messageKey(f.Message)) {
        add.push(f);
        refresh.push(x.id);
        continue;
      }
      kept++;
      continue;
    }
    if (day(f.NotifyDate) < firstDay && !old.some((x) => !x.sent && x.title === f.Title && day(x.notifyDate) === day(f.NotifyDate))) continue;
    add.push(f);
  }
  /** 저녁 9시 뒤 오늘의 당일 알림(계획에서 빠졌을 뿐 바뀐 것이 아님): 지우지 않는다(R11C-3) */
  const today0 = (x: IRemindItem): boolean => !!keepToday && x.before === 0 && day(x.notifyDate) === keepToday;
  // 3번 실패해 멈춘 옛 알림 가운데 이번 계획에 없는 것(당번이 바뀜): 지워서 '다시 보내기'가 바뀌기 전 선생님께 보내지 않게(R11C-4)
  const stuckGone = old.filter((x) => stuckItem(x) && !x.cc && day(x.notifyDate) >= firstDay && !today0(x) && !plan.some((f) => same(x, f)));
  const remove = pool
    .filter((x) => keepPulled.indexOf(x.id) < 0 && !today0(x) && (day(x.notifyDate) >= firstDay || add.some((f) => f.Title === x.title)))
    .map((x) => x.id)
    .concat(stuckGone.map((x) => x.id));
  // refreshed는 글만 바뀌어 바꿔 끼운 수(있을 때만)
  return refresh.length ? { add, remove: remove.concat(refresh), kept, refreshed: refresh.length } : { add, remove, kept };
}

/**
 * 메시지 견주기용: 앱 링크 주소(기기마다 다를 수 있음)와 띄어쓰기 차이는 보지 않는다.
 * '문의: ○○ 선생님' 줄(마지막으로 고친 분 이름)도 보지 않는다(R4F-6): 담당자가 아닌 분이 당번표를 저장하거나
 * 교환이 자동 수락되어 이름만 바뀐 것으로 내일 이후 알림을 모두 바꿔 끼우지 않게. 이미 걸린 알림의 글은 그대로 둔다.
 * 목록 열이 서식 있는 텍스트로 바뀐 학교에서 SharePoint가 감싸는 div·꼬리표 모양 차이도 보지 않는다(글자만 견줌).
 */
export function messageKey(html: string | undefined): string {
  return (html || '')
    .replace(/<p\b[^>]*>\s*(?:<[^>]+>\s*)*문의:[^<]*?선생님\s*(?:<\/[^>]+>\s*)*<\/p>/g, ' ')
    .replace(/<br\s*\/?>/gi, ' ')
    .replace(/<[^>]*>/g, ' ')
    .replace(/&nbsp;|&#160;/g, ' ')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;|&#34;/g, '"')
    .replace(/&#39;|&#x27;/g, "'")
    .replace(/&#58;/g, ':')
    .replace(/&amp;/g, '&')
    .replace(/\s+/g, ' ')
    .trim();
}

/**
 * 앞 평일로 당겨 건 주말 당번 '당일 아침' 알림(앱의 예전 버전, 10회차 전 규칙)인지: 주말 당번 날·당일 아침(0)·알림 날이 당번 날과 다름
 */
const pulledWeekend = (x: IRemindItem): boolean => isWeekend(x.date) && x.before === 0 && dayPart(x.notifyDate) !== x.date;

/**
 * 새 계획 줄(f: 주말 당번 당일 알림, 당번 날 아침)과 같은 제목·받는 분의, 앞 평일로 당겨 건 옛 알림 가운데
 * 이미 갔거나(보냄) 알림 날이 오늘 이전(before 앞)이라 흐름이 오늘 보낼 차례인 것(10회차 g6, R10X-6).
 * 이런 옛 알림이 있으면 바꿔 끼우지 않는다: 오늘 갈 알림은 그대로 두고(안내 '오늘 갈 알림은 그대로'와 맞음), 이미 간 알림이 있으면
 * 당번 날 아침 알림을 또 걸지 않는다(금 '내일 당번' + 토 '오늘 당번' 두 통이 가지 않게)
 */
export function keptPulled(f: IRemindFields, existing: IRemindItem[], before: string): IRemindItem | undefined {
  const to = (f.ToEmail || '').toLowerCase();
  return existing.find(
    (x) => x.title === f.Title && (x.to || '').toLowerCase() === to && pulledWeekend(x) && dayPart(x.notifyDate) !== dayPart(f.NotifyDate) && (x.sent || dayPart(x.notifyDate) < before)
  );
}

/**
 * 앱의 예전 버전이 걸어 둔, 지금 규칙과 어긋난 주말 당번 알림(보내기 전):
 * 주말 당번의 '당일 아침' 알림이 앞 평일로 당겨져 걸려 있음(10회차 전 규칙. 그 앞 판은 글도 '오늘 당번', R3F-11).
 * 10회차부터 흐름이 매일 돌아 당일 알림은 당번 날(토·일) 아침에 가므로, 당겨 걸린 알림은 모두 바꿔 끼울 대상이다.
 * 화면은 이 수를 알려 '예약하기'를 한 번 다시 누르게 한다(다시 예약하면 당번 날 아침 알림으로 바꿔 끼운다)
 */
export function outdatedWeekendReminders(items: IRemindItem[]): IRemindItem[] {
  return items.filter((x) => !x.sent && pulledWeekend(x));
}

/**
 * 안내 보내기 탭 '예약하기'로 새로 걸 알림을 고른다(R4C-6·R4U-7).
 *  - 이미 보낸 같은 알림(같은 제목·받는 분·알림 날)은 다시 걸지 않는다(alreadySent).
 *  - 보내기 전 같은 알림이 하나 걸려 있으면: 오늘(tomorrow 앞) 알림은 글이 달라도 그대로 둔다(흐름이 보내는 중일 수 있어
 *    두 번 가지 않게, reconcileReminders와 같은 규칙). 내일 이후 알림은 글(messageKey)이 같고 못 보낸 표시가 없으면 그대로,
 *    글이 다르거나 옛 글을 읽지 못했거나 못 보낸 표시가 있으면 새로 걸어 바꿔 끼운다.
 *  - 같은 알림이 둘 이상 걸려 있으면(예전에 겹침) 새로 걸어 모두 바꿔 끼운다(staleReminders가 받는 분까지 같은 옛 알림을 지움).
 * same = 그대로 두는 수
 */
export function scheduleAdds(plan: IRemindFields[], existing: IRemindItem[], tomorrow: string): { adds: IRemindFields[]; same: number } {
  const adds: IRemindFields[] = [];
  let same = 0;
  for (const f of plan) {
    if (alreadySent(f, existing)) continue;
    // 오늘 갈(또는 이미 간) 앞 평일로 당겨 건 주말 당번 알림이 있으면 당번 날 아침 알림을 더하지 않는다(R10X-6, 두 통 가지 않게)
    if (keptPulled(f, existing, tomorrow)) {
      same++;
      continue;
    }
    const to = (f.ToEmail || '').toLowerCase();
    const hit = existing.filter((x) => !x.sent && x.title === f.Title && x.to.toLowerCase() === to && dayPart(x.notifyDate) === dayPart(f.NotifyDate));
    if (hit.length === 1) {
      const x = hit[0];
      if (dayPart(f.NotifyDate) < tomorrow || (x.message !== undefined && !x.failed && messageKey(x.message) === messageKey(f.Message))) {
        same++;
        continue;
      }
    }
    adds.push(f);
  }
  return { adds, same };
}

/**
 * 안내 보내기 탭 '예약하기'로 다시 걸 때 지울 옛 알림(보내기 전)을 고른다(R2C-5, D-47).
 *  - replaced: 이번에 새로 거는 알림(adds)과 제목이 같은 옛 알림(바꿔 끼움). 받는 분으로 견준다(R4C-6):
 *    받는 분까지 같은 새 알림이 있으면 바꿔 끼우고, 이번 계획에 그 받는 분이 이 제목으로 들어 있으면(그대로 두는 알림) 두고,
 *    이번 계획에 없는 받는 분(이 칸에서 바뀐 예전 선생님)은 지운다. 단 뺀 선생님 칸(offSlots)이면 지우지 않고 묻는다.
 *  - offDay: 당번 날이 쉬는 날(공휴일·담당자가 정한 쉬는 날)이 되어 이번 계획에서 빠진 날의 옛 알림
 *  - otherBefore: 같은 날·같은 자리(사본이면 같은 받는 분)인데 이번 계획에 없는 제목의 옛 알림
 *    (예전에 고른 다른 '며칠 전' 등)
 * offDay·otherBefore는 reconcileReminders와 같은 규칙으로 firstDay(오늘 걸 수 있는 첫날) 이후 알림만 지운다.
 * 이번 계획이 다시 걸지 않는 자리(이번에 뺀 선생님·끈 사본·비운 칸)는 건드리지 않는다(당번표 저장이 맞춘다).
 * 제목 형식은 그대로라 이미 걸린 알림과 흐름은 바뀌지 않는다.
 */
export function staleReminders(
  existing: IRemindItem[],
  o: {
    kind: string;
    dates: string[];
    plan: IRemindFields[];
    adds: IRemindFields[];
    off: (date: string) => boolean;
    firstDay: string;
    /**
     * 이번에 뺀(체크를 끈) 선생님이 당번표에 적힌 'YYYY-MM-DD|자리'(R4C-6).
     * 한 칸을 두 분이 나눠 맡으면 알림 제목이 같다. 이 칸의 옛 알림은 받는 분까지 같은 새 알림이 있을 때만 바꿔 끼우고,
     * 받는 분이 다르면(뺀 선생님 몫) 여기서 지우지 않는다. 그 알림은 uncheckedReminders가 담당자에게 묻는다.
     */
    offSlots?: string[];
  }
): { replaced: IRemindItem[]; offDay: IRemindItem[]; otherBefore: IRemindItem[]; ids: string[] } {
  const day = (v: string): string => (v || '').slice(0, 10);
  const lower = (v: string): string => (v || '').toLowerCase();
  const offSlots = o.offSlots || [];
  const addTitles = o.adds.map((f) => f.Title);
  const addTo = o.adds.map((f) => `${f.Title}\n${lower(f.ToEmail)}`);
  const planTo = o.plan.map((f) => `${f.Title}\n${lower(f.ToEmail)}`);
  const planTitles = o.plan.map((f) => f.Title);
  const planKeys = o.plan.map((f) => parseRemindTitle(f.Title)).filter((k): k is IRemindKey => !!k);
  const keyOf = (k: IRemindKey): string => `${k.cc ? 'c' : 't'}|${k.kind}|${k.date}|${k.cc ? k.rest.toLowerCase() : k.rest}`;
  const planned = planKeys.map(keyOf);
  const waiting = existing.filter((x) => !x.sent);
  // 제목이 같은 새 알림이 있으면 받는 분으로 견줘 바꿔 끼운다(나눈 칸의 다른 분 알림·그대로 두는 알림을 지우지 않게)
  const replaced = waiting.filter((x) => {
    if (addTitles.indexOf(x.title) < 0) return false;
    const k = `${x.title}\n${lower(x.to)}`;
    if (addTo.indexOf(k) >= 0) return true;
    if (planTo.indexOf(k) >= 0) return false;
    return x.cc || offSlots.indexOf(`${x.date}|${x.rest}`) < 0;
  });
  const mine = waiting.filter((x) => replaced.indexOf(x) < 0 && x.kind === o.kind && o.dates.indexOf(x.date) >= 0 && day(x.notifyDate) >= o.firstDay);
  const offDay = mine.filter((x) => o.off(x.date));
  const otherBefore = mine.filter((x) => offDay.indexOf(x) < 0 && planTitles.indexOf(x.title) < 0 && planned.indexOf(keyOf(x)) >= 0);
  const ids = replaced.concat(offDay, otherBefore).map((x) => x.id);
  return { replaced, offDay, otherBefore, ids: ids.filter((v, i) => ids.indexOf(v) === i) };
}

/**
 * '예약하기'에서 이번에 뺀(체크를 끈) 선생님 자리에 예전에 걸어 둔 알림(보내기 전).
 * staleReminders는 이번 계획이 다시 걸지 않는 자리를 건드리지 않으므로, 이 알림은 그대로 가게 된다.
 * 화면이 이 목록을 이름과 함께 보이고 담당자가 '함께 지우기'를 고를 때만 지운다(묻지 않고 지우지 않음).
 *  - offSlots: 이번에 뺀 선생님이 당번표에 적힌 'YYYY-MM-DD|자리'
 *  - firstDay 이후 알림 날만(다른 정리 규칙과 같음). skip = 이미 지우기로 정한 번호
 * 담당자 사본(당번사본)은 받는 분이 담당자라 여기 넣지 않는다(이번 계획이 다시 건다)
 */
export function uncheckedReminders(
  existing: IRemindItem[],
  o: {
    kind: string;
    offSlots: string[];
    firstDay: string;
    skip?: string[];
    /**
     * 이번 계획(planReminders의 items). 같은 날·같은 자리에 이번에도 거는 받는 분(같은 칸을 나눈 체크한 선생님)의 알림은
     * 뺀 선생님 몫이 아니므로 넣지 않는다(R4C-6: 제목이 아니라 받는 분으로 견줌)
     */
    plan?: IRemindFields[];
  }
): IRemindItem[] {
  const skip = o.skip || [];
  const kept: string[] = [];
  for (const f of o.plan || []) {
    const k = parseRemindTitle(f.Title);
    if (k && !k.cc) kept.push(`${k.date}|${k.rest}|${(f.ToEmail || '').toLowerCase()}`);
  }
  return existing.filter(
    (x) =>
      !x.sent &&
      !x.cc &&
      x.kind === o.kind &&
      skip.indexOf(x.id) < 0 &&
      (x.notifyDate || '').slice(0, 10) >= o.firstDay &&
      o.offSlots.indexOf(`${x.date}|${x.rest}`) >= 0 &&
      kept.indexOf(`${x.date}|${x.rest}|${(x.to || '').toLowerCase()}`) < 0
  );
}

/**
 * 두 기기에서 거의 같이 바꿔 끼우면(R4F-6) 같은 알림(같은 제목·받는 분·알림 날, 보내기 전)이 둘 남을 수 있다.
 * 바꿔 끼운 뒤 다시 읽어 이번에 건 알림(mine)이 든 겹침 묶음에서 지울 번호를 돌려준다.
 *  - 이 기기가 이번에 건 알림(mine)만 지운다: 같은 묶음에 지우려던 것(removed)이 아닌 살아 있는 알림 가운데
 *    번호가 더 작은 것이 있을 때만(R5C-2). 다른 기기가 건 알림·예전부터 있던 알림은 절대 지우지 않는다.
 *    두 기기가 서로 다른 목록을 읽어도 각자 자기 것만, 더 작은 번호가 남을 때만 지우므로 알림이 0개가 되지 않는다.
 *  - 지우려다 못 지운 옛 알림(removed)은 내일 이후(from부터)만 다시 지운다(바꿔 끼우기에서 지우기로 한 것을 마저 지움).
 *  - today(보통 오늘)를 주면 오늘 알림 날도 본다(R5F-6). 오늘 것은 이 기기가 이번에 건 알림만 위 규칙으로 지우고,
 *    오늘 알림 날의 옛 알림은 지우려던 것이라도 건드리지 않는다(흐름이 보내는 중일 수 있음).
 *  - today가 없으면 from(보통 내일) 앞 알림 날은 보지 않는다.
 */
export function duplicateReminders(items: IRemindItem[], o: { mine: string[]; removed?: string[]; from: string; today?: string }): string[] {
  const removed = o.removed || [];
  const start = o.today && o.today < o.from ? o.today : o.from;
  const groups: { [k: string]: IRemindItem[] } = {};
  for (const x of items) {
    const d = (x.notifyDate || '').slice(0, 10);
    if (x.sent || d < start) continue;
    const k = `${x.title}\n${(x.to || '').toLowerCase()}\n${d}`;
    (groups[k] = groups[k] || []).push(x);
  }
  const num = (id: string): number => (/^\d+$/.test(id) ? Number(id) : Number.MAX_SAFE_INTEGER);
  const order = (a: IRemindItem, b: IRemindItem): number => num(a.id) - num(b.id) || a.id.localeCompare(b.id);
  const out: string[] = [];
  for (const k of Object.keys(groups)) {
    const g = groups[k];
    if (g.length < 2 || !g.some((x) => o.mine.indexOf(x.id) >= 0)) continue;
    // 남길 것: 지우려던 것이 아닌 것 가운데 가장 작은 번호(이번에 건 알림은 removed에 없으므로 늘 하나는 있다)
    const live = g.filter((x) => removed.indexOf(x.id) < 0).sort(order);
    if (!live.length) continue;
    const keep = live[0];
    const later = (keep.notifyDate || '').slice(0, 10) >= o.from;
    for (const x of g) {
      if (x === keep) continue;
      if (o.mine.indexOf(x.id) >= 0) out.push(x.id);
      else if (later && removed.indexOf(x.id) >= 0) out.push(x.id);
    }
  }
  return out;
}

/**
 * 이 당번 날들의 알림이 걸려 있을 수 있는 날(오늘부터, 당번 날에서 maxBefore 평일 전까지).
 * 쉬는 날을 건너뛰기 전(1.60까지)에 건 알림도 찾도록 주말만 건너뛴 날도 함께 넣는다
 */
export function notifyWindow(dates: string[], today: string, maxBefore: number = 5, off?: (date: string) => boolean): string[] {
  const out: string[] = [];
  const weekendOnly = (): boolean => false;
  for (const d of dates)
    for (let n = 0; n <= maxBefore; n++)
      for (const x of [schoolDaysBefore(d, n, off), schoolDaysBefore(d, n, weekendOnly)]) if (x >= today && out.indexOf(x) < 0) out.push(x);
  return out.sort();
}

/**
 * 화면에 보일 알림 날: 목록에 실제로 걸린 날(NotifyDate)을 그대로 쓴다.
 * 1.60까지 주말만 건너뛰어 건 알림은 지금 계산(쉬는 날도 건너뜀)과 날이 다를 수 있어서다. 걸린 날이 없으면 계산한 날.
 */
export function shownNotifyDays(items: { notifyDate: string }[], computed: string): string[] {
  const out: string[] = [];
  for (const x of items) {
    const d = (x.notifyDate || '').slice(0, 10);
    if (/^\d{4}-\d{2}-\d{2}$/.test(d) && out.indexOf(d) < 0) out.push(d);
  }
  return out.length ? out.sort() : [computed];
}

/** 예전에 만든 알림 목록에 나중에 생긴 열(NotifyTime·Body·SendError·Tries·SentAt)이 없으면 더한다 */
export async function ensureRemindColumns(graph: Graph, siteId: string, listId: string): Promise<void> {
  const cols = await graph.call<{ value: { name: string }[] }>('GET', `/sites/${siteId}/lists/${listId}/columns?$select=name`);
  for (const c of REMIND_COLUMNS) {
    const name = c.name as string;
    if (!cols.value.some((x) => x.name === name)) await graph.call('POST', `/sites/${siteId}/lists/${listId}/columns`, c);
  }
}

export class DutyReminders {
  private ref: Promise<{ siteId: string; listId: string; webUrl: string }> | undefined;

  constructor(private graph: Graph, private cfg: IAppConfig) {}

  public list(): Promise<{ siteId: string; listId: string; webUrl: string }> {
    if (!this.ref) {
      const p = (async () => {
        const siteId = await this.graph.getSiteId(this.cfg.siteUrl);
        const l = await openRemindList(this.graph, siteId, this.cfg);
        return { siteId, listId: l.id, webUrl: l.webUrl };
      })();
      this.ref = p;
      p.catch(() => {
        if (this.ref === p) this.ref = undefined;
      });
    }
    return this.ref;
  }

  /** 이 알림 날들에 걸린 당번 알림 */
  public async itemsOn(dates: string[]): Promise<IRemindItem[]> {
    const { siteId, listId } = await this.list();
    const lists = await Promise.all(
      dates.map((d) =>
        getAllPages<{ id: string; eTag?: string; '@odata.etag'?: string; fields: { Title?: string; NotifyDate?: string; ToEmail?: string; Message?: string; Sent?: boolean; SendError?: string; Tries?: number } }>(
          this.graph,
          `/sites/${siteId}/lists/${listId}/items?$expand=fields($select=Title,NotifyDate,ToEmail,Message,Sent,SendError,Tries)&$filter=fields/NotifyDate eq '${d}'&$top=999`,
          { Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly' }
        )
      )
    );
    const out: IRemindItem[] = [];
    for (const l of lists)
      for (const it of l.value) {
        const k = parseRemindTitle(it.fields.Title || '');
        if (!k) continue;
        const etag = it.eTag || it['@odata.etag'];
        out.push({
          ...k,
          id: it.id,
          title: it.fields.Title || '',
          notifyDate: it.fields.NotifyDate || '',
          to: it.fields.ToEmail || '',
          sent: !!it.fields.Sent,
          failed: (it.fields.SendError || '').trim() || undefined,
          tries: Number(it.fields.Tries) || undefined,
          message: typeof it.fields.Message === 'string' ? it.fields.Message : undefined,
          ...(etag ? { etag } : {})
        });
      }
    return out;
  }

  /** 알림 한 줄 걸기. 돌려주는 값 = 목록 항목 번호(되돌릴 때 씀) */
  public async add(fields: IRemindFields): Promise<string> {
    const { siteId, listId } = await this.list();
    const r = await this.graph.call<{ id?: string } | undefined>('POST', `/sites/${siteId}/lists/${listId}/items`, { fields });
    return (r && r.id) || '';
  }

  /**
   * 한 줄 지우기. etag를 주면 If-Match로 걸어, 읽은 뒤 흐름이 보냈거나 다른 화면이 고친 줄(412)은 지우지 않고 false(R12C-10).
   * etag가 없으면 예전처럼 그냥 지운다(방금 건 새 알림 되돌리기 등)
   */
  public async remove(id: string, etag?: string, expect?: IRowExpect): Promise<boolean> {
    if (etag) return (await this.cancel(id, etag, expect)) === 'removed';
    const { siteId, listId } = await this.list();
    const path = `/sites/${siteId}/lists/${listId}/items/${id}`;
    try {
      await ifMatchCall(this.graph, path, undefined, (h) => this.graph.call('DELETE', path, undefined, h));
    } catch (e) {
      // 지운 뒤 502가 와 저절로 다시 보낸 DELETE가 404면 이미 지운 것이다(R15C-3: '확인 필요'로 잘못 세지 않게)
      if (!isStatus(e, 404)) throw e;
    }
    return true;
  }

  /**
   * 예약 취소(R13C-1): 읽은 판으로 지우고, 412면 다시 읽어 흐름이 보냈는지(sent)·아직 안 갔는지(새 판으로 다시 지움) 가린다.
   * 지우지 못하면 까닭('changed'·'busy'·'unread', 아직 갈 수 있음). 결과로 화면이 취소한 수·그사이 간 수·취소 못 한 수를 나눠 알린다
   */
  public async cancel(id: string, etag?: string, expect?: IRowExpect): Promise<CancelResult> {
    const { siteId, listId } = await this.list();
    return cancelRow(this.graph, `/sites/${siteId}/lists/${listId}/items/${id}`, etag, expect);
  }

  /**
   * 알림 바꿔 끼우기: 새 알림을 모두 먼저 건 뒤에 옛 알림을 지운다(도중에 끊겨도 알림이 사라지지 않게).
   * 더하다 멈추면 옛 알림은 하나도 지우지 않고, 이번에 건 새 알림을 되돌린다(두 번 가지 않게).
   * 던지지 않고 결과를 돌려준다(화면이 상황별로 안내: replaceText).
   */
  public async replace(adds: IRemindFields[], removeIds: string[], opts: { dedupeFrom?: string; dedupeToday?: string } = {}): Promise<IReplaceResult> {
    const out: IReplaceResult = { added: 0, removed: 0, total: adds.length, stopped: false, leftover: 0, failedRemove: 0 };
    const ids: string[] = [];
    for (const f of adds) {
      try {
        ids.push(await this.add(f));
        out.added++;
      } catch (e) {
        out.stopped = true;
        out.why = friendlyError(e);
        break;
      }
    }
    if (out.stopped) {
      // 건 새 알림을 되돌린다(번호를 모르거나 지우지 못한 것은 옛 알림과 함께 남아 두 번 갈 수 있음)
      for (const id of ids) {
        if (!id) {
          out.leftover++;
          continue;
        }
        try {
          await this.remove(id);
        } catch (e) {
          if (!isStatus(e, 404)) out.leftover++;
        }
      }
      out.added = out.leftover;
      return out;
    }
    const failed: string[] = [];
    for (const id of removeIds) {
      try {
        await this.remove(id);
        out.removed++;
      } catch (e) {
        // 이미 없는 알림(그사이 지워짐)은 지운 것으로 본다
        if (isStatus(e, 404)) {
          out.removed++;
          continue;
        }
        out.failedRemove++;
        failed.push(id);
        out.why = out.why || friendlyError(e);
      }
    }
    if (opts.dedupeFrom) await this.dedupe(adds, ids, removeIds, failed, opts.dedupeFrom, out, opts.dedupeToday);
    return out;
  }

  /**
   * 바꿔 끼운 뒤 다시 읽어 겹친 알림을 하나로(R4F-6, duplicateReminders). 다른 기기가 같은 때 바꿔 끼웠거나
   * 옛 알림 지우기가 실패했을 때 두 번 가지 않게. 읽거나 지우지 못하면 그대로 둔다(결과는 바꿔 끼우기 결과대로).
   * today를 주면 오늘 알림 날도 다시 읽어, 이 기기가 이번에 건 오늘 알림만 겹치면 지운다(R5F-6).
   */
  private async dedupe(adds: IRemindFields[], mine: string[], removeIds: string[], failed: string[], from: string, out: IReplaceResult, today?: string): Promise<void> {
    const start = today && today < from ? today : from;
    const days = adds.map((f) => dayPart(f.NotifyDate)).filter((d, i, a) => d >= start && a.indexOf(d) === i);
    if (!days.length || !mine.some((x) => !!x)) return;
    let items: IRemindItem[];
    try {
      items = await this.itemsOn(days);
    } catch {
      return;
    }
    for (const id of duplicateReminders(items, { mine, removed: removeIds, from, today })) {
      try {
        await this.remove(id);
      } catch (e) {
        if (!isStatus(e, 404)) continue;
      }
      const f = failed.indexOf(id);
      if (f >= 0) {
        // 아까 지우지 못한 옛 알림을 이번에 지움
        failed.splice(f, 1);
        out.failedRemove--;
        out.removed++;
      } else {
        // 이 기기가 이번에 건 알림을 지움(R5C-2). 화면의 '예약했습니다' 수에서 빼려고 당번 알림·담당자 사본을 나눠 센다(R6U-7)
        out.deduped = (out.deduped || 0) + 1;
        const k = mine.indexOf(id);
        if (k >= 0 && adds[k] && String(adds[k].Title || '').indexOf('당번사본|') === 0) out.dedupedCopies = (out.dedupedCopies || 0) + 1;
      }
    }
  }
}

/**
 * 겹쳐서 지운 알림 안내(R6U-7). 이 기기가 이번에 건 알림만 지우므로(R5C-2) 다른 기기의 알림을 지운 것처럼 읽히지 않게
 */
export const dedupedNote = (n: number): string => `다른 기기에서 이미 건 같은 알림과 겹친 이번 알림 ${n}건은 지웠습니다(알림은 한 번씩만 갑니다).`;

/** 알림 바꿔 끼우기 결과 */
export interface IReplaceResult {
  /** 남아 있는 새 알림 수(멈췄으면 되돌리지 못한 수) */
  added: number;
  removed: number;
  /** 걸려던 새 알림 수 */
  total: number;
  /** 새 알림을 다 걸지 못하고 멈춤(옛 알림은 그대로) */
  stopped: boolean;
  /** 멈춘 뒤 되돌리지 못한 새 알림: 옛 알림과 함께 두 번 갈 수 있음 */
  leftover: number;
  /** 지우지 못한 옛 알림: 새 알림과 함께 두 번 갈 수 있음 */
  failedRemove: number;
  /** 첫 실패 까닭(쉬운 말) */
  why?: string;
  /**
   * 다시 읽어 보니 다른 기기가 이미 건 같은 알림과 겹쳐, 이 기기가 이번에 건 알림을 지운 수(R4F-6·R5C-2).
   * added에 들어 있으므로 남은 새 알림 수는 added - deduped
   */
  deduped?: number;
  /** 그중 담당자 사본 수(R6U-7) */
  dedupedCopies?: number;
}

/**
 * 바꿔 끼우기 결과를 선생님께 보일 말로(R1U-2). retry = 다시 하는 곳 안내
 * level: ok(다 됨) · warn(걸렸지만 두 번 갈 수 있음) · err(다시 걸지 못함, 옛 알림 그대로)
 */
export function replaceText(r: IReplaceResult, retry: string): { level: 'ok' | 'warn' | 'err'; text: string } {
  const why = r.why ? `(${r.why})` : '';
  if (r.stopped && !r.leftover)
    return { level: 'err', text: `예약 알림을 다시 걸지 못했습니다${why}. 옛 알림은 그대로입니다. ${retry}` };
  if (r.stopped)
    return {
      level: 'warn',
      text: `예약 알림을 다시 걸다 멈췄습니다${why}. 옛 알림은 그대로인데, 이번에 건 새 알림 ${r.leftover}건을 되돌리지 못해 같은 알림이 두 번 갈 수 있습니다. 안내 보내기 탭의 예약 현황에서 겹친 알림(보내기 전)을 골라 취소해 주세요.`
    };
  if (r.failedRemove)
    return {
      level: 'warn',
      text: `예약 알림을 바뀐 당번대로 다시 걸었습니다. 다만 옛 알림 ${r.failedRemove}건을 지우지 못해${why} 같은 알림이 두 번 갈 수 있습니다. 안내 보내기 탭의 예약 현황에서 겹친 알림(보내기 전)을 골라 취소해 주세요.`
    };
  return { level: 'ok', text: '' };
}
