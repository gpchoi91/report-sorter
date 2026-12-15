import { Graph, isStatus } from './graph';
import { entraAppWhere } from './env';

/**
 * 채팅 입력 칸 › 📅 모임 예약.
 * 내 Outlook 일정에 Teams 모임을 만들고(받는 선생님께는 Outlook 초대가 감), 채팅으로도 알린다.
 * 일정 만들기·남의 바쁜 시간 보기에는 Calendars.ReadWrite 위임 권한이 더 필요하다(쓸 때만 요청).
 */

export const CALENDAR_SCOPES = ['https://graph.microsoft.com/Calendars.ReadWrite'];
export const KST = 'Korea Standard Time';

/** 일정 도우미가 보여 주는 시간: 08:00~17:00(사용자 요청, 방과후 포함), 30분 칸 */
export const DAY_START = 8 * 60;
export const DAY_END = 17 * 60;

/**
 * 교시와 시각을 위아래로 맞춘 칸(30분 단위, 대략). 사용자(2026-12-07): 4교시 뒤 점심, 점심은 대략 12:30~13:00.
 * 아침 08:00~08:30, 1~4교시 08:30부터 한 시간씩, 점심 12:30~13:00, 5~7교시 13:00부터 한 시간씩, 방과후 16:00~17:00.
 */
export interface IDayColumn {
  /** 교시(아침·점심은 없음) */
  period?: number;
  label: string;
  from: number;
  to: number;
}
export const DAY_COLUMNS: IDayColumn[] = [
  { label: '아침', from: 8 * 60, to: 8 * 60 + 30 },
  { period: 1, label: '1교시', from: 8 * 60 + 30, to: 9 * 60 + 30 },
  { period: 2, label: '2교시', from: 9 * 60 + 30, to: 10 * 60 + 30 },
  { period: 3, label: '3교시', from: 10 * 60 + 30, to: 11 * 60 + 30 },
  { period: 4, label: '4교시', from: 11 * 60 + 30, to: 12 * 60 + 30 },
  { label: '점심', from: 12 * 60 + 30, to: 13 * 60 },
  { period: 5, label: '5교시', from: 13 * 60, to: 14 * 60 },
  { period: 6, label: '6교시', from: 14 * 60, to: 15 * 60 },
  { period: 7, label: '7교시', from: 15 * 60, to: 16 * 60 },
  { label: '방과후', from: 16 * 60, to: 17 * 60 }
];
export const STEP = 30;

export interface IMeetingDraft {
  title: string;
  /** YYYY-MM-DD */
  date: string;
  /** HH:MM */
  start: string;
  minutes: number;
  /** Teams 온라인 모임으로 */
  online: boolean;
  location?: string;
  note?: string;
}

export interface IAttendee {
  name: string;
  email: string;
  /** 로그인 주소(메일 주소와 다를 수 있음, 일정 다시 묻기용) */
  upn?: string;
}

export interface IMeetingResult {
  id: string;
  joinUrl?: string;
  webLink?: string;
}

const p2 = (n: number): string => String(n).padStart(2, '0');
const DOW = ['일', '월', '화', '수', '목', '금', '토'];

export function toMin(hhmm: string): number {
  const m = /^(\d{1,2}):(\d{2})$/.exec(hhmm.trim());
  return m ? Number(m[1]) * 60 + Number(m[2]) : NaN;
}

export function fromMin(min: number): string {
  return `${p2(Math.floor(min / 60))}:${p2(min % 60)}`;
}

/** 'YYYY-MM-DD' + 분 → 'YYYY-MM-DDTHH:MM:00'(그 날을 넘기면 다음 날) */
export function localStamp(date: string, minutes: number): string {
  const [y, m, d] = date.split('-').map(Number);
  const t = new Date(y, m - 1, d, 0, 0, 0);
  t.setMinutes(minutes);
  return `${t.getFullYear()}-${p2(t.getMonth() + 1)}-${p2(t.getDate())}T${p2(t.getHours())}:${p2(t.getMinutes())}:00`;
}

/** '12월 8일(화) 15:00~15:30' */
export function meetingWhen(d: Pick<IMeetingDraft, 'date' | 'start' | 'minutes'>): string {
  const [y, m, day] = d.date.split('-').map(Number);
  const w = DOW[new Date(y, m - 1, day).getDay()];
  const s = toMin(d.start);
  const end = s + d.minutes;
  return `${m}월 ${day}일(${w}) ${fromMin(s)}~${end >= 24 * 60 ? '다음 날 ' : ''}${fromMin(end % (24 * 60))}`;
}

/** 월=0 … 금=4, 주말이면 -1 */
export function weekdayIndex(date: string): number {
  const [y, m, d] = date.split('-').map(Number);
  const w = new Date(y, m - 1, d).getDay();
  return w >= 1 && w <= 5 ? w - 1 : -1;
}

/** 모임 제목 한도(Outlook 제목 255자) */
export const MAX_TITLE = 255;

/** 입력을 확인해 문제를 돌려준다(없으면 undefined) */
export function draftProblem(d: IMeetingDraft, now: Date = new Date()): string | undefined {
  if (!d.title.trim()) return '모임 제목을 적어 주세요.';
  if (d.title.trim().length > MAX_TITLE) return `모임 제목이 너무 깁니다. ${MAX_TITLE}자까지 적어 주세요.`;
  if (!/^\d{4}-\d{2}-\d{2}$/.test(d.date)) return '날짜를 골라 주세요.';
  const s = toMin(d.start);
  if (isNaN(s)) return '시작 시각을 골라 주세요.';
  if (!(d.minutes > 0)) return '모임 시간을 골라 주세요.';
  if (d.minutes > 24 * 60) return '모임 시간은 하루(24시간)까지입니다.';
  // 일정은 한국 시각(KST)으로 만들므로 '지난 시각'도 한국 시각으로 따진다(M-43: 기기 시간대가 달라도 같게)
  const [y, m, day] = d.date.split('-').map(Number);
  if (Date.UTC(y, m - 1, day, 0, s) - 9 * 3600 * 1000 < now.getTime() - 60000) return '이미 지난 시각입니다.';
  return undefined;
}

const esc = (s: string): string => s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c] as string);

/** POST /me/events 본문 */
export function eventBody(d: IMeetingDraft, attendees: IAttendee[]): Record<string, unknown> {
  const s = toMin(d.start);
  const note = (d.note || '').trim();
  return {
    subject: d.title.trim(),
    body: { contentType: 'HTML', content: note ? esc(note).replace(/\n/g, '<br>') : '' },
    start: { dateTime: localStamp(d.date, s), timeZone: KST },
    end: { dateTime: localStamp(d.date, s + d.minutes), timeZone: KST },
    attendees: attendees.map((a) => ({ emailAddress: { address: a.email, name: a.name }, type: 'required' })),
    ...(d.location && d.location.trim() ? { location: { displayName: d.location.trim() } } : {}),
    ...(d.online ? { isOnlineMeeting: true, onlineMeetingProvider: 'teamsForBusiness' } : {}),
    allowNewTimeProposals: true
  };
}

/** 채팅으로 보내는 모임 안내 */
export function meetingHtml(o: { d: IMeetingDraft; joinUrl?: string; name?: string; count?: number }): string {
  const { d } = o;
  const who = o.name ? `${esc(o.name)} 선생님, ` : '';
  const note = (d.note || '').trim();
  return [
    `<p>📅 <b>[모임] ${esc(d.title.trim())}</b></p>`,
    `<p>${who}모임에 초대합니다.<br>🕒 <b>${meetingWhen(d)}</b>${d.location && d.location.trim() ? `<br>📍 ${esc(d.location.trim())}` : ''}${
      o.count && o.count > 2 ? `<br>👥 ${o.count}명` : ''
    }</p>`,
    note ? `<blockquote>${esc(note).replace(/\n/g, '<br>')}</blockquote>` : '',
    o.joinUrl ? `<p><a href="${esc(o.joinUrl)}">🎥 Teams 모임 참가</a></p>` : '',
    '<p style="color:#888;font-size:12px">Outlook 일정 초대도 함께 갔습니다. 초대에서 수락·거절을 눌러 주세요.</p>'
  ].join('');
}

// ---------------------------------------------------------------- 바쁜 시간

/** 칸 하나의 상태: 0 비어 있음, 1 미정, 2 바쁨, 3 부재, 4 다른 곳 근무, ? 모름 */
export type Avail = '0' | '1' | '2' | '3' | '4' | '?';

export function slotCount(): number {
  return (DAY_END - DAY_START) / STEP;
}

/** getSchedule의 availabilityView('0022…') → 칸별 상태(모자라면 '?') */
export function parseAvailability(view: string | undefined): Avail[] {
  const n = slotCount();
  const out: Avail[] = [];
  for (let i = 0; i < n; i++) {
    const c = view && view[i];
    out.push(c && '01234'.indexOf(c) >= 0 ? (c as Avail) : '?');
  }
  return out;
}

/** 모임 시간과 겹치는 칸들의 번호 */
export function slotsOf(start: string, minutes: number): number[] {
  const s = toMin(start);
  const out: number[] = [];
  for (let i = 0; i < slotCount(); i++) {
    const a = DAY_START + i * STEP;
    if (a < s + minutes && a + STEP > s) out.push(i);
  }
  return out;
}

/** 모임 시간에 바쁜 사람(미정·바쁨·부재) */
export function busyAt(avail: { [email: string]: Avail[] }, start: string, minutes: number): string[] {
  const idx = slotsOf(start, minutes);
  return Object.keys(avail).filter((e) => idx.some((i) => ['1', '2', '3'].indexOf(avail[e][i]) >= 0));
}

/** 모두 비어 있는 첫 시각(from 뒤, minutes 길이) */
export function firstFree(avail: { [email: string]: Avail[] }, minutes: number, from: number = DAY_START): string | undefined {
  for (let t = Math.ceil(from / STEP) * STEP; t + minutes <= DAY_END; t += STEP) {
    if (!busyAt(avail, fromMin(t), minutes).length) return fromMin(t);
  }
  return undefined;
}

/** 권한 문제면 관리자가 할 일을 알려 준다 */
export function calendarErr(e: unknown): string {
  const m = (e as Error).message || String(e);
  const code = (e as { code?: string }).code || '';
  if (/MailboxNotEnabled|ErrorNonExistentMailbox|mailbox is either inactive/i.test(`${code} ${m}`))
    return `지금 로그인한 계정에 Outlook 메일함이 없어 일정을 쓸 수 없습니다. 평소 쓰는 계정(메일함이 있는 계정)으로 로그인해 주세요. (${m})`;
  if (isStatus(e, 403) || isStatus(e, 401) || /consent|AADSTS65001|AADSTS90094|interaction_required|Forbidden|InsufficientPrivileges|ErrorAccessDenied/i.test(m))
    return `일정을 다룰 권한이 없습니다. 관리자가 ${entraAppWhere()}에 Microsoft Graph 위임 권한 Calendars.ReadWrite를 추가하고 '관리자 동의 허용'을 눌러 주세요. 그 뒤 앱을 완전히 닫았다 다시 열어 주세요. (${m})`;
  if (/user_cancelled|popup_window_error|BrowserAuthError/i.test(m)) return `권한 확인 창이 닫혀 진행하지 못했습니다. 다시 눌러 주세요. (${m})`;
  return m;
}

interface IScheduleInfo {
  scheduleId?: string;
  availabilityView?: string;
  error?: { message?: string; responseCode?: string };
}

export interface IAvailResult {
  /** 이메일(소문자) → 칸별 상태 */
  avail: { [email: string]: Avail[] };
  /** 일정을 읽지 못한 분의 이유(쉬운 말, 짧게) */
  why: { [email: string]: string };
  /** 읽지 못한 분의 Outlook 오류 코드(툴팁용) */
  code: { [email: string]: string };
  /** 메일함이 없어 Outlook 초대가 가지 않을 분 */
  noMailbox: string[];
}

export const WHY_NO_MAILBOX = 'Outlook 메일함이 없는 계정입니다';

type ScheduleErr = { message?: string; responseCode?: string } | undefined;

function isNoMailbox(err: ScheduleErr): boolean {
  const c = (err && err.responseCode) || '';
  const m = (err && err.message) || '';
  return /^Error(MailRecipientNotFound|NonExistentMailbox|InvalidSmtpAddress|RecipientNotFound)$/.test(c) || /doesn't have a mailbox|recipient couldn't be found|no mailbox/i.test(m);
}

/** getSchedule 항목 오류를 쉬운 말로(오류 코드 기준, 모르는 코드는 짧은 공통 문구) */
export function scheduleWhy(err: ScheduleErr): string {
  if (isNoMailbox(err)) return WHY_NO_MAILBOX;
  const c = (err && err.responseCode) || '';
  if (/^Error(NoFreeBusyAccess|AccessDenied)$/.test(c)) return '일정을 공유하지 않은 분입니다';
  if (/^Error(ServerBusy|TimeoutExpired|MailboxLogonFailed|MailboxMoveInProgress|ServiceDiscoveryFailed|ProxyRequestProcessingFailed)$/.test(c))
    return '응답이 늦어 읽지 못했습니다(잠시 뒤 다시 열면 됩니다)';
  return '일정을 가져오지 못했습니다';
}

async function askSchedule(graph: Pick<Graph, 'call'>, part: string[], date: string): Promise<IScheduleInfo[]> {
  const r = await graph.call<{ value: IScheduleInfo[] }>(
    'POST',
    '/me/calendar/getSchedule',
    {
      schedules: part,
      startTime: { dateTime: localStamp(date, DAY_START), timeZone: KST },
      endTime: { dateTime: localStamp(date, DAY_END), timeZone: KST },
      availabilityViewInterval: STEP
    },
    { Prefer: `outlook.timezone="${KST}"` },
    CALENDAR_SCOPES
  );
  return (r && r.value) || [];
}

/**
 * 응답 줄을 물은 주소에 맞춘다. scheduleId로 먼저 맞추고,
 * 줄 수가 물은 수와 같을 때만 남은 줄을 남은 주소에 순서대로 맞춘다
 */
export function matchRows(part: string[], rows: IScheduleInfo[]): { [email: string]: IScheduleInfo } {
  const out: { [email: string]: IScheduleInfo } = {};
  const rest: number[] = [];
  rows.forEach((row, i) => {
    const id = (row.scheduleId || '').trim().toLowerCase();
    if (part.indexOf(id) >= 0 && !out[id]) out[id] = row;
    else rest.push(i);
  });
  const left = part.filter((e) => !out[e]);
  if (rows.length === part.length && left.length === rest.length) rest.forEach((i, k) => (out[left[k]] = rows[i]));
  return out;
}

const ok = (row: IScheduleInfo | undefined): boolean => !!row && !row.error && !!row.availabilityView;

/** 20명씩 묻는다 */
async function askAll(graph: Pick<Graph, 'call'>, list: string[], date: string): Promise<{ [email: string]: IScheduleInfo }> {
  const out: { [email: string]: IScheduleInfo } = {};
  for (let i = 0; i < list.length; i += 20) {
    const part = list.slice(i, i + 20);
    const got = matchRows(part, await askSchedule(graph, part, date));
    part.forEach((e) => (out[e] = got[e] || { error: { message: 'empty' } }));
  }
  return out;
}

/**
 * 선생님들의 그날 바쁜 시간(Outlook). 20명씩 나눠 묻는다.
 * 읽지 못한 분은 다른 주소(로그인 주소 upn)가 있으면 그 주소로 한 번 더 묻고(이것도 20명씩), 그래도 안 되면 이유를 why에 남긴다
 */
export async function loadAvailability(graph: Pick<Graph, 'call'>, people: (string | { email: string; upn?: string })[], date: string): Promise<IAvailResult> {
  const low = (x?: string): string => (x || '').trim().toLowerCase();
  const alt: { [email: string]: string } = {};
  const list: string[] = [];
  people.forEach((p) => {
    const e = low(typeof p === 'string' ? p : p.email);
    if (!e || list.indexOf(e) >= 0) return;
    list.push(e);
    const u = typeof p === 'string' ? '' : low(p.upn);
    if (u && u !== e) alt[e] = u;
  });
  const res: IAvailResult = { avail: {}, why: {}, code: {}, noMailbox: [] };
  const first = await askAll(graph, list, date);
  const failed = list.filter((e) => !ok(first[e]));
  const retry = failed.filter((e) => !!alt[e]).map((e) => alt[e]);
  const second = retry.length ? await askAll(graph, retry.filter((e, i, a) => a.indexOf(e) === i), date).catch(() => ({}) as { [email: string]: IScheduleInfo }) : {};
  list.forEach((e) => {
    const row = ok(first[e]) ? first[e] : alt[e] && ok(second[alt[e]]) ? second[alt[e]] : undefined;
    if (row) {
      res.avail[e] = parseAvailability(row.availabilityView);
      return;
    }
    const err = (first[e] && first[e].error) || undefined;
    res.avail[e] = parseAvailability(undefined);
    res.why[e] = scheduleWhy(err);
    res.code[e] = (err && (err.responseCode || err.message)) || '';
    if (isNoMailbox(err)) res.noMailbox.push(e);
  });
  return res;
}

/** 내 일정에 모임을 만든다(받는 분께 Outlook 초대가 감) */
export async function createMeeting(graph: Pick<Graph, 'call'>, d: IMeetingDraft, attendees: IAttendee[]): Promise<IMeetingResult> {
  const r = await graph.call<{ id: string; webLink?: string; onlineMeeting?: { joinUrl?: string } }>(
    'POST',
    '/me/events',
    eventBody(d, attendees),
    { Prefer: `outlook.timezone="${KST}"` },
    CALENDAR_SCOPES
  );
  return { id: r.id, joinUrl: (r.onlineMeeting && r.onlineMeeting.joinUrl) || undefined, webLink: r.webLink };
}
