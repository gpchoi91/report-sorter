import { Graph, isStatus } from './graph';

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
  const [y, m, day] = d.date.split('-').map(Number);
  if (new Date(y, m - 1, day, 0, s).getTime() < now.getTime() - 60000) return '이미 지난 시각입니다.';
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
  if (isStatus(e, 403) || isStatus(e, 401) || /consent|AADSTS65001|AADSTS90094|interaction_required|Forbidden|InsufficientPrivileges|ErrorAccessDenied/i.test(m))
    return `일정을 다룰 권한이 없습니다. 관리자가 Entra 관리 센터 › 앱 등록 › '대진고 편의 기능' › API 권한에 Microsoft Graph 위임 권한 Calendars.ReadWrite를 추가하고 '관리자 동의'를 눌러 주세요. 그 뒤 앱을 완전히 닫았다 다시 열어 주세요. (${m})`;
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
  /** 일정을 읽지 못한 분의 이유(쉬운 말) */
  why: { [email: string]: string };
}

/** getSchedule 항목 오류를 쉬운 말로 */
export function scheduleWhy(err: { message?: string; responseCode?: string } | undefined): string {
  const m = `${(err && err.responseCode) || ''} ${(err && err.message) || ''}`;
  if (/MailRecipientNotFound|NonExistentMailbox|not found|doesn't have a mailbox|no mailbox|not exist|찾을 수 없/i.test(m))
    return '이 계정에 Outlook 사서함이 없습니다(Exchange 라이선스가 없거나 다른 주소를 씀)';
  if (/AccessDenied|not authorized|permission|권한/i.test(m)) return '이 분이 일정 공유를 막아 두었습니다';
  if (/Timeout|ServerBusy|temporar|unavailable/i.test(m)) return 'Outlook 서버가 바빠 읽지 못했습니다. 잠시 뒤 다시 열어 주세요';
  return `Outlook이 일정을 알려 주지 않았습니다${err && (err.responseCode || err.message) ? ` (${err.responseCode || err.message})` : ''}`;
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

/** 응답 줄을 물은 주소에 맞춘다(scheduleId가 물은 주소와 다르면 같은 순서의 주소로) */
function matchRows(part: string[], rows: IScheduleInfo[]): { email: string; row: IScheduleInfo }[] {
  return rows
    .map((row, i) => {
      const id = (row.scheduleId || '').toLowerCase();
      return { email: part.indexOf(id) >= 0 ? id : part[i] || '', row };
    })
    .filter((x) => !!x.email);
}

/**
 * 선생님들의 그날 바쁜 시간(Outlook). 20명씩 나눠 묻는다.
 * 읽지 못한 분은 계정의 실제 메일 주소(mail)로 한 번 더 묻고, 그래도 안 되면 이유를 why에 남긴다
 */
export async function loadAvailability(graph: Pick<Graph, 'call'>, emails: string[], date: string): Promise<IAvailResult> {
  const avail: { [email: string]: Avail[] } = {};
  const why: { [email: string]: string } = {};
  const list = emails.map((e) => (e || '').trim().toLowerCase()).filter((e, i, a) => !!e && a.indexOf(e) === i);
  const failed: { email: string; err?: { message?: string; responseCode?: string } }[] = [];
  for (let i = 0; i < list.length; i += 20) {
    const part = list.slice(i, i + 20);
    for (const { email, row } of matchRows(part, await askSchedule(graph, part, date))) {
      if (row.error || !row.availabilityView) failed.push({ email, err: row.error || { message: 'empty' } });
      else avail[email] = parseAvailability(row.availabilityView);
    }
    part.filter((e) => !avail[e] && !failed.some((f) => f.email === e)).forEach((e) => failed.push({ email: e }));
  }
  // 다시 묻기: 디렉터리의 실제 메일 주소가 다르면 그 주소로
  for (const f of failed) {
    let mail = '';
    let noMail = false;
    try {
      const u = await graph.call<{ mail?: string | null; userPrincipalName?: string }>('GET', `/users/${encodeURIComponent(f.email)}?$select=mail,userPrincipalName`);
      mail = ((u && u.mail) || '').toLowerCase();
      noMail = !!u && !u.mail;
    } catch {
      // 계정을 못 찾으면 첫 오류 이유를 쓴다
    }
    if (mail && mail !== f.email) {
      try {
        const rows = await askSchedule(graph, [mail], date);
        const row = rows[0];
        if (row && !row.error && row.availabilityView) {
          avail[f.email] = parseAvailability(row.availabilityView);
          continue;
        }
        if (row) f.err = row.error || f.err;
      } catch {
        // 첫 오류 이유를 쓴다
      }
    }
    avail[f.email] = parseAvailability(undefined);
    why[f.email] = noMail ? '이 계정에 Outlook 사서함(메일 주소)이 없습니다. Exchange Online 라이선스가 없는 계정일 수 있습니다' : scheduleWhy(f.err);
  }
  return { avail, why };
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
