/**
 * 학교 학사력(Outlook에 게시한 일정 .ics 주소)과 NEIS 학사일정을 합쳐 날짜별 일정으로 만든다.
 * 학사력 주소는 링크만 알면 누구나 볼 수 있으므로 코드에 두지 않고 관리 › 파일·연결에서 넣는다(settings.schoolCal.url).
 */
import { INeisEvent, INeisSettings, hasNeis, loadSchoolEvents } from './neis';
import { friendlyError } from './graph';

export interface ISchoolCalSettings {
  /** Outlook 게시 일정 ICS 주소 */
  url?: string;
  /** 관리자가 올린 ICS 파일을 설정 폴더 '학사력.json'에 저장한 때(주소를 못 읽으면 이것을 씀) */
  file?: string;
}

export const CAL_FILE = '학사력.json';

/** Outlook 커넥터 '일정 보기 가져오기(V3)' 결과 한 건 */
interface IOutlookEvent {
  subject?: string;
  start?: string;
  end?: string;
  isAllDay?: boolean;
  showAs?: string;
  isCancelled?: boolean;
}

/**
 * '학사력.json'은 두 모양을 받는다.
 *  - 앱에서 ICS 파일을 올린 것: { at, by, events: [{start,end,name}] }
 *  - Power Automate 흐름이 Outlook 일정 보기 결과를 그대로 저장한 것: { value: [{subject,start,end,isAllDay}] } 또는 그 배열
 */
export function storedEvents(x: unknown): ICalEvent[] | undefined {
  if (!x) return undefined;
  const o = x as { events?: ICalEvent[]; value?: IOutlookEvent[]; body?: { value?: IOutlookEvent[] }; ics?: string };
  if (Array.isArray(o.events)) return o.events;
  // 실행기 자동 작업(학사력 파일 만들기)이 공개 ICS를 그대로 저장한 것
  if (typeof o.ics === 'string') return parseIcs(o.ics);
  const list: IOutlookEvent[] | undefined = Array.isArray(x) ? (x as IOutlookEvent[]) : o.value || (o.body && o.body.value);
  if (!Array.isArray(list)) return undefined;
  const out: ICalEvent[] = [];
  for (const e of list) {
    if (!e || !e.subject || !e.start || e.isCancelled) continue;
    // 시간 일정은 UTC로 오므로 한국 시간(+9)으로 날짜를 잡는다
    const day = (t: string): string => (e.isAllDay ? t.slice(0, 10) : new Date(Date.parse(`${t.slice(0, 19)}Z`) + 9 * 3600000).toISOString().slice(0, 10));
    const start = day(e.start);
    let end = day(e.end || e.start);
    // 하루 종일 일정은 끝이 다음 날 0시
    if (e.isAllDay && end > start) end = addDays(end, -1);
    out.push({ start, end: end < start ? start : end, name: e.subject.trim() });
  }
  return out;
}

export interface IStoredCal {
  at: string;
  by: string;
  events: ICalEvent[];
}

export interface ICalEvent {
  /** 시작일(YYYY-MM-DD) */
  start: string;
  /** 마지막 날(포함) */
  end: string;
  name: string;
}

const iso = (y: string): string => `${y.slice(0, 4)}-${y.slice(4, 6)}-${y.slice(6, 8)}`;

function addDays(d: string, n: number): string {
  const x = new Date(`${d}T00:00:00`);
  x.setDate(x.getDate() + n);
  return `${x.getFullYear()}-${String(x.getMonth() + 1).padStart(2, '0')}-${String(x.getDate()).padStart(2, '0')}`;
}

function unescapeText(s: string): string {
  return s
    .replace(/\\n/gi, ' ')
    .replace(/\\([,;\\])/g, '$1')
    .trim();
}

/** ICS 글 → 일정. 하루 종일(VALUE=DATE)은 DTEND가 다음 날이라 하루 뺀다. 반복(RRULE)은 첫날만 */
export function parseIcs(text: string): ICalEvent[] {
  const lines = text.replace(/\r\n/g, '\n').replace(/\n[ \t]/g, '').split('\n');
  const out: ICalEvent[] = [];
  let cur: { start?: string; end?: string; allDay?: boolean; name?: string; cancelled?: boolean } | undefined;
  for (const line of lines) {
    if (line === 'BEGIN:VEVENT') cur = {};
    else if (line === 'END:VEVENT') {
      if (cur && cur.start && cur.name && !cur.cancelled) {
        let end = cur.end || cur.start;
        if (cur.end && cur.allDay && cur.end > cur.start) end = addDays(cur.end, -1);
        out.push({ start: cur.start, end: end < cur.start ? cur.start : end, name: cur.name });
      }
      cur = undefined;
    } else if (cur) {
      const i = line.indexOf(':');
      if (i < 0) continue;
      const head = line.slice(0, i).toUpperCase();
      const val = line.slice(i + 1);
      const key = head.split(';')[0];
      const m = /^(\d{8})/.exec(val);
      if (key === 'DTSTART' && m) {
        cur.start = iso(m[1]);
        cur.allDay = head.indexOf('VALUE=DATE') >= 0 || /^\d{8}$/.test(val.trim());
      } else if (key === 'DTEND' && m) cur.end = iso(m[1]);
      else if (key === 'SUMMARY') cur.name = unescapeText(val);
      else if (key === 'STATUS' && /CANCELLED/i.test(val)) cur.cancelled = true;
    }
  }
  return out;
}

/** from~to 안의 날짜별 일정 이름 */
export function eventsInRange(events: ICalEvent[], from: string, to: string): { [date: string]: string[] } {
  const out: { [date: string]: string[] } = {};
  for (const e of events) {
    if (e.end < from || e.start > to) continue;
    let d = e.start < from ? from : e.start;
    const last = e.end > to ? to : e.end;
    for (let n = 0; d <= last && n < 400; n++, d = addDays(d, 1)) {
      const a = (out[d] = out[d] || []);
      if (a.indexOf(e.name) < 0) a.push(e.name);
    }
  }
  return out;
}

const today = (): string => addDays(new Date().toISOString().slice(0, 10), 0);

/** ICS를 받아 하루 동안 이 기기에 보관(날짜·이름만) */
async function loadIcs(url: string): Promise<ICalEvent[]> {
  const key = `rs.cal.${url.slice(-24)}`;
  try {
    const hit = window.localStorage.getItem(key);
    if (hit) {
      const c = JSON.parse(hit) as { day: string; v: ICalEvent[] };
      if (c.day === today()) return c.v;
    }
  } catch {
    // 캐시를 못 쓰면 그냥 받는다
  }
  let res: Response;
  try {
    res = await fetch(url);
  } catch {
    throw new Error('학사력 주소를 브라우저에서 읽지 못했습니다(Outlook이 다른 사이트에서 읽기를 막았을 수 있습니다).');
  }
  if (!res.ok) throw new Error(`학사력을 읽지 못했습니다(${res.status}). 게시 주소가 바뀌었는지 확인해 주세요.`);
  const v = parseIcs(await res.text());
  try {
    window.localStorage.setItem(key, JSON.stringify({ day: today(), v }));
  } catch {
    // 저장 공간이 없으면 넘어간다
  }
  return v;
}

/** 관리 › 연결 확인 */
export async function checkSchoolCal(url: string): Promise<string> {
  let res: Response;
  try {
    res = await fetch(url);
  } catch {
    throw new Error('브라우저에서 읽지 못했습니다(Outlook이 다른 사이트에서 읽기를 막았을 수 있습니다).');
  }
  if (!res.ok) throw new Error(`읽지 못했습니다(${res.status})`);
  const ev = parseIcs(await res.text());
  if (!ev.length) throw new Error('일정이 하나도 없습니다. ICS 주소(…/calendar.ics)가 맞는지 확인해 주세요.');
  const ds = ev.map((e) => e.start).sort();
  return `정상: 일정 ${ev.length}개 (${ds[0]} ~ ${ds[ds.length - 1]})`;
}

/**
 * NEIS 학사일정 + 학교 학사력을 합친 날짜별 일정. off(휴업일)는 NEIS 것만.
 * 하나가 안 되면 되는 것만 돌려주고 warn에 이유를 남긴다.
 */
/** 학사력 계정 일정을 Graph로 바로 읽는 함수(1.84.0). 앱이 데이터를 읽은 뒤 ReportSorter가 등록한다 */
export type DirectCalReader = (from: string, to: string) => Promise<ICalEvent[]>;
let direct: { key: string; read: DirectCalReader } | undefined;

/** 선생님 화면용 짧은 문구(자세한 이유는 관리 › 파일·연결 › 바로 읽기 확인) */
export const DIRECT_FAIL_MSG = '학교 학사력을 읽지 못해 학사력 일정이 비어 보입니다. 계속되면 관리자에게 알려 주세요.';
/** 바로 읽기 대신 예비 자료를 보여 줄 때 */
export const FALLBACK_NOTE = '학교 학사력은 저장해 둔 예비 자료로 보여 드립니다. 최근에 바뀐 일정은 빠졌을 수 있습니다.';

export function setDirectCalendar(key: string, read: DirectCalReader | undefined): void {
  direct = key && read ? { key, read } : undefined;
}

/** 바로 읽기가 바뀌면 다시 불러오도록(화면 effect 키) */
export function directCalendarKey(): string {
  return direct ? direct.key : '';
}

export async function loadCalendarEvents(
  neis: INeisSettings | undefined,
  cal: ISchoolCalSettings | undefined,
  from: string,
  to: string,
  /** 설정 폴더에 저장한 학사력(관리자가 ICS 파일을 올렸을 때) */
  stored?: () => Promise<ICalEvent[] | undefined>
): Promise<{ ev: { [date: string]: INeisEvent }; warn: string[]; directFailed?: boolean; calUnread?: boolean }> {
  const warn: string[] = [];
  /** 학사력 계정 바로 읽기가 실패했으면(예비로 대신했어도) true: 아침 채팅은 이미 적은 글을 덮어쓰지 않는다 */
  let directFailed = false;
  /** 예비(ICS·학사력 파일)로 대신 읽었는지 */
  let fallbackOk = false;
  const ev: { [date: string]: INeisEvent } = {};
  // 학사력 일정 넣기(1.75.0)로 NEIS 일정이 학사력에도 들어가므로, 같은 날 같은 일정은(띄어쓰기·학년 꼬리 달라도) 한 번만
  const add = (date: string, name: string, off: boolean): void => {
    const cur = ev[date];
    const parts = splitEventNames(name);
    if (!cur) {
      ev[date] = { date, name: '', off };
      parts.forEach((x) => addPart(ev[date], x));
    } else {
      parts.forEach((x) => addPart(cur, x));
      cur.off = cur.off || off;
    }
  };
  const jobs: Promise<void>[] = [];
  const put = (list: ICalEvent[]): void => {
    const m = eventsInRange(list, from, to);
    Object.keys(m).forEach((d) => m[d].forEach((n) => add(d, n, false)));
  };
  const fromFile = async (why?: string): Promise<void> => {
    const list = cal && cal.file && stored ? await stored().catch(() => undefined) : undefined;
    if (list) {
      put(list);
      fallbackOk = true;
    } else if (why) warn.push(why);
  };
  /** 예전 방식: Outlook 게시 ICS 주소 → 안 되면 설정 폴더 '학사력.json' */
  const legacy = async (directWhy?: string): Promise<void> => {
    if (cal && cal.url && cal.url.trim())
      await loadIcs(cal.url.trim())
        .then((list) => {
          put(list);
          fallbackOk = true;
        })
        .catch((e) => fromFile(friendlyError(e)));
    else if (cal && cal.file) await fromFile('올린 학사력 파일을 읽지 못했습니다.');
    else if (directWhy) warn.push(directWhy);
  };
  // 학사력 계정을 Graph로 바로 읽고, 못 읽으면(권한·동의 없음 등) 예전 방식으로
  const d = direct;
  if (d)
    jobs.push(
      d
        .read(from, to)
        .then(put)
        .catch(() => {
          directFailed = true;
          return legacy(DIRECT_FAIL_MSG);
        })
    );
  else jobs.push(legacy());
  let neisEv: { [date: string]: INeisEvent } | undefined;
  if (hasNeis(neis))
    jobs.push(
      loadSchoolEvents(neis as INeisSettings, from, to)
        .then((m) => {
          neisEv = m;
        })
        .catch((e) => {
          warn.push(friendlyError(e));
        })
    );
  await Promise.all(jobs);
  if (neisEv) Object.keys(neisEv).forEach((d) => add(d, neisEv![d].name, neisEv![d].off));
  if (directFailed && fallbackOk) warn.push(FALLBACK_NOTE);
  // calUnread: 학사력을 바로도 예비로도 읽지 못함(아침 채팅은 이 칸을 '못 읽음'으로 보고 이미 적은 글을 덮어쓰지 않는다)
  return { ev, warn, directFailed, calUnread: directFailed && !fallbackOk };
}

/**
 * 날짜 하나에 ', '로 이어 붙인 일정 이름을 다시 나눈다. 괄호 안 쉼표('자율23(1, 2)')는 나누지 않는다.
 */
export function splitEventNames(joined: string): string[] {
  const out: string[] = [];
  let depth = 0;
  let cur = '';
  for (const ch of String(joined || '')) {
    if (ch === '(' || ch === '[' || ch === '（') depth++;
    else if ((ch === ')' || ch === ']' || ch === '）') && depth > 0) depth--;
    if (ch === ',' && depth === 0) {
      out.push(cur);
      cur = '';
    } else cur += ch;
  }
  out.push(cur);
  return out.map((x) => x.trim()).filter(Boolean);
}

/**
 * 주간 계획에 넣을 날짜별 일정 이름과 다 읽었는지(ok). 학사력이나 NEIS를 읽지 못하면 던지지 않고 warn·calUnread로 오므로 여기서 가린다
 * (예비 자료로 대신한 것은 읽은 것으로 본다)
 */
export function weekEventsOf(r: { ev: { [date: string]: INeisEvent }; warn: string[]; calUnread?: boolean }): { events: { [date: string]: string[] }; ok: boolean } {
  const events: { [date: string]: string[] } = {};
  Object.keys(r.ev).forEach((d) => {
    const names = splitEventNames(String(r.ev[d].name || ''));
    if (names.length) events[d] = names;
  });
  return { events, ok: !r.calUnread && !r.warn.some((w) => w !== FALLBACK_NOTE) };
}

const GRADE_TAIL = /\s*\(\s*\d(\s*[·,]\s*\d)*\s*학년\s*\)\s*$/;
const squash = (s: string): string => s.toLowerCase().replace(/[\s()[\]{}<>·.,:;'"‘’“”!?~\-_/\\|*#]/g, '');

/** 일정 이름 견주기: 띄어쓰기·문장 부호·'(1·2학년)' 꼬리를 뺀다 */
export function eventKey(name: string): string {
  return squash((name || '').replace(GRADE_TAIL, ''));
}

/** 같은 일정인지: 꼬리를 뺀 이름이 같고, 학년 꼬리가 한쪽에만 있거나 서로 같을 때(1학년·2학년 모의고사는 다른 일정) */
export function sameEvent(a: string, b: string): boolean {
  if (eventKey(a) !== eventKey(b)) return false;
  const ta = (a.match(GRADE_TAIL) || [''])[0];
  const tb = (b.match(GRADE_TAIL) || [''])[0];
  return !ta || !tb || squash(ta) === squash(tb);
}

function addPart(cur: INeisEvent, name: string): void {
  const n = name.trim();
  const list = cur.name ? splitEventNames(cur.name) : [];
  if (list.some((x) => sameEvent(x, n))) return;
  cur.name = cur.name ? `${cur.name}, ${n}` : n;
}

export function hasCalendar(neis: INeisSettings | undefined, cal: ISchoolCalSettings | undefined): boolean {
  return hasNeis(neis) || !!direct || !!(cal && ((cal.url && cal.url.trim()) || cal.file));
}

let storedCache: { key: string; p: Promise<ICalEvent[] | undefined> } | undefined;

/** 설정 폴더 '학사력.json'을 읽는 함수(한 번 읽으면 앱을 닫을 때까지 재사용) */
export function storedCalLoader(read: (rel: string) => Promise<IStoredCal | undefined>, version: string | undefined): () => Promise<ICalEvent[] | undefined> {
  return () => {
    const key = version || '';
    if (!storedCache || storedCache.key !== key) {
      const p = read(CAL_FILE).then((x) => storedEvents(x));
      storedCache = { key, p };
      p.catch(() => {
        storedCache = undefined;
      });
    }
    return storedCache.p;
  };
}
