/**
 * NEIS 교육정보 개방 포털(open.neis.go.kr) 연동: 학사일정(당번 없는 날)과 급식(오늘 한눈에).
 * 인증키는 코드에 두지 않고 관리 › 파일·연결에서 관리자가 넣는다(settings.neis.key).
 * 브라우저가 직접 부르므로 받은 결과는 이 기기에 하루 동안 캐시해 호출을 줄인다.
 */

export interface INeisSettings {
  /** 인증키(관리자만 바꿈) */
  key?: string;
  /** 시도교육청 코드(서울 B10) */
  office?: string;
  /** 행정표준코드(대진고 7010146) */
  school?: string;
}

export const NEIS_DEFAULT = { office: 'B10', school: '7010146' };
const BASE = 'https://open.neis.go.kr/hub/';
const PAGE = 1000;

export interface INeisEvent {
  date: string;
  name: string;
  /** 휴업일·공휴일이면 true(당번 없는 날) */
  off: boolean;
}

export interface IMeal {
  /** 조식·중식·석식 */
  kind: string;
  dishes: string[];
  kcal?: string;
}

export function hasNeis(n: INeisSettings | undefined): boolean {
  return !!(n && n.key && n.key.trim());
}

const ymd = (iso: string): string => iso.replace(/-/g, '');
const iso = (y: string): string => `${y.slice(0, 4)}-${y.slice(4, 6)}-${y.slice(6, 8)}`;

/** 한 서비스를 끝까지(pIndex로 페이지를 넘겨) 받는다. 자료가 없으면(INFO-200) 빈 배열 */
export async function neisRows(n: INeisSettings, service: string, params: { [k: string]: string }): Promise<{ [k: string]: string }[]> {
  if (!hasNeis(n)) throw new Error('NEIS 인증키가 없습니다. 관리 › 파일·연결에서 넣어 주세요.');
  const out: { [k: string]: string }[] = [];
  for (let page = 1; page <= 20; page++) {
    const q: { [k: string]: string } = {
      KEY: (n.key || '').trim(),
      Type: 'json',
      pIndex: String(page),
      pSize: String(PAGE),
      ATPT_OFCDC_SC_CODE: n.office || NEIS_DEFAULT.office,
      SD_SCHUL_CODE: n.school || NEIS_DEFAULT.school,
      ...params
    };
    const qs = Object.keys(q)
      .map((k) => `${k}=${encodeURIComponent(q[k])}`)
      .join('&');
    let res: Response;
    try {
      res = await fetch(`${BASE}${service}?${qs}`);
    } catch {
      throw new Error('NEIS에 연결하지 못했습니다(학교 네트워크·브라우저가 막았을 수 있습니다).');
    }
    if (!res.ok) throw new Error(`NEIS 응답 오류(${res.status})`);
    const body = await res.json();
    const parsed = parseNeis(body, service);
    out.push(...parsed.rows);
    if (parsed.total <= page * PAGE || !parsed.rows.length) break;
  }
  return out;
}

/** 응답 모양: { [service]: [{head:[{list_total_count},{RESULT}]},{row:[…]}] } 또는 { RESULT:{CODE,MESSAGE} } */
export function parseNeis(body: unknown, service: string): { total: number; rows: { [k: string]: string }[] } {
  const b = body as { [k: string]: unknown };
  const top = b && (b.RESULT as { CODE?: string; MESSAGE?: string } | undefined);
  if (top && top.CODE) {
    if (top.CODE === 'INFO-200') return { total: 0, rows: [] };
    throw new Error(neisError(top.CODE, top.MESSAGE));
  }
  const arr = b && (b[service] as { head?: { list_total_count?: number; RESULT?: { CODE?: string; MESSAGE?: string } }[]; row?: { [k: string]: string }[] }[]);
  if (!Array.isArray(arr)) throw new Error('NEIS 응답을 읽지 못했습니다.');
  let total = 0;
  let rows: { [k: string]: string }[] = [];
  for (const part of arr) {
    if (part.head)
      for (const h of part.head) {
        if (h.list_total_count !== undefined) total = Number(h.list_total_count) || 0;
        if (h.RESULT && h.RESULT.CODE && h.RESULT.CODE !== 'INFO-000') {
          if (h.RESULT.CODE === 'INFO-200') return { total: 0, rows: [] };
          throw new Error(neisError(h.RESULT.CODE, h.RESULT.MESSAGE));
        }
      }
    if (part.row) rows = rows.concat(part.row);
  }
  return { total, rows };
}

function neisError(code: string, msg?: string): string {
  if (code === 'ERROR-290') return 'NEIS 인증키가 맞지 않습니다. 관리 › 파일·연결에서 확인해 주세요.';
  if (code === 'ERROR-337') return 'NEIS 하루 호출 한도를 넘었습니다. 내일 다시 됩니다.';
  return `NEIS 오류 ${code}${msg ? `: ${msg}` : ''}`;
}

/** 메뉴 정리: <br/>로 나누고 알레르기 번호 '(1.2.5.)'·'1.2.' 같은 꼬리를 뗀다 */
export function cleanDishes(raw: string): string[] {
  return (raw || '')
    .split(/<br\s*\/?>/i)
    .map((s) =>
      s
        .replace(/\(\s*[\d.\s]+\)/g, '')
        .replace(/\s*\d+(\.\d+)*\.\s*$/g, '')
        .replace(/[*#]+/g, '')
        .replace(/\s+/g, ' ')
        .trim()
    )
    .filter((s) => !!s);
}

/** 학사일정 줄 → 일정. 같은 날 여러 행사는 이름을 합치고, 하나라도 휴업일·공휴일이면 off */
export function eventsFromRows(rows: { [k: string]: string }[]): { [date: string]: INeisEvent } {
  const out: { [date: string]: INeisEvent } = {};
  for (const r of rows) {
    if (!r.AA_YMD) continue;
    const date = iso(r.AA_YMD);
    const name = (r.EVENT_NM || '').trim();
    if (!name || name === '토요휴업일') continue;
    const off = /휴업일|공휴일/.test(r.SBTR_DD_SC_NM || '');
    const cur = out[date];
    if (cur) {
      if (cur.name.split(', ').indexOf(name) < 0) cur.name += `, ${name}`;
      cur.off = cur.off || off;
    } else out[date] = { date, name, off };
  }
  return out;
}

export function mealsFromRows(rows: { [k: string]: string }[]): { [date: string]: IMeal[] } {
  const out: { [date: string]: IMeal[] } = {};
  const order = ['조식', '중식', '석식'];
  for (const r of rows) {
    if (!r.MLSV_YMD) continue;
    const date = iso(r.MLSV_YMD);
    (out[date] = out[date] || []).push({ kind: r.MMEAL_SC_NM || '급식', dishes: cleanDishes(r.DDISH_NM), kcal: r.CAL_INFO || undefined });
  }
  Object.keys(out).forEach((d) => out[d].sort((a, b) => order.indexOf(a.kind) - order.indexOf(b.kind)));
  return out;
}

// ------------------------------------------------ 하루 캐시(이 기기). 설정이 아니라 받아 온 결과의 임시 보관

const today = (): string => {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
};

async function cached<T>(n: INeisSettings, id: string, load: () => Promise<T>): Promise<T> {
  const key = `rs.neis.${n.school || NEIS_DEFAULT.school}.${id}`;
  try {
    const hit = window.localStorage.getItem(key);
    if (hit) {
      const c = JSON.parse(hit) as { day: string; v: T };
      if (c.day === today()) return c.v;
    }
  } catch {
    // 캐시를 못 쓰면 그냥 부른다
  }
  const v = await load();
  try {
    window.localStorage.setItem(key, JSON.stringify({ day: today(), v }));
  } catch {
    // 저장 공간이 없으면 넘어간다
  }
  return v;
}

/** from~to(YYYY-MM-DD) 학사일정 */
export function loadSchoolEvents(n: INeisSettings, from: string, to: string): Promise<{ [date: string]: INeisEvent }> {
  return cached(n, `ev.${from}.${to}`, async () => eventsFromRows(await neisRows(n, 'SchoolSchedule', { AA_FROM_YMD: ymd(from), AA_TO_YMD: ymd(to) })));
}

/** 그날이 든 주(월~일)의 급식을 한 번에 받아 둔다 */
export async function loadMeals(n: INeisSettings, date: string): Promise<IMeal[]> {
  const d = new Date(`${date}T00:00:00`);
  const mon = new Date(d);
  mon.setDate(d.getDate() - ((d.getDay() + 6) % 7));
  const sun = new Date(mon);
  sun.setDate(mon.getDate() + 6);
  const f = (x: Date): string => `${x.getFullYear()}-${String(x.getMonth() + 1).padStart(2, '0')}-${String(x.getDate()).padStart(2, '0')}`;
  const week = await cached(n, `meal.${f(mon)}`, async () => mealsFromRows(await neisRows(n, 'mealServiceDietInfo', { MLSV_FROM_YMD: ymd(f(mon)), MLSV_TO_YMD: ymd(f(sun)) })));
  return week[date] || [];
}

/** 관리 › 연결 확인: 캐시 없이 이번 달 학사일정 건수 */
export async function checkNeis(n: INeisSettings): Promise<string> {
  const t = today();
  const from = `${t.slice(0, 7)}-01`;
  const to = `${t.slice(0, 7)}-31`;
  const ev = eventsFromRows(await neisRows(n, 'SchoolSchedule', { AA_FROM_YMD: ymd(from), AA_TO_YMD: ymd(to) }));
  return `정상: 이번 달 학사일정 ${Object.keys(ev).length}일`;
}
