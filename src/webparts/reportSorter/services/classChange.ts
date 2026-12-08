import { DAYS, IScheduleGrid } from './schedule';

/**
 * 수업 변경 안내: 김태완 선생님이 보내는 두 가지 엑셀을 읽어 '누가 언제 무엇이 바뀌는지'로 바꾼다.
 *  ① 보강수업 현황: 'OOOT 보강수업 현황' / 날짜(11.16) · 교시 · 학반(102) · 보강수업선생님
 *  ② 수업변경: '교사시간표' 시트에 바뀐 선생님의 그 주 시간표(이름 | 월(30) 화(1) …, 칸 '105\n국어')
 *     → 학기 시간표와 비교해 달라진 칸만 뽑는다
 */

type Cell = string | number | undefined | null;

export type ChangeKind = 'cover' | 'out' | 'in' | 'swap';

export interface IChange {
  /** YYYY-MM-DD */
  date: string;
  period: number;
  kind: ChangeKind;
  /** 시간표가 바뀌는 선생님 */
  teacher: string;
  /** 보강: cover면 결강 선생님, out이면 보강 선생님 */
  other?: string;
  /** 반 수업이면 학년·반 */
  grade?: number;
  cls?: number;
  /** 수업변경: 원래 칸 / 바뀐 칸 ('105 국어') */
  before?: string;
  after?: string;
}

export interface IChangeSet {
  format: 'cover' | 'diff';
  /** 보강 형식이면 결강 선생님 */
  absent?: string;
  changes: IChange[];
  warnings: string[];
}

function str(v: Cell): string {
  return v === undefined || v === null ? '' : String(v).replace(/\s+/g, ' ').trim();
}

const pad = (n: number): string => (n < 10 ? `0${n}` : String(n));
export const dateKey = (d: Date): string => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;

export function parseKey(k: string): Date {
  const [y, m, d] = k.split('-').map(Number);
  return new Date(y, m - 1, d);
}

/** '12월 1일(화)' */
export function dateLabel(k: string): string {
  const d = parseKey(k);
  const w = d.getDay();
  return `${d.getMonth() + 1}월 ${d.getDate()}일(${w >= 1 && w <= 5 ? DAYS[w - 1] : '일월화수목금토'[w]})`;
}

/** 월·일만 있을 때 오늘에서 가장 가까운 해로 */
export function nearestDate(month: number, day: number, today: Date = new Date()): string {
  let best: Date | undefined;
  for (const y of [today.getFullYear() - 1, today.getFullYear(), today.getFullYear() + 1]) {
    const d = new Date(y, month - 1, day);
    if (d.getMonth() !== month - 1) continue;
    if (!best || Math.abs(d.getTime() - today.getTime()) < Math.abs(best.getTime() - today.getTime())) best = d;
  }
  return best ? dateKey(best) : '';
}

/** '102' → 1학년 2반, '1110' → 1학년 10반 */
export function parseRoomClass(s: string): { grade: number; cls: number } | undefined {
  const m = /^([123])(\d{2})$/.exec(s.trim());
  if (!m) return undefined;
  const c = Number(m[2]);
  return c >= 1 ? { grade: Number(m[1]), cls: c } : undefined;
}

/** 시간표 칸 '105 국어' → 반 수업이면 반(선택과목 블록 'A_…'은 반 수업이 아님) */
export function slotClass(text?: string): { grade: number; cls: number } | undefined {
  if (!text) return undefined;
  const m = /^(\S+)\s+(.+)$/.exec(text);
  if (!m || /^[A-H]_/.test(m[2])) return undefined;
  return parseRoomClass(m[1]);
}

function normSlot(v: Cell): string {
  return str(v);
}

// ---------------------------------------------------------------- ① 보강수업 현황

export function parseCover(rows: Cell[][], today?: Date): IChangeSet | undefined {
  let h = -1;
  for (let r = 0; r < Math.min(rows.length, 15); r++) {
    const t = (rows[r] || []).map(str);
    if (t.indexOf('교시') >= 0 && t.some((x) => x.indexOf('보강') >= 0) && t.some((x) => x === '학반' || x === '반')) {
      h = r;
      break;
    }
  }
  if (h < 0) return undefined;
  const head = rows[h].map(str);
  const pi = head.indexOf('교시');
  const ci = head.indexOf('학반') >= 0 ? head.indexOf('학반') : head.indexOf('반');
  const si = head.findIndex((x) => x.indexOf('보강') >= 0);
  const di = head.findIndex((x) => x === '날짜' || x === '일자');
  const dateCol = di >= 0 ? di : 0;

  let absent = '';
  for (let r = 0; r < h; r++) {
    const m = /^(\S+?)\s*T?\s*(보강|수업)/.exec(str((rows[r] || [])[0]));
    if (m) absent = m[1].replace(/T$/, '');
  }

  const warnings: string[] = [];
  const changes: IChange[] = [];
  let curDate = '';
  for (let r = h + 1; r < rows.length; r++) {
    const row = rows[r] || [];
    const dv = row[dateCol];
    if (dv !== undefined && dv !== null && str(dv)) {
      const m = /^(\d{1,2})\s*[./월-]\s*(\d{1,2})/.exec(typeof dv === 'number' ? String(dv) : str(dv));
      if (m) curDate = nearestDate(Number(m[1]), Number(m[2]), today);
    }
    const period = Number(str(row[pi]).replace(/교시/, ''));
    const sub = str(row[si]).replace(/\s*(선생님|T)$/, '');
    const room = str(row[ci]);
    if (!period || !sub) continue;
    if (!curDate) {
      warnings.push(`${r + 1}번째 줄: 날짜를 알 수 없어 건너뜁니다.`);
      continue;
    }
    const gc = parseRoomClass(room);
    changes.push({ date: curDate, period, kind: 'cover', teacher: sub, other: absent || undefined, ...(gc || {}) });
    if (absent) changes.push({ date: curDate, period, kind: 'out', teacher: absent, other: sub, ...(gc || {}) });
  }
  return { format: 'cover', absent: absent || undefined, changes, warnings };
}

// ---------------------------------------------------------------- ② 수업변경(주간 시간표)

interface IWeekBlock {
  name: string;
  /** 요일(0=월) → 그 날 날짜(일) */
  dayNums: (number | undefined)[];
  /** [교시][요일] */
  cells: string[][];
}

function parseWeekBlocks(rows: Cell[][]): IWeekBlock[] {
  const out: IWeekBlock[] = [];
  for (let r = 0; r < rows.length; r++) {
    const row = rows[r] || [];
    const name = str(row[0]);
    const heads = [1, 2, 3, 4, 5].map((c) => /^([월화수목금])\s*\(\s*(\d{1,2})\s*\)$/.exec(str(row[c])));
    if (!name || heads.filter(Boolean).length < 3) continue;
    const dayNums: (number | undefined)[] = [undefined, undefined, undefined, undefined, undefined];
    heads.forEach((m) => m && (dayNums[DAYS.indexOf(m[1])] = Number(m[2])));
    const cells: string[][] = [];
    let i = r + 1;
    for (; i < rows.length; i++) {
      const pm = /^(\d+)\s*교시$/.exec(str((rows[i] || [])[0]));
      if (!pm) break;
      const p = Number(pm[1]);
      cells[p] = [1, 2, 3, 4, 5].map((c) => normSlot((rows[i] || [])[c]));
    }
    out.push({ name, dayNums, cells });
    r = i - 1;
  }
  return out;
}

/** 월요일 날짜(일)로 그 주 월요일 찾기(오늘에서 가장 가까운) */
function weekDates(dayNums: (number | undefined)[], today: Date = new Date()): (string | undefined)[] {
  const first = dayNums.findIndex((n) => n !== undefined);
  if (first < 0) return [];
  let best: Date | undefined;
  for (let off = -200; off <= 200; off++) {
    const d = new Date(today.getFullYear(), today.getMonth(), today.getDate() + off);
    if (d.getDay() === first + 1 && d.getDate() === dayNums[first]) {
      if (!best || Math.abs(off) < Math.abs((best.getTime() - today.getTime()) / 864e5)) best = d;
    }
  }
  if (!best) return [];
  const mon = new Date(best.getFullYear(), best.getMonth(), best.getDate() - first);
  return DAYS.map((_, i) => dateKey(new Date(mon.getFullYear(), mon.getMonth(), mon.getDate() + i)));
}

export function parseDiff(rows: Cell[][], base: IScheduleGrid | undefined, today?: Date): IChangeSet | undefined {
  const blocks = parseWeekBlocks(rows).filter((b) => !/^\d-\d+$/.test(b.name));
  if (!blocks.length) return undefined;
  const warnings: string[] = [];
  const changes: IChange[] = [];
  if (!base) warnings.push('학기 시간표를 읽지 못해 무엇이 바뀌었는지 비교할 수 없습니다.');
  for (const b of blocks) {
    const dates = weekDates(b.dayNums, today);
    const baseRow = base ? base.rows.find((r) => r.name === b.name) : undefined;
    if (base && !baseRow) warnings.push(`${b.name}: 학기 시간표에 없는 선생님이라 비교하지 못했습니다.`);
    if (!baseRow) continue;
    for (let p = 1; p < b.cells.length; p++) {
      if (!b.cells[p]) continue;
      for (let d = 0; d < 5; d++) {
        const now = b.cells[p][d];
        const was = (baseRow.slots.find((s) => s.day === d && s.period === p) || { text: '' }).text;
        if (now === was || !dates[d]) continue;
        const kind: ChangeKind = was && now ? 'swap' : now ? 'in' : 'out';
        const gc = slotClass(now) || slotClass(was);
        changes.push({ date: dates[d]!, period: p, kind, teacher: b.name, before: was || undefined, after: now || undefined, ...(gc || {}) });
      }
    }
  }
  return { format: 'diff', changes, warnings };
}

/** 엑셀의 모든 시트를 보고 형식을 알아낸다 */
export function parseChangeWorkbook(sheets: { name: string; rows: Cell[][] }[], base: IScheduleGrid | undefined, today?: Date): IChangeSet {
  for (const s of sheets) {
    const c = parseCover(s.rows, today);
    if (c && c.changes.length) return c;
  }
  const teacherSheet = sheets.find((s) => s.name.indexOf('교사') >= 0) || sheets[0];
  const ordered = teacherSheet ? [teacherSheet].concat(sheets.filter((s) => s !== teacherSheet)) : sheets;
  for (const s of ordered) {
    const d = parseDiff(s.rows, base, today);
    if (d) return d;
  }
  return { format: 'cover', changes: [], warnings: ['보강수업 현황이나 수업변경 시간표 모양을 찾지 못했습니다.'] };
}

// ---------------------------------------------------------------- 받는 사람별 안내

/** original: 수업을 비우는(원래) 선생님, changed: 수업이 새로 생기거나 바뀌는 선생님, homeroom: 그 반 담임 */
export type Role = 'original' | 'changed' | 'homeroom';

export const ROLE_LABEL: { [r in Role]: string } = { original: '원래 선생님', changed: '변경된 선생님', homeroom: '담임 선생님' };

/** 받는 선생님 목록에서 어느 칸에 넣을지: 원래 > 변경 > 담임 */
export function noticeGroup(n: INotice): Role {
  return n.roles.indexOf('original') >= 0 ? 'original' : n.roles.indexOf('changed') >= 0 ? 'changed' : 'homeroom';
}

export interface INotice {
  name: string;
  roles: Role[];
  /** 날짜 → 줄들 */
  byDate: { [date: string]: string[] };
  /** 날짜 → 바뀌는 반(학년*100+반) */
  classes?: { [date: string]: number[] };
}

/** 반 목록을 '1학년 2반·5반, 2학년 3반'처럼 */
export function classSummary(codes: number[]): string {
  const sorted = codes.slice().sort((a, b) => a - b);
  const byGrade: { [g: number]: number[] } = {};
  sorted.forEach((c) => (byGrade[Math.floor(c / 100)] = byGrade[Math.floor(c / 100)] || []).push(c % 100));
  return Object.keys(byGrade)
    .map((g) => `${g}학년 ${byGrade[Number(g)].map((c) => `${c}반`).join('·')}`)
    .join(', ');
}

/** '12월 7일(월) 2학년 1반·2반, 12월 8일(화) 2학년 3반' 줄들 */
export function summaryLines(n: INotice, only?: string): string[] {
  const cl = n.classes || {};
  return Object.keys(cl)
    .filter((d) => !only || d === only)
    .sort()
    .filter((d) => cl[d].length)
    .map((d) => `${dateLabel(d)} ${classSummary(cl[d])}`);
}

const clsLabel = (c: IChange): string => (c.grade ? `${c.grade}학년 ${c.cls}반` : '');

/** 선생님 본인에게 보이는 한 줄 */
export function teacherLine(c: IChange): string {
  const at = `${c.period}교시`;
  switch (c.kind) {
    case 'cover':
      return `${at} · ${clsLabel(c) || '수업'} · ${c.other ? `${c.other} 선생님 수업 ` : ''}보강`;
    case 'out':
      return c.other ? `${at} · ${clsLabel(c)} 수업 → ${c.other} 선생님이 보강` : `${at} · ${c.before} 수업 빠짐`;
    case 'in':
      return `${at} · ${c.after} 수업 들어감`;
    default:
      return `${at} · ${c.before} → ${c.after}`;
  }
}

function subj(text?: string): string {
  const m = /^\S+\s+(.+)$/.exec(text || '');
  return m ? m[1] : text || '';
}

/** 담임에게 보낼 줄: 반마다 (보강 형식의 'out'은 cover와 같은 내용이라 빼고) */
export function homeroomEntries(c: IChange): { grade: number; cls: number; line: string }[] {
  const at = `${c.period}교시`;
  const out: { grade: number; cls: number; line: string }[] = [];
  const push = (gc: { grade: number; cls: number } | undefined, line: string): void => {
    if (gc) out.push({ grade: gc.grade, cls: gc.cls, line: `${at} · ${line}` });
  };
  const here = c.grade ? { grade: c.grade, cls: c.cls! } : undefined;
  if (c.kind === 'cover') push(here, `${c.other ? `${c.other} 선생님 → ` : ''}${c.teacher} 선생님 보강`);
  else if (c.kind === 'out' && !c.other) push(slotClass(c.before), `${c.teacher} 선생님 ${subj(c.before)} 빠짐`);
  else if (c.kind === 'in') push(slotClass(c.after), `${c.teacher} 선생님 ${subj(c.after)} 들어옴`);
  else if (c.kind === 'swap') {
    const a = slotClass(c.before);
    const b = slotClass(c.after);
    if (a && b && a.grade === b.grade && a.cls === b.cls) push(a, `${c.teacher} 선생님 ${subj(c.before)} → ${subj(c.after)}`);
    else {
      push(a, `${c.teacher} 선생님 ${subj(c.before)} 빠짐`);
      push(b, `${c.teacher} 선생님 ${subj(c.after)} 들어옴`);
    }
  }
  return out;
}

/**
 * 받는 사람별 안내 묶기
 * @param homeroomOf 학년·반 → 담임 이름
 */
export function buildNotices(changes: IChange[], homeroomOf: (g: number, c: number) => string | undefined): INotice[] {
  const map: { [name: string]: INotice } = {};
  const get = (name: string, role: Role): INotice => {
    const n = (map[name] = map[name] || { name, roles: [], byDate: {}, classes: {} });
    if (n.roles.indexOf(role) < 0) n.roles.push(role);
    return n;
  };
  const add = (n: INotice, date: string, line: string): void => {
    const l = (n.byDate[date] = n.byDate[date] || []);
    if (l.indexOf(line) < 0) l.push(line);
  };
  const addClass = (n: INotice, date: string, gc?: { grade: number; cls: number }): void => {
    if (!gc) return;
    const l = (n.classes![date] = n.classes![date] || []);
    const code = gc.grade * 100 + gc.cls;
    if (l.indexOf(code) < 0) l.push(code);
  };
  const sorted = changes.slice().sort((a, b) => a.date.localeCompare(b.date) || a.period - b.period);
  for (const c of sorted) {
    const t = get(c.teacher, c.kind === 'out' ? 'original' : 'changed');
    add(t, c.date, teacherLine(c));
    if (c.grade) addClass(t, c.date, { grade: c.grade, cls: c.cls! });
    else {
      addClass(t, c.date, slotClass(c.before));
      addClass(t, c.date, slotClass(c.after));
    }
    for (const e of homeroomEntries(c)) {
      const hr = homeroomOf(e.grade, e.cls);
      if (!hr) continue;
      const h = get(hr, 'homeroom');
      add(h, c.date, `${e.grade}학년 ${e.cls}반 ${e.line}`);
      addClass(h, c.date, e);
    }
  }
  return Object.keys(map)
    .map((k) => map[k])
    .sort((a, b) => a.name.localeCompare(b.name, 'ko'));
}

function esc(s: string): string {
  return s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c] as string);
}

export function fill(template: string, name: string): string {
  return template.replace(/\{\s*이름\s*\}/g, name);
}

/** 안내 채팅 HTML */
export function noticeHtml(n: INotice, head: string, foot: string, appName: string, link?: string): string {
  const parts: string[] = ['<b>📅 수업 변경 안내</b><br>'];
  if (head.trim()) parts.push(esc(fill(head.trim(), n.name)).replace(/\r?\n/g, '<br>') + '<br>');
  const sum = summaryLines(n);
  if (sum.length) {
    parts.push('<br><b>📌 수업이 바뀌는 날과 반</b><br>');
    sum.forEach((l) => parts.push(`· ${esc(l)}<br>`));
  }
  Object.keys(n.byDate)
    .sort()
    .forEach((d) => {
      parts.push(`<br><b>${esc(dateLabel(d))}</b><br>`);
      n.byDate[d].forEach((l) => parts.push(`· ${esc(l)}<br>`));
    });
  if (foot.trim()) parts.push('<br>' + esc(fill(foot.trim(), n.name)).replace(/\r?\n/g, '<br>') + '<br>');
  if (link) parts.push(`<br>👉 수업 당일에는 <a href="${esc(link)}">${esc(appName)} › 오늘 한눈에</a>에서 바뀐 수업을 다시 볼 수 있습니다.<br>`);
  parts.push(`<br><i style="color:#888">※ 이 메시지는 ${esc(appName)} 앱에서 자동으로 보낸 안내입니다. 답장하지 않으셔도 됩니다.</i>`);
  return parts.join('');
}

/** 당일 아침 알림 HTML */
export function reminderHtml(n: INotice, date: string, sender: string, link?: string): string {
  return [
    `<b>⏰ 오늘(${esc(dateLabel(date))}) ${esc(classSummary((n.classes || {})[date] || []) || '수업')} 수업 변경이 있습니다</b><br>`,
    ...n.byDate[date].map((l) => `· ${esc(l)}<br>`),
    link ? `<br>👉 <a href="${esc(link)}">오늘 한눈에서 내 수업·바뀐 수업 보기</a><br>` : '',
    `<br><i style="color:#888">※ ${esc(sender)} 선생님이 보낸 수업 변경 안내의 당일 알림으로, 앱에서 자동으로 보낸 메시지입니다. 답장하지 않으셔도 됩니다.</i>`
  ].join('');
}

// ---------------------------------------------------------------- 날짜 고치기·당일 알림 목록

/** 엑셀의 '12.1'이 12월 10일일 수도 있어 화면에서 날짜를 바꿀 수 있게 한다 */
export function remapDates(changes: IChange[], map: { [from: string]: string }): IChange[] {
  return changes.map((c) => (map[c.date] && map[c.date] !== c.date ? { ...c, date: map[c.date] } : c));
}

export function changeDates(changes: IChange[]): string[] {
  const out: string[] = [];
  changes.forEach((c) => out.indexOf(c.date) < 0 && out.push(c.date));
  return out.sort();
}

/**
 * 예약 알림을 적을 SharePoint 목록(수업 변경 당일 알림·지도 당번·오늘 한눈에·시험 감독이 함께 씀).
 * Power Automate 흐름 '예약 알림 보내기'가 평일 10분마다 읽어 보낸다.
 */
export const REMIND_LIST = '예약 알림';
/** 예전 목록 이름. 이름을 바꾸기 전의 목록도 찾는다 */
export const OLD_REMIND_LISTS = ['수업변경 알림'];

/** 목록 열: 내부 이름은 영어(흐름에서 쓰기 쉽게), 보이는 이름은 한글 */
export const REMIND_COLUMNS: Record<string, unknown>[] = [
  { name: 'NotifyDate', displayName: '알림 날짜', text: { maxLength: 10 }, indexed: true },
  /** 'HH:mm'. 비면 아침 7:30(흐름이 10분마다 돌 때 이 시각 이후에 보냄) */
  { name: 'NotifyTime', displayName: '알림 시간', text: { maxLength: 5 } },
  /** 채널 알림(배너)을 흐름의 Graph HTTP 요청으로 보낼 때의 요청 본문(JSON) */
  { name: 'Body', displayName: '게시 본문(JSON)', text: { allowMultipleLines: true, textType: 'plain', linesForEditing: 6 } },
  { name: 'ToEmail', displayName: '받는 사람 이메일', text: {} },
  { name: 'Message', displayName: '메시지', text: { allowMultipleLines: true, textType: 'plain', linesForEditing: 6 } },
  { name: 'Sent', displayName: '보냄', boolean: {} },
  /** 흐름이 보내지 못했을 때 적는 표시(비면 잘 감). 앱 예약 목록에 '안 감'으로 보인다 */
  { name: 'SendError', displayName: '못 보냄', text: {} },
  /** 흐름이 실패할 때마다 1씩 늘림. 3번이면 보냄 = 예로 바꾸고 멈춤(그 전에는 10분 뒤 다시 시도) */
  { name: 'Tries', displayName: '실패 횟수', number: {} },
  { name: 'Sender', displayName: '보낸 사람', text: {} }
];

/** 목록 한 줄 */
export function remindFields(n: INotice, email: string, date: string, sender: string, link?: string): Record<string, unknown> {
  return {
    Title: `${n.name} ${date}`,
    NotifyDate: date,
    ToEmail: email,
    Message: reminderHtml(n, date, sender, link),
    Sent: false,
    Sender: sender
  };
}
