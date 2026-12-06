/**
 * 시간표 확인: '시간표(담임, 반별).xlsx'의 교사시간표·학급시간표 격자를 읽는다.
 * 격자 모양: 머리글 두 줄(요일 '월'…'금' 병합 칸 + '1교시'…'7교시'), 그 아래 한 줄 = 교사 또는 학급.
 */

export const DAYS = ['월', '화', '수', '목', '금'];

export interface ISlot {
  day: number;
  period: number;
  text: string;
}

export interface IScheduleRow {
  name: string;
  slots: ISlot[];
}

export interface IScheduleGrid {
  sheet: string;
  title: string;
  kind: 'teacher' | 'class';
  periods: number;
  rows: IScheduleRow[];
}

export interface ISchedule {
  teacher?: IScheduleGrid;
  cls?: IScheduleGrid;
}

type Cell = string | number | undefined | null;

function str(v: Cell): string {
  return v === undefined || v === null ? '' : String(v).replace(/\s+/g, ' ').trim();
}

/** 한 시트에서 격자를 찾는다. 없으면 undefined */
export function parseGrid(sheet: string, rows: Cell[][]): IScheduleGrid | undefined {
  for (let r = 0; r < Math.min(rows.length - 1, 30); r++) {
    const head = rows[r] || [];
    const first = str(head[0]);
    if (first !== '교사' && first !== '학급') continue;
    if (!head.some((c) => str(c) === '월')) continue;
    const sub = rows[r + 1] || [];
    // 열 → (요일, 교시)
    const map: { col: number; day: number; period: number }[] = [];
    let day = -1;
    let maxP = 0;
    for (let c = 1; c < Math.max(head.length, sub.length); c++) {
      const d = DAYS.indexOf(str(head[c]));
      if (d >= 0) day = d;
      const m = /^(\d+)\s*교시$/.exec(str(sub[c]));
      if (day >= 0 && m) {
        const p = Number(m[1]);
        map.push({ col: c, day, period: p });
        if (p > maxP) maxP = p;
      }
    }
    if (!map.length) continue;
    const out: IScheduleRow[] = [];
    for (let i = r + 2; i < rows.length; i++) {
      const row = rows[i] || [];
      const name = str(row[0]);
      if (!name) {
        if (out.length) break;
        continue;
      }
      const slots: ISlot[] = [];
      map.forEach((m) => {
        const t = str(row[m.col]);
        if (t) slots.push({ day: m.day, period: m.period, text: t });
      });
      out.push({ name, slots });
    }
    let title = '';
    for (let i = 0; i < r; i++) if (!title) title = str((rows[i] || [])[0]);
    return { sheet, title, kind: first === '교사' ? 'teacher' : 'class', periods: maxP, rows: out };
  }
  return undefined;
}

export function parseSchedule(sheets: { name: string; rows: Cell[][] }[]): ISchedule {
  const out: ISchedule = {};
  for (const s of sheets) {
    const g = parseGrid(s.name, s.rows);
    if (!g) continue;
    if (g.kind === 'teacher' && !out.teacher) out.teacher = g;
    if (g.kind === 'class' && !out.cls) out.cls = g;
  }
  return out;
}

/** 칸 글자 나누기 */
export interface ISlotParts {
  /** 교사 시간표: 강의실(209) */
  room?: string;
  /** 선택과목 블록(A~H) */
  block?: string;
  subject: string;
  /** 학급 시간표: 담당 교사 */
  teacher?: string;
}

/** 교사 시간표 칸: '209 화언', '304 E_화작' */
export function parseTeacherSlot(text: string): ISlotParts {
  const m = /^(\S+)\s+(.+)$/.exec(text);
  const room = m && /\d/.test(m[1]) ? m[1] : undefined;
  return { room, ...splitBlock(room ? m![2] : text) };
}

/** 학급 시간표 칸: '체육 김황섭', 'D_한탐 남은님', '자율' */
export function parseClassSlot(text: string): ISlotParts {
  const parts = text.split(' ');
  if (parts.length >= 2) {
    const teacher = parts.pop()!;
    return { teacher, ...splitBlock(parts.join(' ')) };
  }
  return splitBlock(text);
}

function splitBlock(s: string): { block?: string; subject: string } {
  const m = /^([A-H])_(.+)$/.exec(s);
  return m ? { block: m[1], subject: m[2] } : { subject: s };
}

/** '1학년 4반' → {grade:1, cls:4} */
export function parseClassName(name: string): { grade: number; cls: number } | undefined {
  const m = /(\d)\s*학년\s*(\d+)\s*반/.exec(name);
  return m ? { grade: Number(m[1]), cls: Number(m[2]) } : undefined;
}

/** 강의실 '209' → 2학년 9반 교실이면 반 이름 */
export function roomToClass(room: string | undefined, classNames: string[]): string | undefined {
  const m = /^([123])(\d{2})$/.exec(room || '');
  if (!m) return undefined;
  const name = `${m[1]}학년 ${Number(m[2])}반`;
  return classNames.indexOf(name) >= 0 ? name : undefined;
}

/** 오늘 요일(월=0 … 금=4, 주말이면 -1) */
export function todayIndex(d: Date = new Date()): number {
  const w = d.getDay();
  return w >= 1 && w <= 5 ? w - 1 : -1;
}

/** 빈 시간 찾기: 고른 선생님들의 요일·교시별 '수업 있는 사람' 목록 */
export function busyBySlot(grid: IScheduleGrid, names: string[]): { day: number; period: number; busy: string[] }[] {
  const rows = names.map((n) => grid.rows.find((r) => r.name === n)).filter((r): r is IScheduleRow => !!r);
  const out: { day: number; period: number; busy: string[] }[] = [];
  for (let d = 0; d < DAYS.length; d++) {
    for (let p = 1; p <= grid.periods; p++) {
      out.push({ day: d, period: p, busy: rows.filter((r) => r.slots.some((s) => s.day === d && s.period === p)).map((r) => r.name) });
    }
  }
  return out;
}

export interface IFreeTeacher {
  name: string;
  /** 그날 수업 수 */
  dayCount: number;
  /** 주당 수업 수 */
  weekCount: number;
  /** 바로 앞·뒤 교시에 수업이 있는지 */
  before: boolean;
  after: boolean;
}

/** 보강 가능한 선생님: 그 시간에 수업이 없는 선생님(주당 수업이 없는 분은 뺌), 그날 수업 적은 순 */
export function freeTeachers(grid: IScheduleGrid, day: number, period: number): IFreeTeacher[] {
  const has = (r: IScheduleRow, p: number): boolean => r.slots.some((s) => s.day === day && s.period === p);
  return grid.rows
    .filter((r) => r.slots.length > 0 && !has(r, period))
    .map((r) => ({
      name: r.name,
      dayCount: r.slots.filter((s) => s.day === day).length,
      weekCount: r.slots.length,
      before: period > 1 && has(r, period - 1),
      after: period < grid.periods && has(r, period + 1)
    }))
    .sort((a, b) => a.dayCount - b.dayCount || a.weekCount - b.weekCount || a.name.localeCompare(b.name, 'ko'));
}
