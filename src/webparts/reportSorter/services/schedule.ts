import { isSubjectWord } from './subjects';
/**
 * 시간표 확인: 선생님 통합 자료의 교사 시간표·학급 시간표 격자를 읽는다.
 * 격자 모양: 머리글 두 줄(요일 '월'…'금' 병합 칸 + '1교시'…'7교시'), 그 아래 한 줄 = 교사 또는 학급.
 * 토요일 열이 있고 수업이 들어 있으면 6일로 읽는다(grid.days). 0교시 칸은 읽지 않는다.
 */

/** 월~금(다른 기능은 이 5일을 쓴다) */
export const DAYS = ['월', '화', '수', '목', '금'];
/** 시간표 격자가 쓸 수 있는 요일(토요일 포함) */
export const ALL_DAYS = ['월', '화', '수', '목', '금', '토'];

export interface ISlot {
  day: number;
  period: number;
  /** 칸 글자(줄바꿈은 공백으로 합침) */
  text: string;
  /** 칸에 줄이 여러 개였으면 줄마다(예: '209 화언', '304 문학') */
  lines?: string[];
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
  /** 요일 수(5 = 월~금, 6 = 토요일까지). 없으면 5 */
  days?: number;
  rows: IScheduleRow[];
}

export interface ISchedule {
  teacher?: IScheduleGrid;
  cls?: IScheduleGrid;
  /** 같은 종류 격자가 있는데 쓰지 않은 시트(앞 시트를 씀) */
  skipped?: string[];
}

type Cell = string | number | undefined | null;

function str(v: Cell): string {
  return v === undefined || v === null ? '' : String(v).replace(/\s+/g, ' ').trim();
}
/** 칸 글자를 줄 단위로(빈 줄 제외) */
function lines(v: Cell): string[] {
  if (v === undefined || v === null) return [];
  return String(v)
    .split(/\r?\n/)
    .map((x) => x.replace(/\s+/g, ' ').trim())
    .filter((x) => !!x);
}

/** '-', '공강', '·' 같은 빈 칸 표시 */
export function isEmptyMark(t: string): boolean {
  return /^[-–—·.\s]*$/.test(t) || /^(공강|없음)$/.test(t.replace(/\s/g, ''));
}

const HEAD_RE = /^(교사|학급)/;
const DAY_RE = /^([월화수목금토])(요일)?$/;
/** 격자 끝 표시(첫 칸) */
const END_RE = /^(합계|총계|계|비고)$/;

/** 수업 칸이 없는 줄을 선생님으로 볼지: 한글 2~5자(괄호 과목 허용 '김철수(국어)'). 숫자·띄어쓴 글·6자 이상·부서 이름은 아님 */
const PERSON_RE = /^[가-힣]{2,5}(\([가-힣A-Za-z·,\s]{1,10}\))?$/;
const NOT_PERSON_RE = /(과|부|팀|학년|학기|담당|작성|안내)$/;
/** 부서·직위·장소 낱말: '행정실'·'교무실'·'교장'·'부장'(…실/…장) 등(3회차 C8) */
const PLACE_RE = /(실|장)$/;
const NOT_PERSON_WORDS = ['교감', '행정', '교무', '학생', '상담', '보건', '사서', '영양', '강사', '원어민', '기간제', '교사', '담임', '비담임', '전담'];
/** 흔한 성씨(3자 이름이 '부·과·팀'으로 끝나도 교사로 볼 때: '김영부') */
const SURNAMES =
  '김이박최정강조윤장임한오서신권황안송전홍유고문양손배백허남심노하곽성차주우구민류나진지엄채원천방공현함변염여추도소석선설마길연위표명기반왕금옥육인맹제모탁국어은편용예경봉';
/** 부서 이름의 앞 두 자('정보부'·'진로부'·'연구부'): 성씨로 시작해도 교사가 아니다 */
const DEPT_STEMS = ['교무', '연구', '학생', '진로', '행정', '상담', '기획', '안전', '환경', '인성', '학년', '방송', '홍보', '복지', '보건', '생활', '교육', '교과', '인문', '자연', '예체', '특수', '혁신', '방과', '교학', '학적', '평가', '진학', '정보', '과학', '체육', '예술', '창체', '도서', '음악', '미술', '시청', '전산', '회의', '실험', '준비', '급식', '당직', '컴퓨', '어학', '체력', '교장', '교감', '부장'];
export function personRow(name: string): boolean {
  const t = name.trim();
  if (!PERSON_RE.test(t)) return false;
  const base = t.replace(/\(.*\)$/, '');
  if (isSubjectWord(base) || NOT_PERSON_WORDS.indexOf(base) >= 0) return false;
  if (!NOT_PERSON_RE.test(base) && !PLACE_RE.test(base)) return true;
  // '김영부'·'김은실'처럼 흔한 성씨로 시작하는 3자 이름은 '부·과·팀·실·장'으로 끝나도 교사(부서·장소 이름 앞 두 자·과목 이름이면 아님)
  const stem = base.slice(0, 2);
  return base.length === 3 && SURNAMES.indexOf(base.charAt(0)) >= 0 && DEPT_STEMS.indexOf(stem) < 0 && !isSubjectWord(stem);
}

/** 요일 수(격자에 없으면 5) */
export function dayCount(grid: IScheduleGrid | undefined): number {
  return grid && grid.days ? grid.days : 5;
}
export function dayNames(grid: IScheduleGrid | undefined): string[] {
  return ALL_DAYS.slice(0, dayCount(grid));
}

/** 한 시트에서 격자를 찾는다. 없으면 undefined */
export function parseGrid(sheet: string, rows: Cell[][]): IScheduleGrid | undefined {
  for (let r = 0; r < Math.min(rows.length - 1, 30); r++) {
    const head = rows[r] || [];
    const first = str(head[0]);
    const hm = HEAD_RE.exec(first);
    if (!hm) continue;
    if (!head.some((c) => DAY_RE.test(str(c)))) continue;
    // 교시 줄: 바로 아래(사이에 빈 줄이 있어도 3줄까지)
    let subAt = -1;
    for (let k = r + 1; k <= Math.min(r + 3, rows.length - 1); k++) {
      if ((rows[k] || []).some((c) => /^\d+\s*교시/.test(str(c)))) {
        subAt = k;
        break;
      }
    }
    if (subAt < 0) continue;
    const sub = rows[subAt] || [];
    // 열 → (요일, 교시)
    const map: { col: number; day: number; period: number }[] = [];
    let day = -1;
    let maxP = 0;
    for (let c = 1; c < Math.max(head.length, sub.length); c++) {
      const h = str(head[c]);
      const dm = DAY_RE.exec(h);
      if (dm) day = ALL_DAYS.indexOf(dm[1]);
      else if (h) day = -1; // 모르는 머리글(예: '일', '비고') 열은 건너뜀
      const m = /^(\d+)\s*교시/.exec(str(sub[c]));
      if (day >= 0 && m) {
        const p = Number(m[1]);
        if (p < 1) continue; // 0교시(조회 등)는 수업으로 세지 않음
        map.push({ col: c, day, period: p });
        if (p > maxP) maxP = p;
      }
    }
    if (!map.length) continue;
    const out: IScheduleRow[] = [];
    /** 수업 칸이 없는 이름 줄(수업 없는 선생님). 뒤에 수업 있는 줄이 오면 넣고, 격자 끝에서는 빈 줄로 떨어진 것만 뺀다 */
    let pending: { row: IScheduleRow; afterGap: boolean }[] = [];
    let gap = false;
    for (let i = subAt + 1; i < rows.length; i++) {
      const row = rows[i] || [];
      const name = str(row[0]);
      if (!name) {
        gap = true;
        continue; // 빈 줄(부서 구분 등)은 건너뛰고 계속 읽기
      }
      if (END_RE.test(name.replace(/\s/g, ''))) break;
      // 같은 시트 아래에 다른 격자가 이어지면 거기서 끝
      if (HEAD_RE.test(name) && row.some((c) => DAY_RE.test(str(c)))) break;
      const slots: ISlot[] = [];
      map.forEach((m) => {
        const ls = lines(row[m.col]).filter((x) => !isEmptyMark(x));
        if (!ls.length) return;
        const slot: ISlot = { day: m.day, period: m.period, text: ls.join(' ') };
        if (ls.length > 1) slot.lines = ls;
        slots.push(slot);
      });
      // 교시 칸이 하나도 없는 줄: 사람 이름 모양이면 수업 없는 선생님(교감·상담·휴직 등)으로 넣고,
      // '국어과'·'작성 홍길동'·'2학기'·※ 안내 같은 글자 줄은 넣지 않는다(2회차 C11)
      if (!slots.length) {
        if (personRow(name)) pending.push({ row: { name, slots }, afterGap: gap });
        continue;
      }
      out.push(...pending.map((p) => p.row), { name, slots });
      pending = [];
      gap = false;
    }
    // 마지막 수업 줄 뒤의 이름 줄은 빈 줄 없이 이어질 때만(격자 아래 서명·메모는 뺀다)
    out.push(...pending.filter((p) => !p.afterGap).map((p) => p.row));
    const sat = out.some((x) => x.slots.some((s) => s.day === 5));
    if (!sat) out.forEach((x) => (x.slots = x.slots.filter((s) => s.day < 5)));
    let title = '';
    for (let i = 0; i < r; i++) if (!title) title = str((rows[i] || [])[0]);
    return { sheet, title, kind: hm[1] === '교사' ? 'teacher' : 'class', periods: maxP, days: sat ? 6 : 5, rows: out };
  }
  return undefined;
}

/** 보이는 시트를 먼저 읽고, 숨긴 시트(지난 학기 시간표 등)는 보이는 시트에 그 종류의 격자가 없을 때만 쓴다(R5F-3) */
export function parseSchedule(sheets: { name: string; rows: Cell[][]; hidden?: boolean }[]): ISchedule {
  const out: ISchedule = {};
  const skipped: string[] = [];
  for (const s of sheets.filter((x) => !x.hidden).concat(sheets.filter((x) => !!x.hidden))) {
    const g = parseGrid(s.name, s.rows);
    if (!g) continue;
    if (g.kind === 'teacher') {
      if (!out.teacher) out.teacher = g;
      else if (!s.hidden) skipped.push(s.name);
    }
    if (g.kind === 'class') {
      if (!out.cls) out.cls = g;
      else if (!s.hidden) skipped.push(s.name);
    }
  }
  if (skipped.length) out.skipped = skipped;
  return out;
}

/** 칸 글자를 수업 하나씩(줄이 여러 개면 줄마다) */
export function slotTexts(s: ISlot): string[] {
  return s.lines && s.lines.length ? s.lines : [s.text];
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

/** 교사 시간표 칸: '209 화언', '304 E_화작', '물리실 A_역학'(줄이 여러 개면 첫 줄). 묶음 글자가 있으면 그 앞은 모두 강의실 */
export function parseTeacherSlot(text: string): ISlotParts {
  const t = (text.split(/\r?\n/).filter((x) => x.trim())[0] || '').replace(/\s+/g, ' ').trim();
  const b = /^(.+?) ([A-H](?:[/·,][A-H])*_.+)$/.exec(t);
  if (b) return { room: b[1], ...splitBlock(b[2]) };
  const m = /^(\S+)\s+(.+)$/.exec(t);
  const room = m && /\d/.test(m[1]) ? m[1] : undefined;
  return { room, ...splitBlock(room ? m![2] : t) };
}

/** 교사가 아닌 낱말(학급 칸 끝에 와도 교사로 보지 않음) */
const NOT_TEACHER = ['활동', '시간', '자율', '동아리', '봉사', '진로', '창체', '조회', '종례', '자습', '체험', '탐구', '수업', '행사', '학급'];

/**
 * 학급 시간표 칸: '체육 김아상', 'D_한탐 남차상', '자율', 'E_화작 홍 길동'
 * @param teacherNames 교사 시간표의 이름 목록(있으면 이 목록과 맞는 끝 낱말만 교사로)
 */
export function parseClassSlot(text: string, teacherNames?: string[]): ISlotParts {
  const parts = text.replace(/\s+/g, ' ').trim().split(' ');
  if (parts.length < 2) return splitBlock(parts[0] || '');
  const norm = (x: string): string => x.replace(/\s/g, '');
  const known = teacherNames && teacherNames.length ? teacherNames.map(norm) : undefined;
  const take = (n: number): ISlotParts => ({ teacher: parts.slice(-n).join(' '), ...splitBlock(parts.slice(0, -n).join(' ')) });
  if (known) {
    // 끝 두 낱말('홍 길동') → 끝 한 낱말 순서로 명단과 맞춰 본다
    if (parts.length >= 3 && known.indexOf(norm(parts.slice(-2).join(''))) >= 0) return take(2);
    if (known.indexOf(norm(parts[parts.length - 1])) >= 0) return take(1);
  }
  const last = parts[parts.length - 1];
  if (NOT_TEACHER.indexOf(last) >= 0) return splitBlock(parts.join(' '));
  // '홍 길동'처럼 성(한 글자)과 이름을 띄어 쓴 경우
  if (parts.length >= 3 && /^[가-힣]$/.test(parts[parts.length - 2]) && /^[가-힣]{1,3}$/.test(last)) return take(2);
  return take(1);
}

function splitBlock(s: string): { block?: string; subject: string } {
  const m = /^([A-H](?:[/·,][A-H])*)_(.+)$/.exec(s);
  return m ? { block: m[1], subject: m[2] } : { subject: s };
}

/** 'A/B' 같은 합반 블록 → ['A', 'B'] */
export function blockList(block: string | undefined): string[] {
  return block ? block.split(/[/·,]/).filter((x) => !!x) : [];
}

/** '1학년 4반'·'1-4' → {grade:1, cls:4} */
export function parseClassName(name: string): { grade: number; cls: number } | undefined {
  const m = /(\d)\s*학년\s*(\d+)\s*반/.exec(name) || /^\s*(\d)\s*-\s*(\d{1,2})\s*(반)?\s*$/.exec(name);
  return m ? { grade: Number(m[1]), cls: Number(m[2]) } : undefined;
}

/** 강의실 '209' → 2학년 9반 교실이면 반 이름 */
export function roomToClass(room: string | undefined, classNames: string[]): string | undefined {
  const m = /^([123])(\d{2})$/.exec(room || '');
  if (!m) return undefined;
  const g = Number(m[1]);
  const c = Number(m[2]);
  return classNames.find((n) => {
    const x = parseClassName(n);
    return !!x && x.grade === g && x.cls === c;
  });
}

/** 오늘 요일(월=0 … 금=4, 주말이면 -1). days가 6이면 토요일=5 */
export function todayIndex(d: Date = new Date(), days: number = 5): number {
  const w = d.getDay();
  return w >= 1 && w <= Math.min(days, 6) ? w - 1 : -1;
}

/** 빈 시간 찾기: 고른 선생님들의 요일·교시별 '수업 있는 사람' 목록 */
export function busyBySlot(grid: IScheduleGrid, names: string[]): { day: number; period: number; busy: string[] }[] {
  const rows = names.map((n) => grid.rows.find((r) => r.name === n)).filter((r): r is IScheduleRow => !!r);
  const out: { day: number; period: number; busy: string[] }[] = [];
  for (let d = 0; d < dayCount(grid); d++) {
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

/** 요일·교시가 이 시간표 안인지(W-33). 벗어나면 그 까닭(한국어), 맞으면 undefined */
export function slotError(grid: IScheduleGrid, day: number, period: number): string | undefined {
  const days = dayCount(grid);
  if (!Number.isInteger(day) || day < 0 || day >= days) return `요일 번호(day)는 0(월)부터 ${days - 1}(${ALL_DAYS[days - 1]})까지입니다.`;
  if (!Number.isInteger(period) || period < 1 || period > grid.periods) return `교시(period)는 1부터 ${grid.periods}까지입니다.`;
  return undefined;
}

/**
 * 보강 가능한 선생님: 그 시간에 수업이 없는 선생님(주당 수업이 없는 분은 뺌), 그날 수업 적은 순.
 * 시간표에 없는 요일·교시면 '모두 비어 있음' 대신 오류(status 400)를 던진다(W-33).
 */
export function freeTeachers(grid: IScheduleGrid, day: number, period: number): IFreeTeacher[] {
  const bad = slotError(grid, day, period);
  if (bad) throw Object.assign(new Error(bad), { status: 400 });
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
