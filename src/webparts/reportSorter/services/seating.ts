/**
 * 우리 반 › 자리 배치의 규칙(화면·저장과 떨어진 계산만). 2026-12-25 사용자 요청(리로스쿨 자리 배치의 흐름을 본받음).
 *
 * 교실은 '줄 × 칸' 표다(1줄이 칠판 쪽). 통로는 줄·칸을 통째로 끄고, 한 자리만 비울 수도 있다.
 * 자리표에는 학번과 이름만 둔다(사진은 넣지 않고, 열 때 앱의 학생 사진에서 붙인다).
 */
import { isTestEnv } from './env';
import { INamedStudent, sameStudentName } from './studentName';

/**
 * 운영에 열었는가. false면 테스트 주소에서만 보인다(탭도 없음).
 * 선생님이 테스트 주소에서 써 보고 운영에 올리라고 하시면 true로 바꾼다
 */
export const SEATING_LIVE: boolean = true;
export const seatingOpen = (): boolean => SEATING_LIVE || isTestEnv();

export const SEAT_MAX_SIZE = 20;

export interface ISeatStudent {
  /** 학번(20103) */
  id: string;
  name: string;
}

export type SeatPhotoSize = 'none' | 'small' | 'large';
export type SeatNameMode = 'name' | 'id' | 'num';
export type SeatOrder = 'random' | 'id' | 'name';

export interface ISeatView {
  /** 교탁에서 본 모습(칠판이 아래로, 왼쪽·오른쪽도 뒤집힘) */
  flip: boolean;
  photo: SeatPhotoSize;
  name: SeatNameMode;
}

export interface ISeatPlan {
  key: string;
  year: number;
  grade: number;
  cls: number;
  title: string;
  /** YYYY-MM-DD */
  date: string;
  rows: number;
  cols: number;
  /** 통로로 쓰는 줄·칸(0부터) */
  offRows: number[];
  offCols: number[];
  /** 비운 자리('줄-칸', 0부터) */
  off: string[];
  /** 자리('줄-칸') → 학생 */
  seats: { [cell: string]: ISeatStudent };
  /** 미리 정한 학생의 학번(섞어도 그 자리) */
  pins: string[];
  view: ISeatView;
  /** 마지막으로 저장한 때(ISO) */
  savedAt?: string;
}

export const cellOf = (r: number, c: number): string => `${r}-${c}`;
export const cellAt = (cell: string): { r: number; c: number } => {
  const m = cell.split('-');
  return { r: Number(m[0]), c: Number(m[1]) };
};

const range = (n: number): number[] => Array.from({ length: Math.max(0, n) }, (_, i) => i);
const clampSize = (n: number): number => Math.max(1, Math.min(SEAT_MAX_SIZE, Math.round(n) || 1));

/** 통로로 끈 줄·칸 위인가 */
export const isAisle = (p: ISeatPlan, r: number, c: number): boolean => p.offRows.indexOf(r) >= 0 || p.offCols.indexOf(c) >= 0;
/** 학생이 앉을 수 있는 자리인가 */
export const isSeat = (p: ISeatPlan, r: number, c: number): boolean => r < p.rows && c < p.cols && !isAisle(p, r, c) && p.off.indexOf(cellOf(r, c)) < 0;

/** 앉을 수 있는 자리들: 가로로(줄마다) 또는 세로로(칸마다), 왼쪽부터 또는 오른쪽부터. 늘 칠판 쪽부터 */
export function seatCells(p: ISeatPlan, dir: 'row' | 'col' = 'row', from: 'left' | 'right' = 'left'): string[] {
  const cols = range(p.cols);
  if (from === 'right') cols.reverse();
  const out: string[] = [];
  if (dir === 'row') range(p.rows).forEach((r) => cols.forEach((c) => isSeat(p, r, c) && out.push(cellOf(r, c))));
  else cols.forEach((c) => range(p.rows).forEach((r) => isSeat(p, r, c) && out.push(cellOf(r, c))));
  return out;
}

export const newKey = (): string => `s${Date.now().toString(36)}${Math.random().toString(36).slice(2, 8)}`;

/** 처음 교실 모양: 두 명씩 세 줄(통로 둘), 학생이 다 앉을 만큼의 줄 */
export function newPlan(o: { year: number; grade: number; cls: number; date: string; count: number }, like?: ISeatPlan): ISeatPlan {
  const base = { key: newKey(), year: o.year, grade: o.grade, cls: o.cls, title: `${o.grade}학년 ${o.cls}반 자리표`, date: o.date, seats: {}, pins: [] };
  // 지난번 교실 모양 그대로(학생은 비움)
  if (like) return { ...base, rows: like.rows, cols: like.cols, offRows: like.offRows.slice(), offCols: like.offCols.slice(), off: like.off.slice(), view: { ...like.view } };
  return { ...base, rows: clampSize(Math.max(1, Math.ceil(o.count / 6))), cols: 8, offRows: [], offCols: [2, 5], off: [], view: { flip: false, photo: 'large', name: 'name' } };
}

/** 자리표를 본떠 새 자리표로(저장하면 따로 남는다) */
export const copyPlan = (p: ISeatPlan, date: string): ISeatPlan => ({ ...clonePlan(p), key: newKey(), date, savedAt: undefined });

export function clonePlan(p: ISeatPlan): ISeatPlan {
  const seats: ISeatPlan['seats'] = {};
  Object.keys(p.seats).forEach((k) => (seats[k] = { ...p.seats[k] }));
  return { ...p, offRows: p.offRows.slice(), offCols: p.offCols.slice(), off: p.off.slice(), pins: p.pins.slice(), seats, view: { ...p.view } };
}

/** 앉을 수 없게 된 자리의 학생을 자리에서 빼고, 자리에 없는 학생의 미리 정함도 푼다 */
function tidy(p: ISeatPlan): ISeatPlan {
  const seats: ISeatPlan['seats'] = {};
  Object.keys(p.seats).forEach((k) => {
    const { r, c } = cellAt(k);
    if (isSeat(p, r, c)) seats[k] = p.seats[k];
  });
  const ids = Object.keys(seats).map((k) => seats[k].id);
  return { ...p, seats, pins: p.pins.filter((id) => ids.indexOf(id) >= 0) };
}

/** 되돌리기: 자리·미리 정함·교실 모양만 앞의 것으로. 그사이 고친 제목·날짜·보기와 저장한 때는 그대로 둔다 */
export const undoSeats = (cur: ISeatPlan, last: ISeatPlan): ISeatPlan => ({ ...last, title: cur.title, date: cur.date, view: cur.view, savedAt: cur.savedAt });

/** 줄·칸 수 바꾸기(줄어든 곳의 통로·비움·학생은 사라짐) */
export function resizePlan(p: ISeatPlan, rows: number, cols: number): ISeatPlan {
  const R = clampSize(rows);
  const C = clampSize(cols);
  return tidy({
    ...p,
    rows: R,
    cols: C,
    offRows: p.offRows.filter((r) => r < R),
    offCols: p.offCols.filter((c) => c < C),
    off: p.off.filter((k) => cellAt(k).r < R && cellAt(k).c < C)
  });
}

const flipIn = <T>(list: T[], v: T): T[] => (list.indexOf(v) >= 0 ? list.filter((x) => x !== v) : list.concat([v]));

/** 줄·칸을 통로로 바꾸거나 되돌리기 */
export const toggleRow = (p: ISeatPlan, r: number): ISeatPlan => tidy({ ...p, offRows: flipIn(p.offRows, r) });
export const toggleCol = (p: ISeatPlan, c: number): ISeatPlan => tidy({ ...p, offCols: flipIn(p.offCols, c) });
/** 한 자리 비우기·되돌리기 */
export const toggleCell = (p: ISeatPlan, cell: string): ISeatPlan => tidy({ ...p, off: flipIn(p.off, cell) });

export const seatOfStudent = (p: ISeatPlan, id: string): string | undefined => Object.keys(p.seats).filter((k) => p.seats[k].id === id)[0];

/** 학생을 이 자리로 미리 정하기(이미 앉은 학생이면 옮기고, 이 자리에 있던 학생은 자리에서 나온다) */
export function pinStudent(p: ISeatPlan, cell: string, s: ISeatStudent): ISeatPlan {
  const { r, c } = cellAt(cell);
  if (!isSeat(p, r, c)) return p;
  const seats = { ...p.seats };
  const was = seatOfStudent(p, s.id);
  if (was) delete seats[was];
  seats[cell] = { id: s.id, name: s.name };
  return tidy({ ...p, seats, pins: p.pins.filter((x) => x !== s.id).concat([s.id]) });
}

/** 미리 정하기 풀기(자리에서 나온다) */
export function unpinStudent(p: ISeatPlan, id: string): ISeatPlan {
  const seats = { ...p.seats };
  const at = seatOfStudent(p, id);
  if (at) delete seats[at];
  return { ...p, seats, pins: p.pins.filter((x) => x !== id) };
}

/** 0 이상 1 미만(암호용 난수가 있으면 그것으로) */
export function secureRandom(): number {
  const c = typeof crypto !== 'undefined' ? crypto : undefined;
  if (c && c.getRandomValues) return c.getRandomValues(new Uint32Array(1))[0] / 4294967296;
  return Math.random();
}

/** 고르게 섞기(Fisher–Yates) */
export function shuffled<T>(list: T[], rnd: () => number = secureRandom): T[] {
  const a = list.slice();
  for (let i = a.length - 1; i > 0; i--) {
    const j = Math.floor(rnd() * (i + 1));
    const t = a[i];
    a[i] = a[j];
    a[j] = t;
  }
  return a;
}

const byId = (a: ISeatStudent, b: ISeatStudent): number => a.id.localeCompare(b.id);
const byName = (a: ISeatStudent, b: ISeatStudent): number => a.name.localeCompare(b.name, 'ko') || byId(a, b);

/** 자리가 모자란 수(0이면 모두 앉음) */
export const seatsShort = (p: ISeatPlan, count: number): number => Math.max(0, count - seatCells(p).length);

/**
 * 자리 채우기: 미리 정한 학생은 그대로 두고 나머지를 고른 차례로 앉힌다. 남는 자리는 맨 뒤에 빈자리로 남는다.
 * 자리가 모자라면 바꾸지 않는다(undefined)
 */
export function fillSeats(
  p: ISeatPlan,
  students: ISeatStudent[],
  o: { order: SeatOrder; dir: 'row' | 'col'; from: 'left' | 'right' },
  rnd: () => number = secureRandom
): ISeatPlan | undefined {
  if (seatsShort(p, students.length)) return undefined;
  const seats: ISeatPlan['seats'] = {};
  const pins: string[] = [];
  p.pins.forEach((id) => {
    const at = seatOfStudent(p, id);
    // 명단에서 빠진 학생은 미리 정했어도 앉히지 않는다
    const st = students.filter((s) => s.id === id)[0];
    if (!at || !st) return;
    seats[at] = { id: st.id, name: st.name };
    pins.push(id);
  });
  const rest = students.filter((s) => pins.indexOf(s.id) < 0).map((s) => ({ id: s.id, name: s.name }));
  const line = o.order === 'random' ? shuffled(rest, rnd) : rest.sort(o.order === 'id' ? byId : byName);
  seatCells(p, o.dir, o.from)
    .filter((k) => !seats[k])
    .slice(0, line.length)
    .forEach((k, i) => (seats[k] = line[i]));
  return { ...p, seats, pins };
}

/** 두 자리 바꾸기(한쪽이 빈자리면 옮기기). 미리 정한 학생도 손으로는 옮길 수 있고, 옮긴 자리에 그대로 있다 */
export function swapSeats(p: ISeatPlan, a: string, b: string): ISeatPlan {
  const ca = cellAt(a);
  const cb = cellAt(b);
  if (a === b || !isSeat(p, ca.r, ca.c) || !isSeat(p, cb.r, cb.c)) return p;
  const seats = { ...p.seats };
  const x = seats[a];
  const y = seats[b];
  if (y) seats[a] = y;
  else delete seats[a];
  if (x) seats[b] = x;
  else delete seats[b];
  return { ...p, seats };
}

type RosterStudent = ISeatStudent & INamedStudent;

/** 자리표와 지금 명단의 다른 점: gone = 자리표에는 있는데 명단에 없음(전출 등), added = 명단에는 있는데 자리가 없음(전입 등) */
export function rosterDiff(p: ISeatPlan, students: RosterStudent[]): { gone: ISeatStudent[]; added: ISeatStudent[] } {
  const seated = Object.keys(p.seats).map((k) => p.seats[k]);
  const same = (s: RosterStudent, x: ISeatStudent): boolean => s.id === x.id && sameStudentName(s, x.name);
  return {
    gone: seated.filter((x) => !students.some((s) => same(s, x))).sort(byId),
    added: students.filter((s) => !seated.some((x) => same(s, x))).map((s) => ({ id: s.id, name: s.name })).sort(byId)
  };
}

/** 명단에 맞추기: 빠진 학생 자리는 비우고, 자리가 없는 학생은 빈자리에 앞에서부터 앉힌다. left = 빈자리가 모자라 못 앉은 학생 */
export function matchRoster(p: ISeatPlan, students: RosterStudent[]): { plan: ISeatPlan; left: ISeatStudent[] } {
  const d = rosterDiff(p, students);
  const seats = { ...p.seats };
  Object.keys(seats).forEach((k) => {
    if (d.gone.indexOf(seats[k]) >= 0) delete seats[k];
  });
  const left = d.added.slice();
  seatCells(p).forEach((k) => {
    if (!seats[k] && left.length) seats[k] = left.shift()!;
  });
  return { plan: tidy({ ...p, seats }), left };
}

/** 자리에 보일 글 */
export function seatLabel(s: ISeatStudent, mode: SeatNameMode): { main: string; sub?: string } {
  if (mode === 'num') return { main: `${Number(s.id.slice(-2))}. ${s.name}` };
  return mode === 'id' ? { main: s.name, sub: s.id } : { main: s.name };
}

/** 보이는 차례(교탁에서 본 모습이면 거꾸로) */
export const shownRows = (p: ISeatPlan, flip: boolean): number[] => (flip ? range(p.rows).reverse() : range(p.rows));
export const shownCols = (p: ISeatPlan, flip: boolean): number[] => (flip ? range(p.cols).reverse() : range(p.cols));

const isNum = (v: unknown, lo: number, hi: number): v is number => typeof v === 'number' && Number.isInteger(v) && v >= lo && v <= hi;

/** 파일에서 읽은 자리표(모양이 깨진 것은 undefined) */
export function readPlan(x: unknown): ISeatPlan | undefined {
  const p = x as ISeatPlan;
  if (!p || typeof p !== 'object' || typeof p.key !== 'string' || !p.key) return undefined;
  if (!isNum(p.rows, 1, SEAT_MAX_SIZE) || !isNum(p.cols, 1, SEAT_MAX_SIZE) || !isNum(p.year, 2000, 2200) || !isNum(p.grade, 1, 9) || !isNum(p.cls, 1, 99)) return undefined;
  const nums = (l: unknown, max: number): number[] => (Array.isArray(l) ? l.filter((n) => isNum(n, 0, max - 1)) : []);
  const strs = (l: unknown): string[] => (Array.isArray(l) ? l.filter((s) => typeof s === 'string') : []);
  const seats: ISeatPlan['seats'] = {};
  const used: { [id: string]: boolean } = {};
  Object.keys(p.seats && typeof p.seats === 'object' ? p.seats : {}).forEach((k) => {
    const s = p.seats[k];
    if (!/^\d+-\d+$/.test(k) || !s || typeof s.id !== 'string' || typeof s.name !== 'string' || used[s.id]) return;
    used[s.id] = true;
    seats[k] = { id: s.id, name: s.name };
  });
  const v = (p.view || {}) as Partial<ISeatView>;
  return tidy({
    key: p.key,
    year: p.year,
    grade: p.grade,
    cls: p.cls,
    title: typeof p.title === 'string' ? p.title : '',
    date: typeof p.date === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(p.date) ? p.date : '',
    rows: p.rows,
    cols: p.cols,
    offRows: nums(p.offRows, p.rows),
    offCols: nums(p.offCols, p.cols),
    off: strs(p.off).filter((k) => /^\d+-\d+$/.test(k)),
    seats,
    pins: strs(p.pins),
    view: { flip: !!v.flip, photo: v.photo === 'none' || v.photo === 'small' ? v.photo : 'large', name: v.name === 'id' || v.name === 'num' ? v.name : 'name' },
    ...(typeof p.savedAt === 'string' ? { savedAt: p.savedAt } : {})
  });
}

/** 저장하지 않은 바뀜이 있는지 비교할 글(저장한 때는 뺌) */
export const planText = (p: ISeatPlan): string => {
  const seats = Object.keys(p.seats).sort().map((k) => `${k}:${p.seats[k].id}:${p.seats[k].name}`);
  return JSON.stringify([p.key, p.title, p.date, p.rows, p.cols, p.offRows.slice().sort(), p.offCols.slice().sort(), p.off.slice().sort(), seats, p.pins.slice().sort(), p.view]);
};

/** '2027. 3. 2.' */
export const dateText = (d: string): string => {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(d);
  return m ? `${m[1]}. ${Number(m[2])}. ${Number(m[3])}.` : '';
};
