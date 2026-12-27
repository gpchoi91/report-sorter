import { DAYS, ISchedule, blockList, dayCount, parseClassName, parseClassSlot, parseTeacherSlot, slotTexts } from './schedule';
import { findSameName, homonymBases } from './names';

/**
 * 시간표 짜기(관리자와 담당자만, 사용자 요청 2026-12-25): 선생님별 시수와 조건으로 새 학기 시간표 초안을 만든다.
 * 이 파일은 자료 모양과 계산만(화면·저장·풀이는 따로). 지금 쓰는 시간표(선생님 통합 자료)는 읽기만 하고 바꾸지 않는다.
 */

/** 한 선생님이 맡은 수업 한 줄. 반 수업(cls)이거나 선택과목 묶음 수업(blk)이거나 둘 중 하나 */
export interface ITtJob {
  id: string;
  /** 선생님 */
  t: string;
  /** 과목(시간표에 쓰는 짧은 이름) */
  sub: string;
  g: number;
  /** 반 수업: 맡은 반 */
  cls: number[];
  /** 묶음 수업: 맡은 묶음('A', 'C') */
  blk: string[];
  /** 한 반(한 묶음)에 일주일 몇 시간 */
  h: number;
  /** 두 시간 이어서 하는 것이 일주일에 몇 번인지(한 반마다). 나머지 시간은 다른 날 한 시간씩 */
  pair?: number;
  /** 합반: 맡은 반을 모두 한꺼번에 가르친다(같은 시간에 한 번, 시수도 한 번) */
  join?: boolean;
  /** 묶음마다 강의실 */
  rooms?: { [blk: string]: string };
  /** 묶음 시간 가운데 몇 번째 시간인지(한 수업을 두 분이 나눠 맡을 때만). 없으면 처음부터 h번 */
  parts?: { [blk: string]: number[] };
}

/** 시간이 정해진 수업(자율·동아리): 그 학년 모든 반이 그 시간에 */
export interface ITtFixed {
  name: string;
  day: number;
  period: number;
  grades: number[];
}

/** 함께 쓰는 곳(체육관·과학실): 이 과목들은 같은 시간에 max개 반까지 */
export interface ITtRoom {
  name: string;
  subs: string[];
  max: number;
}

/** 과목이 피할 시간: 이 학년의 이 반 수업은 이 칸들에 넣지 않는다(체육은 1교시 말고, 음악은 오전에만) */
export interface ITtAvoid {
  g: number;
  sub: string;
  slots: string[];
}

export interface ITtRules {
  /** 한 반에 같은 과목은 하루 한 번만 */
  once: boolean;
  /** 한 분이 하루에 많아도 몇 시간 */
  maxDay: number;
  /** 쉬지 않고 이어서 많아도 몇 시간 */
  maxRun: number;
  /** 1교시와 마지막 교시를 고르게 */
  even: boolean;
}

export interface ITtDraft {
  v: 1;
  /** 학년마다 반 수: {1: 10, 2: 10, 3: 10} */
  classes: { [g: number]: number };
  /** 월~금 교시 수 */
  periods: number[];
  /** 점심이 몇 교시 뒤인지(이어서 하는 수업은 점심을 사이에 두지 않는다) */
  lunch: number;
  jobs: ITtJob[];
  /** 명단에서 고르거나 적어 둔 선생님(아직 수업이 없어도 표에 남는다) */
  names?: string[];
  /** 선생님 → 수업을 못 하는 칸('요일-교시') */
  no: { [t: string]: string[] };
  fixed: ITtFixed[];
  rooms: ITtRoom[];
  avoid?: ITtAvoid[];
  rules: ITtRules;
  plan?: ITtPlan;
}

/** 못 넣은 수업 */
export interface ITtMiss {
  job: string;
  c: number;
  n: number;
}

/** 짠 결과 */
export interface ITtPlan {
  /** 짤 때의 시수·조건 지문. 지금과 다르면 '다시 짜야 함' */
  sum: string;
  at: string;
  /** '2A' → 묶음 칸들 */
  blocks: { [gb: string]: string[] };
  /** '1-3' → 칸 → 수업 id */
  cells: { [cls: string]: { [slot: string]: string } };
  miss: ITtMiss[];
  /** 짠 뒤 손으로 바꾼 횟수 */
  edited?: number;
}

export const slotKey = (d: number, p: number): string => `${d}-${p}`;
export function slotOf(k: string): { d: number; p: number } {
  const [d, p] = k.split('-').map(Number);
  return { d, p };
}
export const slotName = (k: string): string => `${DAYS[slotOf(k).d]} ${slotOf(k).p}교시`;
export const clsKey = (g: number, c: number): string => `${g}-${c}`;
export const clsName = (g: number, c: number): string => `${g}학년 ${c}반`;
/** 반 교실 번호: 1학년 3반 → 103 */
export const roomNo = (g: number, c: number): string => `${g}${c < 10 ? '0' : ''}${c}`;
export const gradesOf = (d: ITtDraft): number[] => Object.keys(d.classes).map(Number).filter((g) => d.classes[g] > 0).sort();
export const isBlk = (j: ITtJob): boolean => j.blk.length > 0;
/** 합반인가(두 반부터) */
export const isJoin = (j: ITtJob): boolean => !!j.join && !isBlk(j) && j.cls.length > 1;
export const unitsOf = (j: ITtJob): number => (isBlk(j) ? j.blk.length : isJoin(j) ? 1 : j.cls.length);
/** 일주일에 이어서 하는 횟수(시수보다 많게 적혀 있으면 줄여 본다) */
export const pairsOf = (j: ITtJob): number => Math.max(0, Math.min(j.pair || 0, Math.floor(j.h / 2), 5));
export const hoursOfJob = (j: ITtJob): number => j.h * unitsOf(j);

export const DEFAULT_RULES: ITtRules = { once: true, maxDay: 5, maxRun: 3, even: true };
export function emptyDraft(): ITtDraft {
  return { v: 1, classes: { 1: 10, 2: 10, 3: 10 }, periods: [7, 7, 6, 7, 5], lunch: 4, jobs: [], no: {}, fixed: [], rooms: [], rules: { ...DEFAULT_RULES } };
}
/** 아무것도 안 넣은 처음 모습인가(비울 것이 없음) */
export function isBlank(d: ITtDraft): boolean {
  const e = emptyDraft();
  const set = (x: ITtDraft): string => JSON.stringify([x.classes, x.periods, x.lunch, x.rules.once, x.rules.maxDay, x.rules.maxRun, x.rules.even]);
  return !staffOf(d).length && !d.plan && !d.fixed.length && !d.rooms.length && !(d.avoid || []).length && !Object.keys(d.no).some((t) => d.no[t].length > 0) && set(d) === set(e);
}

let seq = 0;
export const newJobId = (): string => `j${Date.now().toString(36)}${(seq++).toString(36)}`;

/** 모든 칸(월 1교시부터) */
export function allSlots(d: ITtDraft): string[] {
  const out: string[] = [];
  d.periods.forEach((n, q) => {
    for (let p = 1; p <= n; p++) out.push(slotKey(q, p));
  });
  return out;
}
/** 이 교시와 다음 교시를 이어서 쓸 수 있는가(그날 다음 교시가 있고, 사이에 점심이 없음) */
export const canPair = (d: ITtDraft, day: number, p: number): boolean => p >= 1 && p < d.periods[day] && p !== d.lunch;
/** 하루의 수업을 앞에서부터 묶어 센다: 이어서 하는 수업 두 시간은 한 번으로. jobAt은 paired=이어서 하기로 한 수업인지 */
function daySessions(d: ITtDraft, day: number, at: (p: number) => { key: string; paired: boolean } | undefined): { key: string; p: number; n: 1 | 2 }[] {
  const out: { key: string; p: number; n: 1 | 2 }[] = [];
  for (let p = 1; p <= d.periods[day]; p++) {
    const x = at(p);
    if (!x) continue;
    const y = x.paired && canPair(d, day, p) ? at(p + 1) : undefined;
    const two = !!y && y.key === x.key;
    out.push({ key: x.key, p, n: two ? 2 : 1 });
    if (two) p++;
  }
  return out;
}
export function fixedAt(d: ITtDraft, g: number, slot: string): ITtFixed | undefined {
  return d.fixed.find((f) => f.grades.indexOf(g) >= 0 && slotKey(f.day, f.period) === slot);
}
/** 그 학년이 수업을 넣을 수 있는 칸(정해진 수업을 뺀 칸) */
export const openSlots = (d: ITtDraft, g: number): string[] => allSlots(d).filter((s) => !fixedAt(d, g, s));

/** 이 수업이 피할 칸들 */
export const avoidOf = (d: ITtDraft, j: Pick<ITtJob, 'g' | 'sub'>): string[] => (d.avoid || []).filter((a) => a.g === j.g && a.sub === j.sub).reduce((l: string[], a) => l.concat(a.slots), []);

export function teachersOf(d: ITtDraft): string[] {
  const seen: { [t: string]: boolean } = {};
  d.jobs.forEach((j) => (seen[j.t] = true));
  return Object.keys(seen).sort((a, b) => a.localeCompare(b, 'ko'));
}
/** 이름만 넣어 두고 아직 수업이 없는 분 */
export const idleOf = (d: ITtDraft): string[] => (d.names || []).filter((t, i, l) => l.indexOf(t) === i && !d.jobs.some((j) => j.t === t));
/** 수업이 있는 분에 아직 수업을 안 넣은 분까지 */
export function staffOf(d: ITtDraft): string[] {
  const have = teachersOf(d);
  const more = idleOf(d);
  return more.length ? have.concat(more).sort((a, b) => a.localeCompare(b, 'ko')) : have;
}
export const jobsOf = (d: ITtDraft, t: string): ITtJob[] => d.jobs.filter((j) => j.t === t);
export const teacherHours = (d: ITtDraft, t: string): number => jobsOf(d, t).reduce((a, j) => a + hoursOfJob(j), 0);

/** 학년의 묶음마다 일주일 시간(그 묶음 수업 가운데 가장 긴 것) */
export function blocksOf(d: ITtDraft, g: number): { b: string; h: number; n: number; pair: number }[] {
  const by: { [b: string]: { h: number; n: number; pair: number } } = {};
  d.jobs.forEach((j) => {
    if (j.g !== g) return;
    j.blk.forEach((b) => {
      const x = (by[b] = by[b] || { h: 0, n: 0, pair: 0 });
      const parts = j.parts && j.parts[b];
      x.h = Math.max(x.h, parts && parts.length ? Math.max(...parts) + 1 : j.h);
      // 묶음은 함께 움직이므로 한 과목이라도 이어서 하면 그 묶음이 모두 이어진다
      x.pair = Math.max(x.pair, pairsOf(j));
      x.n++;
    });
  });
  return Object.keys(by).sort().map((b) => ({ b, ...by[b] }));
}

/** 묶음 하나가 하루에 몇 번까지 */
export const blockPerDay = (d: ITtDraft, x: { h: number; pair: number }): number => Math.max(1, Math.ceil((x.h - x.pair) / (d.periods.filter((n) => n > 0).length || 1)));

export interface IClassLoad {
  g: number;
  c: number;
  /** 반 수업 + 묶음 + 정해진 수업 */
  have: number;
  /** 일주일 칸 */
  need: number;
}
/** 반마다 시간이 맞는지 */
export function classLoads(d: ITtDraft): IClassLoad[] {
  const all = allSlots(d);
  const out: IClassLoad[] = [];
  gradesOf(d).forEach((g) => {
    const base = blocksOf(d, g).reduce((a, x) => a + x.h, 0) + all.filter((s) => !!fixedAt(d, g, s)).length;
    for (let c = 1; c <= d.classes[g]; c++) {
      const own = d.jobs.reduce((a, j) => a + (j.g === g && j.cls.indexOf(c) >= 0 ? j.h : 0), 0);
      out.push({ g, c, have: base + own, need: all.length });
    }
  });
  return out;
}

/** 선생님이 수업할 수 있는 칸 수(못 하는 시간, 하루 최대를 뺌) */
function roomFor(d: ITtDraft, t: string, open: string[]): number {
  const no = d.no[t] || [];
  return d.periods.reduce((a, _, q) => a + Math.min(d.rules.maxDay, open.filter((s) => slotOf(s).d === q && no.indexOf(s) < 0).length), 0);
}

export interface ITtProblem {
  /** 이대로는 짤 수 없음(먼저 고쳐야 함) */
  stop: boolean;
  text: string;
  t?: string;
}
/** 짜기 전에 셈으로 알 수 있는 문제: 아무리 짜도 다 들어갈 수 없는 것 */
export function precheck(d: ITtDraft): ITtProblem[] {
  const out: ITtProblem[] = [];
  if (!d.jobs.length) return [{ stop: true, text: '맡은 수업이 없습니다. 1. 시수에서 먼저 채워 주세요.' }];
  const all = allSlots(d);
  d.jobs.forEach((j) => {
    if (!j.sub) out.push({ stop: true, t: j.t, text: `${j.t} 선생님: 과목 이름이 빈 수업이 있습니다.` });
    else if (!j.cls.length && !j.blk.length) out.push({ stop: false, t: j.t, text: `${j.t} 선생님: ${j.g}학년 ${j.sub} 수업은 반이나 묶음을 고르지 않아 넣지 않습니다.` });
  });
  // 한 묶음은 모두 같은 시간이라, 한 선생님이 같은 묶음에 두 줄이면(시간을 나눠 맡은 것이 아니면) 늘 겹친다
  const inBlk: { [k: string]: ITtJob[] } = {};
  d.jobs.forEach((j) => j.blk.forEach((b) => (inBlk[`${j.t}|${j.g}|${b}`] = inBlk[`${j.t}|${j.g}|${b}`] || []).push(j)));
  Object.keys(inBlk).forEach((k) => {
    const [t, g, b] = k.split('|');
    const seen: { [i: number]: boolean } = {};
    const twice = inBlk[k].some((j) => ((j.parts && j.parts[b]) || Array.from({ length: j.h }, (_, i) => i)).filter((i) => seen[i] || !(seen[i] = true)).length > 0);
    if (twice) out.push({ stop: false, t, text: `${t} 선생님: ${g}학년 ${b} 묶음에 수업이 ${inBlk[k].length}줄(${inBlk[k].map((j) => j.sub).join(', ')}) 있어 같은 시간에 겹칩니다. 다시 짜도 풀리지 않으니 한 줄로 합치거나 묶음을 바꿔 주세요.` });
  });
  gradesOf(d).forEach((g) => {
    const need = blocksOf(d, g).reduce((a, x) => a + x.h, 0);
    const open = openSlots(d, g).length;
    if (need > open) out.push({ stop: true, text: `${g}학년 선택과목 묶음이 모두 ${need}시간인데 넣을 수 있는 칸은 ${open}칸입니다.` });
  });
  const over = classLoads(d).filter((x) => x.have > x.need);
  if (over.length)
    out.push({ stop: false, text: `${over.slice(0, 4).map((x) => clsName(x.g, x.c)).join(', ')}${over.length > 4 ? ` 등 ${over.length}개 반` : ''}은 수업이 일주일 ${all.length}칸보다 많아 남는 수업이 못 들어갑니다.` });
  teachersOf(d).forEach((t) => {
    const why = teacherShort(d, t);
    if (why) out.push({ stop: false, t, text: `${t} 선생님: ${why}` });
  });
  return out;
}

/** 이 선생님의 시수가 넣을 수 있는 칸보다 많으면 그 까닭 */
export function teacherShort(d: ITtDraft, t: string): string | undefined {
  const js = jobsOf(d, t);
  const h = js.reduce((a, j) => a + hoursOfJob(j), 0);
  const room = roomFor(d, t, allSlots(d));
  const pairs = js.reduce((a, j) => a + pairsOf(j) * unitsOf(j), 0);
  if (pairs) {
    if (d.rules.maxRun < 2 || d.rules.maxDay < 2) return `이어서 하는 수업이 있는데 '쉬지 않고 많아도'나 '하루에 많아도'가 1시간입니다. 2시간부터 이어서 할 수 있습니다.`;
    const no = d.no[t] || [];
    let can = 0;
    d.periods.forEach((n, q) => {
      let day = 0;
      for (let p = 1; p < n; p++)
        if (canPair(d, q, p) && no.indexOf(slotKey(q, p)) < 0 && no.indexOf(slotKey(q, p + 1)) < 0) {
          day++;
          p++;
        }
      can += Math.min(day, Math.floor(d.rules.maxDay / 2));
    });
    if (pairs > can) return `이어서 하는 수업이 일주일에 ${pairs}번인데 이어서 할 수 있는 자리는 ${can}번뿐입니다. 못 하는 시간을 풀거나 '이어서' 횟수를 줄여 주세요.`;
  }
  if (h > room) return `맡은 수업이 ${h}시간인데 수업할 수 있는 시간은 ${room}칸입니다. 못 하는 시간이나 하루 최대를 풀거나 시수를 줄여 주세요.`;
  for (const g of gradesOf(d)) {
    const own = js.filter((j) => j.g === g && !isBlk(j)).reduce((a, j) => a + hoursOfJob(j), 0);
    if (!own) continue;
    const blk = blocksOf(d, g).reduce((a, x) => a + x.h, 0);
    const free = openSlots(d, g).length - blk;
    if (blk && own > free) return `${g}학년 반 수업만 ${own}시간인데, ${g}학년에서 선택과목이 아닌 시간은 ${free}칸뿐입니다. 한 반을 다른 분께 넘기면 들어갑니다.`;
  }
  return undefined;
}

// ---------------------------------------------------------------- 결과 보기

/** 선생님·칸마다 수업. 겹치면 둘 이상 */
export interface ITtSeat {
  job: ITtJob;
  /** 반 수업이면 반(합반이면 첫 반) */
  c?: number;
  /** 합반이면 함께 하는 반 모두 */
  cs?: number[];
  b?: string;
}
export const jobMap = (d: ITtDraft): { [id: string]: ITtJob } => {
  const m: { [id: string]: ITtJob } = {};
  d.jobs.forEach((j) => (m[j.id] = j));
  return m;
};
const bySlot = (a: string, b: string): number => slotOf(a).d - slotOf(b).d || slotOf(a).p - slotOf(b).p;

/** 이 묶음 수업이 실제로 있는 칸 */
export function blockSlots(plan: ITtPlan, j: ITtJob, b: string): string[] {
  const at = (plan.blocks[`${j.g}${b}`] || []).slice().sort(bySlot);
  const parts = j.parts && j.parts[b];
  return at.filter((_, i) => (parts ? parts.indexOf(i) >= 0 : i < j.h));
}
export function teacherSeats(d: ITtDraft, plan: ITtPlan): { [t: string]: { [slot: string]: ITtSeat[] } } {
  const out: { [t: string]: { [slot: string]: ITtSeat[] } } = {};
  const jm = jobMap(d);
  const add = (t: string, s: string, x: ITtSeat): void => {
    const row = (out[t] = out[t] || {});
    (row[s] = row[s] || []).push(x);
  };
  Object.keys(plan.cells).forEach((ck) => {
    const c = Number(ck.split('-')[1]);
    Object.keys(plan.cells[ck]).forEach((s) => {
      const job = jm[plan.cells[ck][s]];
      if (!job) return;
      if (!isJoin(job)) return add(job.t, s, { job, c });
      // 합반은 선생님께 한 수업: 같은 시간의 반을 하나로 모은다
      const same = ((out[job.t] || {})[s] || []).find((x) => x.job.id === job.id);
      if (same) same.cs!.push(c);
      else add(job.t, s, { job, c, cs: [c] });
    });
  });
  d.jobs.forEach((job) => job.blk.forEach((b) => blockSlots(plan, job, b).forEach((s) => add(job.t, s, { job, b }))));
  return out;
}
/** 두 시간표에서 달라진 반 칸('1-3|2-5'). 수업 번호가 아니라 선생님과 과목, 묶음으로 견준다(시수만 고쳐 번호가 바뀐 것은 옮긴 것이 아님) */
export function movedCells(was: ITtDraft, now: ITtDraft): { [k: string]: boolean } {
  const out: { [k: string]: boolean } = {};
  if (!was.plan || !now.plan) return out;
  const text = (d: ITtDraft): ((g: number, c: number, s: string) => string) => {
    const jm = jobMap(d);
    return (g, c, s) => {
      const b = blockAt(d.plan!, g, s);
      const j = jm[(d.plan!.cells[clsKey(g, c)] || {})[s]];
      return b || (j ? `${j.t}|${j.sub}` : '');
    };
  };
  const [a, b] = [text(was), text(now)];
  gradesOf(now).forEach((g) => {
    for (let c = 1; c <= now.classes[g]; c++) allSlots(now).forEach((s) => a(g, c, s) !== b(g, c, s) && (out[`${clsKey(g, c)}|${s}`] = true));
  });
  return out;
}
export const seatRoom = (x: ITtSeat): string => (x.b ? (x.job.rooms && x.job.rooms[x.b]) || `${x.job.g}학년` : x.cs && x.cs.length > 1 ? `${roomNo(x.job.g, x.c!)} 합반` : roomNo(x.job.g, x.c!));
/** 표에 짧게 쓰는 반: 합반이면 '101·102', 셋부터는 '101 외 2' */
export const seatShort = (x: ITtSeat): string =>
  !x.cs || x.cs.length < 2 ? seatRoom(x) : x.cs.length === 2 ? x.cs.map((c) => roomNo(x.job.g, c)).join('·') : `${roomNo(x.job.g, x.c!)} 외 ${x.cs.length - 1}`;
/** 못 넣은 수업의 반 이름(합반이면 함께 하는 반 모두) */
export const missName = (j: ITtJob, c: number): string => (isJoin(j) ? `${j.g}학년 ${rangeText(j.cls)}반 합반` : clsName(j.g, c));
/** 그 학년이 그 칸에 하는 묶음 */
export function blockAt(plan: ITtPlan, g: number, slot: string): string | undefined {
  const k = Object.keys(plan.blocks).find((x) => Number(x.charAt(0)) === g && plan.blocks[x].indexOf(slot) >= 0);
  return k && k.slice(1);
}

export interface ITtAudit {
  /** 같은 시간에 두 곳 */
  clash: string[];
  /** 못 하는 시간에 들어감 */
  no: string[];
  /** 한 반이 같은 시간에 두 수업, 정해진 수업과 겹침, 없는 칸 */
  cls: string[];
  /** 시수와 넣은 시간·못 넣은 시간의 합이 다름 */
  count: string[];
  /** 지킬 것을 어김(하루 두 번, 하루 최대, 이어서, 함께 쓰는 곳) */
  rule: string[];
  placed: number;
  total: number;
}
/** 짠 결과를 처음부터 다시 세어 검사한다(풀이 계산과 따로). only를 주면 그 선생님·반만 본다(수업 하나를 옮겨 볼 때 빠르게) */
export function auditPlan(d: ITtDraft, plan: ITtPlan, only?: { t: string[]; cls: string[] }): ITtAudit {
  const a: ITtAudit = { clash: [], no: [], cls: [], count: [], rule: [], placed: 0, total: 0 };
  const slots = allSlots(d);
  const seats = teacherSeats(d, plan);
  Object.keys(seats).forEach((t) => {
    if (only && only.t.indexOf(t) < 0) return;
    Object.keys(seats[t]).forEach((s) => {
      const l = seats[t][s];
      if (l.length > 1) a.clash.push(`${t} ${slotName(s)}: ${l.map((x) => seatRoom(x)).join(', ')}`);
      if ((d.no[t] || []).indexOf(s) >= 0) a.no.push(`${t} ${slotName(s)}`);
    });
    d.periods.forEach((n, q) => {
      let run = 0;
      let sum = 0;
      let long = false;
      for (let p = 1; p <= n; p++) {
        const on = !!seats[t][slotKey(q, p)];
        run = on ? run + 1 : 0;
        if (on) sum++;
        if (run > d.rules.maxRun) long = true;
      }
      if (long) a.rule.push(`${t} ${DAYS[q]}요일 쉬지 않고 ${d.rules.maxRun}시간 넘음`);
      if (sum > d.rules.maxDay) a.rule.push(`${t} ${DAYS[q]}요일 ${sum}시간`);
    });
  });
  const jm = jobMap(d);
  const avoid = d.avoid || [];
  const put: { [k: string]: number } = {};
  gradesOf(d).forEach((g) => {
    for (let c = 1; c <= d.classes[g]; c++) {
      if (only && only.cls.indexOf(clsKey(g, c)) < 0) continue;
      const cells = plan.cells[clsKey(g, c)] || {};
      const day: { [k: string]: number } = {};
      Object.keys(cells).forEach((s) => {
        const j = jm[cells[s]];
        const nm = `${clsName(g, c)} ${slotName(s)}`;
        if (!j || j.g !== g || j.cls.indexOf(c) < 0) a.cls.push(`${nm}: 시수에 없는 수업`);
        else {
          put[`${j.id}|${c}`] = (put[`${j.id}|${c}`] || 0) + 1;
          if (isJoin(j) && j.cls.some((x) => (plan.cells[clsKey(g, x)] || {})[s] !== j.id)) a.cls.push(`${nm}: 합반이 갈라짐`);
        }
        if (j && avoid.length && avoidOf(d, j).indexOf(s) >= 0) a.no.push(`${roomNo(g, c)} ${j.sub} ${slotName(s)}`);
        if (slots.indexOf(s) < 0) a.cls.push(`${nm}: 없는 교시`);
        if (fixedAt(d, g, s)) a.cls.push(`${nm}: ${fixedAt(d, g, s)!.name}과 겹침`);
        if (blockAt(plan, g, s)) a.cls.push(`${nm}: ${blockAt(plan, g, s)} 묶음과 겹침`);
      });
      const found: { [id: string]: number } = {};
      d.periods.forEach((_, q) =>
        daySessions(d, q, (p) => {
          const j = jm[cells[slotKey(q, p)]];
          return j && { key: j.id, paired: pairsOf(j) > 0 };
        }).forEach((x) => {
          const k = `${jm[x.key].sub}|${q}`;
          day[k] = (day[k] || 0) + 1;
          if (x.n === 2) found[x.key] = (found[x.key] || 0) + 1;
        })
      );
      d.jobs.forEach((j) => {
        if (j.g !== g || !pairsOf(j) || j.cls.indexOf(c) < 0 || (isJoin(j) && j.cls[0] !== c)) return;
        const n = Math.min(pairsOf(j), Math.floor((put[`${j.id}|${c}`] || 0) / 2));
        if ((found[j.id] || 0) < n) a.rule.push(`${clsName(g, c)} ${j.sub} 이어서 ${n}번 가운데 ${found[j.id] || 0}번`);
      });
      if (d.rules.once)
        Object.keys(day).forEach((k) => {
          const [sub, q] = k.split('|');
          if (day[k] > perDay(d, g, c, sub)) a.rule.push(`${clsName(g, c)} ${DAYS[Number(q)]}요일 ${sub} ${day[k]}번`);
        });
    }
    const used: { [s: string]: string } = {};
    blocksOf(d, g).forEach((x) => {
      const at = plan.blocks[`${g}${x.b}`] || [];
      at.forEach((s) => {
        if (used[s]) a.cls.push(`${g}학년 ${slotName(s)}: ${used[s]}·${x.b} 묶음이 겹침`);
        used[s] = x.b;
        if (slots.indexOf(s) < 0 || fixedAt(d, g, s)) a.cls.push(`${g}학년 ${x.b} 묶음 ${slotName(s)}: 넣을 수 없는 칸`);
      });
      if (at.length !== x.h) a.count.push(`${g}학년 ${x.b} 묶음 ${at.length}/${x.h}시간`);
      let two = 0;
      d.periods.forEach((_, q) => {
        const l = daySessions(d, q, (p) => (at.indexOf(slotKey(q, p)) >= 0 ? { key: x.b, paired: x.pair > 0 } : undefined));
        two += l.filter((y) => y.n === 2).length;
        if (d.rules.once && l.length > blockPerDay(d, x)) a.rule.push(`${g}학년 ${DAYS[q]}요일 ${x.b} 묶음 ${l.length}번`);
      });
      if (two < x.pair) a.rule.push(`${g}학년 ${x.b} 묶음 이어서 ${x.pair}번 가운데 ${two}번`);
    });
  });
  // 짠 뒤에 반 수를 줄였거나 묶음을 통째로 빼서 이제 없는 반·묶음이 남은 것
  if (!only) {
    Object.keys(plan.cells).forEach((ck) => {
      const [g, c] = ck.split('-').map(Number);
      if (Object.keys(plan.cells[ck]).length && !(c <= (d.classes[g] || 0))) a.cls.push(`${clsName(g, c)}: 없는 반`);
    });
    Object.keys(plan.blocks).forEach((k) => {
      const g = Number(k.charAt(0));
      if (plan.blocks[k].length && !((d.classes[g] || 0) > 0 && blocksOf(d, g).some((x) => x.b === k.slice(1)))) a.cls.push(`${g}학년 ${k.slice(1)}: 없는 묶음`);
    });
  }
  (only ? [] : d.jobs).forEach((j) => {
    j.cls.forEach((c) => {
      const miss = plan.miss.filter((m) => m.job === j.id && m.c === c).reduce((x, m) => x + m.n, 0);
      const n = put[`${j.id}|${c}`] || 0;
      // 합반은 선생님 시수처럼 한 번만 세고, 못 넣은 것은 첫 반에 적어 둔다
      const lead = !isJoin(j) || j.cls[0] === c;
      if (lead) {
        a.placed += n;
        a.total += j.h;
      }
      if (n + miss !== j.h && (lead || n !== (put[`${j.id}|${j.cls[0]}`] || 0))) a.count.push(`${clsName(j.g, c)} ${j.sub}(${j.t}) ${n}/${j.h}시간`);
    });
    j.blk.forEach((b) => {
      a.placed += blockSlots(plan, j, b).length;
      a.total += j.parts && j.parts[b] ? j.parts[b].length : j.h;
    });
  });
  slots.forEach((s) =>
    d.rooms.forEach((r) => {
      const n = roomUse(d, plan, r, s, seats);
      if (n > r.max) a.rule.push(`${r.name} ${slotName(s)}: ${n}개 반`);
    })
  );
  return a;
}
/** 이 반이 이 과목을 하루에 몇 번까지(이어서 하는 두 시간은 한 번으로 센다. 일주일 횟수가 수업 있는 날보다 많으면 두 번) */
export function perDay(d: ITtDraft, g: number, c: number, sub: string): number {
  const h = d.jobs.reduce((a, j) => a + (j.g === g && j.sub === sub && j.cls.indexOf(c) >= 0 ? j.h - pairsOf(j) : 0), 0);
  const days = d.periods.filter((n) => n > 0).length || 1;
  return Math.max(1, Math.ceil(h / days));
}
function roomUse(d: ITtDraft, plan: ITtPlan, r: ITtRoom, s: string, seats: { [t: string]: { [slot: string]: ITtSeat[] } }): number {
  let n = 0;
  Object.keys(seats).forEach((t) => (seats[t][s] || []).forEach((x) => r.subs.indexOf(x.job.sub) >= 0 && (n += x.cs ? x.cs.length : 1)));
  return n;
}

/** 시수·조건이 그대로인지 견주는 지문(결과·순서는 뺌) */
export function draftSum(d: ITtDraft): string {
  const jobs = d.jobs.map((j) => JSON.stringify([j.id, j.t, j.sub, j.g, j.cls.slice().sort((a, b) => a - b), j.blk.slice().sort(), j.h, j.parts || 0, pairsOf(j), isJoin(j)])).sort();
  const no = Object.keys(d.no).filter((t) => d.no[t].length).sort().map((t) => [t, d.no[t].slice().sort()]);
  const avoid = (d.avoid || []).filter((x) => x.slots.length).map((x) => [x.g, x.sub, x.slots.slice().sort()]);
  // 피할 시간이 없으면 예전에 짠 시간표의 지문과 같게
  const all: unknown[] = [d.classes, d.periods, d.lunch, jobs, no, d.fixed, d.rooms, d.rules];
  const t = JSON.stringify(avoid.length ? all.concat([avoid]) : all);
  let a = 0x811c9dc5;
  for (let i = 0; i < t.length; i++) a = Math.imul(a ^ t.charCodeAt(i), 0x01000193) >>> 0;
  return `${t.length}:${a.toString(16)}`;
}

/** 못 넣은 까닭 */
export function whyMissed(d: ITtDraft, plan: ITtPlan, m: ITtMiss): string {
  const j = jobMap(d)[m.job];
  if (!j) return '';
  const load = classLoads(d).find((x) => x.g === j.g && x.c === m.c);
  if (load && load.have > load.need) return `이 반 수업이 모두 ${load.have}시간인데 일주일은 ${load.need}칸입니다. 시수를 줄여 주세요.`;
  const short = teacherShort(d, j.t);
  if (short) return short;
  if (isJoin(j)) return '합반은 함께 하는 반이 모두 비고 선생님도 되는 시간이라야 들어갑니다. 다시 짜거나, 그 반들의 다른 수업을 조금 줄여 보세요.';
  const cells = plan.cells[clsKey(j.g, m.c)] || {};
  const av = avoidOf(d, j);
  if (av.length && openSlots(d, j.g).filter((s) => av.indexOf(s) < 0).length < j.h) return `${j.g}학년 ${j.sub}이 피할 시간이 많아 들어갈 칸이 모자랍니다. '2. 조건'에서 피할 시간을 줄여 주세요.`;
  const free = openSlots(d, j.g).filter((s) => !cells[s] && !blockAt(plan, j.g, s));
  const seats = teacherSeats(d, plan)[j.t] || {};
  const no = d.no[j.t] || [];
  if (free.length && free.length <= 3) {
    const parts = free.map((s) => `${slotName(s)}(${seats[s] ? `${seatRoom(seats[s][0])} 수업` : no.indexOf(s) >= 0 ? '못 하는 시간' : av.indexOf(s) >= 0 ? '과목이 피할 시간' : '다른 조건'})`);
    return `이 반의 빈 칸은 ${parts.join(', ')}뿐이라 선생님 시간이 안 맞습니다. 직접 바꿔 넣거나 다시 짜 보세요.`;
  }
  return '맞는 자리를 찾지 못했습니다. 다시 짜거나 조건을 조금 풀어 보세요.';
}

// ---------------------------------------------------------------- 손으로 고치기

/** ok = 바꿀 수 있음, warn = 지킬 것에 걸리지만 바꿀 수는 있음, no = 겹쳐서 못 바꿈 */
export interface ITtMove {
  kind: 'ok' | 'warn' | 'no';
  why?: string;
  /** 바꾼 뒤의 시간표 */
  plan?: ITtPlan;
  /** 옮겨 갈 칸(이어서 하는 수업이면 두 칸) */
  at?: string[];
  /** 겹치지 않게(또는 합반이라) 같은 시간을 함께 바꾸는 다른 반 */
  also?: string[];
}
/** 고른 칸: 한 반의 칸이거나, 묶음이면 그 학년 전체가 함께 움직인다 */
export interface ITtPick {
  g: number;
  c: number;
  /** 못 넣은 수업을 고른 것이면 그 수업, 아니면 칸 */
  slot?: string;
  miss?: string;
}

function clonePlan(p: ITtPlan): ITtPlan {
  const cells: ITtPlan['cells'] = {};
  Object.keys(p.cells).forEach((k) => (cells[k] = { ...p.cells[k] }));
  const blocks: ITtPlan['blocks'] = {};
  Object.keys(p.blocks).forEach((k) => (blocks[k] = p.blocks[k].slice()));
  return { ...p, edited: (p.edited || 0) + 1, cells, blocks, miss: p.miss.map((m) => ({ ...m })) };
}
/** 칸 → 옮겨 갈 칸 */
type SlotMap = { [from: string]: string };
/** 칸들을 map대로 한꺼번에 옮긴다 */
function shift(cells: { [slot: string]: string }, map: SlotMap): void {
  const old: { [slot: string]: string } = {};
  Object.keys(map).forEach((s) => {
    old[s] = cells[s];
    delete cells[s];
  });
  Object.keys(map).forEach((s) => {
    if (old[s]) cells[map[s]] = old[s];
  });
}
/** 고른 칸이 이어서 하는 두 시간 가운데 하나면 그 두 칸, 아니면 그 칸만 */
export function slotsWith(d: ITtDraft, plan: ITtPlan, g: number, c: number, slot: string): string[] {
  const { d: q, p } = slotOf(slot);
  const jm = jobMap(d);
  const cells = plan.cells[clsKey(g, c)] || {};
  const pairs: { [b: string]: number } = {};
  blocksOf(d, g).forEach((x) => (pairs[x.b] = x.pair));
  const l = daySessions(d, q, (n) => {
    const b = blockAt(plan, g, slotKey(q, n));
    if (b) return { key: `묶음 ${b}`, paired: pairs[b] > 0 };
    const j = jm[cells[slotKey(q, n)]];
    return j && { key: j.id, paired: pairsOf(j) > 0 };
  });
  const x = l.find((y) => y.p === p || (y.n === 2 && y.p + 1 === p));
  return x && x.n === 2 ? [slotKey(q, x.p), slotKey(q, x.p + 1)] : [slot];
}
/** 고른 칸(들)을 to로 옮기는 방법. 이어서 하는 수업은 두 칸이 함께 가므로 to가 앞이 되는 것과 뒤가 되는 것 두 가지 */
function targets(d: ITtDraft, from: string[], to: string): string[][] {
  if (from.length < 2) return [[to]];
  const { d: q, p } = slotOf(to);
  return [p, p - 1].filter((n) => canPair(d, q, n)).map((n) => [slotKey(q, n), slotKey(q, n + 1)]);
}
function mapOf(from: string[], at: string[]): SlotMap {
  const map: SlotMap = {};
  from.forEach((s, i) => (map[s] = at[i]));
  const back = from.filter((s) => at.indexOf(s) < 0);
  at.filter((s) => from.indexOf(s) < 0).forEach((s, i) => (map[s] = back[i]));
  return map;
}
type Seats = { [t: string]: { [slot: string]: ITtSeat[] } };
/** 함께 바꿀 수 있는 반 수(이보다 많으면 너무 크게 바뀜) */
const CHAIN_MAX = 6;
/**
 * 한 반의 칸들을 map대로 옮긴다. 합반이 걸린 반은 늘 함께 옮긴다.
 * chain이면 선생님이 겹치게 되는 다른 반도 같은 칸들을 함께 옮겨 겹침을 없앤다(묶음·정해진 수업·못 하는 시간에 걸리거나 너무 많으면 undefined)
 */
function moveClasses(d: ITtDraft, plan: ITtPlan, start: string, map: SlotMap, seats: Seats, chain: boolean): { plan: ITtPlan; also: string[] } | undefined {
  const jm = jobMap(d);
  const p = clonePlan(plan);
  const slots = Object.keys(map);
  const seen = [start];
  for (let i = 0; i < seen.length; i++) {
    if (chain && i > CHAIN_MAX) return undefined;
    const g = Number(seen[i].charAt(0));
    if (slots.some((s) => !!fixedAt(d, g, s) || !!blockAt(plan, g, s))) return undefined;
    const cells = (p.cells[seen[i]] = p.cells[seen[i]] || {});
    for (const s of slots) {
      const j = jm[cells[s]];
      if (!j) continue;
      if (isJoin(j)) j.cls.forEach((c) => seen.indexOf(clsKey(j.g, c)) < 0 && seen.push(clsKey(j.g, c)));
      if (!chain) continue;
      if ((d.no[j.t] || []).indexOf(map[s]) >= 0) return undefined;
      for (const x of (seats[j.t] || {})[map[s]] || []) {
        if (x.b) return undefined;
        const k = clsKey(x.job.g, x.c!);
        if (seen.indexOf(k) < 0) seen.push(k);
      }
    }
    shift(cells, map);
  }
  return { plan: p, also: seen.slice(1) };
}
/** 묶음을 옮긴다: 그 학년 모든 반이 함께 */
function moveGrade(d: ITtDraft, plan: ITtPlan, g: number, map: SlotMap): ITtPlan | undefined {
  if (Object.keys(map).some((s) => !!fixedAt(d, g, s))) return undefined;
  const p = clonePlan(plan);
  Object.keys(p.blocks).forEach((k) => {
    if (Number(k.charAt(0)) === g) p.blocks[k] = p.blocks[k].map((s) => map[s] || s);
  });
  for (let k = 1; k <= d.classes[g]; k++) shift((p.cells[clsKey(g, k)] = p.cells[clsKey(g, k)] || {}), map);
  return p;
}
/** 못 넣은 수업 한 시간을 to 칸에 넣는다. 그 칸에 있던 수업은 이 반의 빈 칸으로 */
function putMiss(d: ITtDraft, plan: ITtPlan, pick: ITtPick, to: string): ITtPlan | undefined {
  const { g, c } = pick;
  const jm = jobMap(d);
  const job = jm[pick.miss!];
  if (!job || blockAt(plan, g, to)) return undefined;
  const p = clonePlan(plan);
  const i = p.miss.findIndex((m) => m.job === pick.miss && m.c === c && m.n > 0);
  if (i < 0) return undefined;
  const cls = isJoin(job) ? job.cls : [c];
  const cellsOf = (k: number): { [slot: string]: string } => (p.cells[clsKey(g, k)] = p.cells[clsKey(g, k)] || {});
  // 합반은 함께 하는 반이 모두 비어 있는 시간에만 넣는다
  if (cls.length > 1 && cls.some((k) => !!cellsOf(k)[to])) return undefined;
  const y = jm[cellsOf(cls[0])[to]];
  if (y) {
    if (isJoin(y)) return undefined;
    const mine = cellsOf(c);
    const seats = teacherSeats(d, plan);
    const free = openSlots(d, g).filter((s) => !mine[s] && !blockAt(plan, g, s));
    const good = free.find((s) => !(seats[y.t] && seats[y.t][s]) && (d.no[y.t] || []).indexOf(s) < 0) || free[0];
    if (!good) return undefined;
    shift(mine, { [to]: good, [good]: to });
  }
  cls.forEach((k) => (cellsOf(k)[to] = pick.miss!));
  if (p.miss[i].n > 1) p.miss[i].n--;
  else p.miss.splice(i, 1);
  return p;
}

const fresh = (a: string[], b: string[]): string | undefined => b.find((x) => a.indexOf(x) < 0);
const ruleText = (r: string): string =>
  r
    .replace(/^(\d)학년 (\d+)반 (\S+)요일 (.+) (\d+)번$/, (_, g, c, q, sub, n) => `${roomNo(Number(g), Number(c))} ${q} ${sub} ${n}번`)
    .replace(/^(\d)학년 (\d+)반 (.+) 이어서 \d+번 가운데 \d+번$/, (_, g, c, sub) => `${roomNo(Number(g), Number(c))} ${sub} 이어서가 끊김`)
    .replace(/ 이어서 \d+번 가운데 \d+번$/, ' 이어서가 끊김');

/** 옮긴 뒤 새로 생기는 문제로 옮겨도 되는지 가린다. before = 지금 시간표를 모두 검사한 것(여러 칸을 볼 때 한 번만 세게) */
export function checkMove(d: ITtDraft, plan: ITtPlan, pick: ITtPick, to: string, before?: ITtAudit): ITtMove {
  const { g, c } = pick;
  if (fixedAt(d, g, to)) return { kind: 'no', why: fixedAt(d, g, to)!.name };
  const mine = pick.miss ? undefined : blockAt(plan, g, pick.slot!);
  const theirs = blockAt(plan, g, to);
  if (!mine && theirs) return { kind: 'no', why: '선택과목 묶음' };
  if (mine && mine === theirs) return { kind: 'no', why: '같은 묶음' };
  const jm = jobMap(d);
  const was = before || auditPlan(d, plan);
  const seats = teacherSeats(d, plan);
  /** 옮긴 뒤를 검사한다: 옮긴 칸의 선생님과 반만 */
  const look = (p: ITtPlan, cls: string[], slots: string[]): ITtAudit => {
    const t: string[] = [];
    const add = (id: string | undefined): void => {
      if (id && jm[id] && t.indexOf(jm[id].t) < 0) t.push(jm[id].t);
    };
    cls.forEach((k) => slots.forEach((s) => add((p.cells[k] || {})[s])));
    if (mine) d.jobs.forEach((j) => j.g === g && slots.some((s) => j.blk.indexOf(blockAt(p, g, s) || '') >= 0) && add(j.id));
    return auditPlan(d, p, { t, cls });
  };
  const bad = (a: ITtAudit): string | undefined => fresh(was.clash, a.clash) || fresh(was.no, a.no) || fresh(was.cls, a.cls);
  const rate = (p: ITtPlan, a: ITtAudit, at: string[], also?: string[]): ITtMove => {
    const rule = fresh(was.rule, a.rule);
    return rule ? { kind: 'warn', why: ruleText(rule), plan: p, at, also } : { kind: 'ok', plan: p, at, also };
  };
  const whyNot = (a: ITtAudit, cls: string[] = []): string => {
    const clash = fresh(was.clash, a.clash);
    if (clash) {
      // 이미 있던 수업의 자리(옮긴 반이 아닌 곳)를 알려 준다
      const m = /^(.+) \S+ \d+교시: (.+)$/.exec(clash);
      const own = mine ? [] : cls.map((k) => roomNo(Number(k.split('-')[0]), Number(k.split('-')[1])));
      const room = m && m[2].split(', ').find((r) => own.indexOf(r.split(' ')[0]) < 0);
      return m ? `${m[1]} ${room} 수업` : '선생님 겹침';
    }
    const no = fresh(was.no, a.no);
    return no ? `${no.replace(/ \S+ \d+교시$/, '')} 못 하는 시간` : '넣을 수 없는 칸';
  };
  if (pick.miss) {
    const next = putMiss(d, plan, pick, to);
    if (!next) return { kind: 'no', why: jm[pick.miss] && isJoin(jm[pick.miss]) ? '함께 하는 반이 비어 있지 않음' : '이 반에 빈 칸이 없음' };
    const ks = isJoin(jm[pick.miss]) ? jm[pick.miss].cls.map((k) => clsKey(g, k)) : [clsKey(g, c)];
    const a = look(next, ks, allSlots(d));
    return bad(a) ? { kind: 'no', why: whyNot(a, ks) } : rate(next, a, [to]);
  }
  const from = slotsWith(d, plan, g, c, pick.slot!);
  if (from.indexOf(to) >= 0) return { kind: 'no', why: '같은 수업' };
  const cells = plan.cells[clsKey(g, c)] || {};
  let no: ITtMove = { kind: 'no', why: from.length > 1 ? '이어서 할 자리가 아님' : '옮길 수 없음' };
  let warn: ITtMove | undefined;
  for (const at of targets(d, from, to)) {
    const map = mapOf(from, at);
    const slots = Object.keys(map);
    if (mine) {
      const next = moveGrade(d, plan, g, map);
      if (!next) continue;
      const a = look(next, Array.from({ length: d.classes[g] }, (_, i) => clsKey(g, i + 1)), slots);
      const m: ITtMove = bad(a) ? { kind: 'no', why: whyNot(a) } : rate(next, a, at);
      if (m.kind === 'ok') return m;
      if (m.kind === 'warn') warn = warn || m;
      else no = m;
      continue;
    }
    if (at.every((s, i) => !!cells[s] && cells[s] === cells[from[i]])) {
      no = { kind: 'no', why: '같은 수업' };
      continue;
    }
    for (const chain of [false, true]) {
      const r = moveClasses(d, plan, clsKey(g, c), map, seats, chain);
      if (!r) continue;
      const a = look(r.plan, [clsKey(g, c)].concat(r.also), slots);
      if (bad(a)) {
        if (!chain) no = { kind: 'no', why: whyNot(a, [clsKey(g, c)].concat(r.also)) };
        continue;
      }
      const m = rate(r.plan, a, at, r.also);
      if (m.kind === 'ok') return m;
      warn = warn || m;
      break;
    }
  }
  return warn || no;
}
/** 묶음마다 이어서 하는 횟수가 다르면 한 줄로 적힌 묶음 수업을 횟수가 같은 묶음끼리 나눈다 */
export function splitBlocks(jobs: ITtJob[], pairOf: (g: number, b: string) => number): ITtJob[] {
  const out: ITtJob[] = [];
  jobs.forEach((j) => {
    if (!isBlk(j)) {
      out.push(j);
      return;
    }
    const by: { [pair: string]: string[] } = {};
    j.blk.forEach((b) => {
      const n = Math.min(pairOf(j.g, b), Math.floor(j.h / 2));
      (by[n] = by[n] || []).push(b);
    });
    Object.keys(by).forEach((n, i) => {
      const rooms: { [b: string]: string } = {};
      by[n].forEach((b) => j.rooms && j.rooms[b] && (rooms[b] = j.rooms[b]));
      out.push({ ...j, id: i ? newJobId() : j.id, blk: by[n], pair: Number(n) || undefined, ...(j.rooms ? { rooms } : {}) });
    });
  });
  return out;
}

/** 고른 수업을 to 칸으로 옮긴 결과(그 칸에 있던 수업은 원래 칸으로). 겹치거나 옮길 수 없으면 undefined */
export const movePlan = (d: ITtDraft, plan: ITtPlan, pick: ITtPick, to: string): ITtPlan | undefined => checkMove(d, plan, pick, to).plan;

// ---------------------------------------------------------------- 지금 쓰는 시간표에서 채우기

/** 체육관을 함께 쓸 만한 과목 */
const PE = /체육|스포|운동|체탐|체능/;

/** 강의실 글자로 학년을 안다: '209'·'2학년'·'2학년 체육관' → 2. 모르면 NaN */
const gradeOfRoom = (room: string | undefined): number => Number((/^([123])(?:\d{2}$|학년)/.exec(room || '') || [])[1]);
/** 교사 시간표 칸이 시간이 정해진 수업(자율·동아리)인지: 이름이 같거나, 그 시간이 그 학년(학년을 모르면 모든 학년)에 정해진 시간 */
function isFixedCell(d: ITtDraft, at: string, text: string): boolean {
  const p = parseTeacherSlot(text);
  const g = gradeOfRoom(p.room);
  const l = d.fixed.filter((f) => slotKey(f.day, f.period) === at);
  return l.some((f) => f.name === p.subject) || (g ? [g] : gradesOf(d)).every((x) => l.some((f) => f.grades.indexOf(x) >= 0));
}

/** 지금 쓰는 시간표를 세어 시수·정해진 수업·묶음을 채운다. keep은 지금 초안에서 이어 쓸 조건(jobs는 다시 채우는 것인지 볼 때만). notes는 사람이 볼 것 */
export function draftFromSchedule(s: ISchedule, keep?: Pick<ITtDraft, 'no' | 'rules'> & Partial<Pick<ITtDraft, 'rooms' | 'lunch' | 'jobs' | 'avoid' | 'names'>>): { draft: ITtDraft; notes: string[] } {
  if (!s.cls) throw new Error('선생님 통합 자료에 학급 시간표가 없어 채울 수 없습니다.');
  const notes: string[] = [];
  const d = emptyDraft();
  d.classes = {};
  if (keep && keep.lunch) d.lunch = keep.lunch;
  const names = s.teacher ? s.teacher.rows.map((r) => r.name) : [];
  const bases = homonymBases(names);
  const days = Math.min(5, dayCount(s.cls));
  d.periods = [0, 0, 0, 0, 0];
  if (s.cls.days === 6 || (s.teacher && s.teacher.days === 6)) notes.push('토요일 수업은 넣지 않았습니다.');
  const rows = s.cls.rows
    .map((r) => ({ r, gc: parseClassName(r.name) }))
    .filter((x) => !!x.gc)
    .map((x) => ({ g: x.gc!.grade, c: x.gc!.cls, slots: x.r.slots.filter((q) => q.day < days) }));
  rows.forEach((x) => {
    d.classes[x.g] = Math.max(d.classes[x.g] || 0, x.c);
    x.slots.forEach((q) => (d.periods[q.day] = Math.max(d.periods[q.day], q.period)));
  });
  /** 반 수업: 선생님|학년|과목 → 반 → 칸들 */
  const own: { [k: string]: { [c: number]: string[] } } = {};
  /** 학년|묶음 → 칸들 */
  const blk: { [k: string]: string[] } = {};
  const blkAt: { [k: string]: boolean } = {};
  const noT: { [k: string]: number[] } = {};
  const two: { [k: string]: string[] } = {};
  const unknown: string[] = [];
  /** 시수로 센 칸: 선생님|칸 */
  const counted: { [w: string]: boolean } = {};
  rows.forEach((x) => {
    x.slots.forEach((q) => {
      const at = slotKey(q.day, q.period);
      slotTexts(q).forEach((text) => {
        const bare = /^[A-H](?:[/·,][A-H])*$/.test(text.trim());
        const parts = bare ? { block: text.trim(), subject: '', teacher: undefined } : parseClassSlot(text, names);
        if (parts.block) {
          const k = `${x.g}|${parts.block}`;
          const l = (blk[k] = blk[k] || []);
          if (l.indexOf(at) < 0) l.push(at);
          blkAt[`${k}|${at}`] = true;
          return;
        }
        if (!parts.teacher) {
          const k = `${x.g}|${parts.subject}|${at}`;
          (noT[k] = noT[k] || []).push(x.c);
          return;
        }
        const t = findSameName(names, parts.teacher, bases) || parts.teacher;
        if (names.length && names.indexOf(t) < 0 && unknown.indexOf(t) < 0) unknown.push(t);
        const k = `${t}|${x.g}|${parts.subject}`;
        const o = (own[k] = own[k] || {});
        (o[x.c] = o[x.c] || []).push(at);
        const w = `${t}|${at}`;
        counted[w] = true;
        (two[w] = two[w] || []).push(k);
      });
    });
  });
  // 정해진 수업: 선생님 이름이 없고 그 학년 모든 반이 같은 시간에
  Object.keys(noT).forEach((k) => {
    const [g, name, at] = k.split('|');
    const n = rows.filter((x) => x.g === Number(g)).length;
    if (noT[k].length < n) {
      notes.push(`${g}학년 ${noT[k].join('·')}반 ${slotName(at)} '${name}'은 선생님 이름이 없어 뺐습니다. 필요하면 시수에 더해 주세요.`);
      return;
    }
    const { d: day, p } = slotOf(at);
    const f = d.fixed.find((x) => x.name === name && x.day === day && x.period === p);
    if (f) f.grades.push(Number(g));
    else d.fixed.push({ name, day, period: p, grades: [Number(g)] });
  });
  if (unknown.length) notes.push(`교사 시간표에 없는 이름이 있습니다: ${unknown.slice(0, 5).join(', ')}${unknown.length > 5 ? ` 외 ${unknown.length - 5}명` : ''}`);
  /** 칸들 가운데 이어서 하는 두 시간이 몇 번인지 */
  const pairIn = (at: string[]): number =>
    d.periods.reduce((a, _, q) => a + daySessions(d, q, (p) => (at.indexOf(slotKey(q, p)) >= 0 ? { key: 'x', paired: true } : undefined)).filter((x) => x.n === 2).length, 0);
  const joined: string[] = [];
  let paired = 0;
  const mixed: string[] = [];
  // 선생님·과목이 같고 시간이 같은 반은 한 줄로. 늘 같은 시간에 하는 반들은 합반으로 묶는다
  Object.keys(own).forEach((k) => {
    const [t, g, sub] = k.split('|');
    const bySlots: { [at: string]: number[] } = {};
    Object.keys(own[k]).forEach((c) => {
      const at = own[k][Number(c)].slice().sort(bySlot).join(' ');
      (bySlots[at] = bySlots[at] || []).push(Number(c));
    });
    const line: { [hp: string]: number[] } = {};
    Object.keys(bySlots).forEach((at) => {
      const l = at.split(' ');
      const pair = pairIn(l);
      const cls = bySlots[at].sort((a, b) => a - b);
      if (pair) paired++;
      if (cls.length > 1) {
        joined.push(`${t}(${g}학년 ${rangeText(cls)}반 ${sub})`);
        d.jobs.push({ id: newJobId(), t, sub, g: Number(g), cls, blk: [], h: l.length, ...(pair ? { pair } : {}), join: true });
      } else (line[`${l.length}|${pair}`] = line[`${l.length}|${pair}`] || []).push(cls[0]);
    });
    Object.keys(line).forEach((hp) => {
      const [h, pair] = hp.split('|').map(Number);
      d.jobs.push({ id: newJobId(), t, sub, g: Number(g), cls: line[hp].sort((a, b) => a - b), blk: [], h, ...(pair ? { pair } : {}) });
    });
  });
  // 같은 시간에 두 곳인데 합반으로 묶이지 않은 것(과목·학년이 다르거나 일부 시간만 함께)
  Object.keys(two).forEach((w) => {
    if (two[w].length < 2) return;
    const [t] = w.split('|');
    const same = two[w].every((k) => k === two[w][0]);
    const at = w.split('|')[1];
    const groups = same ? d.jobs.filter((j) => j.t === t && `${j.t}|${j.g}|${j.sub}` === two[w][0]).filter((j) => (own[two[w][0]][j.cls[0]] || []).indexOf(at) >= 0 && isJoin(j)) : [];
    if (!(same && groups.length === 1 && groups[0].cls.length === two[w].length) && mixed.indexOf(t) < 0) mixed.push(t);
  });
  if (joined.length) notes.push(`합반으로 보여 묶었습니다: ${joined.slice(0, 5).join(', ')}${joined.length > 5 ? ` 외 ${joined.length - 5}개` : ''}. 아니면 시수의 '고치기'에서 합반을 끄세요.`);
  if (mixed.length) notes.push(`${mixed.slice(0, 5).join(', ')} 선생님은 같은 시간에 두 곳에 적힌 때가 있는데 늘 함께 하는 반이 아니라 묶지 않았습니다. 시수를 확인해 주세요.`);
  // 묶음 수업은 교사 시간표에서(강의실·과목)
  Object.keys(blk).forEach((k) => blk[k].sort(bySlot));
  const bj: { [k: string]: { [b: string]: { at: number[]; room: string } } } = {};
  let lost = 0;
  const unsure: string[] = [];
  (s.teacher ? s.teacher.rows : []).forEach((r) =>
    r.slots.forEach((q) => {
      if (q.day >= days) return;
      const at = slotKey(q.day, q.period);
      slotTexts(q).forEach((text) => {
        const p = parseTeacherSlot(text);
        if (!p.block) return;
        const gs = Object.keys(d.classes).map(Number).filter((g) => blkAt[`${g}|${p.block}|${at}`]);
        const byRoom = gradeOfRoom(p.room);
        const g = gs.length === 1 ? gs[0] : gs.indexOf(byRoom) >= 0 ? byRoom : gs[0];
        if (!g) {
          lost++;
          return;
        }
        if (gs.length > 1 && gs.indexOf(byRoom) < 0 && unsure.indexOf(`${r.name}(${g}학년 ${p.block}_${p.subject})`) < 0) unsure.push(`${r.name}(${g}학년 ${p.block}_${p.subject})`);
        counted[`${r.name}|${at}`] = true;
        const x = (bj[`${r.name}|${g}|${p.subject}`] = bj[`${r.name}|${g}|${p.subject}`] || {});
        const y = (x[p.block] = x[p.block] || { at: [], room: p.room || '' });
        y.at.push(blk[`${g}|${p.block}`].indexOf(at));
      });
    })
  );
  if (unsure.length) notes.push(`같은 시간에 두 학년이 같은 묶음을 해서 몇 학년 수업인지 확실하지 않습니다. 학년을 확인해 주세요: ${unsure.slice(0, 5).join(', ')}${unsure.length > 5 ? ` 외 ${unsure.length - 5}개` : ''}`);
  const both = Object.keys(blk).filter((k) => blockList(k.split('|')[1]).length > 1);
  if (both.length) notes.push(`${both.map((k) => k.replace('|', '학년 ')).join(', ')}처럼 두 묶음이 함께 적힌 칸은 따로 한 묶음으로 넣었습니다. 시수를 확인해 주세요. 엑셀 양식으로 올리면 두 묶음으로 나뉘니, 이 수업은 화면에서 고쳐 주세요.`);
  if (lost) notes.push(`교사 시간표의 선택과목 ${lost}칸은 학급 시간표에서 같은 묶음을 찾지 못해 뺐습니다.`);
  Object.keys(bj).forEach((k) => {
    const [t, g, sub] = k.split('|');
    const byH: { [h: number]: string[] } = {};
    Object.keys(bj[k]).sort().forEach((b) => (byH[bj[k][b].at.length] = byH[bj[k][b].at.length] || []).push(b));
    Object.keys(byH).forEach((h) => {
      const j: ITtJob = { id: newJobId(), t, sub, g: Number(g), cls: [], blk: byH[Number(h)], h: Number(h), rooms: {} };
      j.blk.forEach((b) => {
        const x = bj[k][b];
        if (x.room) j.rooms![b] = x.room;
        // 묶음 시간 가운데 일부만 맡으면 몇 번째 시간인지 적어 둔다
        if (x.at.length < blk[`${g}|${b}`].length) (j.parts = j.parts || {})[b] = x.at.slice().sort((a, z) => a - z);
      });
      d.jobs.push(j);
    });
  });
  d.jobs = splitBlocks(d.jobs, (g, b) => pairIn(blk[`${g}|${b}`] || []));
  if (d.jobs.some((j) => isBlk(j) && pairsOf(j) > 0)) paired++;
  if (paired) notes.push("지금 시간표에서 두 시간 이어서 하는 수업은 '이어서'로 표시했습니다. 새 학기에 따로 해도 되면 시수의 '고치기'에서 끄세요.");
  const empty = Object.keys(blk).filter((k) => !d.jobs.some((j) => j.g === Number(k.split('|')[0]) && j.blk.indexOf(k.split('|')[1]) >= 0));
  if (empty.length) notes.push(`${empty.map((k) => k.replace('|', '학년 ')).join(', ')} 묶음은 맡은 선생님을 찾지 못했습니다.`);
  // 채운 시수를 교사 시간표와 맞춰 본다(한 칸에 두 분이 적힌 수업처럼 반 시간표만으로 못 센 것을 말없이 빠뜨리지 않게)
  if (s.teacher) {
    const cells: { [t: string]: { all: number; lost: number } } = {};
    const has: { [w: string]: boolean } = {};
    s.teacher.rows.forEach((r) => {
      const x = (cells[r.name] = cells[r.name] || { all: 0, lost: 0 });
      r.slots.forEach((q) => {
        const at = slotKey(q.day, q.period);
        const w = `${r.name}|${at}`;
        if (q.day >= days || has[w]) return;
        has[w] = true;
        if (!counted[w] && slotTexts(q).every((text) => isFixedCell(d, at, text))) return;
        x.all++;
        if (!counted[w]) x.lost++;
      });
    });
    const more: { [t: string]: number } = {};
    Object.keys(counted).forEach((w) => {
      const t = w.split('|')[0];
      if (cells[t] && !has[w]) more[t] = (more[t] || 0) + 1;
    });
    const diff = Object.keys(cells)
      .filter((t) => cells[t].lost || more[t])
      .map((t) => `${t}(${[cells[t].lost ? `${cells[t].all}칸 가운데 ${cells[t].lost}칸 빠짐` : '', more[t] ? `교사 시간표에 없는 수업 ${more[t]}칸` : ''].filter((x) => !!x).join(', ')})`);
    if (diff.length) notes.push(`교사 시간표와 채운 시수가 다른 선생님이 있습니다. 시수를 확인해 주세요: ${diff.slice(0, 8).join(', ')}${diff.length > 8 ? ` 외 ${diff.length - 8}명` : ''}`);
  }
  // 체육: 지금 가장 많이 겹치는 반 수를 기본으로
  const pe: { [at: string]: number } = {};
  const subs: string[] = [];
  rows.forEach((x) =>
    x.slots.forEach((q) => {
      const p = parseClassSlot(q.text, names);
      if (p.block || !p.teacher || !PE.test(p.subject)) return;
      if (subs.indexOf(p.subject) < 0) subs.push(p.subject);
      pe[slotKey(q.day, q.period)] = (pe[slotKey(q.day, q.period)] || 0) + 1;
    })
  );
  const again = !!keep && !!keep.jobs && keep.jobs.length > 0;
  if (keep && keep.rooms) d.rooms = keep.rooms.map((r) => ({ ...r, subs: r.subs.slice() }));
  // 적어 둔 '함께 쓰는 곳'은 그대로 둔다. 다시 채울 때는 하나도 없을 때만, 처음 채울 때는 체육 과목을 쓰는 곳이 없을 때 더한다
  if (subs.length && !(again ? d.rooms.length : d.rooms.some((r) => r.subs.some((x) => PE.test(x))))) {
    const max = Math.max(1, ...Object.keys(pe).map((k) => pe[k]));
    d.rooms.push({ name: '체육', subs: subs.sort(), max });
    if (again) notes.push(`함께 쓰는 곳에 '체육'(같은 시간에 ${max}개 반까지)을 넣었습니다. 필요 없으면 조건에서 지워 주세요.`);
  }
  d.rules = { ...DEFAULT_RULES, ...(keep ? keep.rules : {}) };
  if (keep) {
    // 직접 골라 넣은 분(새로 오는 분)은 지금 시간표에 없어도 이름을 그대로 둔다
    if (keep.names && keep.names.length) d.names = keep.names.slice();
    const plain = (t: string): string => t.replace(/\(.*\)$/, '');
    const twin = idleOf(d).filter((t) => d.jobs.some((j) => plain(j.t) === plain(t)));
    if (twin.length) notes.push(`골라 둔 ${twin.slice(0, 5).join(', ')} 선생님과 이름이 같은 분이 지금 시간표에 있습니다. 같은 분이면 시수가 빈 쪽을 빼 주세요.`);
    const ts = staffOf(d);
    Object.keys(keep.no).forEach((t) => ts.indexOf(t) >= 0 && (d.no[t] = keep.no[t].slice()));
    if (keep.avoid) d.avoid = keep.avoid.filter((x) => d.jobs.some((j) => j.g === x.g && j.sub === x.sub));
  }
  sortJobs(d);
  return { draft: d, notes };
}
export function sortJobs(d: ITtDraft): void {
  d.jobs.sort((a, b) => a.t.localeCompare(b.t, 'ko') || a.g - b.g || Number(isBlk(a)) - Number(isBlk(b)) || a.sub.localeCompare(b.sub, 'ko'));
}

/** 반 수를 줄이면 없어진 반을 맡은 수업에서도 뺀다 */
export function withClasses(d: ITtDraft, g: number, n: number): ITtDraft {
  return { ...d, classes: { ...d.classes, [g]: n }, jobs: d.jobs.map((j) => (j.g === g ? { ...j, cls: j.cls.filter((c) => c <= n) } : j)) };
}
/** 교시 수·반 수를 줄여 함께 지워지는 것(다시 늘려도 돌아오지 않으므로 화면이 먼저 묻는다). 없으면 undefined */
export function shrinkLoss(d: ITtDraft, next: ITtDraft): string | undefined {
  const ts = staffOf(d);
  const jobs = d.jobs.filter((j, i) => j.cls.length > next.jobs[i].cls.length).length;
  const no = ts.filter((t) => (d.no[t] || []).length > (next.no[t] || []).length).length;
  const fixed = d.fixed.filter((f) => next.fixed.indexOf(f) < 0).map((f) => `'${f.name}'`);
  const slots = (l: ITtDraft['avoid']): number => (l || []).reduce((k, v) => k + v.slots.length, 0);
  const avoid = slots(d.avoid) > slots(next.avoid);
  const l = [jobs ? `그 반에 적은 수업 ${jobs}개` : '', no ? `선생님 ${no}명의 못 하는 시간` : '', avoid ? '과목이 피할 시간' : '', fixed.length ? `정해진 수업 ${fixed.join(', ')}` : ''].filter((x) => !!x);
  return l.length ? l.join(', ') : undefined;
}

/** 저장한 파일이 이 모양인지(손으로 고쳤거나 끊긴 파일이면 undefined) */
export function readDraft(x: unknown): ITtDraft | undefined {
  const d = x as ITtDraft;
  if (!d || typeof d !== 'object' || !Array.isArray(d.jobs) || !Array.isArray(d.periods) || !d.classes) return undefined;
  const e = emptyDraft();
  const jobs = d.jobs.filter((j) => j && typeof j.t === 'string' && Array.isArray(j.cls) && Array.isArray(j.blk) && j.h > 0);
  return { ...e, ...d, v: 1, lunch: d.lunch > 0 ? d.lunch : e.lunch, jobs, names: Array.isArray(d.names) ? d.names.filter((t) => typeof t === 'string' && !!t) : [], no: d.no || {}, fixed: Array.isArray(d.fixed) ? d.fixed : [], rooms: Array.isArray(d.rooms) ? d.rooms : [], avoid: Array.isArray(d.avoid) ? d.avoid.filter((x) => x && Array.isArray(x.slots)) : [], rules: { ...e.rules, ...(d.rules || {}) } };
}

/** 요일의 교시 수를 바꾼다(줄이면 없어진 칸의 못 하는 시간·피하는 시간·정해진 수업도 뺀다). grow = 그날이나 그날 오후를 통째로 비우던 분은 늘어난 교시도 비운다(말로 한 번에 바꿀 때만. 단추로 하나씩 오르내릴 때는 켜지 않는다) */
export function withPeriods(d: ITtDraft, q: number, n: number, grow: boolean = false): ITtDraft {
  const ok = (s: string): boolean => slotOf(s).d !== q || slotOf(s).p <= n;
  const was = Array.from({ length: d.periods[q] }, (_, i) => slotKey(q, i + 1)).slice(d.periods[q] > d.lunch ? d.lunch : 0);
  const more = Array.from({ length: grow ? Math.max(0, n - d.periods[q]) : 0 }, (_, i) => slotKey(q, d.periods[q] + i + 1));
  const fit = (l: string[]): string[] => l.filter(ok).concat(more.length && was.length && was.every((s) => l.indexOf(s) >= 0) ? more.filter((s) => l.indexOf(s) < 0) : []);
  const no: ITtDraft['no'] = {};
  Object.keys(d.no).forEach((t) => (no[t] = fit(d.no[t])));
  const avoid = (d.avoid || []).map((x) => ({ ...x, slots: fit(x.slots) })).filter((x) => x.slots.length);
  return { ...d, avoid, periods: d.periods.map((x, i) => (i === q ? n : x)), no, fixed: d.fixed.filter((f) => ok(slotKey(f.day, f.period))) };
}

/** [1,2,3,5] → '1~3, 5' */
export function rangeText(l: number[]): string {
  const s = l.slice().sort((a, b) => a - b);
  const out: string[] = [];
  for (let i = 0; i < s.length; ) {
    let k = i;
    while (k + 1 < s.length && s[k + 1] === s[k] + 1) k++;
    out.push(k === i ? `${s[i]}` : `${s[i]}~${s[k]}`);
    i = k + 1;
  }
  return out.join(', ');
}
/** '1~3, 5' → [1,2,3,5]. 못 읽으면 undefined */
export function parseRange(t: string): number[] | undefined {
  const out: number[] = [];
  for (const x of t.replace(/반/g, '').split(/[,·\s]+/).filter((y) => y)) {
    const m = /^(\d{1,2})(?:[~-](\d{1,2}))?$/.exec(x);
    if (!m) return undefined;
    const a = Number(m[1]);
    const b = Number(m[2] || m[1]);
    if (a < 1 || b < a) return undefined;
    for (let i = a; i <= b; i++) if (out.indexOf(i) < 0) out.push(i);
  }
  return out.length ? out.sort((a, b) => a - b) : undefined;
}

/** 칸들을 읽기 쉬운 글로: '수 1~4교시', '매일 1교시' */
export function slotsText(d: ITtDraft, slots: string[]): string {
  const by: { [ps: string]: number[] } = {};
  d.periods.forEach((_, q) => {
    const ps = slots.map(slotOf).filter((x) => x.d === q).map((x) => x.p);
    if (!ps.length) return;
    const all = ps.length >= d.periods[q];
    const k = all ? '하루 종일' : `${rangeText(ps)}교시`;
    (by[k] = by[k] || []).push(q);
  });
  return Object.keys(by)
    .map((k) => `${by[k].length === d.periods.filter((n) => n > 0).length ? '매일' : by[k].map((q) => DAYS[q]).join('·')} ${k}`)
    .join(', ');
}
