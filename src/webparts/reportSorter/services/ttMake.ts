import { DAYS, ISchedule, dayCount, parseClassName, parseClassSlot, parseTeacherSlot, slotTexts } from './schedule';
import { findSameName, homonymBases } from './names';

/**
 * 시간표 짜기(관리자만, 사용자 요청 2026-12-25): 선생님별 시수와 조건으로 새 학기 시간표 초안을 만든다.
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
  jobs: ITtJob[];
  /** 선생님 → 수업을 못 하는 칸('요일-교시') */
  no: { [t: string]: string[] };
  fixed: ITtFixed[];
  rooms: ITtRoom[];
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
export const unitsOf = (j: ITtJob): number => (isBlk(j) ? j.blk.length : j.cls.length);
export const hoursOfJob = (j: ITtJob): number => j.h * unitsOf(j);

export const DEFAULT_RULES: ITtRules = { once: true, maxDay: 5, maxRun: 3, even: true };
export function emptyDraft(): ITtDraft {
  return { v: 1, classes: { 1: 10, 2: 10, 3: 10 }, periods: [7, 7, 6, 7, 5], jobs: [], no: {}, fixed: [], rooms: [], rules: { ...DEFAULT_RULES } };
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
export function fixedAt(d: ITtDraft, g: number, slot: string): ITtFixed | undefined {
  return d.fixed.find((f) => f.grades.indexOf(g) >= 0 && slotKey(f.day, f.period) === slot);
}
/** 그 학년이 수업을 넣을 수 있는 칸(정해진 수업을 뺀 칸) */
export const openSlots = (d: ITtDraft, g: number): string[] => allSlots(d).filter((s) => !fixedAt(d, g, s));

export function teachersOf(d: ITtDraft): string[] {
  const seen: { [t: string]: boolean } = {};
  d.jobs.forEach((j) => (seen[j.t] = true));
  return Object.keys(seen).sort((a, b) => a.localeCompare(b, 'ko'));
}
export const jobsOf = (d: ITtDraft, t: string): ITtJob[] => d.jobs.filter((j) => j.t === t);
export const teacherHours = (d: ITtDraft, t: string): number => jobsOf(d, t).reduce((a, j) => a + hoursOfJob(j), 0);

/** 학년의 묶음마다 일주일 시간(그 묶음 수업 가운데 가장 긴 것) */
export function blocksOf(d: ITtDraft, g: number): { b: string; h: number; n: number }[] {
  const by: { [b: string]: { h: number; n: number } } = {};
  d.jobs.forEach((j) => {
    if (j.g !== g) return;
    j.blk.forEach((b) => {
      const x = (by[b] = by[b] || { h: 0, n: 0 });
      const parts = j.parts && j.parts[b];
      x.h = Math.max(x.h, parts && parts.length ? Math.max(...parts) + 1 : j.h);
      x.n++;
    });
  });
  return Object.keys(by).sort().map((b) => ({ b, ...by[b] }));
}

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
  /** 반 수업이면 반 */
  c?: number;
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
      if (job) add(job.t, s, { job, c });
    });
  });
  d.jobs.forEach((job) => job.blk.forEach((b) => blockSlots(plan, job, b).forEach((s) => add(job.t, s, { job, b }))));
  return out;
}
export const seatRoom = (x: ITtSeat): string => (x.b ? (x.job.rooms && x.job.rooms[x.b]) || `${x.job.g}학년` : roomNo(x.job.g, x.c!));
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
      if (long) a.rule.push(`${t} ${DAYS[q]}요일 이어서 ${d.rules.maxRun}시간 넘음`);
      if (sum > d.rules.maxDay) a.rule.push(`${t} ${DAYS[q]}요일 ${sum}시간`);
    });
  });
  const jm = jobMap(d);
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
          const k = `${j.sub}|${slotOf(s).d}`;
          day[k] = (day[k] || 0) + 1;
        }
        if (slots.indexOf(s) < 0) a.cls.push(`${nm}: 없는 교시`);
        if (fixedAt(d, g, s)) a.cls.push(`${nm}: ${fixedAt(d, g, s)!.name}과 겹침`);
        if (blockAt(plan, g, s)) a.cls.push(`${nm}: ${blockAt(plan, g, s)} 묶음과 겹침`);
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
    });
  });
  (only ? [] : d.jobs).forEach((j) => {
    j.cls.forEach((c) => {
      const miss = plan.miss.filter((m) => m.job === j.id && m.c === c).reduce((x, m) => x + m.n, 0);
      const n = put[`${j.id}|${c}`] || 0;
      a.placed += n;
      a.total += j.h;
      if (n + miss !== j.h) a.count.push(`${clsName(j.g, c)} ${j.sub}(${j.t}) ${n}/${j.h}시간`);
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
/** 이 반이 이 과목을 하루에 몇 번까지(일주일 시간이 수업 있는 날보다 많으면 두 번) */
export function perDay(d: ITtDraft, g: number, c: number, sub: string): number {
  const h = d.jobs.reduce((a, j) => a + (j.g === g && j.sub === sub && j.cls.indexOf(c) >= 0 ? j.h : 0), 0);
  const days = d.periods.filter((n) => n > 0).length || 1;
  return Math.max(1, Math.ceil(h / days));
}
function roomUse(d: ITtDraft, plan: ITtPlan, r: ITtRoom, s: string, seats: { [t: string]: { [slot: string]: ITtSeat[] } }): number {
  let n = 0;
  Object.keys(seats).forEach((t) => (seats[t][s] || []).forEach((x) => r.subs.indexOf(x.job.sub) >= 0 && n++));
  return n;
}

/** 시수·조건이 그대로인지 견주는 지문(결과·순서는 뺌) */
export function draftSum(d: ITtDraft): string {
  const jobs = d.jobs.map((j) => JSON.stringify([j.id, j.t, j.sub, j.g, j.cls.slice().sort((a, b) => a - b), j.blk.slice().sort(), j.h, j.parts || 0])).sort();
  const no = Object.keys(d.no).filter((t) => d.no[t].length).sort().map((t) => [t, d.no[t].slice().sort()]);
  const t = JSON.stringify([d.classes, d.periods, jobs, no, d.fixed, d.rooms, d.rules]);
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
  const cells = plan.cells[clsKey(j.g, m.c)] || {};
  const free = openSlots(d, j.g).filter((s) => !cells[s] && !blockAt(plan, j.g, s));
  const seats = teacherSeats(d, plan)[j.t] || {};
  const no = d.no[j.t] || [];
  if (free.length && free.length <= 3) {
    const parts = free.map((s) => `${slotName(s)}(${seats[s] ? `${seatRoom(seats[s][0])} 수업` : no.indexOf(s) >= 0 ? '못 하는 시간' : '다른 조건'})`);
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
  /** 겹치지 않게 같은 두 시간을 함께 맞바꾸는 다른 반 */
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
function swapCell(cells: { [slot: string]: string }, a: string, b: string): void {
  const x = cells[a];
  const y = cells[b];
  if (y) cells[a] = y;
  else delete cells[a];
  if (x) cells[b] = x;
  else delete cells[b];
}
/** 고른 수업을 to 칸으로 옮긴 결과(그 칸에 있던 수업은 원래 칸으로). 옮길 수 없는 칸이면 undefined */
export function movePlan(d: ITtDraft, plan: ITtPlan, pick: ITtPick, to: string): ITtPlan | undefined {
  const { g, c } = pick;
  if (allSlots(d).indexOf(to) < 0 || fixedAt(d, g, to) || pick.slot === to) return undefined;
  const p = clonePlan(plan);
  const mine = (p.cells[clsKey(g, c)] = p.cells[clsKey(g, c)] || {});
  if (pick.miss) {
    if (blockAt(plan, g, to)) return undefined;
    const i = p.miss.findIndex((m) => m.job === pick.miss && m.c === c && m.n > 0);
    if (i < 0) return undefined;
    // 그 칸에 수업이 있으면 이 반의 빈 칸으로 옮긴다(빈 칸이 없으면 못 넣음)
    if (mine[to]) {
      const seats = teacherSeats(d, plan);
      const y = jobMap(d)[mine[to]];
      const free = openSlots(d, g).filter((s) => !mine[s] && !blockAt(plan, g, s));
      const good = free.find((s) => y && !(seats[y.t] && seats[y.t][s]) && (d.no[y.t] || []).indexOf(s) < 0) || free[0];
      if (!good) return undefined;
      swapCell(mine, to, good);
    }
    mine[to] = pick.miss;
    if (p.miss[i].n > 1) p.miss[i].n--;
    else p.miss.splice(i, 1);
    return p;
  }
  const from = pick.slot!;
  const b1 = blockAt(plan, g, from);
  const b2 = blockAt(plan, g, to);
  if (!b1 && b2) return undefined;
  if (b1) {
    // 묶음은 그 학년 모든 반이 함께
    const move = (b: string | undefined, a: string, z: string): void => {
      if (b) p.blocks[`${g}${b}`] = p.blocks[`${g}${b}`].map((s) => (s === a ? z : s));
    };
    if (b1 === b2) return undefined;
    move(b1, from, to);
    move(b2, to, from);
    for (let k = 1; k <= d.classes[g]; k++) swapCell((p.cells[clsKey(g, k)] = p.cells[clsKey(g, k)] || {}), from, to);
    return p;
  }
  if (!mine[from]) return undefined;
  swapCell(mine, from, to);
  return p;
}

/** 함께 바꿀 수 있는 반 수(이보다 많으면 너무 크게 바뀜) */
const CHAIN_MAX = 6;
/**
 * 한 반의 두 시간을 맞바꾸면 선생님이 겹칠 때, 그 선생님이 가르치는 다른 반도 같은 두 시간을 맞바꿔 겹침을 없앤다.
 * 묶음·정해진 수업·못 하는 시간에 걸리면 undefined
 */
function chainPlan(d: ITtDraft, plan: ITtPlan, pick: ITtPick, to: string, seats: { [t: string]: { [slot: string]: ITtSeat[] } }): { plan: ITtPlan; also: string[] } | undefined {
  const from = pick.slot!;
  const jm = jobMap(d);
  const p = clonePlan(plan);
  const seen = [clsKey(pick.g, pick.c)];
  for (let i = 0; i < seen.length; i++) {
    if (i > CHAIN_MAX) return undefined;
    const g = Number(seen[i].charAt(0));
    if (fixedAt(d, g, from) || fixedAt(d, g, to) || blockAt(plan, g, from) || blockAt(plan, g, to)) return undefined;
    const cells = (p.cells[seen[i]] = p.cells[seen[i]] || {});
    for (const [s, z] of [[from, to], [to, from]]) {
      const j = jm[cells[s]];
      if (!j) continue;
      if ((d.no[j.t] || []).indexOf(z) >= 0) return undefined;
      for (const x of (seats[j.t] || {})[z] || []) {
        if (x.b) return undefined;
        const k = clsKey(x.job.g, x.c!);
        if (seen.indexOf(k) < 0) seen.push(k);
      }
    }
    swapCell(cells, from, to);
  }
  return { plan: p, also: seen.slice(1) };
}

const fresh = (a: string[], b: string[]): string | undefined => b.find((x) => a.indexOf(x) < 0);
const ruleText = (r: string): string => r.replace(/^(\d)학년 (\d+)반 (\S+)요일 (.+) (\d+)번$/, (_, g, c, q, sub, n) => `${roomNo(Number(g), Number(c))} ${q} ${sub} ${n}번`);

/** 옮긴 뒤 새로 생기는 문제로 옮겨도 되는지 가린다. before = 지금 시간표를 모두 검사한 것(여러 칸을 볼 때 한 번만 세게) */
export function checkMove(d: ITtDraft, plan: ITtPlan, pick: ITtPick, to: string, before?: ITtAudit): ITtMove {
  const { g, c } = pick;
  const mine = pick.miss ? undefined : blockAt(plan, g, pick.slot!);
  const theirs = blockAt(plan, g, to);
  if (fixedAt(d, g, to)) return { kind: 'no', why: fixedAt(d, g, to)!.name };
  if (!mine && theirs) return { kind: 'no', why: '선택과목 묶음' };
  if (mine && mine === theirs) return { kind: 'no', why: '같은 묶음' };
  const jm = jobMap(d);
  const cells = plan.cells[clsKey(g, c)] || {};
  const x = jm[pick.miss || cells[pick.slot!]];
  const y = jm[cells[to]];
  if (!mine && !pick.miss && x && y && x.t === y.t && x.sub === y.sub) return { kind: 'no', why: '같은 수업' };
  const next = movePlan(d, plan, pick, to);
  if (!next) return { kind: 'no', why: pick.miss ? '이 반에 빈 칸이 없음' : '옮길 수 없음' };
  const was = before || auditPlan(d, plan);
  const seats = teacherSeats(d, plan);
  const look = (p: ITtPlan, cls: string[]): ITtAudit => {
    const t: string[] = [];
    const add = (id: string | undefined): void => {
      if (id && jm[id] && t.indexOf(jm[id].t) < 0) t.push(jm[id].t);
    };
    cls.forEach((k) => (pick.miss ? Object.keys(p.cells[k] || {}) : [pick.slot!, to]).forEach((s) => add((p.cells[k] || {})[s])));
    if (mine || theirs) d.jobs.forEach((j) => j.g === g && (j.blk.indexOf(mine || '') >= 0 || j.blk.indexOf(theirs || '') >= 0) && add(j.id));
    return auditPlan(d, p, { t, cls });
  };
  const all = Array.from({ length: d.classes[g] }, (_, i) => clsKey(g, i + 1));
  const rate = (p: ITtPlan, a: ITtAudit, also?: string[]): ITtMove => {
    const rule = fresh(was.rule, a.rule);
    return rule ? { kind: 'warn', why: ruleText(rule), plan: p, also } : { kind: 'ok', plan: p, also };
  };
  const now = look(next, mine ? all : [clsKey(g, c)]);
  const clash = fresh(was.clash, now.clash);
  const no = fresh(was.no, now.no);
  const cls = fresh(was.cls, now.cls);
  if (!clash && !no && !cls) return rate(next, now);
  if (clash && !no && !cls && !mine && !pick.miss) {
    const chain = chainPlan(d, plan, pick, to, seats);
    if (chain) {
      const a = look(chain.plan, [clsKey(g, c)].concat(chain.also));
      if (!fresh(was.clash, a.clash) && !fresh(was.no, a.no) && !fresh(was.cls, a.cls)) return rate(chain.plan, a, chain.also);
    }
  }
  if (clash) {
    // 이미 있던 수업의 자리(옮긴 반이 아닌 곳)를 알려 준다
    const m = /^(.+) \S+ \d+교시: (.+)$/.exec(clash);
    const own = mine ? '' : roomNo(g, c);
    const room = m && m[2].split(', ').find((r) => r !== own);
    return { kind: 'no', why: m ? `${m[1]} ${room} 수업` : '선생님 겹침' };
  }
  if (no) return { kind: 'no', why: `${no.replace(/ \S+ \d+교시$/, '')} 못 하는 시간` };
  return { kind: 'no', why: '넣을 수 없는 칸' };
}

// ---------------------------------------------------------------- 지금 쓰는 시간표에서 채우기

/** 체육관을 함께 쓸 만한 과목 */
const PE = /체육|스포|운동|체탐|체능/;

/** 지금 쓰는 시간표를 세어 시수·정해진 수업·묶음을 채운다. notes는 사람이 볼 것 */
export function draftFromSchedule(s: ISchedule, keep?: Pick<ITtDraft, 'no' | 'rules'>): { draft: ITtDraft; notes: string[] } {
  if (!s.cls) throw new Error('선생님 통합 자료에 학급 시간표가 없어 채울 수 없습니다.');
  const notes: string[] = [];
  const d = emptyDraft();
  d.classes = {};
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
  /** 반 수업: 선생님|학년|과목 → 반 → 시간 */
  const own: { [k: string]: { [c: number]: number } } = {};
  /** 학년|묶음 → 칸들 */
  const blk: { [k: string]: string[] } = {};
  const blkAt: { [k: string]: boolean } = {};
  const noT: { [k: string]: number[] } = {};
  const two: { [k: string]: string[] } = {};
  const unknown: string[] = [];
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
        o[x.c] = (o[x.c] || 0) + 1;
        const w = `${t}|${at}`;
        (two[w] = two[w] || []).push(clsName(x.g, x.c));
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
  const both = Object.keys(two).filter((k) => two[k].length > 1);
  if (both.length) {
    const who = both.map((k) => k.split('|')[0]).filter((t, i, l) => l.indexOf(t) === i);
    notes.push(`${who.slice(0, 5).join(', ')} 선생님은 두 반을 함께 가르치는 시간이 있습니다(합반). 합반은 아직 따로 세니 시수를 확인해 주세요.`);
  }
  if (unknown.length) notes.push(`교사 시간표에 없는 이름이 있습니다: ${unknown.slice(0, 5).join(', ')}${unknown.length > 5 ? ` 외 ${unknown.length - 5}명` : ''}`);
  // 선생님·과목이 같고 시간이 같은 반은 한 줄로
  Object.keys(own).forEach((k) => {
    const [t, g, sub] = k.split('|');
    const byH: { [h: number]: number[] } = {};
    Object.keys(own[k]).forEach((c) => (byH[own[k][Number(c)]] = byH[own[k][Number(c)]] || []).push(Number(c)));
    Object.keys(byH).forEach((h) => d.jobs.push({ id: newJobId(), t, sub, g: Number(g), cls: byH[Number(h)].sort((a, b) => a - b), blk: [], h: Number(h) }));
  });
  // 묶음 수업은 교사 시간표에서(강의실·과목)
  Object.keys(blk).forEach((k) => blk[k].sort(bySlot));
  const bj: { [k: string]: { [b: string]: { at: number[]; room: string } } } = {};
  let lost = 0;
  (s.teacher ? s.teacher.rows : []).forEach((r) =>
    r.slots.forEach((q) => {
      if (q.day >= days) return;
      const at = slotKey(q.day, q.period);
      slotTexts(q).forEach((text) => {
        const p = parseTeacherSlot(text);
        if (!p.block) return;
        const gs = Object.keys(d.classes).map(Number).filter((g) => blkAt[`${g}|${p.block}|${at}`]);
        const byRoom = Number(((p.room || '').match(/^([123])\d{2}$/) || [])[1]);
        const g = gs.length === 1 ? gs[0] : gs.indexOf(byRoom) >= 0 ? byRoom : gs[0];
        if (!g) {
          lost++;
          return;
        }
        const x = (bj[`${r.name}|${g}|${p.subject}`] = bj[`${r.name}|${g}|${p.subject}`] || {});
        const y = (x[p.block] = x[p.block] || { at: [], room: p.room || '' });
        y.at.push(blk[`${g}|${p.block}`].indexOf(at));
      });
    })
  );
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
  const empty = Object.keys(blk).filter((k) => !d.jobs.some((j) => j.g === Number(k.split('|')[0]) && j.blk.indexOf(k.split('|')[1]) >= 0));
  if (empty.length) notes.push(`${empty.map((k) => k.replace('|', '학년 ')).join(', ')} 묶음은 맡은 선생님을 찾지 못했습니다.`);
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
  if (subs.length) d.rooms.push({ name: '체육', subs: subs.sort(), max: Math.max(1, ...Object.keys(pe).map((k) => pe[k])) });
  // 지금 시간표가 이미 넘는 규칙은 그만큼 풀어 둔다(처음부터 못 짜는 조건이 되지 않게)
  d.rules = { ...DEFAULT_RULES, ...(keep ? keep.rules : {}) };
  if (keep) {
    const ts = teachersOf(d);
    Object.keys(keep.no).forEach((t) => ts.indexOf(t) >= 0 && (d.no[t] = keep.no[t].slice()));
  }
  sortJobs(d);
  return { draft: d, notes };
}
export function sortJobs(d: ITtDraft): void {
  d.jobs.sort((a, b) => a.t.localeCompare(b.t, 'ko') || a.g - b.g || Number(isBlk(a)) - Number(isBlk(b)) || a.sub.localeCompare(b.sub, 'ko'));
}

/** 저장한 파일이 이 모양인지(손으로 고쳤거나 끊긴 파일이면 undefined) */
export function readDraft(x: unknown): ITtDraft | undefined {
  const d = x as ITtDraft;
  if (!d || typeof d !== 'object' || !Array.isArray(d.jobs) || !Array.isArray(d.periods) || !d.classes) return undefined;
  const e = emptyDraft();
  const jobs = d.jobs.filter((j) => j && typeof j.t === 'string' && Array.isArray(j.cls) && Array.isArray(j.blk) && j.h > 0);
  return { ...e, ...d, v: 1, jobs, no: d.no || {}, fixed: Array.isArray(d.fixed) ? d.fixed : [], rooms: Array.isArray(d.rooms) ? d.rooms : [], rules: { ...e.rules, ...(d.rules || {}) } };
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
