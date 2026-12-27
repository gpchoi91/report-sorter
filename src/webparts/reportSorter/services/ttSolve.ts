import { ITtDraft, ITtMiss, ITtPlan, allSlots, avoidOf, blockPerDay, blocksOf, canPair, clsKey, draftSum, fixedAt, gradesOf, isJoin, pairsOf, perDay, slotOf } from './ttMake';

/**
 * 시간표 짜기 풀이: 자리를 하나씩 맞바꾸며 겹침을 줄여 가는 방법(담금질).
 * 처음에는 나빠지는 바꾸기도 받아들이다가 차츰 좋아지는 것만 받는다. 화면이 멈추지 않게 step(밀리초)만큼씩 돈다.
 * (2026-12-25: 무료 풀이 도구 OR-Tools CP-SAT의 브라우저판도 시험했으나, 브라우저에서 쓸 수 있는 한 갈래짜리로는
 *  30개 반·900시간을 1분 안에 풀지 못했고 6MB를 더 받아야 해서 쓰지 않았다)
 */

const W_CLASH = 30;
const W_NO = 30;
const W_BLOCK = 90;
const W_BENCH = 34;
const W_ONCE = 8;
const W_RUN = 5;
const W_DAY = 6;
const W_ROOM = 20;
const W_BLOCKDAY = 25;
const W_PAIR = 16;
const W_BLOCKPAIR = 40;
/** 반마다 빈 칸 말고 '못 넣음'으로 잠시 빼 둘 수 있는 자리 */
const BENCH = 2;
/** 처음 온도, 다시 데울 때의 온도(번갈아), 식힌 온도 */
const HOT = 20;
const WARM = [8, 5];
const COLD = 0.22;
/**
 * 지금 시간표에서 조금만 고칠 때(말로 고치기): 자리가 달라진 수업 하나의 벌점.
 * 온도가 높으면 상관없는 수업까지 흩어지므로 식은 채로 시작하고, 못 넣은 수업이 늘었을 때만 데운다
 */
const W_MOVED = 1.2;
const NEAR_HOT = 0.7;
const NEAR_COOL = [0.5, 0.7];
const NEAR_WARM = [4, 2.5];
/** 멀리까지 찾는 일꾼(여럿이 함께 돌 때 하나): 많이 옮기더라도 못 넣는 수업이 적은 길을 찾는다 */
const WIDE_HOT = 4;
const WIDE_WARM = [3, 2];

export interface ITtProgress {
  /** 못 넣은 시간(지금까지 가장 좋은 것) */
  miss: number;
  done: boolean;
}

interface ILesson {
  /** 선생님 번호 */
  t: number;
  /** 과목 번호(반 안에서) */
  k: number;
  /** 함께 쓰는 곳 번호(-1 없음) */
  r: number;
  job: string;
  /** 두 시간 이어서 하는 것이 있는 수업 */
  pr: boolean;
  /** 합반이면 함께 하는 반 번호들(없으면 undefined) */
  grp?: number[];
  /** 선생님 자리를 차지하는 것으로 셀 반인가(합반은 첫 반만) */
  lead: boolean;
  /** 이 과목이 피할 칸(1이면 넣지 않음) */
  av?: Uint8Array;
}
interface IPair {
  job: string;
  n: number;
}

function rng(seed: number): () => number {
  let a = (seed | 0) + 0x6d2b79f5;
  return () => {
    a = (a + 0x6d2b79f5) | 0;
    let t = Math.imul(a ^ (a >>> 15), 1 | a);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

export class TtSolver {
  private slots: string[];
  private S: number;
  private dayOf: number[] = [];
  /** 요일마다 칸 번호(교시 순) */
  private days: number[][];
  private teachers: string[] = [];
  private no: Uint8Array[] = [];
  private occ: Int16Array[] = [];
  /** occ 가운데 묶음 수업만 */
  private bocc: Int16Array[] = [];
  private hours: number[] = [];
  private first: Uint8Array;
  private last: Uint8Array;
  private capFirst: number[] = [];
  private capLast: number[] = [];
  private roomMax: number[];
  private roomUse: Int16Array[];
  /** 반 */
  private cls: { g: number; c: number; cell: (ILesson | null)[]; cap: number[]; pairs: IPair[] }[] = [];
  /** 학년: 묶음이 있는 칸(-1 없음), 정해진 수업이 있는 칸 */
  private gr: { g: number; from: number; to: number; at: Int16Array; fixed: Uint8Array; open: number[]; blk: { b: string; ts: number[]; rooms: number[]; pair: number; cap: number }[] }[] = [];
  /** 다음 칸과 이어서 쓸 수 있는 칸(점심을 사이에 두지 않음) */
  private next: Uint8Array;
  /** 이어서 하는 수업이 있는 반, 이어서 하는 묶음이 있는 학년 */
  private pairCls: number[] = [];
  private pairGr: number[] = [];
  private cost = 0;
  private best = Infinity;
  private bestCells: (ILesson | null)[][] = [];
  private bestAt: Int16Array[] = [];
  private rnd: () => number;
  private spent = 0;
  private total: number;
  private round = 0;
  /** 조금만 고치기: 반마다 원래 있던 수업(칸 → 수업 id). 없으면 처음부터 짜기 */
  private was?: (string | undefined)[][];
  /** 칸마다 따로 볼 벌점(피할 시간, 옮긴 수업)이 있는가 */
  private spots = false;
  /** 조금만 고치기: 못 넣은 수업이 처음 시간표보다 늘었는가, 처음 시간표의 못 넣은 시간 */
  private stuck = false;
  private miss0 = 0;

  /** ms = 다 합쳐 이만큼 돌고 끝낸다(다 맞으면 일찍 끝남). start를 주면 그 시간표에서 되도록 적게 옮긴다 */
  constructor(private d: ITtDraft, ms: number, seed: number = 1, start?: ITtPlan, private wide: boolean = false) {
    this.total = ms;
    this.rnd = rng(seed);
    this.slots = allSlots(d);
    this.S = this.slots.length;
    this.slots.forEach((s, i) => (this.dayOf[i] = slotOf(s).d));
    this.days = d.periods.map((_, q) => this.slots.map((_s, i) => i).filter((i) => this.dayOf[i] === q));
    this.first = new Uint8Array(this.S);
    this.last = new Uint8Array(this.S);
    this.days.forEach((l) => {
      if (!l.length) return;
      this.first[l[0]] = 1;
      this.last[l[l.length - 1]] = 1;
    });
    this.next = new Uint8Array(this.S);
    this.slots.forEach((s, i) => canPair(d, slotOf(s).d, slotOf(s).p) && (this.next[i] = 1));
    this.roomMax = d.rooms.map((r) => r.max);
    this.roomUse = d.rooms.map(() => new Int16Array(this.S));
    const ti: { [t: string]: number } = {};
    const tOf = (t: string): number => {
      if (ti[t] === undefined) {
        ti[t] = this.teachers.length;
        this.teachers.push(t);
        const no = new Uint8Array(this.S);
        (d.no[t] || []).forEach((s) => {
          const i = this.slots.indexOf(s);
          if (i >= 0) no[i] = 1;
        });
        this.no.push(no);
        this.occ.push(new Int16Array(this.S));
        this.bocc.push(new Int16Array(this.S));
        this.hours.push(0);
      }
      return ti[t];
    };
    const roomOf = (sub: string): number => d.rooms.findIndex((r) => r.subs.indexOf(sub) >= 0);
    gradesOf(d).forEach((g) => {
      const fixed = new Uint8Array(this.S);
      this.slots.forEach((s, i) => fixedAt(d, g, s) && (fixed[i] = 1));
      const open = this.slots.map((_s, i) => i).filter((i) => !fixed[i]);
      const blocks = blocksOf(d, g);
      const blk = blocks.map((x) => {
        const js = d.jobs.filter((j) => j.g === g && j.blk.indexOf(x.b) >= 0);
        // 한 수업을 두 분이 나눠 맡으면 풀이에서는 두 분 모두 그 묶음 시간에 있는 것으로 본다
        const ts = js.map((j) => tOf(j.t)).filter((t, i, l) => l.indexOf(t) === i);
        js.forEach((j) => (this.hours[tOf(j.t)] += x.h));
        return { b: x.b, ts, rooms: js.map((j) => roomOf(j.sub)).filter((r) => r >= 0), pair: x.pair, cap: blockPerDay(d, x) };
      });
      const at = new Int16Array(this.S).fill(-1);
      const list: number[] = [];
      blocks.forEach((x, i) => {
        for (let n = 0; n < x.h; n++) list.push(i);
      });
      if (list.length > open.length) throw new Error(`${g}학년 선택과목 묶음이 넣을 수 있는 칸보다 많습니다.`);
      if (start) {
        // 묶음은 있던 칸에 그대로, 새로 생긴 시간만 남은 칸에
        const rest: number[] = [];
        blocks.forEach((x, i) => {
          const had = (start.blocks[`${g}${x.b}`] || []).map((s) => this.slots.indexOf(s)).filter((s) => s >= 0 && !fixed[s] && at[s] < 0).slice(0, x.h);
          had.forEach((s) => (at[s] = i));
          for (let n = had.length; n < x.h; n++) rest.push(i);
        });
        this.shuffle(open.filter((s) => at[s] < 0)).slice(0, rest.length).forEach((s, i) => (at[s] = rest[i]));
      } else this.shuffle(open.slice()).slice(0, list.length).forEach((s, i) => (at[s] = list[i]));
      const from = this.cls.length;
      const free = open.filter((s) => at[s] < 0);
      /** 반마다 넣을 수업과 과목 */
      const own: { ks: string[]; lessons: ILesson[]; pairs: IPair[] }[] = [];
      for (let c = 1; c <= d.classes[g]; c++) own.push({ ks: [], lessons: [], pairs: [] });
      const n = own.length;
      // 합반은 함께 하는 반이 늘 같은 칸에 있어야 하므로 먼저 놓는다. 자리 번호 = 빈 칸들, 그다음은 '못 넣음' 자리
      const joint: { [index: number]: ILesson }[] = own.map(() => ({}));
      let jointN = 0;
      d.jobs.forEach((j) => {
        if (j.g !== g || !j.cls.length || j.blk.length) return;
        const cls = j.cls.filter((c) => c <= n);
        if (!cls.length) return;
        const grp = isJoin(j) && cls.length > 1 ? cls.map((c) => from + c - 1) : undefined;
        const t = tOf(j.t);
        const pair = pairsOf(j);
        this.hours[t] += j.h * (grp ? 1 : cls.length);
        const avs = avoidOf(d, j);
        const av = avs.length ? new Uint8Array(this.S) : undefined;
        if (av) {
          this.slots.forEach((s, i) => avs.indexOf(s) >= 0 && (av[i] = 1));
          this.spots = true;
        }
        const mk = (c: number): ILesson => {
          const o = own[c - 1];
          if (o.ks.indexOf(j.sub) < 0) o.ks.push(j.sub);
          return { t, k: o.ks.indexOf(j.sub), r: roomOf(j.sub), job: j.id, pr: pair > 0, grp, lead: !grp || c === cls[0], av };
        };
        cls.forEach((c) => pair && own[c - 1].pairs.push({ job: j.id, n: pair }));
        if (!grp) {
          cls.forEach((c) => {
            for (let x = 0; x < j.h; x++) own[c - 1].lessons.push(mk(c));
          });
          return;
        }
        const had = start ? cls.map((c) => start.cells[clsKey(g, c)] || {}) : [];
        const back = start ? free.map((s, k) => (had.every((row) => row[this.slots[s]] === j.id) ? k : -1)).filter((k) => k >= 0) : [];
        for (let x = 0; x < j.h; x++) {
          let k = x < back.length ? back[x] : Math.floor(this.rnd() * free.length);
          for (let tries = 0; tries < free.length && cls.some((c) => !!joint[c - 1][k]); tries++) k = (k + 1) % free.length;
          if (!free.length || cls.some((c) => !!joint[c - 1][k])) k = free.length + jointN++;
          cls.forEach((c) => (joint[c - 1][k] = mk(c)));
        }
      });
      // '못 넣음' 자리 수는 그 학년 모든 반이 같게(합반이 같은 번호로 함께 옮겨 다니게)
      const bench = Math.max(BENCH, ...own.map((o, i) => o.lessons.length + Object.keys(joint[i]).length - free.length)) + jointN;
      own.forEach((o, i) => {
        const cell: (ILesson | null)[] = new Array(this.S + bench).fill(null);
        const spot = (k: number): number => (k < free.length ? free[k] : this.S + k - free.length);
        Object.keys(joint[i]).forEach((k) => (cell[spot(Number(k))] = joint[i][Number(k)]));
        const had = start && start.cells[clsKey(g, i + 1)];
        const left = !had
          ? o.lessons
          : o.lessons.filter((l) => {
              const s = free.find((f) => !cell[f] && had[this.slots[f]] === l.job);
              if (s !== undefined) cell[s] = l;
              return s === undefined;
            });
        let k = 0;
        this.shuffle(left).forEach((l) => {
          while (cell[spot(k)]) k++;
          cell[spot(k)] = l;
        });
        if (o.pairs.length) this.pairCls.push(this.cls.length);
        this.cls.push({ g, c: i + 1, cell, cap: o.ks.map((x) => perDay(d, g, i + 1, x)), pairs: o.pairs });
      });
      if (blk.some((x) => x.pair > 0)) this.pairGr.push(this.gr.length);
      this.gr.push({ g, from, to: this.cls.length, at, fixed, open, blk });
    });
    const nf = this.first.reduce((a, x) => a + x, 0) / Math.max(1, this.S);
    this.hours.forEach((h, t) => {
      this.capFirst[t] = Math.ceil(h * nf);
      this.capLast[t] = Math.ceil(h * nf);
    });
    if (start) {
      this.spots = true;
      this.miss0 = start.miss.reduce((a, m) => a + m.n, 0);
      this.was = this.cls.map((c) => {
        const row = start.cells[clsKey(c.g, c.c)] || {};
        return this.slots.map((s) => row[s]);
      });
    }
    this.fill();
    this.cost = this.full();
    this.keep();
  }

  private shuffle<T>(l: T[]): T[] {
    for (let i = l.length - 1; i > 0; i--) {
      const j = Math.floor(this.rnd() * (i + 1));
      const x = l[i];
      l[i] = l[j];
      l[j] = x;
    }
    return l;
  }
  /** 자리에 맞춰 선생님·함께 쓰는 곳의 차지함을 다시 센다 */
  private fill(): void {
    this.occ.forEach((o) => o.fill(0));
    this.bocc.forEach((o) => o.fill(0));
    this.roomUse.forEach((o) => o.fill(0));
    this.cls.forEach((c) => c.cell.forEach((l, s) => s < this.S && this.put(l, s, 1)));
    this.gr.forEach((g) => g.at.forEach((b, s) => this.putBlock(g, b, s, 1)));
  }
  private put(l: ILesson | null, s: number, n: number): void {
    if (!l || s >= this.S) return;
    if (l.lead) this.occ[l.t][s] += n;
    if (l.r >= 0) this.roomUse[l.r][s] += n;
  }
  private putBlock(g: TtSolver['gr'][number], b: number, s: number, n: number): void {
    if (b < 0) return;
    const x = g.blk[b];
    for (const t of x.ts) {
      this.occ[t][s] += n;
      this.bocc[t][s] += n;
    }
    for (const r of x.rooms) this.roomUse[r][s] += n;
  }

  // ---- 벌점(작을수록 좋음)
  private costTD(t: number, q: number): number {
    const o = this.occ[t];
    const no = this.no[t];
    const bo = this.bocc[t];
    const l = this.days[q];
    const { maxRun, maxDay } = this.d.rules;
    let c = 0;
    let run = 0;
    let n = 0;
    for (let i = 0; i < l.length; i++) {
      const v = o[l[i]];
      if (v) {
        n += v;
        if (++run > maxRun) c += W_RUN;
        if (v > 1) c += W_CLASH * (v - 1);
        if (no[l[i]]) c += W_NO;
        // 묶음은 한 수업만 뺄 수 없으므로 묶음끼리 겹치거나 못 하는 시간에 든 것을 훨씬 나쁘게 본다
        const b = bo[l[i]] + (no[l[i]] ? 1 : 0);
        if (b > 1) c += W_BLOCK * (b - 1);
      } else run = 0;
    }
    if (n > maxDay) c += W_DAY * (n - maxDay);
    return c;
  }
  private costEven(t: number): number {
    if (!this.d.rules.even) return 0;
    const o = this.occ[t];
    let f = 0;
    let z = 0;
    for (const l of this.days) {
      if (!l.length) continue;
      if (o[l[0]]) f++;
      if (o[l[l.length - 1]]) z++;
    }
    const a = Math.max(0, f - this.capFirst[t]);
    const b = Math.max(0, z - this.capLast[t]);
    return 0.4 * (a * a + b * b);
  }
  private costCD(i: number, q: number): number {
    if (!this.d.rules.once) return 0;
    const { cell, cap } = this.cls[i];
    const l = this.days[q];
    let c = 0;
    for (let a = 0; a < l.length; a++) {
      const x = cell[l[a]];
      if (!x) continue;
      // 이어서 하는 두 시간은 한 번으로 센다
      const two = this.twoAt(cell, l, a);
      let n = 1;
      for (let b = 0; b < a; b++) {
        const y = cell[l[b]];
        if (!y) continue;
        if (y.k === x.k) n++;
        if (this.twoAt(cell, l, b)) b++;
      }
      if (n > cap[x.k]) c += W_ONCE;
      if (two) a++;
    }
    return c;
  }
  /** 그날 a번째 칸부터 두 시간을 이어서 하는가 */
  private twoAt(cell: (ILesson | null)[], l: number[], a: number): boolean {
    const x = cell[l[a]];
    if (!x || !x.pr || !this.next[l[a]]) return false;
    const y = cell[l[a + 1]];
    return !!y && y.job === x.job;
  }
  /** 이어서 하기로 한 횟수와 다른 만큼 */
  private costPair(i: number): number {
    const { cell, pairs } = this.cls[i];
    if (!pairs.length) return 0;
    let c = 0;
    for (const p of pairs) {
      let n = 0;
      for (const l of this.days)
        for (let a = 0; a < l.length; a++) {
          const x = cell[l[a]];
          if (x && x.job === p.job && this.twoAt(cell, l, a)) {
            n++;
            a++;
          }
        }
      c += n < p.n ? W_PAIR * (p.n - n) : W_ONCE * (n - p.n);
    }
    return c;
  }
  private costBench(i: number): number {
    const { cell } = this.cls[i];
    let c = 0;
    for (let s = this.S; s < cell.length; s++) if (cell[s]) c += W_BENCH;
    return c;
  }
  /** 그 과목이 피할 칸에 든 것, 조금만 고치기에서 원래와 달라진 것 */
  private costSpot(i: number, s: number): number {
    if (s >= this.S) return 0;
    const l = this.cls[i].cell[s];
    if (!l) return 0;
    return (l.av && l.av[s] ? W_NO : 0) + (this.was && l.job !== this.was[i][s] ? W_MOVED : 0);
  }
  private costRoom(s: number): number {
    if (s >= this.S) return 0;
    let c = 0;
    for (let r = 0; r < this.roomMax.length; r++) if (this.roomUse[r][s] > this.roomMax[r]) c += W_ROOM * (this.roomUse[r][s] - this.roomMax[r]);
    return c;
  }
  private costBlocks(g: TtSolver['gr'][number]): number {
    let c = 0;
    const two: number[] = g.blk.map(() => 0);
    for (const l of this.days) {
      const seen: number[] = [];
      for (let a = 0; a < l.length; a++) {
        const x = g.at[l[a]];
        if (x < 0) continue;
        seen[x] = (seen[x] || 0) + 1;
        if (seen[x] > g.blk[x].cap) c += W_BLOCKDAY;
        if (g.blk[x].pair && this.next[l[a]] && g.at[l[a + 1]] === x) {
          two[x]++;
          a++;
        }
      }
    }
    g.blk.forEach((b, i) => b.pair && (c += two[i] < b.pair ? W_BLOCKPAIR * (b.pair - two[i]) : W_ONCE * (two[i] - b.pair)));
    return c;
  }
  private full(): number {
    let c = 0;
    this.teachers.forEach((_, t) => {
      this.days.forEach((_d, q) => (c += this.costTD(t, q)));
      c += this.costEven(t);
    });
    this.cls.forEach((_, i) => {
      this.days.forEach((_d, q) => (c += this.costCD(i, q)));
      c += this.costBench(i) + this.costPair(i);
    });
    this.gr.forEach((g) => (c += this.costBlocks(g)));
    for (let s = 0; s < this.S; s++) {
      c += this.costRoom(s);
      if (this.spots) for (let i = 0; i < this.cls.length; i++) c += this.costSpot(i, s);
    }
    return c;
  }

  // ---- 바꾸기
  private classMove(T: number): void {
    const i = Math.floor(this.rnd() * this.cls.length);
    const { cell } = this.cls[i];
    const a = Math.floor(this.rnd() * cell.length);
    const x = cell[a];
    if (!x) return;
    const b = Math.floor(this.rnd() * cell.length);
    const y = cell[b];
    if (a === b || (y && y.job === x.job)) return;
    const g = this.gr[this.gradeOf[i]];
    // 정해진 수업·묶음 칸은 건드리지 않는다
    if (b < this.S && (g.fixed[b] || g.at[b] >= 0)) return;
    if (x.grp || x.pr || (y && (y.grp || y.pr))) {
      this.multi(i, [a, b], [b, a], T);
      return;
    }
    const qa = a < this.S ? this.dayOf[a] : -1;
    const qb = b < this.S ? this.dayOf[b] : -1;
    const room = x.r >= 0 || (y && y.r >= 0);
    const bench = qa < 0 || qb < 0;
    const y2 = y && y.t !== x.t ? y.t : -1;
    const ev = (): number => {
      let c = 0;
      if (qa >= 0) c += this.costCD(i, qa) + this.costTD(x.t, qa) + (y2 >= 0 ? this.costTD(y2, qa) : 0);
      if (qb >= 0 && qb !== qa) c += this.costCD(i, qb) + this.costTD(x.t, qb) + (y2 >= 0 ? this.costTD(y2, qb) : 0);
      c += this.costEven(x.t) + (y2 >= 0 ? this.costEven(y2) : 0);
      if (room) c += this.costRoom(a) + this.costRoom(b);
      if (bench) c += this.costBench(i);
      if (this.spots) c += this.costSpot(i, a) + this.costSpot(i, b);
      return c;
    };
    const was = ev();
    this.put(x, a, -1);
    this.put(y, b, -1);
    cell[a] = y;
    cell[b] = x;
    this.put(y, a, 1);
    this.put(x, b, 1);
    const now = ev();
    if (now <= was || this.rnd() < Math.exp((was - now) / T)) {
      this.cost += now - was;
      return;
    }
    this.put(y, a, -1);
    this.put(x, b, -1);
    cell[a] = x;
    cell[b] = y;
    this.put(x, a, 1);
    this.put(y, b, 1);
  }
  /** 여러 칸을 한꺼번에 옮긴다(from[n]의 수업 → to[n]). 합반이 걸리면 함께 하는 반도 같은 칸들을 옮긴다 */
  private multi(i: number, from: number[], to: number[], T: number, chain: boolean = false): void {
    const set = [i];
    const ts: number[] = [];
    for (let n = 0; n < set.length; n++) {
      // 사슬은 다른 학년 반까지 갈 수 있다: 정해진 수업·묶음 칸에 닿으면 그만둔다
      if (chain) {
        const g = this.gr[this.gradeOf[set[n]]];
        for (const s of from) if (g.fixed[s] || g.at[s] >= 0) return;
      }
      for (const s of from) {
        const l = this.cls[set[n]].cell[s];
        if (!l) continue;
        if (ts.indexOf(l.t) < 0) {
          ts.push(l.t);
          if (chain) for (let k = 0; k < this.cls.length; k++) if (set.indexOf(k) < 0 && from.some((f) => this.has(k, f, l.t))) set.push(k);
        }
        if (l.grp) for (const m of l.grp) if (set.indexOf(m) < 0) set.push(m);
      }
    }
    const qs: number[] = [];
    for (const s of from) if (s < this.S && qs.indexOf(this.dayOf[s]) < 0) qs.push(this.dayOf[s]);
    const ev = (): number => {
      let c = 0;
      for (const k of set) {
        for (const q of qs) c += this.costCD(k, q);
        c += this.costPair(k) + this.costBench(k);
        if (this.spots) for (const s of from) c += this.costSpot(k, s);
      }
      for (const t of ts) {
        for (const q of qs) c += this.costTD(t, q);
        c += this.costEven(t);
      }
      for (const s of from) c += this.costRoom(s);
      return c;
    };
    const go = (a: number[], b: number[]): void => {
      for (const k of set) {
        const { cell } = this.cls[k];
        const old = a.map((s) => cell[s]);
        a.forEach((s, n) => this.put(old[n], s, -1));
        b.forEach((s, n) => {
          cell[s] = old[n];
          this.put(old[n], s, 1);
        });
      }
    };
    const was = ev();
    go(from, to);
    const now = ev();
    if (now <= was || this.rnd() < Math.exp((was - now) / T)) this.cost += now - was;
    else go(to, from);
  }
  private has(k: number, s: number, t: number): boolean {
    const l = this.cls[k].cell[s];
    return !!l && l.t === t;
  }
  /**
   * 조금만 고치기: 한 반의 두 칸을 맞바꾸고, 그래서 겹치게 되는 선생님의 다른 반도 같은 두 칸을 맞바꾼다.
   * 겹침을 거치지 않으므로 식은 온도에서도 몇 반만 움직여 조건을 맞춘다
   */
  private chainMove(T: number): void {
    const i = Math.floor(this.rnd() * this.cls.length);
    const a = Math.floor(this.rnd() * this.S);
    const b = Math.floor(this.rnd() * this.S);
    if (a !== b && this.cls[i].cell[a]) this.multi(i, [a, b], [b, a], T, true);
  }
  /** 이어서 하는 두 시간을 통째로 다른 두 칸으로(그 칸의 수업은 이쪽으로) */
  private pairMove(T: number): void {
    const i = this.pairCls[Math.floor(this.rnd() * this.pairCls.length)];
    const { cell } = this.cls[i];
    const g = this.gr[this.gradeOf[i]];
    const a = Math.floor(this.rnd() * this.S);
    const x = cell[a];
    if (!x || !x.pr || !this.next[a]) return;
    const y = cell[a + 1];
    if (!y || y.job !== x.job) return;
    const b = Math.floor(this.rnd() * this.S);
    if (!this.next[b] || Math.abs(a - b) < 2 || g.fixed[b] || g.fixed[b + 1] || g.at[b] >= 0 || g.at[b + 1] >= 0) return;
    this.multi(i, [a, a + 1, b, b + 1], [b, b + 1, a, a + 1], T);
  }
  private gradeOf: number[] = [];
  private mark = new Uint8Array(0);
  /** 한 학년의 두 칸을 통째로 맞바꾼다(묶음이 움직이는 길) */
  private gradeMove(T: number): void {
    const g = this.gr[Math.floor(this.rnd() * this.gr.length)];
    if (!g.blk.length) return;
    const a = g.open[Math.floor(this.rnd() * g.open.length)];
    const b = g.open[Math.floor(this.rnd() * g.open.length)];
    if (a === b || g.at[a] === g.at[b]) return;
    this.gradeSwap(g, [[a, b]], T);
  }
  /** 이어서 하는 묶음 두 칸을 통째로 */
  private gradePairMove(T: number): void {
    const g = this.gr[this.pairGr[Math.floor(this.rnd() * this.pairGr.length)]];
    const a = g.open[Math.floor(this.rnd() * g.open.length)];
    const b = g.open[Math.floor(this.rnd() * g.open.length)];
    if (Math.abs(a - b) < 2 || !this.next[a] || !this.next[b] || g.at[a] < 0 || g.at[a] !== g.at[a + 1] || g.fixed[a + 1] || g.fixed[b + 1]) return;
    this.gradeSwap(g, [[a, b], [a + 1, b + 1]], T);
  }
  private gradeSwap(g: TtSolver['gr'][number], swaps: number[][], T: number): void {
    const ts: number[] = [];
    const m = this.mark;
    const add = (t: number): void => {
      if (!m[t]) {
        m[t] = 1;
        ts.push(t);
      }
    };
    const qs: number[] = [];
    for (const w of swaps)
      for (const s of w) {
        if (qs.indexOf(this.dayOf[s]) < 0) qs.push(this.dayOf[s]);
        if (g.at[s] >= 0) g.blk[g.at[s]].ts.forEach(add);
        for (let i = g.from; i < g.to; i++) {
          const x = this.cls[i].cell[s];
          if (x) add(x.t);
        }
      }
    ts.forEach((t) => (m[t] = 0));
    const one = qs.length === 1 && swaps.length === 1;
    const ev = (): number => {
      let c = this.costBlocks(g);
      for (const w of swaps) c += this.costRoom(w[0]) + this.costRoom(w[1]);
      for (const t of ts) {
        for (const q of qs) c += this.costTD(t, q);
        c += this.costEven(t);
      }
      for (let i = g.from; i < g.to; i++) {
        // 하루 안에서 바꾸면 하루 횟수는 이어서 하는 수업이 있을 때만 달라진다
        if (!one || this.cls[i].pairs.length) for (const q of qs) c += this.costCD(i, q);
        c += this.costPair(i);
        if (this.spots) for (const w of swaps) c += this.costSpot(i, w[0]) + this.costSpot(i, w[1]);
      }
      return c;
    };
    const swap = (): void => {
      for (const [a, b] of swaps) {
        const p = g.at[a];
        const q = g.at[b];
        this.putBlock(g, p, a, -1);
        this.putBlock(g, q, b, -1);
        g.at[a] = q;
        g.at[b] = p;
        this.putBlock(g, q, a, 1);
        this.putBlock(g, p, b, 1);
        for (let i = g.from; i < g.to; i++) {
          const { cell } = this.cls[i];
          const x = cell[a];
          const y = cell[b];
          this.put(x, a, -1);
          this.put(y, b, -1);
          cell[a] = y;
          cell[b] = x;
          this.put(y, a, 1);
          this.put(x, b, 1);
        }
      }
    };
    const was = ev();
    swap();
    const now = ev();
    if (now <= was || this.rnd() < Math.exp((was - now) / T)) this.cost += now - was;
    else swap();
  }

  private keep(): void {
    this.best = this.cost;
    this.bestCells = this.cls.map((c) => c.cell.slice());
    this.bestAt = this.gr.map((g) => g.at.slice());
  }
  private restore(): void {
    this.cls.forEach((c, i) => (c.cell = this.bestCells[i].slice()));
    this.gr.forEach((g, i) => (g.at = this.bestAt[i].slice()));
    this.fill();
    this.cost = this.full();
  }

  /** ms만큼 더 돌고 지금까지의 결과를 알려 준다 */
  public step(ms: number, now: () => number = Date.now): ITtProgress {
    if (!this.gradeOf.length) {
      this.gr.forEach((g, k) => {
        for (let i = g.from; i < g.to; i++) this.gradeOf[i] = k;
      });
      this.mark = new Uint8Array(this.teachers.length);
    }
    const t0 = now();
    // 첫 바퀴는 전체 시간의 4할, 그다음은 가장 좋은 자리에서 조금씩 다시 데워 다듬는다
    const long = this.total * 0.4;
    const short = Math.max(1500, this.total * 0.2);
    for (let left = true; left && !this.done(); ) {
      const spent = this.spent + (now() - t0);
      const inFirst = spent < long;
      const r = inFirst ? 0 : 1 + Math.floor((spent - long) / short);
      if (r !== this.round) {
        this.round = r;
        this.restore();
        this.stuck = !!this.was && this.progress().miss > this.miss0;
      }
      const f = inFirst ? spent / long : ((spent - long) % short) / short;
      const warm = !this.was ? WARM : this.wide ? WIDE_WARM : this.stuck ? NEAR_WARM : NEAR_COOL;
      const hot = inFirst ? (this.was ? (this.wide ? WIDE_HOT : NEAR_HOT) : HOT) : warm[(r - 1) % warm.length];
      const T = hot * Math.pow(COLD / hot, Math.min(1, f));
      for (let n = 0; n < 4000; n++) {
        if (n % 50 === 0) this.gradeMove(T);
        else if (this.pairGr.length && n % 50 === 25) this.gradePairMove(T);
        else if (this.pairCls.length && n % 5 === 1) this.pairMove(T);
        else if (this.was && n % 4 === 2) this.chainMove(T);
        else this.classMove(T);
        if (this.cost < this.best - 1e-6) this.keep();
      }
      left = now() - t0 < ms && spent < this.total;
    }
    this.spent += now() - t0;
    return this.progress();
  }
  private done(): boolean {
    return this.best < 1e-6 || this.spent >= this.total;
  }
  public progress(): ITtProgress {
    return { miss: this.plan('').miss.reduce((a, m) => a + m.n, 0) + this.blockClash(), done: this.done() };
  }
  /** 묶음 때문에 생긴 겹침(다른 학년 묶음과 겹침, 못 하는 시간). 묶음은 한 수업만 뺄 수 없어 일찍 멈추면 남을 수 있다 */
  private blockClash(): number {
    const n = this.no.map((x) => x.slice());
    let c = 0;
    this.gr.forEach((g, i) => this.bestAt[i].forEach((b, s) => b >= 0 && g.blk[b].ts.forEach((t) => n[t][s]++ && c++)));
    return c;
  }
  /** 벌점(0이면 모든 조건을 지킴) */
  public score(): number {
    return this.best;
  }
  /** 지나간 정도 0~1 */
  public ratio(): number {
    return this.best < 1e-6 ? 1 : Math.min(1, this.spent / this.total);
  }

  /** 지금까지 가장 좋은 결과. 남은 겹침은 반 수업을 빼서 '못 넣은 수업'으로 남긴다. 묶음끼리 겹친 것은 검사(auditPlan)에 그대로 나온다 */
  public plan(at: string = new Date().toISOString()): ITtPlan {
    const cells: ITtPlan['cells'] = {};
    const blocks: ITtPlan['blocks'] = {};
    const miss: ITtMiss[] = [];
    const taken: Uint8Array[] = this.teachers.map((_, t) => this.no[t].slice());
    const drop = (job: string, c: number): void => {
      const m = miss.find((x) => x.job === job && x.c === c);
      if (m) m.n++;
      else miss.push({ job, c, n: 1 });
    };
    this.gr.forEach((g, i) => {
      g.blk.forEach((b) => (blocks[`${g.g}${b.b}`] = []));
      this.bestAt[i].forEach((b, s) => {
        if (b < 0) return;
        blocks[`${g.g}${g.blk[b].b}`].push(this.slots[s]);
        g.blk[b].ts.forEach((t) => (taken[t][s] = 1));
      });
    });
    /** 합반: 첫 반에서 정한 대로 나머지 반도 넣거나 뺀다 */
    const joint: { [jobSlot: string]: boolean } = {};
    this.cls.forEach((c, i) => {
      const row: { [slot: string]: string } = (cells[clsKey(c.g, c.c)] = {});
      this.bestCells[i].forEach((l, s) => {
        if (!l) return;
        const ok = l.lead ? s < this.S && !taken[l.t][s] && !(l.av && l.av[s]) : joint[`${l.job} ${s}`];
        if (l.grp && l.lead) joint[`${l.job} ${s}`] = ok;
        if (!ok) {
          if (l.lead) drop(l.job, c.c);
          return;
        }
        if (l.lead) taken[l.t][s] = 1;
        row[this.slots[s]] = l.job;
      });
    });
    return { sum: draftSum(this.d), at, blocks, cells, miss };
  }
}
