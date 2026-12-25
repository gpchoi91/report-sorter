import { ITtDraft, ITtMiss, ITtPlan, allSlots, blocksOf, clsKey, draftSum, fixedAt, gradesOf, perDay, slotOf } from './ttMake';

/**
 * 시간표 짜기 풀이: 자리를 하나씩 맞바꾸며 겹침을 줄여 가는 방법(담금질).
 * 처음에는 나빠지는 바꾸기도 받아들이다가 차츰 좋아지는 것만 받는다. 화면이 멈추지 않게 step(밀리초)만큼씩 돈다.
 * (2026-12-25: 무료 풀이 도구 OR-Tools CP-SAT의 브라우저판도 시험했으나, 브라우저에서 쓸 수 있는 한 갈래짜리로는
 *  30개 반·900시간을 1분 안에 풀지 못했고 6MB를 더 받아야 해서 쓰지 않았다)
 */

const W_CLASH = 30;
const W_NO = 30;
const W_BENCH = 34;
const W_ONCE = 8;
const W_RUN = 5;
const W_DAY = 6;
const W_ROOM = 20;
const W_BLOCKDAY = 25;
/** 반마다 빈 칸 말고 '못 넣음'으로 잠시 빼 둘 수 있는 자리 */
const BENCH = 2;
/** 처음 온도, 다시 데울 때의 온도(번갈아), 식힌 온도 */
const HOT = 20;
const WARM = [8, 5];
const COLD = 0.22;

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
  private hours: number[] = [];
  private first: Uint8Array;
  private last: Uint8Array;
  private capFirst: number[] = [];
  private capLast: number[] = [];
  private roomMax: number[];
  private roomUse: Int16Array[];
  /** 반 */
  private cls: { g: number; c: number; cell: (ILesson | null)[]; cap: number[] }[] = [];
  /** 학년: 묶음이 있는 칸(-1 없음), 정해진 수업이 있는 칸 */
  private gr: { g: number; from: number; to: number; at: Int16Array; fixed: Uint8Array; open: number[]; blk: { b: string; ts: number[]; rooms: number[] }[] }[] = [];
  private cost = 0;
  private best = Infinity;
  private bestCells: (ILesson | null)[][] = [];
  private bestAt: Int16Array[] = [];
  private rnd: () => number;
  private spent = 0;
  private total: number;
  private round = 0;

  /** ms = 다 합쳐 이만큼 돌고 끝낸다(다 맞으면 일찍 끝남) */
  constructor(private d: ITtDraft, ms: number, seed: number = 1) {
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
        return { b: x.b, ts, rooms: js.map((j) => roomOf(j.sub)).filter((r) => r >= 0) };
      });
      const at = new Int16Array(this.S).fill(-1);
      const list: number[] = [];
      blocks.forEach((x, i) => {
        for (let n = 0; n < x.h; n++) list.push(i);
      });
      if (list.length > open.length) throw new Error(`${g}학년 선택과목 묶음이 넣을 수 있는 칸보다 많습니다.`);
      this.shuffle(open.slice()).slice(0, list.length).forEach((s, i) => (at[s] = list[i]));
      const from = this.cls.length;
      for (let c = 1; c <= d.classes[g]; c++) {
        const ks: string[] = [];
        const lessons: ILesson[] = [];
        d.jobs.forEach((j) => {
          if (j.g !== g || j.cls.indexOf(c) < 0) return;
          if (ks.indexOf(j.sub) < 0) ks.push(j.sub);
          const t = tOf(j.t);
          this.hours[t] += j.h;
          for (let n = 0; n < j.h; n++) lessons.push({ t, k: ks.indexOf(j.sub), r: roomOf(j.sub), job: j.id });
        });
        this.shuffle(lessons);
        const free = open.filter((s) => at[s] < 0);
        const cell: (ILesson | null)[] = new Array(this.S + Math.max(BENCH, lessons.length - free.length)).fill(null);
        lessons.forEach((l, i) => (cell[i < free.length ? free[i] : this.S + i - free.length] = l));
        this.cls.push({ g, c, cell, cap: ks.map((k) => perDay(d, g, c, k)) });
      }
      this.gr.push({ g, from, to: this.cls.length, at, fixed, open, blk });
    });
    const nf = this.first.reduce((a, x) => a + x, 0) / Math.max(1, this.S);
    this.hours.forEach((h, t) => {
      this.capFirst[t] = Math.ceil(h * nf);
      this.capLast[t] = Math.ceil(h * nf);
    });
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
    this.roomUse.forEach((o) => o.fill(0));
    this.cls.forEach((c) => c.cell.forEach((l, s) => s < this.S && this.put(l, s, 1)));
    this.gr.forEach((g) => g.at.forEach((b, s) => this.putBlock(g, b, s, 1)));
  }
  private put(l: ILesson | null, s: number, n: number): void {
    if (!l || s >= this.S) return;
    this.occ[l.t][s] += n;
    if (l.r >= 0) this.roomUse[l.r][s] += n;
  }
  private putBlock(g: TtSolver['gr'][number], b: number, s: number, n: number): void {
    if (b < 0) return;
    const x = g.blk[b];
    for (const t of x.ts) this.occ[t][s] += n;
    for (const r of x.rooms) this.roomUse[r][s] += n;
  }

  // ---- 벌점(작을수록 좋음)
  private costTD(t: number, q: number): number {
    const o = this.occ[t];
    const no = this.no[t];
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
    const { cell, cap } = this.cls[i];
    const l = this.days[q];
    let c = 0;
    for (let a = 0; a < l.length; a++) {
      const x = cell[l[a]];
      if (!x) continue;
      let n = 1;
      for (let b = 0; b < a; b++) {
        const y = cell[l[b]];
        if (y && y.k === x.k) n++;
      }
      if (n > cap[x.k] && this.d.rules.once) c += W_ONCE;
    }
    return c;
  }
  private costBench(i: number): number {
    const { cell } = this.cls[i];
    let c = 0;
    for (let s = this.S; s < cell.length; s++) if (cell[s]) c += W_BENCH;
    return c;
  }
  private costRoom(s: number): number {
    if (s >= this.S) return 0;
    let c = 0;
    for (let r = 0; r < this.roomMax.length; r++) if (this.roomUse[r][s] > this.roomMax[r]) c += W_ROOM * (this.roomUse[r][s] - this.roomMax[r]);
    return c;
  }
  private costBlocks(g: TtSolver['gr'][number]): number {
    let c = 0;
    for (const l of this.days)
      for (let a = 0; a < l.length; a++) {
        const x = g.at[l[a]];
        if (x < 0) continue;
        for (let b = 0; b < a; b++) if (g.at[l[b]] === x) c += W_BLOCKDAY;
      }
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
      c += this.costBench(i);
    });
    this.gr.forEach((g) => (c += this.costBlocks(g)));
    for (let s = 0; s < this.S; s++) c += this.costRoom(s);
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
    if (a === b || (y && y.t === x.t && y.k === x.k)) return;
    const g = this.gr[this.gradeOf[i]];
    // 정해진 수업·묶음 칸은 건드리지 않는다
    if (b < this.S && (g.fixed[b] || g.at[b] >= 0)) return;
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
  private gradeOf: number[] = [];
  private mark = new Uint8Array(0);
  /** 한 학년의 두 칸을 통째로 맞바꾼다(묶음이 움직이는 길) */
  private gradeMove(T: number): void {
    const g = this.gr[Math.floor(this.rnd() * this.gr.length)];
    if (!g.blk.length) return;
    const a = g.open[Math.floor(this.rnd() * g.open.length)];
    const b = g.open[Math.floor(this.rnd() * g.open.length)];
    if (a === b || g.at[a] === g.at[b]) return;
    const ts: number[] = [];
    const m = this.mark;
    const add = (t: number): void => {
      if (!m[t]) {
        m[t] = 1;
        ts.push(t);
      }
    };
    if (g.at[a] >= 0) g.blk[g.at[a]].ts.forEach(add);
    if (g.at[b] >= 0) g.blk[g.at[b]].ts.forEach(add);
    for (let i = g.from; i < g.to; i++) {
      const x = this.cls[i].cell[a];
      const y = this.cls[i].cell[b];
      if (x) add(x.t);
      if (y) add(y.t);
    }
    ts.forEach((t) => (m[t] = 0));
    const qa = this.dayOf[a];
    const qb = this.dayOf[b];
    const ev = (): number => {
      let c = this.costBlocks(g) + this.costRoom(a) + this.costRoom(b);
      for (const t of ts) c += this.costTD(t, qa) + (qb !== qa ? this.costTD(t, qb) : 0) + this.costEven(t);
      if (qa !== qb) for (let i = g.from; i < g.to; i++) c += this.costCD(i, qa) + this.costCD(i, qb);
      return c;
    };
    const swap = (): void => {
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
      }
      const f = inFirst ? spent / long : ((spent - long) % short) / short;
      const hot = inFirst ? HOT : WARM[(r - 1) % WARM.length];
      const T = hot * Math.pow(COLD / hot, Math.min(1, f));
      for (let n = 0; n < 4000; n++) {
        if (n % 50) this.classMove(T);
        else this.gradeMove(T);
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
    this.cls.forEach((c, i) => {
      const row: { [slot: string]: string } = (cells[clsKey(c.g, c.c)] = {});
      this.bestCells[i].forEach((l, s) => {
        if (!l) return;
        if (s >= this.S || taken[l.t][s]) {
          drop(l.job, c.c);
          return;
        }
        taken[l.t][s] = 1;
        row[this.slots[s]] = l.job;
      });
    });
    return { sum: draftSum(this.d), at, blocks, cells, miss };
  }
}
