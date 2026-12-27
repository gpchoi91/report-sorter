import type { ITtDraft, ITtPlan } from './ttMake';

/**
 * 시간표 풀이를 화면과 따로 돌린다. 웹 앱은 뒤에서 도는 일꾼(Worker)으로, 일꾼을 못 쓰는 곳에서는 잠깐씩 나눠 돌려 화면이 멈추지 않게 한다.
 * 풀이 코드(ttSolve)는 짤 때만 받는다: 이 파일은 앱을 열 때 함께 받으므로 작게 둔다.
 */
export interface ITtRunIn {
  draft?: ITtDraft;
  ms?: number;
  seed?: number;
  stop?: boolean;
  /** 이 시간표에서 되도록 적게 옮겨 다시 짠다(말로 고치기) */
  start?: ITtPlan;
  /** 멀리까지 찾는다(조금만 고치기에서 여럿이 돌 때 하나) */
  wide?: boolean;
}
export interface ITtRunOut {
  ratio: number;
  /** 못 넣은 시간 */
  miss: number;
  /** 벌점(작을수록 조건을 잘 지킴) */
  cost: number;
  done?: boolean;
  plan?: ITtPlan;
}
export interface ITtRun {
  /** 멈추고 지금까지 가장 좋은 결과를 받는다 */
  stop: () => void;
  result: Promise<ITtPlan>;
}

let maker: (() => Worker) | undefined;
/** 웹 앱이 일꾼 만드는 방법을 알려 준다(web/main.tsx) */
export function setTtWorker(f: (() => Worker) | undefined): void {
  maker = f;
}

/** 화면과 같은 곳에서 잠깐씩 나눠 돌리기 */
export function runInline(draft: ITtDraft, ms: number, seed: number, on: (o: ITtRunOut) => void, slice: number = 12, start?: ITtPlan, wide?: boolean): () => void {
  let stop = false;
  import(/* webpackChunkName: 'tt-solve' */ './ttSolve')
    .then(({ TtSolver }) => {
      const s = new TtSolver(draft, ms, seed, start, wide);
      const turn = (): void => {
        const r = s.step(slice);
        const end = stop || r.done;
        on({ ratio: s.ratio(), miss: r.miss, cost: s.score(), ...(end ? { done: true, plan: s.plan() } : {}) });
        if (!end) setTimeout(turn, 0);
      };
      turn();
    })
    // 풀이 코드를 못 받았거나 풀 수 없는 자료: 결과 없이 끝났다고 알린다(화면이 '짜는 중'에 멈춰 있지 않게)
    .catch(() => on({ ratio: 1, miss: -1, cost: -1, done: true }));
  return () => {
    stop = true;
  };
}

/** 한꺼번에 돌릴 일꾼 수: 저마다 다른 자리에서 시작해 가장 좋은 것을 고른다 */
function hands(): number {
  const n = typeof navigator !== 'undefined' ? navigator.hardwareConcurrency || 2 : 2;
  return Math.max(1, Math.min(3, n - 1));
}

export function runTt(draft: ITtDraft, ms: number, seed: number, on: (o: { ratio: number; miss: number }) => void, start?: ITtPlan): ITtRun {
  const last: (ITtRunOut | undefined)[] = [];
  let stops: (() => void)[] = [];
  let ended = false;
  const result = new Promise<ITtPlan>((resolve, reject) => {
    const finish = (): void => {
      if (ended) return;
      ended = true;
      const good = last.filter((x): x is ITtRunOut => !!x && !!x.plan).sort((a, b) => a.miss - b.miss || a.cost - b.cost)[0];
      if (good) resolve(good.plan!);
      else reject(new Error('시간표를 짜지 못했습니다. 새로 고친 뒤 다시 해 주세요.'));
    };
    const got = (i: number, o: ITtRunOut): void => {
      if (ended) return;
      last[i] = o;
      const seen = last.filter((x): x is ITtRunOut => !!x);
      const ok = seen.filter((x) => x.miss >= 0);
      if (ok.length) on({ ratio: Math.max(...ok.map((x) => x.ratio)), miss: Math.min(...ok.map((x) => x.miss)) });
      if (!o.done) return;
      // 하나가 모든 조건을 다 지켰으면 나머지는 기다리지 않는다
      const perfect = !!o.plan && o.miss === 0 && o.cost < 1e-6;
      if (perfect || seen.filter((x) => x.done).length === stops.length) {
        finish();
        if (perfect) stops.forEach((f) => f());
      }
    };
    const inline = (): void => {
      stops = [() => undefined];
      stops[0] = runInline(draft, ms, seed, (o) => got(0, o), undefined, start);
    };
    const workers: Worker[] = [];
    try {
      if (!maker) throw new Error('no worker');
      const n = hands();
      for (let i = 0; i < n; i++) workers.push(maker());
    } catch {
      workers.forEach((w) => w.terminate());
      inline();
      return;
    }
    let broken = false;
    stops = workers.map((w) => () => w.postMessage({ stop: true } as ITtRunIn));
    workers.forEach((w, i) => {
      w.onmessage = (e: MessageEvent) => {
        const o = e.data as ITtRunOut;
        got(i, o);
        if (o.done) w.terminate();
      };
      // 일꾼 파일을 못 받는 곳(막힌 화면 등): 화면 쪽에서 나눠 돌린다
      w.onerror = () => {
        if (broken || ended) return;
        broken = true;
        workers.forEach((x) => x.terminate());
        last.length = 0;
        inline();
      };
      w.postMessage({ draft, ms, seed: seed + i * 101, start, ...(start && i > 0 && i === workers.length - 1 ? { wide: true } : {}) } as ITtRunIn);
    });
  });
  return { stop: () => stops.forEach((f) => f()), result };
}
