import { TtSolver } from '../src/webparts/reportSorter/services/ttSolve';
import type { ITtRunIn, ITtRunOut } from '../src/webparts/reportSorter/services/ttRun';

/** 시간표 짜기 풀이를 화면 뒤에서 돌리는 일꾼. 0.2초마다 어디까지 됐는지 알리고, 멈추라고 하면 지금까지 가장 좋은 결과를 준다 */
let stop = false;
const send = (o: ITtRunOut): void => (self as unknown as { postMessage: (x: ITtRunOut) => void }).postMessage(o);

self.onmessage = (e: MessageEvent<ITtRunIn>) => {
  const m = e.data;
  if (m.stop) {
    stop = true;
    return;
  }
  if (!m.draft) return;
  const s = new TtSolver(m.draft, m.ms || 30000, m.seed || 1, m.start, m.wide);
  const turn = (): void => {
    const r = s.step(200);
    const end = stop || r.done;
    send({ ratio: s.ratio(), miss: r.miss, cost: s.score(), ...(end ? { done: true, plan: s.plan() } : {}) });
    if (!end) setTimeout(turn, 0);
  };
  turn();
};
