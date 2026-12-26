/**
 * 자리표 저장: 로그인한 선생님 본인 OneDrive의 앱 자료 폴더(savedMsgs.ts의 SAVED_DIR)에만 둔다(2026-12-25 사용자 결정).
 * 그래서 새 권한이 필요 없고(Files.ReadWrite는 채팅 첨부에 이미 씀), 저장한 선생님만 다시 열 수 있다.
 * 학생 이름이 든 자료라 공용 폴더·앱 설정 폴더로 돌아가지 않고, 편의 기능 API에도 연결하지 않는다.
 */
import { Graph } from './graph';
import { envName } from './env';
import { ISeatPlan, planText, readPlan } from './seating';
import { SAVED_DIR, myAppFolder } from './savedMsgs';
import { readJsonTagged, updateJson } from './store';

/** 파일 이름(테스트 주소는 따로: 운영에서 쓰는 자리표를 건드리지 않게) */
export const seatFileName = (): string => `${envName('자리 배치')}.json`;
/** 화면에 보일 저장 위치 */
export const seatWhere = (): string => `내 원드라이브 › ${SAVED_DIR.split('/').join(' › ')} › ${seatFileName()}`;
/** 저장할 수 있는 자리표 수 */
export const SEAT_PLANS_MAX = 200;

interface ISeatFile {
  v: 1;
  items: ISeatPlan[];
}

const itemsOf = (raw: unknown): unknown[] => {
  const l = raw && typeof raw === 'object' ? (raw as { items?: unknown }).items : undefined;
  return Array.isArray(l) ? l : [];
};
/** 읽을 수 있는 자리표만, 최근에 저장한 것 먼저 */
const plansOf = (raw: unknown): ISeatPlan[] =>
  itemsOf(raw)
    .map(readPlan)
    .filter((p): p is ISeatPlan => !!p)
    .sort((a, b) => (b.savedAt || '').localeCompare(a.savedAt || ''));

export async function loadSeatPlans(graph: Graph): Promise<ISeatPlan[]> {
  const loc = await myAppFolder(graph);
  return plansOf((await readJsonTagged<ISeatFile>(graph, loc, seatFileName())).value);
}

/** 파일을 다시 읽어 그 자리표 하나만 바꿔 쓴다(다른 기기에서 저장한 다른 자리표를 덮지 않게). 읽지 못한 줄은 그대로 둔다 */
async function change(graph: Graph, fn: (items: unknown[]) => unknown[]): Promise<ISeatPlan[]> {
  const loc = await myAppFolder(graph);
  let out: unknown[] = [];
  await updateJson<ISeatFile>(graph, loc, seatFileName(), (cur) => {
    out = fn(itemsOf(cur));
    return { v: 1, items: out as ISeatPlan[] };
  });
  return plansOf({ items: out });
}

const keyIs = (x: unknown, key: string): boolean => !!x && typeof x === 'object' && (x as { key?: unknown }).key === key;

/** 이 자리표를 연 뒤 다른 기기(또는 다른 창)에서 고쳐 저장함 */
export class SeatChangedError extends Error {
  public seatChanged = true;
  constructor(message: string) {
    super(message);
    Object.setPrototypeOf(this, SeatChangedError.prototype);
    this.name = 'SeatChangedError';
  }
}
export const isSeatChanged = (e: unknown): boolean => !!e && (e as { seatChanged?: boolean }).seatChanged === true;

/**
 * 저장(같은 자리표면 덮어씀). 저장한 뒤의 목록.
 * 파일 속 같은 자리표가 내가 연 것(savedAt)이 아니고 내용도 다르면 쓰지 않고 SeatChangedError(over면 그대로 덮어씀)
 */
export async function saveSeatPlan(graph: Graph, plan: ISeatPlan, now: Date = new Date(), over: boolean = false): Promise<{ plan: ISeatPlan; list: ISeatPlan[] }> {
  const saved: ISeatPlan = { ...plan, savedAt: now.toISOString() };
  const list = await change(graph, (items) => {
    const was = over ? undefined : readPlan(items.filter((x) => keyIs(x, plan.key))[0]);
    if (was && was.savedAt !== plan.savedAt && planText(was) !== planText(plan)) throw new SeatChangedError('다른 기기에서 이 자리표를 고쳐 저장했습니다.');
    const rest = items.filter((x) => !keyIs(x, plan.key));
    if (rest.length >= SEAT_PLANS_MAX) throw new Error(`자리표는 ${SEAT_PLANS_MAX}개까지 저장할 수 있습니다. 안 쓰는 자리표를 지운 뒤 다시 저장해 주세요.`);
    return [saved as unknown].concat(rest);
  });
  return { plan: saved, list };
}

export const removeSeatPlan = (graph: Graph, key: string): Promise<ISeatPlan[]> => change(graph, (items) => items.filter((x) => !keyIs(x, key)));
