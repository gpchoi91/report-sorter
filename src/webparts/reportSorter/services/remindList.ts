import { Graph } from './graph';
import { IAppConfig } from './config';
import { isTestEnv } from './env';
import { REMIND_COLUMNS, REMIND_LIST, OLD_REMIND_LISTS } from './classChange';

/** 찾아볼 목록 이름: 설정 이름 → '예약 알림' → 예전 이름('수업변경 알림'). 목록 이름을 바꾸기 전·후 모두 찾는다 */
function names(cfg: IAppConfig): string[] {
  // 테스트 환경은 테스트 목록만(운영 '예약 알림'에 넣으면 흐름이 실제로 보낸다)
  if (isTestEnv() && cfg.remindListName) return [cfg.remindListName];
  const out: string[] = [];
  [cfg.remindListName, REMIND_LIST].concat(OLD_REMIND_LISTS).forEach((n) => n && out.indexOf(n) < 0 && out.push(n));
  return out;
}

/** 예약 알림 목록(없으면 undefined) */
export async function findRemindList(graph: Graph, siteId: string, cfg: IAppConfig): Promise<{ id: string; webUrl: string; name: string } | undefined> {
  for (const n of names(cfg)) {
    const l = await graph.getList(siteId, n);
    if (l) return { ...l, name: n };
  }
  return undefined;
}

/** 예약 알림 목록(없으면 '예약 알림'으로 만든다) */
export async function openRemindList(graph: Graph, siteId: string, cfg: IAppConfig): Promise<{ id: string; webUrl: string; name: string }> {
  const f = await findRemindList(graph, siteId, cfg);
  if (f) return f;
  const name = cfg.remindListName || REMIND_LIST;
  const l = await graph.createList(siteId, name, REMIND_COLUMNS);
  return { ...l, name };
}
