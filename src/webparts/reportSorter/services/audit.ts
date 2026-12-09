import { Graph } from './graph';
import { IStoreLocation, readJson, writeJson } from './store';
import { isoMonth } from './dates';

/**
 * 사용 기록: 앱 설정 폴더 '사용 기록/YYYY-MM/{계정}.json'에 한 줄씩 쌓는다.
 * 선생님마다 자기 파일에만 쓰므로 여러 명이 동시에 써도 겹치지 않는다.
 */

export interface IAuditEntry {
  /** ISO 시각 */
  at: string;
  /** 누가(이름) */
  by: string;
  email?: string;
  /** 기능 키(chat, classChange, upload, enrollment, admin …) */
  feature: string;
  /** 한 일(예: '채팅 보냄', '담당자 바꿈') */
  action: string;
  /** 대상 수(보낸 선생님 수, 올린 파일 수 등) */
  count?: number;
  detail?: string;
}

export const AUDIT_FOLDER = '사용 기록';

let ctx: { graph: Graph; loc: IStoreLocation; by: string; email: string } | undefined;
let chain: Promise<void> = Promise.resolve();

/** 계정이 바뀌거나 설정 위치를 모를 때: 앞 선생님 이름으로 기록이 남지 않게 끈다 */
export function stopAudit(): void {
  ctx = undefined;
}

export function initAudit(graph: Graph, loc: IStoreLocation, by: string, email: string): void {
  ctx = { graph, loc, by, email };
}

const monthKey = (d: Date): string => isoMonth(d);

function fileOf(email: string, d: Date): string {
  return `${AUDIT_FOLDER}/${monthKey(d)}/${email.toLowerCase().replace(/[\\/:*?"<>|#%]/g, '_')}.json`;
}

/** 기록 한 줄 남기기(실패해도 기능은 계속) */
export function audit(feature: string, action: string, count?: number, detail?: string): void {
  if (!ctx) return;
  const c = ctx;
  const now = new Date();
  const e: IAuditEntry = { at: now.toISOString(), by: c.by, email: c.email, feature, action, count, detail };
  chain = chain
    .then(async () => {
      const rel = fileOf(c.email, now);
      // 읽기가 실패하면(404 아님) 이전 기록을 덮어쓰지 않도록 이번 줄은 버린다
      const prev = await readJson<IAuditEntry[]>(c.graph, c.loc, rel);
      const list = Array.isArray(prev) ? prev : [];
      list.push(e);
      await writeJson(c.graph, c.loc, rel, list);
    })
    .catch(() => undefined);
}

/** 한 달 기록 모두 읽기(관리자 화면) */
export async function readAuditMonth(graph: Graph, loc: IStoreLocation, month: string): Promise<IAuditEntry[]> {
  const folderRel = `${AUDIT_FOLDER}/${month}`;
  let items: { id: string; name: string }[] = [];
  try {
    if (loc.folderId) {
      const f = await graph.childAt(loc.driveId, loc.folderId, folderRel);
      if (!f) return [];
      items = await graph.listChildren(loc.driveId, f.id);
    } else {
      const f = await graph.getItemByPath(loc.driveId, `${loc.path}/${folderRel}`);
      if (!f) return [];
      items = await graph.listChildren(loc.driveId, f.id);
    }
  } catch {
    return [];
  }
  const all = await Promise.all(
    items
      .filter((i) => /\.json$/i.test(i.name))
      .map((i) => readJson<IAuditEntry[]>(graph, loc, `${folderRel}/${i.name}`).catch(() => undefined))
  );
  const out: IAuditEntry[] = [];
  all.forEach((l) => {
    if (Array.isArray(l)) out.push(...l);
  });
  return out.sort((a, b) => (a.at < b.at ? 1 : -1));
}

export { monthKey };
