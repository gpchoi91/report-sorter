import { Graph, getAllPages } from './graph';
import { IStoreLocation, readJson, updateJson } from './store';
import { isoMonth } from './dates';
import { pool } from './pool';

/**
 * 사용 기록: 앱 설정 폴더 '사용 기록/YYYY-MM/{계정}.json'에 한 줄씩 쌓는다.
 * 선생님마다 자기 파일에만 쓰므로 여러 명이 동시에 써도 겹치지 않는다.
 *
 * 한계(E-31): 파일이 공용 설정 폴더에 있어 본인(과 폴더를 고칠 수 있는 분)이 자기 기록 파일을 고치거나 지울 수 있다.
 * 관리자만 쓸 수 있는 곳(서버 쪽 추가 전용 저장소)으로 옮기려면 모든 선생님의 기록을 서버(API)가 받아 써야 해서
 * 지금 구조(브라우저가 Graph로 직접 씀)로는 할 수 없다. 대신 관리자가 읽을 때 SharePoint 판 기록으로 고친 흔적을 찾아 알린다:
 *  - 기록은 덧붙이기만 하므로 판마다 파일이 커져야 한다. 판 사이에 크기가 줄었으면 줄을 지운(고친) 흔적
 *  - 그 계정이 아닌 다른 계정이 고친 판
 *  - 파일 안 줄의 계정이 파일 이름의 계정과 다름
 * 파일을 통째로 지우거나 판 기록까지 지우면 찾을 수 없다(SharePoint 감사 로그·보존 정책으로 막아야 함, 관리 안내 참고).
 *
 * 1년이 지난 달의 폴더는 관리자가 사용 기록 화면을 열 때 지운다(purgeOldAudit, 2026-12-26 선생님 결정).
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

/** 파일 이름의 계정 부분 */
export const auditFileKey = (email: string): string => email.toLowerCase().replace(/[\\/:*?"<>|#%]/g, '_');

function fileOf(email: string, d: Date): string {
  return `${AUDIT_FOLDER}/${monthKey(d)}/${auditFileKey(email)}.json`;
}

let failures = 0;
/** 이 창에서 기록을 남기지 못한 횟수(권한·네트워크). 화면이 "사용 기록을 남기지 못했습니다"를 보일 때 쓴다 */
export function auditFailures(): number {
  return failures;
}

/** 기록 한 줄 남기기(실패해도 기능은 계속, 실패 수는 auditFailures로) */
export function audit(feature: string, action: string, count?: number, detail?: string): void {
  if (!ctx) return;
  const c = ctx;
  const now = new Date();
  const e: IAuditEntry = { at: now.toISOString(), by: c.by, email: c.email, feature, action, count, detail };
  chain = chain
    .then(async () => {
      const rel = fileOf(c.email, now);
      // 읽기가 실패하면(404 아님) 이전 기록을 덮어쓰지 않도록 이번 줄은 버린다.
      // 판(eTag)을 보고 덧붙인다: 같은 계정의 두 창이 겹쳐 써도 줄을 잃지 않고, 판마다 파일이 커지기만 한다(고친 흔적 찾기의 바탕)
      await updateJson<IAuditEntry[]>(c.graph, c.loc, rel, (prev) => (Array.isArray(prev) ? prev : []).concat([e]));
    })
    .catch(() => {
      failures++;
    });
}

interface IAuditVersion {
  id: string;
  size?: number;
  lastModifiedDateTime?: string;
  lastModifiedBy?: { user?: { email?: string; displayName?: string } };
}

/**
 * 기록 파일 하나의 고친 흔적(E-31). owner = 파일 이름의 계정 부분, versions = 판 목록, entries = 지금 내용.
 * 판 번호 순으로 크기가 줄었거나, 다른 계정이 고친 판이 있거나, 줄의 계정이 파일 계정과 다르면 까닭을 돌려준다.
 */
export function auditTamperSigns(owner: string, versions: IAuditVersion[], entries: IAuditEntry[]): string[] {
  const out: string[] = [];
  const num = (id: string): number => {
    const n = parseFloat(id);
    return isFinite(n) ? n : Number.MAX_VALUE;
  };
  const vs = versions.filter((v) => v && typeof v.id === 'string').sort((a, b) => num(a.id) - num(b.id));
  for (let i = 1; i < vs.length; i++) {
    const a = vs[i - 1];
    const b = vs[i];
    if (typeof a.size === 'number' && typeof b.size === 'number' && b.size < a.size) out.push(`${b.id} 버전(파일 버전 기록)에서 파일이 줄었습니다(기록 줄을 지운 흔적). 파일 ⋯ › 버전 기록에서 확인할 수 있습니다`);
  }
  const others: string[] = [];
  vs.forEach((v) => {
    const by = v.lastModifiedBy && v.lastModifiedBy.user;
    const mail = by && by.email ? auditFileKey(by.email) : '';
    // 메일이 비어 있는 판은 판정하지 않는다(관리 전용 계정 등)
    if (mail && mail !== owner && others.indexOf(mail) < 0) others.push(mail);
  });
  if (others.length) out.push(`다른 계정(${others.join(', ')})이 고친 버전이 있습니다`);
  const strange = entries.filter((e) => e && e.email && auditFileKey(e.email) !== owner).length;
  if (strange) out.push(`파일 계정과 다른 계정의 줄이 ${strange}개 있습니다`);
  return out;
}

/** 사용 기록 파일을 동시에 몇 개씩 읽을지 */
export const AUDIT_READ_POOL = 4;

/**
 * 한 달 기록 모두 읽기(관리자 화면). 기록 파일에 고친 흔적이 있으면 feature 'audit'의 ⚠️ 줄을 더한다(E-31)
 * onFail: 다 읽지 못한 때 부른다(폴더를 못 읽었으면 까닭, 일부 선생님 파일만이면 못 읽은 수). 없는 달은 실패가 아니다(R3H-3)
 */
export async function readAuditMonth(
  graph: Graph,
  loc: IStoreLocation,
  month: string,
  onFail?: (f: { folder?: unknown; files?: number }) => void
): Promise<IAuditEntry[]> {
  const folderRel = `${AUDIT_FOLDER}/${month}`;
  let items: { id: string; name: string; lastModifiedDateTime?: string }[] = [];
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
  } catch (e) {
    if (onFail) onFail({ folder: e || new Error('읽지 못함') });
    return [];
  }
  const files = items.filter((i) => /\.json$/i.test(i.name));
  // 선생님 파일마다 내용·판 목록을 읽는다: 한꺼번에 부르면 요청 과다(429)가 몰려 화면이 오래 멈추므로 4개씩만(R3C-9)
  let unread = 0;
  const all = await pool(files, AUDIT_READ_POOL, async (i) => {
    const list = await readJson<IAuditEntry[]>(graph, loc, `${folderRel}/${i.name}`).catch(() => {
      unread++;
      return undefined;
    });
    const entries = Array.isArray(list) ? list : [];
    // 판 기록으로 고친 흔적 찾기(못 읽으면 건너뜀: 기록 보기는 그대로)
    const versions = await getAllPages<IAuditVersion>(graph, `/drives/${loc.driveId}/items/${i.id}/versions?$select=id,size,lastModifiedDateTime,lastModifiedBy`).catch(
      () => undefined
    );
    const signs = versions ? auditTamperSigns(i.name.replace(/\.json$/i, ''), versions.value, entries) : [];
    const warn: IAuditEntry[] = signs.length
      ? [
          {
            at: i.lastModifiedDateTime || (entries.length ? entries[entries.length - 1].at : new Date().toISOString()),
            by: '기록 점검',
            feature: 'audit',
            action: '⚠️ 사용 기록 파일에 고친 흔적',
            detail: `${i.name}: ${signs.join(' · ')}`
          }
        ]
      : [];
    return { entries, warn, ok: Array.isArray(list) };
  });
  if (unread && onFail) onFail({ files: unread });
  const out: IAuditEntry[] = [];
  all.forEach((r) => {
    if (r.ok) out.push(...r.entries);
    out.push(...r.warn);
  });
  return out.sort((a, b) => (a.at < b.at ? 1 : -1));
}

/** 이번 달 앞으로 남겨 두는 달 수. 이번 달이 2026-12면 2025-12까지 남고(아직 1년이 안 지난 날이 있음) 2025-11부터 지운다 */
export const AUDIT_KEEP_MONTHS = 12;

/** 남아 있는 달(이번 달부터 거꾸로 13개): 화면의 달 목록 */
export function auditMonths(now: Date = new Date()): string[] {
  const out: string[] = [];
  for (let i = 0; i <= AUDIT_KEEP_MONTHS; i++) out.push(monthKey(new Date(now.getFullYear(), now.getMonth() - i, 1)));
  return out;
}

/**
 * '사용 기록' 폴더 안 항목 가운데 지울 달(이름이 정확히 YYYY-MM인 폴더이고 그 달 전체가 1년이 넘은 것, 오래된 것부터).
 * 지금이 언제인지는 이 컴퓨터 시계만 믿지 않는다: 항목의 고친 시각(lastModifiedDateTime)은 서버가 적어 실제 지금보다 앞설 수 없으므로,
 * 그 가운데 가장 새것과 이 컴퓨터 시계 중 이른 쪽을 쓴다. 시계가 미래로 가 있어도 최근 기록은 지워지지 않고, 늦게 가면 덜 지울 뿐이다.
 * (graph.serverNow는 반나절 넘게 어긋난 차이를 버려 시계가 몇 달 틀린 때를 못 막고, 폴더 이름은 시계가 틀린 기기가 만들 수 있어 쓰지 않는다)
 */
export function oldAuditMonths(items: { name: string; folder?: unknown; lastModifiedDateTime?: string }[], pc: Date = new Date()): string[] {
  const stamps = items.map((i) => Date.parse(i.lastModifiedDateTime || '')).filter((t) => !isNaN(t));
  if (!stamps.length) return [];
  const keep = auditMonths(new Date(Math.min(pc.getTime(), Math.max(...stamps))));
  const oldest = keep[keep.length - 1];
  return items
    .filter((i) => !!i.folder && /^\d{4}-(0[1-9]|1[0-2])$/.test(i.name) && i.name < oldest)
    .map((i) => i.name)
    .sort();
}

/**
 * 1년이 지난 달의 기록 폴더 지우기(SharePoint 휴지통으로 감). 지운 달을 돌려준다.
 * 관리자 화면(관리 › 사용 기록)에서만 부른다. API(피클)는 읽기만 하고 이것을 부르지 않는다.
 */
export async function purgeOldAudit(graph: Graph, loc: IStoreLocation): Promise<string[]> {
  const root = loc.folderId ? await graph.childAt(loc.driveId, loc.folderId, AUDIT_FOLDER) : await graph.getItemByPath(loc.driveId, `${loc.path}/${AUDIT_FOLDER}`);
  if (!root) return [];
  const gone: string[] = [];
  for (const m of oldAuditMonths(await graph.listChildren(loc.driveId, root.id))) {
    // 한 달을 못 지워도(잠김·보존 정책 등) 나머지는 지운다. 남은 달은 다음에 화면을 열 때 다시 한다
    if (await graph.deleteAt(loc.driveId, root.id, m).catch(() => false)) gone.push(m);
  }
  return gone;
}

export { monthKey };
