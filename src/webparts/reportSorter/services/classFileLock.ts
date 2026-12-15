import { CENTER_FOLDER, ICenterFolderDeps, ROLES_WAIT_NOTE, rolesNotReady } from './centerFolder';
import { IStoreLocation, updateJson } from './store';
import { IHomeroom } from './classify';
import { DETAIL_DIR, MYCLASS_DIR, yearDir } from './myClass';
import { Graph, isStatus } from './graph';
import { roleStatus } from './config';
import { roleMails } from './adminRecord';

/**
 * 파일 권한 맞추기(R1C-7·R1F-23 학생 정보 파일, R1F-16 연수증 파일).
 * centerFolder.ts의 방식(상속 끊기 → 사이트 소유자 그룹 = 모든 권한, 볼 분 = 편집)을 따르되,
 * 이미 따로 잠긴 파일도 지금 볼 분과 다르면 다시 맞춘다(담임·담당자·관리자가 바뀐 경우).
 *  - 먼저 볼 분을 모두 넣고, 넣기가 하나라도 실패하면 빼기는 하지 않는다(아무도 못 여는 일이 없게)
 *  - 사이트 소유자만 할 수 있다(웹 버전·SharePoint 권한 API). 못 하면 까닭을 돌려주고 아무것도 바꾸지 않은 것으로 본다
 * 실제 학교 사이트에서는 관리자가 앱 화면을 열 때만 돈다(시험은 가짜 sp로만).
 *  - 권한 명단을 믿을 수 있을 때만 돈다(R2F-1: 명단 옮기기 전·읽기 오류 때 기본 관리자만 남기고 다른 관리자·담당자를 빼지 않게)
 *  - 앱이 넣은 사람만 뺀다(R2C-4): 앱이 넣은 사람 id를 '관리자 기록/파일 권한 기록.json'에 남기고, 그 밖의 그룹·공유 링크·
 *    사이트 소유자가 손으로 넣은 분은 그대로 둔다. 사람 비교는 메일이 아니라 SharePoint 사용자 id로 한다(메일 ≠ UPN인 분)
 */

export { ROLES_WAIT_NOTE, rolesNotReady };

const lower = (s?: string): string => String(s || '').trim().toLowerCase();
const st = (e: unknown): number | undefined => (e as { status?: number })?.status;

interface IRole {
  PrincipalId: number;
  Member?: { Email?: string; PrincipalType?: number; LoginName?: string };
}

export interface ISpFile {
  id: string;
  name: string;
  file?: unknown;
  createdBy?: { user?: { email?: string } };
  sharepointIds?: { listId: string; listItemId: string; siteUrl: string };
}

export interface IItemRights {
  /** 이번에 상속을 끊고 잠금 */
  broke: boolean;
  /** 이미 잠겨 있었는데 권한을 고침(넣거나 뺌) */
  fixed: boolean;
  added: string[];
  removed: string[];
  /** 앱이 넣지 않아 그대로 둔 그룹·공유 링크·사람(R2C-4) */
  kept?: string[];
  /** 앞으로 앱이 맡을 사람 id(파일 권한 기록에 남김) */
  grants?: number[];
}

/** 파일마다 앱이 넣은 사람 id('목록id|항목id' → SharePoint 사용자 id) */
export interface IGrantMap {
  [item: string]: number[];
}

/** 앱이 넣은 권한 기록 읽기·쓰기. load가 undefined면 기록을 믿을 수 없음(아무도 빼지 않음) */
export interface IGrantStore {
  load: () => Promise<IGrantMap | undefined>;
  save: (changes: IGrantMap) => Promise<void>;
}

export const GRANT_FILE = '파일 권한 기록.json';
const grantRel = (): string => `${CENTER_FOLDER}/${GRANT_FILE}`;
export const grantKey = (ids: { listId: string; listItemId: string }): string => `${lower(ids.listId)}|${ids.listItemId}`;

interface IGrantFile {
  v?: number;
  items?: IGrantMap;
}

const cleanGrants = (m: unknown): IGrantMap => {
  const out: IGrantMap = {};
  if (!m || typeof m !== 'object' || Array.isArray(m)) return out;
  Object.keys(m as object).forEach((k) => {
    const v = (m as { [k: string]: unknown })[k];
    if (Array.isArray(v) && k.indexOf('|') > 0 && ['__proto__', 'constructor', 'prototype'].indexOf(k) < 0) out[k] = v.filter((x): x is number => typeof x === 'number' && isFinite(x));
  });
  return out;
};

/**
 * '00. 앱 설정/관리자 기록/파일 권한 기록.json'(관리자·담당자만 편집하게 잠기는 폴더).
 * 마지막으로 고친 분이 믿을 수 있는 관리자·담당자(writers)가 아니면 기록을 쓰지 않는다(빈 기록처럼: 사람은 앱이 넣은 것으로 봄).
 * 읽기 오류면 undefined(이번에는 아무도 빼지 않음).
 */
export function grantStore(graph: Pick<Graph, 'call'>, loc: IStoreLocation, writers: string[]): IGrantStore {
  const ok = writers.map(lower).filter((x) => /@/.test(x));
  const path = (): string => {
    const f = `${encodeURIComponent(CENTER_FOLDER)}/${encodeURIComponent(GRANT_FILE)}`;
    return loc.folderId ? `/drives/${loc.driveId}/items/${loc.folderId}:/${f}:` : `/drives/${loc.driveId}/root:/${encodeURI(loc.path || '')}/${f}:`;
  };
  // 마지막으로 읽은 기록을 믿지 못했으면 쓸 때 옛 내용을 버린다(믿지 못할 내용이 관리자 판으로 굳지 않게)
  let reset = false;
  return {
    load: async (): Promise<IGrantMap | undefined> => {
      reset = false;
      try {
        const meta = await graph.call<{ id: string; lastModifiedBy?: { user?: { email?: string } } }>('GET', `${path()}?$select=id,lastModifiedBy`);
        const by = lower(meta && meta.lastModifiedBy && meta.lastModifiedBy.user && meta.lastModifiedBy.user.email);
        if (!meta || !meta.id) return {};
        if (ok.indexOf(by) < 0) {
          reset = true;
          return {};
        }
        const buf = await graph.call<unknown>('GET', `/drives/${loc.driveId}/items/${meta.id}/content`, undefined, undefined, undefined, true);
        const text = buf instanceof ArrayBuffer ? new TextDecoder('utf-8').decode(buf).trim() : '';
        const v: IGrantFile | undefined = buf instanceof ArrayBuffer ? (text ? JSON.parse(text) : undefined) : (buf as IGrantFile);
        return cleanGrants(v && v.items);
      } catch (e) {
        if (isStatus(e, 404)) return {};
        return undefined;
      }
    },
    save: async (changes: IGrantMap): Promise<void> => {
      if (!Object.keys(changes).length) return;
      await updateJson<IGrantFile>(graph as Graph, loc, grantRel(), (cur) => ({ v: 1, items: { ...(reset ? {} : cleanGrants(cur && cur.items)), ...changes } }));
    }
  };
}

/** 앱 권한 기록(믿을 수 있는 관리자·담당자·기본 관리자가 쓴 것만 믿음) */
export function appGrantStore(graph: Pick<Graph, 'call'>, loc: IStoreLocation): IGrantStore {
  const st = roleStatus();
  return grantStore(graph, loc, roleMails(st.roles).concat(st.origin.map((p) => lower(p.email))));
}

/** 사이트에서 한 번 읽는 값(소유자 그룹·권한 종류)과 사람 id 캐시 */
export interface ISiteCtx {
  siteUrl: string;
  ownerId: number;
  fullId: number;
  editId: number;
  ids: { [mail: string]: number };
}

export async function siteCtx(d: ICenterFolderDeps, siteUrl: string): Promise<ISiteCtx> {
  const owner = await d.sp<{ Id: number }>(siteUrl, 'GET', 'web/associatedownergroup?$select=Id');
  const full = await d.sp<{ Id: number }>(siteUrl, 'GET', 'web/roledefinitions/getbytype(5)?$select=Id');
  const edit = await d.sp<{ Id: number }>(siteUrl, 'GET', 'web/roledefinitions/getbytype(3)?$select=Id');
  return { siteUrl, ownerId: owner.Id, fullId: full.Id, editId: edit.Id, ids: {} };
}

async function principal(d: ICenterFolderDeps, c: ISiteCtx, mail: string): Promise<number> {
  // eslint-disable-next-line require-atomic-updates
  if (c.ids[mail] === undefined) c.ids[mail] = (await d.sp<{ Id: number }>(c.siteUrl, 'POST', 'web/ensureuser', { logonName: `i:0#.f|membership|${mail}` })).Id;
  return c.ids[mail];
}

const mailOf = (r: IRole): string => lower((r.Member && r.Member.Email) || String((r.Member && r.Member.LoginName) || '').split('|').pop());
const labelOf = (r: IRole): string => (r.Member && r.Member.PrincipalType === 1 ? mailOf(r) : String((r.Member && r.Member.LoginName) || r.PrincipalId));

/**
 * 파일 하나를 사이트 소유자 그룹 + want(메일)만 편집하게 맞춘다.
 * 잠기지 않은 파일: 사람 id를 먼저 구한 뒤 끊는다(중간에 멈춰도 볼 분이 못 보게 되는 일을 줄이려고).
 * 잠긴 파일: 빠진 분을 넣고, 넣기가 다 되면 앱이 전에 넣은 사람 중 지금 볼 분이 아닌 분만 뺀다(R2C-4).
 *  granted: 이 파일에 앱이 전에 넣은 사람 id. undefined = 기록 없음(앞 버전이 잠근 파일: 사람은 앱이 넣은 것으로 봄, 그룹·링크는 둠),
 *  'unreadable' = 기록을 읽지 못함(아무도 빼지 않음)
 * 사람 비교는 SharePoint 사용자 id로(메일과 UPN이 다른 분을 넣자마자 빼지 않게). 메일이 맞으면 id를 따로 구하지 않는다.
 */
export async function syncItemRights(
  d: ICenterFolderDeps,
  c: ISiteCtx,
  ids: { listId: string; listItemId: string },
  wantIn: string[],
  granted?: number[] | 'unreadable'
): Promise<IItemRights> {
  const want = Array.from(new Set(wantIn.map(lower).filter((x) => /@/.test(x))));
  const item = `web/lists(guid'${ids.listId}')/items(${ids.listItemId})`;
  const out: IItemRights = { broke: false, fixed: false, added: [], removed: [], kept: [], grants: [] };
  const u = await d.sp<{ HasUniqueRoleAssignments?: boolean }>(c.siteUrl, 'GET', `${item}?$select=HasUniqueRoleAssignments`);
  if (!u || !u.HasUniqueRoleAssignments) {
    const pids: number[] = [];
    for (const m of want) pids.push(await principal(d, c, m));
    await d.sp(c.siteUrl, 'POST', `${item}/breakroleinheritance(copyRoleAssignments=false,clearSubscopes=true)`);
    await d.sp(c.siteUrl, 'POST', `${item}/roleassignments/addroleassignment(principalid=${c.ownerId},roledefid=${c.fullId})`);
    for (const id of pids) await d.sp(c.siteUrl, 'POST', `${item}/roleassignments/addroleassignment(principalid=${id},roledefid=${c.editId})`);
    out.broke = true;
    out.added = want.slice();
    out.grants = pids.slice();
    return out;
  }
  const list = await d.sp<{ value?: IRole[] }>(c.siteUrl, 'GET', `${item}/roleassignments?$expand=Member&$select=PrincipalId,Member/Email,Member/PrincipalType,Member/LoginName`);
  const now = (list && list.value) || [];
  if (!now.some((r) => r.PrincipalId === c.ownerId)) {
    await d.sp(c.siteUrl, 'POST', `${item}/roleassignments/addroleassignment(principalid=${c.ownerId},roledefid=${c.fullId})`);
    out.fixed = true;
  }
  const people = now.filter((r) => r.PrincipalId !== c.ownerId && !!r.Member && r.Member.PrincipalType === 1);
  const wantIds: number[] = [];
  // 넣기 먼저(실패하면 던져서 빼기를 하지 않음)
  for (const mail of want) {
    const byMail = people.find((r) => mailOf(r) === mail);
    if (byMail) {
      wantIds.push(byMail.PrincipalId);
      continue;
    }
    const id = await principal(d, c, mail);
    wantIds.push(id);
    if (now.some((r) => r.PrincipalId === id)) continue;
    await d.sp(c.siteUrl, 'POST', `${item}/roleassignments/addroleassignment(principalid=${id},roledefid=${c.editId})`);
    out.added.push(mail);
    out.fixed = true;
  }
  out.grants = wantIds.slice();
  for (const r of now) {
    if (r.PrincipalId === c.ownerId || wantIds.indexOf(r.PrincipalId) >= 0) continue;
    const isPerson = !!r.Member && r.Member.PrincipalType === 1;
    const mine = granted === 'unreadable' ? false : granted === undefined ? isPerson : granted.indexOf(r.PrincipalId) >= 0;
    if (!mine) {
      out.kept!.push(labelOf(r));
      continue;
    }
    await d.sp(c.siteUrl, 'DELETE', `${item}/roleassignments/getbyprincipalid(${r.PrincipalId})`);
    out.removed.push(labelOf(r));
    out.fixed = true;
  }
  return out;
}

/** 폴더 안 파일(하위 폴더 빼고) 모두: id·이름·만든 분·SharePoint 위치 */
export async function listFolderFiles(d: ICenterFolderDeps, first: string): Promise<ISpFile[]> {
  const files: ISpFile[] = [];
  let next: string | undefined = first;
  while (next) {
    const page: { value?: ISpFile[]; '@odata.nextLink'?: string } = await d.call('GET', next);
    ((page && page.value) || []).forEach((x) => {
      if (x && x.file && x.sharepointIds && x.sharepointIds.siteUrl) files.push(x);
    });
    next = page && page['@odata.nextLink'];
  }
  return files;
}

// ---------------------------------------------------------------- 학생 정보 파일(반별)

export interface IClassLockResult {
  ok: boolean;
  /** 이번에 잠근 파일 수 */
  locked: number;
  /** 이미 잠겨 있었는데 볼 분을 다시 맞춘 파일 수(담임이 바뀐 경우 등) */
  fixed: number;
  /** 손댈 것이 없던 파일 수 */
  same: number;
  /** 담임 메일을 정하지 못해 건드리지 않은 반('1-2') */
  skipped: string[];
  /** 반을 알 수 없는 파일 이름(관리자만 보게 잠금) */
  unknown: string[];
  /** 앱이 넣지 않아 그대로 둔 그룹·공유 링크·사람이 있는 파일 수(R2C-4) */
  foreign?: number;
  /** 권한을 맞춘 학년도(R2F-5) */
  years?: number[];
  /** 담임 명단을 쓸 수 없어 건드리지 않은 학년도(R2C-3) */
  waitYears?: number[];
  /** 권한 명단을 믿을 수 없어 아무것도 하지 않음(R2F-1) */
  waiting?: boolean;
  error?: string;
}

/** '학생 상세 1-2.xlsx' → 1학년 2반 */
export function classOfDetailFile(name: string): { grade: number; cls: number } | undefined {
  const m = /^학생 상세 (\d)-(\d{1,2})\.xlsx$/i.exec(String(name || '').trim());
  if (!m) return undefined;
  const grade = Number(m[1]);
  const cls = Number(m[2]);
  return grade >= 1 && grade <= 3 && cls >= 1 ? { grade, cls } : undefined;
}

/**
 * 반마다 볼 수 있는 담임 메일. 담임 명단에 메일이 없으면 선생님 목록에서 이름이 한 분만 맞을 때 그 메일.
 * 반에 담임 줄이 있는데 한 분이라도 메일을 정하지 못하면 undefined(그 반 파일은 건드리지 않음: 담임이 못 열게 되지 않게).
 * 담임 줄이 아예 없는 반도 undefined(R2C-3: 명단을 못 읽었거나 반이 빠진 명단으로 담임 권한을 지우지 않게)
 */
export function classViewers(homerooms: IHomeroom[], teachers: { name: string; email: string }[] | undefined, grade: number, cls: number): string[] | undefined {
  const hs = homerooms.filter((h) => h.grade === grade && h.cls === cls);
  if (!hs.length) return undefined;
  const out: string[] = [];
  for (const h of hs) {
    const mail = lower(h.teacherEmail);
    if (/@/.test(mail)) {
      out.push(mail);
      continue;
    }
    const name = String(h.teacherName || '').trim();
    const hit = name && teachers ? teachers.filter((t) => String(t.name || '').trim() === name && /@/.test(t.email || '')) : [];
    if (hit.length !== 1) return undefined;
    out.push(lower(hit[0].email));
  }
  return out;
}

export const CLASS_LOCK_FAIL = (why: string): string =>
  `학생 정보 파일(생년월일·전화·상담 기록)을 그 반 담임·관리자만 보게 맞추지 못했습니다. 그동안은 반별 학생 정보 파일을 다른 선생님도 SharePoint에서 열 수 있습니다. ${why}`.trim();

const lockWhy = (e: unknown): string => {
  const s = st(e);
  return s === 401 || s === 403
    ? '파일 권한을 바꾸려면 이 SharePoint 사이트의 소유자여야 합니다. 사이트 소유자인 관리자가 ⚙️ 관리 › 새 학년도·학생 자료를 한 번 열면 맞춰집니다.'
    : `잠시 뒤 이 화면을 다시 열어 주세요. (${String((e as { message?: string })?.message || e)})`;
};

/** 기록을 한 번 읽어 파일마다 넘기고, 바뀐 것만 모았다가 끝에 한 번 쓴다 */
class GrantBook {
  /** 읽은 기록(undefined = 읽지 못함) */
  private map: IGrantMap | undefined;
  private loaded = false;
  public changes: IGrantMap = {};
  constructor(private marks?: IGrantStore) {}
  public async of(ids: { listId: string; listItemId: string }): Promise<number[] | 'unreadable' | undefined> {
    if (!this.marks) return undefined;
    if (!this.loaded) {
      this.loaded = true;
      this.map = await this.marks.load().catch(() => undefined);
    }
    // 기록을 읽지 못함 → 아무도 빼지 않음
    if (!this.map) return 'unreadable';
    return this.map[grantKey(ids)];
  }
  public note(ids: { listId: string; listItemId: string }, r: IItemRights): void {
    if (!this.marks || !r.grants) return;
    const k = grantKey(ids);
    const prev = this.map ? this.map[k] : undefined;
    const next = r.grants.slice().sort((a, b) => a - b);
    if (!prev || prev.length !== next.length || prev.some((x, i) => x !== next[i])) this.changes[k] = next;
  }
  public async flush(): Promise<void> {
    if (this.marks && this.map) await this.marks.save(this.changes).catch(() => undefined);
  }
}

/**
 * '우리 반/{학년도}/학생 정보' 폴더의 반 파일마다 사이트 소유자 그룹 + 관리자 + 그 반 담임만 편집하게 맞춘다(R1C-7).
 * 폴더 자체는 잠그지 않는다(담임이 처음 저장할 때 새 파일을 만들 수 있게). 새로 생긴 파일은 다음에 관리자가 화면을 열 때 잠긴다.
 * viewers(grade, cls): 그 반 담임 메일(undefined면 그 반 파일은 건드리지 않음)
 * marks: 앱이 넣은 권한 기록(없으면 앞 버전처럼 사람은 앱이 넣은 것으로 봄. 그룹·링크는 늘 둠)
 */
export async function lockClassFiles(
  d: ICenterFolderDeps,
  loc: IStoreLocation,
  year: number,
  admins: string[],
  viewers: (grade: number, cls: number) => string[] | undefined,
  marks?: IGrantStore
): Promise<IClassLockResult> {
  const out: IClassLockResult = { ok: false, locked: 0, fixed: 0, same: 0, skipped: [], unknown: [] };
  const wait = rolesNotReady();
  if (wait) return { ...out, waiting: true, error: wait };
  const adm = admins.map(lower).filter((x) => /@/.test(x));
  if (!adm.length) return { ...out, error: CLASS_LOCK_FAIL('관리자 메일을 찾지 못해 권한을 맞추지 않았습니다.') };
  if (!loc.folderId) return { ...out, error: CLASS_LOCK_FAIL('앱 설정 폴더를 찾지 못했습니다.') };
  const book = new GrantBook(marks);
  const rel = `${MYCLASS_DIR}/${yearDir(year)}/${DETAIL_DIR}`;
  try {
    let folderId: string;
    try {
      const f = await d.call<{ id: string }>('GET', `/drives/${loc.driveId}/items/${loc.folderId}:/${rel.split('/').map(encodeURIComponent).join('/')}?$select=id`);
      folderId = f.id;
    } catch (e) {
      // 아직 그 학년도 학생 정보 폴더가 없음: 할 일 없음
      if (st(e) === 404) return { ...out, ok: true };
      throw e;
    }
    const files = await listFolderFiles(d, `/drives/${loc.driveId}/items/${folderId}/children?$top=200&$select=id,name,file,sharepointIds`);
    if (!files.length) return { ...out, ok: true };
    const c = await siteCtx(d, files[0].sharepointIds!.siteUrl);
    for (const f of files) {
      const gc = classOfDetailFile(f.name);
      let who: string[] | undefined;
      if (!gc) {
        out.unknown.push(f.name);
        who = [];
      } else {
        who = viewers(gc.grade, gc.cls);
        if (!who) {
          out.skipped.push(`${gc.grade}-${gc.cls}`);
          continue;
        }
      }
      const ids = f.sharepointIds!;
      const r = await syncItemRights(d, c, ids, adm.concat(who), await book.of(ids));
      book.note(ids, r);
      if (r.kept && r.kept.length) out.foreign = (out.foreign || 0) + 1;
      if (r.broke) out.locked++;
      else if (r.fixed) out.fixed++;
      else out.same++;
    }
    await book.flush();
    return { ...out, ok: true };
  } catch (e) {
    await book.flush();
    return { ...out, error: CLASS_LOCK_FAIL(lockWhy(e)) };
  }
}

/** '우리 반' 폴더에 있는 학년도(학년도 폴더 이름) */
export async function classFileYears(d: ICenterFolderDeps, loc: IStoreLocation): Promise<number[]> {
  if (!loc.folderId) return [];
  let root: { id: string };
  try {
    root = await d.call<{ id: string }>('GET', `/drives/${loc.driveId}/items/${loc.folderId}:/${encodeURIComponent(MYCLASS_DIR)}?$select=id`);
  } catch (e) {
    if (st(e) === 404) return [];
    throw e;
  }
  const out: number[] = [];
  let next: string | undefined = `/drives/${loc.driveId}/items/${root.id}/children?$top=200&$select=id,name,folder`;
  while (next) {
    const page: { value?: { name?: string; folder?: unknown }[]; '@odata.nextLink'?: string } = await d.call('GET', next);
    ((page && page.value) || []).forEach((x) => {
      const m = x && x.folder ? /^(\d{4})학년도$/.exec(String(x.name || '')) : undefined;
      if (m) out.push(Number(m[1]));
    });
    next = page && page['@odata.nextLink'];
  }
  return out.sort((a, b) => a - b);
}

/**
 * 모든 학년도의 반 파일을 맞춘다(R2F-5): 명단 학년도는 관리자 + 그 반 담임, 다른 학년도(지난 학년도·미리 올린 새 학년도)는 관리자만.
 * viewers가 undefined면(담임 명단을 못 읽었거나 비었거나 지난 학년도 명단) 명단 학년도 파일은 건드리지 않는다(R2C-3).
 * 새 학년도 파일은 명단을 그 학년도로 바꾸면 다시 열 때 담임이 들어간다.
 * ongoing: 아직 끝나지 않은 학년도(2월에 명단을 새 학년도로 미리 바꿨을 때 지금 학년도). 그 학년도 파일은 담임이 아직 쓰므로 건드리지 않는다
 */
export async function lockAllClassFiles(
  d: ICenterFolderDeps,
  loc: IStoreLocation,
  rosterYear: number,
  admins: string[],
  viewers: ((grade: number, cls: number) => string[] | undefined) | undefined,
  marks?: IGrantStore,
  ongoing?: number
): Promise<IClassLockResult> {
  const out: IClassLockResult = { ok: true, locked: 0, fixed: 0, same: 0, skipped: [], unknown: [], years: [], waitYears: [] };
  const wait = rolesNotReady();
  if (wait) return { ...out, ok: false, waiting: true, error: wait };
  let years: number[];
  try {
    years = await classFileYears(d, loc);
  } catch (e) {
    return { ...out, ok: false, error: CLASS_LOCK_FAIL(lockWhy(e)) };
  }
  for (const y of years) {
    if (y !== rosterYear && y === ongoing) continue;
    if (y === rosterYear && !viewers) {
      out.waitYears!.push(y);
      continue;
    }
    const r = await lockClassFiles(d, loc, y, admins, y === rosterYear ? viewers! : () => [], marks);
    out.locked += r.locked;
    out.fixed += r.fixed;
    out.same += r.same;
    out.skipped.push(...r.skipped.map((x) => (y === rosterYear ? x : `${y}학년도 ${x}`)));
    out.unknown.push(...r.unknown);
    if (r.foreign) out.foreign = (out.foreign || 0) + r.foreign;
    if (!r.ok) {
      out.ok = false;
      out.error = r.error;
      // 사이트 소유자가 아니면 다른 학년도도 안 된다
      break;
    }
    out.years!.push(y);
  }
  return out;
}

/** 결과 한 줄(관리자 화면). 바꾼 것도 문제도 없으면 undefined */
export function classLockNote(r: IClassLockResult): { ok: boolean; text: string } | undefined {
  if (r.error) return { ok: false, text: r.error };
  const parts: string[] = [];
  if (r.locked || r.fixed) parts.push(`학생 정보 파일 ${r.locked + r.fixed}개를 그 반 담임·관리자만 보게 맞췄습니다${r.years && r.years.length > 1 ? '(지난·다음 학년도 파일은 관리자만)' : ''}.`);
  if (r.waitYears && r.waitYears.length)
    parts.push(`담임 명단을 읽지 못했거나 비어 있어 ${r.waitYears.join('·')}학년도 학생 정보 파일 권한은 그대로 두었습니다(다른 선생님도 열 수 있음). 담임 명단을 확인한 뒤 이 화면을 다시 열어 주세요.`);
  if (r.skipped.length)
    parts.push(`담임 메일을 정하지 못했거나 담임 명단에 없는 반(${r.skipped.join(', ')})의 학생 정보 파일은 담임이 못 열게 될까 봐 그대로 두었습니다(다른 선생님도 열 수 있음). 담임 명단에 담임과 메일을 적어 주세요.`);
  if (r.unknown.length) parts.push(`반을 알 수 없는 파일 ${r.unknown.length}개는 관리자만 보게 맞췄습니다.`);
  if (r.foreign) parts.push(`학생 정보 파일 ${r.foreign}개에 앱이 넣지 않은 공유 링크·그룹·사람이 있어 그대로 두었습니다. 필요 없으면 SharePoint의 '액세스 관리'에서 빼 주세요.`);
  if (!parts.length) return undefined;
  return { ok: !r.skipped.length && !(r.waitYears && r.waitYears.length), text: parts.join(' ') };
}

// ---------------------------------------------------------------- 연수증 파일(R1F-16)

export interface ICertSyncResult {
  ok: boolean;
  locked: number;
  /** 이미 잠긴 파일인데 담당자가 바뀌어 다시 맞춘 수 */
  fixed: number;
  same: number;
  /** 앱이 넣지 않아 그대로 둔 그룹·공유 링크·사람이 있는 파일 수 */
  foreign?: number;
  /** 권한 명단을 믿을 수 없어 아무것도 하지 않음(R2F-1) */
  waiting?: boolean;
  error?: string;
}

/**
 * 연수 폴더 안 연수증 파일마다 사이트 소유자 그룹 + 관리자·그 부서 담당자(managers) + 올린 분만 편집하게 맞춘다.
 * centerFolder.secureCertFiles와 같지만, 이미 잠긴 파일도 담당자가 바뀌었으면 다시 맞춘다(새 담당자는 열고, 떠난 담당자는 빠지게).
 */
export async function syncCertFiles(d: ICenterFolderDeps, driveId: string, folderId: string, managers: string[], marks?: IGrantStore): Promise<ICertSyncResult> {
  const out: ICertSyncResult = { ok: false, locked: 0, fixed: 0, same: 0 };
  const wait = rolesNotReady();
  if (wait) return { ...out, waiting: true, error: wait };
  const want = Array.from(new Set(managers.map(lower).filter((x) => /@/.test(x))));
  if (!want.length) return { ...out, error: '관리자·담당자 메일을 찾지 못해 연수증 파일 권한을 맞추지 않았습니다.' };
  const book = new GrantBook(marks);
  try {
    const files = await listFolderFiles(d, `/drives/${driveId}/items/${folderId}/children?$top=200&$select=id,name,file,createdBy,sharepointIds`);
    if (!files.length) return { ...out, ok: true };
    const c = await siteCtx(d, files[0].sharepointIds!.siteUrl);
    for (const f of files) {
      const by = lower(f.createdBy && f.createdBy.user && f.createdBy.user.email);
      const ids = f.sharepointIds!;
      const r = await syncItemRights(d, c, ids, /@/.test(by) ? want.concat(by) : want, await book.of(ids));
      book.note(ids, r);
      if (r.kept && r.kept.length) out.foreign = (out.foreign || 0) + 1;
      if (r.broke) out.locked++;
      else if (r.fixed) out.fixed++;
      else out.same++;
    }
    await book.flush();
    return { ...out, ok: true };
  } catch (e) {
    await book.flush();
    const s = st(e);
    const why =
      s === 401 || s === 403
        ? '연수증 파일 권한을 바꾸려면 이 SharePoint 사이트의 소유자여야 합니다. 사이트 소유자인 관리자가 이 연수를 열면 맞춰집니다.'
        : `연수증 파일 권한을 맞추지 못했습니다. 잠시 뒤 이 연수를 다시 열어 주세요. (${String((e as { message?: string })?.message || e)})`;
    return { ...out, error: why };
  }
}
