import { ICenterFolderDeps } from './centerFolder';
import { IStoreLocation } from './store';
import { IHomeroom } from './classify';
import { DETAIL_DIR, MYCLASS_DIR, yearDir } from './myClass';

/**
 * 파일 권한 맞추기(R1C-7·R1F-23 학생 정보 파일, R1F-16 연수증 파일).
 * centerFolder.ts의 방식(상속 끊기 → 사이트 소유자 그룹 = 모든 권한, 볼 분 = 편집)을 따르되,
 * 이미 따로 잠긴 파일도 지금 볼 분과 다르면 다시 맞춘다(담임·담당자·관리자가 바뀐 경우).
 *  - 먼저 볼 분을 모두 넣고, 넣기가 하나라도 실패하면 빼기는 하지 않는다(아무도 못 여는 일이 없게)
 *  - 사이트 소유자만 할 수 있다(웹 버전·SharePoint 권한 API). 못 하면 까닭을 돌려주고 아무것도 바꾸지 않은 것으로 본다
 * 실제 학교 사이트에서는 관리자가 앱 화면을 열 때만 돈다(시험은 가짜 sp로만).
 */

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

/**
 * 파일 하나를 사이트 소유자 그룹 + want(메일)만 편집하게 맞춘다.
 * 잠기지 않은 파일: 사람 id를 먼저 구한 뒤 끊는다(중간에 멈춰도 볼 분이 못 보게 되는 일을 줄이려고).
 * 잠긴 파일: 빠진 분을 넣고, 넣기가 다 되면 그 밖의 사람·그룹(소유자 그룹 빼고)을 뺀다.
 */
export async function syncItemRights(d: ICenterFolderDeps, c: ISiteCtx, ids: { listId: string; listItemId: string }, wantIn: string[]): Promise<IItemRights> {
  const want = Array.from(new Set(wantIn.map(lower).filter((x) => /@/.test(x))));
  const item = `web/lists(guid'${ids.listId}')/items(${ids.listItemId})`;
  const out: IItemRights = { broke: false, fixed: false, added: [], removed: [] };
  const u = await d.sp<{ HasUniqueRoleAssignments?: boolean }>(c.siteUrl, 'GET', `${item}?$select=HasUniqueRoleAssignments`);
  if (!u || !u.HasUniqueRoleAssignments) {
    const pids: number[] = [];
    for (const m of want) pids.push(await principal(d, c, m));
    await d.sp(c.siteUrl, 'POST', `${item}/breakroleinheritance(copyRoleAssignments=false,clearSubscopes=true)`);
    await d.sp(c.siteUrl, 'POST', `${item}/roleassignments/addroleassignment(principalid=${c.ownerId},roledefid=${c.fullId})`);
    for (const id of pids) await d.sp(c.siteUrl, 'POST', `${item}/roleassignments/addroleassignment(principalid=${id},roledefid=${c.editId})`);
    out.broke = true;
    out.added = want.slice();
    return out;
  }
  const list = await d.sp<{ value?: IRole[] }>(c.siteUrl, 'GET', `${item}/roleassignments?$expand=Member&$select=PrincipalId,Member/Email,Member/PrincipalType,Member/LoginName`);
  const now = (list && list.value) || [];
  if (!now.some((r) => r.PrincipalId === c.ownerId)) {
    await d.sp(c.siteUrl, 'POST', `${item}/roleassignments/addroleassignment(principalid=${c.ownerId},roledefid=${c.fullId})`);
    out.fixed = true;
  }
  const people = now.filter((r) => r.PrincipalId !== c.ownerId && !!r.Member && r.Member.PrincipalType === 1);
  const kept = people.map(mailOf);
  // 넣기 먼저(실패하면 던져서 빼기를 하지 않음)
  for (const mail of want) {
    if (kept.indexOf(mail) >= 0) continue;
    const id = await principal(d, c, mail);
    await d.sp(c.siteUrl, 'POST', `${item}/roleassignments/addroleassignment(principalid=${id},roledefid=${c.editId})`);
    out.added.push(mail);
    out.fixed = true;
  }
  for (const r of now) {
    if (r.PrincipalId === c.ownerId) continue;
    const isPerson = !!r.Member && r.Member.PrincipalType === 1;
    if (isPerson && want.indexOf(mailOf(r)) >= 0) continue;
    await d.sp(c.siteUrl, 'DELETE', `${item}/roleassignments/getbyprincipalid(${r.PrincipalId})`);
    out.removed.push(isPerson ? mailOf(r) : String((r.Member && r.Member.LoginName) || r.PrincipalId));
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
 * 담임 줄이 아예 없는 반은 [](관리자만).
 */
export function classViewers(homerooms: IHomeroom[], teachers: { name: string; email: string }[] | undefined, grade: number, cls: number): string[] | undefined {
  const hs = homerooms.filter((h) => h.grade === grade && h.cls === cls);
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

/**
 * '우리 반/{학년도}/학생 정보' 폴더의 반 파일마다 사이트 소유자 그룹 + 관리자 + 그 반 담임만 편집하게 맞춘다(R1C-7).
 * 폴더 자체는 잠그지 않는다(담임이 처음 저장할 때 새 파일을 만들 수 있게). 새로 생긴 파일은 다음에 관리자가 화면을 열 때 잠긴다.
 * viewers(grade, cls): 그 반 담임 메일(undefined면 그 반 파일은 건드리지 않음)
 */
export async function lockClassFiles(
  d: ICenterFolderDeps,
  loc: IStoreLocation,
  year: number,
  admins: string[],
  viewers: (grade: number, cls: number) => string[] | undefined
): Promise<IClassLockResult> {
  const out: IClassLockResult = { ok: false, locked: 0, fixed: 0, same: 0, skipped: [], unknown: [] };
  const adm = admins.map(lower).filter((x) => /@/.test(x));
  if (!adm.length) return { ...out, error: CLASS_LOCK_FAIL('관리자 메일을 찾지 못해 권한을 맞추지 않았습니다.') };
  if (!loc.folderId) return { ...out, error: CLASS_LOCK_FAIL('앱 설정 폴더를 찾지 못했습니다.') };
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
      const r = await syncItemRights(d, c, f.sharepointIds!, adm.concat(who));
      if (r.broke) out.locked++;
      else if (r.fixed) out.fixed++;
      else out.same++;
    }
    return { ...out, ok: true };
  } catch (e) {
    const s = st(e);
    const why =
      s === 401 || s === 403
        ? '파일 권한을 바꾸려면 이 SharePoint 사이트의 소유자여야 합니다. 사이트 소유자인 관리자가 ⚙️ 관리 › 새 학년도·학생 자료를 한 번 열면 맞춰집니다.'
        : `잠시 뒤 이 화면을 다시 열어 주세요. (${String((e as { message?: string })?.message || e)})`;
    return { ...out, error: CLASS_LOCK_FAIL(why) };
  }
}

/** 결과 한 줄(관리자 화면). 바꾼 것도 문제도 없으면 undefined */
export function classLockNote(r: IClassLockResult): { ok: boolean; text: string } | undefined {
  if (r.error) return { ok: false, text: r.error };
  const parts: string[] = [];
  if (r.locked || r.fixed) parts.push(`학생 정보 파일 ${r.locked + r.fixed}개를 그 반 담임·관리자만 보게 맞췄습니다.`);
  if (r.skipped.length)
    parts.push(`담임 메일을 정하지 못한 반(${r.skipped.join(', ')})의 학생 정보 파일은 담임이 못 열게 될까 봐 그대로 두었습니다(다른 선생님도 열 수 있음). 담임 명단에 담임 메일을 적어 주세요.`);
  if (r.unknown.length) parts.push(`반을 알 수 없는 파일 ${r.unknown.length}개는 관리자만 보게 맞췄습니다.`);
  if (!parts.length) return undefined;
  return { ok: !r.skipped.length, text: parts.join(' ') };
}

// ---------------------------------------------------------------- 연수증 파일(R1F-16)

export interface ICertSyncResult {
  ok: boolean;
  locked: number;
  /** 이미 잠긴 파일인데 담당자가 바뀌어 다시 맞춘 수 */
  fixed: number;
  same: number;
  error?: string;
}

/**
 * 연수 폴더 안 연수증 파일마다 사이트 소유자 그룹 + 관리자·그 부서 담당자(managers) + 올린 분만 편집하게 맞춘다.
 * centerFolder.secureCertFiles와 같지만, 이미 잠긴 파일도 담당자가 바뀌었으면 다시 맞춘다(새 담당자는 열고, 떠난 담당자는 빠지게).
 */
export async function syncCertFiles(d: ICenterFolderDeps, driveId: string, folderId: string, managers: string[]): Promise<ICertSyncResult> {
  const want = Array.from(new Set(managers.map(lower).filter((x) => /@/.test(x))));
  const out: ICertSyncResult = { ok: false, locked: 0, fixed: 0, same: 0 };
  if (!want.length) return { ...out, error: '관리자·담당자 메일을 찾지 못해 연수증 파일 권한을 맞추지 않았습니다.' };
  try {
    const files = await listFolderFiles(d, `/drives/${driveId}/items/${folderId}/children?$top=200&$select=id,name,file,createdBy,sharepointIds`);
    if (!files.length) return { ...out, ok: true };
    const c = await siteCtx(d, files[0].sharepointIds!.siteUrl);
    for (const f of files) {
      const by = lower(f.createdBy && f.createdBy.user && f.createdBy.user.email);
      const r = await syncItemRights(d, c, f.sharepointIds!, /@/.test(by) ? want.concat(by) : want);
      if (r.broke) out.locked++;
      else if (r.fixed) out.fixed++;
      else out.same++;
    }
    return { ...out, ok: true };
  } catch (e) {
    const s = st(e);
    const why =
      s === 401 || s === 403
        ? '연수증 파일 권한을 바꾸려면 이 SharePoint 사이트의 소유자여야 합니다. 사이트 소유자인 관리자가 이 연수를 열면 맞춰집니다.'
        : `연수증 파일 권한을 맞추지 못했습니다. 잠시 뒤 이 연수를 다시 열어 주세요. (${String((e as { message?: string })?.message || e)})`;
    return { ...out, error: why };
  }
}
