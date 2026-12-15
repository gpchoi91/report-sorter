import { IStoreLocation } from './store';
import { roleStatus } from './config';

/**
 * M365 간편 관리센터 기록 폴더 지키기.
 * 기록 파일은 되돌리기가 그대로 믿는 '명령서'라서, 모든 선생님이 쓰는 '00. 앱 설정' 폴더 안의
 * '관리자 기록' 폴더에 두고 앱이 그 폴더 권한을 관리자·담당자만 쓰게 맞춘다.
 *  - 처음: 권한 상속을 끊고(지금 권한은 복사하지 않음) 사이트 소유자 그룹 = 모든 권한, 관리자·담당자 = 편집
 *  - 다음부터: 관리자·담당자 명단이 바뀌었으면 빠진 분은 빼고 새로 들어온 분은 넣는다(소유자 그룹은 그대로)
 * 폴더 권한을 바꾸려면 실행하는 분이 그 사이트 소유자여야 한다. 못 하면 까닭을 돌려주고, 기록 파일을 마지막으로 고친 분 확인(historyTamper)이 대신 지킨다.
 */
export const CENTER_FOLDER = '관리자 기록';

export interface ICenterFolderDeps {
  call: <T>(method: string, path: string, body?: unknown) => Promise<T>;
  sp: <T>(siteUrl: string, method: string, path: string, body?: unknown) => Promise<T>;
}

export interface ISecureResult {
  ok: boolean;
  /** 이번에 상속을 끊었는지 */
  broke?: boolean;
  added: string[];
  removed: string[];
  error?: string;
  /** 문서 라이브러리 판(버전) 기록이 꺼져 있거나 너무 적게 남김: 관리자에게 알릴 글(R1F-4) */
  versioningOff?: string;
}

/** 권한 명단을 아직 믿을 수 없어 파일·폴더 권한을 맞추지 않았을 때 안내(R2F-1) */
export const ROLES_WAIT_NOTE =
  "관리자·담당자 명단(권한 명단)을 아직 확인하지 못해 파일 권한은 그대로 두었습니다(지금 명단으로 맞추면 다른 관리자·담당자가 파일을 못 열게 될 수 있음). 기본 관리자가 ⚙️ 관리 › 담당자·권한에서 '명단 옮기기 확인'을 누른 뒤 이 화면을 다시 열면 맞춥니다.";
/** 권한 명단을 잠깐 읽지 못해 파일 권한을 맞추지 않았을 때(R3U-11: 옮기기를 시키지 않음) */
export const ROLES_READ_FAIL_NOTE =
  '관리자·담당자 명단(권한 명단)을 잠깐 읽지 못해 파일 권한은 그대로 두었습니다(지금 명단으로 맞추면 다른 관리자·담당자가 파일을 못 열게 될 수 있음). 잠시 뒤 이 화면을 다시 열어 주세요.';

/**
 * 파일·폴더 권한을 맞춰도 되는지(R2F-1). 권한 명단을 읽어 믿을 수 있을 때만(record).
 * 없음(옮기기 전)·믿지 못함·읽기 오류면 지금 명단은 '기본 관리자(+이 기기 기억)'뿐이라, 그 명단으로 맞추면
 * 다른 관리자·담당자의 권한을 실제로 지운다: 안내 글을 돌려주고 아무것도 바꾸지 않는다.
 * 앱 자료를 아직 읽지 않은 상태(unread: 시험 등)는 막지 않는다(그때는 볼 분 명단이 비어 어차피 바꾸지 않음).
 */
export function rolesNotReady(): string | undefined {
  const k = roleStatus().kind;
  if (k === 'error') return ROLES_READ_FAIL_NOTE;
  return k === 'absent' || k === 'untrusted' ? ROLES_WAIT_NOTE : undefined;
}

const lower = (s?: string | null): string => String(s || '').trim().toLowerCase();
const st = (e: unknown): number | undefined => (e as { status?: number })?.status;

/** '관리자 기록' 폴더 위치(없으면 만든다) */
export async function centerFolder(d: ICenterFolderDeps, loc: IStoreLocation): Promise<{ driveId: string; id: string }> {
  if (!loc.folderId) throw new Error('앱 설정 폴더를 찾지 못했습니다.');
  const path = `/drives/${loc.driveId}/items/${loc.folderId}:/${encodeURIComponent(CENTER_FOLDER)}`;
  try {
    const f = await d.call<{ id: string }>('GET', `${path}?$select=id`);
    return { driveId: loc.driveId, id: f.id };
  } catch (e) {
    if (st(e) !== 404) throw e;
  }
  try {
    const f = await d.call<{ id: string }>('POST', `/drives/${loc.driveId}/items/${loc.folderId}/children`, {
      name: CENTER_FOLDER,
      folder: {},
      '@microsoft.graph.conflictBehavior': 'fail'
    });
    return { driveId: loc.driveId, id: f.id };
  } catch (e) {
    // 거의 동시에 다른 분이 만든 경우
    if (st(e) !== 409) throw e;
    const f = await d.call<{ id: string }>('GET', `${path}?$select=id`);
    return { driveId: loc.driveId, id: f.id };
  }
}

interface IRoleAssignment {
  PrincipalId: number;
  Member?: { Email?: string; PrincipalType?: number; LoginName?: string };
}

/** 폴더 권한을 관리자·담당자(allowed 메일)만 편집하게 맞춘다 */
export async function secureCenterFolder(d: ICenterFolderDeps, loc: IStoreLocation, allowed: string[]): Promise<ISecureResult> {
  const want = Array.from(new Set(allowed.map(lower).filter((x) => /@/.test(x))));
  const out: ISecureResult = { ok: false, added: [], removed: [] };
  const wait = rolesNotReady();
  if (wait) return { ...out, error: wait };
  if (!want.length) return { ...out, error: '관리자·담당자 메일을 찾지 못해 폴더 권한을 맞추지 않았습니다.' };
  try {
    const f = await centerFolder(d, loc);
    const it = await d.call<{ sharepointIds: { listId: string; listItemId: string; siteUrl: string } }>('GET', `/drives/${f.driveId}/items/${f.id}?$select=sharepointIds`);
    if (!it || !it.sharepointIds || !it.sharepointIds.siteUrl) throw new Error('기록 폴더의 SharePoint 위치를 읽지 못했습니다.');
    const { siteUrl, listId, listItemId } = it.sharepointIds;
    const item = `web/lists(guid'${listId}')/items(${listItemId})`;
    const owner = await d.sp<{ Id: number }>(siteUrl, 'GET', 'web/associatedownergroup?$select=Id');
    const full = await d.sp<{ Id: number }>(siteUrl, 'GET', 'web/roledefinitions/getbytype(5)?$select=Id');
    const edit = await d.sp<{ Id: number }>(siteUrl, 'GET', 'web/roledefinitions/getbytype(3)?$select=Id');
    const u = await d.sp<{ HasUniqueRoleAssignments?: boolean }>(siteUrl, 'GET', `${item}?$select=HasUniqueRoleAssignments`);
    if (!u.HasUniqueRoleAssignments) {
      // 지금 권한(모든 선생님 편집)은 복사하지 않는다
      await d.sp(siteUrl, 'POST', `${item}/breakroleinheritance(copyRoleAssignments=false,clearSubscopes=true)`);
      out.broke = true;
    }
    const list = await d.sp<{ value?: IRoleAssignment[] }>(siteUrl, 'GET', `${item}/roleassignments?$expand=Member&$select=PrincipalId,Member/Email,Member/PrincipalType,Member/LoginName`);
    const now = (list && list.value) || [];
    const has = (id: number): boolean => now.some((r) => r.PrincipalId === id);
    if (!has(owner.Id)) await d.sp(siteUrl, 'POST', `${item}/roleassignments/addroleassignment(principalid=${owner.Id},roledefid=${full.Id})`);
    // 사람(PrincipalType 1)만 맞춘다. 소유자 그룹 등 그룹은 그대로 둔다
    const people = now.filter((r) => r.PrincipalId !== owner.Id && r.Member && r.Member.PrincipalType === 1);
    const mailOf = (r: IRoleAssignment): string => lower((r.Member && r.Member.Email) || String((r.Member && r.Member.LoginName) || '').split('|').pop());
    // 메일로 못 찾은 분은 SharePoint 사용자 id로 견준다(메일과 UPN이 다른 분을 빼고 다시 넣지 않게, R2C-4)
    const wantIds: { [mail: string]: number } = {};
    for (const mail of want) {
      const hit = people.find((r) => mailOf(r) === mail);
      wantIds[mail] = hit ? hit.PrincipalId : (await d.sp<{ Id: number }>(siteUrl, 'POST', 'web/ensureuser', { logonName: `i:0#.f|membership|${mail}` })).Id;
    }
    const keepIds = Object.keys(wantIds).map((m) => wantIds[m]);
    for (const r of people) {
      if (keepIds.indexOf(r.PrincipalId) >= 0) continue;
      await d.sp(siteUrl, 'DELETE', `${item}/roleassignments/getbyprincipalid(${r.PrincipalId})`);
      out.removed.push(mailOf(r));
    }
    // 사람이 아닌 다른 그룹(구성원·방문자 그룹 등)이 남아 있으면 뺀다(상속을 끊을 때 복사하지 않았으니 보통은 없음)
    for (const r of now.filter((x) => x.PrincipalId !== owner.Id && x.Member && x.Member.PrincipalType !== 1)) {
      await d.sp(siteUrl, 'DELETE', `${item}/roleassignments/getbyprincipalid(${r.PrincipalId})`);
      out.removed.push(String((r.Member && r.Member.LoginName) || r.PrincipalId));
    }
    const has2 = (id: number): boolean => people.some((r) => r.PrincipalId === id);
    for (const mail of want) {
      if (has2(wantIds[mail])) continue;
      await d.sp(siteUrl, 'POST', `${item}/roleassignments/addroleassignment(principalid=${wantIds[mail]},roledefid=${edit.Id})`);
      out.added.push(mail);
    }
    return { ...out, ok: true };
  } catch (e) {
    const s = st(e);
    const why =
      s === 401 || s === 403
        ? '기록 폴더 권한을 바꾸려면 이 SharePoint 사이트의 소유자여야 합니다. 사이트 소유자인 관리자가 한 번 이 기능을 열면 저절로 맞춰집니다.'
        : `기록 폴더 권한을 맞추지 못했습니다. ${String((e as { message?: string })?.message || e)}`;
    return { ...out, error: why };
  }
}

/**
 * 폴더가 이미 따로 잠겨 있고(상속 끊김) 권한이 사이트 소유자 그룹과 관리자·담당자(allowed)뿐인지.
 * 사이트 소유자가 아닌 담당자는 권한을 맞추지 못하므로, 이미 이렇게 잠겨 있으면 그대로 써도 된다.
 * 권한 목록을 읽지 못하거나 다른 사람·그룹이 있으면 false(비밀번호를 두지 않음).
 * 확인만 한다: 사이트에 사용자를 더하는 쓰기(ensureuser)는 하지 않는다(R3C-10).
 */
export async function centerFolderLocked(d: ICenterFolderDeps, loc: IStoreLocation, allowed: string[]): Promise<boolean> {
  const want = allowed.map(lower).filter((x) => /@/.test(x));
  try {
    const f = await centerFolder(d, loc);
    const it = await d.call<{ sharepointIds?: { listId: string; listItemId: string; siteUrl: string } }>('GET', `/drives/${f.driveId}/items/${f.id}?$select=sharepointIds`);
    if (!it || !it.sharepointIds || !it.sharepointIds.siteUrl) return false;
    const { siteUrl, listId, listItemId } = it.sharepointIds;
    const item = `web/lists(guid'${listId}')/items(${listItemId})`;
    const u = await d.sp<{ HasUniqueRoleAssignments?: boolean }>(siteUrl, 'GET', `${item}?$select=HasUniqueRoleAssignments`);
    if (!u || !u.HasUniqueRoleAssignments) return false;
    const owner = await d.sp<{ Id: number }>(siteUrl, 'GET', 'web/associatedownergroup?$select=Id');
    const list = await d.sp<{ value?: IRoleAssignment[] }>(siteUrl, 'GET', `${item}/roleassignments?$expand=Member&$select=PrincipalId,Member/Email,Member/PrincipalType,Member/LoginName`);
    const now = (list && list.value) || [];
    if (!now.length) return false;
    const mailOf = (r: IRoleAssignment): string => lower((r.Member && r.Member.Email) || String((r.Member && r.Member.LoginName) || '').split('|').pop());
    if (!now.every((r) => r.PrincipalId === owner.Id || (!!r.Member && r.Member.PrincipalType === 1))) return false;
    // 메일이 명단과 다른 사람(메일 ≠ UPN)은 SharePoint 사용자 id로 견준다(R2C-4)
    const odd = now.filter((r) => r.PrincipalId !== owner.Id && want.indexOf(mailOf(r)) < 0);
    if (!odd.length) return true;
    // 확인만 하므로 사이트 사용자 목록에 더하지 않고(ensureuser 아님) 찾기만 한다. 못 찾으면 '모름' = 잠겼다고 보지 않음(R3C-10)
    const ids: number[] = [];
    for (const mail of want.filter((m) => !now.some((r) => mailOf(r) === m))) {
      const u = await d.sp<{ Id?: number }>(siteUrl, 'GET', `web/siteusers/getbyemail('${encodeURIComponent(mail.replace(/'/g, "''"))}')?$select=Id`).catch(() => undefined);
      if (u && typeof u.Id === 'number') ids.push(u.Id);
    }
    return odd.every((r) => ids.indexOf(r.PrincipalId) >= 0);
  } catch {
    return false;
  }
}

interface IRoleAssignmentB extends IRoleAssignment {
  RoleDefinitionBindings?: { Id: number; RoleTypeKind?: number }[];
}

/** 읽기만 하는 권한 종류: 1 = 제한된 액세스, 2 = 읽기 */
const READ_KINDS = [1, 2];
/** 편집 이상 권한 종류: 3 = 참가, 4 = 디자인, 5 = 모든 권한, 6 = 편집 */
const EDIT_KINDS = [3, 4, 5, 6];

/**
 * 권한 명단 파일('00. 앱 설정/권한 명단.json') 하나만 권한을 따로 맞춘다(N-1·R1F-5).
 *  - 상속을 끊되 지금 권한은 복사한다(모든 선생님이 계속 읽을 수 있게: 읽지 못하면 '명단 없음'과 구별이 안 된다)
 *  - 사이트 소유자 그룹 = 모든 권한, 관리자·담당자·기본 관리자(editors 메일) = 편집, 그 밖의 사람·그룹·공유 링크 = 읽기로 낮춘다
 *  - 라이브러리 판 기록이 꺼져 있으면 알린다(판 사슬로 믿기 때문에 판 기록이 있어야 한다, R1F-4)
 * 사이트 소유자만 바꿀 수 있다. 못 하면 까닭을 돌려주고, 파일 판마다 '고친 분' 확인(adminRecord)이 대신 지킨다.
 */
export async function secureAdminRecord(d: ICenterFolderDeps, filePath: string, editors: string[]): Promise<ISecureResult> {
  const want = Array.from(new Set(editors.map(lower).filter((x) => /@/.test(x))));
  const out: ISecureResult = { ok: false, added: [], removed: [] };
  if (!want.length) return { ...out, error: '관리자 메일을 찾지 못해 권한 명단 파일 권한을 맞추지 않았습니다.' };
  try {
    const it = await d.call<{ sharepointIds?: { listId: string; listItemId: string; siteUrl: string } }>('GET', `${filePath}?$select=sharepointIds`);
    if (!it || !it.sharepointIds || !it.sharepointIds.siteUrl) throw new Error('권한 명단 파일의 SharePoint 위치를 읽지 못했습니다.');
    const { siteUrl, listId, listItemId } = it.sharepointIds;
    const item = `web/lists(guid'${listId}')/items(${listItemId})`;
    // 판 기록 설정(읽기만, 못 읽어도 권한 맞추기는 계속)
    const lib = await d.sp<{ EnableVersioning?: boolean; MajorVersionLimit?: number }>(siteUrl, 'GET', `web/lists(guid'${listId}')?$select=EnableVersioning,MajorVersionLimit`).catch(() => undefined);
    if (lib && lib.EnableVersioning === false)
      out.versioningOff = "앱 설정 폴더가 있는 문서 라이브러리의 판(버전) 기록이 꺼져 있습니다. 판 기록이 없으면 권한 명단을 누가 고쳤는지 확인할 수 없어 기본 관리자만 믿게 됩니다. 사이트 소유자가 라이브러리 설정 › 버전 관리 설정에서 '주 버전 만들기'를 켜 주세요.";
    const owner = await d.sp<{ Id: number }>(siteUrl, 'GET', 'web/associatedownergroup?$select=Id');
    const full = await d.sp<{ Id: number }>(siteUrl, 'GET', 'web/roledefinitions/getbytype(5)?$select=Id');
    const edit = await d.sp<{ Id: number }>(siteUrl, 'GET', 'web/roledefinitions/getbytype(3)?$select=Id');
    const read = await d.sp<{ Id: number }>(siteUrl, 'GET', 'web/roledefinitions/getbytype(2)?$select=Id');
    const u = await d.sp<{ HasUniqueRoleAssignments?: boolean }>(siteUrl, 'GET', `${item}?$select=HasUniqueRoleAssignments`);
    if (!u.HasUniqueRoleAssignments) {
      // 지금 권한을 복사한다(읽기는 그대로 두고 아래에서 편집만 읽기로 낮춘다)
      await d.sp(siteUrl, 'POST', `${item}/breakroleinheritance(copyRoleAssignments=true,clearSubscopes=true)`);
      out.broke = true;
    }
    const list = await d.sp<{ value?: IRoleAssignmentB[] }>(
      siteUrl,
      'GET',
      `${item}/roleassignments?$expand=Member,RoleDefinitionBindings&$select=PrincipalId,Member/Email,Member/PrincipalType,Member/LoginName,RoleDefinitionBindings/Id,RoleDefinitionBindings/RoleTypeKind`
    );
    const now = (list && list.value) || [];
    const mailOf = (r: IRoleAssignment): string => lower((r.Member && r.Member.Email) || String((r.Member && r.Member.LoginName) || '').split('|').pop());
    if (!now.some((r) => r.PrincipalId === owner.Id)) await d.sp(siteUrl, 'POST', `${item}/roleassignments/addroleassignment(principalid=${owner.Id},roledefid=${full.Id})`);
    const kept: string[] = [];
    for (const r of now) {
      if (r.PrincipalId === owner.Id) continue;
      const binds = r.RoleDefinitionBindings || [];
      const isEditor = !!r.Member && r.Member.PrincipalType === 1 && want.indexOf(mailOf(r)) >= 0;
      if (isEditor) {
        kept.push(mailOf(r));
        if (!binds.some((b) => EDIT_KINDS.indexOf(Number(b.RoleTypeKind)) >= 0)) {
          await d.sp(siteUrl, 'POST', `${item}/roleassignments/addroleassignment(principalid=${r.PrincipalId},roledefid=${edit.Id})`);
          out.added.push(mailOf(r));
        }
        continue;
      }
      // 관리자·담당자가 아닌 분·그룹: 읽기보다 큰 권한(사용자 지정 권한 포함)은 빼고 읽기만 남긴다
      const over = binds.filter((b) => READ_KINDS.indexOf(Number(b.RoleTypeKind)) < 0);
      if (!over.length) continue;
      // 읽기를 먼저 주고 나서 큰 권한을 뺀다(중간에 멈춰도 읽지 못하게 되는 일이 없게)
      if (!binds.some((b) => Number(b.RoleTypeKind) === 2)) await d.sp(siteUrl, 'POST', `${item}/roleassignments/addroleassignment(principalid=${r.PrincipalId},roledefid=${read.Id})`);
      for (const b of over) await d.sp(siteUrl, 'POST', `${item}/roleassignments/removeroleassignment(principalid=${r.PrincipalId},roledefid=${b.Id})`);
      out.removed.push(mailOf(r) || String(r.PrincipalId));
    }
    for (const mail of want) {
      if (kept.indexOf(mail) >= 0) continue;
      const user = await d.sp<{ Id: number }>(siteUrl, 'POST', 'web/ensureuser', { logonName: `i:0#.f|membership|${mail}` });
      await d.sp(siteUrl, 'POST', `${item}/roleassignments/addroleassignment(principalid=${user.Id},roledefid=${edit.Id})`);
      out.added.push(mail);
    }
    return { ...out, ok: true };
  } catch (e) {
    const s = st(e);
    const why =
      s === 401 || s === 403
        ? '권한 명단 파일 권한을 바꾸려면 이 SharePoint 사이트의 소유자여야 합니다. 사이트 소유자인 관리자가 앱을 한 번 열면 저절로 맞춰집니다.'
        : `권한 명단 파일 권한을 맞추지 못했습니다. ${String((e as { message?: string })?.message || e)}`;
    return { ...out, error: why };
  }
}

export interface ICertLockResult {
  ok: boolean;
  /** 이번에 잠근 파일 수 */
  locked: number;
  /** 이미 따로 잠겨 있던 파일 수 */
  already: number;
  error?: string;
}

interface ICertChild {
  id: string;
  name: string;
  file?: unknown;
  createdBy?: { user?: { email?: string } };
  sharepointIds?: { listId: string; listItemId: string; siteUrl: string };
}

/**
 * 연수증 파일 지키기(U-4). '18. 연수증' 폴더는 모든 선생님이 연수증을 올려야 해서 폴더째 막을 수 없다
 * (SharePoint에는 '올리기만 되고 보기는 안 되는' 권한이 없음). 그래서 연수 폴더 안 파일마다 상속을 끊고
 * (지금 권한은 복사하지 않음) 사이트 소유자 그룹 = 모든 권한, 관리자·그 부서 담당자(managers) = 편집,
 * 올린 분(createdBy) = 편집으로 맞춘다. 그러면 다른 선생님은 그 파일을 보지도 목록에서 찾지도 못한다.
 * 이미 따로 잠긴 파일은 건너뛴다(새로 올린 파일만). 사이트 소유자만 할 수 있다: 못 하면 까닭을 돌려준다.
 */
export async function secureCertFiles(d: ICenterFolderDeps, driveId: string, folderId: string, managers: string[]): Promise<ICertLockResult> {
  const want = Array.from(new Set(managers.map(lower).filter((x) => /@/.test(x))));
  const out: ICertLockResult = { ok: false, locked: 0, already: 0 };
  if (!want.length) return { ...out, error: '관리자·담당자 메일을 찾지 못해 연수증 파일 권한을 맞추지 않았습니다.' };
  try {
    const files: ICertChild[] = [];
    let next: string | undefined = `/drives/${driveId}/items/${folderId}/children?$top=200&$select=id,name,file,createdBy,sharepointIds`;
    while (next) {
      const page: { value?: ICertChild[]; '@odata.nextLink'?: string } = await d.call('GET', next);
      ((page && page.value) || []).forEach((x) => {
        if (x && x.file && x.sharepointIds && x.sharepointIds.siteUrl) files.push(x);
      });
      next = page && page['@odata.nextLink'];
    }
    if (!files.length) return { ...out, ok: true };
    const siteUrl = files[0].sharepointIds!.siteUrl;
    const owner = await d.sp<{ Id: number }>(siteUrl, 'GET', 'web/associatedownergroup?$select=Id');
    const full = await d.sp<{ Id: number }>(siteUrl, 'GET', 'web/roledefinitions/getbytype(5)?$select=Id');
    const edit = await d.sp<{ Id: number }>(siteUrl, 'GET', 'web/roledefinitions/getbytype(3)?$select=Id');
    const ids: { [mail: string]: number } = {};
    const principal = async (mail: string): Promise<number> => {
      // eslint-disable-next-line require-atomic-updates
      if (ids[mail] === undefined) ids[mail] = (await d.sp<{ Id: number }>(siteUrl, 'POST', 'web/ensureuser', { logonName: `i:0#.f|membership|${mail}` })).Id;
      return ids[mail];
    };
    for (const f of files) {
      const { listId, listItemId } = f.sharepointIds!;
      const item = `web/lists(guid'${listId}')/items(${listItemId})`;
      const u = await d.sp<{ HasUniqueRoleAssignments?: boolean }>(siteUrl, 'GET', `${item}?$select=HasUniqueRoleAssignments`);
      if (u && u.HasUniqueRoleAssignments) {
        out.already++;
        continue;
      }
      const who = want.slice();
      const by = lower(f.createdBy && f.createdBy.user && f.createdBy.user.email);
      if (by && /@/.test(by) && who.indexOf(by) < 0) who.push(by);
      // 사람 id를 먼저 구한 뒤 끊는다(중간에 멈춰도 올린 분·담당자가 못 보게 되는 일을 줄이려고)
      const pids: number[] = [];
      for (const m of who) pids.push(await principal(m));
      await d.sp(siteUrl, 'POST', `${item}/breakroleinheritance(copyRoleAssignments=false,clearSubscopes=true)`);
      await d.sp(siteUrl, 'POST', `${item}/roleassignments/addroleassignment(principalid=${owner.Id},roledefid=${full.Id})`);
      for (const id of pids) await d.sp(siteUrl, 'POST', `${item}/roleassignments/addroleassignment(principalid=${id},roledefid=${edit.Id})`);
      out.locked++;
    }
    return { ...out, ok: true };
  } catch (e) {
    const s = st(e);
    const why =
      s === 401 || s === 403
        ? '연수증 파일 권한을 바꾸려면 이 SharePoint 사이트의 소유자여야 합니다. 사이트 소유자인 관리자가 이 연수를 열면 맞춰집니다.'
        : `연수증 파일 권한을 맞추지 못했습니다. ${String((e as { message?: string })?.message || e)}`;
    return { ...out, error: why };
  }
}
