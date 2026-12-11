import { IStoreLocation } from './store';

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
    for (const r of people) {
      if (want.indexOf(mailOf(r)) >= 0) continue;
      await d.sp(siteUrl, 'DELETE', `${item}/roleassignments/getbyprincipalid(${r.PrincipalId})`);
      out.removed.push(mailOf(r));
    }
    // 사람이 아닌 다른 그룹(구성원·방문자 그룹 등)이 남아 있으면 뺀다(상속을 끊을 때 복사하지 않았으니 보통은 없음)
    for (const r of now.filter((x) => x.PrincipalId !== owner.Id && x.Member && x.Member.PrincipalType !== 1)) {
      await d.sp(siteUrl, 'DELETE', `${item}/roleassignments/getbyprincipalid(${r.PrincipalId})`);
      out.removed.push(String((r.Member && r.Member.LoginName) || r.PrincipalId));
    }
    const kept = people.map(mailOf);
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
        ? '기록 폴더 권한을 바꾸려면 이 SharePoint 사이트의 소유자여야 합니다. 사이트 소유자인 관리자가 한 번 이 기능을 열면 저절로 맞춰집니다.'
        : `기록 폴더 권한을 맞추지 못했습니다. ${String((e as { message?: string })?.message || e)}`;
    return { ...out, error: why };
  }
}

/**
 * 폴더가 이미 따로 잠겨 있고(상속 끊김) 권한이 사이트 소유자 그룹과 관리자·담당자(allowed)뿐인지.
 * 사이트 소유자가 아닌 담당자는 권한을 맞추지 못하므로, 이미 이렇게 잠겨 있으면 그대로 써도 된다.
 * 권한 목록을 읽지 못하거나 다른 사람·그룹이 있으면 false(비밀번호를 두지 않음).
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
    return now.every((r) => r.PrincipalId === owner.Id || (!!r.Member && r.Member.PrincipalType === 1 && want.indexOf(mailOf(r)) >= 0));
  } catch {
    return false;
  }
}
