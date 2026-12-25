import { friendlyError } from './graph';
/**
 * 담임 선생님이 우리 반 학생 비밀번호를 초기화(1.75.0, 2026-12-11 사용자 요청·'반별 관리 단위' 결정).
 *
 * 관리자 쪽: 반마다 Entra 관리 단위(administrative unit)를 만들고 그 반 학생 계정을 넣은 뒤,
 *   그 반 담임에게 '그 관리 단위 안에서만' 비밀번호 관리 역할을 준다(다른 반·선생님 계정은 못 바꿈).
 *   앱이 만든 관리 단위는 설명(description)에 표시를 남겨 알아본다. 앱이 만들지 않은 관리 단위·역할은 건드리지 않는다.
 * 담임 쪽: PATCH /users/{id} passwordProfile(학교 대표 비밀번호 + 첫 로그인 때 바꾸기).
 *
 * 쓰기 권한(관리 단위·역할·비밀번호)은 기본 권한에 넣지 않고 그 기능을 쓸 때만 동의를 받는다.
 */

export const GRAPH_URL = 'https://graph.microsoft.com';
const S = (x: string): string => `${GRAPH_URL}/${x}`;
/** 담임: 비밀번호 바꾸기 최소 권한 */
export const PASSWORD_SCOPES = [S('User-PasswordProfile.ReadWrite.All')];
/** 관리자: 관리 단위 만들기·학생 넣기 + 범위 역할 주기 */
export const AU_SCOPES = [S('AdministrativeUnit.ReadWrite.All'), S('RoleManagement.ReadWrite.Directory'), S('User.ReadBasic.All')];

/** 앱이 만든 관리 단위 표시(설명 앞부분) */
export const AU_MARK = '[대진고 편의 기능] 담임 비밀번호 초기화용';
export const auName = (grade: number, cls: number): string => `학생 ${grade}학년 ${cls}반`;
export const auDescription = (grade: number, cls: number): string => `${AU_MARK} ${grade}-${cls}`;

/** 관리 단위 범위로 줄 수 있는 역할(템플릿 id) */
export const ROLES = [
  { key: 'password', id: '966707d0-3269-4727-9be2-8c3a10f19b9d', name: '비밀번호 관리자', note: '비밀번호 초기화만(가장 좁음, 추천)' },
  { key: 'helpdesk', id: '729827e3-9c14-49f7-bb1b-9608f156bbb8', name: '기술 지원 관리자', note: '비밀번호 초기화 + 로그인 세션 끊기' },
  { key: 'user', id: 'fe930be7-5e62-47db-91af-98c3a49a38b1', name: '사용자 관리자', note: '이름·정보까지 바꿀 수 있음(넓음)' }
] as const;
export type RoleKey = (typeof ROLES)[number]['key'];
export const roleOf = (k?: string): (typeof ROLES)[number] => ROLES.find((r) => r.key === k) || ROLES[0];

export interface IGraphLike {
  call<T>(method: string, path: string, body?: unknown, headers?: Record<string, string>, scopes?: string[]): Promise<T>;
}

// ---------------------------------------------------------------- 비밀번호 규칙

/**
 * Entra 비밀번호 규칙(8~256자, 대문자·소문자·숫자·기호 중 3가지 이상, 공백·한글 불가).
 * 맞으면 undefined, 아니면 고칠 점.
 */
export function checkPassword(pw: string, loginId?: string): string | undefined {
  if (!pw) return '비밀번호를 적어 주세요.';
  if (pw.length < 8) return '비밀번호는 8자 이상이어야 합니다.';
  if (pw.length > 256) return '비밀번호가 너무 깁니다(256자까지).';
  if (/\s/.test(pw)) return '비밀번호에 띄어쓰기를 넣을 수 없습니다.';
  if (/[^\x21-\x7e]/.test(pw)) return '비밀번호에는 영문·숫자·기호만 쓸 수 있습니다(한글 불가).';
  const kinds = [/[A-Z]/, /[a-z]/, /[0-9]/, /[^A-Za-z0-9]/].filter((r) => r.test(pw)).length;
  if (kinds < 3) return '대문자·소문자·숫자·기호 가운데 3가지 이상을 섞어 주세요.';
  const id = (loginId || '').split('@')[0].toLowerCase();
  if (id.length >= 3 && pw.toLowerCase().indexOf(id) >= 0) return '비밀번호에 학생 계정 이름을 넣을 수 없습니다.';
  return undefined;
}

// ---------------------------------------------------------------- 담임: 비밀번호 바꾸기

export interface IResetResult {
  email: string;
  name: string;
  ok: boolean;
  error?: string;
}

/** 실패 이유를 담임이 알아듣게 */
export function resetErrorText(e: unknown): string {
  const st = (e as { status?: number }).status;
  const msg = String((e as { message?: string }).message || e || '');
  if (/AADSTS65001|consent|동의/i.test(msg)) return '앱 권한 동의가 아직 없습니다. 관리자에게 알려 주세요(비밀번호 바꾸기 권한 동의).';
  if (st === 403 || /Authorization_RequestDenied|Insufficient privileges/i.test(msg))
    return "이 학생 비밀번호를 바꿀 권한이 없습니다. 관리자에게 '담임 비밀번호 권한 맞추기'를 부탁해 주세요(권한이 적용되기까지 몇 분 걸릴 수 있습니다).";
  if (st === 404 || /Request_ResourceNotFound/i.test(msg)) return '이 계정을 찾지 못했습니다(계정 주소 확인).';
  if (st === 400 && /password/i.test(msg)) return '학교 비밀번호 규칙에 맞지 않습니다(최근에 쓴 비밀번호이거나 너무 쉬움).';
  if (st === 429) return '요청이 많아 잠시 막혔습니다. 잠시 뒤 실패한 학생만 다시 해 주세요.';
  return msg || '알 수 없는 오류';
}

export async function resetPasswords(
  graph: IGraphLike,
  list: { email: string; name: string }[],
  password: string,
  force: boolean,
  onStep?: (done: number, total: number) => void,
  pool: number = 3,
  /** 실패 까닭 글(받은 권한으로 바꿀 때는 담임용 안내와 다름) */
  errorText: (e: unknown) => string = resetErrorText
): Promise<IResetResult[]> {
  const out: IResetResult[] = new Array(list.length);
  let i = 0;
  let done = 0;
  const worker = async (): Promise<void> => {
    while (i < list.length) {
      const k = i++;
      const s = list[k];
      try {
        if (!s.email || s.email.indexOf('@') < 0) throw Object.assign(new Error('학생 계정 주소가 없습니다.'), { status: 0 });
        await graph.call('PATCH', `/users/${encodeURIComponent(s.email)}`, { passwordProfile: { password, forceChangePasswordNextSignIn: force } }, undefined, PASSWORD_SCOPES);
        out[k] = { email: s.email, name: s.name, ok: true };
      } catch (e) {
        out[k] = { email: s.email, name: s.name, ok: false, error: (e as { status?: number }).status === 0 ? String((e as Error).message) : errorText(e) };
      }
      done++;
      if (onStep) onStep(done, list.length);
    }
  };
  await Promise.all(Array.from({ length: Math.max(1, Math.min(pool, list.length)) }, worker));
  return out;
}

// ---------------------------------------------------------------- 관리자: 반별 관리 단위 맞추기

export interface IClassWant {
  grade: number;
  cls: number;
  /** 학생 계정(메일) */
  students: string[];
  /** 담임 계정(메일). 없으면 담임 권한은 주지 않음 */
  teachers: string[];
  /** 명단에 계정이 비어 있는 학생 수(있으면 그 반은 빼기를 미룸: 이미 들어 있는 학생이 말없이 빠지지 않게) */
  blankEmail?: number;
}

export interface IAuNow {
  id: string;
  grade: number;
  cls: number;
  /** 회원 user id → 표시용 주소 */
  members: { id: string; upn: string }[];
  /** 이 관리 단위 범위의 역할 지정(앱이 고른 역할만 본다) */
  roles: { id: string; principalId: string; roleDefinitionId: string }[];
}

export interface IAuPlanClass {
  grade: number;
  cls: number;
  auId?: string;
  create: boolean;
  addMembers: { id: string; upn: string }[];
  removeMembers: { id: string; upn: string }[];
  addRoles: { principalId: string; upn: string }[];
  removeRoles: { id: string; principalId: string; upn: string }[];
  /** 계정을 찾지 못한 학생·담임 */
  missingStudents: string[];
  missingTeachers: string[];
  keep: number;
  /** 명단이 비었거나 못 찾은 학생이 있어 빼지 않고 둔 회원 수 */
  heldRemove: number;
}

export interface IAuPlan {
  classes: IAuPlanClass[];
  /** 앱이 만든 관리 단위인데 지금 명단에 없는 반(지우지 않고 담임 권한만 거둠) */
  orphans: IAuPlanClass[];
  /** 앱 표시가 붙은 관리 단위가 둘 이상인 반(첫 것만 씀, 나머지는 손으로 정리) */
  duplicates: string[];
  roleId: string;
  totals: { create: number; add: number; remove: number; addRoles: number; removeRoles: number; missing: number };
}

const low = (s: string): string => String(s || '').trim().toLowerCase();

/** 앱이 만든 관리 단위의 설명에서 반 */
export function parseAuDescription(desc?: string): { grade: number; cls: number } | undefined {
  const d = String(desc || '');
  if (d.indexOf(AU_MARK) !== 0) return undefined;
  const m = /(\d)-(\d{1,2})\s*$/.exec(d);
  if (!m) return undefined;
  const grade = +m[1];
  const cls = +m[2];
  return grade >= 1 && grade <= 3 && cls >= 1 ? { grade, cls } : undefined;
}

/**
 * 할 일 계산(순수 함수). ids: 메일(소문자) → user id(못 찾으면 없음).
 * - 같은 반의 관리 단위가 둘 이상이면 첫 것만 쓰고 나머지는 그대로 둔다(수동 정리).
 * - 담임 역할은 고른 역할(roleId)만 더하고 뺀다. 다른 역할 지정은 건드리지 않는다.
 * - 한 학생이 두 반에 적혀 있으면 두 반 모두에 넣는다(명단 오류는 새 학년도 검사가 잡음).
 */
const MANAGED: { [id: string]: boolean } = {};
ROLES.forEach((r) => (MANAGED[r.id] = true));

export function planAu(want: IClassWant[], now: IAuNow[], ids: { [email: string]: string | undefined }, roleId: string): IAuPlan {
  const byClass: { [k: string]: IAuNow } = {};
  const duplicates: string[] = [];
  now.forEach((a) => {
    const k = `${a.grade}-${a.cls}`;
    if (!byClass[k]) byClass[k] = a;
    else if (duplicates.indexOf(k) < 0) duplicates.push(k);
  });
  const idToUpn: { [id: string]: string } = {};
  Object.keys(ids).forEach((e) => {
    const id = ids[e];
    if (id) idToUpn[id] = e;
  });
  const seen: { [k: string]: boolean } = {};
  const classes: IAuPlanClass[] = [];
  want
    .slice()
    .sort((a, b) => a.grade - b.grade || a.cls - b.cls)
    .forEach((w) => {
      const k = `${w.grade}-${w.cls}`;
      if (seen[k]) return;
      seen[k] = true;
      const cur = byClass[k];
      const wantIds: { [id: string]: string } = {};
      const missingStudents: string[] = [];
      Array.from(new Set(w.students.map(low).filter((e) => !!e))).forEach((e) => {
        const id = ids[e];
        if (id) wantIds[id] = e;
        else missingStudents.push(e);
      });
      const has: { [id: string]: boolean } = {};
      (cur ? cur.members : []).forEach((m) => (has[m.id] = true));
      const addMembers = Object.keys(wantIds)
        .filter((id) => !has[id])
        .map((id) => ({ id, upn: wantIds[id] }));
      const removeAll = (cur ? cur.members : []).filter((m) => !wantIds[m.id]);
      const keep = Object.keys(wantIds).length - addMembers.length;
      const teacherIds: { [id: string]: string } = {};
      const missingTeachers: string[] = [];
      Array.from(new Set(w.teachers.map(low).filter((e) => !!e))).forEach((e) => {
        const id = ids[e];
        if (id) teacherIds[id] = e;
        else missingTeachers.push(e);
      });
      // 앱이 주는 역할(ROLES) 모두를 맡아 관리: 고른 역할만 남기고 다른 ROLES 역할은 거둔다(역할을 바꿔 골랐을 때 옛 역할이 남지 않게)
      const curRoles = (cur ? cur.roles : []).filter((r) => MANAGED[r.roleDefinitionId]);
      const hasRole: { [id: string]: boolean } = {};
      curRoles.filter((r) => r.roleDefinitionId === roleId).forEach((r) => (hasRole[r.principalId] = true));
      const addRoles = Object.keys(teacherIds)
        .filter((id) => !hasRole[id])
        .map((id) => ({ principalId: id, upn: teacherIds[id] }));
      const removeRoles = curRoles
        .filter((r) => !teacherIds[r.principalId] || r.roleDefinitionId !== roleId)
        .map((r) => ({ id: r.id, principalId: r.principalId, upn: idToUpn[r.principalId] || r.principalId }));
      // 명단이 비었거나 계정을 못 찾은 학생이 있는 반은 빼기를 하지 않는다(명단을 덜 읽었거나 주소가 달라 엉뚱하게 빠지지 않게)
      const holdRemove = Object.keys(wantIds).length === 0 || missingStudents.length > 0 || (w.blankEmail || 0) > 0;
      const removeMembers = holdRemove ? [] : removeAll;
      classes.push({ grade: w.grade, cls: w.cls, auId: cur && cur.id, create: !cur, addMembers, removeMembers, heldRemove: holdRemove ? removeAll.length : 0, addRoles, removeRoles, missingStudents, missingTeachers, keep });
    });
  // 지금 명단에 없는 반: 담임 권한만 거둔다(학생은 남겨 두어도 권한 가진 사람이 없으면 무해)
  const orphans: IAuPlanClass[] = now
    .filter((a) => !seen[`${a.grade}-${a.cls}`] && byClass[`${a.grade}-${a.cls}`] === a)
    .map((a) => ({
      grade: a.grade,
      cls: a.cls,
      auId: a.id,
      create: false,
      addMembers: [],
      removeMembers: [],
      addRoles: [],
      heldRemove: 0,
      removeRoles: a.roles.filter((r) => MANAGED[r.roleDefinitionId]).map((r) => ({ id: r.id, principalId: r.principalId, upn: idToUpn[r.principalId] || r.principalId })),
      missingStudents: [],
      missingTeachers: [],
      keep: a.members.length
    }))
    .filter((o) => o.removeRoles.length > 0);
  const all = classes.concat(orphans);
  const sum = (f: (c: IAuPlanClass) => number): number => all.reduce((n, c) => n + f(c), 0);
  return {
    classes,
    orphans,
    duplicates,
    roleId,
    totals: {
      create: classes.filter((c) => c.create).length,
      add: sum((c) => c.addMembers.length),
      remove: sum((c) => c.removeMembers.length),
      addRoles: sum((c) => c.addRoles.length),
      removeRoles: sum((c) => c.removeRoles.length),
      missing: sum((c) => c.missingStudents.length + c.missingTeachers.length)
    }
  };
}

export function planIsEmpty(p: IAuPlan): boolean {
  const t = p.totals;
  return !t.create && !t.add && !t.remove && !t.addRoles && !t.removeRoles;
}

// ---------------------------------------------------------------- Graph 읽기·쓰기

async function pages<T>(graph: IGraphLike, path: string): Promise<T[]> {
  const out: T[] = [];
  let next: string | undefined = path;
  let guard = 0;
  while (next && guard++ < 200) {
    const r: { value?: T[]; '@odata.nextLink'?: string } = await graph.call('GET', next, undefined, undefined, AU_SCOPES);
    (r.value || []).forEach((v) => out.push(v));
    next = r['@odata.nextLink'];
  }
  if (next) throw new Error('목록이 너무 길어 끝까지 읽지 못했습니다. 다시 시도해 주세요.');
  return out;
}

/** 앱이 만든 관리 단위와 그 회원·역할 지정 */
export async function loadAus(graph: IGraphLike): Promise<IAuNow[]> {
  const list = await pages<{ id: string; displayName?: string; description?: string }>(graph, '/directory/administrativeUnits?$select=id,displayName,description&$top=999');
  const mine = list
    .map((a) => ({ a, c: parseAuDescription(a.description) }))
    .filter((x) => !!x.c)
    .sort((x, y) => x.c!.grade - y.c!.grade || x.c!.cls - y.c!.cls);
  const out: IAuNow[] = [];
  for (const { a, c } of mine) {
    const members = await pages<{ id: string; userPrincipalName?: string; mail?: string; '@odata.type'?: string }>(
      graph,
      `/directory/administrativeUnits/${a.id}/members?$select=id,userPrincipalName,mail&$top=999`
    );
    const roles = await pages<{ id: string; principalId: string; roleDefinitionId: string }>(
      graph,
      `/roleManagement/directory/roleAssignments?$filter=${encodeURIComponent(`directoryScopeId eq '/administrativeUnits/${a.id}'`)}`
    );
    out.push({
      id: a.id,
      grade: c!.grade,
      cls: c!.cls,
      members: members.filter((m) => !m['@odata.type'] || /user/i.test(m['@odata.type'])).map((m) => ({ id: m.id, upn: low(m.userPrincipalName || m.mail || m.id) })),
      roles: roles.map((r) => ({ id: r.id, principalId: r.principalId, roleDefinitionId: r.roleDefinitionId }))
    });
  }
  return out;
}

/** 메일 → user id(못 찾으면 undefined). 동시 4 */
export async function resolveIds(graph: IGraphLike, emails: string[], onStep?: (d: number, n: number) => void): Promise<{ [email: string]: string | undefined }> {
  const list = Array.from(new Set(emails.map(low).filter((e) => e.indexOf('@') > 0)));
  const out: { [email: string]: string | undefined } = {};
  let i = 0;
  let done = 0;
  const worker = async (): Promise<void> => {
    while (i < list.length) {
      const e = list[i++];
      try {
        const u = await graph.call<{ id: string }>('GET', `/users/${encodeURIComponent(e)}?$select=id`, undefined, undefined, AU_SCOPES);
        out[e] = u && u.id;
      } catch (err) {
        const st = (err as { status?: number }).status;
        if (st !== 404) throw err;
        out[e] = undefined;
      }
      done++;
      if (onStep) onStep(done, list.length);
    }
  };
  await Promise.all([worker(), worker(), worker(), worker()]);
  return out;
}

export interface IAuApplyResult {
  ok: number;
  failed: { what: string; error: string }[];
}

/** 계획대로 바꾼다. 실패는 모아서 돌려주고 멈추지 않는다(다시 맞추기를 누르면 남은 것만 함) */
export async function applyAu(graph: IGraphLike, plan: IAuPlan, onStep?: (d: number, n: number) => void): Promise<IAuApplyResult> {
  const res: IAuApplyResult = { ok: 0, failed: [] };
  const all = plan.classes.concat(plan.orphans);
  const total = all.reduce((n, c) => n + (c.create ? 1 : 0) + c.addMembers.length + c.removeMembers.length + c.addRoles.length + c.removeRoles.length, 0);
  let done = 0;
  const step = (): void => {
    done++;
    if (onStep) onStep(done, total);
  };
  const run = async (what: string, f: () => Promise<unknown>): Promise<boolean> => {
    try {
      await f();
      res.ok++;
      return true;
    } catch (e) {
      res.failed.push({ what, error: friendlyError(e) });
      return false;
    } finally {
      step();
    }
  };
  for (const c of all) {
    const label = `${c.grade}-${c.cls}`;
    let auId = c.auId;
    if (c.create) {
      await run(`${label} 관리 단위 만들기`, async () => {
        const a = await graph.call<{ id: string }>('POST', '/directory/administrativeUnits', { displayName: auName(c.grade, c.cls), description: auDescription(c.grade, c.cls) }, undefined, AU_SCOPES);
        auId = a && a.id;
        if (!auId) throw new Error('관리 단위 번호를 받지 못했습니다.');
      });
      if (!auId) {
        // 만들지 못한 반은 나머지 일을 실패로 센다
        const rest = c.addMembers.length + c.addRoles.length;
        for (let k = 0; k < rest; k++) step();
        if (rest) res.failed.push({ what: `${label} 학생 넣기·담임 권한(${rest}건)`, error: '관리 단위를 만들지 못해 하지 않았습니다.' });
        continue;
      }
    }
    for (const m of c.addMembers) {
      await run(`${label} 학생 넣기 ${m.upn}`, () =>
        graph.call('POST', `/directory/administrativeUnits/${auId}/members/$ref`, { '@odata.id': `${GRAPH_URL}/v1.0/directoryObjects/${m.id}` }, undefined, AU_SCOPES)
      );
    }
    for (const m of c.removeMembers) {
      await run(`${label} 학생 빼기 ${m.upn}`, () => graph.call('DELETE', `/directory/administrativeUnits/${auId}/members/${m.id}/$ref`, undefined, undefined, AU_SCOPES));
    }
    for (const r of c.addRoles) {
      await run(`${label} 담임 권한 주기 ${r.upn}`, () =>
        graph.call('POST', '/roleManagement/directory/roleAssignments', { roleDefinitionId: plan.roleId, principalId: r.principalId, directoryScopeId: `/administrativeUnits/${auId}` }, undefined, AU_SCOPES)
      );
    }
    for (const r of c.removeRoles) {
      await run(`${label} 담임 권한 거두기 ${r.upn}`, () => graph.call('DELETE', `/roleManagement/directory/roleAssignments/${r.id}`, undefined, undefined, AU_SCOPES));
    }
  }
  return res;
}
