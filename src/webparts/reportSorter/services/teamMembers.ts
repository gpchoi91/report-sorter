import { Graph, friendlyError, isStatus } from './graph';
import { entraAppWhere } from './env';

/**
 * 분반 명단 '팀에 구성원 넣기'(11회차 g3): 내가 소유자인 Teams 팀에 분반 학생을 구성원으로 넣는다.
 *  - 팀 목록: GET /me/joinedTeams(Team.ReadBasic.All) 가운데 내가 소유자인 팀만.
 *    소유자 확인은 가볍게 GET /me/ownedObjects/microsoft.graph.group(내가 소유자인 그룹 = 팀 소유자) 한 번으로 하고,
 *    그게 안 되면 팀마다 GET /teams/{id}/members?$filter=userId eq 나 → roles에 'owner'가 있는지.
 *  - 이미 있는 학생: GET /teams/{id}/members의 email과 학생 MS 계정(UPN)을 대소문자 무시로 비교해 뺀다.
 *  - 넣기: POST /teams/{id}/members/add(20명씩, user@odata.bind=users('UPN')). 묶음이 통째로 실패하면(없는 계정 하나 등)
 *    그 묶음만 한 명씩 POST /teams/{id}/members로 다시 해서 누가 왜 실패했는지 가린다. 권한 없음(403)이면 바로 멈춘다.
 * 위임 권한: Team.ReadBasic.All(팀 목록), TeamMember.ReadWrite.All(구성원 읽기·넣기, 관리자 동의 필요).
 * 학생 이름·계정은 로그·콘솔에 남기지 않는다.
 */
export const TEAM_MEMBER_SCOPES = ['Team.ReadBasic.All', 'TeamMember.ReadWrite.All'].map((s) => `https://graph.microsoft.com/${s}`);

/** 관리자에게 부탁할 때 보이는 권한 이름 */
export const TEAM_MEMBER_PERM_NAMES = 'Team.ReadBasic.All, TeamMember.ReadWrite.All';

/** 한 번에 넣는 학생 수 */
export const ADD_CHUNK = 20;

export interface IOwnedTeam {
  id: string;
  displayName: string;
}

type G = Pick<Graph, 'call'>;

async function allPages<V>(graph: G, path: string): Promise<V[]> {
  const out: V[] = [];
  let next: string | undefined = path;
  for (let i = 0; next && i < 50; i++) {
    const page: { value?: V[]; '@odata.nextLink'?: string } = await graph.call('GET', next, undefined, undefined, TEAM_MEMBER_SCOPES);
    out.push(...((page && page.value) || []));
    next = page && page['@odata.nextLink'];
  }
  return out;
}

/** 여러 일을 n개씩 함께(팀이 많아도 요청 과다가 되지 않게) */
async function pool<T, R>(items: T[], n: number, fn: (x: T) => Promise<R>): Promise<R[]> {
  const out: R[] = new Array(items.length);
  let at = 0;
  const run = async (): Promise<void> => {
    while (at < items.length) {
      const i = at++;
      out[i] = await fn(items[i]);
    }
  };
  await Promise.all(Array.from({ length: Math.min(n, items.length) }, run));
  return out;
}

/** 내가 소유자인 팀(이름 순). myId는 로그인한 선생님의 사용자 id */
export async function listOwnedTeams(graph: G, myId: string): Promise<IOwnedTeam[]> {
  const joined = await allPages<IOwnedTeam>(graph, '/me/joinedTeams?$select=id,displayName');
  let owned: IOwnedTeam[];
  try {
    const groups = await allPages<{ id: string }>(graph, '/me/ownedObjects/microsoft.graph.group?$select=id');
    const ids: { [id: string]: boolean } = {};
    groups.forEach((g) => (ids[String(g.id).toLowerCase()] = true));
    owned = joined.filter((t) => ids[String(t.id).toLowerCase()]);
  } catch (e) {
    // 권한 문제(팀 권한 자체가 없음)는 아래에서도 같으니 그대로 알린다
    if (isStatus(e, 401)) throw e;
    const me = encodeURIComponent(`'${myId}'`);
    const flags = await pool(joined, 4, async (t) => {
      const m = await graph.call<{ value?: { roles?: string[] }[] }>(
        'GET',
        `/teams/${t.id}/members?$filter=(microsoft.graph.aadUserConversationMember/userId eq ${me})`,
        undefined,
        undefined,
        TEAM_MEMBER_SCOPES
      );
      return ((m && m.value) || []).some((x) => (x.roles || []).some((r) => String(r).toLowerCase() === 'owner'));
    });
    owned = joined.filter((_, i) => flags[i]);
  }
  return owned.sort((a, b) => (a.displayName || '').localeCompare(b.displayName || '', 'ko'));
}

/** 팀 구성원의 메일(소문자). 메일이 없는 구성원(일부 손님)은 빠진다 */
export async function teamMemberMails(graph: G, teamId: string): Promise<Set<string>> {
  const list = await allPages<{ email?: string | null }>(graph, `/teams/${teamId}/members`);
  const out = new Set<string>();
  list.forEach((m) => {
    const e = (m.email || '').trim().toLowerCase();
    if (e) out.add(e);
  });
  return out;
}

export interface IAddPlan {
  /** MS 계정이 있는 학생 수(겹친 계정은 한 번) */
  total: number;
  /** 새로 넣을 계정 */
  toAdd: string[];
  /** 이미 팀에 있는 학생 수 */
  already: number;
  /** MS 계정이 비어 뺀 학생 수 */
  blank: number;
}

/** 분반 학생 계정과 팀 구성원 메일로 넣을 사람을 정한다 */
export function planAdd(emails: (string | undefined)[], members: Set<string>): IAddPlan {
  const seen: { [k: string]: boolean } = {};
  const toAdd: string[] = [];
  let total = 0;
  let already = 0;
  let blank = 0;
  for (const raw of emails) {
    const e = (raw || '').trim();
    if (!e) {
      blank++;
      continue;
    }
    const k = e.toLowerCase();
    if (seen[k]) continue;
    seen[k] = true;
    total++;
    if (members.has(k)) already++;
    else toAdd.push(e);
  }
  return { total, toAdd, already, blank };
}

/** 창의 한 줄: 'N명 중 M명 새로 넣음 · K명은 이미 있음' */
export function planLine(p: IAddPlan): string {
  return `${p.total}명 중 ${p.toAdd.length}명 새로 넣음 · ${p.already}명은 이미 있음${p.blank > 0 ? ` · MS 계정이 없는 학생 ${p.blank}명 제외` : ''}`;
}

/** 팀 권한이 없을 때(관리자 동의 필요) 창에 보이는 쉬운 말 */
export function teamAdminText(clientId?: string): string {
  return (
    `팀 구성원을 넣는 데 필요한 권한을 학교 관리자가 승인해야 합니다. 관리자에게 ${entraAppWhere(clientId)}에서 위임 권한 ${TEAM_MEMBER_PERM_NAMES}에 ` +
    "'관리자 동의 허용'을 눌러 달라고 부탁해 주세요. 다른 기능은 그대로 쓸 수 있습니다."
  );
}

/** 권한(동의) 문제로 보이는 오류인지: 403, 동의 필요 오류 코드, 앱이 만든 '관리자 동의' 글 */
export function isTeamPermError(e: unknown): boolean {
  if (isStatus(e, 403)) return true;
  const err = (e || {}) as { errorCode?: string; message?: string; subError?: string };
  return /consent_required|AADSTS65001|AADSTS90094|AADSTS90008/i.test(`${err.errorCode || ''} ${err.subError || ''}`) || /관리자 동의가 필요/.test(err.message || '');
}

/** 창에 보일 오류 글 */
export function teamErrorText(e: unknown): string {
  if (isTeamPermError(e)) return teamAdminText();
  return friendlyError(e);
}

/** 한 명이 실패한 까닭(쉬운 말) */
export function addFailReason(code: string | undefined, status?: number): string {
  const c = (code || '').toLowerCase();
  if (status === 403 || /forbidden|accessdenied|authorization/.test(c)) return '권한 없음(관리자 동의가 필요하거나 팀 소유자가 아님)';
  if (status === 404 || /notfound|resourcenotfound|invaliduser|user.*not/.test(c)) return '학교 계정을 찾지 못함';
  if (/conflict|alreadyexists|already/.test(c)) return '이미 팀에 있음';
  if (status === 429 || /throttl|toomany/.test(c)) return '요청이 많아 Microsoft가 잠시 막음(잠시 뒤 다시)';
  return `Microsoft 오류${code ? `(${code})` : status ? `(${status})` : ''}`;
}

export interface IAddResult {
  ok: number;
  failed: { email: string; why: string }[];
  /** 권한이 없어 중간에 멈췄는지 */
  stopped: boolean;
}

/** 한 명 넣기 본문. 공식 예시대로 대량 추가(members/add)는 '#' 없이, 한 명 추가(members)는 '#'를 붙인다 */
function bind(upn: string, single?: boolean): Record<string, unknown> {
  return {
    '@odata.type': `${single ? '#' : ''}microsoft.graph.aadUserConversationMember`,
    roles: [],
    'user@odata.bind': `https://graph.microsoft.com/v1.0/users('${upn.replace(/'/g, "''")}')`
  };
}

/** 학생을 팀에 넣는다(20명씩). onProgress(넣어 본 수) */
export async function addTeamMembers(graph: G, teamId: string, upns: string[], onProgress?: (done: number) => void): Promise<IAddResult> {
  const res: IAddResult = { ok: 0, failed: [], stopped: false };
  let done = 0;
  const tell = (): void => {
    if (onProgress) onProgress(done);
  };
  for (let i = 0; i < upns.length; i += ADD_CHUNK) {
    const chunk = upns.slice(i, i + ADD_CHUNK);
    try {
      const r = await graph.call<{ value?: { error?: { code?: string; message?: string } | null }[] }>(
        'POST',
        `/teams/${teamId}/members/add`,
        { values: chunk.map((u) => bind(u)) },
        undefined,
        TEAM_MEMBER_SCOPES
      );
      const list = (r && r.value) || [];
      chunk.forEach((email, k) => {
        const it = list[k];
        // 결과가 모자라면(서버가 다 알려 주지 않음) 실패로 단정하지 않는다: 오류가 온 사람만 실패
        if (it && it.error) res.failed.push({ email, why: addFailReason(it.error.code) });
        else res.ok++;
      });
    } catch (e) {
      if (isTeamPermError(e)) {
        res.stopped = true;
        upns.slice(i).forEach((email) => res.failed.push({ email, why: addFailReason(undefined, 403) }));
        done = upns.length;
        tell();
        return res;
      }
      // 묶음이 통째로 실패: 한 명씩 다시 해서 누가 왜 실패했는지 가린다
      for (const email of chunk) {
        try {
          await graph.call('POST', `/teams/${teamId}/members`, bind(email, true), undefined, TEAM_MEMBER_SCOPES);
          res.ok++;
        } catch (x) {
          if (isTeamPermError(x)) {
            res.stopped = true;
            upns.slice(upns.indexOf(email)).forEach((m) => res.failed.push({ email: m, why: addFailReason(undefined, 403) }));
            done = upns.length;
            tell();
            return res;
          }
          const st = (x as { status?: number }).status;
          res.failed.push({ email, why: addFailReason((x as { code?: string }).code, st) });
        }
      }
    }
    done += chunk.length;
    tell();
  }
  return res;
}

/** 결과 한 줄: '성공 n명 · 실패 m명' + 까닭별 수 */
export function resultLine(r: IAddResult): string {
  const byWhy: { [w: string]: number } = {};
  r.failed.forEach((f) => (byWhy[f.why] = (byWhy[f.why] || 0) + 1));
  const whys = Object.keys(byWhy).map((w) => `${w} ${byWhy[w]}명`);
  return `성공 ${r.ok}명 · 실패 ${r.failed.length}명${whys.length ? ` (${whys.join(', ')})` : ''}`;
}
