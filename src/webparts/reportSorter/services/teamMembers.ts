import { Graph, friendlyError, isStatus } from './graph';
import { entraAppWhere } from './env';
import { isBlockedTeam, latestNoStudentTeamIds } from './noStudentGroups';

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
/** 팀에 구성원 넣기가 한 번에 받는 위임 권한(이름). 안내 글·점검 화면이 이 목록에서 이름을 가져와 실제 요청과 늘 같다(R13F-1) */
export const TEAM_MEMBER_PERMS: readonly string[] = ['TeamMember.ReadWrite.All', 'Team.ReadBasic.All'];
export const TEAM_MEMBER_SCOPES = TEAM_MEMBER_PERMS.map((s) => `https://graph.microsoft.com/${s}`);

/** 관리자 동의가 꼭 필요한 권한(선생님이 직접 동의할 수 없음) */
export const TEAM_MEMBER_PERM = 'TeamMember.ReadWrite.All';
/** 관리자에게 부탁할 권한 이름 전부(같은 창이 함께 받는 Team.ReadBasic.All까지, R13F-1) */
export const TEAM_MEMBER_PERM_NAMES = TEAM_MEMBER_PERMS.join(', ');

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

// ---------------------------------------------------------------- 수업 팀만(11회차 g4)

/**
 * 학생은 '수업' 팀(Teams '팀 만들기' › '수업', specialization = educationClass)에만 넣는다.
 * 학교 전체 팀('대진고등학교', educationStandard)·교직원 팀(educationStaff)·PLC(educationProfessionalLearningCommunity)·
 * 일반 팀(none)·값 없음·모르는 값은 모두 막는다(안전 쪽).
 * /me/joinedTeams는 id·displayName·description 정도만 돌려주고 specialization은 오지 않을 수 있어(공식 문서 'List joinedTeams'),
 * 팀마다 GET /teams/{id}?$select=id,displayName,specialization(Team.ReadBasic.All, 'Get team'은 $select 지원)으로 확인한다.
 */
export const CLASS_TEAM_SPEC = 'educationClass';

/** 창의 팀 고르기 칸 바로 위·고를 팀이 없을 때 빈 목록 자리에 보이는 안내 */
export const CLASS_TEAM_NOTE = "학생은 팀즈 '팀 만들기'에서 '수업'으로 만든 팀에만 넣을 수 있어요.";

// 금지 팀 판정은 학생 계정을 그룹에 넣는 모든 길이 함께 쓰도록 noStudentGroups.ts로 옮겼다(12회차 g1). 예전 이름 그대로 내보낸다
export { ALWAYS_BLOCKED_TEAMS, cleanNoStudentTeams, isBlockedTeam, isTeamId, noStudentTeamIds } from './noStudentGroups';
export type { INoStudentTeam } from './noStudentGroups';

const idKey = (v: unknown): string => String(v || '').trim().toLowerCase();

export interface ITeamSpec {
  id: string;
  displayName?: string;
  /** 값이 없거나 null이면 수업 팀으로 보지 않는다 */
  specialization?: string;
  /** 보관한 팀(구성원을 바꿀 수 없음, R12U-15) */
  isArchived?: boolean;
}

/** 팀 한 개의 종류(specialization)·보관 여부를 읽는다 */
export async function readTeamSpec(graph: G, teamId: string): Promise<ITeamSpec> {
  return graph.call<ITeamSpec>(
    'GET',
    `/teams/${encodeURIComponent(teamId)}?$select=id,displayName,specialization,isArchived`,
    undefined,
    undefined,
    TEAM_MEMBER_SCOPES
  );
}

/** 학생을 넣어도 되는 팀인지: 막힌 팀이 아니고, 읽은 팀 id가 같고, specialization이 educationClass일 때만 */
export function classTeamOk(teamId: string, spec: ITeamSpec | undefined, blocked: readonly string[] | undefined): boolean {
  if (isBlockedTeam(teamId, blocked)) return false;
  if (!spec || idKey(spec.id) !== idKey(teamId)) return false;
  if (isBlockedTeam(spec.id, blocked)) return false;
  return spec.specialization === CLASS_TEAM_SPEC;
}

/** 수업 팀이 아니거나 막힌 팀이라 넣지 않았을 때 */
export class NotClassTeamError extends Error {
  public readonly notClassTeam = true;
  constructor() {
    super(`이 팀에는 학생을 넣지 않았어요. ${CLASS_TEAM_NOTE} 학교 전체 팀이나 관리자가 막은 팀에는 넣을 수 없어요.`);
    this.name = 'NotClassTeamError';
  }
}

export interface IClassTeams {
  /** 고를 수 있는 수업 팀(이름 순) */
  teams: IOwnedTeam[];
  /** 내가 소유자지만 수업 팀이 아니거나 막혔거나 보관해서 뺀 팀 수(종류를 못 읽은 팀은 unknown) */
  skipped: number;
  /** 종류를 읽지 못해(잠시 오류) 확인하지 못한 팀. 고를 수는 없고 '다시 확인'으로 다시 읽는다(R12C-9) */
  unknown: IOwnedTeam[];
}

/**
 * '팀에 구성원 넣기' 창의 팀 목록: 내가 소유자인 팀 가운데 수업 팀(educationClass)이고 막힌 팀·보관한 팀이 아닌 것만.
 * 종류를 읽지 못한 팀은 고를 수 없게 빼되(안전 쪽) unknown으로 따로 돌려준다(화면이 '확인하지 못한 팀'과 다시 확인 단추를 보임).
 * 권한 문제(403·동의)는 그대로 알린다
 */
export async function listClassTeams(graph: G, myId: string, blocked: readonly string[]): Promise<IClassTeams> {
  const mine = await listOwnedTeams(graph, myId);
  const owned = mine.filter((t) => !isBlockedTeam(t.id, blocked));
  const specs = await pool(owned, 4, (t) =>
    readTeamSpec(graph, t.id).catch((e): ITeamSpec | undefined => {
      if (isTeamPermError(e)) throw e;
      return undefined;
    })
  );
  const teams = owned.filter((t, i) => classTeamOk(t.id, specs[i], blocked) && specs[i]!.isArchived !== true);
  const unknown = owned.filter((_, i) => !specs[i]);
  return { teams, skipped: mine.length - teams.length - unknown.length, unknown };
}

/** 보관한 팀이라 넣지 않았을 때(R12U-15) */
export class ArchivedTeamError extends Error {
  public readonly notClassTeam = true;
  constructor() {
    super("보관한 팀이라 구성원을 넣을 수 없어요. 팀즈에서 팀 보관을 풀거나 다른 수업 팀을 골라 주세요.");
    this.name = 'ArchivedTeamError';
  }
}

/**
 * 넣기 직전에 팀 정보를 잠시 읽지 못했을 때(429·5xx·연결 끊김 등, R13C-11). 넣지 않은 것은 같지만
 * '수업 팀이 아님'으로 알리지 않고(팀을 목록에서 빼지도 않음) 잠시 뒤 다시 하라고 한다
 */
export class TeamReadError extends Error {
  public readonly teamRead = true;
  constructor(cause: unknown) {
    super(`팀이 수업 팀인지 잠시 확인하지 못해 넣지 않았어요. 잠시 뒤 다시 눌러 주세요. (${friendlyError(cause)})`);
    this.name = 'TeamReadError';
  }
}

/**
 * 넣기 직전 다시 확인(화면을 거치지 않고 불러도 막히게). 수업 팀이 아니거나 막힌 팀이면 NotClassTeamError.
 * 읽기가 실패해도 넣지 않는다: 권한 문제는 그 오류 그대로, 팀이 없으면(404) NotClassTeamError, 그 밖의 잠시 오류는 TeamReadError
 */
export async function assertClassTeam(graph: G, teamId: string, blocked: readonly string[]): Promise<void> {
  if (isBlockedTeam(teamId, blocked)) throw new NotClassTeamError();
  let spec: ITeamSpec | undefined;
  try {
    spec = await readTeamSpec(graph, teamId);
  } catch (e) {
    if (isTeamPermError(e)) throw e;
    if (isStatus(e, 404)) throw new NotClassTeamError();
    throw new TeamReadError(e);
  }
  if (!classTeamOk(teamId, spec, blocked)) throw new NotClassTeamError();
  if (spec && spec.isArchived === true) throw new ArchivedTeamError();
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
        `/teams/${encodeURIComponent(t.id)}/members?$filter=(microsoft.graph.aadUserConversationMember/userId eq ${me})`,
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
  const list = await allPages<{ email?: string | null }>(graph, `/teams/${encodeURIComponent(teamId)}/members`);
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
  /** 학생 명단에 없어(전출 등) 뺀 학생 수(분반 명단, R12F-10) */
  gone?: number;
}

/** 분반 학생 계정과 팀 구성원 메일로 넣을 사람을 정한다. gone = 학생 명단에 없어 미리 뺀 학생 수(emails에는 넣지 않음) */
export function planAdd(emails: (string | undefined)[], members: Set<string>, gone?: number): IAddPlan {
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
  return { total, toAdd, already, blank, ...(gone ? { gone } : {}) };
}

/** 창의 한 줄: 'N명 중 M명 새로 넣음 · K명은 이미 있음' (+ 뺀 학생 수) */
export function planLine(p: IAddPlan): string {
  const out = `${p.total}명 중 ${p.toAdd.length}명 새로 넣음 · ${p.already}명은 이미 있음`;
  return out + excludedText(p.blank, p.gone || 0, ' · ', ' 제외');
}

/**
 * 뺀 학생 글(단체 채팅·팀 넣기 같은 말, R12F-10): 'MS 계정이 없는 학생 n명', '학생 명단에 없는 학생(전출 등) m명'.
 * 없으면 ''. lead = 앞에 붙일 글, tail = 끝말(' 제외', '은 빼고 엽니다.')
 */
export function excludedText(blank: number, gone: number, lead: string, tail: string): string {
  const parts: string[] = [];
  if (blank > 0) parts.push(`MS 계정이 없는 학생 ${blank}명`);
  if (gone > 0) parts.push(`학생 명단에 없는 학생(전출 등) ${gone}명`);
  return parts.length ? `${lead}${parts.join(', ')}${tail}` : '';
}

/** 관리자에게 부탁하는 한 문장(권한 이름은 TEAM_MEMBER_PERMS 그대로, R13F-1) */
function teamAskAdmin(clientId?: string): string {
  return `관리자에게 ${entraAppWhere(clientId)}에서 위임 권한 ${TEAM_MEMBER_PERM_NAMES}(두 가지 모두, 없으면 '권한 추가')에 '관리자 동의 허용'을 눌러 달라고 부탁해 주세요.`;
}

/**
 * 권한 확인 창을 띄우기 직전 화면 위 안내(팀에 구성원 넣기, R12F-3·R13F-1).
 * TeamMember.ReadWrite.All은 선생님이 동의할 수 없어, 관리자 동의 전이면 창에 '관리자 승인 필요'가 뜬다.
 * 관리자가 TeamMember.ReadWrite.All만 동의했고 Team.ReadBasic.All을 선생님 동의로 받는 학교면 '동의'(Accept) 단추가 보일 수 있다
 */
export const TEAM_CONSENT_NOTICE =
  `팀에 구성원을 넣으려면 Microsoft 권한 확인 창이 뜰 수 있어요(영어일 수 있음). 창에 '동의'(Accept) 단추가 보이면 그 단추를, '관리자 승인 필요'(Need admin approval)가 보이면 창을 닫아 주세요. ` +
  `관리자 승인이 필요하면 학교 관리자가 ${TEAM_MEMBER_PERM_NAMES} 권한에 관리자 동의를 해 둬야 해요. 관리자에게 부탁할 글은 '팀에 구성원 넣기' 창에 나와요.`;

/**
 * 권한 확인 창에서 승인 필요 오류가 왔을 때, 또는 창을 두 번 닫아 멈췄을 때(웹 버전, R12C-1·R12F-3·R13C-7).
 * 앱을 다시 열기 전까지는 창을 다시 띄우지 않는다. TeamMember.ReadWrite.All은 관리자 동의가 있어야 하는 권한이라 선생님이 직접 동의할 수 없다
 */
export function teamConsentText(clientId?: string): string {
  return (
    `팀에 구성원을 넣으려면 ${TEAM_MEMBER_PERM_NAMES} 권한에 학교 관리자 동의가 필요해요(선생님이 직접 동의할 수 없는 권한이에요). ` +
    `${teamAskAdmin(clientId)} ` +
    '앱을 닫았다 다시 열기 전까지는 이 단추를 눌러도 권한 확인 창을 다시 띄우지 않아요(관리자가 동의한 뒤 앱을 다시 열면 돼요). 다른 기능은 그대로 쓸 수 있어요.'
  );
}

/**
 * 권한 확인 창을 처음 한 번 닫았을 때(또는 '동의'를 누르지 않음, R13C-7). 실수로 닫았을 수도 있어 멈추지 않는다:
 * 같은 단추를 다시 누르면 창을 한 번 더 띄우고, 그때도 닫으면 teamConsentText로 멈춘다(같은 창이 되풀이해 뜨지 않게)
 */
export function teamDeclinedText(clientId?: string): string {
  return (
    "권한 확인 창이 닫혀(또는 '동의'를 누르지 않아) 멈췄어요. 실수로 닫았다면 같은 단추를 한 번 더 눌러 주세요(창을 한 번 더 띄워요). " +
    `창에 '관리자 승인 필요'(Need admin approval)가 보였다면 ${TEAM_MEMBER_PERM_NAMES} 권한에 학교 관리자 동의가 필요해요. ${teamAskAdmin(clientId)} 다른 기능은 그대로 쓸 수 있어요.`
  );
}

/** 팀 권한이 없을 때(Graph 403 등) 창에 보이는 쉬운 말. 소유자가 아니어도 403이 오므로 둘 다 말한다 */
export function teamAdminText(clientId?: string): string {
  return (
    `팀 구성원을 넣을 권한이 없어요. 학교 관리자가 ${TEAM_MEMBER_PERM_NAMES} 권한에 관리자 동의를 아직 하지 않았거나, 선생님이 이 팀의 소유자가 아닐 수 있어요. ` +
    `관리자 동의가 필요하면 ${teamAskAdmin(clientId)} 다른 기능은 그대로 쓸 수 있어요.`
  );
}

/** 웹 버전 동의 처리(services/scopeConsent)가 팀 넣기 권한 문제로 멈춘 오류인지 */
function isTeamConsentStop(e: unknown): boolean {
  return !!e && (e as { consentGroup?: string }).consentGroup === 'teamMember';
}

/** 권한(동의) 문제로 보이는 오류인지: 403, 동의 필요 오류 코드, 팀 넣기 동의 멈춤, 앱이 만든 '관리자 동의' 글 */
export function isTeamPermError(e: unknown): boolean {
  if (isStatus(e, 403) || isTeamConsentStop(e)) return true;
  const err = (e || {}) as { errorCode?: string; message?: string; subError?: string };
  return /consent_required|AADSTS65001|AADSTS90094|AADSTS90008/i.test(`${err.errorCode || ''} ${err.subError || ''}`) || /관리자 동의가 필요/.test(err.message || '');
}

/** 창에 보일 오류 글 */
export function teamErrorText(e: unknown): string {
  if (e instanceof TeamReadError) return e.message;
  if (e instanceof NotClassTeamError || (!!e && (e as { notClassTeam?: boolean }).notClassTeam === true)) return (e as Error).message;
  // 동의 처리가 만든 글(어느 권한을 누구에게 부탁할지, 창을 다시 띄우지 않는다는 것)은 그대로
  if (isTeamConsentStop(e)) return (e as Error).message;
  if (isTeamPermError(e)) return teamAdminText();
  return friendlyError(e);
}

/** 이미 팀에 있다는 오류인지(한 명씩 다시 넣을 때 '이미 있음'은 성공으로 셈, R12C-9) */
export function isAlreadyMember(code: string | undefined, status?: number, message?: string): boolean {
  if (status === 409) return true;
  if (status === 404 || status === 403) return false;
  return /conflict|already/i.test(`${code || ''} ${message || ''}`);
}

/** 한 명이 실패한 까닭(쉬운 말, 괄호 안 괄호 없이 R12U-7) */
export function addFailReason(code: string | undefined, status?: number): string {
  const c = (code || '').toLowerCase();
  if (status === 403 || /forbidden|accessdenied|authorization/.test(c)) return '권한 없음 · 관리자 동의가 필요하거나 팀 소유자가 아님';
  if (status === 404 || /notfound|resourcenotfound|invaliduser|user.*not/.test(c)) return '학교 계정을 찾지 못함';
  if (status === 429 || /throttl|toomany/.test(c)) return '요청이 많아 Microsoft가 잠시 막음 · 잠시 뒤 다시';
  if (status === 0 || c === 'timeout' || c === 'network') return '연결이 끊김 · 잠시 뒤 다시';
  return `Microsoft 오류${code ? ` ${code}` : status ? ` ${status}` : ''}`;
}

export interface IAddResult {
  ok: number;
  /** 넣으려 했지만 이미 팀에 있던 학생 수(실패로 세지 않음, R12U-7) */
  already: number;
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

/**
 * 학생을 팀에 넣는다(20명씩). onProgress(넣어 본 수).
 * blocked = 관리자가 정한 '학생을 넣을 수 없는 팀'(noStudentTeamIds). 넣기 직전에 팀을 다시 읽어 수업 팀(educationClass)이고
 * 막힌 팀이 아닌지 확인하고, 아니면 아무것도 넣지 않고 NotClassTeamError(화면을 거치지 않고 불러도 막힘)
 *
 * 결과 맞추기(R12C-9): members/add 결과는 userId만 주고 순서도 보장되지 않아 학생 계정(UPN)과 짝지을 수 없다.
 * 그래서 결과에 오류가 하나도 없으면 묶음 전체를 성공으로, 오류가 하나라도 있으면(또는 묶음이 통째로 실패하면) 그 묶음을
 * 한 명씩 POST /teams/{id}/members로 다시 넣어 누가 왜 실패했는지 가린다. 이때 '이미 있음'은 실패로 세지 않는다:
 * 앞 묶음 요청이 일부라도 들어갔을 수 있으면(결과가 옴, 시간 초과·502 등) 성공, 아무도 안 들어간 요청(400 등) 뒤라면 '이미 있음'
 */
export async function addTeamMembers(
  graph: G,
  teamId: string,
  upns: string[],
  blocked: readonly string[],
  onProgress?: (done: number) => void
): Promise<IAddResult> {
  await assertClassTeam(graph, teamId, await latestNoStudentTeamIds(blocked)); // 설정을 다시 읽어 최신 금지 목록까지(R12F-7)
  const tid = encodeURIComponent(teamId);
  const res: IAddResult = { ok: 0, already: 0, failed: [], stopped: false };
  let done = 0;
  const tell = (): void => {
    if (onProgress) onProgress(done);
  };
  /** 권한 문제로 멈춤: 아직 안 해 본 학생(from부터)은 넣지 않은 채 실패로 */
  const stop = (from: number): IAddResult => {
    res.stopped = true;
    upns.slice(from).forEach((email) => res.failed.push({ email, why: addFailReason(undefined, 403) }));
    done = upns.length;
    tell();
    return res;
  };
  for (let i = 0; i < upns.length; i += ADD_CHUNK) {
    const chunk = upns.slice(i, i + ADD_CHUNK);
    let retry = false;
    /** 앞 묶음 요청이 일부라도 들어갔을 수 있는지(결과가 왔거나, 시간 초과·연결 끊김·5xx). 아니면(400 등) 아무도 안 들어감 */
    let mayHaveAdded = false;
    try {
      const r = await graph.call<{ value?: { userId?: string; error?: { code?: string; message?: string } | null }[] }>(
        'POST',
        `/teams/${tid}/members/add`,
        { values: chunk.map((u) => bind(u)) },
        undefined,
        TEAM_MEMBER_SCOPES
      );
      const list = (r && r.value) || [];
      // 결과가 모자라면(서버가 다 알려 주지 않음) 실패로 단정하지 않는다: 오류가 온 사람만 실패. 누구인지는 순서로 맞추지 않는다
      if (list.some((it) => !!(it && it.error))) {
        retry = true;
        mayHaveAdded = true;
      } else res.ok += chunk.length;
    } catch (e) {
      if (isTeamPermError(e)) return stop(i);
      retry = true;
      const st = (e as { status?: number }).status;
      mayHaveAdded = !st || st >= 500;
    }
    if (retry) {
      for (let k = 0; k < chunk.length; k++) {
        const email = chunk[k];
        try {
          await graph.call('POST', `/teams/${tid}/members`, bind(email, true), undefined, TEAM_MEMBER_SCOPES);
          res.ok++;
        } catch (x) {
          if (isTeamPermError(x)) return stop(i + k);
          const st = (x as { status?: number }).status;
          const code = (x as { code?: string }).code;
          // 앞 요청으로 들어갔으면 성공, 아무도 안 들어간 요청 뒤라면 원래 팀에 있던 학생(메일·계정이 다른 학생 등)
          if (isAlreadyMember(code, st, (x as Error).message)) {
            if (mayHaveAdded) res.ok++;
            else res.already++;
          } else res.failed.push({ email, why: addFailReason(code, st) });
        }
      }
    }
    done += chunk.length;
    tell();
  }
  return res;
}

/**
 * 결과 한 줄: '성공 n명 · 이미 있음 k명 · 실패 m명 (까닭별 수)'.
 * 권한 때문에 멈췄으면: 아무도 못 넣었으면 '넣지 못했어요(권한 없음).', 몇 명 넣은 뒤 멈췄으면
 * 'n명은 넣었고, 남은 m명은 권한이 없어 넣지 못했어요.'(R13U-2. 까닭은 창 아래 한 번만, R12U-7)
 */
export function resultLine(r: IAddResult): string {
  if (r.stopped) {
    // 마침표 뒤에 괄호만 따로 남지 않게 문장으로(R14U-7)
    const al = r.already ? ` 이미 팀에 있던 학생 ${r.already}명은 그대로예요.` : '';
    if (!r.ok) return `넣지 못했어요(권한 없음).${al}`;
    return `${r.ok}명은 넣었고, 남은 ${r.failed.length}명은 권한이 없어 넣지 못했어요.${al}`;
  }
  const byWhy: { [w: string]: number } = {};
  r.failed.forEach((f) => (byWhy[f.why] = (byWhy[f.why] || 0) + 1));
  const whys = Object.keys(byWhy).map((w) => `${w} ${byWhy[w]}명`);
  const head = `성공 ${r.ok}명${r.already ? ` · 이미 있음 ${r.already}명` : ''}`;
  return r.failed.length ? `${head} · 실패 ${r.failed.length}명 (${whys.join(', ')})` : head;
}
