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

async function allPages<V>(graph: G, path: string, scopes: string[] = TEAM_MEMBER_SCOPES): Promise<V[]> {
  const out: V[] = [];
  let next: string | undefined = path;
  for (let i = 0; next && i < 50; i++) {
    const page: { value?: V[]; '@odata.nextLink'?: string } = await graph.call('GET', next, undefined, undefined, scopes);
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
export async function readTeamSpec(graph: G, teamId: string, scopes: string[] = TEAM_MEMBER_SCOPES): Promise<ITeamSpec> {
  return graph.call<ITeamSpec>(
    'GET',
    `/teams/${encodeURIComponent(teamId)}?$select=id,displayName,specialization,isArchived`,
    undefined,
    undefined,
    scopes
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
    // es5(SPFx·jest)에서도 instanceof가 맞게(다른 Error 하위 클래스와 같이, R15C-8)
    Object.setPrototypeOf(this, NotClassTeamError.prototype);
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
 * 권한 문제(403·동의)는 그대로 알린다. scopes = 이 목록을 읽을 때 받을 권한(팀즈 과제에서 가져오기는 다른 묶음)
 */
export async function listClassTeams(graph: G, myId: string, blocked: readonly string[], scopes: string[] = TEAM_MEMBER_SCOPES): Promise<IClassTeams> {
  const mine = await listOwnedTeams(graph, myId, scopes);
  const owned = mine.filter((t) => !isBlockedTeam(t.id, blocked));
  const specs = await pool(owned, 4, (t) =>
    readTeamSpec(graph, t.id, scopes).catch((e): ITeamSpec | undefined => {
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
  /** 보관한 팀(화면은 instanceof 대신 이 표시로 가린다. setPrototypeOf로 instanceof도 맞지만 표시 하나로 판정, R15C-8) */
  public readonly archivedTeam = true;
  constructor() {
    super("보관한 팀이라 구성원을 넣을 수 없어요. 팀즈에서 팀 보관을 풀거나 다른 수업 팀을 골라 주세요.");
    this.name = 'ArchivedTeamError';
    Object.setPrototypeOf(this, ArchivedTeamError.prototype);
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
    Object.setPrototypeOf(this, TeamReadError.prototype);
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
export async function listOwnedTeams(graph: G, myId: string, scopes: string[] = TEAM_MEMBER_SCOPES): Promise<IOwnedTeam[]> {
  const joined = await allPages<IOwnedTeam>(graph, '/me/joinedTeams?$select=id,displayName', scopes);
  let owned: IOwnedTeam[];
  try {
    const groups = await allPages<{ id: string }>(graph, '/me/ownedObjects/microsoft.graph.group?$select=id', scopes);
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

/** 창의 단추 이름(글과 단추가 같은 이름을 쓰게, R14U-2·R14U-5) */
export const TEAM_ADMIN_COPY_LABEL = '관리자에게 보낼 글 복사';
export const TEAM_CONSENT_RETRY_LABEL = '권한 확인 다시';

/**
 * 관리자에게 보낼 글(창의 '관리자에게 보낼 글 복사'로 복사, R14U-2). Entra 위치·클라이언트 ID·두 권한 이름을 모두 여기에만 둔다
 * (창 안 글에는 선생님이 할 수 없는 Entra 경로를 넣지 않음). 권한 이름은 TEAM_MEMBER_PERMS 그대로(R13F-1)
 */
export function teamAdminRequest(clientId?: string): string {
  return (
    "편의 기능 웹 버전의 '팀에 구성원 넣기'를 쓰려면 학교 관리자 동의가 필요해요. " +
    `${entraAppWhere(clientId, true)}에서 Microsoft Graph 위임 권한 ${TEAM_MEMBER_PERM_NAMES}(없으면 '권한 추가')에 '관리자 동의 허용'을 눌러 주세요. ` +
    `${TEAM_MEMBER_PERM}은 선생님이 직접 동의할 수 없는 권한이고, 앱의 권한 확인 창이 두 권한을 함께 받으므로 둘 다 동의해야 해요. ` +
    "동의한 뒤 같은 화면의 '상태' 칸이 '…에 대해 부여됨'(학교 전체 동의)인지 확인해 주세요."
  );
}

/**
 * 권한 확인 창을 띄우기 직전 화면 위 안내(팀에 구성원 넣기, R12F-3·R13F-1·R14U-2). 화면 위 막대는 채널 안내(CHANNEL_CONSENT_NOTICE)와 같은 합니다체.
 * 관리자 동의 전이면 창에 '관리자 승인 필요'가 뜨고, 관리자가 TeamMember.ReadWrite.All만 동의했고 Team.ReadBasic.All을 선생님 동의로 받는 학교면
 * '동의'(Accept) 단추가 보일 수 있다. 브라우저 판은 팝업 허용 문장을, 팀즈 판은 팀즈가 창을 띄운다는 말을 둔다(채널 안내처럼 둘로)
 */
export const TEAM_CONSENT_NOTICE =
  "팀에 구성원을 넣으려면 Microsoft 권한 확인 창이 뜰 수 있습니다(영어일 수 있음). 창에 '동의'(Accept) 단추가 보이면 누르고, '관리자 승인 필요'(Need admin approval)가 보이면 창을 닫아 주세요. " +
  '창이 안 보이면 브라우저 주소창 오른쪽에서 이 사이트의 팝업을 허용해 주세요.';

/** 같은 안내, 팀즈 안(NAA): 창은 팀즈가 띄우므로 브라우저 팝업 이야기는 하지 않는다 */
export const TEAM_CONSENT_NOTICE_TEAMS =
  "팀에 구성원을 넣으려면 팀즈가 Microsoft 권한 확인 창을 띄울 수 있습니다(영어일 수 있음). 창에 '동의'(Accept) 단추가 보이면 누르고, '관리자 승인 필요'(Need admin approval)가 보이면 창을 닫아 주세요.";

/**
 * 권한 확인 창에서 승인 필요 오류가 왔을 때(웹 버전, R12C-1·R12F-3·R14U-2). 앱을 다시 열기 전까지는 창을 다시 띄우지 않는다.
 * 창 안 글은 짧게, 관리자에게 전할 Entra 경로는 '관리자에게 보낼 글 복사'(teamAdminRequest)로
 */
export function teamConsentText(): string {
  return (
    `이 기능은 학교 관리자가 권한을 승인해야 쓸 수 있어요. 아래 '${TEAM_ADMIN_COPY_LABEL}'로 관리자에게 부탁해 주세요. ` +
    '앱을 다시 열기 전까지는 권한 확인 창을 다시 띄우지 않아요.'
  );
}

/**
 * 권한 확인 창을 두 번 닫아(또는 '동의'를 누르지 않아) 멈췄을 때(R13C-7·R14U-2). 승인 필요와 다른 글:
 * 까닭이 관리자 동의가 아니라 창을 닫은 것일 수 있어 관리자에게 부탁하라고 단정하지 않는다
 */
export function teamStoppedText(): string {
  return (
    '권한 확인 창을 두 번 닫아, 앱을 닫았다 다시 열 때까지 창을 띄우지 않아요. ' +
    `다시 연 뒤 창에서 '동의'를 누르거나, '관리자 승인 필요'가 보이면 아래 '${TEAM_ADMIN_COPY_LABEL}'로 관리자에게 부탁해 주세요.`
  );
}

/**
 * 권한 확인 창을 처음 한 번 닫았을 때(또는 '동의'를 누르지 않음, R13C-7·R14U-5). 실수로 닫았을 수도 있어 멈추지 않는다:
 * 창 안 '권한 확인 다시' 단추로 창을 한 번 더 띄우고, 그때도 닫으면 teamStoppedText로 멈춘다(같은 창이 되풀이해 뜨지 않게)
 */
export function teamDeclinedText(): string {
  return (
    `Microsoft 권한 확인 창이 닫혔어요. 실수였다면 아래 '${TEAM_CONSENT_RETRY_LABEL}'를 눌러 주세요. ` +
    `창에 '관리자 승인 필요'가 보였다면 '${TEAM_ADMIN_COPY_LABEL}'로 관리자에게 부탁해 주세요.`
  );
}

/** 팀 권한이 없을 때(Graph 403 등) 창에 보이는 쉬운 말. 소유자가 아니어도 403이 오므로 둘 다 말한다 */
export function teamAdminText(): string {
  return (
    '팀 구성원을 넣을 권한이 없어요. 학교 관리자가 권한을 승인하지 않았거나, 선생님이 이 팀의 소유자가 아닐 수 있어요. ' +
    `관리자 승인이 필요하면 아래 '${TEAM_ADMIN_COPY_LABEL}'로 부탁해 주세요.`
  );
}

/**
 * 권한 확인 창이 팝업 차단에 막혔을 때(팀 넣기 창 안 해요체 판, R15U-1. 채널 쪽 글은 web/auth scopePopupBlockedText).
 * '같은 단추'(창 뒤 페이지의 '팀에 구성원 넣기')가 아니라 창 안 '권한 확인 다시'를 가리킨다(누르는 순간 창을 띄우므로 허용 뒤 바로 됨).
 * inTeams: 팀즈가 창을 띄우는 판(브라우저 팝업 이야기 없이)
 */
export function teamPopupBlockedText(inTeams: boolean): string {
  return inTeams
    ? `팀즈가 권한 확인 창을 띄우지 못했어요. 아래 '${TEAM_CONSENT_RETRY_LABEL}'를 눌러 주세요. 계속되면 팀즈를 완전히 닫았다 다시 열어 주세요.`
    : `권한 확인 창이 팝업 차단에 막혔어요. 주소창 오른쪽에서 이 사이트의 팝업을 허용한 뒤 아래 '${TEAM_CONSENT_RETRY_LABEL}'를 눌러 주세요.`;
}

/** 팀을 고른 뒤 구성원 읽기가 잠시 실패했을 때 창 안 다시 단추(R15U-2) */
export const TEAM_REREAD_LABEL = '다시 읽기';

/** 고른 팀이 그사이 지워져 구성원을 읽지 못함(404, R16U-6): 다시 읽어도 같으니 창을 다시 열어 팀 목록부터 */
export const TEAM_GONE_TEXT = '이 팀을 찾지 못했어요. 창을 닫았다 다시 열어 팀 목록을 새로 읽어 주세요.';

/** 팀 구성원 읽기 오류가 '다시 읽기'로 풀릴 수 있는지(로그인 만료 401·팀 없음 404는 아님, R16U-6) */
function rereadHelps(e: unknown): boolean {
  const st = ((e || {}) as { status?: number }).status;
  return st !== 401 && st !== 404;
}

/**
 * 팀 구성원 읽기가 잠시 실패했을 때 창 안 글(해요체, R15U-2). 까닭은 짧게 괄호 하나로만(합니다체 friendlyError 문장을 겹쳐 넣지 않게):
 * 상태 번호가 있으면 '(오류 502)', 연결 끊김·시간 초과는 '(연결이 끊겼거나 응답이 늦음)', 요청이 많아 막힘(429·503·504)은 1~2분 뒤
 */
export function teamPickErrorText(e: unknown): string {
  const err = (e || {}) as { status?: number; code?: string };
  const st = typeof err.status === 'number' ? err.status : undefined;
  // 로그인 만료(401)는 다시 읽어도 같다: 앱을 다시 여는 길을 알리는 friendlyError 글 그대로. 그사이 지워진 팀(404)은 목록부터 새로(R16U-6)
  if (st === 401) return friendlyError(e);
  if (st === 404) return TEAM_GONE_TEXT;
  const again = `아래 '${TEAM_REREAD_LABEL}'를 눌러 주세요.`;
  if (st === 429 || st === 503 || st === 504) return `요청이 많아 Microsoft가 팀 구성원 읽기를 잠시 막았어요. 1~2분 뒤 ${again} (오류 ${st})`;
  const why =
    st && st > 0 ? `오류 ${st}` : st === 0 || err.code === 'timeout' || err.code === 'network' ? '연결이 끊겼거나 응답이 늦음' : friendlyError(e).replace(/\.\s*$/, '');
  return `팀 구성원을 읽지 못했어요. 잠시 뒤 ${again} (${why})`;
}

/** 권한을 확인하다 인터넷 연결이 끊겼을 때(팀 넣기 창 안 해요체 판, R14U-2. 채널 쪽 글은 scopeConsent CONSENT_NETWORK_TEXT) */
export const TEAM_CONSENT_NETWORK_TEXT = `인터넷 연결이 끊겨 권한을 확인하지 못했어요. 연결을 확인한 뒤 아래 '${TEAM_CONSENT_RETRY_LABEL}'를 눌러 주세요.`;

/** 권한 확인 창이 팝업 차단에 막힌 오류인지(팀 넣기 묶음, 멈춤이 아님, R15U-1) */
function isConsentBlocked(e: unknown): boolean {
  return !!e && (e as { consentKind?: string }).consentKind === 'blocked';
}

/**
 * 웹 버전 동의 처리(services/scopeConsent)가 팀 넣기 권한 문제로 멈춘 오류인지.
 * 팝업 차단(blocked)은 권한 문제가 아니라 창을 못 띄운 것이라 넣지 않는다(넣기 중이면 '권한 없음'으로 세지 않게, R15U-1)
 */
function isTeamConsentStop(e: unknown): boolean {
  return !!e && (e as { consentGroup?: string }).consentGroup === 'teamMember' && !isConsentBlocked(e);
}

/**
 * 권한 확인이 끊긴 오류(팝업 차단·연결 끊김): 넣기 도중에 나면 남은 학생을 한 명씩 해 보지 않고 멈춘다
 * (모두 같은 까닭으로 실패하므로, R15U-1). 넣지 않은 것은 같다
 */
export function isConsentInterrupt(e: unknown): boolean {
  return isConsentBlocked(e) || isConsentNetwork(e);
}

/** 동의 처리가 권한을 확인하다 연결이 끊긴 오류인지(scopeConsent consentError의 consentNetwork) */
function isConsentNetwork(e: unknown): boolean {
  return !!e && (e as { consentNetwork?: boolean }).consentNetwork === true;
}

/**
 * 오류 막대에 둘 단추(R14U-2·R14U-5).
 * retry: 권한 확인 창을 처음 닫음(아직 멈추지 않음)·연결 끊김·팝업 차단(R15U-1) → '권한 확인 다시'(창 안에서 바로 다시). 두 번 닫아 멈춘 뒤에는 없음.
 * copy: 관리자 동의가 필요할 수 있는 오류(승인 필요·두 번 닫음·첫 닫기·403) → '관리자에게 보낼 글 복사'
 */
export function teamErrorActions(e: unknown): { retry: boolean; copy: boolean } {
  if (isConsentNetwork(e) || isConsentBlocked(e)) return { retry: true, copy: false };
  if (isTeamConsentStop(e)) return { retry: (e as { consentKind?: string }).consentKind === 'declined', copy: true };
  // 표시로 판정(instanceof와 결과가 같고, 다른 모듈에서 만든 같은 표시 오류도 같게, R15C-8)
  const flags = (e || {}) as { teamRead?: boolean; notClassTeam?: boolean };
  if (flags.teamRead === true || flags.notClassTeam === true) return { retry: false, copy: false };
  return { retry: false, copy: isTeamPermError(e) };
}

/** 창 오류 막대의 글과 단추. reread = 고른 팀 구성원 다시 읽기(R15U-2) */
export interface ITeamErrorView {
  text: string;
  actions: { retry: boolean; copy: boolean; reread: boolean };
}

/**
 * 팀을 고른 뒤 구성원 읽기가 실패했을 때(R15U-2): 권한·동의 문제는 다른 오류와 같은 글·단추,
 * 그 밖(429·5xx·시간 초과 등 잠시 오류)은 해요체 글과 '다시 읽기'(같은 팀을 다시 골라도 Dropdown이 onChange를 부르지 않으므로)
 */
export function teamPickError(e: unknown): ITeamErrorView {
  const a = teamErrorActions(e);
  if (a.retry || a.copy || isTeamPermError(e) || isConsentBlocked(e)) return { text: teamErrorText(e), actions: { ...a, reread: false } };
  return { text: teamPickErrorText(e), actions: { retry: false, copy: false, reread: rereadHelps(e) } };
}

/** 권한(동의) 문제로 보이는 오류인지: 403, 동의 필요 오류 코드, 팀 넣기 동의 멈춤, 앱이 만든 '관리자 동의' 글 */
export function isTeamPermError(e: unknown): boolean {
  if (isStatus(e, 403) || isTeamConsentStop(e)) return true;
  const err = (e || {}) as { errorCode?: string; message?: string; subError?: string };
  return /consent_required|AADSTS65001|AADSTS90094|AADSTS90008/i.test(`${err.errorCode || ''} ${err.subError || ''}`) || /관리자 동의가 필요/.test(err.message || '');
}

/** 창에 보일 오류 글 */
export function teamErrorText(e: unknown): string {
  if (isConsentNetwork(e)) return TEAM_CONSENT_NETWORK_TEXT;
  // 수업 팀 확인 실패·수업 팀 아님·보관한 팀: 서비스가 만든 해요체 글 그대로(instanceof 대신 표시 하나로, R15C-8)
  const flags = (e || {}) as { teamRead?: boolean; notClassTeam?: boolean };
  if (flags.teamRead === true || flags.notClassTeam === true) return (e as Error).message;
  // 동의 처리가 만든 글(어느 권한을 누구에게 부탁할지, 창을 다시 띄우지 않는다는 것, 팝업 차단)은 그대로
  if (isTeamConsentStop(e) || isConsentBlocked(e)) return (e as Error).message;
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

/**
 * 넣는 도중 권한 확인이 끊겨(팝업 차단·연결 끊김) 해 보지 못한 학생의 까닭(R15U-1).
 * 결과 줄에서 구분 점과 섞이지 않게 가운뎃점 없이 한 낱말로, 할 일은 결과 막대에 따로 한 줄(interruptResumeText, R16U-4)
 */
export const INTERRUPT_REASON = '권한 확인이 끊김';

/** 넣는 도중 권한 확인이 끊긴 까닭(R16U-4): popup = 브라우저 팝업 차단, teams = 팀즈가 창을 띄우지 못함, network = 연결 끊김 */
export type TeamInterrupt = 'popup' | 'teams' | 'network';

/** 끊긴 오류의 까닭(팀즈 판 팝업 글이면 teams) */
export function interruptKind(e: unknown): TeamInterrupt {
  if (isConsentNetwork(e)) return 'network';
  return !!e && (e as Error).message === teamPopupBlockedText(true) ? 'teams' : 'popup';
}

/**
 * 몇 명 넣은 뒤 권한 확인이 끊겼을 때 결과 막대의 할 일 한 줄(R16U-4). '권한 확인 다시'는 결과 막대에 있는 단추로,
 * 누르면 권한을 다시 받고 같은 팀 구성원을 다시 읽어 남은 학생만 넣을 계획을 보인다
 */
export function interruptResumeText(k: TeamInterrupt): string {
  const tail = `아래 '${TEAM_CONSENT_RETRY_LABEL}'를 누르면 같은 팀에 이어서 넣을 수 있어요(이미 넣은 학생은 ‘이미 있음’으로 세요).`;
  if (k === 'network') return `남은 학생은 연결을 확인한 뒤 ${tail}`;
  if (k === 'teams') return `남은 학생은 ${tail} 계속되면 팀즈를 완전히 닫았다 다시 열어 주세요.`;
  return `남은 학생은 주소창 오른쪽에서 이 사이트의 팝업을 허용한 뒤 ${tail}`;
}

export interface IAddResult {
  ok: number;
  /** 넣으려 했지만 이미 팀에 있던 학생 수(실패로 세지 않음, R12U-7) */
  already: number;
  failed: { email: string; why: string }[];
  /** 권한이 없어 중간에 멈췄는지 */
  stopped: boolean;
  /** 몇 명 넣은 뒤 권한 확인이 끊겨(팝업 차단·연결 끊김) 남은 학생을 해 보지 못했으면 그 까닭(R16U-4) */
  interrupted?: TeamInterrupt;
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
  /**
   * 권한 확인이 끊김(팝업 차단·연결 끊김, R15U-1): 남은 학생도 같은 까닭이라 한 명씩 해 보지 않는다.
   * 아직 아무것도 하지 않았으면 그 오류 그대로(창이 해요체 글과 '권한 확인 다시'), 몇 명 넣은 뒤면 남은 학생을 실패로 돌려준다(넣은 수를 잃지 않게)
   */
  const interrupt = (from: number, e: unknown): IAddResult => {
    if (!res.ok && !res.already && !res.failed.length) throw e;
    res.interrupted = interruptKind(e);
    upns.slice(from).forEach((email) => res.failed.push({ email, why: INTERRUPT_REASON }));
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
      if (isConsentInterrupt(e)) return interrupt(i, e);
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
          // 권한 확인이 끊김(팝업 차단·연결 끊김): 남은 학생도 같은 까닭이라 멈춘다. 넣은 학생은 다음에 '이미 있음'으로 셈
          if (isConsentInterrupt(x)) return interrupt(i + k, x);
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
    // 이미 있던 학생은 문장 하나로(마침표 뒤에 괄호만 따로 붙이지 않게, R14U-7)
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
